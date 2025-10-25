import pandas as pd
import tkinter as tk
import numpy as np
import pyexcel as p
import sys
import math
from tkinter import *
from tkinter import ttk
from tkinter import filedialog
from fractions import Fraction
from ortools.sat.python import cp_model
import re

class PathSelector(Frame):
    def __init__(self, parent, label_text, is_folder=False):
        super().__init__(parent)
        self.path = StringVar()
        
        Label(self, text=label_text).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 2))
        
        Entry(self, textvariable=self.path).grid(row=1, column=0, sticky="ew")
        
        button_text = "Select Folder" if is_folder else "Select File"
        command = self.select_folder if is_folder else self.select_file
        ttk.Button(self, text=button_text, command=command).grid(row=1, column=1, sticky="e", padx=(5,0))

        self.columnconfigure(0, weight=1)

    def select_file(self):
        path = filedialog.askopenfilename()
        if path:
            self.path.set(path)

    def select_folder(self):
        path = filedialog.askdirectory()
        if path:
            self.path.set(path)

    def get(self):
        return self.path.get()

def run_gui():
    """Creates and runs the Tkinter GUI for file selection."""
    gui = tk.Tk()
    gui.title("SS Mat Order")
    gui.geometry("400x220")
    gui.columnconfigure(0, weight=1)

    # Frame for selectors
    selectors_frame = ttk.Frame(gui, padding="10")
    selectors_frame.grid(row=0, column=0, sticky="ew")
    selectors_frame.columnconfigure(0, weight=1)

    db_selector = PathSelector(selectors_frame, "Shapes Database:")
    db_selector.grid(row=0, column=0, sticky="ew", pady=(0, 10))

    file_selector = PathSelector(selectors_frame, "Excel BOM File:")
    file_selector.grid(row=1, column=0, sticky="ew", pady=(0, 10))

    folder_selector = PathSelector(selectors_frame, "Order Files Output Folder:", is_folder=True)
    folder_selector.grid(row=2, column=0, sticky="ew")

    selected_paths = {}

    def doStuff():
        selected_paths['excel_file'] = file_selector.get()
        selected_paths['shape_database'] = db_selector.get()
        selected_paths['output_directory'] = folder_selector.get()
        gui.destroy()

    # Frame for buttons
    buttons_frame = ttk.Frame(gui, padding="10")
    buttons_frame.grid(row=1, column=0)

    run_button = ttk.Button(buttons_frame, text="RUN", command=doStuff)
    run_button.pack(side="left", padx=5)

    exit_button = ttk.Button(buttons_frame, text="EXIT", command=gui.destroy)
    exit_button.pack(side="left", padx=5)

    gui.mainloop()
    return selected_paths

def read_and_prepare_bom(excel_file, shape_database):
    if excel_file.endswith(".xls"):
        p.save_book_as(file_name=excel_file, dest_file_name=excel_file + "x")
        excel_file += "x"

    df = pd.read_excel(excel_file, sheet_name=0, header=[1], skiprows=[2], dtype_backend="pyarrow")
    df.rename(columns={'ITEM.1': 'QTY'}, inplace=True)

    dfShapeDatabase = pd.read_excel(shape_database, header=[0], usecols=['AISC_Manual_Label', 'W'], dtype_backend="pyarrow")
    dfShapeDatabase.rename(columns={'AISC_Manual_Label': 'MATERIAL'}, inplace=True)
    dfShapeDatabase['MATERIAL'] = dfShapeDatabase['MATERIAL'].str.replace('-', '').str.replace('X', 'x')
    
    dfWeight = df.copy(deep=True)
    dfWeight['MATERIAL DESCRIPTION'] = dfWeight['MATERIAL DESCRIPTION'].str.replace('"', '').str.replace(' ', '')
    df['AISC WEIGHT'] = dfWeight['MATERIAL DESCRIPTION'].map(dfShapeDatabase.set_index('MATERIAL')['W'])
    df['WEIGHT'] = df.apply(lambda row: (row['AISC WEIGHT'] * row['LENGTH.1'] / 12 * row['QTY']) if not pd.isna(row['AISC WEIGHT']) else row['WEIGHT'], axis=1)
    df.drop('AISC WEIGHT', axis=1, inplace=True)
    
    projectName = df.loc[2]['PROJECT']
    df['STRUCTURES'] = df['STRUCTURES'].str.replace('/', '&')
    return df, projectName

def process_angles(df, writerCutTicket, projectName):
    dfAngle = df[df['PART DESCRIPTION'].str.contains("Angle*", na=False, case=False)]
    dfAngle = dfAngle[~dfAngle['PART DESCRIPTION'].str.contains("Flat*", na=False, case=False)]
    AnglePoseNestDataFrameSUM = None

    if not dfAngle.empty:
        dfAngle = dfAngle.sort_values('MATERIAL DESCRIPTION')
        dfAngle = dfAngle.assign(STRUCTURES=dfAngle['STRUCTURES'].astype(str).str.strip().str.split("|")).explode('STRUCTURES').reset_index(drop=True)
        dfAngle['STRUCTURES'] = dfAngle['STRUCTURES'].str.strip()
        dfAngle.drop(['ASSY.', 'TOTAL', 'REV', 'SHEET', 'MAIN NUMBER', 'PART DESCRIPTION', 'WIDTH', 'WIDTH.1', 'GRADE', 'WEIGHT'], axis=1, inplace=True)
        dfAngle = dfAngle.loc[dfAngle.index.repeat(dfAngle['QTY'])].reset_index(drop=True)
        dfAngle['QTY'] = 1
        dfAngle['LENGTH.1'] = dfAngle['LENGTH.1'].apply(lambda x: round(x, 3) * 1000)
        dfAngle['LENGTH.1'] = dfAngle['LENGTH.1'].apply(lambda x:(x+125) if x<480000 else x)
        
        AngleCutTicketWorksetDataFrame = []
        AngleNestWorksetDataFrame = []

        def create_data_model_angle(dfAngleType):
            data = {}
            data['weights'] = dfAngleType['LENGTH.1'].astype(int).values.tolist()
            data['items'] = list(range(len(data['weights'])))
            data['bins'] = data['items']
            data['bin_capacity'] = 480000
            data['material'] = dfAngleType.iloc[0, 5]
            data['structures'] = dfAngleType.iloc[0, 8]
            data['drawing'] = dfAngleType.iloc[0, 1]
            return data

        for group, dfAngleType in dfAngle.groupby(['PROJECT', 'MATERIAL DESCRIPTION']):
            data = create_data_model_angle(dfAngleType)

            model = cp_model.CpModel()
            x = { (i, j): model.NewIntVar(0, 1, f'x_{i}_{j}') for i in data['items'] for j in data['bins'] }
            y = { j: model.NewIntVar(0, 1, f'y_{j}') for j in data['bins'] }
            for i in data['items']:
                model.Add(sum(x[i, j] for j in data['bins']) == 1)
            for j in data['bins']:
                model.Add(sum(x[(i, j)] * data['weights'][i] for i in data['items']) <= y[j] * data['bin_capacity'])
            model.Minimize(sum(y[j] for j in data['bins']))
            solver = cp_model.CpSolver()
            solver.parameters.max_time_in_seconds = 1800
            status = solver.Solve(model)

            if status == cp_model.OPTIMAL or status == cp_model.FEASIBLE:
                num_bins = sum(1 for j in data['bins'] if solver.Value(y[j]) == 1 and any(solver.Value(x[i, j]) > 0 for i in data['items']))
                AngleNestDictionary = {'PROJECT': projectName, 'DRAWING': data['drawing'], 'MATERIAL DESCRIPTION': data['material'], 'ORDER': num_bins, 'STRUCTURES': data['structures']}
                AngleNestWorksetDataFrame.append(pd.DataFrame(data=AngleNestDictionary, index=[0]))
                dfAngleTypeSum = dfAngleType.groupby(['PROJECT', 'DRAWING', 'ITEM', 'PART NUMBER', 'MATERIAL DESCRIPTION', 'LENGTH', 'STRUCTURES'])['QTY'].sum(numeric_only=True).reset_index()
                dfAngleTypeSum['ORDER'] = num_bins
                AngleCutTicketWorksetDataFrame.append(dfAngleTypeSum)
            else:
                print('Angle nesting problem does not have an optimal or feasible solution.')

        if AngleCutTicketWorksetDataFrame:
            AngleCutTicketDataFrame = pd.concat(AngleCutTicketWorksetDataFrame, ignore_index=True)
            for group, dfAngleCutTicket in AngleCutTicketDataFrame.groupby(['DRAWING', 'STRUCTURES']): 
                dfAngleCutTicket = dfAngleCutTicket.sort_values(by='ITEM').sort_values(by='MATERIAL DESCRIPTION')
                dfAngleCutTicket['SIZE'] = "40'"
                dfAngleCutTicket['INVENTORY ID'] = None
                dfAngleCutTicket['USAGE'] = "??"
                dfAngleCutTicket = dfAngleCutTicket[['ITEM', 'DRAWING', 'PART NUMBER', 'LENGTH', 'QTY','INVENTORY ID', 'MATERIAL DESCRIPTION', 'USAGE', 'SIZE', 'ORDER', 'STRUCTURES']]
                dfAngleCutTicket.to_excel(writerCutTicket, sheet_name=f"{dfAngleCutTicket.iloc[0,1]} | {dfAngleCutTicket.iloc[0,10]}")

            AnglePostNestDataFrame = pd.concat(AngleNestWorksetDataFrame, ignore_index=True)
            AnglePoseNestDataFrameSUM = AnglePostNestDataFrame.drop(['STRUCTURES', 'DRAWING'], axis=1).groupby('MATERIAL DESCRIPTION').sum(numeric_only=True).reset_index()
    else:
        print("No angle material found in BOM")
    
    return AnglePoseNestDataFrameSUM

def process_flat_bars(df, writerCutTicket, projectName):
    dfFlatBar = df[df['PART DESCRIPTION'].str.contains("Flat*", na=False, case=False)]
    FlatBarPostNestDataFrameSUM = None

    if not dfFlatBar.empty:
        dfFlatBar = dfFlatBar.sort_values('MATERIAL DESCRIPTION')
        dfFlatBar = dfFlatBar.assign(STRUCTURES=dfFlatBar['STRUCTURES'].astype(str).str.strip().str.split("|")).explode('STRUCTURES').reset_index(drop=True)
        dfFlatBar['STRUCTURES'] = dfFlatBar['STRUCTURES'].str.strip()
        dfFlatBar.drop(['ASSY.', 'TOTAL', 'REV', 'SHEET', 'MAIN NUMBER', 'PART DESCRIPTION', 'WIDTH', 'WIDTH.1', 'GRADE', 'WEIGHT'], axis=1, inplace=True)
        dfFlatBar = dfFlatBar.loc[dfFlatBar.index.repeat(dfFlatBar['QTY'])].reset_index(drop=True)
        dfFlatBar['QTY'] = 1
        dfFlatBar['LENGTH.1'] = dfFlatBar['LENGTH.1'].apply(lambda x: round(x, 3) * 1000)
        dfFlatBar['LENGTH.1'] = dfFlatBar['LENGTH.1'].apply(lambda x:(x+125) if x<240000 else x)

        FlatBarCutTicketWorksetDataFrame = []
        FlatBarNestWorksetDataFrame = []

        def create_data_model_FlatBar(dfFlatBarType):
            data = {}
            data['weights'] = dfFlatBarType['LENGTH.1'].astype(int).values.tolist()
            data['items'] = list(range(len(data['weights'])))
            data['bins'] = data['items']
            data['bin_capacity'] = 240000
            data['material'] = dfFlatBarType.iloc[0,5]
            data['structures'] = dfFlatBarType.iloc[0,8]
            data['drawing'] = dfFlatBarType.iloc[0,2]
            return data

        for group, dfFlatBarType in dfFlatBar.groupby(['PROJECT', 'MATERIAL DESCRIPTION']):    
            data = create_data_model_FlatBar(dfFlatBarType)
            model = cp_model.CpModel()
            x = { (i, j): model.NewIntVar(0, 1, f'x_{i}_{j}') for i in data['items'] for j in data['bins'] }
            y = { j: model.NewIntVar(0, 1, f'y_{j}') for j in data['bins'] }
            for i in data['items']:
                model.Add(sum(x[i, j] for j in data['bins']) == 1)
            for j in data['bins']:
                model.Add(sum(x[(i, j)] * data['weights'][i] for i in data['items']) <= y[j] * data['bin_capacity'])
            model.Minimize(sum(y[j] for j in data['bins']))
            solver = cp_model.CpSolver()
            solver.parameters.max_time_in_seconds = 1800
            status = solver.Solve(model)

            if status == cp_model.OPTIMAL or status == cp_model.FEASIBLE:
                num_bins = sum(1 for j in data['bins'] if solver.Value(y[j]) == 1 and any(solver.Value(x[i, j]) > 0 for i in data['items']))
                FlatBarNestDictionary = {'PROJECT': projectName, 'DRAWING': data['drawing'], 'MATERIAL DESCRIPTION': data['material'], 'ORDER':num_bins, 'STRUCTURES': data['structures']}
                FlatBarNestWorksetDataFrame.append(pd.DataFrame(data=FlatBarNestDictionary, index=[0]))
                dfFlatBarTypeSum = dfFlatBarType.groupby(['PROJECT', 'DRAWING', 'ITEM', 'PART NUMBER', 'MATERIAL DESCRIPTION', 'LENGTH', 'STRUCTURES'])['QTY'].sum(numeric_only=True).reset_index()
                dfFlatBarTypeSum['ORDER'] = num_bins
                FlatBarCutTicketWorksetDataFrame.append(dfFlatBarTypeSum)
            else:
                print('Flat bar nesting problem does not have an optimal or feasible solution.')

        if FlatBarCutTicketWorksetDataFrame:
            FlatBarCutTicketDataFrame = pd.concat(FlatBarCutTicketWorksetDataFrame, ignore_index=True)
            for group, dfFlatBarCutTicket in FlatBarCutTicketDataFrame.groupby(['DRAWING', 'STRUCTURES']): 
                dfFlatBarCutTicket = dfFlatBarCutTicket.sort_values(by='ITEM').sort_values(by='MATERIAL DESCRIPTION')
                dfFlatBarCutTicket['SIZE'] = "20'"
                dfFlatBarCutTicket['INVENTORY ID'] = None
                dfFlatBarCutTicket['USAGE'] = "??"
                dfFlatBarCutTicket = dfFlatBarCutTicket[['ITEM', 'DRAWING', 'PART NUMBER', 'LENGTH', 'QTY','INVENTORY ID', 'MATERIAL DESCRIPTION', 'USAGE', 'SIZE', 'ORDER', 'STRUCTURES']]
                dfFlatBarCutTicket.to_excel(writerCutTicket, sheet_name=f"{dfFlatBarCutTicket.iloc[0,1]} | {dfFlatBarCutTicket.iloc[0,10]}")

            FlatBarPostNestDataFrame = pd.concat(FlatBarNestWorksetDataFrame, ignore_index=True)
            FlatBarPostNestDataFrameSUM = FlatBarPostNestDataFrame.drop(['STRUCTURES', 'DRAWING'], axis=1).groupby('MATERIAL DESCRIPTION').sum(numeric_only=True).reset_index()
    else:
        print("No flat bar material found in BOM")
    
    return FlatBarPostNestDataFrameSUM

def process_misc_material(df, output_directory, projectName):
    dfMisc = df[df['PART DESCRIPTION'].str.contains("w-beam*|s-beam*|pipe*|tube*|s-tee*", na=False, case=False)]
    if not dfMisc.empty:
        dfMisc = dfMisc.sort_values('MATERIAL DESCRIPTION')
        dfMisc['SUM'] = dfMisc.apply(lambda row:(row['TOTAL'] * row['LENGTH.1']),axis=1)
        dfMisc.to_excel(f"{output_directory}//{projectName} Misc Material.xlsx", sheet_name="Sheet 1")
    else:
        print("No misc material found in BOM")

def process_nuts_and_bolts(df, output_directory, projectName):
    dfNutsAndBolts = df[df['PART DESCRIPTION'].str.contains("nut*|bolt*|washer*", na=False, case=False)].copy(deep=True)
    dfNutsAndBolts = dfNutsAndBolts.assign(STRUCTURES=dfNutsAndBolts['STRUCTURES'].astype(str).str.strip().str.split("|")).explode('STRUCTURES').reset_index(drop=True)
    dfNutsAndBolts['STRUCTURES'] = dfNutsAndBolts['STRUCTURES'].str.strip()
    dfNutsAndBolts.drop(['ASSY.', 'TOTAL', 'ITEM', 'REV', 'WEIGHT'], axis=1, inplace=True)

    # Verification hardware
    dfNutsAndBoltsVerif = dfNutsAndBolts.copy(deep=True)
    dfNutsAndBoltsVerif = dfNutsAndBoltsVerif[~dfNutsAndBoltsVerif['MATERIAL DESCRIPTION'].str.contains('1/2"ø|3/8"ø|USS|NEOPRENE|OUTSOURCED', na=False, case=False)].copy(deep=True)
    dfNutsAndBoltsVerif.drop(['DRAWING', 'QTY', 'STRUCTURES', 'WIDTH.1', 'LENGTH.1'], axis=1, inplace=True)
    dfNutsAndBoltsVerif.loc[dfNutsAndBoltsVerif['PART DESCRIPTION'] == 'Washer', 'GRADE'] = ' '
    dfNutsAndBoltsVerif.loc[dfNutsAndBoltsVerif['PART DESCRIPTION'] == 'Nut', 'GRADE'] = ' '
    dfNutsAndBoltsVerif['GRADE'] = dfNutsAndBoltsVerif['GRADE'].fillna("N/A")
    dfNutsAndBoltsVerif = dfNutsAndBoltsVerif.groupby(['PROJECT','MATERIAL DESCRIPTION','GRADE'], dropna=False).sum(numeric_only=True).reset_index()
    dfNutsAndBoltsVerif['TOTAL QTY'] = 3
    dfNutsAndBoltsVerif['USE'] = "Samples"
    dfNutsAndBoltsVerif.to_excel(f"{output_directory}//{projectName} Verification Hardware Order.xlsx", sheet_name="Sheet 1")

    # Shop bolts
    dfShopBolts = dfNutsAndBolts[~dfNutsAndBolts['DRAWING'].str.contains("E|CA", na=False, case=False)].copy(deep=True)
    if not dfShopBolts.empty:
        dfShopBolts.sort_values(by=['DRAWING', 'STRUCTURES'], inplace=True)
        dfShopBolts['STRUCTURES'] = dfShopBolts['DRAWING'].astype(str) + ' | ' + dfShopBolts['STRUCTURES'].astype(str)
        dfShopBolts.drop(['DRAWING', 'SHEET', 'MAIN NUMBER', 'PART NUMBER', 'WIDTH', 'WIDTH.1', 'LENGTH', 'LENGTH.1', 'PART DESCRIPTION', 'QTY'], axis=1, inplace=True)
        dfShopBolts.loc[dfShopBolts['PART DESCRIPTION'] == 'Washer', 'GRADE'] = ' '
        dfShopBolts.loc[dfShopBolts['PART DESCRIPTION'] == 'Nut', 'GRADE'] = ' '
        dfShopBolts['ORDER'] = dfShopBolts['QTY'].apply(lambda row:(row*1.08) if row>62 else (row+5))
        dfShopBolts['ORDER'] = dfShopBolts['ORDER'].apply(np.ceil)
        dfShopBolts['USE'] = "ASSY"
        dfShopBolts.to_excel(f"{output_directory}//{projectName} Assy Hardware Order.xlsx", sheet_name="Sheet 1")
    else:
        print("No shop bolts found in BOM")

    # Col assy bolts
    dfColAssyBolts = dfNutsAndBolts[dfNutsAndBolts['DRAWING'].str.contains("CA", na=False, case=False)].copy(deep=True)
    if not dfColAssyBolts.empty:
        dfColAssyBolts.sort_values(by=['DRAWING', 'STRUCTURES'], inplace=True)
        dfColAssyBolts['STRUCTURES'] = dfColAssyBolts['DRAWING'].astype(str) + ' | ' + dfColAssyBolts['STRUCTURES'].astype(str)
        dfColAssyBolts.drop(['DRAWING', 'SHEET', 'MAIN NUMBER', 'PART NUMBER', 'WIDTH', 'WIDTH.1', 'LENGTH', 'LENGTH.1', 'PART DESCRIPTION', 'QTY'], axis=1, inplace=True)
        dfColAssyBolts.loc[dfColAssyBolts['PART DESCRIPTION'] == 'Washer', 'GRADE'] = ' '
        dfColAssyBolts.loc[dfColAssyBolts['PART DESCRIPTION'] == 'Nut', 'GRADE'] = ' '
        dfColAssyBolts['ORDER'] = dfColAssyBolts['QTY'].apply(lambda row:(row*1.08) if row>62 else (row+5))
        dfColAssyBolts['ORDER'] = dfColAssyBolts['ORDER'].apply(np.ceil)
        dfColAssyBolts['USE'] = "COLUMN ASSY"
        dfColAssyBolts.to_excel(f"{output_directory}//{projectName} Col Assy Hardware Order.xlsx", sheet_name="Sheet 1")
    else:
        print("No column assembly bolts found in BOM")

    # Field bolts
    dfFieldBolts = dfNutsAndBolts[dfNutsAndBolts['DRAWING'].str.contains("E", na=False, case=False)].copy(deep=True)
    if not dfFieldBolts.empty:
        dfFieldBolts.sort_values(by=['DRAWING', 'STRUCTURES'], inplace=True)
        dfFieldBolts.drop(['SHEET', 'MAIN NUMBER', 'PART NUMBER', 'WIDTH', 'WIDTH.1', 'LENGTH', 'LENGTH.1', 'PART DESCRIPTION', 'QTY'], axis=1, inplace=True)
        dfFieldBolts.loc[dfFieldBolts['PART DESCRIPTION'] == 'Washer', 'GRADE'] = ' '
        dfFieldBolts.loc[dfFieldBolts['PART DESCRIPTION'] == 'Nut', 'GRADE'] = ' '
        dfFieldBolts['ORDER'] = dfFieldBolts['QTY'] + 2
        dfFieldBolts['USE'] = "SHIP LOOSE"
        dfFieldBolts['STRUCTURES'] = dfFieldBolts['DRAWING'].astype(str) + ' | ' + dfFieldBolts['STRUCTURES'].astype(str)
        dfFieldBolts.drop('DRAWING', axis=1, inplace=True)
        dfFieldBolts.to_excel(f"{output_directory}//{projectName} Ship Loose Hardware Order.xlsx", sheet_name="Sheet 1")
        return dfFieldBolts
    else:
        print("No field bolts found in BOM")
        return None

def process_dodec_plates(df, output_directory, projectName):
    dodecCheat = pd.DataFrame(np.array([
        ['PL 1/4"', 15.4375, 48, 60], ['PL 1/4"', 19, 48, 72], ['PL 1/4"', 23.1875, 48, 84], ['PL 1/4"', 29, 48, 96],
        ['PL 5/16"', 15.4375, 48, 60], ['PL 5/16"', 19, 48, 72], ['PL 5/16"', 23.1875, 48, 84], ['PL 5/16"', 29, 48, 96],
        ['PL 3/8"', 17.375, 48, 60], ['PL 3/8"', 29, 48, 96], ['PL 7/16"', 29, 48, 96],
        ['PL 1/2"', 23, 48, 84], ['PL 1/2"', 29, 48, 96],
    ]), columns=['MATERIAL DESCRIPTION', 'WIDTH.1', 'HALF STRAP', 'FULL STRAP'])

    dfDodec = df[df['PART DESCRIPTION'].str.contains("Plate*", na=False, case=False)].copy(deep=True)
    if not dfDodec.empty:
        dfDodec = dfDodec[dfDodec['PART NUMBER'].str.contains("CA*a", na=False, case=False)]
        dfDodec = dfDodec[dfDodec['GRADE'].str.contains("A572 GR 50", na=False, case=False)]
        dfDodec = dfDodec[dfDodec['ITEM'] == 1]
        dfDodec['WIDTH.1'] = dfDodec['WIDTH.1'].astype(float)
        dodecCheat['WIDTH.1'] = dodecCheat['WIDTH.1'].astype(float)
        dfDodec = pd.merge(left=dfDodec, right=dodecCheat, how='left', on=['MATERIAL DESCRIPTION', 'WIDTH.1'])
        dfDodec['PLATEWIDTH'] = dfDodec['FULL STRAP'].astype(str) + " | " + dfDodec['HALF STRAP'].astype(str)
        dfDodec = dfDodec.assign(PLATEWIDTH=dfDodec['PLATEWIDTH'].str.strip().str.split("|")).explode('PLATEWIDTH').reset_index(drop=True)
        dfDodec['PLATEWIDTH'] = dfDodec['PLATEWIDTH'].str.strip()
        dfDodec.drop(['HALF STRAP', 'FULL STRAP', 'DRAWING', 'REV', 'MAIN NUMBER', 'ITEM', 'SHEET', 'WIDTH', 'LENGTH', 'QTY', 'ASSY.', 'PART DESCRIPTION', 'WIDTH.1', 'STRUCTURES'], axis=1, inplace=True)
        dfDodec.loc[dfDodec['PLATEWIDTH'].str.contains("48", na=False, case=False), 'PART NUMBER'] = "OPTIONAL"
        dfDodec.loc[dfDodec['PLATEWIDTH'].str.contains("48", na=False, case=False), 'TOTAL'] = dfDodec['TOTAL'].astype(int) * 2
        dfDodec.rename(columns={'PLATEWIDTH': 'WIDTH', 'LENGTH.1': 'LENGTH', 'TOTAL': 'QUANTITY', 'MATERIAL DESCRIPTION': 'THICKNESS'}, inplace=True)
        dfDodec['LENGTH'] = np.ceil(dfDodec['LENGTH']) + 5
        dfDodec['THICKNESS'] = dfDodec['THICKNESS'].apply(lambda x: re.findall(r'\d+/\d+', x)[0] if re.findall(r'\d+/\d+', x) else x)
        dfDodec.to_excel(f"{output_directory}//{projectName} Dodec Plates.xlsx", sheet_name="Sheet 1")

def process_clamp_plates(df, output_directory, projectName):
    dfClampPl = df[df['PART NUMBER'].str.contains("CPS*", na=False, case=False)].copy(deep=True)
    if not dfClampPl.empty:
        dfClampPl['LENGTH.1'] += dfClampPl['PART NUMBER'].str[-2:].astype(int) / 16
        dfClampPl = dfClampPl.assign(STRUCTURES=dfClampPl['STRUCTURES'].astype(str).str.strip().str.split("|")).explode('STRUCTURES').reset_index(drop=True)
        dfClampPl['STRUCTURES'] = dfClampPl['STRUCTURES'].str.strip()
        dfClampPl = dfClampPl.loc[dfClampPl.index.repeat(dfClampPl['QTY'])].reset_index(drop=True)
        dfClampPl['QTY'] = 1
        dfClampPl['LENGTH.1'] = dfClampPl['LENGTH.1'].apply(lambda x: round(x, 3) * 1000)
        dfClampPl['LENGTH.1'] = dfClampPl['LENGTH.1'].apply(lambda x:(x+125) if x<240000 else x)
        dfClampPl.sort_values('PART NUMBER', inplace=True)
        dfClampPl.drop(['REV', 'WEIGHT', 'SHEET', 'WIDTH', 'WIDTH.1', 'ASSY.', 'TOTAL', 'GRADE'], axis=1, inplace=True)
        dfClampPl.to_excel(f"{output_directory}//{projectName} Clamp Plates.xlsx", sheet_name="Sheet 1")
        # ... nesting logic for clamp plates
    else:
        print("No clamp plates found in BOM")

def generate_galv_bol(df, output_directory, projectName):
    dfGalvBOL = df[~df['PART DESCRIPTION'].str.contains("nut*|bolt*|washer*|stainless*|aluminum*|durometer*", na=False, case=False)].copy(deep=True)
    dfGalvBOL = dfGalvBOL.assign(STRUCTURES=dfGalvBOL['STRUCTURES'].astype(str).str.strip().str.split("|")).explode('STRUCTURES').reset_index(drop=True)
    dfGalvBOL['STRUCTURES'] = dfGalvBOL['STRUCTURES'].str.strip()
    dfGalvBOL.drop(['ASSY.', 'TOTAL'], axis=1, inplace=True)
    dfGalvBOL.dropna(subset=['PART NUMBER'], inplace=True)
    
    # ... complex logic for galvanizer bill of lading
    
    writerGalvBOL = pd.ExcelWriter(f"{output_directory}//{projectName} Galv BOL.xlsx")
    # ... more logic
    writerGalvBOL.close()

def generate_shipping_ticket(df, output_directory, projectName, dfFieldBolts):
    dfShipTicket = df[~df['PART DESCRIPTION'].str.contains("nut*|bolt*|washer*", na=False, case=False)].copy(deep=True)
    dfShipTicket = dfShipTicket.assign(STRUCTURES=dfShipTicket['STRUCTURES'].astype(str).str.strip().str.split("|")).explode('STRUCTURES').reset_index(drop=True)
    dfShipTicket['STRUCTURES'] = dfShipTicket['STRUCTURES'].str.strip()
    dfShipTicket.drop(['ASSY.', 'TOTAL'], axis=1, inplace=True)
    dfShipTicket.dropna(subset=['PART NUMBER'], inplace=True)

    # ... complex logic for shipping ticket
    
    writerShipTicket = pd.ExcelWriter(f"{output_directory}//{projectName} Shipping Ticket.xlsx")
    if dfFieldBolts is not None:
        # ... more logic
        pass
    writerShipTicket.close()

def main():
    """Main function to run the application."""
    paths = run_gui()
    if paths:
        df, projectName = read_and_prepare_bom(paths['excel_file'], paths['shape_database'])
        
        with pd.ExcelWriter(f"{paths['output_directory']}//{projectName} Anglematic Cut Ticket Data.xlsx") as writerCutTicket:
            angle_sum = process_angles(df.copy(), writerCutTicket, projectName)
            flat_bar_sum = process_flat_bars(df.copy(), writerCutTicket, projectName)

        if angle_sum is not None and flat_bar_sum is not None:
            dfAnglematicNested = pd.concat([angle_sum, flat_bar_sum])
            dfAnglematicNested.to_excel(f"{paths['output_directory']}//{projectName} Anglematic Order Nested.xlsx", sheet_name="Sheet 1")
        elif angle_sum is not None:
            angle_sum.to_excel(f"{paths['output_directory']}//{projectName} Anglematic Order Nested.xlsx", sheet_name="Sheet 1")
        elif flat_bar_sum is not None:
            flat_bar_sum.to_excel(f"{paths['output_directory']}//{projectName} Anglematic Order Nested.xlsx", sheet_name="Sheet 1")

        process_misc_material(df.copy(), paths['output_directory'], projectName)
        dfFieldBolts = process_nuts_and_bolts(df.copy(), paths['output_directory'], projectName)
        process_dodec_plates(df.copy(), paths['output_directory'], projectName)
        process_clamp_plates(df.copy(), paths['output_directory'], projectName)
        generate_galv_bol(df.copy(), paths['output_directory'], projectName)
        generate_shipping_ticket(df.copy(), paths['output_directory'], projectName, dfFieldBolts)

if __name__ == "__main__":
    main()
