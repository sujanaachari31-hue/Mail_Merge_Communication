import os
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
CONFIG_FILE = PROJECT_ROOT / "MailMerge_Docs" / "Config" / "Config.xlsx"
INPUT_FOLDER = PROJECT_ROOT / "MailMerge_Docs" / "Inputs" 
SHEET_NAME = "inputs"

COL_A = 'Business'
COL_B = 'Communication'
COL_C = 'File Name'
COL_E = 'Sharepoint Link'
COL_F = 'Output Path'

print(CONFIG_FILE)


def generate_files_to_process(business:str ,communication:str):
    #config = pd.read_excel(r"C:\Users\sujanm\Documents\MailMerge\MailMerge_Docs\Config\Config.xlsx", sheet_name="inputs")
    config = pd.read_excel(CONFIG_FILE, SHEET_NAME)
    config.columns = (config.columns.astype(str)
                    .str.strip())
    
    config[COL_A] = config[COL_A].ffill()
    config[COL_F] = config[COL_F].ffill()
    config = config[[COL_A,COL_B,COL_C,COL_E,COL_F]].ffill()
    nested = {}

    for (biz,comm),group in config.groupby([COL_A,COL_B]):
        files = group[[COL_C,COL_E,COL_F]].to_dict(orient='records')
        nested.setdefault(biz,{})[comm] = files

    for daata in nested[business][communication]:
        filepath  = os.path.join(INPUT_FOLDER,business,daata[COL_C])
        print("Files:", filepath, "Link:", daata[COL_E], "O/P:",daata[COL_F])

    return nested[business][communication]

def opgenerate_files_to_process(comm_value:str):

    wb = load_workbook(CONFIG_FILE)
    ws = wb.active

    data = []

    for row in ws.iter_rows(min_row=2,values_only=False):
        business = row[0].value
        communication = row[1].value
        file_name = row[2].value
        input_source = row[3].value
        sharepoint_display = row[4].value
        sharepoint_link = row[4].hyperlink.target if row[4].hyperlink else None
        outputpath = row[5].value


        data.append({
            "business":business,
            "communication":communication,
            "file_name":file_name,
            "input_source":input_source,
            "sharepoint_display":sharepoint_display,
            "sharepoint_link": sharepoint_link,
            "output_path": outputpath
        })

    df = pd.DataFrame(data)
    df["communication"].fillna(method="ffill",inplace = True)
        
    filtered = df[df["communication"] == comm_value].copy()

    return filtered[["file_name","sharepoint_link","sharepoint_display"]]