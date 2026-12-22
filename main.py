import pandas as pd
import glob
import openpyxl
from pathlib import Path

invoice_dir = Path(__file__).parent / 'invoices'

FILEPATHS = glob.glob(f"{invoice_dir}/*.xlsx")
print(FILEPATHS)

for filepath in FILEPATHS:
    df = pd.read_excel(filepath, sheet_name='Sheet 1')
    print(df)