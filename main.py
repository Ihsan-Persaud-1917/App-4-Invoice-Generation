import pandas as pd
import glob
import openpyxl
from fpdf import FPDF

from pathlib import Path

invoices_dir = Path(__file__).parent / 'invoices'
excel_dir = invoices_dir / 'Excel'
pdf_dir = invoices_dir / 'PDFs'
FILEPATHS = glob.glob(f"{excel_dir}/*.xlsx")

print(FILEPATHS)

for filepath in FILEPATHS:
    df = pd.read_excel(filepath, sheet_name='Sheet 1')
    
    pdf = FPDF(orientation='portrait', unit='mm', format='A4')
    pdf.add_page()
    pdf.set_font(family='Times', style='B', size=16)
    
    filename = Path(filepath).stem
    invoice_name, invoice_date = filename.split('-')[0], filename.split('-')[1]
    
    pdf.set_font(family='Times', style='B', size=16)
    pdf.cell(w=50, h=12, txt=f"Invoice nr.{invoice_name}", align='L', border=0, ln=1)
    
    pdf.set_font(family='Times', style='I', size=12)
    pdf.cell(w=50, h=12, txt=f"Date: {invoice_date}", align='L', border=0, ln=1)
    
    
    
    pdf.output(pdf_dir / f"{invoice_name}.pdf")
    
    