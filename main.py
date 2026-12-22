import pandas as pd
import glob
import openpyxl
from fpdf import FPDF

from pathlib import Path

invoices_dir = Path(__file__).parent / 'invoices'
excel_dir = invoices_dir / 'Excel'
pdf_dir = invoices_dir / 'PDFs'
image_dir = Path(__file__).parent / 'images'

FILEPATHS = glob.glob(f"{excel_dir}/*.xlsx")

    
print(FILEPATHS)

for filepath in FILEPATHS:
    df = pd.read_excel(filepath, sheet_name='Sheet 1')
    
    pdf = FPDF(orientation='portrait', unit='mm', format='A4')
    pdf.add_page()
    
    filename = Path(filepath).stem
    invoice_name, invoice_date = filename.split('-')[0], filename.split('-')[1]
    
    pdf.set_font(family='Times', style='B', size=16)
    pdf.cell(w=50, h=16, txt=f"Invoice nr.{invoice_name}", align='L', border=0, ln=1)
    
    pdf.set_font(family='Times', style='I', size=12)
    pdf.cell(w=50, h=12, txt=f"Date: {invoice_date}", align='L', border=0, ln=1)
    
    columns = df.columns
    columns = [item.replace("_", " ").title() for item in columns]
    pdf.set_font(family='Times', style='B', size=12)
    pdf.cell(w=30, h=12, txt=columns[0], align='C', border=1, ln=0)
    pdf.cell(w=55, h=12, txt=columns[1], align='C', border=1, ln=0)
    pdf.cell(w=40, h=12, txt=columns[2], align='C', border=1, ln=0)
    pdf.cell(w=35, h=12, txt=columns[3], align='C', border=1, ln=0)   
    pdf.cell(w=30, h=12, txt=columns[4], align='C', border=1, ln=1)

    total_price = 0
    excel_data = df.iterrows()
    pdf.set_font(family='Times', size=12)
    for index, row in excel_data:
        pdf.cell(w=30, h=12, txt=f"{row['product_id']}", align='C', border=1, ln=0)
        pdf.cell(w=55, h=12, txt=f"{row['product_name']}", align='C', border=1, ln=0)
        pdf.cell(w=40, h=12, txt=f"{row['amount_purchased']}", align='C', border=1, ln=0)
        pdf.cell(w=35, h=12, txt=f"{row['price_per_unit']}", align='C', border=1, ln=0)   
        pdf.cell(w=30, h=12, txt=f"{row['total_price']}", align='C', border=1, ln=1)
        
        total_price = total_price + row['total_price']

    pdf.cell(w=30, h=12, txt='', align='C', border=1, ln=0)
    pdf.cell(w=55, h=12, txt='', align='C', border=1, ln=0)
    pdf.cell(w=40, h=12, txt='', align='C', border=1, ln=0)
    pdf.cell(w=35, h=12, txt='', align='C', border=1, ln=0)   
    pdf.cell(w=30, h=12, txt=f"{total_price}", align='C', border=1, ln=1)
    
    pdf.cell(w=33.2, h=12, txt='The total price is: $', align='L', border=0, ln=0)
    pdf.set_font(family='Times', style='B', size=12)
    pdf.cell(w=30, h=12, txt=f"{total_price}", align='L', border=0, ln=1)    
    pdf.cell(w=30, h=12, txt=f"Too Accurate!?", align='L', border=0, ln=1)
    pdf.set_font(family='Times', size=12)
    
    pdf.image(f"{image_dir}/Too_Accurate.png")
    
    pdf.output(pdf_dir / f"{invoice_name}.pdf")