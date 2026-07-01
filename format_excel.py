import openpyxl
from openpyxl.styles import Alignment, Border, Side
from openpyxl.utils import get_column_letter
import sys
sys.stdout.reconfigure(encoding='utf-8')

def style_excel(file_path):
    print(f"Memformat {file_path} ...")
    wb = openpyxl.load_workbook(file_path)
    ws = wb[wb.sheetnames[0]]

    # Define styles
    thin_border = Border(
        left=Side(style='thin'), 
        right=Side(style='thin'), 
        top=Side(style='thin'), 
        bottom=Side(style='thin')
    )
    center_aligned_text = Alignment(horizontal='center', vertical='center', wrap_text=True)

    # Dictionary to keep track of max width for each column
    column_widths = {}

    # Iterate through all populated cells
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            # Only style cells that have values or are part of the table body
            if cell.value is not None or ws.cell(row=1, column=cell.column).value is not None:
                # Apply borders and alignment
                cell.border = thin_border
                cell.alignment = center_aligned_text

                # Calculate max width for autofitting
                if cell.value:
                    # Convert to string and split by newline to handle multiline text
                    lines = str(cell.value).split('\n')
                    max_len = max(len(str(line)) for line in lines)
                    
                    # For very long text (like 'Keluhan' or 'Topik'), cap the width so it doesn't get too wide
                    # Wrap text is already enabled above
                    if max_len > 40:
                        max_len = 40
                        
                    current_max = column_widths.get(cell.column_letter, 0)
                    if max_len > current_max:
                        column_widths[cell.column_letter] = max_len

    # Set the calculated widths to the columns
    for col_letter, width in column_widths.items():
        # Add a little padding to the width
        ws.column_dimensions[col_letter].width = width + 2

    wb.save(file_path)
    wb.close()
    print(f"✅ Selesai memformat: {file_path}")

# Apply to both files
style_excel("mediacenter.instansi 2026.xlsx")
style_excel("rumus monev apr-jun 26.xlsx")
print("\n🎉 SELURUH PROSES FORMATTING SELESAI!")
