import openpyxl
import sys
sys.stdout.reconfigure(encoding='utf-8')

print("Membaca sheet 'Dinas' dari ACUAN TERBARU.xlsx...")
wb = openpyxl.load_workbook('ACUAN TERBARU.xlsx', data_only=True)
ws = wb['Dinas']

for r in range(1, min(20, ws.max_row+1)):
    row_data = []
    for c in range(1, min(10, ws.max_column+1)):
        val = ws.cell(row=r, column=c).value
        if val is not None:
            row_data.append(f"[{c}]: {val}")
    if row_data:
        print(f"Row {r}: {' | '.join(row_data)}")

# Coba ambil semua data di kolom 1 atau kolom yang paling mungkin berisi nama dinas
print("\nSemua nilai di Kolom 2 (biasanya nama dinas):")
for r in range(1, ws.max_row+1):
    val = ws.cell(row=r, column=2).value
    if val and isinstance(val, str):
        print(f" - {val.strip()}")

wb.close()
