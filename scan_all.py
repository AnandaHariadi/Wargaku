import openpyxl
import sys
sys.stdout.reconfigure(encoding='utf-8')

# Read Sheet 1 of 550 file
wb = openpyxl.load_workbook(r"550_Pengelolaan-Informasi-dan-Komunikasi-Publik (Juni 2026).xlsx", data_only=True)
print(f"ALL SHEETS: {wb.sheetnames}")

# Sheet 1 (first sheet)
ws1 = wb[wb.sheetnames[0]]
print(f"\nSHEET 1: '{wb.sheetnames[0]}' -> rows={ws1.max_row}, cols={ws1.max_column}")

# Print headers
print("\nHEADERS (row 1-3):")
for r in range(1, 4):
    for c in range(1, min(ws1.max_column+1, 25)):
        val = ws1.cell(row=r, column=c).value
        if val:
            print(f"  [{r},{c}] = {repr(val)[:80]}")

# Find the PD/Instansi column in Sheet 1
print("\n\nSearching for PD/Instansi column in Sheet 1...")
pd_col = None
pd_start_row = None
for r in range(1, 6):
    for c in range(1, min(ws1.max_column+1, 30)):
        val = ws1.cell(row=r, column=c).value
        if val and isinstance(val, str):
            low = val.strip().lower()
            if "perangkat" in low or low == "pd" or "instansi" in low or "opd" in low:
                print(f"  Found: [{r},{c}] = '{val}'")
                pd_col = c
                pd_start_row = r

# Read all unique PD values from Sheet 1
if pd_col:
    print(f"\nReading PD values from col {pd_col}, starting row {pd_start_row+1}:")
    pd_vals = []
    for r in range(pd_start_row+1, ws1.max_row+1):
        val = ws1.cell(row=r, column=pd_col).value
        if val and isinstance(val, str) and val.strip():
            pd_vals.append(val.strip())
    
    unique_pd = sorted(set(pd_vals))
    print(f"Total values: {len(pd_vals)}, Unique: {len(unique_pd)}")
    for i, v in enumerate(unique_pd, 1):
        print(f"  {i:3d}. '{v}'")

# Also check Sheet 550 PILIHAN PD list for comparison
print("\n\n" + "="*80)
print("SHEET 550 PILIHAN - PD list for comparison:")
ws_pilihan = None
for name in wb.sheetnames:
    if "PILIHAN" in name.upper():
        ws_pilihan = wb[name]
        break

if ws_pilihan:
    # Find PD column
    for c in range(1, ws_pilihan.max_column+1):
        vals = []
        for r in range(1, min(ws_pilihan.max_row+1, 200)):
            v = ws_pilihan.cell(row=r, column=c).value
            if v and isinstance(v, str) and ("Dinas" in v or "Badan" in v or "Kec." in v):
                vals.append(v.strip())
        if vals:
            all_vals = []
            for r in range(1, ws_pilihan.max_row+1):
                v = ws_pilihan.cell(row=r, column=c).value
                if v and isinstance(v, str) and v.strip() and len(v.strip()) > 3:
                    all_vals.append(v.strip())
            unique_pilihan = sorted(set(all_vals))
            print(f"Column {c}: {len(unique_pilihan)} unique PD values")
            for i, v in enumerate(unique_pilihan, 1):
                print(f"  {i:3d}. '{v}'")
            break

wb.close()

# Now read mediacenter current state
print("\n\n" + "="*80)
print("CURRENT MEDIACENTER INSTANSI (after previous cleaning):")
wb_mc = openpyxl.load_workbook(r"mediacenter.instansi 2026.xlsx", data_only=True)
ws_mc = wb_mc[wb_mc.sheetnames[0]]
print(f"Sheet: '{wb_mc.sheetnames[0]}', rows={ws_mc.max_row}, cols={ws_mc.max_column}")

# Headers
print("\nHeaders:")
for c in range(1, min(ws_mc.max_column+1, 10)):
    v = ws_mc.cell(row=1, column=c).value
    print(f"  Col {c}: '{v}'")

# All unique instansi in col 1
mc_vals = {}
for r in range(2, ws_mc.max_row+1):
    v = ws_mc.cell(row=r, column=1).value
    if v and isinstance(v, str) and v.strip():
        key = v.strip()
        if key not in mc_vals:
            mc_vals[key] = 0
        mc_vals[key] += 1

print(f"\nUnique instansi: {len(mc_vals)}")
for name in sorted(mc_vals.keys()):
    print(f"  '{name}' ({mc_vals[name]}x)")

wb_mc.close()

# Read rumus monev
print("\n\n" + "="*80)
print("RUMUS MONEV - Instansi column:")
wb_rm = openpyxl.load_workbook(r"rumus monev apr-jun 26.xlsx", data_only=True)
ws_rm = wb_rm[wb_rm.sheetnames[0]]
print(f"Sheet: '{wb_rm.sheetnames[0]}', rows={ws_rm.max_row}, cols={ws_rm.max_column}")

# Col 12 = Instansi (from earlier analysis)
rm_vals = {}
for r in range(2, ws_rm.max_row+1):
    v = ws_rm.cell(row=r, column=12).value
    if v and isinstance(v, str) and v.strip():
        key = v.strip()
        if key not in rm_vals:
            rm_vals[key] = 0
        rm_vals[key] += 1

print(f"Unique instansi: {len(rm_vals)}")
for name in sorted(rm_vals.keys()):
    print(f"  '{name}' ({rm_vals[name]}x)")

wb_rm.close()
