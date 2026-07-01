import openpyxl
import json
import sys
sys.stdout.reconfigure(encoding='utf-8')

# 1. Read reference PD list from Sheet 550
print("=" * 80)
print("STEP 1: EXTRACTING PD REFERENCE LIST FROM SHEET 550")
print("=" * 80)

wb550 = openpyxl.load_workbook(r"550_Pengelolaan-Informasi-dan-Komunikasi-Publik (Juni 2026).xlsx", data_only=True)
print(f"Sheet names: {wb550.sheetnames}")

# Find Sheet 550 PILIHAN
target_sheet = None
for name in wb550.sheetnames:
    if "PILIHAN" in name.upper():
        target_sheet = name
        break

print(f"Target sheet: '{target_sheet}'")
ws = wb550[target_sheet]

# Find PD column
pd_col = None
pd_header_row = None
for row in ws.iter_rows(min_row=1, max_row=5):
    for cell in row:
        if cell.value and isinstance(cell.value, str):
            val = cell.value.strip().upper()
            if val == "PD" or "PERANGKAT DAERAH" in val:
                pd_col = cell.column
                pd_header_row = cell.row
                print(f"Found PD header at row={pd_header_row}, col={pd_col}, value='{cell.value}'")
                break
    if pd_col:
        break

if not pd_col:
    # Scan columns for PD-like values
    for col_idx in range(1, ws.max_column + 1):
        values = []
        for row_idx in range(1, min(ws.max_row + 1, 300)):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val and isinstance(val, str):
                values.append(val.strip())
        has_dinas = any("Dinas" in v or "Badan" in v or "Kec." in v for v in values)
        if has_dinas:
            pd_col = col_idx
            pd_header_row = 0
            print(f"Found PD-like column at col={col_idx}")
            break

# Extract all PD values
pd_values = []
start_row = (pd_header_row + 1) if pd_header_row else 1
for row_idx in range(start_row, ws.max_row + 1):
    val = ws.cell(row=row_idx, column=pd_col).value
    if val and isinstance(val, str) and val.strip():
        cleaned = val.strip()
        # Skip partial/truncated values and headers
        if len(cleaned) > 3 and cleaned not in ("Nama", "PD"):
            pd_values.append(cleaned)

pd_unique = sorted(set(pd_values))

# Separate into categories
pd_kecamatan = [v for v in pd_unique if v.startswith("Kec.")]
pd_kelurahan = [v for v in pd_unique if v.startswith("Kelurahan")]
pd_dinas_badan = [v for v in pd_unique if not v.startswith("Kec.") and not v.startswith("Kelurahan")]

print(f"\nTotal unique PD values: {len(pd_unique)}")
print(f"  - Dinas/Badan/Lembaga: {len(pd_dinas_badan)}")
print(f"  - Kecamatan (Kec.): {len(pd_kecamatan)}")
print(f"  - Kelurahan: {len(pd_kelurahan)}")

print("\n--- DINAS/BADAN/LEMBAGA ---")
for i, v in enumerate(pd_dinas_badan, 1):
    print(f"  {i:3d}. '{v}'")

print("\n--- KECAMATAN (Kec.) ---")
for i, v in enumerate(pd_kecamatan, 1):
    print(f"  {i:3d}. '{v}'")

wb550.close()

# 2. Read mediacenter file
print("\n" + "=" * 80)
print("STEP 2: EXTRACTING INSTANSI DATA FROM MEDIACENTER")
print("=" * 80)

wb_mc = openpyxl.load_workbook(r"mediacenter.instansi 2026.xlsx", data_only=True)
print(f"Sheet names: {wb_mc.sheetnames}")

for sname in wb_mc.sheetnames:
    ws = wb_mc[sname]
    print(f"\nSheet '{sname}': rows={ws.max_row}, cols={ws.max_column}")
    
    # Print header row
    print("Headers:")
    for col_idx in range(1, min(ws.max_column + 1, 20)):
        val = ws.cell(row=1, column=col_idx).value
        if val:
            print(f"  Col {col_idx}: '{val}'")
    
    # Find instansi/nama column
    instansi_col = None
    for col_idx in range(1, ws.max_column + 1):
        val = ws.cell(row=1, column=col_idx).value
        if val and isinstance(val, str):
            low = val.lower()
            if "nama" in low or "instansi" in low or "perangkat" in low:
                instansi_col = col_idx
                print(f"\n  Instansi column found at col {col_idx}: '{val}'")
                break
    
    if not instansi_col:
        # Check if col 1 has instansi-like values
        for col_idx in range(1, min(4, ws.max_column + 1)):
            sample_vals = []
            for r in range(2, min(20, ws.max_row + 1)):
                v = ws.cell(row=r, column=col_idx).value
                if v and isinstance(v, str):
                    sample_vals.append(v)
            if any("Dinas" in v or "Badan" in v or "Kec" in v for v in sample_vals):
                instansi_col = col_idx
                print(f"\n  Instansi column detected at col {col_idx} (by content)")
                break
    
    if instansi_col:
        # Collect all instansi values with row numbers
        instansi_data = []
        for r in range(1, ws.max_row + 1):
            v = ws.cell(row=r, column=instansi_col).value
            if v and isinstance(v, str) and v.strip():
                instansi_data.append((r, v.strip()))
        
        unique_instansi = sorted(set(v for _, v in instansi_data))
        print(f"\n  Total rows with instansi: {len(instansi_data)}")
        print(f"  Unique instansi names: {len(unique_instansi)}")
        print("\n  ALL UNIQUE INSTANSI VALUES:")
        for i, v in enumerate(unique_instansi, 1):
            # Check if it matches PD list
            match = "OK" if v in pd_unique else "MISMATCH"
            print(f"    {i:3d}. [{match:8s}] '{v}'")
    
    # Also print a few sample rows to see full structure
    print("\n  Sample rows (first 3 data rows):")
    for r in range(2, min(5, ws.max_row + 1)):
        row_data = []
        for c in range(1, min(ws.max_column + 1, 10)):
            val = ws.cell(row=r, column=c).value
            if val is not None:
                s = str(val)
                if len(s) > 60:
                    s = s[:60] + "..."
                row_data.append(f"C{c}='{s}'")
        print(f"    Row {r}: {', '.join(row_data)}")

wb_mc.close()

# Save PD reference list to JSON for later use
with open("pd_reference.json", "w", encoding="utf-8") as f:
    json.dump({
        "all": pd_unique,
        "kecamatan": pd_kecamatan,
        "kelurahan": pd_kelurahan,
        "dinas_badan": pd_dinas_badan
    }, f, ensure_ascii=False, indent=2)

print("\n\nPD reference saved to pd_reference.json")
