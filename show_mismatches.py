import openpyxl
import json
import sys
sys.stdout.reconfigure(encoding='utf-8')

with open("pd_reference.json", "r", encoding="utf-8") as f:
    pd_ref = json.load(f)

wb_mc = openpyxl.load_workbook(r"mediacenter.instansi 2026.xlsx", data_only=True)
ws = wb_mc[wb_mc.sheetnames[0]]

# Get all unique col1 values
col1_values = {}
for r in range(1, ws.max_row + 1):
    v = ws.cell(row=r, column=1).value
    if v and isinstance(v, str) and v.strip():
        key = v.strip()
        if key not in col1_values:
            col1_values[key] = []
        col1_values[key].append(r)

# Only show non-Kelurahan, non-Kecamatan entries (the Dinas/Badan ones)
print("DINAS/BADAN/OTHER entries in mediacenter:")
for name in sorted(col1_values.keys()):
    if not name.startswith("Kelurahan") and not name.startswith("Kecamatan"):
        rows = col1_values[name]
        in_pd = "OK" if name in pd_ref["all"] else "MISMATCH"
        print(f"  [{in_pd:8s}] '{name}' -> {len(rows)} row(s), at row(s): {rows[:5]}")

print("\nKECAMATAN entries in mediacenter:")
for name in sorted(col1_values.keys()):
    if name.startswith("Kecamatan"):
        rows = col1_values[name]
        in_pd = "OK" if name in pd_ref["all"] else "MISMATCH"
        # Check if "Kec. X" version exists
        kec_name = name.replace("Kecamatan ", "Kec. ")
        kec_match = "Kec. version exists" if kec_name in pd_ref["all"] else "NO Kec. match"
        print(f"  [{in_pd:8s}] '{name}' -> '{kec_name}' [{kec_match}]")

wb_mc.close()
