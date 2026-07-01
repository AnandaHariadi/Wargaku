import openpyxl
import json
import sys
sys.stdout.reconfigure(encoding='utf-8')

# Load PD reference
with open("pd_reference.json", "r", encoding="utf-8") as f:
    pd_ref = json.load(f)

print("=" * 80)
print("COMPLETE PD REFERENCE LIST (Kec. format)")
print("=" * 80)
for i, v in enumerate(pd_ref["kecamatan"], 1):
    print(f"  {i:3d}. '{v}'")

print("\n" + "=" * 80)
print("COMPLETE PD REFERENCE LIST (Dinas/Badan/Lembaga)")
print("=" * 80)
for i, v in enumerate(pd_ref["dinas_badan"], 1):
    print(f"  {i:3d}. '{v}'")

# Now read mediacenter in detail - understand full structure
print("\n" + "=" * 80)
print("MEDIACENTER FULL STRUCTURE ANALYSIS")
print("=" * 80)

wb_mc = openpyxl.load_workbook(r"mediacenter.instansi 2026.xlsx", data_only=True)
ws = wb_mc[wb_mc.sheetnames[0]]

print(f"Sheet: '{wb_mc.sheetnames[0]}', Rows: {ws.max_row}, Cols: {ws.max_column}")

# Print ALL rows with col1 values to understand the structure
print("\nAll Col1 values (first 50 rows):")
for r in range(1, min(51, ws.max_row + 1)):
    c1 = ws.cell(row=r, column=1).value
    c2 = ws.cell(row=r, column=2).value
    c3 = ws.cell(row=r, column=3).value
    c4 = ws.cell(row=r, column=4).value
    c1s = repr(c1) if c1 else ""
    c2s = repr(c2)[:30] if c2 else ""
    c3s = repr(c3)[:30] if c3 else ""
    c4s = repr(c4)[:50] if c4 else ""
    print(f"  Row {r:4d}: C1={c1s:55s} C2={c2s:30s} C3={c3s:30s} C4={c4s}")

# Count all unique col1 values and their row counts
print("\n\nAll unique Col1 values with counts:")
col1_counts = {}
for r in range(1, ws.max_row + 1):
    v = ws.cell(row=r, column=1).value
    if v and isinstance(v, str) and v.strip():
        key = v.strip()
        if key not in col1_counts:
            col1_counts[key] = []
        col1_counts[key].append(r)

for name in sorted(col1_counts.keys()):
    rows = col1_counts[name]
    in_pd = "OK" if name in pd_ref["all"] else "MISMATCH"
    print(f"  [{in_pd:8s}] '{name}' -> {len(rows)} rows (first: {rows[0]})")

wb_mc.close()
