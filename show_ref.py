import json
import sys
sys.stdout.reconfigure(encoding='utf-8')

with open("pd_reference.json", "r", encoding="utf-8") as f:
    pd_ref = json.load(f)

print("DINAS/BADAN/LEMBAGA in PD reference:")
for i, v in enumerate(pd_ref["dinas_badan"], 1):
    print(f"  {i:3d}. '{v}'")

print(f"\nKEC. in PD reference ({len(pd_ref['kecamatan'])} entries):")
for i, v in enumerate(pd_ref["kecamatan"], 1):
    print(f"  {i:3d}. '{v}'")
