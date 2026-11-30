"""
Update data/PO_Map.csv after new rows are added to SEWING_REPORT.xlsx.

- Existing mappings are kept unchanged (so masked POs stay stable across refreshes).
- Any new real PO (10 digits starting 45) gets a new random masked number (470...),
  unique and not reversible. Then refresh the Power BI report.

Run:  python update_po_map.py            (from the 'source' folder)
Needs: pip install openpyxl

KEEP PO_Map.csv PRIVATE - it is the key between real and masked PO numbers.
"""
import csv, os, random, re
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(HERE, "..", "data")
XLSX = os.path.join(DATA, "SEWING_REPORT.xlsx")
MAP = os.path.join(DATA, "PO_Map.csv")

def real_pos(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    found = set()
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            for v in row:
                if v is None:
                    continue
                s = str(int(v)) if isinstance(v, float) and v.is_integer() else str(v)
                found.update(re.findall(r"(?<!\d)45\d{8}(?!\d)", s))
    return found

existing = {}
if os.path.exists(MAP):
    with open(MAP, newline="") as f:
        existing = {r["RealPO"]: r["MaskedPO"] for r in csv.DictReader(f)}

new = sorted(real_pos(XLSX) - set(existing))
rng = random.SystemRandom()
used = set(existing.values())
cur = max([int(x) for x in used] or [4700000000 + rng.randint(1000000, 9000000)])
for po in new:
    cur += rng.randint(1, 120)
    while str(cur) in used:
        cur += 1
    existing[po] = str(cur)
    used.add(str(cur))

with open(MAP, "w", newline="") as f:
    w = csv.writer(f)
    w.writerow(["RealPO", "MaskedPO"])
    for real in sorted(existing):
        w.writerow([real, existing[real]])

print(f"{len(new)} new PO(s) added; {len(existing)} mapped in total -> {MAP}")
