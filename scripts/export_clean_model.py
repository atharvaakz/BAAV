"""Clean copy of the model for submission: numbers, formulas and charts only (no guide sheets, notes or explanatory text)."""
import pathlib, re
from openpyxl import load_workbook

ROOT = pathlib.Path(__file__).resolve().parents[1]
SRC = ROOT / "models/excel/BAV_RealEstate_Model.xlsx"
OUT = ROOT / "models/excel/BAAV_Group27_DLF_Godrej_Phoenix.xlsx"
wb = load_workbook(SRC)

for name in ["Start_Here", "Index", "Concept_Map", "Literature"]:
    if name in wb.sheetnames:
        del wb[name]


def is_val(v):
    return isinstance(v, (int, float)) or (isinstance(v, str) and v.startswith("="))


for ws in wb.worksheets:
    # title: short; subtitle line removed
    t = ws["A1"].value
    if isinstance(t, str):
        t = re.split(r"\s+[—–-]\s+|: ", t)[0].strip()
        ws["A1"].value = t[:60]
    if isinstance(ws["A2"].value, str) and not ws["A2"].value.startswith("="):
        ws["A2"].value = None
    for row in ws.iter_rows():
        row_has_val = any(is_val(c.value) for c in row)
        for c in row:
            v = c.value
            if not isinstance(v, str) or v.startswith("="):
                continue
            italic = bool(c.font and c.font.i)
            if italic or (len(v) > 70 and not row_has_val) or len(v) > 140 or (c.column > 1 and len(v) > 45) or v.rstrip().endswith("?"):
                c.value = None
                continue
            v2 = re.sub(r"\s*\((?:input[^)]*|inputs)\)", "", v)
            v2 = re.sub(r",?\s*input\)", ")", v2).replace("  ", " ").strip()
            if v2 != v:
                c.value = v2

if "Dashboard" in wb.sheetnames:
    db = wb["Dashboard"]
    for r in range(4, 12):
        db.cell(r, 6).value = None
    wb.move_sheet("Dashboard", offset=-wb.sheetnames.index("Dashboard"))
    wb.active = 0
wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print("saved", OUT, len(wb.sheetnames), "sheets")
