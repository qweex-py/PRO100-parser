import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

INPUT_CSV = "list of details.csv"
OUTPUT_XLSX = "raskroy.xlsx"

THICKNESS_KEEP = 16
EDGE_MAP = {"=": 2.0, "—": 0.4, " ": 0.0, "": 0.0}


rows = []
with open(INPUT_CSV, encoding="cp1251") as f:
    for line in f:
        line = line.strip()
        if not line:
            continue
        parts = [p.strip().strip('"') for p in line.split(";")]
        if len(parts) < 8:
            continue
        try:
            width  = float(parts[1])
            edge_w = parts[2]
            length = float(parts[3])
            edge_l = parts[4]
            thick  = float(parts[5])
            qty    = int(float(parts[6]))
        except (ValueError, IndexError):
            continue
        if thick != THICKNESS_KEEP:
            continue
        rows.append({
            "длина":  length,
            "ширина": width,
            "Кол-во": qty,
            "L1":     EDGE_MAP.get(edge_l, 0.0),
            "L2":     EDGE_MAP.get(edge_l, 0.0),
            "W1":     EDGE_MAP.get(edge_w, 0.0),
            "W2":     EDGE_MAP.get(edge_w, 0.0),
        })

df = pd.DataFrame(rows)
df = df.groupby(
    ["длина", "ширина", "L1", "L2", "W1", "W2"],
    as_index=False
)["Кол-во"].sum()

for col in ["L1", "L2", "W1", "W2"]:
    df[col] = df[col].replace(0.0, "")


wb = Workbook()
ws = wb.active
ws.title = "Раскрой"

bold = Font(bold=True)
center = Alignment(horizontal="center", vertical="center")
thin = Side(style="thin")
border = Border(left=thin, right=thin, top=thin, bottom=thin)


ws["A1"] = 'ООО"МЕТЕНАР"' # !Это шапка файла, заполняется вручную
ws["A1"].font = Font(bold=True, size=12)


ws["A2"] = "№"
ws["B2"] = "длина"
ws["C2"] = "ширина"
ws["D2"] = "Кол-во"
ws["E2"] = "кромка L"
ws["G2"] = "кромка W"
ws["I2"] = "Размер листа"
ws["J2"] = "Паз, угол, склейка"
ws["K2"] = "список1"
ws["L2"] = "список2"
ws["M2"] = "доп.информация"

ws.merge_cells("E2:F2")
ws.merge_cells("G2:H2")


ws["E3"] = "L1"
ws["F3"] = "L2"
ws["G3"] = "W1"
ws["H3"] = "W2"

for row in ws["A2:M3"]:
    for cell in row:
        cell.font = bold
        cell.alignment = center
        cell.border = border


start_row = 4
for i, row in df.iterrows():
    r = start_row + i
    ws.cell(row=r, column=1, value=i + 1)
    ws.cell(row=r, column=2, value=row["длина"])
    ws.cell(row=r, column=3, value=row["ширина"])
    ws.cell(row=r, column=4, value=row["Кол-во"])
    ws.cell(row=r, column=5, value=row["L1"])
    ws.cell(row=r, column=6, value=row["L2"])
    ws.cell(row=r, column=7, value=row["W1"])
    ws.cell(row=r, column=8, value=row["W2"])
    for c in range(1, 9):
        ws.cell(row=r, column=c).border = border
        ws.cell(row=r, column=c).alignment = center

for col in range(1, 14):
    ws.column_dimensions[get_column_letter(col)].width = 14

wb.save(OUTPUT_XLSX)
print(f"Готово: {len(df)} строк → {OUTPUT_XLSX}")