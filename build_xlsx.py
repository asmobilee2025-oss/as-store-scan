#!/usr/bin/env python3
import json, collections
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

SRC = "/home/claude/as-store-scan/accessories.json"
OUT = "/home/claude/as-store-scan/AS-Store-Accessories.xlsx"

with open(SRC, encoding="utf-8") as f:
    nodes = json.load(f)

def price_str(n):
    mn = float(n["priceRangeV2"]["minVariantPrice"]["amount"])
    mx = float(n["priceRangeV2"]["maxVariantPrice"]["amount"])
    return (f"{mn:g}" if abs(mn-mx) < 1e-9 else f"{mn:g}-{mx:g}"), mn

rows = []
for n in nodes:
    ps, mn = price_str(n)
    stock = n.get("totalInventory") or 0
    val = round(mn * max(stock, 0), 2)
    t = n.get("productType") or "غير مصنّف"
    rows.append({
        "title": n.get("title","").strip(),
        "type": t,
        "vendor": (n.get("vendor") or "").strip(),
        "price": ps,
        "stock": stock,
        "value": val,
    })
rows.sort(key=lambda r: r["value"], reverse=True)

wb = openpyxl.Workbook()

# ---- styling helpers ----
HEAD_FILL = PatternFill("solid", fgColor="1F2A44")
HEAD_FONT = Font(bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(bold=True, size=14, color="1F2A44")
thin = Side(style="thin", color="D9DEE8")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
CENTER = Alignment(horizontal="center", vertical="center")
RIGHT = Alignment(horizontal="right", vertical="center")
LEFT = Alignment(horizontal="left", vertical="center")

# ================= Sheet 1: Products =================
ws = wb.active
ws.title = "الإكسسوارات"
ws.sheet_view.rightToLeft = True
headers = ["المنتج / Product", "النوع / Type", "العلامة / Vendor",
           "السعر (JOD)", "المخزون (قطعة)", "قيمة المخزون (JOD)"]
ws.append(headers)
for c in range(1, len(headers)+1):
    cell = ws.cell(row=1, column=c)
    cell.fill = HEAD_FILL; cell.font = HEAD_FONT; cell.alignment = CENTER; cell.border = BORDER

for r in rows:
    ws.append([r["title"], r["type"], r["vendor"], r["price"], r["stock"], r["value"]])

last = ws.max_row
# totals row
ws.append(["الإجمالي / TOTAL", "", "", "",
           f"=SUM(E2:E{last})", f"=SUM(F2:F{last})"])
tr = ws.max_row
for c in range(1, 7):
    cell = ws.cell(row=tr, column=c)
    cell.font = Font(bold=True, color="1F2A44")
    cell.fill = PatternFill("solid", fgColor="EEF1F6")
    cell.border = BORDER

# formatting body
for row in ws.iter_rows(min_row=2, max_row=tr, min_col=1, max_col=6):
    for cell in row:
        cell.border = BORDER
        col = cell.column
        if col == 1:
            cell.alignment = LEFT
        elif col in (2,3):
            cell.alignment = CENTER
        else:
            cell.alignment = RIGHT
        if col == 6:
            cell.number_format = "#,##0.00"
        if col == 5:
            cell.number_format = "#,##0"

widths = [46, 16, 12, 12, 14, 18]
for i, w in enumerate(widths, start=1):
    ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
ws.freeze_panes = "A2"
ws.row_dimensions[1].height = 30

# ================= Sheet 2: Summary by type =================
ws2 = wb.create_sheet("ملخّص حسب الفئة")
ws2.sheet_view.rightToLeft = True
agg = collections.OrderedDict()
for r in rows:
    a = agg.setdefault(r["type"], {"count":0,"units":0,"value":0.0})
    a["count"] += 1
    a["units"] += max(r["stock"],0)
    a["value"] += r["value"]
summary = sorted(agg.items(), key=lambda kv: kv[1]["value"], reverse=True)

h2 = ["الفئة / Type", "عدد المنتجات", "عدد القطع", "قيمة المخزون (JOD)"]
ws2.append(h2)
for c in range(1, len(h2)+1):
    cell = ws2.cell(row=1, column=c)
    cell.fill = HEAD_FILL; cell.font = HEAD_FONT; cell.alignment = CENTER; cell.border = BORDER
for t, a in summary:
    ws2.append([t, a["count"], a["units"], round(a["value"],2)])
last2 = ws2.max_row
ws2.append(["الإجمالي / TOTAL",
            f"=SUM(B2:B{last2})", f"=SUM(C2:C{last2})", f"=SUM(D2:D{last2})"])
tr2 = ws2.max_row
for row in ws2.iter_rows(min_row=2, max_row=tr2, min_col=1, max_col=4):
    for cell in row:
        cell.border = BORDER
        if cell.column == 1: cell.alignment = LEFT
        elif cell.column == 4:
            cell.alignment = RIGHT; cell.number_format = "#,##0.00"
        else:
            cell.alignment = RIGHT; cell.number_format = "#,##0"
for c in range(1,5):
    cell = ws2.cell(row=tr2, column=c)
    cell.font = Font(bold=True, color="1F2A44")
    cell.fill = PatternFill("solid", fgColor="EEF1F6")
for i, w in enumerate([22, 14, 12, 18], start=1):
    ws2.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
ws2.freeze_panes = "A2"
ws2.row_dimensions[1].height = 30

wb.save(OUT)
print("WROTE", OUT)
print("products", len(rows))
print("total_units", sum(max(r['stock'],0) for r in rows))
print("total_value", round(sum(r['value'] for r in rows),2))
