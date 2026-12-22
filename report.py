import re
from collections import defaultdict
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter

src = load_workbook("transactions.xlsx", read_only=True)["Transactions"]
rows = list(src.iter_rows(min_row=2, values_only=True))

def short(s, n=180):
    s = re.sub(r"\s+", " ", s or "").strip()
    return s if len(s) <= n else s[:n].rsplit(" ", 1)[0] + "..."

data = []
for r in rows:
    date, body, item, typ, amt, limit, recur, vendor, desc, seen, att, srcs, url = r[:13]
    if amt is None:
        continue
    data.append([date or "", body or "", typ, amt, vendor or "", short(desc), limit or "", recur or "", url or ""])

wb = Workbook()

def add_table(ws, name, headers, rows, widths, money=(), wrap=(), linkcol=None):
    ws.append(headers)
    for r in rows:
        ws.append(r)
    end = f"{get_column_letter(len(headers))}{len(rows) + 1}"
    t = Table(displayName=name, ref=f"A1:{end}")
    t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(t)
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for c in money:
        for cell in ws[get_column_letter(c)][1:]:
            cell.number_format = '"$"#,##0'
    for c in wrap:
        for cell in ws[get_column_letter(c)][1:]:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    if linkcol:
        for cell in ws[get_column_letter(linkcol)][1:]:
            if cell.value:
                cell.hyperlink = cell.value
                cell.value = "Open"
                cell.font = Font(color="0563C1", underline="single")
    ws.freeze_panes = "A2"

ws = wb.active
ws.title = "Transactions"
add_table(ws, "Txns",
          ["Date", "Meeting", "Type", "Amount", "Vendor / payee", "What it's for", "Limit", "Recurring", "Link"],
          data, [12, 28, 18, 16, 28, 80, 18, 11, 8], money=[4], wrap=[6], linkcol=9)

by_type, by_vendor, by_meet = defaultdict(lambda: [0, 0.0]), defaultdict(lambda: [0, 0.0]), defaultdict(lambda: [0, 0.0])
for d in data:
    by_type[d[2]][0] += 1; by_type[d[2]][1] += d[3]
    if d[4]:
        by_vendor[d[4]][0] += 1; by_vendor[d[4]][1] += d[3]
    k = f"{d[0]} {d[1]}".strip()
    by_meet[k][0] += 1; by_meet[k][1] += d[3]

s = wb.create_sheet("Summary", 0)
s["A1"] = "Charlotte City Council: money found in agendas and attachments"
s["A1"].font = Font(bold=True, size=14)
s["A2"] = f"{len(data)} transactions. Totals add up mentions, so they overstate actual spending."
s["A2"].font = Font(italic=True)
s.append([])
start = 4
s.append(["Type", "Count", "Total $"])
for c in s[start]:
    c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="1F4E78")
for k, v in sorted(by_type.items(), key=lambda x: -x[1][1]):
    s.append([k, v[0], v[1]])
end = s.max_row
for cell in s[f"C{start+1}:C{end}"]:
    cell[0].number_format = '"$"#,##0'
s.column_dimensions["A"].width = 26; s.column_dimensions["B"].width = 10; s.column_dimensions["C"].width = 20
ch = BarChart(); ch.type = "bar"; ch.title = "Total $ by type"; ch.legend = None
ch.add_data(Reference(s, min_col=3, min_row=start, max_row=end), titles_from_data=True)
ch.set_categories(Reference(s, min_col=1, min_row=start + 1, max_row=end))
ch.height, ch.width = 8, 16
s.add_chart(ch, "E4")

top = sorted(data, key=lambda d: -d[3])[:15]
r0 = end + 3
s.cell(r0, 1, "15 largest amounts").font = Font(bold=True)
for i, d in enumerate(top, r0 + 1):
    s.cell(i, 1, d[4] or d[2]); s.cell(i, 2, d[0]); c = s.cell(i, 3, d[3]); c.number_format = '"$"#,##0'
    s.cell(i, 4, d[5][:90])
s.column_dimensions["D"].width = 90

add_table(wb.create_sheet("By Vendor"), "Vendors", ["Vendor", "Transactions", "Total $"],
          [[k, v[0], v[1]] for k, v in sorted(by_vendor.items(), key=lambda x: -x[1][1])], [45, 14, 18], money=[3])
add_table(wb.create_sheet("By Meeting"), "Meetings", ["Meeting", "Transactions", "Total $"],
          [[k, v[0], v[1]] for k, v in sorted(by_meet.items())], [50, 14, 18], money=[3])

wb.save("clean_report.xlsx")
print(len(data), "transactions -> clean_report.xlsx")
