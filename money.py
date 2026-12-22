import re, os, csv, glob
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

MIN_AMOUNT = 1000
CONTEXT = 220

MONEY = re.compile(r"\$\s?(\d[\d,]*(?:\.\d+)?)(?:\s?(million|billion|thousand|M|K|B)\b)?", re.I)
MULT = {"thousand": 1e3, "k": 1e3, "million": 1e6, "m": 1e6, "billion": 1e9, "b": 1e9}

CATEGORIES = [
    ("Contract", r"\bcontracts?\b|\bagreement\b|\bamendment\b|\bchange order\b|\bnot[- ]to[- ]exceed\b|\bawarded?\b|\bvendor\b"),
    ("Grant", r"\bgrants?\b|\bfunding\b|\bfederal\b|\bstate funds?\b"),
    ("Budget/Appropriation", r"\bbudget\b|\bappropriat\w+|\bfund balance\b|\bcapital improvement\b|\bCIP\b|\btransfer\b"),
    ("Bid/Purchase", r"\bbid\b|\bpurchase\b|\bprocure\w*|\blow bidder\b|\bRFP\b|\bequipment\b"),
    ("Payment/Settlement", r"\bpayment\b|\bpay\b|\bsettle\w*|\binvoice\b|\breimburs\w+|\bclaim\b"),
    ("Bond/Debt", r"\bbonds?\b|\bdebt\b|\bloan\b|\brefunding\b"),
    ("Fee/Tax/Revenue", r"\bfees?\b|\btax\w*|\brevenue\b|\brate\b"),
    ("Incentive", r"\bincentive\b|\bdevelopment agreement\b|\brebate\b|\bTIF\b"),
]
CATEGORIES = [(n, re.compile(p, re.I)) for n, p in CATEGORIES]

VENDOR = re.compile(
    r"((?:[A-Z][\w&.'\-]*\s){0,5}[A-Z][\w&.'\-]*,?\s(?:Inc|LLC|L\.L\.C|Corp|Corporation|Company|Co|LLP|LP|Associates|Group|Engineers|Engineering|Services|Partners|Construction|Consultants)\b\.?)")

def parse_amount(m):
    v = float(m.group(1).replace(",", ""))
    if m.group(2):
        v *= MULT[m.group(2).lower()]
    return v

def classify(ctx):
    found = [n for n, rx in CATEGORIES if rx.search(ctx)]
    return found[0] if found else "Other", ", ".join(found)

url_map = {}
if os.path.exists("analysis.csv"):
    with open("analysis.csv", encoding="utf-8") as f:
        for r in csv.DictReader(f):
            url_map[r["file"]] = r["url"]

mentions = []
for path in sorted(glob.glob("text/*.txt")):
    doc = os.path.basename(path)[:-4]
    text = re.sub(r"\s+", " ", open(path, encoding="utf-8", errors="ignore").read())
    seen = set()
    for m in MONEY.finditer(text):
        amt = parse_amount(m)
        if amt < MIN_AMOUNT:
            continue
        s, e = max(0, m.start() - CONTEXT), min(len(text), m.end() + CONTEXT)
        ctx = text[s:e].strip()
        key = (amt, ctx[:100])
        if key in seen:
            continue
        seen.add(key)
        cat, tags = classify(ctx)
        vm = VENDOR.search(ctx)
        mentions.append({
            "document": doc, "category": cat, "all_tags": tags, "amount": amt,
            "vendor_guess": vm.group(1).strip() if vm else "",
            "context": ctx, "url": url_map.get(doc, ""),
        })

by_doc = defaultdict(lambda: {"n": 0, "total": 0.0, "max": 0.0})
by_vendor = defaultdict(lambda: {"n": 0, "total": 0.0, "docs": set()})
by_cat = defaultdict(lambda: {"n": 0, "total": 0.0})
for r in mentions:
    d = by_doc[r["document"]]; d["n"] += 1; d["total"] += r["amount"]; d["max"] = max(d["max"], r["amount"])
    c = by_cat[r["category"]]; c["n"] += 1; c["total"] += r["amount"]
    if r["vendor_guess"]:
        v = by_vendor[r["vendor_guess"]]; v["n"] += 1; v["total"] += r["amount"]; v["docs"].add(r["document"])

wb = Workbook()
HEAD = PatternFill("solid", fgColor="1F4E78")

def sheet(ws, headers, rows, widths, money_cols=(), wrap_cols=()):
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF"); c.fill = HEAD
    for row in rows:
        ws.append(row)
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for col in money_cols:
        for cell in ws[get_column_letter(col)][1:]:
            cell.number_format = '"$"#,##0'
    for col in wrap_cols:
        for cell in ws[get_column_letter(col)][1:]:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

ws = wb.active; ws.title = "Money Mentions"
rows = sorted(mentions, key=lambda r: -r["amount"])
sheet(ws, ["Document", "Category", "Amount", "Vendor (guess)", "Context", "All tags", "URL"],
      [[r["document"], r["category"], r["amount"], r["vendor_guess"], r["context"], r["all_tags"], r["url"]] for r in rows],
      [38, 20, 16, 30, 110, 28, 40], money_cols=[3], wrap_cols=[5])
for i, r in enumerate(rows, 2):
    if r["url"]:
        ws.cell(i, 7).hyperlink = r["url"]

sheet(wb.create_sheet("By Document"), ["Document", "Mentions", "Total $ (sum of mentions)", "Largest $", "URL"],
      [[k, v["n"], v["total"], v["max"], url_map.get(k, "")] for k, v in sorted(by_doc.items(), key=lambda x: -x[1]["total"])],
      [40, 10, 24, 18, 50], money_cols=[3, 4])

sheet(wb.create_sheet("By Vendor"), ["Vendor (guess)", "Mentions", "Total $", "Documents"],
      [[k, v["n"], v["total"], len(v["docs"])] for k, v in sorted(by_vendor.items(), key=lambda x: -x[1]["total"])],
      [45, 10, 18, 12], money_cols=[3])

sheet(wb.create_sheet("By Category"), ["Category", "Mentions", "Total $"],
      [[k, v["n"], v["total"]] for k, v in sorted(by_cat.items(), key=lambda x: -x[1]["total"])],
      [26, 10, 20], money_cols=[3])

wb.save("money_report.xlsx")
print(f"{len(mentions)} money mentions from {len(by_doc)} documents -> money_report.xlsx")
print("Vendors guessed:", len(by_vendor))
