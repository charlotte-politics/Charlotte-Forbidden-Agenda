import re
from collections import defaultdict
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font

SRC = "money_report.xlsx"
OUT = "transactions.xlsx"

wb = load_workbook(SRC, read_only=True)
ws = wb["Money Mentions"]
rows = list(ws.iter_rows(min_row=2, values_only=True))

# columns: Document, Category, Amount, Vendor (guess), Context, All tags, URL
txns = []
for doc, cat, amt, vendor, ctx, tags, url in rows:
    if amt is None:
        continue
    ctx = re.sub(r"\s+", " ", ctx or "").strip()
    date = ""
    m = re.search(r"(20\d{2})[-_ ]?(\d{2})[-_ ]?(\d{2})", doc or "")
    if m:
        date = f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    txns.append({
        "date": date,
        "body": "",
        "item": "",
        "typ": cat or "Other",
        "amt": float(amt),
        "limit": "",
        "recur": "",
        "vendor": vendor or "",
        "desc": ctx,
        "seen": 1,
        "att": "",
        "srcs": tags or "",
        "url": url or "",
    })

# count how many documents each amount+vendor appears in
seen = defaultdict(set)
for t in txns:
    seen[(t["amt"], t["vendor"])].add(t["date"])
for t in txns:
    t["seen"] = len(seen[(t["amt"], t["vendor"])])

out = Workbook()
s = out.active
s.title = "Transactions"
headers = ["date", "body", "item", "typ", "amt", "limit", "recur", "vendor", "desc", "seen", "att", "srcs", "url"]
s.append(headers)
for c in s[1]:
    c.font = Font(bold=True)
for t in txns:
    s.append([t[h] for h in headers])

out.save(OUT)
print(f"{len(txns)} transactions -> {OUT}")
