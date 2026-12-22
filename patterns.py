import re, statistics
from collections import defaultdict, Counter
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font

ws = load_workbook("transactions.xlsx", read_only=True)["Transactions"]
T = []
for r in ws.iter_rows(min_row=2, values_only=True):
    date, body, item, typ, amt, limit, recur, vendor, desc, seen, att, srcs, url = r[:13]
    if amt:
        T.append(dict(date=date or "", body=body or "", typ=typ, amt=float(amt), limit=limit,
                      recur=recur, vendor=vendor or "", desc=desc or "", seen=seen or 1, url=url or ""))

out = Workbook()
def sheet(title, headers, rows, first=False):
    s = out.active if first else out.create_sheet()
    s.title = title
    s.append(headers)
    for c in s[1]: c.font = Font(bold=True)
    for r in rows: s.append(r)
    for i, col in enumerate(s.columns, 1):
        s.column_dimensions[col[0].column_letter].width = min(80, max(12, max(len(str(c.value or "")) for c in col[:50]) + 2))
    return s

# 1. repeat vendors
v = defaultdict(list)
for t in T:
    if t["vendor"]: v[t["vendor"]].append(t)
rep = [[k, len(x), sum(t["amt"] for t in x), len({t["date"] for t in x}), max(t["amt"] for t in x)]
       for k, x in v.items() if len(x) >= 2]
rep.sort(key=lambda r: -r[2])
sheet("Repeat Vendors", ["Vendor", "Transactions", "Total $", "Meetings", "Largest $"], rep, first=True)

# 2. outliers within each type (amount far above typical)
by_type = defaultdict(list)
for t in T: by_type[t["typ"]].append(t)
outl = []
for k, x in by_type.items():
    a = sorted(t["amt"] for t in x)
    if len(a) < 8: continue
    q1, q3 = a[len(a)//4], a[3*len(a)//4]
    cut = q3 + 3 * (q3 - q1)
    outl += [[t["date"], k, t["amt"], t["vendor"], t["desc"][:200], t["url"]] for t in x if t["amt"] > cut]
outl.sort(key=lambda r: -r[2])
sheet("Outliers", ["Date", "Type", "Amount", "Vendor", "Description", "URL"], outl)

# 3. totals and counts by month and type
mt = defaultdict(lambda: [0, 0.0])
for t in T:
    m = t["date"][:7] or "unknown"
    mt[(m, t["typ"])][0] += 1; mt[(m, t["typ"])][1] += t["amt"]
sheet("By Month", ["Month", "Type", "Count", "Total $"], [[k[0], k[1], v2[0], v2[1]] for k, v2 in sorted(mt.items())])

# 4. suspicious or notable patterns
flags = []
for t in T:
    why = []
    if t["amt"] % 100000 == 0 and t["amt"] >= 100000: why.append("round number")
    if re.search(r"change order|amendment|additional|increase", t["desc"], re.I): why.append("amendment/increase")
    if re.search(r"sole[- ]source|no[- ]bid|exempt|emergency", t["desc"], re.I): why.append("sole-source/emergency")
    if t["seen"] and t["seen"] >= 3: why.append(f"appears in {t['seen']} docs")
    if why:
        flags.append([t["date"], t["typ"], t["amt"], t["vendor"], ", ".join(why), t["desc"][:250], t["url"]])
flags.sort(key=lambda r: -r[2])
sheet("Flags", ["Date", "Type", "Amount", "Vendor", "Why flagged", "Description", "URL"], flags)

# 5. words most associated with big spending
words = Counter()
for t in T:
    if t["amt"] >= 1_000_000:
        words.update(set(re.findall(r"[a-z]{5,}", t["desc"].lower())))
sheet("Big-Money Terms", ["Word", "Transactions >= $1M"], [[w, c] for w, c in words.most_common(40)])

out.save("patterns.xlsx")
tot = sum(t["amt"] for t in T)
print(f"{len(T)} transactions, {len(v)} vendors, {len(rep)} repeat vendors, {len(outl)} outliers, {len(flags)} flagged")
print("Top vendors:", [(r[0], r[1]) for r in rep[:5]])
