import re
from collections import defaultdict
from openpyxl import load_workbook
import plotly.graph_objects as go
from plotly.subplots import make_subplots

wb = load_workbook("transactions.xlsx", read_only=True)["Transactions"]
rows = list(wb.iter_rows(min_row=2, values_only=True))

by_type = defaultdict(float)
by_month = defaultdict(float)
by_vendor = defaultdict(float)
for r in rows:
    date, body, item, typ, amt, limit, recur, vendor, desc, seen, att, srcs, url = r[:13]
    if amt is None:
        continue
    by_type[typ or "Other"] += float(amt)
    by_month[(date or "unknown")[:7]] += float(amt)
    if vendor:
        by_vendor[vendor] += float(amt)

fig = make_subplots(rows=2, cols=1, subplot_titles=("Total $ by type", "Total $ by month"))

types = sorted(by_type.items(), key=lambda x: -x[1])
fig.add_trace(go.Bar(x=[t[0] for t in types], y=[t[1] for t in types], name="By type"), row=1, col=1)

months = sorted(by_month.items())
fig.add_trace(go.Bar(x=[m[0] for m in months], y=[m[1] for m in months], name="By month"), row=2, col=1)

fig.update_layout(height=900, title_text="Charlotte City Council: money mentions")
fig.write_html("dashboard.html")
print("dashboard.html written")
