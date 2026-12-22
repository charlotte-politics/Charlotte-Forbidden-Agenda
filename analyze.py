import re, csv, os, io, urllib.request
from collections import Counter

KEYWORDS = ["rezoning", "housing", "budget", "transit", "police", "contract", "ordinance", "grant"]
STOP = set("the of and to a in for on be is that by with as at or an from this are was it will shall city council charlotte not has have which".split())

txt = open("results.txt", encoding="utf-8", errors="ignore").read()
urls = sorted(set(re.findall(r"https?://\S+?\.pdf", txt, re.I)))
print(len(urls), "PDFs found")

os.makedirs("pdfs", exist_ok=True)
os.makedirs("text", exist_ok=True)
import pypdf

rows, allwords = [], Counter()
for i, u in enumerate(urls):
    name = u.rsplit("/", 1)[-1]
    try:
        req = urllib.request.Request(u, headers={"User-Agent": "Mozilla/5.0"})
        data = urllib.request.urlopen(req, timeout=30).read()
        open(f"pdfs/{name}", "wb").write(data)
        text = " ".join((p.extract_text() or "") for p in pypdf.PdfReader(io.BytesIO(data)).pages)
    except Exception as ex:
        print("skip", name, ex); continue
    open(f"text/{name}.txt", "w", encoding="utf-8").write(text)
    low = text.lower()
    words = [w for w in re.findall(r"[a-z']{4,}", low) if w not in STOP]
    allwords.update(words)
    row = {"file": name, "url": u, "words": len(words)}
    for k in KEYWORDS:
        row[k] = low.count(k)
    rows.append(row)

with open("analysis.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.DictWriter(f, fieldnames=["file", "url", "words"] + KEYWORDS)
    w.writeheader(); w.writerows(rows)

print("\nTop 25 terms overall:")
for w, c in allwords.most_common(25):
    print(f"  {w}: {c}")
print("\nMost mentions per keyword:")
for k in KEYWORDS:
    best = max(rows, key=lambda r: r[k], default=None)
    if best and best[k]:
        print(f"  {k}: {best['file']} ({best[k]})")
