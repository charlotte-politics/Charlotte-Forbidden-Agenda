import json, re, sys, urllib.request, urllib.parse
from collections import Counter
from datetime import datetime, timedelta

CLIENT = "charlottenc"          # charlottenc.legistar.com
API = f"https://webapi.legistar.com/v1/{CLIENT}"
STOP = set("the of and to a in for on be is that by with as at or an from this are was it will shall city council charlotte".split())

def get(url):
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=30) as r:
        return r.read()

def api(path, **params):
    q = urllib.parse.urlencode(params, quote_via=urllib.parse.quote)
    return json.loads(get(f"{API}/{path}?{q}"))

def pdf_text(data):
    try:
        import pypdf, io
        return " ".join((p.extract_text() or "") for p in pypdf.PdfReader(io.BytesIO(data)).pages)
    except ImportError:
        return ""   # pip install pypdf for PDF text

def summarize(text, label):
    words = re.findall(r"[A-Za-z']{3,}", text.lower())
    top = Counter(w for w in words if w not in STOP).most_common(10)
    print(f"  [{label}] {len(text)} chars, {len(words)} words")
    if top:
        print("   top terms:", ", ".join(f"{w} ({c})" for w, c in top))
    print("   opening:", re.sub(r"\s+", " ", text)[:300])

def main():
    days = int(sys.argv[1]) if len(sys.argv) > 1 else 60
    keyword = sys.argv[2].lower() if len(sys.argv) > 2 else None
    since = (datetime.now() - timedelta(days=days)).strftime("%Y-%m-%d")
    events = api("events", **{"$filter": f"EventDate ge datetime'{since}'",
                              "$orderby": "EventDate desc"})
    print(f"{len(events)} meetings since {since}\n")
    for e in events:
        print(f"{e['EventDate'][:10]}  {e['EventBodyName']}  ({e.get('EventLocation')})")
        print("  details:", e.get("EventInSiteURL"))
        for key, label in [("EventAgendaFile", "Agenda"), ("EventMinutesFile", "Minutes"),
                           ("EventVideoPath", "Video")]:
            if e.get(key):
                print(f"  {label}: {e[key]}")
        for key, label in [("EventAgendaFile", "agenda"), ("EventMinutesFile", "minutes")]:
            u = e.get(key)
            if u:
                try:
                    t = pdf_text(get(u))
                    if t and (not keyword or keyword in t.lower()):
                        summarize(t, label)
                except Exception as ex:
                    print("  could not read", label, ex)
        try:
            items = api(f"events/{e['EventId']}/eventitems", AgendaNote=0, Attachments=1)
            for it in items:
                for a in it.get("EventItemMatterAttachments") or []:
                    name = a.get("MatterAttachmentName", "")
                    if keyword and keyword not in name.lower() and keyword not in (it.get("EventItemTitle") or "").lower():
                        continue
                    print(f"  attachment: {name} -> {a.get('MatterAttachmentHyperlink')}")
        except Exception:
            pass
        print()

if __name__ == "__main__":
    main()
