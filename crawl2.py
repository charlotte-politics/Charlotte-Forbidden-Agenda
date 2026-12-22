import sys
import time
from urllib.parse import urljoin, urlparse

from bs4 import BeautifulSoup
from curl_cffi import requests as creq

OUTPUT_FILE = "crawl_output.txt"


def fetch(url):
    r = creq.get(url, impersonate="chrome", timeout=20)
    r.raise_for_status()
    return r.text


def same_site(url, root):
    a = urlparse(url)
    b = urlparse(root)
    return a.netloc == b.netloc


def extract(html, url):
    soup = BeautifulSoup(html, "html.parser")
    for tag in soup(["script", "style", "noscript"]):
        tag.decompose()
    text = " ".join(soup.get_text(" ").split())
    title = soup.title.string.strip() if soup.title and soup.title.string else ""
    links = []
    for a in soup.find_all("a", href=True):
        link = urljoin(url, a["href"])
        link = link.split("#")[0]
        if link.startswith("http") and same_site(link, url):
            links.append(link)
    return title, text, links


def crawl(start, max_pages=20, max_depth=2):
    seen = set()
    queue = [(start, 0)]
    pages = []

    while queue and len(pages) < max_pages:
        url, depth = queue.pop(0)
        if url in seen:
            continue
        seen.add(url)

        try:
            html = fetch(url)
        except Exception as e:
            print(f"[skip] {url} ({e})")
            continue

        title, text, links = extract(html, url)
        pages.append({"url": url, "title": title, "text": text})
        print(f"[{len(pages)}] depth {depth} {url} ({len(text)} chars)")

        if depth < max_depth:
            for link in links:
                if link not in seen:
                    queue.append((link, depth + 1))

        time.sleep(0.5)

    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        for p in pages:
            f.write(f"URL: {p['url']}\n")
            f.write(f"TITLE: {p['title']}\n")
            f.write(p["text"] + "\n\n")

    print(f"Saved {len(pages)} pages to {OUTPUT_FILE}")


if __name__ == "__main__":
    start = sys.argv[1] if len(sys.argv) > 1 else "https://www.nccourts.gov"
    max_pages = int(sys.argv[2]) if len(sys.argv) > 2 else 20
    max_depth = int(sys.argv[3]) if len(sys.argv) > 3 else 2
    crawl(start, max_pages, max_depth)
