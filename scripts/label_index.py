# Builds the index of plant protection product labels and permits published on gov.pl (13 alphabetical pages).
# Usage: python scripts/label_index.py data/raw/YYYY-MM-DD/label-index.json
import re, sys, time, json, html, urllib.request
sys.stdout.reconfigure(encoding="utf-8")
pages = "a-b1 c-d1 e-f1 g-h1 i-j1 k-l1 m-n1 o-p1 q-r1 s-t1 u-v1 w-x1 y-z1".split()
out = []
for p in pages:
    t = urllib.request.urlopen(urllib.request.Request(f"https://www.gov.pl/web/rolnictwo/{p}", headers={"User-Agent": "Mozilla/5.0"}), timeout=60).read().decode("utf8")
    pag = re.search(r'js-pagination-pages-count[^>]*>\s*(\d+)', t)
    for m in re.finditer(r'href="(/attachment/[^"]+)"[^>]*?aria-label="\s*Pobierz plik (.*?)\s*Rozmiar:\s*([\d.]+\s*\w+)\s*Format:\s*(\w+)"', t, re.S):
        url, name, size, fmt = m.groups()
        out.append(dict(page=p, name=html.unescape(name).strip(), size=size, fmt=fmt, url="https://www.gov.pl" + url))
    print(p, "attachments so far", len(out), "pagination", pag.group(1) if pag else None, flush=True); time.sleep(1)
json.dump(out, open(sys.argv[1] if len(sys.argv) > 1 else "label-index.json", "w", encoding="utf8"), ensure_ascii=False, indent=0)
