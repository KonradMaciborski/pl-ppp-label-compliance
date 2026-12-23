# Downloads every PDF listed in a label index (resumable, one request per second).
# Usage: python scripts/label_download.py data/raw/YYYY-MM-DD/label-index.json data/raw/YYYY-MM-DD/pdf
import hashlib, json, sys, time, urllib.request
from pathlib import Path
idx, out = Path(sys.argv[1]), Path(sys.argv[2]); out.mkdir(parents=True, exist_ok=True)
A = json.loads(idx.read_text(encoding="utf8")); man = out / "manifest.jsonl"
done = {json.loads(l)["url"] for l in man.read_text(encoding="utf8").splitlines()} if man.exists() else set()
fail = 0
for i, a in enumerate(A):
    if a["url"] in done: continue
    f = out / (a["url"].rsplit("/", 1)[1] + ".pdf")
    for attempt in range(3):
        try:
            b = urllib.request.urlopen(urllib.request.Request(a["url"], headers={"User-Agent": "Mozilla/5.0"}), timeout=120).read(); break
        except Exception as e:
            print("retry", a["name"], e, flush=True); time.sleep(10 * (attempt + 1))
    else:
        fail += 1; continue
    f.write_bytes(b)
    with man.open("a", encoding="utf8") as m:
        m.write(json.dumps(dict(url=a["url"], name=a["name"], file=f.name, bytes=len(b), sha256=hashlib.sha256(b).hexdigest(), pdf=b[:4] == b"%PDF"), ensure_ascii=False) + "\n")
    if i % 100 == 0: print(i, "/", len(A), flush=True)
    time.sleep(1)
print("done, failed:", fail)
