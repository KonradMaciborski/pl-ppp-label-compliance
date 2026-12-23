# Extracts the text layer of every downloaded PDF, page by page (PyMuPDF), into one JSON Lines file.
# Usage: python scripts/pdf_text.py data/raw/2026-12-19/pdf data/processed/pdf-text.jsonl
# Resumable: files already in the output are skipped. Only files listed in the download manifest are read.
import json, re, sys
from pathlib import Path
import pymupdf
sys.stdout.reconfigure(encoding="utf-8")
src, out = Path(sys.argv[1]), Path(sys.argv[2]); out.parent.mkdir(parents=True, exist_ok=True)
done = {json.loads(l)["file"] for l in out.read_text(encoding="utf8").split("\n") if l.strip()} if out.exists() else set()
n = 0
with out.open("a", encoding="utf8") as f:
    for l in (src / "manifest.jsonl").read_text(encoding="utf8").splitlines():
        m = json.loads(l)
        if m["file"] in done: continue
        try:
            doc = pymupdf.open(src / m["file"]); pages = [p.get_text() for p in doc]; err = None
        except Exception as e:
            pages, err = [], str(e)[:200]
        chars = sum(len(re.sub(r"\s", "", p)) for p in pages)
        f.write(json.dumps(dict(file=m["file"], name=m["name"], sha256=m["sha256"], pages=pages, n_pages=len(pages),
                                chars=chars, error=err), ensure_ascii=False) + "\n"); n += 1
print("extracted", n, "new files")
