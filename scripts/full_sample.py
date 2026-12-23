# Document table for the full extraction: one row per label (ET) in data/extraction/full-docs.txt, with the register
# product it belongs to, product type and split (dev/test, from split.csv). Parallel trade products are not in split.csv,
# so their labels get no product; the one h.r. label in full-docs.txt ("Pablo 250 SC - ET 06-04-2021 (h.r.)", same name
# as the national product) is excluded explicitly (decision 2026-12-19).
# Usage: python scripts/full_sample.py  ->  data/extraction/full-sample.csv (columns as pilot-sample.csv, plus split)
import csv, json
from pathlib import Path
ROOT = Path(__file__).resolve().parents[1]
split = {r["name"]: r for r in csv.DictReader(open(ROOT / "data/processed/split.csv", encoding="utf8"))}
docname = {}
for l in open(ROOT / "data/raw/2026-12-19/pdf/manifest.jsonl", encoding="utf8"):
    d = json.loads(l); docname.setdefault(d["file"], d["name"])
owners = {}
for m in csv.DictReader(open(ROOT / "data/processed/label-match.csv", encoding="utf8")):
    if m["name"] in split and m["parallel_trade"] != "True":
        for d in m["docs"].split(" | "):
            if d: owners.setdefault(d, set()).add(m["name"])
rows, skipped = [], []
for f in (ROOT / "data/extraction/full-docs.txt").read_text(encoding="utf8").split():
    doc = docname[f]
    if "(h.r.)" in doc or doc not in owners: skipped.append(doc); continue
    if len(owners[doc]) > 1: print("label of several products:", doc, sorted(owners[doc]))
    name = sorted(owners[doc])[0]
    rows.append((split[name]["type"], name, doc, f, split[name]["split"]))
with open(ROOT / "data/extraction/full-sample.csv", "w", newline="", encoding="utf8") as fh:
    w = csv.writer(fh); w.writerow(["type", "name", "doc", "file", "split"]); w.writerows(rows)
print("labels:", len(rows), "skipped:", skipped, "dev:", sum(r[4] == "dev" for r in rows), "test:", sum(r[4] == "test" for r in rows))
