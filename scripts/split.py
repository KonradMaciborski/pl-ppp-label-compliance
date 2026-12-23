# Splits register products into a development set (prompt tuning) and a test set (reported accuracy).
# Usage: python scripts/split.py data/raw/2026-12-19 data/processed/label-match.csv data/processed/split.csv
# Unit: product name, so the professional and non-professional labels of one product share a split.
# Parallel trade products are excluded (decision 2026-12-19). 20% dev, 80% test, stratified by product type, seed 2026.
import csv, random, sys
from collections import defaultdict
from pathlib import Path
import openpyxl
raw, match, out = Path(sys.argv[1]), Path(sys.argv[2]), Path(sys.argv[3])
rows = list(openpyxl.load_workbook(raw / "rejestr_sor.xlsx", read_only=True).worksheets[0].iter_rows(values_only=True))[1:]
kind = {}
for r in rows:
    if r[2] and "h.r." not in str(r[1]): kind.setdefault(str(r[2]).strip(), str(r[3]).strip())
labels = defaultdict(int)
for m in csv.DictReader(match.open(encoding="utf8")): labels[m["name"]] += int(m["labels"])
by_kind = defaultdict(list)
for name in sorted(kind): by_kind[kind[name]].append(name)
rng = random.Random(2026); res = []
for k in sorted(by_kind):
    names = by_kind[k][:]; rng.shuffle(names); n_dev = round(0.2 * len(names))
    res += [dict(name=n, type=k, split="dev" if i < n_dev else "test", has_label=labels[n] > 0) for i, n in enumerate(names)]
with out.open("w", encoding="utf8", newline="") as f:
    w = csv.DictWriter(f, fieldnames=list(res[0])); w.writeheader(); w.writerows(sorted(res, key=lambda r: r["name"]))
print("products", len(res), {s: sum(r["split"] == s for r in res) for s in ("dev", "test")},
      "with label", {s: sum(r["split"] == s and r["has_label"] for r in res) for s in ("dev", "test")})
