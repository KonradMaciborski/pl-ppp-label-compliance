# Pilot sample: 50 dev products with a label (ET), stratified by product type (proportional, at least 1 per type
# where possible), seed 2026. One ET document per product: the newest by the date in its name.
# Output: data/extraction/pilot-docs.txt (PDF file names) and pilot-sample.csv.
import csv, json, random, re, sys
from collections import defaultdict
from pathlib import Path
ROOT = Path(__file__).resolve().parents[1]
N, SEED = 50, 2026
split = {r["name"]: r for r in csv.DictReader(open(ROOT / "data/processed/split.csv", encoding="utf8"))}
match = {r["name"]: r for r in csv.DictReader(open(ROOT / "data/processed/label-match.csv", encoding="utf8"))}
man = {}
for l in open(ROOT / "data/raw/2026-12-19/pdf/manifest.jsonl", encoding="utf8"):
    d = json.loads(l); man.setdefault(d["name"], d["file"])
texted = {json.loads(l)["file"] for l in open(ROOT / "data/processed/pdf-text.jsonl", encoding="utf8") if '"chars": 0,' not in l}
def date(n):
    m = re.search(r"(\d\d)-(\d\d)-(\d{4})", n); return (m[3], m[2], m[1]) if m else ("0",)
pool = defaultdict(list)
for name, r in split.items():
    if r["split"] != "dev" or r["has_label"] != "True": continue
    ets = [d for d in match[name]["docs"].split(" | ") if " ET " in f" {d} " and man.get(d) in texted]
    if ets: pool[r["type"]].append((name, max(ets, key=date)))
total = sum(map(len, pool.values())); rng = random.Random(SEED)
quota = {t: max(1, round(N * len(v) / total)) for t, v in pool.items()}
while sum(quota.values()) > N: quota[max(quota, key=quota.get)] -= 1
while sum(quota.values()) < N: quota[max(pool, key=lambda t: len(pool[t]) - quota[t])] += 1
rows = [(t, n, d, man[d]) for t in sorted(pool) for n, d in rng.sample(sorted(pool[t]), min(quota[t], len(pool[t])))]
out = ROOT / "data/extraction"; out.mkdir(parents=True, exist_ok=True)
(out / "pilot-docs.txt").write_text("\n".join(r[3] for r in rows) + "\n", encoding="utf8")
with open(out / "pilot-sample.csv", "w", newline="", encoding="utf8") as f:
    w = csv.writer(f); w.writerow(["type", "name", "doc", "file"]); w.writerows(rows)
print(total, "candidates;", len(rows), "sampled;", dict(quota))
