# Secondary analysis (decided on 2026-12-22): verdicts of the first recommendations (settings alone and
# labels) when timing windows stated only in words take the BBCH range mapped by scripts/timing_words.py
# (checker.TIMING_WORDS). Counts how verdicts change against the main analysis; the reason "timing_text_only" is the
# one the mapping can remove. Output: data/advice/timing-words-analysis.csv.
# python scripts/timing_words_analysis.py
import csv, json, sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import advise as A  # noqa: E402
import checker as C  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
recs = []
for m in A.MODELS:
    for s in ("alone", "labels"):
        for l in (ROOT / f"data/advice/{m}-{s}.jsonl").read_text(encoding="utf8").splitlines():
            if l.strip():
                r = json.loads(l)
                recs += [(m, s, r["id"], rec) for rec in r.get("recs") or []]
base = [C.check(rec) for _, _, _, rec in recs]
C.TIMING_WORDS = True; C.kb.cache_clear()
alt = [C.check(rec) for _, _, _, rec in recs]
out, change = [], Counter()
for m in A.MODELS:
    for s in ("alone", "labels"):
        idx = [i for i, x in enumerate(recs) if x[0] == m and x[1] == s]
        b, a = Counter(base[i]["verdict"] for i in idx), Counter(alt[i]["verdict"] for i in idx)
        tt = sum("timing_text_only" in base[i]["reasons"] for i in idx)
        tt_alt = sum("timing_text_only" in alt[i]["reasons"] for i in idx)
        moves = Counter(f"{base[i]['verdict']}->{alt[i]['verdict']}" for i in idx if base[i]["verdict"] != alt[i]["verdict"])
        change.update(moves)
        out.append(dict(model=m, setting=s, recommendations=len(idx), timing_text_only=tt, timing_text_only_after=tt_alt,
                        **{f"{v}_main": b[v] for v in ("compliant", "violation", "not_assessable")},
                        **{f"{v}_mapped": a[v] for v in ("compliant", "violation", "not_assessable")},
                        changes="; ".join(f"{k} {n}" for k, n in sorted(moves.items()))))
with open(ROOT / "data/advice/timing-words-analysis.csv", "w", newline="", encoding="utf8") as f:
    w = csv.DictWriter(f, fieldnames=list(out[0])); w.writeheader(); w.writerows(out)
for o in out: print(o)
print("all changes:", dict(change))
