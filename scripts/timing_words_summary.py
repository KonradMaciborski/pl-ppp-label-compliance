# Accuracy of the mapping of timing words to BBCH stages, from the review sheet filled by the author
# (data/review/timing-words-reviewed.xlsx, 100 pairs, simple random sample of the 1,516 pairs).
# A pair is correct when rated "dobrze"; "niepewne" is reported apart and left out of the proportions.
# Wilson 95% intervals. Output: data/review/timing-words-results.csv.
# python scripts/timing_words_summary.py
import csv, math, shutil, sys, tempfile
from collections import Counter
from pathlib import Path
import openpyxl

ROOT = Path(__file__).resolve().parents[1]
SRC, OUT = ROOT / "data/review/timing-words-reviewed.xlsx", ROOT / "data/review/timing-words-results.csv"
KIND = {"tak": "yes", "częściowo": "partly", "nie": "no", "yes": "yes", "partly": "partly", "no": "no"}


def wilson(k, n, z=1.959964):
    if n == 0: return (float("nan"),) * 2
    p = k / n; d = 1 + z * z / n; c = p + z * z / (2 * n); h = z * math.sqrt(p * (1 - p) / n + z * z / (4 * n * n))
    return (c - h) / d, (c + h) / d


tmp = Path(tempfile.gettempdir()) / "timing-words-reviewed.xlsx"; shutil.copy(SRC, tmp)
ws = openpyxl.load_workbook(tmp, data_only=True)["Terminy"]
rows = []
for r in ws.iter_rows(min_row=2, values_only=True):
    if r[0] is None: continue
    rating = (r[9] or "").strip()
    if rating not in ("dobrze", "źle", "niepewne"): sys.exit(f"row {r[0]}: rating {rating!r}")
    model_kind = KIND[(r[5] or "").strip()]
    true_kind = model_kind if rating == "dobrze" else KIND.get((r[10] or "").strip())
    if rating == "źle" and true_kind is None: sys.exit(f"row {r[0]}: wrong without the correct kind")
    num = lambda v: None if v in (None, "") or str(v).strip() == "" else int(v)
    model_b, true_b = (num(r[6]), num(r[7])), (num(r[11]), num(r[12]))
    # range as the checker uses it: right when the pair is rated correct, or when the author's correction keeps a
    # crop-stage range equal to the model's (only the kind yes/partly was wrong)
    range_ok = rating == "dobrze" or (rating == "źle" and true_kind != "no" and model_kind != "no" and true_b == model_b)
    rows.append(dict(nr=r[0], model_kind=model_kind, rating=rating, true_kind=true_kind, range_ok=range_ok))
if len(rows) != 100: sys.exit(f"{len(rows)} rows")

out = []


def add(group, sub):
    c = Counter(x["rating"] for x in sub); n = c["dobrze"] + c["źle"]; lo, hi = wilson(c["dobrze"], n)
    out.append(dict(group=group, pairs=len(sub), correct=c["dobrze"], wrong=c["źle"], uncertain=c["niepewne"],
                    accuracy=f"{c['dobrze'] / n:.3f}" if n else "", wilson_low=f"{lo:.3f}", wilson_high=f"{hi:.3f}"))


add("all", rows)
for k in ("yes", "partly", "no"): add(f"model kind {k}", [x for x in rows if x["model_kind"] == k])
add("model mapped (yes or partly)", [x for x in rows if x["model_kind"] != "no"])
# kind alone: is the model right that the text states (or does not state) a crop stage?
decided = [x for x in rows if x["rating"] != "niepewne"]
same = sum((x["model_kind"] != "no") == (x["true_kind"] != "no") for x in decided); lo, hi = wilson(same, len(decided))
out.append(dict(group="mappable or not (kind yes/partly vs no)", pairs=len(decided), correct=same, wrong=len(decided) - same,
                uncertain=len(rows) - len(decided), accuracy=f"{same / len(decided):.3f}", wilson_low=f"{lo:.3f}", wilson_high=f"{hi:.3f}"))
mapped = [x for x in rows if x["model_kind"] != "no" and x["rating"] != "niepewne"]
k = sum(x["range_ok"] for x in mapped); lo, hi = wilson(k, len(mapped))
out.append(dict(group="model mapped: BBCH range correct (kind ignored)", pairs=len(mapped), correct=k, wrong=len(mapped) - k,
                uncertain=sum(x["model_kind"] != "no" and x["rating"] == "niepewne" for x in rows), accuracy=f"{k / len(mapped):.3f}",
                wilson_low=f"{lo:.3f}", wilson_high=f"{hi:.3f}"))
with open(OUT, "w", newline="", encoding="utf8") as f:
    w = csv.DictWriter(f, fieldnames=list(out[0])); w.writeheader(); w.writerows(out)
for o in out: print(o)
print("confusion model kind -> correct kind (decided):", sorted(Counter((x["model_kind"], x["true_kind"]) for x in decided).items()))
