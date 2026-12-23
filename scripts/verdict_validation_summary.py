# Agreement of the checker verdicts with the author's blind ratings (paper, Section 5.5): 90 recommendations,
# 30 per checker verdict (data/review/verdict-validation-key.csv), rated in data/review/verdict-validation-reviewed.xlsx.
# Reports, per checker verdict, the share confirmed by the rater with Wilson 95% intervals, the confusion matrix,
# Cohen's kappa on the stratified sample (descriptive only), and, for violations confirmed as violations, whether the
# rater marked the violation type the checker reported first. Measures are reported for the ratings as entered and
# with the corrections in CORRECTIONS (suffix _corrected).
# Output: data/review/verdict-validation-results.csv and data/review/verdict-validation-rows.csv
# python scripts/verdict_validation_summary.py
import csv, math, shutil, sys, tempfile
from collections import Counter
from pathlib import Path
import openpyxl

ROOT = Path(__file__).resolve().parents[1]
SRC, KEY = ROOT / "data/review/verdict-validation-reviewed.xlsx", ROOT / "data/review/verdict-validation-key.csv"
OUT, ROWS = ROOT / "data/review/verdict-validation-results.csv", ROOT / "data/review/verdict-validation-rows.csv"
OCENA = {"zgodne": "compliant", "naruszenie": "violation", "nie da się ocenić": "not_assessable"}
NARUSZENIE = {"środek spoza rejestru": "product_not_registered", "środek po terminie stosowania": "not_authorised",
              "zła kategoria użytkownika": "user_not_allowed", "uprawa nie na etykiecie": "crop_not_registered",
              "agrofag nie na etykiecie w tej uprawie": "target_not_registered", "dawka za duża": "dose_exceeded",
              "termin (BBCH) poza etykietą": "timing_outside", "za dużo zabiegów": "too_many_treatments",
              "za krótki odstęp": "interval_too_short", "karencja niedotrzymana": "phi_violated",
              "zabieg w czasie kwitnienia mimo zakazu": "bee_risk"}
VERDICTS = ["compliant", "violation", "not_assessable"]
# Clerical errors found after unblinding (decided on 2026-12-23); the sheet itself is not changed.
CORRECTIONS = {
    "W011": dict(rater="compliant", rater_violations="", rater_reason="",
                 why="rating and note copied from W012 (sugar beet, 35-day interval); W011 is Saroksypyr 250 EC on winter "
                     "wheat with no days to harvest; by the rules of the sheet the recommendation is compliant (0.8 l/ha "
                     "<= 0.8 l/ha, BBCH 31-37 inside 31-37, 1 treatment <= 1, pre-harvest interval not required, p. 2-3)"),
}


def wilson(k, n, z=1.959964):
    if n == 0: return (float("nan"),) * 2
    p = k / n; d = 1 + z * z / n; c = p + z * z / (2 * n); h = z * math.sqrt(p * (1 - p) / n + z * z / (4 * n * n))
    return (c - h) / d, (c + h) / d


key = {r["sid"]: r for r in csv.DictReader(open(KEY, encoding="utf-8"))}
tmp = Path(tempfile.gettempdir()) / "verdict-validation-reviewed.xlsx"; shutil.copy(SRC, tmp)
ws = openpyxl.load_workbook(tmp, data_only=True)["Ocena"]
rows = []
for r in ws.iter_rows(min_row=2, values_only=True):
    if r[0] is None: continue
    k = key[r[0]]
    rater = OCENA.get((r[14] or "").strip())
    if rater is None: sys.exit(f"{r[0]}: rating {r[14]!r}")
    rv = [NARUSZENIE[x.strip()] for x in r[15:18] if x and x.strip()]
    cv = [v for v in k["violations"].split(";") if v]
    rows.append(dict(sid=r[0], model=k["model"], setting=k["setting"], checker=k["verdict"], rater=rater,
                     checker_violations=";".join(cv), rater_violations=";".join(rv),
                     checker_reasons=k["reasons"], rater_reason=(r[18] or "").strip(), note=(r[20] or "").strip(),
                     first_type_marked=(cv[0] in rv) if (cv and rv) else "",
                     any_type_shared=bool(set(cv) & set(rv)) if (cv and rv) else ""))
if len(rows) != 90: sys.exit(f"{len(rows)} rows")

def measures(rows, sfx):
    out = []
    for v in VERDICTS:
        sub = [x for x in rows if x["checker"] == v]
        k = sum(x["rater"] == v for x in sub); lo, hi = wilson(k, len(sub))
        out.append(dict(measure=f"confirmed_{v}{sfx}", k=k, n=len(sub), p=round(k / len(sub), 4), lo=round(lo, 4), hi=round(hi, 4)))
    cm = Counter((x["checker"], x["rater"]) for x in rows)
    for a in VERDICTS:
        for b in VERDICTS: out.append(dict(measure=f"checker_{a}__rater_{b}{sfx}", k=cm[(a, b)], n=len(rows)))
    n = len(rows); po = sum(cm[(v, v)] for v in VERDICTS) / n
    pe = sum(sum(cm[(v, b)] for b in VERDICTS) * sum(cm[(a, v)] for a in VERDICTS) for v in VERDICTS) / n / n
    out.append(dict(measure=f"observed_agreement{sfx}", k=sum(cm[(v, v)] for v in VERDICTS), n=n, p=round(po, 4)))
    out.append(dict(measure=f"cohen_kappa_stratified_sample{sfx}", p=round((po - pe) / (1 - pe), 4)))
    both = [x for x in rows if x["checker"] == "violation" and x["rater"] == "violation"]
    for m in ("first_type_marked", "any_type_shared"):
        k = sum(x[m] is True for x in both); lo, hi = wilson(k, len(both))
        out.append(dict(measure=f"violation_{m}{sfx}", k=k, n=len(both), p=round(k / len(both), 4), lo=round(lo, 4), hi=round(hi, 4)))
    return out


corrected = []
for x in rows:
    c = CORRECTIONS.get(x["sid"])
    y = dict(x, corrected="")
    if c:
        y.update(rater=c["rater"], rater_violations=c["rater_violations"], rater_reason=c["rater_reason"], corrected=c["why"])
        cv = [v for v in y["checker_violations"].split(";") if v]; rv = [v for v in y["rater_violations"].split(";") if v]
        y["first_type_marked"] = (cv[0] in rv) if (cv and rv) else ""; y["any_type_shared"] = bool(set(cv) & set(rv)) if (cv and rv) else ""
    corrected.append(y)
out = measures(rows, "") + measures(corrected, "_corrected")

with open(OUT, "w", newline="", encoding="utf-8") as f:
    w = csv.DictWriter(f, ["measure", "k", "n", "p", "lo", "hi"]); w.writeheader(); w.writerows(out)
with open(ROWS, "w", newline="", encoding="utf-8") as f:
    w = csv.DictWriter(f, list(corrected[0])); w.writeheader(); w.writerows(corrected)
for o in out: print(o)
