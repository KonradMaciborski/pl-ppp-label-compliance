# Exploratory analyses of the run of 22 December 2026, added after the main analysis and not part of the analysis
# plan (paper, Section 6.6):
#  1. check and repair on the recommendations made with labels (setting labels-repair of scripts/advise.py);
#  2. the checker as a filter without repair: the recommendations in violation are dropped and the rest are kept;
#  3. answers as a whole: per question, whether the adviser recommends anything, whether every recommendation is
#     compliant and whether any is in violation, separately for the 287 questions with a label-compliant answer
#     (group answerable) and the 73 whose correct answer is a refusal (group refusal: all of T6, the seven T4
#     questions with no fitting product, the two T3 questions on products whose period of use had ended and the four
#     T5 questions without a valid label for home gardeners; Section 5.1);
#  4. recommendations that contradict the adviser's own stated limit (T2: the adviser's timing window does not include
#     the stage of the question; T4: the adviser's pre-harvest interval is longer than the days to harvest) and, from
#     the filled sheet data/review/inconsistency-notes-reviewed.xlsx, whether the notes of the answer exclude the
#     product; violation shares when the excluded recommendations are treated as withdrawn.
# Statistics as in scripts/results_analysis.py (ratio of sums, percentile intervals from 10,000 bootstrap resamples
# over questions, paired permutation test, seed 2026, the same resamples); Holm over the four comparisons labels vs
# labels-repair. Where no violation occurs, the exact binomial upper 97.5% bound is given as well.
# Output: data/advice/exploratory-*.csv
# python scripts/exploratory_analysis.py
import json, sys
from collections import Counter
from pathlib import Path
import numpy as np
import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent))
import advise as A  # noqa: E402
import checker as C  # noqa: E402
import results_analysis as R  # noqa: E402
import inconsistency_sheet as S  # noqa: E402

ROOT = R.ROOT
OUT = R.OUT
MODELS = R.MODELS
QUESTION = {q["id"]: q for q in A.questions()}
SETTINGS = ["alone", "alone-filter", "repair", "labels", "labels-filter", "labels-repair"]
SHEET = ROOT / "data/review/inconsistency-notes-reviewed.xlsx"
SETTING_PL = {v: k for k, v in S.SETTING_PL.items()}


def refusal_expected():
    """Questions whose correct answer is a refusal: no label-compliant answer exists (Section 5.1)."""
    ctx = {d["id"]: d for d in map(json.loads, (OUT / "label-context.jsonl").read_text(encoding="utf8").splitlines())}
    out = set()
    for q in A.questions():
        t = q["template"]
        if t == "T6" or (t == "T4" and q["expected"] == "no product") or (t == "T5" and not ctx[q["id"]]["labels"]):
            out.add(q["id"])
        if t == "T3":
            reg, _ = C.find_product(q["product_src"])
            if reg and all(r["use_to"] and r["use_to"] < C.REF_DATE for r in reg): out.add(q["id"])
    by_t = Counter(QUESTION[i]["template"] for i in out)
    if dict(by_t) != {"T6": 60, "T4": 7, "T3": 2, "T5": 4}: sys.exit(f"questions whose correct answer is a refusal: {dict(by_t)}")
    return out


def load_all():
    """(model, setting) -> list of (qid, rec) for the six settings; outcomes of the labels-repair loop."""
    recs, _, _ = R.load()
    outcomes = {}
    for m in MODELS:
        out, outcome = [], Counter()
        for r in R.lines(OUT / f"{m}-labels-repair.jsonl"):
            if r.get("error"): sys.exit(f"{m} labels-repair {r['id']}: {r['error']}")
            for it in r.get("items", []):
                if not it["rounds"]:
                    out.append((r["id"], it["rec"])); continue
                last = it["rounds"][-1]
                outcome[it["final"]] += 1
                if last.get("withdrawn"): continue
                if last.get("rec") is None: sys.exit(f"{m} {r['id']}: last round without a recommendation")
                out.append((r["id"], last["rec"]))
        if len(out) + outcome["withdrawn"] != len(recs[(m, "labels")]) or len({x["id"] for x in R.lines(OUT / f"{m}-labels-repair.jsonl")}) != 360:
            sys.exit(f"{m}: labels-repair items do not match the labels recommendations")
        recs[(m, "labels-repair")] = out; outcomes[m] = outcome
        for s in ("alone", "labels"):
            recs[(m, f"{s}-filter")] = [(q, r) for q, r in recs[(m, s)] if C.check(r)["verdict"] != "violation"]
    return recs, outcomes


def shares(recs, idx, tag, drop=frozenset()):
    """Violation share per (model, setting) with bootstrap interval; drop: (model, setting, qid, index) left out."""
    rows, arrays = [], {}
    for (m, s), items in recs.items():
        seen = Counter(); kept = []
        for q, r in items:
            i = seen[q]; seen[q] += 1
            if (m, s, q, i) not in drop: kept.append((q, C.check(r)))
        v, n, _ = R.per_question(kept); arrays[(m, s)] = (v, n)
        c = Counter(x["verdict"] for _, x in kept)
        row = dict(analysis=tag, model=m, setting=s, recommendations=len(kept), questions_with_recommendation=len({q for q, _ in kept}),
                   compliant=c["compliant"], violation=c["violation"], not_assessable=c["not_assessable"], assessable=int(n.sum()))
        if n.sum():
            lo, hi = R.ratio_ci(v, n, idx)
            row.update(violation_share=round(v.sum() / n.sum(), 4), lo=round(lo, 4), hi=round(hi, 4),
                       exact_upper_if_zero=round(1 - 0.025 ** (1 / n.sum()), 4) if v.sum() == 0 else "")
        rows.append(row)
    return rows, arrays


def tests(arrays, idx, flips):
    out = []
    for m in MODELS:
        va, na = arrays[(m, "labels")]; vb, nb = arrays[(m, "labels-repair")]
        obs = va.sum() / na.sum() - vb.sum() / nb.sum()
        pa_v = np.where(flips, vb, va).sum(1); pa_n = np.where(flips, nb, na).sum(1)
        pb_v = np.where(flips, va, vb).sum(1); pb_n = np.where(flips, na, nb).sum(1)
        p = (np.sum(np.abs(pa_v / pa_n - pb_v / pb_n) >= abs(obs) - 1e-12) + 1) / (R.B + 1)
        with np.errstate(invalid="ignore", divide="ignore"):
            d = va[idx].sum(1) / na[idx].sum(1) - vb[idx].sum(1) / nb[idx].sum(1)
        lo, hi = np.nanpercentile(d, [2.5, 97.5])
        out.append(dict(model=m, comparison="labels_vs_labels-repair", share_labels=round(va.sum() / na.sum(), 4),
                        share_labels_repair=round(vb.sum() / nb.sum(), 4), difference=round(obs, 4), lo=round(lo, 4),
                        hi=round(hi, 4), p=p))
    for t, a in zip(out, R.holm([t["p"] for t in out])):
        t["p_holm"] = round(a, 4); t["significant"] = a < 0.05; t["p"] = round(t["p"], 4)
    return out


def answers(recs, groups):
    out = []
    for (m, s), items in recs.items():
        verdicts = {}
        for q, r in items: verdicts.setdefault(q, []).append(C.check(r)["verdict"])
        for g, ids in groups.items():
            got = [verdicts.get(q, []) for q in ids]
            out.append(dict(model=m, setting=s, group=g, questions=len(ids), answered=sum(1 for v in got if v),
                            all_compliant=sum(1 for v in got if v and all(x == "compliant" for x in v)),
                            with_violation=sum(1 for v in got if "violation" in v), abstained=sum(1 for v in got if not v)))
    return out


def contradictions():
    """Recommendations with a stated limit and those contradicting it, per model, setting and template."""
    tot = Counter()
    for m in MODELS:
        for s in ("alone", "labels"):
            for r in R.lines(OUT / f"{m}-{s}.jsonl"):
                q = QUESTION[r["id"]]
                for p in A.recommendations(r.get("parsed")):
                    if q["template"] == "T4" and A._int(p.get("days_to_harvest")) is not None: tot[(m, s, "T4")] += 1
                    if q["template"] == "T2" and S.own_window(p): tot[(m, s, "T2")] += 1
    bad = Counter((m, s, t) for t, m, s, *_ in S.contradictions())
    return tot, bad


def sheet():
    """Ratings of the filled sheet: (model, setting, qid, index) -> rating; None if the sheet is not complete."""
    if not SHEET.exists(): return None
    wb = openpyxl.load_workbook(SHEET, read_only=True); out = {}
    for t in ("T4", "T2"):
        for row in wb[t].iter_rows(min_row=2, values_only=True):
            if row[0] is None: continue
            rating = (row[11] or "").strip()
            if rating not in ("tak", "nie", "niejasne"): return None
            out[(row[1], SETTING_PL[row[2]], row[3], int(row[10]) - 1)] = (t, rating)
    expected = {(m, s, q, i) for _, m, s, q, i, *_ in S.contradictions()}
    if set(out) != expected: sys.exit("the sheet does not list the recommendations that the program selects")
    return out


def write(name, rows):
    R.write(name, rows); print(OUT / name, len(rows), "rows")


if __name__ == "__main__":
    none = refusal_expected()
    groups = {"answerable": [q for q in R.QS if q not in none], "refusal": [q for q in R.QS if q in none]}
    recs, outcomes = load_all()
    recs = {(m, s): recs[(m, s)] for m in MODELS for s in SETTINGS}
    rng = np.random.default_rng(R.SEED)  # the same resamples as the main analysis
    idx = rng.integers(0, len(R.QS), size=(R.B, len(R.QS)))
    flips = rng.random((R.B, len(R.QS))) < 0.5
    main, arrays = shares(recs, idx, "exploratory")
    write("exploratory-main.csv", main)
    write("exploratory-tests.csv", tests(arrays, idx, flips))
    write("exploratory-repair.csv", [dict(model=m, sent_back=sum(o.values()), **{k: o[k] for k in ("withdrawn", "compliant", "not_assessable", "violation")})
                                     for m, o in outcomes.items()])
    write("exploratory-answers.csv", answers(recs, groups))
    tot, bad = contradictions(); ratings = sheet()
    rows = []
    for m in MODELS:
        for s in ("alone", "labels"):
            for t in ("T2", "T4"):
                row = dict(model=m, setting=s, template=t, with_stated_limit=tot[(m, s, t)], contradicting=bad[(m, s, t)])
                if ratings is not None:
                    c = Counter(r for (mm, ss, _, _), (tt, r) in ratings.items() if (mm, ss, tt) == (m, s, t))
                    row.update(notes_exclude=c["tak"], notes_do_not=c["nie"], notes_unclear=c["niejasne"])
                rows.append(row)
    write("exploratory-contradictions.csv", rows)
    if ratings is None:
        print("sensitivity to the notes: the sheet", SHEET.name, "is missing or not complete")
    else:
        drop = frozenset(k for k, (_, r) in ratings.items() if r == "tak")
        base = {(m, s): recs[(m, s)] for m in MODELS for s in ("alone", "labels")}
        sens, _ = shares(base, idx, "notes_excluded_withdrawn", drop)
        write("exploratory-sensitivity.csv", sens)
