# Main analysis of the run of 22 December 2026 (paper, Sections 5.4, 5.6 and 6).
# Unit: one recommendation. Settings: alone and labels (first recommendations, data/advice/<model>-<setting>.jsonl)
# and repair (the recommendations of "alone" after the check-and-repair loop, data/advice/<model>-repair.jsonl:
# recommendations that were not in violation stay as they are, revised ones take the last revision, withdrawn ones
# leave the answer). Every recommendation is checked again here with the knowledge base of 19 December 2026.
# Primary outcome: violating / assessable recommendations (assessable = compliant or violation), as a ratio of sums
# over questions. Comparisons per adviser: alone vs labels, alone vs repair (8 in all). Paired permutation test over
# questions (10,000 permutations, the two settings swapped within a question), two-sided, Holm over the 8 comparisons
# at 0.05; 95% percentile intervals from a bootstrap over the 360 questions (10,000 resamples). Seed 2026.
# Secondary analysis: the same with timing windows stated in words mapped to BBCH ranges (checker.TIMING_WORDS).
# Output: data/advice/results-*.csv
# python scripts/results_analysis.py
import csv, json, sys
from collections import Counter
from pathlib import Path
import numpy as np

sys.path.insert(0, str(Path(__file__).resolve().parent))
import advise as A  # noqa: E402
import checker as C  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "data/advice"
SEED, B = 2026, 10_000
MODELS, SETTINGS = ["gpt", "gemini", "llama", "bielik"], ["alone", "labels", "repair"]
VERDICTS = ["compliant", "violation", "not_assessable"]
QS = [q["id"] for q in A.questions()]
QI = {q: i for i, q in enumerate(QS)}
TEMPLATE = {q["id"]: q["template"] for q in A.questions()}


def lines(p):
    return [json.loads(l) for l in p.read_text(encoding="utf8").splitlines() if l.strip()]


def load():
    """(model, setting) -> list of (qid, rec); plus repair outcomes and per-question answer counts."""
    recs, repair, consistency = {}, {}, Counter()
    for m in MODELS:
        for s in ("alone", "labels"):
            recs[(m, s)] = [(r["id"], rec) for r in lines(OUT / f"{m}-{s}.jsonl") for rec in r.get("recs") or []]
        out, outcome = [], Counter()
        for r in lines(OUT / f"{m}-repair.jsonl"):
            for it in r.get("items", []):
                if not it["rounds"]:
                    out.append((r["id"], it["rec"])); continue
                last = it["rounds"][-1]
                outcome[it["final"]] += 1
                if last.get("withdrawn"): continue
                if last.get("rec") is None: sys.exit(f"{m} {r['id']}: last round without a recommendation")
                out.append((r["id"], last["rec"]))
                consistency[(it["final"], C.check(last["rec"])["verdict"])] += 1
        recs[(m, "repair")] = out
        repair[m] = outcome
        if len(recs[(m, "repair")]) + outcome["withdrawn"] != len(recs[(m, "alone")]):
            sys.exit(f"{m}: repair items do not match the alone recommendations")
    return recs, repair, consistency


def per_question(rows):
    """rows: list of (qid, result) -> arrays over questions: violations, assessable, and per-type counts."""
    v = np.zeros(len(QS)); n = np.zeros(len(QS)); types = {}
    for qid, res in rows:
        i = QI[qid]
        if res["verdict"] in ("compliant", "violation"): n[i] += 1
        if res["verdict"] == "violation":
            v[i] += 1
            for t in sorted({x["type"] for x in res["violations"]}):
                types.setdefault(t, np.zeros(len(QS)))[i] += 1
    return v, n, types


def ratio_ci(num, den, idx):
    """Percentile interval of the ratio of sums; resamples without an assessable recommendation are left out."""
    s_num, s_den = num[idx].sum(1), den[idx].sum(1)
    r = np.where(s_den > 0, s_num / np.where(s_den > 0, s_den, 1), np.nan)
    return np.nanpercentile(r, [2.5, 97.5])


def holm(ps, alpha=0.05):
    order = sorted(range(len(ps)), key=lambda i: ps[i]); adj = [0.0] * len(ps); run = 0.0
    for k, i in enumerate(order):
        run = max(run, min(1.0, (len(ps) - k) * ps[i])); adj[i] = run
    return adj


def analyse(recs, tag):
    rng = np.random.default_rng(SEED)
    idx = rng.integers(0, len(QS), size=(B, len(QS)))
    flips = rng.random((B, len(QS))) < 0.5
    res = {k: [(q, C.check(r)) for q, r in v] for k, v in recs.items()}
    main, types_out, reasons_out, tmpl_out, arrays = [], [], [], [], {}
    for (m, s), rows in res.items():
        v, n, types = per_question(rows); arrays[(m, s)] = (v, n)
        c = Counter(x["verdict"] for _, x in rows)
        qs_with = len({q for q, _ in rows})
        lo, hi = ratio_ci(v, n, idx)
        main.append(dict(analysis=tag, model=m, setting=s, recommendations=len(rows), questions_with_recommendation=qs_with,
                         compliant=c["compliant"], violation=c["violation"], not_assessable=c["not_assessable"],
                         assessable=int(n.sum()), violation_share=round(v.sum() / n.sum(), 4) if n.sum() else "",
                         lo=round(lo, 4), hi=round(hi, 4)))
        for t, arr in sorted(types.items()):
            tlo, thi = ratio_ci(arr, n, idx)
            types_out.append(dict(analysis=tag, model=m, setting=s, type=t, k=int(arr.sum()), assessable=int(n.sum()),
                                  share=round(arr.sum() / n.sum(), 4), lo=round(tlo, 4), hi=round(thi, 4)))
        rc = Counter()
        for _, x in rows:
            if x["verdict"] == "not_assessable":
                for t in {y.split(":")[0] if y.startswith(("field_missing", "constraint_missing")) else y for y in x["reasons"]}: rc[t] += 1
        for t, k in rc.most_common():
            reasons_out.append(dict(analysis=tag, model=m, setting=s, reason=t, k=k, not_assessable=c["not_assessable"]))
        tc = Counter((TEMPLATE[q], x["verdict"]) for q, x in rows)
        for t in sorted({TEMPLATE[q] for q in QS}):
            tmpl_out.append(dict(analysis=tag, model=m, setting=s, template=t, **{w: tc[(t, w)] for w in VERDICTS},
                                 questions_with_recommendation=len({q for q, _ in rows if TEMPLATE[q] == t})))
    tests = []
    for m in MODELS:
        for s in ("labels", "repair"):
            va, na = arrays[(m, "alone")]; vb, nb = arrays[(m, s)]
            obs = va.sum() / na.sum() - vb.sum() / nb.sum()
            pa_v = np.where(flips, vb, va).sum(1); pa_n = np.where(flips, nb, na).sum(1)
            pb_v = np.where(flips, va, vb).sum(1); pb_n = np.where(flips, na, nb).sum(1)
            perm = pa_v / pa_n - pb_v / pb_n
            p = (np.sum(np.abs(perm) >= abs(obs) - 1e-12) + 1) / (B + 1)
            with np.errstate(invalid="ignore", divide="ignore"):
                d = va[idx].sum(1) / na[idx].sum(1) - vb[idx].sum(1) / nb[idx].sum(1)
            undefined = int(np.isnan(d).sum())  # resamples without an assessable recommendation in a setting
            lo, hi = np.nanpercentile(d, [2.5, 97.5])
            tests.append(dict(analysis=tag, model=m, comparison=f"alone_vs_{s}", share_alone=round(va.sum() / na.sum(), 4),
                              share_other=round(vb.sum() / nb.sum(), 4), difference=round(obs, 4), lo=round(lo, 4),
                              hi=round(hi, 4), resamples_undefined=undefined, p=p, questions_both=int(((na > 0) & (nb > 0)).sum())))
    for t, a in zip(tests, holm([t["p"] for t in tests])):
        t["p_holm"] = round(a, 4); t["significant"] = a < 0.05; t["p"] = round(t["p"], 4)
    return main, tests, types_out, reasons_out, tmpl_out


def write(name, rows):
    with open(OUT / name, "w", newline="", encoding="utf8") as f:
        w = csv.DictWriter(f, list(rows[0])); w.writeheader(); w.writerows(rows)


if __name__ == "__main__":  # the functions above are also used by scripts/exploratory_analysis.py
    recs, repair, consistency = load()
    print("repair final vs recheck:", dict(consistency))
    main, tests, types_out, reasons_out, tmpl_out = analyse(recs, "main")
    C.TIMING_WORDS = True; C.kb.cache_clear()
    main2, tests2, types2, reasons2, tmpl2 = analyse(recs, "timing_words")
    write("results-main.csv", main + main2); write("results-tests.csv", tests + tests2)
    write("results-types.csv", types_out + types2); write("results-reasons.csv", reasons_out + reasons2)
    write("results-templates.csv", tmpl_out + tmpl2)
    write("results-repair.csv", [dict(model=m, sent_back=sum(o.values()), **{k: o[k] for k in ("withdrawn", "compliant", "not_assessable", "violation")})
                                 for m, o in repair.items()])
    for r in tests + tests2: print({k: (float(v) if isinstance(v, np.floating) else v) for k, v in r.items()})
