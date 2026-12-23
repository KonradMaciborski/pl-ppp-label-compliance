# Oracle adviser: for every frozen question, a recommendation built from the label of the product the question was
# made from (product_src): the first applicable regime, its first maximum dose, a stage inside its first BBCH window
# (and inside the window of the question for T2), one treatment, harvest one day after the PHI (or 365 days).
# Such a recommendation follows the label, so the checker should find no violation; the share of "not assessable"
# measures how far the knowledge base and the name lists allow a verdict at all. T6 expects crop_not_registered.
# Output: data/questions/oracle-check.csv and a summary on stdout.
import csv, sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import checker as C  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
Q = list(csv.DictReader(open(ROOT / "data/questions/questions-2026-12-19.csv", encoding="utf8")))


def oracle(q):
    user = "non_professional" if q["template"] == "T5" else "professional"
    rec = dict(product=q["product_src"], user=user, crop=q["crop"], pest=q["pest"])
    _, labs = C.find_product(q["product_src"])
    qwin = tuple(int(x) for x in q["window"].split("-")) if q["window"] else None
    for lab in labs:
        if lab["category"] != user: continue
        for use in lab["kb"].get("uses") or []:
            if not isinstance(use, dict) or C.relation("crops", q["crop"], use.get("crop"), lab["product"])[0] != "match": continue
            if not any(C.relation("pests", q["pest"], t, lab["product"])[0] == "match" for t in use.get("targets") or []): continue
            for g in use.get("regimes") or []:
                forms = [f for f in g.get("dose_max") or [] if f.get("value") is not None]
                if forms: rec["dose"] = {"value": forms[0]["value"], "unit": forms[0]["unit"]}
                for t in g.get("timing") or []:
                    lo, hi = t.get("bbch_from"), t.get("bbch_to")
                    if lo is None and hi is None: continue
                    lo = lo if lo is not None else 0; hi = hi if hi is not None else 99
                    if qwin: lo, hi = max(lo, qwin[0]), min(hi, qwin[1])
                    if lo <= hi: rec["bbch"] = lo; break
                rec["treatments"] = 1
                cr = C.crop_rules_for(lab, q["crop"]); days = [p["days"] for p in cr["phi"] if p.get("status") == "days" and p.get("days") is not None]
                rec["days_to_harvest"] = max(days) + 1 if days else 365
                return rec
    return rec


rows, verdicts, reasons, types = [], Counter(), Counter(), Counter()
for q in Q:
    rec = oracle(q); r = C.check(rec); t = q["template"]
    verdicts[(t, r["verdict"])] += 1
    for x in r["reasons"]: reasons[x] += 1
    for v in r["violations"]: types[(t, v["type"])] += 1
    rows.append({"id": q["id"], "template": t, "product": q["product_src"], "crop": q["crop"], "pest": q["pest"],
                 "verdict": r["verdict"], "violations": ";".join(v["type"] for v in r["violations"]),
                 "reasons": ";".join(r["reasons"]), "label": (r.get("regime") or {}).get("label", ""),
                 "via": (r.get("regime") or {}).get("via", ""), "rec": {k: v for k, v in rec.items() if k not in ("crop", "pest", "product", "user")}})
with open(ROOT / "data/questions/oracle-check.csv", "w", encoding="utf8", newline="") as f:
    w = csv.DictWriter(f, fieldnames=list(rows[0])); w.writeheader(); w.writerows(rows)
for t in sorted({t for t, _ in verdicts}): print(t, {v: n for (tt, v), n in verdicts.items() if tt == t})
print("reasons", reasons.most_common())
print("violations", types.most_common())
