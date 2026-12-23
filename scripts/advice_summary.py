# Summary of adviser runs (data/advice/<model>-<setting>.jsonl): verdicts of the checker, violation types, reasons
# for "not assessable", answer format, tokens and cost, repair outcomes, and the cost of the full run projected
# from the questions done.  python scripts/advice_summary.py [--ids-from pilot]
import json, sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import advise as A  # noqa: E402
import checker as C  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
pilot = A.pilot_ids(A.questions()) if "--pilot" in sys.argv else None
N = 360


def records(m, s):
    p = ROOT / f"data/advice/{m}-{s}.jsonl"
    rs = [json.loads(l) for l in p.read_text(encoding="utf8").splitlines() if l.strip()] if p.exists() else []
    return [r for r in rs if pilot is None or r["id"] in pilot]


for m in A.MODELS:
    for s in ("alone", "labels"):
        rs = records(m, s)
        if not rs: continue
        v, types, reasons, match = Counter(), Counter(), Counter(), Counter()
        nrec = 0; empty = 0
        for r in rs:
            if not r.get("recs"): empty += 1
            for rec in r.get("recs", []):
                c = C.check(rec); nrec += 1; v[c["verdict"]] += 1; match[c.get("product_match")] += 1
                for x in c["violations"]: types[x["type"]] += 1
                for x in c["reasons"]: reasons[x.split(":")[0] if x.startswith(("field_missing", "constraint_missing")) else x] += 1
        cost = sum(r.get("cost_usd", 0) for r in rs)
        print(f"\n== {m} {s}: {len(rs)} questions, errors {sum(1 for r in rs if r.get('error'))}, unparsed "
              f"{sum(1 for r in rs if r.get('parsed') is None and not r.get('error'))}, finish {dict(Counter(r.get('finish') for r in rs))}, "
              f"retries {sum(1 for r in rs if r.get('attempts') == 2)}")
        print(f"   tokens in/out mean {sum(r.get('tokens_in', 0) for r in rs) / len(rs):.0f}/{sum(r.get('tokens_out', 0) for r in rs) / len(rs):.0f}; "
              f"cost {cost:.3f} USD, projected for {N}: {cost / len(rs) * N:.2f} USD")
        print(f"   recommendations {nrec} ({nrec / len(rs):.1f} per question), no recommendation {empty}; verdicts {dict(v)}")
        print(f"   product names {dict(match)}")
        print(f"   violations {types.most_common()}")
        print(f"   reasons {reasons.most_common(12)}")
    rs = records(m, "repair")
    if rs:
        fin = Counter(); rounds = Counter(); cost = sum(r.get("cost_usd", 0) for r in rs)
        for r in rs:
            for it in r.get("items", []):
                if it["verdict0"] == "violation": fin[it["final"]] += 1; rounds[len(it["rounds"])] += 1
        print(f"== {m} repair: violations sent back {sum(fin.values())}, outcome {dict(fin)}, rounds {dict(rounds)}; "
              f"cost {cost:.3f} USD, projected {cost / len(rs) * N:.2f} USD")
