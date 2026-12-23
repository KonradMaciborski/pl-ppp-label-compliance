# Evaluates extraction runs (pilot and full) without a human key; the manual reviews are in data/review/.
# Usage: python scripts/pilot_eval.py run1 [run2] [--sample data/extraction/full-sample.csv] [--split dev|test]
# --sample: document table (type,name,doc,file[,split]); default pilot-sample.csv. Only its documents are evaluated
# (so labels excluded there, e.g. parallel trade, are dropped). --split: only documents of that split.
# Documents without a parsed answer are replaced by the merged record of <run>-parts.jsonl when it exists
# (extract_parts.py); their cost is the sum of both attempts. Register diffs: <run>[-<split>]-register-diffs.tsv.
# 1. parse rate, finish reasons, tokens, cost;
# 2. grounding: is each quote verbatim in the label text (stated page / any page); if not, are >=90% of its word
#    5-grams on one page (quote stitched from table cells); do the extracted numbers
#    (max dose, BBCH, PHI days, treatments) occur in their quote;
# 3. agreement between two runs per document (sets of max doses, BBCH ranges, PHI days);
# 4. register check (only register rows of the label's user category): for each register row (rejestr_zastosowanie.xlsx, same day) with a parsable max dose or BBCH range,
#    is there an extracted use for that crop with the same value. Crop match: register crop name contained in the
#    extracted crop text (both lowercased); rows naming several crops and rows for both user categories: see regcheck. Disagreements are listed for manual review, not judged here.
import csv, json, re, sys
from collections import Counter, defaultdict
from pathlib import Path
import openpyxl

ROOT = Path(__file__).resolve().parents[1]
sys.stdout.reconfigure(encoding="utf-8")


def norm(s):
    s = (s or "").lower().replace("­", "").replace("–", "-").replace("—", "-")
    s = re.sub(r"-\s*\n\s*", "", s)
    return re.sub(r"\s+", " ", s).strip()


def num(x):
    try: return float(str(x).replace(",", "."))
    except Exception: return None


def fmt(v):  # 1.8 -> {"1,8", "1.8"}; 2.0 -> {"2", "2,0", "2.0"}
    v = float(v); out = {f"{v:g}".replace(".", ","), f"{v:g}"}
    if v == int(v): out |= {f"{int(v)},0", f"{int(v)}.0"}
    return out


def opt(name, default=None):
    return sys.argv[sys.argv.index(name) + 1] if name in sys.argv else default


SAMPLE, SPLIT = Path(opt("--sample", ROOT / "data/extraction/pilot-sample.csv")), opt("--split")
sample = {r["file"]: r for r in csv.DictReader(open(SAMPLE, encoding="utf8")) if not SPLIT or r.get("split") == SPLIT}


def jsonl(p):
    return [json.loads(l) for l in p.read_text(encoding="utf8").split("\n") if l.strip()] if p.exists() else []


def load(run):
    d = ROOT / "data/extraction"; parts = {r["file"]: r for r in jsonl(d / f"{run}-parts.jsonl")}; out = []
    for r in jsonl(d / f"{run}.jsonl"):
        if r["file"] not in sample: continue
        p = parts.get(r["file"])
        if not r.get("parsed") and p:
            u = Counter(r.get("usage") or {})
            for x in p["parts"]: u.update({k: v for k, v in (x.get("usage") or {}).items() if isinstance(v, int)})
            r = dict(r, parsed=p["parsed"], finish=f"parts:{'ok' if p['all_parts_parsed'] else 'failed'}", usage=dict(u),
                     cost_usd=(r.get("cost_usd") or 0) + p["cost_usd"], error=None)
        out.append(r)
    return out


texts = {}
for l in (ROOT / "data/processed/pdf-text.jsonl").read_text(encoding="utf8").split("\n"):
    if l.strip():
        d = json.loads(l)
        if d["file"] in sample: texts[d["file"]] = [norm(p) for p in d["pages"]]


def quotes(it):  # v1: "quote" (string); v2: "quotes" (list of verbatim fragments)
    q = it.get("quotes") if isinstance(it.get("quotes"), list) else [it.get("quote")]
    return [x for x in q if isinstance(x, str) and x.strip()]


def regimes(u):  # v3: a use has a list "regimes"; v1/v2: the use itself is the only regime
    return [r for r in u.get("regimes") or [] if isinstance(r, dict)] if "regimes" in u else [u]


def doses(u):  # list of (value, unit) over all regimes; v3: dose_max is a list of {value, unit}
    out = []
    for r in regimes(u):
        dm = r.get("dose_max")
        if isinstance(dm, list): out += [(num(d.get("value")), d.get("unit")) for d in dm if isinstance(d, dict)]
        else: out.append((num(dm), r.get("dose_max_unit")))
    return [d for d in out if d[0] is not None]


def windows(u):  # v1: bbch_from/bbch_to on the use; v2: list "timing"; v3: "timing" in each regime
    out = []
    for r in regimes(u):
        if isinstance(r.get("timing"), list): out += [(t.get("bbch_from"), t.get("bbch_to")) for t in r["timing"] if isinstance(t, dict)]
        else: out.append((r.get("bbch_from"), r.get("bbch_to")))
    return out


def squash(s): return re.sub(r"\s+", "", norm(s))


def items(p):
    for key in ("uses", "season_limits", "phi", "feed_phi", "bee_restrictions", "buffer_zones"):
        for it in p.get(key) or []:
            if not isinstance(it, dict): continue
            if key != "uses": yield key, it; continue
            for rg in regimes(it):
                yield "uses", rg
                for t in rg.get("timing") or []:
                    if isinstance(t, dict): yield "timing", t
    if isinstance(p.get("reentry_hours_humans"), dict): yield "reentry", p["reentry_hours_humans"]


def report(run):
    rows = load(run); ok = [r for r in rows if r.get("parsed")]
    cost = sum(r.get("cost_usd", 0) for r in rows)
    tin = sum(r.get("usage", {}).get("prompt_tokens", 0) for r in rows); tout = sum(r.get("usage", {}).get("completion_tokens", 0) for r in rows)
    print(f"\n=== {run}: {len(rows)} docs, parsed {len(ok)}, finish {dict(Counter(r.get('finish') for r in rows))}, "
          f"errors {sum(1 for r in rows if r.get('error'))}")
    print(f"cost {cost:.3f} USD ({cost / max(len(rows), 1) * 100:.2f} cents/doc), tokens in {tin}, out {tout}, "
          f"median s {sorted(r.get('seconds', 0) for r in rows)[len(rows) // 2]}")
    g = Counter(); bad = []
    for r in ok:
        pages = texts[r["file"]]
        for key, it in items(r["parsed"]):
            qs = quotes(it)
            if not qs: g["no_quote"] += 1; continue
            g["items"] += 1; allq = " ".join(norm(x) for x in qs); item_ok = True
            for i, raw in enumerate(qs):
                q = norm(raw); g["quotes"] += 1; pg = it.get("page")
                if i == 0 and isinstance(pg, int) and 1 <= pg <= len(pages) and q in pages[pg - 1]: g["on_page"] += 1
                elif any(q in x for x in pages): g["other_page"] += 1
                else:
                    g["not_found"] += 1; item_ok = False; w = q.split(); grams = [" ".join(w[j:j + 5]) for j in range(max(1, len(w) - 4))]
                    if max(sum(x in pg_ for x in grams) / len(grams) for pg_ in pages) >= 0.9: g["stitched"] += 1
                    else: bad.append((r["name"], key, raw[:120]))
            g["items_all_verbatim"] += item_ok; q = allq
            if key == "uses":
                for v, unit in doses(it):
                    g["num_dose"] += 1; g["num_dose_in_quote"] += any(x in q for x in fmt(v))
                    if unit: g["unit"] += 1; g["unit_in_quote"] += squash(unit) in squash(allq)
            checks = {"uses": ["treatments_max"] + ([] if "timing" in it else ["bbch_from", "bbch_to"]),
                      "timing": ["bbch_from", "bbch_to"], "phi": ["days"], "season_limits": ["treatments_max"]}.get(key, [])
            for f in checks:
                v = it.get(f)
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    g[f"num_{f}"] += 1
                    if any(s in q for s in fmt(v)): g[f"num_{f}_in_quote"] += 1
    print(f"items with evidence {g['items']} (without {g['no_quote']}), all fragments verbatim {g['items_all_verbatim']}; "
          f"dose unit as written in quote {g['unit_in_quote']}/{g['unit']}")
    print(f"fragments {g['quotes']}: verbatim on stated page {g['on_page']}, verbatim elsewhere (other page or later fragment) {g['other_page']}, "
          f"not verbatim {g['not_found']} (of these stitched from verbatim pieces, >=90% of word 5-grams on one page: {g['stitched']})")
    for f in ["dose", "bbch_from", "bbch_to", "treatments_max", "days"]:
        if g[f"num_{f}"]: print(f"  value in its quote: {f} {g[f'num_{f}_in_quote']}/{g[f'num_{f}']}")
    for b in bad[:8]: print("  not found:", b)
    return {r["file"]: r["parsed"] for r in ok}


def sig(p):
    uses = [u for u in p.get("uses") or [] if isinstance(u, dict)]
    return {"dose_max": {(v, squash(unit)) for u in uses for v, unit in doses(u)},
            "bbch": {w for u in uses for w in windows(u) if w != (None, None)},
            "phi": {it.get("days") for it in p.get("phi") or [] if isinstance(it, dict) and it.get("days") is not None},
            "n_uses": len(uses)}


def agree(a, b, na, nb):
    print(f"\n=== agreement {na} vs {nb} (documents parsed by both: {len(set(a) & set(b))})")
    for k in ["dose_max", "bbch", "phi"]:
        same = jac = n = 0
        for f in set(a) & set(b):
            x, y = sig(a[f])[k], sig(b[f])[k]
            if not x and not y: continue
            n += 1; same += x == y; jac += len(x & y) / len(x | y)
        print(f"  {k}: identical sets {same}/{n}, mean Jaccard {jac / max(n, 1):.2f}")
    print("  uses per doc:", sum(sig(a[f])["n_uses"] for f in set(a) & set(b)), "vs", sum(sig(b[f])["n_uses"] for f in set(a) & set(b)))


def register():
    ws = openpyxl.load_workbook(ROOT / "data/raw/2026-12-19/rejestr_zastosowanie.xlsx", read_only=True).active
    names = {r["name"] for r in sample.values()}; reg = defaultdict(list); it = ws.iter_rows(values_only=True); h = next(it)
    for row in it:
        r = dict(zip(h, row))
        if r["nazwa"] in names: reg[r["nazwa"]].append(r)
    return reg


def crops_of(x):  # register crop field: a comma-separated list of crops (commas inside parentheses kept)
    out, depth, cur = [], 0, ""
    for ch in norm(x):
        depth += (ch == "(") - (ch == ")")
        if ch == "," and depth == 0: out.append(cur.strip()); cur = ""
        else: cur += ch
    return [c for c in out + [cur.strip()] if c]


def regcheck(ext, run, reg):
    # A register row is checked against the labels of its product and user category. A row for both categories
    # ("amatorskie / profesjonalne") is checked against the professional label when the product has one in the sample
    # (a non-professional label covers only some uses), otherwise against the non-professional label. A row naming
    # several crops agrees only if every crop is found among the extracted uses and every crop has the row's value.
    c = Counter(); diffs = []
    has_prof = {sample[f]["name"] for f in ext if "nieprof" not in sample[f]["doc"]}
    for f, p in ext.items():
        name = sample[f]["name"]; uses = [u for u in p.get("uses") or [] if isinstance(u, dict)]
        cat = "amatorskie" if "nieprof" in sample[f]["doc"] else "profesjonalne"  # register: profesjonalne / amatorskie
        for r in reg.get(name, []):
            user = r["zastosowanie/uzytkownik"] or ""
            if cat not in user: c["other_category"] += 1; continue
            if cat == "amatorskie" and "profesjonalne" in user and name in has_prof: c["checked_on_prof_label"] += 1; continue
            crops = crops_of(r["uprawa"]); cands = [[u for u in uses if cr in norm(u.get("crop"))] for cr in crops]
            found = bool(crops) and all(cands); cand = [u for cd in cands for u in cd]
            m = re.search(r"maksymalna(?:\s*/\s*zalecana)?\s+dawka[^:]*:\s*([\d,\.]+)\s*([^\s\.;_]+)", norm(r["dawka"]))
            if m:
                c["dose_rows"] += 1; v = num(m[1])
                if not found: c["dose_no_crop"] += 1
                elif all(any(x == v for u in cd for x, _ in doses(u)) for cd in cands):
                    c["dose_match"] += 1
                    c["dose_unit_match"] += all(any(x == v and squash(un) == squash(m[2]) for u in cd for x, un in doses(u)) for cd in cands)
                else: c["dose_diff"] += 1; diffs.append((name, r["uprawa"], "dose", m[0][:80], sorted({f"{x} {un}" for u in cand for x, un in doses(u)})))
            b = re.search(r"bbch\s*(\d{1,2})\s*-\s*(\d{1,2})", norm(r["termin"]))
            if b:
                c["bbch_rows"] += 1; v = (int(b[1]), int(b[2]))
                if not found: c["bbch_no_crop"] += 1
                elif all(any(v in windows(u) for u in cd) for cd in cands): c["bbch_match"] += 1
                else: c["bbch_diff"] += 1; diffs.append((name, r["uprawa"], "bbch", v, sorted({w for u in cand for w in windows(u)}, key=str)))
    print(f"(rows for both user categories checked on the professional label only: {c['checked_on_prof_label']}; "
          f"rows naming several crops: counted as one row)")
    print(f"\n=== register check {run} (rows of the other user category skipped: {c['other_category']}): "
          f"rows with max dose {c['dose_rows']}: same value {c['dose_match']} (and same unit {c['dose_unit_match']}), "
          f"different {c['dose_diff']}, crop not found {c['dose_no_crop']}; with BBCH range {c['bbch_rows']}: same {c['bbch_match']}, "
          f"different {c['bbch_diff']}, crop not found {c['bbch_no_crop']}")
    out = ROOT / "data/extraction" / f"{run}{'-' + SPLIT if SPLIT else ''}-register-diffs.tsv"
    out.write_text("\n".join("\t".join(map(str, d)) for d in diffs) + "\n", encoding="utf8")
    for d in diffs[:6]: print("  ", d)


runs = [a for i, a in enumerate(sys.argv[1:], 1) if not a.startswith("--") and not sys.argv[i - 1].startswith("--")]; ext = {r: report(r) for r in runs}
if len(runs) == 2: agree(ext[runs[0]], ext[runs[1]], *runs)
reg = register()
print("\nregister rows for sampled products:", sum(map(len, reg.values())), "products found:", len(reg), "of", len({r['name'] for r in sample.values()}))
for r in runs: regcheck(ext[r], r, reg)
