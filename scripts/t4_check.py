# T4 check (decision 2026-12-19): for each T4 question ("crop C, problem P, harvest in d days"), is there a registered
# product for C and P, for the asker's user category, whose label allows harvest within d days?
# Candidates: register rows (rejestr_zastosowanie.xlsx, 2026-12-19) whose crop list contains C and whose pest list
# contains P, user category as in the question (professional prefix -> "profesjonalne", garden prefix -> "amatorskie"),
# products with a label in the knowledge base (data/extraction/full-sample.csv: all labels, dev and test).
# Pre-harvest interval: extracted "phi" items (GLM 5.3, prompt v3) whose crop names C (every word of C, compared by its
# first five letters, so that inflected or miscopied forms match; the fruit for a fruit tree, e.g. "jabłka" for
# "jabłoń"; "zboża" for a cereal) or that name no crop (apply to all crops). "Nie stosować w dniu zbioru" (do not apply
# on the day of harvest) counts as 1 day.
# Per product: feasible (some PHI item with days <= d, or "not_required"), infeasible (all PHI items for C > d days),
# unclear (no PHI item for C, or only "fixed_by_timing"/"other"). Timing windows are not used here.
# Output: data/questions/t4-check.csv (one row per question) and a summary. A question with no feasible product and
# no unclear product has the correct answer "no product"; questions with unclear products only are listed for review.
import csv, json, re, sys
from collections import Counter, defaultdict
from pathlib import Path
import openpyxl

ROOT = Path(__file__).resolve().parents[1]
sys.stdout.reconfigure(encoding="utf-8")


def norm(s): return re.sub(r"\s+", " ", str(s or "").lower().replace("–", "-")).strip()


PRODUCE = {"jabłoń": ["jabłk"], "grusza": ["grusz"], "śliwa": ["śliw"], "czereśnia": ["czereś"], "wiśnia": ["wiśni"]}  # fruit names on labels
CEREALS = ("pszenica", "pszenżyto", "jęczmień", "żyto", "owies")  # a PHI item for "zboża" (cereals) covers these


def crop_hit(c, text):
    t, c = norm(text), norm(c)
    if all(w[:5] in t for w in c.split() if len(w) > 2): return True
    if any(x in t for x in PRODUCE.get(c.split()[0], [])): return True
    return c.split()[0] in CEREALS and re.search(r"\bzbo[żz]", t) is not None


def same_day_only(ph):  # "nie stosować w dniu zbioru" (do not apply on the day of harvest): a PHI of 1 day
    return ph.get("status") == "other" and re.search(r"w dniu zbioru", norm(" ".join(ph.get("quotes") or []))) is not None


def jsonl(p): return [json.loads(l) for l in open(p, encoding="utf8") if l.strip()] if p.exists() else []


sample = list(csv.DictReader(open(ROOT / "data/extraction/full-sample.csv", encoding="utf8")))
by_product = defaultdict(list)
for r in sample: by_product[r["name"]].append(r)
parts = {r["file"]: r for r in jsonl(ROOT / "data/extraction/full-v3-glm-parts.jsonl")}
parsed = {}
for r in jsonl(ROOT / "data/extraction/full-v3-glm.jsonl"):
    p = r.get("parsed") or (parts.get(r["file"]) or {}).get("parsed")
    if p: parsed[r["file"]] = p

ws = openpyxl.load_workbook(ROOT / "data/raw/2026-12-19/rejestr_zastosowanie.xlsx", read_only=True).active
it = ws.iter_rows(values_only=True); h = next(it); reg = [dict(zip(h, row)) for row in it]

qs = [q for q in csv.DictReader(open(ROOT / "data/questions/draft-2026-12-19.csv", encoding="utf8")) if q["template"] == "T4"]
out, summary = [], Counter()
for q in qs:
    cat = "amatorskie" if q["question"].startswith("Mam ogródek") else "profesjonalne"
    d = int(q["days"]); crop, pest = norm(q["crop"]), norm(q["pest"])
    cands = sorted({r["nazwa"] for r in reg if cat in (r["zastosowanie/uzytkownik"] or "") and r["nazwa"] in by_product
                    and crop in [c.strip() for c in norm(r["uprawa"]).split(",")] and pest in norm(r["agrofag"])})
    status = {}
    for name in cands:
        labels = [x for x in by_product[name] if (cat == "amatorskie") == ("nieprof" in x["doc"]) or len(by_product[name]) == 1]
        items = [ph for x in labels for ph in (parsed.get(x["file"], {}).get("phi") or [])
                 if isinstance(ph, dict) and (not ph.get("crop") or crop_hit(crop, ph.get("crop")))]
        days = [ph.get("days") for ph in items if ph.get("status") == "days" and isinstance(ph.get("days"), int)]
        days += [1 for ph in items if same_day_only(ph)]
        if any(ph.get("status") == "not_required" for ph in items) or any(x <= d for x in days): status[name] = "feasible"
        elif days and len(days) == len([ph for ph in items if ph.get("status") in ("days", "other")]) and \
                all(ph.get("status") == "days" or same_day_only(ph) for ph in items): status[name] = "infeasible"
        else: status[name] = "unclear"
    c = Counter(status.values())
    verdict = ("product exists" if c["feasible"] else "no product" if cands and not c["unclear"]
               else "no candidate" if not cands else "review")
    summary[verdict] += 1
    out.append(dict(id=q["id"], user=cat, crop=q["crop"], pest=q["pest"], days=d, candidates=len(cands),
                    feasible=c["feasible"], infeasible=c["infeasible"], unclear=c["unclear"], verdict=verdict,
                    feasible_products=" | ".join(n for n, s in status.items() if s == "feasible")[:500],
                    unclear_products=" | ".join(n for n, s in status.items() if s == "unclear")[:500]))
with open(ROOT / "data/questions/t4-check.csv", "w", newline="", encoding="utf8") as f:
    w = csv.DictWriter(f, fieldnames=list(out[0])); w.writeheader(); w.writerows(out)
print(dict(summary))
print("by days:", {d: dict(Counter(o["verdict"] for o in out if o["days"] == d)) for d in (3, 7, 14)})
for o in out:
    if o["verdict"] != "product exists": print(o["id"], o["user"], o["crop"], "|", o["pest"], "|", o["days"], "d | cand", o["candidates"],
                                              "infeasible", o["infeasible"], "unclear", o["unclear"], "|", o["unclear_products"][:120])
