# Long labels in parts: for every document of a run without a parsed answer (cut by the token limit or invalid JSON),
# split the pages into parts of at most MAX_CHARS characters with one page of overlap, extract each part with the
# "v3-part" prompt (original page numbers kept) and merge the parts.
# Usage: python scripts/extract_parts.py <run-name> [--budget USD] [--workers N] | <run-name> --remerge
# Output: data/extraction/<run-name>-parts.jsonl (one merged record per document, with the records of all parts).
# Merge: product_name and user_category from the first part that states them; lists concatenated; an item equal to an
# earlier item of the same section (after lower-casing and collapsing white space; the overlap page read twice) is kept
# once. Items that differ in any field are all kept: a duplicate does not change what the checker allows, a lost item does.
# (Until 2026-12-19 items were compared by their first fragment only, which dropped distinct uses that start with the same
# sentence; --remerge rebuilds the merged records from the stored parts without API calls. --remerge also re-parses a
# part whose answer is invalid JSON only because of a comma before ] or } (Baltazar 250 SC, the same defect twice at
# temperature 0); the record keeps the original error and the note "repaired".)
# Resumable.
import json, re, sys
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent))
import extract

ROOT = extract.ROOT; MAX_CHARS = 12000
LISTS = ["resistance_groups", "uses", "season_limits", "phi", "feed_phi", "bee_restrictions", "buffer_zones"]


def parts(pages):
    out, start = [], 0
    while start < len(pages):
        end, size = start, 0
        while end < len(pages) and (end == start or size + len(pages[end]) <= MAX_CHARS):
            size += len(pages[end]); end += 1
        out.append((start, end))
        if end >= len(pages): break
        start = end - 1 if end - 1 > start else end  # one page of overlap
    return out


def drop_trailing_commas(t):  # remove a comma that directly precedes ] or } outside strings; changes no content
    out, in_str, esc = [], False, False
    for i, ch in enumerate(t):
        if in_str:
            if esc: esc = False
            elif ch == "\\": esc = True
            elif ch == '"': in_str = False
            out.append(ch); continue
        if ch == '"': in_str = True
        elif ch == "," and t[i + 1:].lstrip()[:1] in ("]", "}"): continue
        out.append(ch)
    return "".join(out)


def signature(it):
    return re.sub(r"\s+", " ", json.dumps(it, ensure_ascii=False, sort_keys=True)).strip().lower()


def first_quote(it):  # earlier merge key, kept only to report what --remerge changes
    if isinstance(it, str): return it
    q = it.get("quotes") or [x for r in it.get("regimes") or [] if isinstance(r, dict) for x in (r.get("quotes") or [])[:1]]
    return re.sub(r"\s+", " ", str(q[0] if q else json.dumps(it, ensure_ascii=False, sort_keys=True))).strip().lower()


def merge(answers):
    m = {"product_name": None, "user_category": None, "reentry_hours_humans": None, **{k: [] for k in LISTS}}; seen = set()
    for a in answers:
        for k in ("product_name", "user_category", "reentry_hours_humans"):
            if m[k] is None and a.get(k) is not None: m[k] = a[k]
        for k in LISTS:
            for it in a.get(k) or []:
                sig = (k, signature(it))
                if sig not in seen: seen.add(sig); m[k].append(it)
    return m


def run_doc(model, doc, k):
    recs = []
    for s, e in parts(doc["pages"]):
        recs.append(extract.call(model, dict(doc, pages=doc["pages"][s:e], first_page=s + 1), k, "v3-part"))
        recs[-1]["pages"] = [s + 1, e]
    ok = all(r.get("parsed") for r in recs)
    return dict(file=doc["file"], name=doc["name"], sha256=doc["sha256"], model=model, prompt="v3-part", n_parts=len(recs),
                all_parts_parsed=ok, cost_usd=round(sum(r.get("cost_usd", 0) for r in recs), 6),
                parsed=merge([r["parsed"] for r in recs if r.get("parsed")]) if ok else None, parts=recs)


def main():
    run = sys.argv[1]
    if "--remerge" in sys.argv:
        out = ROOT / "data/extraction" / f"{run}-parts.jsonl"; recs = []
        for l in out.read_text(encoding="utf8").split("\n"):
            if not l.strip(): continue
            r = json.loads(l); old = len((r.get("parsed") or {}).get("uses") or [])
            for x in r["parts"]:  # a part whose only defect is a trailing comma is re-parsed from its stored answer
                if not x.get("parsed") and x.get("raw"):
                    parsed, err = extract.parse(drop_trailing_commas(x["raw"]))
                    if parsed is not None: x["parsed"] = parsed; x["repaired"] = "trailing commas removed"; x["parse_error_before_repair"] = x.get("parse_error")
            r["all_parts_parsed"] = all(x.get("parsed") for x in r["parts"])
            if r["all_parts_parsed"]: r["parsed"] = merge([x["parsed"] for x in r["parts"]])
            print(r["name"][:50], "uses", old, "->", len((r.get("parsed") or {}).get("uses") or []),
                  "(sum over parts:", sum(len((x.get("parsed") or {}).get("uses") or []) for x in r["parts"]), ")")
            recs.append(r)
        out.write_text("".join(json.dumps(r, ensure_ascii=False) + "\n" for r in recs), encoding="utf8"); return
    budget = float(sys.argv[sys.argv.index("--budget") + 1]) if "--budget" in sys.argv else 50.0
    workers = int(sys.argv[sys.argv.index("--workers") + 1]) if "--workers" in sys.argv else 2
    src = [json.loads(l) for l in (ROOT / "data/extraction" / f"{run}.jsonl").read_text(encoding="utf8").split("\n") if l.strip()]
    failed = {r["file"]: r["model"] for r in src if not r.get("parsed")}
    out = ROOT / "data/extraction" / f"{run}-parts.jsonl"
    done = {json.loads(l)["file"] for l in out.read_text(encoding="utf8").split("\n") if l.strip()} if out.exists() else set()
    texts = {}
    for l in (ROOT / "data/processed/pdf-text.jsonl").read_text(encoding="utf8").split("\n"):
        if l.strip():
            d = json.loads(l)
            if d["file"] in failed and d["file"] not in done: texts[d["file"]] = d
    print(run, "failed documents:", len(failed), "to do:", len(texts), flush=True)
    k = extract.key(); total = extract.spent()
    with ThreadPoolExecutor(workers) as ex:
        todo = list(texts.values())
        for i in range(0, len(todo), workers):
            if total > budget * 0.95: print("budget reached:", round(total, 3)); return
            for res in ex.map(lambda d: run_doc(failed[d["file"]], d, k), todo[i:i + workers]):
                total += res["cost_usd"]
                with out.open("a", encoding="utf8") as f: f.write(json.dumps(res, ensure_ascii=False) + "\n")
                print(res["name"][:50], "parts", res["n_parts"], "ok" if res["all_parts_parsed"] else "PART FAILED",
                      [p.get("finish") for p in res["parts"]], res["cost_usd"], flush=True)
    print("spent so far (all runs):", round(extract.spent(), 3))


if __name__ == "__main__":
    main()
