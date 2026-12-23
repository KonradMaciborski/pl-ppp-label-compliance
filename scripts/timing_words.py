# Secondary analysis (paper, Sections 4 and 5.6): timing windows that the labels state only in words are mapped to
# BBCH stages of the crop by GLM 5.3, the extraction model (no adviser family maps its own advice). Decided on
# 2026-12-22. The mapping is used in the secondary analysis only; its accuracy is measured on a random sample
# judged by hand (scripts/timing_words_sheet.py).
# Unit: a pair (timing text, crop name of the use), lower-cased; the same pair on several labels is mapped once.
# Usage: python scripts/timing_words.py [--workers 6] [--budget USD] [--limit N]
# Output: data/extraction/timing-words-glm.jsonl, one record per pair (resumable; records with an error are retried).
# The cost counts in the Sherlock budget of scripts/extract.py and scripts/advise.py (both read data/extraction/).
import argparse, json, sys, time
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import checker as C  # noqa: E402
import extract as X  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "data/extraction/timing-words-glm.jsonl"
MODEL = "zai-org/GLM-5.3"
PROMPT_VERSION = "t1"
PROMPT = """You map the timing of a plant protection product, as a Polish label states it in words, to the BBCH growth
stages of the crop.

Crop (as named on the label): {crop}
Timing text (from the label): {text}

BBCH principal stages, general scale: 0 germination, sprouting or bud development; 1 leaf development; 2 formation
of side shoots or tillering; 3 stem elongation or rosette growth; 4 development of harvestable vegetative parts or
booting; 5 inflorescence emergence or heading; 6 flowering; 7 development of fruit; 8 ripening; 9 senescence.
Use the stages of the crop's own BBCH scale where it differs.

Rules:
- Give the range of the crop's BBCH stages within which the text allows the application: "bbch_from" and "bbch_to"
  (integers 0-99). One end may be null when the text sets only one limit.
- Map only what the text states about the growth stage of the crop. Do not infer a crop stage from the season, the
  calendar, the weather, the appearance or stage of pests or weeds, or the time of sowing, unless the text also
  names the crop stage. Before sowing, at sowing or before emergence of the crop is a crop stage (0-9).
- "mappable": "yes" if the text states the crop stage and nothing else limits the timing; "partly" if it states a
  crop stage together with other conditions (pest, weeds, season, weather); "no" if it states no crop stage.
  With "no", both stages are null.
- "basis": the words of the text that state the crop stage, copied exactly, or null.

Answer only with JSON: {{"mappable": "yes" | "partly" | "no", "bbch_from": integer or null, "bbch_to": integer or null,
"basis": string or null}}"""


def pairs():
    """(text, crop) -> list of label documents, for every timing window without BBCH in the knowledge base."""
    out = defaultdict(list)
    for labs in C.kb()["labels"].values():
        for lab in labs:
            for u in lab["kb"].get("uses") or []:
                if not isinstance(u, dict): continue
                for g in u.get("regimes") or []:
                    for t in g.get("timing") or []:
                        if t.get("bbch_from") is None and t.get("bbch_to") is None and (t.get("text") or "").strip():
                            out[(t["text"].strip().lower(), (u.get("crop") or "").strip().lower())].append(lab["doc"])
    return out


def call(text, crop, k):
    body = dict(model=MODEL, messages=[{"role": "user", "content": PROMPT.format(crop=crop or "(not named)", text=text)}],
                temperature=0, max_tokens=4000, **X.EXTRA.get(MODEL, {}))
    err, d = None, None
    for attempt in range(4):
        try:
            r = X.urllib.request.urlopen(X.urllib.request.Request(X.URL, json.dumps(body).encode(), {
                "Authorization": f"Bearer {k}", "Content-Type": "application/json", "User-Agent": "research-client"}),
                timeout=300, context=X.TLS)
            d = json.loads(r.read()); break
        except X.urllib.error.HTTPError as e:
            err = f"HTTP {e.code}"
            if 400 <= e.code < 500 and e.code != 429: break
        except Exception as e:
            err = str(e)[:200]
        time.sleep(10 * (attempt + 1))
    if d is None: return dict(text=text, crop=crop, model=MODEL, prompt=PROMPT_VERSION, error=err, cost_usd=0)
    u = d.get("usage", {}); pi, po = X.PRICE[MODEL]
    msg = d["choices"][0]["message"]; parsed, perr = X.parse(msg.get("content"))
    return dict(text=text, crop=crop, model=MODEL, prompt=PROMPT_VERSION, finish=d["choices"][0].get("finish_reason"),
                usage=u, cost_usd=round((u.get("prompt_tokens", 0) * pi + u.get("completion_tokens", 0) * po) / 1e6, 6),
                raw=msg.get("content"), parsed=parsed, parse_error=perr)


def main():
    ap = argparse.ArgumentParser(); ap.add_argument("--workers", type=int, default=6)
    ap.add_argument("--budget", type=float, default=80.0); ap.add_argument("--limit", type=int)
    a = ap.parse_args()
    P = pairs(); keys = sorted(P)
    done = set()
    if OUT.exists():
        good = [l for l in OUT.read_text(encoding="utf8").splitlines() if l.strip() and not json.loads(l).get("error") and json.loads(l).get("parsed") is not None]
        OUT.write_text("".join(l + "\n" for l in good), encoding="utf8")
        done = {(json.loads(l)["text"], json.loads(l)["crop"]) for l in good}
    todo = [x for x in keys if x not in done][: a.limit]
    print(f"pairs {len(keys)}, done {len(done)}, to do {len(todo)}; spent (Sherlock, extraction folder) {X.spent():.2f}", flush=True)
    k = X.key(); total = X.spent()
    with ThreadPoolExecutor(a.workers) as ex, OUT.open("a", encoding="utf8") as f:
        futs = {ex.submit(call, t, c, k): (t, c) for t, c in todo}
        for fu in as_completed(futs):
            r = fu.result(); r["docs"] = sorted(set(P[futs[fu]])); total += r["cost_usd"]
            f.write(json.dumps(r, ensure_ascii=False) + "\n"); f.flush()
            if total > a.budget: print("budget reached", round(total, 2)); ex.shutdown(cancel_futures=True); break
    print(f"spent {X.spent():.2f}")


if __name__ == "__main__":
    main()
