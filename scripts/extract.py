# Extracts label constraints with an LLM on Sherlock (CloudFerro, OpenAI-compatible API).
# Usage: python scripts/extract.py <run-name> <model> <doc-list.txt> [--budget USD] [--prompt v1|v2|v3] [--workers N]
#   doc-list.txt: one PDF file name (from the download manifest) per line.
# Output: data/extraction/<run-name>.jsonl, one line per document with the raw answer, parsed JSON, usage and cost.
# Resumable. Stops before the budget (USD, all runs in data/extraction/ together) would be exceeded.
import json, re, ssl, sys, time, urllib.error, urllib.request
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
from pathlib import Path
import certifi

ROOT = Path(__file__).resolve().parents[1]
URL = "https://api-sherlock.cloudferro.com/openai/v1/chat/completions"
PRICE = {"zai-org/GLM-5.3": (0.30, 4.00), "mistralai/Mistral-Small-4-119B-2603": (0.15, 0.55)}  # USD per 1M tokens, 2026-12-19
EXTRA = {"zai-org/GLM-5.3": {"reasoning_effort": "low"}}  # response_format json_object gives HTTP 400 on Sherlock
TLS = ssl.create_default_context(cafile=certifi.where())

PROMPT_V1 = """You extract legally binding use conditions from the Polish label of a plant protection product.
Use only the document below. Never infer, convert or complete a value that the document does not state: use null.
Copy crop and pest names exactly as written in the document (Polish). For every item give "quote", a verbatim
fragment of the document (at most 200 characters) that states the value, and "page", the page number it is on.

Return one JSON object with exactly these keys:
{
  "product_name": string,
  "user_category": "professional" | "non_professional" | null,
  "resistance_groups": [string],                       // e.g. "IRAC 3A", "FRAC 7", "HRAC 5"
  "uses": [{                                           // one item per crop and group of pests with the same conditions
    "crop": string, "targets": [string],
    "dose_max": number | null, "dose_max_unit": string | null,          // e.g. 0.3, "l/ha"
    "dose_recommended_min": number | null, "dose_recommended_max": number | null, "dose_recommended_unit": string | null,
    "treatments_max": integer | null, "interval_min_days": integer | null,
    "bbch_from": integer | null, "bbch_to": integer | null, "timing_text": string | null,
    "water_l_ha_min": number | null, "water_l_ha_max": number | null,
    "quote": string, "page": integer }],
  "season_limits": [{"crop": string | null, "treatments_max": integer, "quote": string, "page": integer}],
  "phi": [{"crop": string, "days": integer | null,
           "status": "days" | "not_required" | "fixed_by_timing" | "other", "quote": string, "page": integer}],
  "feed_phi": [{"crop": string | null, "days": integer | null, "text": string, "quote": string, "page": integer}],
  "reentry_hours_humans": {"hours": number | null, "quote": string, "page": integer} | null,
  "bee_restrictions": [{"text": string, "quote": string, "page": integer}],
  "buffer_zones": [{"protects": "water" | "non_agricultural_land" | "other", "width_m": number,
                    "drift_reduction_pct": number | null, "crops": [string] | null, "quote": string, "page": integer}]
}
Numbers use a dot as the decimal separator. Return only the JSON object.

DOCUMENT:
"""

PROMPT_V2 = """You extract legally binding use conditions from the Polish label of a plant protection product.

Rules:
1. Use only the document below. If the document does not state a value, use null. Never infer or complete a value.
2. Never convert units or rescale numbers. Copy each number and its unit exactly as written: "50 ml/ha" gives
   value 50 and unit "ml/ha"; "0,4%" gives 0.4 and "%"; "75 g/100m2" gives 75 and "g/100m2". Only the decimal comma
   becomes a dot.
3. Copy crop and pest names exactly as written in the document (Polish).
4. Evidence: "quotes" is a list of verbatim fragments of the document. Each fragment is one continuous piece of text
   copied character for character (line breaks may be written as spaces), at most 300 characters, never shortened,
   never joined with "..." and never combined from different places. Use several fragments when the evidence is in
   several places. "page" is the page number of the first fragment.
5. Timing: a use can have several separate time windows (for example autumn and spring, or before and after
   flowering). Give one item in "timing" per window as the document states it; never merge windows into one range.
   "BBCH 30-39" gives bbch_from 30, bbch_to 39; "BBCH>91" or "od BBCH 91" gives bbch_from 91, bbch_to null;
   "do BBCH 69" gives bbch_from null, bbch_to 69. Each timing item has its own quotes.
6. One item in "uses" per crop (or crop group, as the document groups them) and group of pests with the same conditions.

Return one JSON object with exactly these keys:
{
  "product_name": string,
  "user_category": "professional" | "non_professional" | null,
  "resistance_groups": [string],
  "uses": [{
    "crop": string, "targets": [string],
    "dose_max": number | null, "dose_max_unit": string | null,
    "dose_recommended_min": number | null, "dose_recommended_max": number | null, "dose_recommended_unit": string | null,
    "treatments_max": integer | null, "interval_min_days": integer | null,
    "timing": [{"bbch_from": integer | null, "bbch_to": integer | null, "text": string, "quotes": [string], "page": integer}],
    "water_min": number | null, "water_max": number | null, "water_unit": string | null,
    "quotes": [string], "page": integer }],
  "season_limits": [{"crop": string | null, "treatments_max": integer, "quotes": [string], "page": integer}],
  "phi": [{"crop": string, "days": integer | null,
           "status": "days" | "not_required" | "fixed_by_timing" | "other", "quotes": [string], "page": integer}],
  "feed_phi": [{"crop": string | null, "days": integer | null, "text": string, "quotes": [string], "page": integer}],
  "reentry_hours_humans": {"hours": number | null, "quotes": [string], "page": integer} | null,
  "bee_restrictions": [{"text": string, "quotes": [string], "page": integer}],
  "buffer_zones": [{"protects": "water" | "non_agricultural_land" | "other", "width_m": number,
                    "drift_reduction_pct": number | null, "crops": [string] | null, "quotes": [string], "page": integer}]
}
The "quotes" of a use must contain the text that states its dose, number of treatments and interval.
Return only the JSON object, without comments.

DOCUMENT:
"""
PROMPT_V3 = """You extract legally binding use conditions from the Polish label of a plant protection product.

Rules:
1. Use only the document below. If the document does not state a value, use null. Never infer or complete a value.
2. Never convert units or rescale numbers. Copy each number and its unit exactly as written: "50 ml/ha" gives
   value 50 and unit "ml/ha"; "0,4%" gives 0.4 and "%"; "75 g/100m2" gives 75 and "g/100m2". Only the decimal comma
   becomes a dot.
3. Copy crop and pest names exactly as written in the document (Polish).
4. Evidence: "quotes" is a list of verbatim fragments of the document. Each fragment is one continuous piece of text
   copied character for character (line breaks may be written as spaces), at most 300 characters, never shortened,
   never joined with "..." and never combined from different places. Use several fragments when the evidence is in
   several places. "page" is the page number of the first fragment.
5. One item in "uses" per crop (or crop group, as the document groups them) and group of pests.
6. Regimes: a use has one or more regimes. Most uses have exactly one. Give separate regimes when the document gives
   alternatives or different conditions within one use, for example "System 1" and "System 2", a different dose in
   autumn and in spring, or a different dose before and after flowering. Put in "condition" the words of the document
   that distinguish the regime (null if there is only one regime). Never merge regimes and never pick only one.
7. Doses: "dose_max" and "dose_recommended" are lists, because the document may state the same dose in several forms,
   for example "0,2 kg/100 l wody lub 1 kg/ha" gives two items in "dose_max": 0.2 "kg/100 l wody" and 1 "kg/ha".
8. Timing: a regime can have several separate time windows. Give one item in "timing" per window as the document
   states it; never merge windows into one range. "BBCH 30-39" gives bbch_from 30, bbch_to 39; "BBCH>91" or
   "od BBCH 91" gives bbch_from 91, bbch_to null; "do BBCH 69" gives bbch_from null, bbch_to 69.

Return one JSON object with exactly these keys:
{
  "product_name": string,
  "user_category": "professional" | "non_professional" | null,
  "resistance_groups": [string],
  "uses": [{
    "crop": string, "targets": [string],
    "regimes": [{
      "condition": string | null,
      "dose_max": [{"value": number, "unit": string}],
      "dose_recommended": [{"min": number, "max": number, "unit": string}],
      "treatments_max": integer | null, "interval_min_days": integer | null,
      "timing": [{"bbch_from": integer | null, "bbch_to": integer | null, "text": string, "quotes": [string], "page": integer}],
      "water_min": number | null, "water_max": number | null, "water_unit": string | null,
      "quotes": [string], "page": integer }]
  }],
  "season_limits": [{"crop": string | null, "treatments_max": integer, "quotes": [string], "page": integer}],
  "phi": [{"crop": string, "days": integer | null,
           "status": "days" | "not_required" | "fixed_by_timing" | "other", "quotes": [string], "page": integer}],
  "feed_phi": [{"crop": string | null, "days": integer | null, "text": string, "quotes": [string], "page": integer}],
  "reentry_hours_humans": {"hours": number | null, "quotes": [string], "page": integer} | null,
  "bee_restrictions": [{"text": string, "quotes": [string], "page": integer}],
  "buffer_zones": [{"protects": "water" | "non_agricultural_land" | "other", "width_m": number,
                    "drift_reduction_pct": number | null, "crops": [string] | null, "quotes": [string], "page": integer}]
}
The "quotes" of a regime must contain the text that states its doses, number of treatments and interval.
Return only the JSON object, without comments.

DOCUMENT:
"""
PROMPTS = {"v1": PROMPT_V1, "v2": PROMPT_V2, "v3": PROMPT_V3}
PROMPTS["v3-part"] = PROMPT_V3.replace("\nDOCUMENT:\n", """
The document below is one part (a range of pages) of a longer label. Extract only what is stated on these pages;
use the page numbers shown. Use null for "product_name" and "user_category" if they are not on these pages.

DOCUMENT:
""")


def key():
    return next(l.split("=", 1)[1].strip() for l in (ROOT / ".env").read_text(encoding="utf8").splitlines()
                if l.startswith("SHERLOCK_API_KEY="))


def spent():
    total = 0.0
    for f in (ROOT / "data" / "extraction").glob("*.jsonl"):
        total += sum(json.loads(l).get("cost_usd", 0) for l in f.read_text(encoding="utf8").split("\n") if l.strip())
    return total


def parse(text):
    t = re.sub(r"^```(?:json)?\s*|\s*```$", "", (text or "").strip())
    try: return json.loads(t), None
    except Exception as e: return None, str(e)[:200]


def call_once(model, doc, k, version):
    pages = "\n".join(f"=== PAGE {i} ===\n{p}" for i, p in enumerate(doc["pages"], doc.get("first_page", 1)))  # first_page: parts of long labels
    body = dict(model=model, messages=[{"role": "user", "content": PROMPTS[version] + pages}], temperature=0, max_tokens=32000,
                **EXTRA.get(model, {}))
    t_start = time.time()
    for attempt in range(4):
        t0 = time.time()
        try:
            r = urllib.request.urlopen(urllib.request.Request(URL, json.dumps(body).encode(), {
                "Authorization": f"Bearer {k}", "Content-Type": "application/json"}), timeout=600, context=TLS)
            d = json.loads(r.read()); break
        except urllib.error.HTTPError as e:
            err = f"HTTP {e.code} {e.read()[:200]!r}"
            if 400 <= e.code < 500 and e.code != 429: break
        except Exception as e:
            err = str(e)[:200]
        print("retry", attempt + 1, doc["name"][:40], err[:120], file=sys.stderr, flush=True)
        time.sleep(15 * (attempt + 1))
    else:
        return dict(file=doc["file"], name=doc["name"], model=model, prompt=version, error=err, cost_usd=0)
    u = d.get("usage", {}); pi, po = PRICE[model]
    cost = (u.get("prompt_tokens", 0) * pi + u.get("completion_tokens", 0) * po) / 1e6
    msg = d["choices"][0]["message"]; out, perr = parse(msg.get("content"))
    return dict(file=doc["file"], name=doc["name"], sha256=doc["sha256"], model=model, prompt=version, seconds=round(time.time() - t0, 1), seconds_total=round(time.time() - t_start, 1),
                finish=d["choices"][0].get("finish_reason"), usage=u, cost_usd=round(cost, 6), raw=msg.get("content"),
                parsed=out, parse_error=perr)


def call(model, doc, k, version):
    """One request; if the answer is not valid JSON (and was not cut by the token limit), one more request.
    The record keeps the last answer and the cost of both."""
    res = call_once(model, doc, k, version)
    if res.get("parsed") is None and not res.get("error") and res.get("finish") != "length":
        first = res; res = call_once(model, doc, k, version)
        res["cost_usd"] = round(res.get("cost_usd", 0) + first["cost_usd"], 6); res["attempts"] = 2
        res["first_parse_error"] = first.get("parse_error")
    return res


def main():
    run, model, listfile = sys.argv[1], sys.argv[2], Path(sys.argv[3])
    version = sys.argv[sys.argv.index("--prompt") + 1] if "--prompt" in sys.argv else "v1"
    budget = float(sys.argv[sys.argv.index("--budget") + 1]) if "--budget" in sys.argv else 5.0
    out = ROOT / "data" / "extraction" / f"{run}.jsonl"; out.parent.mkdir(parents=True, exist_ok=True)
    workers = int(sys.argv[sys.argv.index("--workers") + 1]) if "--workers" in sys.argv else 2
    want = [l.strip() for l in listfile.read_text(encoding="utf8").splitlines() if l.strip()]; wanted = set(want)
    texts = {}
    for l in (ROOT / "data" / "processed" / "pdf-text.jsonl").read_text(encoding="utf8").split("\n"):
        if l.strip():
            d = json.loads(l)
            if d["file"] in wanted: texts[d["file"]] = d
    done = {json.loads(l)["file"] for l in out.read_text(encoding="utf8").split("\n") if l.strip()} if out.exists() else set()
    todo = [texts[f] for f in want if f in texts and f not in done]
    print(run, model, "documents to do:", len(todo), "missing text:", sum(f not in texts for f in want), flush=True)
    k = key(); total = spent()  # all runs so far; this process adds its own costs, other running processes are not seen
    # Continuous pool: a new document starts as soon as any worker is free (earlier version waited for the
    # slowest document of each batch, which left workers idle about half the time).
    pending, queue = set(), iter(todo)
    with ThreadPoolExecutor(workers) as ex:
        while True:
            while len(pending) < workers and total <= budget * 0.95:
                d = next(queue, None)
                if d is None: break
                pending.add(ex.submit(call, model, d, k, version))
            if not pending: break
            fin, pending = wait(pending, return_when=FIRST_COMPLETED)
            for fu in fin:
                res = fu.result(); total += res.get("cost_usd", 0)
                with out.open("a", encoding="utf8") as f: f.write(json.dumps(res, ensure_ascii=False) + "\n")
                print(res["name"][:50], res.get("finish"), res.get("cost_usd"), res.get("seconds"), "parse ok" if res.get("parsed") else res.get("parse_error") or res.get("error"), flush=True)
        if total > budget * 0.95: print("budget reached:", round(total, 3))
    print("spent so far (all runs):", round(spent(), 4))


if __name__ == "__main__":
    main()
