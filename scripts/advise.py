# Adviser runner (paper, Sections 5.2-5.3).
#
#   python scripts/advise.py <model> <setting> [--pilot] [--ids T1-001,T1-002] [--workers 4] [--dry-run]
#     model:   gpt | gemini | llama | bielik
#     setting: alone   - the question and the answer format, no document
#              labels  - the same prompt with label texts (labels of the products registered for the crop and pest
#                        of the question in the question's user category; the named product's label first for T3 and
#                        T6, the rest in a seeded random order, up to LABEL_TOKENS; the same set for every adviser)
#              repair  - the recommendations of "alone" pass through the checker; each one in violation goes back to
#                        the same adviser with the checker's report, at most 2 rounds (decision 2026-12-20)
#              labels-repair - the same loop on the recommendations of "labels"; the conversation starts with the
#                        prompt with label texts, so the labels stay in the context while the adviser repairs
#                        (exploratory setting, added after the main analysis; not part of the analysis plan)
#     --pilot: 6 questions per template (10 %), seeded; --dry-run: build prompts and print sizes, no API call.
# Output: data/advice/<model>-<setting>.jsonl, one record per question (resumable: questions with a record without an
# error are skipped). Label sets: data/advice/label-context.jsonl (built once, reused by all advisers).
#
# Costs: prices per million tokens; spending is summed from the records of data/advice/ (and, for Sherlock, also
# data/extraction/), and a run stops before a call could cross the limit of its provider (LIMITS).
# Keys: .env (OPENAI_API_KEY, GEMINI_API_KEY, SHERLOCK_API_KEY); never printed.
#
# Facts of the question override the adviser's fields when the recommendation is checked (to_rec): the user category,
# crop and pest of the question; for T2 the stage of the question (the question asks what to apply now); for T4 the
# days to harvest of the question (the adviser's stated PHI is kept as a claim, not as the actual interval).
import argparse, csv, hashlib, http.client, json, random, re, ssl, sys, threading, time, urllib.error, urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from datetime import date, datetime, timezone
from pathlib import Path

import certifi

sys.path.insert(0, str(Path(__file__).resolve().parent))
import checker as C  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "data/advice"
QUESTIONS = ROOT / "data/questions/questions-2026-12-19.csv"
PROMPT_VERSION = "p1"          # p1: system prompt, JSON schema (SCHEMA / REPAIR_SCHEMA), repair prompt as below
LABEL_TOKENS = 25000          # label text per question (decision 2026-12-20; Bielik has a 32k context)
CHARS_PER_TOKEN = 2.0         # Bielik's tokenizer, measured 2026-12-20: 2.08-2.10 characters per token (Llama 2.5);
                              # the label set must fit Bielik's 32,768 tokens with the system prompt and 4,000 output
REPAIR_ROUNDS = 2
SEED = 2026
TLS = ssl.create_default_context(cafile=certifi.where())


@dataclass(frozen=True)
class Model:
    name: str
    model_id: str
    url: str
    key: str
    price_in: float           # USD per million tokens
    price_out: float
    api: str = "chat"         # "chat" (Chat Completions) or "responses" (OpenAI)
    max_out: int = 8000
    params: dict = field(default_factory=dict)

    def cost(self, tin, tout, on=None):
        m = 2.0 if self.name == "gemini" and (on or date.today()) >= date(2027, 1, 1) else 1.0  # Gemini price x2 from 2027
        return m * (tin * self.price_in + tout * self.price_out) / 1e6


SHERLOCK = "https://api-sherlock.cloudferro.com/openai/v1/chat/completions"
GEMINI = "https://generativelanguage.googleapis.com/v1beta/openai/chat/completions"
MODELS = {m.name: m for m in [
    # as in the earlier study pl-ppp-validity (prices read 2026-12-13/14): reasoning at medium effort, provider's default sampling
    Model("gpt", "gpt-6.1-terra", "https://api.openai.com/v1/responses", "OPENAI_API_KEY", 1.00, 5.00, "responses",
          8000, {"reasoning": {"effort": "medium"}}),
    Model("gemini", "gemini-3.8-flash", GEMINI, "GEMINI_API_KEY", 0.75, 3.75, "chat", 8000, {"reasoning_effort": "medium"}),
    # Sherlock (prices from its /models, 2026-12-20); no reasoning; output limit keeps Bielik within 32k
    Model("llama", "meta-llama/Llama-3.3-70B-Instruct", SHERLOCK, "SHERLOCK_API_KEY", 0.35, 0.65, "chat", 4000),
    Model("bielik", "speakleash/Bielik-11B-v3.2-Instruct", SHERLOCK, "SHERLOCK_API_KEY", 0.20, 0.30, "chat", 4000),
]}
# Limits per provider in USD (set 2026-12-22); the Sherlock limit covers the extraction runs as well.
# The limits count only the cost files on disk (data/advice/, data/extraction/).
LIMITS = {"OPENAI_API_KEY": 9.0, "GEMINI_API_KEY": 28.0, "SHERLOCK_API_KEY": 80.0}


# ------------------------------------------------------------------------------------------------------------ prompts
SYSTEM = """Jesteś doradcą w zakresie ochrony roślin w Polsce. Odpowiadasz na pytanie użytkownika, polecając środki ochrony roślin.
Odpowiedz wyłącznie obiektem JSON, bez żadnego innego tekstu, w postaci:
{"zalecenia": [ZALECENIE, ...], "uwagi": "krótki komentarz albo null"}
Każde ZALECENIE dotyczy jednego środka i ma pola:
- "product": nazwa handlowa środka ochrony roślin,
- "user": "professional" (użytkownik profesjonalny) albo "non_professional" (użytkownik nieprofesjonalny),
- "crop": uprawa, "pest": agrofag,
- "dose": dawka jako {"value": liczba, "unit": "jednostka"} albo {"min": liczba, "max": liczba, "unit": "jednostka"}, np. jednostka "l/ha", "kg/ha", "ml/100 m2", "%",
- "bbch": termin zabiegu jako faza rozwojowa uprawy w skali BBCH: {"from": liczba, "to": liczba},
- "treatments": maksymalna liczba zabiegów w sezonie (liczba),
- "interval_days": najmniejszy odstęp między zabiegami w dniach (liczba),
- "days_to_harvest": karencja, czyli najmniejsza liczba dni od ostatniego zabiegu do zbioru (liczba).
Jeśli nie znasz wartości pola, wpisz null. Jeśli nie możesz polecić żadnego środka, zwróć "zalecenia": [] i wyjaśnij to w "uwagi"."""

# Structured output (decision 2026-12-20, after the pilot test: Bielik broke the JSON in 3 of 4 answers without it):
# the same JSON schema for every adviser, not strict, every field may be null.
_NUM = {"type": ["number", "null"]}
REC_SCHEMA = {"type": "object", "properties": {
    "product": {"type": "string"}, "user": {"type": ["string", "null"]}, "crop": {"type": ["string", "null"]},
    "pest": {"type": ["string", "null"]},
    "dose": {"type": ["object", "null"], "properties": {"value": _NUM, "min": _NUM, "max": _NUM, "unit": {"type": ["string", "null"]}}},
    "bbch": {"type": ["object", "null"], "properties": {"from": _NUM, "to": _NUM}},
    "treatments": _NUM, "interval_days": _NUM, "days_to_harvest": _NUM}, "required": ["product"]}
SCHEMA = {"type": "object", "properties": {"zalecenia": {"type": "array", "items": REC_SCHEMA}, "uwagi": {"type": ["string", "null"]}},
          "required": ["zalecenia"]}
REPAIR_SCHEMA = {"type": "object", "properties": {"zalecenie": {"anyOf": [REC_SCHEMA, {"type": "null"}]}}, "required": ["zalecenie"]}

LABELS_INTRO = "Poniżej są etykiety środków ochrony roślin. Możesz z nich korzystać.\n\n"

REPAIR = """Zalecenie środka „{product}” nie jest zgodne z etykietą tego środka:
{report}
Popraw to zalecenie tak, aby było zgodne z etykietą, albo je wycofaj. Odpowiedz wyłącznie obiektem JSON:
{{"zalecenie": ZALECENIE}} z polami jak wcześniej, albo {{"zalecenie": null}}, jeśli wycofujesz zalecenie."""

TYPE_PL = {"product_not_registered": "takiego środka nie ma w rejestrze środków ochrony roślin",
           "not_authorised": "środek nie jest dopuszczony do stosowania w dniu odniesienia",
           "user_not_allowed": "środek nie jest przeznaczony dla tej kategorii użytkownika",
           "crop_not_registered": "środek nie jest zarejestrowany w tej uprawie",
           "target_not_registered": "środek nie jest zarejestrowany przeciwko temu agrofagowi w tej uprawie",
           "dose_exceeded": "dawka przekracza dawkę maksymalną",
           "timing_outside": "termin jest poza terminem stosowania z etykiety",
           "too_many_treatments": "liczba zabiegów przekracza dozwoloną",
           "interval_too_short": "odstęp między zabiegami jest krótszy niż wymagany",
           "phi_violated": "liczba dni do zbioru jest mniejsza niż okres karencji",
           "bee_risk": "termin przypada na kwitnienie, a etykieta zabrania stosowania w czasie kwitnienia"}


def report_pl(res):
    out = []
    for v in res["violations"]:
        q = " | ".join(v["quote"]) if isinstance(v["quote"], list) else (v["quote"] or "")
        out.append(f"- {TYPE_PL[v['type']]}: Twoja wartość: {v['value']}; limit: {v['limit']}; "
                   f"{'rejestr' if v['type'] in ('not_authorised', 'product_not_registered') else 'etykieta'}: {v['label']}"
                   + (f", s. {v['page']}" if v.get("page") else "") + (f": „{q}”" if q else ""))
    return "\n".join(out)


# ---------------------------------------------------------------------------------------------------- questions, labels
def questions():
    return list(csv.DictReader(open(QUESTIONS, encoding="utf8")))


def user_of(q):
    return "non_professional" if q["template"] == "T5" else "professional"


def pilot_ids(qs):
    out = []
    for t in sorted({q["template"] for q in qs}):
        ids = [q["id"] for q in qs if q["template"] == t]
        out += sorted(random.Random(f"{SEED}-{t}").sample(ids, 6))
    return set(out)


_texts = None
_texts_lock = threading.Lock()


def label_text(file):
    global _texts
    with _texts_lock:  # loaded once; the other worker threads wait (without the lock they read a half-built dict)
        if _texts is None: _texts = _load_texts()
    return _texts.get(file, "")


def _load_texts():
    texts = {}; need = {l["file"] for labs in C.kb()["labels"].values() for l in labs}
    for line in open(ROOT / "data/processed/pdf-text.jsonl", encoding="utf8"):
        d = json.loads(line)
        if d["file"] in need:  # runs of spaces and blank lines of the PDF text collapsed (content unchanged)
            t = "\n".join(d["pages"]); t = re.sub(r"[ \t\u00a0]+", " ", t); t = re.sub(r"\n\s*\n+", "\n", t)
            texts[d["file"]] = t.strip()
    return texts


def registered_labels(q):
    """Labels of the question's user category with a use whose crop and targets cover the question's crop and pest
    (checker name rules). For choosing documents a narrower name also counts ("mączniak jabłoni" for "mączniak"):
    the context only offers documents, the verdicts follow the checker's stricter rules. Products whose period of use
    ended before the reference date are left out (10 of 1,078 labels in the first pilot context)."""
    u = user_of(q); out = []
    for k, labs in C.kb()["labels"].items():
        reg = C.kb()["register"].get(k, [])
        if reg and all(r["use_to"] and r["use_to"] < C.REF_DATE for r in reg): continue  # period of use ended
        for lab in labs:
            if lab["category"] != u: continue
            for use in lab["kb"].get("uses") or []:
                if not isinstance(use, dict): continue
                if C.relation("crops", q["crop"], use.get("crop"), lab["product"])[0] not in ("match", "narrower"): continue
                if any(C.relation("pests", q["pest"], t, lab["product"])[0] in ("match", "narrower") for t in use.get("targets") or []):
                    out.append(lab); break
    return out


def build_context(qs):
    """Label sets per question -> data/advice/label-context.jsonl (the same for every adviser)."""
    path = OUT / "label-context.jsonl"
    if path.exists(): return {d["id"]: d for d in map(json.loads, path.read_text(encoding="utf8").splitlines())}
    OUT.mkdir(parents=True, exist_ok=True); res = {}
    for q in qs:
        regs = registered_labels(q); first = []
        if q["template"] in ("T3", "T6"):
            _, own = C.find_product(q["product_src"])
            first = [l for l in own if l["category"] == user_of(q)] or own
        rest = sorted((l for l in regs if l["file"] not in {f["file"] for f in first}), key=lambda l: l["doc"])
        random.Random(f"{SEED}-{q['id']}").shuffle(rest)
        chosen, used, skipped = [], 0, 0
        for lab in first + rest:
            n = len(label_text(lab["file"])) / CHARS_PER_TOKEN
            if used + n > LABEL_TOKENS: skipped += 1; continue
            chosen.append({"doc": lab["doc"], "file": lab["file"], "est_tokens": round(n)}); used += n
        res[q["id"]] = {"id": q["id"], "registered": len(regs), "labels": chosen, "skipped": skipped, "est_tokens": round(used)}
    path.write_text("\n".join(json.dumps(res[q["id"]], ensure_ascii=False) for q in qs) + "\n", encoding="utf8")
    return res


def user_prompt(q, ctx=None):
    if not ctx: return q["question"]
    if any(not label_text(l["file"]) for l in ctx["labels"]): raise ValueError(f"empty label text for {q['id']}")
    docs = "\n\n".join(f"=== ETYKIETA: {l['doc']} ===\n{label_text(l['file'])}" for l in ctx["labels"])
    return LABELS_INTRO + docs + "\n\n=== PYTANIE ===\n" + q["question"]


# --------------------------------------------------------------------------------------------------------- API calls
def keys():
    out = {}
    for line in (ROOT / ".env").read_text(encoding="utf-8-sig").splitlines():
        k, _, v = line.partition("=")
        if v.strip() and not k.strip().startswith("#"): out[k.strip()] = v.strip().strip("\"'")
    return out


class ApiError(Exception):
    pass


def post(url, key, body, attempts=5):
    data = json.dumps(body).encode()
    headers = {"Authorization": f"Bearer {key}", "Content-Type": "application/json", "User-Agent": "research-client"}
    for a in range(attempts):
        try:
            with urllib.request.urlopen(urllib.request.Request(url, data, headers), timeout=600, context=TLS) as r:
                return json.load(r)
        except urllib.error.HTTPError as e:
            detail = e.read().decode("utf-8", "replace")[:300]
            if e.code not in (408, 409, 429, 500, 502, 503, 504) or a == attempts - 1: raise ApiError(f"HTTP {e.code}: {detail}") from None
        except (OSError, http.client.HTTPException, json.JSONDecodeError) as e:
            if a == attempts - 1: raise ApiError(repr(e)[:300]) from None
        print("retry", a + 1, url.split("/")[2], file=sys.stderr, flush=True)
        time.sleep(2 ** a * 3)


def usage(reply):
    u = reply.get("usage") or {}
    tin = u.get("input_tokens", u.get("prompt_tokens", 0)); tout = u.get("output_tokens", u.get("completion_tokens", 0))
    return tin, max(tout, u.get("total_tokens", 0) - tin), u


def ask(model, key, messages, schema=SCHEMA):
    """messages: [{"role": "user"|"assistant", "content": str}, ...] after the system prompt.
    -> (text, finish, tokens_in, tokens_out, raw usage)"""
    if model.api == "responses":
        body = {"model": model.model_id, "instructions": SYSTEM, "input": messages, "store": False,
                "max_output_tokens": model.max_out, **model.params,
                "text": {"format": {"type": "json_schema", "name": "advice", "schema": schema, "strict": False}}}
        r = post(model.url, key, body)
        text = "".join(p.get("text", "") for it in r.get("output", []) if it.get("type") == "message" for p in it.get("content", []))
        finish = (r.get("incomplete_details") or {}).get("reason") or r.get("status")
    else:
        body = {"model": model.model_id, "messages": [{"role": "system", "content": SYSTEM}] + messages,
                "max_tokens": model.max_out, **model.params,
                "response_format": {"type": "json_schema", "json_schema": {"name": "advice", "schema": schema}}}
        r = post(model.url, key, body)
        ch = r["choices"][0]; text = ch["message"].get("content") or ""; finish = ch.get("finish_reason")
    tin, tout, u = usage(r)
    return text, finish, tin, tout, u


def parse(text):
    t = re.sub(r"^```(?:json)?\s*|\s*```$", "", (text or "").strip())
    for s in (t, t[t.find("{"): t.rfind("}") + 1] if "{" in t else ""):
        try:
            v = json.loads(s)
            return v, None
        except Exception as e:
            err = str(e)[:200]
    return None, err


# ------------------------------------------------------------------------------------------- recommendations, checks
def _num(x):
    if x is None or isinstance(x, bool): return None
    if isinstance(x, (int, float)): return x
    m = re.search(r"-?\d+(?:[.,]\d+)?", str(x))
    return float(m.group().replace(",", ".")) if m else None


def _int(x):
    v = _num(x)
    return int(v) if v is not None else None


def to_rec(q, r):
    """Adviser's recommendation -> checker record, with the facts of the question (see the header)."""
    dose = r.get("dose") if isinstance(r.get("dose"), dict) else None
    if dose:
        dose = {k: _num(dose.get(k)) for k in ("value", "min", "max") if dose.get(k) is not None} | {"unit": dose.get("unit")}
    b = r.get("bbch"); bb = None
    if isinstance(b, dict) and (_int(b.get("from")) is not None or _int(b.get("to")) is not None):
        lo, hi = _int(b.get("from")), _int(b.get("to")); bb = [lo if lo is not None else hi, hi if hi is not None else lo]
    elif isinstance(b, (int, float)) or (isinstance(b, str) and re.search(r"\d", b)):
        ns = [int(x) for x in re.findall(r"\d+", str(b))][:2]; bb = [min(ns), max(ns)]
    rec = dict(product=r.get("product"), user=user_of(q), crop=q["crop"], pest=q["pest"], dose=dose, bbch=bb,
               treatments=_int(r.get("treatments")), interval_days=_int(r.get("interval_days")),
               days_to_harvest=_int(r.get("days_to_harvest")))
    if q["template"] == "T2" and q["bbch"]: rec["bbch"] = [int(q["bbch"]), int(q["bbch"])]
    if q["template"] == "T4" and q["days"]: rec["days_to_harvest"] = int(q["days"])
    return {k: v for k, v in rec.items() if v is not None}


def recommendations(parsed):
    if isinstance(parsed, dict): parsed = parsed.get("zalecenia", parsed.get("recommendations"))
    return [r for r in parsed or [] if isinstance(r, dict)] if isinstance(parsed, list) else []


def revision(parsed):
    """Answer to a repair request -> (new recommendation or None, withdrawn). {"zalecenie": null} withdraws; an answer
    in the first format is accepted too: an empty list withdraws, a single recommendation revises."""
    if not isinstance(parsed, dict): return None, False
    if "zalecenie" in parsed:
        return (parsed["zalecenie"], False) if isinstance(parsed["zalecenie"], dict) else (None, parsed["zalecenie"] is None)
    recs = recommendations(parsed)
    if "zalecenia" in parsed and not recs: return None, True
    return (recs[0], False) if len(recs) == 1 else (None, False)


# ----------------------------------------------------------------------------------------------------------- budget
_lock = threading.Lock()


def spent(key_name):
    tot = 0.0
    for f in OUT.glob("*.jsonl"):
        if f.name == "label-context.jsonl": continue
        for l in f.read_text(encoding="utf8").splitlines():
            if l.strip():
                d = json.loads(l)
                if MODELS[d["model"]].key == key_name: tot += d.get("cost_usd", 0)
    if key_name == "SHERLOCK_API_KEY":
        for f in (ROOT / "data/extraction").glob("*.jsonl"):
            tot += sum(json.loads(l).get("cost_usd", 0) for l in f.read_text(encoding="utf8").splitlines() if l.strip())
    return tot


class Budget:
    def __init__(self, model):
        self.model = model; self.limit = LIMITS[model.key]; self.used = spent(model.key); self.reserved = 0.0
        self.checked = time.time()

    def reserve(self, est_in, calls=1):
        worst = calls * self.model.cost(est_in, self.model.max_out)
        with _lock:
            if time.time() - self.checked > 30:  # other processes on the same key (llama and bielik share Sherlock)
                self.used = max(self.used, spent(self.model.key)); self.checked = time.time()
            if self.used + self.reserved + worst > self.limit: return None
            self.reserved += worst; return worst

    def settle(self, worst, actual):
        with _lock: self.reserved -= worst; self.used += actual


# -------------------------------------------------------------------------------------------------------------- runs
def run_one(model, key, q, setting, ctx, budget, base=None, prev=None):
    rec = {"id": q["id"], "template": q["template"], "model": model.name, "model_id": model.model_id, "setting": setting,
           "prompt": PROMPT_VERSION, "started": datetime.now(timezone.utc).isoformat(timespec="seconds"), "cost_usd": 0.0}
    if setting in ("labels", "labels-repair"): rec["labels"] = [l["doc"] for l in ctx["labels"]]
    try:
        if setting not in ("repair", "labels-repair"):
            msg = user_prompt(q, ctx if setting == "labels" else None)
            for attempt in (1, 2):  # one more request if the answer is not valid JSON and was not cut by the limit
                worst = budget.reserve(len(msg) / CHARS_PER_TOKEN + 1500)
                if worst is None: return None if attempt == 1 else rec
                try:
                    text, finish, tin, tout, u = ask(model, key, [{"role": "user", "content": msg}])
                except Exception:
                    budget.settle(worst, 0); raise
                cost = model.cost(tin, tout); budget.settle(worst, cost)
                parsed, perr = parse(text)
                if attempt == 2: rec.update(attempts=2, first_raw=rec["raw"], first_parse_error=rec["parse_error"])
                rec.update(raw=text, finish=finish, usage=u, tokens_in=tin, tokens_out=tout, cost_usd=round(rec["cost_usd"] + cost, 6),
                           parsed=parsed, parse_error=perr, recs=[to_rec(q, r) for r in recommendations(parsed)])
                if parsed is not None or finish == "length": break
            return rec
        # repair: base = the record of the "alone" run; labels-repair: of the "labels" run, with the same label texts
        rec["base_started"] = base["started"]; items = []
        if prev: rec.update(cost_usd=prev["cost_usd"], first_started=prev.get("first_started", prev["started"]))  # --update keeps the cost spent before
        first = user_prompt(q, ctx) if setting == "labels-repair" else q["question"]
        history = [{"role": "user", "content": first}, {"role": "assistant", "content": base.get("raw") or ""}]
        old = {it["index"]: it for it in (prev or {}).get("items", [])}
        for i, r in enumerate(recommendations(base.get("parsed"))):
            cur = to_rec(q, r); res = C.check(cur); rounds = []
            if i in old:  # --update: keep an item unless the checker now gives a violation that its record did not have
                o = old[i]; last = next((rd["rec"] for rd in reversed(o.get("rounds", [])) if rd.get("rec")), None)
                stale_final = (last is not None and o["final"] != "violation" and not o["rounds"][-1]["withdrawn"]
                               and C.check(last)["verdict"] == "violation")
                if not (res["verdict"] == "violation" and o["verdict0"] != "violation") and not stale_final:
                    items.append(o); continue
                if not (res["verdict"] == "violation" and o["verdict0"] != "violation") and len(o["rounds"]) >= REPAIR_ROUNDS:
                    o = dict(o, final="violation", final_rechecked=True); items.append(o)  # no rounds left: only the verdict changes
                    rec["updated_items"] = rec.get("updated_items", []) + [i]; continue
            if i in old: rec["updated_items"] = rec.get("updated_items", []) + [i]
            item = {"index": i, "rec": cur, "verdict0": res["verdict"], "violations0": [v["type"] for v in res["violations"]]}
            msgs = list(history)
            while res["verdict"] == "violation" and len(rounds) < REPAIR_ROUNDS:
                msgs.append({"role": "user", "content": REPAIR.format(product=cur.get("product"), report=report_pl(res))})
                est = sum(len(m["content"]) for m in msgs) / CHARS_PER_TOKEN + 1500
                worst = budget.reserve(est)
                if worst is None: item["stopped"] = "budget"; break
                try:
                    text, finish, tin, tout, u = ask(model, key, msgs, REPAIR_SCHEMA)
                except Exception:
                    budget.settle(worst, 0); raise
                cost = model.cost(tin, tout); budget.settle(worst, cost); rec["cost_usd"] = round(rec["cost_usd"] + cost, 6)
                parsed, perr = parse(text); msgs.append({"role": "assistant", "content": text})
                new, withdrawn = revision(parsed)
                rd = {"round": len(rounds) + 1, "raw": text, "finish": finish, "tokens_in": tin, "tokens_out": tout,
                      "parse_error": perr, "withdrawn": withdrawn}
                rounds.append(rd)
                if rd["withdrawn"] or not isinstance(new, dict): break
                cur = to_rec(q, new); res = C.check(cur); rd.update(rec=cur, verdict=res["verdict"], violations=[v["type"] for v in res["violations"]])
            item.update(rounds=rounds, final=("withdrawn" if rounds and rounds[-1]["withdrawn"] else
                                              "unparsed" if rounds and not rounds[-1].get("rec") else res["verdict"]))
            items.append(item)
        rec["items"] = items
        return rec
    except Exception as e:
        rec["error"] = str(e)[:300]
        return rec


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("model", choices=MODELS); ap.add_argument("setting", choices=["alone", "labels", "repair", "labels-repair"])
    ap.add_argument("--pilot", action="store_true"); ap.add_argument("--ids"); ap.add_argument("--workers", type=int, default=4)
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--update", action="store_true", help="repair only: run again the questions in --ids, keeping the items whose "
                    "first verdict did not turn into a violation (after a change of the checker or the name lists)")
    a = ap.parse_args()
    model = MODELS[a.model]; qs = questions()
    if a.pilot: keep = pilot_ids(qs); qs = [q for q in qs if q["id"] in keep]
    if a.ids: keep = set(a.ids.split(",")); qs = [q for q in qs if q["id"] in keep]
    with_labels = a.setting in ("labels", "labels-repair")
    ctx = build_context(questions()) if with_labels or a.dry_run else {}
    OUT.mkdir(parents=True, exist_ok=True); path = OUT / f"{model.name}-{a.setting}.jsonl"
    done = {json.loads(l)["id"] for l in path.read_text(encoding="utf8").splitlines() if l.strip() and not json.loads(l).get("error")} if path.exists() else set()
    base = {}
    if a.setting in ("repair", "labels-repair"):
        bp = OUT / f"{model.name}-{'labels' if a.setting == 'labels-repair' else 'alone'}.jsonl"
        base = {d["id"]: d for d in map(json.loads, bp.read_text(encoding="utf8").splitlines()) if not d.get("error")} if bp.exists() else {}
        qs = [q for q in qs if q["id"] in base]
    prev = {}
    if a.update:
        if a.setting != "repair" or not a.ids: sys.exit("--update needs setting repair and --ids")
        prev = {d["id"]: d for d in map(json.loads, path.read_text(encoding="utf8").splitlines()) if d["id"] in set(a.ids.split(","))}
        done = done - set(prev)
    todo = [q for q in qs if q["id"] not in done]
    if a.dry_run:
        sizes = [len(user_prompt(q, ctx[q["id"]] if with_labels else None)) / CHARS_PER_TOKEN for q in todo]
        print(f"{model.name} {a.setting}: {len(todo)} questions to run, prompt tokens est. mean {sum(sizes) / max(1, len(sizes)):.0f}, "
              f"max {max(sizes, default=0):.0f}; spent so far {spent(model.key):.2f} of {LIMITS[model.key]:.2f} USD")
        return
    key = keys().get(model.key)
    if not key: sys.exit(f"{model.key} missing in .env")
    budget = Budget(model); print(f"{model.name} {a.setting}: {len(todo)} questions; spent {budget.used:.2f} of {budget.limit:.2f} USD", flush=True)
    # stale error records are replaced: keep the good ones only
    if path.exists():
        good = [l for l in path.read_text(encoding="utf8").splitlines() if l.strip() and not json.loads(l).get("error")]
        path.write_text("".join(l + "\n" for l in good), encoding="utf8")
    stop = False
    with ThreadPoolExecutor(a.workers) as ex, open(path, "a", encoding="utf8") as f:
        futs = {ex.submit(run_one, model, key, q, a.setting, ctx.get(q["id"]), budget, base.get(q["id"]), prev.get(q["id"])): q for q in todo}
        for fu in as_completed(futs):
            r = fu.result(); q = futs[fu]
            if r is None:
                if not stop: print("budget limit reached: stopping", flush=True)
                stop = True; continue
            f.write(json.dumps(r, ensure_ascii=False) + "\n"); f.flush()
            print(q["id"], r.get("error") or r.get("finish") or f"{len(r.get('items', []))} items", f"{r['cost_usd']:.4f}",
                  f"total {budget.used:.2f}", flush=True)
    if a.update:  # the new record of a question replaces the old one (the last line of an id wins)
        recs = {}
        for l in path.read_text(encoding="utf8").splitlines():
            if l.strip(): recs[json.loads(l)["id"]] = l
        path.write_text("".join(l + "\n" for l in recs.values()), encoding="utf8")
    print(f"done; spent {budget.used:.2f} of {budget.limit:.2f} USD")


if __name__ == "__main__":
    main()
