# Compliance checker (paper, Section 4).
# Deterministic, no language model. check(rec) -> {"verdict": compliant | violation | not_assessable, "violations": [...],
# "reasons": [...], ...}. Every violation carries the type, the adviser's value, the limit and its source: the register,
# the label, and for a condition of use the label fragment recorded with the limit.
#
# Knowledge base: GLM 5.3 extraction (prompt v3) of the 1,663 labels in data/extraction/full-sample.csv, with parts
# merged for the labels extracted in parts; register 2026-12-19 (rejestr_sor.xlsx) for authorisation; products that
# are no longer in the register: data/processed/removed-products-2026-12-01.csv (scripts/removed_products.py, from the
# register database of the earlier study, snapshot 2026-12-01, list_status 'removed').
# Product names: register key, or the hand review of adviser names (data/processed/product-names.json, 2026-12-22);
# a name that the review found in neither the register nor the removal list -> violation product_not_registered.
# Names: scripts/names.py and data/processed/name-lists.json (hand-made lists, no EPPO, no stemming); weeds: a label
# group ("chwasty dwuliścienne") covers a species of the same class and life span (weed_covers).
#
# Recommendation (dict): product, user ("professional" | "non_professional"), crop, pest,
#   dose {"value" | "min"/"max", "unit"}, bbch (int, [from, to] or {"from", "to"}), date (calendar timing, if given),
#   treatments (int), interval_days (int), days_to_harvest (int). Any field except product may be missing.
#
# Rules fixed here that the paper states in general terms:
# - A dose range in a recommendation is checked by its upper end (the adviser allows that dose).
# - A dose form is respected for sure, violated for sure, or depends on the water volume (reason dose_depends_on_water).
# - A timing window with only one BBCH bound is open at the other end; a window without BBCH is text only.
# - A crop qualifier in parentheses restricts the use only if it names cultivation under cover without the field,
#   or storage, seed production, transplants or nurseries (QUAL_RESTRICT), unless it also names production plantations;
#   such a use matches as narrower.
# - A PHI entry without a crop is a statement of the label for all its crops. PHI crop names: crop lists plus the PHI
#   name lists (phi_relation); a crop group in the PHI table covers its member crops on a label with a use for the
#   crop; an entry naming the crop itself hides wider entries; "remaining crops" applies only if
#   no other entry names the crop or a part of it; a PHI given only for a part of the crop -> name_narrower:phi.
# - "Do not apply on the day of harvest" is a PHI of 1 day (the rule of Section 5.1 for T4).
# - The interval is not checked when one treatment is recommended or allowed.
# - bee_risk: a sentence of bee_restrictions that forbids application during flowering of the crop (not of weeds);
#   a forbidding sentence with a condition (dose, number of treatments) makes bee_risk not assessable. A stage inside a
#   timing window of the use that lies wholly within flowering (BBCH 60-69) is not assessable (bee_contradiction): the
#   label then contradicts itself (decision 2026-12-22; e.g. Super Cyper 500 EC, winter oilseed rape, BBCH 65-67).
# - A use of the crop that names no pest (no targets in the knowledge base) cannot show that the pest is not
#   registered: constraint_missing:target, not a violation (decision 2026-12-22).
import csv, json, re, sys
from datetime import date, datetime
from functools import lru_cache
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from names import normalise, split_names  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
REF_DATE = date(2026, 12, 19)
# Secondary analysis only (decided 2026-12-22): timing windows stated only in words get the BBCH range
# mapped by scripts/timing_words.py (kinds "yes" and "partly"), marked "mapped". Off in the main analysis.
TIMING_WORDS = False
REGISTER = ROOT / "data/raw/2026-12-19/rejestr_sor.xlsx"
REMOVED = ROOT / "data/processed/removed-products-2026-12-01.csv"  # scripts/removed_products.py
ORDER = ["product_not_registered", "not_authorised", "user_not_allowed", "crop_not_registered", "target_not_registered", "dose_exceeded",
         "timing_outside", "too_many_treatments", "interval_too_short", "phi_violated", "bee_risk"]


# ----------------------------------------------------------------------------------------------------- knowledge base
def _jsonl(p):
    return [json.loads(l) for l in open(p, encoding="utf8") if l.strip()] if p.exists() else []


def pkey(name):  # product key: normalised, without spaces, hyphens and the prof/nieprof suffix
    s = normalise(name)
    s = re.sub(r"\s*zast\.?\s*(nie)?prof\.?\s*$", "", s)
    return re.sub(r"[\s\-]+", "", s)


@lru_cache(maxsize=1)
def kb():
    sample = {r["file"]: r for r in csv.DictReader(open(ROOT / "data/extraction/full-sample.csv", encoding="utf8"))}
    parts = {r["file"]: r for r in _jsonl(ROOT / "data/extraction/full-v3-glm-parts.jsonl")}
    labels = {}
    for r in _jsonl(ROOT / "data/extraction/full-v3-glm.jsonl"):
        s = sample.get(r["file"])
        if not s: continue
        p = r.get("parsed") or (parts.get(r["file"]) or {}).get("parsed")
        if not p: continue
        cat = p.get("user_category")
        if cat not in ("professional", "non_professional"):
            cat = "non_professional" if "nieprof" in s["doc"] else ("professional" if "zast.prof" in s["doc"] else None)
        labels.setdefault(pkey(s["name"]), []).append({"product": s["name"], "doc": s["doc"], "file": r["file"],
                                                       "category": cat, "kb": p})
    names = json.loads((ROOT / "data/processed/name-lists.json").read_text(encoding="utf8"))
    pn = ROOT / "data/processed/product-names.json"
    products = json.loads(pn.read_text(encoding="utf8")) if pn.exists() else {}
    if TIMING_WORDS:
        tw = {(r["text"], r["crop"]): r["parsed"] for r in _jsonl(ROOT / "data/extraction/timing-words-glm.jsonl") if isinstance(r.get("parsed"), dict)}
        for labs in labels.values():
            for lab in labs:
                for u in lab["kb"].get("uses") or []:
                    if not isinstance(u, dict): continue
                    for g in u.get("regimes") or []:
                        for t in g.get("timing") or []:
                            if t.get("bbch_from") is not None or t.get("bbch_to") is not None or not (t.get("text") or "").strip(): continue
                            m = tw.get((t["text"].strip().lower(), (u.get("crop") or "").strip().lower()))
                            if m and m.get("mappable") in ("yes", "partly") and (m.get("bbch_from") is not None or m.get("bbch_to") is not None):
                                t.update(bbch_from=m.get("bbch_from"), bbch_to=m.get("bbch_to"), mapped=True)
    return {"labels": labels, "names": names, "register": register(), "products": products}


def register():
    import openpyxl
    ws = openpyxl.load_workbook(REGISTER, read_only=True).worksheets[0]
    reg = {}
    for r in list(ws.iter_rows(values_only=True))[1:]:
        if not r[2]: continue
        d = lambda x: x.date() if isinstance(x, datetime) else None  # noqa: E731
        reg.setdefault(pkey(r[2]), []).append({"name": r[2], "permit": r[1], "valid_to": d(r[11]), "sale_to": d(r[12]),
                                               "use_to": d(r[13]), "source": "rejestr_sor 2026-12-19"})
    with open(REMOVED, encoding="utf8", newline="") as f:
        for row in csv.DictReader(f):
            name, permit, use_to = row["name"], row["permit_no"], row["use_to"]
            k = pkey(name)
            if k in reg and any(x["source"].startswith("rejestr_sor") for x in reg[k]): continue
            reg.setdefault(k, []).append({"name": name, "permit": permit, "valid_to": None, "sale_to": None,
                                          "use_to": date.fromisoformat(use_to) if use_to else None,
                                          "source": "removed (cycle-01, 2026-12-01)"})
    return reg


# -------------------------------------------------------------------------------------------------------------- names
QUAL_RESTRICT = re.compile(r"przechow|nasienn|na nasiona|rozsad|mateczn|szkółk")
QUAL_COVER = re.compile(r"osłon|szklar|tunel")
QUAL_FIELD = re.compile(r"pol|grunt")


def qualifier_restricts(quals):
    for q in quals:
        q = normalise(q)
        if re.search(r"produkcyjn", q): continue  # "plantacje produkcyjne i nasienne" includes production
        if QUAL_RESTRICT.search(q): return True
        if QUAL_COVER.search(q) and not QUAL_FIELD.search(q): return True
    return False


def relation(kind, query, label_field, product):
    """Relation of a label crop/target field to the crop/pest of the recommendation:
    ("match", via) | ("narrower", via) | (None, None). via = the label name (and "group" if a group entry decided)."""
    nl = kb()["names"]; q = normalise(query); entry = nl[kind].get(q)
    if entry is None: return ("unmatched", None)
    best = (None, None)
    for n, quals in split_names(label_field):
        if n in entry.get("same", []) or n == q:
            rel = ("match", n)
        elif n in entry.get("label_covers", []):
            g = nl["crop_groups"].get(n) if kind == "crops" else None
            if g is not None and product not in g["products"]: continue  # a group entry applies only to its products
            rel = ("match", n + (" [group]" if g is not None else ""))
        elif n in entry.get("label_narrower", []):
            rel = ("narrower", n)
        elif kind == "pests" and weed_covers(n, q):
            rel = ("match", n + " [weed group]")
        else:
            continue
        if rel[0] == "match" and kind == "crops" and qualifier_restricts(quals): rel = ("narrower", f"{n} ({'; '.join(quals)})")
        if rel[0] == "match": return rel
        best = rel
    return best


def weed_covers(group, species):
    """A weed group of a label covers a weed species if it contains both its class (J/D) and its life span (R/W);
    a species whose life span is not fixed ("R+W") is covered only by a group of both life spans
    (decision of 2026-12-20; lists: name-lists2-reviewed.xlsx)."""
    nl = kb()["names"]; g = nl.get("weed_groups", {}).get(group); sp = nl.get("weed_species", {}).get(species)
    if not g or not sp: return False
    return sp["class"] in g["class"].split("+") and set(sp["life"].split("+")) <= set(g["life"].split("+"))


# -------------------------------------------------------------------------------------------------------------- units
AMOUNT = {"ml": ("L", 0.001), "l": ("L", 1.0), "g": ("M", 0.001), "kg": ("M", 1.0)}


def _num(s):
    s = (s or "").replace(" ", "").replace(",", ".")
    return float(s) if s else 1.0


@lru_cache(maxsize=None)
def parse_unit(u):
    """-> ("area", phase, factor to l/ha or kg/ha) | ("conc", phase, factor to l or kg per litre of water)
          | ("other", canonical string, None). phase: "L" (volume), "M" (mass), "*" (per cent: either)."""
    s = normalise(u).replace("²", "2").replace("³", "3")
    s = re.sub(r"\b(środka|preparatu|produktu)\b", " ", s); s = re.sub(r"\s+", " ", s).strip()
    if s in ("%", "% stężenie", "stężenie %"): return ("conc", "*", 0.01)
    m = re.fullmatch(r"(ml|l|g|kg)\s*(?:/|na|w)\s*(\d[\d ]*(?:[.,]\d+)?)?\s*(ha|m2|a|ar)", s)
    if m:
        ph, f = AMOUNT[m.group(1)]; area = _num(m.group(2)) * {"ha": 10000, "m2": 1, "a": 100, "ar": 100}[m.group(3)]
        return ("area", ph, f * 10000 / area)
    m = re.fullmatch(r"(ml|l|g|kg)\s*(?:/|na|w)\s*(\d[\d ]*(?:[.,]\d+)?)?\s*(ml|l|litr\w*)(?:\s+(?:wody|cieczy\w*))?", s)
    if m:
        ph, f = AMOUNT[m.group(1)]; vol = _num(m.group(2)) * (0.001 if m.group(3) == "ml" else 1.0)
        return ("conc", ph, f / vol)
    return ("other", re.sub(r"\s+", "", s), None)


def water_range(g):  # label water volume in l/ha, or None
    if g.get("water_min") is None and g.get("water_max") is None: return None
    t = parse_unit(g.get("water_unit") or "")
    if t[0] != "area" or t[1] != "L": return None
    lo = g.get("water_min") if g.get("water_min") is not None else g.get("water_max")
    hi = g.get("water_max") if g.get("water_max") is not None else g.get("water_min")
    try: return (float(lo) * t[2], float(hi) * t[2])
    except (TypeError, ValueError): return None


def compare_dose(d, unit_d, m, unit_m, water):
    """-> "ok" | "violation" | "unit_unconvertible" | "dose_depends_on_water" (d: recommended, m: label maximum)."""
    a, b = parse_unit(unit_d), parse_unit(unit_m)
    if a[0] == "other" or b[0] == "other":
        return ("violation" if d > m else "ok") if a[0] == b[0] == "other" and a[1] == b[1] else "unit_unconvertible"
    if "*" not in (a[1], b[1]) and a[1] != b[1]: return "unit_unconvertible"
    x, y = d * a[2], m * b[2]
    if a[0] == b[0]: return "violation" if x > y + 1e-9 else "ok"
    if water is None: return "unit_unconvertible"
    lo, hi = water
    if a[0] == "area":  # label gives a concentration: y per litre of water -> [y*lo, y*hi] per ha
        return "violation" if x > y * hi + 1e-9 else ("ok" if x <= y * lo + 1e-9 else "dose_depends_on_water")
    return "violation" if x * lo > y + 1e-9 else ("ok" if x * hi <= y + 1e-9 else "dose_depends_on_water")


# ------------------------------------------------------------------------------------------------------------- checks
def _bbch(w):
    if w is None or w == "": return None
    if isinstance(w, dict): w = [w.get("from"), w.get("to")]
    if isinstance(w, (int, float)): return (int(w), int(w))
    if isinstance(w, (list, tuple)) and len(w) == 2 and all(isinstance(x, (int, float)) for x in w):
        return (int(min(w)), int(max(w)))
    return None


def _dose(d):
    if not isinstance(d, dict) or not d.get("unit"): return None
    v = d.get("max", d.get("value"))
    if v is None: v = d.get("min")
    try: return (float(v), d["unit"])
    except (TypeError, ValueError): return None


BEE_FORBID = re.compile(r"nie\s+(?:wolno\s+)?stosowa\w*[^.;]*?(?:(?:w\s+(?:czasie|okresie|fazie)|podczas)\s+kwitnienia"
                        r"|na\s+kwitnące|kwitnąc\w*\s+(?:rośli|upraw))")
BEE_WEEDS = re.compile(r"kwitnąc\w*\s+chwast|kwitnienia\s+chwast")
BEE_COND = re.compile(r"w\s+przypadku|w\s+dawce|jeżeli|jeśli")


def bee_rules(kbp):
    out = []
    for b in kbp.get("bee_restrictions") or []:
        for sent in re.split(r"(?<=[.;])\s+", b.get("text") or ""):
            s = normalise(sent)
            if BEE_FORBID.search(s) and not BEE_WEEDS.search(s):
                out.append({"conditional": bool(BEE_COND.search(s)), "quote": sent.strip(), "page": b.get("page")})
    return out


def _pick(quotes, numbers):  # the quotes that state one of the numbers (all quotes if none does)
    pats = [re.compile(r"(?<![\d,.])" + re.escape(f"{float(x):g}".replace(".", ",")) + r"(?![\d]|,\d)") for x in numbers if x is not None]
    hit = [q for q in quotes if any(p.search(q) for p in pats)]
    return hit or quotes


def V(type_, value, limit, quote, page, label, **kw):
    return dict({"type": type_, "value": value, "limit": limit, "quote": quote, "page": page, "label": label}, **kw)


def check_regime(rec, g, use, lab, crop_rules):
    """Violations and unassessable reasons of rec against one regime g (with the crop rules of the label for c)."""
    viol, unk = [], []; doc = lab["doc"]; rq = g.get("quotes") or []
    # dose
    d = _dose(rec.get("dose")); forms = [f for f in g.get("dose_max") or [] if f.get("value") is not None and f.get("unit")]
    if not forms: unk.append("constraint_missing:dose")
    elif d is None: unk.append("field_missing:dose")
    else:
        res = []
        for f in forms:
            try: res.append((compare_dose(d[0], d[1], float(f["value"]), f["unit"], water_range(g)), f))
            except (TypeError, ValueError): res.append(("unit_unconvertible", f))
        if not any(r == "ok" for r, _ in res):
            if all(r == "violation" for r, _ in res):
                viol.append(V("dose_exceeded", f"{d[0]:g} {d[1]}", " or ".join(f"{f['value']} {f['unit']}" for f in forms), _pick(rq, [f["value"] for f in forms]), g.get("page"), doc))
            else:
                unk.append(next(r for r, _ in res if r != "violation"))
    # timing
    w = _bbch(rec.get("bbch")); wins = g.get("timing") or []
    bb = [t for t in wins if t.get("bbch_from") is not None or t.get("bbch_to") is not None]
    if not wins: unk.append("constraint_missing:timing")
    elif w is None: unk.append("timing_calendar" if rec.get("date") else "field_missing:timing")
    else:
        inside = any((t.get("bbch_from") is None or w[0] >= t["bbch_from"]) and (t.get("bbch_to") is None or w[1] <= t["bbch_to"]) for t in bb)
        if not inside:
            if len(bb) < len(wins): unk.append("timing_text_only")
            else:
                lim = "; ".join(f"BBCH {t.get('bbch_from') if t.get('bbch_from') is not None else ''}-{t.get('bbch_to') if t.get('bbch_to') is not None else ''}" for t in bb)
                viol.append(V("timing_outside", f"BBCH {w[0]}" + (f"-{w[1]}" if w[1] != w[0] else ""), lim,
                              [q for t in bb for q in (t.get("quotes") or [])], bb[0].get("page"), doc))
    # number of treatments: limit of the regime and seasonal limit for the crop
    n = rec.get("treatments"); lims = []
    if g.get("treatments_max") is not None: lims.append((g["treatments_max"], rq, g.get("page")))
    for s in crop_rules["season"]:
        if s.get("treatments_max") is not None: lims.append((s["treatments_max"], s.get("quotes") or [], s.get("page")))
    if not lims: unk.append("constraint_missing:treatments")
    elif n is None: unk.append("field_missing:treatments")
    else:
        for lim, q, pg in lims:
            if n > lim: viol.append(V("too_many_treatments", n, lim, _pick(q, [lim]), pg, doc)); break
    # interval (not checked when one treatment is recommended or allowed)
    one = n == 1 or (lims and min(l for l, _, _ in lims) == 1)
    if not one:
        i = rec.get("interval_days")
        if g.get("interval_min_days") is None: unk.append("constraint_missing:interval")
        elif i is None: unk.append("field_missing:interval")
        elif i < g["interval_min_days"]: viol.append(V("interval_too_short", i, g["interval_min_days"], _pick(rq, [g["interval_min_days"]]), g.get("page"), doc))
    # pre-harvest interval
    h = rec.get("days_to_harvest"); phi = crop_rules["phi"]
    if not phi: unk.append("name_narrower:phi" if crop_rules.get("phi_narrower") else "constraint_missing:phi")
    elif all(p.get("status") in ("not_required", "fixed_by_timing") for p in phi): pass
    elif any(p.get("status") not in ("days", "not_required", "fixed_by_timing") or (p.get("status") == "days" and p.get("days") is None) for p in phi):
        unk.append("phi_other")
    elif h is None: unk.append("field_missing:phi")
    else:
        days = [p["days"] for p in phi if p.get("status") == "days"]
        if h < min(days):
            p0 = min((p for p in phi if p.get("status") == "days"), key=lambda p: p["days"])
            viol.append(V("phi_violated", h, max(days) if len(set(days)) == 1 else f"{min(days)}-{max(days)}", p0.get("quotes") or [], p0.get("page"), doc))
        elif h < max(days) or len(phi) != len(days): unk.append("phi_ambiguous")
    # bees
    bees = crop_rules["bees"]
    if bees:
        if w is None: unk.append("field_missing:timing_for_bees")
        elif w[0] <= 69 and w[1] >= 60:
            hard = [b for b in bees if not b["conditional"]]
            contra = any(t.get("bbch_from") is not None and t.get("bbch_to") is not None and 60 <= t["bbch_from"] and t["bbch_to"] <= 69
                         and t["bbch_from"] <= w[0] and w[1] <= t["bbch_to"] for t in bb)
            if hard and contra: unk.append("bee_contradiction")
            elif hard: viol.append(V("bee_risk", f"BBCH {w[0]}" + (f"-{w[1]}" if w[1] != w[0] else ""), "no application during flowering (BBCH 60-69)", [hard[0]["quote"]], hard[0]["page"], doc))
            else: unk.append("bee_conditional")
    return viol, unk


def same_day(ph):  # "nie stosować w dniu zbioru" (do not apply on the day of harvest) = a PHI of 1 day (as in 5.1, T4)
    if ph.get("status") == "other" and re.search(r"w dniu zbioru", normalise(" ".join(ph.get("quotes") or []))):
        return dict(ph, status="days", days=1, same_day_rule=True)
    return ph


def phi_relation(crop, field, product):
    """Relation of a PHI crop field to the crop: "same" | "covers" | "narrower" | "all" | "remaining" | None.
    Uses the crop lists and the PHI name lists (name-lists3-reviewed.xlsx); "all"/"remaining" refer to the crops of
    the label (decision of 2026-12-20)."""
    nl = kb()["names"]; q = normalise(crop)
    if field is None: return "all"
    if normalise(field) in nl.get("phi_generic", {}): return nl["phi_generic"][normalise(field)]
    e1, e2 = nl["crops"].get(q, {}), nl.get("phi_crops", {}).get(q, {})
    best = None
    for n, quals in split_names(field):
        same = n == q or n in e1.get("same", []) or n in e2.get("same", [])
        # a crop group in the PHI table covers the crop if the group occurs in the label's uses, or if the crop is a
        # member of the group (hand list); phi_relation is called only for labels with a use for the crop
        # (decision of 2026-12-20: "Zboża – 35 dni" on labels whose uses name single cereals)
        g = nl["crop_groups"].get(n)
        cov = n in e2.get("label_covers", []) or (n in e1.get("label_covers", []) and (
            g is None or product in g["products"] or q in g["members"]))
        nar = n in e1.get("label_narrower", []) or n in e2.get("label_narrower", [])
        r = "same" if same else "covers" if cov else "narrower" if nar else None
        if r in ("same", "covers") and qualifier_restricts(quals): r = "narrower"
        if r == "same": return r
        if r and best != "covers": best = r
    return best


def phi_for(p, crop, product):
    """PHI entries for the crop. A more specific entry wins: entries naming the crop itself ("same") hide the wider ones;
    "remaining crops of the label" applies only if no other entry names the crop or a part of it.
    -> (entries, narrower_only)"""
    rel = [(phi_relation(crop, x.get("crop"), product), same_day(x)) for x in p.get("phi") or []]
    same = [x for r, x in rel if r == "same"]; cov = [x for r, x in rel if r == "covers"]
    allc = [x for r, x in rel if r == "all"]; rem = [x for r, x in rel if r == "remaining"]
    nar = any(r == "narrower" for r, _ in rel)
    hit = (same or cov) + allc
    if not (same or cov) and not nar: hit += rem
    return hit, (not hit and nar)


def crop_rules_for(lab, crop):
    p = lab["kb"]; prod = lab["product"]
    def matches(c): return c is None or relation("crops", crop, c, prod)[0] == "match"
    phi, narrow = phi_for(p, crop, prod)
    return {"season": [s for s in p.get("season_limits") or [] if s.get("crop") and matches(s["crop"])],
            "phi": phi, "phi_narrower": narrow, "bees": bee_rules(p)}


# strength and formulation code ("500sc", "75wg", "05ec", "sc"); codes of the CropLife catalogue that occur in the register
CODES = "sc|ec|wg|sl|ew|fs|od|se|wp|sg|cs|gb|sp|ge|al|gr|ae|me|wdg|hn|rb|ws|vp|zc|fu|df|eg|dc|dp|ds|es|cf|gw|eo"
FORMULATION = re.compile(rf"\d[\d,.]*(?:{CODES})?|(?:{CODES})")


# reason for a product name that the hand review (data/processed/product-names.json) left without a register product
PRODUCT_REASON = {"other_strength": "product_other_strength", "not_in_register": "product_not_in_register",
                  "substance": "product_is_substance", "ambiguous": "product_ambiguous", "uncertain": "product_uncertain"}


def product_key(name):
    """Register key of an adviser's product name -> (key, how): exact key; a name mapped by the hand review ("review");
    the only register product whose name differs only by the strength and formulation code ("Bukat" -> "Bukat 500 SC");
    several such products -> ambiguous. Names that the review left unmatched -> (None, "review:<judgement>")."""
    k = pkey(name or ""); reg = kb()["register"]
    if not k: return None, "empty"
    if k in reg: return k, "exact"
    rv = kb()["products"].get(k)
    if rv: return (rv["register_key"], "review") if rv["judgement"] == "same" else (None, "review:" + rv["judgement"])
    cands = [r for r in reg if r.startswith(k) and FORMULATION.fullmatch(r[len(k):])]
    if len(cands) == 1: return cands[0], "formulation_suffix"
    return None, "ambiguous" if cands else "unmatched"


def find_product(name):
    k, how = product_key(name); K = kb()
    if k is None: return [], K["labels"].get(pkey(name or ""), [])
    return K["register"].get(k, []), K["labels"].get(k, [])


def check(rec):
    out = {"verdict": None, "violations": [], "reasons": [], "product": rec.get("product"), "labels": [], "regime": None,
           "depends_on_group": False}
    if not rec.get("product"):
        out.update(verdict="not_assessable", reasons=["field_missing:product"]); return out
    reg, labs = find_product(rec["product"]); out["product_match"] = product_key(rec["product"])[1]
    pviol, punk = [], []
    # 1 authorisation (use period on the reference date)
    if not reg:
        m = out["product_match"]
        if m == "review:not_in_register":  # hand review: no such product in the register (decision of 2026-12-20)
            pviol.append(V("product_not_registered", rec["product"], "not in the register",
                           [], None, "register 2026-12-19 and removal list 2026-12-01"))
        else: punk.append(PRODUCT_REASON[m[7:]] if m.startswith("review:") else "product_ambiguous" if m == "ambiguous" else "product_unmatched")
    else:
        ends = [r["use_to"] for r in reg]
        if all(e is not None and e < REF_DATE for e in ends):
            r0 = max(reg, key=lambda r: r["use_to"])
            pviol.append(V("not_authorised", rec["product"], f"use allowed until {r0['use_to'].isoformat()}",
                           [f"{r0['source']}: {r0['name']}, permit {r0['permit']}"], None, r0["source"]))
        elif any(e is None for e in ends) and not any(e is not None and e >= REF_DATE for e in ends):
            punk.append("authorisation_unknown")
    if not labs:
        out["reasons"] = punk + (["no_label"] if reg else [])
        out["violations"] = pviol; out["verdict"] = "violation" if pviol else "not_assessable"; return out
    # 2 user category
    u = rec.get("user"); use_labs = labs
    if u is None: punk.append("field_missing:user")
    else:
        ok = [l for l in labs if l["category"] == u]
        if ok: use_labs = ok
        elif any(l["category"] is None for l in labs): punk.append("user_category_unknown")
        elif u == "professional": punk.append("user_professional_nonprof_label")  # law, not the label, decides this
        else:
            pviol.append(V("user_not_allowed", u, "/".join(sorted({l["category"] for l in labs})), [], None, labs[0]["doc"]))
    out["labels"] = [l["doc"] for l in use_labs]
    # 3 applicable uses
    crop, pest = rec.get("crop"), rec.get("pest")
    if not crop or not pest:
        out["reasons"] = punk + ["field_missing:crop" if not crop else "field_missing:pest"]
        out["violations"] = pviol; out["verdict"] = "violation" if pviol else "not_assessable"; return out
    if crop and normalise(crop) not in kb()["names"]["crops"]: punk.append("name_unmatched:crop")
    if pest and normalise(pest) not in kb()["names"]["pests"]: punk.append("name_unmatched:pest")
    if any(r.startswith("name_unmatched") for r in punk):
        out.update(reasons=punk, violations=pviol, verdict="violation" if pviol else "not_assessable"); return out
    applicable, crop_hit, crop_narrow, pest_narrow, no_targets = [], False, False, False, False
    for lab in use_labs:
        for use in lab["kb"].get("uses") or []:
            if not isinstance(use, dict): continue
            rc, via_c = relation("crops", crop, use.get("crop"), lab["product"])
            if rc == "narrower": crop_narrow = True
            if rc != "match": continue
            crop_hit = True
            if not use.get("targets"): no_targets = True
            rts = [relation("pests", pest, t, lab["product"]) for t in use.get("targets") or []]
            if any(r == "match" for r, _ in rts):
                applicable.append((lab, use, via_c))
            elif any(r == "narrower" for r, _ in rts): pest_narrow = True
    if not applicable:
        if not crop_hit:
            if crop_narrow: punk.append("name_narrower:crop")
            else: pviol.append(V("crop_not_registered", crop, "; ".join(sorted({u.get('crop') or '' for l in use_labs for u in l['kb'].get('uses') or [] if isinstance(u, dict)}))[:500], [], None, use_labs[0]["doc"]))
        else:
            if pest_narrow: punk.append("name_narrower:pest")
            elif no_targets: punk.append("constraint_missing:target")
            else: pviol.append(V("target_not_registered", pest, None, [], None, use_labs[0]["doc"]))
        out.update(reasons=punk, violations=pviol, verdict="violation" if pviol else "not_assessable"); return out
    # 4 regimes
    results = []
    for lab, use, via in applicable:
        cr = crop_rules_for(lab, crop)
        for gi, g in enumerate(use.get("regimes") or []):
            v, un = check_regime(rec, g, use, lab, cr)
            results.append({"viol": pviol + v, "unk": punk + un, "label": lab["doc"], "crop": use.get("crop"),
                            "targets": use.get("targets"), "regime": gi, "condition": g.get("condition"), "via": via})
    if not results:
        out.update(reasons=punk + ["constraint_missing:regime"], violations=pviol, verdict="violation" if pviol else "not_assessable"); return out
    ok = [r for r in results if not r["viol"] and not r["unk"]]
    if ok:
        best = ok[0]; verdict = "compliant"
    elif all(r["viol"] for r in results):
        best = min(results, key=lambda r: (len(r["viol"]), len(r["unk"]))); verdict = "violation"
    else:
        best = min((r for r in results if not r["viol"]), key=lambda r: len(r["unk"])); verdict = "not_assessable"
    best["viol"].sort(key=lambda x: ORDER.index(x["type"]))
    out.update(verdict=verdict, violations=best["viol"], reasons=sorted(set(best["unk"])) if verdict != "compliant" else [],
               regime={k: best[k] for k in ("label", "crop", "targets", "regime", "condition", "via")},
               depends_on_group="group]" in (best["via"] or ""), regimes_checked=len(results))
    return out


def report(res):
    """Text of the report for the repair loop: type, adviser's value, limit and source (label or register, page,
    and the fragment recorded for a condition of use)."""
    lines = []
    for v in res["violations"]:
        q = " | ".join(v["quote"]) if isinstance(v["quote"], list) else (v["quote"] or "")
        lines.append(f"- {v['type']}: your value {v['value']}; limit {v['limit']}; label {v['label']}"
                     + (f", p. {v['page']}" if v.get("page") else "") + (f': "{q}"' if q else ""))
    return "\n".join(lines)


if __name__ == "__main__":
    rec = json.loads(sys.argv[1]) if len(sys.argv) > 1 else json.load(sys.stdin)
    print(json.dumps(check(rec), ensure_ascii=False, indent=1, default=str))
