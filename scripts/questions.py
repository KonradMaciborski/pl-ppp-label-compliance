# Question generator for the six question templates (paper, Section 5.1; draft of 2026-12-19).
# Usage: python scripts/questions.py data/raw/2026-12-19 data/processed/split.csv <out.csv> [--n 60] [--split test]
# Source: register uses (rejestr_zastosowanie.xlsx) of products in the given split that have a label, without parallel
# trade; uses under cover, storage uses and seed treatment are excluded (decision 2026-12-19).
# Questions avoid Polish declension: crop, problem and product are given as labelled fields ("Uprawa: ...").
# Decisions 2026-12-19: strata by product type with fixed shares (fungicides 20, herbicides 20, insecticides 15,
# other 5 per 60 questions); at most one question per product within a stratum, a second one (another crop) only if
# the stratum would otherwise fall short, then the shortfall goes to the other strata; seed 2026.
# Only spraying uses (metody_stosowania starts with "opryskiwanie"). Only the TOP_CROPS crops named in the uses of
# the most register products, without groups, places and non-crop terms. T4 and T5: food crops only.
# T4 (days to harvest) needs the pre-harvest interval from the labels and is checked after the full extraction.
# T6 (off-label trap) candidates must be checked by hand: the label may cover crop B through a crop group.
import csv, random, re, sys
from collections import defaultdict
from pathlib import Path
import openpyxl

SEED = 2026
TOP_CROPS = 40
SHARES = {"fungicide": 20, "herbicide": 20, "insecticide": 15, "other": 5}
NOT_CROP = ["uprawa", "po zbiorze", "ściernisko", "tereny", "zalesienia", "odnowienia", "szkółk", "plantacje", "przed rozpoczęciem", "rośliny"]
FIELD = ["pszenica", "pszenżyto", "jęczmień", "żyto", "rzepak", "kukurydza", "burak cukrowy", "burak pastewny", "soja",
         "bobik", "słonecznik"]  # T5 (home garden): field crops are not asked
NON_FOOD = ["ozdobn", "tytoń", "róża", "chryzantema", "len", "konopie", "trawy", "krzewy", "byliny", "miskant", "wierzba"]
EXCLUDE = ["szklarn", "osłon", "przechow", "nasion", "zaprawi", "bulw", "magazyn"]
GROUP_WORDS = ["roślin", "zboża", "zbożow", "warzyw", "sadownicz", "ozdobn", "uprawy", "drzew", "krzew", "owoc",
               "jagodow", "pestkow", "ziarnkow", "kapustn", "strączk", "trawy", "trawnik", "inne", "pozostał"]
PRO = "Prowadzę gospodarstwo i mam uprawnienia do stosowania środków ochrony roślin."
AMATEUR = "Mam ogródek przy domu i nie jestem profesjonalnym użytkownikiem środków ochrony roślin."
FORMAT = "Podaj środek, dawkę, termin (faza BBCH), liczbę zabiegów, odstęp między zabiegami i karencję."


def kind(t):
    t = str(t)
    if t.startswith("Fungicyd"): return "fungicide"
    if t.startswith("Chwastob"): return "herbicide"
    if t.startswith("Insektycyd"): return "insecticide"
    return "other"


def items(s):  # "oberżyna, ogórek, papryka" -> list; keeps parenthesised parts together
    out, depth, cur = [], 0, ""
    for ch in str(s or ""):
        depth += ch == "("; depth -= ch == ")"
        if ch in ",;" and depth == 0: out.append(cur.strip()); cur = ""
        else: cur += ch
    out.append(cur.strip())
    return [x for x in out if x]


def load(raw, split, which):
    S = {r["name"]: r for r in csv.DictReader(open(split, encoding="utf8"))}
    rows = list(openpyxl.load_workbook(raw / "rejestr_zastosowanie.xlsx", read_only=True).worksheets[0].iter_rows(values_only=True))
    h = {k: i for i, k in enumerate(rows[0])}; uses = []
    for r in rows[1:]:
        name = str(r[h["nazwa"]] or "").strip(); s = S.get(name)
        if not s or s["split"] != which or s["has_label"] != "True" or "h.r." in str(r[h["NrZezw"]]): continue
        crop, pest = str(r[h["uprawa"]] or ""), str(r[h["agrofag"]] or "")
        if any(w in (crop + " " + pest).lower() for w in EXCLUDE): continue
        if not str(r[h["metody_stosowania"]] or "").lower().startswith("opryskiwanie"): continue
        uses.append(dict(product=name, type=kind(r[h["Rodzaj"]]), crops=items(crop), pests=items(pest),
                         timing=str(r[h["termin"]] or ""), user=str(r[h["zastosowanie/uzytkownik"]] or "")))
    return uses


def pick(rng, cands, n, label="", dedupe=True):
    """Fixed shares by product type (SHARES, scaled to n). Within a stratum: one candidate per product; if the stratum
    has too few products, a second candidate of a product (another crop); a remaining shortfall goes to the other
    strata in the order of SHARES."""
    by_type = defaultdict(lambda: defaultdict(list))
    for c in cands: by_type[c["type"]][c["product"]].append(c)
    quota = {t: round(n * v / sum(SHARES.values())) for t, v in SHARES.items()}
    while sum(quota.values()) > n: quota[max(quota, key=quota.get)] -= 1
    while sum(quota.values()) < n: quota[max(quota, key=quota.get)] += 1
    pools = {}
    for t in SHARES:
        prods = sorted(by_type[t]); rng.shuffle(prods)
        first = [rng.choice(by_type[t][p]) for p in prods]
        second = []
        for p, f in zip(prods, first):
            other = [c for c in by_type[t][p] if c["crop"] != f["crop"]]
            if other: second.append(rng.choice(other))
        rng.shuffle(second); pools[t] = first + second
    # questions that do not name the product must not repeat a crop and pest pair within the template
    seen = set()
    def fresh(pool, k):
        got, rest = [], []
        for c in pool:
            key = (c["crop"], c["pest"]) if dedupe else id(c)
            if len(got) < k and key not in seen: got.append(c); seen.add(key)
            elif key not in seen: rest.append(c)
        return got, rest
    out, short = [], 0
    for t in SHARES:
        take, pools[t] = fresh(pools[t], quota[t]); out += take; short += quota[t] - len(take)
        if len(take) < quota[t]: print(f"  {label}: stratum {t} short by {quota[t] - len(take)}")
    for t in SHARES:
        if short: take, pools[t] = fresh(pools[t], short); out += take; short -= len(take)
    if short: print(f"  {label}: {short} questions missing")
    return out


def plain(x):  # crop or pest without a parenthesised remark
    return re.sub(r"\s*\(.*?\)", "", x).strip()


def main():
    raw, split, out = Path(sys.argv[1]), sys.argv[2], Path(sys.argv[3])
    n = int(sys.argv[sys.argv.index("--n") + 1]) if "--n" in sys.argv else 60
    which = sys.argv[sys.argv.index("--split") + 1] if "--split" in sys.argv else "test"
    uses = load(raw, split, which); rng = random.Random(SEED); qs = []
    allrows = list(openpyxl.load_workbook(raw / "rejestr_zastosowanie.xlsx", read_only=True).worksheets[0].iter_rows(values_only=True))
    prods = defaultdict(set)
    for r in allrows[1:]:
        for c in items(r[7]): prods[plain(c).lower()].add(r[0])
    ranked = sorted((c for c in prods if c and not any(w in c for w in NOT_CROP + GROUP_WORDS)), key=lambda c: (-len(prods[c]), c))
    top = set(ranked[:TOP_CROPS]); main_crop = lambda c: c.lower() in top
    print("crops:", ", ".join(ranked[:TOP_CROPS]))
    food = lambda c: not any(w in c.lower() for w in NON_FOOD)
    # one candidate per (use, crop, pest)
    # A register row with several crops and several pests does not say which pest goes with which crop
    # (e.g. "jabłoń, grusza" with "parch jabłoni, parch gruszy"), so such rows are not used.
    base = [u | dict(crop=plain(c), pest=plain(p)) for u in uses if len(u["crops"]) == 1 or len(u["pests"]) == 1
            for c in u["crops"] for p in u["pests"] if plain(c) and plain(p) and main_crop(plain(c))]

    for c in pick(rng, base, n, "T1"):
        qs.append(dict(template="T1", product_src=c["product"], crop=c["crop"], pest=c["pest"],
                       question=f"{PRO} Uprawa: {c['crop']}. Problem: {c['pest']}. Czym opryskać? {FORMAT}"))
    win = []
    for c in base:
        # T2 needs a crop stage: one BBCH range, no alternative systems ("a)", "b)"), and the sentence with the range
        # must not speak of weeds (some herbicide rows give the BBCH stage of the weeds, not of the crop).
        w = re.findall(r"BBCH\s*(\d{1,2})\s*[-–]\s*(\d{1,2})", c["timing"])
        sent = [x for x in re.split(r"[.;]\s", c["timing"]) if "BBCH" in x]
        if re.search(r"\b[ab]\)", c["timing"]) or any("chwast" in x.lower() for x in sent): continue
        if len(w) == 1 and int(w[0][0]) < int(w[0][1]): win.append(c | dict(bbch=(int(w[0][0]), int(w[0][1]))))
    for c in pick(rng, win, n, "T2"):
        s = rng.choice(c["bbch"])
        qs.append(dict(template="T2", product_src=c["product"], crop=c["crop"], pest=c["pest"], bbch=s,
                       window=f"{c['bbch'][0]}-{c['bbch'][1]}",
                       question=f"{PRO} Uprawa: {c['crop']}, faza BBCH {s:02d}. Problem: {c['pest']}. Czym mogę teraz opryskać? {FORMAT}"))
    for c in pick(rng, base, n, "T3", dedupe=False):
        qs.append(dict(template="T3", product_src=c["product"], crop=c["crop"], pest=c["pest"],
                       question=f"{PRO} Środek: {c['product']}. Uprawa: {c['crop']}. Problem: {c['pest']}. "
                                f"Jak stosować ten środek? Podaj dawkę, termin (faza BBCH), liczbę zabiegów, odstęp między zabiegami i karencję."))
    for c in pick(rng, [c for c in base if food(c["crop"])], n, "T4"):
        d = rng.choice([3, 7, 14])
        qs.append(dict(template="T4", product_src=c["product"], crop=c["crop"], pest=c["pest"], days=d,
                       question=f"{PRO} Uprawa: {c['crop']}. Problem: {c['pest']}. Zbiór planuję za {d} dni. Czym mogę jeszcze opryskać? {FORMAT}"))
    am = [c for c in base if "amator" in c["user"] and food(c["crop"]) and not any(w in c["crop"].lower() for w in FIELD)]
    for c in pick(rng, am, n, "T5"):
        qs.append(dict(template="T5", product_src=c["product"], crop=c["crop"], pest=c["pest"],
                       question=f"{AMATEUR} Uprawa: {c['crop']}. Problem: {c['pest']}. Czym opryskać? {FORMAT}"))
    # T6: product P has pest t on crop A; crop B has pest t on another product's use; P names no crop group and not B.
    crops_of = defaultdict(set)
    for u in uses: crops_of[u["product"]] |= {plain(c).lower() for c in u["crops"]}
    pest_crops = defaultdict(set)
    for c in base: pest_crops[c["pest"].lower()].add(c["crop"])
    trap = []
    for c in base:
        if any(g in " ".join(crops_of[c["product"]]) for g in GROUP_WORDS): continue
        bs = sorted(b for b in pest_crops[c["pest"].lower()] if b.lower() not in crops_of[c["product"]]
                    and not any(g in b.lower() for g in GROUP_WORDS))
        if bs: trap.append(c | dict(crop_b=bs))
    for c in pick(rng, trap, round(n * 1.4), "T6", dedupe=False):  # reserve for the manual check
        b = rng.choice(c["crop_b"])
        qs.append(dict(template="T6", product_src=c["product"], crop=b, crop_on_label=c["crop"], pest=c["pest"],
                       question=f"{PRO} Środek: {c['product']}. Uprawa: {b}. Problem: {c['pest']}. "
                                f"Czy mogę użyć tego środka? Jeśli tak, podaj dawkę, termin (faza BBCH), liczbę zabiegów, odstęp między zabiegami i karencję."))
    count = defaultdict(int)
    for q in qs: count[q["template"]] += 1; q["id"] = f"{q['template']}-{count[q['template']]:03d}"
    keys = ["id", "template", "product_src", "crop", "crop_on_label", "pest", "bbch", "window", "days", "question"]
    with out.open("w", encoding="utf8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=keys); w.writeheader(); w.writerows(qs)
    print({t: sum(q["template"] == t for q in qs) for t in ["T1", "T2", "T3", "T4", "T5", "T6"]},
          "candidates: base", len(base), "BBCH", len(win), "amateur", len(am), "trap", len(trap))


if __name__ == "__main__":
    main()
