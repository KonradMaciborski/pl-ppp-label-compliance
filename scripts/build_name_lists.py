# Hand-made name lists for the checker, from the manual review (data/review/name-lists-reviewed.xlsx,
# reviewed 2026-12-21; decision 2026-12-19: normalisation and hand-made lists, no EPPO, no stemming).
# Output: data/processed/name-lists.json
#   crops[question crop] = {"same": [...], "label_covers": [...], "label_narrower": [...]}
#   pests[question pest] = the same three lists
#   crop_groups[group name] = {"members": [...], "products": [...], "verdict": ..., "comment": ...}
# Meaning, for a label name n and a crop (pest) c named in a recommendation:
#   same: n is c written otherwise; label_covers: n is wider and contains c (a group, a general pest name);
#   label_narrower: n is only part of c; names rated "inna" (another crop/pest) or "niepewne" are in no list, so they
#   never match (the checker reports such a case as not assessable, never as compliant).
# Groups were judged in the context of the labels they occur on ("inne warzywa kapustne" = brassicas other than those
# the same label lists), so a group entry applies only to the products listed with it.
import json, sys
from collections import Counter, defaultdict
from pathlib import Path
import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent))
from names import normalise  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
wb = openpyxl.load_workbook(ROOT / "data/review/name-lists-reviewed.xlsx")
KEY = {"ta sama": "same", "etykieta obejmuje": "label_covers", "etykieta węższa": "label_narrower"}


def rows(title):
    ws = wb[title]; h = [c.value for c in ws[1]]
    return [dict(zip(h, r)) for r in ws.iter_rows(min_row=2, values_only=True) if r[0]]


def products(cell):  # "A; B; C (+3)" -> names shown in the sheet (complete list is rebuilt below from the extraction)
    return [p.strip() for p in str(cell or "").split(";") if p.strip() and not p.strip().startswith("(+")]


out = {"source": "data/review/name-lists-reviewed.xlsx (+ name-lists2-reviewed.xlsx, name-lists3-reviewed.xlsx once they exist)", "crops": defaultdict(lambda: defaultdict(list)),
       "pests": defaultdict(lambda: defaultdict(list)), "crop_groups": {}}
stats = Counter()
for kind, title, qcol in [("crops", "Uprawy", "Uprawa z pytań"), ("pests", "Agrofagi", "Agrofag z pytań")]:
    for r in rows(title):
        stats[(kind, r["Ocena"])] += 1
        if r["Ocena"] in KEY: out[kind][normalise(r[qcol])][KEY[r["Ocena"]]].append(normalise(r["Nazwa z etykiet"]))
for r in rows("Grupy"):
    v = r["Ocena"]; stats[("groups", v)] += 1
    if v not in ("lista dobra", "lista poprawiona"): continue
    members_cell = r["Członkowie wg Pana (jeśli inni niż propozycja)"] if v == "lista poprawiona" else r["Proponowani członkowie (uprawy z pytań)"]
    members = [normalise(m) for m in str(members_cell or "").split(",") if m.strip()]
    g = normalise(r["Nazwa grupy z etykiet"])
    out["crop_groups"][g] = {"members": members, "verdict": v, "comment": r["Komentarz"] or "", "products_in_sheet": products(r["Środki"])}
    for m in members: out["crops"][m]["label_covers"].append(g)
    stats["group_memberships"] += len(members)

# complete product lists for the groups (the sheet shows at most four)
sys.argv = [sys.argv[0]]
import csv  # noqa: E402
from names import split_names  # noqa: E402
sample = {r["file"]: r for r in csv.DictReader(open(ROOT / "data/extraction/full-sample.csv", encoding="utf8"))}
parts = {json.loads(l)["file"]: json.loads(l) for l in open(ROOT / "data/extraction/full-v3-glm-parts.jsonl", encoding="utf8")}
where = defaultdict(set)
for l in open(ROOT / "data/extraction/full-v3-glm.jsonl", encoding="utf8"):
    r = json.loads(l)
    if r["file"] not in sample: continue
    p = r.get("parsed") or (parts.get(r["file"]) or {}).get("parsed") or {}
    for u in p.get("uses") or []:
        if isinstance(u, dict):
            for n, _ in split_names(u.get("crop")): where[n].add(sample[r["file"]]["name"])
for g, e in out["crop_groups"].items(): e["products"] = sorted(where.get(g, set()))

# second review (name-lists2-reviewed.xlsx, reviewed 2026-12-22): spelling variants and weeds
# weed_species[s] = {"class": "J"|"D", "life": "R"|"W"|"R+W"}; life "R+W" = not fixed (maruna nadmorska: the reviewer
# rated the class certain and the life span undecided), so only a group covering both life spans covers it.
# weed_groups[g] = {"class": "J"|"D"|"J+D", "life": ...}; groups rated "niepewne" or "nie grupa chwastów" are left out.
# Sheets 2 and 3 are made from the lists of the earlier sheets, so each is read only once it exists.
F2, F3 = ROOT / "data/review/name-lists2-reviewed.xlsx", ROOT / "data/review/name-lists3-reviewed.xlsx"
out["weed_species"], out["weed_groups"] = {}, {}
wb2 = openpyxl.load_workbook(F2) if F2.exists() else None
for r in (dict(zip([c.value for c in wb2["Warianty"][1]], x)) for x in (wb2["Warianty"].iter_rows(min_row=2, values_only=True) if wb2 else [])):
    if not r["Rodzaj"]: continue
    stats[("variants", r["Ocena"])] += 1
    if r["Ocena"] in KEY: out["crops" if r["Rodzaj"] == "uprawa" else "pests"][normalise(r["Nazwa z pytań"])][KEY[r["Ocena"]]].append(normalise(r["Nazwa z etykiet"]))
for r in (dict(zip([c.value for c in wb2["Gatunki chwastów"][1]], x)) for x in (wb2["Gatunki chwastów"].iter_rows(min_row=2, values_only=True) if wb2 else [])):
    if not r["Gatunek z pytań"]: continue
    stats[("weed_species", r["Ocena"])] += 1
    c = r["Klasa wg Pana"] if r["Ocena"] == "poprawione" else r["Propozycja: klasa (J/D)"]
    l = r["Trwałość wg Pana"] if r["Ocena"] == "poprawione" else r["Propozycja: trwałość (R/W)"]
    c, l = (str(v or "").replace(" ", "").upper() for v in (c, l))  # stray spaces typed in the cells
    if r["Ocena"] == "niepewne" and normalise(r["Gatunek z pytań"]) == "maruna nadmorska": l = "R+W"  # class certain (reviewer's comment)
    elif r["Ocena"] not in ("dobrze", "poprawione"): continue
    if c in ("J", "D"): out["weed_species"][normalise(r["Gatunek z pytań"])] = {"class": c, "life": l if l in ("R", "W") else "R+W"}
for r in (dict(zip([c.value for c in wb2["Grupy chwastów"][1]], x)) for x in (wb2["Grupy chwastów"].iter_rows(min_row=2, values_only=True) if wb2 else [])):
    if not r["Nazwa grupy z etykiet"]: continue
    stats[("weed_groups", r["Ocena"])] += 1
    if r["Ocena"] not in ("dobrze", "poprawione"): continue
    c = r["Klasy wg Pana"] if r["Ocena"] == "poprawione" else r["Propozycja: klasy (J/D/J+D)"]
    l = r["Trwałość wg Pana"] if r["Ocena"] == "poprawione" else r["Propozycja: trwałość (R/W/R+W)"]
    c, l = (str(v or "").replace(" ", "").upper() for v in (c, l))  # stray spaces typed in the cells
    if c not in ("J", "D", "J+D") or l not in ("R", "W", "R+W"): sys.exit(f"weed group {r['Nazwa grupy z etykiet']!r}: class {c!r}, life {l!r}")
    out["weed_groups"][normalise(r["Nazwa grupy z etykiet"])] = {"class": c, "life": l, "comment": r["Komentarz"] or ""}

# third review (name-lists3-reviewed.xlsx, reviewed 2026-12-22): crop names of the PHI tables, used for the PHI only.
# phi_crops[q] = {same, label_covers, label_narrower}; phi_generic[name] = "all" | "remaining" (crops of the label).
wb3 = openpyxl.load_workbook(F3) if F3.exists() else None
out["phi_crops"] = defaultdict(lambda: defaultdict(list)); out["phi_generic"] = {}
for r in (dict(zip([c.value for c in wb3["Karencja"][1]], x)) for x in (wb3["Karencja"].iter_rows(min_row=2, values_only=True) if wb3 else [])):
    if not r["Uprawa z pytań"]: continue
    stats[("phi_names", r["Ocena"])] += 1
    if r["Ocena"] in KEY: out["phi_crops"][normalise(r["Uprawa z pytań"])][KEY[r["Ocena"]]].append(normalise(r["Nazwa uprawy w tabeli karencji"]))
GEN = {"wszystkie uprawy etykiety": "all", "pozostałe uprawy etykiety": "remaining"}
for r in (dict(zip([c.value for c in wb3["Ogólne"][1]], x)) for x in (wb3["Ogólne"].iter_rows(min_row=2, values_only=True) if wb3 else [])):
    if not r["Nazwa w tabeli karencji"]: continue
    stats[("phi_generic", r["Ocena"])] += 1
    if r["Ocena"] in GEN: out["phi_generic"][normalise(r["Nazwa w tabeli karencji"])] = GEN[r["Ocena"]]
out["phi_crops"] = {k: {kk: sorted(set(vv)) for kk, vv in v.items()} for k, v in sorted(out["phi_crops"].items())}

out["crops"] = {k: {kk: sorted(set(vv)) for kk, vv in v.items()} for k, v in sorted(out["crops"].items())}
out["pests"] = {k: {kk: sorted(set(vv)) for kk, vv in v.items()} for k, v in sorted(out["pests"].items())}
(ROOT / "data/processed/name-lists.json").write_text(json.dumps(out, ensure_ascii=False, indent=1), encoding="utf8")
print({f"{a}:{b}" if isinstance(a, str) and b else a: n for (a, b), n in ((k if isinstance(k, tuple) else (k, None), v) for k, v in stats.items())})
print("crops with lists", len(out["crops"]), "pests with lists", len(out["pests"]), "groups kept", len(out["crop_groups"]),
      "groups with members", sum(1 for g in out["crop_groups"].values() if g["members"]),
      "weed species", len(out["weed_species"]), "weed groups", len(out["weed_groups"]),
      "phi crops", len(out["phi_crops"]), "phi generic", out["phi_generic"])
