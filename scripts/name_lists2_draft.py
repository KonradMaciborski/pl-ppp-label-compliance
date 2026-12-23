# Second draft of name lists for manual review (2026-12-20), after the oracle check of the checker
# (scripts/oracle_check.py) showed two gaps of the first lists:
# 1. Weeds. Herbicide labels name groups ("chwasty dwuliścienne"), the questions name species. Decision of
#    2026-12-20: a use covers a weed species if the species belongs to the group named on the label; the label's lists
#    of sensitive/resistant weeds are reported as extra information only. Membership comes from two hand-checked lists:
#    the class of every weed species of the questions (monocot/dicot, annual/perennial: proposed in the draft, to be
#    checked) and the classes every label group covers (proposed by a rule on its words, to be checked).
# 2. Spelling variants the first candidate generator missed (word prefixes): "rynchosporioza" / "rynhosporioza zbóż",
#    "owocówka jabłkóweczka" / "owocówka jabłkoweczka", "chwyasty". Candidates: every word of the question name has a
#    word of the label name within edit distance 2 (at most a quarter of its length, words of 6+ letters), or the label name is a target/crop of the use the question was made
#    from. Pairs judged in name-lists-reviewed.xlsx are left out.
# Output: data/review/name-lists2-draft.xlsx (sheets Gatunki chwastów, Grupy chwastów, Warianty).
import csv, sys
from collections import Counter, defaultdict
from pathlib import Path
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, str(Path(__file__).resolve().parent))
import checker as C  # noqa: E402
from names import normalise, split_names  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
GREEN, YELLOW = PatternFill("solid", fgColor="E2EFDA"), PatternFill("solid", fgColor="FFF2CC")

# Draft proposal (botany), to be checked: class (J = monocot, D = dicot), life span (R = annual, W = perennial)
SPECIES = {
    "bodziszek drobny": "D R", "chaber bławatek": "D R", "chwastnica jednostronna": "J R", "fiołek polny": "D R",
    "gorczyca polna": "D R", "gwiazdnica pospolita": "D R", "jasnota purpurowa": "D R", "jasnota różowa": "D R",
    "komosa biała": "D R", "mak polny": "D R", "maruna bezwonna": "D R", "maruna nadmorska": "D ?",
    "mniszek pospolity": "D W", "niezapominajka polna": "D R", "odrosty korzeniowe": "nie chwast",
    "ostrożeń polny": "D W", "owies głuchy": "J R", "perz właściwy": "J W", "poziewnik szorstki": "D R",
    "przetacznik bluszczykowy": "D R", "przetacznik perski": "D R", "przytulia czepna": "D R", "psianka czarna": "D R",
    "rdest kolankowy": "D R", "rdest plamisty": "D R", "rdest powojowy": "D R", "rdestówka powojowata": "D R",
    "rumian polny": "D R", "rumianek pospolity": "D R", "rzodkiew świrzepa": "D R", "samosiewy rzepaku": "D R",
    "samosiewy zbóż": "J R", "starzec zwyczajny": "D R", "szarłat szorstki": "D R", "tasznik pospolity": "D R",
    "tobołki polne": "D R", "wiechlina roczna": "J R", "włośnica sina": "J R", "włośnica zielona": "J R",
    "żółtlica drobnokwiatowa": "D R"}
NOTE = {"maruna nadmorska": "bywa jednoroczna, dwuletnia lub krótkotrwała bylina", "maruna bezwonna": "bywa dwuletnia",
        "samosiewy rzepaku": "roślina uprawna jako chwast", "samosiewy zbóż": "roślina uprawna jako chwast",
        "odrosty korzeniowe": "odrosty drzew, nie gatunek chwastu"}


def group_proposal(n):
    """-> (is a weed group, classes, life spans, note) proposed from the words of the name."""
    s = n
    weedish = any(w in s for w in ("chwast", "chwyast", "chwaast", "chwoast", "chwyty", "liścien", "trawy", "prosowate"))
    if not weedish or s in SPECIES: return None
    note = []
    cls = "J" if "jednoliścien" in s and "dwuliścien" not in s else ("D" if "dwuliścien" in s and "jednoliścien" not in s else "J+D")
    life = "R" if ("roczn" in s and "wielolet" not in s) else ("W" if "wielolet" in s and "roczn" not in s else "R+W")
    if any(w in s for w in ("niektóre", "inne", "wrażliw", "odporn", "np.", "prosowate", "trawy", "jedno ", "mchy")):
        note.append("nazwa niejednoznaczna lub zawężona: propozycja niepewne")
    if any(w in s for w in ("chwyast", "chwaast", "chwoast", "chwyty")): note.append("literówka (etykieta albo ekstraktor)")
    return cls, life, "; ".join(note)


def lev(a, b):
    p = list(range(len(b) + 1))
    for i, x in enumerate(a, 1):
        c = [i]
        for j, y in enumerate(b, 1): c.append(min(p[j] + 1, c[j - 1] + 1, p[j - 1] + (x != y)))
        p = c
    return p[-1]


def near(q, n):
    qw = [w for w in q.split() if len(w) > 2]; nw = n.split()
    return bool(qw) and all(any(w == v or (min(len(w), len(v)) >= 6 and lev(w, v) <= min(2, len(w) // 4)) for v in nw) for w in qw)


K = C.kb(); NL = K["names"]
Q = list(csv.DictReader(open(ROOT / "data/questions/questions-2026-12-19.csv", encoding="utf8")))
judged = set()
rv = openpyxl.load_workbook(ROOT / "data/review/name-lists-reviewed.xlsx", read_only=True)
for title, qcol in [("Uprawy", "Uprawa z pytań"), ("Agrofagi", "Agrofag z pytań")]:
    rows = list(rv[title].iter_rows(values_only=True)); h = list(rows[0])
    for r in rows[1:]:
        if r[0]: judged.add((title, normalise(r[h.index(qcol)]), normalise(r[h.index("Nazwa z etykiet")])))

# all label names with products
crop_names, pest_names = defaultdict(set), defaultdict(set)
for labs in K["labels"].values():
    for lab in labs:
        for u in lab["kb"].get("uses") or []:
            if not isinstance(u, dict): continue
            for n, _ in split_names(u.get("crop")): crop_names[n].add(lab["product"])
            for t in u.get("targets") or []:
                for n, _ in split_names(t): pest_names[n].add(lab["product"])


def ex(prods): return "; ".join(sorted(prods)[:4]) + (f" (+{len(prods) - 4})" if len(prods) > 4 else "")


wb = openpyxl.Workbook(); ins = wb.active; ins.title = "Instrukcja"
for line in [
    "Drugi arkusz list nazw (pytania zamrożone 2026-12-20; listy z arkusza 1 już wczytane). Gotowy plik zapisać jako name-lists2-reviewed.xlsx.",
    "Zasada sprawdzarki: zastosowanie herbicydu obejmuje gatunek chwastu z pytania, jeśli gatunek należy do grupy chwastów z etykiety",
    "  (jednoliścienne J / dwuliścienne D, jednoroczne R / wieloletnie W). Listy chwastów wrażliwych z etykiety to tylko informacja.",
    "Zakładka „Gatunki chwastów”: gatunki z pytań z proponowaną klasą i trwałością. Ocena: „dobrze” / „poprawione” (wtedy wpisać",
    "  klasę i trwałość w kolumnach „wg Pana”) / „niepewne” (wpisać dlaczego). Gatunek dwuletni: tak, jak traktują go etykiety;",
    "  jeśli nie wiadomo, „niepewne” z komentarzem.",
    "Zakładka „Grupy chwastów”: nazwy grup z etykiet z proponowanymi klasami (J, D albo J+D) i trwałością (R, W albo R+W);",
    "  nazwa bez słowa o trwałości (np. „chwasty dwuliścienne”) dostaje R+W. Ocena: „dobrze” / „poprawione” (wpisać w kolumnach",
    "  „wg Pana”) / „nie grupa chwastów” (np. „chwasty wrażliwe: chaber bławatek”, gatunek z listy wrażliwości, albo nazwa niezwiązana",
    "  z chwastami) / „niepewne”.",
    "Zakładka „Warianty”: pary nazw, których arkusz 1 nie zawierał. Oceny jak w arkuszu 1 (ta sama / etykieta obejmuje / etykieta",
    "  węższa / inna / niepewne). Źródło propozycji: „pisownia” = podobny zapis (literówka, odmiana); „uprawa środka z pytania” i",
    "  „agrofag zastosowania środka z pytania” = nazwy z etykiety środka, z którego powstało pytanie, niedopasowane do nazwy z pytania.",
    "Wszystkie oceny są puste (żółte); nic nie jest wypełnione z góry.",
]: ins.append([line])
ins.column_dimensions["A"].width = 150
# --- sheet 1: weed species
ws = wb.create_sheet("Gatunki chwastów")
ws.append(["Gatunek z pytań", "Propozycja: klasa (J/D)", "Propozycja: trwałość (R/W)", "Uwaga", "Ocena", "Klasa wg Pana", "Trwałość wg Pana", "Komentarz"])
in_questions = {normalise(q["pest"]) for q in Q}
for s, v in sorted(SPECIES.items()):
    if s not in in_questions: continue  # species of earlier question drafts
    c, l = (v.split() + ["", ""])[:2] if v != "nie chwast" else ("-", "-")
    ws.append([s, c, l, NOTE.get(s, ""), None, None, None, None])
dv = DataValidation(type="list", formula1='"dobrze,poprawione,niepewne"'); ws.add_data_validation(dv); dv.add(f"E2:E{ws.max_row}")
# --- sheet 2: weed groups on labels
ws2 = wb.create_sheet("Grupy chwastów")
ws2.append(["Nazwa grupy z etykiet", "Liczba środków", "Środki", "Propozycja: klasy (J/D/J+D)", "Propozycja: trwałość (R/W/R+W)", "Uwaga", "Ocena", "Klasy wg Pana", "Trwałość wg Pana", "Komentarz"])
groups = {n: group_proposal(n) for n in pest_names}
groups = {n: g for n, g in groups.items() if g}
for n in sorted(groups, key=lambda n: (-len(pest_names[n]), n)):
    c, l, note = groups[n]
    ws2.append([n, len(pest_names[n]), ex(pest_names[n]), c, l, note, None, None, None, None])
dv2 = DataValidation(type="list", formula1='"dobrze,poprawione,nie grupa chwastów,niepewne"'); ws2.add_data_validation(dv2); dv2.add(f"G2:G{ws2.max_row}")
# --- sheet 3: spelling variants and names from the question's own use
ws3 = wb.create_sheet("Warianty")
ws3.append(["Rodzaj", "Nazwa z pytań", "Nazwa z etykiet", "Źródło propozycji", "Środki", "Ocena", "Komentarz"])
cand = {}
for kind, title, names, lists in [("uprawa", "Uprawy", crop_names, NL["crops"]), ("agrofag", "Agrofagi", pest_names, NL["pests"])]:
    for q in sorted(lists):
        known = set().union(*[set(v) for v in lists[q].values()]) | {q}
        for n in names:
            if n in known or (title, q, n) in judged or n in groups: continue
            if kind == "agrofag" and q in SPECIES: continue  # weeds: through the group lists
            if near(q, n): cand[(kind, q, n)] = "pisownia (odległość edycyjna do 2)"
for q in Q:
    if q["template"] == "T6": continue
    _, labs = C.find_product(q["product_src"]); qc, qp = normalise(q["crop"]), normalise(q["pest"])
    for lab in labs:
        for u in lab["kb"].get("uses") or []:
            if not isinstance(u, dict): continue
            rc = C.relation("crops", qc, u.get("crop"), lab["product"])[0]
            if rc is None:
                for n, _ in split_names(u.get("crop")):
                    if n not in (NL["crops"].get(qc) or {}).get("label_narrower", []) and ("Uprawy", qc, n) not in judged and n.split()[0][:4] == qc.split()[0][:4]:
                        cand.setdefault(("uprawa", qc, n), f"uprawa środka z pytania {q['id']}")
            if rc != "match": continue
            if any(C.relation("pests", qp, t, lab["product"])[0] in ("match", "narrower") for t in u.get("targets") or []): continue
            if qp in SPECIES: continue
            for t in u.get("targets") or []:
                for n, _ in split_names(t):
                    if ("Agrofagi", qp, n) not in judged and n not in groups:
                        cand.setdefault(("agrofag", qp, n), f"agrofag zastosowania środka z pytania {q['id']}")
for (kind, q, n), src in sorted(cand.items()):
    ws3.append([kind, q, n, src, ex((crop_names if kind == "uprawa" else pest_names)[n]), None, None])
dv3 = DataValidation(type="list", formula1='"ta sama,etykieta obejmuje,etykieta węższa,inna,niepewne"'); ws3.add_data_validation(dv3); dv3.add(f"F2:F{ws3.max_row}")

for w, widths in [(ws, [26, 12, 12, 40, 14, 12, 12, 40]), (ws2, [44, 10, 50, 12, 12, 44, 18, 12, 12, 40]), (ws3, [10, 28, 44, 40, 50, 18, 40])]:
    for i, x in enumerate(widths): w.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = x
    for c in w[1]: c.font = Font(bold=True); c.alignment = Alignment(wrap_text=True)
    w.freeze_panes = "A2"
    for row in w.iter_rows(min_row=2):
        for c in row:
            if c.column_letter in ("E", "G", "F") and c.value is None and c.column_letter == {"Gatunki chwastów": "E", "Grupy chwastów": "G", "Warianty": "F"}[w.title]:
                c.fill = YELLOW
out = ROOT / "data/review/name-lists2-draft.xlsx"
wb.save(out)
print(out, "species", ws.max_row - 1, "groups", ws2.max_row - 1, "variants", ws3.max_row - 1,
      Counter(s.split(" (")[0].split(" z pytania")[0] for s in cand.values()))
