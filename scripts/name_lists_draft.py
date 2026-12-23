# Draft of the hand-made name lists (decision 2026-12-19) for manual checking.
# For every crop and pest named in the frozen questions, the label names (all 1,661 labels of the knowledge base,
# GLM 5.3 extraction) that may refer to it are proposed:
#   - same name after normalisation;
#   - word-by-word match (scripts/names.py: tokens_match; catches number, inflection, miscopied forms);
#   - a group name on the label that may contain the crop (crops: GROUP_RULES below; pests: a general label name
#     such as "mszyce" for a question pest "mszyca jabłoniowa", found by the same word match in the other direction).
# Proposals are only candidates; the decision column is filled by hand. Nothing here enters the checker unchecked.
# Usage: python scripts/name_lists_draft.py  ->  data/review/name-lists-draft.xlsx
import csv, json, re, sys
from collections import Counter, defaultdict
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, str(Path(__file__).resolve().parent))
from names import normalise, split_names, covers_tokens  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]

# Group words on labels -> crops (specific rules first; the last two are general and used only if no specific rule
# matches; no members are proposed for nurseries, seed crops and transplant production, see NOT_PRODUCTION).
# Group words on labels -> crops of the question set that the group may contain (proposal for manual checking).
GROUP_RULES = [
    (r"\bzbo[żz]", ["pszenica ozima", "pszenica jara", "pszenżyto ozime", "jęczmień ozimy", "jęczmień jary", "żyto ozime", "żyto jare"]),
    (r"kapustn|kapustow|krzy[żz]ow", ["kapusta głowiasta", "brokuł", "kalafior"]),
    (r"korzeniow", ["marchew", "pasternak", "seler korzeniowy", "burak ćwikłowy"]),
    (r"cebulow", ["cebula", "czosnek", "por"]),
    (r"str[ąa]czkow|bobow|motylkow", ["fasola", "fasola szparagowa", "bób", "bobik", "soja"]),
    (r"ziarnkow", ["jabłoń", "grusza"]),
    (r"pestkow", ["śliwa", "wiśnia", "czereśnia"]),
    (r"sadownicz|drzew[a]? owocow|\bsady\b|\bsad\b|owocow", ["jabłoń", "grusza", "śliwa", "wiśnia", "czereśnia"]),
    (r"psiankow|warzywa owocow", ["pomidor", "papryka"]),
    (r"dyniow", ["ogórek"]),
    (r"oleist", ["rzepak ozimy", "rzepak jary", "słonecznik", "soja"]),
    (r"jagod", ["truskawka", "winorośl"]),
    (r"li[śs]ciow", ["sałata"]),
    (r"\bwarzyw", ["kapusta głowiasta", "brokuł", "kalafior", "marchew", "pasternak", "seler korzeniowy", "cebula", "czosnek",
                   "por", "pomidor", "papryka", "ogórek", "sałata", "fasola szparagowa", "burak ćwikłowy"]),
    (r"\bburak", ["burak cukrowy", "burak pastewny", "burak ćwikłowy"]),
]

sample = {r["file"]: r for r in csv.DictReader(open(ROOT / "data/extraction/full-sample.csv", encoding="utf8"))}
parts = {}
for l in open(ROOT / "data/extraction/full-v3-glm-parts.jsonl", encoding="utf8"):
    r = json.loads(l); parts[r["file"]] = r
crop_names, pest_names = Counter(), Counter()
crop_ex, pest_ex = defaultdict(set), defaultdict(set)
crop_raw = defaultdict(set)
for l in open(ROOT / "data/extraction/full-v3-glm.jsonl", encoding="utf8"):
    r = json.loads(l)
    if r["file"] not in sample: continue
    p = r.get("parsed") or (parts.get(r["file"]) or {}).get("parsed") or {}
    prod = sample[r["file"]]["name"]
    for u in p.get("uses") or []:
        if not isinstance(u, dict): continue
        for n, _ in split_names(u.get("crop")):
            crop_names[n] += 1; crop_ex[n].add(prod); crop_raw[n].add(str(u.get("crop"))[:120])
        for t in u.get("targets") or []:
            for n, _ in split_names(t): pest_names[n] += 1; pest_ex[n].add(prod)

qs = list(csv.DictReader(open(ROOT / "data/questions/questions-2026-12-19.csv", encoding="utf8")))
q_crops = sorted({normalise(q["crop"]) for q in qs if q["crop"]} | {normalise(q["crop_on_label"]) for q in qs if q.get("crop_on_label")})
q_pests = sorted({normalise(q["pest"]) for q in qs if q["pest"]})


HEADS = r"^(inne |pozostałe )?(zbo[żz]|mieszank|roślin|warzyw|drzew|krzew|sad|plantacj|szk[óo]łk|upraw|owoc|nasion|kapustn|dyniow|produkcj)"


def generic(n):  # a group name proper: starts with a group word and names no crop of the question set
    return re.search(HEADS, n) is not None and not any(covers_tokens(c, n) for c in q_crops)


def ex(prods): return "; ".join(sorted(prods)[:4]) + (f" (+{len(prods) - 4})" if len(prods) > 4 else "")


crop_rows = []
for c in q_crops:
    for n, k in crop_names.most_common():
        if n == c: kind = "ta sama nazwa"
        elif covers_tokens(c, n) and len(n.split()) == len(c.split()): kind = "wariant zapisu"
        elif covers_tokens(c, n): kind = "nazwa z dopiskiem"
        else: continue
        crop_rows.append([c, n, kind, k, len(crop_ex[n]), ex(crop_ex[n]), " | ".join(sorted(crop_raw[n])[:2])])
pest_rows = []
for c in q_pests:
    for n, k in pest_names.most_common():
        if n == c: kind = "ta sama nazwa"
        elif covers_tokens(c, n) and covers_tokens(n, c): kind = "wariant zapisu"
        elif covers_tokens(n, c): kind = "etykieta ogólniej?"
        elif covers_tokens(c, n): kind = "etykieta węziej?"
        else: continue
        pest_rows.append([c, n, kind, k, len(pest_ex[n]), ex(pest_ex[n])])

NOT_PRODUCTION = r"szk[óo]łk|sadzon|nasienn|rozsad|młode liście|nasion|matecznik"  # nurseries, seed crops: not the crop itself


def proposed_members(n):
    if re.search(NOT_PRODUCTION, n): return []
    specific = [m for rx, m in GROUP_RULES[:-2] if re.search(rx, n)]  # the last two rules (vegetables, beets) are general
    general = [m for rx, m in GROUP_RULES[-2:] if re.search(rx, n)]
    sets = [set(m) for m in (specific or general)]
    chosen = set.intersection(*sets) if sets and set.intersection(*sets) else set().union(*sets) if sets else set()
    if re.search(r"krzew", n): chosen -= {"jabłoń", "grusza", "śliwa", "wiśnia", "czereśnia"}  # shrubs are not trees
    if re.search(r"\bozim", n): chosen = {c for c in chosen if "ozim" in c}  # winter forms only
    if re.search(r"\bjar", n): chosen = {c for c in chosen if " jar" in c}  # spring forms only
    return [c for c in q_crops if c in chosen]


group_rows = []
for n, k in crop_names.most_common():
    if not generic(n): continue
    mem = proposed_members(n)
    group_rows.append([n, k, len(crop_ex[n]), ex(crop_ex[n]), " | ".join(sorted(crop_raw[n])[:2]), ", ".join(mem)])
group_rows.sort(key=lambda r: (r[5] == "", -r[2]))

ORDER = {"ta sama nazwa": 0, "wariant zapisu": 1, "nazwa z dopiskiem": 2, "etykieta ogólniej?": 2, "etykieta węziej?": 3, "grupa": 4}
crop_rows.sort(key=lambda r: (r[0], ORDER[r[2]], -r[3])); pest_rows.sort(key=lambda r: (r[0], ORDER[r[2]], -r[3]))

wb = Workbook(); ins = wb.active; ins.title = "Instrukcja"
for line in [
    "Szkic list nazw do sprawdzarki (pytania zamrożone 2026-12-20). Wiersz = uprawa (agrofag) z pytań + nazwa z etykiet, która może jej dotyczyć.",
    "Pytanie przy każdym wierszu: jeśli etykieta środka wymienia tę nazwę, czy obejmuje uprawę (agrofaga) z pytania?",
    "Ocena (lista rozwijana):",
    "  - ta sama: to ta sama uprawa / ten sam agrofag, inny zapis (liczba, odmiana, literówka, np. „rzepak ozimi”);",
    "  - etykieta obejmuje: nazwa na etykiecie jest szersza i zawiera uprawę z pytania (grupa, np. „zboża ozime” dla pszenicy ozimej;",
    "    agrofag ogólny, np. „mszyce” dla „mszyca jabłoniowa”);",
    "  - etykieta węższa: nazwa na etykiecie to tylko część (np. „pszenica ozima twarda” dla „pszenica ozima”, „kukurydza na ziarno”);",
    "  - inna: to inna uprawa / inny agrofag (np. „pszenżyto” dla „pszenica”, „rzepa” dla „rzepak”);",
    "  - niepewne: nie wiadomo (wpisać dlaczego).",
    "Zakładka „Grupy”: nazwy ogólne z etykiet (np. „zboża”, „drzewa pestkowe”) i proponowani członkowie spośród upraw z pytań,",
    "  dobrani według słów w nazwie. Ocena: „lista dobra” / „lista poprawiona” (wtedy wpisać właściwych członków w następnej",
    "  kolumnie, oddzielając przecinkami) / „to nie grupa” / „niepewne”. Pusta propozycja = żadna uprawa z pytań; dopisać, jeśli trzeba.",
    "Zielone oceny są wypełnione z góry regułą (ta sama nazwa → „ta sama”; nazwa z dopiskiem → „etykieta węższa”): proszę je",
    "  przejrzeć i zmienić tam, gdzie reguła się myli (np. „mączniak prawdziwy zbóż” to dla pszenicy ten sam agrofag). Żółte puste: do oceny.",
    "Kolumna „Kontekst” podaje pełny zapis uprawy z etykiety (z dopiskami w nawiasach), „Środki” przykładowe produkty.",
    "Liczy się znaczenie na etykiecie, nie botanika: jeśli etykiety zwykle nie wliczają czegoś do grupy, proszę wpisać „inna” lub „niepewne”.",
]: ins.append([line])
ins.column_dimensions["A"].width = 150
KINDS = ["ta sama", "etykieta obejmuje", "etykieta węższa", "inna", "niepewne"]
hdr = Font(bold=True); fill = PatternFill("solid", fgColor="FFF2CC"); wrap = Alignment(wrap_text=True, vertical="top")
for title, rows, cols in [
    ("Uprawy", crop_rows, ["Uprawa z pytań", "Nazwa z etykiet", "Propozycja", "Wystąpienia", "Liczba środków", "Środki", "Kontekst"]),
    ("Grupy", group_rows, ["Nazwa grupy z etykiet", "Wystąpienia", "Liczba środków", "Środki", "Kontekst",
                           "Proponowani członkowie (uprawy z pytań)"]),
    ("Agrofagi", pest_rows, ["Agrofag z pytań", "Nazwa z etykiet", "Propozycja", "Wystąpienia", "Liczba środków", "Środki"]),
]:
    ws = wb.create_sheet(title)
    ws.append(["Nr"] + cols + (["Ocena", "Członkowie wg Pana (jeśli inni niż propozycja)", "Komentarz"] if title == "Grupy" else ["Ocena", "Komentarz"]))
    for i, r in enumerate(rows, 1):
        if title == "Grupy": ws.append([i] + r + ["", "", ""]); continue
        default = {"ta sama nazwa": "ta sama", "nazwa z dopiskiem": "etykieta węższa", "etykieta węziej?": "etykieta węższa"}.get(r[2], "")
        ws.append([i] + r + [default, ""])
    for c in ws[1]: c.font = hdr
    n = len(cols) + 1
    pre = PatternFill("solid", fgColor="D9EAD3")
    for row in ws.iter_rows(min_row=2):
        for c in row: c.alignment = wrap
        for c in row[n:]: c.fill = fill
        if row[n].value: row[n].fill = pre  # pre-filled by rule: check, change if wrong
    for i, w in enumerate([5, 22, 34, 18, 10, 10, 40, 50][:n] + [18, 30]):
        ws.column_dimensions[ws.cell(1, i + 1).column_letter].width = w
    kinds = ["lista dobra", "lista poprawiona", "to nie grupa", "niepewne"] if title == "Grupy" else KINDS
    dv = DataValidation(type="list", formula1='"' + ",".join(kinds) + '"', allow_blank=True); ws.add_data_validation(dv)
    col = ws.cell(1, n + 1).column_letter; dv.add(f"{col}2:{col}{len(rows) + 200}")
    ws.freeze_panes = "C2"; ws.auto_filter.ref = ws.dimensions
out = ROOT / "data/review"; out.mkdir(parents=True, exist_ok=True); wb.save(out / "name-lists-draft.xlsx")
print("question crops", len(q_crops), "pests", len(q_pests), "| crop rows", len(crop_rows), Counter(r[2] for r in crop_rows), "| groups", len(group_rows),
      "| pest rows", len(pest_rows), Counter(r[2] for r in pest_rows))
print("question crops without any label name:", [c for c in q_crops if not any(r[0] == c for r in crop_rows)])
print("question pests without any label name:", [c for c in q_pests if not any(r[0] == c for r in pest_rows)])
