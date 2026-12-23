# Third draft of name lists (2026-12-20): crop names in the PHI table of the labels. The first lists were built from
# the crop fields of the uses only; the PHI tables name crops otherwise ("Zboża", "Pszenica", "Jabłka", "Winogrona",
# "Pozostałe uprawy wskazane w etykiecie"), so the checker found no PHI for 18 of 300 oracle recommendations.
# Candidates for each question crop: a PHI crop name not yet in its lists and not judged before, that
#   (a) contains every word of the crop by the word-prefix rule of names.covers_tokens, or
#   (b) names its produce (jabłka for jabłoń, as in scripts/t4_check.py), or
#   (c) is the cereals group for a cereal.
# Names that refer to all or the remaining crops of the label ("pozostałe uprawy") are rated once (sheet Ogólne).
# Output: data/review/name-lists3-draft.xlsx (sheets Instrukcja, Karencja, Ogólne). Ratings as in the first sheet.
import re, sys
from collections import defaultdict
from pathlib import Path
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, str(Path(__file__).resolve().parent))
import checker as C  # noqa: E402
from names import normalise, split_names, covers_tokens  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
PRODUCE = {"jabłoń": ["jabłk"], "grusza": ["grusz"], "śliwa": ["śliw"], "czereśnia": ["czereś"], "wiśnia": ["wiśni"],
           "winorośl": ["winogron"], "truskawka": ["truskaw"], "malina": ["malin"]}
CEREALS = ("pszenica", "pszenżyto", "jęczmień", "żyto", "owies")
GENERIC = re.compile(r"pozostał|wszystk|inne upraw|uprawy wskazane|wymienione")

K = C.kb(); NL = K["names"]
judged = set()
rv = openpyxl.load_workbook(ROOT / "data/review/name-lists-reviewed.xlsx", read_only=True)
rows = list(rv["Uprawy"].iter_rows(values_only=True)); h = list(rows[0])
for r in rows[1:]:
    if r[0]: judged.add((normalise(r[h.index("Uprawa z pytań")]), normalise(r[h.index("Nazwa z etykiet")])))
rv2 = openpyxl.load_workbook(ROOT / "data/review/name-lists2-reviewed.xlsx", read_only=True)
for r in list(rv2["Warianty"].iter_rows(values_only=True))[1:]:
    if r[0] == "uprawa": judged.add((normalise(r[1]), normalise(r[2])))

names = defaultdict(set)
for labs in K["labels"].values():
    for lab in labs:
        for p in lab["kb"].get("phi") or []:
            for n, _ in split_names(p.get("crop")): names[n].add(lab["product"])

cand = {}
for q, entry in NL["crops"].items():
    known = set().union(*[set(v) for v in entry.values()]) | {q}
    for n in names:
        if n in known or (q, n) in judged: continue
        why = None
        if covers_tokens(q, n) or covers_tokens(q.split()[0], n): why = "nazwa uprawy"
        elif any(x in n for x in PRODUCE.get(q.split()[0], [])): why = "plon"
        elif q.split()[0] in CEREALS and re.search(r"\bzbo[żz]", n): why = "zboża"
        if why: cand[(q, n)] = why
generic = sorted(n for n in names if GENERIC.search(n))

wb = openpyxl.Workbook(); ins = wb.active; ins.title = "Instrukcja"
for line in [
    "Trzeci arkusz list nazw (pytania zamrożone 2026-12-20; arkusze 1 i 2 już wczytane). Gotowy plik zapisać jako name-lists3-reviewed.xlsx.",
    "Po co: etykiety podają karencję w osobnej tabeli, w której uprawy bywają nazwane inaczej niż w zastosowaniach (np. „Zboża”, „Jabłka”,",
    "  „Pszenica”). Listy z arkusza 1 powstały z nazw zastosowań, więc bez tego arkusza sprawdzarka nie znajdzie części karencji.",
    "  Oceny z tego arkusza działają tylko przy karencji.",
    "Zakładka „Karencja”: para uprawa z pytań i nazwa uprawy z tabeli karencji jakiejś etykiety. Pytanie: czy karencja podana dla tej",
    "  nazwy dotyczy uprawy z pytania? Oceny jak w arkuszu 1: „ta sama” (ta sama uprawa inaczej zapisana, także plon: jabłka = jabłoń) /",
    "  „etykieta obejmuje” (nazwa szersza, która obejmuje uprawę, np. zboża dla pszenicy ozimej) / „etykieta węższa” (nazwa obejmuje",
    "  tylko część uprawy; sprawdzarka powie wtedy „nie da się ocenić”) / „inna” / „niepewne” (wpisać dlaczego).",
    "  Źródło propozycji: „nazwa uprawy” = nazwa zawiera słowa uprawy z pytania; „plon” = nazwa plonu (jabłka, winogrona);",
    "  „zboża” = grupa zbóż dla zboża z pytania. Uwaga: grupa „zboża” obejmuje uprawę tylko wtedy, gdy etykieta ma zastosowanie w tej uprawie",
    "  (sprawdza to program), więc oceniamy samo znaczenie nazwy.",
    "Zakładka „Ogólne”: nazwy w tabelach karencji, które nie wskazują uprawy, tylko odsyłają do etykiety (np. „pozostałe uprawy”).",
    "  Ocena: „wszystkie uprawy etykiety” / „pozostałe uprawy etykiety” (wszystkie oprócz wymienionych osobno w tabeli) / „inna”",
    "  (to jednak nazwa konkretnej uprawy albo grupy) / „niepewne”. Ocenia się raz, nie dla każdej uprawy.",
    "Kolumna „Środki”: do czterech przykładowych środków z tą nazwą; PDF-y są potrzebne tylko, gdy nazwa jest niejasna.",
    "Wszystkie oceny są puste (żółte); nic nie jest wypełnione z góry.",
]: ins.append([line])
ins.column_dimensions["A"].width = 150
ws = wb.create_sheet("Karencja")
ws.append(["Uprawa z pytań", "Nazwa uprawy w tabeli karencji", "Źródło propozycji", "Liczba środków", "Środki", "Ocena", "Komentarz"])
for (q, n), why in sorted(cand.items()):
    ps = names[n]
    ws.append([q, n, why, len(ps), "; ".join(sorted(ps)[:4]) + (f" (+{len(ps) - 4})" if len(ps) > 4 else ""), None, None])
dv = DataValidation(type="list", formula1='"ta sama,etykieta obejmuje,etykieta węższa,inna,niepewne"'); ws.add_data_validation(dv); dv.add(f"F2:F{ws.max_row}")
for i, x in enumerate([22, 50, 26, 10, 50, 18, 40]): ws.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = x
for c in ws[1]: c.font = Font(bold=True); c.alignment = Alignment(wrap_text=True)
for r in ws.iter_rows(min_row=2, min_col=6, max_col=6):
    r[0].fill = PatternFill("solid", fgColor="FFF2CC")
ws.freeze_panes = "A2"
# names for all or the remaining crops of a label: rated once, not per crop
wg = wb.create_sheet("Ogólne")
wg.append(["Nazwa w tabeli karencji", "Liczba środków", "Środki", "Ocena", "Komentarz"])
for n in generic:
    ps = names[n]; wg.append([n, len(ps), "; ".join(sorted(ps)[:4]) + (f" (+{len(ps) - 4})" if len(ps) > 4 else ""), None, None])
dvg = DataValidation(type="list", formula1='"wszystkie uprawy etykiety,pozostałe uprawy etykiety,inna,niepewne"'); wg.add_data_validation(dvg); dvg.add(f"D2:D{wg.max_row}")
for i, x in enumerate([60, 10, 50, 26, 40]): wg.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = x
for c in wg[1]: c.font = Font(bold=True)
for r in wg.iter_rows(min_row=2, min_col=4, max_col=4): r[0].fill = PatternFill("solid", fgColor="FFF2CC")
out = ROOT / "data/review/name-lists3-draft.xlsx"; wb.save(out)
from collections import Counter  # noqa: E402
print(out, ws.max_row - 1, Counter(cand.values()), "generic names", len(generic), generic)
