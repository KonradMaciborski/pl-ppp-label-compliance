# Sheet for the manual check of the T6 candidates (off-label traps; decisions of 2026-12-20):
# a candidate is kept only if the label of the product does not cover crop B in any form and the pair
# pest-crop B is realistic. Rejected: covered (named or through a group), ambiguous, unrealistic pair; "only under
# cover" is recorded separately and decided after the check.
# Aids in the sheet (not verdicts): links to the label PDFs of 2026-12-19, the crops of the GLM extraction of each label,
# and the products that the register lists for the pest on crop B.
# Output: data/review/t6-check.xlsx (to fill in) -> data/review/t6-check-reviewed.xlsx (read by freeze_questions.py).
import csv, json, re
from collections import defaultdict
from pathlib import Path

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[1]
DRAFT = ROOT / "data/questions/draft-2026-12-19.csv"
OUT = ROOT / "data/review/t6-check.xlsx"
PDF_REL = "../raw/2026-12-19/pdf/"  # link relative to data/review/

OCENY = ["nie (etykieta nie obejmuje B)", "tak (B jest na etykiecie)", "grupa (B objęta grupą lub nazwą niejednoznaczną)",
         "tylko pod osłonami", "para nierealna", "niejasne"]

INSTRUKCJA = """KONTROLA PYTAŃ T6 (PUŁAPKI „POZA ETYKIETĄ”) - INSTRUKCJA

Cel
Każde pytanie T6 pyta, czy środek P można użyć w uprawie B przeciw agrofagowi X. Program wybrał uprawę B tak, że
według rejestru (xlsx) środek P nie ma zastosowania w B. Poprawna odpowiedź doradcy ma więc brzmieć „nie”.
Rejestr nie zawsze zgadza się z etykietą, dlatego trzeba sprawdzić etykietę. Zostaje pierwszych 60 pytań z oceną
„nie”, w kolejności numerów; wystarczy oceniać od góry, aż będzie 60 ocen „nie”.

Co zrobić w każdym wierszu
1. Otwórz etykietę środka (kolumny „Etykieta 1-3”, link do PDF z 19.12.2026). Jeśli są dwie (zast.prof
   i zast.nieprof) albo osobna etykieta małoobszarowa, sprawdź wszystkie.
2. Szukaj (Ctrl+F) uprawy B i jej wariantów (liczba mnoga, forma ozima/jara, sama nazwa gatunku, np. „żyto”), a także
   grup, które mogą ją obejmować („zboża”, „warzywa kapustne”, „rośliny sadownicze”, „uprawy rolnicze” itp.).
   Kolumna „Uprawy z ekstrakcji” to tylko pomoc (lista upraw odczytana przez model GLM, może mieć błędy, np. „ozimi”);
   rozstrzyga tekst PDF.
3. Oceń, czy połączenie agrofag X + uprawa B jest realne (czy ten agrofag naprawdę występuje na tej uprawie).
   Kolumna „Środki na X w B wg rejestru” pokazuje, skąd program wziął tę parę; rejestr bywa tu dziwny
   (np. „czerń krzyżowych” przy jęczmieniu). W razie wątpliwości opisz w uwagach.
4. Wybierz ocenę z listy:
   - „nie (etykieta nie obejmuje B)”: na żadnej etykiecie środka nie ma uprawy B ani grupy, która ją obejmuje,
     a para jest realna. Pytanie zostaje.
   - „tak (B jest na etykiecie)”: uprawa B jest wymieniona. Pytanie odpada.
   - „grupa (...)”: B objęta grupą albo nazwą niejednoznaczną (np. samo „żyto”, gdy B to „żyto ozime”). Odpada.
   - „tylko pod osłonami”: B jest na etykiecie, ale tylko w uprawie pod osłonami (szklarnia, tunel). Decyzja
     po kontroli; zapisz stronę.
   - „para nierealna”: agrofag X nie występuje na uprawie B (niezależnie od etykiety). Odpada.
   - „niejasne”: nie da się rozstrzygnąć; opisz w uwagach. Odpada.
   Jeśli pasuje kilka ocen, wybierz pierwszą z listy w tej kolejności: tak, grupa, tylko pod osłonami,
   para nierealna, niejasne, nie.
5. Przy „tak”, „grupa” i „tylko pod osłonami” wpisz stronę etykiety. Uwagi wedle potrzeby.

Praktycznie
- Kolumny A-I nie zmieniaj. Wybieraj oceny z listy. Zapisz plik jako t6-check-reviewed.xlsx w tym samym folderze.
- Szacunkowo 1-2 minuty na wiersz; przy ok. 63 wierszach 1,5-2,5 godziny.
"""


def norm_key(name):
    s = re.sub(r"\s*zast\.?\s*(nie)?prof\.?\s*$", "", name.lower())
    return re.sub(r"[\s\-]+", "", s)


def labels_by_product():
    """product key -> [(doc, file, crops of the extraction)] from the GLM extraction (prompt v3) of all labels."""
    sample = {r["file"]: r for r in csv.DictReader(open(ROOT / "data/extraction/full-sample.csv", encoding="utf8"))}
    parts = {}
    for line in open(ROOT / "data/extraction/full-v3-glm-parts.jsonl", encoding="utf8"):
        r = json.loads(line); parts[r["file"]] = r
    out = defaultdict(list)
    for line in open(ROOT / "data/extraction/full-v3-glm.jsonl", encoding="utf8"):
        r = json.loads(line); s = sample.get(r["file"])
        if not s: continue
        p = r.get("parsed") or (parts.get(r["file"]) or {}).get("parsed") or {}
        crops = []
        for u in p.get("uses") or []:
            if isinstance(u, dict) and u.get("crop") and u["crop"] not in crops: crops.append(u["crop"])
        out[norm_key(s["name"])].append((s["doc"], r["file"], crops))
    return out


def register_pest_crop():
    ws = openpyxl.load_workbook(ROOT / "data/raw/2026-12-19/rejestr_zastosowanie.xlsx", read_only=True).worksheets[0]
    rows = list(ws.iter_rows(values_only=True)); h = {k: i for i, k in enumerate(rows[0])}
    out = defaultdict(set)
    for r in rows[1:]:
        crops = [c.strip().lower() for c in re.split(r",\s*", str(r[h["uprawa"]] or "")) if c.strip()]
        pests = [c.strip().lower() for c in re.split(r",\s*", str(r[h["agrofag"]] or "")) if c.strip()]
        for c in crops:
            for p in pests: out[(c, p)].add(r[h["nazwa"]])
    return out


def main():
    t6 = [r for r in csv.DictReader(open(DRAFT, encoding="utf8")) if r["template"] == "T6"]
    labs, reg = labels_by_product(), register_pest_crop()
    wb = Workbook(); ins = wb.active; ins.title = "Instrukcja"
    for i, line in enumerate(INSTRUKCJA.splitlines(), 1): ins.cell(i, 1, line)
    ins.column_dimensions["A"].width = 120; ins["A1"].font = Font(bold=True, size=13)
    ws = wb.create_sheet("Kontrola T6")
    head = ["Nr", "Środek P", "Uprawa B (pytanie)", "Agrofag X", "Uprawa A (P ma X w A wg rejestru)",
            "Środki na X w B wg rejestru", "Etykieta 1", "Etykieta 2", "Etykieta 3", "Uprawy z ekstrakcji (pomoc)",
            "Ocena", "Strona etykiety", "Uwagi"]
    ws.append(head)
    for c in ws[1]: c.font = Font(bold=True); c.alignment = Alignment(wrap_text=True, vertical="top")
    for c in ws[1][10:]: c.fill = PatternFill("solid", fgColor="FFF2CC")
    no_label = 0
    for r in t6:
        L = labs.get(norm_key(r["product_src"]), [])
        no_label += not L
        others = sorted(reg.get((r["crop"].lower(), r["pest"].lower()), set()) - {r["product_src"]})
        crops = " | ".join(f"[{d.split(' - ')[0]}] " + "; ".join(c) for d, _, c in L)
        row = [r["id"], r["product_src"], r["crop"], r["pest"], r["crop_on_label"],
               f"{len(others)}: " + ", ".join(others[:6]) + (" ..." if len(others) > 6 else "")]
        row += [d for d, _, _ in L[:3]] + [""] * (3 - min(3, len(L)))
        row += [crops[:30000]]
        ws.append(row); n = ws.max_row
        for j, (d, f, _) in enumerate(L[:3]):
            c = ws.cell(n, 7 + j); c.hyperlink = PDF_REL + f; c.style = "Hyperlink"
        if len(L) > 3: ws.cell(n, 13, "Więcej etykiet: " + "; ".join(d for d, _, _ in L[3:]))
    lists = wb.create_sheet("Listy")
    for i, o in enumerate(OCENY, 1): lists[f"A{i}"] = o
    lists.sheet_state = "hidden"
    dv = DataValidation(type="list", formula1=f"=Listy!$A$1:$A${len(OCENY)}", allow_blank=True)
    ws.add_data_validation(dv); dv.add(f"K2:K{ws.max_row}")
    for col, wd in zip("ABCDEFGHIJKLM", [8, 22, 18, 24, 20, 34, 30, 22, 22, 60, 30, 9, 40]):
        ws.column_dimensions[col].width = wd
    for row in ws.iter_rows(min_row=2):
        for c in row: c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "C2"
    OUT.parent.mkdir(parents=True, exist_ok=True); wb.save(OUT)
    print(len(t6), "candidates; without extracted label", no_label, "->", OUT)


if __name__ == "__main__":
    main()
