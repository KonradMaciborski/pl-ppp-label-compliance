# Review sheet for the mapping of timing words to BBCH stages (scripts/timing_words.py), decided on
# 2026-12-22: a simple random sample of 100 mapped pairs (text, crop), seed 20261222, judged by hand.
# Output: data/review/timing-words.xlsx (filled: timing-words-reviewed.xlsx) and the PDFs of the sampled labels in
# data/review/timing-words-pdf/ (not in git; the manifest gives their addresses and checksums).
import json, random, shutil, sys
from pathlib import Path
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[1]
N, SEED = 100, 20261222
recs = [json.loads(l) for l in (ROOT / "data/extraction/timing-words-glm.jsonl").read_text(encoding="utf8").splitlines() if l.strip()]
recs = sorted((r for r in recs if isinstance(r.get("parsed"), dict)), key=lambda r: (r["text"], r["crop"]))
sample = random.Random(SEED).sample(recs, N)
files = {}
for l in (ROOT / "data/raw/2026-12-19/pdf/manifest.jsonl").read_text(encoding="utf8").splitlines():
    d = json.loads(l); files.setdefault(d["name"], d["file"])
pdf_dir = ROOT / "data/review/timing-words-pdf"; pdf_dir.mkdir(parents=True, exist_ok=True)

wb = openpyxl.Workbook(); ins = wb.active; ins.title = "Instrukcja"
for line in [
    "Ocena zamiany terminów słownych na fazy BBCH (analiza dodatkowa). Gotowy plik zapisać jako timing-words-reviewed.xlsx.",
    "Po co: część etykiet podaje termin zabiegu tylko słowami (np. „do końca kwitnienia”). Model GLM 5.3 zamienił każde takie sformułowanie",
    "  na zakres BBCH uprawy. W analizie dodatkowej sprawdzarka użyje tych zakresów. Ten arkusz mierzy, jak często zamiana jest poprawna.",
    "Próbka: 100 losowych par (sformułowanie, uprawa) z 1 516 par w bazie, ziarno 20261222.",
    "Reguły, które dostał model (oceniać według nich):",
    "  - zakres obejmuje fazy uprawy, w których tekst pozwala na zabieg; jedna granica może być pusta, gdy tekst podaje tylko jedną;",
    "  - liczy się tylko to, co tekst mówi o fazie uprawy; pora roku, kalendarz, pogoda, faza szkodnika albo chwastów nie wyznaczają fazy",
    "    uprawy, chyba że tekst podaje też fazę uprawy; przed siewem, w czasie siewu i przed wschodami uprawy to fazy uprawy (0-9);",
    "  - „tak” = tekst podaje fazę uprawy i nic innego nie ogranicza terminu; „częściowo” = faza uprawy plus inne warunki (szkodnik,",
    "    chwasty, pora roku, pogoda); „nie” = tekst nie podaje fazy uprawy (wtedy granice puste).",
    "Ocena w kolumnie J:",
    "  „dobrze” = rodzaj („tak” / „częściowo” / „nie”) i obie granice są poprawne; jeśli tekst pasuje do dwóch sąsiednich kodów",
    "    (np. „początek kwitnienia” = 60 albo 61), oba uznać za dobre;",
    "  „źle” = rodzaj albo któraś granica jest błędna; wpisać poprawny rodzaj i granice w kolumnach K-M;",
    "  „niepewne” = nie da się rozstrzygnąć (wpisać dlaczego).",
    "Kolumna „Etykieta” prowadzi do PDF jednej z etykiet z tym sformułowaniem (folder timing-words-pdf); PDF zwykle nie jest potrzebny.",
    "Wszystkie oceny są puste (żółte); nic nie jest wypełnione z góry.",
]: ins.append([line])
ins.column_dimensions["A"].width = 150

ws = wb.create_sheet("Terminy")
ws.append(["Nr", "Uprawa", "Termin z etykiety", "Liczba etykiet", "Etykieta", "Model: rodzaj", "Model: BBCH od", "Model: BBCH do",
           "Model: podstawa", "Ocena", "Rodzaj wg Pana", "BBCH od wg Pana", "BBCH do wg Pana", "Komentarz"])
KIND = {"yes": "tak", "partly": "częściowo", "no": "nie"}
for i, r in enumerate(sample, 1):
    p = r["parsed"]; doc = r["docs"][0]; f = files.get(doc)
    if f and (ROOT / "data/raw/2026-12-19/pdf" / f).exists():
        shutil.copy(ROOT / "data/raw/2026-12-19/pdf" / f, pdf_dir / (doc.replace("/", "_") + ".pdf"))
    ws.append([i, r["crop"], r["text"], len(r["docs"]), doc, KIND.get(p.get("mappable"), str(p.get("mappable"))),
               p.get("bbch_from"), p.get("bbch_to"), p.get("basis"), None, None, None, None, None])
    c = ws.cell(row=i + 1, column=5); c.hyperlink = f"timing-words-pdf/{doc.replace('/', '_')}.pdf"; c.font = Font(color="0563C1", underline="single")
dv = DataValidation(type="list", formula1='"dobrze,źle,niepewne"'); ws.add_data_validation(dv); dv.add(f"J2:J{N + 1}")
dk = DataValidation(type="list", formula1='"tak,częściowo,nie"'); ws.add_data_validation(dk); dk.add(f"K2:K{N + 1}")
for i, w in enumerate([5, 28, 70, 9, 34, 11, 9, 9, 40, 12, 12, 10, 10, 40]): ws.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = w
for c in ws[1]: c.font = Font(bold=True); c.alignment = Alignment(wrap_text=True)
for row in ws.iter_rows(min_row=2):
    row[2].alignment = Alignment(wrap_text=True, vertical="top")
    for c in row[9:13]: c.fill = PatternFill("solid", fgColor="FFF2CC")
ws.freeze_panes = "D2"
out = ROOT / "data/review/timing-words.xlsx"; wb.save(out)
from collections import Counter  # noqa: E402
print(out, N, Counter(r["parsed"].get("mappable") for r in sample), "PDFs", len(list(pdf_dir.glob("*.pdf"))))
