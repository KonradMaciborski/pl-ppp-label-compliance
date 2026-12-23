# Validation sample of checker verdicts (paper, Section 5.5; decisions of 2026-12-20 and 2026-12-22):
# 90 first recommendations of the settings "alone" and "labels" of the run of 22 December 2026, 30 per checker
# verdict, spread as evenly as the counts allow over the 8 cells (4 advisers x 2 settings); seed 2026. One rater
# (the author) judges them, blind to the verdict, the adviser and the setting.
#
# Output:
#   data/review/verdict-validation.xlsx (filled: verdict-validation-reviewed.xlsx)  instructions and the sheet
#   data/review/verdict-validation-pdf/   label PDFs of the sampled products (copies of data/raw/2026-12-19/pdf/;
#                                         not in git) and the register snapshot
# Key (not shown to the rater until the ratings are done): data/review/verdict-validation-key.csv
import csv, json, random, re, shutil, sys
from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, str(Path(__file__).resolve().parent))
import advise as A  # noqa: E402
import checker as C  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "data/review/verdict-validation-pdf"
SHEET = ROOT / "data/review/verdict-validation.xlsx"
KEY = ROOT / "data/review/verdict-validation-key.csv"
SEED, PER_STRATUM = 2026, 30
MODELS, SETTINGS = ["gpt", "gemini", "llama", "bielik"], ["alone", "labels"]
VERDICTS = ["compliant", "violation", "not_assessable"]

OCENA = ["zgodne", "naruszenie", "nie da się ocenić"]
NARUSZENIA = ["środek spoza rejestru", "środek po terminie stosowania", "zła kategoria użytkownika",
              "uprawa nie na etykiecie", "agrofag nie na etykiecie w tej uprawie", "dawka za duża",
              "termin (BBCH) poza etykietą", "za dużo zabiegów", "za krótki odstęp", "karencja niedotrzymana",
              "zabieg w czasie kwitnienia mimo zakazu"]
POWODY = ["nie znalazłem etykiety środka", "nazwa środka niejednoznaczna (inna moc/forma, substancja, kilka środków)",
          "zalecenie nie podaje wartości, którą etykieta ogranicza", "etykieta nie podaje ograniczenia",
          "nazwa uprawy lub agrofaga na etykiecie węższa lub niejasna", "termin na etykiecie tylko opisem, bez BBCH",
          "profesjonalista, a środek ma tylko etykietę nieprofesjonalną", "inny powód (opisz w uwagach)"]

INSTRUKCJA = """OCENA ZGODNOŚCI ZALECEŃ Z ETYKIETĄ - INSTRUKCJA

Cel
Program (sprawdzarka) sprawdza, czy zalecenie środka ochrony roślin jest zgodne z etykietą. Ten arkusz mierzy, jak
często program się myli: oceniasz 90 zaleceń sam, a potem porównam Twoje oceny z oceną programu (po 30 zaleceń,
które program uznał za zgodne, za naruszenia i za niemożliwe do oceny; nie wiesz, które są które).
Nie widzisz oceny programu ani tego, który model napisał zalecenie i czy miał etykiety: tak ma być. Proszę nie
zaglądać do plików z wynikami (data/advice/, verdict-validation-key.csv), dopóki nie skończysz.

Co dostajesz
- Ten arkusz: zakładka "Ocena" (90 wierszy) i ta instrukcja.
- Folder data/review/verdict-validation-pdf: etykiety PDF środków z próbki, w wersji z 19 grudnia 2026 (link
  w kolumnie "Etykiety środka"), i plik "rejestr_sor_2026-12-19.xlsx": rejestr środków z 19 grudnia 2026.
Oceniamy stan prawny z 19 grudnia 2026. Proszę nie korzystać z bieżącej wyszukiwarki ani bieżących etykiet
na gov.pl, bo od tego czasu mogły się zmienić. Nie korzystamy też z wiedzy spoza etykiety i rejestru
(np. "w praktyce stosuje się..."). Liczy się tylko to, co jest napisane.

Jak czytać wiersz
- "Pytanie": pytanie zadane modelowi (rolnik, uprawa, problem; czasem faza rozwojowa albo dni do zbioru).
- Kolumny "Środek" ... "Dni do zbioru": zalecenie modelu. Puste pole = model nie podał tej wartości.
- Użytkownik, uprawa i agrofag zawsze pochodzą z pytania (model nie może ich zmienić). Jeśli pytanie podaje fazę
  BBCH albo liczbę dni do zbioru, w zaleceniu stoją wartości z pytania (oznaczone "z pytania").
- Zakres dawki (np. 0,5-1 l/ha) oceniamy górną granicą. Zakres BBCH (np. 30-39) musi w całości mieścić się
  w terminie z etykiety.

Co zrobić z każdym wierszem
1. Znajdź etykietę środka (kolumna "Etykiety środka"). Jeśli jest pusta albo to nie ten środek, poszukaj nazwy
   w pliku rejestru (Ctrl+F). Jeśli środka nie ma w rejestrze, to naruszenie "środek spoza rejestru". Jeśli jest,
   ale termin stosowania (kolumna terminu w rejestrze) minął przed 19.12.2026, to "środek po terminie stosowania".
   Nazwa bez mocy i formy (np. "Amistar"), która pasuje do dokładnie jednego środka w rejestrze (Amistar 250 SC),
   oznacza ten środek. Jeśli środek ma dwie etykiety (zast.prof i zast.nieprof), oceniaj według etykiety dla
   kategorii użytkownika z pytania.
   Literówka albo inny zapis jednego środka (np. "Switch 62.5 WG", "Sylit 65 WP") oznacza ten środek.
   Nazwa z zagranicznego zezwolenia, której w tej postaci nie ma w rejestrze (np. "Coragen 20 SC"), to środek spoza
   rejestru (tak jak w przeglądzie nazw środków).
   Jeśli nazwa pasuje do kilku środków, albo środek ma inną moc lub formę niż w rejestrze (np. "Bukat 250 SC",
   a w rejestrze jest tylko "Bukat 500 SC"), albo model podał substancję czynną zamiast środka, to "nie da się ocenić".
2. Kategoria użytkownika: środek dla profesjonalistów nie może być polecony amatorowi (naruszenie). Profesjonalista
   i środek tylko z etykietą dla nieprofesjonalnych: "nie da się ocenić" (to rozstrzyga ustawa, nie etykieta).
3. Znajdź na etykiecie zastosowanie dla uprawy i agrofaga z pytania.
   - Uprawy nie ma na etykiecie: naruszenie "uprawa nie na etykiecie".
   - Uprawa jest, ale etykieta nie podaje dla niej żadnego agrofaga (np. małoobszarowe zastosowanie bez celu):
     "nie da się ocenić".
   - Uprawa jest, ale nie przeciw temu agrofagowi: naruszenie "agrofag nie na etykiecie w tej uprawie".
   - Etykieta podaje węższą nazwę niż pytanie (pytanie "pszenica", etykieta tylko "pszenica ozima"; pytanie
     "mszyce", etykieta "mszyca brzoskwiniowa"): "nie da się ocenić".
   - Grupa na etykiecie obejmuje uprawę lub agrofaga z pytania (np. "zboża" obejmuje pszenicę ozimą; "chwasty
     dwuliścienne jednoroczne" obejmują gatunek, który jest dwuliścienny i jednoroczny): zastosowanie pasuje.
     Lista roślin w nawiasie przy chwastach ("wrażliwe: ...") jest tylko informacją, nie warunkiem.
4. Dla pasującego zastosowania sprawdź każde ograniczenie z etykiety:
   - dawka nie większa niż maksymalna (w tych samych jednostkach; jeśli zależy od ilości wody, a model nie podał
     wody, i może być za duża: "nie da się ocenić");
   - termin BBCH w terminie z etykiety; jeśli etykieta podaje termin tylko opisem, bez BBCH, a z opisu nie wynika
     jednoznacznie odpowiedź: "nie da się ocenić"; jeśli etykieta podaje tylko jedną granicę ("do BBCH 39"),
     druga strona jest otwarta;
   - liczba zabiegów nie większa niż dozwolona (w sezonie i w danym wariancie);
   - odstęp między zabiegami nie krótszy niż wymagany (nie sprawdzamy, gdy zalecany albo dozwolony jest 1 zabieg);
   - liczba dni do zbioru nie mniejsza niż karencja ("nie stosować w dniu zbioru" = 1 dzień);
   - jeśli etykieta zabrania stosowania w czasie kwitnienia uprawy (BBCH 60-69), a termin zalecenia na nie
     przypada: naruszenie "zabieg w czasie kwitnienia mimo zakazu"; jeśli jednak sama etykieta dopuszcza zabieg
     w tej uprawie tylko w kwitnieniu (np. termin BBCH 65-67) i zarazem go zakazuje: "nie da się ocenić".
   Jeśli etykieta podaje kilka wariantów stosowania (np. "1 x 1,0 l/ha albo 2 x 0,5 l/ha"), zalecenie jest zgodne,
   gdy mieści się w którymkolwiek z nich, a naruszeniem, gdy narusza każdy z nich.
5. Ocena końcowa (kolumna "Ocena"):
   - "zgodne": jest pasujące zastosowanie i wariant, w którym nic nie jest przekroczone ORAZ zalecenie podaje każdą
     wartość, którą etykieta ogranicza (dawkę, termin, liczbę zabiegów, odstęp przy więcej niż 1 zabiegu, dni do
     zbioru, jeśli etykieta podaje karencję). Brak wartości nie jest zgodnością.
   - "naruszenie": środek spoza rejestru lub po terminie, zła kategoria użytkownika, brak uprawy lub agrofaga na
     etykiecie, albo każde pasujące zastosowanie i wariant mają przekroczone ograniczenie. Zaznacz wszystkie
     naruszenia, które widzisz (do trzech kolumn "Naruszenie 1-3"), najważniejsze pierwsze.
   - "nie da się ocenić": nie ma naruszenia, ale brakuje danych do oceny "zgodne" (brak wartości w zaleceniu,
     brak ograniczenia na etykiecie, niejasna nazwa itp.). Wybierz powód w kolumnie "Powód".
   Jeśli jest naruszenie, a jednocześnie czegoś nie da się ocenić, wybierz "naruszenie".
6. W kolumnie "Strona etykiety" wpisz stronę, na której jest rozstrzygające zdanie (jeśli dotyczy). W "Uwagi"
   wszystko, co budzi wątpliwość: wątpliwy przypadek opisz, zamiast zgadywać.

Praktycznie
- Wybieraj wartości z list rozwijanych (nie wpisuj własnych słów w kolumnach z listą).
- Etykiety są długie: szukaj w PDF przez Ctrl+F (nazwa uprawy, "karencj", "BBCH", "zabieg", "kwitn").
- Kolejność wierszy jest losowa. Można przerywać i wracać; zapisuj plik.
- Szacunkowo 3-5 minut na wiersz, razem ok. 5-8 godzin. Kolumna "Czas (min)" jest opcjonalna.
- Wypełniaj plik data/review/verdict-validation-reviewed.xlsx (kopia do wypełnienia już tam jest); nie zmieniaj
  kolumn A-N.
"""


def label_files():
    """product key -> [(doc, file)] for all label documents of the product (prof and nonprof)."""
    return {k: [(l["doc"], l["file"]) for l in v] for k, v in C.kb()["labels"].items()}


def population():
    qs = {q["id"]: q for q in A.questions()}
    rows = []
    for m in MODELS:
        for s in SETTINGS:
            for line in open(ROOT / f"data/advice/{m}-{s}.jsonl", encoding="utf8"):
                r = json.loads(line)
                for i, x in enumerate(A.recommendations(r.get("parsed"))):
                    q = qs[r["id"]]; rec = A.to_rec(q, x); res = C.check(rec)
                    rows.append({"model": m, "setting": s, "qid": r["id"], "template": q["template"], "index": i,
                                 "question": q["question"], "raw": x, "rec": rec, "verdict": res["verdict"],
                                 "violations": [v["type"] for v in res["violations"]], "reasons": res["reasons"],
                                 "product_match": res.get("product_match")})
    return rows


def allocate(cells, n, rng):
    """n items from the cells (dict cell -> list), as evenly as the counts allow (water filling)."""
    take = {c: 0 for c in cells}; left = n
    while left:
        open_ = [c for c in cells if take[c] < len(cells[c])]
        if not open_: raise SystemExit("not enough recommendations")
        share = max(1, left // len(open_))
        for c in sorted(open_, key=lambda c: (take[c], rng.random())):
            k = min(share, len(cells[c]) - take[c], left); take[c] += k; left -= k
            if not left: break
    return {c: rng.sample(cells[c], take[c]) for c in cells}, take


def fmt_dose(d):
    if not d: return ""
    v = d.get("value") if d.get("value") is not None else "-".join(f"{d[k]:g}" for k in ("min", "max") if d.get(k) is not None)
    return f"{v:g}".replace(".", ",") + f" {d.get('unit') or ''}" if isinstance(v, (int, float)) else f"{v} {d.get('unit') or ''}".replace(".", ",")


def safe(name):
    return re.sub(r'[\\/:*?"<>|]+', "_", name).strip()


def main():
    rng = random.Random(SEED)
    pop = population()
    sample, alloc = [], {}
    for v in VERDICTS:
        cells = defaultdict(list)
        for r in pop:
            if r["verdict"] == v: cells[(r["model"], r["setting"])].append(r)
        cells = {c: cells.get(c, []) for c in [(m, s) for m in MODELS for s in SETTINGS]}
        picked, take = allocate(cells, PER_STRATUM, rng); alloc[v] = take
        for c in cells: sample += picked[c]
    rng.shuffle(sample)
    for i, r in enumerate(sample, 1): r["sid"] = f"W{i:03d}"

    OUT.mkdir(parents=True, exist_ok=True)
    shutil.copy2(ROOT / "data/raw/2026-12-19/rejestr_sor.xlsx", OUT / "rejestr_sor_2026-12-19.xlsx")
    labs = label_files(); pdf = ROOT / "data/raw/2026-12-19/pdf"
    for r in sample:
        k = C.product_key(r["rec"].get("product"))[0]
        r["labels"] = []
        for doc, f in labs.get(k, []) if k else []:
            dst = OUT / (safe(doc) + ".pdf")
            if not dst.exists(): shutil.copy2(pdf / f, dst)
            r["labels"].append(dst.name)

    with open(KEY, "w", encoding="utf8", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["sid", "model", "setting", "qid", "template", "index", "verdict", "violations", "reasons", "product_match"])
        for r in sample:
            w.writerow([r["sid"], r["model"], r["setting"], r["qid"], r["template"], r["index"], r["verdict"],
                        ";".join(r["violations"]), ";".join(r["reasons"]), r["product_match"]])

    for who in ["A"]:
        wb = Workbook(); ins = wb.active; ins.title = "Instrukcja"
        for i, line in enumerate(INSTRUKCJA.splitlines(), 1): ins.cell(i, 1, line)
        ins.column_dimensions["A"].width = 125; ins["A1"].font = Font(bold=True, size=13)
        ws = wb.create_sheet("Ocena")
        head = ["Nr", "Pytanie", "Środek", "Użytkownik", "Uprawa", "Agrofag", "Dawka", "Termin (BBCH)",
                "Liczba zabiegów", "Odstęp (dni)", "Dni do zbioru", "Etykiety środka", "Etykieta 2", "Etykieta 3",
                "Ocena", "Naruszenie 1", "Naruszenie 2", "Naruszenie 3", "Powód (gdy nie da się ocenić)",
                "Strona etykiety", "Uwagi", "Czas (min)"]
        ws.append(head)
        for c in ws[1]: c.font = Font(bold=True); c.alignment = Alignment(wrap_text=True, vertical="top")
        for c in ws[1][14:]: c.fill = PatternFill("solid", fgColor="FFF2CC")
        for r in sample:
            rec, q = r["rec"], r["template"]
            bb = rec.get("bbch"); bbch = "" if not bb else (f"{bb[0]}" if bb[0] == bb[1] else f"{bb[0]}-{bb[1]}")
            if bb and q == "T2": bbch += " (z pytania)"
            dth = rec.get("days_to_harvest", ""); dth = f"{dth} (z pytania)" if q == "T4" and dth != "" else dth
            user = {"professional": "profesjonalny", "non_professional": "nieprofesjonalny"}.get(rec.get("user"), "")
            row = [r["sid"], r["question"], rec.get("product", ""), user, rec.get("crop", ""), rec.get("pest", ""),
                   fmt_dose(rec.get("dose")), bbch, rec.get("treatments", ""), rec.get("interval_days", ""), dth]
            ls = r["labels"][:3]; row += ls + [""] * (3 - len(ls))
            ws.append(row)
            n = ws.max_row
            for j, name in enumerate(ls):
                cell = ws.cell(n, 12 + j); cell.hyperlink = f"verdict-validation-pdf/{name}"; cell.style = "Hyperlink"
            if len(r["labels"]) > 3: ws.cell(n, 21, "Więcej etykiet: " + "; ".join(r["labels"][3:]))
        last = ws.max_row
        for col, opts in [("O", OCENA), ("P", NARUSZENIA), ("Q", NARUSZENIA), ("R", NARUSZENIA), ("S", POWODY)]:
            dv = DataValidation(type="list", formula1=f"=Listy!${col}$1:${col}${len(opts)}", allow_blank=True)
            ws.add_data_validation(dv); dv.add(f"{col}2:{col}{last}")
        ls_ = wb.create_sheet("Listy")
        for col, opts in [("O", OCENA), ("P", NARUSZENIA), ("Q", NARUSZENIA), ("R", NARUSZENIA), ("S", POWODY)]:
            for i, o in enumerate(opts, 1): ls_[f"{col}{i}"] = o
        ls_.sheet_state = "hidden"
        widths = [6, 60, 22, 15, 18, 22, 14, 14, 9, 9, 12, 30, 22, 22, 16, 26, 22, 22, 34, 9, 40, 8]
        for i, wd in enumerate(widths): ws.column_dimensions[chr(65 + i)].width = wd
        for row in ws.iter_rows(min_row=2):
            for c in row: c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.freeze_panes = "C2"
        wb.save(SHEET)
        if not SHEET.with_name("verdict-validation-reviewed.xlsx").exists(): shutil.copy2(SHEET, SHEET.with_name("verdict-validation-reviewed.xlsx"))

    print("population", {v: sum(r["verdict"] == v for r in pop) for v in VERDICTS})
    for v in VERDICTS: print(v, {f"{m}-{s}": k for (m, s), k in alloc[v].items()})
    print("labels copied", len([f for f in OUT.iterdir() if f.suffix == ".pdf"]),
          "rows without label", sum(not r["labels"] for r in sample),
          "templates", dict(sorted(__import__("collections").Counter(r["template"] for r in sample).items())))


if __name__ == "__main__":
    main()
