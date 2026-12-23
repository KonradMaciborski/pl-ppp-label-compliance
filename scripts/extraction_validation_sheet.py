# Validation of the extraction on a random sample of test labels (Section 3.4; decisions of 2026-12-20):
# 20 labels of the test split, stratified by product type with the shares of the question draw (questions.SHARES
# scaled to 20), one label per product, fixed seed. In a label with more than MAX_USES extracted uses, MAX_USES uses
# are drawn (seed per label; two-stage sample, weights in the sample CSV); uses missed by the extraction are judged
# on the whole label. Every
# value of the GLM 5.3 extraction (prompt v3) that the checker uses is judged against the label PDF: per use the crop
# and the targets; per regime the maximum dose, the number of treatments, the interval and the BBCH windows; every
# pre-harvest interval; per label the user category, the season limits, and the uses and pre-harvest intervals that
# the extraction missed. The knowledge base is not corrected afterwards (decision 2026-12-20).
# One row per judged value, grouped by label, so that each PDF is opened once.
# Output: data/review/extraction-validation.xlsx (to fill in) -> data/review/extraction-validation-reviewed.xlsx;
# data/review/extraction-validation-pdf/ (the sampled label PDFs under their document names; links point there);
# data/review/extraction-validation-sample.csv (labels, uses extracted, uses in the sheet, their indices).
# Usage: python scripts/extraction_validation_sheet.py [--dry-run]
import csv, json, random, re, shutil, sys
from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, str(Path(__file__).resolve().parent))
from questions import SHARES, kind

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "data/review/extraction-validation.xlsx"
PDF_SRC = ROOT / "data/raw/2026-12-19/pdf"
PDF_DIR = ROOT / "data/review/extraction-validation-pdf"  # copies of the sampled labels only, readable names


def pdf_name(doc):
    return re.sub(r'[<>:"/\\|?*]', "_", doc).strip() + ".pdf"
SEED, N, MAX_USES = 20261220, 20, 10
SAMPLE_CSV = ROOT / "data/review/extraction-validation-sample.csv"
CLIP = 3000  # characters per cell (Excel cuts at 32,767)

OCENY = ["dobrze", "źle", "pominięte", "niepewne"]

INSTRUKCJA = """WALIDACJA EKSTRAKCJI NA LOSOWEJ PRÓBCE ETYKIET - INSTRUKCJA

Cel
Model GLM 5.3 odczytał z etykiet (PDF) zastosowania: uprawę, agrofagi, dawkę maksymalną, liczbę zabiegów, odstęp,
fazy BBCH, a także karencje i kategorię użytkownika. Sprawdzarka zaleceń opiera się tylko na tych wartościach.
Tu sprawdzamy na 20 losowych etykietach, jak często odczyt jest poprawny. Wynik trafi do artykułu (sekcja 3.5)
jako dokładność dla każdego pola i odsetek pominięć. Bazy nie poprawiamy, tylko mierzymy.

Jak jest ułożony arkusz „Ocena”
Wiersze są pogrupowane według etykiet (20 grup).
W etykietach, w których model odczytał więcej niż 10 zastosowań, w arkuszu jest 10 losowych zastosowań (wiersze Z i W);
pozostałe nie są do oceny. Pominięcia ocenia się jednak na całej etykiecie: pełna lista zastosowań odczytanych przez
model jest w kolumnie „Cytaty” wiersza „Pominięte zastosowania”. Każda grupa zaczyna się szarym wierszem etykiety z linkiem do PDF.
Każdy wiersz to jedna wartość do oceny. Kolumna „Typ”:
- E  (etykieta): kategoria użytkownika, limity sezonowe, pominięte zastosowania, pominięte karencje;
- Z  (zastosowanie): uprawa, agrofagi;
- W  (wariant stosowania w zastosowaniu): dawka maks., liczba zabiegów, odstęp, BBCH;
- K  (karencja): uprawy i liczba dni.
Kolumny „Uprawa” i „Wariant (warunek)” podają kontekst. „Wartość z ekstrakcji” to to, co odczytał model;
„(brak)” znaczy, że model nic nie wpisał. „Cytaty” to fragmenty, na które model się powołał (pomoc; mogą być
niepełne). „Str.” to strona etykiety wskazana przez model.

Co zrobić
1. Otwórz PDF z wiersza etykiety (E). Wszystkie 20 PDF-ów jest też w folderze extraction-validation-pdf obok arkusza. Przeczytaj całą etykietę, w tym tabele zastosowań i karencji.
2. Dla każdego wiersza Z, W, K oceń wartość według etykiety i wybierz z listy:
   - „dobrze”: wartość zgadza się z etykietą (z jednostką), albo model nic nie wpisał i etykieta też tego nie podaje
     dla tego zastosowania/wariantu;
   - „źle”: wartość różni się od etykiety: inna liczba lub jednostka, wartość z innego zastosowania lub wariantu,
     połączone dwa okna BBCH albo dwa warianty w jeden, wartość, której etykieta w tym miejscu nie podaje;
     przy uprawie: takiego zastosowania nie ma albo uprawa źle odczytana; przy agrofagach: agrofag spoza etykiety;
   - „pominięte”: model nic nie wpisał (albo wpisał niepełną listę agrofagów lub okien BBCH), a etykieta to podaje;
   - „niepewne”: nie da się rozstrzygnąć; opisz w uwagach.
   Drobne różnice zapisu nie są błędem (wielkość liter, „ozimi” zamiast „ozimy”, skróty, inna kolejność).
   Liczba zabiegów: jeśli etykieta podaje limit w sezonie dla całego środka, a nie dla zastosowania, to wartość
   przy wariancie jest „dobrze”, gdy jest równa temu limitowi albo pusta, a limit jest w wierszu „Limity sezonowe”.
3. Wiersze E:
   - „Kategoria użytkownika”: profesjonalny / nieprofesjonalny według nagłówka etykiety;
   - „Limity sezonowe”: limity liczby zabiegów dla całego środka (np. „maksymalnie 1 raz w sezonie”);
   - „Pominięte zastosowania”: w kolumnie „Liczba pominiętych” wpisz, ile zastosowań (uprawa + agrofag)
     z etykiety nie ma na liście odczytanej przez model (kolumna „Cytaty” tego wiersza), a w uwagach wymień je; 0, jeśli żadnego; ocena: „dobrze” przy 0,
     „pominięte” przy więcej niż 0;
   - „Pominięte karencje”: tak samo dla karencji.
4. Uwagi wedle potrzeby; przy „źle”, „pominięte” i „niepewne” krótko: co jest w etykiecie.

Praktycznie
- Kolumn A-J nie zmieniaj. Wybieraj oceny z listy. Zapisz jako extraction-validation-reviewed.xlsx w tym folderze.
- Nie zaglądaj do rejestru (xlsx) ani do innych arkuszy: rozstrzyga tylko etykieta.
"""


def jsonl(p):
    return [json.loads(l) for l in open(p, encoding="utf8")]


def kb():
    parts = {r["file"]: r for r in jsonl(ROOT / "data/extraction/full-v3-glm-parts.jsonl")}
    out = {}
    for r in jsonl(ROOT / "data/extraction/full-v3-glm.jsonl"):
        p = r.get("parsed") or (parts.get(r["file"]) or {}).get("parsed")
        if p: out[r["file"]] = p
    return out


def sample(labels):
    """N test labels: quota by product type (SHARES scaled to N), one label per product, seed SEED."""
    rows = [r for r in csv.DictReader(open(ROOT / "data/extraction/full-sample.csv", encoding="utf8"))
            if r["split"] == "test" and r["file"] in labels]
    by = defaultdict(lambda: defaultdict(list))
    for r in rows: by[kind(r["type"])][r["name"]].append(r)
    quota = {t: round(N * v / sum(SHARES.values())) for t, v in SHARES.items()}
    while sum(quota.values()) > N: quota[max(quota, key=quota.get)] -= 1
    rng, out = random.Random(SEED), []
    for t in SHARES:
        prods = sorted(by[t]); rng.shuffle(prods)
        for p in prods[:quota[t]]:
            out.append(dict(rng.choice(sorted(by[t][p], key=lambda r: r["doc"])), stratum=t))
    return out


def clip(s, n=CLIP):
    s = str(s or ""); return s if len(s) <= n else s[:n] + " [...]"


def show(v):
    return "(brak)" if v in (None, "", []) else v


def doses(rg):
    return "; ".join(f"{d.get('value')} {d.get('unit') or ''}".strip() for d in rg.get("dose_max") or [] if isinstance(d, dict))


def windows(rg):
    out = []
    for w in rg.get("timing") or []:
        if not isinstance(w, dict): continue
        a, b = w.get("bbch_from"), w.get("bbch_to")
        if a is None and b is None: continue
        out.append(f"BBCH {'' if a is None else a}-{'' if b is None else b}")
    return "; ".join(out)


def quotes(*items):
    q = []
    for it in items:
        if isinstance(it, dict):
            q += it.get("quotes") or []
            for w in it.get("timing") or []:
                if isinstance(w, dict): q += w.get("quotes") or []
    return clip(" | ".join(dict.fromkeys(q)))


def main():
    labels = kb(); S = sample(labels)
    head = ["Nr", "Typ", "Etykieta (link)", "Str.", "Uprawa", "Wariant (warunek)", "Pole", "Wartość z ekstrakcji",
            "Cytaty (pomoc)", "Rodzaj środka", "Ocena", "Liczba pominiętych", "Uwagi"]
    rows, n, drawn = [], {"E": 0, "Z": 0, "W": 0, "K": 0}, []

    def add(typ, s, page, crop, cond, field, value, q, shade=False):
        n[typ] += 1
        rows.append(dict(cells=[f"{typ}-{n[typ]:03d}", typ, s["doc"], page, crop, cond, field, show(value), q,
                                s["stratum"]], file=s["file"], shade=shade))

    for s in sorted(S, key=lambda r: (list(SHARES).index(r["stratum"]), r["doc"])):
        p = labels[s["file"]]
        add("E", s, "", "", "", "Kategoria użytkownika", p.get("user_category"), "", shade=True)
        sl = [x for x in p.get("season_limits") or [] if isinstance(x, dict)]
        add("E", s, "", "", "", "Limity sezonowe",
            "; ".join(f"{x.get('crop') or 'cały środek'}: {x.get('treatments_max')}" for x in sl), quotes(*sl), shade=True)
        uses = [u for u in p.get("uses") or [] if isinstance(u, dict)]
        idx = list(range(len(uses)))
        if len(uses) > MAX_USES: idx = sorted(random.Random(f"{SEED}-{s['file']}").sample(idx, MAX_USES))
        listing = clip("\n".join(f"{i + 1}. {u.get('crop')}: " + "; ".join(map(str, u.get("targets") or []))
                                  for i, u in enumerate(uses)), 30000)
        note = f"model odczytał {len(uses)} zastosowań" + (f"; w arkuszu {len(idx)} losowych" if len(idx) < len(uses) else "")
        add("E", s, "", "", "", "Pominięte zastosowania", note, listing, shade=True)
        drawn.append(dict(doc=s["doc"], file=s["file"], stratum=s["stratum"], uses=len(uses), in_sheet=len(idx),
                          indices=" ".join(str(i + 1) for i in idx)))
        phi = [x for x in p.get("phi") or [] if isinstance(x, dict)]
        add("E", s, "", "", "", "Pominięte karencje", f"model odczytał {len(phi)} karencji", "", shade=True)
        for i in idx:
            u = uses[i]; crop = f"[{i + 1}] {u.get('crop')}"
            add("Z", s, u.get("page"), crop, "", "Uprawa", u.get("crop"), "")
            add("Z", s, u.get("page"), crop, "", "Agrofagi", "; ".join(map(str, u.get("targets") or [])), "")
            for rg in [r for r in u.get("regimes") or [] if isinstance(r, dict)]:
                cond, q, pg = show(rg.get("condition")), quotes(rg), rg.get("page") or u.get("page")
                add("W", s, pg, crop, cond, "Dawka maks.", doses(rg), q)
                add("W", s, pg, crop, cond, "Liczba zabiegów", rg.get("treatments_max"), q)
                add("W", s, pg, crop, cond, "Odstęp (dni)", rg.get("interval_min_days"), q)
                add("W", s, pg, crop, cond, "Okna BBCH", windows(rg), q)
        for x in phi:
            v = f"{x.get('days')} dni" if x.get("status") == "days" else x.get("status")
            add("K", s, x.get("page"), show(x.get("crop")), "", "Karencja", v, quotes(x))

    per = defaultdict(int)
    for r in rows: per[r["cells"][2]] += 1
    print("labels", len(S), {t: sum(s["stratum"] == t for s in S) for t in SHARES}, "rows", len(rows), n)
    for d, k in sorted(per.items(), key=lambda x: -x[1])[:5]: print("  largest:", k, d)
    if "--dry-run" in sys.argv: return

    wb = Workbook(); ins = wb.active; ins.title = "Instrukcja"
    for i, line in enumerate(INSTRUKCJA.splitlines(), 1): ins.cell(i, 1, line)
    ins.column_dimensions["A"].width = 120; ins["A1"].font = Font(bold=True, size=13)
    ws = wb.create_sheet("Ocena"); ws.append(head)
    for c in ws[1]: c.font = Font(bold=True); c.alignment = Alignment(wrap_text=True, vertical="top")
    for c in ws[1][10:]: c.fill = PatternFill("solid", fgColor="FFF2CC")
    grey = PatternFill("solid", fgColor="E7E6E6")
    for r in rows:
        ws.append(r["cells"]); k = ws.max_row
        c = ws.cell(k, 3); c.hyperlink = f"{PDF_DIR.name}/{pdf_name(r['cells'][2])}"; c.style = "Hyperlink"
        for c in ws[k]:
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if r["shade"] and c.column <= 10: c.fill = grey
    lists = wb.create_sheet("Listy")
    for i, o in enumerate(OCENY, 1): lists[f"A{i}"] = o
    lists.sheet_state = "hidden"
    dv = DataValidation(type="list", formula1=f"=Listy!$A$1:$A${len(OCENY)}", allow_blank=True)
    ws.add_data_validation(dv); dv.add(f"K2:K{ws.max_row}")
    num = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
    ws.add_data_validation(num); num.add(f"L2:L{ws.max_row}")
    for col, wd in zip("ABCDEFGHIJKLM", [8, 4, 30, 5, 28, 22, 18, 30, 60, 11, 12, 10, 40]):
        ws.column_dimensions[col].width = wd
    ws.freeze_panes = "C2"; ws.auto_filter.ref = f"A1:M{ws.max_row}"
    OUT.parent.mkdir(parents=True, exist_ok=True); wb.save(OUT)
    if PDF_DIR.exists(): shutil.rmtree(PDF_DIR)
    PDF_DIR.mkdir()
    for s in S: shutil.copy2(PDF_SRC / s["file"], PDF_DIR / pdf_name(s["doc"]))
    with open(SAMPLE_CSV, "w", newline="", encoding="utf8") as f:
        w = csv.DictWriter(f, fieldnames=list(drawn[0])); w.writeheader(); w.writerows(drawn)
    print("->", OUT)


if __name__ == "__main__":
    main()
