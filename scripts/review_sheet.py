# Review sheet A for the full extraction (GLM 5.3, test labels): the dose and BBCH disagreements with the register
# that the automatic checks of Section 3.3 leave open, for manual judgement.
# Usage: python scripts/review_sheet.py  ->  data/review/extraction-review.xlsx and data/review/extraction-review-pdf/
# Same rules as scripts/pilot_eval.py (register check), so the row counts equal those reported in the paper.
# Reduced plan (2026-12-20): only doses and BBCH; register rows with the crop in the text and values outside their
# fragments are covered by the random-sample validation (review B). Rows are sorted by label; the links open local
# copies of the PDFs named like the documents; a text longer than CELL characters (Excel cuts at 32,767) goes to a
# file in data/review/extraction-review-long/ and the cell links to it.
import json, re, shutil, sys
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

sys.argv = [sys.argv[0], "--sample", "data/extraction/full-sample.csv", "--split", "test"]
sys.path.insert(0, str(Path(__file__).resolve().parent))
import pilot_eval as E  # noqa: E402  (builds the sample, label texts and helpers)

ROOT = E.ROOT; RUN = "full-v3-glm"
recs = {r["file"]: r for r in E.load(RUN) if r.get("parsed")}
reg = E.register()
raw_pages = {}
for l in open(ROOT / "data/processed/pdf-text.jsonl", encoding="utf8"):
    d = json.loads(l)
    if d["file"] in recs: raw_pages[d["file"]] = d["pages"]
has_prof = {E.sample[f]["name"] for f in recs if "nieprof" not in E.sample[f]["doc"]}


CELL = 30_000


def cell(s): return s  # long texts are moved to files below, never cut


def clip(s, n=600): s = re.sub(r"\s+", " ", str(s or "").replace("_x000D_", " ")).strip(); return s if len(s) <= n else s[:n] + " …"


def use_text(u):
    out = []
    for i, rg in enumerate(E.regimes(u), 1):
        d = "; ".join(f"{x.get('value')} {x.get('unit')}" for x in rg.get("dose_max") or [] if isinstance(x, dict))
        t = "; ".join(f"BBCH {x.get('bbch_from')}-{x.get('bbch_to')}" for x in rg.get("timing") or [] if isinstance(x, dict))
        out.append(f"[{i}] {rg.get('condition') or ''} dawka maks.: {d or '-'}; termin: {t or '-'}; zabiegi: {rg.get('treatments_max')}")
    return f"{u.get('crop')} | agrofagi: {clip(', '.join(map(str, u.get('targets') or [])), 150)}\n" + "\n".join(out)


def use_quotes(u):
    q = []
    for rg in E.regimes(u):
        for x in rg.get("quotes") or []: q.append(f"s. {rg.get('page') or u.get('page') or '?'}: {clip(x, 300)}")
        for t in rg.get("timing") or []:
            if isinstance(t, dict):
                for x in t.get("quotes") or []: q.append(f"(termin) {clip(x, 200)}")
    return "\n".join(q[:8])


def snippet(f, crop):
    for i, p in enumerate(raw_pages[f], 1):
        m = re.search(re.escape(crop), E.norm(p))
        if m:
            t = E.norm(p); return f"s. {i}: …{t[max(0, m.start() - 200):m.end() + 200]}…"
    return ""


base = ["Nr", "Środek", "Etykieta", "PDF (link)"]
dose, bbch, crop_in_text, notin = [], [], [], []
for f, r in recs.items():
    p = r["parsed"]; name = E.sample[f]["name"]; doc = E.sample[f]["doc"]
    uses = [u for u in p.get("uses") or [] if isinstance(u, dict)]
    cat = "amatorskie" if "nieprof" in doc else "profesjonalne"
    head = [name, doc, f]
    for row in reg.get(name, []):
        user = row["zastosowanie/uzytkownik"] or ""
        if cat not in user or (cat == "amatorskie" and "profesjonalne" in user and name in has_prof): continue
        crops = E.crops_of(row["uprawa"]); cands = [[u for u in uses if c in E.norm(u.get("crop"))] for c in crops]
        cand = [u for cd in cands for u in cd]; found = bool(crops) and all(cands)
        regrow = [row["uprawa"], clip(row["agrofag"], 300), clip(row["dawka"], 300), clip(row["termin"], 300)]
        m = re.search(r"maksymalna(?:\s*/\s*zalecana)?\s+dawka[^:]*:\s*([\d,\.]+)\s*([^\s\.;_]+)", E.norm(row["dawka"]))
        if m and found and not all(any(x == E.num(m[1]) for u in cd for x, _ in E.doses(u)) for cd in cands):
            dose.append(head + regrow + [cell("\n\n".join(use_text(u) for u in cand)), cell("\n\n".join(use_quotes(u) for u in cand))])
        b = re.search(r"bbch\s*(\d{1,2})\s*-\s*(\d{1,2})", E.norm(row["termin"]))
        if b and found and not all(any((int(b[1]), int(b[2])) in E.windows(u) for u in cd) for cd in cands):
            bbch.append(head + regrow + [cell("\n\n".join(use_text(u) for u in cand)), cell("\n\n".join(use_quotes(u) for u in cand))])
        if m and crops:
            miss = [c for c in crops if not any(c in E.norm(u.get("crop")) for u in uses)]
            txt = " ".join(E.texts[f])
            if miss and all(c in txt for c in miss):
                crop_in_text.append(head + regrow + [", ".join(miss), "\n".join(snippet(f, c) for c in miss),
                                                     "\n".join(sorted({str(u.get("crop")) for u in uses}))])
    for key, it in E.items(p):  # values that do not occur in their own fragments (same checks as the paper)
        qs = E.quotes(it)
        if not qs: continue
        q = " ".join(E.norm(x) for x in qs)
        vals = []
        if key == "uses": vals += [("dawka maks.", v) for v, _ in E.doses(it)]
        fields = {"uses": ["treatments_max"] + ([] if "timing" in it else ["bbch_from", "bbch_to"]),
                  "timing": ["bbch_from", "bbch_to"], "phi": ["days"], "season_limits": ["treatments_max"]}.get(key, [])
        vals += [(fl, it.get(fl)) for fl in fields if isinstance(it.get(fl), (int, float)) and not isinstance(it.get(fl), bool)]
        for fl, v in vals:
            if not any(x in q for x in E.fmt(v)):
                notin.append(head + [key, fl, v, "\n".join(f"{clip(x, 300)}" for x in qs[:6]), clip(json.dumps(it, ensure_ascii=False), 800)])

KIND = ["błąd ekstrakcji", "rozbieżność rejestr–etykieta", "błąd ekstrakcji i rozbieżność rejestr–etykieta",
        "błąd oceny automatycznej", "niepewne", "inne (opisz w komentarzu)"]
dose.sort(key=lambda r: (r[1], r[3])); bbch.sort(key=lambda r: (r[1], r[3]))
sheets = [
    ("Dawki", dose, ["Uprawa (rejestr)", "Agrofag (rejestr)", "Dawka (rejestr)", "Termin (rejestr)", "Ekstrakcja dla tej uprawy",
                     "Cytaty z ekstrakcji"], KIND, "Wartość wg etykiety"),
    ("BBCH", bbch, ["Uprawa (rejestr)", "Agrofag (rejestr)", "Dawka (rejestr)", "Termin (rejestr)", "Ekstrakcja dla tej uprawy",
                    "Cytaty z ekstrakcji"], KIND, "Termin wg etykiety"),
]
out = ROOT / "data/review"; pdfs = out / "extraction-review-pdf"
shutil.rmtree(pdfs, ignore_errors=True); pdfs.mkdir(parents=True)
for rows in (dose, bbch):
    for r in rows:
        f = r[2]; target = pdfs / (re.sub(r'[\\/:*?"<>|]', "_", r[1]) + ".pdf")
        if not target.exists(): shutil.copy(ROOT / "data/raw/2026-12-19/pdf" / f, target)
        r[2] = f"extraction-review-pdf/{target.name}"
long_dir = out / "extraction-review-long"; shutil.rmtree(long_dir, ignore_errors=True)
long_files = {}
for title, rows in (("Dawki", dose), ("BBCH", bbch)):
    for n, r in enumerate(rows, 1):
        for k in (-2, -1):
            if len(r[k]) > CELL:
                long_dir.mkdir(exist_ok=True)
                name = f"{title}-{n}-{'ekstrakcja' if k == -2 else 'cytaty'}.txt"
                (long_dir / name).write_text(r[k], encoding="utf-8")
                r[k] = f"Tekst za długi na komórkę ({len(r[k])} znaków): extraction-review-long/{name}"
                long_files[(title, n, k)] = f"extraction-review-long/{name}"
wb = Workbook(); ins = wb.active; ins.title = "Instrukcja"
for line in [
    "Przegląd A: rozbieżności dawek i BBCH między pełną ekstrakcją GLM 5.3 (etykiety testowe, prompt v3) a rejestrem (scripts/review_sheet.py).",
    "Każdy wiersz: otworzyć PDF z linku, sprawdzić w etykiecie, wybrać ocenę z listy w kolumnie „Ocena” i wpisać, jak jest w etykiecie.",
    "Etykieta jest wiążąca. Rejestr (xlsx) to tylko punkt odniesienia: różnica z rejestrem nie jest sama w sobie błędem.",
    "Dawki / BBCH: wartość z rejestru różni się od wszystkich wartości wyciągniętych dla tej uprawy.",
    "  - błąd ekstrakcji: etykieta mówi to, co rejestr (albo coś innego), a ekstrakcja się myli;",
    "  - rozbieżność rejestr–etykieta: ekstrakcja zgodna z etykietą, rejestr podaje co innego;",
    "  - błąd oceny automatycznej: ekstrakcja i rejestr mówią to samo innymi słowami (np. inna jednostka, inna nazwa uprawy).",
    "  - błąd ekstrakcji i rozbieżność: ekstrakcja się myli, a rejestr podaje jeszcze co innego niż etykieta;",
    "  - niepewne: etykieta nie pozwala rozstrzygnąć; inne: żadna ocena nie pasuje (opisz w komentarzu).",
    "W kolumnie „Wartość/Termin wg etykiety” wpisz, co mówi etykieta, przy każdej ocenie innej niż „błąd oceny automatycznej”.",
    "Wiersze są ułożone według etykiet: kilka wierszy z jednej etykiety sprawdzasz przy jednym otwarciu PDF-a.",
    "Bazy wiedzy nie poprawiamy; mierzymy błędy. Wypełniony plik zapisz jako data/review/extraction-review-reviewed.xlsx.",
    "Kolumna „Ocena” ma listę rozwijaną; „Komentarz” dowolny. Proszę nie zmieniać pozostałych kolumn.",
]: ins.append([line])
ins.column_dimensions["A"].width = 140
hdr = Font(bold=True); fill = PatternFill("solid", fgColor="FFF2CC"); wrap = Alignment(wrap_text=True, vertical="top")
for title, rows, cols, kinds, extra in sheets:
    ws = wb.create_sheet(title)
    ws.append(base + cols + ["Ocena", extra, "Komentarz"])
    for i, r in enumerate(rows, 1): ws.append([i] + r + ["", "", ""])
    for c in ws[1]: c.font = hdr
    n = len(base) + len(cols)
    for row in ws.iter_rows(min_row=2):
        for c in row: c.alignment = wrap
        for c in row[n:]: c.fill = fill
        link = row[3]
        if link.value: link.hyperlink = link.value; link.style = "Hyperlink"; link.alignment = wrap
        for k in (-2, -1):
            target = long_files.get((title, row[0].value, k))
            if target:
                c = row[n + k]; c.hyperlink = target; c.style = "Hyperlink"; c.alignment = wrap
    widths = [5, 22, 30, 18] + [40 if i >= 4 else 18 for i in range(len(cols))] + [26, 24, 30]
    for i, w in enumerate(widths): ws.column_dimensions[ws.cell(1, i + 1).column_letter].width = w
    dv = DataValidation(type="list", formula1='"' + ",".join(kinds) + '"', allow_blank=True)
    ws.add_data_validation(dv); col = ws.cell(1, n + 1).column_letter; dv.add(f"{col}2:{col}{max(2, len(rows) + 1)}")
    ws.freeze_panes = "B2"; ws.auto_filter.ref = ws.dimensions
wb.save(out / "extraction-review.xlsx")
print({t: len(r) for t, r, *_ in sheets})
