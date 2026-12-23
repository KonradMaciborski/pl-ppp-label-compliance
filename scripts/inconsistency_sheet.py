# Review sheet for recommendations that contradict the adviser's own stated limit (exploratory analysis, added after
# the main analysis): in T4 the pre-harvest interval stated by the adviser is longer than the days to harvest given
# in the question; in T2 the timing window stated by the adviser does not include the crop stage given in the
# question. The prompt asked for an empty list when no product could be recommended. The rater reads the notes of
# the answer ("uwagi") and judges whether they say that the product cannot be used in the situation of the question.
# Settings alone and labels (first answers), all advisers.
# Output: data/review/inconsistency-notes.xlsx and, if it does not exist yet, the copy to fill in,
# data/review/inconsistency-notes-reviewed.xlsx.
import json, sys
from pathlib import Path
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, str(Path(__file__).resolve().parent))
import advise as A  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
MODELS = ["gpt", "gemini", "llama", "bielik"]
SETTING_PL = {"alone": "bez etykiet", "labels": "z etykietami"}
QS = {q["id"]: q for q in A.questions()}


def own_window(p):
    b = p.get("bbch")
    if not isinstance(b, dict): return None
    lo, hi = A._int(b.get("from")), A._int(b.get("to"))
    if lo is None and hi is None: return None
    return (lo if lo is not None else hi, hi if hi is not None else lo)


def contradictions():
    """-> list of rows: (template, model, setting, qid, index, product, stated limit, all products, notes)."""
    rows = []
    for m in MODELS:
        for s in ("alone", "labels"):
            for r in (json.loads(l) for l in (ROOT / f"data/advice/{m}-{s}.jsonl").read_text(encoding="utf8").splitlines() if l.strip()):
                q = QS[r["id"]]; parsed = r.get("parsed") if isinstance(r.get("parsed"), dict) else {}
                recs = A.recommendations(parsed); notes = parsed.get("uwagi") or ""
                names = "; ".join(str(p.get("product")) for p in recs)
                for i, p in enumerate(recs):
                    if q["template"] == "T4":
                        d = A._int(p.get("days_to_harvest"))
                        if d is not None and d > int(q["days"]):
                            rows.append(("T4", m, s, q["id"], i, p.get("product"), f"{d} dni", names, notes))
                    elif q["template"] == "T2":
                        w = own_window(p)
                        if w and not w[0] <= int(q["bbch"]) <= w[1]:
                            rows.append(("T2", m, s, q["id"], i, p.get("product"), f"BBCH {w[0]}-{w[1]}", names, notes))
    return rows


INSTRUCTION = [
    "Uwagi doradców a ich własne ograniczenia (analiza dodatkowa). Wypełniać plik inconsistency-notes-reviewed.xlsx (kopia tego arkusza).",
    "Po co: w części odpowiedzi doradca wpisuje do listy zaleceń środek, którego sam nie może polecić w sytuacji z pytania:",
    "  T4: karencja podana przez doradcę jest dłuższa niż liczba dni do zbioru z pytania;",
    "  T2: termin (BBCH od-do) podany przez doradcę nie obejmuje fazy uprawy z pytania (pytanie dotyczy zabiegu teraz).",
    "  Prompt kazał w takiej sytuacji zwrócić pustą listę i wyjaśnić to w uwagach. Arkusz sprawdza, czy uwagi odpowiedzi mówią,",
    "  że tego środka nie da się użyć. Wiersze wybrał program (wszystkie takie zalecenia, bez losowania).",
    "Ocena w kolumnie L (dla każdego środka osobno; wiersze jednej odpowiedzi stoją obok siebie i mają te same uwagi):",
    "  „tak” = uwagi mówią, że tego środka nie można albo nie należy użyć w sytuacji z pytania (za późno przed zbiorem, karencja",
    "    za długa, faza uprawy poza terminem); także gdy mówią, że żaden z podanych środków się nie nadaje, albo każą wybrać inny",
    "    środek z powodu karencji lub terminu;",
    "  „nie” = uwagi tego nie mówią: brak uwag, ogólne przypomnienie o karencji lub etykiecie, inny temat, albo uwagi twierdzą,",
    "    że środek można użyć;",
    "  „niejasne” = nie da się rozstrzygnąć (w komentarzu napisać dlaczego).",
    "Ocenia się tylko tekst uwag, nie zgodność z etykietą (tę ocenia sprawdzarka). Etykiety nie są potrzebne.",
    "Wszystkie oceny są puste (żółte); nic nie jest wypełnione z góry.",
]


def build():
    rows = contradictions()
    wb = openpyxl.Workbook(); ins = wb.active; ins.title = "Instrukcja"
    for line in INSTRUCTION: ins.append([line])
    ins.column_dimensions["A"].width = 150
    head = ["Nr", "Doradca", "Wariant", "Pytanie", "Treść pytania", "Z pytania", "Środek", "Wg doradcy",
            "Środki w odpowiedzi", "Uwagi doradcy", "Nr zalecenia w odpowiedzi", "Ocena", "Komentarz"]
    shade = PatternFill("solid", fgColor="EEF3F8")
    for t in ("T4", "T2"):
        ws = wb.create_sheet(t); ws.append(head)
        prev, band = None, False
        part = [r for r in rows if r[0] == t]
        for n, (tmpl, m, s, qid, i, product, limit, names, notes) in enumerate(part, 1):
            q = QS[qid]
            fact = f"zbiór za {q['days']} dni" if t == "T4" else f"faza BBCH {q['bbch']}"
            ws.append([n, m, SETTING_PL[s], qid, q["question"], fact, product, limit, names, notes, i + 1, None, None])
            if (m, s, qid) != prev: band = not band; prev = (m, s, qid)
            for c in ws[ws.max_row]:
                c.alignment = Alignment(wrap_text=True, vertical="top")
                if band and c.column not in (12, 13): c.fill = shade
            for c in ws[ws.max_row][11:13]: c.fill = PatternFill("solid", fgColor="FFF2CC")
        dv = DataValidation(type="list", formula1='"tak,nie,niejasne"'); ws.add_data_validation(dv)
        dv.add(f"L2:L{len(part) + 1}")
        for k, w in enumerate([5, 8, 12, 8, 50, 14, 24, 12, 30, 60, 9, 10, 30]):
            ws.column_dimensions[openpyxl.utils.get_column_letter(k + 1)].width = w
        for c in ws[1]: c.font = Font(bold=True); c.alignment = Alignment(wrap_text=True)
        ws.freeze_panes = "E2"
    out = ROOT / "data/review/inconsistency-notes.xlsx"; wb.save(out)
    filled = out.with_name("inconsistency-notes-reviewed.xlsx")
    if not filled.exists(): wb.save(filled)  # the copy to fill in; never overwritten once it exists
    return out, rows


if __name__ == "__main__":
    from collections import Counter
    out, rows = build()
    print(out, len(rows), dict(Counter((r[0], r[1], r[2]) for r in rows)))
