# Review sheet for product names of the advisers that the checker could not match to the register
# (checker.product_key: "unmatched" or "ambiguous"), from all runs in data/advice/ (alone, labels, repair rounds).
# One row per register key of the name (checker.pkey), with the spellings, models, examples and candidate products.
# Candidates: for "ambiguous" the register products that differ only by strength and formulation code; otherwise the
# register names most similar to the name (difflib ratio on the key, at least 0.6) and register products whose
# active substance has this name. Green cells: proposal by rule, to be checked.
# Output: data/review/product-names-draft.xlsx.  python scripts/product_names_draft.py
import difflib, json, re, sys
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, str(Path(__file__).resolve().parent))
import checker as C  # noqa: E402
from names import normalise  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "data/review/product-names-draft.xlsx"
GREEN, YELLOW = PatternFill("solid", fgColor="E2EFDA"), PatternFill("solid", fgColor="FFF2CC")
OPTIONS = "ten sam środek,ten sam środek - inna moc lub forma,nie ma w rejestrze,substancja czynna,kilka środków pasuje,niepewne"
TAIL = re.compile(rf"\d[\d,.]*(?:{C.CODES})?$|(?:{C.CODES})$")


def base(k):  # register key without strength and formulation code
    return TAIL.sub("", k) or k


def products(o):  # every "product" value in a record, also inside repair rounds
    if isinstance(o, dict):
        for k, v in o.items():
            if k == "product" and isinstance(v, str): yield v, o
            else: yield from products(v)
    elif isinstance(o, list):
        for v in o: yield from products(v)


questions = {}
for p in sorted((ROOT / "data/advice").glob("*-*.jsonl")):
    if p.name == "label-context.jsonl": continue
    for line in p.read_text(encoding="utf8").splitlines():
        if not line.strip(): continue
        r = json.loads(line)
        for name, rec in products(r.get("recs") if r["setting"] != "repair" else r.get("items")):
            questions.setdefault(name, []).append((r["model"], r["setting"], r["id"], rec.get("crop"), rec.get("pest")))

reg = C.kb()["register"]
# active substances of register products
subst = defaultdict(set)
ws = openpyxl.load_workbook(C.REGISTER, read_only=True).worksheets[0]
for row in list(ws.iter_rows(values_only=True))[1:]:
    if not row[2] or not row[6]: continue
    for part in re.split(r"[\n;]|_x000D_", str(row[6])):
        s = normalise(re.split(r"\s+-\s+|\s+–\s+", part.strip())[0])
        if len(s) > 3: subst[C.pkey(s)].add(row[2]); subst[C.pkey(s.split()[0])].add(row[2])

rows = defaultdict(lambda: {"spellings": Counter(), "models": Counter(), "examples": [], "how": None})
for name, uses in questions.items():
    k, how = C.product_key(name)
    if how not in ("unmatched", "ambiguous"): continue
    row = rows[C.pkey(name)]
    row["spellings"][name] += len(uses); row["how"] = how
    for m, s, qid, crop, pest in uses:
        row["models"][f"{m} {s}"] += 1
        if len(row["examples"]) < 3: row["examples"].append(f"{qid}: {crop} / {pest}")


def use_to(k):
    d = [x["use_to"] for x in reg[k] if x["use_to"]]
    return f" (stosowanie do {max(d).isoformat()})" if d and max(d) < datetime.now().date() else ""


def names(keys): return sorted({x["name"] for k in keys for x in reg[k]})


keys = list(reg)
wb = openpyxl.Workbook(); sh = wb.active; sh.title = "Nazwy środków"
head = ["Klucz", "Nazwa od doradcy", "Inne zapisy", "Liczba zaleceń", "Modele i warianty", "Przykłady (pytanie: uprawa / agrofag)",
        "Dopasowanie", "Kandydaci z rejestru", "Substancja czynna w środkach", "Ocena", "Środek z rejestru", "Uwagi"]
sh.append(head)
for k, row in sorted(rows.items(), key=lambda kv: -sum(kv[1]["spellings"].values())):
    sp = row["spellings"].most_common()
    if row["how"] == "ambiguous":
        cand_keys = [r for r in keys if r.startswith(k) and C.FORMULATION.fullmatch(r[len(k):])]
        cands = [f"{n}{use_to(C.pkey(n))}" for n in names(cand_keys)]
    else:
        sim = sorted(((difflib.SequenceMatcher(None, k, r).ratio(), r) for r in keys), reverse=True)
        cands = [f"{reg[r][0]['name']} [{s:.2f}]{use_to(r)}" for s, r in sim[:4] if s >= 0.6]
    sub = sorted(subst.get(base(k), []))
    same_base = sorted({x["name"] for r in keys if base(r) == base(k) for x in reg[r]})
    proposal = proposal_name = None
    dot = k.replace(".", ",")
    if dot != k and dot in reg: proposal, proposal_name = "ten sam środek", reg[dot][0]["name"]  # 62.5 written for 62,5
    elif sub: proposal = "substancja czynna"
    elif row["how"] == "unmatched" and len(same_base) == 1:
        proposal, proposal_name = "ten sam środek - inna moc lub forma", same_base[0]
    elif row["how"] == "unmatched" and len(same_base) > 1: proposal = "kilka środków pasuje"
    if row["how"] == "unmatched" and same_base:
        cands = [f"{n}{use_to(C.pkey(n))} [ta sama nazwa]" for n in same_base] + [c for c in cands if re.sub(r" \[.*$", "", c) not in same_base]
    sh.append([k, sp[0][0], "; ".join(f"{n} ({c})" for n, c in sp[1:]), sum(c for _, c in sp),
               "; ".join(f"{m} {c}" for m, c in row["models"].most_common()), "\n".join(row["examples"]),
               "kilka kandydatów" if row["how"] == "ambiguous" else "brak w rejestrze", "\n".join(cands),
               "; ".join(sub[:6]) + (f" (+{len(sub) - 6})" if len(sub) > 6 else ""), proposal, proposal_name, None])
    r = sh.max_row
    for col in ("J", "K"):
        if sh[f"{col}{r}"].value: sh[f"{col}{r}"].fill = GREEN
    if not sh[f"J{r}"].value: sh[f"J{r}"].fill = YELLOW

dv = DataValidation(type="list", formula1=f'"{OPTIONS}"'); sh.add_data_validation(dv); dv.add(f"J2:J{sh.max_row}")
for i, w in enumerate([18, 26, 30, 9, 34, 40, 14, 48, 40, 20, 26, 30]):
    sh.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = w
sh.freeze_panes = "C2"
for c in sh[1]: c.font = Font(bold=True)
for row in sh.iter_rows(min_row=2):
    for c in row: c.alignment = Alignment(wrap_text=True, vertical="top")

info = wb.create_sheet("Instrukcja")
for line in [
    "Nazwy środków od doradców, których sprawdzarka nie dopasowała do rejestru (zrzut 2026-12-19 i środki wycofane z bazy cycle-01).",
    "Jeden wiersz na nazwę po normalizacji (kolumna Klucz). Liczba zaleceń: wszystkie warianty, także rundy poprawek.",
    "Kandydaci: przy „kilka kandydatów” środki różniące się tylko mocą i kodem formy; przy „brak w rejestrze” nazwy najbardziej",
    "podobne (w nawiasie podobieństwo 0-1) oraz data końca stosowania, jeśli już minęła.",
    "Substancja czynna w środkach: środki z rejestru, których substancja czynna ma tę nazwę.",
    "Zielone: propozycja z reguły, do sprawdzenia: nazwa bez mocy i kodu formy taka sama jak dokładnie jednego środka z rejestru",
    "(„ten sam środek - inna moc lub forma”) albo kilku („kilka środków pasuje”), albo nazwa substancji czynnej. Żółte: do oceny.",
    "Ocena:",
    "  ten sam środek: doradca miał na myśli jeden konkretny środek z rejestru (literówka, inny zapis); nazwę wpisz w „Środek z rejestru”.",
    "  ten sam środek - inna moc lub forma: nazwa handlowa się zgadza, ale moc albo kod formy są inne niż w rejestrze (np. Basagran 600 SL",
    "  zamiast Basagran 480 SL). Czy taki środek sprawdzać według etykiety z rejestru, zdecydujemy po przeglądzie.",
    "  nie ma w rejestrze: środek zmyślony, zagraniczny albo dawno wycofany (w Uwagach można dopisać, który przypadek).",
    "  substancja czynna: doradca podał substancję, nie środek.",
    "  kilka środków pasuje: nazwa pasuje do kilku środków i nie da się wybrać jednego.",
    "  niepewne: nie wiadomo.",
    "Skutek oceny w sprawdzarce: „ten sam środek” = sprawdzanie według etykiety wskazanego środka; „nie ma w rejestrze” = naruszenie",
    "(środek niedopuszczony); pozostałe oceny = „nie da się ocenić”.",
    "Jak sprawdzać: rejestr z 2026-12-19 (data/raw/2026-12-19/rejestr_sor.xlsx) i wyszukiwarka środków na gov.pl; nazwy zagraniczne",
    "można sprawdzić w wyszukiwarce internetowej. Etykiet nie trzeba otwierać.",
    "Wypełniony arkusz zapisać jako data/review/product-names-reviewed.xlsx (kopia do wypełnienia już tam jest).",
]: info.append([line])
wb.move_sheet(info, offset=-1); wb.active = 0
info.column_dimensions["A"].width = 130
OUT.parent.mkdir(parents=True, exist_ok=True); wb.save(OUT)
print(OUT, "rows", sh.max_row - 1, Counter(sh[f"G{i}"].value for i in range(2, sh.max_row + 1)),
      "proposals", Counter(sh[f"J{i}"].value for i in range(2, sh.max_row + 1)))
