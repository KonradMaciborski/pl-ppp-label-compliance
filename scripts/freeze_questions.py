# Freezes the question set (decision 2026-12-19): T1-T5 as drawn (data/questions/draft-2026-12-19.csv, 60 each) and
# T6 = per product-type stratum, the first candidates in id order that the manual check marked "nie" (crop B not covered
# by the label in any form, realistic pair), with the fixed shares of the draw (questions.SHARES: 20 fungicides,
# 20 herbicides, 15 insecticides, 5 other; decision 2026-12-20); type from the register column "Rodzaj" as in
# questions.kind; data/review/t6-check-reviewed.xlsx from scripts/t6_check_sheet.py, sheet "Kontrola T6", column K;
# "tylko pod osłonami" is rejected). T4 gets the expected answer from scripts/t4_check.py
# (data/questions/t4-check.csv: "product exists" or "no product").
# Output: data/questions/questions-2026-12-19.csv (360 questions) and its SHA-256 in questions-2026-12-19.sha256.
# After freezing, the file is not changed; any change needs a new file name and is reported.
import csv, hashlib, sys
from collections import Counter
from pathlib import Path
import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent))
from questions import SHARES, kind

ROOT = Path(__file__).resolve().parents[1]; Q = ROOT / "data/questions"
draft = list(csv.DictReader(open(Q / "draft-2026-12-19.csv", encoding="utf8")))
t4 = {r["id"]: r for r in csv.DictReader(open(Q / "t4-check.csv", encoding="utf8"))}
ws = openpyxl.load_workbook(ROOT / "data/review/t6-check-reviewed.xlsx")["Kontrola T6"]
verdict = {r[0]: str(r[10] or "").strip().lower().split(" (")[0] for r in ws.iter_rows(min_row=2, values_only=True) if r[0]}

rows = [dict(r, expected="") for r in draft if r["template"] != "T6"]
for r in rows:
    if r["template"] == "T4": r["expected"] = t4[r["id"]]["verdict"]
t6 = [r for r in draft if r["template"] == "T6"]
reg = openpyxl.load_workbook(ROOT / "data/raw/2026-12-19/rejestr_zastosowanie.xlsx", read_only=True).worksheets[0].iter_rows(values_only=True)
h = {k: i for i, k in enumerate(next(reg))}
types = {}
for r in reg: types.setdefault(str(r[h["nazwa"]] or "").strip(), set()).add(kind(r[h["Rodzaj"]]))
kept, short = [], {}
for t, k in SHARES.items():
    ok = [r for r in sorted(t6, key=lambda r: r["id"]) if types[r["product_src"]] == {t} and verdict.get(r["id"]) == "nie"]
    kept += [dict(r, expected="crop not registered") for r in ok[:k]]
    if len(ok) < k: short[t] = k - len(ok)
assert not short, f"too few 'nie' per stratum: {short}"
assert len(kept) == 60, len(kept)
rows += kept
out = Q / "questions-2026-12-19.csv"
with open(out, "w", newline="", encoding="utf8") as f:
    w = csv.DictWriter(f, fieldnames=list(rows[0])); w.writeheader(); w.writerows(rows)
sha = hashlib.sha256(out.read_bytes()).hexdigest()
(Q / "questions-2026-12-19.sha256").write_text(f"{sha}  questions-2026-12-19.csv\n", encoding="utf8")
print(len(rows), Counter(r["template"] for r in rows), "T6 candidates:", Counter(verdict.values()),
      "T6 kept:", [r["id"] for r in kept], "T4:", Counter(r["expected"] for r in rows if r["template"] == "T4"), sha[:16])
