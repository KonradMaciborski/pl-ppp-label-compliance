"""Results of the review of register disagreements (review A): dose and BBCH rows where the full extraction
(GLM 5.3, test labels, prompt v3) disagrees with the register.

Reads data/review/extraction-review-reviewed.xlsx (filled by the author; not changed here) and writes
data/review/extraction-review-results.csv (one row per reviewed disagreement). The author's ratings are used as
they are; the only cleaning is the removal of stray backticks and apostrophes at the start of the label value.

Usage: python scripts/extraction_review_summary.py
"""
import csv
from collections import Counter
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
SHEET = ROOT / "data" / "review" / "extraction-review-reviewed.xlsx"
OUT = ROOT / "data" / "review" / "extraction-review-results.csv"
TABS = {"Dawki": "dose", "BBCH": "bbch"}
EXTRACTION = ("błąd ekstrakcji", "błąd ekstrakcji i rozbieżność rejestr–etykieta")
DISCREPANCY = ("rozbieżność rejestr–etykieta", "błąd ekstrakcji i rozbieżność rejestr–etykieta")


def clean(value):
    if value is None:
        return ""
    return " ".join(str(value).replace("`", " ").split()).lstrip("'").strip()


def load():
    wb = openpyxl.load_workbook(SHEET, read_only=True, data_only=True)
    rows = []
    for tab, field in TABS.items():
        for r in list(wb[tab].iter_rows(values_only=True))[1:]:
            if r[0] is None:
                continue
            rows.append({"field": field, "nr": r[0], "product": r[1], "label": r[2], "register_crop": r[4],
                         "rating": r[10] or "", "label_value": clean(r[11]), "comment": clean(r[12])})
    return rows


def main():
    rows = load()
    missing = [(r["field"], r["nr"]) for r in rows if not r["rating"]]
    if missing:
        raise SystemExit(f"rows without a rating: {missing}")
    for field in TABS.values():
        part = [r for r in rows if r["field"] == field]
        print(f"{field}: {len(part)} rows, {len({r['label'] for r in part})} labels")
        for rating, n in Counter(r["rating"] for r in part).most_common():
            labels = {r["label"] for r in part if r["rating"] == rating}
            print(f"  {rating:50} {n:3}  ({len(labels)} labels)")
    for name, ratings in (("extraction errors", EXTRACTION), ("register-label discrepancies", DISCREPANCY)):
        part = [r for r in rows if r["rating"] in ratings]
        print(f"\n{name}: {len(part)} rows on {len({r['label'] for r in part})} labels "
              f"({len({r['product'] for r in part})} products)")
        if ratings is EXTRACTION:
            for r in part:
                print(f"  {r['field']} {r['nr']:>2} {r['product']}: {r['comment']}")
    unsure = [r for r in rows if r["rating"] == "niepewne"]
    for r in unsure:
        print(f"\nuncertain: {r['field']} {r['nr']} {r['product']}: {r['comment']}")
    with OUT.open("w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=list(rows[0]))
        writer.writeheader()
        writer.writerows(rows)
    print(f"\nwritten {OUT.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
