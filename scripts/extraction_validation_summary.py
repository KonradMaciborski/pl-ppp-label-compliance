"""Results of the extraction validation (review B): accuracy of each extracted field on the random sample of labels.

Reads data/review/extraction-validation-reviewed.xlsx (filled by the author; not changed here) and the sample
description data/review/extraction-validation-sample.csv, applies the counting rules below, and writes
data/review/extraction-validation-results.csv.

Counting rules (decided by the author on 2026-12-21, after the review, before any result was computed):
1. Weeds: the target of a herbicide use is the weed group written on the label ("chwasty", "jednoroczne chwasty
   dwuliscienne"); the lists of sensitive species are information only. A use whose pests were recorded as the
   label's group is correct even if the species were not listed.
2. An omission is counted once. A missed crop-pest pair whose crop is in the knowledge base is a missing pest
   ("Agrofagi"); "Pominiete zastosowania" counts only uses whose crop is missing altogether.
3. Uses that the label allows only in a tank mix with another product are a separate category ("mieszanina"):
   the schema does not describe tank mixes, so they are reported apart and not counted as omissions.
4. "niepewne" stays uncertain and is reported apart (not in the accuracy).

Accuracy = correct / (correct + wrong + omitted). The 95% interval comes from a bootstrap over labels (the sample
unit), 10,000 resamples, percentiles. When every counted item is correct the bootstrap has nothing to vary, so the
lower limit is the exact binomial one, 0.025^(1/n) (Clopper-Pearson), which ignores the clustering by label. Fields of a use are also given with weights uses/in_sheet, because labels
with more than ten uses contributed ten random ones.

Usage: python scripts/extraction_validation_summary.py
"""
import csv
import random
from collections import defaultdict
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
SHEET = ROOT / "data" / "review" / "extraction-validation-reviewed.xlsx"
SAMPLE = ROOT / "data" / "review" / "extraction-validation-sample.csv"
OUT = ROOT / "data" / "review" / "extraction-validation-results.csv"
SEED, RESAMPLES = 20261221, 10_000

# Row -> (category used in the results, rule, reason). Every change to a rating in the sheet is listed here.
RULES = {
    **{row: ("dobrze", 1, "pests recorded as the label's weed group; missing species come from the sensitivity table")
       for row in ("Z-050", "Z-052", "Z-054", "Z-056", "Z-062", "Z-064", "Z-066", "Z-072")},
    "Z-068": ("mieszanina", 3, "grass weeds are covered by the recorded group; the missing broadleaf weeds are "
              "controlled only in a tank mix with iodosulfuron and amidosulfuron"),
    "Z-070": ("mieszanina", 3, "as Z-068"),
    "E-047": ("mieszanina", 3, "the omitted uses are allowed only in a tank mix"),
    "E-023": ("dobrze", 2, "the crop (winter oilseed rape) is in the base; the missing pest is counted in Z-044"),
    "E-067": ("dobrze", 2, "both crops (winter and spring oilseed rape) are in the base; the missing pest is "
              "counted as a missing pest (Z-124 for spring rape; the winter rape use was not drawn)"),
}
COUNTED = ("dobrze", "źle", "pominięte")


def load():
    weights = {}
    with SAMPLE.open(encoding="utf-8") as f:
        for row in csv.DictReader(f):
            weights[row["doc"]] = int(row["uses"]) / int(row["in_sheet"])
    wb = openpyxl.load_workbook(SHEET, read_only=True, data_only=True)
    items = []
    for r in list(wb["Ocena"].iter_rows(values_only=True))[1:]:
        if not r[0]:
            continue
        rating = r[10]
        category, rule = (RULES[r[0]][0], RULES[r[0]][1]) if r[0] in RULES else (rating, None)
        weight = weights[r[2]] if r[1] in ("Z", "W") else 1.0
        items.append({"id": r[0], "type": r[1], "label": r[2], "field": r[6], "rating": rating,
                      "category": category, "rule": rule, "omitted": r[11], "weight": weight})
    return items


def accuracy(items, weighted=False):
    w = (lambda i: i["weight"]) if weighted else (lambda i: 1.0)
    counted = [i for i in items if i["category"] in COUNTED]
    total = sum(map(w, counted))
    return sum(w(i) for i in counted if i["category"] == "dobrze") / total if total else float("nan")


def interval(items, weighted=False):
    by_label = defaultdict(list)
    for i in items:
        by_label[i["label"]].append(i)
    labels = sorted(by_label)
    rng = random.Random(SEED)
    values = []
    for _ in range(RESAMPLES):
        sample = [i for label in rng.choices(labels, k=len(labels)) for i in by_label[label]]
        value = accuracy(sample, weighted)
        if value == value:
            values.append(value)
    values.sort()
    return values[int(0.025 * len(values))], values[int(0.975 * len(values)) - 1]


def main():
    items = load()
    fields = []
    for i in items:
        if (i["type"], i["field"]) not in fields:
            fields.append((i["type"], i["field"]))
    rows = []
    print(f"{'field':32} {'n':>4} {'ok':>4} {'wrong':>5} {'omit':>4} {'unsure':>6} {'mix':>3}  accuracy (95% CI)   weighted")
    for kind, field in fields + [("all", "all fields")]:
        part = items if kind == "all" else [i for i in items if (i["type"], i["field"]) == (kind, field)]
        count = {c: sum(i["category"] == c for i in part) for c in ("dobrze", "źle", "pominięte", "niepewne", "mieszanina")}
        acc, (low, high) = accuracy(part), interval(part)
        n = count["dobrze"] + count["źle"] + count["pominięte"]
        if n and count["dobrze"] == n:
            low, high = 0.025 ** (1 / n), 1.0
        weighted = accuracy(part, True) if kind in ("Z", "W") else None
        print(f"{kind + ' ' + field:32} {len(part):4} {count['dobrze']:4} {count['źle']:5} {count['pominięte']:4} "
              f"{count['niepewne']:6} {count['mieszanina']:3}  {acc:.3f} ({low:.3f}-{high:.3f})"
              + (f"   {weighted:.3f}" if weighted is not None else ""))
        rows.append({"type": kind, "field": field, "items": len(part), "correct": count["dobrze"], "wrong": count["źle"],
                     "omitted": count["pominięte"], "uncertain": count["niepewne"], "tank_mix": count["mieszanina"],
                     "accuracy": f"{acc:.4f}", "ci_low": f"{low:.4f}", "ci_high": f"{high:.4f}",
                     "accuracy_weighted": f"{weighted:.4f}" if weighted is not None else ""})
    with OUT.open("w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=list(rows[0]))
        writer.writeheader()
        writer.writerows(rows)
    changed = [i for i in items if i["rule"]]
    print(f"\nratings changed by the counting rules: {len(changed)} "
          + ", ".join(f"rule {n}: {sum(i['rule'] == n for i in changed)}" for n in (1, 2, 3)))
    raw = [i for i in items if i["field"] == "Pominięte zastosowania" and (i["omitted"] or 0) > 0]
    print("omitted uses as written in the sheet: " + ", ".join(f"{i['id']} {i['omitted']}" for i in raw))
    print(f"labels: {len({i['label'] for i in items})}; written {OUT.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
