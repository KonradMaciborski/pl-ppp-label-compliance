# Matches register products to label/permit PDFs from the label index, with explicit rules only.
# Usage: python scripts/label_match.py data/raw/2026-12-19 data/processed/label-match.csv
# Rules: (1) normalized name equal; (2) name equal after removing a user-category suffix (zast.prof / zast.nieprof);
# (3) name equal after removing a parenthetical former name, e.g. "Dakar (d. Dakar 250 EC)", "Renoki (dawniej Legend)".
# Documents with the same permit number but another name, and close but unequal names, are written as suggestions
# for manual review, never as matches (one permit number is reused across document series, e.g. postanowienia).
import csv, difflib, json, re, sys
from collections import defaultdict
from pathlib import Path
import openpyxl
sys.stdout.reconfigure(encoding="utf-8")
raw, out = Path(sys.argv[1]), Path(sys.argv[2])
norm = lambda s: re.sub(r"[\s​ ]+", " ", str(s)).replace("–", "-").strip().lower()
USER = re.compile(r"\s+zast\.\s*(nieprof|prof)\.?$", re.I)
docs, by_permit = defaultdict(list), defaultdict(list)
for a in json.loads((raw / "label-index.json").read_text(encoding="utf8")):
    # " - " separates name and document; two names on the index pages lack a space next to the dash before ET
    # ("Cobalt zast.nieprof- ET 20-12-2023", "Mlecz zast.prof -ET 02-09-2025"; found 2026-12-22)
    m = re.match(r"(.+?)(?:\s+[-–]\s+|\s*[-–]\s*(?=ET\b))(.*)$", a["name"])
    if not m: continue
    name, rest = m.group(1), m.group(2)
    paren = re.search(r"\s*\([^)]*\)\s*$", name)
    if paren: name = name[:paren.start()]
    u = USER.search(name); user = u.group(1).lower() if u else ""
    kind = "ET" if re.match(r"ET\b", rest) else (re.search(r"\(([^,)]+)", rest).group(1).strip() if "(" in rest else rest)
    d = dict(doc=a["name"], url=a["url"], kind=kind, user=user)
    docs[norm(USER.sub("", name))].append(d | {"rule": "name_former" if paren else ("name_user_suffix" if user else "name")})
    p = re.match(r"(R[-/][^\s(]+(?:\s+h\.r\.)?)", rest)
    if p: by_permit[norm(p.group(1))].append(d | {"rule": "permit_no"})
rows = list(openpyxl.load_workbook(raw / "rejestr_sor.xlsx", read_only=True).worksheets[0].iter_rows(values_only=True))[1:]
keys = list(docs); res = []; stat = defaultdict(int)
for r in rows:
    if not r[2]: continue
    name, permit = str(r[2]).strip(), str(r[1]).strip()
    hit = docs.get(norm(name), [])
    same_no = [d["doc"] for d in by_permit.get(norm(permit), []) if d["doc"] not in {x["doc"] for x in hit}]
    rule = "+".join(sorted({d["rule"] for d in hit})) or "none"; stat[rule] += 1
    sug = "" if hit else "; ".join(difflib.get_close_matches(norm(name), keys, n=3, cutoff=0.8) + [f"same permit no: {x}" for x in same_no])
    res.append(dict(name=name, permit=permit, parallel_trade="h.r." in permit, rule=rule,
                    labels=sum(d["kind"] == "ET" for d in hit), permits=sum(d["kind"] != "ET" for d in hit),
                    user_variants=",".join(sorted({d["user"] for d in hit if d["user"]})),
                    docs=" | ".join(d["doc"] for d in hit), suggestions=sug))
with out.open("w", encoding="utf8", newline="") as f:
    w = csv.DictWriter(f, fieldnames=list(res[0])); w.writeheader(); w.writerows(res)
print("rows", len(res), dict(stat))
print("no document:", sum(r["rule"] == "none" for r in res), "of which parallel trade:", sum(r["rule"] == "none" and r["parallel_trade"] for r in res))
print("with label (ET):", sum(r["labels"] > 0 for r in res), "| only permit-type documents:", sum(r["labels"] == 0 and r["permits"] > 0 for r in res))
