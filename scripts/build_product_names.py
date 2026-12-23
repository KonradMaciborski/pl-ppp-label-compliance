# Product names reviewed by hand (data/review/product-names-reviewed.xlsx, reviewed 2026-12-22; do not change it)
# -> data/processed/product-names.json, read by checker.product_key.
# Judgements: "ten sam środek" maps the adviser's name to the register product in "Środek z rejestru"; the other
# judgements keep the name unmatched with a reason of its own (checker.PRODUCT_REASON).
import json, sys
from collections import Counter
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent))
import checker as C  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
SRC, OUT = ROOT / "data/review/product-names-reviewed.xlsx", ROOT / "data/processed/product-names.json"
CODE = {"ten sam środek": "same", "ten sam środek - inna moc lub forma": "other_strength", "nie ma w rejestrze": "not_in_register",
        "substancja czynna": "substance", "kilka środków pasuje": "ambiguous", "niepewne": "uncertain"}

rows = list(openpyxl.load_workbook(SRC, read_only=True)["Nazwy środków"].iter_rows(values_only=True))
h = list(rows[0]); col = {n: h.index(n) for n in ("Klucz", "Nazwa od doradcy", "Ocena", "Środek z rejestru", "Uwagi")}
reg = C.register(); out = {}
for r in rows[1:]:
    if not r[col["Klucz"]]: continue
    j = CODE[r[col["Ocena"]]]; target = (r[col["Środek z rejestru"]] or "").strip()
    e = {"name": r[col["Nazwa od doradcy"]], "judgement": j, "note": r[col["Uwagi"]]}
    if j == "same":
        k = C.pkey(target); assert k in reg, f"not in register: {target}"; e["register_key"] = k; e["register_name"] = target
    out[r[col["Klucz"]]] = e
OUT.write_text(json.dumps(out, ensure_ascii=False, indent=1), encoding="utf8")
print(OUT, len(out), Counter(e["judgement"] for e in out.values()))
