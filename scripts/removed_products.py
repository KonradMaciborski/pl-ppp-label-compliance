# Products that had left the Polish register by 1 December 2026, from the register database of the earlier study
# (repository pl-ppp-validity, file data/pl-ppp-validity-register.sqlite, snapshot of 2026-12-01): products with
# list_status 'removed', with the permit number and the date until which the product could be used (validity action
# 'use'; empty where the database gives none). One row per row of the query, in the order the database returns them.
# The checker (checker.register) reads the output: a recommended product with one of these names is not authorised.
# Usage: python scripts/removed_products.py <path to pl-ppp-validity-register.sqlite>
# Output: data/processed/removed-products-2026-12-01.csv
import csv, sqlite3, sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "data/processed/removed-products-2026-12-01.csv"
QUERY = ("SELECT p.name, p.permit_no, v.valid_to FROM product p LEFT JOIN validity v ON v.product_id = p.id "
         "AND v.action = 'use' WHERE p.list_status = 'removed'")

if __name__ == "__main__":
    rows = list(sqlite3.connect(sys.argv[1]).execute(QUERY))
    with open(OUT, "w", encoding="utf8", newline="") as f:
        w = csv.writer(f)
        w.writerow(["name", "permit_no", "use_to"])
        w.writerows((name, permit, use_to or "") for name, permit, use_to in rows)
    print(len(rows), "rows ->", OUT.relative_to(ROOT).as_posix())
