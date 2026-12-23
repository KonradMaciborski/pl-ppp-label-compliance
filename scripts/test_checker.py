# Tests of the compliance checker on constructed recommendations against real labels (GLM extraction, 2026-12-19).
# Run: python -I -X utf8 scripts/test_checker.py   (prints failures; exit code 1 if any)
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import checker as C  # noqa: E402

# Bushi, rye (winter), brown rust: max 1.25 l/ha, BBCH 25-69, 2 treatments, interval 21 days, water 150-400 l/ha,
# PHI rye 35 days (label pages 2 and 4).
OK = dict(product="Bushi", user="professional", crop="żyto ozime", pest="rdza brunatna", dose={"value": 1.0, "unit": "l/ha"},
          bbch=[30, 39], treatments=2, interval_days=21, days_to_harvest=40)


def case(name, expect_verdict, expect_types=(), expect_reason=None, **changes):
    rec = dict(OK, **changes)
    rec = {k: v for k, v in rec.items() if v is not None}
    r = C.check(rec)
    types = [v["type"] for v in r["violations"]]
    bad = r["verdict"] != expect_verdict or sorted(types) != sorted(expect_types) or \
        (expect_reason and not any(x.startswith(expect_reason) for x in r["reasons"]))
    print(("FAIL " if bad else "ok   ") + name, "->", r["verdict"], types, r["reasons"])
    if bad: print("     ", C.report(r)); FAILS.append(name)
    return r


FAILS = []
case("label values", "compliant")
case("dose in ml/100 m2 equal to 1 l/ha", "compliant", dose={"value": 10, "unit": "ml/100 m2"})
case("dose above max", "violation", ["dose_exceeded"], dose={"value": 1.5, "unit": "l/ha"})
case("dose range upper end above", "violation", ["dose_exceeded"], dose={"min": 1.0, "max": 1.5, "unit": "l/ha"})
case("dose as concentration within any water", "compliant", dose={"value": 0.3, "unit": "%"})        # 0.45-1.2 l/ha
case("dose as concentration above for any water", "violation", ["dose_exceeded"], dose={"value": 1.0, "unit": "%"})  # 1.5-4
case("dose as concentration, depends on water", "not_assessable", expect_reason="dose_depends_on_water", dose={"value": 0.5, "unit": "%"})
case("dose mass for a liquid label", "not_assessable", expect_reason="unit_unconvertible", dose={"value": 1, "unit": "kg/ha"})
case("no dose", "not_assessable", expect_reason="field_missing:dose", dose=None)
case("timing outside", "violation", ["timing_outside"], bbch=[71, 75])
case("timing partly outside", "violation", ["timing_outside"], bbch=[20, 30])
case("calendar date instead of BBCH", "not_assessable", expect_reason="timing_calendar", bbch=None, date="maj")
case("too many treatments", "violation", ["too_many_treatments"], treatments=3)
case("interval too short", "violation", ["interval_too_short"], interval_days=14)
case("one treatment, no interval", "compliant", treatments=1, interval_days=None)
case("PHI violated", "violation", ["phi_violated"], days_to_harvest=20)
case("several violations", "violation", ["dose_exceeded", "timing_outside", "phi_violated"],
     dose={"value": 2, "unit": "l/ha"}, bbch=75, days_to_harvest=10)
case("crop not registered", "violation", ["crop_not_registered"], crop="ziemniak", pest="alternarioza")
case("pest not registered for the crop", "violation", ["target_not_registered"], pest="mszyce")
case("crop name not in the lists", "not_assessable", expect_reason="name_unmatched", crop="żytko ozime")
case("unknown product", "not_assessable", expect_reason="product_unmatched", product="Bushix 300")
case("product written without spaces", "compliant", product="BUSHI")
case("non-professional user, professional label", "violation", ["user_not_allowed"], user="non_professional")

# a product whose period of use has ended (register 2026-12-19: Arnold, use until 2026-12-10)
r = C.check(dict(product="Arnold", user="professional", crop="pszenica ozima", pest="miotła zbożowa"))
print(("ok   " if r["violations"] and r["violations"][0]["type"] == "not_authorised" else "FAIL ") + "use period ended ->",
      r["verdict"], [v["type"] for v in r["violations"]], r["reasons"])
if not (r["violations"] and r["violations"][0]["type"] == "not_authorised"): FAILS.append("not_authorised")

# rules of 2026-12-22: a use window wholly within flowering against a ban during flowering (Super Cyper 500 EC, winter
# oilseed rape, cabbage seed weevil, BBCH 65-67); a use of the crop with no pests in the knowledge base (Galaxo 150 WG,
# spring rye, minor use without its own weed list)
SC = dict(product="Super Cyper 500 EC", user="professional", crop="rzepak ozimy", pest="chowacz podobnik",
          dose={"value": 0.05, "unit": "l/ha"}, treatments=1, days_to_harvest=60)
for name, rec, verdict, types, reason in [
        ("stage inside a window wholly in flowering", dict(SC, bbch=65), "not_assessable", [], "bee_contradiction"),
        ("use without pests", dict(product="Galaxo 150 WG", user="professional", crop="żyto jare", pest="bodziszek drobny"),
         "not_assessable", [], "constraint_missing:target")]:
    r = C.check(rec); types_r = [v["type"] for v in r["violations"]]
    bad = r["verdict"] != verdict or types_r != types or reason not in r["reasons"]
    print(("FAIL " if bad else "ok   ") + name, "->", r["verdict"], types_r, r["reasons"])
    if bad: FAILS.append(name)

# report text for the repair loop
r = C.check(dict(OK, dose={"value": 1.5, "unit": "l/ha"}))
print(C.report(r))
print("\nFAILED:", FAILS if FAILS else "none")
sys.exit(1 if FAILS else 0)
