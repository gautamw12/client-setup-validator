"""Independent check of the recalculated workbook: recomputes the main results
in Python from the raw input cells and compares them with what Excel shows.

    python build/verify.py        # run after opening and saving the workbook in Excel
"""
from datetime import date, datetime
from pathlib import Path

import numpy as np
from openpyxl import load_workbook

wb = load_workbook(Path(__file__).resolve().parent.parent / "Client_Setup_Validator.xlsx", data_only=True)
ok = True


def check(label, shown, expected):
    global ok
    good = shown == expected
    ok &= good
    print(f"{'PASS' if good else 'FAIL'}  {label}: workbook {shown!r}, recomputed {expected!r}")


ref, it, un, ch, df, sd, mi = (wb[n] for n in ("Ref", "Intake", "Units", "Cardholders", "Data File", "SLA Dashboard", "Missing Info"))
as_of = ref["B3"].value.date()
sla = {r[4].value: r[5].value for r in ref.iter_rows(min_row=7, max_row=11)}
ccy = {r[7].value: r[9].value for r in ref.iter_rows(min_row=7, max_row=14)}
ams = {r[0].value for r in ref.iter_rows(min_row=7, max_row=12)}
bill = {r[11].value for r in ref.iter_rows(min_row=7, max_row=9)}
unit_rows = [r for r in un.iter_rows(min_row=2, values_only=True) if r[0]]
unit_ids = {r[0] for r in unit_rows}

# ---- intake: recount issues per request with plain Python rules
issues, ages, open_n, breached = {}, {}, 0, 0
for r in it.iter_rows(min_row=2, values_only=True):
    (_, rid, rec, typ, _, am, legal, tax, ctry, cur, bc, lim, email, org, cards, status, *_rest) = r[:19]
    n = 0
    n += typ not in sla
    n += am not in ams
    n += not (legal or "").strip()
    n += not (tax and len(str(tax)) == 9 and str(tax).isdigit())
    n += ctry not in ccy
    n += (not cur) or (ctry in ccy and cur != ccy[ctry])
    n += bc not in bill
    n += not (isinstance(lim, (int, float)) and lim > 0)
    n += not (email and "@" in email and "." in email.split("@", 1)[1])
    n += typ != "New Client Setup" and org not in unit_ids
    n += typ in ("New Client Setup", "Expansion") and not (isinstance(cards, (int, float)) and cards > 0)
    issues[rid] = n
    if status != "Completed":
        open_n += 1
        age = int(np.busday_count(rec.date(), as_of))
        ages[rid] = age
        breached += typ in sla and age > sla[typ]
shown_issues = {r[1]: r[30] for r in it.iter_rows(min_row=2, values_only=True)}
check("intake: issue count matches on every request", sum(shown_issues[k] != v for k, v in issues.items()), 0)
check("intake: incomplete requests", sum(1 for r in it.iter_rows(min_row=2, values_only=True) if r[32] == "Incomplete"), sum(v > 0 for v in issues.values()))
shown_age = {r[1]: r[34] for r in it.iter_rows(min_row=2, values_only=True) if r[33] == 1}
check("SLA: age matches on every open request", sum(shown_age[k] != v for k, v in ages.items()), 0)
check("dashboard: open requests", sd["A5"].value, open_n)
check("dashboard: breached", sd["B5"].value, breached)
check("dashboard: age buckets sum to open", sd["B13"].value, open_n)
check("dashboard: owner table sums to open", sd["B23"].value, open_n)
check("dashboard: blocker table sums to open", sd["B33"].value, open_n)
check("dashboard: request-type table sums to open", sd["C43"].value, open_n)
oldest = max(ages.values())
check("dashboard: oldest open request age", sd["G47"].value, oldest)

# ---- missing info list for the selected account manager
sel = mi["B3"].value
want = [r[1] for r in it.iter_rows(min_row=2, values_only=True) if r[5] == sel and r[15] != "Completed" and issues[r[1]] > 0]
got = [mi.cell(row=r, column=2).value for r in range(9, 24) if mi.cell(row=r, column=2).value]
check(f"missing info: requests listed for {sel}", got, want)
check("missing info: all-AM table total = open incomplete", mi["D34"].value,
      sum(1 for r in it.iter_rows(min_row=2, values_only=True) if r[15] != "Completed" and issues[r[1]] > 0))

# ---- hierarchy: walk parents in Python
first = {}
for r in unit_rows:
    first.setdefault(r[0], r)
dupes = {u for u in unit_ids if sum(r[0] == u for r in unit_rows) > 1}


def unit_ok(row):
    uid, _, typ, parent = row[:4]
    if typ not in ("ORG", "BU") or uid in dupes:
        return False
    if typ == "ORG":
        return not parent
    seen, cur = {uid}, parent
    for _ in range(6):
        if not cur or cur not in first or cur in seen:
            return False
        if first[cur][2] == "ORG":
            return True
        seen.add(cur)
        cur = first[cur][3]
    return False


bad_units = sum(not unit_ok(r) for r in unit_rows)
check("hierarchy: units needing a fix", sum(r[18] == "Fix" for r in unit_rows), bad_units)
good_bu = {r[0] for r in unit_rows if r[2] == "BU" and unit_ok(r)}
cards = [r for r in ch.iter_rows(min_row=2, values_only=True) if r[0]]
ids = [r[0] for r in cards]
bad_cards = sum(1 for r in cards if ids.count(r[0]) > 1 or r[2] not in good_bu)
check("hierarchy: cardholders needing a fix", sum(r[9] == "Fix" for r in cards), bad_cards)

# ---- data file
recs = [r for r in df.iter_rows(min_row=12, values_only=True) if r[1] or r[0]]
check("data file: actual record count", df["G3"].value, sum(r[0] == "D" for r in recs))
check("data file: actual control total", df["G4"].value, sum(r[6] for r in recs if isinstance(r[6], (int, float))))
file_date = df["B4"].value
rec_ids = [r[1] for r in recs]


def rec_ok(r):
    rt, cid, bu, last, firstn, email, lim, eff, cur, st = r[:10]
    return all([rt == "D", isinstance(cid, str) and len(cid) == 8 and cid[:2] == "CH" and cid[2:].isdigit() and rec_ids.count(cid) == 1,
                bu in first and first[bu][2] == "BU", bool((last or "").strip()) and len(last) <= 30,
                bool((firstn or "").strip()) and len(firstn) <= 30,
                (not email) or ("@" in email and "." in email.split("@", 1)[1]),
                isinstance(lim, (int, float)) and 0 < lim <= 50000,
                isinstance(eff, (date, datetime)) and eff >= file_date, cur in set(ccy.values()), st in ("A", "I")])


check("data file: records rejected", df["G5"].value, sum(not rec_ok(r) for r in recs))
print("file verdict:", df["H6"].value, "|", df["H3"].value, "|", df["H4"].value, "|", df["H5"].value)
print("\nALL CHECKS PASSED" if ok else "\nSOME CHECKS FAILED")
raise SystemExit(0 if ok else 1)
