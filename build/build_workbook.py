"""Builds Client_Setup_Validator.xlsx: synthetic sample data plus native Excel
formulas (VLOOKUP, IF, COUNTIFS, SUMIFS, NETWORKDAYS). Every check in the
workbook is a formula; this script only lays out the sheets and seeds the data.

    python build/build_workbook.py            # writes Client_Setup_Validator.xlsx
"""
import random
from datetime import date
from pathlib import Path

import numpy as np
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties

OUT = Path(__file__).resolve().parent.parent / "Client_Setup_Validator.xlsx"
AS_OF = date(2026, 12, 18)
rng = random.Random(11)

ARIAL = "Arial"
NAVY, TEAL, GREY = "1F3864", "1B6B6B", "595959"
F_BASE = Font(name=ARIAL, size=10)
F_BOLD = Font(name=ARIAL, size=10, bold=True)
F_HEAD = Font(name=ARIAL, size=10, bold=True, color="FFFFFF")
F_TITLE = Font(name=ARIAL, size=14, bold=True, color=NAVY)
F_NOTE = Font(name=ARIAL, size=9, italic=True, color=GREY)
FILL_IN = PatternFill("solid", start_color="FFF2CC")
FILL_BAD = PatternFill("solid", start_color="F8CBAD")
FILL_WARN = PatternFill("solid", start_color="FFE699")
FILL_OK = PatternFill("solid", start_color="C6E0B4")
FILL_KPI = PatternFill("solid", start_color="DDEBF7")
LINE = Border(bottom=Side(style="thin", color="D9D9D9"))
DATE_FMT = "dd-mmm-yyyy"


def bday(offset: int, start: date = AS_OF) -> date:
    return np.busday_offset(np.datetime64(start), offset, roll="backward").astype(date)


def head(ws, row, labels, col=1, fill=NAVY, height=30):
    for i, text in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=text)
        c.font, c.fill = F_HEAD, PatternFill("solid", start_color=fill)
        c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = height


def body(ws, r1, r2, c1, c2):
    for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
        for c in row:
            if c.font is None or c.font.name != ARIAL:
                c.font = F_BASE
            c.border = LINE


def widths(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


def title(ws, text, note=None):
    ws["A1"] = text
    ws["A1"].font = F_TITLE
    if note:
        ws["A2"] = note
        ws["A2"].font = F_NOTE


def flag_nonblank(ws, rng_ref, first_cell, fill=FILL_BAD):
    ws.conditional_formatting.add(rng_ref, FormulaRule(formula=[f"LEN({first_cell})>0"], fill=fill))


wb = Workbook()

# ============================================================ Start Here
st = wb.active
st.title = "Start Here"
title(st, "Commercial client setup and data-file validator")
guide = [
    ("What this is", "A working model of a commercial card client-setup desk: intake checks, Org / BU / cardholder hierarchy validation, data-file checks and SLA ageing. All data is synthetic."),
    ("How it is built", "Every check is a native Excel formula (IF, VLOOKUP, COUNTIFS, SUMIFS, NETWORKDAYS, SUMPRODUCT). No macros. Works in Excel 2010 and later."),
    ("", ""),
    ("Sheet", "What it does"),
    ("Ref", "Lookup tables: account managers, request types with SLA days, countries and currencies, owners, blockers. Also the as-of date."),
    ("Intake", "60 setup requests. Columns T to AG check each required field and build a plain-English list of what is missing. Columns AH to AN calculate age and SLA status."),
    ("Missing Info", "Pick an account manager; the sheet lists every open request of theirs that cannot progress, with the missing items. Summary for all account managers below."),
    ("Units", "Org and BU hierarchy. Flags duplicate IDs, orphan units, circular parent chains and chains that never reach an Org."),
    ("Cardholders", "Each cardholder must sit in a valid BU. Flags duplicates, orphans, cardholders attached to an Org, and cardholders under a broken BU."),
    ("Hierarchy Checks", "Counts for every hierarchy check, and a roll-up of BUs, cardholders and limits per Org."),
    ("File Spec", "Field specification for the cardholder data file: type, maximum length, required flag, rule."),
    ("Data File", "A sample file checked against the spec: record count and control total against the trailer, then field-level format checks per record."),
    ("SLA Dashboard", "Open requests by age, owner, blocker and request type, the ten oldest open requests, and two charts."),
    ("", ""),
    ("Legend", "Yellow cells are inputs you can change: the as-of date (Ref!B3), the account manager selector (Missing Info!B3) and the file trailer values (Data File!B3:B6)."),
    ("", "Teal headers mark formula columns. Do not type over them."),
    ("", "Red cells are failed checks. A blank check cell means the check passed."),
    ("Adding rows", "Type new data under the last row of Intake, Units, Cardholders or Data File, then copy the formula columns down from the row above. Summary formulas already cover spare rows."),
    ("As-of date", "Ageing is measured to Ref!B3, fixed at 18-Dec-2026 so the sample ages stay meaningful. Replace it with =TODAY() for live use."),
    ("Seeded errors", "The sample data contains deliberate errors so every check has something to catch. See README.md for the list."),
]
for i, (a, b) in enumerate(guide, 3):
    st.cell(row=i, column=1, value=a).font = F_BOLD
    c = st.cell(row=i, column=2, value=b)
    c.font = F_BASE
    c.alignment = Alignment(wrap_text=True, vertical="top")
head(st, 6, ["Sheet", "What it does"], height=20)
widths(st, {"A": 18, "B": 120})

# ================================================================== Ref
ref = wb.create_sheet("Ref")
title(ref, "Reference tables")
ref["A3"], ref["B3"] = "As-of date", AS_OF
ref["A3"].font = F_BOLD
ref["B3"].number_format, ref["B3"].fill, ref["B3"].font = DATE_FMT, FILL_IN, F_BASE
ref["C3"] = "Input. Fixed for the sample; use =TODAY() for live ageing."
ref["C3"].font = F_NOTE
AMS = [("Priya Nair", "priya.nair@example.com", "APAC"), ("Daniel Brooks", "daniel.brooks@example.com", "Americas"),
       ("Mei Tanaka", "mei.tanaka@example.com", "APAC"), ("Carlos Mendes", "carlos.mendes@example.com", "Americas"),
       ("Hannah Schultz", "hannah.schultz@example.com", "EMEA"), ("Omar Farouk", "omar.farouk@example.com", "EMEA")]
TYPES = [("New Client Setup", 10), ("Expansion", 7), ("Maintenance", 3), ("Org/BU Change", 5), ("Data File Setup", 7)]
COUNTRIES = [("US", "United States", "USD"), ("GB", "United Kingdom", "GBP"), ("IN", "India", "INR"),
             ("DE", "Germany", "EUR"), ("FR", "France", "EUR"), ("SG", "Singapore", "SGD"),
             ("CA", "Canada", "CAD"), ("AU", "Australia", "AUD")]
BILLING = ["Monthly", "Bi-weekly", "Weekly"]
STATUSES = ["Open", "In Progress", "Blocked", "Completed"]
OWNERS = ["A. Sharma", "B. Okoye", "C. Lindqvist", "D. Romero", "E. Whitfield"]
BLOCKERS = ["None", "Missing information", "Awaiting client", "Awaiting credit approval",
            "Awaiting compliance review", "System issue"]
head(ref, 6, ["Account manager", "Email", "Region"], 1, height=20)
head(ref, 6, ["Request type", "SLA (business days)"], 5, height=20)
head(ref, 6, ["Country code", "Country", "Currency"], 8, height=20)
head(ref, 6, ["Billing cycle"], 12, height=20)
head(ref, 6, ["Status"], 14, height=20)
head(ref, 6, ["Owner"], 16, height=20)
head(ref, 6, ["Blocker"], 18, height=20)
for i, row in enumerate(AMS, 7):
    for j, v in enumerate(row):
        ref.cell(row=i, column=1 + j, value=v)
for i, row in enumerate(TYPES, 7):
    for j, v in enumerate(row):
        ref.cell(row=i, column=5 + j, value=v)
for i, row in enumerate(COUNTRIES, 7):
    for j, v in enumerate(row):
        ref.cell(row=i, column=8 + j, value=v)
for col, items in ((12, BILLING), (14, STATUSES), (16, OWNERS), (18, BLOCKERS)):
    for i, v in enumerate(items, 7):
        ref.cell(row=i, column=col, value=v)
ref["E13"] = "SLA days are illustrative targets for this model, not a real service standard."
ref["E13"].font = F_NOTE
body(ref, 7, 14, 1, 18)
widths(ref, {"A": 18, "B": 28, "C": 12, "D": 3, "E": 20, "F": 12, "G": 3, "H": 10, "I": 18, "J": 10, "K": 3,
             "L": 14, "M": 3, "N": 14, "O": 3, "P": 16, "Q": 3, "R": 28})
R_AM, R_TYPE, R_CTRY, R_BILL, R_CCY = "Ref!$A$7:$C$12", "Ref!$E$7:$F$11", "Ref!$H$7:$J$14", "Ref!$L$7:$L$9", "Ref!$J$7:$J$14"
ASOF = "Ref!$B$3"

# ============================================================ hierarchy data
ORGS = [("ORG-101", "Northfield Logistics"), ("ORG-102", "Blue Harbor Foods"), ("ORG-103", "Summit Analytics"),
        ("ORG-104", "Evergreen Pharma"), ("ORG-105", "Redwood Engineering")]
units = [(o, n, "ORG", "") for o, n in ORGS]
bu_names = ["Finance", "Sales", "Operations", "Procurement", "IT", "Field Services", "Marketing", "HR"]
bu_id, good_bus = 1001, []
for org, _ in ORGS[:4]:
    tops = []
    for name in rng.sample(bu_names, 4):
        units.append((f"BU-{bu_id}", name, "BU", org)); tops.append(f"BU-{bu_id}"); good_bus.append(f"BU-{bu_id}"); bu_id += 1
    for name in ("Region North", "Region South"):                      # nested under the first BU
        units.append((f"BU-{bu_id}", name, "BU", tops[0])); good_bus.append(f"BU-{bu_id}"); bu_id += 1
units.append(("BU-1025", "Team A", "BU", "BU-1005"))                    # third level
good_bus.append("BU-1025")
units += [
    ("BU-1012", "Sales (entered twice)", "BU", "ORG-102"),             # duplicate ID
    ("BU-1031", "Projects", "BU", "BU-1999"),                          # orphan: parent missing
    ("BU-1032", "Site Services", "BU", "ORG-109"),                     # orphan: Org missing
    ("BU-1033", "Projects East", "BU", "BU-1031"),                     # child of an orphan
    ("BU-1041", "Design", "BU", "BU-1042"),                            # circular pair
    ("BU-1042", "Design Studio", "BU", "BU-1041"),
    ("BU-1043", "Design Support", "BU", "BU-1041"),                    # hangs off the loop
    ("BU-1044", "Quality", "BU", "BU-1044"),                           # its own parent
    ("BU-1045", "Legal", "BU", ""),                                    # no parent
    ("BU-1046", "Facilities", "DEPT", "ORG-105"),                      # invalid type
    ("BU-1047", "Engineering Services", "BU", "ORG-105"),
]
good_bus.append("BU-1047")
units[4] = ("ORG-105", "Redwood Engineering", "ORG", "ORG-101")         # Org given a parent
U_LAST = 60

un = wb.create_sheet("Units")
head(un, 1, ["Unit ID", "Unit name", "Type", "Parent ID"])
head(un, 1, ["Type check", "Duplicate check", "Parent check", "Ancestor 1 (parent)", "Ancestor 2", "Ancestor 3",
             "Ancestor 4", "Ancestor 5", "Ancestor 6", "Circular check", "Top of chain", "Top check",
             "Levels above", "Issues", "Result", "Org (roll-up)"], 5, TEAL)
for r, u in enumerate(units, 2):
    for j, v in enumerate(u, 1):
        un.cell(row=r, column=j, value=v or None)
    tbl3, tbl4 = f"$A$2:$C${U_LAST}", f"$A$2:$D${U_LAST}"
    f = {
        5: f'=IF(OR(C{r}="ORG",C{r}="BU"),"","Invalid type")',
        6: f'=IF(COUNTIF($A$2:$A${U_LAST},A{r})>1,"Duplicate ID","")',
        7: f'=IF(C{r}="ORG",IF(D{r}<>"","Org must not have a parent",""),IF(D{r}="","Missing parent",'
           f'IF(ISNA(VLOOKUP(D{r},{tbl4},1,FALSE)),"Orphan: parent not found","")))',
        8: f'=IF(D{r}="","",D{r})',
        14: f'=IF(OR(H{r}=A{r},I{r}=A{r},J{r}=A{r},K{r}=A{r},L{r}=A{r},M{r}=A{r}),"Circular parent chain","")',
        15: f'=IF(M{r}<>"",M{r},IF(L{r}<>"",L{r},IF(K{r}<>"",K{r},IF(J{r}<>"",J{r},IF(I{r}<>"",I{r},IF(H{r}<>"",H{r},A{r}))))))',
        16: f'=IF(OR(N{r}<>"",G{r}<>""),"",IF(IFERROR(VLOOKUP(O{r},{tbl3},3,FALSE),"")="ORG","","Chain does not end at an Org"))',
        17: f'=SUMPRODUCT(--(LEN(H{r}:M{r})>0))',
        18: f'=SUMPRODUCT(--(LEN(E{r}:G{r})>0))+IF(N{r}<>"",1,0)+IF(P{r}<>"",1,0)',
        19: f'=IF(R{r}=0,"OK","Fix")',
        20: f'=IF(S{r}="OK",O{r},"")',
    }
    for k in range(9, 14):                      # climb one level; stop once an Org is reached
        prev = L(k - 1)
        f[k] = (f'=IF({prev}{r}="","",IF(IFERROR(VLOOKUP({prev}{r},{tbl3},3,FALSE),"")="ORG","",'
                f'IFERROR(VLOOKUP({prev}{r},{tbl4},4,FALSE)&"","")))')
    for col, formula in f.items():
        un.cell(row=r, column=col, value=formula)
u_end = len(units) + 1
body(un, 2, u_end, 1, 20)
for col in ("E", "F", "G", "N", "P"):
    flag_nonblank(un, f"{col}2:{col}{u_end}", f"{col}2")
un.conditional_formatting.add(f"S2:S{u_end}", CellIsRule(operator="equal", formula=['"Fix"'], fill=FILL_BAD))
un.conditional_formatting.add(f"S2:S{u_end}", CellIsRule(operator="equal", formula=['"OK"'], fill=FILL_OK))
un.freeze_panes = "B2"
un.auto_filter.ref = f"A1:T{u_end}"
widths(un, {"A": 11, "B": 24, "C": 8, "D": 11, "E": 13, "F": 14, "G": 26, "H": 12, "I": 11, "J": 11, "K": 11,
            "L": 11, "M": 11, "N": 21, "O": 12, "P": 28, "Q": 8, "R": 8, "S": 8, "T": 12})
UT3, UT19, UT20 = f"Units!$A$2:$C${U_LAST}", f"Units!$A$2:$S${U_LAST}", f"Units!$A$2:$T${U_LAST}"

# ----------------------------------------------------------- cardholders
FIRST = "James Mary Robert Linda Carlos Maria Wei Yuki Priya Rahul Anjali Chinedu Ngozi Hans Greta Pierre Luca Fatima Omar Olga Daniel Sarah Thomas Emily Kenji Sofia Mateo Arjun Deepa Ingrid".split()
LAST = "Smith Johnson Garcia Martinez Wang Chen Tanaka Sharma Patel Okafor Mensah Schmidt Dubois Rossi Hassan Khan Novak Cohen Nielsen Murphy Taylor Silva Santos Kim Nguyen Kowalski Reddy Lopez Brown Wilson".split()
people = [(rng.choice(FIRST), rng.choice(LAST)) for _ in range(200)]
cards = [[f"CH{100001 + i}", f"{people[i][0]} {people[i][1]}", rng.choice(good_bus), rng.choice([1000, 2500, 5000, 7500, 10000])]
         for i in range(80)]
cards[7][2] = "BU-1777"          # orphan
cards[23][2] = "BU-1888"         # orphan
cards[31][2] = "ORG-102"         # attached to an Org
cards[40][0] = cards[39][0]      # duplicate ID
cards[52][2] = None              # no BU
cards[60][2] = "BU-1041"         # BU inside a circular chain
cards[66][2] = "BU-1033"         # BU below an orphan
C_LAST = 200
ch = wb.create_sheet("Cardholders")
head(ch, 1, ["Cardholder ID", "Name", "BU ID", "Monthly limit"])
head(ch, 1, ["Duplicate check", "BU check", "BU health check", "Org (roll-up)", "Issues", "Result"], 5, TEAL)
for r, c in enumerate(cards, 2):
    for j, v in enumerate(c, 1):
        ch.cell(row=r, column=j, value=v)
    ch.cell(row=r, column=4).number_format = "#,##0"
    ch.cell(row=r, column=5, value=f'=IF(COUNTIF($A$2:$A${C_LAST},A{r})>1,"Duplicate ID","")')
    ch.cell(row=r, column=6, value=f'=IF(C{r}="","Missing BU",IF(ISNA(VLOOKUP(C{r},{UT3},3,FALSE)),"Orphan: BU not found",'
                                   f'IF(VLOOKUP(C{r},{UT3},3,FALSE)<>"BU","Attached to an Org, not a BU","")))')
    ch.cell(row=r, column=7, value=f'=IF(F{r}<>"","",IF(VLOOKUP(C{r},{UT19},19,FALSE)="Fix","BU has hierarchy errors",""))')
    ch.cell(row=r, column=8, value=f'=IF(I{r}>0,"",VLOOKUP(C{r},{UT20},20,FALSE))')
    ch.cell(row=r, column=9, value=f'=SUMPRODUCT(--(LEN(E{r}:G{r})>0))')
    ch.cell(row=r, column=10, value=f'=IF(I{r}=0,"OK","Fix")')
c_end = len(cards) + 1
body(ch, 2, c_end, 1, 10)
for col in "EFG":
    flag_nonblank(ch, f"{col}2:{col}{c_end}", f"{col}2")
ch.conditional_formatting.add(f"J2:J{c_end}", CellIsRule(operator="equal", formula=['"Fix"'], fill=FILL_BAD))
ch.freeze_panes = "B2"
ch.auto_filter.ref = f"A1:J{c_end}"
widths(ch, {"A": 14, "B": 22, "C": 11, "D": 13, "E": 15, "F": 28, "G": 24, "H": 13, "I": 8, "J": 8})

# ------------------------------------------------------ hierarchy summary
hs = wb.create_sheet("Hierarchy Checks")
title(hs, "Hierarchy validation summary", "Counts recalculate from the Units and Cardholders sheets.")
head(hs, 4, ["Check", "Records failing", "What it means"], height=20)
UR = lambda col: f"Units!${col}$2:${col}${U_LAST}"
CR = lambda col: f"Cardholders!${col}$2:${col}${C_LAST}"
checks = [
    ("Units: duplicate ID", f'=COUNTIF({UR("F")},"Duplicate ID")', "Two units share one ID, so lookups cannot tell them apart."),
    ("Units: orphan (parent not found)", f'=COUNTIF({UR("G")},"Orphan: parent not found")', "The parent ID does not exist in the hierarchy."),
    ("Units: BU with no parent", f'=COUNTIF({UR("G")},"Missing parent")', "A BU must roll up to an Org or another BU."),
    ("Units: Org with a parent", f'=COUNTIF({UR("G")},"Org must not have a parent")', "An Org is the top of its chain."),
    ("Units: circular parent chain", f'=COUNTIF({UR("N")},"Circular parent chain")', "The unit is its own ancestor within six levels."),
    ("Units: chain does not end at an Org", f'=COUNTIF({UR("P")},"Chain does not end at an Org")', "Sits below an orphan or a loop, or is more than six levels deep."),
    ("Units: invalid type", f'=COUNTIF({UR("E")},"Invalid type")', "Type must be ORG or BU."),
    ("Units needing a fix", f'=COUNTIF({UR("S")},"Fix")', "Units with at least one failed check."),
    ("Cardholders: duplicate ID", f'=COUNTIF({CR("E")},"Duplicate ID")', "Each cardholder ID must be unique."),
    ("Cardholders: orphan (BU not found)", f'=COUNTIF({CR("F")},"Orphan: BU not found")', "The BU ID does not exist."),
    ("Cardholders: attached to an Org", f'=COUNTIF({CR("F")},"Attached to an Org, not a BU")', "Cardholders must sit in a BU."),
    ("Cardholders: no BU", f'=COUNTIF({CR("F")},"Missing BU")', "BU ID is blank."),
    ("Cardholders: BU has hierarchy errors", f'=COUNTIF({CR("G")},"BU has hierarchy errors")', "The BU exists but fails a check on the Units sheet."),
    ("Cardholders needing a fix", f'=COUNTIF({CR("J")},"Fix")', "Cardholders with at least one failed check."),
]
for i, (a, b, c) in enumerate(checks, 5):
    hs.cell(row=i, column=1, value=a)
    hs.cell(row=i, column=2, value=b)
    hs.cell(row=i, column=3, value=c)
body(hs, 5, 18, 1, 3)
for r in (12, 18):
    for col in (1, 2):
        hs.cell(row=r, column=col).font = F_BOLD
hs.conditional_formatting.add("B5:B18", CellIsRule(operator="greaterThan", formula=["0"], fill=FILL_BAD))
head(hs, 21, ["Org ID", "Org name", "Valid BUs", "Valid cardholders", "Total monthly limit"], height=20)
for i, (org, _) in enumerate(ORGS, 22):
    hs.cell(row=i, column=1, value=org)
    hs.cell(row=i, column=2, value=f'=IFERROR(VLOOKUP(A{i},Units!$A$2:$B${U_LAST},2,FALSE),"Not found")')
    hs.cell(row=i, column=3, value=f'=COUNTIFS({UR("T")},A{i},{UR("C")},"BU")')
    hs.cell(row=i, column=4, value=f'=COUNTIF({CR("H")},A{i})')
    hs.cell(row=i, column=5, value=f'=SUMIF({CR("H")},A{i},{CR("D")})')
    hs.cell(row=i, column=5).number_format = "#,##0"
hs["A27"] = "Total"
hs["C27"], hs["D27"], hs["E27"] = "=SUM(C22:C26)", "=SUM(D22:D26)", "=SUM(E22:E26)"
hs["E27"].number_format = "#,##0"
body(hs, 22, 27, 1, 5)
for col in "ACDE":
    hs[f"{col}27"].font = F_BOLD
hs["A29"] = "Only units and cardholders that pass every check are rolled up, so these totals exclude records that need a fix."
hs["A29"].font = F_NOTE
widths(hs, {"A": 38, "B": 26, "C": 62, "D": 18, "E": 20})

# ================================================================ Intake
CLIENTS = [("Northfield Logistics Ltd", "ORG-101", "GB"), ("Blue Harbor Foods Inc", "ORG-102", "US"),
           ("Summit Analytics Pvt Ltd", "ORG-103", "IN"), ("Evergreen Pharma GmbH", "ORG-104", "DE"),
           ("Redwood Engineering Pte Ltd", "ORG-105", "SG")]
NEW = [("Silverline Packaging", "US"), ("Brightwater Energy", "CA"), ("Oakridge Hospitality", "GB"),
       ("Crestview Robotics", "DE"), ("Lakeshore Dairy", "AU"), ("Ironbridge Insurance", "GB"),
       ("Maple Media", "CA"), ("Pinnacle Textiles", "IN"), ("Westbrook Travel", "US"),
       ("Clearwater Plastics", "FR"), ("Stonegate Architects", "SG"), ("Highland Software", "IN"),
       ("Riverside Furniture", "US"), ("Suncrest Consulting", "AU"), ("Kingsway Trading", "FR")]
SUFFIX = {"US": "Inc", "CA": "Inc", "GB": "Ltd", "DE": "GmbH", "AU": "Pty Ltd", "IN": "Pvt Ltd", "FR": "SAS", "SG": "Pte Ltd"}
CCY = {c: cur for c, _, cur in COUNTRIES}
N_REQ = 60
status_plan = ["Completed"] * 18 + ["In Progress"] * 17 + ["Open"] * 12 + ["Blocked"] * 13
rng.shuffle(status_plan)
reqs = []
for i in range(N_REQ):
    rtype = rng.choices([t for t, _ in TYPES], weights=[30, 25, 20, 15, 10])[0]
    if rtype == "New Client Setup":
        name, country = rng.choice(NEW)
        client, legal, org = name, f"{name} {SUFFIX[country]}", None
    else:
        legal, org, country = rng.choice(CLIENTS)
        client = legal.rsplit(" ", 2)[0] if legal.endswith(("Pvt Ltd", "Pte Ltd")) else legal.rsplit(" ", 1)[0]
    status = status_plan[i]
    sla = dict(TYPES)[rtype]
    if status == "Completed":
        received = bday(-rng.randint(9, 24))
        completed = bday(rng.choice([sla - 3, sla - 2, sla - 1, sla, sla, sla + 2, sla + 4]), received)
        completed = min(completed, AS_OF)
    else:
        received, completed = bday(-rng.choice([0, 1, 1, 2, 2, 3, 3, 4, 5, 6, 7, 8, 9, 11, 13, 16])), None
    blocker = "None"
    if status == "Blocked":
        blocker = rng.choice(BLOCKERS[2:])
    slug = client.lower().replace(" ", "")
    reqs.append(dict(id=f"REQ-{1001 + i}", received=received, type=rtype, client=client, am=rng.choice(AMS)[0],
                     legal=legal, tax="".join(rng.choice("0123456789") for _ in range(9)), country=country,
                     ccy=CCY[country], billing=rng.choice(BILLING), limit=rng.choice(range(25000, 500001, 25000)),
                     email=f"cardadmin@{slug}.example.com", org=org,
                     cards=rng.randint(5, 200) if rtype in ("New Client Setup", "Expansion") else None,
                     status=status, owner=rng.choice(OWNERS), blocker=blocker, completed=completed))
# Deliberate intake defects on requests that are not completed.
DEFECTS = [("tax", None), ("tax", "12345678"), ("tax", "12A45B789"), ("country", "UK"), ("ccy", "EUR*"),
           ("email", None), ("email", "cardadmin.example.com"), ("email", "finance@client"), ("legal", None),
           ("limit", 0), ("limit", "TBC"), ("limit", None), ("org", "ORG-999"), ("org", "!blank"),
           ("cards", "!blank"), ("billing", "Quarterly"), ("am", "T. Unknown"), ("am", None),
           ("type", "Expanson"), ("country", None), ("billing", None), ("cards", 0)]
open_idx = [i for i, q in enumerate(reqs) if q["status"] != "Completed"]
rng.shuffle(open_idx)
targets = open_idx[:17]
for n, (field, value) in enumerate(DEFECTS):
    q = reqs[targets[n % len(targets)]]              # the last few defects double up on earlier rows
    if field == "ccy":
        q["ccy"] = "EUR" if q["ccy"] != "EUR" else "USD"
    elif field == "org":
        if q["type"] == "New Client Setup":
            q["type"], q["cards"] = "Maintenance", None
        q["org"] = None if value == "!blank" else value
    elif field == "cards":
        if q["type"] not in ("New Client Setup", "Expansion"):
            q["type"], q["org"] = "Expansion", q["org"] or "ORG-103"
        q["cards"] = None if value == "!blank" else value
    else:
        q[field] = value
    if n < 12:                                       # most are already blocked for information; some not yet triaged
        q["status"], q["blocker"] = "Blocked", "Missing information"
reqs[open_idx[20]]["owner"] = None                   # two requests nobody owns yet
reqs[open_idx[21]]["owner"] = None

it = wb.create_sheet("Intake")
I_LAST = N_REQ + 1
head(it, 1, ["List key (helper)", "Request ID", "Received", "Request type", "Client", "Account manager", "Legal entity name",
             "Tax ID", "Country", "Currency", "Billing cycle", "Credit limit", "Program admin email", "Org ID",
             "Cards requested", "Status", "Owner", "Blocker", "Completed"], height=42)
head(it, 1, ["Request type check", "Account manager check", "Legal entity check", "Tax ID check", "Country check",
             "Currency check", "Billing cycle check", "Credit limit check", "Email check", "Org ID check",
             "Cards check", "Issues", "Missing information", "Intake result"], 20, TEAL, 42)
head(it, 1, ["Open (1/0)", "Age (business days)", "SLA days", "SLA status", "Age bucket", "Rank key (helper)",
             "Open age (helper)"], 34, "7F6000", 42)
keys = ["id", "received", "type", "client", "am", "legal", "tax", "country", "ccy", "billing", "limit", "email",
        "org", "cards", "status", "owner", "blocker", "completed"]
for r, q in enumerate(reqs, 2):
    for j, k in enumerate(keys, 2):
        it.cell(row=r, column=j, value=q[k])
    for col in (3, 19):
        it.cell(row=r, column=col).number_format = DATE_FMT
    it.cell(row=r, column=12).number_format = "#,##0"
    f = {
        1: f"=IF(AND($F{r}='Missing Info'!$B$3,$AE{r}>0,$AH{r}=1),MAX($A$1:A{r - 1})+1,\"\")",
        20: f'=IF(D{r}="","Request type missing",IF(ISNA(VLOOKUP(D{r},{R_TYPE},1,FALSE)),"Request type not recognised",""))',
        21: f'=IF(F{r}="","Account manager missing",IF(ISNA(VLOOKUP(F{r},{R_AM},1,FALSE)),"Account manager not recognised",""))',
        22: f'=IF(TRIM(G{r})="","Legal entity name missing","")',
        23: f'=IF(H{r}="","Tax ID missing",IF(OR(LEN(H{r})<>9,ISERROR(VALUE(H{r}))),"Tax ID must be 9 digits",""))',
        24: f'=IF(I{r}="","Country missing",IF(ISNA(VLOOKUP(I{r},{R_CTRY},1,FALSE)),"Country code not valid",""))',
        25: f'=IF(J{r}="","Currency missing",IF(ISNA(VLOOKUP(I{r},{R_CTRY},3,FALSE)),"",'
            f'IF(J{r}<>VLOOKUP(I{r},{R_CTRY},3,FALSE),"Currency does not match country","")))',
        26: f'=IF(K{r}="","Billing cycle missing",IF(COUNTIF({R_BILL},K{r})=0,"Billing cycle not valid",""))',
        27: f'=IF(L{r}="","Credit limit missing",IF(NOT(ISNUMBER(L{r})),"Credit limit is not a number",'
            f'IF(L{r}<=0,"Credit limit must be above zero","")))',
        28: f'=IF(M{r}="","Admin email missing",IF(ISERROR(FIND("@",M{r})),"Admin email not valid",'
            f'IF(ISERROR(FIND(".",M{r},FIND("@",M{r}))),"Admin email not valid","")))',
        29: f'=IF(D{r}="New Client Setup","",IF(N{r}="","Org ID missing",'
            f'IF(COUNTIF(Units!$A$2:$A${U_LAST},N{r})=0,"Org ID not in hierarchy","")))',
        30: f'=IF(OR(D{r}="New Client Setup",D{r}="Expansion"),IF(O{r}="","Card count missing",'
            f'IF(NOT(ISNUMBER(O{r})),"Card count is not a number",IF(O{r}<=0,"Card count must be above zero",""))),"")',
        31: f'=SUMPRODUCT(--(LEN(T{r}:AD{r})>0))',
        32: "=MID(" + "&".join(f'IF({L(c)}{r}<>"","; "&{L(c)}{r},"")' for c in range(20, 31)) + ",3,500)",
        33: f'=IF(AE{r}=0,"Complete","Incomplete")',
        34: f'=IF(P{r}="Completed",0,1)',
        35: f'=IF(C{r}="","",IF(AH{r}=0,IF(S{r}="","",NETWORKDAYS(C{r},S{r})-1),NETWORKDAYS(C{r},{ASOF})-1))',
        36: f'=IFERROR(VLOOKUP(D{r},{R_TYPE},2,FALSE),"")',
        37: f'=IF(OR(AI{r}="",AJ{r}=""),"Unknown",IF(AH{r}=0,IF(AI{r}<=AJ{r},"Closed in SLA","Closed late"),'
            f'IF(AI{r}>AJ{r},"Breached",IF(AI{r}>=AJ{r}-1,"At risk","Within SLA"))))',
        38: f'=IF(OR(AH{r}=0,AI{r}=""),"",IF(AI{r}<=2,"0-2 days",IF(AI{r}<=5,"3-5 days",IF(AI{r}<=10,"6-10 days","Over 10 days"))))',
        39: f'=IF(AND(AH{r}=1,ISNUMBER(AI{r})),AI{r}+(1000-ROW())/100000,"")',
        40: f'=IF(AND(AH{r}=1,ISNUMBER(AI{r})),AI{r},0)',
    }
    for col, formula in f.items():
        it.cell(row=r, column=col, value=formula)
    it.cell(row=r, column=32).alignment = Alignment(wrap_text=False)
body(it, 2, I_LAST, 1, 40)
for c in range(20, 31):
    flag_nonblank(it, f"{L(c)}2:{L(c)}{I_LAST}", f"{L(c)}2")
it.conditional_formatting.add(f"AG2:AG{I_LAST}", CellIsRule(operator="equal", formula=['"Incomplete"'], fill=FILL_BAD))
it.conditional_formatting.add(f"AG2:AG{I_LAST}", CellIsRule(operator="equal", formula=['"Complete"'], fill=FILL_OK))
for text, fill in (("Breached", FILL_BAD), ("Closed late", FILL_BAD), ("At risk", FILL_WARN), ("Within SLA", FILL_OK), ("Closed in SLA", FILL_OK)):
    it.conditional_formatting.add(f"AK2:AK{I_LAST}", CellIsRule(operator="equal", formula=[f'"{text}"'], fill=fill))
it.freeze_panes = "C2"
it.auto_filter.ref = f"A1:AN{I_LAST}"
widths(it, {"A": 9, "B": 11, "C": 13, "D": 18, "E": 24, "F": 17, "G": 30, "H": 12, "I": 9, "J": 10, "K": 12, "L": 13,
            "M": 38, "N": 10, "O": 10, "P": 12, "Q": 14, "R": 26, "S": 13, "AE": 8, "AF": 60, "AG": 12,
            "AH": 8, "AI": 10, "AJ": 8, "AK": 14, "AL": 13, "AM": 10, "AN": 10})
for c in range(20, 31):
    it.column_dimensions[L(c)].width = 26
dv = DataValidation(type="list", formula1="=Ref!$N$7:$N$10", allow_blank=True)
it.add_data_validation(dv)
dv.add(f"P2:P{I_LAST + 40}")
IR = lambda col: f"Intake!${col}$2:${col}${I_LAST}"

# ========================================================== Missing Info
mi = wb.create_sheet("Missing Info")
title(mi, "Missing information by account manager",
      "Pick an account manager in the yellow cell. The list shows their open requests that fail an intake check.")
mi["A3"], mi["B3"] = "Account manager", "Priya Nair"
mi["B3"].fill = FILL_IN
dv = DataValidation(type="list", formula1="=Ref!$A$7:$A$12", allow_blank=False)
mi.add_data_validation(dv)
dv.add("B3")
mi["A4"], mi["B4"] = "Email", f'=IFERROR(VLOOKUP(B3,{R_AM},2,FALSE),"")'
mi["A5"], mi["B5"] = "Requests needing information", f"=MAX({IR('A')})"
mi["A6"] = "Message to send"
mi["B6"] = ('=IF(B5=0,"Hi "&LEFT(B3,FIND(" ",B3&" ")-1)&", none of your open requests are waiting on information.",'
            '"Hi "&LEFT(B3,FIND(" ",B3&" ")-1)&", "&B5&" of your open requests cannot progress until the items below are supplied.")')
for r in range(3, 7):
    mi.cell(row=r, column=1).font = F_BOLD
    mi.cell(row=r, column=2).font = F_BASE
    mi.cell(row=r, column=2).alignment = Alignment(horizontal="left")
head(mi, 8, ["#", "Request ID", "Client", "Request type", "Received", "Missing information"], height=20)
for r in range(9, 24):
    mi.cell(row=r, column=1, value=f'=IF(ROW()-8<=$B$5,ROW()-8,"")')
    for col, idx in ((2, 2), (3, 5), (4, 4), (5, 3), (6, 32)):
        mi.cell(row=r, column=col, value=f'=IF($A{r}="","",VLOOKUP($A{r},Intake!$A$2:$AF${I_LAST},{idx},FALSE))')
    mi.cell(row=r, column=5).number_format = DATE_FMT
    mi.cell(row=r, column=6).alignment = Alignment(wrap_text=True, vertical="top")
body(mi, 9, 23, 1, 6)
head(mi, 26, ["Account manager", "Email", "Open requests", "Incomplete (open)", "Items to supply"], height=20)
for i, (name, _, _) in enumerate(AMS, 27):
    mi.cell(row=i, column=1, value=name)
    mi.cell(row=i, column=2, value=f'=VLOOKUP(A{i},{R_AM},2,FALSE)')
    mi.cell(row=i, column=3, value=f'=COUNTIFS({IR("F")},A{i},{IR("AH")},1)')
    mi.cell(row=i, column=4, value=f'=COUNTIFS({IR("F")},A{i},{IR("AH")},1,{IR("AG")},"Incomplete")')
    mi.cell(row=i, column=5, value=f'=SUMIFS({IR("AE")},{IR("F")},A{i},{IR("AH")},1)')
mi["A33"] = "Missing or unrecognised account manager"
mi["C33"] = f'=SUMPRODUCT(--(LEN({IR("U")})>0),--({IR("AH")}=1))'
mi["D33"] = f'=SUMPRODUCT(--(LEN({IR("U")})>0),--({IR("AH")}=1),--({IR("AG")}="Incomplete"))'
mi["E33"] = f'=SUMPRODUCT(--(LEN({IR("U")})>0),--({IR("AH")}=1),{IR("AE")})'
mi["A34"] = "Total"
for col in "CDE":
    mi[f"{col}34"] = f"=SUM({col}27:{col}33)"
    mi[f"{col}34"].font = F_BOLD
mi["A34"].font = F_BOLD
body(mi, 27, 34, 1, 5)
mi["A36"] = "Requests with no valid account manager cannot be routed, so they are counted on their own row."
mi["A36"].font = F_NOTE
widths(mi, {"A": 36, "B": 28, "C": 28, "D": 20, "E": 15, "F": 90})

# ============================================================= File Spec
sp = wb.create_sheet("File Spec")
title(sp, "Cardholder data file specification", "One detail record per cardholder. The trailer carries the record count and the sum of CreditLimit.")
head(sp, 4, ["#", "Field name", "Type", "Max length", "Required", "Max value", "Rule"], height=20)
SPEC = [("RecordType", "Code", 1, "Y", None, "Must be D for a detail record"),
        ("CardholderID", "Text", 8, "Y", None, "CH followed by 6 digits; unique within the file"),
        ("BU_ID", "Text", 10, "Y", None, "Must exist on the Units sheet with type BU"),
        ("LastName", "Text", 30, "Y", None, "Not blank"),
        ("FirstName", "Text", 30, "Y", None, "Not blank"),
        ("Email", "Text", 60, "N", None, "If present, must contain @ and a dot after it"),
        ("CreditLimit", "Number", 9, "Y", 50000, "Above zero and not above the maximum"),
        ("EffectiveDate", "Date", 10, "Y", None, "A real date, on or after the file date"),
        ("Currency", "Code", 3, "Y", None, "A currency listed on the Ref sheet"),
        ("Status", "Code", 1, "Y", None, "A (active) or I (inactive)")]
for i, row in enumerate(SPEC, 5):
    sp.cell(row=i, column=1, value=i - 4)
    for j, v in enumerate(row, 2):
        sp.cell(row=i, column=j, value=v)
    sp.cell(row=i, column=6).number_format = "#,##0"
body(sp, 5, 14, 1, 7)
sp["A16"] = "The Data File checks read Max length and Max value from this table with VLOOKUP, so changing the spec changes the checks."
sp["A16"].font = F_NOTE
widths(sp, {"A": 5, "B": 16, "C": 10, "D": 11, "E": 10, "F": 11, "G": 52})
SPEC_T = "'File Spec'!$B$5:$G$14"

# ============================================================= Data File
df = wb.create_sheet("Data File")
D0, D_LAST = 12, 200
FILE_DATE = date(2026, 12, 14)
recs = []
for i in range(78):
    first, last = people[100 + i]
    bu = rng.choice(good_bus)
    recs.append(["D", f"CH{200001 + i}", bu, last, first, f"{first}.{last}@example.com".lower(),
                 rng.choice([1000, 2500, 5000, 7500, 10000, 15000]), date(2027, 1, rng.choice([1, 4, 11, 18])),
                 rng.choice(["USD", "GBP", "EUR", "INR"]), "A" if rng.random() < 0.9 else "I"])
recs[3][1] = "CH20004"                       # too short
recs[9][1] = "CX200010"                      # wrong prefix
recs[15][1] = recs[14][1]                    # duplicate
recs[21][2] = "BU-1777"                      # BU not in hierarchy
recs[27][2] = "ORG-103"                      # an Org, not a BU
recs[33][3] = None                           # LastName missing
recs[38][4] = "Maximilian-Alexander-Bartholomew-Christopher"   # FirstName too long
recs[44][5] = "sofia.rossi.example.com"      # no @
recs[49][6] = "5000 USD"                     # not numeric
recs[53][6] = -2500                          # negative
recs[58][6] = 60000                          # above maximum
recs[62][7] = "2027-13-45"                   # not a date
recs[66][7] = date(2026, 11, 30)             # before the file date
recs[70][8] = "XYZ"                          # unknown currency
recs[74][9] = "X"                            # bad status
recs[76][0] = "H"                            # wrong record type
actual_total = sum(r[6] for r in recs if isinstance(r[6], (int, float)))
title(df, "Cardholder data file check")
labels = [("File name", "CARDHOLDER_ORG103_20261214.csv"), ("File date", FILE_DATE),
          ("Declared record count (trailer)", 80), ("Declared control total (trailer)", actual_total + 2500)]
for i, (k, v) in enumerate(labels, 3):
    df.cell(row=i, column=1, value=k).font = F_BOLD
    c = df.cell(row=i, column=2, value=v)
    c.fill, c.font = FILL_IN, F_BASE
    c.alignment = Alignment(horizontal="left")
df["B4"].number_format = DATE_FMT
df["B6"].number_format = "#,##0.00"
head(df, 2, ["Control", "Declared", "Actual", "Result"], 5, height=20)
ctl = [("Record count", "=B5", f'=COUNTIF($A${D0}:$A${D_LAST},"D")',
        '=IF(F3=G3,"PASS","FAIL: "&ABS(F3-G3)&IF(G3<F3," fewer"," more")&" detail records than declared")'),
       ("Control total (CreditLimit)", "=B6", f"=SUM($G${D0}:$G${D_LAST})",
        '=IF(ROUND(F4-G4,2)=0,"PASS","FAIL: off by "&TEXT(ABS(F4-G4),"#,##0.00"))'),
       ("Records failing a field check", 0, f'=COUNTIF($V${D0}:$V${D_LAST},"Reject")',
        '=IF(G5=0,"PASS","FAIL: "&G5&" records rejected")'),
       ("File verdict", None, None, '=IF(AND(H3="PASS",H4="PASS",H5="PASS"),"ACCEPT FILE","REJECT FILE")')]
for i, row in enumerate(ctl, 3):
    for j, v in enumerate(row, 5):
        df.cell(row=i, column=j, value=v)
df["F4"].number_format = df["G4"].number_format = "#,##0.00"
body(df, 3, 6, 5, 8)
df["E6"].font = df["H6"].font = F_BOLD
df.conditional_formatting.add("H3:H6", FormulaRule(formula=['OR(LEFT(H3,4)="FAIL",LEFT(H3,6)="REJECT")'], fill=FILL_BAD))
df.conditional_formatting.add("H3:H6", FormulaRule(formula=['OR(H3="PASS",LEFT(H3,6)="ACCEPT")'], fill=FILL_OK))
df["A8"] = "Yellow cells are the trailer values as received. The control total sums numeric CreditLimit values only; a non-numeric limit is caught by the field check."
df["A8"].font = F_NOTE
fields = [s[0] for s in SPEC]
head(df, 11, fields)
head(df, 11, [f"{f} check" for f in fields] + ["Errors", "Row result"], 11, TEAL)
for n, rec in enumerate(recs):
    r = D0 + n
    for j, v in enumerate(rec, 1):
        df.cell(row=r, column=j, value=v)
    df.cell(row=r, column=7).number_format = "#,##0"
    df.cell(row=r, column=8).number_format = "yyyy-mm-dd"
    ml = lambda col: f"VLOOKUP({col}$11,{SPEC_T},3,FALSE)"
    f = {
        11: f'=IF(A{r}="D","","RecordType must be D")',
        12: f'=IF(B{r}="","CardholderID missing",IF(LEN(B{r})<>{ml("B")},"CardholderID wrong length",'
            f'IF(OR(LEFT(B{r},2)<>"CH",ISERROR(VALUE(MID(B{r},3,6)))),"CardholderID format",'
            f'IF(COUNTIF($B${D0}:$B${D_LAST},B{r})>1,"Duplicate CardholderID",""))))',
        13: f'=IF(C{r}="","BU_ID missing",IF(ISNA(VLOOKUP(C{r},{UT3},3,FALSE)),"BU_ID not in hierarchy",'
            f'IF(VLOOKUP(C{r},{UT3},3,FALSE)<>"BU","BU_ID is not a BU","")))',
        14: f'=IF(TRIM(D{r})="","LastName missing",IF(LEN(D{r})>{ml("D")},"LastName too long",""))',
        15: f'=IF(TRIM(E{r})="","FirstName missing",IF(LEN(E{r})>{ml("E")},"FirstName too long",""))',
        16: f'=IF(F{r}="","",IF(LEN(F{r})>{ml("F")},"Email too long",IF(ISERROR(FIND("@",F{r})),"Email format",'
            f'IF(ISERROR(FIND(".",F{r},FIND("@",F{r}))),"Email format",""))))',
        17: f'=IF(G{r}="","CreditLimit missing",IF(NOT(ISNUMBER(G{r})),"CreditLimit not numeric",'
            f'IF(G{r}<=0,"CreditLimit must be above zero",IF(G{r}>VLOOKUP(G$11,{SPEC_T},5,FALSE),"CreditLimit above maximum",""))))',
        18: f'=IF(H{r}="","EffectiveDate missing",IF(NOT(ISNUMBER(H{r})),"EffectiveDate not a valid date",'
            f'IF(H{r}<$B$4,"EffectiveDate before file date","")))',
        19: f'=IF(I{r}="","Currency missing",IF(COUNTIF({R_CCY},I{r})=0,"Currency not allowed",""))',
        20: f'=IF(OR(J{r}="A",J{r}="I"),"","Status must be A or I")',
        21: f'=SUMPRODUCT(--(LEN(K{r}:T{r})>0))',
        22: f'=IF(U{r}=0,"Accept","Reject")',
    }
    for col, formula in f.items():
        df.cell(row=r, column=col, value=formula)
d_end = D0 + len(recs) - 1
body(df, D0, d_end, 1, 22)
for c in range(11, 21):
    flag_nonblank(df, f"{L(c)}{D0}:{L(c)}{d_end}", f"{L(c)}{D0}")
df.conditional_formatting.add(f"V{D0}:V{d_end}", CellIsRule(operator="equal", formula=['"Reject"'], fill=FILL_BAD))
head(df, 11, ["Field", "Records failing"], 24, height=30)
for i, name in enumerate(fields):
    df.cell(row=12 + i, column=24, value=name)
    col = L(11 + i)
    df.cell(row=12 + i, column=25, value=f"=SUMPRODUCT(--(LEN(${col}${D0}:${col}${D_LAST})>0))")
df.cell(row=22, column=24, value="Total field errors").font = F_BOLD
df.cell(row=22, column=25, value="=SUM(Y12:Y21)").font = F_BOLD
body(df, 12, 22, 24, 25)
df.freeze_panes = f"C{D0}"
widths(df, {"A": 30, "B": 30, "C": 10, "D": 16, "E": 28, "F": 30, "G": 26, "H": 14, "I": 10, "J": 8, "U": 8, "V": 11,
            "W": 3, "X": 18, "Y": 10})
for c in range(11, 21):
    df.column_dimensions[L(c)].width = 24

# ========================================================= SLA Dashboard
sd = wb.create_sheet("SLA Dashboard")
title(sd, "SLA ageing dashboard")
sd["A2"], sd["B2"] = "As of", f"={ASOF}"
sd["A2"].font, sd["B2"].font = F_BOLD, F_BASE
sd["B2"].number_format = DATE_FMT
sd["B2"].alignment = Alignment(horizontal="left")
OPEN = f'{IR("AH")},1'
kpis = [("Open requests", f'=SUM({IR("AH")})', "0"),
        ("Breached SLA", f'=COUNTIFS({OPEN},{IR("AK")},"Breached")', "0"),
        ("At risk", f'=COUNTIFS({OPEN},{IR("AK")},"At risk")', "0"),
        ("Blocked", f'=COUNTIFS({OPEN},{IR("P")},"Blocked")', "0"),
        ("Incomplete intake, not yet blocked", f'=COUNTIFS({OPEN},{IR("AG")},"Incomplete",{IR("P")},"<>Blocked")', "0"),
        ("Average age, open (business days)", f'=IFERROR(AVERAGEIFS({IR("AI")},{IR("AH")},1),0)', "0.0"),
        ("Closed within SLA", f'=IFERROR(COUNTIF({IR("AK")},"Closed in SLA")/COUNTIF({IR("AH")},0),0)', "0%")]
for i, (label, formula, fmt) in enumerate(kpis, 1):
    a = sd.cell(row=4, column=i, value=label)
    a.font, a.fill = Font(name=ARIAL, size=9, bold=True, color=GREY), FILL_KPI
    a.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    b = sd.cell(row=5, column=i, value=formula)
    b.font, b.fill, b.number_format = Font(name=ARIAL, size=18, bold=True, color=NAVY), FILL_KPI, fmt
    b.alignment = Alignment(horizontal="center", vertical="center")
sd.row_dimensions[4].height, sd.row_dimensions[5].height = 32, 34
SLA3 = ["Within SLA", "At risk", "Breached"]

head(sd, 8, ["Age bucket (business days)", "Open"] + SLA3 + ["SLA status unknown"], height=30)
for i, b in enumerate(["0-2 days", "3-5 days", "6-10 days", "Over 10 days"], 9):
    sd.cell(row=i, column=1, value=b)
    sd.cell(row=i, column=2, value=f'=COUNTIFS({OPEN},{IR("AL")},$A{i})')
    for j, s in enumerate(SLA3 + ["Unknown"], 3):
        sd.cell(row=i, column=j, value=f'=COUNTIFS({OPEN},{IR("AL")},$A{i},{IR("AK")},"{s}")')
sd["A13"] = "Total"
for col in "BCDEF":
    sd[f"{col}13"] = f"=SUM({col}9:{col}12)"
body(sd, 9, 13, 1, 6)

head(sd, 16, ["Owner", "Open"] + SLA3 + ["Average age", "Oldest"], height=30)
for i, o in enumerate(OWNERS + ["(Unassigned)"], 17):
    crit = f'$A{i}' if o != "(Unassigned)" else '""'
    sd.cell(row=i, column=1, value=o)
    sd.cell(row=i, column=2, value=f'=COUNTIFS({OPEN},{IR("Q")},{crit})')
    for j, s in enumerate(SLA3, 3):
        sd.cell(row=i, column=j, value=f'=COUNTIFS({OPEN},{IR("Q")},{crit},{IR("AK")},"{s}")')
    sd.cell(row=i, column=6, value=f'=IFERROR(AVERAGEIFS({IR("AI")},{IR("AH")},1,{IR("Q")},{crit}),0)')
    sd.cell(row=i, column=7, value=f'=SUMPRODUCT(MAX(({IR("Q")}={crit})*{IR("AN")}))')
    sd.cell(row=i, column=6).number_format = "0.0"
sd["A23"] = "Total"
for col in "BCDE":
    sd[f"{col}23"] = f"=SUM({col}17:{col}22)"
sd["G23"] = f'=MAX({IR("AN")})'
sd["F23"] = f'=IFERROR(AVERAGEIFS({IR("AI")},{IR("AH")},1),0)'
sd["F23"].number_format = "0.0"
body(sd, 17, 23, 1, 7)

head(sd, 26, ["Blocker", "Open", "Breached", "Average age"], height=30)
for i, b in enumerate(BLOCKERS, 27):
    sd.cell(row=i, column=1, value=b)
    sd.cell(row=i, column=2, value=f'=COUNTIFS({OPEN},{IR("R")},$A{i})')
    sd.cell(row=i, column=3, value=f'=COUNTIFS({OPEN},{IR("R")},$A{i},{IR("AK")},"Breached")')
    sd.cell(row=i, column=4, value=f'=IFERROR(AVERAGEIFS({IR("AI")},{IR("AH")},1,{IR("R")},$A{i}),0)')
    sd.cell(row=i, column=4).number_format = "0.0"
sd["A33"], sd["B33"], sd["C33"] = "Total", "=SUM(B27:B32)", "=SUM(C27:C32)"
body(sd, 27, 33, 1, 4)

head(sd, 36, ["Request type", "SLA days", "Open", "Breached", "Closed", "Closed within SLA"], height=30)
for i, (t, _) in enumerate(TYPES, 37):
    sd.cell(row=i, column=1, value=t)
    sd.cell(row=i, column=2, value=f'=VLOOKUP(A{i},{R_TYPE},2,FALSE)')
    sd.cell(row=i, column=3, value=f'=COUNTIFS({OPEN},{IR("D")},$A{i})')
    sd.cell(row=i, column=4, value=f'=COUNTIFS({OPEN},{IR("D")},$A{i},{IR("AK")},"Breached")')
    sd.cell(row=i, column=5, value=f'=COUNTIFS({IR("AH")},0,{IR("D")},$A{i})')
    sd.cell(row=i, column=6, value=f'=IF(E{i}=0,"n/a",COUNTIFS({IR("D")},$A{i},{IR("AK")},"Closed in SLA")/E{i})')
    sd.cell(row=i, column=6).number_format = "0%"
    sd.cell(row=i, column=6).alignment = Alignment(horizontal="right")
sd["A42"] = "Not recognised"
sd["C42"] = f'=SUMPRODUCT(--(LEN({IR("T")})>0),--({IR("AH")}=1))'
sd["A43"], sd["C43"], sd["D43"], sd["E43"] = "Total", "=SUM(C37:C42)", "=SUM(D37:D41)", "=SUM(E37:E41)"
body(sd, 37, 43, 1, 6)

head(sd, 46, ["Rank", "Request ID", "Client", "Request type", "Owner", "Blocker", "Age (business days)", "SLA status"], height=30)
for k in range(1, 11):
    r = 46 + k
    sd.cell(row=r, column=1, value=k).alignment = Alignment(horizontal="left")
    pos = f'MATCH(LARGE({IR("AM")},$A{r}),{IR("AM")},0)'
    for col, src in ((2, "B"), (3, "E"), (4, "D"), (5, "Q"), (6, "R"), (7, "AI"), (8, "AK")):
        inner = f'INDEX({IR(src)},{pos})'
        sd.cell(row=r, column=col, value=f'=IFERROR(IF({inner}="","(none)",{inner}),"")')
body(sd, 47, 56, 1, 8)
for text, fill in (("Breached", FILL_BAD), ("At risk", FILL_WARN), ("Within SLA", FILL_OK)):
    sd.conditional_formatting.add("H47:H56", CellIsRule(operator="equal", formula=[f'"{text}"'], fill=fill))
for r in (13, 23, 33, 43):
    for c in range(1, 8):
        sd.cell(row=r, column=c).font = F_BOLD
for r, text in ((7, "Open requests by age"), (15, "Open requests by owner"), (25, "Open requests by blocker"),
                (35, "By request type"), (45, "Ten oldest open requests")):
    sd.cell(row=r, column=1, value=text).font = Font(name=ARIAL, size=11, bold=True, color=NAVY)
sd["A58"] = ("Age counts business days from the received date to the as-of date. At risk means the request is on its last "
             "SLA day or one day before it. The Open column includes requests whose SLA status is unknown.")
sd["A58"].font = F_NOTE
widths(sd, {"A": 34, "B": 15, "C": 26, "D": 18, "E": 16, "F": 26, "G": 16, "H": 14, "I": 3})

STATUS_HEX = ["0AAC23", "FBB315", "DC3C3D"]          # within SLA, at risk, breached


def stacked(title_text, cats, data, anchor, x_title):
    chart = BarChart()
    chart.type, chart.grouping, chart.overlap = "col", "stacked", 100
    chart.title, chart.style = title_text, 10
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.y_axis.title, chart.x_axis.title = "Open requests", x_title
    chart.x_axis.delete = chart.y_axis.delete = False
    chart.y_axis.majorGridlines = None
    chart.y_axis.majorUnit = 2
    chart.roundedCorners = False
    chart.legend.position, chart.legend.overlay = "b", False
    chart.title.overlay = chart.x_axis.title.overlay = chart.y_axis.title.overlay = False
    chart.gapWidth = 60
    chart.height, chart.width = 8.5, 16
    for s, colour in zip(chart.series, STATUS_HEX):
        s.graphicalProperties.solidFill = colour
        s.graphicalProperties.line.solidFill = "FFFFFF"
    sd.add_chart(chart, anchor)


stacked("Open requests by age and SLA status", Reference(sd, min_col=1, min_row=9, max_row=12),
        Reference(sd, min_col=3, max_col=5, min_row=8, max_row=12), "J7", "Age (business days)")
stacked("Open requests by owner and SLA status", Reference(sd, min_col=1, min_row=17, max_row=22),
        Reference(sd, min_col=3, max_col=5, min_row=16, max_row=22), "J25", "Owner")

wb.move_sheet("SLA Dashboard", offset=-(len(wb.sheetnames) - 2))      # dashboard right after Start Here
for ws in wb.worksheets:
    ws.sheet_view.showGridLines = ws.title in ("Intake", "Units", "Cardholders", "Data File")
    ws.page_setup.orientation = "landscape"          # print each sheet one page wide
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
wb.save(OUT)
print("saved", OUT)

