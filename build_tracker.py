"""Builds returns_recovery_tracker.xlsx. Re-running OVERWRITES the file, including typed data."""
import datetime as dt
import sys
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.datavalidation import DataValidation

OUT = sys.argv[1] if len(sys.argv) > 1 else "returns_recovery_tracker.xlsx"
N = 500                      # prefilled rows per entry sheet
FIRST, LAST = 5, 5 + N - 1   # data rows (header on row 4)

YELLOW = PatternFill("solid", fgColor="FFF2CC")
GREY = PatternFill("solid", fgColor="E7E6E6")
HEAD = PatternFill("solid", fgColor="1F4E78")
RED = PatternFill("solid", fgColor="F4B6B6", bgColor="F4B6B6")
AMBER = PatternFill("solid", fgColor="FFD966", bgColor="FFD966")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
INR = '"₹"#,##0.00;-"₹"#,##0.00'
DATE = "dd-mmm-yyyy"
PCT = "0.0%"
QTY = "#,##0"

wb = Workbook()


def title(ws, text, note=""):
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = note
    ws["A2"].font = Font(italic=True, color="595959")


def header(ws, row, col, labels, widths=None):
    for i, label in enumerate(labels):
        c = ws.cell(row, col + i, label)
        c.fill, c.border = HEAD, BOX
        c.font = Font(bold=True, color="FFFFFF")
        c.alignment = Alignment(wrap_text=True, vertical="center")
        if widths:
            ws.column_dimensions[CL(col + i)].width = widths[i]
    ws.row_dimensions[row].height = 32


def cell(ws, row, col, value=None, fmt=None, inp=False):
    c = ws.cell(row, col, value)
    c.fill, c.border = (YELLOW if inp else GREY), BOX
    c.protection = Protection(locked=not inp)
    if fmt:
        c.number_format = fmt
    return c


def table(ws, cols, rows=N):
    """cols: (header, width, kind 'in'|'f', fmt, formula using {r}). Header on row 4."""
    header(ws, 4, 1, [c[0] for c in cols], [c[1] for c in cols])
    for r in range(5, 5 + rows):
        for i, (_, _, kind, fmt, f) in enumerate(cols, 1):
            cell(ws, r, i, f.format(r=r) if f else None, fmt, kind == "in")
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:{CL(len(cols))}{4 + rows}"


def dv(ws, rng, **kw):
    v = DataValidation(allow_blank=True, showErrorMessage=True,
                       errorTitle="Invalid entry", error="Pick from the list or enter a valid value.", **kw)
    ws.add_data_validation(v)
    for part in rng.split():
        v.add(part)


def dv_list(ws, col, source, rows=(FIRST, LAST)):
    dv(ws, f"{col}{rows[0]}:{col}{rows[1]}", type="list", formula1=source)


def dv_num(ws, cols):
    for c in cols:
        dv(ws, f"{c}{FIRST}:{c}{LAST}", type="decimal", operator="greaterThanOrEqual", formula1="0")


def dv_date(ws, cols):
    for c in cols:
        dv(ws, f"{c}{FIRST}:{c}{LAST}", type="date", operator="greaterThan", formula1="DATE(2000,1,1)")


def alert(ws, rng, formula, fill=RED):
    ws.conditional_formatting.add(rng, FormulaRule(formula=[formula], fill=fill))


def rng(sheet, col):
    return f"{sheet}!${col}${FIRST}:${col}${LAST}"


def join(*pairs):
    """Space-safe text of every flag whose condition is true (works without TEXTJOIN)."""
    return "&".join(f'IF({cond},"{text}; ","")' for cond, text in pairs)


# ---------------------------------------------------------------- sheets
readme = wb.active
readme.title = "README"
st = wb.create_sheet("Settings")
rc = wb.create_sheet("Return_Cases")
bl = wb.create_sheet("Batch_Lines")
dl = wb.create_sheet("Disposition_Log")
pk = wb.create_sheet("Packaging_Log")
pl = wb.create_sheet("Case_PnL")
db = wb.create_sheet("Dashboard")

# ---------------------------------------------------------------- Settings
title(st, "Settings: editable lists and rules (all sample values are PLACEHOLDER)",
      "Yellow = editable. Replace every PLACEHOLDER value with real data before using results.")
header(st, 4, 1, ["SKU code", "SKU name", "Cost / unit", "Selling price / unit", "Packaging cost / unit",
                  "Shelf life (days)", "Disposal cost / unit"], [14, 34, 12, 14, 14, 12, 14])
skus = [("PH-SKU01", "PLACEHOLDER Baked Chips 40g", 18, 40, 2.5, 180, 1.5),
        ("PH-SKU02", "PLACEHOLDER Roasted Makhana 60g", 55, 120, 6, 270, 2),
        ("PH-SKU03", "PLACEHOLDER Protein Bar 35g", 30, 70, 3, 240, 1),
        ("PH-SKU04", "PLACEHOLDER Trail Mix 100g", 70, 150, 7, 150, 2.5)]
if len(sys.argv) > 2:   # real SKUs from COGS Master 'Master Sheets' (JSON rows). Disposal cost is a PLACEHOLDER.
    import json
    rows = json.load(open(sys.argv[2], encoding="utf-8"))
    skus = [(r[0], r[2].strip(), round(r[6], 2), round(r[5], 2), round(r[15], 2),
             int(str(r[10]).split()[0]), 2)
            for r in rows[1:] if r and r[0] and len(r) > 15 and isinstance(r[6], (int, float))
            and isinstance(r[5], (int, float)) and isinstance(r[15], (int, float)) and str(r[10]).split()[0].isdigit()]
    assert len(skus) <= 50
SK = [s[0] for s in skus[:4]]
for i in range(50):
    for j, fmt in enumerate([None, None, INR, INR, INR, QTY, INR]):
        cell(st, 5 + i, 1 + j, skus[i][j] if i < len(skus) else None, fmt, True)
st.column_dimensions["H"].width = 3

header(st, 4, 9, ["Channel name", "Min shelf life % left", "Expected price % of selling",
                  "Handling cost / unit", "Log action"], [34, 14, 16, 14, 18])
channels = [("PLACEHOLDER Resale (distributor)", .60, .85, 2, "Resold"),
            ("PLACEHOLDER Repack and sell", .50, .80, 4, "Repacked-sold"),
            ("PLACEHOLDER Clearance", .25, .50, 3, "Clearance"),
            ("PLACEHOLDER Staff sale", .15, .35, 1, "Staff sale"),
            ("PLACEHOLDER Donation", .10, 0, 1, "Donated"),
            ("PLACEHOLDER Sampling", .10, 0, 1.5, "Sampled")]
for i in range(8):
    for j, fmt in enumerate([None, PCT, PCT, INR, None]):
        cell(st, 5 + i, 9 + j, channels[i][j] if i < len(channels) else None, fmt, True)
st.column_dimensions["N"].width = 3


def simple_list(col, label, items, rows, width=30):
    header(st, 4, col, [label], [width])
    for i in range(rows):
        cell(st, 5 + i, col, items[i] if i < len(items) else None, None, True)


simple_list(15, "Vendors", [f"PLACEHOLDER Vendor {x}" for x in "ABCDEF"], 50)
simple_list(16, "Cancellation reasons", ["PLACEHOLDER " + x for x in
            ["Order cancelled by vendor", "Delivery slot missed", "Short shelf life refused",
             "Transit damage", "Payment / credit dispute"]], 30)
simple_list(17, "Owners and QC approvers", [f"PLACEHOLDER Owner {x}" for x in "ABCD"], 30)

header(st, 4, 19, ["Rule / threshold", "Value"], [44, 12])
rules = [("PLACEHOLDER Repacking cost / unit (used only to rank channels for Outer damaged)", 3, INR),
         ("No QC decision: alert after (days from arrival)", 2, QTY),
         ("Case open: alert after (days from arrival)", 30, QTY),
         ("Pending stock: alert when expiry within (days)", 30, QTY)]
for i, (label, val, fmt) in enumerate(rules):
    cell(st, 5 + i, 19, label).alignment = Alignment(wrap_text=True)
    cell(st, 5 + i, 20, val, fmt, True)
REPACK_STD, T_QC, T_OPEN, T_EXP = (f"Settings!$T${r}" for r in range(5, 9))

header(st, 10, 19, ["Fixed lists (do not edit)"])
actions = ["Resold", "Repacked-sold", "Clearance", "Staff sale", "Donated", "Sampled", "Disposed"]
for i, a in enumerate(actions):
    cell(st, 11 + i, 19, a)
for i, a in enumerate(["Intact", "Outer damaged", "Primary damaged"]):
    cell(st, 20 + i, 19, a)
for i, a in enumerate(["Open", "In progress", "Closed"]):
    cell(st, 24 + i, 19, a)
for i, a in enumerate(["Yes", "No"]):
    cell(st, 28 + i, 19, a)
# QC decision list = channel names + Dispose
header(st, 4, 22, ["QC decision list (auto)"], [34])
for i in range(8):
    cell(st, 5 + i, 22, f'=IF(I{5+i}="","",I{5+i})')
cell(st, 13, 22, "Dispose")
st.freeze_panes = "A5"
dv(st, "J5:K12", type="decimal", operator="between", formula1="0", formula2="1")
dv(st, "C5:E54 G5:G54 L5:L12 T5:T8", type="decimal", operator="greaterThanOrEqual", formula1="0")
dv(st, "F5:F54", type="whole", operator="greaterThan", formula1="0")
dv_list(st, "M", "$S$11:$S$16", (5, 12))

SKU_CODES = "Settings!$A$5:$A$54"
CH_NAMES = "Settings!$I$5:$I$12"
VENDORS = "Settings!$O$5:$O$54"
REASONS = "Settings!$P$5:$P$34"
OWNERS = "Settings!$Q$5:$Q$34"


def sku(col, key):
    return f'IFERROR(INDEX(Settings!${col}$5:${col}$54,MATCH({key},{SKU_CODES},0)),"")'


# ---------------------------------------------------------------- Return_Cases
title(rc, "Return_Cases: one row per truck return", "Fill yellow cells. Arrival date starts the clock.")
table(rc, [
    ("Case ID", 14, "in", None, None), ("Invoice no.", 16, "in", None, None),
    ("Vendor", 26, "in", None, None), ("Dispatch date", 13, "in", DATE, None),
    ("Cancel date", 13, "in", DATE, None), ("Arrival date", 13, "in", DATE, None),
    ("Reason", 34, "in", None, None), ("Forward freight", 14, "in", INR, None),
    ("Return freight", 14, "in", INR, None), ("Vendor recovery", 14, "in", INR, None),
    ("Owner", 22, "in", None, None), ("Status", 12, "in", None, None),
    ("Close date", 13, "in", DATE, None),
    ("Checks", 45, "f", None, '=IF(A{r}="","",' + join(
        (f"COUNTIF($A$5:$A${LAST},A{{r}})>1", "DUPLICATE CASE ID"),
        ('F{r}=""', "Arrival date missing"),
        ('AND(L{r}="Closed",M{r}="")', "Close date missing"),
        ('AND(M{r}<>"",M{r}<F{r})', "Close date before arrival"),
        (f'AND(L{{r}}<>"Closed",F{{r}}<>"",TODAY()-F{{r}}>{T_OPEN})', "OPEN TOO LONG"),
        (f'AND(L{{r}}="Closed",SUMIF({rng("Batch_Lines","A")},A{{r}},{rng("Batch_Lines","S")})>0)',
         "Closed with pending stock")) + ")"),
])
dv_list(rc, "C", VENDORS)
dv_list(rc, "G", REASONS)
dv_list(rc, "K", OWNERS)
dv_list(rc, "L", "Settings!$S$24:$S$26")
dv_date(rc, "DEFM")
dv_num(rc, "HIJ")
alert(rc, f"N5:N{LAST}", 'LEN($N5)>0')

# ---------------------------------------------------------------- Batch_Lines
title(bl, "Batch_Lines: one row per case + batch",
      "Never extend or alter expiry dates: copy them exactly from the pack. Mixed condition in one batch: add a suffix (e.g. B101-D).")


def case_field(col, key="A{r}"):
    return f'IFERROR(INDEX({rng("Return_Cases",col)},MATCH({key},{rng("Return_Cases","A")},0))&"","")'


def logged(action_crit=None):
    extra = f',{rng("Disposition_Log","D")},"{action_crit}"' if action_crit else ""
    return f'SUMIFS({rng("Disposition_Log","F")},{rng("Disposition_Log","A")},A{{r}},{rng("Disposition_Log","B")},C{{r}}{extra})'


ARRIVAL = f'IFERROR(1/(1/INDEX({rng("Return_Cases","F")},MATCH(A{{r}},{rng("Return_Cases","A")},0))),"")'
cols = [
    ("Case ID", 14, "in", None, None),                                   # A
    ("SKU", 12, "in", None, None),                                       # B
    ("Batch no.", 13, "in", None, None),                                 # C
    ("Mfg date", 13, "in", DATE, None),                                  # D
    ("Expiry date", 13, "in", DATE, None),                               # E
    ("Qty shipped", 10, "in", QTY, None),                                # F
    ("Qty returned", 10, "in", QTY, None),                               # G
    ("Qty damaged", 10, "in", QTY, None),                                # H
    ("Condition", 16, "in", None, None),                                 # I
    ("Arrival date", 13, "f", DATE, '=IF(A{r}="","",' + ARRIVAL + ")"),   # J
    ("Days left at arrival", 10, "f", QTY, '=IF(OR(E{r}="",N(J{r})=0),"",E{r}-J{r})'),  # K
    ("% shelf life left", 10, "f", PCT,
     '=IF(K{r}="","",IFERROR(MAX(0,K{r})/' + sku("F", "B{r}") + ',""))'),  # L
    ("Suggested action", 38, "f", None, None),                           # M
    ("QC decision", 34, "in", None, None),                               # N
    ("QC approver", 22, "in", None, None),                               # O
    ("Final action", 34, "f", None, '=IF(A{r}="","",IF(N{r}<>"",N{r},M{r}))'),  # P
    ("Cost returned", 14, "f", INR, '=IF(OR(A{r}="",B{r}=""),"",IFERROR(N(G{r})*' + sku("C", "B{r}") + ',0))'),  # Q
    ("Qty logged", 10, "f", QTY, '=IF(A{r}="","",' + logged() + ")"),     # R
    ("Pending units", 10, "f", QTY, '=IF(A{r}="","",N(G{r})-R{r})'),      # S
    ("Pending cost", 14, "f", INR, '=IF(A{r}="","",IFERROR(MAX(0,S{r})*' + sku("C", "B{r}") + ',0))'),  # T
    ("Disposal cost if all dumped", 14, "f", INR,
     '=IF(A{r}="","",IFERROR(N(G{r})*' + sku("G", "B{r}") + ',0))'),      # U
]
repack_used = ('OR(ISNUMBER(SEARCH("repack",N{r}&"")),'
               f'COUNTIFS({rng("Disposition_Log","A")},A{{r}},{rng("Disposition_Log","B")},C{{r}},{rng("Disposition_Log","D")},"Repacked-sold")>0,'
               f'SUMIFS({rng("Disposition_Log","H")},{rng("Disposition_Log","A")},A{{r}},{rng("Disposition_Log","B")},C{{r}})>0)')
cols.append(("Alerts", 55, "f", None, '=IF(A{r}="","",' + join(
    (f'COUNTIF({rng("Return_Cases","A")},A{{r}})=0', "UNKNOWN CASE ID"),
    (f"AND(B{{r}}<>\"\",COUNTIF({SKU_CODES},B{{r}})=0)", "UNKNOWN SKU"),
    (f'COUNTIFS($A$5:$A${LAST},A{{r}},$C$5:$C${LAST},C{{r}})>1', "DUPLICATE CASE+BATCH"),
    ('OR(C{r}="",E{r}="",I{r}="",G{r}="")', "Missing batch/expiry/condition/qty"),
    ('AND(D{r}<>"",E{r}<>"",E{r}<=D{r})', "Expiry not after mfg"),
    ("N(H{r})>N(G{r})", "DAMAGED > RETURNED"),
    ("N(G{r})>N(F{r})", "Returned > shipped"),
    ("N(S{r})<0", "NEGATIVE PENDING"),
    (f'AND(N{{r}}="",N(J{{r}})>0,TODAY()-N(J{{r}})>{T_QC})', "NO QC DECISION"),
    ('AND(N{r}<>"",O{r}="")', "QC approver missing"),
    (f'AND({repack_used},O{{r}}="")', "REPACK WITHOUT QC APPROVER"),
    (f'AND(N(S{{r}})>0,N(E{{r}})>0,N(E{{r}})-TODAY()>0,N(E{{r}})-TODAY()<={T_EXP})', "PENDING NEAR EXPIRY"),
    ('AND(N(S{r})>0,N(E{r})>0,N(E{r})<=TODAY())', "EXPIRED PENDING STOCK")) + ")"))
# helper columns W..AD: net value per unit of each eligible channel
H0 = 23
for k in range(8):
    s = 5 + k
    cols.append((f"Score ch{k+1}", 9, "f", "0.00",
                 f'=IF(OR($B{{r}}="",$L{{r}}="",Settings!$I${s}=""),"",IF(AND($K{{r}}>0,$L{{r}}>=N(Settings!$J${s})),'
                 f'IFERROR({sku("D","$B{r}")}*Settings!$K${s}-N(Settings!$L${s})-IF($I{{r}}="Outer damaged",N({REPACK_STD}),0),""),""))'))
SC = f"{CL(H0)}{{r}}:{CL(H0+7)}{{r}}"
cols[12] = ("Suggested action", 38, "f", None,
            '=IF(A{r}="","",IF(OR(I{r}="Primary damaged",AND(K{r}<>"",N(K{r})<=0)),"Dispose",'
            f'IF(OR(L{{r}}="",I{{r}}=""),"",IF(COUNT({SC})=0,"Dispose",'
            f'INDEX({CH_NAMES},MATCH(MAX({SC}),{SC},0))&IF(I{{r}}="Outer damaged"," + repack","")))))')
table(bl, cols)
for k in range(8):
    bl.column_dimensions[CL(H0 + k)].hidden = True
bl.auto_filter.ref = f"A4:V{LAST}"
dv_list(bl, "A", rng("Return_Cases", "A"))
dv_list(bl, "B", SKU_CODES)
dv_list(bl, "I", "Settings!$S$20:$S$22")
dv_list(bl, "N", "Settings!$V$5:$V$13")
dv_list(bl, "O", OWNERS)
dv_date(bl, "DE")
dv_num(bl, "FGH")
alert(bl, f"V5:V{LAST}", 'LEN($V5)>0', AMBER)
alert(bl, f"S5:S{LAST}", 'N($S5)<0')
alert(bl, f"H5:H{LAST}", 'N($H5)>N($G5)')
alert(bl, f"E5:E{LAST}", 'AND(N($S5)>0,N($E5)>0,N($E5)<=TODAY())')
alert(bl, f"O5:O{LAST}", 'ISNUMBER(SEARCH("REPACK WITHOUT",$V5))')

# ---------------------------------------------------------------- Disposition_Log
title(dl, "Disposition_Log: one row per movement",
      "Log a sale only when it has happened. Finance: check GST input tax credit treatment for destroyed or free (donated/sampled) goods.")
line = f'MATCH(1,INDEX(({rng("Batch_Lines","A")}=A{{r}})*({rng("Batch_Lines","C")}=B{{r}}),0),0)'


def line_field(col):
    return f'INDEX({rng("Batch_Lines",col)},{line})'


table(dl, [
    ("Case ID", 14, "in", None, None), ("Batch no.", 13, "in", None, None),     # A B
    ("Date", 13, "in", DATE, None), ("Action", 16, "in", None, None),           # C D
    ("Channel", 34, "in", None, None), ("Qty", 9, "in", QTY, None),             # E F
    ("Cash received", 14, "in", INR, None), ("Repacking labour", 14, "in", INR, None),  # G H
    ("New material", 14, "in", INR, None), ("Other cost", 12, "in", INR, None),  # I J
    ("Disposal cost (blank = standard)", 17, "in", INR, None),                   # K
    ("SKU", 12, "f", None, f'=IF(OR(A{{r}}="",B{{r}}=""),"",IFERROR({line_field("B")}&"","NOT FOUND"))'),  # L
    ("Handling cost", 13, "f", INR,
     f'=IF(A{{r}}="","",IF(E{{r}}="",0,IFERROR(N(F{{r}})*INDEX(Settings!$L$5:$L$12,MATCH(E{{r}},{CH_NAMES},0)),0)))'),  # M
    ("Disposal cost used", 13, "f", INR,
     '=IF(A{r}="","",IF(K{r}<>"",K{r},IF(D{r}="Disposed",IFERROR(N(F{r})*' + sku("G", "L{r}") + ",0),0)))"),  # N
    ("Case arrival month", 12, "f", "mmm-yy",
     '=IF(A{r}="","",IFERROR(DATE(YEAR(' + ARRIVAL + "),MONTH(" + ARRIVAL + '),1),""))'),  # O
    ("Checks", 50, "f", None, '=IF(A{r}="","",' + join(
        ('OR(B{r}="",L{r}="NOT FOUND")', "NO MATCHING BATCH LINE"),
        ('OR(C{r}="",D{r}="",N(F{r})<=0)', "Missing date/action/qty"),
        ('AND(D{r}<>"Disposed",E{r}="")', "Channel missing (handling not counted)"),
        (f'AND(E{{r}}<>"",D{{r}}<>"Disposed",IFERROR(INDEX(Settings!$M$5:$M$12,MATCH(E{{r}},{CH_NAMES},0)),"")<>D{{r}})',
         "Channel does not match action"),
        (f'AND(D{{r}}<>"Disposed",N(C{{r}})>0,IFERROR(N(C{{r}})>={line_field("E")},FALSE))', "EXPIRED STOCK NOT DISPOSED"),
        (f'IFERROR(AND({line_field("N")}="Dispose",D{{r}}<>"Disposed"),FALSE)', "Against QC decision"),
        (f'AND(OR(D{{r}}="Repacked-sold",N(H{{r}})>0),IFERROR({line_field("O")}="",TRUE))', "REPACK WITHOUT QC APPROVER")) + ")"),  # P
])
dv_list(dl, "A", rng("Return_Cases", "A"))
dv_list(dl, "D", "Settings!$S$11:$S$17")
dv_list(dl, "E", CH_NAMES)
dv_date(dl, "C")
dv_num(dl, "FGHIJK")
alert(dl, f"P5:P{LAST}", 'LEN($P5)>0')

# ---------------------------------------------------------------- Packaging_Log
title(pk, "Packaging_Log: packaging recovered separately from goods",
      "If reused packaging is on goods that were resold, mark 'Yes': its value is already in the cash, so it is not counted again.")
table(pk, [
    ("Case ID", 14, "in", None, None), ("Item", 30, "in", None, None),
    ("Qty returned", 11, "in", QTY, None), ("Qty reused", 11, "in", QTY, None),
    ("Qty scrapped", 11, "in", QTY, None), ("Unit cost", 12, "in", INR, None),
    ("Part of resold goods?", 13, "in", None, None),
    ("Counted saving", 15, "f", INR, '=IF(A{r}="","",IF(G{r}="No",N(D{r})*N(F{r}),0))'),
    ("Checks", 45, "f", None, '=IF(A{r}="","",' + join(
        (f'COUNTIF({rng("Return_Cases","A")},A{{r}})=0', "UNKNOWN CASE ID"),
        ("N(D{r})+N(E{r})>N(C{r})", "REUSED+SCRAPPED > RETURNED"),
        ('G{r}=""', "Answer Yes/No (not counted until then)")) + ")"),
])
dv_list(pk, "A", rng("Return_Cases", "A"))
dv_list(pk, "G", "Settings!$S$28:$S$29")
dv_num(pk, "CDEF")
alert(pk, f"I5:I{LAST}", 'LEN($I5)>0')

# ---------------------------------------------------------------- Case_PnL
title(pl, "Case_PnL: one row per case (all formulas)",
      "While units are pending the result is provisional. Finance: check GST input tax credit treatment for destroyed or free goods.")


def case_sum(sheet, key_col, val_col):
    return f'=IF($A{{r}}="","",SUMIF({rng(sheet,key_col)},$A{{r}},{rng(sheet,val_col)}))'


def rcv(col):
    return f'=IF($A{{r}}="","",N(Return_Cases!{col}{{r}}))'


table(pl, [
    ("Case ID", 14, "f", None, '=IF(Return_Cases!A{r}="","",Return_Cases!A{r})'),            # A
    ("Vendor", 26, "f", None, '=IF($A{r}="","",Return_Cases!C{r}&"")'),                      # B
    ("Reason", 30, "f", None, '=IF($A{r}="","",Return_Cases!G{r}&"")'),                      # C
    ("Arrival month", 11, "f", "mmm-yy",
     '=IF(OR($A{r}="",N(Return_Cases!F{r})=0),"",DATE(YEAR(Return_Cases!F{r}),MONTH(Return_Cases!F{r}),1))'),  # D
    ("Units returned", 10, "f", QTY, case_sum("Batch_Lines", "A", "G")),                     # E
    ("Product cost returned", 15, "f", INR, case_sum("Batch_Lines", "A", "Q")),              # F
    ("Forward freight", 13, "f", INR, rcv("H")),                                             # G
    ("Return freight", 13, "f", INR, rcv("I")),                                              # H
    ("Repacking + other cost", 14, "f", INR,
     '=IF($A{r}="","",' + "+".join(f'SUMIF({rng("Disposition_Log","A")},$A{{r}},{rng("Disposition_Log",c)})' for c in "HIJ") + ")"),  # I
    ("Handling cost", 13, "f", INR, case_sum("Disposition_Log", "A", "M")),                  # J
    ("Disposal cost", 13, "f", INR, case_sum("Disposition_Log", "A", "N")),                  # K
    ("Cash received", 14, "f", INR, case_sum("Disposition_Log", "A", "G")),                  # L
    ("Packaging reused at cost", 14, "f", INR, case_sum("Packaging_Log", "A", "H")),         # M
    ("Vendor recovery", 13, "f", INR, rcv("J")),                                             # N
    ("NET LOSS", 15, "f", INR, '=IF($A{r}="","",F{r}+G{r}+H{r}+I{r}+J{r}+K{r}-L{r}-M{r}-N{r})'),  # O
    ("No-salvage loss", 15, "f", INR,
     f'=IF($A{{r}}="","",F{{r}}+G{{r}}+H{{r}}+SUMIF({rng("Batch_Lines","A")},$A{{r}},{rng("Batch_Lines","U")})-N{{r}})'),  # P
    ("AMOUNT SAVED", 15, "f", INR, '=IF($A{r}="","",P{r}-O{r})'),                            # Q
    ("Recovery %", 10, "f", PCT, '=IF($A{r}="","",IF(F{r}=0,"",(L{r}+M{r})/F{r}))'),         # R
    ("Pending units", 10, "f", QTY, case_sum("Batch_Lines", "A", "S")),                      # S
    ("Pending stock at cost", 14, "f", INR, case_sum("Batch_Lines", "A", "T")),              # T
    ("Status", 12, "f", None, '=IF($A{r}="","",Return_Cases!L{r}&"")'),                      # U
    ("Days to close", 10, "f", QTY,
     '=IF(OR($A{r}="",Return_Cases!L{r}<>"Closed",N(Return_Cases!M{r})=0,N(Return_Cases!F{r})=0),"",Return_Cases!M{r}-Return_Cases!F{r})'),  # V
    ("Result", 12, "f", None, '=IF($A{r}="","",IF(S{r}<>0,"Provisional","Final"))'),         # W
    ("Open alerts", 10, "f", QTY,
     f'=IF($A{{r}}="","",COUNTIFS({rng("Batch_Lines","A")},$A{{r}},{rng("Batch_Lines","V")},"?*")'
     f'+COUNTIFS({rng("Disposition_Log","A")},$A{{r}},{rng("Disposition_Log","P")},"?*")'
     f'+COUNTIFS({rng("Packaging_Log","A")},$A{{r}},{rng("Packaging_Log","I")},"?*")'
     '+IF(Return_Cases!N{r}<>"",1,0))'),                                                     # X
])
alert(pl, f"X5:X{LAST}", 'N($X5)>0')
alert(pl, f"S5:S{LAST}", 'N($S5)<0')
alert(pl, f"W5:W{LAST}", '$W5="Provisional"', AMBER)

# ---------------------------------------------------------------- Dashboard
title(db, "Dashboard: cases grouped by month of arrival at warehouse",
      "Pick the month in B3. All later activity on those cases is included.")
for c, w in zip("ABCDEFGHIJKL", [32, 18, 18, 3, 30, 18, 3, 12, 16, 16, 3, 3]):
    db.column_dimensions[c].width = w
db["A3"] = "Month"
db["A3"].font = Font(bold=True)
cell(db, 3, 2, dt.date(2026, 11, 1), "mmm-yyyy", True)
# month list (hidden helper column N)
for i in range(48):
    db.cell(5 + i, 14, dt.date(2025 + i // 12, i % 12 + 1, 1)).number_format = "mmm-yyyy"
db.column_dimensions["N"].hidden = True
dv_list(db, "B", "$N$5:$N$52", (3, 3))
M = "$B$3"
PM, PA = rng("Case_PnL", "D"), lambda c: rng("Case_PnL", c)

header(db, 5, 1, ["Measure", "Value"])
kpis = [("Cases", f"=COUNTIF({PM},{M})", QTY)]
for label, col, fmt in [("Units returned", "E", QTY), ("Value returned at cost", "F", INR), ("Cash recovered", "L", INR),
                        ("Packaging reused at cost", "M", INR), ("Vendor recovery", "N", INR), ("Net loss", "O", INR),
                        ("Amount saved", "Q", INR)]:
    kpis.append((label, f"=SUMIF({PM},{M},{PA(col)})", fmt))
kpis += [("Recovery %", '=IF(B8=0,"",(B9+B10)/B8)', PCT),
         ("Pending units (unsold / undecided)", f"=SUMIF({PM},{M},{PA('S')})", QTY),
         ("Pending stock at cost", f"=SUMIF({PM},{M},{PA('T')})", INR),
         ("Average days to close", f'=IFERROR(AVERAGEIF({PM},{M},{PA("V")}),"")', "0.0"),
         ("Open alerts (this month's cases)", f"=SUMIF({PM},{M},{PA('X')})", QTY),
         ("Alert rows, all months", f'=COUNTIF({rng("Batch_Lines","V")},"?*")+COUNTIF({rng("Disposition_Log","P")},"?*")'
          f'+COUNTIF({rng("Packaging_Log","I")},"?*")+COUNTIF({rng("Return_Cases","N")},"?*")', QTY)]
for i, (label, f, fmt) in enumerate(kpis):
    cell(db, 6 + i, 1, label)
    cell(db, 6 + i, 2, f, fmt)
alert(db, "B18:B19", "N($B18)>0")

header(db, 5, 5, ["Action", "Units"])
for i, a in enumerate(actions):
    cell(db, 6 + i, 5, a)
    cell(db, 6 + i, 6, f'=SUMIFS({rng("Disposition_Log","F")},{rng("Disposition_Log","O")},{M},{rng("Disposition_Log","D")},E{6+i})', QTY)
cell(db, 13, 5, "Pending")
cell(db, 13, 6, "=B15", QTY)


def top5(row, label, names_col, names_first, n_names, value_expr, value_label, fmt, helper_col):
    """Helper score column (hidden) with a tiny row-based tiebreak, then LARGE/MATCH."""
    h = CL(helper_col)
    for i in range(n_names):
        src = f"Settings!${names_col}${names_first + i}"
        db.cell(5 + i, helper_col, f'=IF({src}="",0,IF({value_expr(src)}>0,{value_expr(src)}+{n_names - i}/1000000,0))')
    db.column_dimensions[h].hidden = True
    header(db, row, 1, [label, value_label])
    scores = f"${h}$5:${h}${4 + n_names}"
    for k in range(1, 6):
        r = row + k
        pos = f"MATCH(LARGE({scores},{k}),{scores},0)"
        cell(db, r, 1, f'=IF(LARGE({scores},{k})<=0,"-",INDEX(Settings!${names_col}${names_first}:${names_col}${names_first+n_names-1},{pos}))')
        cell(db, r, 2, f'=IF(A{r}="-",0,{value_expr(f"A{r}")})', fmt)


top5(22, "Top 5 vendors (by value returned)", "O", 5, 50,
     lambda n: f"SUMIFS({PA('F')},{PA('B')},{n},{PM},{M})", "Value at cost", INR, 15)
top5(29, "Top 5 reasons (by cases)", "P", 5, 30,
     lambda n: f"COUNTIFS({PA('C')},{n},{PM},{M})", "Cases", QTY, 16)

header(db, 36, 1, ["Month (6 months to selected)", "Cash recovered", "Net loss"])
for i in range(6):
    r = 37 + i
    cell(db, r, 1, f"=DATE(YEAR({M}),MONTH({M})-{5-i},1)", "mmm-yy")
    cell(db, r, 2, f"=SUMIF({PM},A{r},{PA('L')})", INR)
    cell(db, r, 3, f"=SUMIF({PM},A{r},{PA('O')})", INR)


def chart(title_, data, cats, anchor, horizontal=False):
    ch = BarChart()
    ch.type = "bar" if horizontal else "col"
    ch.title = title_
    ch.add_data(data, titles_from_data=True)
    ch.set_categories(cats)
    ch.width, ch.height = 18, 7.5
    ch.x_axis.delete = ch.y_axis.delete = False
    if data.max_col == data.min_col:
        ch.legend = None
    db.add_chart(ch, anchor)


chart("Units by action", Reference(db, min_col=6, min_row=5, max_row=13),
      Reference(db, min_col=5, min_row=6, max_row=13), "E15")
chart("Top vendors: value returned at cost", Reference(db, min_col=2, min_row=22, max_row=27),
      Reference(db, min_col=1, min_row=23, max_row=27), "E31", True)
chart("Cash recovered vs net loss", Reference(db, min_col=2, max_col=3, min_row=36, max_row=42),
      Reference(db, min_col=1, min_row=37, max_row=42), "E47")
db.freeze_panes = "A5"

# ---------------------------------------------------------------- sample data
def put(ws, row, values):
    """values: {column letter: value}"""
    for col, v in values.items():
        ws[f"{col}{row}"] = v


D = dt.date
V, R, O = (lambda x: f"PLACEHOLDER Vendor {x}"), (lambda x: "PLACEHOLDER " + x), (lambda x: f"PLACEHOLDER Owner {x}")
cases = [
    ("SAMPLE-1-FULL", "PH-INV-001", V("A"), D(2026, 11, 2), D(2026, 11, 4), D(2026, 11, 6), R("Delivery slot missed"), 4000, 4500, 2000, O("A"), "Closed", D(2026, 11, 20)),
    ("SAMPLE-2-PARTIAL", "PH-INV-002", V("B"), D(2026, 11, 8), D(2026, 11, 10), D(2026, 11, 12), R("Order cancelled by vendor"), 6000, 6500, 3000, O("B"), "In progress", None),
    ("SAMPLE-3-WRITEOFF", "PH-INV-003", V("C"), D(2026, 11, 15), D(2026, 11, 18), D(2026, 11, 21), R("Transit damage"), 3000, 3500, 1000, O("C"), "Closed", D(2026, 11, 27)),
]
for i, c in enumerate(cases):
    put(rc, 5 + i, dict(zip("ABCDEFGHIJKLM", c)))

RES, REP, CLR, STF = (channels[i][0] for i in range(4))
lines = [  # case, sku, batch, mfg, expiry, shipped, returned, damaged, condition, qc, approver
    ("SAMPLE-1-FULL", SK[0], "PH-B101", D(2026, 10, 1), D(2027, 3, 30), 1000, 1000, 0, "Intact", RES, O("D")),
    ("SAMPLE-1-FULL", SK[1], "PH-B102", D(2026, 9, 15), D(2027, 6, 12), 200, 200, 200, "Outer damaged", REP, O("D")),
    ("SAMPLE-2-PARTIAL", SK[2], "PH-B201", D(2026, 7, 1), D(2027, 2, 26), 500, 500, 0, "Intact", CLR, O("D")),
    ("SAMPLE-2-PARTIAL", SK[3], "PH-B202", D(2026, 8, 1), D(2026, 12, 29), 300, 300, 40, "Outer damaged", None, None),
    ("SAMPLE-3-WRITEOFF", SK[0], "PH-B301", D(2026, 5, 1), D(2026, 10, 28), 600, 600, 0, "Intact", "Dispose", O("D")),
    ("SAMPLE-3-WRITEOFF", SK[2], "PH-B302", D(2026, 9, 1), D(2027, 4, 29), 250, 250, 250, "Primary damaged", "Dispose", O("D")),
]
for i, x in enumerate(lines):
    put(bl, 5 + i, dict(zip("ABCDEFGHINO", x)))

moves = [  # case, batch, date, action, channel, qty, cash, labour, material, other, disposal
    ("SAMPLE-1-FULL", "PH-B101", D(2026, 11, 10), "Resold", RES, 1000, 34000, 0, 0, 0, None),
    ("SAMPLE-1-FULL", "PH-B102", D(2026, 11, 14), "Repacked-sold", REP, 200, 19200, 600, 900, 0, None),
    ("SAMPLE-2-PARTIAL", "PH-B201", D(2026, 11, 18), "Clearance", CLR, 300, 10500, 0, 0, 500, None),
    ("SAMPLE-2-PARTIAL", "PH-B201", D(2026, 11, 25), "Disposed", None, 50, 0, 0, 0, 0, None),
    ("SAMPLE-2-PARTIAL", "PH-B202", D(2026, 11, 26), "Staff sale", STF, 100, 5250, 0, 0, 0, None),
    ("SAMPLE-3-WRITEOFF", "PH-B301", D(2026, 11, 24), "Disposed", None, 600, 0, 0, 0, 0, None),
    ("SAMPLE-3-WRITEOFF", "PH-B302", D(2026, 11, 24), "Disposed", None, 250, 0, 0, 0, 0, None),
]
for i, x in enumerate(moves):
    put(dl, 5 + i, {c: v for c, v in zip("ABCDEFGHIJK", x) if v is not None})

packs = [
    ("SAMPLE-1-FULL", "PLACEHOLDER Shipper carton", 50, 40, 10, 25, "No"),
    ("SAMPLE-1-FULL", "PLACEHOLDER Primary pouch on resold goods", 1000, 1000, 0, 2.5, "Yes"),
    ("SAMPLE-2-PARTIAL", "PLACEHOLDER Shipper carton", 30, 20, 10, 25, "No"),
    ("SAMPLE-3-WRITEOFF", "PLACEHOLDER Shipper carton", 35, 0, 35, 25, "No"),
]
for i, x in enumerate(packs):
    put(pk, 5 + i, dict(zip("ABCDEFG", x)))

# ---------------------------------------------------------------- README
readme.column_dimensions["A"].width = 30
readme.column_dimensions["B"].width = 110
rows = [
    ("Returns Recovery Tracker", None),
    ("Status", "SAMPLE FILE. All rates, names and rows are PLACEHOLDER / SAMPLE. Do not report from it until replaced."),
    ("Scope", "Starts when returned goods arrive back at the warehouse."),
    ("Colours", "Yellow = type here. Grey = formula, do not edit (sheets are protected, no password). Red/amber = needs attention."),
    ("HOW TO USE", None),
    ("1. Settings (finance + ops lead)", "Enter SKUs, channel rules, vendors, reasons, owners, thresholds."),
    ("2. Return_Cases (logistics)", "One row per truck on arrival. Finance adds vendor recovery. Owner sets status and close date."),
    ("3. Batch_Lines (warehouse + QC)", "One row per case + batch: quantities, dates, condition. QC records decision and approver; QC decision overrides the suggestion."),
    ("4. Disposition_Log (warehouse + sales)", "One row per movement, only after it happens. Enter actual cash received."),
    ("5. Packaging_Log (warehouse)", "Packaging returned, reused, scrapped."),
    ("6. Case_PnL, Dashboard", "Read only. Choose the month in Dashboard B3."),
    ("Remove samples", "Clear the YELLOW cells of the SAMPLE rows (select them and press Delete). Do not delete whole rows."),
    ("Pasting", "Paste values only into yellow cells. Normal paste can remove dropdowns and validation."),
    ("MONEY TERMS", None),
    ("Product cost returned", "Qty returned x cost per unit (Settings). Goods are always valued at cost."),
    ("Forward / return freight", "Truck cost out to the vendor, and back."),
    ("Repacking + other cost", "Repacking labour + new material + other cost from Disposition_Log."),
    ("Handling cost", "Qty x channel handling cost per unit, for each logged movement that names a channel."),
    ("Disposal cost", "Typed amount; if blank on a Disposed row, qty x disposal cost per unit."),
    ("Cash received", "Money actually received. Unsold stock earns nothing."),
    ("Packaging reused at cost", "Qty reused x unit cost, only where 'Part of resold goods?' = No (avoids double counting)."),
    ("Vendor recovery", "Amount recovered from the vendor (penalty, credit, freight reimbursement)."),
    ("Net loss", "Product cost + forward freight + return freight + repacking/other + handling + disposal - cash - packaging reused - vendor recovery."),
    ("No-salvage loss", "Product cost + both freights + cost to dispose of every returned unit - vendor recovery."),
    ("Amount saved", "No-salvage loss - net loss."),
    ("Recovery %", "(Cash received + packaging reused) / product cost returned."),
    ("Pending", "Returned - logged units, shown separately at cost. While pending, results are PROVISIONAL: net loss counts that stock as lost, and amount saved already includes disposal cost not yet spent."),
    ("RULES", None),
    ("Suggested action", "Expired at arrival or Primary damaged = Dispose. Otherwise, among channels whose minimum shelf life % is met, the highest (selling price x expected % - handling). Outer damaged also deducts repacking cost and shows '+ repack'. No eligible channel = Dispose."),
    ("Food safety", "NEVER extend or alter expiry dates. Repacking requires a named QC approver. Expired stock may only be disposed of."),
    ("Tax", "Finance: check GST input tax credit treatment (including any reversal) for destroyed, donated, sampled or other free goods. This file does not calculate GST. Enter all values on one consistent basis (recommended: excluding GST)."),
    ("Capacity", f"{N} rows per entry sheet; 50 SKUs, 8 channels, 50 vendors, 30 reasons, 30 owners."),
]
for i, (a, b) in enumerate(rows, 1):
    readme.cell(i, 1, a).alignment = Alignment(vertical="top", wrap_text=True)
    if b is None:
        readme.cell(i, 1).font = Font(bold=True, size=14 if i == 1 else 12)
    else:
        readme.cell(i, 2, b).alignment = Alignment(wrap_text=True, vertical="top")
        readme.cell(i, 1).font = Font(bold=True)

# ---------------------------------------------------------------- protection and print setup
for ws in wb.worksheets:
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToHeight = 0
    if ws.title != "README":
        ws.protection.sheet = True
        ws.protection.autoFilter = False        # False = allowed
        ws.protection.formatColumns = False
wb.save(OUT)
print("saved", OUT)
