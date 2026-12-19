"""Builds IP Functions Test.xlsx: a full functional test for the IP Functions script.

Sheets:
  Summary         - totals
  Function Tests  - every custom function, with expected values and PASS/FAIL
  Inputs          - ranges used by the range tests
  Menu Tests      - step-by-step checks for the IPFunctions menu actions
"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import CellIsRule, FormulaRule

ERR = "(error)"

# (function, description, formula without '=', expected)
# expected: str/int/bool, ERR for "should show #ERROR!", or ('text', s) for text
# that Sheets would otherwise turn into a number.
T = lambda s: ("text", s)
CASES = [
    # IPNETWORK
    ("IPNETWORK", "network of /28", 'IPNETWORK("5.6.7.0/28")', "5.6.7.0"),
    ("IPNETWORK", "host inside /24", 'IPNETWORK("10.1.2.77/24")', "10.1.2.0"),
    ("IPNETWORK", "no mask = itself", 'IPNETWORK("1.2.3.34")', "1.2.3.34"),
    ("IPNETWORK", "/0", 'IPNETWORK("200.1.2.3/0")', "0.0.0.0"),
    ("IPNETWORK", "/32", 'IPNETWORK("200.1.2.3/32")', "200.1.2.3"),
    ("IPNETWORK", "odd mask /23", 'IPNETWORK("10.1.3.200/23")', "10.1.2.0"),
    ("IPNETWORK", "spaces trimmed", 'IPNETWORK("  10.1.2.77/24 ")', "10.1.2.0"),
    ("IPNETWORK", "invalid text", 'IPNETWORK("hello")', ERR),
    ("IPNETWORK", "octet > 255", 'IPNETWORK("10.1.256.1/24")', ERR),
    ("IPNETWORK", "mask > 32", 'IPNETWORK("10.1.2.1/33")', ERR),
    ("IPNETWORK", "blank", 'IPNETWORK("")', ERR),
    # IPBROADCAST
    ("IPBROADCAST", "/28", 'IPBROADCAST("5.6.7.0/28")', "5.6.7.15"),
    ("IPBROADCAST", "/24 from host", 'IPBROADCAST("10.1.2.77/24")', "10.1.2.255"),
    ("IPBROADCAST", "/0", 'IPBROADCAST("1.2.3.4/0")', "255.255.255.255"),
    ("IPBROADCAST", "/32", 'IPBROADCAST("1.2.3.4/32")', "1.2.3.4"),
    ("IPBROADCAST", "/31", 'IPBROADCAST("1.2.3.4/31")', "1.2.3.5"),
    # IPNEXTNET
    ("IPNEXTNET", "/28", 'IPNEXTNET("5.6.7.0/28")', "5.6.7.16/28"),
    ("IPNEXTNET", "carry into 3rd octet", 'IPNEXTNET("10.0.255.0/24")', "10.1.0.0/24"),
    ("IPNEXTNET", "from a host address", 'IPNEXTNET("10.1.2.77/24")', "10.1.3.0/24"),
    ("IPNEXTNET", "no mask", 'IPNEXTNET("1.2.3.4")', ERR),
    ("IPNEXTNET", "past the end", 'IPNEXTNET("255.255.255.0/24")', ERR),
    # IPISIN
    ("IPISIN", "host in subnet", 'IPISIN("5.6.7.9","5.6.7.0/28")', True),
    ("IPISIN", "host outside", 'IPISIN("5.6.7.19","5.6.7.0/28")', False),
    ("IPISIN", "first address", 'IPISIN("5.6.7.0","5.6.7.0/28")', True),
    ("IPISIN", "broadcast address", 'IPISIN("5.6.7.15","5.6.7.0/28")', True),
    ("IPISIN", "subnet in bigger", 'IPISIN("10.1.2.0/24","10.1.0.0/16")', True),
    ("IPISIN", "bigger not in smaller", 'IPISIN("10.1.0.0/16","10.1.2.0/24")', False),
    ("IPISIN", "anything in /0", 'IPISIN("8.8.8.8","0.0.0.0/0")', True),
    ("IPISIN", "invalid", 'IPISIN("x","10.0.0.0/8")', ERR),
    # IPMASKLEN
    ("IPMASKLEN", "/28", 'IPMASKLEN("5.6.7.0/28")', 28),
    ("IPMASKLEN", "no mask = 32", 'IPMASKLEN("1.2.3.34")', 32),
    ("IPMASKLEN", "/0", 'IPMASKLEN("1.2.3.4/0")', 0),
    ("IPMASKLEN", "invalid", 'IPMASKLEN("1.2.3")', ERR),
    # IPMASK
    ("IPMASK", "/28", 'IPMASK("5.6.7.0/28")', "255.255.255.240"),
    ("IPMASK", "/24", 'IPMASK("10.0.0.0/24")', "255.255.255.0"),
    ("IPMASK", "/0", 'IPMASK("1.1.1.1/0")', "0.0.0.0"),
    ("IPMASK", "no mask", 'IPMASK("1.1.1.1")', "255.255.255.255"),
    ("IPMASK", "/1", 'IPMASK("1.1.1.1/1")', "128.0.0.0"),
    ("IPMASK", "/17", 'IPMASK("1.1.1.1/17")', "255.255.128.0"),
    # IPMASKWILD
    ("IPMASKWILD", "/28", 'IPMASKWILD("5.6.7.0/28")', "0.0.0.15"),
    ("IPMASKWILD", "/16", 'IPMASKWILD("10.0.0.0/16")', "0.0.255.255"),
    ("IPMASKWILD", "/0", 'IPMASKWILD("1.1.1.1/0")', "255.255.255.255"),
    ("IPMASKWILD", "/32", 'IPMASKWILD("1.1.1.1")', "0.0.0.0"),
    # IPHOSTS
    ("IPHOSTS", "/28", 'IPHOSTS("5.6.7.0/28")', 14),
    ("IPHOSTS", "/24", 'IPHOSTS("10.0.0.0/24")', 254),
    ("IPHOSTS", "/30", 'IPHOSTS("10.0.0.0/30")', 2),
    ("IPHOSTS", "/31 (point-to-point)", 'IPHOSTS("10.0.0.0/31")', 2),
    ("IPHOSTS", "/32 (single host)", 'IPHOSTS("10.0.0.1")', 1),
    ("IPHOSTS", "/0", 'IPHOSTS("0.0.0.0/0")', 4294967294),
    # IPADD
    ("IPADD", "add 2", 'IPADD("5.6.7.0/28",2)', "5.6.7.2"),
    ("IPADD", "default adds 1", 'IPADD("5.6.7.0/28")', "5.6.7.1"),
    ("IPADD", "add 0", 'IPADD("5.6.7.0/28",0)', "5.6.7.0"),
    ("IPADD", "subtract", 'IPADD("10.1.0.0",-1)', "10.0.255.255"),
    ("IPADD", "carry", 'IPADD("10.0.0.255",1)', "10.0.1.0"),
    ("IPADD", "big jump", 'IPADD("10.0.0.0",65536)', "10.1.0.0"),
    ("IPADD", "overflow", 'IPADD("255.255.255.255",1)', ERR),
    ("IPADD", "below zero", 'IPADD("0.0.0.0",-1)', ERR),
    ("IPADD", "fraction", 'IPADD("1.1.1.1",1.5)', ERR),
    # IPOCTET
    ("IPOCTET", "octet 3", 'IPOCTET("5.6.7.0/27",3)', 7),
    ("IPOCTET", "octet 1", 'IPOCTET("192.168.7.200",1)', 192),
    ("IPOCTET", "octet 4", 'IPOCTET("192.168.7.200",4)', 200),
    ("IPOCTET", "all four (joined)", 'JOIN(".",IPOCTET("192.168.7.200"))', "192.168.7.200"),
    ("IPOCTET", "all four = 4 cells", 'COLUMNS(IPOCTET("192.168.7.200"))', 4),
    ("IPOCTET", "octet 5", 'IPOCTET("1.2.3.4",5)', ERR),
    ("IPOCTET", "octet 0", 'IPOCTET("1.2.3.4",0)', ERR),
    # IPADDR
    ("IPADDR", "strip mask", 'IPADDR("5.6.7.9/28")', "5.6.7.9"),
    ("IPADDR", "no mask", 'IPADDR("5.6.7.9")', "5.6.7.9"),
    ("IPADDR", "invalid", 'IPADDR("5.6.7")', ERR),
    # IPVALID
    ("IPVALID", "with mask", 'IPVALID("5.6.7.8/27")', True),
    ("IPVALID", "without mask", 'IPVALID("5.6.7.8")', True),
    ("IPVALID", "0.0.0.0/0", 'IPVALID("0.0.0.0/0")', True),
    ("IPVALID", "octet 256", 'IPVALID("256.1.1.1")', False),
    ("IPVALID", "three octets", 'IPVALID("1.2.3")', False),
    ("IPVALID", "leading zero", 'IPVALID("01.2.3.4")', False),
    ("IPVALID", "mask 33", 'IPVALID("1.2.3.4/33")', False),
    ("IPVALID", "mask leading zero", 'IPVALID("1.2.3.4/08")', False),
    ("IPVALID", "text", 'IPVALID("router")', False),
    ("IPVALID", "blank", 'IPVALID("")', False),
    ("IPVALID", "number", "IPVALID(12345)", False),
    # IPFILL
    ("IPFILL", "/30 lists 4", 'JOIN(",",IPFILL("5.6.7.0/30"))', "5.6.7.0,5.6.7.1,5.6.7.2,5.6.7.3"),
    ("IPFILL", "/28 row count", 'ROWS(IPFILL("5.6.7.0/28"))', 16),
    ("IPFILL", "/28 last row", 'INDEX(IPFILL("5.6.7.0/28"),16,1)', "5.6.7.15"),
    ("IPFILL", "starts mid-subnet", 'JOIN(",",IPFILL("5.6.7.13/28"))', "5.6.7.13,5.6.7.14,5.6.7.15"),
    ("IPFILL", "/32 is one row", 'JOIN(",",IPFILL("9.9.9.9"))', "9.9.9.9"),
    ("IPFILL", "/16 = 65536 rows", 'ROWS(IPFILL("10.0.0.0/16"))', 65536),
    ("IPFILL", "/15 too big", 'IPFILL("10.0.0.0/15")', ERR),
    # Conversions
    ("IPDD2DEC", "5.6.7.0 (mask ignored)", 'IPDD2DEC("5.6.7.0/27")', 84281088),
    ("IPDD2DEC", "max", 'IPDD2DEC("255.255.255.255")', 4294967295),
    ("IPDD2DEC", "zero", 'IPDD2DEC("0.0.0.0")', 0),
    ("IPDEC2DD", "84281088", "IPDEC2DD(84281088)", "5.6.7.0"),
    ("IPDEC2DD", "max", "IPDEC2DD(4294967295)", "255.255.255.255"),
    ("IPDEC2DD", "zero", "IPDEC2DD(0)", "0.0.0.0"),
    ("IPDEC2DD", "too big", "IPDEC2DD(4294967296)", ERR),
    ("IPDEC2DD", "negative", "IPDEC2DD(-1)", ERR),
    ("IPDD2HEX", "5.6.7.0", 'IPDD2HEX("5.6.7.0")', T("05060700")),
    ("IPDD2HEX", "max", 'IPDD2HEX("255.255.255.255")', "ffffffff"),
    ("IPDD2BIN", "5.6.7.0", 'IPDD2BIN("5.6.7.0")', T("00000101000001100000011100000000")),
    ("IPDD2BIN", "length is 32", 'LEN(IPDD2BIN("0.0.0.1"))', 32),
    ("IPBIN2DD", "32 bits", 'IPBIN2DD("00000101000001100000011100000000")', "5.6.7.0"),
    ("IPBIN2DD", "short padded", 'IPBIN2DD("101")', "0.0.0.5"),
    ("IPBIN2DD", "long uses last 32", 'IPBIN2DD("1100000101000001100000011100000000")', "5.6.7.0"),
    ("IPBIN2DD", "not binary", 'IPBIN2DD("1012")', ERR),
    ("Round trip", "DEC2DD(DD2DEC(x))", 'IPDEC2DD(IPDD2DEC("172.16.254.1"))', "172.16.254.1"),
    ("Round trip", "BIN2DD(DD2BIN(x))", 'IPBIN2DD(IPDD2BIN("172.16.254.1"))', "172.16.254.1"),
    # Range input (Inputs!A2:A6 = 10.1.2.77/24, blank, bad, 5.6.7.9/28, 192.168.1.1)
    ("Range", "IPNETWORK keeps shape", "ROWS(IPNETWORK(Inputs!A2:A6))", 5),
    ("Range", "IPNETWORK row 1", "INDEX(IPNETWORK(Inputs!A2:A6),1,1)", "10.1.2.0"),
    ("Range", "blank stays blank", 'IF(INDEX(IPNETWORK(Inputs!A2:A6),2,1)="","blank","not blank")', "blank"),
    ("Range", "bad cell shows message", "INDEX(IPNETWORK(Inputs!A2:A6),3,1)", "ERROR: Invalid IP: bad"),
    ("Range", "IPNETWORK row 4", "INDEX(IPNETWORK(Inputs!A2:A6),4,1)", "5.6.7.0"),
    ("Range", "IPVALID per cell", 'JOIN(",",IPVALID(Inputs!A2:A6))', "TRUE,,FALSE,TRUE,TRUE"),
    ("Range", "IPADD by one number", "INDEX(IPADD(Inputs!A2:A6,10),5,1)", "192.168.1.11"),
    ("Range", "IPADD paired ranges", "INDEX(IPADD(Inputs!A2:A6,Inputs!B2:B6),4,1)", "5.6.7.12"),
    ("Range", "IPISIN range vs subnet", 'JOIN(",",IPISIN(Inputs!C2:C4,"10.0.0.0/8"))', "TRUE,FALSE,TRUE"),
    ("Range", "IPOCTET range", 'JOIN(",",IPOCTET(Inputs!C2:C4,2))', "1,168,255"),
    ("Range", "IPMASKLEN range", "SUM(IPMASKLEN(Inputs!C2:C4))", 72),
    ("Range", "across a row", 'JOIN(",",IPNETWORK(Inputs!E2:G2))', "10.0.0.0,172.16.0.0,192.168.0.0"),
]

HEAD_FILL = PatternFill("solid", fgColor="A4C2F4")
TITLE = Font(bold=True, size=14)
BOLD = Font(bold=True)
GREEN = PatternFill("solid", fgColor="B7E1CD")
RED = PatternFill("solid", fgColor="F4C7C3")
YELLOW = PatternFill("solid", fgColor="FFF2CC")
GREY = Font(italic=True, color="666666")


def header(ws, row, labels):
    for i, label in enumerate(labels, start=1):
        c = ws.cell(row=row, column=i, value=label)
        c.font = BOLD
        c.fill = HEAD_FILL


wb = Workbook()

# ---------------- Summary ----------------
summary = wb.active
summary.title = "Summary"

# ---------------- Function Tests ----------------
ft = wb.create_sheet("Function Tests")
ft["A1"] = "IP Functions: custom function tests"
ft["A1"].font = TITLE
ft["A2"] = 'Each row runs one formula. "Expected (error)" means the cell should show #ERROR!.'
ft["A2"].font = GREY
header(ft, 4, ["#", "Function", "Test", "Formula", "Actual", "Expected", "Result"])
first = 5
for i, (fn, desc, formula, expected) in enumerate(CASES):
    r = first + i
    ft.cell(row=r, column=1, value=i + 1)
    ft.cell(row=r, column=2, value=fn)
    ft.cell(row=r, column=3, value=desc)
    ft.cell(row=r, column=4, value=f"=IFERROR(FORMULATEXT(E{r}),\"\")")
    ft.cell(row=r, column=5, value="=" + formula)
    if isinstance(expected, tuple):
        ft.cell(row=r, column=6, value=f'="{expected[1]}"')
    elif isinstance(expected, bool):
        ft.cell(row=r, column=6, value="TRUE" if expected else "FALSE")
    else:
        ft.cell(row=r, column=6, value=expected)
    ft.cell(
        row=r,
        column=7,
        value=(
            f'=IF(F{r}="{ERR}",IF(ISERROR(E{r}),"PASS","FAIL"),'
            f'IF(ISERROR(E{r}),"FAIL",IF(TO_TEXT(E{r})=TO_TEXT(F{r}),"PASS","FAIL")))'
        ),
    )
last = first + len(CASES) - 1
ft.conditional_formatting.add(f"G{first}:G{last}", CellIsRule(operator="equal", formula=['"PASS"'], fill=GREEN))
ft.conditional_formatting.add(f"G{first}:G{last}", CellIsRule(operator="equal", formula=['"FAIL"'], fill=RED))
for col, w in zip("ABCDEFG", [5, 14, 26, 52, 34, 34, 9]):
    ft.column_dimensions[col].width = w
ft.freeze_panes = "A5"

# ---------------- Inputs ----------------
inp = wb.create_sheet("Inputs")
inp["A1"], inp["B1"], inp["C1"] = "Addresses", "Add", "Mixed masks"
inp["E1"] = "A row of addresses"
for c in ("A1", "B1", "C1", "E1"):
    inp[c].font = BOLD
    inp[c].fill = HEAD_FILL
for r, (a, b) in enumerate(
    [("10.1.2.77/24", 1), (None, 2), ("bad", 3), ("5.6.7.9/28", 3), ("192.168.1.1", 5)], start=2
):
    if a is not None:
        inp.cell(row=r, column=1, value=a)
    inp.cell(row=r, column=2, value=b)
for r, v in enumerate(["10.1.2.3/24", "192.168.0.0/16", "10.255.0.0/32"], start=2):
    inp.cell(row=r, column=3, value=v)
for c, v in zip("EFG", ["10.0.0.9/8", "172.16.5.5/12", "192.168.3.3/16"]):
    inp[f"{c}2"] = v
inp["A8"] = "Used by the Range tests on the Function Tests sheet. Don't edit."
inp["A8"].font = GREY
for col, w in zip("ABCDEFG", [16, 6, 16, 3, 16, 16, 16]):
    inp.column_dimensions[col].width = w

# ---------------- Menu Tests ----------------
mt = wb.create_sheet("Menu Tests")
mt.column_dimensions["A"].width = 18
mt.column_dimensions["B"].width = 10
for col in "CDEF":
    mt.column_dimensions[col].width = 16
mt.column_dimensions["G"].width = 3
mt.column_dimensions["H"].width = 16
mt.column_dimensions["I"].width = 60

mt["A1"] = "IP Functions: menu tests"
mt["A1"].font = TITLE
mt["A2"] = ("Do each step in the yellow cells, using the IPFunctions menu. The Check cell turns PASS when it worked. "
            "The first menu use asks you to authorize the script.")
mt["A2"].font = GREY

checks = []


def section(row, title, steps):
    mt.cell(row=row, column=1, value=title).font = Font(bold=True, size=12)
    mt.cell(row=row, column=9, value=steps).alignment = Alignment(wrap_text=True, vertical="top")
    mt.cell(row=row, column=8, value="Check").font = BOLD


def check(row, formula):
    c = mt.cell(row=row + 1, column=8, value=formula)
    c.font = BOLD
    checks.append(f"H{row + 1}")


# 1. Subnet Fill down a column
r = 4
section(r, "1. Subnet Fill (column)", "Select A6:A10, then IPFunctions > Subnet Fill.")
mt.cell(row=r + 1, column=1, value="Start here").font = BOLD
mt.cell(row=r + 1, column=3, value="Expected").font = BOLD
mt["A6"] = "10.0.0.0/24"
exp = ["10.0.0.0/24", "10.0.1.0/24", "10.0.2.0/24", "10.0.3.0/24", "10.0.4.0/24"]
for i, v in enumerate(exp):
    mt.cell(row=6 + i, column=1).fill = YELLOW
    mt.cell(row=6 + i, column=3, value=v)
check(r, '=IF(AND(ARRAYFORMULA(A6:A10=C6:C10)),"PASS","not yet")')

# 2. Subnet Fill across a row
r = 13
section(r, "2. Subnet Fill (row)", "Select A14:E14, then IPFunctions > Subnet Fill.")
mt["A14"] = "172.16.0.0/30"
exp = ["172.16.0.0/30", "172.16.0.4/30", "172.16.0.8/30", "172.16.0.12/30", "172.16.0.16/30"]
for i, v in enumerate(exp):
    mt.cell(row=14, column=1 + i).fill = YELLOW
    mt.cell(row=15, column=1 + i, value=v)
mt["F15"] = "<- expected"
mt["F15"].font = GREY
check(r, '=IF(AND(ARRAYFORMULA(A14:E14=A15:E15)),"PASS","not yet")')

# 3. IP Sort
r = 18
section(r, "3. IP Sort", "Select A20:B26 (both columns), then IPFunctions > IP Sort. "
        "Rows sort by the address in column A; masks are kept; the blank row goes last.")
mt["A19"], mt["B19"], mt["D19"], mt["E19"] = "Address", "Label", "Expected", "Label"
for c in ("A19", "B19", "D19", "E19"):
    mt[c].font = BOLD
data = [("10.0.0.10", "a"), ("10.0.0.0/24", "b"), ("9.255.255.255", "c"), ("10.0.0.0/16", "d"),
        ("192.168.1.1", "e"), (None, "blank"), ("10.0.0.2", "f")]
exp = [("9.255.255.255", "c"), ("10.0.0.0/16", "d"), ("10.0.0.0/24", "b"), ("10.0.0.2", "f"),
       ("10.0.0.10", "a"), ("192.168.1.1", "e"), (None, "blank")]
for i, ((a, b), (ea, eb)) in enumerate(zip(data, exp)):
    row = 20 + i
    if a:
        mt.cell(row=row, column=1, value=a)
    mt.cell(row=row, column=2, value=b)
    mt.cell(row=row, column=1).fill = YELLOW
    mt.cell(row=row, column=2).fill = YELLOW
    if ea:
        mt.cell(row=row, column=4, value=ea)
    mt.cell(row=row, column=5, value=eb)
check(r, '=IF(AND(ARRAYFORMULA(A20:A26&"|"&B20:B26=D20:D26&"|"&E20:E26)),"PASS","not yet")')

# 4. IP Sort with a bad value (should refuse)
r = 29
section(r, "4. IP Sort refuses bad data", "Select A30:A32, then IPFunctions > IP Sort. "
        "Expect a message naming 'not-an-ip', and nothing changes.")
for i, v in enumerate(["10.0.0.9", "not-an-ip", "10.0.0.1"]):
    mt.cell(row=30 + i, column=1, value=v).fill = YELLOW
check(r, '=IF(AND(A30="10.0.0.9",A31="not-an-ip",A32="10.0.0.1"),"PASS (if you saw the message)","CHANGED: FAIL")')

# 5. IP Fill
r = 35
section(r, "5. IP Fill", "Select only A36, then IPFunctions > IP Fill. The addresses fill in below it.")
mt["A36"] = "5.6.7.0/29"
mt["A36"].fill = YELLOW
mt["C35"] = "Expected"
mt["C35"].font = BOLD
for i in range(7):
    mt.cell(row=37 + i, column=1).fill = YELLOW
    mt.cell(row=37 + i, column=3, value=f"5.6.7.{i + 1}")
check(r, '=IF(AND(ARRAYFORMULA(A37:A43=C37:C43)),"PASS","not yet")')

# 6. IP Fill asks before overwriting
r = 46
section(r, "6. IP Fill asks first", "Select only A47, then IPFunctions > IP Fill. A48 has text, so it should ask "
        "before overwriting. Click Cancel: nothing changes. Then repeat and click OK.")
mt["A47"] = "9.9.9.0/30"
mt["A48"] = "keep me?"
for i in range(3):
    mt.cell(row=48 + i, column=1).fill = YELLOW
mt["C47"] = "After OK:"
for i, v in enumerate(["9.9.9.1", "9.9.9.2", "9.9.9.3"]):
    mt.cell(row=48 + i, column=3, value=v)
check(r, '=IF(AND(ARRAYFORMULA(A48:A50=C48:C50)),"PASS",IF(A48="keep me?","not yet (Cancel should leave A48 alone)","FAIL"))')

# 7. To Lower
r = 53
section(r, "7. To Lower", "Select A54:A58, then IPFunctions > To Lower. Text becomes lower case; the number, "
        "the formula and the date are left alone.")
mt["A54"] = "HeLLo WORLD"
mt["A55"] = 0
mt["A56"] = '=UPPER("keep")'
mt["A57"] = "Router-01.EXAMPLE.com"
mt["A58"] = "=DATE(2026,12,18)"
for i in range(5):
    mt.cell(row=54 + i, column=1).fill = YELLOW
for i, v in enumerate(["hello world", "0", "KEEP (still a formula)", "router-01.example.com", "a date"]):
    mt.cell(row=54 + i, column=3, value=v).font = GREY
check(r, '=IF(AND(EXACT(A54,"hello world"),A55=0,ISNUMBER(A55),ISFORMULA(A56),EXACT(A56,"KEEP"),'
         'EXACT(A57,"router-01.example.com"),ISFORMULA(A58)),"PASS","not yet")')

# 8. Remove Formulas
r = 61
section(r, "8. Remove Formulas", "Select A62:B62, then IPFunctions > Remove Formulas. The values stay; the formulas go.")
mt["A62"] = "=1+1"
mt["B62"] = '=IPNETWORK("10.9.8.7/16")'
mt["A62"].fill = YELLOW
mt["B62"].fill = YELLOW
check(r, '=IF(AND(A62=2,NOT(ISFORMULA(A62)),B62="10.9.0.0",NOT(ISFORMULA(B62))),"PASS","not yet")')

# 9. Help and error messages (manual)
r = 65
section(r, "9. Help and messages", "a) IPFunctions > IPFunctions Help: a dialog opens with a link; the link opens the help doc. "
        "b) Select only A66 and run Subnet Fill: a message asks you to select a range. "
        "c) Select A67:A68 and run Subnet Fill: a message says it needs a /mask.")
mt["A66"] = "10.0.0.0/24"
mt["A67"] = "10.0.0.1"
for a in ("A66", "A67", "A68"):
    mt[a].fill = YELLOW
mt["H66"] = "manual"
mt["H66"].font = GREY

for cell in checks:
    mt.conditional_formatting.add(cell, FormulaRule(formula=[f'LEFT({cell},4)="PASS"'], fill=GREEN))
    mt.conditional_formatting.add(cell, FormulaRule(formula=[f'ISNUMBER(SEARCH("FAIL",{cell}))'], fill=RED))

# ---------------- Summary content ----------------
summary["A1"] = "IP Functions: functional test"
summary["A1"].font = TITLE
summary["A3"] = "Custom function tests"
summary["A4"] = "Passed"
summary["B4"] = f"=COUNTIF('Function Tests'!G{first}:G{last},\"PASS\")"
summary["A5"] = "Failed"
summary["B5"] = f"=COUNTIF('Function Tests'!G{first}:G{last},\"FAIL\")"
summary["A6"] = "Total"
summary["B6"] = len(CASES)
summary["A7"] = "Status"
summary["B7"] = '=IF(B4=B6,"ALL PASS",IF(B4+B5<B6,"still calculating…","FAILURES: see Function Tests"))'
summary["A9"] = "Menu tests"
summary["A10"] = "Passed"
summary["B10"] = "=" + "+".join(f"--(LEFT('Menu Tests'!{c},4)=\"PASS\")" for c in checks)
summary["A11"] = "Total (automatic checks)"
summary["B11"] = len(checks)
summary["A12"] = "Manual"
summary["B12"] = "Help dialog and messages (Menu Tests, section 9)"
for c in ("A3", "A9"):
    summary[c].font = Font(bold=True, size=12)
for c in ("A7", "B7"):
    summary[c].font = BOLD
summary.conditional_formatting.add("B7", CellIsRule(operator="equal", formula=['"ALL PASS"'], fill=GREEN))
summary.conditional_formatting.add("B7", FormulaRule(formula=['LEFT(B7,8)="FAILURES"'], fill=RED))
summary.column_dimensions["A"].width = 26
summary.column_dimensions["B"].width = 34

wb.save("IP Functions Test.xlsx")
print(f"{len(CASES)} function tests, {len(checks)} menu checks")
