"""Check that a workbook is ready to hand to the IPC team.

Runs every check in docs/build.md (steps 1-5, 7 and 8) against the file
itself, plus the data guard from check_no_data.py. Read-only: it never saves.

    python tools/check_share_ready.py workbook/mdro-dashboard.xlsx

Prints FAIL (must fix before sharing) and WARN (should fix) lines, then a
summary. Exit status 1 if anything FAILs.
"""

import datetime as dt
import html
import re
import sys
import warnings
import zipfile
from types import SimpleNamespace

import openpyxl
from openpyxl.worksheet.cell_range import MultiCellRange

from check_no_data import problems as data_problems

MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
          "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
PREV_DEC = "Prev Dec"
DATA_HEADERS = ["name", "id", "date_admit", "date_specimen", "diagnosis",
                "date_report", "ward", "source", "organism", "status",
                "year", "month", "organism_group"]
GROUPS = ["ACINETOBACTER", "CRE", "MRSA", "KLEBSIELLA", "E.COLI",
          "PSEUDOMONAS", "VRE"]
PREV_ROWS = [8, 58, 108, 158, 208, 258, 308]  # Prevalence inpatients rows
LAST_ROW = 5000

fails, warns = [], []


def fail(msg):
    fails.append(msg)


def warn(msg):
    warns.append(msg)


def formula(cell):
    """Formula text of a cell, upper-cased, without Excel's future-function
    prefixes, or "" if the cell holds no formula."""
    v = cell.value
    if hasattr(v, "text"):
        v = v.text
    if not isinstance(v, str) or not v.startswith("="):
        return ""
    return re.sub(r"_xl(fn|ws|pm)\.", "", v).upper().replace(" ", "")


def month_sheet(m):
    return m


def sheet_xml(z, sheet):
    """XML of a worksheet, read from the .xlsx zip, or "" if there is no
    such sheet."""
    wbx = z.read("xl/workbook.xml").decode("utf-8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    m = re.search(rf'<sheet [^>]*name="{re.escape(sheet)}"[^>]*r:id="([^"]+)"', wbx)
    if not m:
        return ""
    t = re.search(rf'<Relationship [^>]*Id="{m.group(1)}"[^>]*Target="([^"]+)"', rels) \
        or re.search(rf'<Relationship [^>]*Target="([^"]+)"[^>]*Id="{m.group(1)}"', rels)
    target = t.group(1).lstrip("/")
    return z.read(target if target.startswith("xl/") else "xl/" + target).decode("utf-8")


def ext_validations(path, sheet):
    """Data validations Excel stores in the x14 extension block (any list or
    rule that refers to another sheet). openpyxl drops these on load."""
    with zipfile.ZipFile(path) as z:
        xml = sheet_xml(z, sheet)
    out = []
    for block in re.findall(r"<x14:dataValidation\b(.*?)</x14:dataValidation>", xml, re.S):
        kind = re.search(r'type="([^"]+)"', block)
        style = re.search(r'errorStyle="([^"]+)"', block)
        f1 = re.search(r"<x14:formula1><xm:f>(.*?)</xm:f>", block, re.S)
        sq = re.search(r"<xm:sqref>(.*?)</xm:sqref>", block)
        if sq:
            out.append(SimpleNamespace(
                type=kind.group(1) if kind else None,
                errorStyle=style.group(1) if style else None,
                # A spill reference A1# is stored as _xlfn.ANCHORARRAY(A1).
                formula1=re.sub(r"_xlfn\.ANCHORARRAY\(([^)]+)\)", r"\1#",
                                html.unescape(f1.group(1))) if f1 else "",
                sqref=MultiCellRange(sq.group(1))))
    return out


def check_data_mdr(wb, path):
    if "Isolates" not in wb.sheetnames:
        return fail("sheet Isolates is missing")
    dn = wb.defined_names.get("data")
    if dn is None or dn.attr_text.replace("$", "").replace("'", "").upper() != f"ISOLATES!A2:M{LAST_ROW}":
        fail(f"name 'data' is {dn.attr_text if dn else None}, expected "
             f"Isolates!$A$2:$M${LAST_ROW}")
    ws = wb["Isolates"]

    got = [ws.cell(1, i).value for i in range(1, 14)]
    if got != DATA_HEADERS:
        fail(f"Isolates headers A1:M1 are {got}, expected {DATA_HEADERS}")

    for col, must in (("K", "YEAR("), ("L", "MONTH("), ("M", "XLOOKUP(")):
        for row in (2, LAST_ROW):
            if must not in formula(ws[f"{col}{row}"]):
                fail(f"Isolates!{col}{row} lacks the helper formula ({must}...); "
                     f"fill step 2 down to row {LAST_ROW}")
    if "BADDATE" not in formula(ws["K2"]):  # formula() drops spaces
        fail("Isolates!K2 does not flag text dates as BAD DATE (step 2)")
    if "UNMAPPED" not in formula(ws["M2"]):
        fail("Isolates!M2 does not flag unknown organisms as UNMAPPED (step 2)")

    dvs = list(ws.data_validations.dataValidation) + ext_validations(path, "Isolates")

    def rule_for(cell):
        return next((dv for dv in dvs if cell in dv.sqref), None)

    # Ward, source and organism lists grow from the data and allow new values
    # after a warning; status is a fixed MOH list.
    for col, src, style in (("G", "LISTS!$I$2#", "warning"),
                            ("H", "LISTS!$G$2#", "warning"),
                            ("I", "LISTS!$H$2#", "warning"),
                            ("J", "LISTS!$D", "stop")):
        for row in (2, LAST_ROW):
            dv = rule_for(f"{col}{row}")
            if dv is None or dv.type != "list" or src not in (dv.formula1 or "").upper():
                fail(f"Isolates!{col}{row} has no drop-down from {src.lower()} (step 1)")
                break
            if (dv.errorStyle or "stop") != style:
                fail(f"Isolates!{col}{row} drop-down alert is {dv.errorStyle or 'stop'}, "
                     f"expected {style}")
                break
    for cell, kind in (("D2", "date"), (f"D{LAST_ROW}", "date"),
                       ("F2", "custom"), (f"F{LAST_ROW}", "custom")):
        dv = rule_for(cell)
        if dv is None or dv.type != kind:
            fail(f"Isolates!{cell} has no {kind} validation (step 1)")

    if ws.freeze_panes != "A2":
        warn(f"Isolates is frozen at {ws.freeze_panes}; freeze at A2 so the "
             "header stays visible")
    # Colour rules: red blank required field, yellow double entry, grey other
    # year. The grey one refers to notes, so Excel stores it in the x14 block.
    with zipfile.ZipFile(path) as z:
        xml = sheet_xml(z, "Isolates")
    rules = [html.unescape(f) for f in re.findall(r"<(?:xm:f|formula)>(.*?)</(?:xm:f|formula)>", xml)]
    for must, what in (('COUNTA($A2:$J2)>0', "blank required field (red)"),
                       ("COUNTIFS($B$2:$B$", "double entry (yellow)"),
                       ("YEAR($D2)<>Notes!$A$6", "date outside the year (grey)")):
        if not any(must in r for r in rules):
            warn(f"Isolates has no colour rule for {what} (step 2.3)")
    # K:M stay visible so IPC can filter them for BAD DATE / UNMAPPED, but
    # must be locked on a protected sheet so nobody types over the formulas.
    if not ws.protection.sheet or ws["K2"].protection.locked is False:
        warn("Isolates helper columns K:M can be typed over; protect the sheet "
             "with only A:J unlocked")
    elif not ws.protection.autoFilter is False:
        warn("Isolates protection does not allow filtering, which Start here "
             "relies on")


def check_lists(wb):
    if "Lists" not in wb.sheetnames:
        return fail("sheet lists is missing (step 1)")
    ws = wb["Lists"]
    groups = {ws.cell(r, 3).value for r in range(2, ws.max_row + 1)} - {None}
    missing = set(GROUPS) - groups
    if missing:
        fail(f"lists column C maps no organism to {sorted(missing)}")
    for cell, what in (("G2", "source"), ("H2", "organism"), ("I2", "ward")):
        if "UNIQUE(" not in formula(ws[cell]):
            fail(f"Lists!{cell} has no growing {what} option list")
    if "UNMAPPED" not in formula(ws["K2"]):
        fail("Lists!K2 does not list organisms still to be mapped")
    if not any("C2" in dv.sqref and dv.type == "list"
               for dv in ws.data_validations.dataValidation):
        fail("Lists!C2 has no drop-down of organism groups")
    if ws.sheet_state != "visible":
        warn("Lists sheet is hidden; hospitals need it to map new organisms")
    if ws.protection.sheet and any(ws[c].protection.locked is not False
                                   for c in ("A2", "B2", "C2", "E2", "B200", "C200")):
        fail("lists is protected but the starter lists / organism map (A:C, E) "
             "are locked, so a hospital cannot add its own")


def check_month_sheets(wb):
    prev = (PREV_DEC, "W")
    for m in MONTHS:
        name = month_sheet(m)
        if name not in wb.sheetnames:
            fail(f"sheet {name} is missing")
            prev = (name, "X")
            continue
        ws = wb[name]
        c6 = formula(ws["C6"])
        if "K:K" in c6 or "L:L" in c6:
            fail(f"{name}!C6 FILTER reads whole columns, which makes every "
                 "entry recalculate slowly; bound it to the data rows")
        if not c6.startswith("=FILTER(") or not c6.endswith(',"")'):
            fail(f"{name}!C6 FILTER has no \"\" fallback, so an empty month "
                 "shows #CALC! (step 3)")
        for row in (6, 155):
            f = formula(ws[f"X{row}"])
            if "SUBSTITUTE(" not in f:
                fail(f"{name}!X{row} is not the cleaned key formula (step 3)")
                break
            if "NOTES!$G$6" not in f:
                fail(f"{name}!X{row} key ignores the counting method in Notes!G6")
                break
        ref = f"'{prev[0]}'!${prev[1]}$6:${prev[1]}$155".upper()
        for row in range(7, 14):
            f = formula(ws[f"V{row}"])
            if "LET(" not in f:
                fail(f"{name}!V{row} is still the old incidence formula (step 3)")
                break
            if re.sub("[' ]", "", ref) not in f.replace("'", ""):  # formula() drops spaces; Excel drops unneeded quotes
                fail(f"{name}!V{row} compares with the wrong month; prev should "
                     f"be {ref.lower()}")
                break
        got = [ws[f"R{r}"].value for r in range(7, 14)]
        if got != GROUPS:
            fail(f"{name}!R7:R13 are {got}, expected {GROUPS}")
        prev = (name, "X")

    if PREV_DEC in wb.sheetnames:
        ws = wb[PREV_DEC]
        if "SUBSTITUTE(" not in formula(ws["W6"]):
            fail(f"{PREV_DEC}!W6 is not the cleaned key formula (step 3)")
        if "=FILTER(" in formula(ws["C6"]) and not formula(ws["C6"]).endswith(',"")'):
            fail(f"{PREV_DEC}!C6 FILTER has no \"\" fallback (step 3)")
        if str(ws["B3"].value).strip().lower() == "january":
            warn(f"{PREV_DEC}!B3 says January; it holds the previous December")
    else:
        fail(f"sheet {PREV_DEC} is missing")


def check_charts(wb):
    if "Prevalence" in wb.sheetnames:
        ws = wb["Prevalence"]
        for r in PREV_ROWS:
            for col in "CDEFGHIJKLMN":
                f = formula(ws[f"{col}{r}"])
                if "VLOOKUP(" not in f or "TRUE" in f or "FALSE" not in f:
                    fail(f"Prevalence!{col}{r} inpatients lookup is not an exact "
                         "match (step 4)")
                    break
            for col in "CDEFGHIJKLMN":
                if "IF(N(" not in formula(ws[f"{col}{r + 1}"]):
                    fail(f"Prevalence!{col}{r + 1} rate does not guard "
                         "against a missing inpatients figure (step 4)")
                    break
        if "MRSA" not in formula(ws["B104"]):
            fail("Prevalence!B104 title does not say MRSA (step 4)")
    else:
        fail("sheet Prevalence is missing")

    if "Incidence" in wb.sheetnames:
        ws = wb["Incidence"]
        l6 = formula(ws["L6"])
        if "BADDATE" not in l6 or "UNMAPPED" not in l6:
            fail("Incidence!L6 has no 'Rows not counted' check (step 5)")
        got = [ws.cell(5, c).value for c in range(3, 10)]
        if got != GROUPS:
            fail(f"Incidence C5:I5 are {got}, expected {GROUPS}")
        if "FILTER(" not in formula(ws["J2"]) or "$J$1" not in formula(ws["J2"]):
            warn("Incidence!J2 UPDATE is not limited to the reporting "
                 "year (step 7.3)")
        if "FILTER(" not in formula(ws["L15"]) or "UNMAPPED" not in formula(ws["L15"]):
            fail("Incidence!L15 does not list the rows not counted (step 5)")
        if isinstance(ws["J2"].value, (dt.date, dt.datetime)):
            warn("Incidence!J2 UPDATE is a typed date "
                 f"({ws['J2'].value:%Y-%m-%d}); update it before sharing or "
                 "explain it on Start here")
    else:
        fail("sheet Incidence is missing")


def check_data_tin(wb, year):
    if "Inpatients" not in wb.sheetnames:
        return fail("sheet Inpatients is missing")
    ws = wb["Inpatients"]
    have = set()
    for (c,) in ws.iter_rows(min_row=2, max_col=1):
        if isinstance(c.value, (dt.date, dt.datetime)):
            have.add((c.value.year, c.value.month, c.value.day))
    if not isinstance(year, int):
        return fail(f"Monthly report!C3 year is {year!r}, not a number")
    missing = [f"{year}-{m:02d}" for m in range(1, 13) if (year, m, 1) not in have]
    if (year - 1, 12, 1) not in have:
        missing.insert(0, f"{year - 1}-12")
    if missing:
        fail(f"Inpatients column A has no first-of-month date for {missing}; "
             "the exact-match inpatients lookup finds nothing for those months")
    pane = ws.sheet_view.pane
    if pane is None or not str(pane.state).startswith("frozen") or pane.ySplit != 1 or pane.xSplit:
        warn("Inpatients is not frozen at the header row only (A2); scroll to "
             "the top before freezing (step 7.4)")


def check_report(wb):
    if "Monthly report" not in wb.sheetnames:
        return fail("sheet report is missing (step 8)")
    ws = wb["Monthly report"]
    if not any("C4" in dv.sqref and dv.type == "list"
               for dv in ws.data_validations.dataValidation):
        fail("Monthly report!C4 has no month drop-down (step 8)")
    if ws.protection.sheet and ws["C4"].protection.locked is not False:
        fail("report is protected but C4 (the month) is locked")
    if "FILTER(" not in formula(ws["B25"]):
        fail("Monthly report!B25 does not list the month's new cases (step 8)")
    for row in range(12, 19):
        if "XLOOKUP(" not in formula(ws[f"C{row}"]):
            fail(f"Monthly report!C{row} is not this month's incidence (step 8)")
            break
    ps = ws.page_setup
    if not ws.print_area:
        warn("report has no print area (step 8)")
    if not (ws.sheet_properties.pageSetUpPr and ws.sheet_properties.pageSetUpPr.fitToPage)             or str(ps.fitToWidth or 1) != "1" or str(ps.fitToHeight or 1) != "1":
        warn("report is not set to fit one page (step 8)")
    if str(ps.paperSize) != "9":
        warn(f"report paper size is {ps.paperSize}, not A4 (step 8)")


def check_protection(wb):
    def unlocked(ws, coord):
        return ws[coord].protection.locked is False

    for name in ["Incidence", "Prevalence"] + [month_sheet(m) for m in MONTHS]:
        if name in wb.sheetnames and not wb[name].protection.sheet:
            fail(f"{name} is not protected")
    if "Monthly report" in wb.sheetnames:
        ws = wb["Monthly report"]
        if ws.protection.sheet and not unlocked(ws, "C3"):
            fail("Monthly report is protected but C3 (the year) is locked, so "
                 "IPC cannot change the year")
    if "Notes" in wb.sheetnames:
        ws = wb["Notes"]
        if formula(ws["A6"]).replace("$", "") != "='MONTHLYREPORT'!C3":  # formula() drops spaces
            fail(f"Notes!A6 is {ws['A6'].value!r}; it must be "
                 "='Monthly report'!$C$3 so the year typed on the report "
                 "reaches every sheet (step 8)")
        if ws["G6"].value not in ("By species", "By case"):
            fail(f"Notes!G6 counting method is {ws['G6'].value!r}, expected "
                 "'By species' or 'By case'")
        elif ws.protection.sheet and not unlocked(ws, "G6"):
            fail("notes is protected but G6 (counting method) is locked")
    for name, cells in (("Isolates", ["A2", "J2", f"A{LAST_ROW}", f"J{LAST_ROW}"]),
                        ("Inpatients", ["B2", "B40"])):
        if name in wb.sheetnames and wb[name].protection.sheet:
            locked = [c for c in cells if not unlocked(wb[name], c)]
            if locked:
                fail(f"{name} is protected and {locked} are locked; IPC cannot "
                     "enter data")
    if not (wb.security and wb.security.lockStructure):
        warn("workbook structure is not protected; sheets can be renamed or "
             "deleted, which breaks the formulas")


def check_start_here(wb):
    if "Start here" not in wb.sheetnames:
        warn("no Start here sheet; add the text in docs/start-here.md")
    elif wb.sheetnames[0] != "Start here":
        warn("Start here is not the first sheet")
    if "Start here" in wb.sheetnames:
        # UTF-8 read as Windows-1252 (a .ps1 without a BOM): a bullet becomes "â€¢"
        bad = [c.coordinate for (c,) in wb["Start here"].iter_rows(max_col=1)
               if isinstance(c.value, str) and ("â€" in c.value or "Ã" in c.value)]
        if bad:
            warn(f"Start here has garbled characters in {bad[:5]}; the build "
                 "script must stay ASCII-only (or be saved with a BOM)")


def main(paths):
    status = 0
    for path in paths:
        fails.clear()
        warns.clear()
        with warnings.catch_warnings():
            # "Data Validation extension is not supported": read separately below
            warnings.simplefilter("ignore", UserWarning)
            wb = openpyxl.load_workbook(path)
            data = data_problems(path)
        year = (wb["Monthly report"]["C3"].value
                if "Monthly report" in wb.sheetnames else None)
        for msg in data:
            fail(f"holds data: {msg}")
        check_lists(wb)
        check_data_mdr(wb, path)
        check_month_sheets(wb)
        check_charts(wb)
        check_data_tin(wb, year)
        check_report(wb)
        check_protection(wb)
        check_start_here(wb)

        print(f"== {path}")
        for m in fails:
            print(f"FAIL  {m}")
        for m in warns:
            print(f"WARN  {m}")
        verdict = "NOT READY" if fails else "READY"
        print(f"{verdict}: {len(fails)} fail(s), {len(warns)} warning(s)\n")
        status |= bool(fails)
    return status


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
