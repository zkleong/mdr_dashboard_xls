"""Print an .xlsx workbook as plain text, one line per fact, for git diffs.

Used as git's textconv for *.xlsx (see .gitattributes and tools/setup.sh), so
`git diff` and `git log -p` show which formulas, values, locks, drop-downs and
charts changed, instead of "binary files differ".

Formulas are printed rather than their cached results: cached results change
whenever the workbook is recalculated, which would bury the real edits.

Usage: python tools/xlsx2txt.py WORKBOOK.xlsx
"""

import sys

import openpyxl


def cell_text(value):
    if hasattr(value, "text"):  # dynamic/legacy array formula
        return f"{{array {value.ref}}} {value.text}"
    if hasattr(value, "isoformat"):
        return value.isoformat()
    return repr(value) if isinstance(value, str) and not value.startswith("=") else str(value)


def chart_refs(chart):
    refs = []
    for s in chart.series:
        for part in (s.tx and s.tx.strRef, s.cat and (s.cat.numRef or s.cat.strRef),
                     s.val and s.val.numRef):
            if part is not None and part.f:
                refs.append(part.f)
    return refs


def main(path):
    wb = openpyxl.load_workbook(path)
    out = []
    sec = wb.security
    out.append(f"[workbook] structure_locked={bool(sec and sec.lockStructure)}")
    for name, dn in sorted(wb.defined_names.items()):
        out.append(f"[name] {name} = {dn.attr_text}")

    for ws in wb.worksheets:
        t = ws.title
        p = ws.protection
        out.append("")
        out.append(f"[sheet] {t} state={ws.sheet_state} protected={bool(p.sheet)} "
                   f"freeze={ws.freeze_panes}")
        for rng in sorted(str(r) for r in ws.merged_cells.ranges):
            out.append(f"[merge] {t}!{rng}")
        for dv in ws.data_validations.dataValidation:
            out.append(f"[validation] {t}!{dv.sqref} type={dv.type} op={dv.operator} "
                       f"f1={dv.formula1} f2={dv.formula2} blank_ok={dv.allow_blank}")
        for cf in ws.conditional_formatting:
            for rule in cf.rules:
                out.append(f"[condfmt] {t}!{cf.sqref} {rule.type} {rule.formula}")
        for i, ch in enumerate(ws._charts, 1):
            out.append(f"[chart] {t} #{i} {type(ch).__name__} " + " ".join(chart_refs(ch)))

        unlocked = []
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None:
                    out.append(f"{t}!{c.coordinate}  {cell_text(c.value)}")
                if c.has_style and c.protection.locked is False:
                    unlocked.append(c.coordinate)
        if unlocked:
            # Ranges of unlocked cells matter once the sheet is protected.
            out.append(f"[unlocked] {t}: {len(unlocked)} cells, first {unlocked[:5]}, "
                       f"last {unlocked[-1]}")

    sys.stdout.write("\n".join(out) + "\n")


if __name__ == "__main__":
    main(sys.argv[1])
