"""Refuse to commit a workbook that still holds patient or hospital data.

Run by the pre-commit hook on every staged .xlsx. Anything committed stays in
git history, so the template must be committed empty. Checks:

  1. Isolates has no entries in the input columns (A:J) below the header.
     The helper formula columns (K onwards) are allowed.
  2. Inpatients has no total inpatients figures in column B below the header.
  3. No cell, and no string stored anywhere in the file, looks like a
     hospital registration number (e.g. "SB 1234567", "SB01234567").

Usage: python tools/check_no_data.py WORKBOOK.xlsx [...]
Exit status 1 if any workbook fails.
"""

import re
import sys
import zipfile

import openpyxl

RN = re.compile(r"\bSB\s*0*\d{5,}", re.IGNORECASE)
INPUT_COLS = 10  # Isolates A:J
# Sheet names before the rename, so an old copy is still checked.
ISOLATES = ("Isolates", "data-mdr")
INPATIENTS = ("Inpatients", "data-tin")


def problems(path):
    found = []
    wb = openpyxl.load_workbook(path)

    for name in (n for n in ISOLATES if n in wb.sheetnames):
        ws = wb[name]
        rows = [r[0].row for r in ws.iter_rows(min_row=2, max_col=INPUT_COLS)
                if any(c.value not in (None, "") for c in r)]
        if rows:
            found.append(f"{name} has {len(rows)} filled row(s) in A:J, "
                         f"first at row {rows[0]}")

    for name in (n for n in INPATIENTS if n in wb.sheetnames):
        ws = wb[name]
        cells = [c.coordinate for (c,) in ws.iter_rows(min_row=2, min_col=2, max_col=2)
                 if c.value not in (None, "")]
        if cells:
            found.append(f"{name} has {len(cells)} total inpatients figure(s), e.g. {cells[:6]}")

    # Raw scan of every XML part, which also catches strings that are no
    # longer shown in any cell but are still stored in the file.
    with zipfile.ZipFile(path) as z:
        for part in z.namelist():
            if not part.endswith(".xml"):
                continue
            text = z.read(part).decode("utf-8", errors="replace")
            hits = RN.findall(text)
            if hits:
                found.append(f"{part}: {len(hits)} registration-number-like "
                             f"string(s), e.g. {hits[0]!r}")
    return found


def main(paths):
    failed = False
    for path in paths:
        for msg in problems(path):
            failed = True
            print(f"BLOCKED {path}: {msg}")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
