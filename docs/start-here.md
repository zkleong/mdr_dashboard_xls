# Text for the `Start here` sheet

`tools/build_dashboard.ps1` writes everything below the line into the
first sheet of the workbook, one paragraph or bullet per row, with bold
headings. Edit it here and re-run the script, not in the workbook.

---

**MDRO Dashboard: how to use**

This workbook turns one list of MDRO isolates into the monthly incidence
tables and the incidence and prevalence charts. You only type in two places:
`Isolates` and `Inpatients`. Everything else updates by itself.

**1. Set the reporting year**
On the `Monthly report` sheet, type the year in the yellow cell C3 (for
example 2025). All tables and charts switch to that year.

**Counting method (optional)**
On the `Notes` sheet, cell G6 is set to "By species". This only matters when
one specimen grows two species from the same chart group, for example CRE
K. pneumoniae and CRE E. coli from one BAL. "By species" counts that as 2
CRE incidences (rule 2 on the `Notes` sheet). "By case" counts it as 1.
Use the same setting all year so the months can be compared.

**2. Add each new MDRO isolate to `Isolates`**
- One row per positive specimen. Add new rows under the last filled row and
  do not leave empty rows in between.
- Fill columns A to J only. Columns K to M fill themselves; do not type there.
- Ward, source and organism: pick from the drop-down when the value is
  there. If it is not, type it in. Excel asks whether to keep a new value:
  check the spelling, then click Yes. It is offered in the drop-down from
  then on. Always pick the existing spelling rather than typing a variant
  (for example "BAL", not "B.A.L"), or the counts will treat them as
  different specimens.
- A new organism also needs its group (see "Adding a new organism" below),
  otherwise it is not counted.
- Status: pick Infection or Coloniser.
- Dates: enter as a real date in the same day/month order as the rest of
  the column, not as text. Date of report cannot be before date of
  specimen.
- RN: enter it the same way every time, in the hospital's usual format.
- Keep last December's rows. January's count needs them to spot repeats.
- Colours in `Isolates` point at likely mistakes (the key is in the header
  row, cells O1 to Q1). Red: a required field (id, specimen date, ward,
  source, organism, status) is blank in a row you have started. Yellow: the
  same RN, specimen date, source and organism are entered twice. Grey: the
  specimen date is not in the reporting year (last December is fine).

**3. Enter the month's total inpatients in `Inpatients`**
Total inpatients is the number of patients in the ward during the month; it
is what the prevalence rate divides by. Type it in column B, on the row
for that month. The sheet opens at January of the current year; the "Go to" link in cell D1 jumps
to the reporting year. Leave a month blank if the figure is not ready yet.
Its prevalence bar will stay empty instead of showing a wrong rate.
The sheet has rows for 2025 and 2026. For a new year, add its months
under the last row: in column A type the first day of each month (for
example 1 Jan 2027, 1 Feb 2027 ... 1 Dec 2027), then its figures in column B.

**4. Check before you report**
On `Incidence`, "Rows not counted" (cell L6) should be **0**.
If it is not, some rows are left out of the counts. The table below it,
from cell L14, lists each one: its row number in `Isolates`, its RN and
the reason (no specimen date, date typed as text, or organism not mapped).
Cells L12 and L13 say so if rows are past the 5,000-row or 150-a-month
limits.

Correct those rows and the number goes back to 0.

**Adding a new organism**
The charts need to know which MOH group each organism counts under. On the
`Lists` sheet, column K (in red) lists every organism typed in `Isolates`
that has no group yet. For each one, add a row at the bottom of columns B
and C: the organism exactly as typed in B, and its group from the
drop-down in C. Use OTHER for an MDRO that has no chart column. Its rows
are counted from then on, including the earlier ones.

**Your hospital's own lists**
The starter lists on the `Lists` sheet (sources in column A, organisms in
B and C, wards in E) can be edited to match your hospital. Values typed in
`Isolates` are added to the drop-downs automatically.

**5. Report**
- `Monthly report`: one printable A4 page for a month. Pick the month in the
  yellow cell C4. It shows each organism's incidence this month, last month
  and year to date, the prevalence rate, and the list of new cases behind
  the counts. Print it with File -> Print; it is set to fit one page.
- `Incidence`: monthly incidence by organism, table and charts.
- `Prevalence`: monthly prevalence per organism (cases / total inpatients x 100).
- `Jan` to `Dec`: the line list behind each month.

Copy the charts into your report, or print the sheets.

**How incidence is counted**
See the `Notes` sheet for the rules and worked examples.

**Keeping the data safe**
- This file holds patient names and RNs. Keep one master copy in the
  approved IPC folder, and do not email it or save copies to personal
  drives or USB sticks.
- Do not rename, move or delete sheets, and do not insert columns in
  `Isolates`. The formulas depend on them.
- Limits: up to 5,000 isolates in `Isolates` (many years for one ward) and
  150 isolates in any one month. Anything past these is not counted and
  raises "Rows not counted"; tell the dashboard owner if that happens.
- To start a new year, keep all the rows and change the year in `Monthly report` C3.
  Rows from other years stay in the file but are not counted.

Questions or problems: [name and contact of dashboard owner]
