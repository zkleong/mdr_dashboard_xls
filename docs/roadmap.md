# Roadmap

Planned changes. Make each one in `tools/build_dashboard.ps1` (and describe
it in `docs/build.md`), not by hand in the workbook, so charts and
dynamic-array formulas survive. Then rebuild, test with the synthetic data
(`docs/build.md` step 6) and run `tools/check_share_ready.py`.

Done so far: the monthly report sheet, the list of rows not counted, the
colours in Isolates, and the header-only freeze on Inpatients (see
`docs/build.md` steps 2.3, 5, 7 and 8).

## 1. Simplify the charts

- [ ] Incidence: replace the seven-line chart with one chart and an
  organism drop-down. Keep the stacked bar chart for the totals.
- [ ] Prevalence: one chart with an organism drop-down in place of the seven
  separate charts.

## 2. Use the Infection/Coloniser status

- [ ] `Isolates` column J is collected but never reported. Split each
  month's count into infection and colonisation, at least on the report
  sheet.

## 3. Put the year (and month) where people work

- [ ] The year is set on `Notes!A6` but read on `Incidence`. Move the
  selector to the report sheet (or `Incidence`), so that setting the
  year doesn't mean switching sheets. Keep a single source cell that all
  formulas point to.

## Don't

- Don't turn `Isolates` into an Excel Table. Tables can't grow by themselves
  on a protected sheet, so new rows would quietly stop being counted.
