# MDRO Dashboard

An Excel workbook for infection prevention and control (IPC) teams. Type in
each multidrug-resistant organism (MDRO) isolate and the month's total
inpatients; the workbook works out monthly incidence and prevalence by
organism, draws the charts, and gives you a one-page report to print. It
suits any ward or unit.

![Monthly report for April 2026, made with test data](docs/media/monthly-report.jpg)

*All screenshots use made-up test patients.*

## Download

### [⬇ Download the workbook (mdro-dashboard.xlsx)](https://github.com/zkleong/mdr_dashboard_xls/raw/master/workbook/mdro-dashboard.xlsx)

Click the link above. The file saves straight to your Downloads folder; you
don't need a GitHub account. Open it in **Excel 2021 or Microsoft 365**
(older versions show errors). If Excel opens it in Protected View, click
**Enable Editing**.

## Use it

1. Save your copy of the workbook in your hospital's approved IPC folder,
   not on your desktop or a USB stick: once filled in, it holds patient data.
2. Follow the **Start here** sheet, the first sheet in the workbook. In short:
   - **Monthly report**: type the reporting year in C3.
   - **Isolates**: one row per positive specimen, columns A to J.
   - **Inpatients**: the month's total inpatients in column B.
   - **Incidence**: check that "Rows not counted" (L6) is 0.
   - **Monthly report**: pick the month in C4 and print.
3. Watch the [1 min 30 s screen recording](docs/media/how-to-use.mp4) of the five steps (no sound).

The sheets are protected without a password, so nobody types over a formula
by accident. Unprotect them from the Review tab if you need to.

### Your own wards, sources and organisms

The **Lists** sheet holds the starter lists (sources, organisms with their
chart group, wards). Edit them to match your hospital. Values typed in
Isolates are added to the drop-downs automatically, and a new organism is
counted once it has a group on Lists.

### How incidence is counted

Same patient, same source and same species is one incidence, and a repeat
in the following month is not counted again. Different species or a
different source count separately. The **Notes** sheet has the full rules
with worked examples, and a setting for counting two species of one group
from one specimen as 1 or 2.

![Incidence by organism and month, with the list of rows not counted](docs/media/incidence.jpg)

## Keep patient data out of this repository

The workbook in this repository is an empty template. Your filled-in copy
holds patient names and record numbers: keep it in your hospital's approved
location, never in a fork or pull request. If you work in a clone, name any
copy with data `*-data.xlsx`; git ignores those names, and the commit guard
below refuses any workbook that holds data.

## Develop it

You need Windows with Excel 2021 or Microsoft 365, Python 3 for the checks,
and R for the test data.

| Path | What it is |
|---|---|
| `workbook/mdro-dashboard.xlsx` | The protected workbook people use. Built, not edited by hand. |
| `workbook/mdro-dashboard-template.xlsx` | The unprotected source the build edits. |
| `workbook/lists-starter.xlsx` | Starter drop-down lists for a new workbook. |
| `tools/build_dashboard.ps1` | Builds both workbooks by driving Excel. |
| `tools/check_share_ready.py` | Checks the built workbook; must say READY before release. |
| `tools/check_no_data.py` | Refuses a workbook that holds patient or test data. |
| `tools/make_test_data.R` | Makes synthetic test data and its expected results (base R). |
| `tools/xlsx2txt.py` | Shows workbook changes as text in `git diff`. |
| `docs/build.md` | What the build does, step by step, and how to test. |
| `docs/start-here.md` | The text of the Start here sheet. |
| `docs/roadmap.md` | Planned changes. |

Set up once after cloning, from Git Bash:

```
bash tools/setup.sh
```

This makes the Python environment, readable `git diff` for `.xlsx` files,
and a pre-commit guard that blocks workbooks with data in them.

Make every change in `tools/build_dashboard.ps1`, not by hand in the
workbook, then rebuild and check:

```
powershell -ExecutionPolicy Bypass -File tools\build_dashboard.ps1
.venv\Scripts\python tools\check_share_ready.py workbook\mdro-dashboard.xlsx
```

To test, make the synthetic data with `Rscript tools/make_test_data.R` (or
open it in RStudio and click Source), paste it into a copy of the workbook
and compare with `test-data/expected.csv`. `docs/build.md` step 6 has the
details.

## Contact

Zhuan Kee Leong, [www.zkleong.com](https://www.zkleong.com). Never send a
filled-in workbook or patient details.

## Licence

[MIT](LICENSE). The workbook comes with no warranty: check its results
against your institution's reporting requirements before you rely on them.
