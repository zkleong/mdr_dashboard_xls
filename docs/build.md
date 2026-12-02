# How the dashboard is built

`tools/build_dashboard.ps1` builds both workbooks by driving Excel on Windows
(Excel 2021 or Microsoft 365), so charts, colours and dynamic-array formulas
survive. It updates `workbook/mdro-dashboard-template.xlsx` (unprotected, the
one to develop in) and saves the protected `workbook/mdro-dashboard.xlsx`
from it, which is the file a ward uses. Then check the result:

```
powershell -ExecutionPolicy Bypass -File tools\build_dashboard.ps1
.venv\Scripts\python tools\check_share_ready.py workbook\mdro-dashboard.xlsx
```

The steps below say what the script does, for review or for doing it by hand.

Column layout these formulas assume:

- `Isolates`: A name, B id, C date_admit, D date_specimen, E diagnosis,
  F date_report, G ward, H source, I organism, J status, K year, L month,
  M organism_group
- monthly sheets (`Jan` to `Dec`): the `FILTER` in C6 spills the same 13
  columns into C:O, so D = RN, J = source, O = organism group

## 0. Sheet names

The script first renames the sheets to plain names. Renaming in Excel
(right-click the tab -> Rename) rewrites every formula, drop-down, colour
rule and chart that refers to the sheet, so nothing else needs editing.

| Old name | New name |
|---|---|
| `start-here` | `Start here` |
| `notes` | `Notes` |
| `data-mdr` | `Isolates` |
| `data-tin` (T/IN) | `Inpatients` (total inpatients; column B header `total_inpatients`) |
| `lists` | `Lists` |
| `report` | `Monthly report` |
| `chart-incidence` | `Incidence` |
| `chart-prevalence` | `Prevalence` (its `T/IN` rows read `Total inpatients`) |
| `table-patients-jan` ... `-dec` | `Jan` ... `Dec` |
| `table-patients-previous-dec` | `Prev Dec` (hidden) |

`workbook/lists-starter.xlsx` keeps its sheet name `lists`; the script renames the
copy. In formulas, quote names with a space: `'Prev Dec'!$W$6`.

## 1. Add the drop-down lists

1. Copy the `Lists` sheet from `workbook/lists-starter.xlsx` into the workbook,
   keeping the name `Lists`, and put it after `Inpatients`. It stays visible:
   each hospital edits its starter lists (A source, B:C organism -> group,
   E ward) and maps new organisms there.
2. Hospitals use different wards, sources and organism names, so those
   drop-downs grow. On `Lists`, G2, H2 and I2 each spill the starter list
   plus every value already typed in that `Isolates` column, deduplicated
   (case and stray spaces ignored) and sorted:

   ```
   G2 =LET(a,TRIM($A$2:$A$200&""),b,TRIM(Isolates!$H$2:$H$5000&""),na,ROWS(a),
        i,SEQUENCE(na+ROWS(b)),all,IF(i<=na,INDEX(a,IF(i<=na,i,1)),INDEX(b,IF(i>na,i-na,1))),
        SORT(UNIQUE(FILTER(all,all<>"",""))))
   ```

   H2 is the same over `$B` and `Isolates!$I`, I2 over `$E` and
   `Isolates!$G`. (Written without VSTACK so it also runs in Excel 2021.)
   K2 lists organisms typed but not yet mapped:
   `=UNIQUE(FILTER(TRIM(Isolates!$I$2:$I$5000),Isolates!$M$2:$M$5000="UNMAPPED",""))`.
   C2:C200 gets a strict list: `ACINETOBACTER,CRE,MRSA,KLEBSIELLA,E.COLI,PSEUDOMONAS,VRE,OTHER`.
3. In `Isolates`, rows 2 to 5000, **Data → Data Validation → List**:

   | Column | Source | Error alert |
   |---|---|---|
   | G ward | `=Lists!$I$2#` | Warning (Yes keeps a new value) |
   | H source | `=Lists!$G$2#` | Warning |
   | I organism | `=Lists!$H$2#` | Warning |
   | J status | `=Lists!$D$2:$D$3` | Stop (fixed MOH categories) |

   A value kept with Yes is in the data, so it is in the drop-down from then
   on. A new organism is UNMAPPED, and so not counted and flagged by the
   check cell, until it is added with its group in `Lists` B:C.

4. Add two more validation rules:
   - **D date_specimen:** Date, between `1/1/2020` and `=TODAY()`.
   - **F date_report:** Custom, `=AND(ISNUMBER(F2),F2>=D2)`.

## 2. Helper columns in `Isolates`

1. Rename the header in M1 from `organism` to `organism_group`.
2. Enter these formulas in row 2 and fill them down to row 5000:

   ```
   K2  =IF(D2="","",IF(ISNUMBER(D2),YEAR(D2),"BAD DATE"))
   L2  =IF(ISNUMBER(D2),MONTH(D2),"")
   M2  =IF(I2="","",LET(g,XLOOKUP(TRIM(I2),Lists!$B$2:$B$200,Lists!$C$2:$C$200,"")&"",
             IF(g="","UNMAPPED",g)))
   ```

   A date typed as text gets `BAD DATE` and an organism not on the list gets
   `UNMAPPED`. Neither is counted, and both show up in the check cell from
   step 5.

3. **Colours** (Home -> Conditional Formatting -> New Rule -> Use a
   formula). Select the top-left cell of each range first: the formula is
   relative to it. Order, top priority first:

   | Colour | Applies to | Formula |
   |---|---|---|
   | Red fill: required field blank in a started row | `B2:B5000,D2:D5000,G2:J5000` | `=AND(COUNTA($A2:$J2)>0,B2="")` |
   | Yellow: likely double entry | `A2:J5000` | `=AND($B2<>"",$D2<>"",COUNTIFS($B$2:$B$5000,$B2,$D$2:$D$5000,$D2,$H$2:$H$5000,$H2,$I$2:$I$5000,$I2)>1)` |
   | Grey italic: specimen date not in the reporting year | `D2:D5000` | `=AND(ISNUMBER($D2),YEAR($D2)<>Notes!$A$6,NOT(AND(YEAR($D2)=Notes!$A$6-1,MONTH($D2)=12)))` |

   Last December is not grey: January's count needs it. A key to the
   colours goes in O1:Q1, in the header row that stays on screen.

## 3. Monthly sheets (all 12, plus the hidden `Prev Dec`)

**C6:** add `""` as the third argument, so an empty month is blank instead
of an error, and read only the data rows. Whole columns (`K:K`) made every
entry recalculate for about a second with 1,500 rows; bounded, it takes
about 0.02 s. Point the name `data` at `=Isolates!$A$2:$M$5000` too.

```
=FILTER(data,(Isolates!$K$2:$K$5000=$L$1)*(Isolates!$L$2:$L$5000=$L$2),"")
```

Clear the old helpers the new V formula no longer uses (S7:U13 and Z:AE,
including the AC157 spill) and hide columns S:U and Z:AE. Their numbers no
longer add up to V, and they cost recalculation time.

**Key, X6 filled down to X155** (the counting-method part is shown at the end of this file). On the hidden previous-December sheet this
column is **W**, not X. The formula strips "SB", spaces and leading zeros
from the RN and evens out spacing and case in the source:

```
=IF(D6="","",IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE(UPPER(D6),"SB","")," ","")),UPPER(TRIM(D6)))&"-"&UPPER(TRIM(J6))&"-"&O6)
```

**Incidence, V7 filled down to V13.** This replaces `=S7-T7-U7`. It counts
unique keys this month that do not appear in the month before. That fixes
the three-repeats bug, and it no longer depends on columns S:U, Z:AA or
AC:AE, which can stay or go.

```
=LET(cur,  UNIQUE(FILTER($X$6:$X$155, $X$6:$X$155<>"", "")),
     prev, 'PREVIOUS'!$X$6:$X$155,
     new,  FILTER(cur, (RIGHT(cur, LEN($R7)+1)="-"&$R7) * ISNA(MATCH(cur, prev, 0)), ""),
     SUM(--(new<>"")))
```

Replace `'PREVIOUS'!$X$6:$X$155` with the previous month's key range:

| Sheet | `prev` |
|---|---|
| Jan | `'Prev Dec'!$W$6:$W$155` |
| Feb | `'Jan'!$X$6:$X$155` |
| Mar | `'Feb'!$X$6:$X$155` |
| ... | ... and so on, one month back |
| Dec | `'Nov'!$X$6:$X$155` |

The hidden previous-December sheet has no V column, so leave it.

Also fix the label in the hidden sheet: B3 reads `January` but the sheet
holds the previous December.

## 4. `Prevalence`

1. **Total inpatients rows** (8, 58, 108, 158, 208, 258, 308), columns C to N. Use an
   exact match, so a missing month shows blank instead of quietly reusing
   the month before:

   ```
   =IFERROR(LET(v,VLOOKUP(C$5,Inpatients!$A:$B,2,FALSE),IF(N(v)>0,v,"")),"")
   ```

2. **Rate rows** (9, 59, ...):

   ```
   =IF(N(C8)>0, C7/C8*100, "")
   ```

3. **B104:** the block plots MRSA (`Incidence` column E) but its title
   says CRE. Change it to:

   ```
   ="MRSA prevalence for the year " & N101
   ```

## 5. Check cell on `Incidence`

Put the label `Rows not counted` in L5 and this formula in L6:

```
=COUNTIFS(Isolates!$B$2:$B$5000,"<>",Isolates!$K$2:$K$5000,"") + COUNTIF(Isolates!K:K,"BAD DATE")
 + COUNTIF(Isolates!M:M,"UNMAPPED") + COUNTA(Isolates!$B$5001:$B$1048576)
```

Optionally, put `Other MDRO (not charted)` in L8 and
`=COUNTIF(Isolates!M:M,"OTHER")` in L9.

**Which rows and why**, under the check cell (the charts sit in A:J, so
column L is free). L11 is the title. L12 and L13 cover the two limits that
are not one row each:

```
L12 =IF(COUNTA(Isolates!$B$5001:$B$1048576)>0,"Rows below row 5000 are not read: "&COUNTA(Isolates!$B$5001:$B$1048576)&". Move them up or ask the owner.","")
L13 =LET(c,COUNTIFS(Isolates!$K$2:$K$5000,$J$1,Isolates!$L$2:$L$5000,SEQUENCE(12)),IF(MAX(c)>150,
     "Month sheet full (150 rows), not counted: "&TEXTJOIN(", ",TRUE,IF(c>150,TEXT(DATE(2000,SEQUENCE(12),1),"mmmm")&" +"&(c-150),"")),""))
```

L14:N14 are the headers `Isolates row`, `RN`, `Reason`, and L15 spills one
line per row with a problem (`CHOOSE({1,2,3},...)` in place of HSTACK, for
Excel 2021):

```
L15 =LET(b,Isolates!$B$2:$B$5000,k,Isolates!$K$2:$K$5000,g,Isolates!$M$2:$M$5000,
     why,MID(IF((b<>"")*(k=""),"; no specimen date","")&IF(k="BAD DATE","; date typed as text","")
         &IF(g="UNMAPPED","; organism not mapped on Lists",""),3,200),
     FILTER(CHOOSE({1,2,3},SEQUENCE(ROWS(b),1,2),b,why),why<>"","None"))
```

## 6. Test

Test on a copy of `workbook/mdro-dashboard.xlsx` named `*-data.xlsx` (git
ignores it), never on the template.

1. Make the test data with R (base R only, no packages):
   `Rscript tools/make_test_data.R`, or open the file in RStudio and click
   **Source**. It writes four CSV files to `test-data/` (git-ignored):
   `isolates.csv` (2025-2026), `inpatients.csv`, `expected.csv` and
   `planted.csv`. Run it again for a fresh random set.
2. Open `isolates.csv` in Excel, copy A2:J to the end, and paste it into
   `Isolates` A2 with **Paste Special -> Values**.
3. Open `inpatients.csv`, copy B2:B25 and paste values into `Inpatients`
   B2 (same months, Jan 2025 to Dec 2026; Nov and Dec 2026 are blank on
   purpose).
4. For each year, set `'Monthly report'!C3` to 2025, then 2026, and check `Incidence`
   C6:J17 and the `Prevalence` rate rows against `expected.csv`. The
   `check` rows at its end give `Incidence` L6 (rows not counted: **3**),
   L9 (Other MDRO) and J2 (UPDATE).
5. `planted.csv` lists each planted row by its `Isolates` row number, with
   what should happen: colours, the problem list under L14, and the counts
   it changes. Set `Notes!G6` to "By case" to see the two-species specimen
   count 1 instead of 2.
6. Anything that changes a total *without* raising the check cell is a bug.

## 7. Make the share copy

The IPC team gets this one file and nothing else from the repo.

In both workbooks:

1. Add a first sheet `Start here` with the text in `docs/start-here.md`.
2. In `Inpatients` column A, enter the first day of each month, January 2025 to
   December 2026 (the total inpatients lookup is now an exact match). IPC
   adds later years under these rows, so in the share copy A28:A1000 are
   unlocked as well as B.
3. Set `Incidence!J2` (UPDATE) to the latest specimen date in the
   reporting year, as text so it fits the narrow column:
   `=LET(d,FILTER(Isolates!$D$2:$D$5000,Isolates!$K$2:$K$5000=$J$1,""),IF(COUNT(d)=0,"",TEXT(MAX(d),"d mmm yyyy")))`.
   `Prevalence!N2` points to it.
4. Freeze `Isolates` and `Inpatients` at A2 (header row only). Scroll to the
   top before freezing: Excel freezes at what is on screen, which is how
   `Inpatients` ended up frozen at M109. Leave `Inpatients` scrolled to January
   of the current year, and put a link to the reporting year in D1:
   `=IFERROR(HYPERLINK("#Inpatients!A"&MATCH(DATE(Notes!$A$6,1,1),$A:$A,0),"Go to "&Notes!$A$6),"")`.
   Keep the share copy's look:
   `Isolates` C, D and F 11 wide (a full date fits; 8.11 showed ########), A and H 20, I 30, VRE line #808080.

Then, in the share copy only:

5. Unlock the cells IPC types in: `'Monthly report'!C3:C4`, `Notes!G6`, `Isolates` A2:J5000, `Inpatients`
   B2:B1000, and `Lists` A2:C200 and E2:E200. Add a filter to the `Isolates`
   header row.
6. Protect every sheet with no password, allowing charts to be selected
   (so they can be copied into reports) and, on `Isolates`, filtering.
   Protect the workbook structure. `Isolates` K:M stay visible so IPC can
   filter them for BAD DATE and UNMAPPED, but are locked.
7. Save as `workbook/mdro-dashboard.xlsx` and run the check. It must say
   READY before the file goes out:

   ```
   .venv/Scripts/python tools/check_share_ready.py workbook/mdro-dashboard.xlsx
   ```

   (On Mac or Linux the path is `.venv/bin/python`.)

## 8. `Monthly report` sheet

One A4 page for one month, placed before `Incidence`. The script
deletes and rebuilds it on every run, keeping the month picked in C4.

- **B1** title `="MDRO report: "&$C$4&" "&$C$3`. **C3** the reporting year,
  the one cell it is typed in: yellow, unlocked, a whole number 2020..2100.
  `Notes!A6` is `='Monthly report'!$C$3`, so every formula that reads
  `Notes!$A$6` (`Incidence!J1`, the grey rule in `Isolates`, the
  `Inpatients` link) follows it; A6 stays locked. Before deleting the old
  sheet the script sets A6 back to a plain year, so no `#REF!` is left.
  **C4** month name, a
  strict drop-down January..December, yellow, unlocked. **C5** `=Incidence!$J$2`.
  **B6** a red warning when `Incidence!L6` > 0.
- **M4** (column M hidden) is the month number:
  `=IFERROR(MATCH($C$4,{"January",...,"December"},0),1)`.
- **C9** total inpatients for the month: `=IFERROR(LET(v,VLOOKUP(DATE($C$3,$M$4,1),Inpatients!$A:$B,2,FALSE),IF(N(v)>0,v,"")),"")` (VLOOKUP gives 0 for a blank month; this shows it blank).
- **B11:F19**, one row per group (B12:B18) and TOTAL. With
  `col = XLOOKUP($B12,Incidence!$C$5:$I$5,Incidence!$C$6:$I$17)`:
  this month `=INDEX(col,$M$4)`, last month `=IF($M$4=1,"n/a",INDEX(col,$M$4-1))`
  (January's last month is in the previous year), year to date
  `=SUMPRODUCT((SEQUENCE(12)<=$M$4)*col)`, prevalence rate
  `=IF(N($C$9)>0,C12/$C$9*100,"")`, the same rate as `Prevalence`.
- **B25**, the new cases behind this month's counts. It applies the month
  sheet's V rule (key new this month, not in last month's keys, charted
  group) and keeps the first row of each key, so the number of lines equals
  TOTAL this month. `CHOOSE` picks the month sheet without INDIRECT:

  ```
  =LET(t,CHOOSE($M$4,'Jan'!$C$6:$X$155,...,'Dec'!$C$6:$X$155),
       prev,CHOOSE($M$4,'Prev Dec'!$W$6:$W$155,'Jan'!$X$6:$X$155,...,'Nov'!$X$6:$X$155),
       key,INDEX(t,0,22),grp,INDEX(t,0,13),n,SEQUENCE(ROWS(key)),
       keep,(key<>"")*ISNA(MATCH(key,prev,0))*(MATCH(key,key,0)=n)*ISNUMBER(MATCH(grp,Incidence!$C$5:$I$5,0)),
       r,FILTER(INDEX(t,n,{4,2,7,8,9,13,10}),keep,"No new cases"),
       IF(ROWS(r)>40,INDEX(r,SEQUENCE(40),SEQUENCE(1,7)),r))
  ```

  Columns: specimen date, RN, ward, source, organism, group, status (no
  names). It shows up to 40 lines; **B65** says how many more there are.
- **Page setup**: print area `$A$1:$H$65`, A4 portrait, fit to 1 page wide
  by 1 tall, 1.5 cm margins, footer `Printed &D`. Excel refuses page setup
  when the default printer cannot be reached; the script then retries with
  Microsoft Print to PDF in its own Excel instance.

## Counting method (resolves the former "known limit")

Two species from the same chart group, patient and source in one month, e.g.
CRE *K. pneumoniae* and CRE *E. coli* from one BAL, used to count once. Notes
rule 2 says different species count separately. `Notes!G6` now chooses:

- **By species** (default): the key includes the organism, so the example
  counts 2 under CRE, following rule 2.
- **By case**: the key uses only the group, so it counts 1.

The key formula on every month sheet reads G6:

```
...&UPPER(TRIM(J6))&IF(Notes!$G$6="By case","","-"&UPPER(TRIM(K6)))&"-"&O6
```

The key still ends in `-<group>`, which the incidence formula relies on.
The previous-month check follows the same setting: by species, a new CRE
species in March counts even if another CRE species was found in February.
