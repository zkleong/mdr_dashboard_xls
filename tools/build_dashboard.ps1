# Build the dashboard (docs/build.md steps 0-5, 7 and 8) by driving Excel
# itself, so charts, colours, styles and dynamic-array formulas survive
# (openpyxl would rewrite the file and lose some of them).
#
#   powershell -ExecutionPolicy Bypass -File tools\build_dashboard.ps1
#
# Updates workbook\mdro-dashboard-template.xlsx in place (unprotected, for
# development), then saves a protected copy as workbook\mdro-dashboard.xlsx
# (the file a ward's IPC team uses). Safe to run again.
# Needs Windows and Excel 2021 or Microsoft 365 (LET, XLOOKUP, FILTER).

param(
  [string]$Root = (Resolve-Path "$PSScriptRoot\..").Path
)
$ErrorActionPreference = 'Stop'
$Main  = Join-Path $Root 'workbook\mdro-dashboard-template.xlsx'
$Share = Join-Path $Root 'workbook\mdro-dashboard.xlsx'
$Lists = Join-Path $Root 'workbook\lists-starter.xlsx'
$StartHere = Join-Path $Root 'docs\start-here.md'

$Months = 'Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'
$PrevDec = 'Prev Dec'
$LastRow = 5000   # Isolates rows the dashboard reads; rows below show in "Rows not counted"
# Inpatients month rows the script writes. IPC adds later years below them
# (first day of each month in column A), so keep this short.
$TinFrom = 2025; $TinTo = 2026
$Missing = [Reflection.Missing]::Value

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false
$wb = $null
try {
  $wb = $xl.Workbooks.Open($Main)
  $xl.Calculation = -4135  # manual while editing
  function Sheet($n) { $wb.Worksheets.Item($n) }
  function HasSheet($n) { foreach ($s in $wb.Worksheets) { if ($s.Name -eq $n) { return $true } }; $false }
  function Rgb($r, $g, $b) { $r + 256 * $g + 65536 * $b }
  # Freeze only row 1, then open the sheet at $topRow. Set the split by row
  # count from a window scrolled to the top: FreezePanes on a selected cell
  # freezes at whatever is on screen, and the hidden Excel window that runs
  # this script is not scrolled to the cell, which froze Inpatients at M109.
  function FreezeHeader($ws, $topRow) {
    $ws.Activate(); $w = $xl.ActiveWindow
    $w.FreezePanes = $false; $w.SplitRow = 0; $w.SplitColumn = 0
    $w.ScrollRow = 1; $w.ScrollColumn = 1
    $w.SplitColumn = 0; $w.SplitRow = 1
    $w.FreezePanes = $true
    if ($topRow -gt 2) { $w.ScrollRow = $topRow }
    $ws.Range("A$topRow").Select() | Out-Null
  }

  # --- 0. plain sheet names ------------------------------------------------------
  # Renaming in Excel rewrites every formula, drop-down, colour rule, chart
  # and name that points at the sheet. Safe to re-run: done sheets are skipped.
  $Renames = [ordered]@{
    'start-here' = 'Start here'; 'notes' = 'Notes'; 'data-mdr' = 'Isolates'
    'data-tin' = 'Inpatients'; 'lists' = 'Lists'; 'report' = 'Monthly report'
    'chart-incidence' = 'Incidence'; 'chart-prevalence' = 'Prevalence'
    'table-patients-previous-dec' = $PrevDec
  }
  foreach ($m in $Months) { $Renames["table-patients-$($m.ToLower())"] = $m }
  foreach ($old in $Renames.Keys) {
    # -ceq: 'notes' -> 'Notes' is a rename too, and Excel names ignore case
    foreach ($s in $wb.Worksheets) { if ($s.Name -ceq $old) { $s.Name = $Renames[$old] } }
  }

  # --- 1. drop-down lists -----------------------------------------------------
  if (-not (HasSheet 'Lists')) {
    $lw = $xl.Workbooks.Open($Lists, 0, $true)
    $lw.Worksheets.Item('lists').Copy($Missing, $wb.Worksheets.Item($wb.Worksheets.Count))
    $lw.Close($false)
    $wb.Worksheets.Item($wb.Worksheets.Count).Name = 'Lists'   # starter file keeps 'lists'
  }
  $Lst = Sheet 'Lists'
  $Lst.Move($Missing, (Sheet 'Inpatients'))   # next to the other input sheets
  $Lst = Sheet 'Lists'

  # Hospitals differ in wards, sources and organism names, so these lists grow:
  # each drop-down offers the starter list on `Lists` plus every value already
  # typed in that column (deduplicated, ignoring case and stray spaces). A new
  # value is allowed after a Yes/No warning, and is offered from then on.
  # Starter lists and the organism -> group map run to row $ListEnd.
  $ListEnd = 200
  function Options($starter, $typed) {
    "=LET(a,TRIM($starter&`"`"),b,TRIM($typed&`"`"),na,ROWS(a),i,SEQUENCE(na+ROWS(b))," +
    "all,IF(i<=na,INDEX(a,IF(i<=na,i,1)),INDEX(b,IF(i>na,i-na,1)))," +
    "SORT(UNIQUE(FILTER(all,all<>`"`",`"`"))))"
  }
  $Lst.Range('G1').Value2 = 'source options (automatic)'
  $Lst.Range('G2').Formula2 = Options "`$A`$2:`$A`$$ListEnd" "Isolates!`$H`$2:`$H`$$LastRow"
  $Lst.Range('H1').Value2 = 'organism options (automatic)'
  $Lst.Range('H2').Formula2 = Options "`$B`$2:`$B`$$ListEnd" "Isolates!`$I`$2:`$I`$$LastRow"
  $Lst.Range('I1').Value2 = 'ward options (automatic)'
  $Lst.Range('I2').Formula2 = Options "`$E`$2:`$E`$$ListEnd" "Isolates!`$G`$2:`$G`$$LastRow"
  $Lst.Range('K1').Value2 = 'ORGANISMS TO MAP: add each to column B with its group in column C'
  $Lst.Range('K2').Formula2 = "=UNIQUE(FILTER(TRIM(Isolates!`$I`$2:`$I`$$LastRow),Isolates!`$M`$2:`$M`$$LastRow=`"UNMAPPED`",`"`"))"
  $Lst.Range('A1:K1').Font.Bold = $true
  $Lst.Range('K1:K30').Font.Color = 255
  $v = $Lst.Range("C2:C$ListEnd").Validation
  $v.Delete()
  $v.Add(3, 1, 1, 'ACINETOBACTER,CRE,MRSA,KLEBSIELLA,E.COLI,PSEUDOMONAS,VRE,OTHER')
  $v.ErrorTitle = 'Organism group'
  $v.ErrorMessage = 'Pick the MOH chart group. Use OTHER for an MDRO that has no chart column.'
  $Lst.Columns('A:K').AutoFit() | Out-Null

  $d = Sheet 'Isolates'
  $d.Activate(); $d.Range('A2').Select()   # validation formulas are relative to the active cell
  $d.Range("A2:J$LastRow").Validation.Delete()
  function AddList($col, $src, $title, $extra) {
    $v = $d.Range("${col}2:${col}$LastRow").Validation
    $v.Add(3, 2, 1, $src)                  # 2 = warning: Yes keeps a new value
    $v.IgnoreBlank = $true; $v.InCellDropdown = $true
    $v.ErrorTitle = "New $title?"
    $v.ErrorMessage = "This $title is not on the list yet. Check the spelling. Yes = keep it (it will be offered in the drop-down from now on). No = re-type.$extra"
  }
  AddList 'G' '=Lists!$I$2#' 'ward' ''
  AddList 'H' '=Lists!$G$2#' 'specimen source' ''
  AddList 'I' '=Lists!$H$2#' 'organism' ' A new organism is not counted until it is added, with its group, on the Lists sheet.'
  $v = $d.Range("J2:J$LastRow").Validation
  $v.Add(3, 1, 1, '=Lists!$D$2:$D$3')      # status: fixed MOH categories
  $v.IgnoreBlank = $true; $v.InCellDropdown = $true
  $v.ErrorTitle = 'Isolate status'
  $v.ErrorMessage = 'Pick Infection or Coloniser.'
  $d.Range('D2').Select() | Out-Null
  $v = $d.Range("D2:D$LastRow").Validation
  $v.Add(4, 1, 1, '=DATE(2020,1,1)', '=TODAY()')
  $v.ErrorTitle = 'Specimen date'
  $v.ErrorMessage = 'Enter the date the specimen was taken, as a date (not text), between 2020 and today.'
  $d.Range('F2').Select() | Out-Null
  $v = $d.Range("F2:F$LastRow").Validation
  $v.Add(7, 1, 1, '=AND(ISNUMBER(F2),F2>=D2)')
  $v.ErrorTitle = 'Report date'
  $v.ErrorMessage = 'Enter the report date as a date. It cannot be before the specimen date.'

  # --- 2. helper columns -------------------------------------------------------
  $d.Range('M1').Value2 = 'organism_group'
  $d.Range("K2:K$LastRow").Formula2 = '=IF(D2="","",IF(ISNUMBER(D2),YEAR(D2),"BAD DATE"))'
  $d.Range("L2:L$LastRow").Formula2 = '=IF(ISNUMBER(D2),MONTH(D2),"")'
  # A map row with no group yet also counts as UNMAPPED (XLOOKUP would give 0).
  $d.Range("M2:M$LastRow").Formula2 = "=IF(I2=`"`",`"`",LET(g,XLOOKUP(TRIM(I2),Lists!`$B`$2:`$B`$$ListEnd,Lists!`$C`$2:`$C`$$ListEnd,`"`")&`"`",IF(g=`"`",`"UNMAPPED`",g)))"
  FreezeHeader $d 2

  # --- 2b. colour problem rows in Isolates ---------------------------------------
  # Conditional formats are evaluated relative to the active cell, so select
  # the top-left cell of each range before adding its rule. Added lowest
  # priority first; each SetFirstPriority puts the newer rule on top.
  $d.Range("A2:J$LastRow").FormatConditions.Delete()
  $Required = "B2:B$LastRow,D2:D$LastRow,G2:J$LastRow"   # id, specimen date, ward, source, organism, status
  # grey: specimen date not in the reporting year (last December is expected,
  # January's count needs it)
  $d.Range('D2').Select() | Out-Null
  $fc = $d.Range("D2:D$LastRow").FormatConditions.Add(2, $Missing,
    '=AND(ISNUMBER($D2),YEAR($D2)<>Notes!$A$6,NOT(AND(YEAR($D2)=Notes!$A$6-1,MONTH($D2)=12)))')
  $fc.Interior.Color = Rgb 217 217 217; $fc.Font.Color = Rgb 89 89 89; $fc.Font.Italic = $true
  # yellow: likely double entry (same RN, specimen date, source and organism)
  $d.Range('A2').Select() | Out-Null
  $fc = $d.Range("A2:J$LastRow").FormatConditions.Add(2, $Missing,
    "=AND(`$B2<>`"`",`$D2<>`"`",COUNTIFS(`$B`$2:`$B`$$LastRow,`$B2,`$D`$2:`$D`$$LastRow,`$D2,`$H`$2:`$H`$$LastRow,`$H2,`$I`$2:`$I`$$LastRow,`$I2)>1)")
  $fc.Interior.Color = Rgb 255 235 156; $fc.Font.Color = Rgb 156 87 0
  $fc.SetFirstPriority() | Out-Null
  # red: a required field left blank in a row that has been started
  $d.Range('B2').Select() | Out-Null
  $fc = $d.Range($Required).FormatConditions.Add(2, $Missing, '=AND(COUNTA($A2:$J2)>0,B2="")')
  $fc.Interior.Color = Rgb 255 199 206
  $fc.SetFirstPriority() | Out-Null
  $d.Range('A2').Select() | Out-Null
  # Legend in the header row, which stays on screen. String literals only:
  # writing an array element to Value2 makes PowerShell cache a String setter,
  # and the date array written to Inpatients later then fails to cast.
  $d.Range('O1').Value2 = 'Red: required field missing'
  $d.Range('P1').Value2 = 'Yellow: possible double entry'
  $d.Range('Q1').Value2 = 'Grey: date not in the reporting year'
  $d.Range('O1').Interior.Color = Rgb 255 199 206
  $d.Range('P1').Interior.Color = Rgb 255 235 156; $d.Range('P1').Font.Color = Rgb 156 87 0
  $d.Range('Q1').Interior.Color = Rgb 217 217 217; $d.Range('Q1').Font.Color = Rgb 89 89 89
  $d.Columns('O:Q').AutoFit() | Out-Null

  # --- counting method setting on notes ------------------------------------------
  # Two species from one chart group (e.g. CRE K. pneumoniae + CRE E. coli)
  # from the same patient, source and month: "By species" counts 2 (notes
  # rule 2), "By case" counts 1. The key formula below reads G6.
  $nt = Sheet 'Notes'
  # The year is typed on Monthly report C3 (step 8); A6 points there once that
  # sheet is rebuilt. Until then A6 holds a plain year, so deleting the old
  # report sheet below leaves no #REF! behind.
  # Typed in as text so Excel stores a number. Assigning a PowerShell int to
  # Value2 makes PowerShell cache the wrong type, and later Value2 writes fail.
  $nt.Range('A6').Formula2 = [string](Get-Date).Year
  $nt.Range('A5').Value2 = 'Reporting year (set it on the Monthly report sheet, cell C3)'
  $nt.Range('G5').Value2 = 'Counting method'
  $g6 = $nt.Range('G6')
  if (-not $g6.Value2) { $g6.Value2 = 'By species' }
  $g6.Validation.Delete()
  $g6.Validation.Add(3, 1, 1, 'By species,By case')
  $g6.Validation.ErrorTitle = 'Counting method'
  $g6.Validation.ErrorMessage = 'Choose By species or By case.'
  $g6.Interior.Color = 65535                       # yellow, like the year cell
  $nt.Range('G7').Value2 = 'By species: CRE K. pneumoniae + CRE E. coli from one specimen = 2 incidences (rule 2). By case: = 1.'
  $nt.Range('G7').Font.Italic = $true

  # --- 3. monthly sheets -------------------------------------------------------
  # Bounded to the data rows, not whole columns: whole-column FILTERs on 13
  # sheets made every entry recalculate for ~1 s; bounded it is ~0.05 s.
  $wb.Names.Item('data').RefersTo = "=Isolates!`$A`$2:`$M`$$LastRow"
  $filter = "=FILTER(data,(Isolates!`$K`$2:`$K`$$LastRow=`$L`$1)*(Isolates!`$L`$2:`$L`$$LastRow=`$L`$2),`"`")"
  # C6 may hold an old fixed-size (Ctrl+Shift+Enter) array, which Excel
  # silently refuses to overwrite one cell of. Clear the whole array first.
  function SetSpill($ws, $addr, $f) {
    $c = $ws.Range($addr)
    if ($c.HasArray) { $c.CurrentArray.ClearContents() | Out-Null }
    $c.Formula2 = $f
    if ($c.Formula2 -ne $f) { throw "$($ws.Name)!$addr did not take the new formula" }
  }
  # Key = RN - source [- organism, when counting by species] - group. It must
  # end in "-<group>": the incidence formula matches keys by that suffix.
  function KeyFormula() {
    '=IF(D6="","",IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE(UPPER(D6),"SB","")," ","")),UPPER(TRIM(D6)))&"-"&UPPER(TRIM(J6))&IF(Notes!$G$6="By case","","-"&UPPER(TRIM(K6)))&"-"&O6)'
  }
  $p = Sheet $PrevDec
  SetSpill $p 'C6' $filter
  $p.Range('W6:W155').Formula2 = KeyFormula
  $p.Range('B3').Formula2 = '="December " & L1'
  $prev = "'$PrevDec'!`$W`$6:`$W`$155"
  foreach ($m in $Months) {
    $name = "$m"
    $s = Sheet $name
    SetSpill $s 'C6' $filter
    $s.Range('X6:X155').Formula2 = KeyFormula
    $s.Range('V7:V13').Formula2 = (
      '=LET(cur,UNIQUE(FILTER($X$6:$X$155,$X$6:$X$155<>"","")),' +
      "prev,$prev," +
      'new,FILTER(cur,(RIGHT(cur,LEN($R7)+1)="-"&$R7)*ISNA(MATCH(cur,prev,0)),""),' +
      'SUM(--(new<>"")))')
    $prev = "'$name'!`$X`$6:`$X`$155"

    # The old incidence helpers (S:U totals, Z:AE duplicate lists) are no
    # longer used by V, cost recalculation time, and showed numbers that no
    # longer add up to V. Clear and hide them; B:L and R, V are untouched.
    foreach ($a in 'Z6', 'AA6', 'AC6', 'AD6', 'AE6', 'AC157') {
      $c = $s.Range($a); if ($c.HasArray) { $c.CurrentArray.ClearContents() | Out-Null }
    }
    $s.Range('S6:U13').ClearContents() | Out-Null
    $s.Range('Z5:AE1000').ClearContents() | Out-Null
    $s.Range('S:U,Z:AE').EntireColumn.Hidden = $true
  }
  $c = $p.Range('X6'); if ($c.HasArray) { $c.CurrentArray.ClearContents() | Out-Null }  # unused UNIQUE

  # --- 4. Prevalence -----------------------------------------------------
  $cp = Sheet 'Prevalence'
  foreach ($r in 8, 58, 108, 158, 208, 258, 308) {
    # A blank month comes back from VLOOKUP as 0; show it blank, not as a figure.
    $cp.Range("C${r}:N$r").Formula2 = '=IFERROR(LET(v,VLOOKUP(C$5,Inpatients!$A:$B,2,FALSE),IF(N(v)>0,v,"")),"")'
    $cp.Range("C$($r+1):N$($r+1)").Formula2 = "=IF(N(C$r)>0,C$($r-1)/C$r*100,`"`")"
    $cp.Range("B$r").Value2 = 'Total inpatients'   # was T/IN
  }
  $cp.Columns('B').ColumnWidth = 15   # fits 'Total inpatients'
  $cp.Range('B104').Formula2 = '="MRSA prevalence for the year " & N101'

  # --- 5. check cells on Incidence ----------------------------------------
  $ci = Sheet 'Incidence'
  $ci.Range('L5').Value2 = 'Rows not counted'
  # No specimen date + text date + unmapped organism + rows past the last row
  # read + rows past the 150 a month sheet holds (keys X6:X155), this year.
  $ci.Range('L6').Formula2 = "=COUNTIFS(Isolates!`$B`$2:`$B`$$LastRow,`"<>`",Isolates!`$K`$2:`$K`$$LastRow,`"`")+COUNTIF(Isolates!K:K,`"BAD DATE`")+COUNTIF(Isolates!M:M,`"UNMAPPED`")+COUNTA(Isolates!`$B`$$($LastRow+1):`$B`$1048576)" +
    "+LET(c,COUNTIFS(Isolates!`$K`$2:`$K`$$LastRow,`$J`$1,Isolates!`$L`$2:`$L`$$LastRow,SEQUENCE(12)),SUM(IF(c>150,c-150,0)))"
  $ci.Range('L8').Value2 = 'Other MDRO (not charted)'
  $ci.Range('L9').Formula2 = '=COUNTIFS(Isolates!M:M,"OTHER",Isolates!K:K,J1)'
  $ci.Range('L5,L8').Font.Bold = $true
  $ci.Range('L6').FormatConditions.Delete()
  $fc = $ci.Range('L6').FormatConditions.Add(1, 5, '=0')   # cell value > 0
  $fc.Font.Color = 255; $fc.Font.Bold = $true
  $ci.Columns('L').AutoFit()

  # Which rows L6 counts, and why. L12 and L13 cover the two limits that are
  # not one row each; L15 spills one line per Isolates row with a problem.
  # CHOOSE({1,2,3},...) puts the columns side by side without HSTACK, so
  # this runs in Excel 2021 too.
  $SrcB = "Isolates!`$B`$2:`$B`$$LastRow"
  $SrcK = "Isolates!`$K`$2:`$K`$$LastRow"
  $SrcL = "Isolates!`$L`$2:`$L`$$LastRow"
  $SrcM = "Isolates!`$M`$2:`$M`$$LastRow"
  $ci.Range('L11:N1000').ClearContents() | Out-Null
  $ci.Range('L11').Value2 = 'Rows not counted: which and why'
  $past = "COUNTA(Isolates!`$B`$$($LastRow+1):`$B`$1048576)"
  $ci.Range('L12').Formula2 = "=IF($past>0,`"Rows below row $LastRow are not read: `"&$past&`". Move them up or ask the owner.`",`"`")"
  $ci.Range('L13').Formula2 = "=LET(c,COUNTIFS($SrcK,`$J`$1,$SrcL,SEQUENCE(12)),IF(MAX(c)>150," +
    "`"Month sheet full (150 rows), not counted: `"&TEXTJOIN(`", `",TRUE,IF(c>150,TEXT(DATE(2000,SEQUENCE(12),1),`"mmmm`")&`" +`"&(c-150),`"`")),`"`"))"
  $ci.Range('L14').Value2 = 'Isolates row'
  $ci.Range('M14').Value2 = 'RN'
  $ci.Range('N14').Value2 = 'Reason'
  $ci.Range('L15').Formula2 = "=LET(b,$SrcB,k,$SrcK,g,$SrcM," +
    "why,MID(IF((b<>`"`")*(k=`"`"),`"; no specimen date`",`"`")&IF(k=`"BAD DATE`",`"; date typed as text`",`"`")" +
    "&IF(g=`"UNMAPPED`",`"; organism not mapped on Lists`",`"`"),3,200)," +
    "FILTER(CHOOSE({1,2,3},SEQUENCE(ROWS(b),1,2),b,why),why<>`"`",`"None`"))"
  $ci.Range('L11,L14:N14').Font.Bold = $true
  $ci.Range('L12:L13').Font.Color = 255
  $ci.Range('L14:N14').Borders.Item(9).LineStyle = 1     # bottom edge
  $ci.Range('L15:L1000').HorizontalAlignment = -4108     # centre the row numbers
  $ci.Columns('M').ColumnWidth = 12
  $ci.Columns('N').ColumnWidth = 40

  # --- keep the look of the earlier share copy ----------------------------------
  # The share copy was hand-tuned in places main never was. Building it from
  # main must not lose those, so set them on main too.
  # Not yellow: the year is no longer typed here (Monthly report C3 is).
  (Sheet 'Notes').Range('A6').Interior.ColorIndex = -4142   # no fill
  (Sheet 'Notes').Range('A6').HorizontalAlignment = -4131   # left, like the old typed text
  # Wide enough for a full date (10/12/2026); at 8.11 Excel showed ########.
  foreach ($c in 'C', 'D', 'F') { $d.Columns($c).ColumnWidth = 11 }
  $d.Columns('A').ColumnWidth = 20; $d.Columns('H').ColumnWidth = 20; $d.Columns('I').ColumnWidth = 30
  $ci.ChartObjects(1).Chart.SeriesCollection(7).Format.Line.ForeColor.RGB = 8421504  # VRE grey #808080

  # --- 7. share-copy setup that main keeps too ------------------------------------
  # Inpatients: one row per month so the exact-match inpatients lookup finds each month.
  $t = Sheet 'Inpatients'
  $t.Range('A1').Value2 = 'month'
  $t.Range('B1').Value2 = 'total_inpatients'   # was tin
  $t.Columns('B').ColumnWidth = 16
  $n = ($TinTo - $TinFrom + 1) * 12
  $dates = New-Object 'object[,]' $n, 1
  for ($i = 0; $i -lt $n; $i++) {
    $dates[$i, 0] = (Get-Date -Year ($TinFrom + [math]::Floor($i / 12)) -Month (($i % 12) + 1) -Day 1).Date.ToOADate()
  }
  $t.Range("A2:A$($n+1)").Value2 = $dates
  $t.Range("A2:A1000").NumberFormat = 'mmm-yy'
  # Clear month rows left from a longer range (2020-2035 before). Column A
  # only: column B is IPC's data and the template keeps it empty.
  $t.Range("A$($n+2):A1000").ClearContents() | Out-Null
  # Freeze the header only, open on January of the reporting year, and give a
  # link that jumps there after the year changes.
  $Year = [int]$nt.Range('A6').Value2
  FreezeHeader $t ([math]::Max(2, [math]::Min(2 + ($Year - $TinFrom) * 12, $n + 1)))
  $t.Range('D1').Formula2 = '=IFERROR(HYPERLINK("#Inpatients!A"&MATCH(DATE(Notes!$A$6,1,1),$A:$A,0),"Go to "&Notes!$A$6),"")'
  $t.Range('D1').Font.Underline = 2; $t.Range('D1').Font.Color = Rgb 5 99 193

  # UPDATE: latest specimen date in the reporting year (J1), instead of a
  # typed date. As text, so it spills into the empty cell to its right;
  # column J is too narrow for a date number and showed ########.
  $ci.Range('J2').Formula2 = "=LET(d,FILTER(Isolates!`$D`$2:`$D`$$LastRow,$SrcK=`$J`$1,`"`"),IF(COUNT(d)=0,`"`",TEXT(MAX(d),`"d mmm yyyy`")))"
  $cp.Range('N2').Formula2 = '=Incidence!J2'

  # --- 8. report sheet: one printable A4 page for a month ---------------------------
  # Rebuilt from scratch each run. Only Notes!A6 refers to it (the year, C3),
  # and A6 is a plain number until the new sheet exists (set with the counting
  # method above), so the delete leaves no #REF! behind.
  $MonthNames = 'January','February','March','April','May','June','July','August','September','October','November','December'
  $keepMonth = $null
  if (HasSheet 'Monthly report') { $keepMonth = (Sheet 'Monthly report').Range('C4').Value2; (Sheet 'Monthly report').Delete() }
  $rp = $wb.Worksheets.Add($ci); $rp.Name = 'Monthly report'
  $rp.Activate(); $xl.ActiveWindow.DisplayGridlines = $false
  $rp.Cells.Font.Size = 10
  $rp.Columns('A').ColumnWidth = 2
  $i = 0; foreach ($w in 17, 13, 13, 18, 30, 15, 11) { $rp.Columns.Item(2 + $i).ColumnWidth = $w; $i++ }

  $rp.Range('B1').Formula2 = '="MDRO report: "&$C$4&" "&$C$3'
  $rp.Range('B1').Font.Size = 16; $rp.Range('B1').Font.Bold = $true
  $rp.Range('B3').Value2 = 'Year'
  # The one cell the year is typed in. Notes!A6 mirrors it, and every year
  # formula (Incidence!J1, the month sheets, the grey rule in Isolates, the
  # Inpatients link) still reads Notes!A6, so none of them change.
  $rp.Range('C3').Formula2 = [string]$Year
  $rp.Range('C3').Interior.Color = 65535   # yellow: type here
  $v = $rp.Range('C3').Validation
  $v.Add(1, 1, 1, '2020', '2100')          # whole number between
  $v.ErrorTitle = 'Year'; $v.ErrorMessage = 'Type the reporting year as four digits, for example 2026.'
  $rp.Range('D3').Value2 = 'type the year'
  $nt.Range('A6').Formula2 = "='Monthly report'!`$C`$3"
  $rp.Range('B4').Value2 = 'Month'
  $last = (Get-Date).AddMonths(-1).Month   # default: the month just ended
  $rp.Range('C4').Value2 = if ($keepMonth) { $keepMonth } else { $MonthNames[$last - 1] }
  $rp.Range('C4').Interior.Color = 65535   # yellow: pick here
  $v = $rp.Range('C4').Validation
  $v.Add(3, 1, 1, ($MonthNames -join ','))
  $v.IgnoreBlank = $false; $v.InCellDropdown = $true
  $v.ErrorTitle = 'Month'; $v.ErrorMessage = 'Pick a month from the list.'
  $rp.Range('D4').Value2 = 'pick from the drop-down'
  $rp.Range('B5').Value2 = 'Data up to'
  $rp.Range('C5').Formula2 = '=Incidence!$J$2'
  $rp.Range('D3:D4').Font.Italic = $true; $rp.Range('D3:D4').Font.Color = Rgb 118 118 118
  $rp.Range('B6').Formula2 = '=IF(Incidence!$L$6>0,"Warning: "&Incidence!$L$6&" row(s) in Isolates are not counted. See Incidence, cell L6.","")'
  $rp.Range('B6').Font.Color = 255; $rp.Range('B6').Font.Bold = $true
  $rp.Range('B3:B5').Font.Bold = $true
  $rp.Range('C3:C5').HorizontalAlignment = -4131   # left
  # Month number for the formulas below, in hidden column M.
  $rp.Range('M4').Formula2 = '=IFERROR(MATCH($C$4,{"' + ($MonthNames -join '","') + '"},0),1)'
  $rp.Columns('M').Hidden = $true

  # Incidence per group: this month, last month, year to date, and the
  # prevalence rate as Prevalence works it out (cases / total inpatients x 100).
  $rp.Range('B8').Value2 = 'Incidence and prevalence'
  $rp.Range('B8').Font.Bold = $true
  $rp.Range('B9').Value2 = 'Total inpatients'
  $rp.Range('C9').Formula2 = '=IFERROR(LET(v,VLOOKUP(DATE($C$3,$M$4,1),Inpatients!$A:$B,2,FALSE),IF(N(v)>0,v,"")),"")'
  $rp.Range('D9').Formula2 = '=IF(N($C$9)>0,"","not entered in Inpatients yet: no prevalence rate")'
  $rp.Range('C9').HorizontalAlignment = -4131
  $rp.Range('D9').Font.Color = 255; $rp.Range('D9').Font.Italic = $true
  $hdr = 'Organism', 'This month', 'Last month', 'Year to date', 'Prevalence rate (%)'
  for ($i = 0; $i -lt 5; $i++) { $rp.Cells.Item(11, 2 + $i).Value2 = $hdr[$i] }
  $Groups = 'ACINETOBACTER','CRE','MRSA','KLEBSIELLA','E.COLI','PSEUDOMONAS','VRE'
  for ($i = 0; $i -lt 7; $i++) { $rp.Cells.Item(12 + $i, 2).Value2 = $Groups[$i] }
  $col = "XLOOKUP(`$B12,Incidence!`$C`$5:`$I`$5,Incidence!`$C`$6:`$I`$17)"
  $rp.Range('C12:C18').Formula2 = "=INDEX($col,`$M`$4)"
  $rp.Range('D12:D18').Formula2 = "=IF(`$M`$4=1,`"n/a`",INDEX($col,`$M`$4-1))"
  $rp.Range('E12:E18').Formula2 = "=SUMPRODUCT((SEQUENCE(12)<=`$M`$4)*$col)"
  $rp.Range('F12:F19').Formula2 = '=IF(N($C$9)>0,C12/$C$9*100,"")'
  $rp.Range('B19').Value2 = 'TOTAL'
  $rp.Range('C19').Formula2 = '=SUM(C12:C18)'
  $rp.Range('D19').Formula2 = '=IF($M$4=1,"n/a",SUM(D12:D18))'
  $rp.Range('E19').Formula2 = '=SUM(E12:E18)'
  $rp.Range('F12:F19').NumberFormat = '0.00'
  $rp.Range('C11:F19').HorizontalAlignment = -4108
  $rp.Range('B11:F11').Font.Bold = $true; $rp.Range('B11:F11').Interior.Color = Rgb 217 217 217
  $rp.Range('B19:F19').Font.Bold = $true
  $rp.Range('B19:F19').Borders.Item(8).LineStyle = 1     # top edge
  $rp.Range('B11:F19').Borders.Item(9).LineStyle = 1     # bottom edge
  $rp.Range('B20').Value2 = 'Incidence: new cases counted by the rules on Notes. Prevalence rate: this month''s cases / total inpatients x 100.'
  $rp.Range('B21').Value2 = 'Last month for January is December of the year before: set that year in C3 to see it.'
  $rp.Range('B20:B21').Font.Italic = $true; $rp.Range('B20:B21').Font.Size = 8

  # The new cases behind this month's counts: one line per key that is new
  # this month (not in last month's keys), first row of each key, charted
  # groups only. Same rule as the month sheet's V column, so the number of
  # lines equals TOTAL this month. Shows up to $MaxList lines.
  $MaxList = 40
  $rp.Range('B23').Formula2 = '="New cases in "&$C$4&" "&$C$3&": "&$C$19'
  $rp.Range('B23').Font.Bold = $true
  $hdr = 'Specimen date', 'RN', 'Ward', 'Source', 'Organism', 'Group', 'Status'
  for ($i = 0; $i -lt 7; $i++) { $rp.Cells.Item(24, 2 + $i).Value2 = $hdr[$i] }
  $rp.Range('B24:H24').Font.Bold = $true; $rp.Range('B24:H24').Interior.Color = Rgb 217 217 217
  $tabs = ($Months | ForEach-Object { "'$_'!`$C`$6:`$X`$155" }) -join ','
  $prevs = @("'$PrevDec'!`$W`$6:`$W`$155") + ($Months[0..10] | ForEach-Object { "'$_'!`$X`$6:`$X`$155" })
  $rp.Range('B25').Formula2 = "=LET(t,CHOOSE(`$M`$4,$tabs),prev,CHOOSE(`$M`$4,$($prevs -join ','))," +
    "key,INDEX(t,0,22),grp,INDEX(t,0,13),n,SEQUENCE(ROWS(key))," +
    "keep,(key<>`"`")*ISNA(MATCH(key,prev,0))*(MATCH(key,key,0)=n)*ISNUMBER(MATCH(grp,Incidence!`$C`$5:`$I`$5,0))," +
    "r,FILTER(INDEX(t,n,{4,2,7,8,9,13,10}),keep,`"No new cases`")," +
    "IF(ROWS(r)>$MaxList,INDEX(r,SEQUENCE($MaxList),SEQUENCE(1,7)),r))"
  $end = 25 + $MaxList
  $rp.Range("B25:B$($end - 1)").NumberFormat = 'd mmm yyyy'
  $rp.Range("B25:H$($end - 1)").HorizontalAlignment = -4131
  $rp.Range("B$end").Formula2 = "=IF(`$C`$19>$MaxList,`"... and `"&(`$C`$19-$MaxList)&`" more: see the `"&LEFT(`$C`$4,3)&`" sheet.`",`"`")"
  $rp.Range("B$end").Font.Italic = $true

  # One A4 page, portrait. Page setup needs a printer driver that answers:
  # with an offline network printer as the default every setting fails, so
  # retry with Microsoft Print to PDF (in this hidden Excel only; the Windows
  # default printer is not changed).
  function SetUpPage {
    $xl.PrintCommunication = $false
    $ps = $rp.PageSetup
    $ps.PrintArea = "`$A`$1:`$H`$$end"
    $ps.Orientation = 1; $ps.PaperSize = 9
    $ps.Zoom = $false; $ps.FitToPagesWide = 1; $ps.FitToPagesTall = 1
    $ps.CenterHorizontally = $true
    $ps.LeftMargin = $xl.CentimetersToPoints(1.5); $ps.RightMargin = $xl.CentimetersToPoints(1.5)
    $ps.TopMargin = $xl.CentimetersToPoints(1.5); $ps.BottomMargin = $xl.CentimetersToPoints(1.5)
    $ps.CenterFooter = 'Printed &D'
    $xl.PrintCommunication = $true
  }
  try { SetUpPage } catch {
    $xl.PrintCommunication = $true
    $port = ((Get-ItemProperty 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Devices').'Microsoft Print to PDF' -split ',')[1]
    $xl.ActivePrinter = "Microsoft Print to PDF on $port"
    SetUpPage
  }
  $rp.Range('C4').Select() | Out-Null

  # start-here sheet, first, from docs/start-here.md (text after the --- line).
  if (HasSheet 'Start here') { $sh = Sheet 'Start here'; $sh.Cells.Clear() }
  else { $sh = $wb.Worksheets.Add($wb.Worksheets.Item(1)); $sh.Name = 'Start here' }
  $lines = (Get-Content $StartHere -Encoding UTF8)
  $lines = $lines[([array]::IndexOf($lines, '---') + 1)..($lines.Count - 1)]
  # Join wrapped markdown lines into one paragraph per row.
  $rows = @(); $buf = ''
  foreach ($l in $lines) {
    if ($l -match '^\s*$') { if ($buf) { $rows += $buf; $buf = '' }; $rows += ''; continue }
    if ($l -match '^\*\*[^*]+\*\*$') {   # heading: its own row
      if ($buf) { $rows += $buf; $buf = '' }; $rows += $l.Trim(); continue
    }
    if ($l -match '^- ' -and $buf) { $rows += $buf; $buf = '' }
    $buf = if ($buf) { "$buf $($l.Trim())" } else { $l.Trim() }
  }
  if ($buf) { $rows += $buf }
  while ($rows.Count -and $rows[0] -eq '') { $rows = $rows[1..($rows.Count - 1)] }
  $sh.Columns('A').ColumnWidth = 110
  $r = 1; $prevBlank = $false
  foreach ($row in $rows) {
    if ($row -eq '') { if (-not $prevBlank) { $r++ }; $prevBlank = $true; continue }
    $prevBlank = $false
    $bold = $row -match '^\*\*[^*]+\*\*$'
    # [char]0x2022 is the bullet. Kept out of the file as a literal: Windows
    # PowerShell reads a .ps1 without a BOM as Windows-1252, which turned it into
    # 'a-euro-cent' on the Start here sheet.
    $text = ($row -replace '\*\*', '' -replace '`', '' -replace '^- ', "$([char]0x2022)  ")
    $c = $sh.Cells.Item($r, 1); $c.Value2 = $text
    $c.WrapText = $true; $c.VerticalAlignment = -4160
    if ($bold) { $c.Font.Bold = $true; $c.Font.Size = 12 }
    if ($r -eq 1) { $c.Font.Size = 16 }
    $r++
  }
  $sh.Activate(); $xl.ActiveWindow.DisplayGridlines = $false; $sh.Range('A1').Select() | Out-Null

  # --- save main (unprotected) -------------------------------------------------
  $xl.Calculation = -4105
  $xl.CalculateFull()
  $wb.Save()
  Write-Output "Saved $Main"

  # --- protect and save as the share copy ----------------------------------------
  # No password: this stops accidents, not determined users. The owner can
  # unprotect from the Review tab.
  $d.Range("A2:J$LastRow").Locked = $false
  $d.Range('A1:M1').AutoFilter() | Out-Null
  $t.Range('B2:B1000').Locked = $false
  $t.Range("A$($n+2):A1000").Locked = $false   # so IPC can add the next year's months
  (Sheet 'Notes').Range('G6').Locked = $false               # A6 stays locked: it mirrors the report
  $rp.Range('C3:C4').Locked = $false                         # report year and month
  $Lst.Range("A2:C$ListEnd,E2:E$ListEnd").Locked = $false   # starter lists + organism map
  function Protect($ws, $filter) {
    # Protect(Password, DrawingObjects, Contents, Scenarios, UserInterfaceOnly,
    #   AllowFormattingCells, AllowFormattingColumns, AllowFormattingRows,
    #   AllowInsertingColumns, AllowInsertingRows, AllowInsertingHyperlinks,
    #   AllowDeletingColumns, AllowDeletingRows, AllowSorting, AllowFiltering)
    # DrawingObjects off so charts can still be selected and copied into reports.
    $ws.Protect($Missing, $false, $true, $true, $false, $false, $true, $true,
                $false, $false, $false, $false, $false, $false, $filter)
  }
  foreach ($ws in $wb.Worksheets) {
    if ($ws.Name -eq 'Isolates') { Protect $ws $true } else { Protect $ws $false }
  }
  $wb.Protect($Missing, $true, $false)   # structure
  (Sheet 'Start here').Activate()
  $wb.SaveAs($Share, 51)
  Write-Output "Saved $Share"
}
finally {
  if ($wb) { $wb.Close($false) }
  $xl.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
