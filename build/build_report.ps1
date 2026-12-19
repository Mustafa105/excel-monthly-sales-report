<#
  build_report.ps1
  Builds Monthly_Sales_Report.xlsx from scratch through Excel automation (COM):
    1. adds the Power Query queries in ..\powerquery and loads them to tables
    2. writes the report sheet (selectors, KPI block, 13-month trend, top 10)
    3. adds a native Excel chart and conditional formatting
    4. refreshes, recalculates and saves

  Requirements: Windows, Excel 365 (dynamic arrays), SQL Server with the
  RetailAnalytics database (see retail-sales-kpi-analysis) and sql\report_source_views.sql.

  Usage:  powershell -ExecutionPolicy Bypass -File build\build_report.ps1
#>
param(
    [string]$RepoDir = (Split-Path -Parent $PSScriptRoot),
    [string]$OutFile = "Monthly_Sales_Report.xlsx"
)
$ErrorActionPreference = 'Stop'
$out = Join-Path $RepoDir $OutFile
if (Test-Path $out) { Remove-Item $out }

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$miss = [Type]::Missing

try {
    $wb = $xl.Workbooks.Add()
    while ($wb.Worksheets.Count -lt 5) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
    $names = 'Report', 'Data_Country', 'Data_Total', 'Lists', 'About'
    for ($i = 1; $i -le 5; $i++) { $wb.Worksheets.Item($i).Name = $names[$i - 1] }
    $rep = $wb.Worksheets.Item('Report')

    # ---------------------------------------------------------------- Power Query
    function Add-QueryTable($qName, $sheetName, $tblName) {
        $m = Get-Content -Raw (Join-Path $RepoDir "powerquery\$qName.pq")
        [void]$wb.Queries.Add($qName, $m)
        $ws = $wb.Worksheets.Item($sheetName)
        $conn = "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=`$Workbook`$;Location=$qName;Extended Properties=`"`""
        $lo = $ws.ListObjects.Add(0, $conn, $miss, 1, $ws.Range('A1'))
        $lo.Name = $tblName
        $qt = $lo.QueryTable
        $qt.CommandType = 2
        $qt.CommandText = "SELECT * FROM [$qName]"
        $qt.BackgroundQuery = $false
        $qt.RefreshOnFileOpen = $false
        [void]$qt.Refresh($false)
        $lo.TableStyle = 'TableStyleLight1'
        return $lo
    }
    $loC = Add-QueryTable 'qCountry'   'Data_Country' 'tblCountry'
    $loT = Add-QueryTable 'qTotal'     'Data_Total'   'tblTotal'
    $loL = Add-QueryTable 'qCountries' 'Lists'        'tblCountries'

    foreach ($lo in $loC, $loT) {
        $lo.ListColumns.Item('month_start').DataBodyRange.NumberFormat = 'mmm yyyy'
        $lo.ListColumns.Item('revenue').DataBodyRange.NumberFormat = '#,##0'
        $lo.ListColumns.Item('returned_value').DataBodyRange.NumberFormat = '#,##0'
        [void]$lo.Range.Columns.AutoFit()
    }

    # ---------------------------------------------------------------- helpers
    # V(field, monthCell): value of a measure for the selected country in a month
    function V($field, $month) {
        "IF(`$C`$6=""All countries"",SUMIFS(tblTotal[$field],tblTotal[month_start],$month)," +
        "SUMIFS(tblCountry[$field],tblCountry[month_start],$month,tblCountry[country],`$C`$6))"
    }
    function Set-F($addr, $formula) { $rep.Range([string]$addr).Formula2 = [string]$formula }
    $navy = 0x5A3A1F  # BGR for #1F3A5A
    $sel  = '$C$5'

    $xl.ActiveWindow.DisplayGridlines = $true
    $rep.Activate()
    $xl.ActiveWindow.DisplayGridlines = $false
    $rep.Cells.Font.Name = 'Calibri'
    $rep.Cells.Font.Size = 11
    $rep.Columns.Item(1).ColumnWidth = 2

    # ---------------------------------------------------------------- header + selectors
    $rep.Range('B2').Value2 = 'Monthly Sales Report'
    $rep.Range('B2').Font.Size = 20; $rep.Range('B2').Font.Bold = $true
    $rep.Range('B2').Font.Color = $navy
    $rep.Range('B3').Value2 = 'Source: SQL Server (RetailAnalytics) via Power Query.  Data > Refresh All updates every number on this page.'
    $rep.Range('B3').Font.Color = 0x666666; $rep.Range('B3').Font.Italic = $true

    $rep.Range('B5').Value2 = 'Month'
    $rep.Range('B6').Value2 = 'Country'
    $rep.Range('B5:B6').Font.Bold = $true
    Set-F 'C5' '=MAX(tblTotal[month_start])'          # default = latest month
    $rep.Range('C5').Value2 = $rep.Range('C5').Value2  # keep as a value the user can change
    $rep.Range('C5').NumberFormat = 'mmm yyyy'
    $rep.Range('C6').Value2 = 'All countries'
    $inp = $rep.Range('C5:C6')
    $inp.Interior.Color = 0xD6F4FF   # light yellow input cells
    $inp.Borders.LineStyle = 1; $inp.Borders.Color = 0xB0B0B0
    $inp.HorizontalAlignment = -4108
    $dv = $rep.Range('C5').Validation; $dv.Delete()
    [void]$dv.Add(3, 1, 1, '=INDIRECT("tblTotal[month_start]")')
    $dv = $rep.Range('C6').Validation; $dv.Delete()
    [void]$dv.Add(3, 1, 1, '=INDIRECT("tblCountries[country]")')
    $rep.Range('E5').Value2 = '<- pick a month and a country'
    $rep.Range('E5').Font.Color = 0x999999

    # ---------------------------------------------------------------- KPI block
    $rep.Range('B8').Value2 = 'KPI'
    Set-F 'C8' "=TEXT($sel,""mmm yyyy"")"
    Set-F 'D8' "=TEXT(EDATE($sel,-1),""mmm yyyy"")"
    Set-F 'E8' "=TEXT(EDATE($sel,-12),""mmm yyyy"")"
    $rep.Range('F8').Value2 = 'vs prev. month'
    $rep.Range('G8').Value2 = 'vs last year'

    $kpis = @(
        @{ r = 9;  label = 'Revenue (GBP)';       field = 'revenue' },
        @{ r = 10; label = 'Orders';              field = 'orders' },
        @{ r = 11; label = 'Average order value'; field = $null },
        @{ r = 12; label = 'Active customers';    field = 'customers' },
        @{ r = 13; label = 'Units sold';          field = 'units' },
        @{ r = 14; label = 'Returned value (GBP)';field = 'returned_value' },
        @{ r = 15; label = 'Return rate';         field = $null }
    )
    $months = @{ C = $sel; D = "EDATE($sel,-1)"; E = "EDATE($sel,-12)" }
    foreach ($k in $kpis) {
        $r = $k.r
        $rep.Range("B$r").Value2 = [string]$k.label
        foreach ($col in 'C', 'D', 'E') {
            if ($k.field) { Set-F "$col$r" ("=" + (V $k.field $months[$col])) }
            elseif ($r -eq 11) { Set-F "$col$r" "=IFERROR(${col}9/${col}10,0)" }
            else { Set-F "$col$r" "=IFERROR(${col}14/${col}9,0)" }
        }
        if ($r -eq 15) {
            Set-F "F$r" '=IF(D15=0,"n/a",(C15-D15)*100)'
            Set-F "G$r" '=IF(E15=0,"n/a",(C15-E15)*100)'
        } else {
            Set-F "F$r" "=IF(D$r=0,""n/a"",C$r/D$r-1)"
            Set-F "G$r" "=IF(E$r=0,""n/a"",C$r/E$r-1)"
        }
    }
    $rep.Range('C9:E10,C12:E14').NumberFormat = '#,##0;-#,##0;"-"'
    $rep.Range('C11:E11').NumberFormat = '#,##0.00;-#,##0.00;"-"'
    $rep.Range('C15:E15').NumberFormat = '0.00%;-0.00%;"-"'
    $rep.Range('F9:G14').NumberFormat = '+0.0%;-0.0%;0.0%'
    $rep.Range('F15:G15').NumberFormat = '+0.00" pp";-0.00" pp";0.00" pp"'
    $rep.Range('C8:G15').HorizontalAlignment = -4152

    # green = good, red = bad (for return rate an increase is bad)
    $good = 0x2E8B00; $bad = 0x2828C8
    foreach ($spec in @(@('F9:G14', $good, $bad), @('F15:G15', $bad, $good))) {
        $rng = $rep.Range($spec[0])
        $fc = $rng.FormatConditions.Add(1, 5, '=0'); $fc.Font.Color = $spec[1]   # > 0
        $fc = $rng.FormatConditions.Add(1, 6, '=0'); $fc.Font.Color = $spec[2]   # < 0
    }

    # ---------------------------------------------------------------- 13-month trend
    $rep.Range('B18').Value2 = 'Last 13 months'
    $hdr = 'Month', 'Revenue (GBP)', 'Orders', 'Avg order value', 'Return rate'
    for ($i = 0; $i -lt 5; $i++) { $rep.Cells.Item(19, 2 + $i).Value2 = [string]$hdr[$i] }
    for ($i = 0; $i -le 12; $i++) {
        $r = 20 + $i
        Set-F "B$r" "=EDATE($sel,$($i - 12))"
        Set-F "C$r" ("=" + (V 'revenue' "`$B$r"))
        Set-F "D$r" ("=" + (V 'orders' "`$B$r"))
        Set-F "E$r" "=IFERROR(C$r/D$r,0)"
        Set-F "F$r" ("=IFERROR(" + (V 'returned_value' "`$B$r") + "/C$r,0)")
    }
    $rep.Range('B20:B32').NumberFormat = 'mmm yyyy'
    $rep.Range('C20:D32').NumberFormat = '#,##0;-#,##0;"-"'
    $rep.Range('E20:E32').NumberFormat = '#,##0.00;-#,##0.00;"-"'
    $rep.Range('F20:F32').NumberFormat = '0.0%;-0.0%;"-"'
    $rep.Range('B32:F32').Font.Bold = $true
    $db = $rep.Range('C20:C32').FormatConditions.AddDatabar()
    $db.BarColor.Color = 0xE07D25
    $db.MinPoint.Modify(0, 0)

    # ---------------------------------------------------------------- top 10 countries
    $rep.Range('I8').Value2 = 'Top 10 countries (selected month)'
    $rep.Range('I9').Value2 = '#'; $rep.Range('J9').Value2 = 'Country'
    $rep.Range('K9').Value2 = 'Revenue (GBP)'; $rep.Range('L9').Value2 = 'Share'
    Set-F 'J10' "=TAKE(SORTBY(FILTER(tblCountry[country],tblCountry[month_start]=$sel),FILTER(tblCountry[revenue],tblCountry[month_start]=$sel),-1),10)"
    Set-F 'I10' '=SEQUENCE(ROWS(J10#))'
    Set-F 'K10' "=SUMIFS(tblCountry[revenue],tblCountry[month_start],$sel,tblCountry[country],J10#)"
    Set-F 'L10' "=K10#/SUMIFS(tblTotal[revenue],tblTotal[month_start],$sel)"
    $rep.Range('K10:K19').NumberFormat = '#,##0'
    $rep.Range('L10:L19').NumberFormat = '0.0%'
    $rep.Range('I10:I19').HorizontalAlignment = -4108

    # ---------------------------------------------------------------- styling of blocks
    foreach ($h in 'B8:G8', 'B19:F19', 'I9:L9') {
        $rg = $rep.Range($h)
        $rg.Interior.Color = $navy; $rg.Font.Color = 0xFFFFFF; $rg.Font.Bold = $true
    }
    foreach ($t in 'B18', 'I8') { $rep.Range($t).Font.Bold = $true; $rep.Range($t).Font.Size = 13; $rep.Range($t).Font.Color = $navy }
    foreach ($b in 'B9:G15', 'B20:F32', 'I10:L19') {
        $bd = $rep.Range($b).Borders.Item(12)  # inside horizontal
        $bd.LineStyle = 1; $bd.Color = 0xE6E6E6
        $bd = $rep.Range($b).Borders.Item(9)   # bottom
        $bd.LineStyle = 1; $bd.Color = 0xBFBFBF
    }
    $rep.Columns.Item(2).ColumnWidth = 24
    foreach ($c in 3..7) { $rep.Columns.Item($c).ColumnWidth = 15 }
    $rep.Columns.Item(8).ColumnWidth = 3
    $rep.Columns.Item(9).ColumnWidth = 4
    $rep.Columns.Item(10).ColumnWidth = 18
    $rep.Columns.Item(11).ColumnWidth = 15
    $rep.Columns.Item(12).ColumnWidth = 9

    # ---------------------------------------------------------------- native chart
    $top = $rep.Range('I22').Top; $left = $rep.Range('I22').Left
    $cw = $rep.Range('I22:L22').Width; $chh = $rep.Range('I22:I32').Height
    $co = $rep.ChartObjects().Add($left, $top, $cw, $chh)
    $ch = $co.Chart
    $ch.ChartType = 65   # xlLineMarkers
    [void]$ch.SetSourceData($rep.Range('B19:C32'))
    $ch.HasTitle = $true
    $ch.ChartTitle.Text = 'Revenue, last 13 months'
    $ch.ChartTitle.Font.Size = 12
    $ch.HasLegend = $false
    $s = $ch.SeriesCollection(1)
    $s.Format.Line.ForeColor.RGB = 0xE07D25
    $s.Format.Line.Weight = 2
    $s.MarkerStyle = 8; $s.MarkerSize = 5
    $s.MarkerBackgroundColor = 0xE07D25; $s.MarkerForegroundColor = 0xE07D25
    $ax = $ch.Axes(2); $ax.TickLabels.NumberFormat = '#,##0,"k"'; $ax.MajorGridlines.Format.Line.ForeColor.RGB = 0xE6E6E6
    $ch.Axes(1).TickLabels.NumberFormat = 'mmm yy'

    # ---------------------------------------------------------------- About sheet
    $ab = $wb.Worksheets.Item('About')
    $lines = @(
        @('About this report', 'h'),
        @('Purpose', 'b'),
        @('One-page monthly sales report that refreshes from SQL Server in one click, replacing a manual copy-paste process.', ''),
        @('How to use', 'b'),
        @('1. On the Report sheet, pick a month (C5) and a country (C6) from the drop-downs.', ''),
        @('2. To load new data: Data > Refresh All. Queries: qCountry, qTotal, qCountries (Data > Queries & Connections).', ''),
        @('3. If your SQL Server name is not localhost\SQLEXPRESS, edit the Source step of qCountry and qTotal.', ''),
        @('KPI definitions (same as the SQL views in retail-sales-kpi-analysis)', 'b'),
        @('Revenue = sum of quantity x unit price on valid product sales (no postage, fees, cancellations or same-day reversals).', ''),
        @('Orders = distinct invoices.   Average order value = Revenue / Orders.', ''),
        @('Active customers = distinct known customer IDs with at least one order in the month.', ''),
        @('Return rate = value of cancelled product lines / Revenue.  Changes in return rate are shown in percentage points (pp).', ''),
        @('Data', 'b'),
        @('UCI Online Retail II (CC BY 4.0), full months Dec 2009 - Nov 2011. Customer counts exclude lines without a customer ID (22.8% of rows).', ''),
        @('Why two data tables?', 'b'),
        @('Distinct customers cannot be added up across countries, so "All countries" reads tblTotal and single countries read tblCountry.', '')
    )
    $r = 2
    foreach ($ln in $lines) {
        $c = $ab.Cells.Item($r, 2); $c.Value2 = [string]$ln[0]
        if ($ln[1] -eq 'h') { $c.Font.Size = 18; $c.Font.Bold = $true; $c.Font.Color = $navy; $r++ }
        elseif ($ln[1] -eq 'b') { $c.Font.Bold = $true; $r += 0 ; $ab.Rows.Item($r).RowHeight = 22; $c.VerticalAlignment = -4107 }
        $r++
    }
    $ab.Columns.Item(1).ColumnWidth = 2
    $ab.Activate(); $xl.ActiveWindow.DisplayGridlines = $false

    # ---------------------------------------------------------------- finish
    $wb.Worksheets.Item('Lists').Visible = 0          # hidden helper sheet
    $rep.Activate(); $rep.Range('C5').Select()
    $xl.CalculateFull()
    $wb.SaveAs($out, 51)
    Write-Output "Saved $out"
}
finally {
    if ($wb) { $wb.Close($false) }
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}

# Excel stores the absolute folder the file was saved from (x15ac:absPath).
# Remove it so the published workbook does not reveal local paths.
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$zip = [IO.Compression.ZipFile]::Open($out, 'Update')
try {
    $entry  = $zip.GetEntry('xl/workbook.xml')
    $reader = New-Object IO.StreamReader($entry.Open())
    $xml    = $reader.ReadToEnd(); $reader.Close()
    $clean  = [regex]::Replace($xml, '<mc:AlternateContent[^>]*>(?:(?!</mc:AlternateContent>).)*?x15ac:absPath(?:(?!</mc:AlternateContent>).)*</mc:AlternateContent>', '')
    if ($clean -ne $xml) {
        $entry.Delete()
        $new = $zip.CreateEntry('xl/workbook.xml')
        $w = New-Object IO.StreamWriter($new.Open(), (New-Object Text.UTF8Encoding($false)))
        $w.Write($clean); $w.Close()
        Write-Output 'Removed local save path from workbook.xml'
    }
}
finally { $zip.Dispose() }
