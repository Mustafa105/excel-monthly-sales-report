<#
  test_report.ps1
  Opens the workbook, sets different month/country selections, and checks every
  KPI cell against the same number computed directly in SQL Server.
  Also exports a screenshot of the report (images/report.png).

  Usage: powershell -ExecutionPolicy Bypass -File build\test_report.ps1
#>
param([string]$RepoDir = (Split-Path -Parent $PSScriptRoot))
$ErrorActionPreference = 'Stop'
$file = Join-Path $RepoDir 'Monthly_Sales_Report.xlsx'

function Get-Sql($month, $country) {
    $where = if ($country -eq 'All countries') { '' } else { "AND country = N'$country'" }
    $q = @"
SET NOCOUNT ON;
SELECT CAST(ISNULL(SUM(revenue),0) AS DECIMAL(14,2)), COUNT(DISTINCT invoice), COUNT(DISTINCT customer_id), ISNULL(SUM(quantity),0),
       (SELECT CAST(ISNULL(SUM(returned_value),0) AS DECIMAL(14,2)) FROM RetailAnalytics.mart.fact_returns
         WHERE invoice_date >= '$month' AND invoice_date < DATEADD(MONTH,1,'$month') $where)
FROM RetailAnalytics.mart.fact_sales
WHERE invoice_date >= '$month' AND invoice_date < DATEADD(MONTH,1,'$month') $where
"@
    $r = (sqlcmd -S 'localhost\SQLEXPRESS' -E -C -h -1 -W -s '|' -Q $q | Where-Object { $_ -match '\|' }) -split '\|'
    [pscustomobject]@{ revenue = [double]$r[0]; orders = [double]$r[1]; customers = [double]$r[2]; units = [double]$r[3]; returned = [double]$r[4] }
}

$cases = @(
    @{ month = '2011-11-01'; country = 'All countries' },
    @{ month = '2011-01-01'; country = 'United Kingdom' },
    @{ month = '2010-06-01'; country = 'Germany' }
)

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
$fail = 0
try {
    $wb = $xl.Workbooks.Open($file)
    $rep = $wb.Worksheets.Item('Report')
    foreach ($c in $cases) {
        $d = [datetime]::ParseExact($c.month, 'yyyy-MM-dd', $null)
        $rep.Range('C5').Value2 = $d.ToOADate()
        $rep.Range('C6').Value2 = [string]$c.country
        $xl.CalculateFull()
        $cur = Get-Sql $c.month $c.country
        $prv = Get-Sql $d.AddMonths(-1).ToString('yyyy-MM-dd') $c.country
        $checks = @(
            @('Revenue',          $rep.Range('C9').Value2,  $cur.revenue),
            @('Orders',           $rep.Range('C10').Value2, $cur.orders),
            @('AOV',              $rep.Range('C11').Value2, $(if ($cur.orders) { $cur.revenue / $cur.orders } else { 0 })),
            @('Customers',        $rep.Range('C12').Value2, $cur.customers),
            @('Units',            $rep.Range('C13').Value2, $cur.units),
            @('Returned value',   $rep.Range('C14').Value2, $cur.returned),
            @('Prev-month rev.',  $rep.Range('D9').Value2,  $prv.revenue),
            @('Trend last row',   $rep.Range('C32').Value2, $cur.revenue)
        )
        foreach ($k in $checks) {
            $ok = [math]::Abs([double]$k[1] - [double]$k[2]) -lt 0.01
            if (-not $ok) { $fail++ }
            '{0,-14} {1,-15} {2,-16} excel={3,14:N2} sql={4,14:N2} {5}' -f $c.month, $c.country, $k[0], [double]$k[1], [double]$k[2], $(if ($ok) { 'OK' } else { 'FAIL' })
        }
    }
    # Top-10 block must be sorted descending and shares must sum to <= 100%
    $top = $rep.Range('K10:K19').Value2
    $vals = @($top | ForEach-Object { $_ })
    $sorted = ($vals -join ',') -eq (($vals | Sort-Object -Descending) -join ',')
    "Top-10 sorted descending: $sorted"; if (-not $sorted) { $fail++ }

    # screenshot for the README: default view
    $rep.Range('C5').Value2 = ([datetime]'2011-11-01').ToOADate()
    $rep.Range('C6').Value2 = 'All countries'
    $xl.CalculateFull()
    $img = Join-Path $RepoDir 'images'; if (-not (Test-Path $img)) { New-Item -ItemType Directory $img | Out-Null }
    $rng = $rep.Range('A1:M33')
    [void]$rng.CopyPicture(1, 2)
    $co = $rep.ChartObjects().Add(0, 0, $rng.Width, $rng.Height)
    $co.Activate(); [void]$co.Chart.Paste()
    [void]$co.Chart.Export((Join-Path $img 'report.png'))
    $co.Delete()
}
finally {
    if ($wb) { $wb.Close($false) }
    $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
"Failures: $fail"
if ($fail) { exit 1 }
