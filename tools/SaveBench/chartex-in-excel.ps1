# Opens a workbook in Excel (hidden, through COM) and prints the charts of Excel 2016 in it as Excel reads them: the sheet, the
# name, the chart type (118 histogram, 122 Pareto, 121 box and whisker, 119 waterfall, 117 treemap, 120 sunburst, 123 funnel),
# the title, and for each series its fill as RRGGBB.
#   powershell -ExecutionPolicy Bypass -File chartex-in-excel.ps1 -Path <issue73_chartex_colours.xlsx from "SaveBench issues"> [-ExportDir <folder>]
# -ExportDir: every chart is also saved there as <sheet>_<chart name>.png, as Excel draws it. The line of a Pareto chart is not a
#   series of the object model of Excel, and the outline of a series of these charts is not read back reliably, so both can
#   only be seen in the pictures.
# What the sample of #73 and #83 sets, on both sheets: the first series of every chart 2E7D32; the second series of the box and
# whisker chart C62828; the line of the Pareto chart C62828 (in the picture). On the sheet Outlines (#83) the box and whisker
# series also have an outline in the colour of their fill (whiskers, median line and mean marker like the box), and the other
# charts a black outline; on the sheet Colours the whiskers of the box and whisker chart keep the automatic colours.
# A workbook that Excel would have to repair does not open with alerts off: "opened" means no repair.
# Only the Excel process started here is closed: its process id is taken from its window handle, so that an Excel the user
# starts in the meantime is not touched. If the id can not be found, no process is closed.
param([Parameter(Mandatory = $true)][string]$Path, [string]$ExportDir = '')
Add-Type -Namespace ChartExInExcel -Name Win -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);'

function Format-Rgb($bgr) {
    # Excel gives a colour as blue * 65536 + green * 256 + red
    $v = [int]$bgr
    if ($v -lt 0) { return 'auto' }
    return '{0:X2}{1:X2}{2:X2}' -f ($v -band 0xFF), (($v -shr 8) -band 0xFF), (($v -shr 16) -band 0xFF)
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.ScreenUpdating = $false
$xl.AutomationSecurity = 3
[uint32]$excelPid = 0
try { [void][ChartExInExcel.Win]::GetWindowThreadProcessId([IntPtr][long]$xl.Hwnd, [ref]$excelPid) } catch { $excelPid = 0 }
$failed = 0
try {
    try { $wb = $xl.Workbooks.Open($Path) } catch { "{0}: DID NOT OPEN" -f (Split-Path $Path -Leaf); exit 1 }
    while (-not $xl.Ready) { Start-Sleep -Milliseconds 200 }
    $charts = 0
    foreach ($ws in $wb.Worksheets) { foreach ($shape in $ws.Shapes) { if ($shape.HasChart) { $charts++ } } }
    "{0}: opened, {1} charts" -f (Split-Path $Path -Leaf), $charts
    foreach ($ws in $wb.Worksheets) {
        foreach ($shape in $ws.Shapes) {
            if (-not $shape.HasChart) { continue }
            $ch = $shape.Chart
            $title = ''
            try { if ($ch.HasTitle) { $title = $ch.ChartTitle.Text } } catch { }
            $count = 0
            try { $count = $ch.FullSeriesCollection().Count } catch { try { $count = $ch.SeriesCollection().Count } catch { } }
            "  {0} / {1}: type {2}, title [{3}], {4} series" -f $ws.Name, $shape.Name, $ch.ChartType, $title, $count
            for ($i = 1; $i -le $count; $i++) {
                $fill = '-'; $name = ''
                try {
                    $s = $ch.FullSeriesCollection($i)
                    try { $name = $s.Name } catch { }
                    try { if ($s.Format.Fill.Visible) { $fill = Format-Rgb $s.Format.Fill.ForeColor.RGB } } catch { $fill = '?' }
                } catch { $name = 'not readable' }
                "    series {0} [{1}]: fill {2}" -f $i, $name, $fill
            }
            if ($ExportDir -ne '') {
                $png = Join-Path $ExportDir ($ws.Name + '_' + $shape.Name + '.png')
                if ($ch.Export($png)) { "    picture: $png" } else { "    picture: NOT EXPORTED" }
            }
        }
    }
    $wb.Close($false)
} catch {
    "ERROR $($_.Exception.Message)"
    $failed = 1
} finally {
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    Start-Sleep -Seconds 2
    if ($excelPid -gt 0) {
        $left = Get-Process -Id $excelPid -ErrorAction SilentlyContinue
        if ($left -and $left.ProcessName -eq 'EXCEL') { Stop-Process -Id $excelPid -Force }
    }
}
exit $failed
