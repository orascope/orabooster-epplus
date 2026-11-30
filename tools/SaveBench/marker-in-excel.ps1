# Reads the marker colours of the charts of issue70_marker_colour.xlsx back from Excel.
#   powershell -ExecutionPolicy Bypass -File marker-in-excel.ps1 -Path <issue70_marker_colour.xlsx from "SaveBench issues">
# Per chart and series: the marker fill, the marker border and the line, as RRGGBB ("auto" when Excel uses the automatic colour).
# What the sample sets: Line series 1 fill, border and line 2E7D32; series 2 fill C62828; Radar series 1 fill 1565C0.
# Excel runs hidden; only the Excel process started here is closed.
param([Parameter(Mandatory = $true)][string]$Path)

function Format-Rgb($bgr) {
    # Excel gives a colour as blue * 65536 + green * 256 + red; an automatic marker colour is -1 or 16777215 with the index "auto"
    $v = [int]$bgr
    if ($v -lt 0) { return 'auto' }
    return '{0:X2}{1:X2}{2:X2}' -f ($v -band 0xFF), (($v -shr 8) -band 0xFF), (($v -shr 16) -band 0xFF)
}

# The process id of the Excel started here is taken from its window handle, so that only that Excel is closed at the end
# (issue #80: every Excel process started after the script was closed, also one the user opened in the meantime).
Add-Type -Namespace SaveBenchExcel -Name Win -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);'
$xl = New-Object -ComObject Excel.Application
[uint32]$excelPid = 0
try { [void][SaveBenchExcel.Win]::GetWindowThreadProcessId([IntPtr][long]$xl.Hwnd, [ref]$excelPid) } catch { $excelPid = 0 }
$xl.Visible = $false
$xl.DisplayAlerts = $false
$failed = 0
try {
    $wb = $xl.Workbooks.Open($Path)
    while (-not $xl.Ready) { Start-Sleep -Milliseconds 200 }
    foreach ($ws in $wb.Worksheets) {
        foreach ($co in $ws.ChartObjects()) {
            $ch = $co.Chart
            for ($i = 1; $i -le $ch.SeriesCollection().Count; $i++) {
                $s = $ch.SeriesCollection($i)
                $fill = if ($s.MarkerBackgroundColorIndex -eq -4105) { 'auto' } else { Format-Rgb $s.MarkerBackgroundColor }
                $border = if ($s.MarkerForegroundColorIndex -eq -4105) { 'auto' } else { Format-Rgb $s.MarkerForegroundColor }
                $line = '-'
                try { if ($s.Format.Line.Visible) { $line = Format-Rgb $s.Format.Line.ForeColor.RGB } } catch { }
                "{0,-8} type {1,4}  series {2}  marker fill {3,-6} border {4,-6} line {5}" -f $co.Name, $ch.ChartType, $i, $fill, $border, $line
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
    Start-Sleep -Seconds 1
    if ($excelPid -gt 0) {
        $left = Get-Process -Id $excelPid -ErrorAction SilentlyContinue
        if ($left -and $left.ProcessName -eq 'EXCEL') { Stop-Process -Id $excelPid -Force }
    }
}
exit $failed
