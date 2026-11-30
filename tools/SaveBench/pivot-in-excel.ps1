# Opens a workbook in Excel (hidden, through COM) and prints every pivot table as Excel shows it after the refresh on load:
# its calculated fields, its data fields, its filters, and the cells of the table (labels and values, row by row).
#   powershell -ExecutionPolicy Bypass -File pivot-in-excel.ps1 -Path <xlsx>
# For the issue54_* (and later pivot) samples of "SaveBench issues". Only the Excel process started here is closed.
param([Parameter(Mandatory = $true)][string]$Path)
# The process id of the Excel started here is taken from its window handle, so that only that Excel is closed at the end
# (issue #80: every Excel process started after the script was closed, also one the user opened in the meantime).
Add-Type -Namespace SaveBenchExcel -Name Win -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);'
$xl = New-Object -ComObject Excel.Application
[uint32]$excelPid = 0
try { [void][SaveBenchExcel.Win]::GetWindowThreadProcessId([IntPtr][long]$xl.Hwnd, [ref]$excelPid) } catch { $excelPid = 0 }
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    try { $wb = $xl.Workbooks.Open($Path) } catch { "{0}: DID NOT OPEN" -f (Split-Path $Path -Leaf); exit 1 }
    # Excel refreshes the pivot tables when it opens the workbook and rejects calls while it is busy ("Call was rejected by
    # callee"): wait until it is ready, or the pivot tables are not listed.
    for ($i = 0; $i -lt 100; $i++) { try { if ($xl.Ready) { break } } catch { }; Start-Sleep -Milliseconds 300 }
    "{0}: opened" -f (Split-Path $Path -Leaf)
    foreach ($ws in $wb.Worksheets) {
        foreach ($pt in $ws.PivotTables()) {
            "  pivot table {0} on {1} at {2}" -f $pt.Name, $ws.Name, $pt.TableRange2.Address($false, $false)
            foreach ($f in $pt.CalculatedFields()) { "    calculated field {0} {1}" -f $f.Name, $f.Formula }
            $names = @(); foreach ($d in $pt.DataFields()) { $names += $d.Name }
            "    data fields: " + ($names -join ', ')
            foreach ($f in $pt.PivotFields()) {
                try { foreach ($flt in $f.PivotFilters) { "    filter on {0}: type {1} value [{2}]" -f $f.Name, $flt.FilterType, $flt.Value1 } } catch { }
            }
            $range = $pt.TableRange2
            for ($r = 1; $r -le $range.Rows.Count; $r++) {
                $cells = @()
                for ($c = 1; $c -le $range.Columns.Count; $c++) { $cells += [string]$range.Cells.Item($r, $c).Text }
                "    | " + ($cells -join ' | ')
            }
        }
    }
    $wb.Close($false)
} finally {
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    Start-Sleep -Seconds 2
    if ($excelPid -gt 0) {
        $left = Get-Process -Id $excelPid -ErrorAction SilentlyContinue
        if ($left -and $left.ProcessName -eq 'EXCEL') { Stop-Process -Id $excelPid -Force }
    }
}
