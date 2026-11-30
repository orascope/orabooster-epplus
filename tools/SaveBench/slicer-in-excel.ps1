# Opens a workbook in Excel (hidden, through COM) and prints its slicer caches and slicers as Excel reads them: the cache name,
# the source (table and column), and for each slicer its name, caption, style, columns, sheet and position, the items that are
# selected, how many rows of the table are visible, and whether the table has an autofilter and shows its filter buttons.
#   powershell -ExecutionPolicy Bypass -File slicer-in-excel.ps1 -Path <xlsx> [-DeselectFirst]
# -DeselectFirst: for each table slicer with every item selected, the first item is deselected (as a click on the other
#   buttons does) and the visible rows are printed again. The workbook is not saved.
# For issue48_slicers.xlsx and issue76_slicer_no_filter_buttons.xlsx of "SaveBench issues".
# Only the Excel process started here is closed: its process id is taken from its window handle, so that an Excel the user
# starts in the meantime is not touched. If the id can not be found, no process is closed.
param([Parameter(Mandatory = $true)][string]$Path, [switch]$DeselectFirst)
Add-Type -Namespace SlicerInExcel -Name Win -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);'
function Get-VisibleRows($lo) {
    $visible = 0
    foreach ($row in $lo.DataBodyRange.Rows) { if (-not $row.EntireRow.Hidden) { $visible++ } }
    return $visible
}
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.AutomationSecurity = 3
[uint32]$excelPid = 0
try { [void][SlicerInExcel.Win]::GetWindowThreadProcessId([IntPtr][long]$xl.Hwnd, [ref]$excelPid) } catch { $excelPid = 0 }
try {
    try { $wb = $xl.Workbooks.Open($Path) } catch { "{0}: DID NOT OPEN" -f (Split-Path $Path -Leaf); exit 1 }
    "{0}: opened, {1} slicer caches" -f (Split-Path $Path -Leaf), $wb.SlicerCaches.Count
    foreach ($cache in $wb.SlicerCaches) {
        $source = ''
        try { $source = $cache.ListObject.Name + '[' + $cache.SourceName + ']' } catch { $source = $cache.SourceName }
        $selected = @()
        foreach ($item in $cache.SlicerItems) { if ($item.Selected) { $selected += $item.Name } }
        "  cache {0}: {1}, {2} items, selected: {3}" -f $cache.Name, $source, $cache.SlicerItems.Count, ($selected -join ', ')
        foreach ($s in $cache.Slicers) {
            "    slicer {0}: caption [{1}] style {2} columns {3} on {4} at {5:0},{6:0} size {7:0}x{8:0}" -f $s.Name, $s.Caption, $s.Style.Name, $s.NumberOfColumns, $s.Parent.Name, $s.Left, $s.Top, $s.Width, $s.Height
        }
        try {
            $lo = $cache.ListObject
            if ($null -eq $lo) { continue } # a slicer of a pivot table has no table
            "    table {0}: {1} of {2} rows visible, autofilter {3}, filter buttons {4}" -f $lo.Name, (Get-VisibleRows $lo), $lo.DataBodyRange.Rows.Count, $lo.ShowAutoFilter, $lo.ShowAutoFilterDropDown
            if ($DeselectFirst -and $cache.SlicerItems.Count -gt 1 -and $selected.Count -eq $cache.SlicerItems.Count) {
                $firstItem = $cache.SlicerItems.Item(1)
                $firstItem.Selected = $false
                "    without {0}: {1} of {2} rows visible" -f $firstItem.Name, (Get-VisibleRows $lo), $lo.DataBodyRange.Rows.Count
                $cache.ClearManualFilter()
            }
        } catch { }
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
