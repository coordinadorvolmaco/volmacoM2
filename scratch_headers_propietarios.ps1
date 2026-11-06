param([Parameter(Mandatory=$true)][string]$FilePath)
$ErrorActionPreference = "Stop"
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $wb = $excel.Workbooks.Open($FilePath, 0, $true)
    foreach ($sh in $wb.Worksheets) {
        foreach ($lo in $sh.ListObjects) {
            if ($lo.Name -eq "Propietarios" -or $lo.Name -eq "Vehiculos") {
                $hdr = @(); foreach ($c in $lo.HeaderRowRange.Cells) { $hdr += [string]$c.Value2 }
                Write-Host ($lo.Name + " (" + $lo.ListRows.Count + " filas): " + ($hdr -join " | "))
                if ($lo.Name -eq "Propietarios") {
                    $r = $lo.ListRows.Item(5).Range
                    $o = @(); foreach ($c in 1..[Math]::Min(16, $lo.ListColumns.Count)) { $o += [string]$r.Cells.Item(1,$c).Text }
                    Write-Host ("muestra fila 5: " + ($o -join " | "))
                }
            }
        }
    }
    $wb.Close($false)
} finally {
    Start-Sleep -Milliseconds 800
    try { $excel.Quit() } catch {}
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {}
    [System.GC]::Collect(); [System.GC]::WaitForPendingFinalizers()
}
Write-Host "DONE"
