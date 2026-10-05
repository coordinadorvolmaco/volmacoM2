param(
    [Parameter(Mandatory=$true)][string]$FilePath
)

$ErrorActionPreference = "Stop"

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    $wb = $excel.Workbooks.Open($FilePath)
    $ws = $wb.Worksheets.Item("PROGRAMACION")
    $tbl = $ws.ListObjects.Item("Tabla6")
    Write-Host "ListRows.Count:" $tbl.ListRows.Count

    foreach ($idx in @(6418,6419,6420,6449,6450)) {
        $r = $tbl.ListRows.Item($idx).Range
        $out = @()
        foreach ($c in 1..13) { $out += [string]$r.Cells.Item(1,$c).Text }
        Write-Host ("row=$idx | " + ($out -join " | "))
    }

    foreach ($sh in $wb.Worksheets) {
        foreach ($lo in $sh.ListObjects) {
            if ($lo.Name -eq "Empresa") {
                Write-Host "Empresa table found on sheet" $sh.Name "rows:" $lo.ListRows.Count
                $colIdx = $lo.ListColumns.Item("Empresa").Index
                foreach ($lr in $lo.ListRows) {
                    $v = [string]$lr.Range.Cells.Item(1,$colIdx).Value2
                    if ($v.ToUpper().Contains("GIN") -or $v.ToUpper().Contains("OZANAM")) {
                        $nit = [string]$lr.Range.Cells.Item(1,$lo.ListColumns.Item("Nit-CC").Index).Value2
                        Write-Host "  EMPRESA MATCH: [$v] nit=[$nit]"
                    }
                }
            }
        }
    }

    $wb.Close($false)
} finally {
    Start-Sleep -Milliseconds 1000
    $quitOk = $false
    for ($i = 0; $i -lt 5 -and -not $quitOk; $i++) {
        try { $excel.Quit(); $quitOk = $true } catch { Start-Sleep -Milliseconds 1000 }
    }
    try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {}
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}
Write-Host "DONE"
