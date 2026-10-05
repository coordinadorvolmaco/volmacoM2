param(
    [Parameter(Mandatory=$true)][string]$FilePath
)

$ErrorActionPreference = "Stop"

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    $wb = $excel.Workbooks.Open($FilePath, 0, $true)
    $ws = $wb.Worksheets.Item("PROGRAMACION")
    $tbl = $ws.ListObjects.Item("Tabla6")
    $n = $tbl.ListRows.Count
    Write-Host "FILE: $FilePath"
    Write-Host "ListRows.Count: $n"

    $from = $n - 44
    if ($from -lt 1) { $from = 1 }
    for ($i = $from; $i -le $n; $i++) {
        $r = $tbl.ListRows.Item($i).Range
        $fe = $r.Cells.Item(1,9).Value2
        Write-Host ("row=$i | " + [string]$r.Cells.Item(1,8).Value2 + " | " + [string]$r.Cells.Item(1,4).Value2 + " | " + [string]$r.Cells.Item(1,13).Value2 + " | " + [string]$r.Cells.Item(1,2).Value2 + " | fe=" + $fe)
    }

    foreach ($sh in $wb.Worksheets) {
        foreach ($lo in $sh.ListObjects) {
            if ($lo.Name -eq "Vehiculos") {
                $pc = $lo.ListColumns.Item("PLACA").Index
                foreach ($lr in $lo.ListRows) {
                    $v = ([string]$lr.Range.Cells.Item(1,$pc).Value2).Trim().ToUpper()
                    if ($v -eq "SNO428" -or $v -eq "SRO428" -or $v -eq "SNO468" -or $v -eq "WFB877" -or $v -eq "AEB707") { Write-Host "VEHICULO: $v" }
                }
            }
            if ($lo.Name -eq "Empresa") {
                $ec = $lo.ListColumns.Item("Empresa").Index
                $nc = $lo.ListColumns.Item("Nit-CC").Index
                foreach ($lr in $lo.ListRows) {
                    $v = [string]$lr.Range.Cells.Item(1,$ec).Value2
                    if ($v.ToUpper().Contains("GIN") -or $v.ToUpper().Contains("OZANAM") -or $v.ToUpper().Contains("CALCULO")) { Write-Host ("EMPRESA: [" + $v + "] nit=[" + [string]$lr.Range.Cells.Item(1,$nc).Value2 + "]") }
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
