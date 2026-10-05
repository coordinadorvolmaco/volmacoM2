param(
    [Parameter(Mandatory=$true)][string]$FilePath
)

$ErrorActionPreference = "Stop"

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

$nitFormula = '=_xlfn.XLOOKUP(Tabla6[[#This Row],[CLIENTE]],Empresa[Empresa],Empresa[Nit-CC],"ahh")'
$provFormula = '=VLOOKUP(_xlfn.XLOOKUP(Tabla6[[#This Row],[PLACA]],Vehiculos[PLACA],Vehiculos[IdPropietarios],"AHH",0,1),Propietarios[[IdPropietarios]:[Apellidos]],14,FALSE)'

try {
    $wb = $excel.Workbooks.Open($FilePath)
    $ws = $wb.Worksheets.Item("PROGRAMACION")
    $tbl = $ws.ListObjects.Item("Tabla6")

    $n0 = $tbl.ListRows.Count
    Write-Host "Initial ListRows.Count: $n0"
    if ($n0 -ne 6469) { $wb.Close($false); throw "Expected 6469 rows, found $n0" }

    $newRow = $tbl.ListRows.Add()
    $rng = $newRow.Range
    $arr = New-Object 'object[,]' 1,13
    $arr[0,0] = [double]46294.0
    $arr[0,1] = "CONSTRUCTORA CAPITAL MEDELLIN S.A.S"
    $arr[0,2] = ""
    $arr[0,3] = "ACENTO (2026)"
    $arr[0,4] = "ELKIN"
    $arr[0,5] = "3003237164"
    $arr[0,6] = ""
    $arr[0,7] = "EQW936"
    $arr[0,8] = [double]46294.76
    $arr[0,9] = "TP"
    $arr[0,10] = "AMAGA"
    $arr[0,11] = "ACENTO"
    $arr[0,12] = "ARENON"
    $rng.Value2 = $arr

    $n1 = $tbl.ListRows.Count
    $r = $tbl.ListRows.Item($n1).Range
    $r.Cells.Item(1,3).Formula = $nitFormula
    $r.Cells.Item(1,7).Formula = $provFormula
    $o = @()
    foreach ($c in 1..13) { $o += [string]$r.Cells.Item(1,$c).Text }
    Write-Host ("row=$n1 | " + ($o -join " | "))

    $wb.Save()
    Write-Host "SAVED. ListRows.Count: $n1"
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
