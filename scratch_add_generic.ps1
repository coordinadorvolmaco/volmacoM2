param(
    [Parameter(Mandatory=$true)][string]$FilePath,
    [Parameter(Mandatory=$true)][string]$RowsJson,
    [Parameter(Mandatory=$true)][int]$ExpectedCount
)

$ErrorActionPreference = "Stop"

$rows = Get-Content -LiteralPath $RowsJson -Raw -Encoding UTF8 | ConvertFrom-Json

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

$nitFormula = '=_xlfn.XLOOKUP(Tabla6[[#This Row],[CLIENTE]],Empresa[Empresa],Empresa[Nit-CC],"ahh")'
$provFormula = '=VLOOKUP(_xlfn.XLOOKUP(Tabla6[[#This Row],[PLACA]],Vehiculos[PLACA],Vehiculos[IdPropietarios],"AHH",0,1),Propietarios[[IdPropietarios]:[Apellidos]],14,FALSE)'

try {
    $wb = $excel.Workbooks.Open($FilePath)
    if ($wb.ReadOnly) { $wb.Close($false); throw "Workbook opened READ-ONLY (file in use)" }
    $ws = $wb.Worksheets.Item("PROGRAMACION")
    $tbl = $ws.ListObjects.Item("Tabla6")

    $n0 = $tbl.ListRows.Count
    Write-Host "Initial ListRows.Count: $n0"
    if ($n0 -ne $ExpectedCount) { $wb.Close($false); throw "Expected $ExpectedCount rows, found $n0" }

    $k = 0
    foreach ($row in $rows) {
        $k++
        $newRow = $tbl.ListRows.Add()
        $rng = $newRow.Range
        $arr = New-Object 'object[,]' 1,13
        $arr[0,0] = [double]$row.fs
        $arr[0,1] = [string]$row.cli
        $arr[0,2] = ""
        $arr[0,3] = [string]$row.proy
        $arr[0,4] = [string]$row.enc
        $arr[0,5] = [string]$row.con
        $arr[0,6] = ""
        $arr[0,7] = [string]$row.placa
        $arr[0,8] = [double]$row.fe
        $arr[0,9] = [string]$row.tipo
        $arr[0,10] = [string]$row.car
        $arr[0,11] = [string]$row.des
        $arr[0,12] = [string]$row.mat
        $rng.Value2 = $arr
    }

    $n1 = $tbl.ListRows.Count
    Write-Host "After add ListRows.Count: $n1"
    $start = $n1 - @($rows).Count + 1
    for ($i = $start; $i -le $n1; $i++) {
        $r = $tbl.ListRows.Item($i).Range
        $r.Cells.Item(1,3).Formula = $nitFormula
        $r.Cells.Item(1,7).Formula = $provFormula
    }
    for ($i = $start; $i -le $n1; $i++) {
        $r = $tbl.ListRows.Item($i).Range
        $o = @()
        foreach ($c in 1..13) { $o += [string]$r.Cells.Item(1,$c).Text }
        Write-Host ("row=$i | " + ($o -join " | "))
    }

    for ($t = 0; $t -lt 120 -and $excel.CalculationState -ne 0; $t++) { Start-Sleep -Milliseconds 500 }
    $before = (Get-Item -LiteralPath $FilePath).LastWriteTime
    $saved = $false
    for ($a = 1; $a -le 4 -and -not $saved; $a++) {
        try { $wb.Save() } catch { Write-Host "Save attempt $a failed: $($_.Exception.Message)"; Start-Sleep -Seconds 3; continue }
        Start-Sleep -Seconds 2
        $after = (Get-Item -LiteralPath $FilePath).LastWriteTime
        if ($after -gt $before) { $saved = $true } else { Write-Host "Save attempt ${a} - disk unchanged, retrying"; Start-Sleep -Seconds 3 }
    }
    if (-not $saved) { throw "Save did not persist to disk" }
    Write-Host "SAVED (disk mtime now $after) ListRows.Count: $n1"
    for ($a = 1; $a -le 5; $a++) { try { $wb.Close($false); break } catch { Start-Sleep -Seconds 2 } }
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
