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

    $rowCount0 = $tbl.ListRows.Count
    Write-Host "Initial ListRows.Count:" $rowCount0
    if ($rowCount0 -ne 6448) {
        Write-Host "ABORT: expected 6448 rows, found $rowCount0."
        $wb.Close($false)
        throw "Row count mismatch, aborting safely."
    }

    $newRows = @(
        @{fs=46292.0; cli="MARTHA RUTH BOLIVAR ZULUAGA"; proy="IE CONCEJO LA ESTRELLA"; enc="NEIDER CHAVEZ"; con="3016637665"; placa="AEB707"; fe=46292.5; tipo="TP"; car="CONCEJO LA ESTRELLA"; des="CONASFALTOS"; mat="ESCOMBRO CON PALEROS"}
        @{fs=46292.0; cli="MARTHA RUTH BOLIVAR ZULUAGA"; proy="IE CONCEJO LA ESTRELLA"; enc="NEIDER CHAVEZ"; con="3016637665"; placa="AEB707"; fe=46292.51; tipo="TP"; car="CONCEJO LA ESTRELLA"; des="CONASFALTOS"; mat="ESCOMBRO CON PALEROS"}
    )

    $n = 0
    foreach ($row in $newRows) {
        $n++
        Write-Host "Adding row $n..."
        $newRow = $tbl.ListRows.Add()
        Write-Host "  ListRows.Add() OK"
        $rng = $newRow.Range
        Write-Host "  Range obtained OK"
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
        Write-Host "  Array built OK"
        $rng.Value2 = $arr
        Write-Host "  Value2 assignment OK"
    }

    $rowCountAfterAdd = $tbl.ListRows.Count
    Write-Host "After add ListRows.Count:" $rowCountAfterAdd

    $newCount = $newRows.Count
    $startIdx = $rowCountAfterAdd - $newCount + 1
    for ($i = $startIdx; $i -le $rowCountAfterAdd; $i++) {
        $r = $tbl.ListRows.Item($i).Range
        $r.Cells.Item(1,3).Formula = $nitFormula
        $r.Cells.Item(1,7).Formula = $provFormula
    }
    Write-Host "Formulas set on rows $startIdx to $rowCountAfterAdd"

    $wb.Save()
    Write-Host "SAVED."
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
