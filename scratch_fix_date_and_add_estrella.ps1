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

    # ---- Fix date on rows 6441-6448 (April mistake -> Sept 25, shift by +153 days) ----
    $expected = @{
        6441 = @{placa="JYM506"; mat="ARENA Y TRITURADO"}
        6442 = @{placa="JYM506"; mat="ESCOMBRO"}
        6443 = @{placa="SIR138"; mat="ESCOMBRO"}
        6444 = @{placa="TAY157"; mat="ARENA CONCRETO"}
        6445 = @{placa="TAY157"; mat="ARENA CONCRETO"}
        6446 = @{placa="SNP226"; mat="ARENA CONCRETO"}
        6447 = @{placa="TAY157"; mat="TRITURADO 3/8"}
        6448 = @{placa="WFB877"; mat="TRITURADO 3/8"}
    }

    foreach ($idx in 6441..6448) {
        $r = $tbl.ListRows.Item($idx).Range
        $placa = [string]$r.Cells.Item(1,8).Value2
        $mat = [string]$r.Cells.Item(1,13).Value2
        $fe = $r.Cells.Item(1,9).Value2
        $exp = $expected[$idx]
        $feFloor = [Math]::Floor([double]$fe)
        if ($placa -ne $exp.placa -or $mat -ne $exp.mat -or $feFloor -ne 46137) {
            Write-Host "MISMATCH at row $idx : got placa=$placa mat=$mat fechaEj=$fe (floor=$feFloor), expected placa=$($exp.placa) mat=$($exp.mat) floor=46137"
            $wb.Close($false)
            throw "Verification mismatch at row $idx, aborting safely before date fix."
        }
    }
    Write-Host "All 8 rows verified as April-mistake rows. Shifting dates by +153 (Apr25 -> Sep25)."

    foreach ($idx in 6441..6448) {
        $r = $tbl.ListRows.Item($idx).Range
        $oldFs = [double]$r.Cells.Item(1,1).Value2
        $oldFe = [double]$r.Cells.Item(1,9).Value2
        $r.Cells.Item(1,1).Value2 = $oldFs + 153
        $r.Cells.Item(1,9).Value2 = $oldFe + 153
    }
    Write-Host "Date shift applied to rows 6441-6448."

    # Verify shift landed on Sept 25 (OADate 46290)
    foreach ($idx in 6441..6448) {
        $r = $tbl.ListRows.Item($idx).Range
        $fe = [double]$r.Cells.Item(1,9).Value2
        $feFloor = [Math]::Floor($fe)
        if ($feFloor -ne 46290) {
            Write-Host "POST-SHIFT MISMATCH at row $idx : floor=$feFloor (expected 46290)"
            $wb.Close($false)
            throw "Post-shift verification failed."
        }
    }
    Write-Host "Post-shift verification OK: all 8 rows now dated Sep 25 (46290)."

    # ---- Add 2 new rows: IE La Estrella, AEB707, Escombro con Paleros, today 2026-09-27 ----
    $newRows = @(
        @{fs=46292; cli="MARTHA RUTH BOLIVAR ZULUAGA"; proy="IE CONCEJO LA ESTRELLA"; enc="NEIDER CHAVEZ"; con="3016637665"; placa="AEB707"; fe=46292.5; tipo="TP"; car="CONCEJO LA ESTRELLA"; des="CONASFALTOS"; mat="ESCOMBRO CON PALEROS"}
        @{fs=46292; cli="MARTHA RUTH BOLIVAR ZULUAGA"; proy="IE CONCEJO LA ESTRELLA"; enc="NEIDER CHAVEZ"; con="3016637665"; placa="AEB707"; fe=46292.51; tipo="TP"; car="CONCEJO LA ESTRELLA"; des="CONASFALTOS"; mat="ESCOMBRO CON PALEROS"}
    )

    foreach ($row in $newRows) {
        $newRow = $tbl.ListRows.Add()
        $rng = $newRow.Range
        $arr = New-Object 'object[,]' 1,13
        $arr[0,0] = $row.fs
        $arr[0,1] = $row.cli
        $arr[0,2] = ""
        $arr[0,3] = $row.proy
        $arr[0,4] = $row.enc
        $arr[0,5] = $row.con
        $arr[0,6] = ""
        $arr[0,7] = $row.placa
        $arr[0,8] = $row.fe
        $arr[0,9] = $row.tipo
        $arr[0,10] = $row.car
        $arr[0,11] = $row.des
        $arr[0,12] = $row.mat
        $rng.Value2 = $arr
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
