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

    Write-Host "BEFORE ListRows.Count:" $tbl.ListRows.Count

    # Delete row 6245: AEB707 / LA LIBERTAD / TIERRA (no ocurrio)
    $r1 = $tbl.ListRows.Item(6245).Range
    $p1 = [string]$r1.Cells.Item(1,8).Value2
    $pr1 = [string]$r1.Cells.Item(1,4).Value2
    $m1 = [string]$r1.Cells.Item(1,13).Value2
    if ($p1.Trim() -eq "AEB707" -and $pr1.Trim() -eq "LA LIBERTAD" -and $m1.Trim() -eq "TIERRA") {
        $tbl.ListRows.Item(6245).Delete()
        Write-Host "DELETED row 6245 (AEB707 / LA LIBERTAD / TIERRA)"
    } else {
        throw "MISMATCH row 6245: placa=$p1 proyecto=$pr1 material=$m1"
    }

    # Row 6238: AEB707 / TURQUESA / BASE GRANULAR -> marcar pendiente asignacion
    $r2 = $tbl.ListRows.Item(6238).Range
    $p2 = [string]$r2.Cells.Item(1,8).Value2
    $pr2 = [string]$r2.Cells.Item(1,4).Value2
    $m2 = [string]$r2.Cells.Item(1,13).Value2
    if ($p2.Trim() -eq "AEB707" -and $pr2.Trim() -eq "TURQUESA (2026)" -and $m2.Trim() -eq "BASE GRANULAR") {
        $r2.Cells.Item(1,8).Value2 = "PENDIENTE ASIGNACION"
        Write-Host "UPDATED row 6238: AEB707 -> PENDIENTE ASIGNACION (TURQUESA / BASE GRANULAR)"
    } else {
        throw "MISMATCH row 6238: placa=$p2 proyecto=$pr2 material=$m2"
    }

    # Add the 2 real trips AEB707 hizo hoy (CEMCA - Ampliacion Fabricas Unidas)
    $nitFormula = '=_xlfn.XLOOKUP(Tabla6[[#This Row],[CLIENTE]],Empresa[Empresa],Empresa[Nit-CC],"ahh")'
    $provFormula = '=VLOOKUP(_xlfn.XLOOKUP(Tabla6[[#This Row],[PLACA]],Vehiculos[PLACA],Vehiculos[IdPropietarios],"AHH",0,1),Propietarios[[IdPropietarios]:[Apellidos]],14,FALSE)'

    $rows = @(
        @{ cargue="CONDOR"; descargue="CEMCA"; material="BASE GRANULAR" },
        @{ cargue="CEMCA"; descargue="CONASFALTOS"; material="ESCOMBRO" }
    )

    $fecha = (Get-Date -Year 2026 -Month 9 -Day 21)
    $fechaEjDate = (Get-Date -Year 2026 -Month 9 -Day 22)

    foreach ($nr in $rows) {
        $newRow = $tbl.ListRows.Add()
        $rng = $newRow.Range
        $arr = New-Object 'object[,]' 1,13
        $arr[0,0]  = $fecha.ToOADate()
        $arr[0,1]  = "CEMCA CONSTRUCIVIL S.A.S"
        $arr[0,2]  = $null
        $arr[0,3]  = "AMPLIACION FABRICAS UNIDAS"
        $arr[0,4]  = "HERMES"
        $arr[0,5]  = [double]3104684570
        $arr[0,6]  = $null
        $arr[0,7]  = "AEB707"
        $arr[0,8]  = $fechaEjDate.ToOADate()
        $arr[0,9]  = "TP"
        $arr[0,10] = $nr.cargue
        $arr[0,11] = $nr.descargue
        $arr[0,12] = $nr.material
        $rng.Value2 = $arr

        $newRow2 = $tbl.ListRows.Item($tbl.ListRows.Count)
        $rng2 = $newRow2.Range
        $rng2.Cells.Item(1,3).Formula = $nitFormula
        $rng2.Cells.Item(1,7).Formula = $provFormula
        Write-Host "ADDED: AEB707 AMPLIACION FABRICAS UNIDAS" $nr.material
    }

    Write-Host "AFTER ListRows.Count:" $tbl.ListRows.Count

    $wb.Save()
    Write-Host "SAVE_OK"
    $wb.Close($false)
    Write-Host "CLOSE_OK"
} finally {
    Start-Sleep -Milliseconds 1500
    $quitOk = $false
    for ($i = 0; $i -lt 5 -and -not $quitOk; $i++) {
        try {
            $excel.Quit()
            $quitOk = $true
        } catch {
            Start-Sleep -Milliseconds 1000
        }
    }
    Write-Host "QUIT_OK=$quitOk"
    try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {}
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

Write-Host "DONE"
