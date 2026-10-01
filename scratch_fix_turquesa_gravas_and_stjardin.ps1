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

    # Fix row 6236: SNO468 / TURQUESA / ARENA CONCRETO (hoy) SAHARA -> GRAVAS
    $r1 = $tbl.ListRows.Item(6236).Range
    $p1 = [string]$r1.Cells.Item(1,8).Value2
    $pr1 = [string]$r1.Cells.Item(1,4).Value2
    $m1 = [string]$r1.Cells.Item(1,13).Value2
    $c1 = [string]$r1.Cells.Item(1,11).Value2
    if ($p1.Trim() -eq "SNO468" -and $pr1.Trim() -eq "TURQUESA (2026)" -and $m1.Trim() -eq "ARENA CONCRETO" -and $c1.Trim() -eq "SAHARA") {
        $r1.Cells.Item(1,11).Value2 = "GRAVAS"
        Write-Host "UPDATED row 6236: cargue SAHARA -> GRAVAS (hoy)"
    } else {
        throw "MISMATCH row 6236: placa=$p1 proyecto=$pr1 material=$m1 cargue=$c1"
    }

    # Fix row 6396: SNO468 / TURQUESA / ARENA CONCRETO (manana) SAHARA -> GRAVAS
    $r2 = $tbl.ListRows.Item(6396).Range
    $p2 = [string]$r2.Cells.Item(1,8).Value2
    $pr2 = [string]$r2.Cells.Item(1,4).Value2
    $m2 = [string]$r2.Cells.Item(1,13).Value2
    $c2 = [string]$r2.Cells.Item(1,11).Value2
    if ($p2.Trim() -eq "SNO468" -and $pr2.Trim() -eq "TURQUESA (2026)" -and $m2.Trim() -eq "ARENA CONCRETO" -and $c2.Trim() -eq "SAHARA") {
        $r2.Cells.Item(1,11).Value2 = "GRAVAS"
        Write-Host "UPDATED row 6396: cargue SAHARA -> GRAVAS (manana)"
    } else {
        throw "MISMATCH row 6396: placa=$p2 proyecto=$pr2 material=$m2 cargue=$c2"
    }

    # Add STA530 - Ciudad Jardin - Tierra (manana)
    $nitFormula = '=_xlfn.XLOOKUP(Tabla6[[#This Row],[CLIENTE]],Empresa[Empresa],Empresa[Nit-CC],"ahh")'
    $provFormula = '=VLOOKUP(_xlfn.XLOOKUP(Tabla6[[#This Row],[PLACA]],Vehiculos[PLACA],Vehiculos[IdPropietarios],"AHH",0,1),Propietarios[[IdPropietarios]:[Apellidos]],14,FALSE)'

    $fecha = (Get-Date -Year 2026 -Month 9 -Day 22)
    $fechaEjDate = (Get-Date -Year 2026 -Month 9 -Day 23)

    $newRow = $tbl.ListRows.Add()
    $rng = $newRow.Range
    $arr = New-Object 'object[,]' 1,13
    $arr[0,0]  = $fecha.ToOADate()
    $arr[0,1]  = "RIGOBERTO ARANGO CAMPO"
    $arr[0,2]  = $null
    $arr[0,3]  = "CIUDAD JARDIN (2026)"
    $arr[0,4]  = "RIGOVERTO ARANGO"
    $arr[0,5]  = [double]3122596694
    $arr[0,6]  = $null
    $arr[0,7]  = "STA530"
    $arr[0,8]  = $fechaEjDate.ToOADate()
    $arr[0,9]  = "TP"
    $arr[0,10] = "CIUDAD JARDIN"
    $arr[0,11] = "CONASFALTOS"
    $arr[0,12] = "TIERRA"
    $rng.Value2 = $arr

    $newRow2 = $tbl.ListRows.Item($tbl.ListRows.Count)
    $rng2 = $newRow2.Range
    $rng2.Cells.Item(1,3).Formula = $nitFormula
    $rng2.Cells.Item(1,7).Formula = $provFormula
    Write-Host "Added: CIUDAD JARDIN STA530 TIERRA"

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
