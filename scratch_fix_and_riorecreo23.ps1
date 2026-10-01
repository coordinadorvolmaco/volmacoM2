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

    # Delete row 6407: EQW936 / MURANO / TRITURADO 3/4
    $r1 = $tbl.ListRows.Item(6407).Range
    $p1 = [string]$r1.Cells.Item(1,8).Value2
    $pr1 = [string]$r1.Cells.Item(1,4).Value2
    $m1 = [string]$r1.Cells.Item(1,13).Value2
    if ($p1.Trim() -eq "EQW936" -and $pr1.Trim() -eq "MURANO (2026)" -and $m1.Trim() -eq "TRITURADO 3/4") {
        $tbl.ListRows.Item(6407).Delete()
        Write-Host "DELETED row 6407 (EQW936 / MURANO / TRITURADO 3/4)"
    } else {
        throw "MISMATCH row 6407: placa=$p1 proyecto=$pr1 material=$m1"
    }

    # Delete row 6401: SRO428 / ACENTO / TIERRA
    $r2 = $tbl.ListRows.Item(6401).Range
    $p2 = [string]$r2.Cells.Item(1,8).Value2
    $pr2 = [string]$r2.Cells.Item(1,4).Value2
    $m2 = [string]$r2.Cells.Item(1,13).Value2
    if ($p2.Trim() -eq "SRO428" -and $pr2.Trim() -eq "ACENTO (2026)" -and $m2.Trim() -eq "TIERRA") {
        $tbl.ListRows.Item(6401).Delete()
        Write-Host "DELETED row 6401 (SRO428 / ACENTO / TIERRA)"
    } else {
        throw "MISMATCH row 6401: placa=$p2 proyecto=$pr2 material=$m2"
    }

    # Delete row 6399: JYN002 / ACENTO / TIERRA
    $r3 = $tbl.ListRows.Item(6399).Range
    $p3 = [string]$r3.Cells.Item(1,8).Value2
    $pr3 = [string]$r3.Cells.Item(1,4).Value2
    $m3 = [string]$r3.Cells.Item(1,13).Value2
    if ($p3.Trim() -eq "JYN002" -and $pr3.Trim() -eq "ACENTO (2026)" -and $m3.Trim() -eq "TIERRA") {
        $tbl.ListRows.Item(6399).Delete()
        Write-Host "DELETED row 6399 (JYN002 / ACENTO / TIERRA)"
    } else {
        throw "MISMATCH row 6399: placa=$p3 proyecto=$pr3 material=$m3"
    }

    Write-Host "AFTER DELETES ListRows.Count:" $tbl.ListRows.Count

    # Now add replacements + Rio Recreo
    $nitFormula = '=_xlfn.XLOOKUP(Tabla6[[#This Row],[CLIENTE]],Empresa[Empresa],Empresa[Nit-CC],"ahh")'
    $provFormula = '=VLOOKUP(_xlfn.XLOOKUP(Tabla6[[#This Row],[PLACA]],Vehiculos[PLACA],Vehiculos[IdPropietarios],"AHH",0,1),Propietarios[[IdPropietarios]:[Apellidos]],14,FALSE)'

    $CAP = "CONSTRUCTORA CAPITAL MEDELLIN S.A.S"

    function Row($cliente,$proyecto,$encargado,$contacto,$placa,$tipo,$cargue,$descargue,$material) {
        return @{cliente=$cliente;proyecto=$proyecto;encargado=$encargado;contacto=$contacto;placa=$placa;tipo=$tipo;cargue=$cargue;descargue=$descargue;material=$material}
    }

    $newRows = @(
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "AEB707" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "LKL930" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row $CAP "MURANO (2026)" "ROSA SALAZAR" 3103862096 "LKM931" "TP" "SAHARA" "MURANO" "TRITURADO 3/4"
        Row "VIAS S.A.S" "RIO SECRETO - RECREO (2026)" "MARIA FERNANDA" 3197632361 "TAY131" "TP" "RIO RECREO" "CONASFALTOS" "TIERRA"
        Row "VIAS S.A.S" "RIO SECRETO - RECREO (2026)" "MARIA FERNANDA" 3197632361 "TAY155" "TP" "RIO RECREO" "CONASFALTOS" "TIERRA"
        Row "VIAS S.A.S" "RIO SECRETO - RECREO (2026)" "MARIA FERNANDA" 3197632361 "SZR131" "TP" "RIO RECREO" "CONASFALTOS" "TIERRA"
        Row "VIAS S.A.S" "RIO SECRETO - RECREO (2026)" "MARIA FERNANDA" 3197632361 "TRG320" "TP" "RIO RECREO" "CONASFALTOS" "TIERRA"
        Row "VIAS S.A.S" "RIO SECRETO - RECREO (2026)" "MARIA FERNANDA" 3197632361 "EQW936" "TP" "RIO RECREO" "CONASFALTOS" "TIERRA"
        Row "VIAS S.A.S" "RIO SECRETO - RECREO (2026)" "MARIA FERNANDA" 3197632361 "WOX130" "TP" "RIO RECREO" "CONASFALTOS" "TIERRA"
        Row "VIAS S.A.S" "RIO SECRETO - RECREO (2026)" "MARIA FERNANDA" 3197632361 "SRO428" "TP" "RIO RECREO" "CONASFALTOS" "TIERRA"
        Row "VIAS S.A.S" "RIO SECRETO - RECREO (2026)" "MARIA FERNANDA" 3197632361 "JYN002" "TP" "RIO RECREO" "CONASFALTOS" "TIERRA"
    )

    $fecha = (Get-Date -Year 2026 -Month 9 -Day 22)
    $fechaEjDate = (Get-Date -Year 2026 -Month 9 -Day 23)

    foreach ($r in $newRows) {
        $newRow = $tbl.ListRows.Add()
        $rng = $newRow.Range
        $arr = New-Object 'object[,]' 1,13
        $arr[0,0]  = $fecha.ToOADate()
        $arr[0,1]  = $r.cliente
        $arr[0,2]  = $null
        $arr[0,3]  = $r.proyecto
        $arr[0,4]  = $r.encargado
        $arr[0,5]  = [double]$r.contacto
        $arr[0,6]  = $null
        $arr[0,7]  = $r.placa
        $arr[0,8]  = $fechaEjDate.ToOADate()
        $arr[0,9]  = $r.tipo
        $arr[0,10] = $r.cargue
        $arr[0,11] = $r.descargue
        $arr[0,12] = $r.material
        $rng.Value2 = $arr

        $newRow2 = $tbl.ListRows.Item($tbl.ListRows.Count)
        $rng2 = $newRow2.Range
        $rng2.Cells.Item(1,3).Formula = $nitFormula
        $rng2.Cells.Item(1,7).Formula = $provFormula
        Write-Host "Added:" $r.proyecto $r.placa $r.material
    }

    Write-Host "AFTER ADD ListRows.Count:" $tbl.ListRows.Count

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
