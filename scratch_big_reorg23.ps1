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

    function DeleteChecked($idx, $expPlaca, $expProyecto, $expMaterial) {
        $r = $tbl.ListRows.Item($idx).Range
        $p = [string]$r.Cells.Item(1,8).Value2
        $pr = [string]$r.Cells.Item(1,4).Value2
        $m = [string]$r.Cells.Item(1,13).Value2
        if ($p.Trim() -eq $expPlaca -and $pr.Trim() -eq $expProyecto -and $m.Trim() -eq $expMaterial) {
            $tbl.ListRows.Item($idx).Delete()
            Write-Host "DELETED row $idx ($expPlaca / $expProyecto / $expMaterial)"
        } else {
            throw "MISMATCH row $idx : got placa=[$p] proyecto=[$pr] material=[$m], expected placa=$expPlaca proyecto=$expProyecto material=$expMaterial"
        }
    }

    # Deletes, highest index first
    DeleteChecked 6417 "SRO428" "RIO SECRETO - RECREO (2026)" "TIERRA"
    DeleteChecked 6410 "LKM931" "MURANO (2026)" "TRITURADO 3/4"
    DeleteChecked 6408 "AEB707" "ACENTO (2026)" "TIERRA"
    DeleteChecked 6405 "EQX234" "CIUDAD JARDIN (2026)" "TIERRA"
    DeleteChecked 6404 "TSZ696" "MURANO (2026)" "TRITURADO 3/4"
    DeleteChecked 6401 "EXU606" "AMPLIACION FABRICAS UNIDAS" "ESCOMBRO"
    DeleteChecked 6400 "WFB877" "AMPLIACION FABRICAS UNIDAS" "ESCOMBRO"
    DeleteChecked 6398 "TJZ668" "ACENTO (2026)" "TIERRA"

    Write-Host "AFTER DELETES ListRows.Count:" $tbl.ListRows.Count

    # Update: Arista STA530 -> SNS534 (row 6393, unaffected by deletes above since it's a lower index)
    $ru = $tbl.ListRows.Item(6393).Range
    $pu = [string]$ru.Cells.Item(1,8).Value2
    $pru = [string]$ru.Cells.Item(1,4).Value2
    $mu = [string]$ru.Cells.Item(1,13).Value2
    if ($pu.Trim() -eq "STA530" -and $pru.Trim() -eq "ARISTA (2026)" -and $mu.Trim() -eq "BASE GRANULAR") {
        $ru.Cells.Item(1,8).Value2 = "SNS534"
        Write-Host "UPDATED row 6393: STA530 -> SNS534 (ARISTA / BASE GRANULAR)"
    } else {
        throw "MISMATCH row 6393: placa=$pu proyecto=$pru material=$mu"
    }

    # Adds
    $nitFormula = '=_xlfn.XLOOKUP(Tabla6[[#This Row],[CLIENTE]],Empresa[Empresa],Empresa[Nit-CC],"ahh")'
    $provFormula = '=VLOOKUP(_xlfn.XLOOKUP(Tabla6[[#This Row],[PLACA]],Vehiculos[PLACA],Vehiculos[IdPropietarios],"AHH",0,1),Propietarios[[IdPropietarios]:[Apellidos]],14,FALSE)'

    $CAP = "CONSTRUCTORA CAPITAL MEDELLIN S.A.S"

    function Row($cliente,$proyecto,$encargado,$contacto,$placa,$tipo,$cargue,$descargue,$material) {
        return @{cliente=$cliente;proyecto=$proyecto;encargado=$encargado;contacto=$contacto;placa=$placa;tipo=$tipo;cargue=$cargue;descargue=$descargue;material=$material}
    }

    $newRows = @(
        Row "CEMCA CONSTRUCIVIL S.A.S" "AMPLIACION FABRICAS UNIDAS" "HERMES" 3104684570 "TRG320" "TP" "CEMCA" "CONASFALTOS" "ESCOMBRO"
        Row "CEMCA CONSTRUCIVIL S.A.S" "AMPLIACION FABRICAS UNIDAS" "HERMES" 3104684570 "TGA102" "TP" "CEMCA" "CONASFALTOS" "ESCOMBRO"
        Row "RIGOBERTO ARANGO CAMPO" "CIUDAD JARDIN (2026)" "RIGOVERTO ARANGO" 3122596694 "TJZ668" "TP" "CIUDAD JARDIN" "CONASFALTOS" "TIERRA"
        Row "RIGOBERTO ARANGO CAMPO" "CIUDAD JARDIN (2026)" "RIGOVERTO ARANGO" 3122596694 "SIR138" "TP" "CIUDAD JARDIN" "CONASFALTOS" "TIERRA"
        Row "RIGOBERTO ARANGO CAMPO" "CIUDAD JARDIN (2026)" "RIGOVERTO ARANGO" 3122596694 "SXH878" "TP" "CIUDAD JARDIN" "CONASFALTOS" "TIERRA"
        Row $CAP "MURANO (2026)" "ROSA SALAZAR" 3103862096 "LKL930" "TP" "SAHARA" "MURANO" "TRITURADO 3/4"
        Row $CAP "MURANO (2026)" "ROSA SALAZAR" 3103862096 "SNS534" "TP" "SAHARA" "MURANO" "TRITURADO 3/4"
        Row "CONSORCIO GIN 45" "COLEGIO MARCO FIDEL SUAREZ" "JUAN" 3005044027 "JYM506" "TP" "CONDOR" "MARCO FILDEL SUAREZ" "ESCOMBRO CON PALEROS"
        Row "CONSORCIO GIN 45" "COLEGIO MARCO FIDEL SUAREZ" "JUAN" 3005044027 "JYM506" "TP" "CONDOR" "MARCO FILDEL SUAREZ" "ESCOMBRO CON PALEROS"
        Row "MARTHA RUTH BOLIVAR ZULUAGA" "INSTITUCION EDUCATIVA SAN JOSE" "NEIDER CHAVEZ" 3016637665 "JYM506" "TP" "CONDOR" "SAN JOSE" "ESCOMBRO CON PALEROS"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "TAY157" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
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
