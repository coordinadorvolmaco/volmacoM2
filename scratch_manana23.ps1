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

    $nitFormula = '=_xlfn.XLOOKUP(Tabla6[[#This Row],[CLIENTE]],Empresa[Empresa],Empresa[Nit-CC],"ahh")'
    $provFormula = '=VLOOKUP(_xlfn.XLOOKUP(Tabla6[[#This Row],[PLACA]],Vehiculos[PLACA],Vehiculos[IdPropietarios],"AHH",0,1),Propietarios[[IdPropietarios]:[Apellidos]],14,FALSE)'

    $CAP = "CONSTRUCTORA CAPITAL MEDELLIN S.A.S"

    function Row($cliente,$proyecto,$encargado,$contacto,$placa,$tipo,$cargue,$descargue,$material) {
        return @{cliente=$cliente;proyecto=$proyecto;encargado=$encargado;contacto=$contacto;placa=$placa;tipo=$tipo;cargue=$cargue;descargue=$descargue;material=$material}
    }

    $rows = @(
        Row $CAP "TROPICO NATAL - 2026" "JHON SALINAS" 3138322173 "SIR138" "SM" "CONDOR" "TROPICO NATAL" "BASE GRANULAR"
        Row $CAP "TROPICO NATAL - 2026" "JHON SALINAS" 3138322173 "SXH878" "SM" "CONDOR" "TROPICO NATAL" "BASE GRANULAR"
        Row $CAP "ARISTA (2026)" "ARMANDO" 3161237719 "TJZ031" "TP" "CONDOR" "ARISTA" "BASE GRANULAR"
        Row $CAP "ARISTA (2026)" "ARMANDO" 3161237719 "STA530" "TP" "CONDOR" "ARISTA" "BASE GRANULAR"
        Row $CAP "ARISTA (2026)" "ARMANDO" 3161237719 "TJZ031" "TP" "ARISTA" "CONASFALTOS" "ESCOMBRO"
        Row $CAP "TURQUESA (2026)" "ALVARO" 3012471124 "SNO468" "TP" "TURQUESA" "AGREGADOS" "ESCOMBRO"
        Row $CAP "TURQUESA (2026)" "ALVARO" 3012471124 "SNO468" "TP" "SAHARA" "TURQUESA" "ARENA CONCRETO"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "TGA102" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "TJZ668" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "JYN002" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "SNS534" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "SRO428" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row "CEMCA CONSTRUCIVIL S.A.S" "AMPLIACION FABRICAS UNIDAS" "HERMES" 3104684570 "WFB877" "TP" "CEMCA" "CONASFALTOS" "ESCOMBRO"
        Row "CEMCA CONSTRUCIVIL S.A.S" "AMPLIACION FABRICAS UNIDAS" "HERMES" 3104684570 "EXU606" "TP" "CEMCA" "CONASFALTOS" "ESCOMBRO"
    )

    $fecha = (Get-Date -Year 2026 -Month 9 -Day 22)
    $fechaEjDate = (Get-Date -Year 2026 -Month 9 -Day 23)

    foreach ($r in $rows) {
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
