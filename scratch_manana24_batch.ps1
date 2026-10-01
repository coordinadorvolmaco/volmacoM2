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

    $newRows = @(
        Row $CAP "TURQUESA (2026)" "ALVARO" 3012471124 "SNS534" "TP" "GRAVAS" "TURQUESA" "ARENA CONCRETO"
        Row $CAP "TURQUESA (2026)" "ALVARO" 3012471124 "SNS534" "TP" "GRAVAS" "TURQUESA" "TRITURADO 3/4"
        Row $CAP "MURANO (2026)" "ROSA SALAZAR" 3103862096 "JYN002" "TP" "ARENAS DEL SUR" "MURANO" "ARENA MORTERO"
        Row $CAP "MURANO (2026)" "ROSA SALAZAR" 3103862096 "TJZ668" "TP" "SAHARA" "MURANO" "ARENA CONCRETO"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "WFB877" "TP" "GRAVAS" "ACENTO" "TRITURADO 3/4"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "EXU606" "TP" "GRAVAS" "ACENTO" "TRITURADO 3/4"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "AEB707" "TP" "GRAVAS" "ACENTO" "ARENA CONCRETO"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "TSZ696" "TP" "GRAVAS" "ACENTO" "ARENA CONCRETO"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "SXH878" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "SIR138" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "TJZ031" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "WCN695" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row "CALCULO Y CONSTRUCCIONES S.A.S" "CORAZON TANQUES EPM" "JUAN CAMILO" 3176757301 "JYM506" "SM" "CONDOR" "EL POLVORIN" "TRITURADO 3/4"
        Row "CALCULO Y CONSTRUCCIONES S.A.S" "CORAZON TANQUES EPM" "JUAN CAMILO" 3176757301 "LKH889" "SM" "CONDOR" "EL POLVORIN" "BASE"
    )

    $fecha = (Get-Date -Year 2026 -Month 9 -Day 23)
    $fechaEjDate = (Get-Date -Year 2026 -Month 9 -Day 24)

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
