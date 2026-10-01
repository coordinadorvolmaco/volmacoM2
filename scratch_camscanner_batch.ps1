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

    $day1 = @(
        Row $CAP "MURANO (2026)" "ROSA SALAZAR" 3103862096 "TAY157" "TP" "MURANO" "AGREGADOS" "TIERRA"
        Row $CAP "MURANO (2026)" "ARMANDO" 3161237719 "SNQ221" "SM" "LA VALERIA" "MURANO" "CARRANCHO"
        Row $CAP "MURANO (2026)" "ARMANDO" 3161237719 "SNS534" "SM" "LA VALERIA" "MURANO" "CARRANCHO"
        Row $CAP "MURANO (2026)" "ROSA SALAZAR" 3103862096 "SNS534" "TP" "CONCONCRETO" "MURANO" "ESCOMBRO"
        Row $CAP "MURANO (2026)" "ROSA SALAZAR" 3103862096 "STA530" "TP" "CONCONCRETO" "MURANO" "ESCOMBRO"
        Row $CAP "MURANO (2026)" "ROSA SALAZAR" 3103862096 "SOR250" "TP" "SAHARA" "MURANO" "TRITURADO 3/4"
        Row $CAP "MURANO (2026)" "ROSA SALAZAR" 3103862096 "TJZ668" "TP" "SAHARA" "MURANO" "TRITURADO 3/4"
        Row $CAP "MURANO (2026)" "ROSA SALAZAR" 3103862096 "TJZ668" "TP" "SAHARA" "MURANO" "ARENA CONCRETO"
        Row $CAP "MURANO (2026)" "ROSA SALAZAR" 3103862096 "SOR250" "TP" "SAHARA" "MURANO" "ARENA CONCRETO"
        Row $CAP "MURANO (2026)" "ROSA SALAZAR" 3103862096 "SRO428" "TP" "SAHARA" "MURANO" "ARENA CONCRETO"
        Row $CAP "ARISTA (2026)" "ARMANDO" 3161237719 "SNQ221" "SM" "LA VALERIA" "ARISTA" "CARRANCHO"
        Row $CAP "ARISTA (2026)" "ARMANDO" 3161237719 "SNS534" "SM" "LA VALERIA" "ARISTA" "CARRANCHO"
        Row $CAP "ARISTA (2026)" "ARMANDO" 3161237719 "TJZ031" "TP" "CONDOR" "ARISTA" "BASE GRANULAR"
        Row $CAP "TROPICO NATAL - 2026" "JHON SALINAS" 3138322173 "SIR138" "SM" "CONDOR" "TROPICO NATAL" "BASE GRANULAR"
        Row $CAP "TROPICO NATAL - 2026" "JHON SALINAS" 3138322173 "SIR138" "SM" "CONDOR" "TROPICO NATAL" "BASE GRANULAR"
        Row $CAP "TROPICO NATAL - 2026" "JHON SALINAS" 3138322173 "SXH878" "SM" "CONDOR" "TROPICO NATAL" "BASE GRANULAR"
        Row $CAP "TURQUESA (2026)" "ALVARO" 3012471124 "SNO468" "TP" "SAHARA" "TURQUESA" "ARENA CONCRETO"
        Row $CAP "TURQUESA (2026)" "ALVARO" 3012471124 "SNO468" "TP" "SAHARA" "TURQUESA" "TRITURADO 3/4"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "SRO428" "TP" "SAHARA" "ACENTO" "TRITURADO 3/4"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "TAY157" "TP" "SAHARA" "ACENTO" "ARENA CONCRETO"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "TAY157" "TP" "SAHARA" "ACENTO" "ARENA CONCRETO"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "TAY157" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row "CALCULO Y CONSTRUCCIONES S.A.S" "CORAZON TANQUES EPM" "JUAN CAMILO" 3176757301 "JYM506" "SM" "CONDOR" "TANQUE EPM" "BASE"
        Row "CONSORCIO GIN 45" "COLEGIO MARCO FIDEL SUAREZ" "JUAN" 3005044027 "JYM506" "SM" "CONDOR" "MARCO FILDEL SUAREZ" "BASE GRANULAR"
        Row "CONSORCIO GIN 45" "COLEGIO MARCO FIDEL SUAREZ" "JUAN" 3005044027 "AEB707" "TP" "CONDOR" "MARCO FILDEL SUAREZ" "PALEROS"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "TGA102" "TP" "SAHARA" "VILLA VENTO" "ARENA CONCRETO"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "WCN695" "TP" "SAHARA" "VILLA VENTO" "ARENA CONCRETO"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "EQW936" "TP" "VILLA VENTO" "AGREGADOS" "TIERRA"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "EQX234" "TP" "SAHARA" "VILLA VENTO" "TRITURADO 3/4"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "EQW936" "TP" "SAHARA" "VILLA VENTO" "TRITURADO 3/8"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "TGA102" "TP" "SAHARA" "VILLA VENTO" "TRITURADO 3/8"
        Row "CONSORCIO GIN 45" "I.E. JOSE HORACIO BETANCUR" "EKAR FIGEROA" 3005044027 "JYM506" "SM" "CONDOR" "JOSE HORACIO" "TRITURADO 3/4"
        Row "RIGOBERTO ARANGO CAMPO" "CIUDAD JARDIN (2026)" "RIGOVERTO ARANGO" 3122596694 "SXH878" "TP" "CIUDAD JARDIN" "CONASFALTOS" "TIERRA"
        Row "RIGOBERTO ARANGO CAMPO" "CIUDAD JARDIN (2026)" "RIGOVERTO ARANGO" 3122596694 "SXH878" "TP" "CIUDAD JARDIN" "CONASFALTOS" "TIERRA"
        Row "RIGOBERTO ARANGO CAMPO" "CIUDAD JARDIN (2026)" "RIGOVERTO ARANGO" 3122596694 "SXH878" "TP" "CIUDAD JARDIN" "CONASFALTOS" "TIERRA"
    )

    $day2 = @(
        Row "MARTHA RUTH BOLIVAR ZULUAGA" "INSTITUCION EDUCATIVA SAN JOSE" "NEIDER CHAVEZ" 3016637665 "JYM506" "TP" "CONDOR" "SAN JOSE" "ARENA GRUESA"
        Row "MARTHA RUTH BOLIVAR ZULUAGA" "INSTITUCION EDUCATIVA SAN JOSE" "NEIDER CHAVEZ" 3016637665 "JYM506" "TP" "SAN JOSE" "CONASFALTOS" "ESCOMBRO"
        Row $CAP "ARISTA (2026)" "ARMANDO" 3161237719 "AEB707" "SM" "LA VALERIA" "ARISTA" "CARRANCHO"
        Row $CAP "ARISTA (2026)" "ARMANDO" 3161237719 "AEB707" "TP" "ARISTA" "CONASFALTOS" "ESCOMBRO"
        Row $CAP "TURQUESA (2026)" "ALVARO" 3012471124 "SNO468" "TP" "SAHARA" "TURQUESA" "ARENA CONCRETO"
        Row $CAP "TURQUESA (2026)" "ALVARO" 3012471124 "SNO468" "TP" "TURQUESA" "AGREGADOS" "ESCOMBRO"
        Row $CAP "MURANO (2026)" "ROSA SALAZAR" 3103862096 "TAY157" "TP" "SAHARA" "MURANO" "ARENA CONCRETO"
        Row $CAP "MURANO (2026)" "ROSA SALAZAR" 3103862096 "SRO428" "TP" "SAHARA" "MURANO" "TRITURADO 3/4"
        Row $CAP "MURANO (2026)" "ROSA SALAZAR" 3103862096 "SOR250" "TP" "SAHARA" "MURANO" "TRITURADO 3/4"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "TJZ031" "SM" "SANTA RITA" "ACENTO" "BASE GRANULAR"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "SIR138" "SM" "SANTA RITA" "ACENTO" "BASE GRANULAR"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "SXH878" "SM" "SANTA RITA" "ACENTO" "BASE GRANULAR"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "TJZ031" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "TJZ668" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "SOR250" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "SRO428" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "TAY157" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "SIR138" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "SXH878" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "LKM931" "TP" "SAHARA" "VILLA VENTO" "ARENA CONCRETO"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "TJZ668" "TP" "SAHARA" "VILLA VENTO" "ARENA CONCRETO"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "TGA102" "TP" "SAHARA" "VILLA VENTO" "TRITURADO 3/8"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "EQW936" "TP" "SAHARA" "VILLA VENTO" "TRITURADO 3/8"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "SNS534" "TP" "VILLA VENTO" "AGREGADOS" "TIERRA"
        Row "INTEGRAR CONSTRUCCIONES SAS" "OBRA ARANJUEZ" "WILDER" 3208302352 "JYM506" "SM" "EL CAFETAL" "ARANJUEZ" "ARENA DE REVOQUE"
        Row "CONSORCIO GIN 45" "I.E. JOSE HORACIO BETANCUR" "EKAR FIGEROA" 3005044027 "AEB707" "SM" "CONDOR" "JOSE HORACIO" "ARENA CONCRETO"
    )

    function AddRows($rows, $fechaEjDate) {
        $fecha = $fechaEjDate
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
        }
    }

    $fecha16 = (Get-Date -Year 2026 -Month 9 -Day 16)
    $fecha17 = (Get-Date -Year 2026 -Month 9 -Day 17)

    AddRows $day1 $fecha16
    Write-Host "Day1 (16/09) added:" $day1.Count "rows"
    AddRows $day2 $fecha17
    Write-Host "Day2 (17/09) added:" $day2.Count "rows"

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
