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

    $day18 = @(
        Row "CONSORCIO GIN 45" "I.E. JOSE HORACIO BETANCUR" "EKAR FIGEROA" 3005044027 "AEB707" "SM" "CONDOR" "JOSE HORACIO" "TRITURADO 3/4"
        Row $CAP "ARISTA (2026)" "ARMANDO" 3161237719 "STA530" "TP" "CONDOR" "ARISTA" "BASE GRANULAR"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "SOR250" "TP" "SAHARA" "ACENTO" "TRITURADO 3/4"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "TAY157" "TP" "SAHARA" "ACENTO" "ARENA CONCRETO"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "SOR250" "TP" "ARENAS DEL SUR" "VILLA VENTO" "ARENA MORTERO"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "TJZ668" "TP" "SAHARA" "VILLA VENTO" "PIEDRA 2 A 4"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "SNS534" "TP" "SAHARA" "VILLA VENTO" "PIEDRA 2 A 4"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "TJZ031" "TP" "CONDOR" "VILLA VENTO" "BASE GRANULAR"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "SNQ221" "TP" "CONDOR" "VILLA VENTO" "BASE GRANULAR"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "TJZ668" "TP" "VILLA VENTO" "AGREGADOS" "TIERRA"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "TJZ668" "TP" "VILLA VENTO" "AGREGADOS" "TIERRA"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "TJZ668" "TP" "VILLA VENTO" "AGREGADOS" "TIERRA"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "STA530" "TP" "VILLA VENTO" "AGREGADOS" "TIERRA"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "STA530" "TP" "VILLA VENTO" "AGREGADOS" "TIERRA"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "STA530" "TP" "VILLA VENTO" "AGREGADOS" "TIERRA"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "SNS534" "TP" "VILLA VENTO" "AGREGADOS" "TIERRA"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "SNS534" "TP" "VILLA VENTO" "AGREGADOS" "TIERRA"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "SNS534" "TP" "VILLA VENTO" "AGREGADOS" "TIERRA"
        Row $CAP "MURANO (2026)" "ROSA SALAZAR" 3103862096 "TAY157" "TP" "ARENAS DEL SUR" "MURANO" "ARENA MORTERO"
        Row $CAP "MURANO (2026)" "ROSA SALAZAR" 3103862096 "EQX234" "TP" "SAHARA" "MURANO" "TRITURADO 3/4"
        Row $CAP "MURANO (2026)" "ROSA SALAZAR" 3103862096 "STA530" "TP" "SAHARA" "MURANO" "TRITURADO 3/4"
        Row $CAP "MURANO (2026)" "ROSA SALAZAR" 3103862096 "LKL930" "TP" "SAHARA" "MURANO" "ARENA CONCRETO"
        Row "RIGOBERTO ARANGO CAMPO" "CIUDAD JARDIN (2026)" "RIGOVERTO ARANGO" 3122596694 "SRO428" "TP" "CIUDAD JARDIN" "CONASFALTOS" "TIERRA"
        Row "RIGOBERTO ARANGO CAMPO" "CIUDAD JARDIN (2026)" "RIGOVERTO ARANGO" 3122596694 "SXH878" "TP" "CIUDAD JARDIN" "CONASFALTOS" "TIERRA"
        Row "RIGOBERTO ARANGO CAMPO" "CIUDAD JARDIN (2026)" "RIGOVERTO ARANGO" 3122596694 "TGA102" "TP" "CIUDAD JARDIN" "CONASFALTOS" "TIERRA"
        Row "RIGOBERTO ARANGO CAMPO" "CIUDAD JARDIN (2026)" "RIGOVERTO ARANGO" 3122596694 "TJZ668" "TP" "CIUDAD JARDIN" "CONASFALTOS" "TIERRA"
        Row "RIGOBERTO ARANGO CAMPO" "CIUDAD JARDIN (2026)" "RIGOVERTO ARANGO" 3122596694 "EQX234" "TP" "CIUDAD JARDIN" "CONASFALTOS" "TIERRA"
        Row "RIGOBERTO ARANGO CAMPO" "CIUDAD JARDIN (2026)" "RIGOVERTO ARANGO" 3122596694 "SIR138" "TP" "CIUDAD JARDIN" "CONASFALTOS" "TIERRA"
        Row $CAP "TURQUESA (2026)" "ALVARO" 3012471124 "SNO468" "TP" "SAHARA" "TURQUESA" "ARENA CONCRETO"
        Row $CAP "TURQUESA (2026)" "ALVARO" 3012471124 "SNO468" "TP" "TURQUESA" "AGREGADOS" "ESCOMBRO"
        Row $CAP "TURQUESA (2026)" "ALVARO" 3012471124 "SNO468" "TP" "TURQUESA" "AGREGADOS" "ESCOMBRO"
        Row $CAP "TURQUESA (2026)" "ALVARO" 3012471124 "SNO468" "TP" "TURQUESA" "AGREGADOS" "ESCOMBRO"
        Row $CAP "TROPICO NATAL - 2026" "JHON SALINAS" 3138322173 "SIR138" "SM" "CONDOR" "TROPICO NATAL" "BASE GRANULAR"
        Row $CAP "TROPICO NATAL - 2026" "JHON SALINAS" 3138322173 "SXH878" "SM" "CONDOR" "TROPICO NATAL" "BASE GRANULAR"
        Row "CONSORCIO GIN 45" "COLEGIO MARCO FIDEL SUAREZ" "JUAN" 3005044027 "AEB707" "SM" "CONDOR" "MARCO FILDEL SUAREZ" "BASE GRANULAR"
    )

    $day20 = @(
        Row $CAP "LUNA DEL CERRO (2026)" "JOHNNY HERRERA" 3105107955 "SXH878" "SM" "CONDOR" "LUNA DEL CERRO" "BASE GRANULAR"
        Row $CAP "MURANO (2026)" "ROSA SALAZAR" 3103862096 "TAY157" "TP" "SAHARA" "MURANO" "ARENA CONCRETO"
        Row $CAP "MURANO (2026)" "ROSA SALAZAR" 3103862096 "SOR250" "TP" "SAHARA" "MURANO" "ARENA CONCRETO"
        Row $CAP "TURQUESA (2026)" "ALVARO" 3012471124 "SNO468" "TP" "SAHARA" "TURQUESA" "ARENA CONCRETO"
        Row $CAP "TURQUESA (2026)" "ALVARO" 3012471124 "SNO468" "TP" "TURQUESA" "AGREGADOS" "ESCOMBRO"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "SNS534" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "SNQ221" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "SOR250" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "TJZ031" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row $CAP "ACENTO (2026)" "ELKIN" 3003237164 "TGA102" "TP" "ACENTO" "AGREGADOS DEL NORTE" "TIERRA"
        Row "RIGOBERTO ARANGO CAMPO" "CIUDAD JARDIN (2026)" "RIGOVERTO ARANGO" 3122596694 "TJZ668" "TP" "CIUDAD JARDIN" "CONASFALTOS" "TIERRA"
        Row "RIGOBERTO ARANGO CAMPO" "CIUDAD JARDIN (2026)" "RIGOVERTO ARANGO" 3122596694 "SIR138" "TP" "CIUDAD JARDIN" "CONASFALTOS" "TIERRA"
        Row "RIGOBERTO ARANGO CAMPO" "CIUDAD JARDIN (2026)" "RIGOVERTO ARANGO" 3122596694 "SXH878" "TP" "CIUDAD JARDIN" "CONASFALTOS" "TIERRA"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "LKL931" "TP" "SAHARA" "VILLA VENTO" "ARENA CONCRETO"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "STA530" "TP" "SAHARA" "VILLA VENTO" "TRITURADO 3/8"
        Row $CAP "VILLA VENTO (2026)" "ALEJANDRO" 3104462745 "SNS534" "TP" "SAHARA" "VILLA VENTO" "TRITURADO 3/8"
        Row "CEMCA CONSTRUCIVIL S.A.S" "AMPLIACION FABRICAS UNIDAS" "HERMES" 3104684570 "JYM506" "TP" "CONDOR" "CEMCA" "BASE GRANULAR"
        Row "CEMCA CONSTRUCIVIL S.A.S" "AMPLIACION FABRICAS UNIDAS" "HERMES" 3104684570 "TGA102" "TP" "CEMCA" "CONASFALTOS" "ESCOMBRO"
        Row "CEMCA CONSTRUCIVIL S.A.S" "AMPLIACION FABRICAS UNIDAS" "HERMES" 3104684570 "JYM506" "TP" "CEMCA" "CONASFALTOS" "ESCOMBRO"
    )

    $day21 = @(
        Row $CAP "TURQUESA (2026)" "ALVARO" 3012471124 "SNO468" "TP" "SAHARA" "TURQUESA" "ARENA CONCRETO"
        Row $CAP "TROPICO NATAL - 2026" "JHON SALINAS" 3138322173 "SIR138" "SM" "CONDOR" "TROPICO NATAL" "BASE GRANULAR"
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

    $fecha18 = (Get-Date -Year 2026 -Month 9 -Day 18)
    $fecha20 = (Get-Date -Year 2026 -Month 9 -Day 20)
    $fecha21 = (Get-Date -Year 2026 -Month 9 -Day 21)

    AddRows $day18 $fecha18
    Write-Host "Day18 added:" $day18.Count "rows"
    AddRows $day20 $fecha20
    Write-Host "Day20 added:" $day20.Count "rows"
    AddRows $day21 $fecha21
    Write-Host "Day21 added:" $day21.Count "rows"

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
