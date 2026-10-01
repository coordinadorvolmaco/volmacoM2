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

    $rowCount = $tbl.ListRows.Count
    Write-Host "BEFORE ListRows.Count:" $rowCount

    $targetOA = [Math]::Floor((Get-Date -Year 2026 -Month 9 -Day 22).ToOADate())

    $sir138TropicoHits = 0
    $updates = 0

    for ($i = 1; $i -le $rowCount; $i++) {
        $r = $tbl.ListRows.Item($i).Range
        $placa = $r.Cells.Item(1,8).Value2
        $proyecto = $r.Cells.Item(1,4).Value2
        $material = $r.Cells.Item(1,13).Value2
        $fechaEj = $r.Cells.Item(1,9).Value2
        $fechaDayDouble = 0.0
        $isNum = [double]::TryParse([string]$fechaEj, [ref]$fechaDayDouble)
        if (-not $isNum) { continue }
        $fechaDay = [Math]::Floor($fechaDayDouble)

        if ($fechaDay -ne $targetOA) { continue }

        if ($placa -eq "SIR138" -and $proyecto -eq "TROPICO NATAL - 2026" -and $material -eq "BASE GRANULAR") {
            $sir138TropicoHits++
            if ($sir138TropicoHits -eq 2) {
                $r.Cells.Item(1,8).Value2 = "SXH878"
                Write-Host "UPDATE row" $i ": Tropico Natal SIR138 -> SXH878"
                $updates++
            }
        }
        elseif ($placa -eq "TAY157" -and $proyecto -eq "BULEVART VERDE (2026)" -and $material -eq "BASE GRANULAR") {
            $r.Cells.Item(1,8).Value2 = "TJZ031"
            Write-Host "UPDATE row" $i ": Bulevar Verde TAY157 -> TJZ031"
            $updates++
        }
        elseif ($placa -eq "WFB877" -and $proyecto -eq "ACENTO (2026)" -and $material -eq "ARENA CONCRETO") {
            $r.Cells.Item(1,8).Value2 = "TJZ668"
            Write-Host "UPDATE row" $i ": Acento WFB877 -> TJZ668"
            $updates++
        }
        elseif ($placa -eq "TJZ668" -and $proyecto -eq "TURQUESA (2026)" -and $material -eq "BASE GRANULAR") {
            $r.Cells.Item(1,8).Value2 = "AEB707"
            Write-Host "UPDATE row" $i ": Turquesa TJZ668 -> AEB707"
            $updates++
        }
    }

    Write-Host "TOTAL UPDATES:" $updates "(expected 4)"

    $nitFormula = '=_xlfn.XLOOKUP(Tabla6[[#This Row],[CLIENTE]],Empresa[Empresa],Empresa[Nit-CC],"ahh")'
    $provFormula = '=VLOOKUP(_xlfn.XLOOKUP(Tabla6[[#This Row],[PLACA]],Vehiculos[PLACA],Vehiculos[IdPropietarios],"AHH",0,1),Propietarios[[IdPropietarios]:[Apellidos]],14,FALSE)'

    $newRows = @(
        @{ cliente="CONSTRUCTORA CAPITAL MEDELLIN S.A.S"; proyecto="ACENTO (2026)"; encargado="ELKIN"; contacto=3003237164; placa="TJZ031"; tipo="TP"; cargue="ACENTO"; descargue="AGREGADOS DEL NORTE"; material="TIERRA" },
        @{ cliente="CONSTRUCTORA CAPITAL MEDELLIN S.A.S"; proyecto="ACENTO (2026)"; encargado="ELKIN"; contacto=3003237164; placa="TJZ668"; tipo="TP"; cargue="ACENTO"; descargue="AGREGADOS DEL NORTE"; material="TIERRA" },
        @{ cliente="JVR S.A.S"; proyecto="LA LIBERTAD"; encargado="JHONATAN"; contacto=3014876029; placa="AEB707"; tipo="TP"; cargue="LA LIBERTAD"; descargue="RECICLADOS INDUSTRIALES DE COLOMBIA SAS"; material="TIERRA" },
        @{ cliente="VIAS S.A.S"; proyecto="RIO SECRETO - RECREO (2026)"; encargado="MARIA FERNANDA"; contacto=3197632361; placa="TRL071"; tipo="TP"; cargue="RIO RECREO"; descargue="CONASFALTOS"; material="TIERRA" },
        @{ cliente="VIAS S.A.S"; proyecto="RIO SECRETO - RECREO (2026)"; encargado="MARIA FERNANDA"; contacto=3197632361; placa="TAY131"; tipo="TP"; cargue="RIO RECREO"; descargue="CONASFALTOS"; material="TIERRA" },
        @{ cliente="VIAS S.A.S"; proyecto="RIO SECRETO - RECREO (2026)"; encargado="MARIA FERNANDA"; contacto=3197632361; placa="TAY155"; tipo="TP"; cargue="RIO RECREO"; descargue="CONASFALTOS"; material="TIERRA" },
        @{ cliente="VIAS S.A.S"; proyecto="RIO SECRETO - RECREO (2026)"; encargado="MARIA FERNANDA"; contacto=3197632361; placa="SZR131"; tipo="TP"; cargue="RIO RECREO"; descargue="CONASFALTOS"; material="TIERRA" },
        @{ cliente="VIAS S.A.S"; proyecto="RIO SECRETO - RECREO (2026)"; encargado="MARIA FERNANDA"; contacto=3197632361; placa="TRG320"; tipo="TP"; cargue="RIO RECREO"; descargue="CONASFALTOS"; material="TIERRA" },
        @{ cliente="VIAS S.A.S"; proyecto="RIO SECRETO - RECREO (2026)"; encargado="MARIA FERNANDA"; contacto=3197632361; placa="EQW936"; tipo="TP"; cargue="RIO RECREO"; descargue="CONASFALTOS"; material="TIERRA" },
        @{ cliente="VIAS S.A.S"; proyecto="RIO SECRETO - RECREO (2026)"; encargado="MARIA FERNANDA"; contacto=3197632361; placa="WOX130"; tipo="TP"; cargue="RIO RECREO"; descargue="CONASFALTOS"; material="TIERRA" }
    )

    $fecha = (Get-Date -Year 2026 -Month 9 -Day 21)
    $fechaEjDate = (Get-Date -Year 2026 -Month 9 -Day 22)

    foreach ($nr in $newRows) {
        $newRow = $tbl.ListRows.Add()
        $rng = $newRow.Range

        $arr = New-Object 'object[,]' 1,13
        $arr[0,0]  = $fecha.ToOADate()
        $arr[0,1]  = $nr.cliente
        $arr[0,2]  = $null
        $arr[0,3]  = $nr.proyecto
        $arr[0,4]  = $nr.encargado
        $arr[0,5]  = [double]$nr.contacto
        $arr[0,6]  = $null
        $arr[0,7]  = $nr.placa
        $arr[0,8]  = $fechaEjDate.ToOADate()
        $arr[0,9]  = $nr.tipo
        $arr[0,10] = $nr.cargue
        $arr[0,11] = $nr.descargue
        $arr[0,12] = $nr.material

        $rng.Value2 = $arr

        $newRow2 = $tbl.ListRows.Item($tbl.ListRows.Count)
        $rng2 = $newRow2.Range
        $rng2.Cells.Item(1,3).Formula = $nitFormula
        $rng2.Cells.Item(1,7).Formula = $provFormula
        Write-Host "Added row:" $nr.proyecto $nr.placa $nr.material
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
