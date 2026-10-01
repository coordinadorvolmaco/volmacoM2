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
    if ($rowCount0 -ne 6443) {
        Write-Host "ABORT: expected 6443 rows, found $rowCount0. Table changed since last check."
        $wb.Close($false)
        throw "Row count mismatch, aborting safely."
    }

    # Expected content for each row to delete: index -> placa, proyecto substring, material substring
    $expected = @{
        6443 = @{placa="LKH889"; proy="CORAZON TANQUES EPM"; mat="BASE"}
        6442 = @{placa="JYM506"; proy="CORAZON TANQUES EPM"; mat="TRITURADO 3/4"}
        6441 = @{placa="WCN695"; proy="ACENTO"; mat="TIERRA"}
        6440 = @{placa="TJZ031"; proy="ACENTO"; mat="TIERRA"}
        6439 = @{placa="SIR138"; proy="ACENTO"; mat="TIERRA"}
        6438 = @{placa="SXH878"; proy="ACENTO"; mat="TIERRA"}
        6437 = @{placa="TSZ696"; proy="ACENTO"; mat="ARENA CONCRETO"}
        6436 = @{placa="AEB707"; proy="ACENTO"; mat="ARENA CONCRETO"}
        6435 = @{placa="EXU606"; proy="ACENTO"; mat="TRITURADO 3/4"}
        6434 = @{placa="WFB877"; proy="ACENTO"; mat="TRITURADO 3/4"}
        6433 = @{placa="TJZ668"; proy="MURANO"; mat="ARENA CONCRETO"}
        6432 = @{placa="JYN002"; proy="MURANO"; mat="ARENA MORTERO"}
        6431 = @{placa="SNS534"; proy="TURQUESA"; mat="TRITURADO 3/4"}
        6430 = @{placa="SNS534"; proy="TURQUESA"; mat="ARENA CONCRETO"}
        6429 = @{placa="TGA102"; proy="VILLA VENTO"; mat="TRITURADO 3/8"}
        6428 = @{placa="EQW936"; proy="VILLA VENTO"; mat="TRITURADO 3/4"}
        6427 = @{placa="SOR250"; proy="VILLA VENTO"; mat="ARENA CONCRETO"}
        6426 = @{placa="TAY157"; proy="VILLA VENTO"; mat="ARENA CONCRETO"}
        6424 = @{placa="JYM506"; proy="ARANJUEZ"; mat="ARENA CONCRETO"}
        6423 = @{placa="SNQ221"; proy="ARISTA"; mat="CARRANCHO DELGADO"}
    }

    $delIndices = @(6443,6442,6441,6440,6439,6438,6437,6436,6435,6434,6433,6432,6431,6430,6429,6428,6427,6426,6424,6423)

    foreach ($idx in $delIndices) {
        $r = $tbl.ListRows.Item($idx).Range
        $placa = [string]$r.Cells.Item(1,8).Value2
        $proy = [string]$r.Cells.Item(1,4).Value2
        $mat = [string]$r.Cells.Item(1,13).Value2
        $exp = $expected[$idx]
        if ($placa -ne $exp.placa -or -not $proy.ToUpper().Contains($exp.proy) -or -not $mat.ToUpper().Contains($exp.mat)) {
            Write-Host "MISMATCH at row $idx : got placa=$placa proy=$proy mat=$mat, expected placa=$($exp.placa) proy contains=$($exp.proy) mat contains=$($exp.mat)"
            $wb.Close($false)
            throw "Verification mismatch at row $idx, aborting safely before any delete."
        }
    }
    Write-Host "All 20 rows verified OK. Proceeding with deletes."

    foreach ($idx in $delIndices) {
        $tbl.ListRows.Item($idx).Delete()
    }

    $rowCountAfterDelete = $tbl.ListRows.Count
    Write-Host "After delete ListRows.Count:" $rowCountAfterDelete

    # ---- Rows to add for 2026-09-24 (17 reconciled rows) ----
    $rows2409 = @(
        @{fs=46289; cli="CONSTRUCTORA CAPITAL MEDELLIN S.A.S"; proy="ARISTA (2026)"; enc="VOLMACO"; con="3145495686"; placa="SNQ221"; fe=46289.475; tipo="TP"; car="LA VALERIA"; des="ARISTA"; mat="CARRANCHO"}
        @{fs=46289; cli="INTEGRAR CONSTRUCCIONES SAS"; proy="OBRA ARANJUEZ"; enc="WILDER"; con="3208302352"; placa="JYM506"; fe=46289.490; tipo="SM"; car="CONDOR"; des="ARANJUEZ"; mat="ARENA CONCRETO"}
        @{fs=46289; cli="CALCULO Y CONSTRUCCIONES"; proy="CALCULO Y CONSTRUCCIONES"; enc="JUAN CAMILO"; con=""; placa="AEB707"; fe=46289.798; tipo="SM"; car="CONDOR"; des="CALCULO Y CONSTRUCCIONES"; mat="ARENA CONCRETO"}
        @{fs=46289; cli="CALCULO Y CONSTRUCCIONES"; proy="CALCULO Y CONSTRUCCIONES"; enc="JUAN CAMILO"; con=""; placa="JYM506"; fe=46289.798; tipo="SM"; car="CONDOR"; des="CALCULO Y CONSTRUCCIONES"; mat="TRITURADO 3/4"}
        @{fs=46289; cli="CONSTRUCTORA CAPITAL MEDELLIN S.A.S"; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="SNP226"; fe=46289.788; tipo="TP"; car="SAHARA"; des="VILLA VENTO"; mat="ARENA CONCRETO"}
        @{fs=46289; cli="CONSTRUCTORA CAPITAL MEDELLIN S.A.S"; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="EQX234"; fe=46289.788; tipo="TP"; car="SAHARA"; des="VILLA VENTO"; mat="TRITURADO 3/4"}
        @{fs=46289; cli="CONSTRUCTORA CAPITAL MEDELLIN S.A.S"; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="SOR250"; fe=46289.788; tipo="TP"; car="SAHARA"; des="VILLA VENTO"; mat="TRITURADO 3/8"}
        @{fs=46289; cli="CONSTRUCTORA CAPITAL MEDELLIN S.A.S"; proy="MURANO (2026)"; enc="ARMANDO"; con="3161237719"; placa="SOR250"; fe=46289.798; tipo="TP"; car="ARENAS DEL SUR"; des="MURANO"; mat="ARENA MORTERO"}
        @{fs=46289; cli="CONSTRUCTORA CAPITAL MEDELLIN S.A.S"; proy="MURANO (2026)"; enc="ARMANDO"; con="3161237719"; placa="SOR250"; fe=46289.798; tipo="TP"; car="SAHARA"; des="MURANO"; mat="ARENA CONCRETO"}
        @{fs=46289; cli="CONSTRUCTORA CAPITAL MEDELLIN S.A.S"; proy="ACENTO (2026)"; enc="ELKIN"; con="3003237162"; placa="EQW936"; fe=46289.798; tipo="TP"; car="GRAVAS"; des="ACENTO"; mat="TRITURADO 3/4"}
        @{fs=46289; cli="CONSTRUCTORA CAPITAL MEDELLIN S.A.S"; proy="ACENTO (2026)"; enc="ELKIN"; con="3003237162"; placa="TAY157"; fe=46289.798; tipo="TP"; car="GRAVAS"; des="ACENTO"; mat="TRITURADO 3/4"}
        @{fs=46289; cli="CONSTRUCTORA CAPITAL MEDELLIN S.A.S"; proy="ACENTO (2026)"; enc="ELKIN"; con="3003237162"; placa="TJZ668"; fe=46289.798; tipo="TP"; car="GRAVAS"; des="ACENTO"; mat="ARENA CONCRETO"}
        @{fs=46289; cli="CONSTRUCTORA CAPITAL MEDELLIN S.A.S"; proy="ACENTO (2026)"; enc="ELKIN"; con="3003237162"; placa="STA530"; fe=46289.798; tipo="TP"; car="GRAVAS"; des="ACENTO"; mat="ARENA CONCRETO"}
        @{fs=46289; cli="CONSTRUCTORA CAPITAL MEDELLIN S.A.S"; proy="TURQUESA (2026)"; enc="ALVARO"; con="3012471124"; placa="SNO468"; fe=46289.798; tipo="TP"; car="GRAVAS"; des="TURQUESA"; mat="ARENA CONCRETO"}
        @{fs=46289; cli="CONSTRUCTORA CAPITAL MEDELLIN S.A.S"; proy="TURQUESA (2026)"; enc="ALVARO"; con="3012471124"; placa="SNO468"; fe=46289.798; tipo="TP"; car="GRAVAS"; des="TURQUESA"; mat="ARENA CONCRETO"}
        @{fs=46289; cli="CONSTRUCTORA CAPITAL MEDELLIN S.A.S"; proy="TURQUESA (2026)"; enc="ALVARO"; con="3012471124"; placa="SNO468"; fe=46289.798; tipo="TP"; car="GRAVAS"; des="TURQUESA"; mat="TRITURADO 3/4"}
        @{fs=46289; cli="CONSTRUCTORA CAPITAL MEDELLIN S.A.S"; proy="TURQUESA (2026)"; enc="ALVARO"; con="3012471124"; placa="JYN002"; fe=46289.798; tipo="TP"; car="GRAVAS"; des="TURQUESA"; mat="TRITURADO 3/4"}
    )

    # ---- Rows to add for 2026-04-25 (8 rows: CEMCA/Fabricas Unidas + Villa Vento) ----
    $rows2504 = @(
        @{fs=46137; cli="CEMCA CONSTRUCIVIL S.A.S"; proy="INTERCAMBIO VIAL FABRICAS UNIDAS"; enc="HERMES"; con="3104684570"; placa="JYM506"; fe=46137.5; tipo="SM"; car="CONDOR"; des="FABRICAS UNIDAS"; mat="ARENA Y TRITURADO"}
        @{fs=46137; cli="CEMCA CONSTRUCIVIL S.A.S"; proy="INTERCAMBIO VIAL FABRICAS UNIDAS"; enc="HERMES"; con="3104684570"; placa="JYM506"; fe=46137.55; tipo="SM"; car="FABRICAS UNIDAS"; des="CONASFALTOS"; mat="ESCOMBRO"}
        @{fs=46137; cli="CEMCA CONSTRUCIVIL S.A.S"; proy="INTERCAMBIO VIAL FABRICAS UNIDAS"; enc="HERMES"; con="3104684570"; placa="SIR138"; fe=46137.6; tipo="TP"; car="FABRICAS UNIDAS"; des="CONASFALTOS"; mat="ESCOMBRO"}
        @{fs=46137; cli="CONSTRUCTORA CAPITAL MEDELLIN S.A.S"; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="TAY157"; fe=46137.7; tipo="TP"; car="SAHARA"; des="VILLA VENTO"; mat="ARENA CONCRETO"}
        @{fs=46137; cli="CONSTRUCTORA CAPITAL MEDELLIN S.A.S"; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="TAY157"; fe=46137.71; tipo="TP"; car="SAHARA"; des="VILLA VENTO"; mat="ARENA CONCRETO"}
        @{fs=46137; cli="CONSTRUCTORA CAPITAL MEDELLIN S.A.S"; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="SNP226"; fe=46137.72; tipo="TP"; car="SAHARA"; des="VILLA VENTO"; mat="ARENA CONCRETO"}
        @{fs=46137; cli="CONSTRUCTORA CAPITAL MEDELLIN S.A.S"; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="TAY157"; fe=46137.73; tipo="TP"; car="SAHARA"; des="VILLA VENTO"; mat="TRITURADO 3/8"}
        @{fs=46137; cli="CONSTRUCTORA CAPITAL MEDELLIN S.A.S"; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="WFB877"; fe=46137.74; tipo="TP"; car="SAHARA"; des="VILLA VENTO"; mat="TRITURADO 3/8"}
    )

    $allRows = $rows2409 + $rows2504
    Write-Host "Total rows to add:" $allRows.Count

    foreach ($row in $allRows) {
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

    # Set formulas for all newly added rows (last $allRows.Count rows)
    $newCount = $allRows.Count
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
