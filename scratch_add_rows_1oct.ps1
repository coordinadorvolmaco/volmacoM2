param(
    [Parameter(Mandatory=$true)][string]$FilePath
)

$ErrorActionPreference = "Stop"

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

$nitFormula = '=_xlfn.XLOOKUP(Tabla6[[#This Row],[CLIENTE]],Empresa[Empresa],Empresa[Nit-CC],"ahh")'
$provFormula = '=VLOOKUP(_xlfn.XLOOKUP(Tabla6[[#This Row],[PLACA]],Vehiculos[PLACA],Vehiculos[IdPropietarios],"AHH",0,1),Propietarios[[IdPropietarios]:[Apellidos]],14,FALSE)'

$CCM = "CONSTRUCTORA CAPITAL MEDELLIN S.A.S"
$CYC = "CALCULO Y CONSTRUCCIONES S.A.S"
$FS = 46296.0
$FS2 = 46297.0

$newRows = @(
    @{fs=$FS; cli=$CCM; proy="MURANO (2026)"; enc="ARMANDO"; con="3161237719"; placa="TAY157"; fe=46296.45; tipo="TP"; car="SAHARA"; des="MURANO"; mat="ARENA CONCRETO"},
    @{fs=$FS; cli=$CCM; proy="MURANO (2026)"; enc="ARMANDO"; con="3161237719"; placa="SOR250"; fe=46296.46; tipo="TP"; car="SAHARA"; des="MURANO"; mat="ARENA CONCRETO"},
    @{fs=$FS; cli=$CCM; proy="MURANO (2026)"; enc="ARMANDO"; con="3161237719"; placa="TAY157"; fe=46296.47; tipo="TP"; car="SAHARA"; des="MURANO"; mat="ARENA CONCRETO"},
    @{fs=$FS; cli=$CCM; proy="MURANO (2026)"; enc="ARMANDO"; con="3161237719"; placa="SOR250"; fe=46296.48; tipo="TP"; car="SAHARA"; des="MURANO"; mat="ARENA CONCRETO"},
    @{fs=$FS; cli=$CCM; proy="TURQUESA (2026)"; enc="ALVARO"; con="3012471124"; placa="SNO468"; fe=46296.50; tipo="TP"; car="GRAVAS"; des="TURQUESA"; mat="ARENA CONCRETO"},
    @{fs=$FS; cli=$CCM; proy="TURQUESA (2026)"; enc="ALVARO"; con="3012471124"; placa="SNO468"; fe=46296.51; tipo="TP"; car="GRAVAS"; des="TURQUESA"; mat="TRITURADO 3/4"},
    @{fs=$FS; cli=$CYC; proy="CORAZON TANQUES EPM"; enc="JUAN CAMILO"; con="3176757301"; placa="AEB707"; fe=46296.52; tipo="SM"; car="CONDOR"; des="BOMBEO CORAZON"; mat="ARENILLA"},
    @{fs=$FS; cli=$CCM; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="STA530"; fe=46296.60; tipo="TP"; car="SAHARA"; des="VILLA VENTO"; mat="ARENA CONCRETO"},
    @{fs=$FS; cli=$CCM; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="SNS534"; fe=46296.61; tipo="TP"; car="SAHARA"; des="VILLA VENTO"; mat="TRITURADO 3/4"},
    @{fs=$FS; cli=$CCM; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="TGA102"; fe=46296.62; tipo="TP"; car="SAHARA"; des="VILLA VENTO"; mat="TRITURADO 3/8"},
    @{fs=$FS; cli=$CYC; proy="EL POLVORIN - 1094 (2026)"; enc="JUAN CAMILO"; con="3176757302"; placa="JYM506"; fe=46296.63; tipo="TP"; car="CONDOR"; des="EL POLVORIN"; mat="BASE GRANULAR"},
    @{fs=$FS; cli=$CYC; proy="EL POLVORIN - 1094 (2026)"; enc="JUAN CAMILO"; con="3176757302"; placa="AEB707"; fe=46296.64; tipo="TP"; car="CONDOR"; des="EL POLVORIN"; mat="BASE GRANULAR"},
    @{fs=$FS; cli=$CYC; proy="EL POLVORIN - 1094 (2026)"; enc="JUAN CAMILO"; con="3176757302"; placa="JYM506"; fe=46296.65; tipo="TP"; car="CONDOR"; des="EL POLVORIN"; mat='TRITURADO 1"'},
    @{fs=$FS; cli=$CCM; proy="ACENTO (2026)"; enc="ELKIN"; con="3003237164"; placa="TJZ031"; fe=46296.70; tipo="TP"; car="GRAVAS"; des="ACENTO"; mat="TRITURADO 3/4"},
    @{fs=$FS; cli=$CCM; proy="ACENTO (2026)"; enc="ELKIN"; con="3003237164"; placa="JYN002"; fe=46296.71; tipo="TP"; car="GRAVAS"; des="ACENTO"; mat="ARENA CONCRETO"},
    @{fs=$FS; cli=$CCM; proy="ACENTO (2026)"; enc="ELKIN"; con="3003237164"; placa="TJZ031"; fe=46296.72; tipo="TP"; car="SANTA RITA"; des="ACENTO"; mat="ARENILLA"},
    @{fs=$FS; cli=$CCM; proy="ACENTO (2026)"; enc="ELKIN"; con="3003237164"; placa="STA530"; fe=46296.73; tipo="TP"; car="SAN AGUSTIN"; des="ACENTO"; mat="TRITURADO 3/4"},
    @{fs=$FS; cli=$CCM; proy="ACENTO (2026)"; enc="ELKIN"; con="3003237164"; placa="TGA102"; fe=46296.74; tipo="TP"; car="SAN AGUSTIN"; des="ACENTO"; mat="TRITURADO 3/4"},
    @{fs=$FS2; cli="CEMCA CONSTRUCIVIL S.A.S"; proy="AMPLIACION FABRICAS UNIDAS"; enc="HERMES"; con="3104684570"; placa="AEB707"; fe=46297.50; tipo="SM"; car="CONDOR"; des="FABRICAS UNIDAS"; mat="ARENILLA"},
    @{fs=$FS2; cli="CEMCA CONSTRUCIVIL S.A.S"; proy="AMPLIACION FABRICAS UNIDAS"; enc="HERMES"; con="3104684570"; placa="AEB707"; fe=46297.51; tipo="TP"; car="CEMCA"; des="CONASFALTOS"; mat="ESCOMBRO"},
    @{fs=$FS2; cli="CEMCA CONSTRUCIVIL S.A.S"; proy="AMPLIACION FABRICAS UNIDAS"; enc="HERMES"; con="3104684570"; placa="JYM506"; fe=46297.52; tipo="SM"; car="CONDOR"; des="FABRICAS UNIDAS"; mat="BASE GRANULAR"},
    @{fs=$FS2; cli="MARTHA RUTH BOLIVAR ZULUAGA"; proy="IE CONCEJO LA ESTRELLA"; enc="NEIDER CHAVEZ"; con="3016637665"; placa="AEB707"; fe=46297.53; tipo="TP"; car="CONDOR"; des="CONCEJO LA ESTRELLA"; mat="ESCOMBRO CON PALEROS"},
    @{fs=$FS2; cli=$CCM; proy="ARTESIA (2026)"; enc="JHON JAIRO BRUNAL"; con="3217457904"; placa="TJZ031"; fe=46297.54; tipo="SM"; car="CONDOR"; des="ARTESIA"; mat="BASE GRANULAR"},
    @{fs=$FS2; cli=$CCM; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="SOR250"; fe=46297.60; tipo="TP"; car="SAHARA"; des="VILLA VENTO"; mat="ARENA CONCRETO"},
    @{fs=$FS2; cli=$CCM; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="SNS534"; fe=46297.61; tipo="TP"; car="SAHARA"; des="VILLA VENTO"; mat="ARENA CONCRETO"},
    @{fs=$FS2; cli=$CCM; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="STA530"; fe=46297.62; tipo="TP"; car="SAHARA"; des="VILLA VENTO"; mat="TRITURADO 3/8"},
    @{fs=$FS2; cli=$CCM; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="SNP226"; fe=46297.63; tipo="TP"; car="SAHARA"; des="VILLA VENTO"; mat="TRITURADO 3/4"},
    @{fs=$FS2; cli=$CCM; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="SOR250"; fe=46297.64; tipo="TP"; car="AMAGA"; des="VILLA VENTO"; mat="ARENON"},
    @{fs=$FS2; cli=$CCM; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="EQX234"; fe=46297.65; tipo="TP"; car="CONDOR"; des="VILLA VENTO"; mat="BASE GRANULAR"},
    @{fs=$FS2; cli=$CCM; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="SZO811"; fe=46297.66; tipo="TP"; car="CONDOR"; des="VILLA VENTO"; mat="BASE GRANULAR"},
    @{fs=$FS2; cli=$CCM; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="TAY157"; fe=46297.67; tipo="TP"; car="SAHARA"; des="VILLA VENTO"; mat="PIEDRA DE GAVION"}
)

try {
    $wb = $excel.Workbooks.Open($FilePath)
    if ($wb.ReadOnly) { $wb.Close($false); throw "Workbook opened READ-ONLY (file in use)" }
    $ws = $wb.Worksheets.Item("PROGRAMACION")
    $tbl = $ws.ListObjects.Item("Tabla6")

    $n0 = $tbl.ListRows.Count
    Write-Host "Initial ListRows.Count: $n0"
    if ($n0 -ne 6484) { $wb.Close($false); throw "Expected 6484 rows, found $n0" }

    $k = 0
    foreach ($row in $newRows) {
        $k++
        $newRow = $tbl.ListRows.Add()
        $rng = $newRow.Range
        $arr = New-Object 'object[,]' 1,13
        $arr[0,0] = [double]$row.fs
        $arr[0,1] = [string]$row.cli
        $arr[0,2] = ""
        $arr[0,3] = [string]$row.proy
        $arr[0,4] = [string]$row.enc
        $arr[0,5] = [string]$row.con
        $arr[0,6] = ""
        $arr[0,7] = [string]$row.placa
        $arr[0,8] = [double]$row.fe
        $arr[0,9] = [string]$row.tipo
        $arr[0,10] = [string]$row.car
        $arr[0,11] = [string]$row.des
        $arr[0,12] = [string]$row.mat
        $rng.Value2 = $arr
        Write-Host "Added row $k"
    }

    $n1 = $tbl.ListRows.Count
    Write-Host "After add ListRows.Count: $n1"
    $start = $n1 - $newRows.Count + 1
    for ($i = $start; $i -le $n1; $i++) {
        $r = $tbl.ListRows.Item($i).Range
        $r.Cells.Item(1,3).Formula = $nitFormula
        $r.Cells.Item(1,7).Formula = $provFormula
    }
    for ($i = $start; $i -le $n1; $i++) {
        $r = $tbl.ListRows.Item($i).Range
        $o = @()
        foreach ($c in 1..13) { $o += [string]$r.Cells.Item(1,$c).Text }
        Write-Host ("row=$i | " + ($o -join " | "))
    }

    for ($t = 0; $t -lt 120 -and $excel.CalculationState -ne 0; $t++) { Start-Sleep -Milliseconds 500 }
    $before = (Get-Item -LiteralPath $FilePath).LastWriteTime
    $saved = $false
    for ($a = 1; $a -le 4 -and -not $saved; $a++) {
        try { $wb.Save() } catch { Write-Host "Save attempt $a failed: $($_.Exception.Message)"; Start-Sleep -Seconds 3; continue }
        Start-Sleep -Seconds 2
        $after = (Get-Item -LiteralPath $FilePath).LastWriteTime
        if ($after -gt $before) { $saved = $true } else { Write-Host "Save attempt ${a} - disk unchanged, retrying"; Start-Sleep -Seconds 3 }
    }
    if (-not $saved) { throw "Save did not persist to disk" }
    Write-Host "SAVED (disk mtime now $after)"
    for ($a = 1; $a -le 5; $a++) { try { $wb.Close($false); break } catch { Start-Sleep -Seconds 2 } }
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
