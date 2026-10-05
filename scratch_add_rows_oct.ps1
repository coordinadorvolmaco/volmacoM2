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

$newRows = @(
    @{fs=46292.0; cli="CONSORCIO GIN 45"; proy="IE FEDERICO OZANAM"; enc=""; con=""; placa="AEB707"; fe=46292.52; tipo="TP"; car="IE FEDERICO OZANAM"; des="CONASFALTOS"; mat="ESCOMBRO CON PALEROS"},
    @{fs=46293.0; cli=$CCM; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="WFB877"; fe=46293.70; tipo="TP"; car="SAHARA"; des="VILLA VENTO"; mat="TRITURADO 3/4"},
    @{fs=46293.0; cli=$CCM; proy="MURANO (2026)"; enc="ARMANDO"; con="3161237719"; placa="TAY157"; fe=46293.71; tipo="TP"; car="SAHARA"; des="MURANO"; mat="ARENA CONCRETO"},
    @{fs=46293.0; cli=$CCM; proy="MURANO (2026)"; enc="ARMANDO"; con="3161237719"; placa="JYN002"; fe=46293.72; tipo="TP"; car="SAHARA"; des="MURANO"; mat="TRITURADO 3/4"},
    @{fs=46293.0; cli=$CCM; proy="TURQUESA (2026)"; enc="ALVARO"; con="3012471124"; placa="SNO468"; fe=46293.73; tipo="TP"; car="GRAVAS"; des="TURQUESA"; mat="TRITURADO 3/4"},
    @{fs=46293.0; cli=$CCM; proy="TURQUESA (2026)"; enc="ALVARO"; con="3012471124"; placa="SNO468"; fe=46293.74; tipo="TP"; car="GRAVAS"; des="TURQUESA"; mat="TRITURADO 3/4"},
    @{fs=46293.0; cli=$CCM; proy="TURQUESA (2026)"; enc="ALVARO"; con="3012471124"; placa="SNO468"; fe=46293.75; tipo="TP"; car="GRAVAS"; des="TURQUESA"; mat="ARENA CONCRETO"},
    @{fs=46293.0; cli="MARTHA RUTH BOLIVAR ZULUAGA"; proy="IE CONCEJO LA ESTRELLA"; enc="NEIDER CHAVEZ"; con="3016637665"; placa="AEB707"; fe=46293.50; tipo="TP"; car="CONCEJO LA ESTRELLA"; des="CONASFALTOS"; mat="ESCOMBRO CON PALEROS"},
    @{fs=46293.0; cli="CEMCA CONSTRUCIVIL S.A.S"; proy="AMPLIACION FABRICAS UNIDAS"; enc="HERMES"; con="3104684570"; placa="SIR138"; fe=46293.55; tipo="TP"; car="CEMCA"; des="CONASFALTOS"; mat="ESCOMBRO"}
)

try {
    $wb = $excel.Workbooks.Open($FilePath)
    $ws = $wb.Worksheets.Item("PROGRAMACION")
    $tbl = $ws.ListObjects.Item("Tabla6")

    $n0 = $tbl.ListRows.Count
    Write-Host "Initial ListRows.Count: $n0"
    if ($n0 -ne 6450) { $wb.Close($false); throw "Expected 6450 rows, found $n0" }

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
        $out = @()
        foreach ($c in 1..13) { $out += [string]$r.Cells.Item(1,$c).Text }
        Write-Host ("row=$i | " + ($out -join " | "))
    }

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
