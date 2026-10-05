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
$MR = "MARTHA RUTH BOLIVAR ZULUAGA"
$FS = 46294.0

$newRows = @(
    @{fs=$FS; cli=$MR; proy="INSTITUCION EDUCATIVA SAN JOSE"; enc="NEIDER CHAVEZ"; con="3016637665"; placa="JYM506"; fe=46294.50; tipo="TP"; car="CONDOR"; des="SAN JOSE"; mat="ESCOMBRO CON PALEROS"},
    @{fs=$FS; cli=$MR; proy="IE CONCEJO LA ESTRELLA"; enc="NEIDER CHAVEZ"; con="3016637665"; placa="EQX234"; fe=46294.51; tipo="SM"; car="CONDOR"; des="CONCEJO LA ESTRELLA"; mat="BASE GRANULAR"},
    @{fs=$FS; cli="CEMCA CONSTRUCIVIL S.A.S"; proy="AMPLIACION FABRICAS UNIDAS"; enc="HERMES"; con="3104684570"; placa="SIR138"; fe=46294.52; tipo="TP"; car="CEMCA"; des="CONASFALTOS"; mat="ESCOMBRO"},
    @{fs=$FS; cli="ISAGEN ENERGIA PRODUCTIVA"; proy="CENTRAL JAGUAS PC 3400091506"; enc="JONNY HERRERA"; con="3105107955"; placa="AEB707"; fe=46294.53; tipo="SM"; car="CONDOR"; des="JAGUAS"; mat='TRITURADO 1 1/2"'},
    @{fs=$FS; cli=$CCM; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="STA530"; fe=46294.70; tipo="TP"; car="SAHARA"; des="VILLA VENTO"; mat="TRITURADO 3/8"},
    @{fs=$FS; cli=$CCM; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="TAY157"; fe=46294.71; tipo="TP"; car="SAHARA"; des="VILLA VENTO"; mat="ARENA CONCRETO"},
    @{fs=$FS; cli=$CCM; proy="VILLA VENTO (2026)"; enc="ALEJANDRO"; con="3104462745"; placa="SOR250"; fe=46294.72; tipo="TP"; car="SAHARA"; des="VILLA VENTO"; mat="TRITURADO 3/4"},
    @{fs=$FS; cli=$CCM; proy="ARISTA (2026)"; enc="ARMANDO"; con="3161237719"; placa="TGA102"; fe=46294.73; tipo="TP"; car="CONDOR"; des="ARISTA"; mat="TRITURADO 3/4"},
    @{fs=$FS; cli=$CCM; proy="TURQUESA (2026)"; enc="ALVARO"; con="3012471124"; placa="SNO468"; fe=46294.74; tipo="TP"; car="GRAVAS"; des="TURQUESA"; mat="ARENA CONCRETO"},
    @{fs=$FS; cli=$CCM; proy="TURQUESA (2026)"; enc="ALVARO"; con="3012471124"; placa="SNO468"; fe=46294.75; tipo="TP"; car="GRAVAS"; des="TURQUESA"; mat="TRITURADO 3/4"}
)

try {
    $wb = $excel.Workbooks.Open($FilePath)
    $ws = $wb.Worksheets.Item("PROGRAMACION")
    $tbl = $ws.ListObjects.Item("Tabla6")

    $n0 = $tbl.ListRows.Count
    Write-Host "Initial ListRows.Count: $n0"
    if ($n0 -ne 6459) { $wb.Close($false); throw "Expected 6459 rows, found $n0" }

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
