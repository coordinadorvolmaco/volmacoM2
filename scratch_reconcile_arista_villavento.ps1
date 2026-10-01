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

    # 1. Swap Arista Escombro: SZO811 -> SNS534
    $r1 = $tbl.ListRows.Item(6394).Range
    $p1 = [string]$r1.Cells.Item(1,8).Value2
    $pr1 = [string]$r1.Cells.Item(1,4).Value2
    $m1 = [string]$r1.Cells.Item(1,13).Value2
    if ($p1.Trim() -eq "SZO811" -and $pr1.Trim() -eq "ARISTA (2026)" -and $m1.Trim() -eq "ESCOMBRO") {
        $r1.Cells.Item(1,8).Value2 = "SNS534"
        Write-Host "OK row 6394: SZO811 -> SNS534 (ARISTA / ESCOMBRO)"
    } else {
        throw "MISMATCH row 6394: placa=$p1 proyecto=$pr1 material=$m1"
    }

    # 2 & 3. Add rows
    $nitFormula = '=_xlfn.XLOOKUP(Tabla6[[#This Row],[CLIENTE]],Empresa[Empresa],Empresa[Nit-CC],"ahh")'
    $provFormula = '=VLOOKUP(_xlfn.XLOOKUP(Tabla6[[#This Row],[PLACA]],Vehiculos[PLACA],Vehiculos[IdPropietarios],"AHH",0,1),Propietarios[[IdPropietarios]:[Apellidos]],14,FALSE)'

    $CAP = "CONSTRUCTORA CAPITAL MEDELLIN S.A.S"

    function Row($placa,$tipo,$cargue,$descargue,$material) {
        return @{cliente=$CAP;proyecto="VILLA VENTO (2026)";encargado="ALEJANDRO";contacto=3104462745;placa=$placa;tipo=$tipo;cargue=$cargue;descargue=$descargue;material=$material}
    }

    # Today (23/09): STA530 arena concreto (ya adelantado)
    $todayRows = @(
        Row "STA530" "TP" "SAHARA" "VILLA VENTO" "ARENA CONCRETO"
    )

    # Tomorrow (24/09): resto de la solicitud
    $tomorrowRows = @(
        Row "TAY157" "TP" "SAHARA" "VILLA VENTO" "ARENA CONCRETO"
        Row "SOR250" "TP" "SAHARA" "VILLA VENTO" "ARENA CONCRETO"
        Row "EQW936" "TP" "SAHARA" "VILLA VENTO" "TRITURADO 3/4"
        Row "TGA102" "TP" "SAHARA" "VILLA VENTO" "TRITURADO 3/8"
    )

    function AddRows($rows, $fechaEjDate) {
        $fecha = (Get-Date -Year 2026 -Month 9 -Day 23)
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
            Write-Host "Added:" $r.proyecto $r.placa $r.material "fecha=$($fechaEjDate.ToString('yyyy-MM-dd'))"
        }
    }

    $fecha23 = (Get-Date -Year 2026 -Month 9 -Day 23)
    $fecha24 = (Get-Date -Year 2026 -Month 9 -Day 24)

    AddRows $todayRows $fecha23
    AddRows $tomorrowRows $fecha24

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
