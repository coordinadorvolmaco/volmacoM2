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

    $placas = @("WCR604","TAV243","TNH288","TGL234","TAY167","WFB820","WFB819","TAY161","WFB808","WFB870","TRL071","SNV338","GDZ053")

    $fecha = (Get-Date -Year 2026 -Month 9 -Day 22)
    $fechaEjDate = (Get-Date -Year 2026 -Month 9 -Day 22)

    foreach ($placa in $placas) {
        $newRow = $tbl.ListRows.Add()
        $rng = $newRow.Range

        $arr = New-Object 'object[,]' 1,13
        $arr[0,0]  = $fecha.ToOADate()
        $arr[0,1]  = "ISAAC SEPULVEDA"
        $arr[0,2]  = $null
        $arr[0,3]  = "ICATU"
        $arr[0,4]  = "ISAAC SEPULVEDA"
        $arr[0,5]  = $null
        $arr[0,6]  = $null
        $arr[0,7]  = $placa
        $arr[0,8]  = $fechaEjDate.ToOADate()
        $arr[0,9]  = "TP"
        $arr[0,10] = "ICATU"
        $arr[0,11] = "CONASFALTOS"
        $arr[0,12] = "TIERRA"

        $rng.Value2 = $arr

        $newRow2 = $tbl.ListRows.Item($tbl.ListRows.Count)
        $rng2 = $newRow2.Range
        $rng2.Cells.Item(1,3).Formula = $nitFormula
        $rng2.Cells.Item(1,7).Formula = $provFormula
        Write-Host "Added row:" $placa "ICATU TIERRA"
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
