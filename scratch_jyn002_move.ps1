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

    # Delete Villa Vento row (higher index first)
    $r1 = $tbl.ListRows.Item(6259).Range
    $p1 = [string]$r1.Cells.Item(1,8).Value2
    $pr1 = [string]$r1.Cells.Item(1,4).Value2
    if ($p1.Trim() -eq "JYN002" -and $pr1.Trim() -eq "VILLA VENTO (2026)") {
        $tbl.ListRows.Item(6259).Delete()
        Write-Host "DELETED row 6259 (JYN002 / VILLA VENTO)"
    } else {
        throw "MISMATCH at 6259: placa=$p1 proyecto=$pr1"
    }

    # Delete Acento row (lower index, unaffected by the above delete)
    $r2 = $tbl.ListRows.Item(6233).Range
    $p2 = [string]$r2.Cells.Item(1,8).Value2
    $pr2 = [string]$r2.Cells.Item(1,4).Value2
    if ($p2.Trim() -eq "JYN002" -and $pr2.Trim() -eq "ACENTO (2026)") {
        $tbl.ListRows.Item(6233).Delete()
        Write-Host "DELETED row 6233 (JYN002 / ACENTO)"
    } else {
        throw "MISMATCH at 6233: placa=$p2 proyecto=$pr2"
    }

    Write-Host "AFTER DELETES ListRows.Count:" $tbl.ListRows.Count

    # Add JYN002 to Rio Recreo
    $nitFormula = '=_xlfn.XLOOKUP(Tabla6[[#This Row],[CLIENTE]],Empresa[Empresa],Empresa[Nit-CC],"ahh")'
    $provFormula = '=VLOOKUP(_xlfn.XLOOKUP(Tabla6[[#This Row],[PLACA]],Vehiculos[PLACA],Vehiculos[IdPropietarios],"AHH",0,1),Propietarios[[IdPropietarios]:[Apellidos]],14,FALSE)'

    $fecha = (Get-Date -Year 2026 -Month 9 -Day 21)
    $fechaEjDate = (Get-Date -Year 2026 -Month 9 -Day 22)

    $newRow = $tbl.ListRows.Add()
    $rng = $newRow.Range
    $arr = New-Object 'object[,]' 1,13
    $arr[0,0]  = $fecha.ToOADate()
    $arr[0,1]  = "VIAS S.A.S"
    $arr[0,2]  = $null
    $arr[0,3]  = "RIO SECRETO - RECREO (2026)"
    $arr[0,4]  = "MARIA FERNANDA"
    $arr[0,5]  = [double]3197632361
    $arr[0,6]  = $null
    $arr[0,7]  = "JYN002"
    $arr[0,8]  = $fechaEjDate.ToOADate()
    $arr[0,9]  = "TP"
    $arr[0,10] = "RIO RECREO"
    $arr[0,11] = "CONASFALTOS"
    $arr[0,12] = "TIERRA"
    $rng.Value2 = $arr

    $newRow2 = $tbl.ListRows.Item($tbl.ListRows.Count)
    $rng2 = $newRow2.Range
    $rng2.Cells.Item(1,3).Formula = $nitFormula
    $rng2.Cells.Item(1,7).Formula = $provFormula
    Write-Host "ADDED: JYN002 RIO RECREO TIERRA"

    Write-Host "AFTER ADD ListRows.Count:" $tbl.ListRows.Count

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
