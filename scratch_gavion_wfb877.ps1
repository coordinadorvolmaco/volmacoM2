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
    if ($wb.ReadOnly) { $wb.Close($false); throw "Workbook opened READ-ONLY (file in use)" }
    $ws = $wb.Worksheets.Item("PROGRAMACION")
    $tbl = $ws.ListObjects.Item("Tabla6")

    $n0 = $tbl.ListRows.Count
    Write-Host "Initial ListRows.Count: $n0"
    if ($n0 -ne 6515) { $wb.Close($false); throw "Expected 6515 rows, found $n0" }

    $r = $tbl.ListRows.Item(6515).Range
    if ([string]$r.Cells.Item(1,8).Value2 -ne "TAY157" -or [string]$r.Cells.Item(1,13).Value2 -ne "PIEDRA DE GAVION" -or [string]$r.Cells.Item(1,4).Value2 -ne "VILLA VENTO (2026)") {
        $wb.Close($false); throw "Row 6515 mismatch"
    }
    $r.Cells.Item(1,11).Value2 = "SANTA RITA"

    $newRow = $tbl.ListRows.Add()
    $rng = $newRow.Range
    $arr = New-Object 'object[,]' 1,13
    $arr[0,0] = [double]46297.0
    $arr[0,1] = "CONSTRUCTORA CAPITAL MEDELLIN S.A.S"
    $arr[0,2] = ""
    $arr[0,3] = "VILLA VENTO (2026)"
    $arr[0,4] = "ALEJANDRO"
    $arr[0,5] = "3104462745"
    $arr[0,6] = ""
    $arr[0,7] = "WFB877"
    $arr[0,8] = [double]46297.68
    $arr[0,9] = "TP"
    $arr[0,10] = "SAHARA"
    $arr[0,11] = "VILLA VENTO"
    $arr[0,12] = "TRITURADO 3/8"
    $rng.Value2 = $arr

    $n1 = $tbl.ListRows.Count
    $r2 = $tbl.ListRows.Item($n1).Range
    $r2.Cells.Item(1,3).Formula = $nitFormula
    $r2.Cells.Item(1,7).Formula = $provFormula

    foreach ($i in 6515, $n1) {
        $rr = $tbl.ListRows.Item($i).Range
        $o = @()
        foreach ($c in 1..13) { $o += [string]$rr.Cells.Item(1,$c).Text }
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
    Write-Host "SAVED (disk mtime now $after) ListRows.Count: $n1"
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
