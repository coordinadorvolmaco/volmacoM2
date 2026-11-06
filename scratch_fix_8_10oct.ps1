param(
    [Parameter(Mandatory=$true)][string]$FilePath,
    [Parameter(Mandatory=$true)][string]$RowsJson
)

$ErrorActionPreference = "Stop"
$rows = Get-Content -LiteralPath $RowsJson -Raw -Encoding UTF8 | ConvertFrom-Json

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
    if ($n0 -ne 6568) { $wb.Close($false); throw "Expected 6568 rows, found $n0" }

    $found = @{}
    foreach ($sh in $wb.Worksheets) { foreach ($lo in $sh.ListObjects) { if ($lo.Name -eq "Vehiculos") {
        $pc = $lo.ListColumns.Item("PLACA").Index
        foreach ($lr in $lo.ListRows) { $v = ([string]$lr.Range.Cells.Item(1,$pc).Value2).Trim().ToUpper(); if ($v -eq "SNS638" -or $v -eq "WCN295") { $found[$v] = $true } }
    } } }
    Write-Host ("Vehiculos found: " + (($found.Keys | Sort-Object) -join ","))
    if (-not $found["SNS638"]) { $wb.Close($false); throw "SNS638 not in Vehiculos" }

    $r43 = $tbl.ListRows.Item(6543).Range
    if ([string]$r43.Cells.Item(1,8).Value2 -ne "WCN695" -or [string]$r43.Cells.Item(1,4).Value2 -ne "MURANO (2026)") { $wb.Close($false); throw "Row 6543 mismatch" }
    $r59 = $tbl.ListRows.Item(6559).Range
    if ([string]$r59.Cells.Item(1,8).Value2 -ne "TJZ668" -or [string]$r59.Cells.Item(1,4).Value2 -ne "INSTITUCION EDUCATIVA SAN JOSE") { $wb.Close($false); throw "Row 6559 mismatch" }
    $r60 = $tbl.ListRows.Item(6560).Range
    if ([string]$r60.Cells.Item(1,8).Value2 -ne "JYN002" -or [string]$r60.Cells.Item(1,4).Value2 -ne "INSTITUCION EDUCATIVA SAN JOSE") { $wb.Close($false); throw "Row 6560 mismatch" }

        $r60.Cells.Item(1,10).Value2 = "TP"
    $tbl.ListRows.Item(6559).Delete()
    Write-Host "After delete: $($tbl.ListRows.Count)"

    foreach ($row in $rows) {
        $newRow = $tbl.ListRows.Add()
        $arr = New-Object 'object[,]' 1,13
        $arr[0,0] = [double]$row.fs; $arr[0,1] = [string]$row.cli; $arr[0,2] = ""; $arr[0,3] = [string]$row.proy
        $arr[0,4] = [string]$row.enc; $arr[0,5] = [string]$row.con; $arr[0,6] = ""; $arr[0,7] = [string]$row.placa
        $arr[0,8] = [double]$row.fe; $arr[0,9] = [string]$row.tipo; $arr[0,10] = [string]$row.car; $arr[0,11] = [string]$row.des; $arr[0,12] = [string]$row.mat
        $newRow.Range.Value2 = $arr
    }
    $n1 = $tbl.ListRows.Count
    $start = $n1 - @($rows).Count + 1
    for ($i = $start; $i -le $n1; $i++) {
        $r = $tbl.ListRows.Item($i).Range
        $r.Cells.Item(1,3).Formula = $nitFormula
        $r.Cells.Item(1,7).Formula = $provFormula
    }
    foreach ($i in (@(6543, 6559) + ($start..$n1))) {
        $r = $tbl.ListRows.Item($i).Range
        $o = @(); foreach ($c in 2,4,8,10,11,12,13) { $o += [string]$r.Cells.Item(1,$c).Text }
        $prov = [string]$r.Cells.Item(1,7).Text
        Write-Host ("row=$i | " + ($o -join " | ") + " | prov=" + $prov)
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
    for ($i = 0; $i -lt 5 -and -not $quitOk; $i++) { try { $excel.Quit(); $quitOk = $true } catch { Start-Sleep -Milliseconds 1000 } }
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {}
    [System.GC]::Collect(); [System.GC]::WaitForPendingFinalizers()
}
Write-Host "DONE"
