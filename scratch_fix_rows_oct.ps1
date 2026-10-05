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

    $n0 = $tbl.ListRows.Count
    Write-Host "Initial ListRows.Count: $n0"
    if ($n0 -ne 6450) { $wb.Close($false); throw "Expected 6450 rows, found $n0" }

    # verification of rows to modify
    $chk = @(
        @{i=6426; placa="AEB707"; proy="CALCULO Y CONSTRUCCIONES"},
        @{i=6427; placa="JYM506"; proy="CALCULO Y CONSTRUCCIONES"},
        @{i=6441; placa="JYM506"; proy="INTERCAMBIO VIAL FABRICAS UNIDAS"},
        @{i=6442; placa="JYM506"; proy="INTERCAMBIO VIAL FABRICAS UNIDAS"},
        @{i=6443; placa="SIR138"; proy="INTERCAMBIO VIAL FABRICAS UNIDAS"}
    )
    foreach ($c in $chk) {
        $r = $tbl.ListRows.Item($c.i).Range
        $placa = [string]$r.Cells.Item(1,8).Value2
        $proy = [string]$r.Cells.Item(1,4).Value2
        if ($placa -ne $c.placa -or $proy -ne $c.proy) {
            $wb.Close($false)
            throw "Mismatch at row $($c.i): placa=$placa proyecto=$proy"
        }
    }
    Write-Host "Verification OK."

    # Corazon Tanques EPM (client Calculo y Construcciones S.A.S), rows 6426-6427
    foreach ($i in 6426, 6427) {
        $r = $tbl.ListRows.Item($i).Range
        $r.Cells.Item(1,2).Value2 = "CALCULO Y CONSTRUCCIONES S.A.S"
        $r.Cells.Item(1,4).Value2 = "CORAZON TANQUES EPM"
        $r.Cells.Item(1,5).Value2 = "JUAN CAMILO"
        $r.Cells.Item(1,6).Value2 = "3176757301"
        $r.Cells.Item(1,12).Value2 = "TANQUE EPM"
    }
    Write-Host "Rows 6426-6427 fixed."

    # CEMCA rows of 25/09 -> latest convention (AMPLIACION FABRICAS UNIDAS; escombro cargue CEMCA)
    foreach ($i in 6441, 6442, 6443) {
        $r = $tbl.ListRows.Item($i).Range
        $r.Cells.Item(1,4).Value2 = "AMPLIACION FABRICAS UNIDAS"
    }
    foreach ($i in 6442, 6443) {
        $r = $tbl.ListRows.Item($i).Range
        $r.Cells.Item(1,11).Value2 = "CEMCA"
    }
    Write-Host "Rows 6441-6443 fixed."

    foreach ($i in 6426, 6427, 6441, 6442, 6443) {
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
