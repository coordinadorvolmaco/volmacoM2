param(
    [Parameter(Mandatory=$true)][string]$FilePath
)

$ErrorActionPreference = "Stop"

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

$keywords = @("ARISTA", "ARANJUEZ", "CALCULO", "VILLA VENTO", "MURANO", "ACENTO", "TURQUESA")

try {
    $wb = $excel.Workbooks.Open($FilePath)
    $ws = $wb.Worksheets.Item("PROGRAMACION")
    $tbl = $ws.ListObjects.Item("Tabla6")
    $rowCount = $tbl.ListRows.Count
    Write-Host "ListRows.Count:" $rowCount

    for ($i = 1; $i -le $rowCount; $i++) {
        $r = $tbl.ListRows.Item($i).Range
        $proyecto = [string]$r.Cells.Item(1,4).Value2
        if ([string]::IsNullOrEmpty($proyecto)) { continue }
        $upperProy = $proyecto.ToUpper()
        $matched = $false
        foreach ($kw in $keywords) {
            if ($upperProy.Contains($kw)) { $matched = $true; break }
        }
        if (-not $matched) { continue }
        $cliente = [string]$r.Cells.Item(1,2).Value2
        $encargado = [string]$r.Cells.Item(1,5).Value2
        $contacto = [string]$r.Cells.Item(1,6).Value2
        $placa = [string]$r.Cells.Item(1,8).Value2
        $tipo = [string]$r.Cells.Item(1,10).Value2
        $cargue = [string]$r.Cells.Item(1,11).Value2
        $descargue = [string]$r.Cells.Item(1,12).Value2
        $material = [string]$r.Cells.Item(1,13).Value2
        $fechaEj = $r.Cells.Item(1,9).Value2
        Write-Host "row=$i | PROY=[$proyecto] | CLIENTE=[$cliente] | ENCARGADO=[$encargado] | CONTACTO=[$contacto] | PLACA=$placa | TIPO=$tipo | CARGUE=[$cargue] | DESCARGUE=[$descargue] | MATERIAL=[$material] | fechaEj=$fechaEj"
    }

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
