param(
    [Parameter(Mandatory=$true)][string]$FilePath,
    [Parameter(Mandatory=$true)][string]$OutJson
)

$ErrorActionPreference = "Stop"
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $wb = $excel.Workbooks.Open($FilePath, 0, $true)
    $ws = $wb.Worksheets.Item("PROGRAMACION")
    $tbl = $ws.ListObjects.Item("Tabla6")
    $v = $tbl.DataBodyRange.Value2
    $n = $tbl.ListRows.Count
    Write-Host "rows: $n"
    $out = New-Object System.Collections.ArrayList
    for ($i = 1; $i -le $n; $i++) {
        $fe = $v[$i,9]
        if ($fe -isnot [double]) { continue }
        $o = [ordered]@{
            d = [int][Math]::Floor($fe)
            cli = [string]$v[$i,2]; proy = [string]$v[$i,4]; prov = [string]$v[$i,7]
            placa = ([string]$v[$i,8]).Trim().ToUpper(); tipo = [string]$v[$i,10]
            car = [string]$v[$i,11]; des = [string]$v[$i,12]; mat = ([string]$v[$i,13]).Trim()
        }
        [void]$out.Add($o)
    }
    $json = $out | ConvertTo-Json -Compress
    [System.IO.File]::WriteAllText($OutJson, $json, (New-Object System.Text.UTF8Encoding($false)))
    Write-Host "exported: $($out.Count)"
    $wb.Close($false)
} finally {
    Start-Sleep -Milliseconds 800
    try { $excel.Quit() } catch {}
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {}
    [System.GC]::Collect(); [System.GC]::WaitForPendingFinalizers()
}
Write-Host "DONE"
