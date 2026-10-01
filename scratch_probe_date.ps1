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
    $rowCount = $tbl.ListRows.Count

    $checked = 0
    for ($i = $rowCount; $i -ge 1 -and $checked -lt 5; $i--) {
        $r = $tbl.ListRows.Item($i).Range
        $placa = $r.Cells.Item(1,8).Value2
        $proyecto = $r.Cells.Item(1,4).Value2
        $fechaEj = $r.Cells.Item(1,9).Value2
        Write-Host "row=$i placa=$placa proyecto=$proyecto fechaEj=[$fechaEj] type=$($fechaEj.GetType().FullName)"
        $checked++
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
