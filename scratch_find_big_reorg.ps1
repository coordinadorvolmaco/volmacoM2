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
    Write-Host "ListRows.Count:" $rowCount

    $targets = @("LKM931","SRO428","WFB877","EXU606","TSZ696","AEB707","EQX234","TJZ668","STA530")

    for ($i = 6390; $i -le $rowCount; $i++) {
        $r = $tbl.ListRows.Item($i).Range
        $placa = [string]$r.Cells.Item(1,8).Value2
        if ($targets -contains $placa.Trim()) {
            $proyecto = [string]$r.Cells.Item(1,4).Value2
            $material = [string]$r.Cells.Item(1,13).Value2
            $fechaEj = $r.Cells.Item(1,9).Value2
            Write-Host "row=$i placa=$placa proyecto=[$proyecto] material=[$material] fechaEj=$fechaEj"
        }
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
