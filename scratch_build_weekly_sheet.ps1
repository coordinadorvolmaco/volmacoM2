param(
    [Parameter(Mandatory=$true)][string]$FilePath,
    [Parameter(Mandatory=$true)][string]$JsonPath
)

$ErrorActionPreference = "Stop"

$data = Get-Content -Raw -Path $JsonPath | ConvertFrom-Json
$weekList = $data.weekList
$totals = $data.totals

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    $wb = $excel.Workbooks.Open($FilePath)

    $sheetName = "BALANCE SEMANAL SF-MED"
    $existing = $null
    foreach ($sh in $wb.Worksheets) {
        if ($sh.Name -eq $sheetName) { $existing = $sh }
    }
    if ($existing -ne $null) {
        $existing.Delete()
        Write-Host "Deleted existing sheet to rebuild"
    }

    $lastSheet = $wb.Worksheets.Item($wb.Worksheets.Count)
    $ws = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $lastSheet)
    $ws.Name = $sheetName

    $ws.Cells.Item(1,1) = "BALANCE SEMANAL: SANTA FE DE ANTIOQUIA (Sahara/Gravas) vs MEDELLIN (resto)"
    $ws.Cells.Item(1,1).Font.Bold = $true
    $ws.Cells.Item(1,1).Font.Size = 13
    $ws.Cells.Item(2,1) = "SF = viajes con cargue Sahara o Gravas. MED = todos los demas cargues (Condor, Acento, Santa Rita, Agregados del Norte, etc). Semana = lunes de inicio."
    $ws.Cells.Item(2,1).Font.Italic = $true
    $ws.Cells.Item(2,1).Font.Size = 9

    $headerRow = 4
    $ws.Cells.Item($headerRow,1) = "PLACA"
    $ws.Cells.Item($headerRow,2) = "SF TOTAL"
    $ws.Cells.Item($headerRow,3) = "MED TOTAL"
    $ws.Cells.Item($headerRow,4) = "TOTAL"
    $col = 5
    foreach ($w in $weekList) {
        $ws.Cells.Item($headerRow,$col) = "$w SF"
        $ws.Cells.Item($headerRow,$col+1) = "$w MED"
        $col += 2
    }
    $lastCol = $col - 1

    $headerRange = $ws.Range($ws.Cells.Item($headerRow,1), $ws.Cells.Item($headerRow,$lastCol))
    $headerRange.Font.Bold = $true
    $headerRange.Interior.Color = 15129825
    $headerRange.Borders.LineStyle = 1
    $headerRange.Orientation = 90

    $r = $headerRow + 1
    foreach ($t in $totals) {
        $ws.Cells.Item($r,1) = $t.placa
        $ws.Cells.Item($r,2) = $t.sfTotal
        $ws.Cells.Item($r,3) = $t.medTotal
        $ws.Cells.Item($r,4) = $t.total
        $ws.Cells.Item($r,4).Font.Bold = $true
        $c = 5
        foreach ($w in $weekList) {
            $sf = 0; $med = 0
            if ($t.byWeek.PSObject.Properties[$w]) {
                $sf = $t.byWeek.$w.sf
                $med = $t.byWeek.$w.med
            }
            $ws.Cells.Item($r,$c) = $sf
            $ws.Cells.Item($r,$c+1) = $med
            $c += 2
        }
        $r++
    }

    $lastRow = $r - 1
    $dataRange = $ws.Range($ws.Cells.Item($headerRow,1), $ws.Cells.Item($lastRow,$lastCol))
    $dataRange.Borders.LineStyle = 1
    $ws.Columns.Item(1).ColumnWidth = 12
    $ws.Columns.Item(2).ColumnWidth = 8
    $ws.Columns.Item(3).ColumnWidth = 9
    $ws.Columns.Item(4).ColumnWidth = 7
    for ($cc = 5; $cc -le $lastCol; $cc++) { $ws.Columns.Item($cc).ColumnWidth = 5 }
    $ws.Application.ActiveWindow.SplitColumn = 4
    $ws.Application.ActiveWindow.SplitRow = $headerRow
    $ws.Application.ActiveWindow.FreezePanes = $true

    Write-Host "Sheet built. Rows:" ($lastRow - $headerRow) "Cols:" $lastCol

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
