param(
    [Parameter(Mandatory=$true)][string]$FilePath,
    [Parameter(Mandatory=$true)][string]$JsonPath
)

$ErrorActionPreference = "Stop"

$data = Get-Content -Raw -Path $JsonPath | ConvertFrom-Json
$monthList = $data.monthList
$totals = $data.totals

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    $wb = $excel.Workbooks.Open($FilePath)

    $sheetName = "BALANCE SAHARA-GRAVAS"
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

    # Title rows
    $ws.Cells.Item(1,1) = "BALANCE DE VIAJES A SAHARA / GRAVAS (Santa Fe de Antioquia) POR PLACA"
    $ws.Cells.Item(1,1).Font.Bold = $true
    $ws.Cells.Item(1,1).Font.Size = 13
    $ws.Cells.Item(2,1) = "Cuenta viajes donde CARGUE = SAHARA o GRAVAS. Util para repartir viajes largos de forma equilibrada entre las volquetas autorizadas."
    $ws.Cells.Item(2,1).Font.Italic = $true
    $ws.Cells.Item(2,1).Font.Size = 9

    $headerRow = 4
    $ws.Cells.Item($headerRow,1) = "PLACA"
    $col = 2
    foreach ($m in $monthList) {
        $ws.Cells.Item($headerRow,$col) = $m
        $col++
    }
    $ws.Cells.Item($headerRow,$col) = "TOTAL"

    $headerRange = $ws.Range($ws.Cells.Item($headerRow,1), $ws.Cells.Item($headerRow,$col))
    $headerRange.Font.Bold = $true
    $headerRange.Interior.Color = 15129825
    $headerRange.Borders.LineStyle = 1

    $r = $headerRow + 1
    foreach ($t in $totals) {
        $ws.Cells.Item($r,1) = $t.placa
        $c = 2
        foreach ($m in $monthList) {
            $val = 0
            if ($t.byMonth.PSObject.Properties[$m]) { $val = $t.byMonth.$m }
            $ws.Cells.Item($r,$c) = $val
            $c++
        }
        $ws.Cells.Item($r,$c) = $t.total
        $ws.Cells.Item($r,$c).Font.Bold = $true
        $r++
    }

    $lastCol = $col
    $lastRow = $r - 1
    $dataRange = $ws.Range($ws.Cells.Item($headerRow,1), $ws.Cells.Item($lastRow,$lastCol))
    $dataRange.Borders.LineStyle = 1
    $ws.Columns.Item(1).ColumnWidth = 12
    for ($cc = 2; $cc -le $lastCol; $cc++) { $ws.Columns.Item($cc).ColumnWidth = 9 }
    $ws.Rows.Item($headerRow).AutoFilter() | Out-Null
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
