param(
    [Parameter(Mandatory=$true)][string]$FilePath
)

$ErrorActionPreference = "Stop"

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    $wb = $excel.Workbooks.Open($FilePath, 0, $true)
    $ws = $wb.Worksheets.Item("PROGRAMACION")
    $tbl = $ws.ListObjects.Item("Tabla6")
    Write-Host "ListRows.Count:" $tbl.ListRows.Count
    Write-Host "HEADERS: " (($tbl.HeaderRowRange.Cells | ForEach-Object { [string]$_.Value2 }) -join " | ")

    foreach ($idx in @(6411,6412,6418,6419,6420,6426,6427,6441,6442,6443,6449,6450)) {
        $r = $tbl.ListRows.Item($idx).Range
        $out = @()
        foreach ($c in 1..13) { $out += [string]$r.Cells.Item(1,$c).Text }
        Write-Host ("row=$idx | " + ($out -join " | "))
    }

    $col = $tbl.ListColumns.Item("PROYECTO").DataBodyRange
    foreach ($kw in @("CORAZON", "OZANAM")) {
        $first = $col.Find($kw)
        if ($first -ne $null) {
            $addr = $first.Address()
            $cell = $first
            $count = 0
            do {
                $rowIdx = $cell.Row - $tbl.DataBodyRange.Row + 1
                $r = $tbl.ListRows.Item($rowIdx).Range
                $out = @()
                foreach ($c in 1..13) { $out += [string]$r.Cells.Item(1,$c).Text }
                Write-Host ("FIND[$kw] row=$rowIdx | " + ($out -join " | "))
                $count++
                $cell = $col.FindNext($cell)
            } while ($cell -ne $null -and $cell.Address() -ne $addr -and $count -lt 40)
        } else {
            Write-Host "FIND[$kw]: no matches"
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
