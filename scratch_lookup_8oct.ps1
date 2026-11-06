param(
    [Parameter(Mandatory=$true)][string]$FilePath
)

$ErrorActionPreference = "Stop"

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

function Show-Row($tbl, $idx) {
    $r = $tbl.ListRows.Item($idx).Range
    $o = @()
    foreach ($c in 2,4,5,6,8,10,11,12,13) { $o += [string]$r.Cells.Item(1,$c).Text }
    $fe = $r.Cells.Item(1,9).Value2
    return ("row=$idx | " + ($o -join " | ") + " | fe=$fe")
}

function Find-Rows($tbl, $colName, $kw) {
    $col = $tbl.ListColumns.Item($colName).DataBodyRange
    $idxs = New-Object System.Collections.ArrayList
    $first = $col.Find($kw)
    if ($first -ne $null) {
        $addr = $first.Address()
        $cell = $first
        do {
            [void]$idxs.Add($cell.Row - $tbl.DataBodyRange.Row + 1)
            $cell = $col.FindNext($cell)
        } while ($cell -ne $null -and $cell.Address() -ne $addr)
    }
    return ($idxs | Sort-Object)
}

try {
    $wb = $excel.Workbooks.Open($FilePath, 0, $true)
    $ws = $wb.Worksheets.Item("PROGRAMACION")
    $tbl = $ws.ListObjects.Item("Tabla6")
    Write-Host "ListRows.Count:" $tbl.ListRows.Count
    Write-Host "COLS: row | CLIENTE | PROYECTO | ENCARGADO | CONTACTO | PLACA | TIPO | CARGUE | DESCARGUE | MATERIAL | fe"

    foreach ($sh in $wb.Worksheets) {
        foreach ($lo in $sh.ListObjects) {
            if ($lo.Name -eq "Empresa") {
                $ec = $lo.ListColumns.Item("Empresa").Index
                $nc = $lo.ListColumns.Item("Nit-CC").Index
                foreach ($lr in $lo.ListRows) {
                    $v = [string]$lr.Range.Cells.Item(1,$ec).Value2
                    if ($v.ToUpper().Contains("VICENTE")) { Write-Host ("EMPRESA: [" + $v + "] nit=[" + [string]$lr.Range.Cells.Item(1,$nc).Value2 + "]") }
                }
            }
        }
    }

    $sv = Find-Rows $tbl "PROYECTO" "SAN VICENTE"
    Write-Host ("--- PROYECTO contains SAN VICENTE: total=" + @($sv).Count)
    foreach ($i in ($sv | Select-Object -Last 14)) { Write-Host (Show-Row $tbl $i) }

    $pv = Find-Rows $tbl "PROYECTO" "POLVORIN"
    Write-Host ("--- EL POLVORIN rows: total=" + @($pv).Count + " ; ESCOMBRO rows and last 6")
    foreach ($i in $pv) {
        $m = ([string]$tbl.ListRows.Item($i).Range.Cells.Item(1,13).Text).ToUpper()
        if ($m.Contains("ESCOMBRO")) { Write-Host (Show-Row $tbl $i) }
    }
    Write-Host "--- last 6 POLVORIN rows"
    foreach ($i in ($pv | Select-Object -Last 6)) { Write-Host (Show-Row $tbl $i) }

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
