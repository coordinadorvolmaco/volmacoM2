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
                    if ($v.ToUpper().Contains("ARTESIA")) { Write-Host ("EMPRESA: [" + $v + "] nit=[" + [string]$lr.Range.Cells.Item(1,$nc).Value2 + "]") }
                }
            }
            if ($lo.Name -eq "Vehiculos") {
                $pc = $lo.ListColumns.Item("PLACA").Index
                foreach ($lr in $lo.ListRows) {
                    $v = ([string]$lr.Range.Cells.Item(1,$pc).Value2).Trim().ToUpper()
                    if ($v -eq "SZO811" -or $v -eq "SNP226" -or $v -eq "EQX234" -or $v -eq "TJZ031") { Write-Host "VEHICULO: $v" }
                }
            }
        }
    }

    foreach ($s in @(
        @{col="PROYECTO"; kw="ARTESIA"; keep=12},
        @{col="MATERIAL"; kw="GAVION"; keep=10}
    )) {
        $sorted = Find-Rows $tbl $s.col $s.kw
        Write-Host ("--- " + $s.col + " contains " + $s.kw + ": total=" + @($sorted).Count)
        foreach ($i in ($sorted | Select-Object -Last $s.keep)) { Write-Host (Show-Row $tbl $i) }
    }

    $vv = Find-Rows $tbl "PROYECTO" "VILLA VENTO"
    $vvLast = @($vv | Select-Object -Last 300)
    Write-Host ("--- VILLA VENTO rows: total=" + @($vv).Count + " ; showing BASE/ARENON/PIEDRA among last 300")
    $shown = 0
    for ($k = $vvLast.Count - 1; $k -ge 0 -and $shown -lt 14; $k--) {
        $i = $vvLast[$k]
        $m = ([string]$tbl.ListRows.Item($i).Range.Cells.Item(1,13).Text).ToUpper()
        if ($m.Contains("BASE") -or $m.Contains("ARENON") -or $m.Contains("PIEDRA") -or $m.Contains("GAVION")) { Write-Host (Show-Row $tbl $i); $shown++ }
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
