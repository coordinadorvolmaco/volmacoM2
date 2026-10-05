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
                    if ($v.ToUpper().Contains("ISAGEN") -or $v.ToUpper().Contains("JAGUAS")) { Write-Host ("EMPRESA: [" + $v + "] nit=[" + [string]$lr.Range.Cells.Item(1,$nc).Value2 + "]") }
                }
            }
            if ($lo.Name -eq "Vehiculos") {
                $pc = $lo.ListColumns.Item("PLACA").Index
                foreach ($lr in $lo.ListRows) {
                    $v = ([string]$lr.Range.Cells.Item(1,$pc).Value2).Trim().ToUpper()
                    if ($v -eq "EQX234" -or $v -eq "TGA102" -or $v -eq "STA530" -or $v -eq "SOR250" -or $v -eq "SNO408") { Write-Host "VEHICULO: $v" }
                }
            }
        }
    }

    $col = $tbl.ListColumns.Item("PROYECTO").DataBodyRange
    $searches = @(
        @{kw="ISAGEN"; keep=20},
        @{kw="JAGUAS"; keep=20},
        @{kw="ARISTA"; keep=40},
        @{kw="ACENTO"; keep=45},
        @{kw="SAN JOSE"; keep=8},
        @{kw="ESTRELLA"; keep=6}
    )
    foreach ($s in $searches) {
        $idxs = New-Object System.Collections.ArrayList
        $first = $col.Find($s.kw)
        if ($first -ne $null) {
            $addr = $first.Address()
            $cell = $first
            do {
                [void]$idxs.Add($cell.Row - $tbl.DataBodyRange.Row + 1)
                $cell = $col.FindNext($cell)
            } while ($cell -ne $null -and $cell.Address() -ne $addr)
        }
        $sorted = $idxs | Sort-Object
        Write-Host ("--- " + $s.kw + ": total matches=" + $idxs.Count)
        $take = $sorted | Select-Object -Last $s.keep
        foreach ($i in $take) { Write-Host (Show-Row $tbl $i) }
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
