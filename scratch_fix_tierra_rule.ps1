param(
    [Parameter(Mandatory=$true)][string]$FilePath
)

$ErrorActionPreference = "Stop"

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

function CheckRow($tbl, $idx, $expPlaca, $expProyecto, $expMaterial) {
    $r = $tbl.ListRows.Item($idx).Range
    $p = [string]$r.Cells.Item(1,8).Value2
    $pr = [string]$r.Cells.Item(1,4).Value2
    $m = [string]$r.Cells.Item(1,13).Value2
    if ($p.Trim() -ne $expPlaca -or $pr.Trim() -ne $expProyecto -or $m.Trim() -ne $expMaterial) {
        throw "MISMATCH row $idx : got placa=[$p] proyecto=[$pr] material=[$m], expected placa=$expPlaca proyecto=$expProyecto material=$expMaterial"
    }
    return $r
}

try {
    $wb = $excel.Workbooks.Open($FilePath)
    $ws = $wb.Worksheets.Item("PROGRAMACION")
    $tbl = $ws.ListObjects.Item("Tabla6")

    Write-Host "BEFORE ListRows.Count:" $tbl.ListRows.Count

    # Swap 1: EXU606 Villa Vento Arena Concreto -> TAY157
    $r1 = CheckRow $tbl 6254 "EXU606" "VILLA VENTO (2026)" "ARENA CONCRETO"
    $r1.Cells.Item(1,8).Value2 = "TAY157"
    Write-Host "SWAP row 6254: EXU606 -> TAY157 (VILLA VENTO / ARENA CONCRETO)"

    # Swap 2: TSZ696 Villa Vento Triturado 3/4 -> STA530
    $r2 = CheckRow $tbl 6255 "TSZ696" "VILLA VENTO (2026)" "TRITURADO 3/4"
    $r2.Cells.Item(1,8).Value2 = "STA530"
    Write-Host "SWAP row 6255: TSZ696 -> STA530 (VILLA VENTO / TRITURADO 3/4)"

    # Deletes, highest index first
    CheckRow $tbl 6259 "STA530" "VILLA VENTO (2026)" "TIERRA" | Out-Null
    $tbl.ListRows.Item(6259).Delete()
    Write-Host "DELETED row 6259 (STA530 / VILLA VENTO / TIERRA)"

    CheckRow $tbl 6258 "TGA102" "VILLA VENTO (2026)" "TIERRA" | Out-Null
    $tbl.ListRows.Item(6258).Delete()
    Write-Host "DELETED row 6258 (TGA102 / VILLA VENTO / TIERRA)"

    CheckRow $tbl 6234 "STA530" "ACENTO (2026)" "TIERRA" | Out-Null
    $tbl.ListRows.Item(6234).Delete()
    Write-Host "DELETED row 6234 (STA530 / ACENTO / TIERRA)"

    Write-Host "AFTER ListRows.Count:" $tbl.ListRows.Count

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
