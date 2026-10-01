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

    Write-Host "BEFORE ListRows.Count:" $tbl.ListRows.Count

    # Swap 1: EXU606 Villa Vento Arena Concreto -> TAY157
    $r1 = $tbl.ListRows.Item(6254).Range
    $p1 = [string]$r1.Cells.Item(1,8).Value2
    $pr1 = [string]$r1.Cells.Item(1,4).Value2
    $m1 = [string]$r1.Cells.Item(1,13).Value2
    if ($p1.Trim() -eq "EXU606" -and $pr1.Trim() -eq "VILLA VENTO (2026)" -and $m1.Trim() -eq "ARENA CONCRETO") {
        $r1.Cells.Item(1,8).Value2 = "TAY157"
        Write-Host "SWAP row 6254: EXU606 -> TAY157 (VILLA VENTO / ARENA CONCRETO)"
    } else {
        throw "MISMATCH row 6254: placa=$p1 proyecto=$pr1 material=$m1"
    }

    # Swap 2: TSZ696 Villa Vento Triturado 3/4 -> STA530
    $r2 = $tbl.ListRows.Item(6255).Range
    $p2 = [string]$r2.Cells.Item(1,8).Value2
    $pr2 = [string]$r2.Cells.Item(1,4).Value2
    $m2 = [string]$r2.Cells.Item(1,13).Value2
    if ($p2.Trim() -eq "TSZ696" -and $pr2.Trim() -eq "VILLA VENTO (2026)" -and $m2.Trim() -eq "TRITURADO 3/4") {
        $r2.Cells.Item(1,8).Value2 = "STA530"
        Write-Host "SWAP row 6255: TSZ696 -> STA530 (VILLA VENTO / TRITURADO 3/4)"
    } else {
        throw "MISMATCH row 6255: placa=$p2 proyecto=$pr2 material=$m2"
    }

    # Delete row 6259: STA530 / VILLA VENTO / TIERRA
    $r3 = $tbl.ListRows.Item(6259).Range
    $p3 = [string]$r3.Cells.Item(1,8).Value2
    $pr3 = [string]$r3.Cells.Item(1,4).Value2
    $m3 = [string]$r3.Cells.Item(1,13).Value2
    if ($p3.Trim() -eq "STA530" -and $pr3.Trim() -eq "VILLA VENTO (2026)" -and $m3.Trim() -eq "TIERRA") {
        $tbl.ListRows.Item(6259).Delete()
        Write-Host "DELETED row 6259 (STA530 / VILLA VENTO / TIERRA)"
    } else {
        throw "MISMATCH row 6259: placa=$p3 proyecto=$pr3 material=$m3"
    }

    # Delete row 6258: TGA102 / VILLA VENTO / TIERRA
    $r4 = $tbl.ListRows.Item(6258).Range
    $p4 = [string]$r4.Cells.Item(1,8).Value2
    $pr4 = [string]$r4.Cells.Item(1,4).Value2
    $m4 = [string]$r4.Cells.Item(1,13).Value2
    if ($p4.Trim() -eq "TGA102" -and $pr4.Trim() -eq "VILLA VENTO (2026)" -and $m4.Trim() -eq "TIERRA") {
        $tbl.ListRows.Item(6258).Delete()
        Write-Host "DELETED row 6258 (TGA102 / VILLA VENTO / TIERRA)"
    } else {
        throw "MISMATCH row 6258: placa=$p4 proyecto=$pr4 material=$m4"
    }

    # Delete row 6234: STA530 / ACENTO / TIERRA
    $r5 = $tbl.ListRows.Item(6234).Range
    $p5 = [string]$r5.Cells.Item(1,8).Value2
    $pr5 = [string]$r5.Cells.Item(1,4).Value2
    $m5 = [string]$r5.Cells.Item(1,13).Value2
    if ($p5.Trim() -eq "STA530" -and $pr5.Trim() -eq "ACENTO (2026)" -and $m5.Trim() -eq "TIERRA") {
        $tbl.ListRows.Item(6234).Delete()
        Write-Host "DELETED row 6234 (STA530 / ACENTO / TIERRA)"
    } else {
        throw "MISMATCH row 6234: placa=$p5 proyecto=$pr5 material=$m5"
    }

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
