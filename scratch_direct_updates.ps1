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

    function UpdatePlaca($idx, $expectedOldPlaca, $expectedProyecto, $expectedMaterial, $newPlaca) {
        $r = $tbl.ListRows.Item($idx).Range
        $curPlaca = [string]$r.Cells.Item(1,8).Value2
        $curProyecto = [string]$r.Cells.Item(1,4).Value2
        $curMaterial = [string]$r.Cells.Item(1,13).Value2
        if ($curPlaca.Trim() -ne $expectedOldPlaca -or $curProyecto.Trim() -ne $expectedProyecto -or $curMaterial.Trim() -ne $expectedMaterial) {
            Write-Host "MISMATCH at row $idx : got placa=[$curPlaca] proyecto=[$curProyecto] material=[$curMaterial], expected placa=$expectedOldPlaca proyecto=$expectedProyecto material=$expectedMaterial"
            return $false
        }
        $r.Cells.Item(1,8).Value2 = $newPlaca
        Write-Host "OK row $idx : $expectedOldPlaca -> $newPlaca ($expectedProyecto / $expectedMaterial)"
        return $true
    }

    $ok1 = UpdatePlaca 6230 "TAY157" "BULEVART VERDE (2026)" "BASE GRANULAR" "TJZ031"
    $ok2 = UpdatePlaca 6237 "SIR138" "TROPICO NATAL - 2026" "BASE GRANULAR" "SXH878"
    $ok3 = UpdatePlaca 6240 "TJZ668" "TURQUESA (2026)" "BASE GRANULAR" "AEB707"
    $ok4 = UpdatePlaca 6242 "WFB877" "ACENTO (2026)" "ARENA CONCRETO" "TJZ668"

    Write-Host "RESULTS: $ok1 $ok2 $ok3 $ok4"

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
