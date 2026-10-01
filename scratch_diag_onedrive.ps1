param(
    [Parameter(Mandatory=$true)][string]$FilePath
)

$ErrorActionPreference = "Stop"

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    Write-Host "Opening: $FilePath"
    $wb = $excel.Workbooks.Open($FilePath)
    if ($wb -eq $null) {
        Write-Host "WB IS NULL"
    } else {
        Write-Host "WB opened OK. Name=" $wb.Name
        Write-Host "Sheets:"
        foreach ($sh in $wb.Worksheets) { Write-Host " - " $sh.Name }
        $wb.Close($false)
    }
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
