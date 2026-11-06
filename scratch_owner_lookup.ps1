param(
    [Parameter(Mandatory=$true)][string]$FilePath,
    [Parameter(Mandatory=$true)][string]$Plates
)
$ErrorActionPreference = "Stop"
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $wb = $excel.Workbooks.Open($FilePath, 0, $true)
    $ws = $wb.Worksheets.Item("PROGRAMACION")
    foreach ($p in ($Plates -split ",")) {
        $f = '=IFERROR(VLOOKUP(_xlfn.XLOOKUP("' + $p + '",Vehiculos[PLACA],Vehiculos[IdPropietarios],"NO",0,1),Propietarios[[IdPropietarios]:[Apellidos]],14,FALSE),"?")'
        $cell = $ws.Range("AA1")
        $cell.Formula = $f
        $v = [string]$cell.Text
        Write-Host ("$p | $v")
    }
    $wb.Close($false)
} finally {
    Start-Sleep -Milliseconds 800
    try { $excel.Quit() } catch {}
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {}
    [System.GC]::Collect(); [System.GC]::WaitForPendingFinalizers()
}
Write-Host "DONE"
