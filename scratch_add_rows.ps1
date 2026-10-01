param(
    [Parameter(Mandatory=$true)][string]$FilePath
)

$ErrorActionPreference = "Stop"

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$excel.AskToUpdateLinks = $false

try {
    $wb = $excel.Workbooks.Open($FilePath)
    $ws = $wb.Worksheets.Item("PROGRAMACION")
    $tbl = $ws.ListObjects.Item("Tabla6")

    Write-Host "BEFORE ListRows.Count:" $tbl.ListRows.Count

    $nitFormula = '=_xlfn.XLOOKUP(Tabla6[[#This Row],[CLIENTE]],Empresa[Empresa],Empresa[Nit-CC],"ahh")'
    $provFormula = '=VLOOKUP(_xlfn.XLOOKUP(Tabla6[[#This Row],[PLACA]],Vehiculos[PLACA],Vehiculos[IdPropietarios],"AHH",0,1),Propietarios[[IdPropietarios]:[Apellidos]],14,FALSE)'

    $rows = @(
        @{
            fecha = (Get-Date -Year 2026 -Month 9 -Day 21)
            cliente = "CONSORCIO GIN 45"
            proyecto = "I.E. JOSE HORACIO BETANCUR"
            encargado = "EKAR FIGEROA"
            contacto = 3005044027
            placa = "JYM506"
            fechaEj = (Get-Date -Year 2026 -Month 9 -Day 21)
            tipo = "SM"
            cargue = "CONDOR"
            descargue = "JOSE HORACIO"
            material = "PALEROS"
        },
        @{
            fecha = (Get-Date -Year 2026 -Month 9 -Day 21)
            cliente = "CONSORCIO GIN 45"
            proyecto = "COLEGIO MARCO FIDEL SUAREZ"
            encargado = "JUAN"
            contacto = 3005044027
            placa = "JYM506"
            fechaEj = (Get-Date -Year 2026 -Month 9 -Day 22)
            tipo = "TP"
            cargue = "CONDOR"
            descargue = "MARCO FILDEL SUAREZ"
            material = "PALEROS"
        }
    )

    foreach ($r in $rows) {
        $newRow = $tbl.ListRows.Add()
        $rng = $newRow.Range

        # Build the full 13-column row as a single 2D array (1 row x 13 cols).
        # Formula columns (3=NIT, 7=PROVEEDOR) get $null here and are set separately via .Formula.
        $arr = New-Object 'object[,]' 1,13
        $arr[0,0]  = $r.fecha.ToOADate()
        $arr[0,1]  = $r.cliente
        $arr[0,2]  = $null
        $arr[0,3]  = $r.proyecto
        $arr[0,4]  = $r.encargado
        $arr[0,5]  = [double]$r.contacto
        $arr[0,6]  = $null
        $arr[0,7]  = $r.placa
        $arr[0,8]  = $r.fechaEj.ToOADate()
        $arr[0,9]  = $r.tipo
        $arr[0,10] = $r.cargue
        $arr[0,11] = $r.descargue
        $arr[0,12] = $r.material

        try {
            $rng.Value2 = $arr
        } catch {
            Write-Host "FAILED array assignment: $($_.Exception.Message)"
            throw
        }

        # Re-fetch fresh cell references for the formula columns after the bulk write.
        $newRow2 = $tbl.ListRows.Item($tbl.ListRows.Count)
        $rng2 = $newRow2.Range
        try { $rng2.Cells.Item(1,3).Formula = $nitFormula } catch { Write-Host "FAILED nit formula: $($_.Exception.Message)"; throw }
        try { $rng2.Cells.Item(1,7).Formula = $provFormula } catch { Write-Host "FAILED prov formula: $($_.Exception.Message)"; throw }
        Write-Host "Added row for" $r.proyecto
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
