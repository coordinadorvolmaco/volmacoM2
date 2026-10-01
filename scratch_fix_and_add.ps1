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

    $nitFormula = '=_xlfn.XLOOKUP(Tabla6[[#This Row],[CLIENTE]],Empresa[Empresa],Empresa[Nit-CC],"ahh")'
    $provFormula = '=VLOOKUP(_xlfn.XLOOKUP(Tabla6[[#This Row],[PLACA]],Vehiculos[PLACA],Vehiculos[IdPropietarios],"AHH",0,1),Propietarios[[IdPropietarios]:[Apellidos]],14,FALSE)'

    # Step 1: find and delete the SZR131 / ACENTO / AGREGADOS DEL NORTE row.
    $targetIndex = -1
    for ($i = 1; $i -le $tbl.ListRows.Count; $i++) {
        $r = $tbl.ListRows.Item($i).Range
        $placa = [string]$r.Cells.Item(1,8).Value2
        $proyecto = [string]$r.Cells.Item(1,4).Value2
        $descargue = [string]$r.Cells.Item(1,12).Value2
        if ($placa -eq "SZR131" -and $proyecto -eq "ACENTO (2026)" -and $descargue -eq "AGREGADOS DEL NORTE") {
            $targetIndex = $i
            break
        }
    }
    if ($targetIndex -ge 1) {
        $tbl.ListRows.Item($targetIndex).Delete()
        Write-Host "Deleted SZR131/ACENTO row at ListRows index" $targetIndex
    } else {
        Write-Host "WARNING: SZR131/ACENTO row not found, nothing deleted"
    }

    # Step 2: add replacement (STA530) for Acento, plus 2 Tropico Natal rows.
    $rows = @(
        @{
            fecha = (Get-Date -Year 2026 -Month 9 -Day 21)
            cliente = "CONSTRUCTORA CAPITAL MEDELLIN S.A.S"
            proyecto = "ACENTO (2026)"
            encargado = "ELKIN"
            contacto = 3003237164
            placa = "STA530"
            fechaEj = (Get-Date -Year 2026 -Month 9 -Day 22)
            tipo = "TP"
            cargue = "ACENTO"
            descargue = "AGREGADOS DEL NORTE"
            material = "TIERRA"
        },
        @{
            fecha = (Get-Date -Year 2026 -Month 9 -Day 21)
            cliente = "CONSTRUCTORA CAPITAL MEDELLIN S.A.S"
            proyecto = "TROPICO NATAL - 2026"
            encargado = "JHON SALINAS"
            contacto = 3138322173
            placa = "SIR138"
            fechaEj = (Get-Date -Year 2026 -Month 9 -Day 22)
            tipo = "SM"
            cargue = "CONDOR"
            descargue = "TROPICO NATAL"
            material = "BASE GRANULAR"
        },
        @{
            fecha = (Get-Date -Year 2026 -Month 9 -Day 21)
            cliente = "CONSTRUCTORA CAPITAL MEDELLIN S.A.S"
            proyecto = "TROPICO NATAL - 2026"
            encargado = "JHON SALINAS"
            contacto = 3138322173
            placa = "SIR138"
            fechaEj = (Get-Date -Year 2026 -Month 9 -Day 22)
            tipo = "SM"
            cargue = "CONDOR"
            descargue = "TROPICO NATAL"
            material = "BASE GRANULAR"
        }
    )

    foreach ($r in $rows) {
        $newRow = $tbl.ListRows.Add()
        $rng = $newRow.Range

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

        $rng.Value2 = $arr

        $newRow2 = $tbl.ListRows.Item($tbl.ListRows.Count)
        $rng2 = $newRow2.Range
        $rng2.Cells.Item(1,3).Formula = $nitFormula
        $rng2.Cells.Item(1,7).Formula = $provFormula
        Write-Host "Added row:" $r.proyecto $r.placa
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
