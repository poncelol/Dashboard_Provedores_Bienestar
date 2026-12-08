<#
  Pone (o vuelve a poner) en la tabla dinámica "TD Compras" del Excel de OneDrive los filtros definidos en
  comun.ps1 ($Filtros). Úsalo cuando cambien los filtros; la tarea programada los conserva en cada actualización.
  Guarda un respaldo antes y no guarda nada si los datos salen sospechosos.
#>
param([string]$Url)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'comun.ps1')

$cfg = Leer-Config
if (-not $Url) { $Url = $cfg.url }
if (-not $Url) { throw 'Falta la dirección del Excel. Corre primero preparar_excel.ps1' }
$anio = if ($cfg -and $cfg.anio) { "$($cfg.anio)" } else { '2026' }

$xl = $null; $wb = $null
try {
    $xl = Nuevo-Excel
    $wb = $xl.Workbooks.Open($Url, 0, $false)
    try { $wb.AutoSaveOn = $false } catch {}   # que OneDrive no guarde nada antes de validar
    if ($wb.ReadOnly) { throw 'El archivo se abrió solo lectura (¿alguien lo tiene abierto?)' }
    $ws = $wb.Worksheets.Item($Script:HojaTD)
    $pt = $ws.PivotTables($Script:NombreTD)
    foreach ($c in $wb.Connections) { try { $c.OLEDBConnection.BackgroundQuery = $false } catch {} }

    New-Item -ItemType Directory -Force $Script:Respaldos | Out-Null
    $resp = Join-Path $Script:Respaldos ("ARTICULOS VIGENTES (antes de filtros {0:yyyyMMdd-HHmm}).xlsx" -f (Get-Date))
    $wb.SaveCopyAs($resp)

    $antes = Totales-TD $ws
    $pt.ManualUpdate = $true
    $omitidos = Aplicar-Filtros $pt $anio
    $pt.ManualUpdate = $false
    $pt.PivotCache().Refresh()
    $xl.CalculateUntilAsyncQueriesDone(); $xl.CalculateFull()
    $despues = Totales-TD $ws
    if ($despues.Filas -lt 500 -or $despues.Pedido -le 0) { throw "Datos sospechosos con los filtros ($($despues.Filas) renglones); no se guardó." }
    $wb.Save()
    if ($omitidos) { Escribir-Registro ("Filtros sin datos en el cubo (omitidos): " + ($omitidos -join ', ')) }
    Escribir-Registro ("FILTROS APLICADOS  renglones {0} (antes {1})  pedido {2:N2} (antes {3:N2})  surtido {4:N2} (antes {5:N2})  respaldo: {6}" -f `
        $despues.Filas, $antes.Filas, $despues.Pedido, $antes.Pedido, $despues.Surtido, $antes.Surtido, (Split-Path $resp -Leaf))
} catch {
    Escribir-Registro "ERROR al aplicar filtros: $($_.Exception.Message)"
    throw
} finally {
    Cerrar-Excel $xl $wb
}
