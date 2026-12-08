<#
  Actualiza desde el cubo COMPRAS el Excel "ARTICULOS VIGENTES" que lee el tablero (link2/link3) y lo guarda en
  el mismo lugar de OneDrive. Lo corre la tarea programada; también se puede correr a mano.

  Si algo sale mal (sin red, cubo vacío, archivo bloqueado) NO guarda: el tablero se queda con la última versión buena.
  Cada corrida deja una línea en registro.log.
#>
param([string]$Url)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'comun.ps1')

$cfg = Leer-Config
if (-not $Url) { $Url = $cfg.url }
if (-not $Url) { Escribir-Registro 'ERROR: falta la dirección del Excel. Corre primero preparar_excel.ps1'; exit 2 }
$minFilas = if ($cfg -and $cfg.min_filas) { [int]$cfg.min_filas } else { 500 }

$xl = $null; $wb = $null; $codigo = 1
try {
    $xl = Nuevo-Excel
    $wb = $xl.Workbooks.Open($Url, 0, $false)
    try { $wb.AutoSaveOn = $false } catch {}   # que OneDrive no guarde nada antes de validar
    if ($wb.ReadOnly) { throw 'el archivo se abrió solo lectura (¿lo tiene alguien bloqueado?)' }
    $ws = $null; foreach ($h in $wb.Worksheets) { if ($h.Name -eq $Script:HojaTD) { $ws = $h } }
    if (-not $ws) { throw "no existe la hoja '$($Script:HojaTD)'. Corre primero preparar_excel.ps1" }

    $antes = Totales-TD $ws
    foreach ($c in $wb.Connections) { try { $c.OLEDBConnection.BackgroundQuery = $false } catch {} }
    $wb.RefreshAll()
    $xl.CalculateUntilAsyncQueriesDone()
    $xl.CalculateFull()
    $despues = Totales-TD $ws

    if ($despues.Filas -lt $minFilas -or $despues.Pedido -le 0) {
        throw ("datos sospechosos después de actualizar ({0} renglones, pedido {1:N0}); no se guardó" -f $despues.Filas, $despues.Pedido)
    }
    $wb.Save()
    Escribir-Registro ("OK  renglones {0} (antes {1})  pedido {2:N2} (antes {3:N2})  surtido {4:N2} (antes {5:N2})" -f `
        $despues.Filas, $antes.Filas, $despues.Pedido, $antes.Pedido, $despues.Surtido, $antes.Surtido)
    $codigo = 0
} catch {
    Escribir-Registro "ERROR: $($_.Exception.Message)"
} finally {
    Cerrar-Excel $xl $wb
}
exit $codigo
