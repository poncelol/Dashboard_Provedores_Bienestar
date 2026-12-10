# Funciones compartidas por preparar_excel.ps1 y actualizar_cubo.ps1
# Guardar este archivo como UTF-8 con BOM (Windows PowerShell 5.1 lo necesita por la Ñ de "AÑO").

$Script:Carpeta   = $PSScriptRoot
$Script:Config    = Join-Path $PSScriptRoot 'config.json'
$Script:Registro  = Join-Path $PSScriptRoot 'registro.log'
$Script:Respaldos = Join-Path $PSScriptRoot 'respaldos'

$Script:ConexionCubo = 'OLEDB;Provider=MSOLAP.8;Integrated Security=SSPI;Persist Security Info=True;Initial Catalog=AS_BI_COMERCIAL;Data Source=dicobi;MDX Compatibility=1;Safety Options=2;MDX Missing Member Mode=Error;Update Isolation Level=2'
$Script:HojaTD    = 'TD Compras'
$Script:NombreTD  = 'TD Compras Diarias'

# Filtros de la tabla dinámica: los mismos del reporte "COMPRAS MENSUALES UO" (cubo COMPRAS MENSUAL, mismos datos que COMPRAS).
# Claves de miembro tal como las nombra el cubo (los movimientos van como número decimal: 26 -> 2.6E1).
$Script:Filtros = [ordered]@{
    '[Organizacion].[CORPORATIVO - ALMACEN].[CORPORATIVO]'             = @('2')                              # DICONSA nueva estructura
    '[Tipo Inventario].[PROGRAMA - TIPO INVENTARIO].[PROGRAMA]'        = @('1.')                             # Programa de Abasto Rural
    # 57 se queda: ahí entra casi la mitad del surtido de lo pedido en tipo 1
    '[Tipo Inventario].[CLAVE TIPO INVENTARIO].[CLAVE TIPO INVENTARIO]' = @('1', '6', '57', '75', '301', '302')
    # -1 pedido, 26 surtido, 151 y 152 (sin 76: las devoluciones ya no restan al surtido)
    '[Movimiento].[CLAVE MOVIMIENTO].[CLAVE MOVIMIENTO]'               = @('-1.', '2.6E1', '1.51E2', '1.52E2')
}

function Aplicar-Filtros($pt, [string]$Anio = '2026') {
    # Pone cada filtro de $Script:Filtros (y el año) como filtro de página con varios elementos.
    # Un elemento que el cubo no tenga (p. ej. un tipo de inventario sin datos) se omite en lugar de fallar.
    $todos = [ordered]@{ '[Tiempo].[AÑO - MES].[ANIO]' = @($Anio) }
    foreach ($k in $Script:Filtros.Keys) { $todos[$k] = $Script:Filtros[$k] }
    $omitidos = @()
    # Primero se agregan todos como filtro de página y se deja que la tabla se acomode; luego se eligen elementos.
    $pt.ManualUpdate = $true
    foreach ($nivel in $todos.Keys) {
        $cf = $pt.CubeFields.Item($nivel.Substring(0, $nivel.LastIndexOf('.[')))
        if ($cf.Orientation -ne 3) { $cf.Orientation = 3 }
    }
    $pt.ManualUpdate = $false
    # Con la tabla en pausa Excel no deja activar "varios elementos": se hace con la tabla activa.
    foreach ($nivel in $todos.Keys) {
        $cf = $pt.CubeFields.Item($nivel.Substring(0, $nivel.LastIndexOf('.[')))
        if (-not $cf.EnableMultiplePageItems) { $cf.EnableMultiplePageItems = $true }
    }
    foreach ($nivel in $todos.Keys) {
        $pf = $pt.PivotFields($nivel)
        # Jerarquía de un solo nivel ([Dim].[X].[X]): el miembro es [Dim].[X].&[k]; en jerarquías de usuario lleva el nivel.
        $jer = $nivel.Substring(0, $nivel.LastIndexOf('.['))
        $base = if ($jer.EndsWith($nivel.Substring($nivel.LastIndexOf('.[') + 1))) { $jer } else { $nivel }
        $miembros = @($todos[$nivel] | ForEach-Object { "$base.&[$_]" })
        try { $pf.VisibleItemsList = $miembros }
        catch {
            $primero = $_.Exception.Message
            $ok = @()
            foreach ($m in $miembros) { try { $pf.VisibleItemsList = @($m); $ok += $m } catch { $omitidos += $m } }
            if (-not $ok) { throw "No pude aplicar el filtro $nivel ($primero)" }
            $pf.VisibleItemsList = $ok
        }
    }
    $pt.ManualUpdate = $false
    return $omitidos
}

function Escribir-Registro([string]$Texto) {
    $linea = "{0:yyyy-MM-dd HH:mm:ss}  {1}" -f (Get-Date), $Texto
    Add-Content -Path $Script:Registro -Value $linea -Encoding UTF8
    Write-Output $linea
}

function Leer-Config {
    if (Test-Path $Script:Config) { return Get-Content $Script:Config -Raw -Encoding UTF8 | ConvertFrom-Json }
    return $null
}

function Guardar-Config($Objeto) {
    $Objeto | ConvertTo-Json | Set-Content -Path $Script:Config -Encoding UTF8
}

function Nuevo-Excel {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $xl.AskToUpdateLinks = $false
    $xl.ScreenUpdating = $false
    return $xl
}

function Cerrar-Excel($xl, $wb) {
    if ($wb) { try { $wb.Close($false) } catch {} ; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wb) }
    if ($xl) { try { $xl.Quit() } catch {} ; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

function Totales-TD($ws) {
    # Suma pedido y surtido de la tabla dinamica (sin la fila de total general) y cuenta sus renglones.
    $pt = $ws.PivotTables($Script:NombreTD)
    $tr = $pt.TableRange1
    $filas = $tr.Rows.Count - 2
    if ($filas -lt 1) { return [pscustomobject]@{ Filas = 0; Pedido = 0; Surtido = 0 } }
    $ini = $tr.Row + 1; $fin = $tr.Row + $tr.Rows.Count - 2
    $f = $ws.Application.WorksheetFunction
    [pscustomobject]@{
        Filas   = $filas
        Pedido  = $f.Sum($ws.Range("G$($ini):G$fin"))
        Surtido = $f.Sum($ws.Range("H$($ini):H$fin"))
    }
}
