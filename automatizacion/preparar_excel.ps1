<#
  Se corre UNA vez. Convierte el Excel "ARTICULOS VIGENTES" de OneDrive para que se pueda actualizar solo:
    1. Guarda un respaldo en automatizacion\respaldos.
    2. Agrega la hoja "TD Compras": tabla dinámica del cubo COMPRAS (AÑO 2026; CLAVE MOVIMIENTO -1 = pedido, 26 = surtido)
       con las mismas columnas que tenía Hoja2.
    3. Cambia Hoja1 columnas M y N a SUMIFS sobre esa tabla (conserva el filtro que tenga Hoja1).
    4. Quita la Hoja2 estática (el tablero elegiría la hoja con más artículos y podría tomar datos viejos).
    5. Guarda en el mismo lugar de OneDrive: el vínculo del tablero no cambia.
#>
param([string]$Url, [string]$Anio = '2026')
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'comun.ps1')

function Quitar-Subtotal($pf) { [void]$pf.GetType().InvokeMember('Subtotals', [Reflection.BindingFlags]::SetProperty, $null, $pf, @(1, $false)) }

$xl = $null; $wb = $null
try {
    $xl = Nuevo-Excel
    if (-not $Url) {
        $cfg = Leer-Config
        if ($cfg) { $Url = $cfg.url }
    }
    if (-not $Url) {
        # El archivo que el tablero usa está en OneDrive: Documents/Dashboard/ARTICULOS VIGENTES...
        for ($i = 1; $i -le $xl.RecentFiles.Count; $i++) {
            $n = $xl.RecentFiles.Item($i).Name
            if ($n -match '^https://.*sharepoint\.com/.*/Documents/Dashboard/ARTICULOS VIGENTES[^/]*\.xlsx$') { $Url = $n; break }
        }
    }
    if (-not $Url) { throw 'No encontré el Excel en OneDrive. Pasa la dirección con -Url' }
    Write-Output "Archivo: $Url"

    $wb = $xl.Workbooks.Open($Url, 0, $false)
    if ($wb.ReadOnly) { throw 'El archivo se abrió solo lectura (¿alguien lo tiene abierto?)' }
    foreach ($h in $wb.Worksheets) { if ($h.Name -eq $Script:HojaTD) { throw "El archivo ya tiene la hoja '$($Script:HojaTD)': ya estaba preparado." } }

    New-Item -ItemType Directory -Force $Script:Respaldos | Out-Null
    $resp = Join-Path $Script:Respaldos ("ARTICULOS VIGENTES (respaldo {0:yyyyMMdd-HHmm}).xlsx" -f (Get-Date))
    $wb.SaveCopyAs($resp)
    Escribir-Registro "Respaldo antes de preparar: $resp"

    $h1 = $wb.Worksheets.Item('Hoja1')
    $viejas = @(); foreach ($h in $wb.Worksheets) { if ($h.Name -ne 'Hoja1') { $viejas += $h.Name } }

    # ---- Tabla dinámica ----
    $H = '[Tiempo].[AÑO - MES]'; $M = '[Movimiento].[CLAVE MOVIMIENTO]'
    $td = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count))
    $td.Name = $Script:HojaTD
    $con = $wb.Connections.Add2('dicobi AS_BI_COMERCIAL COMPRAS', 'Cubo COMPRAS - AS_BI_COMERCIAL', $Script:ConexionCubo, 'COMPRAS', 1)
    $pt = $wb.PivotCaches().Create(2, $con).CreatePivotTable($td.Range('A5'), $Script:NombreTD)
    $pt.ManualUpdate = $true
    foreach ($f in '[Proveedor].[PROVEEDOR]', '[Articulo].[CLAVE ARTICULO]', '[Articulo].[ARTICULO]', '[Articulo].[CAPACIDAD]',
                   '[Articulo].[NUMERO GRAMAJE]', '[Articulo].[ABR UNIDAD MEDIDA]') { $pt.CubeFields.Item($f).Orientation = 1 }
    $pt.CubeFields.Item('[Measures].[IMPORTE PEDIDO]').Orientation = 4
    $pt.CubeFields.Item('[Measures].[IMPORTE SURTIDO COSTO]').Orientation = 4
    $pt.CubeFields.Item($H).Orientation = 3
    $pt.CubeFields.Item($M).Orientation = 3
    $pt.ManualUpdate = $false
    $pt.ManualUpdate = $true
    $pt.CubeFields.Item($H).EnableMultiplePageItems = $true
    $pt.PivotFields("$H.[ANIO]").VisibleItemsList = @("$H.[ANIO].&[$Anio]")
    $pt.CubeFields.Item($M).EnableMultiplePageItems = $true
    $pt.PivotFields("$M.[CLAVE MOVIMIENTO]").VisibleItemsList = @("$M.&[-1.]", "$M.&[2.6E1]")
    $pt.RowAxisLayout(1)
    $pt.RepeatAllLabels(2)
    $rf = $pt.RowFields(); for ($i = 1; $i -le $rf.Count; $i++) { Quitar-Subtotal $rf.Item($i) }
    $pt.ColumnGrand = $true; $pt.RowGrand = $false
    $pt.ManualUpdate = $false
    $df = $pt.DataFields(); for ($i = 1; $i -le $df.Count; $i++) { $df.Item($i).NumberFormat = '#,##0.00' }
    $td.Columns.Item('A').ColumnWidth = 50; $td.Columns.Item('C').ColumnWidth = 45; $td.Columns.Item('G:H').ColumnWidth = 18
    $tot = Totales-TD $td
    if ($tot.Filas -lt 500 -or $tot.Pedido -le 0) { throw "La tabla dinámica trajo datos sospechosos ($($tot.Filas) renglones); no se guardó nada." }

    # ---- Hoja1: fórmulas sobre la tabla dinámica, conservando su filtro ----
    $filtros = @()
    if ($h1.AutoFilterMode) {
        $rangoFiltro = $h1.AutoFilter.Range.Address()
        $fl = $h1.AutoFilter.Filters
        for ($i = 1; $i -le $fl.Count; $i++) { if ($fl.Item($i).On) { $filtros += , @($i, $fl.Item($i).Criteria1) } }
        if ($h1.FilterMode) { $h1.ShowAllData() }
    }
    $ult = $h1.Cells($h1.Rows.Count, 6).End(-4162).Row
    $h1.Range("M2:M$ult").Formula = "=SUMIFS('$($Script:HojaTD)'!`$G:`$G,'$($Script:HojaTD)'!`$B:`$B,`$F2)"
    $h1.Range("N2:N$ult").Formula = "=SUMIFS('$($Script:HojaTD)'!`$H:`$H,'$($Script:HojaTD)'!`$B:`$B,`$F2)"
    $xl.CalculateFull()
    foreach ($f in $filtros) {
        $crit = "$($f[1])"
        if ($crit -match '^=\$?0([.,]00)?$') {   # filtro "importe en cero": se vuelve a poner con el formato local
            $z = $null; for ($r = 2; $r -le $ult; $r++) { if ($h1.Cells($r, $f[0]).Value2 -eq 0) { $z = $h1.Cells($r, $f[0]).Text; break } }
            if ($z) { $crit = "=$z" }
        }
        $h1.Range($rangoFiltro).AutoFilter($f[0], $crit) | Out-Null
    }

    # ---- Quitar hojas estáticas viejas que ya nada usa ----
    foreach ($n in $viejas) {
        $usada = $false
        foreach ($h in $wb.Worksheets) {
            if ($h.Name -eq $n) { continue }
            try { $usada = $usada -or ($null -ne $h.UsedRange.Find($n, [Type]::Missing, -4123, 2)) } catch {}
        }
        if ($usada) { Write-Output "Conservo '$n' (alguna fórmula la usa)" }
        else { $wb.Worksheets.Item($n).Delete(); Write-Output "Quité la hoja '$n'" }
    }

    $h1.Activate()
    $wb.Save()
    Guardar-Config ([pscustomobject]@{ url = $Url; anio = $Anio; min_filas = 500 })
    Escribir-Registro ("PREPARADO  renglones {0}  pedido {1:N2}  surtido {2:N2}" -f $tot.Filas, $tot.Pedido, $tot.Surtido)
} catch {
    Escribir-Registro "ERROR al preparar: $($_.Exception.Message)"
    throw
} finally {
    Cerrar-Excel $xl $wb
}
