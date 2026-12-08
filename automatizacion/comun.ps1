# Funciones compartidas por preparar_excel.ps1 y actualizar_cubo.ps1
# Guardar este archivo como UTF-8 con BOM (Windows PowerShell 5.1 lo necesita por la Ñ de "AÑO").

$Script:Carpeta   = $PSScriptRoot
$Script:Config    = Join-Path $PSScriptRoot 'config.json'
$Script:Registro  = Join-Path $PSScriptRoot 'registro.log'
$Script:Respaldos = Join-Path $PSScriptRoot 'respaldos'

$Script:ConexionCubo = 'OLEDB;Provider=MSOLAP.8;Integrated Security=SSPI;Persist Security Info=True;Initial Catalog=AS_BI_COMERCIAL;Data Source=dicobi;MDX Compatibility=1;Safety Options=2;MDX Missing Member Mode=Error;Update Isolation Level=2'
$Script:HojaTD    = 'TD Compras'
$Script:NombreTD  = 'TD Compras Diarias'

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
