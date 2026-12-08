<#
  Crea (o reemplaza) la tarea programada de Windows que corre actualizar_cubo.ps1.
  Corre solo con tu sesión iniciada (el cubo usa tu usuario de Windows y Excel tu cuenta de Office).
  Si la PC estaba apagada a la hora, corre en cuanto se pueda.

  Ejemplo:  .\instalar_tarea.ps1 -Horas '08:00','14:00'
  Quitarla: Unregister-ScheduledTask -TaskName 'Tablero Proveedores - Actualizar cubo' -Confirm:$false
#>
param([string[]]$Horas = @('08:00', '14:00'))
$ErrorActionPreference = 'Stop'
$nombre = 'Tablero Proveedores - Actualizar cubo'
$script = Join-Path $PSScriptRoot 'actualizar_cubo.ps1'

$accion = New-ScheduledTaskAction -Execute 'powershell.exe' `
    -Argument "-NoProfile -NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$script`"" `
    -WorkingDirectory $PSScriptRoot
$disparadores = foreach ($h in $Horas) { New-ScheduledTaskTrigger -Daily -At $h }
$ajustes = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
    -ExecutionTimeLimit (New-TimeSpan -Minutes 30) -MultipleInstances IgnoreNew
$usuario = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited

Register-ScheduledTask -TaskName $nombre -Action $accion -Trigger $disparadores -Settings $ajustes -Principal $usuario `
    -Description 'Actualiza desde el cubo COMPRAS el Excel ARTICULOS VIGENTES de OneDrive que lee el tablero de proveedores.' `
    -Force | Out-Null
Get-ScheduledTask -TaskName $nombre | Get-ScheduledTaskInfo | Select-Object TaskName, NextRunTime
