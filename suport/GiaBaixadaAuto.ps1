#requires -Version 5.1
<#
.SYNOPSIS
  Baixa la base del GIA (Activitats i Establiments) sense interficie.

.DESCRIPTION
  El llancen el rellotge dels automatismes (l'interruptor A/M de sota la rajola
  "Baixar base GIA", GiaBaixada.ps1) i el boto "Baixar ara" de la seva finestra
  (-Manual). Amb -Recull no entra enlloc: espera els Excels que l'usuari baixa
  amb el seu navegador (boto "Baixar-la jo"). Tot el que passa va a
  %LOCALAPPDATA%\InformesCornella\gia-baixada-log.txt (mai la contrasenya).
#>
param([switch]$Manual, [switch]$Recull)

$ErrorActionPreference = 'Stop'
$ScriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path

$MotorSenseGui = $true
. (Join-Path $ScriptRoot 'Motor.ps1')

try {
    $r = Invoke-GiaBaixadaPassada ([bool]$Manual -or [bool]$Recull) ([bool]$Recull)
    if ([bool]$r.Ok) { _MarcaEinaUsada 'giabase'; exit 0 }
    exit 1
} catch {
    try { [void](_GiaDesaEstat @{ fase = ''; error = [string]$_.Exception.Message; error_tipus = 'pagina'; error_el = (Get-Date).ToString('o') }) } catch { }
    _GiaLog ("ERROR no controlat: " + $_.Exception.Message + ' @ ' +
             $_.InvocationInfo.ScriptName + ':' + $_.InvocationInfo.ScriptLineNumber)
    exit 1
}
