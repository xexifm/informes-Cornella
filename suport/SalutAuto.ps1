#requires -Version 5.1
<#
.SYNOPSIS
  Envia el correu al departament de Salut sense interficie (mode automatic).

.DESCRIPTION
  El llanca el MENU (l'interruptor A/M de la rajola "Correu Salut", Salut.ps1)
  quan toca. Tot el que passa va a %LOCALAPPDATA%\InformesCornella\salut-log.txt.
#>

$ErrorActionPreference = 'Stop'
$ScriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path

$MotorSenseGui = $true
. (Join-Path $ScriptRoot 'Motor.ps1')

try {
    $r = Invoke-SalutAuto
    if ([bool]$r.Ok) { _MarcaEinaUsada 'salut'; exit 0 }
    exit 1
} catch {
    try { [void](_SalutAutoDesaEstat (Get-AutoResultatEstat (_SalutAutoEstat) $false ([string]$_.Exception.Message) (Get-Date))) } catch { }
    _SalutLog ("ERROR no controlat: " + $_.Exception.Message + ' @ ' +
               $_.InvocationInfo.ScriptName + ':' + $_.InvocationInfo.ScriptLineNumber)
    exit 1
}
