#requires -Version 5.1
<#
.SYNOPSIS
  Publica al mobil i a la web (Publicacio.ps1) sense interficie.

.DESCRIPTION
  El llancen l'editor de catalegs en tancar-se i la finestra del correu en
  desar ('cataleg'), i la baixada del GIA quan acaba be ('tot': tambe el mapa
  de precintades). Tot el que passa va a
  %LOCALAPPDATA%\InformesCornella\publicacio-log.txt.
#>
param([string]$Parts = 'cataleg')

$ErrorActionPreference = 'Stop'
$ScriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path

$MotorSenseGui = $true
. (Join-Path $ScriptRoot 'Motor.ps1')

try {
    $r = Invoke-PublicacioPassada $(if ($Parts -eq 'tot') { 'tot' } else { 'cataleg' })
    if (@('res', 'pujat') -contains [string]$r.Estat) { exit 0 }
    exit 1
} catch {
    _PubLog ("ERROR no controlat: " + $_.Exception.Message + ' @ ' +
             $_.InvocationInfo.ScriptName + ':' + $_.InvocationInfo.ScriptLineNumber)
    exit 1
}
