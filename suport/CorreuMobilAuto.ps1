#requires -Version 5.1
<#
.SYNOPSIS
  Envia els correus que el mobil ha deixat a la cua del Drive (CorreuMobilCua.ps1).

.DESCRIPTION
  El llanca el rellotge del programa cada pocs minuts, en un proces sense
  interficie. Tot el que passa va a
  %LOCALAPPDATA%\InformesCornella\correu-mobil-log.txt.
#>
$ErrorActionPreference = 'Stop'
$ScriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path

$MotorSenseGui = $true
. (Join-Path $ScriptRoot 'Motor.ps1')

$mtx = $null
try {
    $mtx = New-Object System.Threading.Mutex($false, 'Global\InformesCornella.CorreuMobil')
    if (-not $mtx.WaitOne(0)) { exit 0 }
    $r = Invoke-CorreuCuaPassada
    if ($r.Errors -gt 0) { exit 1 }
    exit 0
} catch {
    _CorreuCuaLog ("ERROR no controlat: " + $_.Exception.Message)
    exit 1
} finally {
    if ($null -ne $mtx) { try { $mtx.ReleaseMutex() } catch { }; $mtx.Dispose() }
}
