#requires -Version 5.1
<#
.SYNOPSIS
  UNA passada de «Revisar mobil»: els informes i els correus que arriben del mobil.

.DESCRIPTION
  La llancen la rajola (-Manual, i n'espera el resum a -ResultFile) i
  l'interruptor A/M cada 5 minuts (MobilAutomatic.ps1). Fa les dues coses:

    1. els paquets d'informe: mobil/Vigilant.ps1 (nomes si n'hi ha cap; en A,
       carregar el motor dues vegades cada 5 minuts per no res no te sentit);
    2. els correus: Invoke-CorreuCuaPassada (CorreuMobilCua.ps1).

  Un sol a la vegada (mutex): la rajola i l'automatic no poden generar el
  mateix paquet dues vegades. La rajola espera que acabi el que hi ha en
  marxa; l'automatic, no (ja hi tornara). Registre a
  %LOCALAPPDATA%\InformesCornella\correu-mobil-log.txt.
#>
param(
    [switch]$Manual,
    [string]$ResultFile
)
$ErrorActionPreference = 'Stop'
$ScriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path

$MotorSenseGui = $true
. (Join-Path $ScriptRoot 'Motor.ps1')

# Hi ha paquets d'informe a l'Entrada (no correus)? Sense Drive per API, la
# carpeta del Drive d'escriptori; la rajola sempre ho deixa mirar al Vigilant
# (es qui demana l'autoritzacio la primera vegada).
function _MobilHiHaPaquets {
    if ($Manual) { return $true }
    try {
        if ($DriveEntradaId -and (Test-DriveApiConfigured)) {
            return (@(Get-DriveChildren $DriveEntradaId '.json' | Where-Object { -not (Test-CorreuCuaNom $_.Name) }).Count -gt 0)
        }
        if ($DriveEntradaDir -and (Test-Path -LiteralPath $DriveEntradaDir)) {
            return (@(Get-ChildItem -LiteralPath $DriveEntradaDir -Filter '*.json' -File -ErrorAction SilentlyContinue | Where-Object { -not (Test-CorreuCuaNom $_.Name) }).Count -gt 0)
        }
    } catch { _CorreuCuaLog ("No s'ha pogut mirar si hi ha informes del mobil: " + $_.Exception.Message) }
    return $false
}

$res = [ordered]@{ ok = 0; err = 0; pending = 0; esperen = 0; correus = 0; correusErr = 0; correusPend = 0; avisCorreu = '' }
$mtx = $null; $tinc = $false
try {
    $mtx = New-Object System.Threading.Mutex($false, 'Global\InformesCornella.MobilAuto')
    try { $tinc = $mtx.WaitOne($(if ($Manual) { 600000 } else { 0 })) } catch [System.Threading.AbandonedMutexException] { $tinc = $true }
    if (-not $tinc) { exit 0 }

    # 1. Els informes.
    if (_MobilHiHaPaquets) {
        $tmp = Join-Path $env:TEMP ("mobilauto_" + [guid]::NewGuid().ToString() + ".json")
        try {
            & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path (Join-Path $ScriptRoot 'mobil') 'Vigilant.ps1') -ResultFile $tmp | Out-Null
            $v = Read-JsonFile $tmp
            if ($null -ne $v) { $res.ok = [int]$v.ok; $res.err = [int]$v.err; $res.pending = [int]$v.pending; $res.esperen = [int]$v.esperen }
        } finally { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
    }

    # 2. Els correus (nomes per API: el mobil els puja amb l'API del Drive).
    if ($DriveEntradaId -and $DriveProcessatsId -and (Test-DriveApiConfigured)) {
        $c = Invoke-CorreuCuaPassada
        $res.correus = [int]$c.Enviats; $res.correusErr = [int]$c.Errors; $res.correusPend = [int]$c.Pendents; $res.avisCorreu = [string]$c.Avis
    }

    # L'estat per a la rajola (el segell i, en A, l'avis dels informes fets).
    $canvis = @{ mode = $(if ($Manual) { 'manual' } else { 'auto' }) }
    if ($Manual -or $res.pending -gt 0 -or $res.correusPend -gt 0) { $canvis['revisat_el'] = (Get-Date).ToString('o') }
    # (Els que fallen o surten incomplets ja hi han deixat el seu avis: Add-MobilAvis.)
    if (-not $Manual -and $res.ok -gt 0) {
        $ant = [string](Get-MobilEstat)['avis_informes']
        $nou = ("Informes generats: " + $res.ok)
        $canvis['avis_informes'] = $(if ($ant) { $ant + "`n" + $nou } else { $nou })
    }
    if ($Manual -or $res.pending -gt 0 -or $res.correusPend -gt 0) { [void](Save-MobilEstat $canvis) }
    if ($res.pending -gt 0) { _CorreuCuaLog ("Informes del mobil: " + $res.ok + " fets, " + $res.err + " errors, " + $res.esperen + " es tornaran a provar.") }
    $code = $(if ($res.err -gt 0 -or $res.correusErr -gt 0) { 1 } else { 0 })
} catch {
    _CorreuCuaLog ("ERROR no controlat: " + $_.Exception.Message)
    $code = 1
} finally {
    if ($null -ne $mtx) { try { if ($tinc) { $mtx.ReleaseMutex() } } catch { }; $mtx.Dispose() }
}
if (-not [string]::IsNullOrWhiteSpace($ResultFile)) { try { Write-JsonFile $ResultFile ([pscustomobject]$res) 5 } catch { } }
exit $code
