#requires -Version 5.1
<#
.SYNOPSIS
  Que se n'ha fet, de cada fitxer que arriba del mobil: ni perdre'l ni fer-lo
  dues vegades.

.DESCRIPTION
  Auditoria de desembre de 2026. Els correus (CorreuMobilCua.ps1) i els paquets
  d'informe (mobil/Vigilant.ps1) comparteixen la carpeta Entrada del Drive i
  tenien els mateixos tres defectes:

    - un tall de xarxa en BAIXAR el fitxer es prenia per un fitxer dolent i
      anava a Processats: l'informe o el correu es perdia sense avis;
    - si ja s'havia fet pero no es podia MOURE a Processats, es tornava a fer a
      cada volta (el titular rebia el mateix correu cada 5 minuts);
    - amb dos ordinadors en automatic, el feien tots dos (el mutex es per PC).

  Aqui hi ha el que ho evita, igual per a tots dos:
    - l'APUNT del que ja s'ha fet i dels intents (mobil-cua.json, en aquest PC);
    - la RESERVA del fitxer al Drive (una propietat amb el nom del PC);
    - la passada d'UN paquet (Invoke-MobilPaquet), amb les operacions de fora
      injectades per poder-la provar sense xarxa ni Word.
#>

$Script:MobilCuaMaxIntents = 3
$Script:MobilCuaReservaMinuts = 120

# L'ESTAT de "Revisar mobil" (l'interruptor i els avisos per ensenyar). Es aqui i
# no a MobilAutomatic.ps1 perque hi escriu la passada d'un paquet.
$Script:MobilEstatPlantilla = [ordered]@{ auto = $true; mode = ''; revisat_el = ''; avis_informes = '' }

function _MobilStatePath {
    if ([string]::IsNullOrWhiteSpace($LocalActivitatsDir)) { return '' }
    return [string](Join-Path $LocalActivitatsDir 'mobil-state.json')
}
function Get-MobilEstat { return (Read-EstatAuto (_MobilStatePath) $Script:MobilEstatPlantilla) }
function Save-MobilEstat($canvis) { return (Save-EstatAuto (_MobilStatePath) $canvis $Script:MobilEstatPlantilla) }

function _MobilCuaPath { return (Get-AutoLogPath 'mobil-cua.json') }

# @{ fets = [ids]; intents = @{ id = n } }. LLANCA si hi es i no es pot llegir:
# sense saber que s'ha fet, val mes no fer res que repetir-ho.
function _MobilCuaLlegeix {
    $o = Read-JsonFileStrict (_MobilCuaPath)
    if ($null -eq $o) { return @{ fets = @(); intents = @{} } }
    return @{ fets = @(@($o.fets) | Where-Object { $_ } | ForEach-Object { [string]$_ }); intents = (ConvertTo-Mapa $o.intents) }
}
function _MobilCuaDesa($c) {
    Write-JsonFile (_MobilCuaPath) ([pscustomobject]@{ fets = [string[]]@(@($c.fets) | Select-Object -Last 500); intents = [pscustomobject]$c.intents })
}
function Test-MobilCuaFet([string]$id) { return (@((_MobilCuaLlegeix).fets) -contains $id) }
function Add-MobilCuaFet([string]$id) {
    $c = _MobilCuaLlegeix
    $c.fets = @(@($c.fets | Where-Object { $_ -ne $id }) + $id)
    [void]$c.intents.Remove($id)
    _MobilCuaDesa $c
}
# Apunta un intent fallit i torna quants en porta.
function Add-MobilCuaIntent([string]$id) {
    $c = _MobilCuaLlegeix
    $n = 1 + [int]$c.intents[$id]
    $c.intents[$id] = $n
    _MobilCuaDesa $c
    return $n
}

# Es pot agafar un fitxer amb aquestes propietats? Si: lliure, ja nostre, o
# reservat fa massa estona (l'altre PC s'ha apagat a mig fer). PURA.
function _MobilCuaLliure($props, [string]$jo, [datetime]$araUtc) {
    $qui = ''; $quan = ''
    if ($null -ne $props) { $qui = [string]$props.pc; $quan = [string]$props.pcEl }
    if ($qui -eq '' -or $qui -eq $jo) { return $true }
    $d = [datetime]::MinValue
    if (-not [datetime]::TryParseExact($quan, 'yyyy-MM-ddTHH:mm:ssZ', [System.Globalization.CultureInfo]::InvariantCulture,
            ([System.Globalization.DateTimeStyles]::AssumeUniversal -bor [System.Globalization.DateTimeStyles]::AdjustToUniversal), [ref]$d)) { return $true }
    return (($araUtc - $d).TotalMinutes -ge $Script:MobilCuaReservaMinuts)
}

# Reserva el fitxer per a aquest PC. El Drive no te cap "agafa'l si es lliure":
# s'hi escriu el nom, s'espera un moment i es torna a llegir. Si dos PC hi
# arriben alhora, tots dos hi veuen el mateix nom (l'ultim) i nomes un segueix.
function Lock-MobilCua([string]$id) {
    $jo = [string]$env:COMPUTERNAME
    if (-not (_MobilCuaLliure (Get-DriveFileProps $id) $jo ([datetime]::UtcNow))) { return $false }
    Set-DriveFileProps $id @{ pc = $jo; pcEl = [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ') }
    Start-Sleep -Seconds 3
    return ([string](Get-DriveFileProps $id).pc -eq $jo)
}

# Un text per a l'avis que el programa ensenya una vegada (Show-MobilAvisSiCal).
function Add-MobilAvis([string]$text) {
    $ant = [string](Get-MobilEstat)['avis_informes']
    [void](Save-MobilEstat @{ avis_informes = $(if ($ant) { $ant + "`n" + $text } else { $text }) })
}

# UN PAQUET D'INFORME. $f: @{ Id; Name }. $fns: Reserva, Baixa (torna la ruta
# local), Genera (llanca si falla), Mou i MouError. Torna:
#   'ok'      informe fet          'mogut'  ja s'havia fet: nomes s'ha mogut
#   'espera'  es queda a l'Entrada i es torna a provar a la volta seguent
#   'error'   ha fallat massa vegades: a Processats, i el programa ho diu
#   'altre'   el fa un altre ordinador
function Invoke-MobilPaquet($f, $fns) {
    $id = [string]$f.Id
    if (Test-MobilCuaFet $id) {
        try { & $fns.Mou $f } catch { Write-AutoLog 'correu-mobil-log.txt' ($f.Name + ": informe ja fet; encara no s'ha pogut moure: " + $_.Exception.Message) }
        return 'mogut'
    }
    $ruta = ''
    try {
        if ($fns.Reserva -and -not (& $fns.Reserva $f)) { return 'altre' }
        $ruta = [string](& $fns.Baixa $f)
    } catch {
        Write-AutoLog 'correu-mobil-log.txt' ($f.Name + ": no s'ha pogut baixar (es torna a provar): " + $_.Exception.Message)
        return 'espera'
    }
    try { & $fns.Genera $ruta } catch {
        $n = Add-MobilCuaIntent $id
        Write-AutoLog 'correu-mobil-log.txt' ($f.Name + ": no s'ha pogut fer l'informe (intent " + $n + " de " + $Script:MobilCuaMaxIntents + "): " + $_.Exception.Message)
        if ($n -lt $Script:MobilCuaMaxIntents) { return 'espera' }
        try { & $fns.MouError $f } catch { }
        Add-MobilAvis ("NO s'ha pogut fer l'informe de " + $f.Name + " despres de " + $n + " intents: el paquet es a Processats.")
        return 'error'
    }
    Add-MobilCuaFet $id
    try { & $fns.Mou $f } catch { Write-AutoLog 'correu-mobil-log.txt' ($f.Name + ": informe fet, pero no s'ha pogut moure a Processats: " + $_.Exception.Message) }
    return 'ok'
}
