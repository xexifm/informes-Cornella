#requires -Version 5.1
<#
.SYNOPSIS
  Els correus del MOBIL els envia el PC (desembre 2026).

.DESCRIPTION
  Repas de seguretat amb l'usuari: el mobil enviava amb EmailJS des del
  navegador, i les claus (publica, servei, plantilla) son per forca a
  docs/config.js, que es PUBLIC. Amb aquelles tres claus qualsevol podia enviar
  correus com l'Ajuntament. Es tanca activant «Use Private Key» al compte
  d'EmailJS, i la clau privada no pot anar a una web publica. Per aixo:

    - el mobil ja no envia: deixa el correu a la carpeta Entrada del Drive
      PRIVAT (un fitxer 'correu_GIA..._data.json'; docs/email.js), que ja
      esta protegida pel compte de Google;
    - el PC l'envia a la passada de «Revisar mobil» (MobilAutomatic.ps1: la
      rajola, o sola cada 5 minuts amb l'interruptor en A; MobilAuto.ps1), amb la clau privada (Send-EmailJs, CorreuVia.ps1) i mou el
      fitxer a Processats.

  Els paquets d'informe (paquet_*.json) van a la mateixa carpeta: el Vigilant
  se salta els 'correu_' (Test-CorreuCuaNom) i aquesta passada nomes mira
  aquests. Si falta la clau o no hi ha xarxa, el correu es QUEDA a la cua i
  es torna a provar; si el fitxer es dolent, va a Processats (no es
  reintenta en bucle) i el programa ho diu. El que ja s'ha enviat i la reserva
  entre ordinadors, a MobilCua.ps1. Tot va a correu-mobil-log.txt, i el que l'usuari ha de
  saber (falta la clau, un correu que no surt) ho diu el programa una vegada
  (Show-CorreuCuaAvisSiCal).
#>

$Script:CorreuCuaPrefix = 'correu_'
$Script:CorreuCuaMaxPerVolta = 20

function _CorreuCuaLog([string]$msg) { Write-AutoLog 'correu-mobil-log.txt' $msg }

# Es un correu de la cua (i no un paquet d'informe)? PURA.
function Test-CorreuCuaNom([string]$nom) {
    $n = ([string]$nom).Trim()
    return ($n.StartsWith($Script:CorreuCuaPrefix, [System.StringComparison]::OrdinalIgnoreCase) -and $n.EndsWith('.json', [System.StringComparison]::OrdinalIgnoreCase))
}

# El correu que hi ha al fitxer: @{ To; Bcc; Assumpte; Html; Gia }. Llanca amb
# el motiu si no es un correu que es pugui enviar. PURA.
function ConvertFrom-CorreuCua([string]$text) {
    $o = $null
    try { $o = $text | ConvertFrom-Json } catch { throw "no es un JSON" }
    if ($null -eq $o -or [string]$o.Tipus -ne 'correu') { throw "no es un correu del mobil (Tipus)" }
    $to = @(([string]$o.To) -split '[,;]' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if ($to.Count -eq 0) { throw "no porta destinatari" }
    $re = '^[^@\s<>,;]+@[^@\s<>,;]+\.[A-Za-z]{2,}$'
    $dolents = @($to | Where-Object { $_ -notmatch $re })
    if ($dolents.Count -gt 0) { throw ("adreca no valida: " + ($dolents -join ', ')) }
    $bcc = @(([string]$o.Bcc) -split '[,;]' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $dolents = @($bcc | Where-Object { $_ -notmatch $re })
    if ($dolents.Count -gt 0) { throw ("adreca de copia oculta no valida: " + ($dolents -join ', ')) }
    if ([string]::IsNullOrWhiteSpace([string]$o.Assumpte)) { throw "no porta assumpte" }
    if ([string]::IsNullOrWhiteSpace([string]$o.Html)) { throw "no porta cos" }
    return @{ To = ($to -join ','); Bcc = ($bcc -join ','); Assumpte = [string]$o.Assumpte; Html = [string]$o.Html; Gia = [string]$o.Gia }
}

# L'estat que veu el programa (el proces a part l'escriu).
function _CorreuCuaEstatPath { return (Get-AutoLogPath 'correu-mobil-estat.json') }
function Get-CorreuCuaEstat {
    $o = Read-JsonFile (_CorreuCuaEstatPath)
    if ($null -eq $o) { return @{} }
    return (ConvertTo-Mapa $o)
}
function _CorreuCuaDesaEstat($canvis) {
    $e = Get-CorreuCuaEstat
    foreach ($k in @($canvis.Keys)) { $e[$k] = $canvis[$k] }
    try { Write-JsonFile (_CorreuCuaEstatPath) ([pscustomobject]$e) } catch { }
}

# Desa l'avis de la passada. Un correu DOLENT no es torna a provar: el seu avis
# no el pot tapar ni esborrar cap altre fins que l'usuari l'hagi vist.
function _CorreuCuaDesaAvis([string]$avis, [string]$err = '') {
    $e = Get-CorreuCuaEstat
    if ([string]$e['avis'] -eq 'dolent' -and [string]$e['avisat'] -ne ('dolent|' + [string]$e['error'])) {
        if ($avis -ne 'dolent') { return }
        $err = [string]$e['error'] + "`n" + $err
    }
    if ($avis -eq '') { _CorreuCuaDesaEstat @{ avis = ''; error = ''; avisat = '' } }
    else { _CorreuCuaDesaEstat @{ avis = $avis; error = $err } }
}

# L'error es de TOTS (la clau, la quota, la xarxa, el servei) o nomes d'aquest
# correu (un altre HTTP 4xx)? Si es de tots, no cal provar els altres. PURA.
function _CorreuCuaErrorGeneral([string]$text) {
    if (Test-CorreuCuaErrorDeClau $text) { return $true }
    $m = [regex]::Match([string]$text, '(?i)(?:HTTP |\()(\d{3})\b')
    if (-not $m.Success) { return $true }
    $n = [int]$m.Groups[1].Value
    return (@(401, 402, 408, 429) -contains $n -or $n -ge 500)
}

# LA PASSADA (al proces a part). $fns: les operacions de fora (Drive i
# l'enviament), per poder-la provar sense xarxa. Torna @{ Enviats; Errors;
# Pendents; Avis }. Mai llanca.
function Invoke-CorreuCuaPassada($fns = $null) {
    $r = @{ Enviats = 0; Errors = 0; Pendents = 0; Avis = '' }
    if ($null -eq $fns) {
        $fns = @{
            Llista = { @(Get-DriveChildren $DriveEntradaId '.json') }
            Llegeix = { param($id) Get-DriveFileText $id }
            Mou = { param($id) Move-DriveFile $id $DriveProcessatsId $DriveEntradaId }
            Config = { _CorreuConfig }
            Envia = { param($cfg, $c) Send-EmailJs $cfg $c.To $c.Bcc $c.Assumpte $c.Html }
            EsFet = { param($id) Test-MobilCuaFet $id }
            ApuntaFet = { param($id) Add-MobilCuaFet $id }
            Reserva = { param($id) Lock-MobilCua $id }
        }
    }
    try {
        $cua = @(& $fns.Llista | Where-Object { Test-CorreuCuaNom $_.Name })
    } catch {
        _CorreuCuaLog ("No s'ha pogut mirar la cua del Drive: " + $_.Exception.Message)
        return $r
    }
    $r.Pendents = $cua.Count
    if ($cua.Count -eq 0) { _CorreuCuaDesaAvis ''; return $r }
    $cfg = & $fns.Config
    if (-not $cfg.PublicKey -or -not $cfg.ServiceId -or -not $cfg.TemplateId -or -not $cfg.PrivateKey) {
        $r.Avis = 'clau'
        _CorreuCuaLog ("Hi ha " + $cua.Count + " correus del mobil per enviar, pero falten les claus d'EmailJS (la Private key es posa a Enviar correu).")
        _CorreuCuaDesaAvis 'clau'
        return $r
    }
    $dolents = @(); $errEnv = ''; $nEnv = 0
    foreach ($f in $cua) {
        # El topall es de correus que es proven d'enviar: 20 que no surten al cap
        # de la cua no poden tapar els de darrere.
        if ($nEnv -ge $Script:CorreuCuaMaxPerVolta) { break }
        $text = ''
        try {
            # Ja enviat i no mogut: nomes falta moure'l. Tornar-lo a enviar feia
            # que el titular el rebes a cada volta.
            if ($fns.EsFet -and (& $fns.EsFet $f.Id)) { & $fns.Mou $f.Id; continue }
            if ($fns.Reserva -and -not (& $fns.Reserva $f.Id)) { continue }   # l'envia un altre PC
            $text = [string](& $fns.Llegeix $f.Id)
        } catch {
            # Es la xarxa o el Drive, no el correu: es queda a la cua.
            $r.Errors++; $r.Avis = 'enviament'; $errEnv = [string]$_.Exception.Message
            _CorreuCuaLog ($f.Name + ": el Drive no respon (es torna a provar): " + $errEnv)
            break
        }
        $c = $null
        try { $c = ConvertFrom-CorreuCua $text } catch {
            $r.Errors++
            $dolents += ($f.Name + ': ' + $_.Exception.Message)
            _CorreuCuaLog ($f.Name + ": no s'envia, " + $_.Exception.Message + " (va a Processats)")
            try { & $fns.Mou $f.Id } catch { }
            continue
        }
        $nEnv++
        try {
            & $fns.Envia $cfg $c
        } catch {
            # Pot ser la xarxa o EmailJS: es queda a la cua i es torna a provar.
            $r.Errors++
            $r.Avis = 'enviament'
            $errEnv = [string]$_.Exception.Message
            _CorreuCuaLog ($f.Name + ": EmailJS no l'ha acceptat (es torna a provar): " + $errEnv)
            if (_CorreuCuaErrorGeneral $errEnv) { break }
            continue
        }
        $r.Enviats++
        if ($fns.ApuntaFet) { try { & $fns.ApuntaFet $f.Id } catch { _CorreuCuaLog ($f.Name + ": enviat, pero no s'ha pogut apuntar: " + $_.Exception.Message) } }
        _CorreuCuaLog ("Enviat el correu del mobil (GIA " + $c.Gia + ") a " + $c.To + $(if ($c.Bcc) { ' (CCO ' + $c.Bcc + ')' } else { '' }))
        try { & $fns.Mou $f.Id } catch { _CorreuCuaLog ($f.Name + ": enviat, pero no s'ha pogut moure a Processats: " + $_.Exception.Message) }
    }
    if ($dolents.Count -gt 0) {
        _CorreuCuaDesaAvis 'dolent' ($dolents -join "`n")
        if ($r.Avis -eq '') { $r.Avis = 'dolent' }
    } else { _CorreuCuaDesaAvis $r.Avis $errEnv }
    return $r
}

# Una clau nova: l'avis vell fora (la volta, Reset-MobilAutoVolta).
function Reset-CorreuCuaAvis {
    _CorreuCuaDesaEstat @{ avis = ''; error = ''; avisat = '' }
}

# L'error d'EmailJS apunta a la clau (403 o el text de la Private key)? PURA.
function Test-CorreuCuaErrorDeClau([string]$text) {
    return ($text -match '(?i)private key|HTTP 403|\(403\)')
}

# El text de l'avis, o '' si no n'hi ha de nou. PURA.
function _CorreuCuaAvisText($est) {
    $a = [string]$est['avis']
    if ($a -eq '' -or [string]$est['avisat'] -eq ($a + '|' + [string]$est['error'])) { return '' }
    if ($a -eq 'clau') {
        return ("Hi ha correus del m" + [char]0x00F2 + "bil esperant que el PC els envi" + [char]0x00EF + ", per" + [char]0x00F2 + " falta la Private key d'EmailJS en aquest PC.`n`nVols posar-la ara?")
    }
    if ($a -eq 'dolent') {
        return ("Un correu del m" + [char]0x00F2 + "bil NO s'ha enviat i no es tornar" + [char]0x00E0 + " a provar (torna'l a fer):`n`n" + [string]$est['error'])
    }
    $t = ("Un correu del m" + [char]0x00F2 + "bil no ha sortit (es tornar" + [char]0x00E0 + " a provar sol):`n`n" + [string]$est['error'])
    if (Test-CorreuCuaErrorDeClau ([string]$est['error'])) { $t += "`n`nVols posar una Private key nova ara?" }
    return $t
}
