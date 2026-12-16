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
    - el PC, mentre el programa es obert, mira la cua cada
      $Script:CorreuCuaMinuts minuts (un proces a part, CorreuMobilAuto.ps1),
      l'envia amb la clau privada (Send-EmailJs, CorreuVia.ps1) i mou el
      fitxer a Processats.

  Els paquets d'informe (paquet_*.json) van a la mateixa carpeta: el Vigilant
  se salta els 'correu_' (Test-CorreuCuaNom) i aquesta passada nomes mira
  aquests. Si falta la clau o no hi ha xarxa, el correu es QUEDA a la cua i
  es torna a provar; si el fitxer es dolent, va a Processats (no es
  reintenta en bucle). Tot va a correu-mobil-log.txt, i el que l'usuari ha de
  saber (falta la clau, un correu que no surt) ho diu el programa una vegada
  (Show-CorreuCuaAvisSiCal).
#>

$Script:CorreuCuaPrefix = 'correu_'
$Script:CorreuCuaMinuts = 5
$Script:CorreuCuaMaxPerVolta = 20
$Script:CorreuCua = @{ UltimaVolta = [datetime]::MinValue; Proces = $null }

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
        }
    }
    try {
        $cua = @(& $fns.Llista | Where-Object { Test-CorreuCuaNom $_.Name })
    } catch {
        _CorreuCuaLog ("No s'ha pogut mirar la cua del Drive: " + $_.Exception.Message)
        return $r
    }
    $r.Pendents = $cua.Count
    if ($cua.Count -eq 0) { _CorreuCuaDesaEstat @{ avis = '' }; return $r }
    $cfg = & $fns.Config
    if (-not $cfg.PublicKey -or -not $cfg.ServiceId -or -not $cfg.TemplateId -or -not $cfg.PrivateKey) {
        $r.Avis = 'clau'
        _CorreuCuaLog ("Hi ha " + $cua.Count + " correus del mobil per enviar, pero falten les claus d'EmailJS (la Private key es posa a Enviar correu).")
        _CorreuCuaDesaEstat @{ avis = 'clau'; pendents = $cua.Count }
        return $r
    }
    foreach ($f in @($cua | Select-Object -First $Script:CorreuCuaMaxPerVolta)) {
        $c = $null
        try { $c = ConvertFrom-CorreuCua ([string](& $fns.Llegeix $f.Id)) } catch {
            $r.Errors++
            _CorreuCuaLog ($f.Name + ": no s'envia, " + $_.Exception.Message + " (va a Processats)")
            try { & $fns.Mou $f.Id } catch { }
            continue
        }
        try {
            & $fns.Envia $cfg $c
        } catch {
            # Pot ser la xarxa o EmailJS: es queda a la cua i es torna a provar.
            $r.Errors++
            $r.Avis = 'enviament'
            _CorreuCuaLog ($f.Name + ": EmailJS no l'ha acceptat (es torna a provar): " + $_.Exception.Message)
            _CorreuCuaDesaEstat @{ avis = 'enviament'; error = [string]$_.Exception.Message }
            break
        }
        $r.Enviats++
        _CorreuCuaLog ("Enviat el correu del mobil (GIA " + $c.Gia + ") a " + $c.To + $(if ($c.Bcc) { ' (CCO ' + $c.Bcc + ')' } else { '' }))
        try { & $fns.Mou $f.Id } catch { _CorreuCuaLog ($f.Name + ": enviat, pero no s'ha pogut moure a Processats: " + $_.Exception.Message) }
    }
    if ($r.Avis -eq '') { _CorreuCuaDesaEstat @{ avis = ''; error = ''; avisat = '' } }
    return $r
}

# EL RELLOTGE (al programa): cada $Script:CorreuCuaMinuts minuts, si el Drive
# esta configurat i no n'hi ha cap altra en marxa, llanca la passada.
function Start-CorreuCuaSiToca {
    $c = $Script:CorreuCua
    if (((Get-Date) - $c.UltimaVolta).TotalMinutes -lt $Script:CorreuCuaMinuts) { return }
    try { if ($null -ne $c.Proces -and -not $c.Proces.HasExited) { return } } catch { }
    $c.UltimaVolta = Get-Date
    if (-not $DriveEntradaId -or -not $DriveProcessatsId) { return }
    try { if (-not (Test-DriveApiConfigured)) { return } } catch { return }
    $c.Proces = Start-ScriptSegonPla 'CorreuMobilAuto.ps1'
}

# Una clau nova: la cua ho torna a provar a la volta seguent, i l'avis vell fora.
function Reset-CorreuCuaAvis {
    $Script:CorreuCua.UltimaVolta = [datetime]::MinValue
    _CorreuCuaDesaEstat @{ avis = ''; error = ''; avisat = '' }
}

# Canviar la clau (Configuracio correu electronic i l'avis de la cua del mobil):
# la desa i fa que la cua dels correus del mobil ho torni a provar de seguida.
function Invoke-CanviaClauEmailJs {
    if (-not (Show-EmailJsClauDialeg)) { return $false }
    Reset-CorreuCuaAvis
    [void][System.Windows.Forms.MessageBox]::Show(("Private key desada en aquest PC (xifrada). Els correus del m" + [char]0x00F2 + "bil que esperaven es tornen a provar ara."), "Private key d'EmailJS", 'OK', 'Information')
    return $true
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
    $t = ("Un correu del m" + [char]0x00F2 + "bil no ha sortit (es tornar" + [char]0x00E0 + " a provar sol):`n`n" + [string]$est['error'])
    if (Test-CorreuCuaErrorDeClau ([string]$est['error'])) { $t += "`n`nVols posar una Private key nova ara?" }
    return $t
}

function Show-CorreuCuaAvisSiCal {
    $est = Get-CorreuCuaEstat
    $t = _CorreuCuaAvisText $est
    if ($t -eq '') { return }
    _CorreuCuaDesaEstat @{ avisat = ([string]$est['avis'] + '|' + [string]$est['error']) }
    if ([string]$est['avis'] -eq 'clau' -or (Test-CorreuCuaErrorDeClau ([string]$est['error']))) {
        $r = [System.Windows.Forms.MessageBox]::Show($t, 'Correus del m' + [char]0x00F2 + 'bil', 'YesNo', 'Warning')
        if ($r -eq 'Yes') { [void](Invoke-CanviaClauEmailJs) }
        return
    }
    [void][System.Windows.Forms.MessageBox]::Show($t, 'Correus del m' + [char]0x00F2 + 'bil', 'OK', 'Warning')
}

[void]$Script:RellotgeGanxos.Despres.Add({ Start-CorreuCuaSiToca })
[void]$Script:RellotgeGanxos.Despres.Add({ Show-CorreuCuaAvisSiCal })
