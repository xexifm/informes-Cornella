#requires -Version 5.1
<#
.SYNOPSIS
  BAIXAR LA BASE DEL GIA SOL: entrar a la Diputacio, exportar l'Excel
  d'Activitats i el d'Establiments i deixar-los a la carpeta local del programa.

.DESCRIPTION
  L'usuari (desembre 2026): "una altra possible millora seria no haver-me de
  descarregar la base de dades"; "es guardara a la carpeta de Baixades, pero
  estaria be que es descarregues a una carpeta de local del programa (i es
  llegis des d'alla). Aixo pot ser un automatisme i que es pugui programar per
  fer cada dia... aixi no caldra l'avis abans dels automatismes de Seguiment o
  Excel Errors... Pot ser que la web de la diputacio estigui caiguda. Si falla la
  web que s'intenti a l'hora seguent."

  EL CAMI, el que fa l'usuari (captures del desembre de 2026):
    1. dibaaps.diba.cat/vus/login.asp: Usuari, Contrasenya, "Inicia la sessio"
    2. menu.asp: "GIA - Gestor d'Informacio d'Activitats"
    3. gia/portal/portada.asp: "GIA" (a Aplicacions)
    4. aplicacions.diba.cat/gia/jsp/pInici.iface (ICEfaces), per a cada tipus:
         menu "Activitats" -> "Activitats: Llistat" -> "Exportar XLS" ->
         dialeg (totes les pestanyes ja marcades) "Exportar" -> uns segons ->
         "Descarregar"; i igual amb "Establiments" (el dialeg nomes te
         "Exportar").
  Es clica PEL TEXT, com l'usuari (DevTools.ps1): els noms dels controls del
  GIA son generats i canvien.

  ON VA: a $LocalActivitatsDir, amb el nom de sempre
  (ExportacioActivitats_AAAAMMDD.xls). La cerca de la base agafa la MES NOVA
  de la xarxa i de la local (Find-LatestBaseExcel, Excel.ps1). Se'n guarden les
  10 ultimes de cada tipus.

  COPIA SETMANAL (desembre 2026, l'usuari: "una carpeta de backup de les bases
  de dades, pero no cal una cada dia, es pot guardar una cada setmana"): la
  primera baixada de cada setmana (de dilluns a diumenge, per la data del nom)
  se'n copia a local\copies-base-dades (Get-LocalSubdir 'CopiesBase'). Se'n
  guarden 52 de cada tipus (un any). Va a una carpeta a part perque la poda de
  les 10 no s'hi fiqui; si la copia falla, la baixada no falla (nomes ho
  apunta al registre).

  LA CONTRASENYA: mai al repositori ni en text. Es desa a
  %LOCALAPPDATA%\InformesCornella\gia-acces.json xifrada amb DPAPI (nomes la
  pot desxifrar aquest usuari del Windows en aquest PC).

  QUAN FALLA: si la web no respon o el GIA no surt com s'espera, es torna a
  provar AL CAP D'UNA HORA. Si sembla que l'usuari o la contrasenya no son bons,
  NO es torna a provar sol (provar-ho cada hora podria bloquejar el compte): es
  diu a l'usuari i s'espera que les torni a desar.

  I ELS ALTRES AUTOMATISMES: mentre aquesta baixada toca o corre, els que
  llegeixen la base (Seguiment, Excel Errors, Controls periodics, Planol)
  s'esperen ($Script:AutoAbansDeLlancar, AvisAbansAuto.ps1). Quan acaba be, la
  base es d'avui i els que la demanen (AvisAbansAuto.ps1) es llancen sols.

  NOMES DEFINEIX FUNCIONS (i s'apunta als registres).
#>

$Script:GiaUrlEntrada = 'https://dibaaps.diba.cat/vus/login.asp'
$Script:GiaMutexNom = 'Global\InformesCornella.GiaBaixada'
$Script:GiaTipus = [ordered]@{ ACTIVITATS = 'Activitats'; ESTABLIMENTS = 'Establiments' }
$Script:GiaQuedar = 10
$Script:GiaEsperaEntrada = 20   # segons que s'esperen els camps de l'entrada, dues vegades
$Script:GiaCopiesQuedar = 52
$Script:GiaReintentMinuts = 60
# Els automatismes que llegeixen l'Excel del GIA: s'esperen que acabi la baixada.
$Script:GiaBaseClients = @('seguimentgia', 'excelerrors', 'salut', 'controlsperiodics', 'planol')
# La marca del perfil de l'Edge (el boto Aturar el reconeix per aquest nom).
$Script:GiaPerfilMarca = 'informes-gia-edge-'

# ----------------------------------------------------------------------------
# L'USUARI I LA CONTRASENYA (xifrats amb DPAPI)
# ----------------------------------------------------------------------------
function _GiaAccesPath { return [string](Join-Path (Join-Path $env:LOCALAPPDATA 'InformesCornella') 'gia-acces.json') }

# Xifrar / desxifrar per a aquest usuari del Windows (Xifrat.ps1, el comu amb
# la clau d'EmailJS i el permis del Drive). El proposit 'GIA' dona la mateixa
# entropia que abans ('InformesCornella.GIA'): la contrasenya ja desada es
# continua llegint. Les proves (Linux, sense DPAPI) les redefineixen.
function _GiaXifra([string]$text) { return (Protect-TextUsuari $text 'GIA') }
function _GiaDesxifra([string]$b64) { return (Unprotect-TextUsuari $b64 'GIA') }

# Desa l'acces i treu el bloqueig per contrasenya (si n'hi havia): la seguent
# volta del rellotge ja pot tornar-ho a provar. Torna $true / $false.
function Save-GiaAcces([string]$usuari, [string]$contrasenya) {
    if ([string]::IsNullOrWhiteSpace($usuari) -or [string]::IsNullOrEmpty($contrasenya)) { return $false }
    try {
        $p = _GiaAccesPath
        $dir = Split-Path -Parent $p
        if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        Write-JsonFile $p ([pscustomobject]@{ usuari = $usuari.Trim(); contrasenya = (_GiaXifra $contrasenya); desat_el = (Get-Date).ToString('o') }) 3
        [void](_GiaDesaEstat @{ error_tipus = ''; error = ''; error_el = ''; fallades = '0'; avisat = '' })
        return $true
    } catch { return $false }
}

# @{ Usuari; Contrasenya } o $null si no n'hi ha (o no es pot desxifrar: s'ha
# copiat d'un altre usuari o PC).
function Get-GiaAcces {
    $o = Read-JsonFile (_GiaAccesPath)
    if ($null -eq $o -or [string]::IsNullOrWhiteSpace([string]$o.usuari) -or [string]::IsNullOrWhiteSpace([string]$o.contrasenya)) { return $null }
    try { return @{ Usuari = [string]$o.usuari; Contrasenya = (_GiaDesxifra ([string]$o.contrasenya)) } } catch { return $null }
}

# Nomes l'usuari (per ensenyar-lo), sense desxifrar res.
function Get-GiaAccesUsuari {
    $o = Read-JsonFile (_GiaAccesPath)
    if ($null -eq $o) { return '' }
    return [string]$o.usuari
}

function Remove-GiaAcces { try { $p = _GiaAccesPath; if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Force } } catch { } }

# ----------------------------------------------------------------------------
# L'ESTAT (local\base-dades-activitats\gia-baixada.json)
# ----------------------------------------------------------------------------
#   auto         l'interruptor
#   auto_el      l'ultima passada AUTOMATICA comencada
#   ok_el        l'ultima baixada BONA (manual o automatica)
#   mode         'auto' | 'manual': qui va fer l'ultima bona
#   error, error_tipus ('credencials' | 'bloquejat' | 'web' | 'pagina' | 'navegador' | 'disc'), error_el
#   fallades     les seguides (es posa a 0 quan va be)
#   fase         el que fa ara ('' si no fa res): la finestra ho ensenya
#   avisat       l'error_el del que ja s'ha avisat (no es repeteix)
$Script:GiaEstatPlantilla = [ordered]@{ auto = $false; auto_el = ''; ok_el = ''; mode = ''; error = ''; error_tipus = ''; error_el = ''; fallades = '0'; fase = ''; avisat = '' }

function _GiaEstatPath {
    try { return [string](Join-Path $LocalActivitatsDir 'gia-baixada.json') } catch { return '' }
}
# La foto de l'ultima pagina que ha fallat (boto "Que veu el programa").
function Get-GiaCapturaPath { return [string](Join-Path $LocalActivitatsDir 'gia-baixada-error.png') }
function Get-GiaBaixadaEstat { return (Read-EstatAuto (_GiaEstatPath) $Script:GiaEstatPlantilla) }
function _GiaDesaEstat($canvis) { return (Save-EstatAuto (_GiaEstatPath) $canvis $Script:GiaEstatPlantilla) }
function _GiaLog([string]$msg) { Write-AutoLog 'gia-baixada-log.txt' $msg }

# ----------------------------------------------------------------------------
# QUAN TOCA (PURA, amb l'estat donat)
# ----------------------------------------------------------------------------
# Toca si: l'interruptor es encesa, no esta bloquejat per la contrasenya, el
# venciment de la programacio no s'ha servit amb una baixada BONA i, si l'ultima
# va fallar, ja fa una hora.
function Test-GiaBaixadaToca($est, [datetime]$ara, $settings = $null) {
    if (-not [bool]$est['auto']) { return $false }
    if ([string]$est['error_tipus'] -eq 'credencials') { return $false }
    # Bloquejada pel tallafoc: no s'hi insisteix cada hora (encara el faria
    # desconfiar mes). Un sol intent a cada venciment, per si ja ho han obert.
    if ([string]$est['error_tipus'] -eq 'bloquejat') { return [bool](Test-ProgramacioToca 'giabase' $ara $est['error_el'] $settings) }
    if (-not (Test-ProgramacioToca 'giabase' $ara $est['ok_el'] $settings)) { return $false }
    $e = [string]$est['error_el']
    if (-not [string]::IsNullOrWhiteSpace($e)) {
        try { if ($ara -lt ([datetime]::Parse($e)).AddMinutes($Script:GiaReintentMinuts)) { return $false } } catch { }
    }
    return $true
}

function Start-GiaBaixada([bool]$manual = $false) {
    $argv = @(); if ($manual) { $argv = @('-Manual') }
    return (Start-ProcesAutoUnic 'giabase' 'GiaBaixadaAuto.ps1' $argv)
}

# Corre ara? (el proces que ha llancat aquest programa).
function Test-GiaBaixadaCorrent {
    try { $p = $Script:ProcAuto['giabase']; return ($null -ne $p -and -not $p.HasExited) } catch { return $false }
}

function Invoke-GiaBaixadaSiToca {
    $est = Get-GiaBaixadaEstat
    if (-not (Test-GiaBaixadaToca $est (Get-Date))) { return $false }
    if ($null -eq (Get-GiaAcces)) { return $false }
    return (Invoke-AutoConfirmat 'giabase' { Start-GiaBaixada $false })
}

# EL GANXO D'ABANS DE LLANCAR (AvisAbansAuto.ps1): $true = aquest automatisme
# s'espera, perque la base s'esta baixant o s'ha de baixar ara mateix.
function Test-GiaBaixadaFaEsperar([string]$clau, [datetime]$ara) {
    # ...i qualsevol altre que l'usuari hagi marcat que vol la base del dia.
    if ($Script:GiaBaseClients -notcontains $clau -and -not (Get-AvisAbansAuto $clau)) { return $false }
    if (Test-GiaBaixadaCorrent) { return $true }
    try { return [bool](Test-GiaBaixadaToca (Get-GiaBaixadaEstat) $ara) -and ($null -ne (Get-GiaAcces)) } catch { return $false }
}
[void]$Script:AvisAbansNoAplica.Add('giabase')
[void]$Script:AutoAbansDeLlancar.Add({ param($clau, $ara) Test-GiaBaixadaFaEsperar $clau $ara })

# ----------------------------------------------------------------------------
# AVISAR QUAN NO VA
# ----------------------------------------------------------------------------
# Si la contrasenya no va (no es torna a provar sola) o ja ha fallat 3 vegades
# seguides, un sol avis per a cada error. PURA: torna el text o ''.
function _GiaAvisText($est) {
    $el = [string]$est['error_el']
    if ([string]::IsNullOrWhiteSpace($el) -or [string]$est['avisat'] -eq $el) { return '' }
    $n = 0; [void][int]::TryParse([string]$est['fallades'], [ref]$n)
    $t = "No s'ha pogut baixar la base del GIA.`n`n" + [string]$est['error'] + "`n`n"
    if ([string]$est['error_tipus'] -eq 'credencials') {
        return ($t + "No ho tornar" + [char]0x00E9 + " a provar sol fins que tornis a desar l'usuari i la contrasenya (clica la rajola " + [char]0x00AB + "Baixar base GIA" + [char]0x00BB + ").")
    }
    if ([string]$est['error_tipus'] -eq 'bloquejat') {
        return ($t + "Per tenir-la avui: rajola " + [char]0x00AB + "Baixar base GIA" + [char]0x00BB + ", bot" + [char]0x00F3 + " " + [char]0x00AB + "Baixar-la jo" + [char]0x00BB + ". Hi entres amb el teu navegador i el programa recull els Excels.")
    }
    if ($n -lt 3) { return '' }
    return ($t + "Ja ha fallat " + $n + " vegades seguides. Ho continuar" + [char]0x00E9 + " provant cada hora.")
}

function _GiaFaltaBaseAvui { try { $l = Find-LatestActivitatsExcel; return ($null -eq $l -or $l.Date.Date -lt (Get-Date).Date) } catch { return $true } }
function Show-GiaBaixadaAvisSiCal {
    $est = Get-GiaBaixadaEstat
    $t = _GiaAvisText $est
    if ($t -eq '') { return }
    # Bloquejada pero amb la base d'avui ja recollida: no cal molestar cada dia.
    if ([string]$est['error_tipus'] -eq 'bloquejat' -and -not (_GiaFaltaBaseAvui)) { return }
    [void](_GiaDesaEstat @{ avisat = [string]$est['error_el'] })   # abans: el rellotge no el pot repetir
    [void][System.Windows.Forms.MessageBox]::Show($t, 'Baixar base GIA', 'OK', 'Warning')
}
[void]$Script:RellotgeGanxos.Despres.Add({ Show-GiaBaixadaAvisSiCal })

# ----------------------------------------------------------------------------
# ELS FITXERS (PURES)
# ----------------------------------------------------------------------------
# El nom que tindra a la carpeta: el del GIA si ja es dels que el programa
# reconeix per a aquest tipus; si no, el de sempre amb la data d'avui.
function _GiaNomFitxer([string]$nomServidor, [string]$tipus, [datetime]$data) {
    if ($null -ne (_ExcelBaseDataDelNom $nomServidor $tipus)) { return $nomServidor }
    $ext = [System.IO.Path]::GetExtension($nomServidor).ToLowerInvariant()
    if ($ext -ne '.xlsx') { $ext = '.xls' }
    return ('Exportacio' + [string]$Script:GiaTipus[$tipus] + '_' + $data.ToString('yyyyMMdd') + $ext)
}

# Es un Excel? (el principi del fitxer). Un .xls del GIA pot ser OLE (D0 CF),
# un .xlsx (PK) o un full en HTML/XML; una pagina d'entrada no ho es. Torna ''
# si es bo o el motiu.
function _GiaMotiuFitxerDolent([byte[]]$cap, [long]$mida) {
    if ($mida -lt 1024) { return ("el fitxer baixat es massa petit (" + $mida + " bytes)") }
    if ($cap.Length -ge 4 -and $cap[0] -eq 0xD0 -and $cap[1] -eq 0xCF -and $cap[2] -eq 0x11 -and $cap[3] -eq 0xE0) { return '' }
    if ($cap.Length -ge 2 -and $cap[0] -eq 0x50 -and $cap[1] -eq 0x4B) { return '' }
    $t = ([System.Text.Encoding]::UTF8.GetString($cap)).ToLowerInvariant()
    if ($t.Contains('type="password"') -or $t.Contains("type='password'") -or $t.Contains('login.asp')) { return "el GIA ha tornat una pagina d'entrada en lloc de l'Excel" }
    if ($t.TrimStart().StartsWith('<')) { return '' }
    return "el fitxer baixat no sembla un Excel"
}

# Els que sobren d'un tipus a la carpeta local (els mes vells, mes enlla dels
# $quedar ultims). Nomes els noms que el programa reconeix com a base.
function _GiaSobrants([string]$dir, [string]$tipus, [int]$quedar) {
    $l = @(Get-ChildItem -LiteralPath $dir -File -ErrorAction SilentlyContinue | ForEach-Object {
        $d = _ExcelBaseDataDelNom $_.Name $tipus
        if ($null -ne $d) { [pscustomobject]@{ File = $_; Date = $d } }
    } | Sort-Object -Property @{ Expression = { $_.Date }; Descending = $true }, @{ Expression = { $_.File.LastWriteTime }; Descending = $true })
    if ($l.Count -le $quedar) { return @() }
    return @($l[$quedar..($l.Count - 1)] | ForEach-Object { $_.File })
}

# El dilluns de la setmana d'una data (PURA): la setmana va de dilluns a
# diumenge. No es [Globalization.ISOWeek], que el .NET del PowerShell 5.1 no te.
function _GiaDillunsDe([datetime]$d) { return $d.Date.AddDays(-((([int]$d.DayOfWeek) + 6) % 7)) }

# LA COPIA SETMANAL: si la setmana del fitxer (per la data del NOM) encara no
# te copia del seu tipus a $dir, l'hi copia, i despres en deixa $quedar. Torna
# la ruta de la copia o '' si aquella setmana ja en tenia.
function _GiaCopiaSetmanal([string]$fitxer, [string]$dir, [string]$tipus, [int]$quedar) {
    $nom = Split-Path -Leaf $fitxer
    $d = _ExcelBaseDataDelNom $nom $tipus
    if ($null -eq $d -or [string]::IsNullOrWhiteSpace($dir)) { return '' }
    $setmana = _GiaDillunsDe $d
    if (Test-Path -LiteralPath $dir) {
        foreach ($f in @(Get-ChildItem -LiteralPath $dir -File -ErrorAction SilentlyContinue)) {
            $df = _ExcelBaseDataDelNom $f.Name $tipus
            if ($null -ne $df -and (_GiaDillunsDe $df) -eq $setmana) { return '' }
        }
    } else { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $dest = [string](Join-Path $dir $nom)
    Copy-Item -LiteralPath $fitxer -Destination $dest -Force -ErrorAction Stop
    foreach ($v in @(_GiaSobrants $dir $tipus $quedar)) { try { Remove-Item -LiteralPath $v.FullName -Force } catch { } }
    return $dest
}

# L'error amb el seu tipus (el que decideix si es torna a provar).
function _GiaError([string]$tipus, [string]$msg) {
    $e = New-Object System.Exception($msg)
    $e.Data['GiaTipus'] = $tipus
    return $e
}
function _GiaTipusDe($ex) {
    $x = $ex
    while ($null -ne $x) { try { if ($x.Data['GiaTipus']) { return [string]$x.Data['GiaTipus'] } } catch { }; $x = $x.InnerException }
    return 'pagina'
}

# Les paraules que diu una pagina d'entrada quan l'usuari o la contrasenya no
# van. PURA: torna la frase que les porta o ''.
function _GiaFraseCredencials([string]$text) {
    foreach ($l in @(([string]$text) -split "`r?`n")) {
        $n = _NormalitzaText $l
        foreach ($p in @('incorrect', 'erroni', 'erronia', 'no valid', 'no es valid', 'bloquejat', 'caducat', 'caducada', 'denegat')) {
            if ($n.Contains((_NormalitzaText $p))) { return $l.Trim() }
        }
    }
    return ''
}

# ----------------------------------------------------------------------------
# LA BAIXADA
# ----------------------------------------------------------------------------
function _GiaEsperaFitxer([string]$dir, $abans, [int]$segons) {
    $fi = (Get-Date).AddSeconds($segons)
    $mida = -1
    while ((Get-Date) -lt $fi) {
        Start-Sleep -Milliseconds 700
        $nous = @(Get-ChildItem -LiteralPath $dir -File -ErrorAction SilentlyContinue | Where-Object {
            $abans -notcontains $_.Name -and $_.Name -notmatch '\.(crdownload|tmp|partial)$' })
        if ($nous.Count -eq 0) { continue }
        $f = $nous[0]
        $f.Refresh()
        if ($f.Length -gt 0 -and $f.Length -eq $mida) { return $f }
        $mida = $f.Length
    }
    return $null
}

# Exporta UN tipus des del GIA ja obert. Torna el FileInfo baixat (a $baixades).
function _GiaExportaTipus($s, [string]$tipus, [string]$baixades, [scriptblock]$fase) {
    $nom = [string]$Script:GiaTipus[$tipus]
    & $fase ($nom.ToLowerInvariant())
    Invoke-ClicTextDevTools $s $nom 60
    $titol = $nom + ': Llistat'
    if (-not (Wait-TextDevTools $s $titol 30 'comenca')) {
        # Si el menu nomes s'ha desplegat, l'opcio del llistat.
        if (Find-TextDevTools $s 'Llistat') { Invoke-ClicTextDevTools $s 'Llistat' 5 }
        if (-not (Wait-TextDevTools $s $titol 60 'comenca')) { throw (_GiaError 'pagina' ("No s'obre " + [char]0x00AB + $titol + [char]0x00BB + " al GIA.")) }
    }
    $abans = @(Get-ChildItem -LiteralPath $baixades -File -ErrorAction SilentlyContinue | ForEach-Object { $_.Name })
    Invoke-ClicTextDevTools $s 'Exportar XLS' 60
    Invoke-ClicTextDevTools $s 'Exportar' 60
    # L'usuari: "entre que es clica Exportar fins que surt Descarregar passen uns
    # segons (menys de 30 segur)". Amb marge.
    if (-not (Wait-TextDevTools $s 'Descarregar' 300)) { throw (_GiaError 'web' ("El GIA no ha preparat l'Excel d'" + $nom + " a temps.")) }
    Invoke-ClicTextDevTools $s 'Descarregar' 10
    $f = _GiaEsperaFitxer $baixades $abans 300
    if ($null -eq $f) { throw (_GiaError 'web' ("No ha arribat l'Excel d'" + $nom + ".")) }
    # Tanca el dialeg (si no, el menu de sota no es pot clicar).
    try { if (Wait-TextDevTools $s 'Tornar' 5) { Invoke-ClicTextDevTools $s 'Tornar' 5 } } catch { }
    return $f
}

# Comprova els Excels baixats ($fets: @{ Tipus; File }) i els MOU a la carpeta
# local, amb la poda i la copia setmanal. La fan servir la baixada i el recull.
# Llanca si algun no es bo (abans de moure'n cap). Torna les rutes. Array PLA.
function _GiaDesaBaixats($fets, [string]$desti, [string]$copies, [scriptblock]$fase, $r) {
    foreach ($x in $fets) {
        $cap = New-Object byte[] 4096
        $fs = [System.IO.File]::OpenRead($x.File.FullName)
        try { $n = $fs.Read($cap, 0, $cap.Length) } finally { $fs.Dispose() }
        $motiu = _GiaMotiuFitxerDolent ([byte[]]($cap[0..([math]::Max(0, $n - 1))])) $x.File.Length
        if ($motiu -ne '') { throw (_GiaError 'web' ($x.Tipus + ': ' + $motiu + '.')) }
    }
    & $fase 'desant'
    if (-not (Test-Path -LiteralPath $desti)) { New-Item -ItemType Directory -Path $desti -Force | Out-Null }
    $avui = Get-Date
    $desats = New-Object System.Collections.ArrayList
    foreach ($x in $fets) {
        $nom = _GiaNomFitxer $x.File.Name $x.Tipus $avui
        $dest = Join-Path $desti $nom
        # El del mateix dia, fora primer: el Move-Item del 5.1 no sempre
        # trepitja un fitxer que ja hi es.
        try {
            if (Test-Path -LiteralPath $dest) { Remove-Item -LiteralPath $dest -Force -ErrorAction Stop }
            Move-Item -LiteralPath $x.File.FullName -Destination $dest -ErrorAction Stop
        }
        catch { throw (_GiaError 'disc' ("No s'ha pogut desar " + $nom + " (potser est" + [char]0x00E0 + " obert a l'Excel): " + [string]$_.Exception.Message)) }
        [void]$desats.Add([string]$dest)
        foreach ($v in @(_GiaSobrants $desti $x.Tipus $Script:GiaQuedar)) { try { Remove-Item -LiteralPath $v.FullName -Force } catch { } }
        if (-not [string]::IsNullOrWhiteSpace($copies)) {
            try {
                $c = _GiaCopiaSetmanal $dest $copies $x.Tipus $Script:GiaCopiesQuedar
                if ($c -ne '') { [void]$r.Copies.Add($c) }
            } catch { [void]$r.Avisos.Add(("No s'ha pogut fer la copia setmanal de " + $nom + ': ' + [string]$_.Exception.Message)) }
        }
    }
    return @($desats.ToArray())
}

# EL BLOQUEIG DEL TALLAFOC (desembre 2026). La Diputacio te davant un tallafoc
# d'aplicacions que respon "Web Page Blocked! ... Attack ID: 20000051" al
# navegador governat per un programa (20000051 = "Known Bots Detection" a la
# documentacio del FortiWeb) i deixa passar el Chrome de l'usuari. NO ES
# DISFRESSA el navegador perque no ho noti: es un control de seguretat seu i, si
# s'ha d'obrir, ho han d'obrir ells. Torna el missatge o '' si no ho es. PURA.
function _GiaTextBloqueig([string]$text) {
    if ($text -notmatch '(?i)web\s*page\s*blocked') { return '' }
    $id = ''
    if ($text -match '(?i)attack\s*id\s*:?\s*(\d+)') { $id = ' (codi ' + $Matches[1] + ')' }
    return ("El tallafoc de la Diputaci" + [char]0x00F3 + " bloqueja el navegador autom" + [char]0x00E0 + "tic del programa" + $id + ". La web funciona i la contrasenya no hi t" + [char]0x00E9 + " res a veure: al teu navegador s" + [char]0x00ED + " que hi pots entrar.")
}

# Que ensenya la pagina oberta, en una frase: el titol, l'adreca (sense els
# parametres) i el principi del text.
function _GiaQueEsVeu($s) {
    $t = [string](_DtJsTolerant $s "[document.title,location.hostname+location.pathname,(document.body?document.body.innerText:'').replace(/\s+/g,' ').trim().slice(0,200)].join('\n')")
    if ([string]::IsNullOrWhiteSpace($t)) { return "La p" + [char]0x00E0 + "gina surt en blanc." }
    $l = @($t -split "`n")
    $tx = if ([string]$l[2]) { [char]0x00AB + [string]$l[2] + [char]0x00BB } else { 'cap text' }
    return ("Hi ha: " + $tx + " (" + ((@([string]$l[0], [string]$l[1]) | Where-Object { $_ }) -join ', ') + ").")
}

# TOTA LA BAIXADA. $acces: @{ Usuari; Contrasenya }. $desti: la carpeta local de
# la base. $fase: { param($text) } per dir que fa. Torna @{ Ok; Fitxers; Error;
# Tipus }. No llanca.
function Invoke-GiaBaixada($acces, [string]$desti, [scriptblock]$fase = $null, [string]$urlEntrada = '', [string]$copies = '') {
    if ($null -eq $fase) { $fase = { param($t) } }
    if ($urlEntrada -eq '') { $urlEntrada = $Script:GiaUrlEntrada }
    $r = @{ Ok = $false; Fitxers = @(); Error = ''; Tipus = ''; Captura = ''; Copies = (New-Object System.Collections.ArrayList); Avisos = (New-Object System.Collections.ArrayList) }
    $id = [guid]::NewGuid().ToString('N')
    $perfil = Join-Path ([System.IO.Path]::GetTempPath()) ($Script:GiaPerfilMarca + $id)
    $baixades = Join-Path ([System.IO.Path]::GetTempPath()) ('informes-gia-baixades-' + $id)
    $s = $null
    try {
        if ($null -eq $acces) { throw (_GiaError 'credencials' "No hi ha cap usuari ni contrasenya del GIA desats.") }
        if ([string]::IsNullOrWhiteSpace($desti)) { throw (_GiaError 'disc' "No se sap on desar la base (la carpeta local).") }
        & $fase 'entrant'
        try { $s = Start-NavegadorDevTools $perfil $baixades } catch { throw (_GiaError 'navegador' ([string]$_.Exception.Message)) }

        # 1. L'entrada de la Diputacio.
        try { Open-UrlDevTools $s $urlEntrada 90 } catch { throw (_GiaError 'web' ("La web de la Diputaci" + [char]0x00F3 + " no respon (" + [string]$_.Exception.Message + ").")) }
        # ELS CAMPS S'ESPEREN (desembre 2026): es miraven un sol cop, just en
        # carregar, i una pagina que redirigeix o que els pinta amb codi donava
        # "la web esta caiguda" cada hora. Tambe dins d'un marc, i es torna a
        # obrir a mig cami. NOMES en una pagina de la mateixa web (o de la
        # Diputacio): si ens porten a un altre lloc, la contrasenya no s'hi posa.
        $amfitrio = ([uri]$urlEntrada).Host
        $js = "(function(u,p,h){var l=location.hostname;if(l!==h&&!/(^|\\.)diba\\.cat$/.test(l))return false;" +
              "var ds=[document];(function f(w){for(var i=0;i<w.frames.length;i++){try{var d=w.frames[i].document;if(d){ds.push(d);f(w.frames[i]);}}catch(x){}}})(window);" +
              "for(var k=0;k<ds.length;k++){var q=ds[k];var b=q.querySelector('input[name=pwd]')||q.querySelector('input[type=password]');var a=q.querySelector('input[name=uid]')||q.querySelector('input[type=text]')||q.querySelector('input[type=email]');" +
              "if(!a||!b)continue;a.focus();a.value=u;a.dispatchEvent(new Event('input',{bubbles:true}));a.dispatchEvent(new Event('change',{bubbles:true}));" +
              "b.focus();b.value=p;b.dispatchEvent(new Event('input',{bubbles:true}));b.dispatchEvent(new Event('change',{bubbles:true}));return true;}return false;})(" +
              (ConvertTo-Json ([string]$acces.Usuari) -Compress) + ',' + (ConvertTo-Json ([string]$acces.Contrasenya) -Compress) + ',' + (ConvertTo-Json $amfitrio -Compress) + ')'
        $posat = $false
        foreach ($volta in 1, 2) {
            $fi = (Get-Date).AddSeconds($Script:GiaEsperaEntrada)
            while (-not $posat -and (Get-Date) -lt $fi) { $posat = [bool](_DtJsTolerant $s $js); if (-not $posat) { Start-Sleep -Milliseconds 500 } }
            if ($posat) { break }
            if ($volta -eq 1) { try { Open-UrlDevTools $s $urlEntrada 60 } catch { } }
        }
        if (-not $posat) {
            # ES DIU QUE HI HA, i no "potser esta caiguda": amb la web oberta al
            # navegador de l'usuari, aquell missatge no ajudava gens.
            throw (_GiaError 'web' ("A la p" + [char]0x00E0 + "gina d'entrada de la Diputaci" + [char]0x00F3 + " no hi trobo on posar l'usuari i la contrasenya. " + (_GiaQueEsVeu $s)))
        }
        $js = $null
        Invoke-ClicTextDevTools $s ('Inicia la sessi' + [char]0x00F3) 20
        if (-not (Wait-TextDevTools $s 'GIA - Gestor' 60 'comenca')) {
            $ambClau = [bool](_DtJsTolerant $s "!!document.querySelector('input[type=password]')")
            $text = [string](_DtJsTolerant $s 'document.body ? document.body.innerText : ""')
            $frase = _GiaFraseCredencials $text
            if ($ambClau -or $frase -ne '') {
                $m = "No ha pogut entrar: potser l'usuari o la contrasenya no s" + [char]0x00F3 + "n bons"
                if ($frase -ne '') { $m += (' (la web diu: ' + [char]0x00AB + $frase + [char]0x00BB + ')') }
                throw (_GiaError 'credencials' ($m + '.'))
            }
            throw (_GiaError 'web' ("Despr" + [char]0x00E9 + "s d'entrar no surt el GIA al men" + [char]0x00FA + "."))
        }

        # 2. Del menu de la Diputacio al GIA.
        Invoke-ClicTextDevTools $s 'GIA - Gestor' 30 'comenca'
        Invoke-ClicTextDevTools $s 'GIA' 60
        if (-not (Wait-TextDevTools $s 'Establiments' 90)) { throw (_GiaError 'web' "El GIA no s'ha obert.") }

        # 3. Els dos Excels.
        $fets = New-Object System.Collections.ArrayList
        foreach ($tipus in @($Script:GiaTipus.Keys)) {
            $f = _GiaExportaTipus $s $tipus $baixades $fase
            [void]$fets.Add(@{ Tipus = $tipus; File = $f })
        }
        try { if (Find-TextDevTools $s 'Desconnectar') { Invoke-ClicTextDevTools $s 'Desconnectar' 3 } } catch { }

        # 4. A la carpeta local, amb el nom de sempre; primer es comproven tots.
        $r.Fitxers = @(_GiaDesaBaixats $fets $desti $copies $fase $r)
        $r.Ok = $true
    } catch {
        $r.Error = [string]$_.Exception.Message
        $r.Tipus = _GiaTipusDe $_.Exception
        # El tallafoc pot barrar qualsevol pas: es mira aqui, sigui quin sigui l'error.
        if ($null -ne $s) {
            $bl = _GiaTextBloqueig ([string](_DtJsTolerant $s 'document.title + " " + (document.body ? document.body.innerText : "")'))
            if ($bl -ne '') { $r.Error = $bl; $r.Tipus = 'bloquejat' }
        }
        # La foto del que es veia, per saber que ha canviat (la contrasenya hi
        # surt amb punts). La desa Invoke-GiaBaixadaPassada, nomes en local.
        try { if ($null -ne $s) { $r.Captura = [string](Invoke-DevTools $s 'Page.captureScreenshot' @{ format = 'png' } $s.Pagina 20).data } } catch { }
    } finally {
        $acces = $null
        Stop-NavegadorDevTools $s
        try { if (Test-Path -LiteralPath $baixades) { Remove-Item -LiteralPath $baixades -Recurse -Force } } catch { }
    }
    return $r
}

# ----------------------------------------------------------------------------
# EL RECULL: L'USUARI LA BAIXA I EL PROGRAMA LA RECULL (desembre 2026)
# ----------------------------------------------------------------------------
# Quan el tallafoc no deixa passar el navegador automatic. El boto "Baixar-la
# jo" obre la web al navegador de l'usuari i engega aixo en segon pla: s'esperen
# els dos Excels a Baixades i, tal com arriben, se'n fa una COPIA a la carpeta
# local (els de Baixades son de l'usuari: no es toquen).
$Script:GiaRecullMinuts = 45

# La carpeta Baixades de debo (es pot haver mogut a una altra unitat).
function Get-GiaCarpetaBaixades {
    try {
        $k = Get-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders' -ErrorAction Stop
        $p = [Environment]::ExpandEnvironmentVariables([string]$k.'{374DE290-123F-4565-9164-39C4925E467B}')
        if (-not [string]::IsNullOrWhiteSpace($p) -and (Test-Path -LiteralPath $p)) { return $p }
    } catch { }
    return [string](Join-Path ([Environment]::GetFolderPath('UserProfile')) 'Downloads')
}

# L'Excel d'un tipus que s'ha de recollir de $dir, o $null: el mes nou amb la
# data D'AVUI al nom. Si a $desti ja n'hi ha un d'avui, nomes val un de baixat
# despres de $des (si no, es tornaria a agafar el del mati).
function _GiaPerRecollir([string]$dir, [string]$desti, [string]$tipus, [datetime]$des) {
    $avui = $des.Date
    $deLaCarpeta = { param($d) @(Get-ChildItem -LiteralPath $d -File -ErrorAction SilentlyContinue | Where-Object { $x = _ExcelBaseDataDelNom $_.Name $tipus; $null -ne $x -and $x -ge $avui }) }
    $jaHiEs = @(& $deLaCarpeta $desti).Count -gt 0
    $l = @(& $deLaCarpeta $dir | Where-Object { $_.Length -gt 0 -and (-not $jaHiEs -or $_.LastWriteTime -ge $des) } | Sort-Object LastWriteTime -Descending)
    if ($l.Count -eq 0) { return $null }
    return $l[0]
}

# Torna el mateix que Invoke-GiaBaixada. $pausaMs: per a les proves.
function Invoke-GiaRecull([string]$dir, [string]$desti, [scriptblock]$fase, [string]$copies = '', [int]$segons = 0, [int]$pausaMs = 2000) {
    $r = @{ Ok = $false; Fitxers = @(); Error = ''; Tipus = ''; Captura = ''; Copies = (New-Object System.Collections.ArrayList); Avisos = (New-Object System.Collections.ArrayList) }
    if ($segons -le 0) { $segons = $Script:GiaRecullMinuts * 60 }
    $des = Get-Date
    $falten = New-Object System.Collections.ArrayList
    foreach ($t in $Script:GiaTipus.Keys) { [void]$falten.Add([string]$t) }
    $mides = @{}; $dolents = @{}
    $tmp = Join-Path ([System.IO.Path]::GetTempPath()) ('informes-gia-recull-' + [guid]::NewGuid().ToString('N'))
    try {
        New-Item -ItemType Directory -Path $tmp -Force | Out-Null
        while ($falten.Count -gt 0 -and (Get-Date) -lt $des.AddSeconds($segons)) {
            & $fase ('esperant ' + ((@($falten) | ForEach-Object { ([string]$Script:GiaTipus[$_]).ToLowerInvariant() }) -join ' i '))
            foreach ($t in @($falten)) {
                $f = _GiaPerRecollir $dir $desti $t $des
                if ($null -eq $f) { continue }
                $clau = $f.FullName + '|' + $f.Length + '|' + $f.LastWriteTime.Ticks
                if ($dolents.ContainsKey($clau)) { continue }
                # Dues mirades iguals: ja no s'esta escrivint.
                if ($mides[$t] -ne $clau) { $mides[$t] = $clau; continue }
                # Sense el ' (1)' que hi posa el navegador si es baixa dues vegades.
                $cp = Join-Path $tmp ($f.Name -replace '\s*\(\d+\)(\.[^.]+)$', '$1')
                try {
                    Copy-Item -LiteralPath $f.FullName -Destination $cp -Force -ErrorAction Stop
                    $r.Fitxers += @(_GiaDesaBaixats @(@{ Tipus = $t; File = (Get-Item -LiteralPath $cp) }) $desti $copies $fase $r)
                    [void]$falten.Remove($t)
                } catch { $dolents[$clau] = $true; $r.Error = [string]$_.Exception.Message; $r.Tipus = _GiaTipusDe $_.Exception }
            }
            if ($falten.Count -gt 0) { Start-Sleep -Milliseconds $pausaMs }
        }
    } catch { $r.Error = [string]$_.Exception.Message }
    finally { try { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction Stop } catch { } }
    if ($falten.Count -eq 0) { $r.Ok = $true; $r.Error = ''; $r.Tipus = ''; return $r }
    $noms = (@($falten) | ForEach-Object { [string]$Script:GiaTipus[$_] }) -join ' i '
    $r.Error = ("No ha arribat l'Excel d'avui de " + $noms + " a " + $dir + "." + $(if ($r.Error -ne '') { ' (' + $r.Error + ')' } else { '' }))
    $r.Tipus = 'bloquejat'   # no ha de fer tornar a provar l'automatic cada hora
    return $r
}

function Start-GiaRecull { return (Start-ProcesAutoUnic 'giabase' 'GiaBaixadaAuto.ps1' @('-Recull')) }

# "BAIXAR-LA JO" (la rajola i l'avis de la base del dia): el recull en segon pla
# i la web al navegador de l'usuari. Si ja s'espera, nomes torna a obrir la web.
function Open-GiaBaixarJo {
    if (-not (Test-GiaBaixadaCorrent)) { [void](Start-GiaRecull) }
    [void](Open-PerUsuari $Script:GiaUrlEntrada)
}
$Script:AvisAbansBaixar = { Open-GiaBaixarJo }

# ----------------------------------------------------------------------------
# LA PASSADA (la fa GiaBaixadaAuto.ps1, en segon pla, tant l'automatica com la
# del boto "Baixar ara"): un sol cami, aixi el que es prova a ma es el que fa sol.
# ----------------------------------------------------------------------------
# Torna el resultat d'Invoke-GiaBaixada (o @{ Ok = $false; Error = 'ocupat' }).
# $recull: no baixa res, espera els que baixi l'usuari (Invoke-GiaRecull).
function Invoke-GiaBaixadaPassada([bool]$manual, [bool]$recull = $false) {
    $caixa = @{ R = $null }
    $lliure = Invoke-AmbMutexUnic $Script:GiaMutexNom {
        $ini = @{ fase = 'entrant' }
        if (-not $manual) { $ini['auto_el'] = (Get-Date).ToString('o') }
        [void](_GiaDesaEstat $ini)
        $copies = ''; try { $copies = Get-LocalSubdir $RepoRoot 'CopiesBase' } catch { }
        if ($recull) { $caixa.R = Invoke-GiaRecull (Get-GiaCarpetaBaixades) $LocalActivitatsDir { param($t) [void](_GiaDesaEstat @{ fase = [string]$t }) } $copies; return }
        $caixa.R = Invoke-GiaBaixada (Get-GiaAcces) $LocalActivitatsDir { param($t) [void](_GiaDesaEstat @{ fase = [string]$t }) } '' $copies
    }
    if (-not $lliure) { _GiaLog 'Ja se n''esta fent una, no es fa res.'; return @{ Ok = $false; Error = 'ocupat' } }
    $r = $caixa.R
    $qui = if ($recull) { 'Recollida de Baixades' } elseif ($manual) { 'A ma' } else { 'Automatica' }
    if ([bool]$r.Ok) {
        [void](_GiaDesaEstat @{ fase = ''; ok_el = (Get-Date).ToString('o'); mode = $(if ($manual) { 'manual' } else { 'auto' }); error = ''; error_tipus = ''; error_el = ''; fallades = '0' })
        _GiaLog ($qui + ': ' + ((@($r.Fitxers) | ForEach-Object { Split-Path -Leaf $_ }) -join ', '))
        foreach ($c in @($r.Copies)) { _GiaLog ('  Copia setmanal: ' + (Split-Path -Leaf $c)) }
        foreach ($a in @($r.Avisos)) { _GiaLog ('  ' + $a) }
        # El mobil llegeix les activitats del Drive: si la base es mes nova, s'hi
        # puja. Fins al desembre de 2026 tambe ho feia Actualitzar.bat; ara
        # nomes aqui (la base nomes canvia aqui).
        $c = Invoke-ScriptAmagat (Join-Path 'mobil' 'ExportaDades.ps1') @('-Activitats') 15
        if ($c -ne 0) { _GiaLog ("La pujada de les activitats al Drive per al mobil no ha anat be (codi " + $c + ').') }
        # I el que es publica (Publicacio.ps1): el mapa public de precintades
        # amb la base nova, i les dades dels catalegs per al mobil. Un cop al
        # dia, doncs, encara que el programa no s'actualitzi mai mes. En un
        # proces a part: el Seguiment i l'Excel Errors esperen que acabi AQUEST
        # (Test-GiaBaixadaCorrent), i el mapa no els cal.
        if (-not (Start-Publicacio 'tot')) { _GiaLog "No s'ha pogut engegar la publicacio (mapa de precintades i dades del mobil)." }
        return $r
    }
    $est = Get-GiaBaixadaEstat
    $n = 0; [void][int]::TryParse([string]$est['fallades'], [ref]$n)
    [void](_GiaDesaEstat @{ fase = ''; error = [string]$r.Error; error_tipus = [string]$r.Tipus; error_el = (Get-Date).ToString('o'); fallades = [string]($n + 1) })
    _GiaLog ($qui + ', ERROR (' + [string]$r.Tipus + '): ' + ([string]$r.Error -replace "`r?`n", ' '))
    if ([string]$r.Captura -ne '') {
        try {
            [System.IO.File]::WriteAllBytes((Get-GiaCapturaPath), [Convert]::FromBase64String([string]$r.Captura))
            _GiaLog '  Que es veia: gia-baixada-error.png'
        } catch { }
    }
    return $r
}

# ----------------------------------------------------------------------------
# EL REGISTRE (interruptor A/M, programacio)
# ----------------------------------------------------------------------------
# Per defecte cada dia a les 12:30, abans de l'hora dels altres (13:00): aixi el
# Seguiment i l'Excel Errors ja la troben d'avui.
Register-ProgramacioAuto 'giabase' 'Baixar base GIA' 1 'dies' 1 '12:30'
$Script:ModesAuto['giabase'] = @{
    Titol     = 'Baixar base GIA'
    Actiu     = { $e = Get-GiaBaixadaEstat; [bool]$e['auto'] }
    DesaActiu = { param($on) _GiaDesaEstat @{ auto = [bool]$on } }
    UltimMode = { $e = Get-GiaBaixadaEstat; [string]$e['mode'] }
    SiToca    = { Invoke-GiaBaixadaSiToca }
    Requisit  = {
        if (-not [string]::IsNullOrWhiteSpace((Get-GiaAccesUsuari))) { return '' }
        return ("Per baixar la base sola cal l'usuari i la contrasenya del GIA.`n`nClica la rajola " + [char]0x00AB + "Baixar base GIA" + [char]0x00BB + " i desa'ls.")
    }
    TipA      = { Get-AutoTipText "la base del GIA (Activitats i Establiments) es baixa sola" 'giabase' }
    TipM      = ("Mode MANUAL: nom" + [char]0x00E9 + "s es baixa quan cliques la rajola. Clica per posar-ho en autom" + [char]0x00E0 + "tic.")
}
