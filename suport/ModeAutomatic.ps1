#requires -Version 5.1
<#
.SYNOPSIS
  El que tenen en comu les eines que es poden fer SOLES (interruptor A/M del
  menu): "Copiar informes" i "Actualitzar base".

.DESCRIPTION
  Fins a l'octubre de 2026 nomes "Copiar informes" tenia mode automatic i tot
  aixo vivia a CopiaInformes.ps1, escrit per a ella. Quan "Actualitzar base" en
  va voler un (l'usuari: "sera tan important per fer el Planol activitats"),
  copiar-ho era la manera segura que les dues versions divergissin.

  Aqui hi ha nomes el que es IGUAL; cada eina posa la seva hora, el seu fitxer
  d'estat i la seva feina:
    _AutoVenciment / _AutoToca   quan toca (una sola pregunta: "des de l'ultim
                                 venciment, s'ha fet cap passada?")
    Read-EstatAuto / Save-EstatAuto  l'estat en JSON (NOMES les claus que es
                                 donen, damunt del que ja hi ha)
    Write-AutoLog                el registre (un mode que no ensenya res nomes
                                 es pot seguir aixi)
    Start-ProcesAutoUnic         llanca la passada EN SEGON PLA, una a la vegada
    Invoke-AmbMutexUnic          dins del proces: si ja n'hi ha una en marxa,
                                 no fa res (no espera)

  I EL REGISTRE ($Script:ModesAuto): cada eina amb interruptor s'hi apunta en
  carregar-se, i el menu nomes el recorre (no sap res de cap eina).

  NOMES DEFINEIX FUNCIONS (i el registre, buit).
#>

# Per a cada accio del menu (la clau), un hashtable amb:
#   Titol      per als avisos
#   Actiu      { } -> [bool]: l'interruptor
#   DesaActiu  { param($on) }
#   UltimMode  { } -> 'auto' | 'manual' | '': qui va fer l'ultima passada (el
#              menu pinta la data en verd si va ser l'automatic)
#   SiToca     { }: si l'interruptor esta ences i toca, llanca la passada
#   Requisit   { } -> '' si es pot engegar; si no, el text de l'avis
#   TipA, TipM l'ajuda de l'interruptor en automatic i en manual
# Els scriptblocks NO son closures: criden funcions, i un $Script: dins d'una
# closure no es el de l'script (vegeu CLAUDE.md).
$Script:ModesAuto = [ordered]@{}

# ELS GANXOS DEL RELLOTGE (Invoke-RellotgeAutomatismes, Safata.ps1): el que s'ha
# de fer ABANS de recorrer els SiToca (si un torna $false, aquesta volta no es fa
# res) i DESPRES. Com $Script:ModesAuto, el rellotge els recorre sense saber-ne
# res: l'avis abans d'un automatisme (AvisAbansAuto.ps1) porta una finestra, i
# si el rellotge la cridés directament, Safata dependria de les pantalles.
$Script:RellotgeGanxos = @{ Abans = (New-Object System.Collections.ArrayList); Despres = (New-Object System.Collections.ArrayList) }

# L'HORA DE TOTS ELS MODES AUTOMATICS, en un sol lloc (octubre 2026, l'usuari:
# "a les 13.00, a totes les eines que es llancen automaticament"). La fan servir
# Copiar informes, Actualitzar base i la tasca del Windows dels Recordatoris.
# Abans cada una tenia la seva (14:30, 14:00, 09:00).
#
# LA REGLA ES LA MATEIXA PER A TOTES: es fa a aquesta hora i, si l'ULTIMA
# VEGADA QUE TOCAVA no es va poder fer (el programa tancat, el PC apagat), es
# fa tan aviat com es pot: en obrir el programa (Copiar informes, Actualitzar
# base) o en engegar el PC (la tasca dels recordatoris, StartWhenAvailable).
$Script:AutoHora  = 13
$Script:AutoMinut = 0

function Get-AutoHoraText { return ('{0:00}:{1:00}' -f [int]$Script:AutoHora, [int]$Script:AutoMinut) }

# ----------------------------------------------------------------------------
# LA PROGRAMACIO DE CADA AUTOMATISME (octubre 2026, l'usuari: "aquests
# automatismes, com son ja uns quants, haurien de ser configurables des de la
# configuracio", i el Planol activitats "un cop a la setmana")
# ----------------------------------------------------------------------------
# Cada automatisme s'hi apunta en carregar-se amb la seva programacio PER
# DEFECTE; la pantalla de Configuracio en desa una de propia per a aquest PC
# (settings.json, clau "Automatismes") i es llegeix EN VIU (cada minut, el menu):
# canviar-la no demana reiniciar.
#
# "CADA N UNITATS" (desembre 2026, l'usuari: "que es pugui triar Cada X Y on
# X es un camp lliure i Y hores, dies o setmanes"; per exemple, Copiar informes
# cada poques hores). Abans hi havia tres frequencies tancades: cada dia, cada
# setmana i cada dues setmanes. Ara:
#   Cada    1..$Script:AutoCadaMax
#   Unitat  'hores' | 'dies' | 'setmanes'
#   Dia     1 dilluns ... 7 diumenge (nomes 'setmanes')
#   Hora    'HH:mm': l'hora del dia ('dies', 'setmanes') o des de quan es
#           compten les hores ('hores'). PER HORES ES REINICIA CADA DIA a l'hora
#           triada (l'usuari: "si les hores multiplicades sumen mes o menys de
#           24 hores, es reinicia a l'hora triada"): cada 5 hores des de les 13
#           = 13, 18, 23, 4, 9 i l'endema altra vegada a les 13.
# QUINS dies o setmanes toquen quan N > 1 es compta des d'una data fixa
# ($Script:AutoAncoraQuinzena) i no "des de l'ultima vegada": si un dia es fa
# tard, la seguent no es mou. Cada 1 dia i cada 1 setmana donen exactament el
# que donaven "cada dia" i "cada setmana".
#
# Els settings.json d'abans porten Freq ('dia' | 'setmana' | 'quinzena'): es
# segueixen llegint (_ProgramacioNormal els tradueix) i es reescriuen en la
# forma nova el primer cop que es desa la Configuracio.
#
# La regla de sempre no canvia: si l'ULTIMA VEGADA QUE TOCAVA no es va fer, es
# fa tan aviat com es pot.
$Script:ProgramacionsAuto = [ordered]@{}
$Script:DiesSetmana = @('', 'dilluns', 'dimarts', 'dimecres', 'dijous', 'divendres', 'dissabte', 'diumenge')
# Les unitats, en l'ordre del desplegable de Configuracio.
$Script:UnitatsAuto = @('hores', 'dies', 'setmanes')
$Script:AutoCadaMax = 99
# Les frequencies d'abans (els settings.json que ja hi ha): Cada i Unitat.
$Script:FreqsAntigues = @{ 'dia' = @(1, 'dies'); 'setmana' = @(1, 'setmanes'); 'quinzena' = @(2, 'setmanes') }
# La data des de la qual es compten els "cada N" (un dilluns: el 12/10/2026, el
# primer Seguiment cada dues setmanes).
$Script:AutoAncoraQuinzena = New-Object datetime(2026, 10, 12)

# L'index de la unitat al desplegable i de tornada. PURES.
function _UnitatIndex([string]$unitat) { return [math]::Max(0, [array]::IndexOf($Script:UnitatsAuto, $unitat)) }
function _UnitatDeIndex([int]$i) { if ($i -lt 0 -or $i -ge $Script:UnitatsAuto.Count) { return 'dies' }; return [string]$Script:UnitatsAuto[$i] }

function Register-ProgramacioAuto([string]$clau, [string]$titol, [int]$cada = 1, [string]$unitat = 'dies', [int]$dia = 1, [string]$hora = '') {
    if ($hora -eq '') { $hora = Get-AutoHoraText }
    $Script:ProgramacionsAuto[$clau] = [pscustomobject]@{ Clau = $clau; Titol = $titol; Cada = $cada; Unitat = $unitat; Dia = $dia; Hora = $hora }
}

# Una programacio (la nova o la d'abans, d'un hashtable o d'un JSON) en la forma
# de treball { Cada; Unitat; Dia; Hora 'HH:mm' }, o $null si no es valida (el
# que ve de settings.json es d'un fitxer que es pot tocar a ma). PURA.
function _ProgramacioNormal($p) {
    if ($null -eq $p) { return $null }
    $unitat = ''; $cada = 0
    try {
        if (-not [string]::IsNullOrWhiteSpace([string]$p.Unitat)) {
            $unitat = [string]$p.Unitat
            if (-not [int]::TryParse([string]$p.Cada, [ref]$cada)) { return $null }
        } elseif (-not [string]::IsNullOrWhiteSpace([string]$p.Freq)) {
            $ant = $Script:FreqsAntigues[[string]$p.Freq]
            if ($null -eq $ant) { return $null }
            $cada = [int]$ant[0]; $unitat = [string]$ant[1]
        } else { return $null }
    } catch { return $null }
    if ($Script:UnitatsAuto -notcontains $unitat) { return $null }
    if ($cada -lt 1 -or $cada -gt $Script:AutoCadaMax) { return $null }
    if ([string]$p.Hora -notmatch '^([01]?\d|2[0-3]):([0-5]\d)$') { return $null }
    $hora = ('{0:00}:{1:00}' -f [int]$Matches[1], [int]$Matches[2])
    $dia = 1
    if ($unitat -eq 'setmanes') { if (-not [int]::TryParse([string]$p.Dia, [ref]$dia) -or $dia -lt 1 -or $dia -gt 7) { return $null } }
    else { $d = 0; if ([int]::TryParse([string]$p.Dia, [ref]$d) -and $d -ge 1 -and $d -le 7) { $dia = $d } }
    return [pscustomobject]@{ Cada = $cada; Unitat = $unitat; Dia = $dia; Hora = $hora }
}

function Test-ProgramacioValida($p) { return ($null -ne (_ProgramacioNormal $p)) }

# La programacio EFECTIVA: la d'aquest PC (settings.json) si n'hi ha una de
# valida, si no la per defecte. $settings: per a les proves (si no, es llegeix).
function Get-ProgramacioAuto([string]$clau, $settings = $null) {
    $def = $Script:ProgramacionsAuto[$clau]
    if ($null -eq $def) { $def = [pscustomobject]@{ Clau = $clau; Titol = $clau; Cada = 1; Unitat = 'dies'; Dia = 1; Hora = (Get-AutoHoraText) } }
    if ($null -eq $settings) { try { $settings = Load-AppSettings } catch { $settings = $null } }
    $o = $null
    try { if ($null -ne $settings -and $null -ne $settings.Automatismes) { $o = $settings.Automatismes.$clau } } catch { $o = $null }
    $n = _ProgramacioNormal $o; $propia = $true
    if ($null -eq $n) { $n = _ProgramacioNormal $def; $propia = $false }
    return [pscustomobject]@{ Clau = $clau; Titol = $def.Titol; Cada = $n.Cada; Unitat = $n.Unitat; Dia = $n.Dia; Hora = $n.Hora; Propia = $propia }
}

# "cada dia a les 13:00", "cada 3 dies a les 13:00", "cada dilluns a les 13:00",
# "cada 2 setmanes, el dilluns, a les 13:00", "cada 4 hores (a partir de les
# 13:00)". PURA (amb $p donada; amb una clau, la llegeix).
function Get-ProgramacioText($p) {
    if ($p -is [string]) { $p = Get-ProgramacioAuto $p }
    $n = _ProgramacioNormal $p
    if ($null -eq $n) { return '' }
    $c = [int]$n.Cada
    switch ($n.Unitat) {
        'hores' { $q = if ($c -eq 1) { 'cada hora' } else { 'cada ' + $c + ' hores' }; return ($q + ' (a partir de les ' + $n.Hora + ')') }
        'setmanes' {
            if ($c -eq 1) { return ('cada ' + $Script:DiesSetmana[$n.Dia] + ' a les ' + $n.Hora) }
            return ('cada ' + $c + ' setmanes, el ' + $Script:DiesSetmana[$n.Dia] + ', a les ' + $n.Hora)
        }
    }
    if ($c -eq 1) { return ('cada dia a les ' + $n.Hora) }
    return ('cada ' + $c + ' dies a les ' + $n.Hora)
}

# L'ultim venciment d'una programacio a l'hora $ara. PURA.
function _ProgramacioVenciment([datetime]$ara, $p) {
    $n = _ProgramacioNormal $p
    if ($null -eq $n) { $n = [pscustomobject]@{ Cada = 1; Unitat = 'dies'; Dia = 1; Hora = (Get-AutoHoraText) } }
    $hm = ([string]$n.Hora).Split(':'); $h = [int]$hm[0]; $m = [int]$hm[1]
    $c = [int]$n.Cada
    if ($n.Unitat -eq 'setmanes') { return (_AutoVenciment $ara $h $m ([int]$n.Dia) $c) }
    if ($n.Unitat -eq 'hores') {
        # Des de l'ultima vegada que ha estat l'hora triada (avui o ahir), cada
        # N hores; l'endema es torna a comencar a l'hora triada.
        $inici = _AutoVenciment $ara $h $m
        $pas = 60 * $c
        $k = [math]::Floor(($ara - $inici).TotalMinutes / $pas)
        return $inici.AddMinutes($k * $pas)
    }
    $venc = _AutoVenciment $ara $h $m
    if ($c -gt 1) {
        $dies = [int]($venc.Date - $Script:AutoAncoraQuinzena.Date).TotalDays
        $venc = $venc.AddDays( - ((($dies % $c) + $c) % $c))
    }
    return $venc
}

# Toca fer la passada d'aquest automatisme, amb la seva programacio?
function Test-ProgramacioToca([string]$clau, [datetime]$ara, $ultim, $settings = $null) {
    return (_AutoTocaVenciment (_ProgramacioVenciment $ara (Get-ProgramacioAuto $clau $settings)) $ultim)
}

# QUAN UNA PASSADA FALLA (desembre 2026). 'auto_el' s'apunta sempre (si no, el
# menu la tornaria a llancar cada minut), i una fallada d'un moment -la xarxa,
# l'Outlook tancat- volia dir no enviar res en dues setmanes, i ningu no ho
# sabia. Ara es torna a provar al cap de $AutoReintentMinuts, fins a
# $AutoReintentMax fallades seguides, i llavors el programa ho diu.
# Les claus de l'estat (s'afegeixen a la plantilla de cada automatisme):
$Script:AutoReintentMinuts = 60
$Script:AutoReintentMax = 3
function Add-AutoReintentClaus($plantilla) {
    foreach ($k in @('fallat_el', 'fallades', 'error', 'avisat_el')) { $plantilla[$k] = '' }
    return $plantilla
}
# Els canvis d'estat d'una passada acabada. PURA.
function Get-AutoResultatEstat($est, [bool]$ok, [string]$err, [datetime]$ara) {
    if ($ok) { return @{ auto_el = $ara.ToString('o'); fallat_el = ''; fallades = ''; error = ''; avisat_el = '' } }
    $n = 0
    [void][int]::TryParse([string]$est['fallades'], [ref]$n)
    if ($n -ge $Script:AutoReintentMax) { $n = 0 }   # un venciment nou: es torna a comptar
    return @{ auto_el = $ara.ToString('o'); fallat_el = $ara.ToString('o'); fallades = [string]($n + 1); error = ($err -replace "\s*`r?`n\s*", ' '); avisat_el = '' }
}
# Toca reintentar? PURA.
function Test-AutoReintentToca($est, [datetime]$ara) {
    $n = 0
    if (-not [int]::TryParse([string]$est['fallades'], [ref]$n) -or $n -lt 1 -or $n -ge $Script:AutoReintentMax) { return $false }
    $quan = [datetime]::MinValue
    if (-not [datetime]::TryParse([string]$est['fallat_el'], [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::RoundtripKind, [ref]$quan)) { return $false }
    return (($ara - $quan).TotalMinutes -ge $Script:AutoReintentMinuts)
}
# El text de l'avis quan ja no es reintenta, o ''. PURA.
function Get-AutoFallatText([string]$titol, $est) {
    $n = 0
    if (-not [int]::TryParse([string]$est['fallades'], [ref]$n) -or $n -lt $Script:AutoReintentMax -or [string]$est['avisat_el'] -ne '') { return '' }
    return ("L'autom" + [char]0x00E0 + "tic de '" + $titol + "' no s'ha pogut fer: ho ha provat " + $n + " vegades.`n`n" + [string]$est['error'] +
            "`n`nFes-ho a m" + [char]0x00E0 + " amb la seva rajola; sol, no ho tornar" + [char]0x00E0 + " a provar fins al proper dia que toqui.")
}
# $desa: { param($canvis) ... }, el desador d'estat de l'automatisme.
function Show-AutoFallatSiCal([string]$titol, $est, $desa) {
    $t = Get-AutoFallatText $titol $est
    if ($t -eq '') { return }
    [void](& $desa @{ avisat_el = (Get-Date).ToString('o') })   # abans del MessageBox: el rellotge no el pot repetir
    [void][System.Windows.Forms.MessageBox]::Show($t, $titol, 'OK', 'Warning')
}

# L'ultim venciment d'aquest automatisme a l'hora $ara.
function Get-ProgramacioVenciment([string]$clau, [datetime]$ara, $settings = $null) {
    return (_ProgramacioVenciment $ara (Get-ProgramacioAuto $clau $settings))
}

# El que es desa a settings.json: nomes les programacions DIFERENTS de la per
# defecte (com les carpetes, _BuildSettingsOverrides), sempre en la forma nova.
# $valors: clau -> { Cada; Unitat; Dia; Hora }. PURA (amb el registre).
function ConvertTo-AutomatismesSettings($valors) {
    $out = [ordered]@{}
    foreach ($k in @($valors.Keys)) {
        $v = _ProgramacioNormal $valors[$k]
        if ($null -eq $v) { continue }
        $d = _ProgramacioNormal $Script:ProgramacionsAuto[$k]
        $igual = ($null -ne $d -and [int]$v.Cada -eq [int]$d.Cada -and $v.Unitat -eq $d.Unitat -and $v.Hora -eq $d.Hora -and
                  ($v.Unitat -ne 'setmanes' -or [int]$v.Dia -eq [int]$d.Dia))
        if (-not $igual) { $out[$k] = [ordered]@{ Cada = [int]$v.Cada; Unitat = [string]$v.Unitat; Dia = [int]$v.Dia; Hora = [string]$v.Hora } }
    }
    return $out
}

# L'ajuda de l'interruptor en AUTOMATIC. $que: el que es fa ("es copia sol",
# "la base s'actualitza sola"); $clau: l'automatisme (la seva programacio; sense,
# la de per defecte, cada dia).
function Get-AutoTipText([string]$que, [string]$clau = '') {
    $quan = if ($clau -ne '') { Get-ProgramacioText $clau } else { 'cada dia a les ' + (Get-AutoHoraText) }
    return ("Mode AUTOMATIC: " + $que + " " + $quan + ". Si l'ultima vegada que tocava " +
            "no es va poder fer (el programa estava tancat), es fa en obrir-lo. Clica per passar a manual. " +
            "Quan es fa, es canvia a Configuracio.")
}

# L'ultim venciment que ja hauria d'estar servit a l'hora $ara. $diaSetmana: 0
# cada dia; 1..7 (dilluns..diumenge) un cop a la setmana, o cada $setmanes (2:
# les setmanes parelles des de $Script:AutoAncoraQuinzena). PURA.
function _AutoVenciment([datetime]$ara, [int]$hora, [int]$minut, [int]$diaSetmana = 0, [int]$setmanes = 1) {
    $avui = New-Object datetime($ara.Year, $ara.Month, $ara.Day, $hora, $minut, 0)
    if ($diaSetmana -lt 1) {
        if ($ara -lt $avui) { return $avui.AddDays(-1) }
        return $avui
    }
    # DayOfWeek: diumenge = 0. En ISO, diumenge = 7.
    $iso = [int]$ara.DayOfWeek; if ($iso -eq 0) { $iso = 7 }
    $venc = $avui.AddDays( - (($iso - $diaSetmana + 7) % 7))
    if ($venc -gt $ara) { $venc = $venc.AddDays(-7) }
    if ($setmanes -gt 1) {
        $n = [int][math]::Floor(($venc.Date - $Script:AutoAncoraQuinzena.Date).TotalDays / 7)
        $resta = (($n % $setmanes) + $setmanes) % $setmanes
        $venc = $venc.AddDays(-7 * $resta)
    }
    return $venc
}

# Toca fer la passada? $ultim: la marca de l'ultima passada automatica (text
# ISO; buida si no s'ha fet mai). PURA.
#   menu obert a l'hora      -> el venciment passa a ser el d'avui i toca
#   ahir el PC estava apagat -> el venciment d'ahir no es va servir, toca
#   obres a la tarda i el d'avui no s'ha fet -> toca (no s'espera a dema)
# Amb $diaSetmana, el mateix per setmanes.
function _AutoToca([datetime]$ara, $ultim, [int]$hora, [int]$minut, [int]$diaSetmana = 0, [int]$setmanes = 1) {
    return (_AutoTocaVenciment (_AutoVenciment $ara $hora $minut $diaSetmana $setmanes) $ultim)
}

# Ja s'ha servit el venciment $venc? $ultim: la marca ISO de l'ultima passada. PURA.
function _AutoTocaVenciment([datetime]$venc, $ultim) {
    $t = [string]$ultim
    if ([string]::IsNullOrWhiteSpace($t)) { return $true }
    try { $fet = [datetime]::Parse($t) } catch { return $true }
    return ($fet -lt $venc)
}

# L'estat d'una eina: SEMPRE el diccionari sencer de la plantilla (els valors
# per defecte si no hi ha fitxer o esta corrupte), aixi cap crider ha de mirar si
# una clau hi es. Les claus amb valor per defecte [bool] es llegeixen com a bool;
# la resta, com a text (les dates, normalitzades amb Read-JsonIso).
function Read-EstatAuto([string]$path, $plantilla) {
    $out = [ordered]@{}
    foreach ($k in @($plantilla.Keys)) { $out[$k] = $plantilla[$k] }
    if ([string]::IsNullOrWhiteSpace($path)) { return $out }
    $o = Read-JsonFile $path
    if ($null -eq $o) { return $out }
    foreach ($k in @($plantilla.Keys)) {
        if (-not $o.PSObject.Properties[$k]) { continue }
        if ($plantilla[$k] -is [bool]) { $out[$k] = [bool]$o.$k } else { $out[$k] = [string](Read-JsonIso $o.$k) }
    }
    return $out
}

# Desa NOMES les claus que es donen, damunt del que ja hi ha: encendre
# l'interruptor no pot esborrar la data de l'ultima passada, ni al reves. Si la
# plantilla te 'generat_el' i es buit, s'hi posa ara. Mai llanca: si la carpeta
# no hi es (unitat de xarxa fora de servei), el programa ha de seguir igual.
function Save-EstatAuto([string]$path, $canvis, $plantilla) {
    try {
        if ([string]::IsNullOrWhiteSpace($path)) { return $false }
        $est = Read-EstatAuto $path $plantilla
        if ($null -ne $canvis) { foreach ($k in @($canvis.Keys)) { $est[$k] = $canvis[$k] } }
        if ($est.Contains('generat_el') -and [string]::IsNullOrWhiteSpace([string]$est['generat_el'])) { $est['generat_el'] = (Get-Date).ToString('o') }
        $dir = Split-Path -Parent $path
        if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        Write-JsonFile $path ([pscustomobject]$est) 5
        return $true
    } catch { return $false }
}

# El registre d'un mode automatic, a %LOCALAPPDATA%\InformesCornella\<fitxer>.
function Get-AutoLogPath([string]$fitxer) {
    return [string](Join-Path (Join-Path $env:LOCALAPPDATA 'InformesCornella') $fitxer)
}

function Write-AutoLog([string]$fitxer, [string]$msg) {
    try {
        $p = Get-AutoLogPath $fitxer
        $dir = Split-Path -Parent $p
        if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        Add-Content -LiteralPath $p -Value ('[' + (Get-Date).ToString('yyyy-MM-dd HH:mm:ss') + '] ' + [string]$msg) -Encoding UTF8
    } catch { }
}

# Llanca la passada EN SEGON PLA i torna de seguida: el menu no es pot quedar
# congelat mentre es recorre la carpeta d'informes, ni fer la feina dins d'un
# tick del rellotge (amb els DoEvents, l'usuari podria obrir una eina a mitges).
# NOMES UNA PER EINA: si l'anterior encara corre (el menu es torna a obrir a cada
# volta de Main), no se'n llanca una altra. $clau separa les eines.
$Script:ProcAuto = @{}

function Start-ProcesAutoUnic([string]$clau, [string]$script, [string[]]$arguments = @()) {
    try {
        $p = $Script:ProcAuto[$clau]
        if ($null -ne $p -and -not $p.HasExited) { return $false }
    } catch { }
    $Script:ProcAuto[$clau] = Start-ScriptSegonPla $script $arguments
    return ($null -ne $Script:ProcAuto[$clau])
}

# ESPERA que un altre proces acabi la feina d'un mutex (fins a $maxSegons) i
# torna: no la fa ni el reté. Torna $true si es lliure (o ho ha quedat) i
# $false si s'ha cansat d'esperar. Els Recordatoris automatics ho fan amb el de
# la base d'informes: si "Actualitzar base" corre a la mateixa hora, que llegeixin
# la base acabada de fer i no la d'ahir.
function Wait-MutexLliure([string]$nom, [int]$maxSegons) {
    $mutex = $null
    try {
        $mutex = New-Object System.Threading.Mutex($false, $nom)
        $tinc = $false
        try { $tinc = $mutex.WaitOne([int]([Math]::Max(0, $maxSegons) * 1000)) } catch [System.Threading.AbandonedMutexException] { $tinc = $true }
        if ($tinc) { try { $mutex.ReleaseMutex() } catch { } }
        return [bool]$tinc
    } catch { return $true } finally {
        if ($null -ne $mutex) { try { $mutex.Dispose() } catch { } }
    }
}

# Fa $feina NOMES si ningu mes no la fa (un mutex amb nom, per a tot l'ordinador):
# el menu ja mira el seu proces, pero el handle es d'aquella instancia del
# programa. NO espera: torna $false si ja n'hi ha un altre en marxa (i crida
# $siOcupat, si n'hi ha). Les excepcions de $feina es propaguen; el mutex
# s'allibera igualment.
function Invoke-AmbMutexUnic([string]$nom, [scriptblock]$feina, [scriptblock]$siOcupat = $null) {
    $mutex = $null
    $tinc = $false
    try {
        $mutex = New-Object System.Threading.Mutex($false, $nom)
        try { $tinc = $mutex.WaitOne(0) } catch [System.Threading.AbandonedMutexException] { $tinc = $true }
    } catch { $mutex = $null; $tinc = $true }
    if (-not $tinc) {
        if ($null -ne $siOcupat) { & $siOcupat }
        return $false
    }
    try {
        $null = & $feina
        return $true
    } finally {
        if ($null -ne $mutex) { try { $mutex.ReleaseMutex() } catch { }; try { $mutex.Dispose() } catch { } }
    }
}

# ----------------------------------------------------------------------------
# ATURAR TOT EL QUE CORRE EN SEGON PLA (el boto "Aturar" de la banda del menu)
# ----------------------------------------------------------------------------
# L'usuari (octubre 2026): els errors del Word d'una passada automatica
# encallada "em salten cada segon i em bloquegen tot". Els processos en segon
# pla no tenen finestra: sense aquest boto, l'unica sortida era el Gestor de
# tasques. Atura:
#   - els processos del programa que corren sols (els scripts d'aquesta llista;
#     una prova vigila que hi siguin TOTS els que es llancen en segon pla);
#   - els Word i Excel oberts PER UN PROGRAMA (/Automation, -Embedding: els que
#     fa servir aquest programa per COM). Els que ha obert l'usuari no porten
#     aquestes opcions a la linia d'ordres i no es toquen. L'Outlook, mai.
$Script:ScriptsSegonPla = @('BaseInformesAuto.ps1', 'CopiaInformesAuto.ps1', 'PlanolAuto.ps1', 'SeguimentGiaAuto.ps1', 'ControlsPeriodicsAuto.ps1', 'ExcelErrorsAuto.ps1', 'SalutAuto.ps1', 'RecordatorisAuto.ps1', 'GeneraVistes.ps1', 'GiaBaixadaAuto.ps1', 'PublicacioAuto.ps1', 'MobilAuto.ps1')
# L'Edge SENSE FINESTRA de la baixada del GIA (GiaBaixada.ps1) porta aquesta
# marca al perfil: si s'atura el PowerShell, ell es quedaria viu.
$Script:NavegadorsSegonPla = @('informes-gia-edge-')

# 'segonpla', 'office' o '' per a un proces (nom de l'executable i linia
# d'ordres). PURA.
function _ProcesEsDelSegonPla([string]$nom, [string]$linia) {
    $n = ([string]$nom).ToLowerInvariant()
    $l = ([string]$linia).ToLowerInvariant()
    if ($n -eq 'powershell.exe' -or $n -eq 'pwsh.exe') {
        foreach ($s in $Script:ScriptsSegonPla) { if ($l.Contains($s.ToLowerInvariant())) { return 'segonpla' } }
        return ''
    }
    if ($n -eq 'msedge.exe' -or $n -eq 'chrome.exe') {
        foreach ($s in $Script:NavegadorsSegonPla) { if ($l.Contains($s.ToLowerInvariant())) { return 'segonpla' } }
        return ''
    }
    if ($n -eq 'winword.exe' -or $n -eq 'excel.exe') {
        if ($l -match '[/-]automation' -or $l -match '[/-]embedding') { return 'office' }
    }
    return ''
}

# Els processos d'aquest ordinador que s'aturarien (mai el propi). Torna una
# llista de @{ Id; Nom; Tipus }. Nomes a Windows.
function Get-ProcessosSegonPla {
    $out = New-Object System.Collections.ArrayList
    $ps = @()
    try { $ps = @(Get-CimInstance Win32_Process -Filter "Name='powershell.exe' OR Name='pwsh.exe' OR Name='WINWORD.EXE' OR Name='EXCEL.EXE' OR Name='msedge.exe' OR Name='chrome.exe'" -ErrorAction Stop) } catch { $ps = @() }
    foreach ($p in $ps) {
        if ([int]$p.ProcessId -eq $PID) { continue }
        $t = _ProcesEsDelSegonPla ([string]$p.Name) ([string]$p.CommandLine)
        if ($t -ne '') { [void]$out.Add(@{ Id = [int]$p.ProcessId; Nom = [string]$p.Name; Tipus = $t }) }
    }
    return $out.ToArray()
}

# Atura'ls. Torna @{ Aturats; Errors }.
function Stop-ProcessosSegonPla($processos) {
    $r = @{ Aturats = 0; Errors = 0 }
    foreach ($p in @($processos)) {
        try { Stop-Process -Id ([int]$p.Id) -Force -ErrorAction Stop; $r.Aturats++ } catch { $r.Errors++ }
    }
    # Els de la llista del menu ja no corren: que el rellotge en pugui tornar a llancar.
    try { $Script:ProcAuto.Clear() } catch { }
    return $r
}

# Posa TOTS els automatismes en M (el mateix que clicar l'interruptor de cada
# rajola). Torna quants n'ha apagat.
function Disable-TotsAutomatismes {
    $n = 0
    foreach ($k in @($Script:ModesAuto.Keys)) {
        $m = $Script:ModesAuto[$k]
        try {
            if ([bool](& $m.Actiu)) { [void](& $m.DesaActiu $false); $n++ }
        } catch { }
    }
    return $n
}
