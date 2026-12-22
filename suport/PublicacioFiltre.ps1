#requires -Version 5.1
<#
.SYNOPSIS
  QUE es pot pujar sol al GitHub (public): el nom i el contingut.

.DESCRIPTION
  Desembre 2026 (repas de seguretat amb l'usuari): la publicacio automatica
  (Publicacio.ps1) i Actualitzar.bat pujaven QUALSEVOL .json d'ESTRUCTURALS i
  de docs/dades sense mirar-ne el contingut, i el repositori es PUBLIC. Un dia
  que s'hi deixes per error un fitxer amb dades de debo (una exportacio, una
  llista de correus) sortiria a internet sense que ningu el revises. Ja havia
  passat: la llista de copia oculta del mobil, amb quatre correus de la
  feina, va arribar a l'historial.

  Ara:
    - NOM: una llista tancada (Test-PubNomPermes). Un fitxer nou a docs/dades
      no es puja fins que s'afegeix aqui, a posta.
    - CONTINGUT, en dues menes:
        SEGURES (Get-PubDadesPersonals): correus, telefons, DNI/NIE, CIF,
        comptes, targetes, Seguretat Social, matricules, referencies
        cadastrals i claus o contrasenyes. No passen mai.
        PER INDICIS (Get-PubIndicis): noms de persona, titulars i representants
        del GIA (es comparen amb la copia de l'Excel d'aquest PC), adreces amb
        numero, ID GIA i camps que es diuen 'titular', 'nif'... No tenen un
        format fix: el que JA es public a origin/main no torna a comptar
        (l'adreca de l'Ajuntament, un exemple d'un cataleg).
      L'usuari (desembre 2026): "el filtre de publicacio hauria de detectar
      tota la informacio sensible". EL QUE NO POT VEURE: un nom poc corrent
      que no surti al GIA, ni el que hi hagi dins d'una imatge.
    - L'activitats.json de docs/dades, nomes si es la DEMO (les de debo van al
      Drive privat).
    - precintades.json porta l'ID, l'activitat, l'adreca i les coordenades A
      POSTA (es el mapa public) i cap camp mes.

  NOMES DEFINEIX (regla 5 de CLAUDE.md): el carreguen Motor.ps1 (per a
  Publicacio.ps1) i ComprovaPublicacio.ps1 (per a Actualitzar.bat), que corre
  sol.
#>

# Els fitxers que es poden pujar sols. ESTRUCTURALS: els catalegs (.json de
# dalt de tot, n'hi pot haver de nous) i la capcalera en Word (Actualitzar.bat
# la puja amb 'add -u'). docs/dades: nomes els que fa el programa.
$Script:PubDadesPermesos = @('activitats.json', 'capcalera.json', 'conclusions.json', 'correu-format.json', 'email-textos.json', 'manifest.json', 'precintades.json')

function Test-PubNomPermes([string]$ruta) {
    $p = ([string]$ruta).Trim().Trim('"').Replace('\', '/')
    if ($p -match '^ESTRUCTURALS/[^/]+\.json$') { return $true }
    if ($p -eq 'ESTRUCTURALS/0 CAPCALERA.docx') { return $true }
    if ($p -match '^docs/dades/([^/]+)$') {
        $n = $Matches[1]
        return (($Script:PubDadesPermesos -contains $n) -or ($n -match '^cataleg-[A-Za-z0-9_ -]+\.json$'))
    }
    return $false
}

$Script:PubTelefonsPublics = @('933770212')
# L'adreca de l'Ajuntament, la que surt al peu dels correus (com la torna _PubNorm).
$Script:PubAdrecesPubliques = '^(carrer|calle|c) (de )?l energia 97$'

# Les dades personals que hi ha en un text: una llista de motius curts, buida
# si no n'hi ha. Els correus d'exemple de la documentacio (exemple.cat,
# example.com) no compten.
function Get-PubDadesPersonals([string]$text) {
    $out = New-Object System.Collections.Generic.List[string]
    if ([string]::IsNullOrEmpty($text)) { return @() }
    foreach ($m in [regex]::Matches($text, '[A-Za-z0-9._%+-]+@([A-Za-z0-9-]+\.)+[A-Za-z]{2,}')) {
        if ($m.Value -match '@(exemple|example)\.') { continue }
        [void]$out.Add('un correu (' + $m.Value + ')')
    }
    # Telefon: 9 xifres que comencen per 6, 7, 8 o 9, agrupades com sigui (612 34
    # 56 78, 93-377-02-12, +34 6...), i que no siguin el tros d'un numero mes
    # llarg (una coordenada, un identificador). El de l'Ajuntament es public i
    # surt al peu dels correus.
    foreach ($m in [regex]::Matches($text, '(?<![0-9.,\-/])(?:(?:\+|00)34[ .\-]?)?([6789](?:[ .\-]?[0-9]){8})(?![0-9])')) {
        if ($Script:PubTelefonsPublics -contains ($m.Groups[1].Value -replace '[^0-9]', '')) { continue }
        [void]$out.Add('un telefon (' + $m.Value + ')')
    }
    # DNI/NIE. Escrit seguit i en majuscula, sempre; amb punts, espais o en
    # minuscula, nomes si la LLETRA QUADRA (si no, "10.000.000 a" en seria un).
    foreach ($m in [regex]::Matches($text, '(?i)(?<![A-Z0-9.,])([XYZ][ .\-]?[0-9]\.?[0-9]{3}\.?[0-9]{3}|[0-9]{1,2}\.?[0-9]{3}\.?[0-9]{3})[ .\-]?([A-Z])(?![A-Z0-9])')) {
        $seguit = $m.Value -cmatch '^([0-9]{8}|[XYZ][0-9]{7})-?[A-Z]$'
        $num = ($m.Groups[1].Value.ToUpper() -replace '[^0-9XYZ]', '').Replace('X', '0').Replace('Y', '1').Replace('Z', '2')
        $quadra = ('TRWAGMYFPDXBNJZSQVHLCKE'[[int]([long]$num % 23)] -eq $m.Groups[2].Value.ToUpper()[0])
        if ($seguit -or $quadra) { [void]$out.Add('un DNI/NIE (' + $m.Value + ')') }
    }
    # CIF d'empresa (no els d'administracions, P/Q/S) i compte bancari.
    foreach ($m in [regex]::Matches($text, '(?<![A-Za-z0-9])[ABCDEFGHJNRUVW][ \-]?[0-9]{2}\.?[0-9]{3}\.?[0-9]{2}[0-9A-J](?![A-Za-z0-9])')) {
        [void]$out.Add('un CIF (' + $m.Value + ')')
    }
    foreach ($m in [regex]::Matches($text, '(?i)(?<![A-Z0-9])ES[0-9]{2}(?:[ \-]?[0-9]{4}){5}(?![0-9])')) {
        [void]$out.Add('un compte bancari')
    }
    # Targeta (amb el digit de control be), Seguretat Social (idem) i matricula.
    foreach ($m in [regex]::Matches($text, '(?<![0-9.,])[3-6][0-9]{3}(?:[ \-]?[0-9]{4}){3}(?![0-9.,])')) {
        $x = $m.Value -replace '[^0-9]', ''; $s = 0
        for ($i = 0; $i -lt 16; $i++) { $n = [int][string]$x[15 - $i]; if ($i % 2 -eq 1) { $n *= 2; if ($n -gt 9) { $n -= 9 } }; $s += $n }
        if ($s % 10 -eq 0) { [void]$out.Add('una targeta bancaria') }
    }
    foreach ($m in [regex]::Matches($text, '(?<![0-9.,/])([0-9]{2})[ /\-]?([0-9]{8})[ /\-]?([0-9]{2})(?![0-9.,])')) {
        if ([int]$m.Groups[1].Value -ge 1 -and [int]$m.Groups[1].Value -le 53 -and ([long]($m.Groups[1].Value + $m.Groups[2].Value) % 97) -eq [int]$m.Groups[3].Value) { [void]$out.Add('un numero de la Seguretat Social') }
    }
    foreach ($m in [regex]::Matches($text, '(?<![A-Za-z0-9./])[0-9]{4}-?[BCDFGHJKLMNPRSTVWXYZ]{3}(?![A-Za-z0-9])|(?i)matr[ií]cula[ :]+[0-9]{4}[ \-]?[A-Z]{3}(?![A-Z])')) {
        [void]$out.Add('una matricula (' + $m.Value + ')')
    }
    foreach ($m in [regex]::Matches($text, '(?<![A-Z0-9])[0-9]{7}[A-Z]{2}[0-9]{4}[A-Z](?:[0-9]{4}[A-Z]{2})?(?![A-Z0-9])')) {
        [void]$out.Add('una referencia cadastral (' + $m.Value + ')')
    }
    # Claus i contrasenyes: no se n'escriu mai el valor (el motiu va a un registre).
    if ($text -cmatch 'AIza[0-9A-Za-z_\-]{30,}|GOCSPX-[0-9A-Za-z_\-]{10,}|ya29\.[0-9A-Za-z_\-]{20,}|1//0[0-9A-Za-z_\-]{20,}|gh[pousr]_[0-9A-Za-z]{20,}|github_pat_[0-9A-Za-z_]{20,}|sk-[0-9A-Za-z_\-]{20,}|eyJ[0-9A-Za-z_\-]{10,}\.eyJ|-----BEGIN [A-Z ]*PRIVATE KEY') { [void]$out.Add('una clau o credencial') }
    if ($text -match '(?i)"?(contrasenya|contrase[nñ]a|password|passwd|private_?key|client_?secret|refresh_?token|access_?token|api_?key)"?\s*[:=]\s*"?[^\s"<,}]{4,}') { [void]$out.Add('una contrasenya o clau (' + $Matches[1] + ')') }
    return @($out)
}

# El text TAL COM ES LLEGEIX: sense els \u00e0 del JSON i amb els trossos d'un
# mateix paragraf junts (un cataleg pot partir "612 34" + "56 78" en dos 'runs' i
# no s'hi veuria cap telefon). PURA.
function _PubTextPla([string]$text) {
    if ([string]::IsNullOrEmpty($text)) { return '' }
    $t = [regex]::Replace($text, '\\u([0-9a-fA-F]{4})', { param($m) [string][char][Convert]::ToInt32($m.Groups[1].Value, 16) })
    $t = $t.Replace('\/', '/').Replace('\n', ' ').Replace('\r', ' ').Replace('\t', ' ')
    return [regex]::Replace($t, '"(?:\s*,\s*"[a-z]+"\s*:\s*(?:true|false|"[^"]*"))*\s*\}\s*,\s*\{\s*(?:"[a-su-z]+"\s*:\s*(?:true|false|"[^"]*")\s*,\s*)*"t"\s*:\s*"', '')
}

# Minuscules, sense accents i nomes lletres i numeros separats per UN espai.
function _PubNorm([string]$s) {
    if ([string]::IsNullOrEmpty($s)) { return '' }
    $d = $s.Normalize([System.Text.NormalizationForm]::FormD)
    $n = ([regex]::Replace([regex]::Replace($d, '\p{Mn}', '').ToLowerInvariant(), '[^a-z0-9]+', ' ')).Trim()
    # "S.L.", "S. L." i "SL" son el mateix.
    return [regex]::Replace($n, '\bs (l|a|c p|c|l u|l p)(?= |$)', { param($m) $m.Value.Replace(' ', '') })
}

# ELS NOMS CONEGUTS (titulars, representants i tecnics), preparats per buscar-los:
# les dues primeres paraules -> els noms sencers. Fora els d'una sola paraula i
# els organismes publics, que els catalegs citen. "GARCIA PROVA, MARIA" tambe
# es busca com a "maria garcia prova". PURA.
function New-PubIndexNoms($noms) {
    $idx = @{}
    foreach ($n in @($noms)) {
        $s = ([string]$n).Trim()
        if ($s -eq '') { continue }
        $formes = @($s)
        if ($s -match '^([^,]+),\s*([^,]+)$') { $formes += ($Matches[2] + ' ' + $Matches[1]) }
        foreach ($x in $formes) {
            $k = _PubNorm $x
            $p = $k.Split(' ')
            if ($p.Count -lt 2 -or $k.Length -lt 7) { continue }
            if ($k -match '\b(ajuntament|generalitat|diputacio|ministeri|departament|area metropolitana|agencia|consorci|comunitat de propietaris$|comunidad de propietarios$)') { continue }
            $c = $p[0] + ' ' + $p[1]
            if (-not $idx.ContainsKey($c)) { $idx[$c] = New-Object System.Collections.Generic.List[string] }
            if (-not $idx[$c].Contains($k)) { $idx[$c].Add($k) }
        }
    }
    return $idx
}
function _PubNomsConegutsA([string]$norm, $idx) {
    $out = New-Object System.Collections.Generic.List[string]
    if ($null -eq $idx -or $idx.Count -eq 0 -or $norm -eq '') { return @() }
    $w = $norm.Split(' ')
    $tot = ' ' + $norm + ' '
    $vist = @{}
    for ($i = 0; $i -lt $w.Length - 1; $i++) {
        $c = $w[$i] + ' ' + $w[$i + 1]
        if ($vist.ContainsKey($c)) { continue }
        $vist[$c] = $true
        $l = $idx[$c]
        if ($null -eq $l) { continue }
        foreach ($n in $l) { if ($tot.Contains(' ' + $n + ' ') -and -not $out.Contains($n)) { $out.Add($n) } }
    }
    return $out.ToArray()
}

# Els noms de la copia de l'Excel del GIA (la memoria cau, sense obrir l'Excel)
# i dels tecnics coneguts. $null si en aquest PC no n'hi ha: llavors nomes hi ha
# els patrons. Es llegeix un cop per proces.
$Script:PubConeguts = $null
$Script:PubConegutsLlegits = $false
function Get-PubConeguts {
    if ($Script:PubConegutsLlegits) { return $Script:PubConeguts }
    $Script:PubConegutsLlegits = $true
    $noms = New-Object System.Collections.Generic.List[string]
    try {
        $m = Get-UltimaCopiaFulla 'activitats' 'estes'
        if ($null -ne $m) {
            $h = _HeadersDeFila1 $m $m.GetLength(1)
            $cols = @((Get-ColumnesActivitat $h).TITULAR, (Get-ColumnesContacte $h).REP_NOM) | Where-Object { $_ -gt 0 }
            foreach ($c in $cols) { for ($r = 2; $r -le $m.GetLength(0); $r++) { $v = $m[$r, $c]; if ($null -ne $v) { $noms.Add([string]$v) } } }
        }
    } catch { }
    try {
        $dir = Join-Path (Split-Path -Parent $PSScriptRoot) (Join-Path 'local' 'base-dades-activitats')
        foreach ($f in @(Get-ChildItem -LiteralPath $dir -Filter 'tecnics-coneguts_*.json' -File -ErrorAction SilentlyContinue)) {
            foreach ($t in @((Read-JsonFile $f.FullName).tecnics)) { foreach ($n in @($t.noms)) { $noms.Add([string]$n) } }
        }
    } catch { }
    if ($noms.Count -gt 0) { $Script:PubConeguts = New-PubIndexNoms $noms }
    return $Script:PubConeguts
}

$Script:PubNomsPila = 'Maria|Marc|Marta|Montserrat|Montse|Merc[eè]|Miquel|Miguel|Manel|Manuel|Mart[ií]|Mireia|M[oò]nica|Mohamed|Mohammed|Mohammad|Muhammad|Josep|Jos[eé]|Joan|Juan|Jordi|Jorge|Jaume|Jaime|Javier|Xavier|Jes[uú]s|Joaquim|Joaqu[ií]n|J[uú]lia|Juli[aà]|Juli[oà]|Antoni|Antonio|Ant[oò]nia|Anna|Ana|Andreu|Andr[eé]s|Andrea|[AÀ]ngel|[AÀ]ngels|[AÁ]ngela|Albert|Alberto|Alejandro|Alexandre|[AÀ]lex|Alba|Arnau|Aina|Ahmed|Ali|Abdul|Carles|Carlos|Carme|Carmen|Carla|Carolina|Cristina|Clara|Cl[aà]udia|Conxita|Concepci[oó]n?|Daniel|David|Diego|Dolors|Dolores|Eduard|Eduardo|Elena|Helena|Elisabet|Elisabeth|Elvira|Emili|Emilio|Enric|Enrique|Ernest|Esther|Ester|Eul[aà]lia|Eva|Ferran|Fernando|F[eè]lix|Francesc|Francesca|Francisco|Francisca|Gemma|Gerard|Gl[oò]ria|Gonzalo|Guillem|Guillermo|Hassan|Hussain|Ignasi|Ignacio|Immaculada|Inmaculada|Irene|Isabel|Ivan|Laia|Laura|Llu[ií]s|Luis|Llu[iï]sa|Luisa|L[ií]dia|Lourdes|Luc[ií]a|N[uú]ria|Neus|Noelia|Nicolau|Oriol|[OÒ]scar|Olga|Oscar|Pau|Pablo|Pere|Pedro|Paula|Patr[ií]cia|Pilar|Quim|Rafael|Rafel|Ramon|Ram[oó]n|Raquel|Ra[uü]l|Ricard|Ricardo|Robert|Roberto|Roger|Roser|Rosa|Rosario|Rub[eé]n|Salvador|Santiago|Sandra|Sara|Sebasti[aà]n?|Sergi|Sergio|S[ií]lvia|Sonia|S[oò]nia|Susanna|Susana|Teresa|Tom[aà]s|V[ií]ctor|Vicen[cç]|Vicente|Ver[oò]nica|Yolanda|Singh'
$Script:PubVia = "(?:c/|carrer|calle|avinguda|avenida|avda\.?|av\.|pla[cç]a|plaza|pl\.|passeig|paseo|pg\.|passatge|pasaje|ptge\.|ronda|rambla|travessera|carretera|ctra\.|cam[ií])"

# EL QUE SEMBLA d'una persona o d'una activitat concreta: una llista de
# @{ Que; Valor }. $pla: el text ja pla (_PubTextPla). PURA.
function Get-PubIndicis([string]$pla, $index = $null) {
    $out = New-Object System.Collections.ArrayList
    if ([string]::IsNullOrEmpty($pla)) { return @() }
    $posa = { param($que, $v) [void]$out.Add(@{ Que = $que; Valor = ([string]$v).Trim() }) }
    # Un nom de pila i un o mes cognoms amb majuscula. Darrere d'una via es el
    # nom d'un carrer.
    $cog = "(?:\p{Lu}[\p{L}'\u00B7-]{2,})"
    foreach ($m in [regex]::Matches($pla, "(?<![\p{L}\d'])(?:" + $Script:PubNomsPila + '|' + $Script:PubNomsPila.ToUpperInvariant().Replace('\P{', '\p{') + ")(?: (?:$cog|\p{Lu}\.))?(?: (?:de|del|de la|i|y|DE|DEL|DE LA|I|Y))? $cog(?: $cog)?")) {
        $abans = $pla.Substring([math]::Max(0, $m.Index - 28), $m.Index - [math]::Max(0, $m.Index - 28))
        if ($abans -match ('(?i)(?<![\p{L}])' + $Script:PubVia + "\s*(?:de |del |de la |d')?(?:\p{L}+ )?$")) { continue }
        & $posa 'un nom de persona' $m.Value
    }
    foreach ($m in [regex]::Matches($pla, "(?<![\p{L}])(?i:sr\.?|sra\.?|senyora?|se[nñ]ora?|don|do[nñ]a|titular|representant(?: legal)?|a nom de|en nom de|nascu(?:t|da)(?: a)?)[ :]+($cog(?: (?:de|del|la|i|y))? $cog(?: $cog)?)")) { & $posa 'un nom' $m.Groups[1].Value }
    foreach ($n in @(_PubNomsConegutsA (_PubNorm $pla) $index)) { & $posa 'un titular o representant del GIA' $n }
    # Una adreca AMB numero (sense, es el nom d'un carrer).
    foreach ($m in [regex]::Matches($pla, "(?i)(?<![\p{L}])" + $Script:PubVia + "\s*(?:de |del |de la |de l'|d')?(?-i:[\p{Lu}\d][\p{L}'\u00B7.-]*)(?: (?:de|del|la|les|i|el|(?-i:\p{Lu}[\p{L}'\u00B7.-]*))){0,5},? *(?:n[uú]m\.? *|n[uú]mero *|n[ºo°]\.? *)?\d{1,4}(?![\d/.%]|\s*(?:m|cm|km|metres)\b)")) { & $posa 'una adreca' $m.Value }
    # Com l'escriu el GIA: "C MAJOR 5", "AV BAIX LLOBREGAT 12".
    foreach ($m in [regex]::Matches($pla, "(?<![\p{L}\d.])(?:C|CR|AV|PG|PL|PTGE|CTRA|RDA|RBLA) \p{Lu}[\p{Lu}'\u00B7]{2,}(?: [\p{Lu}'\u00B7]+){0,5},? \d{1,4}(?![\d/.%])")) { & $posa 'una adreca' $m.Value }
    foreach ($m in [regex]::Matches($pla, '(?i)(?<![\p{L}_<])(?:id[ _]?)?gia[ _]*(?:n[uú]m\.?|id|:|=|")*[ :"]*\d{1,5}(?!\d)')) { & $posa 'un ID GIA' $m.Value }
    foreach ($m in [regex]::Matches($pla, '(?i)(?:data de naixement|fecha de nacimiento)[ :]*\d')) { & $posa 'una data de naixement' $m.Value }
    # Camps que nomes porten dades de debo (una exportacio, una base).
    foreach ($m in [regex]::Matches($pla, '(?i)"(titulars?|representants?|rep_\w+|rao_?social|nif|dni|cif|telefons?|mobils?|e?-?mails?|correus?_\w+|adreca|adre\u00e7a|exp_num|expedient|id_gia|cognoms?)"\s*:\s*"([^"<]{2,})"')) { & $posa ("el camp '" + $m.Groups[1].Value + "' ple") $m.Groups[2].Value }
    return $out.ToArray()
}

# Motiu per no pujar AQUEST fitxer, o '' si es pot. $text: el contingut (del
# .docx, el text que porta: _PubTextDocx). $publicat: el mateix fitxer tal com ja
# es a origin/main ('' si no hi es).
function Get-PubMotiuFitxer([string]$ruta, [string]$text, [string]$publicat = '') {
    $p = ([string]$ruta).Trim().Trim('"').Replace('\', '/')
    if (-not (Test-PubNomPermes $p)) { return ($p + ': no es a la llista del que es pot pujar sol') }
    $esDemo = ($p -eq 'docs/dades/activitats.json')
    if ($esDemo -and $text -notmatch '"Source"\s*:\s*"DEMO"') {
        return ($p + ": no es la DEMO (les activitats de debo van al Drive privat, mai al GitHub)")
    }
    $pla = _PubTextPla $text
    $d = @(@(Get-PubDadesPersonals $text) + @(Get-PubDadesPersonals $pla) | Select-Object -Unique)
    $perIndicis = $pla
    if ($p -eq 'docs/dades/precintades.json') {
        foreach ($m in [regex]::Matches($text, '"([A-Za-z_]+)"\s*:')) {
            if (@('GeneratedAt', 'Font', 'SourceDate', 'Comptador', 'Activitats', 'id', 'activitat', 'adreca', 'lat', 'lon') -notcontains $m.Groups[1].Value) { $d += ("el camp '" + $m.Groups[1].Value + "', que el mapa public no porta") }
        }
        $perIndicis = [regex]::Replace($pla, '"adreca"\s*:\s*"[^"]*"', '')
    }
    $ja = ' ' + (_PubNorm (_PubTextPla $publicat)) + ' '
    foreach ($i in @(Get-PubIndicis $perIndicis (Get-PubConeguts))) {
        if ($esDemo -and [string]$i.Que -notmatch 'GIA$') { continue }   # la DEMO porta noms inventats
        if ((_PubNorm $i.Valor) -match $Script:PubAdrecesPubliques) { continue }
        if ($ja.Contains(' ' + (_PubNorm $i.Valor) + ' ')) { continue }
        $d += ([string]$i.Que + ' (' + [string]$i.Valor + ')')
    }
    $d = @($d | Select-Object -Unique)
    if ($d.Count -gt 0) {
        $mostra = @($d | Select-Object -First 3) -join ', '
        return ($p + ': porta ' + $mostra + $(if ($d.Count -gt 3) { ' i ' + ($d.Count - 3) + ' mes' } else { '' }))
    }
    return ''
}

# ELS COMMITS QUE ES PUJARIEN (origin/main..HEAD), un per un. Un 'push' puja tota
# la historia: si un commit porta una dada i el seguent la treu, el resultat
# final es net pero la dada queda publicada (desembre 2026: nomes es mirava el
# resultat final). Torna @{ Final; Mig }: els motius de com queden els fitxers
# i els dels commits de pel mig. Si git no respon, es un motiu: davant del
# dubte no es puja res.

# El text d'un fitxer en un commit: @{ Hi; Text }. Per UTF-8 (el PowerShell 5.1
# llegeix la sortida del git amb la pagina de codis de la consola i un nom amb
# accents no quadraria). El .docx es treu amb 'git archive' (es un binari).
function Get-PubTextGit([string]$repo, [string]$ref, [string]$nom) {
    $r = @{ Hi = $false; Text = '' }
    if ($nom -match '\.docx$') {
        $tmp = Join-Path ([System.IO.Path]::GetTempPath()) ('pub-' + [guid]::NewGuid().ToString('N') + '.zip')
        try {
            & git -C $repo archive --format=zip -o $tmp $ref -- $nom 2>$null | Out-Null
            if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $tmp)) { return $r }
            Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
            $z = [System.IO.Compression.ZipFile]::OpenRead($tmp)
            try {
                foreach ($e in @($z.Entries | Where-Object { $_.FullName -match '\.docx$' })) {
                    $ms = New-Object System.IO.MemoryStream
                    $s = $e.Open(); try { $s.CopyTo($ms) } finally { $s.Dispose() }
                    $r.Text = _PubTextDocx $ms; $r.Hi = $true
                }
            } finally { $z.Dispose() }
        } catch { $r.Hi = $false } finally { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
        return $r
    }
    try {
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = 'git'
        $psi.Arguments = '-C "' + $repo.TrimEnd('\', '/') + '" show "' + $ref + ':' + $nom + '"'
        $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true
        $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true
        $psi.StandardOutputEncoding = [System.Text.Encoding]::UTF8
        $p = [System.Diagnostics.Process]::Start($psi)
        $tOut = $p.StandardOutput.ReadToEndAsync(); $tErr = $p.StandardError.ReadToEndAsync()
        if (-not $p.WaitForExit(30000)) { try { $p.Kill() } catch { }; return $r }
        $r.Text = [string]$tOut.Result; [void]$tErr.Result
        $r.Hi = ($p.ExitCode -eq 0)
    } catch { $r.Hi = $false }
    return $r
}

# El text d'un .docx (tots els XML: el cos, els peus i les propietats, on hi ha
# l'autor), un paragraf per linia. Les imatges no es miren.
function _PubTextDocx($flux) {
    $sb = New-Object System.Text.StringBuilder
    $z = New-Object System.IO.Compression.ZipArchive($flux, [System.IO.Compression.ZipArchiveMode]::Read)
    try {
        foreach ($e in @($z.Entries | Where-Object { $_.FullName -match '^(word/[^/]+|docProps/[^/]+)\.xml$' -and $_.FullName -notmatch '(styles|settings|fontTable|numbering|webSettings)' })) {
            $rd = New-Object System.IO.StreamReader($e.Open(), [System.Text.Encoding]::UTF8)
            try { $x = $rd.ReadToEnd() } finally { $rd.Dispose() }
            $x = [regex]::Replace($x, '</w:p>|</dc:[a-z]+>|</cp:[A-Za-z]+>|</[A-Za-z]+>', "`n")
            [void]$sb.AppendLine([System.Net.WebUtility]::HtmlDecode([regex]::Replace($x, '<[^>]+>', '')))
        }
    } finally { $z.Dispose() }
    return $sb.ToString()
}

function Get-PubMotiusCommits([string]$repo) {
    $final = New-Object System.Collections.Generic.List[string]
    $mig = New-Object System.Collections.Generic.List[string]
    $ErrorActionPreference = 'Continue'
    $shas = @(& git -C $repo rev-list --no-merges origin/main..HEAD 2>$null)
    if ($LASTEXITCODE -ne 0) { [void]$final.Add("no s'han pogut mirar els commits pendents de pujar"); return @{ Final = $final.ToArray(); Mig = @() } }
    $publicats = @{}
    $mira = {
        param([string]$ref, $noms, $llista)
        foreach ($n in @($noms)) {
            $n = ([string]$n).Trim()
            if ($n -eq '') { continue }
            $text = ''
            if (Test-PubNomPermes $n) {
                $g = Get-PubTextGit $repo $ref $n
                if (-not $g.Hi) { [void]$llista.Add($n + ": no s'ha pogut llegir"); continue }
                $text = $g.Text
                if (-not $publicats.ContainsKey($n)) { $publicats[$n] = (Get-PubTextGit $repo 'origin/main' $n).Text }
            }
            $m = Get-PubMotiuFitxer $n $text ([string]$publicats[$n])
            if ($m -ne '' -and -not $llista.Contains($m)) { [void]$llista.Add($m) }
        }
    }
    & $mira 'HEAD' @(& git -C $repo -c core.quotePath=false diff --name-only --diff-filter=d origin/main HEAD -- ESTRUCTURALS docs/dades 2>$null) $final
    foreach ($s in $shas) {
        & $mira ([string]$s) @(& git -C $repo -c core.quotePath=false diff-tree --root --no-commit-id --name-only -r --diff-filter=d $s -- ESTRUCTURALS docs/dades 2>$null) $mig
    }
    return @{ Final = $final.ToArray(); Mig = $mig.ToArray() }
}
