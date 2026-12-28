#requires -Version 5.1
<#
.SYNOPSIS
  Lectura dels ESTRUCTURALS en FORMAT ESTANDARD UNIC (JSON amb "runs").

.DESCRIPTION
  Tots els ESTRUCTURALS (catalegs REQ1/TERMINI, conclusions, plantilles ACT_EXTR)
  es guarden amb la MATEIXA estructura JSON, editable des del mateix programa:

    { "tipus","familia","intro":[<paragraf>],
      "nodes":[ {"tipus","titol","clau"?,"ajuda"?,"cos":[<paragraf>],"fills":[<node>]} ] }

    <paragraf> = { "runs":[ {"t","b","i"} ], "url": bool }
    <ajuda>    = { "norma","criteri","aplica","competencia","revisat" }

  El "tipus" de cada node (mateix vocabulari a tots els catalegs) + la 'familia'
  donen la semantica. Vocabulari:
    - seccio     : contenidor de primer nivell (seccio de cataleg; grup de
                   conclusions -titol=tipus d'informe-; seccio visual d'actextr).
    - subseccio  : sub-contenidor (cataleg) que AGRUPA els seus items (fills).
    - item       : unitat de contingut (deficiencia / conclusio / bloc actextr).
    - subitem    : sub-item amb pic (fill d'un item; ::CHILD:: a actextr).
    - text       : text/introduccio (::TEXT:: a actextr).
    - sempre     : (conclusions) frase que s'inclou sempre.
    - nota/etiqueta/capcalera/paragraf : (actextr) estils ::NOTE::/::LABEL::/
                   ::HEADER::/::CONC:: de l'informe favorable.
  A ACT_EXTR, 'clau' es la [[KEY]] funcional (Decret 112); mai es toca aqui.

  L''AJUDA' es la fitxa de criteri d'un requeriment: que diu la norma, quan s'ha
  d'exigir, a qui aplica i qui es competent per exigir-ho. NO ES TEXT DE
  L'INFORME i no ha de sortir-hi MAI: viu a part del 'cos' justament perque el
  motor de composicio nomes llegeix el cos. Es veu al Pas 3 (boto d'informacio
  de cada requeriment) i a la vista en Word del cataleg, en gris.

  Aquest modul llegeix el JSON i el converteix al MATEIX model en memoria que
  retornava el lector de .docx (ja esborrat) i Build-ActExtrBlocks, de manera que
  la resta del programa (Build-Document, wizard, ACT_EXTR...) NO canvia i la
  generacio es identica a la del .docx. El cos de cada paragraf s'"aplana" a la
  mateixa cadena amb marques (**negreta**, //cursiva//, [[URL]] ...) que ja
  entenen Type-RichText i _SplitTextAndUrls.

  Nomes defineix funcions (cap execucio en carregar-se): segur en headless.
#>

# Aplana una llista de "runs" a la cadena amb marques equivalent.
function _RunsToMarkup($runs) {
    $sb = New-Object System.Text.StringBuilder
    foreach ($r in @($runs)) {
        $t = [string]$r.t
        if ($r.i) { $t = '//' + $t + '//' }
        if ($r.b) { $t = '**' + $t + '**' }
        [void]$sb.Append($t)
    }
    return $sb.ToString()
}

# Un paragraf de cos {runs,url} -> la BodyLine (cadena) que espera el motor.
function _JsonParaToBodyLine($p) {
    $line = _RunsToMarkup $p.runs
    if ($p.url) { return '[[URL]] ' + $line }
    return $line
}

# ----------------------------------------------------------------------------
# LA FITXA D'AJUDA d'un node
# ----------------------------------------------------------------------------
# Els CINC camps son fixos i sempre els mateixos. No es un text lliure a posta:
# la pregunta que ha de respondre la fitxa ("ho requereixo o no?") te sempre les
# mateixes quatre parts -que diu la norma, quin es el llindar, a quines
# activitats s'aplica i qui es competent per exigir-ho- i un text seguit les
# barreja. El cinque, 'revisat', es el que permet saber quines fitxes s'han
# quedat endarrerides quan canvia una norma.
$Script:AjudaCamps = @('norma', 'enllac', 'criteri', 'vigencia', 'aplica', 'competencia', 'revisat')

# Els camps que NO son una linia "Etiqueta: valor".
#
# 'enllac' es un HIPERVINCLE: a la vista en Word l'escriu Format-Url (el mateix
# que qualsevol altre enllac del cataleg) i a la pantalla es un boto. Si sortis
# tambe com a text, el mateix URL es veuria dues vegades seguides.
$Script:AjudaCampsNoText = @('enllac')

# La fitxa d'ajuda d'un node del JSON -> objecte normalitzat, o $null si no n'hi
# ha. Torna $null tambe quan hi es pero es BUIDA: aixi qui la consulta nomes ha
# de mirar si es $null, i el Pas 3 no pinta el boto d'un requeriment que encara
# no te fitxa.
function Read-AjudaNode($node) {
    if ($null -eq $node) { return $null }
    $a = $node.ajuda
    if ($null -eq $a) { return $null }
    $vals = [ordered]@{}
    $teRes = $false
    foreach ($c in $Script:AjudaCamps) {
        $v = [string]$a.$c
        if (-not [string]::IsNullOrWhiteSpace($v)) { $teRes = $true } else { $v = '' }
        $vals[$c] = $v.Trim()
    }
    if (-not $teRes) { return $null }
    return [pscustomobject]@{
        Norma       = [string]$vals['norma']
        Enllac      = [string]$vals['enllac']
        Criteri     = [string]$vals['criteri']
        Vigencia    = [string]$vals['vigencia']
        Aplica      = [string]$vals['aplica']
        Competencia = [string]$vals['competencia']
        Revisat     = [string]$vals['revisat']
    }
}

# La fitxa d'ajuda -> les linies "Etiqueta: valor" que en veuen l'usuari (Pas 3)
# i la vista en Word. UNA SOLA funcio perque les dues pantalles no puguin
# ensenyar coses diferents de la mateixa fitxa, que es el defecte que ja va
# passar amb la vista dels catalegs i el document.
#
# PURA: no toca ni Word ni WinForms, o sigui que es prova en headless.
function Format-AjudaLinies($ajuda) {
    $out = New-Object System.Collections.ArrayList
    if ($null -eq $ajuda) { return $out.ToArray() }
    $etiquetes = [ordered]@{
        Norma       = 'Norma'
        Criteri     = 'Criteri'
        Vigencia    = 'Vigencia'
        Aplica      = "A qui s'aplica"
        Competencia = 'Competencia'
        Revisat     = 'Revisat'
    }
    foreach ($prop in $etiquetes.Keys) {
        $v = [string]$ajuda.$prop
        if ([string]::IsNullOrWhiteSpace($v)) { continue }
        [void]$out.Add(($etiquetes[$prop] + ': ' + $v))
    }
    return $out.ToArray()
}

# Llegeix el JSON d'un ESTRUCTURAL.
#
# Accepta una RUTA o un objecte JA PARSEJAT (el que torna ConvertFrom-Json).
# L'editor valida el que acaba de serialitzar cridant el lector: amb la ruta
# calia escriure'l a un temporal i tornar-lo a llegir del disc, i en un cataleg
# de mig mega aquell viatge d'anada i tornada es de segons a cada desat.
function _LoadEstructuralJson($json) {
    if ($json -is [string]) { return (Read-JsonFile $json) }
    return $json
}

# ----------------------------------------------------------------------------
# CATALEG -> model del motor (Sections=[{Title; Items=[pla]}], ...)
# ----------------------------------------------------------------------------
# Aplana un node del cataleg a la LLISTA PLANA d'items que espera el motor:
#   - subseccio -> un Item Kind=subsection i, tot seguit, els seus fills (items)
#                  a la MATEIXA llista, en ordre (reprodueix el model pla d'abans).
#   - text      -> Item Kind=intro.
#   - item      -> Item Kind=item, amb els seus subitems com a Children.
#
# Cada element porta tambe ON VIU dins del fitxer, per poder-hi tornar a
# escriure la marca de FAVORIT (CatalegFavorits.ps1) sense buscar-lo pel nom:
#   Cami      = els index de 'fills' des de l'arrel (seccio, [subseccio], item, [fill])
#   Fitxer    = la ruta del .json ('' si el cataleg ha arribat ja parsejat)
#   Favorit   = la marca "favorit" del node (vermell a les pantalles de tria)
#   NoUsat    = la marca "nousat" (gris clar: requeriments que no es posen mai)
#   PerDefecte= la marca "perdefecte" (surt marcat al bloc DESPRES de Llicencia)
# Res d'aixo no arriba a cap informe: el motor no ho llegeix.
# Es un node marcat com a FAVORIT? La clau es "favorit"; "important" es el nom
# que va tenir el primer dia (desembre 2026) i es segueix llegint perque cap
# marca feta llavors es perdi. L'editor ja nomes escriu "favorit". PURA.
function _NodeEsFavorit($n) {
    if ($null -eq $n) { return $false }
    return ([bool]$n.favorit -or [bool]$n.important)
}

function _EmitCatalegItem($node, $items, [int[]]$cami = @(), [string]$fitxer = '') {
    $tipus = [string]$node.tipus
    $body = New-Object System.Collections.ArrayList
    foreach ($p in @($node.cos)) { [void]$body.Add((_JsonParaToBodyLine $p)) }

    if ($tipus -eq 'subseccio') {
        [void]$items.Add([pscustomobject]@{
            Kind = 'subsection'; Short = [string]$node.titol
            BodyLines = $body; Children = (New-Object System.Collections.ArrayList)
            Ajuda = $null
            Favorit = (_NodeEsFavorit $node); NoUsat = [bool]$node.nousat; PerDefecte = [bool]$node.perdefecte; Cami = $cami; Fitxer = $fitxer
        })
        $fills = @($node.fills)
        for ($i = 0; $i -lt $fills.Count; $i++) { _EmitCatalegItem $fills[$i] $items ([int[]]($cami + $i)) $fitxer }
    }
    elseif ($tipus -eq 'text') {
        [void]$items.Add([pscustomobject]@{
            Kind = 'intro'; Short = [string]$node.titol
            BodyLines = $body; Children = (New-Object System.Collections.ArrayList)
            Ajuda = $null
            Favorit = (_NodeEsFavorit $node); NoUsat = [bool]$node.nousat; PerDefecte = [bool]$node.perdefecte; Cami = $cami; Fitxer = $fitxer
        })
    }
    else {   # item
        $children = New-Object System.Collections.ArrayList
        $fills = @($node.fills)
        for ($i = 0; $i -lt $fills.Count; $i++) {
            $ch = $fills[$i]
            $cbody = New-Object System.Collections.ArrayList
            foreach ($p in @($ch.cos)) { [void]$cbody.Add((_JsonParaToBodyLine $p)) }
            [void]$children.Add([pscustomobject]@{
                Kind = 'child'; Short = [string]$ch.titol
                BodyLines = $cbody; Children = (New-Object System.Collections.ArrayList)
                Ajuda = (Read-AjudaNode $ch)
                Favorit = (_NodeEsFavorit $ch); NoUsat = [bool]$ch.nousat; PerDefecte = [bool]$ch.perdefecte; Cami = [int[]]($cami + $i); Fitxer = $fitxer
            })
        }
        [void]$items.Add([pscustomobject]@{
            Kind = 'item'; Short = [string]$node.titol
            BodyLines = $body; Children = $children
            Ajuda = (Read-AjudaNode $node)
            Favorit = (_NodeEsFavorit $node); NoUsat = [bool]$node.nousat; PerDefecte = [bool]$node.perdefecte; Cami = $cami; Fitxer = $fitxer
        })
    }
}

# Llegeix un cataleg i retorna el model que espera el motor.
function Read-CatalegJson($json) {
    $fitxer = if ($json -is [string]) { [string]$json } else { '' }
    $o = _LoadEstructuralJson $json
    $sections = New-Object System.Collections.ArrayList
    $secs = @($o.nodes)
    for ($s = 0; $s -lt $secs.Count; $s++) {
        $sec = $secs[$s]
        $items = New-Object System.Collections.ArrayList
        $fills = @($sec.fills)
        for ($i = 0; $i -lt $fills.Count; $i++) { _EmitCatalegItem $fills[$i] $items ([int[]]@($s, $i)) $fitxer }
        [void]$sections.Add([pscustomobject]@{
            Title = [string]$sec.titol; Items = $items
            Favorit = (_NodeEsFavorit $sec); NoUsat = [bool]$sec.nousat; PerDefecte = [bool]$sec.perdefecte; Cami = [int[]]@($s); Fitxer = $fitxer
        })
    }
    $fixed = New-Object System.Collections.ArrayList
    foreach ($p in @($o.intro)) { [void]$fixed.Add((_JsonParaToBodyLine $p)) }
    $introText = if ($fixed.Count -gt 0) { [string]$fixed[0] } else { '' }

    return [pscustomobject]@{
        IntroText      = $introText
        Sections       = $sections
        IsFixedBody    = ($sections.Count -eq 0)
        FixedBodyLines = $fixed.ToArray()
    }
}

# LES LLISTES D'OPCIONS: [OPCIO: nom | | @L20] agafa les opcions de la llista
# "L20" de suport\epigrafs.json (els epigrafs de la L20/2009, la L18/2020 i el
# Decret 112/2010).
#
# PER QUE A PART. La L20/2009 en te mes de 200: dins del text del requeriment,
# l'editor de catalegs i la vista en Word ensenyaven pagines senceres d'opcions.
# S'expandeixen NOMES a Get-ParsedCataleg (els informes, el Pas 3 i el que
# s'exporta al mobil, que per aixo no n'ha de saber res); l'editor i la vista
# llegeixen el JSON tal com es (Read-CatalegJson) i veuen "@L20".
function Read-LlistesOpcions([string]$path) {
    $o = Read-JsonFile $path
    $h = @{}
    if ($null -ne $o -and $null -ne $o.llistes) {
        foreach ($p in $o.llistes.PSObject.Properties) { $h[$p.Name] = @($p.Value.opcions | ForEach-Object { [string]$_ }) }
    }
    return $h
}

# Una llista que no hi es LLANCA: si no, "@L20" sortiria com una opcio mes i
# acabaria escrit a l'informe. PURA.
function _ExpandLlistesText([string]$text, $llistes) {
    if ($text.IndexOf('@') -lt 0) { return $text }
    return [regex]::Replace($text, '\[OPCIO:[^\]]*\]', {
        param($m)
        [regex]::Replace($m.Value, '(?<=\|\s*)@(\w+)(?=\s*[|\]])', {
            param($r)
            $nom = $r.Groups[1].Value
            if (-not $llistes.ContainsKey($nom)) { throw "La llista d'opcions '@$nom' no es a suport\epigrafs.json." }
            return ($llistes[$nom] -join ' | ')
        })
    })
}

# Expandeix les llistes a tots els punts d'un cataleg ja llegit (el canvia).
function Expand-LlistesOpcions($parsed, $llistes) {
    foreach ($sec in @($parsed.Sections)) {
        foreach ($it in @($sec.Items)) {
            foreach ($el in (@($it) + @($it.Children))) {
                for ($i = 0; $i -lt $el.BodyLines.Count; $i++) {
                    $el.BodyLines[$i] = _ExpandLlistesText ([string]$el.BodyLines[$i]) $llistes
                }
            }
        }
    }
    return $parsed
}

# ----------------------------------------------------------------------------
# CONCLUSIONS -> model del motor (HeaderText; Selectable; Always)
# ----------------------------------------------------------------------------
function Read-ConclusionsJson($json, $reportType = $null) {
    $o = _LoadEstructuralJson $json
    $want = if ([string]::IsNullOrWhiteSpace($reportType)) { '' } else { _NormalitzaText $reportType }

    $selectable = New-Object System.Collections.ArrayList
    $always = New-Object System.Collections.ArrayList
    foreach ($n in @($o.nodes)) {
        $tp = [string]$n.tipus
        if ($tp -eq 'seccio') {
            $inGroup = ($want -eq '') -or ((_NormalitzaText $n.titol) -eq $want)
            if ($inGroup) {
                foreach ($c in @($n.fills)) {
                    [void]$selectable.Add([pscustomobject]@{
                        Title = [string]$c.titol; Body = (_JsonParaToBodyLine @($c.cos)[0])
                    })
                }
            }
        } elseif ($tp -eq 'sempre') {
            [void]$always.Add((_JsonParaToBodyLine @($n.cos)[0]))
        }
    }
    $header = if (@($o.intro).Count -gt 0) { _RunsToMarkup (@($o.intro)[0]).runs } else { '' }

    return [pscustomobject]@{
        HeaderText = $header
        Selectable = $selectable.ToArray()
        Always     = $always.ToArray()
    }
}

# ----------------------------------------------------------------------------
# ACT_EXTR -> registres de paragraf { Text; Style } per a Build-ActExtrBlocks
# ----------------------------------------------------------------------------
# El 'tipus' del node determina el marcador ::KIND:: que cal reconstruir a la
# capcalera h2 "[[clau]] ::KIND:: titol". Build-ActExtrBlocks nomes fa servir la
# clau i el ::KIND:: (l'etiqueta la ignora), aixi que la generacio queda identica.
function _ActExtrTipusToken([string]$tipus) {
    switch ($tipus) {
        'subitem'   { return '::CHILD::' }
        'text'      { return '::TEXT::' }
        'nota'      { return '::NOTE::' }
        'etiqueta'  { return '::LABEL::' }
        'capcalera' { return '::HEADER::' }
        'paragraf'  { return '::CONC::' }
        default     { return '' }   # item
    }
}

# Emet (recursivament, en profunditat) els records d'un node ACT_EXTR: la seva
# capcalera h2 reconstruida, el seu cos (normal/url) i despres els seus fills.
function _EmitActExtrRecords($node, $records) {
    $tok = _ActExtrTipusToken ([string]$node.tipus)
    $h2 = '[[' + [string]$node.clau + ']]'
    if ($tok) { $h2 += ' ' + $tok }
    if (-not [string]::IsNullOrEmpty([string]$node.titol)) { $h2 += ' ' + [string]$node.titol }
    [void]$records.Add(@{ Text = $h2; Style = 'h2' })
    foreach ($p in @($node.cos)) {
        $st = if ($p.url) { 'url' } else { 'normal' }
        [void]$records.Add(@{ Text = (_RunsToMarkup $p.runs); Style = $st })
    }
    foreach ($ch in @($node.fills)) { _EmitActExtrRecords $ch $records }
}

function Read-ActExtrRecordsJson($json) {
    $o = _LoadEstructuralJson $json
    $records = New-Object System.Collections.ArrayList
    foreach ($sec in @($o.nodes)) {
        [void]$records.Add(@{ Text = [string]$sec.titol; Style = 'h1' })
        foreach ($node in @($sec.fills)) { _EmitActExtrRecords $node $records }
    }
    return $records
}
