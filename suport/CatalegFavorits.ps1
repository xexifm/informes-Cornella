#requires -Version 5.1
<#
.SYNOPSIS
  Els requeriments FAVORITS: el que surt en VERMELL a les pantalles de tria de
  REQ.

.DESCRIPTION
  L'usuari (desembre 2026): «Vull, en el llistat de requeriments en algun lloc
  discret, marcar aquell requeriment [...] per tal que em surti en vermell [...]
  i així a la propera ja vegi a simple vista aquells requeriments que més
  demano. [...] Si marco una secció sencera que surti en vermell el títol, no
  tots els requeriments.» El primer dia es deien «importants»; l'endema va
  demanar que es diguessin FAVORITS.

  ON ES DESA: al MATEIX node del cataleg ("favorit": true a REQ1.json), i no
  als settings d'aquest PC. Tres motius:
    - viatja amb el cataleg: Actualitzar.bat el puja, el baixen els altres PC i
      arriba al mobil (ExportaDades.ps1 -> docs/dades/cataleg-REQ1.json);
    - va enganxada al requeriment: si se'l reanomena a l'editor, la marca el
      segueix (una llista de titols als settings la perdria en silenci);
    - el cataleg ja es la font de tot el que se sap d'un requeriment.
  Fora de la fitxa d'ajuda ('ajuda'), que te els camps vigilats i no surt mai a
  l'informe: aquesta marca tampoc no hi surt, pero no es part de la fitxa.
  La clau antiga "important" es segueix LLEGINT (_NodeEsFavorit, CatalegJson.ps1).

  ON ES MARCA (els dos llocs "discrets"):
    - CLIC DRET sobre qualsevol linia de l'arbre (seccio, subseccio, punt o
      sub-punt): «Afegir a favorits» / «Treure de favorits».
    - La casella «Favorit» de la finestra de la (i), als punts que en tenen.

  QUI L'ESCRIU: el mateix serialitzador de l'editor (_Ed_JsonDeModel), sobre el
  model de l'editor (_Ed_JsonToModel). Aixi el fitxer queda exactament com si
  s'hagues desat des de l'editor, i el git diff d'una marca es UNA linia.

  LES ALTRES DUES MARQUES (desembre 2026), que van pel mateix cami:
    - NO USAT ("nousat"), en GRIS CLAR. L'usuari: «hi ha requeriments que no
      poso mai. Al igual que puc marcar en vermell els preferits vull poder
      marcar en un gris claret aquells que no uso mai». Es contrari de favorit:
      posar-ne una treu l'altra. Al reves que el vermell, el gris d'una SECCIO
      s'estén a tot el que hi ha a dins (si no la fa servir mai, no la vol veure;
      el vermell no, perque una seccio sencera en vermell no destaca res), menys
      el que hi hagi marcat com a favorit.
    - PER DEFECTE ("perdefecte"): surt ja marcat a la documentacio (ABANS i DESPRES)
      de Llicencia. Nomes hi es al menu d'aquelles pantalles.

  Funcions pures (es proven a Linux): Test-ElementMarca, Test-ElementFavorit,
  _ColorMarca, _TitolElement, _CatalegNodeDeCami, _ContenidorDeCataleg i
  Set-CatalegMarca (sobre un fitxer). La part de pantalla (_PintaArbre,
  Add-MenuFavorit) nomes a Windows.
#>

# Propietat de l'element (Read-CatalegJson) -> clau del node al .json.
$Script:CatalegMarques = @{ Favorit = 'favorit'; NoUsat = 'nousat'; PerDefecte = 'perdefecte' }
# Marques que no poden conviure: posar-ne una treu l'altra.
$Script:CatalegMarcaContraria = @{ Favorit = 'NoUsat'; NoUsat = 'Favorit' }

# Es la marca d'aquest element? Admet qualsevol cosa (un element del cataleg,
# un punt de Llicencia, $null) i no peta mai: a les pantalles s'hi pregunta per
# cada node de l'arbre.
function Test-ElementMarca($el, [string]$marca) {
    if ($null -eq $el) { return $false }
    $p = $el.PSObject.Properties[$marca]
    if ($null -eq $p) { return $false }
    return [bool]$p.Value
}
function Test-ElementFavorit($el) { return (Test-ElementMarca $el 'Favorit') }

# DE QUIN COLOR es un element: 'favorit' (vermell), 'nousat' (gris) o ''. PURA.
# $grisPare: el contenidor (seccio, subseccio o punt) es veu gris. El gris
# s'hereta i el vermell no. Un favorit dins d'una seccio grisa segueix vermell.
function _ColorMarca($el, [bool]$grisPare = $false) {
    if (Test-ElementMarca $el 'Favorit') { return 'favorit' }
    if ($grisPare -or (Test-ElementMarca $el 'NoUsat')) { return 'nousat' }
    return ''
}

# ----------------------------------------------------------------------------
# EL FILTRE PER MARQUES: favorits / normals / no habituals (desembre 2026)
# ----------------------------------------------------------------------------
# L'usuari vol triar quins veu a TOT ARREU on es marquen requeriments, i que es
# recordi. Un sol filtre per a totes les pantalles d'aquest ordinador
# (filtre-requeriments.json, a LOCALAPPDATA); el mobil te el seu (localStorage,
# docs/marques.js, que repeteix aquestes regles: passaMarca). Les regles:
#   - EL QUE ESTA MARCAT ES VEU SEMPRE (ho fa cada pantalla): si no, hi hauria
#     punts a l'informe que no es veuen enlloc.
#   - El que hi ha dins d'una seccio FAVORITA entra amb els favorits, encara que
#     es pinti en negre: l'usuari marca seccions senceres, i filtrar per favorits
#     i trobar-les buides no serviria de res. Els grisos de dins, no.
#   - Cap casella marcada es com totes: una llista buida no la vol ningu.

# La classe d'un element ('favorit', 'normal', 'nousat') i si penja d'un
# favorit. $ancestres: seccio, subseccio, punt... de fora cap a dins. PURA.
function _ClasseMarca($el, $ancestres = @()) {
    $gris = $false; $fav = $false
    foreach ($a in @($ancestres)) {
        if ($null -eq $a) { continue }
        $c = _ColorMarca $a $gris
        $gris = ($c -eq 'nousat')
        if ($c -eq 'favorit') { $fav = $true } elseif ($gris) { $fav = $false }
    }
    $c = _ColorMarca $el $gris
    if ($c -eq '') { $c = 'normal' }
    return @{ Classe = $c; Fav = $fav }
}

# Filtra alguna cosa? (Ni totes ni cap.) PURA.
function _FiltreMarquesActiu($f) {
    if ($null -eq $f) { return $false }
    $n = @(@('Favorit', 'Normal', 'NoUsat') | Where-Object { [bool]$f[$_] }).Count
    return ($n -gt 0 -and $n -lt 3)
}

# PURA.
function _PassaFiltreMarques($el, $ancestres, $f) {
    if (-not (_FiltreMarquesActiu $f)) { return $true }
    $m = _ClasseMarca $el $ancestres
    switch ($m.Classe) {
        'favorit' { return [bool]$f['Favorit'] }
        'nousat'  { return [bool]$f['NoUsat'] }
    }
    return ([bool]$f['Normal'] -or ($m.Fav -and [bool]$f['Favorit']))
}

function _FiltreMarquesPath { return [string](Join-Path $Script:SettingsDir 'filtre-requeriments.json') }

# El filtre recordat (tot marcat si encara no n'hi ha cap).
function Get-FiltreMarques {
    if ($null -eq $Script:FiltreMarques) {
        $f = @{ Favorit = $true; Normal = $true; NoUsat = $true }
        $o = Read-JsonFile (_FiltreMarquesPath)
        if ($null -ne $o) { foreach ($k in @('Favorit', 'Normal', 'NoUsat')) { if ($null -ne $o.$k) { $f[$k] = [bool]$o.$k } } }
        $Script:FiltreMarques = $f
    }
    return $Script:FiltreMarques
}

function Set-FiltreMarques([bool]$favorit, [bool]$normal, [bool]$noUsat) {
    $Script:FiltreMarques = @{ Favorit = $favorit; Normal = $normal; NoUsat = $noUsat }
    # Si no es pot desar, el filtre val igual fins que es tanqui el programa.
    try { Write-JsonFile (_FiltreMarquesPath) $Script:FiltreMarques } catch { }
}

# El titol amb que el cataleg coneix l'element: les seccions el porten a
# .Title i la resta a .Short. Serveix per comprovar que el cami encara apunta al
# node bo abans d'escriure-hi.
function _TitolElement($el) {
    if ($null -eq $el) { return '' }
    $p = $el.PSObject.Properties['Title']
    if ($null -ne $p) { return [string]$p.Value }
    return [string]$el.Short
}

# El node del MODEL DE L'EDITOR (hashtables amb 'fills') al final d'un cami
# d'index. $null si el cami no hi cap (el cataleg ha canviat). PURA.
function _CatalegNodeDeCami($nodes, [int[]]$cami) {
    if ($null -eq $cami -or $cami.Count -eq 0) { return $null }
    $llista = @($nodes)
    $node = $null
    foreach ($i in $cami) {
        if ($i -lt 0 -or $i -ge $llista.Count) { return $null }
        $node = $llista[$i]
        $llista = @($node.fills)
    }
    return $node
}

# Escriu (o treu) la marca al fitxer. Torna @{ Ok; Error }.
#
# ES COMPROVA EL TITOL abans d'escriure: el cami es el de quan es va llegir el
# cataleg, i si mentrestant algu l'ha editat (o ha arribat una versio nova amb
# l'Actualitzar.bat), el mateix cami pot apuntar a un ALTRE requeriment. Val
# mes no marcar res que marcar el que no toca.
#
# Copia .bak al costat, com l'editor, i escriptura atomica (Write-JsonText).
function Set-CatalegMarca([string]$fitxer, [int[]]$cami, [string]$titol, [bool]$valor, [string]$marca = 'Favorit') {
    $clau = [string]$Script:CatalegMarques[$marca]
    if ($clau -eq '') { return @{ Ok = $false; Error = "Marca desconeguda: $marca" } }
    if ([string]::IsNullOrWhiteSpace($fitxer) -or -not (Test-Path -LiteralPath $fitxer)) {
        return @{ Ok = $false; Error = "No trobo el fitxer del cataleg ($fitxer)." }
    }
    try {
        $o = Read-JsonFile $fitxer
        if ($null -eq $o) { return @{ Ok = $false; Error = "No s'ha pogut llegir $fitxer." } }
        $model = _Ed_JsonToModel $o
        $node = _CatalegNodeDeCami $model.nodes $cami
        if ($null -eq $node -or [string]$node.titol -ne $titol) {
            return @{ Ok = $false; Error = ("El cataleg ha canviat des que s'ha obert aquesta pantalla " +
                "i no s'ha marcat res. Torna a entrar al pas i torna-ho a provar.") }
        }
        if ([bool]$node[$clau] -eq $valor) { return @{ Ok = $true; Error = '' } }
        $node[$clau] = $valor
        if ($valor -and $Script:CatalegMarcaContraria.ContainsKey($marca)) {
            $node[[string]$Script:CatalegMarques[$Script:CatalegMarcaContraria[$marca]]] = $false
        }
        $json = _Ed_JsonDeModel $model
        # El mateix control que fa l'editor abans de desar: el lector ho ha de
        # poder llegir. No pot fallar per una marca, pero si fallés, el cataleg
        # no s'ha de tocar.
        [void](Read-CatalegJson ($json | ConvertFrom-Json))
        Copy-Item -LiteralPath $fitxer -Destination ($fitxer + '.bak') -Force
        Write-JsonText $fitxer $json
        return @{ Ok = $true; Error = '' }
    } catch {
        return @{ Ok = $false; Error = [string]$_.Exception.Message }
    }
}

# Marca o desmarca un element del cataleg (el que torna Read-CatalegJson) i, si
# s'ha pogut desar, actualitza l'element en memoria: la pantalla el repinta i
# els altres passos de la mateixa sessio el veuen igual.
function Set-ElementMarca($el, [string]$marca, [bool]$valor) {
    if ($null -eq $el -or $null -eq $el.PSObject.Properties['Cami']) {
        return @{ Ok = $false; Error = 'Aquesta linia no es un requeriment del cataleg.' }
    }
    $r = Set-CatalegMarca ([string]$el.Fitxer) ([int[]]$el.Cami) (_TitolElement $el) $valor $marca
    if ($r.Ok) {
        $el | Add-Member -NotePropertyName $marca -NotePropertyValue $valor -Force
        if ($valor -and $Script:CatalegMarcaContraria.ContainsKey($marca)) {
            $el | Add-Member -NotePropertyName ([string]$Script:CatalegMarcaContraria[$marca]) -NotePropertyValue $false -Force
        }
    }
    return $r
}
function Set-ElementFavorit($el, [bool]$valor) { return (Set-ElementMarca $el 'Favorit' $valor) }

# La SECCIO (o la subseccio) del cataleg amb aquest titol. Per a les pantalles
# que agrupen per titol i no guarden l'objecte (la documentacio de Llicencia).
# $null si no hi es. PURA.
function _ContenidorDeCataleg($parsed, [string]$seccio, [string]$subseccio = '') {
    if ($null -eq $parsed -or [string]::IsNullOrWhiteSpace($seccio)) { return $null }
    foreach ($sec in @($parsed.Sections)) {
        if ([string]$sec.Title -ne $seccio) { continue }
        if ([string]::IsNullOrWhiteSpace($subseccio)) { return $sec }
        foreach ($el in @($sec.Items)) {
            if ($el.Kind -eq 'subsection' -and [string]$el.Short -eq $subseccio) { return $el }
        }
        return $null
    }
    return $null
}

# ----------------------------------------------------------------------------
# PANTALLA (nomes Windows)
# ----------------------------------------------------------------------------

# El vermell. Fosc, no el Red pur: sobre blanc i en lletra de 9 punts el Red es
# llegeix malament, i el que es vol es que salti a la vista, no que enlluerni.
function _ColorFavorit { return [System.Drawing.Color]::FromArgb(192, 0, 0) }

# El gris clar dels que no s'usen mai: s'ha de poder llegir, pero de reull.
function _ColorNoUsat { return [System.Drawing.Color]::FromArgb(170, 170, 170) }

# Pinta un node i tot el que hi penja. L'element es a .Tag.Ref.
function _PintaNode($node, [bool]$grisPare) {
    $el = if ($null -ne $node.Tag) { $node.Tag.Ref } else { $null }
    $c = _ColorMarca $el $grisPare
    $node.ForeColor = switch ($c) {
        'favorit' { _ColorFavorit }
        'nousat'  { _ColorNoUsat }
        default   { [System.Drawing.Color]::Empty }
    }
    foreach ($f in $node.Nodes) { _PintaNode $f ($c -eq 'nousat') }
}

# TOT L'ARBRE, en acabar de muntar-lo i cada cop que canvia una marca: el gris
# d'una seccio arriba als seus punts, o sigui que repintar nomes el node no val.
function _PintaArbre($tv) {
    if ($null -eq $tv) { return }
    $tv.BeginUpdate()
    try { foreach ($n in $tv.Nodes) { _PintaNode $n $false } } finally { $tv.EndUpdate() }
}

# El text de cada opcio del menu. Un sol lloc.
function _TextMenuMarca([string]$marca, [bool]$jaHoEs) {
    switch ($marca) {
        'Favorit'    { if ($jaHoEs) { return 'Treure de favorits' }; return 'Afegir a favorits (en vermell)' }
        'NoUsat'     { if ($jaHoEs) { return 'Treure de "no l''uso mai"' }; return 'No l''uso mai (en gris)' }
        'PerDefecte' { if ($jaHoEs) { return 'Que NO surti marcat per defecte' }; return 'Que surti marcat per defecte' }
    }
    return ''
}

# Canvia la marca i repinta l'arbre. Si no s'ha pogut desar, ho diu: una marca
# que no es desa i que l'usuari creu feta es pitjor que cap.
function Switch-NodeMarca($node, [string]$marca, [bool]$valor) {
    if ($null -eq $node -or $null -eq $node.Tag) { return $false }
    $r = Set-ElementMarca $node.Tag.Ref $marca $valor
    if (-not $r.Ok) {
        [System.Windows.Forms.MessageBox]::Show(("No s'ha pogut desar la marca.`n`n" + [string]$r.Error),
            'Marques dels requeriments', 'OK', 'Warning') | Out-Null
        return $false
    }
    _PintaArbre $node.TreeView
    return $true
}

# L'opcio de la finestra de la (i) per a un node: el que necessita Show-Ajuda
# per pintar la casella «Favorit» i desar-la. $null si el node no es d'un
# cataleg (punts propis de Llicencia): llavors la finestra no la posa.
function Get-OpcioFavorit($node) {
    if ($null -eq $node -or $null -eq $node.Tag) { return $null }
    $el = $node.Tag.Ref
    if ($null -eq $el -or $null -eq $el.PSObject.Properties['Cami']) { return $null }
    $nodeAquest = $node
    return @{
        Valor  = (Test-ElementFavorit $el)
        Canvia = { param([bool]$v) return (Switch-NodeMarca $nodeAquest 'Favorit' $v) }.GetNewClosure()
    }
}

# LES TRES CASELLES DEL FILTRE, per a qualsevol pantalla on es triin requeriments.
# $onChange: el que torna a muntar la llista (que ja llegeix Get-FiltreMarques).
function Add-FiltreMarques($parent, [int]$x, [int]$y, [scriptblock]$onChange) {
    $f = Get-FiltreMarques
    $pan = New-Object System.Windows.Forms.FlowLayoutPanel
    $pan.Location = New-Object System.Drawing.Point($x, $y)
    $pan.AutoSize = $true; $pan.AutoSizeMode = 'GrowAndShrink'; $pan.WrapContents = $false
    $lb = New-Object System.Windows.Forms.Label
    $lb.Text = 'Mostra:'; $lb.AutoSize = $true
    $lb.Margin = New-Object System.Windows.Forms.Padding(0, 4, 6, 0)
    [void]$pan.Controls.Add($lb)
    $cbs = @{}
    foreach ($d in @(@{ K = 'Favorit'; T = 'Favorits' }, @{ K = 'Normal'; T = 'Normals' }, @{ K = 'NoUsat'; T = 'No habituals' })) {
        $cb = New-Object System.Windows.Forms.CheckBox
        $cb.Text = [string]$d.T; $cb.AutoSize = $true
        $cb.Checked = [bool]$f[[string]$d.K]
        $cb.Margin = New-Object System.Windows.Forms.Padding(0, 2, 10, 0)
        if ($d.K -eq 'Favorit') { $cb.ForeColor = _ColorFavorit }
        # Una mica mes fosc que el gris de l'arbre: aqui s'ha de llegir.
        if ($d.K -eq 'NoUsat') { $cb.ForeColor = [System.Drawing.Color]::FromArgb(130, 130, 130) }
        [void]$pan.Controls.Add($cb)
        $cbs[[string]$d.K] = $cb
    }
    $canvia = {
        Set-FiltreMarques ([bool]$cbs.Favorit.Checked) ([bool]$cbs.Normal.Checked) ([bool]$cbs.NoUsat.Checked)
        & $onChange
    }.GetNewClosure()
    foreach ($cb in @($cbs.Values)) { $cb.add_CheckedChanged($canvia) }
    [void]$parent.Controls.Add($pan)
    return $pan
}

# EL MENU DEL CLIC DRET, per a qualsevol arbre de requeriments. L'element de
# cada node es a $node.Tag.Ref (l'objecte del cataleg); un node sense Ref, o amb
# un Ref que no ve d'un cataleg, no obre cap menu.
#
# El node es busca A SOTA DEL PUNTER en obrir el menu, no al SelectedNode: un
# TreeView no selecciona el node amb el boto dret, i el menu sortiria sobre el
# que hi hagues seleccionat abans. Amb la tecla de menu (el punter fora de
# l'arbre), si que es el seleccionat.
#
# -PerDefecte: a mes, «Que surti marcat per defecte» (nomes la documentacio
# de Llicencia, i nomes als PUNTS: una seccio no es marca sola).
function Add-MenuFavorit($tv, [switch]$PerDefecte) {
    $menu = New-Object System.Windows.Forms.ContextMenuStrip
    $estat = @{ Node = $null }
    $marques = @('Favorit', 'NoUsat')
    if ($PerDefecte) { $marques += 'PerDefecte' }
    $opcions = @{}
    foreach ($m in $marques) {
        $item = New-Object System.Windows.Forms.ToolStripMenuItem
        $item.Tag = $m
        $item.add_Click({
            param($sender, $e)
            $n = $estat.Node
            if ($null -eq $n) { return }
            $m = [string]$sender.Tag
            [void](Switch-NodeMarca $n $m (-not (Test-ElementMarca $n.Tag.Ref $m)))
        }.GetNewClosure())
        [void]$menu.Items.Add($item)
        $opcions[$m] = $item
    }
    $menu.add_Opening({
        param($sender, $e)
        $pt = $tv.PointToClient([System.Windows.Forms.Cursor]::Position)
        if ($tv.ClientRectangle.Contains($pt)) {
            # Amb el ratoli: el node de sota, i cap menu si es una zona buida.
            $n = $tv.GetNodeAt($pt)
            if ($null -eq $n) { $e.Cancel = $true; return }
            $tv.SelectedNode = $n
        } else {
            $n = $tv.SelectedNode   # amb la tecla de menu
        }
        $el = if ($null -ne $n -and $null -ne $n.Tag) { $n.Tag.Ref } else { $null }
        if ($null -eq $el -or $null -eq $el.PSObject.Properties['Cami']) { $e.Cancel = $true; return }
        $estat.Node = $n
        foreach ($m in @($opcions.Keys)) { $opcions[$m].Text = _TextMenuMarca $m (Test-ElementMarca $el $m) }
        if ($opcions.ContainsKey('PerDefecte')) { $opcions['PerDefecte'].Visible = ([string]$n.Tag.Kind -eq 'Item') }
    }.GetNewClosure())
    $tv.ContextMenuStrip = $menu
}
