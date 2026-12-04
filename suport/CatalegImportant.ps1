#requires -Version 5.1
<#
.SYNOPSIS
  Les marques IMPORTANT dels requeriments: el que surt en VERMELL a les
  pantalles de tria de REQ.

.DESCRIPTION
  L'usuari (desembre 2026): «Vull, en el llistat de requeriments en algun lloc
  discret, marcar aquell requeriment com a important per tal que em surti en
  vermell [...] i així a la propera ja vegi a simple vista aquells requeriments
  que més demano. [...] Si marco com a important una secció sencera que surti
  en vermell el títol, no tots els requeriments.»

  ON ES DESA: al MATEIX node del cataleg ("important": true a REQ1.json), i no
  als settings d'aquest PC. Tres motius:
    - viatja amb el cataleg: Actualitzar.bat el puja i el baixen els altres PC;
    - va enganxada al requeriment: si se'l reanomena a l'editor, la marca el
      segueix (una llista de titols als settings la perdria en silenci);
    - el cataleg ja es la font de tot el que se sap d'un requeriment.
  Fora de la fitxa d'ajuda ('ajuda'), que te els camps vigilats i no surt mai a
  l'informe: aquesta marca tampoc no hi surt, pero no es part de la fitxa.

  ON ES MARCA (els dos llocs "discrets"):
    - CLIC DRET sobre qualsevol linia de l'arbre (seccio, subseccio, punt o
      sub-punt): «Marcar com a important» / «Treure la marca d'important».
    - La casella «Important» de la finestra de la (i), als punts que en tenen.

  QUI L'ESCRIU: el mateix serialitzador de l'editor (_Ed_JsonDeModel), sobre el
  model de l'editor (_Ed_JsonToModel). Aixi el fitxer queda exactament com si
  s'hagues desat des de l'editor, i el git diff d'una marca es UNA linia.

  Funcions pures (es proven a Linux): Test-ElementImportant, _TitolElement,
  _CatalegNodeDeCami, _ContenidorDeCataleg i Set-CatalegImportant (sobre un
  fitxer). La part de pantalla (_PintaImportant, Add-MenuImportant) nomes a
  Windows.
#>

# Es la marca d'aquest element? Admet qualsevol cosa (un element del cataleg,
# un punt de Llicencia, $null) i no peta mai: a les pantalles s'hi pregunta per
# cada node de l'arbre.
function Test-ElementImportant($el) {
    if ($null -eq $el) { return $false }
    $p = $el.PSObject.Properties['Important']
    if ($null -eq $p) { return $false }
    return [bool]$p.Value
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
function Set-CatalegImportant([string]$fitxer, [int[]]$cami, [string]$titol, [bool]$valor) {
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
        if ([bool]$node.important -eq $valor) { return @{ Ok = $true; Error = '' } }
        $node.important = $valor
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
function Set-ElementImportant($el, [bool]$valor) {
    if ($null -eq $el -or $null -eq $el.PSObject.Properties['Cami']) {
        return @{ Ok = $false; Error = 'Aquesta linia no es un requeriment del cataleg.' }
    }
    $r = Set-CatalegImportant ([string]$el.Fitxer) ([int[]]$el.Cami) (_TitolElement $el) $valor
    if ($r.Ok) { $el.Important = $valor }
    return $r
}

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
function _ColorImportant { return [System.Drawing.Color]::FromArgb(192, 0, 0) }

function _PintaImportant($node, [bool]$important) {
    if ($null -eq $node) { return }
    $node.ForeColor = if ($important) { _ColorImportant } else { [System.Drawing.Color]::Empty }
}

# El text del menu i de la casella. Un sol lloc.
function _TextMenuImportant([bool]$jaHoEs) {
    if ($jaHoEs) { return "Treure la marca d'important" }
    return 'Marcar com a important (en vermell)'
}

# Canvia la marca i repinta el node. Si no s'ha pogut desar, ho diu: una marca
# que no es desa i que l'usuari creu feta es pitjor que cap.
function Switch-NodeImportant($node, [bool]$valor, $owner = $null) {
    if ($null -eq $node -or $null -eq $node.Tag) { return $false }
    $el = $node.Tag.Ref
    $r = Set-ElementImportant $el $valor
    if (-not $r.Ok) {
        [System.Windows.Forms.MessageBox]::Show(("No s'ha pogut desar la marca.`n`n" + [string]$r.Error),
            'Important', 'OK', 'Warning') | Out-Null
        return $false
    }
    _PintaImportant $node $valor
    return $true
}

# L'opcio de la finestra de la (i) per a un node: el que necessita Show-Ajuda
# per pintar la casella «Important» i desar-la. $null si el node no es d'un
# cataleg (punts propis de Llicencia): llavors la finestra no la posa.
function Get-OpcioImportant($node, $owner = $null) {
    if ($null -eq $node -or $null -eq $node.Tag) { return $null }
    $el = $node.Tag.Ref
    if ($null -eq $el -or $null -eq $el.PSObject.Properties['Cami']) { return $null }
    $nodeAquest = $node
    $ownerAquest = $owner
    return @{
        Valor  = (Test-ElementImportant $el)
        Canvia = { param([bool]$v) return (Switch-NodeImportant $nodeAquest $v $ownerAquest) }.GetNewClosure()
    }
}

# EL MENU DEL CLIC DRET, per a qualsevol arbre de requeriments. L'element de
# cada node es a $node.Tag.Ref (l'objecte del cataleg); un node sense Ref, o amb
# un Ref que no ve d'un cataleg, no obre cap menu.
#
# El node es busca A SOTA DEL PUNTER en obrir el menu, no al SelectedNode: un
# TreeView no selecciona el node amb el boto dret, i el menu sortiria sobre el
# que hi hagues seleccionat abans. Amb la tecla de menu (el punter fora de
# l'arbre), si que es el seleccionat.
function Add-MenuImportant($tv, $owner = $null) {
    $menu = New-Object System.Windows.Forms.ContextMenuStrip
    $item = New-Object System.Windows.Forms.ToolStripMenuItem
    [void]$menu.Items.Add($item)
    $estat = @{ Node = $null }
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
        $item.Text = _TextMenuImportant (Test-ElementImportant $el)
    }.GetNewClosure())
    $item.add_Click({
        $n = $estat.Node
        if ($null -eq $n) { return }
        [void](Switch-NodeImportant $n (-not (Test-ElementImportant $n.Tag.Ref)) $owner)
    }.GetNewClosure())
    $tv.ContextMenuStrip = $menu
}
