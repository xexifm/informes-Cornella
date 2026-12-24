#requires -Version 5.1
<#
.SYNOPSIS
  Les dues pantalles de TRIA de l'assistent: les deficiencies i les conclusions.

.DESCRIPTION
  - Select-Items (Pas 3): arbre amb caselles i filtre de text sobre el cataleg.
    L'estructura ($sections) es manté a part i l'arbre es reconstrueix quan
    canvia el filtre, conservant el que ja tenies marcat.
  - Select-Conclusions (Pas 5): tria de conclusions, amb els camps
    [CAMP:]/[OPCIO:] incrustats dins del mateix text.

  Ve de Motor.ps1. Es dot-sourceja des d'alli: mateix ambit, mateix
  comportament.
#>

# ----------------------------------------------------------------------------
# Step 3 (UI) - TreeView amb filtre + checkboxes
# ----------------------------------------------------------------------------
# Helpers per al filtre del TreeView. Es manté l'estructura $sections a part i
# es reconstrueix el tree quan canvia el filtre, preservant els check states.

function _TextMatches($text, $needle) {
    if ([string]::IsNullOrEmpty($needle)) { return $true }
    if ($null -eq $text) { return $false }
    return $text.ToLower().Contains($needle.ToLower())
}

# EL PAS 3 NO TE TOOLTIP. Aqui hi havia _GetItemTooltip, que ensenyava el text
# del requeriment en passar-hi el ratolí per sobre, retallat a 600 caracters.
# S'ha tret: amb 254 punts a l'arbre, el globus saltava tota l'estona mentre
# baixaves la llista i tapava justament els punts del costat. El text del
# requeriment ja es veu SENCER al panell de la dreta en marcar-lo, que es on
# s'ha de llegir, i el criteri per decidir si s'ha de requerir viu a la fitxa
# d'ajuda (boto (i)). Les tooltips que queden al programa son les dels BOTONS,
# que expliquen que fa un control i no repeteixen contingut.

# Quina imatge li toca a un node de l'arbre: la (i) si el requeriment porta
# fitxa d'ajuda, i la buida si no. PURA (torna un index), i per aixo es pot
# provar sense finestres.
function _AjudaImgIndex($el) {
    if ($null -eq $el) { return $Script:AjudaImgBuida }
    if ($null -eq $el.Ajuda) { return $Script:AjudaImgBuida }
    return $Script:AjudaImgInfo
}

# QUE SE'N VEU D'UNA SECCIO amb el text del filtre ($needle) i el filtre per
# marques ($marques, CatalegFavorits.ps1). PURA. Torna les linies en ordre:
# @{ Kind = 'Subsection'|'Item'; El; ChildShows; ShowMe }.
#
# El que ja esta marcat passa sempre el filtre per marques, i els fills segueixen
# el seu punt (menys els grisos): un punt a mitges enganyaria.
function _ArbreVisible($sec, [string]$needle, $checkStates, $marques) {
    $secMatches = _TextMatches $sec.Title $needle
    $filtra = _FiltreMarquesActiu $marques
    $out = New-Object System.Collections.ArrayList
    $sub = $null; $liniaSub = $null
    foreach ($el in $sec.Items) {
        if ($el.Kind -eq 'subsection') {
            $sub = $el
            $liniaSub = @{ Kind = 'Subsection'; El = $el; ChildShows = @(); ShowMe = ($secMatches -or (_TextMatches $el.Short $needle)) }
            # Amb el filtre per marques, una subseccio sense res a dins no surt.
            if ($filtra) { $liniaSub.ShowMe = $false }
            [void]$out.Add($liniaSub)
            continue
        }
        if ($el.Kind -eq 'intro') { continue }  # mai al TreeView

        $itemMatches = _TextMatches $el.Short $needle
        $itPassa = (-not $filtra) -or [bool]$checkStates[(_ItemKey $sec.Title $el.Short)] -or (_PassaFiltreMarques $el @($sec, $sub) $marques)
        $fills = New-Object System.Collections.ArrayList
        foreach ($ch in $el.Children) {
            if (-not ($secMatches -or $itemMatches -or (_TextMatches $ch.Short $needle))) { continue }
            if ($filtra -and -not [bool]$checkStates[(_ItemKey $sec.Title $el.Short $ch.Short)] -and
                -not (_PassaFiltreMarques $ch @($sec, $sub, $el) $marques) -and
                -not ($itPassa -and (_ClasseMarca $ch @($sec, $sub, $el)).Classe -ne 'nousat')) { continue }
            [void]$fills.Add($ch)
        }
        if (($itPassa -and ($secMatches -or $itemMatches)) -or $fills.Count -gt 0) {
            [void]$out.Add(@{ Kind = 'Item'; El = $el; ChildShows = $fills; ShowMe = $true })
            if ($filtra -and $null -ne $liniaSub) { $liniaSub.ShowMe = $true }
        }
    }
    return ,$out
}

# Reconstrueix el TreeView segons el text de filtre. Preserva check states
# (passats en una hashtable [key] -> bool) i els actualitza durant la construccio.
# Bloquegem la propagacio automatica de check durant el rebuild perque
# marcar nodes programmaticament dispara l'event AfterCheck.
function _RebuildTree($tv, $sections, $needle, $checkStates) {
    $marques = Get-FiltreMarques
    $filtraMarques = _FiltreMarquesActiu $marques
    $tv.BeginUpdate()
    $script:_propagating = $true
    try {
        $tv.Nodes.Clear()
        foreach ($sec in $sections) {
            $secMatches = _TextMatches $sec.Title $needle

            $itemNodesToAdd = _ArbreVisible $sec $needle $checkStates $marques

            # Si el filtre no es buit i no hi ha cap item/subsection visible,
            # ometem la seccio del tot (tret que el titol de la seccio matchi).
            $anyChild = $false
            foreach ($n in $itemNodesToAdd) { if ($n.ShowMe) { $anyChild = $true; break } }
            if (-not $anyChild -and (-not $secMatches -or $filtraMarques)) { continue }

            $secNode = New-Object System.Windows.Forms.TreeNode($sec.Title)
            $secNode.Tag = @{ Kind = 'Section'; Ref = $sec; Key = $sec.Title }
            $secNode.NodeFont = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
            $secNode.ImageIndex = $Script:AjudaImgBuida; $secNode.SelectedImageIndex = $Script:AjudaImgBuida
            $stKey = "SECT::$($sec.Title)"
            if ($checkStates.ContainsKey($stKey)) { $secNode.Checked = $checkStates[$stKey] }
            [void]$tv.Nodes.Add($secNode)

            $container = $secNode
            foreach ($n in $itemNodesToAdd) {
                if (-not $n.ShowMe) { continue }
                if ($n.Kind -eq 'Subsection') {
                    $subNode = New-Object System.Windows.Forms.TreeNode($n.El.Short)
                    $subNode.Tag = @{ Kind = 'Subsection'; Ref = $n.El }
                    $subNode.NodeFont = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Underline)
                    $subNode.ImageIndex = $Script:AjudaImgBuida; $subNode.SelectedImageIndex = $Script:AjudaImgBuida
                    [void]$secNode.Nodes.Add($subNode)
                    $container = $subNode
                    continue
                }
                # Item. NodeFont explicit (regular) perque el font base del
                # TreeView es negreta (vegeu nota a Select-Items) i no volem
                # que els items surtin en negreta ni que es retallin.
                $itNode = New-Object System.Windows.Forms.TreeNode($n.El.Short)
                $itNode.Tag = @{ Kind = 'Item'; Ref = $n.El; SectionTitle = $sec.Title }
                $itNode.NodeFont = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Regular)
                $idx = _AjudaImgIndex $n.El
                $itNode.ImageIndex = $idx; $itNode.SelectedImageIndex = $idx
                $itKey = (_ItemKey $sec.Title $n.El.Short)
                if ($checkStates.ContainsKey($itKey)) { $itNode.Checked = $checkStates[$itKey] }
                [void]$container.Nodes.Add($itNode)
                foreach ($ch in $n.ChildShows) {
                    $chNode = New-Object System.Windows.Forms.TreeNode($ch.Short)
                    $chNode.Tag = @{ Kind = 'Child'; Ref = $ch; SectionTitle = $sec.Title; ParentShort = $n.El.Short }
                    $chNode.NodeFont = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Regular)
                    $cidx = _AjudaImgIndex $ch
                    $chNode.ImageIndex = $cidx; $chNode.SelectedImageIndex = $cidx
                    $chKey = (_ItemKey $sec.Title $n.El.Short $ch.Short)
                    if ($checkStates.ContainsKey($chKey)) { $chNode.Checked = $checkStates[$chKey] }
                    [void]$itNode.Nodes.Add($chNode)
                }
            }
            $secNode.ExpandAll()
        }
        # Els favorits en vermell i els que no s'usen mai en gris
        # (CatalegFavorits.ps1), amb l'arbre ja muntat.
        _PintaArbre $tv
    } finally {
        $script:_propagating = $false
        $tv.EndUpdate()
    }
}

# Recorre el TreeView i llegeix tots els check states en una hashtable.
function _CollectCheckStates($tv, $checkStates) {
    foreach ($secNode in $tv.Nodes) {
        $secTitle = $secNode.Tag.Ref.Title
        $checkStates["SECT::$secTitle"] = [bool]$secNode.Checked
        foreach ($node in $secNode.Nodes) {
            $kind = $node.Tag.Kind
            if ($kind -eq 'Subsection') {
                foreach ($itNode in $node.Nodes) {
                    $itShort = $itNode.Tag.Ref.Short
                    $checkStates[(_ItemKey $secTitle $itShort)] = [bool]$itNode.Checked
                    foreach ($chNode in $itNode.Nodes) {
                        $checkStates[(_ItemKey $secTitle $itShort $chNode.Tag.Ref.Short)] = [bool]$chNode.Checked
                    }
                }
            } elseif ($kind -eq 'Item') {
                $itShort = $node.Tag.Ref.Short
                $checkStates[(_ItemKey $secTitle $itShort)] = [bool]$node.Checked
                foreach ($chNode in $node.Nodes) {
                    $checkStates[(_ItemKey $secTitle $itShort $chNode.Tag.Ref.Short)] = [bool]$chNode.Checked
                }
            }
        }
    }
}

function Select-Items {
    # $permetreBuit: a Llicencia el bloc 'Projecte' pot no tenir cap punt (hi ha
    # activitats sense cap deficiencia de projecte) i no s'ha de bloquejar el pas.
    param($sections, $preloadSelectedKeys = $null, $fields = $null, $preloadValues = $null,
          [bool]$permetreBuit = $false)
    if ($null -eq $fields) { $fields = [ordered]@{} }

    $form = _NewForm
    $form.Text = 'Pas 3 - Seleccio de deficiencies'
    $form.Size = New-Object System.Drawing.Size(1180, 818)
    $form.StartPosition = 'CenterScreen'

    # Espai reservat a dalt per la banda de marca + barra de passos.
    $topOffset = 78

    # Filtre (textbox al capdamunt). Cada vegada que canvia, es reconstrueix
    # el TreeView amb nomes les coincidencies. Els check states es preserven.
    $lblFilter = New-Object System.Windows.Forms.Label
    $lblFilter.Text = 'Filtre:'
    $lblFilter.Location = New-Object System.Drawing.Point(10, (14 + $topOffset))
    $lblFilter.AutoSize = $true
    $form.Controls.Add($lblFilter)

    $tbFilter = New-Object System.Windows.Forms.TextBox
    $tbFilter.Location = New-Object System.Drawing.Point(60, (10 + $topOffset))
    $tbFilter.Size = New-Object System.Drawing.Size(400, 22)
    $tbFilter.Anchor = 'Top, Left'
    $form.Controls.Add($tbFilter)

    $btnClear = New-Object System.Windows.Forms.Button
    $btnClear.Text = 'Esborra'
    $btnClear.Location = New-Object System.Drawing.Point(465, (9 + $topOffset))
    $btnClear.Size = New-Object System.Drawing.Size(70, 24)
    $btnClear.add_Click({ $tbFilter.Text = '' })
    $form.Controls.Add($btnClear)

    $tv = New-Object System.Windows.Forms.TreeView
    $tv.Location = New-Object System.Drawing.Point(10, (66 + $topOffset))
    $tv.Size = New-Object System.Drawing.Size(560, 584)
    $tv.CheckBoxes = $true
    $tv.HideSelection = $false
    $tv.Anchor = 'Top, Bottom, Left'
    # El font base es la negreta mes ampla que faran servir les seccions. Aixo
    # evita el bug de WinForms en que un node amb NodeFont mes ample que el
    # font del control surt retallat. Items i fills posen NodeFont regular.
    $tv.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    # El boto (i) de cada requeriment que te fitxa d'ajuda. L'ImageList s'ha
    # d'assignar ABANS del primer _RebuildTree: si es posa despres, els nodes ja
    # creats es queden amb l'espai de la imatge sense reservar i l'arbre salta.
    $tv.ImageList = _AjudaImageList
    $form.Controls.Add($tv)

    # Panell de detall (dreta): mostra el TEXT de les deficiencies marcades amb
    # els seus desplegables/camps inline per omplir-los aqui mateix.
    $lblDetail = New-Object System.Windows.Forms.Label
    $lblDetail.Text = 'Text i opcions de les deficiencies marcades:'
    $lblDetail.Location = New-Object System.Drawing.Point(585, (14 + $topOffset))
    $lblDetail.AutoSize = $true
    $lblDetail.Anchor = 'Top, Left, Right'
    $form.Controls.Add($lblDetail)

    $detailHost = New-Object System.Windows.Forms.Panel
    $detailHost.Location = New-Object System.Drawing.Point(585, (40 + $topOffset))
    $detailHost.Size = New-Object System.Drawing.Size(575, 610)
    $detailHost.AutoScroll = $true
    $detailHost.BorderStyle = 'FixedSingle'
    $detailHost.Anchor = 'Top, Bottom, Left, Right'
    $form.Controls.Add($detailHost)

    $detailV = New-Object System.Windows.Forms.FlowLayoutPanel
    $detailV.FlowDirection = 'TopDown'
    $detailV.WrapContents = $false
    $detailV.AutoSize = $true
    $detailV.AutoSizeMode = 'GrowAndShrink'
    $detailV.Location = New-Object System.Drawing.Point(0, 0)
    $detailV.Width = 550
    $detailHost.Controls.Add($detailV)

    # Estats de check persistents entre rebuilds. Inicialitzat des de session.
    $checkStates = @{}
    if ($preloadSelectedKeys) {
        foreach ($k in $preloadSelectedKeys) {
            if ([string]::IsNullOrWhiteSpace($k)) { continue }
            $checkStates[[string]$k] = $true
        }
    }

    # Amplada util del panell de detall (sense la barra de desplacament).
    $detailInnerWidth = { [Math]::Max(280, $detailHost.ClientSize.Width - 26) }

    # Crea un FlowLayoutPanel que EMBOLCALLA el text (wrap) a l'ample disponible.
    # Clau: amb AutoSize + WrapContents cal limitar l'amplada amb MaximumSize,
    # si no, el panell creix cap a la dreta i no salta de linia.
    $newWrapFlow = {
        param($leftMargin)
        $f = New-Object System.Windows.Forms.FlowLayoutPanel
        $f.FlowDirection = 'LeftToRight'; $f.WrapContents = $true
        $f.AutoSize = $true; $f.AutoSizeMode = 'GrowAndShrink'
        $f.Margin = New-Object System.Windows.Forms.Padding($leftMargin, 0, 2, 4)
        $iw = & $detailInnerWidth
        $f.MaximumSize = New-Object System.Drawing.Size([Math]::Max(120, ($iw - $leftMargin - 6)), 0)
        return $f
    }

    # Reajusta l'amplada maxima de tots els blocs quan la finestra canvia de mida
    # (sense reconstruir res, per no perdre el focus mentre s'escriu).
    $applyDetailWidths = {
        $iw = & $detailInnerWidth
        $detailV.MaximumSize = New-Object System.Drawing.Size($iw, 0)
        foreach ($child in $detailV.Controls) {
            if ($child -is [System.Windows.Forms.FlowLayoutPanel]) {
                $child.MaximumSize = New-Object System.Drawing.Size([Math]::Max(120, ($iw - $child.Margin.Left - 6)), 0)
            }
        }
    }

    # Reconstrueix el panell de detall a partir de les caselles marcades.
    $refreshDetail = {
        _CollectCheckStates $tv $checkStates
        $detailV.SuspendLayout()
        $detailV.Controls.Clear()
        $registry = _NewFieldRegistry
        $detailV.MaximumSize = New-Object System.Drawing.Size((& $detailInnerWidth), 0)
        $anyShown = $false
        foreach ($sec in $sections) {
            foreach ($el in $sec.Items) {
                if ($el.Kind -ne 'item') { continue }
                $itKey = (_ItemKey $sec.Title $el.Short)
                $itSel = $checkStates.ContainsKey($itKey) -and $checkStates[$itKey]
                $selChildren = New-Object System.Collections.ArrayList
                foreach ($ch in $el.Children) {
                    $chKey = (_ItemKey $sec.Title $el.Short $ch.Short)
                    if ($checkStates.ContainsKey($chKey) -and $checkStates[$chKey]) { [void]$selChildren.Add($ch) }
                }
                if (-not $itSel -and $selChildren.Count -eq 0) { continue }
                $anyShown = $true

                $hdr = New-Object System.Windows.Forms.Label
                $hdr.AutoSize = $true
                $hdr.Text = $el.Short
                $hdr.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
                $hdr.Margin = New-Object System.Windows.Forms.Padding(2, 8, 2, 2)
                [void]$detailV.Controls.Add($hdr)

                if ($itSel) {
                    $txt = _RichTextOfBodyLines $el.BodyLines
                    if ($txt) {
                        $flow = & $newWrapFlow 8
                        _RenderRichInto $flow $txt $fields $preloadValues $registry
                        [void]$detailV.Controls.Add($flow)
                    }
                }
                foreach ($ch in $selChildren) {
                    $ctxt = _RichTextOfBodyLines $ch.BodyLines
                    if (-not $ctxt) { continue }
                    $cflow = & $newWrapFlow 24
                    _RenderRichInto $cflow $ctxt $fields $preloadValues $registry
                    [void]$detailV.Controls.Add($cflow)
                }
            }
        }
        if (-not $anyShown) {
            $empty = New-Object System.Windows.Forms.Label
            $empty.AutoSize = $true
            $empty.ForeColor = [System.Drawing.Color]::DimGray
            $empty.Text = 'Marca deficiencies a l''esquerra per veure-les i omplir-ne les opcions.'
            $empty.Margin = New-Object System.Windows.Forms.Padding(6, 10, 2, 2)
            [void]$detailV.Controls.Add($empty)
        }
        $detailV.ResumeLayout()
    }

    # Build inicial sense filtre
    _RebuildTree $tv $sections '' $checkStates

    # Propagacio recursiva: marcar un node marca tots els descendents.
    $script:_propagating = $false
    $propagate = {
        param($node)
        foreach ($c in $node.Nodes) {
            $c.Checked = $node.Checked
            & $propagate $c
        }
    }
    $tv.add_AfterCheck({
        param($sender, $e)
        if ($script:_propagating) { return }
        $script:_propagating = $true
        try { & $propagate $e.Node } finally { $script:_propagating = $false }
        & $refreshDetail
    })

    # La fitxa d'ajuda: clic a la (i), o F1 sobre el requeriment seleccionat.
    #
    # LA ZONA DE CLIC LA DIU EL HITTEST, no una comparacio de coordenades a ma.
    # Un TreeView te tres zones per node -la casella (StateImage), la imatge
    # (Image) i el text (Label)- i el .NET ja les sap. Calculant-ho a ma amb
    # $e.Node.Bounds (que NOMES cobreix el text) la (i) queda fora del rectangle
    # i el clic no encertaria mai. Com que la casella es una zona diferent,
    # clicar la (i) tampoc no marca ni desmarca el requeriment.
    $mostraAjuda = {
        param($node)
        if ($null -eq $node -or $null -eq $node.Tag) { return }
        $el = $node.Tag.Ref
        if ($null -eq $el -or $null -eq $el.Ajuda) { return }
        # Amb la casella «Favorit» a dins: es el lloc discret que va proposar
        # l'usuari per marcar-lo.
        Show-Ajuda ([string]$el.Short) $el.Ajuda $form (Get-OpcioFavorit $node)
    }
    $tv.add_NodeMouseClick({
        param($sender, $e)
        $hit = $sender.HitTest($e.X, $e.Y)
        if ($hit.Location -ne [System.Windows.Forms.TreeViewHitTestLocations]::Image) { return }
        & $mostraAjuda $e.Node
    }.GetNewClosure())
    $tv.add_KeyDown({
        param($sender, $e)
        if ($e.KeyCode -ne [System.Windows.Forms.Keys]::F1) { return }
        $e.Handled = $true
        & $mostraAjuda $sender.SelectedNode
    }.GetNewClosure())

    # CLIC DRET sobre qualsevol linia (seccio, subseccio, punt, sub-punt):
    # favorit (vermell) o no usat (gris). Les seccions no tenen (i), per aixo cal tambe
    # aquest cami.
    Add-MenuFavorit $tv

    # EL CURSOR DE MA sobre la (i): es l'unic que diu que allo es clicable. Una
    # icona de 16 px enmig d'un arbre de caselles no ho sembla, i sense cap
    # senyal l'usuari no hi clica mai.
    #
    # Es guarda l'estat ($sobreLaI) i nomes es toca .Cursor quan CANVIA: el
    # MouseMove salta desenes de vegades per segon i assignar-lo a cada volta fa
    # parpellejar el punter. El cursor es del CONTROL sencer -WinForms no en te
    # de per node-, per aixo s'ha de tornar a 'Default' en sortir de la icona.
    $sobreLaI = @{ Valor = $false }
    $tv.add_MouseMove({
        param($sender, $e)
        $hit = $sender.HitTest($e.X, $e.Y)
        $ara = $false
        if ($hit.Location -eq [System.Windows.Forms.TreeViewHitTestLocations]::Image -and
            $null -ne $hit.Node -and $null -ne $hit.Node.Tag) {
            $el = $hit.Node.Tag.Ref
            $ara = ($null -ne $el -and $null -ne $el.Ajuda)
        }
        if ($ara -eq $sobreLaI.Valor) { return }
        $sobreLaI.Valor = $ara
        $sender.Cursor = if ($ara) { [System.Windows.Forms.Cursors]::Hand }
                         else      { [System.Windows.Forms.Cursors]::Default }
    }.GetNewClosure())
    # En sortir de l'arbre pel cantó de la icona no hi ha cap MouseMove mes, i
    # el punter es quedaria en forma de ma damunt del que hi hagi al costat.
    $tv.add_MouseLeave({
        param($sender, $e)
        if (-not $sobreLaI.Valor) { return }
        $sobreLaI.Valor = $false
        $sender.Cursor = [System.Windows.Forms.Cursors]::Default
    }.GetNewClosure())

    # Refilter en temps real (debouncing simple: rebuild a cada keystroke;
    # amb 131 items va fluid)
    $tbFilter.add_TextChanged({
        # Guardem l'estat actual ABANS de reconstruir
        _CollectCheckStates $tv $checkStates
        _RebuildTree $tv $sections $tbFilter.Text $checkStates
    })

    # Favorits / normals / no habituals: es recorda per a totes les pantalles.
    [void](Add-FiltreMarques $form 10 (38 + $topOffset) {
        _CollectCheckStates $tv $checkStates
        _RebuildTree $tv $sections $tbFilter.Text $checkStates
    }.GetNewClosure())

    # Quan la finestra canvia de mida, reajustem l'amplada dels blocs perque el
    # text es reembolcalli a l'ample nou (sense reconstruir, per no perdre focus).
    $detailHost.add_SizeChanged({ & $applyDetailWidths })

    # Detall inicial (mostra els ja marcats per precarrega).
    & $refreshDetail

    $peu = _AddPeuBotons $form @(@{ Nom = 'Enrere'; Text = (_TxtEnrere); Resultat = 'Retry' }) @(
        @{ Nom = 'Ok'; Text = (_TxtSeguent); Estil = 'primari'; Resultat = 'OK'; Intro = $true }) 740 -Ancorat

    # Que el boto (i) existeix s'ha de DIR: una icona de 16 px que nomes surt a
    # alguns nodes no la busca ningu si no sap que hi es. Va a la franja de sota
    # -entre els dos botons, que es l'unic espai ample que queda lliure- i no a
    # la fila del filtre, on trepitjaria el rotol del panell de detall (i
    # _AvisaSolapaments ho cantaria a cada obertura de la pantalla).
    $lblAjuda = New-Object System.Windows.Forms.Label
    # Sense la i en cercle al mig de la frase: la lletra de l'etiqueta no la te
    # i sortia un quadrat (vegeu _PosaIcona, UiFinestra.ps1).
    # Dues coses en una linia que ha de cabre entre Enrere i Seguent: curta.
    $lblAjuda.Text = ('Icona d''informaci' + [char]0x00F3 + ' (o F1): quan s''ha de requerir.   ' +
                      'Clic dret: favorit (vermell) o no l''uso mai (gris).')
    $lblAjuda.Location = New-Object System.Drawing.Point(($peu.Enrere.Right + 15), 748)
    $lblAjuda.AutoSize = $true
    $lblAjuda.ForeColor = [System.Drawing.Color]::DimGray
    $lblAjuda.Anchor = 'Bottom, Left'
    $form.Controls.Add($lblAjuda)

    [void](_AddStepBar $form 3)
    [void](_AddBrandHeader $form ("Defici" + [char]0x00E8 + "ncies de l'activitat") $null 44)

    $res = $form.ShowDialog()
    if ($res -ne 'OK' -and $res -ne 'Retry') { Stop-FluxTancat }

    # Recollim l'estat final i el barregem amb el que tenim memoritzat per
    # items que ara mateix no es mostren (perque hi hagi filtre actiu).
    _CollectCheckStates $tv $checkStates

    # Construim el resultat en ordre del data, preservant subseccions/intros.
    # @(): sense res marcat, la funcio no torna RES i $result quedava $null.
    # Llavors @($r.Data) valia @($null) -UNA seccio- i l'informe de MNS deia
    # "amb les seguents observacions" amb un "1." buit i la conclusio de
    # requeriment, sense haver-ne marcat cap (octubre 2026).
    $result = @(_SeccionsTriades $sections $checkStates)
    # ENRERE TAMBE TORNA LA TRIA, i qui crida la recorda. Fins al desembre de
    # 2026 es llencava: l'usuari marcava la Classificacio L20/2009, tornava
    # enrere a corregir un altre pas, i en avancar de nou el punt ja no hi era i
    # l'informe sortia sense, sense cap avis.
    if ($res -eq 'Retry') { return [pscustomobject]@{ Nav='back'; Data=$result } }
    if ($result.Count -eq 0 -and -not $permetreBuit) {
        [System.Windows.Forms.MessageBox]::Show('No s''ha seleccionat cap deficiencia.','Avis','OK','Warning') | Out-Null
        return [pscustomobject]@{ Nav='stay'; Data=$result }   # es torna a mostrar el Pas 3
    }
    return [pscustomobject]@{ Nav='next'; Data=$result }
}

# De l'estat de les caselles a la llista de seccions triades.
#
# PURA, i per aixo es pot provar sense finestres. Estava COPIADA linia a linia
# (42) a Paquet.ps1: la pantalla del Pas 3 i el cami "des d'un paquet del mobil"
# construeixen el mateix model i cap dels dos no ho ha de decidir pel seu compte
# -si divergissin, el mobil i el PC generarien informes diferents amb la mateixa
# tria-. El que si que es de cada crider es QUE fa amb el resultat: la pantalla
# avisa si no s'ha triat res i torna un {Nav; Data}; el paquet el torna i prou.
#
# $checkStates: clau "Seccio::Item[::Fill]" -> $true si esta marcat.
function _SeccionsTriades($sections, $checkStates) {
$result = New-Object System.Collections.ArrayList
foreach ($sec in $sections) {
    $chosen = New-Object System.Collections.ArrayList
    foreach ($el in $sec.Items) {
        if ($el.Kind -in 'subsection','intro') {
            [void]$chosen.Add([pscustomobject]@{
                Kind      = $el.Kind
                Short     = $el.Short
                BodyLines = $el.BodyLines
                Children  = @()
                Selected  = $false
            })
            continue
        }
        $itKey = (_ItemKey $sec.Title $el.Short)
        $isSel = $checkStates.ContainsKey($itKey) -and $checkStates[$itKey]
        $chosenChildren = New-Object System.Collections.ArrayList
        foreach ($ch in $el.Children) {
            $chKey = (_ItemKey $sec.Title $el.Short $ch.Short)
            if ($checkStates.ContainsKey($chKey) -and $checkStates[$chKey]) {
                [void]$chosenChildren.Add($ch)
            }
        }
        if ($isSel -or $chosenChildren.Count -gt 0) {
            [void]$chosen.Add([pscustomobject]@{
                Kind      = 'item'
                Short     = $el.Short
                BodyLines = $el.BodyLines
                Children  = $chosenChildren
                Selected  = [bool]$isSel
            })
        }
    }
    $hasRealItem = $false
    foreach ($x in $chosen) { if ($x.Kind -eq 'item') { $hasRealItem = $true; break } }
    if ($hasRealItem) {
        [void]$result.Add([pscustomobject]@{
            Title = $sec.Title
            Items = $chosen
        })
    }
}
    return $result
}

# Extreu les claus "Seccio::Item[::Fill]" del resultat de Select-Items, per
# desar-les a la sessio.
function Get-SelectedKeysFromResult($selectedSections) {
    $keys = New-Object System.Collections.ArrayList
    foreach ($sec in $selectedSections) {
        foreach ($it in $sec.Items) {
            if ($it.Kind -ne 'item') { continue }
            if ($it.Selected) { [void]$keys.Add((_ItemKey $sec.Title $it.Short)) }
            foreach ($ch in $it.Children) {
                [void]$keys.Add((_ItemKey $sec.Title $it.Short $ch.Short))
            }
        }
    }
    return $keys.ToArray()
}


function Select-Conclusions {
    # $conclusions   : array d'objectes {Title, Body} (de Read-Conclusions).
    # $always        : array de cadenes ::SEMPRE:: (es mostren com a fixes).
    # $fields        : diccionari de camps compartit (s'hi afegeixen/editen els
    #                  [OPCIO:]/[CAMP:] de les conclusions, inline).
    # $preloadTitles : array de titols preseleccionats (sessio anterior).
    # $preloadValues : valors de camps precarregats (sessio anterior).
    # $AmbFotos      : despres hi ha el pas de les fotos (Visita d'inspeccio):
    #                  el boto diu "Seguent" i no "Generar informe".
    param($conclusions, $always = @(), $fields = $null, $preloadTitles = $null, $preloadValues = $null, [switch]$AmbFotos)
    if ($null -eq $fields) { $fields = [ordered]@{} }
    if ($conclusions.Count -eq 0) { return [pscustomobject]@{ Nav='next'; Data=@() } }

    # Convertim preloadTitles a un HashSet per a comparacio rapida.
    $preloadSet = New-Object System.Collections.Generic.HashSet[string]
    if ($preloadTitles) { foreach ($t in $preloadTitles) { [void]$preloadSet.Add([string]$t) } }

    $form = _NewForm
    $form.Text = 'Pas 4 - Conclusions'
    $form.Size = New-Object System.Drawing.Size(940, 738)
    $form.StartPosition = 'CenterScreen'

    # Espai reservat a dalt per la banda de marca + barra de passos.
    $topOffset = 78

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = 'Marca les conclusions a incloure i omple-hi les opcions/camps:'
    $lbl.Location = New-Object System.Drawing.Point(15, (10 + $topOffset))
    $lbl.AutoSize = $true
    $lbl.Anchor = 'Top, Left, Right'
    $form.Controls.Add($lbl)

    $panel = New-Object System.Windows.Forms.Panel
    $panel.Location = New-Object System.Drawing.Point(15, (35 + $topOffset))
    $panel.Size = New-Object System.Drawing.Size(895, 545)
    $panel.AutoScroll = $true
    $panel.BorderStyle = 'FixedSingle'
    $panel.Anchor = 'Top, Bottom, Left, Right'
    $form.Controls.Add($panel)

    $listV = New-Object System.Windows.Forms.FlowLayoutPanel
    $listV.FlowDirection = 'TopDown'
    $listV.WrapContents = $false
    $listV.AutoSize = $true
    $listV.AutoSizeMode = 'GrowAndShrink'
    $listV.Location = New-Object System.Drawing.Point(0, 0)
    $panel.Controls.Add($listV)

    $registry = _NewFieldRegistry

    # Amplada util (sense barra de desplacament). El cos de cada conclusio
    # s'embolcalla (wrap) a aquesta amplada; cal MaximumSize perque un
    # FlowLayoutPanel amb AutoSize+WrapContents salti de linia en lloc de
    # creixer cap a la dreta.
    $innerW = { [Math]::Max(280, $panel.ClientSize.Width - 26) }
    $mkConclFlow = {
        param($leftMargin)
        $f = New-Object System.Windows.Forms.FlowLayoutPanel
        $f.FlowDirection = 'LeftToRight'; $f.WrapContents = $true
        $f.AutoSize = $true; $f.AutoSizeMode = 'GrowAndShrink'
        $f.Margin = New-Object System.Windows.Forms.Padding($leftMargin, 0, 2, 6)
        $f.MaximumSize = New-Object System.Drawing.Size([Math]::Max(120, ((& $innerW) - $leftMargin - 6)), 0)
        return $f
    }

    $checks = @()
    for ($i = 0; $i -lt $conclusions.Count; $i++) {
        $c = $conclusions[$i]
        $cb = New-Object System.Windows.Forms.CheckBox
        $cb.Text = $c.Title
        $cb.AutoSize = $true
        $cb.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
        $cb.Margin = New-Object System.Windows.Forms.Padding(4, 12, 4, 2)
        $cb.Tag = $c
        if ($preloadSet.Contains([string]$c.Title)) { $cb.Checked = $true }
        [void]$listV.Controls.Add($cb)
        $checks += $cb

        $flow = & $mkConclFlow 22
        _RenderRichInto $flow ([string]$c.Body) $fields $preloadValues $registry
        [void]$listV.Controls.Add($flow)
    }

    # Frases fixes (::SEMPRE::): es mostren perque l'usuari les vegi i, si tenen
    # algun [CAMP:]/[OPCIO:], les pugui omplir (al document hi van sempre).
    $alwaysArr = @($always)
    if ($alwaysArr.Count -gt 0) {
        $sep = New-Object System.Windows.Forms.Label
        $sep.Text = 'Es posa sempre al final:'
        $sep.AutoSize = $true
        $sep.ForeColor = [System.Drawing.Color]::DimGray
        $sep.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Italic)
        $sep.Margin = New-Object System.Windows.Forms.Padding(4, 16, 4, 2)
        [void]$listV.Controls.Add($sep)
        foreach ($a in $alwaysArr) {
            $aflow = & $mkConclFlow 22
            _RenderRichInto $aflow ([string]$a) $fields $preloadValues $registry
            [void]$listV.Controls.Add($aflow)
        }
    }

    # En canviar la mida de la finestra, reembolcallem els cossos a l'ample nou.
    $panel.add_SizeChanged({
        $iw = & $innerW
        $listV.MaximumSize = New-Object System.Drawing.Size($iw, 0)
        foreach ($child in $listV.Controls) {
            if ($child -is [System.Windows.Forms.FlowLayoutPanel]) {
                $child.MaximumSize = New-Object System.Drawing.Size([Math]::Max(120, ($iw - $child.Margin.Left - 6)), 0)
            }
        }
    })

    [void](_AddPeuBotons $form @(@{ Nom = 'Enrere'; Text = (_TxtEnrere); Resultat = 'Retry' }) @(
        @{ Nom = 'Ok'; Text = $(if ($AmbFotos) { _TxtSeguent } else { 'Generar informe ' + [char]0x2192 }); Estil = 'primari'; Resultat = 'OK'; Intro = $true }) 670 -Ancorat)

    [void](_AddStepBar $form 4)
    [void](_AddBrandHeader $form "Conclusions de l'informe" $null 44)

    $res = $form.ShowDialog()
    if ($res -ne 'OK' -and $res -ne 'Retry') { Stop-FluxTancat }

    # Retornem els objectes triats (no nomes el text), per preservar
    # Title i Body per al desat de sessio i l'emissio al document.
    # SENSE COMA davant (,): el valor d'una propietat no passa pel pipeline i
    # no es desenrotlla, o sigui que la coma NOMES hi afegia una capa. La llista
    # arribava embolcallada (un element que les contenia totes): sense cap
    # conclusio marcada, aquell element (una llista buida) comptava com una
    # conclusio i sortia el titol CONCLUSIONS amb un paragraf buit (l'usuari,
    # novembre 2026, GIA 1545); i amb dues, sortien enganxades en un sol
    # paragraf. Mesurat amb les funcions de debo (_BlocsConclusions).
    $selected = New-Object System.Collections.ArrayList
    for ($i = 0; $i -lt $checks.Count; $i++) {
        if ($checks[$i].Checked) { [void]$selected.Add($checks[$i].Tag) }
    }
    if ($res -eq 'Retry') { return [pscustomobject]@{ Nav='back'; Data=$selected.ToArray() } }
    return [pscustomobject]@{ Nav='next'; Data=$selected.ToArray() }
}
