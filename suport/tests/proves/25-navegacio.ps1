# Proves: ENRERE NO PERD RES, a tots els assistents.
#
# L'usuari (desembre 2026): «Enrere no ha de fer perdre res, nomes anar a la
# pantalla anterior. El programa ha de ser solid [...] no entenc com en les
# tantes auditories que ha passat segueixi tenint aquests errors». No es veia
# perque les finestres no s'obren a Linux i ningu no provava la NAVEGACIO: les
# proves comencaven amb la tria ja feta.
#
# Aqui es fan correr els assistents DE DEBO amb unes pantalles de mentida que fan
# el que fa una persona: la primera vegada omplen, i les altres nomes accepten el
# que la pantalla els ensenya. Si un pas no recorda alguna cosa, la pantalla surt
# buida i el document final no es el mateix.
#
# Dins de & { }: les pantalles de mentida no han de sortir d'aqui.
Write-Host "`n--- Navegacio: anar Enrere fins al menu i tornar no canvia l'informe ---"
& {
    # ---------------- el guio i les pantalles ----------------
    $nv = @{ Guio = $null; Vist = $null; Doc = $null; Preguntes = $null }
    function _NvNav([string]$pantalla, $ple) {
        [void]$nv.Vist.Add($pantalla + $(if ($ple) { '+' } else { '-' }))
        if ($nv.Guio.Count -eq 0) { throw ('NAV: el guio s''ha acabat a ' + $pantalla) }
        return $nv.Guio.Dequeue()
    }
    function _NvComenca([string]$guio) {
        $nv.Guio = New-Object System.Collections.Queue
        foreach ($g in $guio.ToCharArray()) { $nv.Guio.Enqueue($(if ($g -eq '>') { 'next' } else { 'back' })) }
        $nv.Vist = New-Object System.Collections.ArrayList
        $nv.Preguntes = New-Object System.Collections.ArrayList
        $nv.Doc = $null
    }
    function Test-ContinuarEsborrany([string]$gia, [string]$t) { [void]$nv.Preguntes.Add('continuar ' + $gia); return $true }
    function Test-ConservarEnCanviarGia([string]$a, [string]$b) { [void]$nv.Preguntes.Add("gia $a>$b"); return $true }
    function Get-HeaderData { param($preload, [switch]$Cerca, [string]$tipus)
        $h = @{ ID_GIA = '9001'; TITULAR = 'Prova'; ADRECA = 'C'; ACTIVITAT = 'A'; CLASSIFICACIO = 'Annex II'; ORIGEN_TIPUS = 'insp'; EXP_NUM = '7' }
        $ple = $null -ne $preload
        if ($ple) { $h = ConvertTo-Mapa $preload; $h.Remove('_GIA_DADES') }
        if ($nv.NouGia) { $h['ID_GIA'] = $nv.NouGia; $nv.NouGia = $null }
        return [pscustomobject]@{ Nav = (_NvNav 'cap' $ple); Data = $h; Recovered = $null }
    }
    function Select-Items { param($sections, $preloadSelectedKeys, $fields, $preloadValues, $permetreBuit)
        $claus = @(@($preloadSelectedKeys) | Where-Object { $_ }); $ple = $claus.Count -gt 0
        if (-not $ple -and -not $nv.JaTriat) { $claus = @($nv.Claus); $nv.JaTriat = $true }
        $estat = @{}; foreach ($c in $claus) { $estat[$c] = $true }
        $v = if ($null -ne $preloadValues) { [string]$preloadValues['X'] } else { 'escrit' }
        if (-not $fields.Contains('X')) { $fields['X'] = [pscustomobject]@{ Name = 'X'; Value = $v } }
        return [pscustomobject]@{ Nav = (_NvNav 'items' $ple); Data = @(_SeccionsTriades $sections $estat) }
    }
    function Select-Conclusions { param($conclusions, $always, $fields, $preloadTitles, $preloadValues, [switch]$AmbFotos)
        $ple = @(@($preloadTitles) | Where-Object { $_ }).Count -gt 0
        $t = if ($ple) { @($preloadTitles) } elseif (-not $nv.JaConcl) { $nv.JaConcl = $true; @($conclusions[0].Title) } else { @() }
        return [pscustomobject]@{ Nav = (_NvNav 'concl' $ple); Data = @($conclusions | Where-Object { $t -contains $_.Title }) }
    }
    function Select-FotosInforme($dir, $fotos) {
        $ple = @($fotos).Count -gt 0
        return [pscustomobject]@{ Nav = (_NvNav 'fotos' $ple); Fotos = $(if ($ple) { @($fotos) } else { @('a.jpg') }) }
    }
    function _NvFwd([string]$n) { if ($n -eq 'next') { return 'fwd' }; return 'back' }
    function Select-LlicFase($preFase, $preProv, $fases, $titol, $marca, $subtitol, $sub2) {
        $f = [string]$preFase
        if ($nv.Fases.Count -gt 0) { $f = $nv.Fases.Dequeue() }
        return @{ Nav = (_NvFwd (_NvNav 'fase' $true)); Fase = $f; Prov = [bool]$preProv }
    }
    function Select-LlicDocumentacio($punts, $titol, $sub, $ambEstat, $perDef, $ambDades, $preSel, $ambSubs, $estat) {
        $ple = $null -ne $preSel; $mem = @{}; $sel = @(); $esDespres = [string]$titol -like '*DESPR*'
        foreach ($p in @($punts)) {
            $c = _LlicClauPunt $p
            $m = ($perDef -and (Test-ElementMarca $p.Req1El 'PerDefecte')) -or (-not $esDespres -and -not $ple -and $nv.Abans -contains $c)
            if ($ple -and $preSel.Contains($c)) { $m = [bool]$preSel[$c].Marcat }
            if ($esDespres -and $nv.Desmarca -and $c -like $nv.Desmarca) { $m = $false; $nv.Desmarca = $null }
            $mem[$c] = @{ Marcat = $m; Estat = ''; Valors = @{}; Subs = @{} }
            if ($m) { $sel += $p }
        }
        return @{ Nav = (_NvFwd (_NvNav $(if ($esDespres) { 'despres' } else { 'abans' }) $ple)); Punts = $sel; Memoria = $mem }
    }
    function Select-LlicTecnic($pre, $preDocs) {
        $ple = $null -ne $pre -and $pre.Count -gt 0
        $c = if ($ple) { $pre } else { @{ Tecnic = 'T' } }
        return @{ Nav = (_NvFwd (_NvNav 'tecnic' $ple)); Text = [string]$c['Tecnic']; Items = @(); Camps = $c; Docs = @{} }
    }
    function Select-LlicCondicions($actors, $marcats, $pdfs, [switch]$Mns) {
        $ple = @(@($marcats) | Where-Object { $_ }).Count -gt 0
        return @{ Nav = (_NvFwd (_NvNav 'cond' $ple)); Actors = $(if ($ple) { @($marcats) } else { @([string]@($actors)[0].Nom) }); Pdfs = @{} }
    }
    # ---------------- el que ve darrere ----------------
    function Build-LlicenciaDocument($w, $m) { $nv.Doc = $m; if ($nv.Peta) { $nv.Peta = $false; throw (New-Object System.OperationCanceledException $Script:SenyalTancaFlux) }; return 'x.docx' }
    function Build-MnsDocument($w, $m) { $nv.Doc = $m; return 'x.docx' }
    function Build-Document { param($word, $header, $selectedSections, $fields, $conclusions, $alwaysConclusions, $catalegName, $introText, $conclusionsHeaderText, $isFixedBody, $fixedBodyLines, $fotos)
        $nv.Doc = @{ Header = $header; Projecte = $selectedSections; Fields = $fields; Concl = $conclusions; Fotos = $fotos }; return 'x.docx' }
    function New-WordApp { return [pscustomobject]@{ Visible = $true } }
    function Convert-FotosInforme($f) { return @{ Fotos = @($f); Dir = ''; Errors = @() } }
    function Save-LastReport { }
    function Show-InformeAlUsuari { }
    function Offer-EnviarCorreu { }
    function _LlicObreIAvisa { }
    function Load-LlicenciaDb { return $null }
    function Get-LlicenciaRecord { return $null }
    function Set-LlicenciaRecord { }
    function Save-LlicenciaDb { }
    function Add-LlicenciaHistorial { }
    function Copy-LlicAdjunts($g, $a, $p) { return @{ Errors = @(); Pdfs = @{}; Llista = @() } }
    # El que surt al document, en text, per comparar-ne dos.
    function _NvResum($d) {
        if ($null -eq $d) { return '(cap document)' }
        $t = { param($l) @(@($l) | Where-Object { $_ } | ForEach-Object { if ($_.Titol) { $_.Titol } elseif ($_.Title) { $_.Title } elseif ($_.Short) { $_.Short } else { [string]$_ } }) -join ',' }
        $p = if ($d.Punts) { $d.Punts } else { $d.Projecte }
        return (@([string]$d.Header.ID_GIA, [string]$d.Fase, (& $t $d.Abans), (& $t $p), [string]$d.Fields['X'].Value, (& $t $d.Despres),
                  [string]$d.Doc.Text, (& $t $d.CondicionsActors), [string]$d.Desfavorable, (& $t $d.Concl), (& $t $d.Fotos)) -join ' | ')
    }
    function _NvNet { $Script:Esborranys.Clear(); $nv.JaTriat = $false; $nv.JaConcl = $false; $nv.Fases = New-Object System.Collections.Queue; $nv.Desmarca = $null }

    # OMPLIR UNA PANTALLA I ANAR ENRERE DE SEGUIDA, a CADA pantalla: es l'error de
    # l'usuari. Passar-hi endavant i tornar no el veu (l'endavant ja ho desa). La
    # segona vegada que es veu una pantalla, no pot sortir mai buida. $desDe = 2 on
    # la primera pantalla nomes te la fase o la data: sortint al menu des d'alla
    # encara no hi ha cap activitat ni res a mitges per preguntar si es continua.
    function _NvCadaPantalla([string]$nom, [int]$n, [scriptblock]$prepara, [scriptblock]$corre, [int]$desDe = 1) {
        for ($k = $desDe; $k -le $n; $k++) {
            _NvNet; & $prepara
            _NvComenca (('>' * ($k - 1)) + '<' + ('>' * $(if ($k -eq 1) { $n } else { $n - $k + 2 })))
            & $corre
            if ($k -eq 1) { & $corre }
            $vistes = @{}; $buides = @()
            foreach ($v in @($nv.Vist)) {
                $q = $v.TrimEnd('+', '-')
                if ($vistes[$q] -and $v.EndsWith('-')) { $buides += $q }
                $vistes[$q] = $true
            }
            AssertEq ("$($buides -join ',')|$($nv.Guio.Count)|$($null -ne $nv.Doc)") '|0|True' ("navegacio ${nom}: omplir la pantalla $k i anar Enrere de seguida no la buida")
        }
    }

    try {
        $req1 = Get-ParsedCataleg -path (Join-Path $EstructuralsDir 'REQ1.json')
        # Un punt que surti al pas Projecte (no les seccions d'ABANS), com el de l'usuari.
        $secN = @($req1.Sections | Where-Object { [string]$_.Title -like 'Classificaci*' })[0]
        $nv.Claus = @(_ItemKey $secN.Title @($secN.Items | Where-Object { $_.Kind -eq 'item' })[0].Short)
        $nv.Abans = @('Autoritzacions / Informes preceptius::Vector Aigua (AMB) - abocaments')

        # ---- LLICENCIA: 1 fase, 2 capcalera, 4 abans, 5 projecte, 6 tecnic, 7 despres
        # (i 8 condicions als favorables)
        foreach ($cas in @(@{ F = 'requeriment'; N = 6 }, @{ F = 'favorable-pre'; N = 7 })) {
            _NvNet; $nv.Fases.Enqueue($cas.F)
            _NvComenca ('>' * $cas.N)
            Invoke-LlicenciaWizard (_LlicFases) 'nav'
            $recte = _NvResum $nv.Doc
            Assert ($recte -like '*AMB*' -and $recte -like ('*' + ($nv.Claus[0] -split '::')[1] + '*')) ('navegacio ' + $cas.F + ': el cami recte porta el que s''ha marcat')
            AssertEq ([bool]($nv.Doc.Despres | Where-Object { [string]$_.Titol -like 'Vector Aigua (AMB)*' })) $true ('navegacio ' + $cas.F + ': i l''analisi de l''AMB, lligada, surt sola a DESPRES')
            AssertEq (Get-EsborranyGia 'llic|nav') '' ('navegacio ' + $cas.F + ': fet l''informe, no queda res a mitges')
            # Fins a l'ultima pantalla, Enrere fins al menu, tornar-hi i acabar.
            _NvNet; $nv.Fases.Enqueue($cas.F)
            _NvComenca (('>' * ($cas.N - 1)) + ('<' * $cas.N) + ('>' * $cas.N))
            Invoke-LlicenciaWizard (_LlicFases) 'nav'
            AssertEq (_NvResum $nv.Doc) '(cap document)' ('navegacio ' + $cas.F + ': Enrere fins al menu no genera res')
            Invoke-LlicenciaWizard (_LlicFases) 'nav'
            AssertEq (_NvResum $nv.Doc) $recte ('navegacio ' + $cas.F + ': amb totes les pantalles desfetes i refetes, el MATEIX informe')
            AssertEq ($nv.Preguntes -join ',') 'continuar 9001' ('navegacio ' + $cas.F + ': en tornar del menu es pregunta si es vol continuar')
            AssertEq (@(@($nv.Vist) | Select-Object -Last $cas.N | Where-Object { $_ -like '*-' }) -join ',') '' ('navegacio ' + $cas.F + ': en tornar, cap pantalla no surt buida')
        }

        _NvCadaPantalla 'requeriment' 6 { $nv.Fases.Enqueue('requeriment') } { Invoke-LlicenciaWizard (_LlicFases) 'nav' } 2
        _NvCadaPantalla 'favorable' 7 { $nv.Fases.Enqueue('favorable-pre') } { Invoke-LlicenciaWizard (_LlicFases) 'nav' } 2

        # Un desmarcat a ma no el torna a marcar el lligam.
        _NvNet; $nv.Fases.Enqueue('requeriment'); $nv.Desmarca = '#Vector Aigua (AMB)*'
        _NvComenca '>>>>>><<<>>>'
        Invoke-LlicenciaWizard (_LlicFases) 'nav'
        AssertEq ([bool]($nv.Doc.Despres | Where-Object { [string]$_.Titol -like 'Vector Aigua (AMB)*' })) $false 'navegacio: un punt lligat que l''usuari desmarca, desmarcat queda en tornar-hi'

        # Tancar amb la X (o un error) en generar: tampoc es perd.
        _NvNet; $nv.Fases.Enqueue('requeriment'); $nv.Peta = $true
        _NvComenca '>>>>>>>>>>>>'
        try { Invoke-LlicenciaWizard (_LlicFases) 'nav' } catch { if (-not (Test-FluxTancat $_)) { throw } }
        AssertEq (Get-EsborranyGia 'llic|nav') '9001' 'navegacio: sortir amb la X deixa l''informe a mitges, no perdut'

        # Corregir l'ID GIA conserva la feina (si l'usuari ho diu).
        _NvNet; $nv.Fases.Enqueue('requeriment')
        _NvComenca '>>>><<<>>>>>'
        $script:nvN = 0
        $nv.NouGia = $null
        $capReal = ${function:Get-HeaderData}
        function Get-HeaderData { param($preload, [switch]$Cerca, [string]$tipus) $script:nvN++; if ($script:nvN -eq 2) { $nv.NouGia = '9002' }; return (& $capReal $preload) }
        Invoke-LlicenciaWizard (_LlicFases) 'nav'
        ${function:Get-HeaderData} = $capReal
        Assert ((_NvResum $nv.Doc) -like ('9002 *' + ($nv.Claus[0] -split '::')[1] + '*') -and ($nv.Preguntes -join ',') -eq 'gia 9001>9002') 'navegacio: corregir l''ID GIA conserva el que hi havia marcat'

        # ---- MODIFICACIO: 1 fase, 2 capcalera, 20 punts, 23 sentit, 21 condicions
        $fMns = [string]@(_MnsFases | Where-Object { _MnsAdmetCondicions ([string]$_.Clau) })[0].Clau
        _NvNet; $nv.Fases.Enqueue($fMns); _NvComenca '>>>>>'
        Invoke-LlicenciaWizard (_ModFases) 'mod'
        $recte = _NvResum $nv.Doc
        _NvNet; $nv.Fases.Enqueue($fMns); _NvComenca '>>>><<<<<>>>>>'
        Invoke-LlicenciaWizard (_ModFases) 'mod'; Invoke-LlicenciaWizard (_ModFases) 'mod'
        AssertEq (_NvResum $nv.Doc) $recte 'navegacio modificacio: Enrere fins al menu i tornar, el MATEIX informe'
        AssertEq (@(@($nv.Vist) | Select-Object -Last 5 | Where-Object { $_ -like '*-' }) -join ',') '' 'navegacio modificacio: en tornar, cap pantalla no surt buida'

        _NvCadaPantalla 'modificacio' 5 { $nv.Fases.Enqueue($fMns) } { Invoke-LlicenciaWizard (_ModFases) 'mod' } 2

        # ---- REQUERIMENT - NOU: 2 capcalera, 3 punts, 4 conclusions, 5 fotos
        $catN = [pscustomobject]@{ BaseName = 'REQ1'; FullName = (Join-Path $EstructuralsDir 'REQ1.json') }
        _NvNet; _NvComenca '>>>>'
        AssertEq (Invoke-NouWizard -cataleg $catN) 'done' 'navegacio nou: el cami recte acaba'
        $recte = _NvResum $nv.Doc
        Assert ($recte -like '*a.jpg*' -and [string]$nv.Doc.Fields['X'].Value -eq 'escrit') 'navegacio nou: el cami recte porta fotos i camps'
        _NvNet; _NvComenca '>>><<<<>>>>'
        AssertEq (Invoke-NouWizard -cataleg $catN) 'menu' 'navegacio nou: Enrere fins al menu'
        AssertEq (Invoke-NouWizard -cataleg $catN) 'done' 'navegacio nou: i tornar-hi'
        AssertEq (_NvResum $nv.Doc) $recte 'navegacio nou: el MATEIX informe'
        AssertEq (@(@($nv.Vist) | Select-Object -Last 4 | Where-Object { $_ -like '*-' }) -join ',') '' 'navegacio nou: en tornar, cap pantalla no surt buida'

        _NvCadaPantalla 'nou' 4 { } { [void](Invoke-NouWizard -cataleg $catN) }

        # ---- SEGUIMENT: data, comentaris, conclusions
        function Select-PreviousReport { return (Join-Path $EstructuralsDir 'REQ1.json') }
        function _LoadDocxXml { return @{} }
        function _BodyParagraphsXml { return @() }
        function _CollectParaRecordsXml { return @([pscustomobject]@{ Text = 'a' }) }
        function _BuildSeguimentModel { return [pscustomobject]@{ Requirements = @([pscustomobject]@{ ParaIndex = 1 }); LastReqParaIndex = 1 } }
        function Confirm-ConclusionDeletion { return [pscustomobject]@{ StartIndex = -1 } }
        function Prompt-RoundDate { param($preset) return [pscustomobject]@{ Nav = (_NvNav 'data' ($null -ne $preset)); Data = $(if ($preset) { $preset } else { '01/02/2026' }) } }
        function Prompt-SeguimentComments { param($requirements, $dateStr, $preload)
            return [pscustomobject]@{ Nav = (_NvNav 'coment' ($null -ne $preload)); Data = $(if ($null -ne $preload) { @($preload) } else { @([pscustomobject]@{ Resolved = $true; NewComment = 'escrit a ma' }) }) } }
        function Apply-SeguimentXml { param($xmlInfo, $bodyParas, $model, $conclusionStartIndex, $decisions, $dateStr, $conclHeaderText, $selectedConclusions, $alwaysConclusions, $fields, $srcPath, $sourceBaseName, $roundDate, $familia, $gia)
            $nv.Doc = $dateStr + '|' + (@($decisions | ForEach-Object { $_.NewComment }) -join ',') + '|' + (@($selectedConclusions | ForEach-Object { $_.Title }) -join ','); return 'x.docx' }
        function Open-PerUsuari { }
        _NvNet; _NvComenca '>>>'; Invoke-SeguimentFlow; $recte = [string]$nv.Doc
        Assert ($recte -like '01/02/2026|escrit a ma|?*') 'navegacio seguiment: el cami recte'
        _NvNet; _NvComenca '>><<<>>>'; Invoke-SeguimentFlow; Invoke-SeguimentFlow
        AssertEq ([string]$nv.Doc) $recte 'navegacio seguiment: Enrere fins al menu i tornar, els MATEIXOS comentaris'

        _NvCadaPantalla 'seguiment' 3 { } { Invoke-SeguimentFlow } 2

        # ---- EXTRAORDINARIES: llista, capcalera, documentacio
        $Script:ActExtrPendents = @{}
        $nv.Llista = New-Object System.Collections.Queue; foreach ($a in 'new', 'new', 'exit') { $nv.Llista.Enqueue($a) }
        function Load-ActExtrRegistry { return @{} }
        function Get-ActExtrActivity { return $null }
        function Show-ActExtrList { return @{ Action = $nv.Llista.Dequeue() } }
        function Get-ActExtrHeader { param($preload, [bool]$lockId) return [pscustomobject]@{ Nav = (_NvNav 'cap' ($null -ne $preload)); Data = $(if ($null -ne $preload) { $preload } else { @{ ID_GIA = '77'; TITULAR = 'T' } }) } }
        function Edit-ActExtrDocumentacio { param($header, $answers, $delivered)
            [void](_NvNav 'doc' ($null -ne $answers)); return @{ Action = 'back'; Answers = $(if ($null -ne $answers) { $answers } else { @{ q = 1 } }); Delivered = @{} } }
        _NvComenca '><<>>'; [void]$nv.Guio.Enqueue('back')
        Invoke-ActExtrFlow
        AssertEq ($nv.Vist -join ' ') 'cap- doc- cap+ cap+ doc+ cap+' 'navegacio extraordinaries: Enrere va a la pantalla anterior, i tornar-hi des de la llista ho troba tot'
        $Script:ActExtrPendents = @{}
    } catch {
        Assert $false ('navegacio: ha petat: ' + $_.Exception.Message + ' @ ' + $_.InvocationInfo.ScriptName + ':' + $_.InvocationInfo.ScriptLineNumber + ' vist=' + ($nv.Vist -join ' '))
    } finally { $Script:Esborranys.Clear() }
}

Write-Host "`n--- Els lligams ABANS -> DESPRES ---"
& {
    $lk = Read-LlicCataleg; $lr = Read-CatalegJson (Join-Path $EstructuralsDir 'REQ1.json'); $li = _LlicIndexReq1 $lr
    $lA = @((_LlicPuntsPerBloc $lk $li 'ABANS' $lr).Punts); $lD = @((_LlicPuntsPerBloc $lk $li 'DESPRES' $lr).Punts)
    AssertEq (@(_LlicLligamsTrencats $lA $lD) -join ' ; ') '' 'lligams: tots troben el seu punt als catalegs reals'
    AssertEq (@(_LlicLligamsTrencats @() $lD).Count) 6 'lligams: si un punt canvia de nom, es diu'
    # Cada autoritzacio porta EL SEU punt i cap mes (els que l'usuari va validar).
    $espera = [ordered]@{ 'Vector Aigua (AMB) - abocaments' = 'Vector Aigua (AMB). A'; 'Sanitat' = 'Sanitat. '; 'Educaci?' = 'Educaci?. '; 'Comer?' = 'Comer?. '
        'Incendis - informe' = 'Incendis. Acte'; 'Vector Atmosfera - Grup A/B' = 'Vector Atmosfera - control inicial'
        'Vector Atmosfera - Grup C ll*' = 'Vector Atmosfera - control inicial'; 'Vector Atmosfera - Grup C com*' = 'Vector Atmosfera - control inicial'
        'Vector S?l' = ''; 'Soroll' = ''; 'Incendis - acte' = ''; 'Vector Aigua (ACA) - abocaments' = '' }
    foreach ($k in $espera.Keys) {
        $c = @($lA | ForEach-Object { _LlicClauPunt $_ } | Where-Object { $_ -like ('Autoritzacions / Informes preceptius::' + $k) })
        AssertEq $c.Count 1 ("lligams: '$k' es UN punt d'ABANS")
        $f = @{}; $m = _LlicAplicaLligams @{ $c[0] = @{ Marcat = $true } } $lD $null $f
        $r = @($m.Keys | Where-Object { $m[$_].Marcat } | ForEach-Object { ($_ -replace '^#', '') -replace '^Controls inicials::', '' })
        if ($espera[$k] -eq '') { AssertEq $r.Count 0 ("lligams: '$k' no en porta cap") }
        else { Assert ($r.Count -eq 1 -and $r[0] -like ($espera[$k] + '*')) ("lligams: '$k' -> " + $r[0]) }
    }
    $cA = 'Autoritzacions / Informes preceptius::Vector Aigua (AMB) - abocaments'
    $cD = @($lD | ForEach-Object { _LlicClauPunt $_ } | Where-Object { $_ -like '#Vector Aigua (AMB)*' })[0]
    $si = @{ $cA = @{ Marcat = $true } }; $no = @{ $cA = @{ Marcat = $false } }
    $f = @{}; $m = _LlicAplicaLligams $si $lD $null $f; $m[$cD].Marcat = $false
    AssertEq ([bool](_LlicAplicaLligams $si $lD $m $f)[$cD].Marcat) $false 'lligams: desmarcat a ma, no es torna a marcar'
    $f = @{}; $m = _LlicAplicaLligams $si $lD $null $f
    AssertEq ([bool](_LlicAplicaLligams $no $lD $m $f)[$cD].Marcat) $false 'lligams: tret el d''ABANS, es desmarca el que havia marcat el programa'
    AssertEq ([bool](_LlicAplicaLligams $si $lD $m $f)[$cD].Marcat) $true 'lligams: i si es torna a demanar, es torna a marcar'
    $f = @{}; $m = _LlicAplicaLligams $si $lD @{ $cD = @{ Marcat = $true } } $f
    AssertEq ([bool](_LlicAplicaLligams $no $lD $m $f)[$cD].Marcat) $true 'lligams: el que havia marcat l''usuari no es desmarca mai'
    $m = @{ $cD = @{ Marcat = $false } }
    AssertEq ([bool](_LlicAplicaLligams $si $lD $m (_LlicLligatsDeFitxa $si $m))[$cD].Marcat) $false 'lligams: el que es va decidir a l''informe anterior mana'
}
