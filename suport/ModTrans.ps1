#requires -Version 5.1
<#
.SYNOPSIS
  Els informes curts del menu "Modificacio / Transmissio": MODIFICACIO NO
  SUBSTANCIAL (Llei 20/2009 i Llei 18/2020), MODIFICACIO SUBSTANCIAL (Llei
  18/2020) i TRANSMISSIO. La Modificacio Substancial de la Llei 20/2009 tambe
  surt en aquell menu, pero es una llicencia: la fa l'assistent de Llicencia
  (_MnsFaseLlicencia).

.DESCRIPTION
  Van dins de "Llicencia (Annex II / LL Prov)" perque comparteixen capcalera
  (la de LLIC, amb la linia "Classificacio:") i son del mateix tramit, pero el
  document no s'assembla gens: no hi ha bloc ABANS ni DESPRES ni deficiencies
  de projecte, nomes tres o quatre paragrafs fixos.

  L'UNICA COSA QUE ES TRIA son ELS PUNTS DE REQ1 que s'hi adjunten, amb la
  MATEIXA pantalla de sempre (Select-Items) i pintats amb la MATEIXA funcio que
  els informes de REQ1 (_WriteCatalegBody). O sigui que el format es identic per
  construccio, i si es canvia un requeriment a REQ1 aqui canvia tambe.

  La tria decideix la frase:
    - amb punts -> "...amb les seguents observacions:" i, a sota, els punts
    - sense     -> "...sense mes observacions en relacio a aquest tramit."

  Abans hi havia una enumeracio buida d'observacions perque l'usuari hi
  escrigues a ma; ara alli hi van els requeriments del cataleg. L'unica llista
  de Word buida que queda es la de les MODIFICACIONS de la MNS, que si que
  s'escriuen a ma.

  EL TEXT NO ES AQUI: viu a ESTRUCTURALS\MODTRANS.json (un sol cataleg per als
  dos informes, com va demanar l'usuari) i es pot editar des de l'editor de
  catalegs com tota la resta. Cada paragraf hi va com un node:

    tipus 'text' -> paragraf normal (Format-Body)
    tipus 'item' -> paragraf de llista de Word BUIT (Format-ListItem)

  ...i la CLAU diu quan hi entra:

    ''                    -> sempre
    'amb-observacions'    -> nomes si n'hi ha
    'sense-observacions'  -> nomes si no n'hi ha
    'llista-observacions' -> la llista de les observacions (nomes si n'hi ha)

  Al Word que va enviar l'usuari, aquestes dues variants anaven escrites en
  VERMELL, i tambe els titols "MODIFICACIO NO SUBSTANCIAL" i "TRANSMISSIO". Aquell
  color era una marca SEVA per veure que havia de canviar a cada informe, no
  part del document: els titols no s'escriuen i el text va amb el format de
  sempre (Format.ps1).

.NOTES
  CONVENCIO ASCII: el codi no porta accents. El text accentuat que va a la
  pantalla es fa amb [char]0xNN; el de l'informe surt del JSON.
#>

# ----------------------------------------------------------------------------
# FUNCIONS PURES (testejables en headless)
# ----------------------------------------------------------------------------

# Ruta del cataleg dels dos informes.
function _MnsCatalegPath {
    return [string](Join-Path $EstructuralsDir 'MODTRANS.json')
}

# Llegeix MODTRANS.json. $null si no hi es (el programa ho ha de dir, no fer com
# si res).
function Read-MnsCataleg([string]$path = '') {
    if ([string]::IsNullOrWhiteSpace($path)) { $path = _MnsCatalegPath }
    return (Read-JsonFile $path)
}

# ELS INFORMES CURTS que aporta aquest modul, amb el mateix esquema que
# _LlicFases. Cada un es una SECCIO de MODTRANS.json amb la mateixa clau.
#
# LES DUES LLEIS (l'usuari, desembre 2026): la modificacio pot anar per la Llei
# 20/2009 (els criteris de substancialitat de l'article 59.2) o per la Llei
# 18/2020 (els criteris de l'article 53 del Decret 131/2022). El document es el
# mateix -nomes canvia la frase dels criteris i, a la substancial, el nom del
# tramit-, i per aixo cada combinacio es una seccio del cataleg i no un
# interruptor al codi: l'usuari pot retocar cada text des de l'editor.
#
# 'mns' ES LA MNS DE LA LLEI 20/2009 i conserva la clau d'abans: hi ha fitxes a
# la base de llicencies i historials que la porten.
function _MnsFases {
    $o = [char]0x00F3
    return @(
        [pscustomobject]@{
            Clau = 'mns'
            Nom  = 'Modificaci' + $o + ' No Substancial L20/2009'
            Sub  = 'Criteris de substancialitat de la Llei 20/2009 (article 59.2)'
            Curt = 'MNS'
        }
        [pscustomobject]@{
            Clau = 'mns18'
            Nom  = 'Modificaci' + $o + ' No Substancial L18/2020'
            Sub  = 'Criteris de l' + [char]0x2019 + 'article 53 del Decret 131/2022'
            Curt = 'MNS18'
        }
        [pscustomobject]@{
            Clau = 'ms18'
            Nom  = 'Modificaci' + $o + ' Substancial L18/2020'
            Sub  = 'Criteris de l' + [char]0x2019 + 'article 53 del Decret 131/2022'
            Curt = 'MS18'
        }
        [pscustomobject]@{
            Clau = 'trans'
            Nom  = 'Transmissi' + $o
            Sub  = 'Transmissi' + $o + ' de la titularitat de l' + [char]0x2019 + 'activitat'
            Curt = 'Trans'
        }
    )
}

# LA MODIFICACIO SUBSTANCIAL DE LA LLEI 20/2009 NO ES UN INFORME CURT: es una
# llicencia (Annex II / LL Prov) sencera -requeriment, favorable pre i post-,
# i la fa l'assistent de Llicencia (l'usuari, desembre 2026). Al menu
# "Modificacio / Transmissio" hi surt com una opcio mes; triar-la porta a la
# tria de fase de Llicencia, i el document nomes en canvia el nom del fitxer
# (MS_...) i les conclusions favorables (_LlicConclusioText).
function _MnsFaseLlicencia {
    return [pscustomobject]@{
        Clau = 'ms20'
        Nom  = 'Modificaci' + [char]0x00F3 + ' Substancial L20/2009'
        Sub  = 'Com una llic' + [char]0x00E8 + 'ncia: requeriment, favorable pre i post'
        Curt = 'MS'
    }
}

# EL QUE OFEREIX EL MENU "Modificacio / Transmissio", en l'ordre que va donar
# l'usuari. Funcio PURA.
function _ModFases {
    $curts = @(_MnsFases)
    return @($curts[0], (_MnsFaseLlicencia), $curts[1], $curts[2], $curts[3])
}

# Es un informe CURT d'aquest modul? Funcio PURA. 'ms20' NO ho es: es una
# llicencia.
function _MnsEsFase([string]$fase) {
    foreach ($f in @(_MnsFases)) { if ([string]$f.Clau -eq [string]$fase) { return $true } }
    return $false
}

# Quins passen per les CONDICIONS (el pas de Select-LlicCondicions -Mns): les
# tres modificacions curtes. La Transmissio, no (l'usuari, octubre 2026). PURA.
function _MnsAdmetCondicions([string]$fase) {
    return (@('mns', 'mns18', 'ms18') -contains [string]$fase)
}

# El TIPUS d'informe de "Recuperar dades ultim informe" (Save-LastReport /
# Load-LastReport, Motor.ps1) de tot el que fa l'assistent de Llicencia. PURA.
# Cada modificacio i la Transmissio son un tipus a part; les tres fases de la
# llicencia, un de sol (requeriment -> pre -> post son el mateix expedient), i
# la Modificacio Substancial L20/2009, un altre.
function _LlicTipusRecupera([string]$fase, [bool]$modSubst = $false) {
    if (_MnsEsFase $fase) { return ([string]$fase).ToUpper() }
    if ($modSubst) { return 'MS20' }
    return 'LLIC'
}

# LA CLASSIFICACIO HA DE QUADRAR AMB LA LLEI DE LA MODIFICACIO (desembre 2026).
# Una MNS o una MS de la Llei 18/2020 sobre una activitat classificada per la
# Llei 20/2009 (o al reves) barrejaria les dues lleis a l'informe: la capcalera
# en diria una i els criteris, l'altra. El Pas 2 ho avisa i deixa triar; no ho
# impedeix, perque la classificacio de l'Excel tambe pot estar malament.
#
# La llei d'una classificacio tal com la munta _ClassificacioText ("Llei
# 18/2020; Epigraf ..." o "Llei 20/2009; Annex II; ...") o com l'escriu l'usuari
# ("L18 Cert", "Annex III"): 'L18', 'L20' o '' si no s'hi veu. PURA.
function _LleiDeClassificacio([string]$classif) {
    $n = _NormalitzaText $classif
    if ($n -eq '') { return '' }
    if ($n -match 'llei\s*18\s*/\s*2020' -or $n -match '^l\s*18\b') { return 'L18' }
    if ($n -match 'llei\s*20\s*/\s*2009' -or $n -match '\bannex\b') { return 'L20' }
    return ''
}

# La llei que demana cada tipus de modificacio, o '' si no se'n comprova cap
# (la Transmissio, que no depen de la llei, i la llicencia normal). PURA.
function _ModLleiTriada([string]$fase, [bool]$modSubst = $false) {
    switch ([string]$fase) {
        'mns'   { return 'L20' }
        'mns18' { return 'L18' }
        'ms18'  { return 'L18' }
    }
    if ($modSubst) { return 'L20' }
    return ''
}

# El text de l'avis del Pas 2, o '' si no cal (quadra, no es comprova o no se
# sap de quina llei es la classificacio). PURA.
function _ModAvisClassificacio([string]$fase, [bool]$modSubst, [string]$classif) {
    $vol = _ModLleiTriada $fase $modSubst
    if ($vol -eq '') { return '' }
    $te = _LleiDeClassificacio $classif
    if ($te -eq '' -or $te -eq $vol) { return '' }
    $nom = if ($modSubst -and -not (_MnsEsFase $fase)) { [string](_MnsFaseLlicencia).Nom }
           else { [string](@(_MnsFases) | Where-Object { [string]$_.Clau -eq $fase } | Select-Object -First 1).Nom }
    $llei = @{ L18 = 'Llei 18/2020'; L20 = 'Llei 20/2009' }
    $a = [char]0x00E0; $o = [char]0x00F3
    return ("L'activitat consta classificada per la " + $llei[$te] + ":`n    " + ([string]$classif).Trim() + "`n`n" +
            'per' + [char]0x00F2 + ' has triat ' + [char]0x00AB + $nom + [char]0x00BB + ', que ' + [char]0x00E9 + 's de la ' + $llei[$vol] + ".`n`n" +
            "Vols fer l'informe igualment?`n`n" +
            "No: tornes a les dades de l'activitat per corregir la classificaci" + $o + ", o amb Enrere tries un altre tipus d'informe.")
}

# La seccio del cataleg d'una fase (la clau del node = la clau de la fase).
function _MnsSeccio($cat, [string]$fase) {
    if ($null -eq $cat) { return $null }
    foreach ($s in @($cat.nodes)) {
        if ([string]$s.clau -eq [string]$fase) { return $s }
    }
    return $null
}

# HI ENTRA, aquest node? Funcio PURA. La clau diu de quina variant es; qualsevol
# altra clau (o cap) vol dir que hi va sempre.
#
# LES CONDICIONS (octubre 2026, nomes MNS; com els favorables de llicencia):
#   'sense-observacions-condicions'  la frase favorable SENSE observacions quan
#                                     hi ha condicions (...i sota les condicions
#                                     que es determinen en els seguents informes
#                                     (adjunts a continuacio):); llavors la de
#                                     'sense-observacions' no hi va.
#   'condicions'                      la linia "i sota les condicions..." AMB
#                                     observacions. No surt en aquest bucle: va
#                                     DARRERE dels punts de REQ1 (Build-MnsBlocs).
function _MnsNodeEntra([string]$clau, [bool]$ambObservacions, [bool]$ambCondicions = $false) {
    switch (([string]$clau).Trim().ToLower()) {
        'amb-observacions'    { return $ambObservacions }
        'sense-observacions'  { return (-not $ambObservacions -and -not $ambCondicions) }
        'sense-observacions-condicions' { return (-not $ambObservacions -and $ambCondicions) }
        'condicions'          { return $false }
        'llista-observacions' { return $ambObservacions }
    }
    return $true
}

# Els textos de les condicions si el cataleg de l'usuari encara no els porta
# (un MODTRANS.json d'abans): val mes la frase d'aqui que un informe que anuncia
# condicions sense dir-ho. Es el mateix text que hi ha al cataleg del repositori.
#
# $fase: la Modificacio Substancial L18/2020 diu "Substancial", no "NO
# substancial" (era l'unic text del tramit escrit aqui).
function _MnsTextCondicions([string]$clau, [string]$fase = 'mns') {
    $c = 'sota les condicions que es determinen en els seg' + [char]0x00FC + 'ents informes (adjunts a continuaci' + [char]0x00F3 + '):'
    if ($clau -eq 'condicions') { return ('**i ' + $c + '**') }
    $tramit = if ([string]$fase -eq 'ms18') { 'Substancial' } else { 'NO substancial' }
    return ('**S' + [char]0x2019 + 'informa FAVORABLEMENT de la Modificaci' + [char]0x00F3 + ' ' + $tramit + ' presentada sense m' + [char]0x00E9 +
            's observacions en relaci' + [char]0x00F3 + ' a aquest tr' + [char]0x00E0 + 'mit i ' + $c + '**')
}

# Les linies d'un node de la seccio pel seu clau, o $null si no n'hi ha. PURA.
function _MnsLiniesNode($cat, [string]$fase, [string]$clau) {
    $sec = _MnsSeccio $cat $fase
    if ($null -eq $sec) { return $null }
    foreach ($nd in @($sec.fills)) {
        if (([string]$nd.clau).Trim().ToLower() -ne $clau) { continue }
        $linies = New-Object System.Collections.ArrayList
        foreach ($p in @($nd.cos)) { [void]$linies.Add((_JsonParaToBodyLine $p)) }
        return ,$linies.ToArray()
    }
    return $null
}

# FAVORABLE O DESFAVORABLE (l'usuari, desembre 2026): amb observacions es pot
# informar DESFAVORABLEMENT ("pero tambe favorablement si les observacions son
# menors"), i "la resta del text sera el mateix". Per aixo NO hi ha una segona
# frase al cataleg: es la mateixa de 'amb-observacions' amb una sola paraula
# canviada, i si l'usuari la retoca a l'editor, el desfavorable el segueix.
# Funcio PURA. Nomes la paraula en MAJUSCULES i sencera: un "favorablement" en
# minuscules dins d'una altra frase no es la decisio.
function _MnsDesfavorable([string]$linia) {
    return ($linia -creplace '(?<![A-Za-z])FAVORABLEMENT(?![A-Za-z])', 'DESFAVORABLEMENT')
}

# Les dues opcions de la tria del final (Select-LlicFase), en l'ordre de la
# pantalla. PURA.
function _MnsOpcionsSentit {
    return @(
        @{ Clau = 'fav';    Nom = 'Informar FAVORABLEMENT';    Sub = 'Les observacions s' + [char]0x00F3 + 'n menors' },
        @{ Clau = 'desfav'; Nom = 'Informar DESFAVORABLEMENT'; Sub = 'Les observacions no permeten informar-la favorablement' }
    )
}

# El pas de l'assistent despres de la tria favorable / desfavorable (23): les
# CONDICIONS (21) nomes si el tipus en porta i es FAVORABLE ("si es
# desfavorable no pot tenir condicions", l'usuari, desembre 2026); si no,
# generar (22). PURA.
function _MnsPasDespresSentit([string]$fase, [bool]$desfavorable) {
    if ((_MnsAdmetCondicions $fase) -and -not $desfavorable) { return 21 }
    return 22
}

# ELS PARAGRAFS d'un informe, en ordre i ja decidits. Funcio PURA: retorna
# @{ Tipus; Linies } amb Tipus 'text' (paragraf normal) o 'llista' (paragraf de
# llista de Word). Es el que escriu el document i tambe el que ensenya la vista
# en Word del cataleg: no hi pot haver dues versions del mateix.
# $desfavorable nomes compta amb observacions; Desfav diu a quin paragraf s'ha
# canviat la paraula (Build-MnsBlocs peta si no n'hi ha cap).
function _MnsParagrafs($cat, [string]$fase, [bool]$ambObservacions, [bool]$ambCondicions = $false, [bool]$desfavorable = $false) {
    $out = New-Object System.Collections.ArrayList
    $sec = _MnsSeccio $cat $fase
    if ($null -eq $sec) { return $out.ToArray() }
    $teFraseCond = $false
    foreach ($nd in @($sec.fills)) {
        if (-not (_MnsNodeEntra ([string]$nd.clau) $ambObservacions $ambCondicions)) { continue }
        $tipus = if ([string]$nd.tipus -eq 'item') { 'llista' } else { 'text' }
        $linies = New-Object System.Collections.ArrayList
        foreach ($p in @($nd.cos)) { [void]$linies.Add((_JsonParaToBodyLine $p)) }
        $esCond = (([string]$nd.clau).Trim().ToLower() -eq 'sense-observacions-condicions')
        if ($esCond) { $teFraseCond = $true }
        $desf = $false
        if ($desfavorable -and $ambObservacions -and ([string]$nd.clau).Trim().ToLower() -eq 'amb-observacions') {
            for ($i = 0; $i -lt $linies.Count; $i++) {
                $nova = _MnsDesfavorable ([string]$linies[$i])
                if ($nova -cne [string]$linies[$i]) { $linies[$i] = $nova; $desf = $true }
            }
        }
        [void]$out.Add(@{ Tipus = $tipus; Linies = $linies.ToArray(); Condicions = $esCond; Desfav = $desf })
    }
    # Un cataleg d'abans sense la frase de les condicions: la d'aqui.
    if ($ambCondicions -and -not $ambObservacions -and -not $teFraseCond) {
        [void]$out.Add(@{ Tipus = 'text'; Linies = @((_MnsTextCondicions 'sense-observacions-condicions' $fase)); Condicions = $true })
    }
    return $out.ToArray()
}

# QUINES CONCLUSIONS van a l'informe. Funcio PURA (rep les dues llistes de
# conclusions ja llegides del cataleg).
#
#   MNS       -> SEMPRE l'avis de l'article 59.1.d: val per a qualsevol
#                modificacio no substancial, hi hagi observacions o no. NOMES
#                la de la Llei 20/2009 ('mns'): l'article 59.1.d es d'aquella
#                llei, i a les de la Llei 18/2020 (no substancial i
#                substancial) l'usuari no hi vol cap conclusio propia
#                (desembre 2026).
#   amb punts -> i la conclusio de REQUERIMENT de REQ1, la mateixa que fan
#                servir els requeriments normals (no se'n fa cap copia).
#
# Si no en queda cap -Transmissio o modificacio L18/2020 sense punts-,
# l'informe no porta bloc de
# CONCLUSIONS: la conclusio ja es dins del text fix.
function _MnsTriaConclusions($selMns, $selReq1, [string]$fase, [bool]$ambObservacions) {
    $out = New-Object System.Collections.ArrayList
    if ([string]$fase -eq 'mns') {
        foreach ($x in @($selMns)) { [void]$out.Add($x) }
    }
    if ($ambObservacions) {
        foreach ($x in @(Build-ConclusionsFromTitles $selReq1 @('Requeriment'))) { [void]$out.Add($x) }
    }
    return $out.ToArray()
}

# ...i la versio que llegeix el cataleg (no es pura, per aixo va a part).
function _MnsConclusions([string]$fase, [bool]$ambObservacions) {
    $mns = $null; $req1 = $null
    try { $mns = Read-Conclusions $ConclusionsPath 'MNS' } catch { }
    try { $req1 = Read-Conclusions $ConclusionsPath 'REQ1' } catch { }
    $sMns = if ($null -ne $mns) { @($mns.Selectable) } else { @() }
    $sReq = if ($null -ne $req1) { @($req1.Selectable) } else { @() }
    return (_MnsTriaConclusions $sMns $sReq $fase $ambObservacions)
}

# Nom del fitxer de sortida (mateix patro que la resta: data al principi).
#
# ELS NOMS DELS FITXERS (l'usuari, novembre 2026): data_[Tipus_]ReqN_GIA n,
# perque el seguiment en faci el ReqN+1 i tots es llegeixin igual a la carpeta.
# Amb observacions (punts de REQ1) es un requeriment: MNS_Req1 / Trans_Req1, i
# el seguiment en fara el Req2. Sense, un favorable: MNS_Fav / Trans_Fav.
function _MnsNomFitxer([datetime]$data, [string]$fase, [string]$idGia, [bool]$ambObservacions = $false) {
    $curt = 'MNS'
    foreach ($f in @(_MnsFases)) { if ([string]$f.Clau -eq [string]$fase) { $curt = [string]$f.Curt } }
    $tipus = if ($ambObservacions) { 'Req1' } else { 'Fav' }
    return (_NomInformeFitxer $data ($curt + '_' + $tipus) $idGia)
}

# ----------------------------------------------------------------------------
# COMPOSICIO DEL DOCUMENT: BLOCS PURS + Write-Informe (MotorInforme.ps1)
# ----------------------------------------------------------------------------
# L'informe sencer en blocs. Funcio PURA. $model: Fase, Header, Fields, Punts
# (les seccions de REQ1 triades), Cataleg (MODTRANS.json) i CondicionsActors
# (els que posen condicions, nomes MNS).
#
# AMB CONDICIONS (octubre 2026, l'usuari; "tot igual que el favorable pre de
# llicencia"): la frase les anuncia i a sota hi van els actors (a., b., c.),
# els seus informes s'adjunten darrere en passar-ho a PDF.
#   sense observacions -> "...sense mes observacions en relacio a aquest tramit
#                          i sota les condicions ... (adjunts a continuacio):" + llista
#   amb observacions   -> "...amb les seguents observacions:" -> punts de REQ1 ->
#                          "i sota les condicions ... (adjunts a continuacio):" +
#                          llista -> CONCLUSIONS
function Build-MnsBlocs($model) {
    $b = New-Object System.Collections.ArrayList
    $fields = $model.Fields
    # HI HA PUNTS DE REQ1? Es l'unica cosa que decideix la frase i la conclusio.
    # Els $null fora: una tria buida que arribi com a @($null) NO son
    # observacions (abans comptava com una seccio i deia "amb observacions").
    $seccions = @(@($model.Punts) | Where-Object { $null -ne $_ })
    $amb = ($seccions.Count -gt 0)
    $actorsCond = @(@($model.CondicionsActors) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
    $ambCond = ($actorsCond.Count -gt 0 -and (_MnsAdmetCondicions ([string]$model.Fase)))
    # DESFAVORABLE nomes amb observacions: sense, no hi ha res a triar. I un
    # desfavorable NO porta condicions (l'usuari, desembre 2026), encara que
    # n'arribin: ni la frase, ni la llista d'actors.
    $desf = ($amb -and [bool]$model.Desfavorable)
    if ($desf) { $actorsCond = @(); $ambCond = $false }
    $paragrafs = @(_MnsParagrafs $model.Cataleg ([string]$model.Fase) $amb $ambCond $desf)
    # Si el cataleg ja no diu FAVORABLEMENT a la frase d'amb observacions, el
    # desfavorable no tindria on posar-se i sortiria un FAVORABLE sense dir-ho
    # ningu. Val mes petar amb el motiu.
    if ($desf -and -not (@($paragrafs | Where-Object { [bool]$_.Desfav }).Count -gt 0)) {
        throw ("La frase 'amb observacions' de MODTRANS.json no diu FAVORABLEMENT: no en puc fer la versi" + [char]0x00F3 +
               ' desfavorable. Revisa-la a l' + [char]0x2019 + 'editor de cat' + [char]0x00E0 + 'legs.')
    }

    # CADA PARAGRAF DEL CATALEG ES UN ITEM, sigui text o llista, i despres de
    # cada un hi va l'aire d'un item (Format-Aire 'item': la bandera
    # SpacerAfterItem de Format.ps1). Una sola regla per a tots: abans el de
    # llista se la saltava i el "1." quedava enganxat al paragraf de sota.
    foreach ($p in $paragrafs) {
        if ([string]$p.Tipus -eq 'llista') {
            # El paragraf de llista va BUIT: l'omple l'usuari al Word. AMB PICS,
            # no numerada (l'usuari, novembre 2026, amb l'informe MNS del GIA
            # 341): el Seguiment llegeix com a REQUERIMENT qualsevol llista
            # DECIMAL de nivell 0, i en fer el seguiment d'una MNS preguntava
            # per les modificacions, que no son res a esmenar. La mateixa llista
            # de pics que la marca [LLISTA] dels catalegs.
            [void]$b.Add(@{ T = 'llista'; Text = ''; Pics = $true })
        } else {
            foreach ($l in @(Apply-FieldsToLines $p.Linies $fields)) {
                foreach ($x in @(_BlocsDeLinia ([string]$l) $false)) { [void]$b.Add($x) }
            }
        }
        [void]$b.Add(@{ T = 'aire'; Clau = 'item' })
        # Sense observacions, la llista va just sota la frase que l'anuncia.
        if ([bool]$p.Condicions) { foreach ($x in @(_LlicBlocsActorsCondicions $actorsCond)) { [void]$b.Add($x) } }
    }

    # ELS PUNTS DE REQ1, amb la MATEIXA funcio que els informes de REQ1: el
    # format es identic per construccio i no n'hi ha cap copia.
    if ($amb) { foreach ($x in @(Build-CatalegBlocs $seccions $fields '')) { [void]$b.Add($x) } }

    # Amb observacions, les condicions van DARRERE dels punts, en una linia nova.
    if ($amb -and $ambCond) {
        $lin = _MnsLiniesNode $model.Cataleg ([string]$model.Fase) 'condicions'
        if ($null -eq $lin) { $lin = @((_MnsTextCondicions 'condicions' ([string]$model.Fase))) }
        foreach ($l in @(Apply-FieldsToLines $lin $fields)) {
            foreach ($x in @(_BlocsDeLinia ([string]$l) $false)) { [void]$b.Add($x) }
        }
        [void]$b.Add(@{ T = 'aire'; Clau = 'item' })
        foreach ($x in @(_LlicBlocsActorsCondicions $actorsCond)) { [void]$b.Add($x) }
    }

    # CONCLUSIONS. El bloc nomes surt si te alguna linia; el tancament hi va
    # sempre, com a la resta d'informes (son els nodes 'sempre' del cataleg).
    $concl = @(_MnsConclusions ([string]$model.Fase) $amb)
    $cap = if ($concl.Count -gt 0) { 'CONCLUSIONS' } else { '' }
    foreach ($x in @(_BlocsConclusions $cap $concl (Get-TextTancament) $fields)) { [void]$b.Add($x) }
    return $b.ToArray()
}

function Build-MnsDocument($word, $model) {
    $header = $model.Header
    # Amb observacions = amb algun punt de REQ1 (la mateixa regla que Build-MnsBlocs).
    $ambObs = (@(@($model.Punts) | Where-Object { $null -ne $_ }).Count -gt 0)
    $baseName = _MnsNomFitxer (Get-Date) ([string]$model.Fase) ([string]$header['ID_GIA']) $ambObs
    $blocs = Build-MnsBlocs $model
    # La capcalera GENERAL, com tots els informes (desembre 2026: la de
    # llicencia i la general es van fondre en una de sola).
    return Write-InformeDocx $word $baseName '' $header {
        param($sel)
        [void](Write-Informe $sel $blocs)
    }
}

# ----------------------------------------------------------------------------
# NO HI HA PANTALLA PROPIA
# ----------------------------------------------------------------------------
# Abans hi havia Select-MnsObservacions, que nomes preguntava "hi ha
# observacions?". Ara la pregunta es "quins punts de REQ1 hi adjuntes?", i
# aquella pantalla ja existeix: es Select-Items, la mateixa del pas Projecte de
# Llicencia i la de "Requeriment - Nou". No s'hi inventa res.
