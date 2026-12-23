#requires -Version 5.1
<#
.SYNOPSIS
  Informe de LLICENCIA d'activitat (Annex II de la Llei 20/2009 i llicencia
  provisional). Tres informes encadenats sobre el mateix expedient.

.DESCRIPTION
  El full de ruta d'una llicencia son TRES informes:

    1. REQUERIMENT           "Cal requerir l'esmena de les deficiencies..."
    2. FAVORABLE PRE         "S'informa favorablement a l'espera de rebre la
                              citada documentacio..." (+ condicions, opcional)
    3. FAVORABLE POST        "S'informa favorablement l'activitat i es dona per
                              tancat l'expedient." (+ condicions, opcional)

  El primer es opcional, pero es fa gairebe sempre.

  DIFERENCIA AMB UN REQUERIMENT NORMAL: aqui els punts no son deficiencies sino
  DOCUMENTACIO, i surten TANT si es te com si no. Per cada punt s'hi tria:
    - "No es disposa..."  -> NEGRETA (falta)
    - "Es disposa... (Id Firmadoc: ...)" -> sense negreta (ja hi es)
  Al Word que feia servir l'usuari sortien en verd, pero el color era una MARCA
  SEVA per veure que havia de canviar a cada informe; al document generat van
  amb el color de sempre (Format.ps1).

  D'ON SURT EL TEXT: el cos de cada punt es de REQ1, EN VIU. LLIC.json nomes hi
  afegeix el que es propi de Llicencia (els dos comentaris i el "Quan:") i una
  CLAU que apunta a l'item de REQ1 ("Seccio::Titol"). Aixi, canviar un text a
  REQ1 el canvia tambe aqui i no hi ha dues copies per mantenir. Els punts que
  no tenen equivalent a REQ1 porten el text a LLIC (no duen clau).

  ESTRUCTURA DE L'INFORME:
    DOCUMENTACIO NECESSARIA ABANS DE LA RESOLUCIO...
      (punt condicional segons Annex II / llicencia provisional)
      Autoritzacions / Informes preceptius   <- bloc ABANS de LLIC
      Projecte                               <- requeriments normals de REQ1
      Documentacio                           <- tecnic redactor + Id Firmadoc
    DOCUMENTACIO NECESSARIA DESPRES DE LA RESOLUCIO... (amb "Quan:")
    Conclusio de la fase
    ANNEX 1   <- nomes si REQUERIMENT i llicencia provisional

  Les funcions de dades son PURES (es proven en headless, sense Word); nomes
  l'assistent i la composicio del document fan servir WinForms i Word COM.
#>

# Avisa d'on ha quedat l'informe i el deixa obert al Word, com la resta de
# fluxos del programa. Es un sol lloc perque els dos camins de l'assistent
# -l'informe llarg i els dos curts- acabin exactament igual.
function _LlicObreIAvisa($word, [string]$out) {
    # Primer s'obre (al Word de l'usuari) i despres s'avisa: el Word del
    # programa ja s'ha tancat (Show-InformeAlUsuari, Motor.ps1).
    Show-InformeAlUsuari $word $out
    [System.Windows.Forms.MessageBox]::Show(
        "Informe generat:`n$out", 'Finalitzat', 'OK', 'Information') | Out-Null
}

# EL TITOL DE CADA ASSISTENT (el menu i la base de llicencies hi entren tots dos).
# Des del desembre de 2026 el de les modificacions es diu "Modificacio /
# Transmissio": ja no son nomes les no substancials.
function _LlicTitolAssistent([bool]$mns) {
    if ($mns) { return ((_MnsNomMenu) + ' - Pas 1') }
    return ('Llic' + [char]0x00E8 + 'ncia - Pas 1')
}

# El nom del menu i de l'assistent de les modificacions. Un sol lloc.
function _MnsNomMenu {
    return ('Modificaci' + [char]0x00F3 + ' / Transmissi' + [char]0x00F3)
}

# DES D'UNA FITXA DE LA BASE (boto "Generar" de Show-LlicenciaDb): l'assistent
# que toca segons la fitxa, amb $gen de Get-LlicenciaGenerarDades.
# Una fitxa d'una Modificacio Substancial L20/2009 (ModSubst) obre l'assistent
# de les modificacions amb aquella opcio i la fase de llicencia ja triades.
function Invoke-LlicenciaDesDeFitxa($gen) {
    if ($null -eq $gen) { return }
    $mod = ([bool]$gen.Mns -or [bool]$gen.ModSubst)
    $fases = if ($mod) { _ModFases } else { _LlicFases }
    Invoke-LlicenciaWizard $fases (_LlicTitolAssistent $mod) $gen.Header ([string]$gen.Fase) ([bool]$gen.Prov) ([bool]$gen.ModSubst)
}

# ----------------------------------------------------------------------------
# PUNT D'ENTRADA (des del menu)
# ----------------------------------------------------------------------------
# $fases: quines fases ofereix aquest assistent. El menu principal en te DUES
# entrades -Llicencia (_LlicFases) i Modificacio / Transmissio (_ModFases)- i
# totes dues passen per aqui: comparteixen capcalera, tramit i
# base de dades, i el que canvia es nomes el document que en surt.
# $preHeader / $preFase / $preProv / $preModSubst: l'assistent obert des d'una
# fitxa de la base de llicencies (boto "Generar"): l'activitat, la fase i el
# tipus ja triats.
#
# LA MODIFICACIO SUBSTANCIAL L20/2009 (desembre 2026) es una opcio del menu de
# les modificacions ('ms20', _MnsFaseLlicencia) que porta a la tria de fase de
# LLICENCIA (pas 11) i a partir d'alla es l'informe llarg de sempre, amb
# $st.ModSubst: el document en canvia el nom del fitxer i les conclusions
# favorables. $st.Fase es SEMPRE una fase de llicencia; 'ms20' no s'hi desa mai.
#
# La capcalera es busca a l'Excel NOMES el primer cop que s'hi passa: si
# l'usuari hi torna Enrere, el que hi hagi escrit mana.
function Invoke-LlicenciaWizard($fases = $null, [string]$titol = '', $preHeader = $null, [string]$preFase = '', $preProv = $null, [bool]$preModSubst = $false) {
    $llic = Read-LlicCataleg
    if ($null -eq $llic) {
        [System.Windows.Forms.MessageBox]::Show(
            ("No s'ha trobat ESTRUCTURALS\LLIC.json.`n`nAquest fitxer es la base de dades de Llicencia " +
             "(que aporta cada requeriment i que no). Fes 'Actualitzar.bat' per baixar-lo."),
            'Llicencia', 'OK', 'Error') | Out-Null
        return
    }

    $word = $null
    # $st.Fields es el diccionari de camps COMPARTIT de tot l'assistent (el
    # mateix paper que a Invoke-NouWizard): els [CAMP:]/[OPCIO:] s'hi omplen
    # alla on surten i despres la composicio els hi busca.
    # La fase inicial surt de la llista d'AQUEST assistent, no d'un literal: la
    # de MNS/Transmissio no te cap 'requeriment'.
    $faseIni = if ($preFase) { $preFase } else { 'requeriment' }
    $llistaFases = if ($null -ne $fases) { $fases } else { _LlicTotesLesFases }
    $faseSt = if ($preModSubst) { _LlicFasePerDefecte (_LlicFases) $faseIni } else { _LlicFasePerDefecte $llistaFases $faseIni }
    $st = @{ Fase = $faseSt; ModSubst = [bool]$preModSubst
             Prov = [bool]$preProv; Tecnic = @{}
             HeaderPre = $preHeader; CercaHeader = ($null -ne $preHeader)
             # Els actors marcats al pas de les condicions. $null = encara no
             # s'hi ha passat (i llavors se'n proposen segons el bloc ABANS).
             CondActors = $null
             # Els de la MNS van a part: no son els de la llicencia (que
             # Restore-LlicenciaState recupera de la fitxa).
             MnsCondActors = $null; MnsAdjunts = @(); MnsDesfavorable = $false
             Fields = [ordered]@{}
             # El que s'havia triat a cada pantalla de documentacio, per no
             # perdre-ho quan l'usuari torna ENRERE (era exactament el que
             # passava: tornaves i havies de tornar a marcar-ho tot).
             MemAbans = $null; MemDespres = $null
             # De quin ID GIA s'ha llegit la fitxa ($null = encara de cap; pas 2).
             DbGia = $null
             # Els punts de DESPRES que ha marcat el programa per un lligam amb
             # ABANS (_LlicAplicaLligams).
             LligatsFets = @{}
             # "Recuperar dades ultim informe" premut i despres Enrere.
             Recuperat = $null }
    # El que va quedar a mitges en aquest mateix assistent (Esborranys.ps1).
    # Venint del boto "Generar" d'una fitxa, el d'aquella activitat: si el del
    # menu es d'una altra, ni es toca ni es pregunta.
    $clauEsb = 'llic|' + $titol
    $giaVol = if ($null -ne $preHeader) { ([string](ConvertTo-Mapa $preHeader)['ID_GIA']).Trim() } else { '' }
    if ($giaVol -ne '' -and (Get-EsborranyGia $clauEsb) -ne $giaVol) { $clauEsb += '|' + $giaVol }
    $esb = Get-Esborrany $clauEsb
    if ($null -ne $esb) {
        $st = $esb.St
        foreach ($k in 'Req1', 'IdxReq1', 'SeccionsProjecte', 'MnsCataleg') { $st[$k] = $null }   # els catalegs, sempre del disc
    }
    $fet = $false
    $step = 1
    try {
        while ($true) {
            switch ($step) {
                1 {
                    $marca = if ($null -ne $fases -and -not (_LlicLlistaTeFasesLlarga $fases)) { _MnsNomMenu } else { '' }
                    $selPas1 = if ($st.ModSubst) { [string](_MnsFaseLlicencia).Clau } else { $st.Fase }
                    $r = Select-LlicFase $selPas1 $st.Prov $fases $titol $marca
                    if ($null -ne $r.Prov) { $st.Prov = [bool]$r.Prov }
                    if ($r.Nav -ne 'fwd') {
                        $st.ModSubst = ([string]$r.Fase -eq [string](_MnsFaseLlicencia).Clau)
                        if ($r.Fase -and -not $st.ModSubst) { $st.Fase = [string]$r.Fase }
                        return
                    }
                    # La Modificacio Substancial L20/2009: a triar la fase de
                    # llicencia (pas 11). $st.Fase no es toca: si l'usuari torna
                    # Enrere, hi trobara el que havia triat.
                    if ([string]$r.Fase -eq [string](_MnsFaseLlicencia).Clau) { $st.ModSubst = $true; $step = 11; break }
                    $st.ModSubst = $false
                    $st.Fase = [string]$r.Fase
                    $step = 2
                }
                11 {
                    # La MATEIXA pantalla del pas 1 de Llicencia, amb les tres
                    # fases i la casella de la llicencia provisional.
                    $mod = _MnsFaseLlicencia
                    $r = Select-LlicFase (_LlicFasePerDefecte (_LlicFases) ([string]$st.Fase)) $st.Prov (_LlicFases) ([string]$mod.Nom + ' - Pas 1') ([string]$mod.Nom)
                    if ($r.Fase) { $st.Fase = [string]$r.Fase }
                    $st.Prov = [bool]$r.Prov
                    if ($r.Nav -ne 'fwd') { $step = 1; break }
                    $step = 2
                }
                2 {
                    # "Recuperar dades ultim informe" porta l'ultim informe
                    # d'AQUEST tipus (_LlicTipusRecupera): abans portava l'ultim
                    # de qualsevol, i des d'una MNS sortia un "Requeriment - Nou".
                    $r = Get-HeaderData -preload $st.HeaderPre -Cerca:([bool]$st.CercaHeader) -tipus (_LlicTipusRecupera ([string]$st.Fase) ([bool]$st.ModSubst))
                    $st.CercaHeader = $false
                    $st.HeaderPre = $r.Data
                    if ($null -ne $r.Recovered) { $st.Recuperat = $r.Recovered }
                    if ($r.Nav -eq 'back') { $step = $(if ($st.ModSubst) { 11 } else { 1 }); break }
                    $st.Header = $r.Data
                    # LA CLASSIFICACIO. Des del desembre de 2026 el Pas 2 ja en
                    # te el camp (la porten tots els informes); si arriba buit,
                    # es completa aqui des de l'Excel, per ID GIA.
                    $st.Header['CLASSIFICACIO'] = _LlicClassificacio $st.Header
                    # I HA DE QUADRAR AMB LA LLEI DE LA MODIFICACIO TRIADA
                    # (_ModAvisClassificacio): si no, es pregunta. "No" torna al
                    # Pas 2 amb el que s'hi havia escrit, per corregir-la o anar
                    # Enrere a triar un altre tipus.
                    $avisLlei = _ModAvisClassificacio ([string]$st.Fase) ([bool]$st.ModSubst) ([string]$st.Header['CLASSIFICACIO'])
                    if ($avisLlei -ne '') {
                        $resp = [System.Windows.Forms.MessageBox]::Show($avisLlei, ('Classificaci' + [char]0x00F3), 'YesNo', 'Warning')
                        if ([string]$resp -ne 'Yes') { $step = 2; break }
                    }
                    # LA MEMORIA D'AQUESTA LLICENCIA. Un informe de llicencia
                    # gairebe mai va sol (requeriment -> favorable pre -> post) i
                    # fins ara el segon tornava a demanar-ho TOT, Id Firmadoc i
                    # expedients inclosos. Es carrega UNA sola vegada per GIA:
                    # si l'usuari torna Enrere, el que acaba d'editar mana. Pero
                    # si torna enrere i posa un ALTRE GIA, es comenca de nou: fins
                    # al desembre de 2026 el tecnic, els punts i les condicions
                    # del primer es quedaven i es desaven a la fitxa del segon.
                    # PERO ES PREGUNTA: corregir un ID mal escrit no es canviar
                    # d'activitat, i llencar-ho tot seria perdre la feina.
                    $giaAra = ([string]$st.Header['ID_GIA']).Trim()
                    if ($null -ne $st.DbGia -and [string]$st.DbGia -ne $giaAra -and (_LlicTeFeina $st) -and
                        (Test-ConservarEnCanviarGia ([string]$st.DbGia) $giaAra)) { $st.DbGia = $giaAra }
                    if ($null -eq $st.DbGia -or [string]$st.DbGia -ne $giaAra) {
                        if ($null -ne $st.DbGia) { Clear-LlicenciaState $st }
                        $st.DbGia = $giaAra
                        $rec = $null
                        try { $rec = Get-LlicenciaRecord (Load-LlicenciaDb) ([string]$st.Header['ID_GIA']) } catch {
                            [System.Windows.Forms.MessageBox]::Show(
                                ("No s'han pogut recuperar les dades desades d'aquesta llic" + [char]0x00E8 + "ncia: caldr" + [char]0x00E0 + " omplir-les.`n`n" + $_.Exception.Message),
                                'Llicencia', 'OK', 'Warning') | Out-Null
                        }
                        if ($null -ne $rec) {
                            [void](Restore-LlicenciaState $rec $st)
                            $quan = Get-LlicenciaDataText $rec
                            [System.Windows.Forms.MessageBox]::Show(
                                ("S'han recuperat les dades de l'informe de llic" + [char]0x00E8 + 'ncia del ' + $quan + ".`n`n" +
                                 "Ho trobaras ja marcat i omplert als passos seguents; canvia el que calgui."),
                                'Llicencia', 'OK', 'Information') | Out-Null
                        }
                    }
                    # EL QUE ES VA RECUPERAR al pas 2 (l'ultim informe d'aquest
                    # tipus): els punts de REQ1 i els seus camps. Despres de la
                    # base de llicencies: l'usuari ho ha demanat expressament.
                    if ($null -ne $st.Recuperat) {
                        $rec = _LlicRecuperatPunts $st.Recuperat
                        if ($null -ne $rec) { $st.ProjKeys = $rec.Keys; $st.ProjVals = $rec.Vals }
                        $st.Recuperat = $null
                    }
                    # ELS INFORMES CURTS (les modificacions i la Transmissio)
                    # no tenen ni blocs de documentacio ni deficiencies de
                    # projecte: nomes cal saber si hi ha observacions.
                    $step = if (_MnsEsFase ([string]$st.Fase)) { 20 } else { 3 }
                }
                20 {
                    if ($null -eq $st.MnsCataleg) { $st.MnsCataleg = Read-MnsCataleg }
                    if ($null -eq $st.MnsCataleg) {
                        [System.Windows.Forms.MessageBox]::Show(
                            ("No trobo el cataleg MODTRANS.json a ESTRUCTURALS.`n`n" +
                             "Sense el text no es pot fer aquest informe."),
                            'Llicencia', 'OK', 'Error') | Out-Null
                        return
                    }
                    # Un MODTRANS.json d'abans de les modificacions de la Llei
                    # 18/2020 no en porta el text: l'informe sortiria buit.
                    if ($null -eq (_MnsSeccio $st.MnsCataleg ([string]$st.Fase))) {
                        $nomF = [string]$st.Fase
                        foreach ($f in @(_MnsFases)) { if ([string]$f.Clau -eq [string]$st.Fase) { $nomF = [string]$f.Nom } }
                        [System.Windows.Forms.MessageBox]::Show(
                            ("El cataleg MODTRANS.json no porta el text de '" + $nomF + "'.`n`n" +
                             "Fes 'Actualitzar.bat' per baixar-lo (o afegeix-hi la seccio des de l'editor de catalegs)."),
                            (_MnsNomMenu), 'OK', 'Error') | Out-Null
                        $step = 1; break
                    }
                    # QUINS PUNTS DE REQ1 S'HI ADJUNTEN. Amb la pantalla de
                    # sempre (Select-Items) i el cataleg SENCER de REQ1: aqui no
                    # hi ha cap seccio que sobri, perque no s'ha demanat res
                    # abans. -permetreBuit: no marcar-ne cap vol dir "sense mes
                    # observacions", que es un cas ben normal.
                    if ($null -eq $st.Req1) {
                        $st.Req1 = Get-ParsedCataleg -path (Join-Path $EstructuralsDir 'REQ1.json')
                        $st.IdxReq1 = _LlicIndexReq1 $st.Req1
                    }
                    $r = Select-Items -sections @($st.Req1.Sections) -preloadSelectedKeys $st.ProjKeys `
                            -fields $st.Fields -preloadValues $st.ProjVals -permetreBuit $true
                    if ($r.Nav -eq 'stay') { break }
                    # Enrere tambe recorda la tria (vegeu el pas 5).
                    $st.ProjSel = $r.Data
                    $st.ProjKeys = Get-SelectedKeysFromResult $st.ProjSel
                    $st.ProjVals = Get-FieldValuesForSession $st.Fields
                    if ($r.Nav -eq 'back') { $step = 2; break }
                    # Primer FAVORABLE O DESFAVORABLE (23) i despres, nomes si
                    # es favorable, les CONDICIONS (21).
                    $st.MnsAdjunts = @()
                    $step = 23
                }
                21 {
                    # Surten SENSE marcar (no hi ha bloc ABANS d'on proposar-ne):
                    # nomes es recorda el que s'hagi triat en aquesta sessio i el
                    # PDF de cada actor (de la fitxa de la llicencia).
                    $actors = @(_LlicActorsCondicions $llic)
                    $pre = if ($null -ne $st.MnsCondActors) { @($st.MnsCondActors) } else { @() }
                    $r = Select-LlicCondicions $actors $pre $st.CondPdfs -Mns
                    # Enrere: a la tria del sentit si n'hi ha hagut (amb
                    # observacions); si no, el 23 tornaria a passar aqui sol.
                    if ($r.Nav -ne 'fwd') {
                        $st.MnsCondActors = @($r.Actors); $st.CondPdfs = $r.Pdfs
                        $step = $(if (@(@($st.ProjSel) | Where-Object { $null -ne $_ }).Count -gt 0) { 23 } else { 20 }); break
                    }
                    $cp = Copy-LlicAdjunts ([string]$st.Header['ID_GIA']) @($r.Actors) $r.Pdfs
                    $st.MnsCondActors = @($r.Actors)
                    if (@($cp.Errors).Count -gt 0) {
                        [System.Windows.Forms.MessageBox]::Show(
                            ("No s'han pogut guardar aquests PDF:`n`n  " + (@($cp.Errors) -join "`n  ")),
                            'Condicions', 'OK', 'Warning') | Out-Null
                        $st.CondPdfs = $r.Pdfs
                        break
                    }
                    $st.CondPdfs = $cp.Pdfs
                    $st.MnsAdjunts = @($cp.Llista)
                    $step = 22
                }
                23 {
                    # FAVORABLE O DESFAVORABLE, despres dels punts (l'usuari,
                    # desembre 2026). Nomes amb observacions: sense cap punt de
                    # REQ1 es un favorable i no hi ha res a triar.
                    # UN DESFAVORABLE NO POT TENIR CONDICIONS (l'usuari): per
                    # aixo la tria va ABANS del pas de les condicions, i amb
                    # desfavorable aquell pas no surt (_MnsPasDespresSentit) i el
                    # document no les porta (pas 22). El que s'hi hagues triat es
                    # recorda, per si es torna Enrere a posar-lo favorable.
                    if (@(@($st.ProjSel) | Where-Object { $null -ne $_ }).Count -gt 0) {
                        $pre = if ([bool]$st.MnsDesfavorable) { 'desfav' } else { 'fav' }
                        $r = Select-LlicFase $pre $false (_MnsOpcionsSentit) ((_MnsNomMenu) + ' - Sentit de l' + [char]0x2019 + 'informe') `
                                (_MnsNomMenu) ('Amb aquestes observacions, com informes la sol' + [char]0x00B7 + 'licitud?') 'Favorable o desfavorable'
                        $st.MnsDesfavorable = ([string]$r.Fase -eq 'desfav')
                        if ($r.Nav -ne 'fwd') { $step = 20; break }
                    } else { $st.MnsDesfavorable = $false }
                    if ($st.MnsDesfavorable) { $st.MnsAdjunts = @() }
                    $step = _MnsPasDespresSentit ([string]$st.Fase) ([bool]$st.MnsDesfavorable)
                }
                22 {
                    $actorsMns = if ((_MnsAdmetCondicions ([string]$st.Fase)) -and -not $st.MnsDesfavorable -and $null -ne $st.MnsCondActors) { @($st.MnsCondActors) } else { @() }
                    if ($null -eq $word) { $word = New-WordApp }
                    $out = Build-MnsDocument $word @{
                        Fase = [string]$st.Fase
                        Header = $st.Header
                        Fields = $st.Fields
                        Punts = @($st.ProjSel)
                        Cataleg = $st.MnsCataleg
                        CondicionsActors = $actorsMns
                        Desfavorable = [bool]$st.MnsDesfavorable
                    }
                    $fet = $true
                    # Per al "Recuperar dades ultim informe" del pas 2, amb el
                    # seu tipus (MNS, MNS18, MS18, TRANS). Abans aquests
                    # informes no es desaven, i el boto portava el darrer
                    # "Requeriment - Nou".
                    Save-LastReport ([ordered]@{
                        Version         = 1
                        Timestamp       = (Get-Date).ToString('o')
                        CatalegBaseName = 'MODTRANS'
                        Header          = $st.Header
                        SelectedKeys    = @($st.ProjKeys)
                        FieldValues     = (Get-FieldValuesForSession $st.Fields)
                        ConclusionTexts = @()
                    }) (_LlicTipusRecupera ([string]$st.Fase))
                    # Amb condicions, els ADJUNTS s'apunten a l'historial de la
                    # llicencia: es on "Word a PDF" els busca (pel nom del
                    # .docx) per ajuntar-los darrere. Nomes l'historial: la MNS
                    # no ha de trepitjar la fitxa de la llicencia.
                    if ($actorsMns.Count -gt 0) {
                        try {
                            $db = Load-LlicenciaDb
                            $db = Add-LlicenciaHistorial $db $st (New-LlicenciaHistorial ([string]$st.Fase) ([string]$out) @($st.MnsAdjunts))
                            Save-LlicenciaDb $db
                        } catch {
                            [System.Windows.Forms.MessageBox]::Show(
                                ("L'informe s'ha generat be, pero no s'han pogut apuntar els adjunts a la base de " +
                                 "llicencies (en passar-lo a PDF no s'hi ajuntaran):`n`n" + $_.Exception.Message),
                                'Llicencia', 'OK', 'Warning') | Out-Null
                        }
                    }
                    _LlicObreIAvisa $word $out
                    $word = $null
                    return
                }
                3 {
                    # Aqui nomes cal REQ1 (el JSON d'on surt el text). El Word
                    # s'arrenca DIFERIT al pas 9, quan es genera de debo (mateix
                    # motiu que a Invoke-NouWizard: arrencar-lo en fred es lent
                    # i si l'usuari tira enrere no ha de quedar obert per res).
                    if ($null -eq $st.Req1) {
                        $req1Path = Join-Path $EstructuralsDir 'REQ1.json'
                        $st.Req1 = Get-ParsedCataleg -path $req1Path
                        $st.IdxReq1 = _LlicIndexReq1 $st.Req1
                    }
                    # Els punts, resolts amb el text de REQ1. Les claus ORFES
                    # s'avisen: si algu ha reanomenat un requeriment a REQ1, el
                    # punt desapareixeria de l'informe sense dir res.
                    $bAbans  = _LlicPuntsPerBloc $llic $st.IdxReq1 'ABANS' $st.Req1
                    $bDesp   = _LlicPuntsPerBloc $llic $st.IdxReq1 'DESPRES' $st.Req1
                    $bPropis = _LlicPuntsPerBloc $llic $st.IdxReq1 'PROPIS'
                    $orfes = @($bAbans.Orfes) + @($bDesp.Orfes) + @($bPropis.Orfes)
                    if ($orfes.Count -gt 0) {
                        [System.Windows.Forms.MessageBox]::Show(
                            ("Hi ha " + $orfes.Count + " punt(s) de Llicencia que apunten a un requeriment que JA NO " +
                             "existeix a REQ1:`n`n  " + ($orfes -join "`n  ") +
                             "`n`nNo sortiran a l'informe. Arregla-ho des de l'editor de catalegs."),
                            'Llicencia', 'OK', 'Warning') | Out-Null
                    }
                    # Els condicionals entren segons el tipus de llicencia.
                    $cond = @(@($bPropis.Punts) | Where-Object { _LlicCondicioEntra ([string]$_.Condicio) ([bool]$st.Prov) })
                    $st.AbansTots = @($cond) + @($bAbans.Punts)
                    # ELS TEXTOS DE LA FASE al bloc DESPRES (nomes al post: "Es
                    # disposa..." o "No es disposa de la documentacio.").
                    # S'apliquen AQUI perque la pantalla del pas 7 i el document
                    # facin servir EXACTAMENT els mateixos punts.
                    $st.DespresTots = @(_LlicPuntsAmbEstatFase $bDesp.Punts ([string]$st.Fase))
                    $trencats = @(_LlicLligamsTrencats @($st.AbansTots) @($st.DespresTots))
                    if ($trencats.Count -gt 0 -and -not $st.AvisatLligams) {
                        $st.AvisatLligams = $true   # un sol cop: no es cap error de l'informe
                        [System.Windows.Forms.MessageBox]::Show(
                            ("Aquests punts es marcaven sols en demanar l'autoritzaci" + [char]0x00F3 + ", i ja no es troben al cat" + [char]0x00E0 + "leg " +
                             "(se n'ha canviat el t" + [char]0x00ED + "tol?):`n`n  " + ($trencats -join "`n  ") + "`n`nCaldr" + [char]0x00E0 + " marcar-los a m" + [char]0x00E0 + "."),
                            'Llicencia', 'OK', 'Warning') | Out-Null
                    }
                    $step = 4
                }
                4 {
                    $r = Select-LlicDocumentacio $st.AbansTots ('Documentaci' + [char]0x00F3 + ' ABANS de la resoluci' + [char]0x00F3) `
                            ('Marca la que aplica, si ja es t' + [char]0x00E9 + ' i les seves dades') $true $false $true $st.MemAbans
                    if ($null -ne $r.Memoria) { $st.MemAbans = $r.Memoria }
                    if ($r.Nav -ne 'fwd') { $step = 2; break }
                    $st.Abans = $r.Punts
                    $step = 5
                }
                5 {
                    # Projecte: els requeriments NORMALS de REQ1, amb la mateixa
                    # pantalla de sempre (no s'hi inventa res).
                    # El PROJECTE es la resta de REQ1: les seccions de
                    # documentacio ja s'han demanat al pas d'ABANS i no s'han de
                    # poder demanar dues vegades.
                    if ($null -eq $st.SeccionsProjecte) {
                        $senseAbans = @(@($st.Req1.Sections) | Where-Object { -not (_LlicEsSeccioAbans ([string]$_.Title)) })
                        # ...i fora tambe tot el que un altre bloc ja expandeix
                        # sencer (no es pot demanar dues vegades). La llista surt
                        # del PROPI cataleg, no d'aqui.
                        $st.SeccionsProjecte = @(_LlicSeccionsSenseSubseccions $senseAbans (_LlicSeccionsExpandides $llic $st.IdxReq1))
                    }
                    # -permetreBuit: pot ser que l'activitat no tingui cap
                    # deficiencia de projecte, i llavors no s'ha d'aturar res.
                    $r = Select-Items -sections $st.SeccionsProjecte -preloadSelectedKeys $st.ProjKeys -fields $st.Fields -preloadValues $st.ProjVals -permetreBuit $true
                    if ($r.Nav -eq 'stay') { break }
                    # ENRERE NO PERD RES: la tria es recorda ABANS de mirar cap a
                    # on es va. Quan es llencava, tornar a ABANS a corregir una
                    # cosa deixava l'informe sense els requeriments del projecte.
                    $st.ProjSel = $r.Data
                    $st.ProjKeys = Get-SelectedKeysFromResult $st.ProjSel
                    $st.ProjVals = Get-FieldValuesForSession $st.Fields
                    if ($r.Nav -eq 'back') { $step = 4; break }
                    $step = 6
                }
                6 {
                    $r = Select-LlicTecnic $st.Tecnic $st.TecnicDocs
                    if ($null -ne $r.Camps) { $st.Tecnic = $r.Camps; $st.TecnicDocs = $r.Docs }
                    if ($r.Nav -ne 'fwd') { $step = 5; break }
                    $st.Doc = @{ Text = [string]$r.Text; Items = @($r.Items) }
                    $step = 7
                }
                7 {
                    # LA MATEIXA PANTALLA PER A LES TRES FASES. Nomes canvia si
                    # es demana l'estat de cada punt (i les seves dades), que ho
                    # decideix _LlicEstatDespres: al requeriment i al favorable
                    # pre encara no toca dir si es te o no; al post, si.
                    $ef = _LlicEstatDespres ([string]$st.Fase)
                    $titol = 'Documentaci' + [char]0x00F3 + ' DESPR' + [char]0x00C9 + 'S de la resoluci' + [char]0x00F3
                    $sub = "Marca la que entra a l'informe. Clic dret: triar quins surten marcats per defecte"
                    # DE SORTIDA, nomes els que tenen la marca "per defecte" al
                    # cataleg (l'usuari, desembre 2026: «em surt tot marcat per
                    # defecte. L'unic que hauria de sortir es el certificat final
                    # i control inicial Annex II»). Es trien alla mateix, amb el
                    # clic dret.
                    # ...i els LLIGATS amb el que s'ha demanat a ABANS (autoritzacio
                    # AMB -> analisi d'aigues AMB). Nomes son una proposta: es
                    # poden desmarcar, i el que l'usuari toca, tocat queda.
                    $st.MemDespres = _LlicAplicaLligams $st.MemAbans $st.DespresTots $st.MemDespres $st.LligatsFets
                    $r = Select-LlicDocumentacio $st.DespresTots $titol $sub ([bool]$ef.AmbEstat) $true ([bool]$ef.AmbDades) `
                            $st.MemDespres $true ([string]$ef.Estat)
                    if ($null -ne $r.Memoria) { $st.MemDespres = $r.Memoria }
                    if ($r.Nav -ne 'fwd') { $step = 6; break }
                    $st.Despres = $r.Punts
                    $step = 8
                }
                8 {
                    # LES CONDICIONS, despres de tota la documentacio: la tria
                    # per defecte surt del bloc ABANS (els informes preceptius
                    # que ja es tenen), o sigui que ha d'anar darrere.
                    if (-not (_LlicAdmetCondicions ([string]$st.Fase))) { $step = 9; break }
                    $actors = @(_LlicActorsCondicions $llic)
                    $pre = if ($null -ne $st.CondActors) { @($st.CondActors) } else { @(_LlicActorsPerDefecte $actors $st.Abans) }
                    $r = Select-LlicCondicions $actors $pre $st.CondPdfs
                    if ($r.Nav -ne 'fwd') {
                        # Si no s'ha tocat la proposta, no es fixa: a ABANS encara
                        # es pot canviar i s'ha de tornar a calcular.
                        if ((@($r.Actors) -join '|') -ne ($pre -join '|')) { $st.CondActors = @($r.Actors) }
                        $st.CondPdfs = $r.Pdfs
                        $step = 7; break
                    }
                    # LA COPIA LOCAL dels PDF triats (local\base-dades-llicencies\
                    # GIA <id>\a.OGAU.pdf). Si en falla alguna, es diu i es torna
                    # a la pantalla: val mes saber-ho ara que el dia de passar-ho
                    # a PDF.
                    $cp = Copy-LlicAdjunts ([string]$st.Header['ID_GIA']) @($r.Actors) $r.Pdfs
                    if (@($cp.Errors).Count -gt 0) {
                        [System.Windows.Forms.MessageBox]::Show(
                            ("No s'han pogut guardar aquests PDF:`n`n  " + (@($cp.Errors) -join "`n  ")),
                            'Condicions', 'OK', 'Warning') | Out-Null
                        $st.CondActors = @($r.Actors)
                        $st.CondPdfs = $r.Pdfs
                        break
                    }
                    $st.CondActors = @($r.Actors)
                    $st.CondPdfs = $cp.Pdfs
                    $st.CondAdjunts = @($cp.Llista)
                    $step = 9
                }
                9 {
                    if ($null -eq $word) { $word = New-WordApp }
                    # Fora dels favorables, cap actor ni cap adjunt (encara que la
                    # memoria en porti).
                    $actorsModel = if (_LlicAdmetCondicions ([string]$st.Fase)) { @($st.CondActors) } else { @() }
                    $adjuntsModel = if (_LlicAdmetCondicions ([string]$st.Fase)) { @($st.CondAdjunts) } else { @() }
                    # Els camps [CAMP: ...] dels textos triats.
                    $model = @{
                        Fase = [string]$st.Fase
                        EsProvisional = [bool]$st.Prov
                        Header = $st.Header
                        Fields = $st.Fields
                        Abans = @($st.Abans)
                        Projecte = @(_LlicPuntsDeSeleccio $st.ProjSel)
                        Despres = @($st.Despres)
                        Doc = $(if ($null -ne $st.Doc) { $st.Doc } else { @{ Text = ''; Items = @() } })
                        CondicionsActors = $actorsModel
                        Cataleg = $llic
                        ModSubst = [bool]$st.ModSubst
                    }
                    $out = Build-LlicenciaDocument $word $model
                    $fet = $true
                    # Es desa igual que a "Requeriment - Nou" perque el boto
                    # "Recuperar dades ultim informe" del Pas 2 hi arribi, PERO
                    # amb el seu tipus (LLIC o MS20): el boto d'una llicencia
                    # ha de portar l'ultima llicencia, no l'ultim informe.
                    Save-LastReport ([ordered]@{
                        Version         = 1
                        Timestamp       = (Get-Date).ToString('o')
                        CatalegBaseName = 'LLIC'
                        Header          = $st.Header
                        SelectedKeys    = @($st.ProjKeys)
                        FieldValues     = (Get-FieldValuesForSession $st.Fields)
                        ConclusionTexts = @()
                    }) (_LlicTipusRecupera ([string]$st.Fase) ([bool]$st.ModSubst))
                    # ...i a la BASE DE DADES DE LLICENCIES, que es el que fa que
                    # el proper informe d'aquesta activitat surti ja omplert.
                    # Un error aqui no pot fer perdre l'informe, que ja esta fet.
                    try {
                        $db = Load-LlicenciaDb
                        $vell = Get-LlicenciaRecord $db ([string]$st.Header['ID_GIA'])
                        $hist = New-Object System.Collections.ArrayList
                        if ($null -ne $vell) { foreach ($x in @($vell.Historial)) { [void]$hist.Add($x) } }
                        # Amb els ADJUNTS d'aquest informe: "Word a PDF" els hi
                        # buscara per saber que ha d'ajuntar-hi (PdfSignar.ps1).
                        [void]$hist.Add((New-LlicenciaHistorial ([string]$st.Fase) ([string]$out) $adjuntsModel))
                        [void](Set-LlicenciaRecord $db (ConvertTo-LlicenciaRecord $st $hist.ToArray()))
                        Save-LlicenciaDb $db
                    } catch {
                        [System.Windows.Forms.MessageBox]::Show(
                            ("L'informe s'ha generat be, pero no s'han pogut desar les dades a la base de " +
                             "llicencies:`n`n" + $_.Exception.Message),
                            'Llicencia', 'OK', 'Warning') | Out-Null
                    }
                    _LlicObreIAvisa $word $out
                    $word = $null
                    return
                }
                default { return }
            }
        }
    } catch {
        # Tancar una finestra (X) no es cap error: torna a la safata (Safata.ps1).
        if (Test-FluxTancat $_) { throw }
        if (Test-ErrorMostrat $_) { return }   # ja s'ha avisat (Stop-FluxAvisat)
        # SENSE AIXO, qualsevol error aqui dins matava el programa EN SILENCI:
        # "es tanca i no passa res, tampoc es genera cap informe". Ara es diu
        # que ha passat i ON, i es torna al menu en lloc de tancar-ho tot.
        $on = ''
        try { $on = "`n`n(" + [System.IO.Path]::GetFileName([string]$_.InvocationInfo.ScriptName) + ', linia ' + [string]$_.InvocationInfo.ScriptLineNumber + ')' } catch { }
        [System.Windows.Forms.MessageBox]::Show(
            ("No s'ha pogut acabar l'informe de Llicencia:`n`n" + $_.Exception.Message + $on),
            'Llicencia', 'OK', 'Error') | Out-Null
    } finally {
        if ($fet) { Remove-Esborrany $clauEsb } else { Save-Esborrany $clauEsb $st.HeaderPre @{ St = $st } }
        # Si l'informe s'ha generat, el Word s'ha fet visible i es deixa obert
        # per a l'usuari; si es va cancel·lar pel cami, es tanca.
        if ($null -ne $word -and -not $word.Visible) { try { Close-WordApp $word } catch { } }
    }
}
