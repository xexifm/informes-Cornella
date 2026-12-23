#requires -Version 5.1
<#
.SYNOPSIS
  El fil de l'aplicacio: el menu (Main) i l'assistent de passos.

.DESCRIPTION
  Main obre la pantalla inicial (Select-Mode, a Seguiment.ps1), que fusiona la
  tria de MODE i la de CATALEG, i despres crida el que toqui. Invoke-NouWizard
  es la maquina de passos de "Requeriment - Nou": capcalera -> deficiencies ->
  camps -> conclusions -> document, amb Enrere a cada pas.

  Ve de Motor.ps1. Es dot-sourceja des d'alli: mateix ambit, mateix
  comportament.
#>

# ----------------------------------------------------------------------------
# Main flow
# ----------------------------------------------------------------------------
function Main([switch]$SegonPla) {
    if (-not (Test-Path $HeaderPath)) {
        [System.Windows.Forms.MessageBox]::Show("No s'ha trobat $HeaderPath",'Error','OK','Error') | Out-Null
        exit 1
    }

    # La tasca dels recordatoris automatics, si n'hi ha, a l'hora i amb la regla
    # d'ara (Recordatoris.ps1). Un sol cop per execucio; no pregunta res.
    Update-RecordatorisTascaSiCal

    # Pas 1: un sol menu (Select-Mode) que tria alhora el MODE i, per al cas
    # "nou", el CATALEG (ja no hi ha un segon pas de tria). Cada flux SEMPRE
    # torna a aquest menu quan acaba o quan es prem Enrere.
    #
    # EL PROGRAMA ES RESIDENT (desembre 2026, Safata.ps1): tancar el menu, o la
    # X de qualsevol pas, el deixa a la SAFATA amb els automatismes corrent. Se
    # surt nomes des de la icona (clic dret, Sortir). -SegonPla (l'inici del
    # Windows, si s'ha triat aixi a Configuracio) arrenca directament alli.
    Initialize-Safata
    # Cada cop que el menu s'obre DE NOU (ara, o en tornar-hi des de la safata)
    # es mira si hi ha una actualitzacio a GitHub (ComprovaActualitzacio.ps1).
    Request-ComprovacioActualitzacio
    $repos = [bool]$SegonPla
    try {
    while ($true) {
        if ($repos) {
            if ((Wait-SafataRepos) -eq 'sortir') { return }
            $repos = $false
            Request-ComprovacioActualitzacio
        }
        $sel = Select-Mode
        if ([string]$sel.Action -eq 'repos') { $repos = $true; continue }
        try {
        switch ($sel.Action) {
            'seguiment'  { Invoke-SeguimentFlow }
            'actextr'    { Invoke-ActExtrFlow }
            'planol'     { Start-EinaRutes 'Planol.ps1' ('Pl' + [char]0x00E0 + 'nol activitats') }   # parcel.les per estat; torna al menu
            'ruta'       { Start-EinaRutes 'Ruta.ps1' 'Ruta' }   # llanca el planificador; torna al menu
            'coordenades' { Start-EinaRutes 'Coordenades.ps1' 'Coordenades' }   # mapa Excel vs facana; torna al menu
            'controlsperiodics' { Invoke-ControlsPeriodics }   # llistat d'activitats amb control periodic (Excel)
            'recordatoris'   { Invoke-Recordatoris }    # avisos periodics als titulars amb tramits pendents
            'informesdb'     { Invoke-InformesDbScan }   # escaneja informes -> JSON; torna al menu
            'informesdbedit' { Invoke-InformesDbEdit }   # editor de la base d'informes
            'plaverificacio' { Invoke-PlaVerificacio }   # indicadors de la Memoria del Pla de verificacio
            'copiarinformes' { Invoke-CopiarInformes }   # copia incremental dels Word a la carpeta de copia
            'comprovarexcel' { Invoke-ComprovarExcel }   # "Inf → GIA Comprovar": l'Excel reflecteix els precintes i les visites
            'giabase'        { Invoke-GiaBaixadaEina }   # "Baixar base GIA": usuari, estat i "Baixar ara"
            'excelerrors'    { Invoke-ExcelErrors }      # "Excel Errors": les dades que falten o no son bones a l'Excel
            'salut'          { Invoke-Salut }            # el correu al departament de Salut (altes, canvis i baixes)
            'seguimentgia'   { Invoke-SeguimentGia }     # llistats de seguiment del GIA (Excel o PDF)
            'revisarmobil'   { Invoke-RevisarMobil }     # revisa el mobil un sol cop; torna al menu
            'config'         { Invoke-ConfiguracioScreen }   # rutes d'aquest PC + actualitzar; torna al menu
            'editcataleg'    { Show-CatalegEditor -focusDoc ([string]$sel.Doc) }   # editor dels ESTRUCTURALS (xip del document)
            'normativa'      { Invoke-Normativa }      # baixa i classifica la normativa a local\normativa
            'revisio'        { Invoke-RevisioRequeriments }   # vigencia, enllacos i fitxes dels requeriments
            'convertirpdf'   { Invoke-ConvertirPdf }   # converteix una carpeta de Word a PDF (i signa)
            'emailtextos'    { Invoke-TextosCorreu }   # els textos de tots els correus (tria l'eina)
            'enviarcorreu'   { Invoke-EnviarCorreu }   # tria un informe qualsevol i n'envia el correu
            'llicencia'  { Invoke-LlicenciaWizard (_LlicFases) (_LlicTitolAssistent $false) }
            # Modificacio / Transmissio: el MATEIX assistent, nomes que amb les
            # seves fases (_ModFases). Comparteixen capcalera, tramit i base de
            # dades amb Llicencia; la Modificacio Substancial L20/2009 hi passa
            # a les fases de Llicencia.
            'modtrans' { Invoke-LlicenciaWizard (_ModFases) (_LlicTitolAssistent $true) }
            # El que es recorda de cada llicencia. El boto "Generar" d'una fila
            # tanca la base i obre l'assistent d'aquella activitat.
            'llicdb'     { $gen = Show-LlicenciaDb; if ($null -ne $gen) { Invoke-LlicenciaDesDeFitxa $gen } }
            'nou'        { [void](Invoke-NouWizard -cataleg $sel.Cataleg) }
            default      { return }
        }
        } catch {
            # La X d'una finestra: a la safata. Un error de debo: es diu (si no
            # l'ha dit ja qui l'ha capturat) i es torna al menu. Abans qualsevol
            # error que arribava aqui tancava el programa en silenci.
            if (Test-FluxTancat $_) { $repos = $true; continue }
            if (-not (Test-ErrorMostrat $_)) {
                [System.Windows.Forms.MessageBox]::Show(("Error: " + $_.Exception.Message), 'Error', 'OK', 'Error') | Out-Null
            }
            continue
        }
        # Segell d'ultima execucio de les EINES, en un sol lloc per a totes: quan
        # l'eina torna, s'apunta la data al registre i el menu la mostra sota la
        # seva rajola. Els tipus d'informe i les pantalles de sistema no en porten
        # ($Script:AccionsSenseSegell, a Seguiment.ps1). Una rajola NOVA hi entra
        # sola, sense tocar cap llista.
        if (-not [string]::IsNullOrWhiteSpace([string]$sel.Action) -and
            [string]$sel.Action -notin $Script:AccionsSenseSegell) {
            _MarcaEinaUsada ([string]$sel.Action)
        }
        # ...i es torna a mostrar el menu (Pas 1).
    }
    } finally {
        # La icona fora de la safata en sortir (si no, s'hi queda fins que hi
        # passes el ratoli).
        Close-Safata
    }
}

# Wizard de "generar informe nou" (Pas 2..5). El cataleg ja ve triat del Pas 1.
#
# Assistent navegable. Cada pas (dialeg) retorna un objecte amb:
#   Nav  = 'next' | 'back' | 'stay'   ·   Data = el resultat del pas (si 'next')
# El boto "Enrere" retorna 'back' i el wizard torna al pas anterior conservant
# les dades (precarrega). Enrere al Pas 2 => torna al menu inicial (retorna
# 'menu'). Tancar una finestra (X) deixa el programa a la safata
# (Stop-FluxTancat, Safata.ps1).
#
# $st  : dades confirmades de cada pas (es mantenen en memoria al navegar).
# $pre : precarregues per a cada pas (de l'estat o de "Recuperar ultim").
# $st.Fields es un diccionari de camps COMPARTIT: els [OPCIO:]/[CAMP:] s'omplen
# inline alla on apareixen (Pas 3 i Pas 4).
#
# Retorna 'menu' (Enrere al Pas 2) o 'done' (informe generat).
function Invoke-NouWizard {
    param($cataleg)

    $st  = @{ Cataleg=$cataleg; Parsed=$null; Header=$null; Selected=$null; Fields=[ordered]@{}; ConclAll=$null; Conclusions=$null; Fotos=@() }
    # La barra de passos porta el de les FOTOS nomes quan es una visita
    # d'inspeccio (es decideix al Pas 2).
    $Script:PassosAmbFotos = $false
    $pre = @{ Header=$null; Keys=$null; Fields=$null; Concl=$null }
    # El que va quedar a mitges d'aquest mateix informe (Esborranys.ps1).
    $clauEsb = 'nou|' + [string]$cataleg.BaseName
    $esb = Get-Esborrany $clauEsb
    if ($null -ne $esb) {
        $st = $esb.St; $pre = $esb.Pre
        $st.Cataleg = $cataleg; $st.Parsed = $null; $st.ConclAll = $null   # els catalegs, sempre del disc
    }
    $fet = $false

    # RENDIMENT: NO obrim Word ni parsejem el cataleg aqui. El Pas 2 (dades de
    # la capcalera) es WinForms pur i no necessita Word, aixi que apareix de
    # seguida en clicar el tipus d'informe. Word (arrencada "en fred", lenta el
    # primer cop) i el parseig del cataleg es fan de forma DIFERIDA quan es
    # necessiten per primer cop (Pas 3), mentre l'usuari omple la capcalera.
    $word = $null
    try {
        $step = 2
        $dir  = 'fwd'
        while ($step -ge 2 -and $step -le 6) {
            switch ($step) {

                2 {
                    # "Recuperar dades ultim informe": l'ultim d'AQUEST cataleg.
                    $r = Get-HeaderData -preload $pre.Header -tipus ([string]$st.Cataleg.BaseName)
                    $pre.Header = $r.Data
                    if ($r.Recovered) {
                        # "Recuperar dades ultim informe": precarreguem la
                        # resta de passos amb les dades de l'ultim informe.
                        $pre.Keys   = $r.Recovered.SelectedKeys
                        $pre.Fields = $r.Recovered.FieldValues
                        $pre.Concl  = $r.Recovered.ConclusionTexts
                    }
                    if ($r.Nav -eq 'back') { return 'menu' }   # enrere Pas 2 = tornar al menu
                    else {
                        $st.Header  = $r.Data
                        $Script:PassosAmbFotos = (_EsVisitaInspeccio $st.Header)
                        $step = 3; $dir = 'fwd'
                    }
                }

                3 {
                    # Primer cop que necessitem Word i el cataleg parsejat:
                    # arrenquem Word (diferit) i parsegem ara (amb cache).
                    # El Word NO s'arrenca aqui: el cataleg es JSON, i un Word
                    # amagat viu mentre l'usuari tria (i fa servir l'explorador)
                    # nomes fa nosa. S'arrenca al pas 5, per generar.
                    if ($null -eq $st.Parsed) {
                        $st.Parsed = Get-ParsedCataleg -path $st.Cataleg.FullName
                    }
                    if ($st.Parsed.IsFixedBody) {
                        # Informe de cos fix (p.ex. TERMINI): no hi ha
                        # deficiencies a triar. Saltem el Pas 3.
                        $st.Selected = @()
                        if ($dir -eq 'back') { $step = 2; $dir = 'back' }
                        else                 { $step = 4; $dir = 'fwd' }
                    } else {
                        # Pas 3: triar deficiencies I omplir-ne les opcions/camps
                        # inline (al mateix panell de detall).
                        $r = Select-Items -sections $st.Parsed.Sections -preloadSelectedKeys $pre.Keys -fields $st.Fields -preloadValues $pre.Fields
                        # La tria es recorda SEMPRE, abans de mirar cap a on es va.
                        $st.Selected = $r.Data
                        $pre.Keys    = @(Get-SelectedKeysFromResult $r.Data)
                        $pre.Fields  = Get-FieldValuesForSession $st.Fields
                        if     ($r.Nav -eq 'back') { $step = 2; $dir = 'back' }
                        elseif ($r.Nav -eq 'stay') { }   # cap seleccio: es torna a mostrar
                        else                       { $step = 4; $dir = 'fwd' }
                    }
                }

                # Pas 4 = CONCLUSIONS. El cos de cada conclusio es mostra sencer i
                # els seus [CAMP:]/[OPCIO:] s'omplen inline aqui mateix (ja no hi
                # ha un pas separat de camps).
                4 {
                    if ($null -eq $st.ConclAll) {
                        # Les conclusions triables depenen del tipus d'informe
                        # (BaseName del cataleg: REQ1, TERMINI...).
                        $st.ConclAll = Read-Conclusions -path $ConclusionsPath -reportType $st.Cataleg.BaseName
                    }
                    if ($st.ConclAll.Selectable.Count -eq 0) {
                        # No hi ha conclusions triables: saltem el pas.
                        $st.Conclusions = @()
                        if ($dir -eq 'back') { $step = 3; $dir = 'back' } else { $step = 5; $dir = 'fwd' }
                    } else {
                        $r = Select-Conclusions -conclusions $st.ConclAll.Selectable -always $st.ConclAll.Always -fields $st.Fields -preloadTitles $pre.Concl -preloadValues $pre.Fields -AmbFotos:(_EsVisitaInspeccio $st.Header)
                        $st.Conclusions = $r.Data
                        # $pre.Concl guarda nomes els TITOLS per a la
                        # precarrega de la propera vegada.
                        $pre.Concl  = @($st.Conclusions | ForEach-Object { $_.Title })
                        $pre.Fields = Get-FieldValuesForSession $st.Fields
                        if ($r.Nav -eq 'back') { $step = 3; $dir = 'back' } else { $step = 5; $dir = 'fwd' }
                    }
                }

                # Pas 5 = el REPORTATGE FOTOGRAFIC, nomes amb "Visita
                # d'inspeccio" (Fotos.ps1). Sense, es salta.
                5 {
                    # (Les fotos NO s'obliden: si es torna a marcar visita, hi son.
                    # El pas 6 nomes les posa si ho es.)
                    if (-not (_EsVisitaInspeccio $st.Header)) {
                        if ($dir -eq 'back') { $step = 4 } else { $step = 6 }
                    } else {
                        $r = Select-FotosInforme $InformesDir $st.Fotos
                        $st.Fotos = @($r.Fotos)
                        if ($r.Nav -eq 'back') { $step = 4; $dir = 'back' } else { $step = 6; $dir = 'fwd' }
                    }
                }

                6 {
                    # Les fotos, REDUIDES a una carpeta temporal (el Word les
                    # incrusta; s'esborra quan l'informe ja es desat).
                    $fotosDoc = @(); $dirFotos = ''
                    if ((_EsVisitaInspeccio $st.Header) -and @($st.Fotos).Count -gt 0) {
                        $prep = Convert-FotosInforme $st.Fotos
                        $fotosDoc = @($prep.Fotos); $dirFotos = [string]$prep.Dir
                        if (@($prep.Errors).Count -gt 0) {
                            [System.Windows.Forms.MessageBox]::Show(("Aquestes fotos no s'han pogut llegir i no aniran a l'informe:`n`n" + (@($prep.Errors) -join "`n")), 'Reportatge fotogr' + [char]0x00E0 + 'fic', 'OK', 'Warning') | Out-Null
                        }
                    }
                    if ($null -eq $word) { $word = New-WordApp }
                    $outPath = Build-Document -word $word -header $st.Header `
                                              -selectedSections $st.Selected `
                                              -fields $st.Fields `
                                              -conclusions $st.Conclusions `
                                              -alwaysConclusions $st.ConclAll.Always `
                                              -catalegName $st.Cataleg.BaseName `
                                              -introText $st.Parsed.IntroText `
                                              -conclusionsHeaderText $st.ConclAll.HeaderText `
                                              -isFixedBody $st.Parsed.IsFixedBody `
                                              -fixedBodyLines $st.Parsed.FixedBodyLines `
                                              -fotos $fotosDoc
                    $fet = $true
                    if ($dirFotos -ne '') { Remove-Item -LiteralPath $dirFotos -Recurse -Force -ErrorAction SilentlyContinue }

                    # Desem les dades per poder replicar aquest informe mes endavant.
                    # Per a 'ConclusionTexts' guardem els TITOLS triats (es el que
                    # fa servir Select-Conclusions per precarregar).
                    Save-LastReport ([ordered]@{
                        Version         = 1
                        Timestamp       = (Get-Date).ToString('o')
                        CatalegBaseName = $st.Cataleg.BaseName
                        Header          = $st.Header
                        SelectedKeys    = (Get-SelectedKeysFromResult $st.Selected)
                        FieldValues     = (Get-FieldValuesForSession $st.Fields)
                        ConclusionTexts = @($st.Conclusions | ForEach-Object { $_.Title })
                    }) ([string]$st.Cataleg.BaseName)

                    # L'informe, al Word de l'USUARI (Show-InformeAlUsuari, Motor.ps1).
                    Show-InformeAlUsuari $word $outPath
                    $word = $null

                    # El diàleg d'enviament fusiona "Informe generat" + enviar correu:
                    # ensenya la ruta, el destinatari (titular) i les CCO. No hi ha
                    # cap MessageBox "Finalitzat" previ (era una passa duplicada).
                    Offer-EnviarCorreu $outPath

                    $step = 99   # surt del bucle
                }
            }
        }
        return 'done'
    }
    catch {
        # Tancar una finestra (X) no es cap error: torna a la safata (Safata.ps1).
        if (-not (Test-FluxTancat $_) -and -not (Test-ErrorMostrat $_)) {
            [System.Windows.Forms.MessageBox]::Show("Error: $($_.Exception.Message)",'Error','OK','Error') | Out-Null
            Set-ErrorMostrat $_
        }
        throw
    }
    finally {
        # Sortir sense l'informe fet (Enrere al Pas 2, la X, un error) no llenca
        # la feina: es guarda per si s'hi torna (Esborranys.ps1).
        if ($fet) { Remove-Esborrany $clauEsb } else { Save-Esborrany $clauEsb $pre.Header @{ St = $st; Pre = $pre } }
        # Si mai vam arribar a obrir Word (p.ex. Enrere al Pas 2), no hi ha res
        # a tancar. Si el vam obrir pero no es va fer visible (l'usuari va
        # cancel-lar abans de generar), el tanquem. Si es va fer visible (informe
        # generat i obert), el deixem obert per a l'usuari.
        if ($null -ne $word -and -not $word.Visible) { Close-WordApp $word }
    }
}
