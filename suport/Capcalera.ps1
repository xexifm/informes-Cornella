#requires -Version 5.1
<#
.SYNOPSIS
  Pas 2 de l'assistent: el formulari de la CAPCALERA de l'informe.

.DESCRIPTION
  Munta la pantalla amb les dades de l'activitat (ID GIA, expedient, adreca,
  titular, activitat, classificacio, dates...), l'omple sola amb la cache de l'Excel
  (Activitats.ps1) quan escrius un ID GIA conegut, i en retorna els valors.
  Tambe hi ha el boto "Recuperar dades ultim informe", que porta l'ultim
  informe del MATEIX TIPUS (-tipus; Load-LastReport, Motor.ps1).

  Ve de Motor.ps1 (Step 2). Es dot-sourceja des d'alli: mateix ambit, mateix
  comportament.
#>

# ----------------------------------------------------------------------------
# Step 2 - Header data (formulari + precarrega Excel)
# ----------------------------------------------------------------------------
# Construeix el formulari de capcalera (controls + botons), retorna la
# tupla amb el formulari, el diccionari de controls i el boto Cercar perque
# Get-HeaderData hi puga lligar la logica de cerca i validacio.
function _BuildHeaderForm($excelInfo) {
    # $excelInfo: hashtable amb claus Text (string) i Source ('primary'|'fallback').
    # Quan es 'fallback', el rotul es taronja i porta el text "[FALLBACK LOCAL]"
    # davant perque l'usuari sapiga que NO esta usant la base de dades oficial
    # de la xarxa.
    $form = _NewForm
    $form.Text = 'Pas 2 - Dades de la capcalera'
    $form.Size = New-Object System.Drawing.Size(720, 620)
    $form.StartPosition = 'CenterScreen'

    # Espai reservat a dalt per la banda granat (44) + barra de passos (34):
    # tots els controls absoluts es desplacen cap avall aquest offset.
    $topOffset = 74

    $lblBd = New-Object System.Windows.Forms.Label
    $lblBd.Location = New-Object System.Drawing.Point(15, (12 + $topOffset))
    $lblBd.Size = New-Object System.Drawing.Size(680, 22)
    if ($excelInfo.Source -eq 'fallback') {
        $lblBd.Text = "[FALLBACK LOCAL]  " + $excelInfo.Text
        $lblBd.ForeColor = [System.Drawing.Color]::DarkOrange
        $lblBd.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    } else {
        $lblBd.Text = $excelInfo.Text
        $lblBd.ForeColor = [System.Drawing.Color]::DarkBlue
    }
    $form.Controls.Add($lblBd)

    $controls  = @{}
    $rowLabels = @{}
    # Una fila "etiqueta + quadre", i torna la $y de la fila seguent.
    #
    # L'ORDRE DELS PARAMETRES ES EL MATEIX QUE A ActExtrPantalles.ps1
    # ($label, $key, $width, $y). Abans aquesta tenia la $key l'ULTIMA i la $y
    # la SEGONA, o sigui que les dues feien la mateixa feina amb dos dels
    # arguments intercanviats: copiar una linia de crida d'una pantalla a
    # l'altra COMPILA i posa la clau on va la y, i el defecte no es veu fins
    # que s'obre la pantalla.
    #
    # NO ES FONEN EN UNA de sola, i queda escrit per que: la geometria difereix
    # de debo (etiqueta de 200 contra 180, el quadre a x=220 contra x=200, pas
    # de 38 contra 36) i la generica demanaria set parametres per cobrir dos
    # casos, que es pitjor que les dues copies (regla 2 del CLAUDE.md, el mateix
    # cas que les dues graelles i les finestres de progres). El que era un
    # defecte -i ja no hi es- era l'ordre.
    $addRow = {
        param($label, $key, $width, $y)
        $lbl = New-Object System.Windows.Forms.Label
        $lbl.Text = $label
        $lbl.Location = New-Object System.Drawing.Point(15, $y)
        $lbl.Size = New-Object System.Drawing.Size(200, 22)
        [void]$form.Controls.Add($lbl)

        $tb = New-Object System.Windows.Forms.TextBox
        $tb.Location = New-Object System.Drawing.Point(220, ($y - 2))
        $tb.Size = New-Object System.Drawing.Size($width, 22)
        [void]$form.Controls.Add($tb)
        $controls[$key]  = $tb
        $rowLabels[$key] = $lbl
        return ($y + 38)
    }

    $y = 50 + $topOffset
    [void](& $addRow 'ID GIA' 'ID_GIA' 380 $y)
    $btnSearch = New-Object System.Windows.Forms.Button
    $btnSearch.Text = 'Cercar'
    $btnSearch.Location = New-Object System.Drawing.Point(605, ($y - 4))
    $btnSearch.Size = New-Object System.Drawing.Size(80, 28)
    _StylePrimaryButton $btnSearch
    [void]$form.Controls.Add($btnSearch)
    $y += 38

    $y = & $addRow "Num. d'expedient (autom., editable)"   'EXP_NUM'   460 $y
    $y = & $addRow 'Titular (autom., editable)'            'TITULAR'   460 $y
    $y = & $addRow 'Adreca (autom., editable)'             'ADRECA'    460 $y
    $y = & $addRow 'Activitat (autom., editable)'          'ACTIVITAT' 460 $y
    # LA CLASSIFICACIO, a tots els informes des del desembre de 2026 (abans
    # nomes la portava la capcalera de Llicencia, i s'omplia sense ensenyar-la).
    # Surt de l'Excel com la resta ("Classificacio general annex" i "...
    # Apartat", _ClassificacioText) i es pot corregir aqui.
    $y = & $addRow ('Classificaci' + [char]0x00F3 + ' (autom., editable)') 'CLASSIFICACIO' 460 $y

    # --- Origen de l'informe: documentacio aportada o visita d'inspeccio ---
    # Segons la tria es mostren uns camps o uns altres i canvia la linia
    # "Objecte:" de la capcalera (placeholder <<ORIGEN>>, muntat a
    # Apply-HeaderReplacements).
    $lblOrigen = New-Object System.Windows.Forms.Label
    $lblOrigen.Text = "Origen de l'informe:"
    $lblOrigen.Location = New-Object System.Drawing.Point(15, $y)
    $lblOrigen.Size = New-Object System.Drawing.Size(200, 22)
    [void]$form.Controls.Add($lblOrigen)

    $rbDoc = New-Object System.Windows.Forms.RadioButton
    $rbDoc.Text = 'Documentacio aportada'
    $rbDoc.Location = New-Object System.Drawing.Point(220, ($y - 2))
    $rbDoc.AutoSize = $true
    $rbDoc.Checked = $true
    [void]$form.Controls.Add($rbDoc)

    $rbInsp = New-Object System.Windows.Forms.RadioButton
    $rbInsp.Text = "Visita d'inspeccio"
    $rbInsp.Location = New-Object System.Drawing.Point(440, ($y - 2))
    $rbInsp.AutoSize = $true
    [void]$form.Controls.Add($rbInsp)
    $controls['_ORIGEN_DOC']  = $rbDoc
    $controls['_ORIGEN_INSP'] = $rbInsp
    $y += 34

    # Camps de documentacio aportada (NUM/DATA anotacio) i, superposat al primer,
    # el camp de data d'inspeccio: nomes es veu el joc que toca segons la tria.
    $yAnot = $y
    [void](& $addRow "Num. d'anotacio (autom., editable)" 'NUM_ANOTACIO' 460 $yAnot)
    [void](& $addRow "Data d'inspeccio"                   'DATA_INSPECCIO' 460 $yAnot)
    $y = $yAnot + 38
    [void](& $addRow "Data d'anotacio (autom., editable)"  'DATA_ANOTACIO' 460 $y)
    # EL MOTIU DE LA VISITA (octubre 2026), al lloc de la data d'anotacio:
    # Queixa, Pla de verificacio o totes dues. Va a l'Objecte de l'informe
    # (_MotiuVisitaText) i Inf → GIA Comprovar el mira a la columna que toca.
    $lblMotiu = New-Object System.Windows.Forms.Label
    $lblMotiu.Text = 'Motiu de la visita'
    $lblMotiu.Location = New-Object System.Drawing.Point(15, $y)
    $lblMotiu.Size = New-Object System.Drawing.Size(200, 22)
    [void]$form.Controls.Add($lblMotiu)
    $chkQueixa = New-Object System.Windows.Forms.CheckBox
    $chkQueixa.Text = 'Queixa'
    $chkQueixa.Location = New-Object System.Drawing.Point(220, ($y - 3)); $chkQueixa.Size = New-Object System.Drawing.Size(100, 24)
    [void]$form.Controls.Add($chkQueixa)
    $chkPla = New-Object System.Windows.Forms.CheckBox
    $chkPla.Text = ('Pla de verificaci' + [char]0x00F3 + " (l'any de la visita)")
    $chkPla.Location = New-Object System.Drawing.Point(330, ($y - 3)); $chkPla.Size = New-Object System.Drawing.Size(320, 24)
    [void]$form.Controls.Add($chkPla)
    $controls['_MOTIU_QUEIXA'] = $chkQueixa
    $controls['_MOTIU_PLA'] = $chkPla
    $y += 50

    # Mostra/amaga els camps segons l'origen triat.
    $applyOrigen = {
        $isDoc = $rbDoc.Checked
        foreach ($k in 'NUM_ANOTACIO', 'DATA_ANOTACIO') {
            $controls[$k].Visible  = $isDoc
            $rowLabels[$k].Visible = $isDoc
        }
        $controls['DATA_INSPECCIO'].Visible  = -not $isDoc
        $rowLabels['DATA_INSPECCIO'].Visible = -not $isDoc
        foreach ($c in @($lblMotiu, $chkQueixa, $chkPla)) { $c.Visible = -not $isDoc }
    }.GetNewClosure()
    $rbDoc.add_CheckedChanged($applyOrigen)
    & $applyOrigen

    $peu = _AddPeuBotons $form @(
        @{ Nom = 'Enrere'; Text = (_TxtEnrere); Resultat = 'Retry' },
        @{ Nom = 'Recupera'; Text = 'Recuperar dades ultim informe'; Icona = [string][char]0x21BA }) @(
        @{ Nom = 'Ok'; Text = (_TxtSeguent); Estil = 'primari'; Intro = $true }) $y
    $back = $peu.Enrere; $recover = $peu.Recupera; $ok = $peu.Ok

    # Barra de passos (pas 2 actiu) + banda granat. La banda s'afegeix DESPRES
    # per quedar a dalt de tot; les dues son Dock=Top.
    [void](_AddStepBar $form 2)
    [void](_AddBrandHeader $form "Dades de l'activitat" $null 44)

    return @{ Form=$form; Controls=$controls; BtnSearch=$btnSearch; BtnOk=$ok; BtnBack=$back; BtnRecover=$recover }
}

# Llegeix els valors dels controls i retorna un hashtable amb la capcalera.
function _ReadHeaderControls($controls) {
    $tipus = if ($controls['_ORIGEN_INSP'] -and $controls['_ORIGEN_INSP'].Checked) { 'insp' } else { 'doc' }
    @{
        ID_GIA         = $controls['ID_GIA'].Text.Trim()
        EXP_NUM        = $controls['EXP_NUM'].Text.Trim()
        TITULAR        = $controls['TITULAR'].Text.Trim()
        ADRECA         = $controls['ADRECA'].Text.Trim()
        ACTIVITAT      = $controls['ACTIVITAT'].Text.Trim()
        CLASSIFICACIO  = $controls['CLASSIFICACIO'].Text.Trim()
        ORIGEN_TIPUS   = $tipus
        NUM_ANOTACIO   = $controls['NUM_ANOTACIO'].Text.Trim()
        DATA_ANOTACIO  = $controls['DATA_ANOTACIO'].Text.Trim()
        DATA_INSPECCIO = $controls['DATA_INSPECCIO'].Text.Trim()
        MOTIU_VISITA   = $(if ($tipus -eq 'insp') { _MotiuVisitaDeCaselles ([bool]$controls['_MOTIU_QUEIXA'].Checked) ([bool]$controls['_MOTIU_PLA'].Checked) } else { '' })
    }
}

# 'queixa', 'pla', 'queixa+pla' o '' segons les caselles. PURA.
function _MotiuVisitaDeCaselles([bool]$queixa, [bool]$pla) {
    if ($queixa -and $pla) { return 'queixa+pla' }
    if ($queixa) { return 'queixa' }
    if ($pla) { return 'pla' }
    return ''
}

# Les dades de la pantalla son d'un altre ID GIA? Cert si es van carregar (d'una
# cerca, de l'ultim informe o en tornar enrere) per a $giaDades i ara n'hi ha un
# altre. $giaDades buit = escrites a ma: no se'n diu res. PURA.
function _CapcaleraDUnAltreGia([string]$giaDades, [string]$giaAra) {
    if ([string]::IsNullOrWhiteSpace($giaDades)) { return $false }
    return ($giaDades.Trim() -ne ([string]$giaAra).Trim())
}

# Precarrega valors d'una capcalera anterior als controls del formulari.
# $preload pot ser un hashtable (navegacio en memoria) o un PSCustomObject
# (dades de l'ultim informe llegides de JSON).
function _PreloadHeaderControls($controls, $preload) {
    if ($null -eq $preload) { return }
    # Helper per llegir una clau tant si $preload es hashtable com PSCustomObject.
    $getVal = {
        param($k)
        if ($preload -is [System.Collections.IDictionary]) {
            if ($preload.Contains($k)) { return $preload[$k] }
        } elseif ($preload.PSObject.Properties.Name -contains $k) {
            return $preload.$k
        }
        return $null
    }
    foreach ($k in 'ID_GIA','EXP_NUM','TITULAR','ADRECA','ACTIVITAT','CLASSIFICACIO','NUM_ANOTACIO','DATA_ANOTACIO','DATA_INSPECCIO') {
        $v = & $getVal $k
        if ($null -ne $v) { $controls[$k].Text = [string]$v }
    }
    # Restaura l'origen triat (documentacio aportada / visita d'inspeccio).
    $tipus = & $getVal 'ORIGEN_TIPUS'
    if ($controls['_ORIGEN_DOC'] -and $controls['_ORIGEN_INSP']) {
        if ([string]$tipus -eq 'insp') { $controls['_ORIGEN_INSP'].Checked = $true }
        else                           { $controls['_ORIGEN_DOC'].Checked  = $true }
    }
    $motiu = _MotiuVisitaNet ([string](& $getVal 'MOTIU_VISITA'))
    if ($controls['_MOTIU_QUEIXA']) { $controls['_MOTIU_QUEIXA'].Checked = ($motiu -match 'queixa') }
    if ($controls['_MOTIU_PLA']) { $controls['_MOTIU_PLA'].Checked = ($motiu -match 'pla') }
}

# -Cerca: en obrir la finestra, busca l'ID GIA precarregat a l'Excel (com si
# s'hagues premut "Cercar"). Ho fa servir el boto "Generar" de la base de
# llicencies: arriba NOMES amb l'activitat, i la resta de la capcalera ha de
# sortir de l'Excel. Si l'Excel no la porta, es queda el que venia precarregat.
#
# -tipus: de quin tipus es l'informe que es fa (REQ1, TERMINI, LLIC, MNS...):
# "Recuperar dades ultim informe" porta l'ultim d'AQUEST tipus. Abans portava
# l'ultim de tots, i des d'una MNS sortia el darrer "Requeriment - Nou".
function Get-HeaderData {
    param($preload = $null, [switch]$Cerca, [string]$tipus = '')

    # La base, UNA sola vegada per sessio i per fitxer (Get-ActivitatsCacheSessio,
    # Activitats.ps1): tornar al Pas 2 no reobre l'Excel. La fa servir tambe la
    # capcalera de les activitats extraordinaries.
    $cs = Get-ActivitatsCacheSessio
    foreach ($av in @($cs.Avisos)) { [System.Windows.Forms.MessageBox]::Show([string]$av.Text, [string]$av.Titol, 'OK', 'Warning') | Out-Null }
    $latest = $cs.Latest
    if ($null -eq $latest) {
        [System.Windows.Forms.MessageBox]::Show(
            ("No s'ha trobat cap fitxer " + (_ExcelBaseNomText 'ACTIVITATS') + " a cap de les ubicacions:`n`n") +
            "  1. $ActivitatsDir`n" +
            "  2. $LocalActivitatsDir  (fallback local)`n`n" +
            "Si estas fora de la feina, copia una base de dades a la carpeta`n" +
            "'local\base-dades-activitats' dins de la carpeta del programa.",
            'Base de dades no trobada', 'OK', 'Error') | Out-Null
        Stop-FluxAvisat
    }
    if (-not $cs.Ok) {
        [System.Windows.Forms.MessageBox]::Show("Error llegint l'Excel:`n$($cs.Error)",'Error','OK','Error') | Out-Null
        Stop-FluxAvisat
    }
    $actCache = $cs.Cache

    # NOTA: NO refresquem la copia d'activitats al Drive aqui. Comprovar-ho i
    # pujar-ho feia que generar un informe (Pas 2) trigues molt (accedia a la
    # xarxa/Drive cada cop). Aquesta sincronitzacio per al mobil ara nomes es fa
    # amb Actualitzar.bat (ExportaDades.ps1 -> Export-ActivitatsCmd), aixi
    # generar informes es rapid i no depen de la xarxa.

    $labelText = "Base de dades d'activitats: $($latest.File.Name)  (data: $($latest.Date.ToString('yyyy-MM-dd'))) - $($actCache.ById.Count) activitats carregades"
    $f = _BuildHeaderForm @{ Text = $labelText; Source = $latest.Source }
    $form       = $f.Form
    $controls   = $f.Controls
    $btnSearch  = $f.BtnSearch
    $ok         = $f.BtnOk
    $btnRecover = $f.BtnRecover

    _PreloadHeaderControls $controls $preload
    # DE QUIN ID GIA son les dades que hi ha als camps. Abans, canviar l'ID i
    # premer "Seguent" sense "Cercar" feia l'informe amb el titular i l'adreca
    # de l'activitat anterior (auditoria, desembre 2026).
    $dades = @{ Gia = $controls['ID_GIA'].Text.Trim() }
    # Si ve d'un Enrere, l'ID podia estar canviat i encara sense cercar: ho diu
    # la mateixa precarrega (vegeu el final de la funcio).
    if ($preload -is [System.Collections.IDictionary] -and $preload.Contains('_GIA_DADES')) { $dades.Gia = [string]$preload['_GIA_DADES'] }

    # Boto "Recuperar dades ultim informe": carrega les dades de l'ultim
    # informe generat amb exit i les deixa als formularis perque l'usuari
    # les revisi/modifiqui pas per pas. La resta de passos (seleccio, camps,
    # conclusions) es precarreguen via $script:_recoveredReport, que Main llegeix.
    $script:_recoveredReport = $null
    $btnRecover.add_Click({
        $rep = Load-LastReport $tipus
        if ($null -eq $rep) {
            [System.Windows.Forms.MessageBox]::Show("No hi ha cap informe anterior d'aquest tipus desat.",'Sense dades','OK','Information') | Out-Null
            return
        }
        if ($rep.Header) { _PreloadHeaderControls $controls $rep.Header; $dades.Gia = $controls['ID_GIA'].Text.Trim() }
        $script:_recoveredReport = $rep
        [System.Windows.Forms.MessageBox]::Show(
            "Dades de l'ultim informe carregades.`n`nRevisa-les i modifica el que calgui (per exemple, canvia l'ID GIA i prem 'Cercar' per a una activitat nova). En continuar, els passos seguents tambe sortiran precarregats.",
            'Recuperat', 'OK', 'Information') | Out-Null
    })

    # Cerca per ID GIA: instantania des del cache. Omple els camps automatics.
    $doSearch = {
        $idGia = $controls['ID_GIA'].Text.Trim()
        if ([string]::IsNullOrWhiteSpace($idGia)) {
            [System.Windows.Forms.MessageBox]::Show("Has d'introduir un ID GIA.",'Falta ID GIA','OK','Warning') | Out-Null
            return $false
        }
        $act = Get-ActivitatFromCache $actCache $idGia
        $dades.Gia = $idGia   # trobada o no: els camps queden plens o buits per a AQUEST
        if ($null -eq $act) {
            [System.Windows.Forms.MessageBox]::Show(
                "L'ID GIA '$idGia' no s'ha trobat a la base de dades`n($($latest.File.Name)).",
                'Activitat no trobada', 'OK', 'Error') | Out-Null
            foreach ($k in 'TITULAR','ADRECA','ACTIVITAT','CLASSIFICACIO','EXP_NUM','NUM_ANOTACIO','DATA_ANOTACIO') {
                $controls[$k].Text = ''
            }
            return $false
        }
        foreach ($k in 'TITULAR','ADRECA','ACTIVITAT','CLASSIFICACIO','EXP_NUM','NUM_ANOTACIO','DATA_ANOTACIO') {
            if ($act.ContainsKey($k)) { $controls[$k].Text = [string]$act[$k] }
        }
        return $true
    }

    $btnSearch.add_Click({ [void](& $doSearch) })

    if ($Cerca) {
        $idPre = $controls['ID_GIA'].Text.Trim()
        if ($idPre -and $null -ne (Get-ActivitatFromCache $actCache $idPre)) { [void](& $doSearch) }
    }

    $script:_headerData = $null
    $ok.add_Click({
        $idGia = $controls['ID_GIA'].Text.Trim()
        if ([string]::IsNullOrWhiteSpace($idGia)) {
            [System.Windows.Forms.MessageBox]::Show("Has d'introduir un ID GIA.",'Falten dades','OK','Warning') | Out-Null
            return
        }
        if (_CapcaleraDUnAltreGia $dades.Gia $idGia) {
            if (& $doSearch) {
                [System.Windows.Forms.MessageBox]::Show("Has canviat l'ID GIA: s'han carregat les dades de l'activitat $idGia.`n`nRevisa-les i torna a premer el boto per continuar.",'Dades actualitzades','OK','Information') | Out-Null
            }
            return
        }
        if ([string]::IsNullOrWhiteSpace($controls['TITULAR'].Text) -or
            [string]::IsNullOrWhiteSpace($controls['ADRECA'].Text) -or
            [string]::IsNullOrWhiteSpace($controls['ACTIVITAT'].Text)) {
            if (-not (& $doSearch)) { return }
        }
        # Una visita ha de dir per que es (l'Objecte i Inf → GIA Comprovar en depenen).
        if ($controls['_ORIGEN_INSP'].Checked -and -not $controls['_MOTIU_QUEIXA'].Checked -and -not $controls['_MOTIU_PLA'].Checked) {
            [System.Windows.Forms.MessageBox]::Show(("Marca el motiu de la visita: Queixa, Pla de verificaci" + [char]0x00F3 + " o totes dues."),'Falten dades','OK','Warning') | Out-Null
            return
        }
        # Una capcalera recuperada d'abans d'haver-hi aquest camp (o escrita a
        # ma sense premer Cercar) arriba sense classificacio: es completa de
        # l'Excel, per ID GIA, en lloc de deixar la linia buida a l'informe.
        if ([string]::IsNullOrWhiteSpace($controls['CLASSIFICACIO'].Text)) {
            $actC = Get-ActivitatFromCache $actCache $idGia
            if ($null -ne $actC -and $actC.ContainsKey('CLASSIFICACIO')) { $controls['CLASSIFICACIO'].Text = [string]$actC['CLASSIFICACIO'] }
        }
        $script:_headerData = _ReadHeaderControls $controls
        $form.DialogResult = 'OK'
        $form.Close()
    })

    $res = $form.ShowDialog()
    # ENRERE TORNA EL QUE HI HA ESCRIT, sense validar-ho (pot estar a mitges).
    # _GIA_DADES: de quin ID son els camps, perque en tornar-hi es vegi si l'ID
    # s'havia canviat sense premer Cercar.
    if ($res -eq 'Retry') {
        $mig = _ReadHeaderControls $controls
        $mig['_GIA_DADES'] = [string]$dades.Gia
        return [pscustomobject]@{ Nav='back'; Data=$mig; Recovered=$script:_recoveredReport }
    }
    if ($res -ne 'OK')    { Stop-FluxTancat }
    return [pscustomobject]@{ Nav='next'; Data=$script:_headerData; Recovered=$script:_recoveredReport }
}
