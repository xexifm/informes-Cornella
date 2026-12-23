#requires -Version 5.1
<#
.SYNOPSIS
  Eina "Excel Errors" (menu, fila GIA): els errors de la base de dades
  d'activitats (la fulla "Estes" de l'Excel del GIA), per corregir-los al GIA.

.DESCRIPTION
  L'usuari (octubre 2026): "una nova eina que comprovi errors de la base de
  dades d'activitats [...] que falta alguna dada de les importants (rao social,
  representant legal, adreca, cadastre, UTM, classificacio, activitat), dades
  del tecnic a representant legal, etc. [...] Aquests errors es podran extreure
  en un Excel indicant el ID Activitat i el tipus d'error (deixa'm marcar el
  tipus d'error que vull que s'exporti)".

  QUE ES COMPROVA I D'ON SURT. Cada tipus d'error es una clau de
  $Script:ExTipus (l'UNICA llista: la fan servir la finestra, la tria desada i
  l'exportacio). La majoria surten de la fila de l'Excel tal qual
  (Get-ExcelErrorsFila, PURA). Dos venen de llocs que el programa ja tenia, i
  NO es tornen a escriure aqui:
    - les ERRADES de format d'un correu, un telefon o un NIF: _CtErrada i
      _CtTipusNif (ContactesRegles / ContactesExtraccio), les mateixes regles
      que el repas de contactes;
    - "DADES DEL TECNIC" i "no quadra amb els documents": els avisos de la base
      de contactes (contactes-db.json, que fa "Actualitzar base"). Sense la
      base, aquells dos tipus no es poden mirar i el peu ho diu. Els avisos
      'error' de la base NO s'hi afegeixen: son els mateixos que es miren aqui
      directament a l'Excel i sortirien dues vegades.
  El control periodic fa servir el criteri de l'eina "Controls periodics"
  (_ControlPeriodicClassify): una activitat que n'ha de passar i no te data
  prevista no surt mai a la seva llista de vençuts, ni a l'automatic.

  UNA COLUMNA QUE NO HI ES no fa saltar cap error: aquella comprovacio no es fa
  i el peu diu quina columna falta (si el GIA reanomena una capcalera, es veu
  de seguida en lloc de sortir 1.300 errors falsos).

  L'Excel del GIA NO ES TOCA MAI. L'exportacio es un .xlsx a part (sense Excel:
  _NormativaXlsxBytes, el mateix escriptor que l'index de la Normativa i les
  correccions de contactes).

  La tria dels tipus es desa en aquest PC (local\base-dades-activitats\
  excel-errors.json): s'hi apunten els DESMARCATS, aixi un tipus nou surt marcat.
#>

# ----------------------------------------------------------------------------
# ELS TIPUS D'ERROR (en l'ordre en que surten a la finestra i a l'Excel)
# ----------------------------------------------------------------------------
$Script:ExTipus = [ordered]@{
    id_duplicat      = 'ID Activitat repetit'
    rao_social       = 'Falta la raó social'
    nif_titular      = 'NIF del titular: falta o és incorrecte'
    rep_legal        = 'Representant legal: falta, incomplet o NIF incorrecte'
    tecnic           = 'Dades del tècnic o la gestoria com a titular o representant'
    adreca           = "Adreça de l'emplaçament incompleta"
    cadastre         = 'Referència cadastral: falta o és incorrecta'
    utm              = 'Coordenades UTM: falten o són fora de Cornellà'
    classificacio    = "Classificació: falta l'annex o l'apartat"
    activitat        = "Falta l'activitat principal"
    ccae             = 'CCAE massa genèric (menys de 4 dígits)'
    expedient        = "Falta el número d'expedient"
    data_llicencia   = 'Falta la data de llicència/comunicació'
    data_registre    = "Falta la data de registre d'entrada"
    superficie       = 'Falta la superfície (ni edificada ni útil)'
    control_periodic = 'Control periòdic sense data prevista o sense periodicitat'
    cp_annex3        = 'Annex III: la periodicitat del control periòdic no és 8 anys'
    cp_D112          = 'Decret 112/2010: la periodicitat del control periòdic no és 4 anys'
    correu           = "Correu electrònic: no n'hi ha cap o és incorrecte"
    telefon          = 'Telèfon o mòbil incorrecte'
    aforament        = 'Aforament amb coma o decimals'
    documents        = "Contactes: l'Excel no quadra amb els documents"
}

# La zona on han de caure les coordenades (UTM 31N, ETRS89). Cornella fa uns 3
# km d'un cap a l'altre; el quadre es generos a posta: el que vol enxampar son
# les coordenades d'un altre lloc, les X i Y girades, un zero de mes o de menys
# o els graus posats on va l'UTM, no una parcel.la del limit del terme.
$Script:ExUtmZona = @{ XMin = 420500; XMax = 427500; YMin = 4575500; YMax = 4582000 }

# ----------------------------------------------------------------------------
# LES COLUMNES (per la capcalera; 0 = no hi es i aquella comprovacio no es fa)
# ----------------------------------------------------------------------------
# PURA. $headers: la fila 1 (0-based), com _HeadersDeFila1.
function _ExColumnes($headers) {
    $h = @($headers)
    $c = Get-ColumnesContacte $h
    $a = Get-ColumnesActivitat $h
    $col = @{
        ID       = $a.ID
        RAO      = $a.TITULAR
        VIA      = $a.TIPUS_VIA
        CARRER   = $a.CARRER
        NUMERO   = $a.NUMERO
        RC       = (_ColumnaPelNom $h 'Ref. cadastral' @('ref', 'cadastral'))
        UTMX     = (_ColumnaPelNom $h 'UTM X' @('utm x'))
        UTMY     = (_ColumnaPelNom $h 'UTM Y' @('utm y'))
        ANNEX    = (Get-ColumnaEstes $h 'ANNEX')
        APARTAT  = (Get-ColumnaEstes $h 'APARTAT')
        ACT      = $a.ACTIVITAT
        CCAE     = (_ColumnaPelNom $h 'CCAE Codi' @('ccae', 'codi'))
        EXP      = (Get-ColumnaEstes $h 'EXP')
        LLIC     = (Get-ColumnaEstes $h 'LLIC')
        # L'usuari (octubre 2026, amb un Excel d'errors fet a ma): "alguna de
        # les dues superficies" i la data de registre d'entrada. Hi ha dues
        # columnes "Superficie util": la primera, la del costat de l'edificada.
        REGISTRE = (Get-ColumnaEstes $h 'REG_DATA')
        SUP_EDIF = (_ColumnaPelNom $h 'Superficie edificada' @('superficie edificada'))
        SUP_UTIL = (_ColumnaPelNom $h 'Superficie util' @('superficie util'))
        PERIOD   = (Get-ColumnaEstes $h 'CP_ANYS')
        PROPER   = (Get-ColumnaEstes $h 'CP_PROPER')
        # No es cap comprovacio: decideix a quin llistat del correu va una
        # activitat sense classificar (ExcelErrorsLlistats.ps1).
        ESTAT    = (_ColumnaPelNom $h "Estat de legalitzacio de l'activitat" @('estat de legalitzacio'))
    }
    # NOMES PEL NOM (desembre 2026): hi havia l'ID a la 1 i la rao social a la
    # 10 de respatller, i amb columnes noves al davant haurien llegit la del
    # costat sense dir res. Una columna que no hi es val 0 i el peu ho diu.
    foreach ($k in @('NIF', 'TELEFON', 'MOBIL', 'EMAIL', 'REP_NOM', 'REP_NIF', 'REP_TELEFON', 'REP_MOBIL', 'REP_EMAIL')) { $col[$k] = [int]$c[$k] }
    return $col
}

# Les capcaleres (per al peu) de les columnes que no s'han trobat. PURA.
$Script:ExColumnesNoms = [ordered]@{
    RAO = 'Raó social'; NIF = 'Raó soc. NIF'; REP_NOM = 'Representant legal'; REP_NIF = 'Rep. Leg. NIF'
    VIA = 'Emp. Tipus via'; CARRER = 'Emp. Carrer'; NUMERO = 'Emp. Número'; RC = 'Ref. cadastral'
    UTMX = 'UTM X'; UTMY = 'UTM Y'; ANNEX = 'Classificació general annex'; APARTAT = 'Classificació general Apartat'
    ACT = 'Activitat principal'; CCAE = 'CCAE Codi'; EXP = 'Núm. expedient'; LLIC = 'Data llicència/comunicació'
    REGISTRE = 'Data registre entrada'; SUP_EDIF = ('Superf' + [char]0x00ED + 'cie edificada'); SUP_UTIL = ('Superf' + [char]0x00ED + 'cie ' + [char]0x00FA + 'til')
    PERIOD = 'Periodicitat CP'; PROPER = 'Proper CP previst'; ESTAT = ("Estat de legalitzaci" + [char]0x00F3 + " de l'activitat"); EMAIL = 'Raó soc. E-mail'; REP_EMAIL = 'Rep. Leg. E-mail'
}
function _ExColumnesQueFalten($col) {
    return @(@($Script:ExColumnesNoms.Keys) | Where-Object { [int]$col[$_] -le 0 } | ForEach-Object { $Script:ExColumnesNoms[$_] })
}

# ----------------------------------------------------------------------------
# LES COMPROVACIONS D'UNA FILA (PURES)
# ----------------------------------------------------------------------------
# Un numero de l'Excel (amb coma o punt decimal, o ja numeric), o $null. PURA.
function _ExNumero($v) {
    if ($null -eq $v) { return $null }
    if ($v -is [double] -or $v -is [int] -or $v -is [long] -or $v -is [decimal]) { return [double]$v }
    $t = ([string]$v).Trim() -replace '\s', ''
    if ($t -eq '') { return $null }
    if ($t -match '^-?\d{1,3}(\.\d{3})+(,\d+)?$') { $t = $t.Replace('.', '') }
    $t = $t.Replace(',', '.')
    $d = 0.0
    if ([double]::TryParse($t, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$d)) { return $d }
    return $null
}

# La referencia cadastral: 20 caracters (14 de la parcel.la + 4 del carrec + 2
# de control) o, com a minim, els 14 de la parcel.la. Torna '' si es bona o el
# problema. PURA.
function _ExErradaCadastre([string]$rc) {
    $t = (([string]$rc).ToUpperInvariant()) -replace '[\s\-\.]', ''
    if ($t -eq '') { return 'falta' }
    if ($t -notmatch '^[0-9A-Z]+$') { return "porta car" + [char]0x00E0 + "cters que no hi poden ser" }
    if ($t.Length -ne 20 -and $t.Length -ne 14) { return ("t" + [char]0x00E9 + " " + $t.Length + " car" + [char]0x00E0 + "cters (n'ha de tenir 20, o 14 de la parcel" + [char]0x00B7 + "la)") }
    return ''
}

function _ExErr([string]$tipus, [string]$camp, [string]$valor, [string]$detall) {
    return @{ Tipus = $tipus; Camp = $camp; Valor = $valor; Detall = $detall }
}

# Una activitat del DECRET 112/2010 (espectacles publics i activitats
# recreatives): l'apartat 561 amb el criteri de Controls periodics (com
# _ControlCatalegKind, '112') o l'annex "Recreativa cataleg". Totes van al
# llistat de Bars i Restaurants (_ExLlistatDe). PURA.
# $aforament: el de la fulla Recreatives. Aforament 0 = restauracio sense
# public (rostisseria, pizzeria per emportar): FORA del Decret 112/2010, encara
# que sigui 561 (_SensePublic).
function _ExEsD112([string]$annex, [string]$apartat, [string]$aforament = '') {
    if (_SensePublic $aforament) { return $false }
    if ([bool](_ControlPeriodicClassify '' $apartat).Is561) { return $true }
    return (((_NormalitzaText $annex) -replace '[^a-z0-9]', '') -like 'recreativacatal*')
}

# La 'Periodicitat CP' ha de ser $anys (i no buida). Nomes compta el numero:
# "8 anys" val com "8". Torna l'error o $null. PURA.
function _ExErrPeriodicitat([string]$tipus, [string]$per, [int]$anys, [string]$qui) {
    $per = ([string]$per).Trim()
    if ($per -eq '') { return (_ExErr $tipus 'Periodicitat CP' '' ("buida (" + $qui + " " + [char]0x00E9 + "s cada " + $anys + " anys)")) }
    if ((_ExNumero ($per -replace '[^\d.,]', '')) -ne $anys) { return (_ExErr $tipus 'Periodicitat CP' $per ($qui + " " + [char]0x00E9 + "s cada " + $anys + " anys")) }
    return $null
}

# Tots els errors d'UNA activitat. $f: els valors de la fila (claus de
# _ExColumnes, ja com a text; UTMX/UTMY tal com venen); $col: les columnes (una
# a 0 vol dir que no hi es i no es mira). Torna una llista de @{ Tipus; Camp;
# Valor; Detall }. PURA.
function Get-ExcelErrorsFila($f, $col) {
    $out = New-Object System.Collections.ArrayList
    # Els valors ja retallats i quines columnes hi son, en dues taules i UN sol
    # cop per fila: abans eren dos blocs que es cridaven una seixantena de
    # vegades per activitat, i amb 1.500 activitats es notava (mesurat).
    $v = @{}; foreach ($k in $f.Keys) { $v[$k] = ([string]$f[$k]).Trim() }
    $hi = @{}; foreach ($k in $col.Keys) { $hi[$k] = ([int]$col[$k] -gt 0) }

    # Titular: la rao social i el NIF.
    if ($hi['RAO'] -and ([string]$v['RAO']) -eq '') { [void]$out.Add((_ExErr 'rao_social' ('Ra' + [char]0x00F3 + ' social') '' 'buida')) }
    $nifTit = _CtNifNet ([string]$v['NIF'])
    $tipusTit = _CtTipusNif $nifTit
    if ($hi['NIF']) {
        if ($nifTit -eq '') { [void]$out.Add((_ExErr 'nif_titular' ('Ra' + [char]0x00F3 + ' soc. NIF') '' 'buit')) }
        else {
            $e = _CtErrada 'nif' ([string]$v['NIF']) '' ''
            if ($e -ne '') { [void]$out.Add((_ExErr 'nif_titular' ('Ra' + [char]0x00F3 + ' soc. NIF') ([string]$v['NIF']) $e)) }
        }
    }

    # Representant legal. Una entitat (NIF juridic) n'ha de tenir; d'una persona
    # fisica pot no tenir-ne, pero si n'hi ha, que sigui sencer.
    $repNom = [string]$v['REP_NOM']; $repNifTxt = [string]$v['REP_NIF']; $repNif = _CtNifNet $repNifTxt
    if ($hi['REP_NOM']) {
        if ($repNom -eq '' -and $tipusTit -eq 'juridica') {
            [void]$out.Add((_ExErr 'rep_legal' 'Representant legal' '' ("buit, i el titular " + [char]0x00E9 + "s una entitat (" + $nifTit + ")")))
        } elseif ($repNom -eq '' -and $repNif -ne '') {
            [void]$out.Add((_ExErr 'rep_legal' 'Representant legal' '' ("buit, per" + [char]0x00F2 + " hi ha el NIF del representant (" + $repNifTxt + ")")))
        }
    }
    if ($hi['REP_NIF']) {
        if ($repNom -ne '' -and $repNif -eq '' -and $tipusTit -eq 'juridica') {
            [void]$out.Add((_ExErr 'rep_legal' 'Rep. Leg. NIF' '' ("buit (representant: " + $repNom + ")")))
        } elseif ($repNif -ne '') {
            $e = ''
            if ($repNif -eq $nifTit) { $e = [char]0x00E9 + "s el NIF del titular, no el del representant" }
            elseif ((_CtTipusNif $repNif) -eq 'juridica') { $e = [char]0x00E9 + "s un NIF d'entitat, no el d'una persona" }
            else { $e = _CtErrada 'nif' $repNifTxt '' '' }
            if ($e -ne '') { [void]$out.Add((_ExErr 'rep_legal' 'Rep. Leg. NIF' $repNifTxt $e)) }
        }
    }

    # L'emplacament.
    $falten = @()
    foreach ($k in @('VIA', 'CARRER', 'NUMERO')) { if ($hi[$k] -and ([string]$v[$k]) -eq '') { $falten += $Script:ExColumnesNoms[$k] } }
    if ($falten.Count -gt 0) {
        $adr = (@(([string]$v['VIA']), ([string]$v['CARRER']), ([string]$v['NUMERO'])) | Where-Object { $_ -ne '' }) -join ' '
        [void]$out.Add((_ExErr 'adreca' ($falten -join ', ') $adr ('buit: ' + ($falten -join ', '))))
    }
    if ($hi['RC']) {
        $e = _ExErradaCadastre ([string]$v['RC'])
        if ($e -ne '') { [void]$out.Add((_ExErr 'cadastre' 'Ref. cadastral' ([string]$v['RC']) $e)) }
    }
    if ($hi['UTMX'] -and $hi['UTMY']) {
        $x = _ExNumero $f['UTMX']; $y = _ExNumero $f['UTMY']
        $txt = ([string]$v['UTMX']) + ' / ' + ([string]$v['UTMY'])
        $z = $Script:ExUtmZona
        if ($null -eq $x -or $null -eq $y -or ($x -eq 0 -and $y -eq 0)) {
            $d = if (([string]$v['UTMX']) -eq '' -and ([string]$v['UTMY']) -eq '') { 'falten' } else { "no s'entenen com a n" + [char]0x00FA + "meros" }
            [void]$out.Add((_ExErr 'utm' 'UTM X / UTM Y' $(if ($txt -eq ' / ') { '' } else { $txt }) $d))
        } elseif ($x -ge $z.YMin -and $x -le $z.YMax -and $y -ge $z.XMin -and $y -le $z.XMax) {
            [void]$out.Add((_ExErr 'utm' 'UTM X / UTM Y' $txt 'la X i la Y estan girades'))
        } elseif ($x -lt $z.XMin -or $x -gt $z.XMax -or $y -lt $z.YMin -or $y -gt $z.YMax) {
            [void]$out.Add((_ExErr 'utm' 'UTM X / UTM Y' $txt ("fora de Cornell" + [char]0x00E0 + " (s'esperen X entre " + $z.XMin + " i " + $z.XMax + ", Y entre " + $z.YMin + " i " + $z.YMax + ")")))
        }
    }

    # La classificacio i l'activitat.
    $annex = [string]$v['ANNEX']; $apart = [string]$v['APARTAT']
    if ($hi['ANNEX']) {
        if ($annex -eq '') { [void]$out.Add((_ExErr 'classificacio' ('Classificaci' + [char]0x00F3 + ' general annex') '' 'buida')) }
        elseif ($hi['APARTAT'] -and $apart -eq '' -and $annex.ToUpperInvariant() -match '\bII\b|\bIII\b|\bI\b') {
            [void]$out.Add((_ExErr 'classificacio' ('Classificaci' + [char]0x00F3 + ' general Apartat') '' ("buit (annex " + $annex + ")")))
        }
    }
    if ($hi['ACT'] -and ([string]$v['ACT']) -eq '') { [void]$out.Add((_ExErr 'activitat' 'Activitat principal' '' 'buida')) }
    # EL CCAE ha de tenir els 4 digits (l'usuari, desembre 2026): 561 es un grup,
    # 5610 la classe. Un CCAE buit no es d'aquest tipus.
    $ccae = [string]$v['CCAE']
    $nx = ($ccae -replace '\D', '').Length
    if ($hi['CCAE'] -and $nx -gt 0 -and $nx -lt 4) { [void]$out.Add((_ExErr 'ccae' 'CCAE Codi' $ccae ("t" + [char]0x00E9 + " " + $nx + " d" + [char]0x00ED + "git" + $(if ($nx -gt 1) { 's' }) + ", n'ha de tenir 4"))) }
    if ($hi['EXP'] -and ([string]$v['EXP']) -eq '') { [void]$out.Add((_ExErr 'expedient' ('N' + [char]0x00FA + 'm. expedient') '' 'buit')) }
    if ($hi['LLIC'] -and ([string]$v['LLIC']) -eq '') { [void]$out.Add((_ExErr 'data_llicencia' ('Data llic' + [char]0x00E8 + 'ncia/comunicaci' + [char]0x00F3) '' 'buida')) }
    if ($hi['REGISTRE'] -and ([string]$v['REGISTRE']) -eq '') { [void]$out.Add((_ExErr 'data_registre' 'Data registre entrada' '' 'buida')) }
    # LA SUPERFICIE: n'hi ha d'haver almenys una (l'edificada o l'util) que
    # sigui un numero mes gran que 0. Un 0 tambe es no tenir-la.
    if ($hi['SUP_EDIF'] -or $hi['SUP_UTIL']) {
        $se = _ExNumero $f['SUP_EDIF']; $su = _ExNumero $f['SUP_UTIL']
        if (-not (($null -ne $se -and $se -gt 0) -or ($null -ne $su -and $su -gt 0))) {
            $txt = (@(([string]$v['SUP_EDIF']), ([string]$v['SUP_UTIL'])) | Where-Object { $_ -ne '' }) -join ' / '
            $d = if ($txt -eq '') { 'buides les dues' } else { "cap no " + [char]0x00E9 + "s un n" + [char]0x00FA + "mero m" + [char]0x00E9 + "s gran que 0" }
            [void]$out.Add((_ExErr 'superficie' ('Superf' + [char]0x00ED + 'cie edificada / ' + [char]0x00FA + 'til') $txt $d))
        }
    }

    # El control periodic (el criteri de l'eina Controls periodics).
    # AFORAMENT ve de la fulla Recreatives (_ReadExcelErrors): un 561 amb
    # aforament 0 no passa control periodic i no en dona cap error.
    $cl = _ControlPeriodicClassify $annex $apart ([string]$v['AFORAMENT'])
    $esD112 = _ExEsD112 $annex $apart ([string]$v['AFORAMENT'])
    # ELS APARCAMENTS (apartat 12.46) NO TENEN CONTROL PERIODIC (l'usuari,
    # desembre 2026: "no consideris cap error respecte els controls periodics
    # dels aparcaments"). Cap dels tres errors: ni el Proper CP previst o la
    # periodicitat buits (ja no son Qualifies), ni la periodicitat de l'annex
    # III. Primer nomes se'ls va treure el de l'annex III, i l'usuari ho va
    # corregir.
    $aparc = [bool]$cl.Aparcament
    if ($cl.Qualifies) {
        $quin = (@($(if ($cl.IsII) { 'annex II' }), $(if ($cl.IsIII) { 'annex III' }), $(if ($cl.Is561) { 'apartat 561' })) | Where-Object { $_ }) -join ', '
        if ($hi['PROPER'] -and ([string]$v['PROPER']) -eq '') { [void]$out.Add((_ExErr 'control_periodic' 'Proper CP previst' '' ("buit, i en t" + [char]0x00E9 + " (" + $quin + ")"))) }
        # L'annex III i el Decret 112 tenen la seva regla (a sota): no es diu
        # dues vegades.
        if ($hi['PERIOD'] -and ([string]$v['PERIOD']) -eq '' -and -not $cl.IsIII -and -not $esD112) { [void]$out.Add((_ExErr 'control_periodic' 'Periodicitat CP' '' ("buida, i en t" + [char]0x00E9 + " (" + $quin + ")"))) }
    }
    # L'ANNEX III: la periodicitat del control periodic ha de ser 8 anys, i no
    # buida (l'usuari, octubre 2026). El 'Proper CP previst' no es mira: el posa
    # sol el GIA a partir de la periodicitat.
    # Els aparcaments en queden fora (a dalt).
    if ($cl.IsIII -and $hi['PERIOD'] -and -not $aparc) {
        $e = _ExErrPeriodicitat 'cp_annex3' ([string]$v['PERIOD']) 8 "l'annex III"
        if ($null -ne $e) { [void]$out.Add($e) }
    }
    # EL DECRET 112/2010 (l'apartat 561 i les Recreatives de cataleg): cada 4
    # anys (l'usuari, novembre 2026: "s'han de passar cada 4 anys"). Com l'annex
    # III, el 'Proper CP previst' el segueix mirant control_periodic.
    elseif ($esD112 -and $hi['PERIOD']) {
        $e = _ExErrPeriodicitat 'cp_D112' ([string]$v['PERIOD']) 4 'el Decret 112/2010'
        if ($null -ne $e) { [void]$out.Add($e) }
    }

    # L'AFORAMENT son persones: un numero enter i sense separadors (l'usuari,
    # desembre 2026: "no hauria d'haver aforament amb comes"). '1.200,5' es pot
    # llegir de dues maneres. '35.0' es com exporta el GIA un enter: be.
    $af = [string]$v['AFORAMENT']
    if ($af -match '\d' -and ($af -replace '\.0+$', '') -match '\d\s*[.,]|[.,]\s*\d') {
        [void]$out.Add((_ExErr 'aforament' 'Aforament (Recreatives)' $af ("ha de ser un n" + [char]0x00FA + "mero enter, sense comes ni punts")))
    }

    # Els correus i els telefons (les regles del repas de contactes).
    if ($hi['EMAIL'] -or $hi['REP_EMAIL']) {
        if (([string]$v['EMAIL']) -eq '' -and ([string]$v['REP_EMAIL']) -eq '') {
            [void]$out.Add((_ExErr 'correu' 'E-mail' '' ("no n'hi ha cap, ni del titular ni del representant: no se li pot escriure")))
        }
    }
    foreach ($p in @(@{ K = 'EMAIL'; D = 'email'; C = ('Ra' + [char]0x00F3 + ' soc. E-mail'); T = 'correu' },
                     @{ K = 'REP_EMAIL'; D = 'email'; C = 'Rep. Leg. E-mail'; T = 'correu' },
                     @{ K = 'TELEFON'; D = 'telefon'; C = ('Ra' + [char]0x00F3 + ' soc. Tel' + [char]0x00E8 + 'fon'); T = 'telefon' },
                     @{ K = 'MOBIL'; D = 'mobil'; C = ('Ra' + [char]0x00F3 + ' soc. M' + [char]0x00F2 + 'bil'); T = 'telefon' },
                     @{ K = 'REP_TELEFON'; D = 'telefon'; C = ('Rep. Leg. Tel' + [char]0x00E8 + 'fon'); T = 'telefon' },
                     @{ K = 'REP_MOBIL'; D = 'mobil'; C = ('Rep. Leg. M' + [char]0x00F2 + 'bil'); T = 'telefon' })) {
        if (-not $hi[$p.K]) { continue }
        $val = [string]$v[$p.K]
        if ($val -eq '') { continue }
        # Diversos correus o telefons a la mateixa cel.la: un per un.
        foreach ($tros in @($val -split '\s*[;,/]\s*|\s+-\s+' | Where-Object { $_ -ne '' })) {
            $e = _CtErrada $p.D $tros '' ''
            if ($e -ne '') { [void]$out.Add((_ExErr $p.T $p.C $tros $e)) }
        }
    }
    return $out.ToArray()
}

# ----------------------------------------------------------------------------
# TOTS ELS ERRORS (PURA)
# ----------------------------------------------------------------------------
# $files: llista de @{ Id; Valors (hashtable per clau de columna) } en l'ordre
# de l'Excel; $col: _ExColumnes; $contactes: GIA -> activitat de la base de
# contactes (o $null si no n'hi ha). Torna una llista de [pscustomobject]
# @{ Id; Titular; Annex; Apartat; Estat; Tipus; TipusNom; Camp; Valor; Detall }.
function Get-ExcelErrors($files, $col, $contactes) {
    $out = New-Object System.Collections.ArrayList
    $vistos = @{}
    foreach ($fl in @($files)) { if ($null -ne $fl) { $k = [string]$fl.Id; $vistos[$k] = 1 + [int]$vistos[$k] } }
    $repetitsDits = @{}
    $afegeix = {
        param($fl, $e)
        [void]$out.Add([pscustomobject]@{
            Id = [string]$fl.Id; Titular = [string]$fl.Valors['RAO']; Annex = [string]$fl.Valors['ANNEX']; Apartat = [string]$fl.Valors['APARTAT']; Estat = [string]$fl.Valors['ESTAT']; Aforament = [string]$fl.Valors['AFORAMENT']; Tipus = [string]$e.Tipus
            TipusNom = [string]$Script:ExTipus[[string]$e.Tipus]; Camp = [string]$e.Camp; Valor = [string]$e.Valor; Detall = [string]$e.Detall
        })
    }
    foreach ($fl in @($files)) {
        if ($null -eq $fl) { continue }
        $id = [string]$fl.Id
        if ([int]$vistos[$id] -gt 1 -and -not $repetitsDits.ContainsKey($id)) {
            $repetitsDits[$id] = $true
            & $afegeix $fl (_ExErr 'id_duplicat' 'ID Activitat' $id ("surt " + $vistos[$id] + " vegades a la fulla Est" + [char]0x00E8 + "s"))
        }
        foreach ($e in @(Get-ExcelErrorsFila $fl.Valors $col)) { & $afegeix $fl $e }
        if ($null -eq $contactes -or -not $contactes.ContainsKey($id)) { continue }
        foreach ($a in @(_CtV $contactes[$id] 'avisos')) {
            if ($null -eq $a) { continue }
            $t = [string](_CtV $a 'tipus')
            $tipus = switch ($t) { 'es_el_tecnic' { 'tecnic' } 'falta' { 'documents' } 'diferent' { 'documents' } 'canvi_titular' { 'documents' } default { '' } }
            if ($tipus -eq '') { continue }
            $det = [string](_CtV $a 'problema')
            $prop = [string](_CtV $a 'proposta')
            if ($prop -ne '') { $det += ' (proposta: ' + $prop + ')' }
            & $afegeix $fl (_ExErr $tipus ([string](_CtV $a 'camp')) ([string](_CtV $a 'valor_excel')) $det)
        }
    }
    return $out.ToArray()
}

# Quants n'hi ha de cada tipus (totes les claus, tambe les de 0). PURA.
function _ExComptes($errors) {
    $n = [ordered]@{}
    foreach ($k in @($Script:ExTipus.Keys)) { $n[$k] = 0 }
    foreach ($e in @($errors)) { if ($null -ne $e -and $n.Contains([string]$e.Tipus)) { $n[[string]$e.Tipus]++ } }
    return $n
}

# Els errors dels tipus triats, per ID (numeric) i en l'ordre dels tipus: el
# que es veu a la graella i el que s'exporta. PURA.
function _ExTriats($errors, $tipusTriats) {
    $ordre = @{}; $i = 0
    foreach ($k in @($Script:ExTipus.Keys)) { $ordre[$k] = $i++ }
    $tria = @($errors | Where-Object { $null -ne $_ -and @($tipusTriats) -contains [string]$_.Tipus })
    return @($tria | Sort-Object -Property @{ Expression = { _GiaNumeric $_.Id } }, @{ Expression = { [int]$ordre[[string]$_.Tipus] } })
}

# Les files de l'Excel exportat: NOMES els tipus triats. Al costat de l'ID, la
# "Classificacio general annex" de la base (l'usuari, octubre 2026: "afegeix una
# columna despres de l'ID Activitat [...] Pots esborrar la columna Rao social";
# la rao social es queda nomes a la graella de la finestra). PURA.
# I a la dreta, la "Classificacio general Apartat" (l'usuari, la mateixa tarda).
$Script:ExExportCapcalera = @('ID Activitat', ('Classificaci' + [char]0x00F3 + ' general annex'), ('Classificaci' + [char]0x00F3 + ' general Apartat'), "Tipus d'error", 'Camp', "Valor a l'Excel", 'Detall')
$Script:ExExportAmples = @(12, 16, 16, 48, 28, 32, 70)
function _ExFilesExport($errors, $tipusTriats) {
    return @(_ExTriats $errors $tipusTriats | ForEach-Object { , @([string]$_.Id, [string]$_.Annex, [string]$_.Apartat, [string]$_.TipusNom, [string]$_.Camp, [string]$_.Valor, [string]$_.Detall) })
}

function Export-ExcelErrors([string]$desti, $errors, $tipusTriats) {
    $bytes = _NormativaXlsxBytes $Script:ExExportCapcalera @(_ExFilesExport $errors $tipusTriats) $Script:ExExportAmples 'Errors'
    [System.IO.File]::WriteAllBytes($desti, $bytes)
    return $desti
}

# ----------------------------------------------------------------------------
# LA TRIA DESADA (els tipus DESMARCATS; un tipus nou surt marcat)
# ----------------------------------------------------------------------------
function _ExTriaPath {
    if ([string]::IsNullOrWhiteSpace($LocalActivitatsDir)) { return '' }
    return [string](Join-Path $LocalActivitatsDir 'excel-errors.json')
}

# Els tipus marcats. Mai peta.
function Read-ExTriats([string]$path = '') {
    if (-not $path) { $path = _ExTriaPath }
    $no = @()
    if ($path) { try { $no = @(_PropInf (Read-JsonFile $path) 'desmarcats') | ForEach-Object { [string]$_ } } catch { $no = @() } }
    return @(@($Script:ExTipus.Keys) | Where-Object { $no -notcontains $_ })
}

function Save-ExTriats($triats, [string]$path = '') {
    if (-not $path) { $path = _ExTriaPath }
    if (-not $path) { return }
    try {
        $dir = Split-Path -Parent $path
        if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        Write-JsonFile $path ([ordered]@{ desmarcats = @(@($Script:ExTipus.Keys) | Where-Object { @($triats) -notcontains $_ }) }) 3
    } catch { }
}

# ----------------------------------------------------------------------------
# LA LECTURA (Excel + base de contactes)
# ----------------------------------------------------------------------------
# @{ Ok; Files; Col; File; Error }.
function _ReadExcelErrors($latest = $null) {
    if ($null -eq $latest) { $latest = Find-LatestActivitatsExcel }
    if ($null -eq $latest) { return @{ Ok = $false; Error = ("No s'ha trobat cap Excel d'activitats (" + (_ExcelBaseNomText) + ").") } }
    try {
        $lectura = Read-FullaEstesa $latest.File {
            param($x)
            $data = $x.Data
            if ($null -eq $data) { return @{ Ok = $true; Files = @(); Col = (_ExColumnes @()); File = $latest.File.Name } }
            $col = _ExColumnes $x.Headers
            Assert-ColumnesExcel @{ 'ID Activitat' = $col.ID }
            $get = $x.Cel
            $afor = Get-AforamentsLlibre $x.Llibre
            $files = New-Object System.Collections.ArrayList
            for ($ri = 2; $ri -le $x.Rows; $ri++) {
                $id = Get-IdDeCella $data[$ri, $col.ID]
                if ([string]::IsNullOrWhiteSpace($id)) { continue }
                $vals = @{}
                foreach ($k in @($col.Keys)) {
                    if ($k -eq 'ID' -or [int]$col[$k] -le 0) { continue }
                    # Les coordenades, tal com venen (numero o text): _ExNumero.
                    $vals[$k] = if ($k -eq 'UTMX' -or $k -eq 'UTMY') { $data[$ri, $col[$k]] } else { & $get $ri $col[$k] }
                }
                $vals['AFORAMENT'] = [string]$afor[$id]
                [void]$files.Add(@{ Id = $id; Valors = $vals })
            }
            return @{ Ok = $true; Files = $files.ToArray(); Col = $col; File = $latest.File.Name }
        }
        return $lectura
    } catch {
        return @{ Ok = $false; Error = $_.Exception.Message }
    }
}

# Les activitats de la base de contactes (GIA -> activitat), o $null si no n'hi ha.
function _ExContactes {
    try {
        $db = Read-ContactesDb
        if ($null -eq $db) { return $null }
        return (_CtMapaDe (_CtV $db 'activitats'))
    } catch { return $null }
}

# El peu: les columnes que no s'han trobat i si s'han pogut mirar els documents.
# PURA.
function _ExPeu($col, [bool]$ambContactes, [int]$nAct) {
    $l = New-Object System.Collections.ArrayList
    [void]$l.Add(([string]$nAct + " activitats a la fulla Est" + [char]0x00E8 + "s."))
    $falten = @(_ExColumnesQueFalten $col)
    if ($falten.Count -gt 0) { [void]$l.Add(("Columnes que no s'han trobat (aquelles comprovacions no s'han fet): " + ($falten -join ', ') + '.')) }
    if (-not $ambContactes) { [void]$l.Add(("Sense la base de contactes (la fa 'Actualitzar base') no s'han pogut mirar: " + $Script:ExTipus['tecnic'] + '; ' + $Script:ExTipus['documents'] + '.')) }
    return ($l -join "`r`n")
}

# ----------------------------------------------------------------------------
# EL RESULTAT, de la memoria cau si res no ha canviat (desembre 2026)
# ----------------------------------------------------------------------------
# L'usuari: "Excel Errors [...] cada vegada que s'obre tarda molt en carregar".
# Els errors surten de TRES fonts: l'Excel d'activitats, la base de contactes
# i el programa (les regles). Mentre l'empremta de les tres es la mateixa, el
# resultat es el que es va desar (MemoriaCau.ps1) i no es llegeix ni es
# recorre res. La tria de tipus i les tretes dels llistats NO hi entren: es
# fan despres, sobre aquests errors. Ho fan servir la finestra, els tres
# llistats del correu i l'automatic: un sol cami.
# Torna @{ Ok; Error; Errors; Peu; File }.
$Script:ExResultatVersio = 1
function Get-ExcelErrorsResultat {
    $latest = Find-LatestActivitatsExcel
    if ($null -eq $latest) { return @{ Ok = $false; Error = ("No s'ha trobat cap Excel d'activitats (" + (_ExcelBaseNomText) + ").") } }
    $codi = Get-EmpremtaCodi
    $eXl = Get-EmpremtaExcel $latest.File
    $clau = if ($codi -and $eXl) { $eXl + ';' + (Get-EmpremtaFonts @((Get-ContactesDbPath))) + ';' + $codi } else { '' }
    $d = Read-ResultatDesat 'excel-errors' $clau $Script:ExResultatVersio
    if ($null -ne $d) { return @{ Ok = $true; Error = ''; Errors = @($d.errors); Peu = [string]$d.peu; File = [string]$d.file } }
    $res = _ReadExcelErrors $latest
    if ($null -eq $res -or -not [bool]$res.Ok) { return @{ Ok = $false; Error = $(if ($res) { [string]$res.Error } else { 'Error desconegut.' }) } }
    $ct = _ExContactes
    $errors = @(Get-ExcelErrors @($res.Files) $res.Col $ct)
    $peu = _ExPeu $res.Col ($null -ne $ct) @($res.Files).Count
    # La base de contactes hi es pero no s'ha pogut llegir: no es desa.
    if ($null -ne $ct -or -not (Test-Path -LiteralPath (Get-ContactesDbPath))) {
        Save-ResultatDesat 'excel-errors' $clau ([ordered]@{ errors = $errors; peu = $peu; file = [string]$res.File }) $Script:ExResultatVersio 4
    }
    return @{ Ok = $true; Error = ''; Errors = $errors; Peu = $peu; File = [string]$res.File }
}
