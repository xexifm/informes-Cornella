#requires -Version 5.1
<#
.SYNOPSIS
  Eina "Seguiment" (fila GIA): genera l'Excel de seguiment d'activitats a partir
  de la base de dades d'activitats, i el pot exportar a Excel o a PDF.

.DESCRIPTION
  Substitueix un Excel amb formules ('0_PLANTILLA.xlsx') que l'usuari es va
  muntar fa temps. Aquell fitxer treia cinc llistats de la base de dades amb
  VLOOKUP/MATCH, i per fer-ho necessitava 15 COLUMNES OCULTES d'ajuda a la fulla
  Estes, rangs fixos fins a la fila 15000 (per aixo la plantilla declara
  A1:EV15000 tot i que nomes ~1.312 files tenen ID Activitat) i 100 files
  pre-omplertes per pestanya. Aqui la feina de les formules la fa el codi, i el
  resultat es el mateix pero sense cap columna oculta ni res a recalcular.

  Pestanyes que genera:
    Estes              copia de la base de dades d'activitats
    PRECINTES          activitats amb el Camp Info 'PRECINTE ACTIVITAT?'
    DENUNCIES          ... amb 'DENUNCIA?'
    REQUERIT DECRET    ... amb 'REQUERIT PER DECRET?'
    SONOMETRIA         ... amb 'SONOMETRIA?'
    ANNEX II           'Classificacio general annex' = II (totes, novembre 2026)
    LLICENCIES PROV.   'LLIC PROV' davant del 'Num. expedient': control inicial
                       sempre i, si es annex II, III o recreativa, tambe el periodic

  EL CRITERI ES NOMES QUE L'ACTIVITAT TINGUI AQUELL CAMP INFO, digui el que
  digui el valor. NO es demana que comenci per "SI". Aixo es deliberat: es el
  que fa la plantilla de l'usuari, i s'ha comprovat contra les seves dades (a
  REQUERIT DECRET hi ha dues activitats amb valor 'PROCEDIMENT ESMENA' i
  'CONTROL PERIODIC VTO. 27-04-2026...'). Compte, doncs: l'eina "Comprovar
  Excel" (Informes.ps1) fa servir un criteri DIFERENT, alli si que cal el "SI".

  Les columnes es resolen PEL NOM DE LA CAPCALERA, com feia el MATCH de la
  plantilla: aixi no es trenca si el GIA afegeix o mou columnes.

  Les funcions de dades son PURES (es proven en headless, sense Excel ni
  Windows); nomes la construccio del llibre i l'exportacio fan servir Excel COM.
#>

# ----------------------------------------------------------------------------
# DEFINICIO DE LES PESTANYES (un sol lloc)
# ----------------------------------------------------------------------------
# Columnes comunes de l'activitat, en l'ordre de la plantilla. El text es el NOM
# DE LA CAPCALERA a la base de dades (amb els espais finals que hi porta de
# debo: 'Num. expedient ' i 'Nom comercial activitat ' n'acaben amb un).
$Script:SgColsActivitat = @(
    'ID Activitat'
    ('N' + [char]0x00FA + 'm. expedient ')
    ('Ra' + [char]0x00F3 + ' social')
    ('Ra' + [char]0x00F3 + ' soc. M' + [char]0x00F2 + 'bil')
    'Representant legal'
    ('Rep. Leg. M' + [char]0x00F2 + 'bil')
    'Nom comercial activitat '
    'Emp. Tipus via'
    'Emp. Carrer'
    ('Emp. N' + [char]0x00FA + 'mero')
)

# Amplades de columna EXACTES de la plantilla (unitats de l'Excel), tretes del
# seu <cols> descomprimit. N'hi ha d'haver UNA PER COLUMNA de sortida:
#   1a  = la columna 'N' (numero de fila)
#   ...  les 10 de l'activitat
#   2 ultimes = Camp Info Nom / Valor (la del Valor, ampla, amb text ajustat)
#
# El 0 vol dir "no la toquem": a la plantilla, 'Rep. Leg. Mobil' NO porta amplada
# propia i es queda amb la de defecte de la fulla (baseColWidth=10). Ha de ser-hi
# com a forat, perque si no totes les amplades seguents ballen una posicio (hi va
# passar: la columna ampla del Valor es quedava sense amplada i les altres
# s'aplicaven a la columna del costat).
#
# MES ESTRETES (l'usuari, novembre 2026: "fes mes estretes aquelles columnes que
# ho permetin, ID Activitat, mobils, etc"): l'ID te 4 xifres, un mobil 9, la
# via 2 lletres i el numero 3, pero la columna no pot ser mes estreta que la
# paraula mes llarga de la capcalera (en negreta i amb text ajustat), o la
# partiria pel mig: 'Activitat' 9, 'Tipus' 6, 'Numero' 6,5.
$Script:SgAmpladesCampInfo = @(3.57, 9, 12.86, 31.71, 10, 31.57, 0, 23.29, 6, 25.86, 6.5, 20.86, 58)
# ANNEX II porta a mes 'Data registre entrada' (darrere de l'expedient) i 'Proper
# CP previst' (darrere del control periodic), al lloc que tenen a la fulla Estes.
$Script:SgAmpladesAnnex    = @(3.57, 9, 12.86, 10.14, 31.71, 10, 31.57, 10, 23.29, 6, 20, 6.5, 7.14, 8, 10.14, 10.14, 10.14, 39.57, 50.86)

# Les 6 pestanyes de llistat. Per cada una:
#   Nom        nom de la pestanya
#   Titol      text de la fila 1 (se li afegeix la data)
#   Tipus      'campinfo' (busca un Camp Info), 'annex' o 'llicprov'
#   Camp       nom del Camp Info a buscar (nomes si Tipus='campinfo')
#   Cols       capceleres de les columnes de dades (sense la 'N')
#   Amplades   amplades, incloent-hi la de la 'N'
#   DataCols   capceleres que s'han de mostrar com a data dd/MM/aaaa
function _SgFullesDef {
    $ci = @($Script:SgColsActivitat) + @('Camp Info 1 - Nom', 'Camp Info 1 - Valor')
    # Les de l'activitat, amb la 'Data registre entrada' darrere de l'expedient
    # (es on es a la fulla Estes: columnes 5 i 6).
    $act = New-Object System.Collections.ArrayList
    foreach ($c in @($Script:SgColsActivitat)) {
        [void]$act.Add($c)
        if ($c -eq ('N' + [char]0x00FA + 'm. expedient ')) { [void]$act.Add('Data registre entrada') }
    }
    $an = @($act.ToArray()) + @(
        ('Classificaci' + [char]0x00F3 + ' general annex')
        ('Classificaci' + [char]0x00F3 + ' general Apartat')
        ('Data control inicial/verificaci' + [char]0x00F3)
        ('Data control peri' + [char]0x00F2 + 'dic')
        'Proper CP previst'
        'Activitat principal'
        ('Descripci' + [char]0x00F3 + ' lliure')
    )
    return @(
        [pscustomobject]@{ Nom='PRECINTES';       Titol='ACTIVITAT PRECINTADA?';  Tipus='campinfo'; Camp='PRECINTE ACTIVITAT?';   Cols=$ci; Amplades=$Script:SgAmpladesCampInfo; DataCols=@() }
        [pscustomobject]@{ Nom=('DEN' + [char]0x00DA + 'NCIES'); Titol=('DEN' + [char]0x00DA + 'NCIA?'); Tipus='campinfo'; Camp=('DEN' + [char]0x00DA + 'NCIA?'); Cols=$ci; Amplades=$Script:SgAmpladesCampInfo; DataCols=@() }
        [pscustomobject]@{ Nom='REQUERIT DECRET'; Titol='REQUERIT PER DECRET?';   Tipus='campinfo'; Camp='REQUERIT PER DECRET?';  Cols=$ci; Amplades=$Script:SgAmpladesCampInfo; DataCols=@() }
        [pscustomobject]@{ Nom='SONOMETRIA';      Titol='SONOMETRIA?';            Tipus='campinfo'; Camp='SONOMETRIA?';           Cols=$ci; Amplades=$Script:SgAmpladesCampInfo; DataCols=@() }
        [pscustomobject]@{ Nom='ANNEX II';        Titol='ANNEXOS II';             Tipus='annex';    Camp='';                      Cols=$an; Amplades=$Script:SgAmpladesAnnex;
                           DataCols=@('Data registre entrada', ('Data control inicial/verificaci' + [char]0x00F3), ('Data control peri' + [char]0x00F2 + 'dic'), 'Proper CP previst') }
        # Les mateixes columnes que ANNEX II (l'usuari, novembre 2026).
        [pscustomobject]@{ Nom=('LLIC' + [char]0x00C8 + 'NCIES PROVISIONALS'); Titol=('LLIC' + [char]0x00C8 + 'NCIES PROVISIONALS'); Tipus='llicprov'; Camp=''; Cols=$an; Amplades=$Script:SgAmpladesAnnex;
                           DataCols=@('Data registre entrada', ('Data control inicial/verificaci' + [char]0x00F3), ('Data control peri' + [char]0x00F2 + 'dic'), 'Proper CP previst') }
    )
}

# ----------------------------------------------------------------------------
# FUNCIONS PURES (testejables en headless)
# ----------------------------------------------------------------------------

# Nom de la pestanya amb la copia de la base de dades. Es alhora el nom real de
# la fulla i la clau amb que es tria a la finestra.
function _SgNomEstes { return ('Est' + [char]0x00E8 + 's') }

# TOTES les opcions exportables, en l'ordre en que surten al llibre. Es l'unica
# llista que hi ha: la finestra la fa servir per pintar les caselles i la
# construccio per saber que ha de muntar, o sigui que no es poden desincronitzar.
function _SgOpcionsExport {
    $out = New-Object System.Collections.ArrayList
    [void]$out.Add((_SgNomEstes))
    foreach ($d in @(_SgFullesDef)) { [void]$out.Add([string]$d.Nom) }
    return $out.ToArray()
}

# Cert si la seleccio inclou la copia de la base de dades.
function _SgSeleccioTeEstes($seleccio) {
    $n = _NormalitzaText (_SgNomEstes)
    foreach ($s in @($seleccio)) {
        if ((_NormalitzaText $s) -eq $n) { return $true }
    }
    return $false
}

# Les definicions de llistat que s'han triat, EN L'ORDRE de _SgFullesDef (no en
# l'ordre en que l'usuari les hagi marcat: el llibre sempre surt igual).
function _SgFullesTriades($seleccio) {
    $tri = @{}
    foreach ($s in @($seleccio)) {
        $k = _NormalitzaText $s
        if (-not [string]::IsNullOrWhiteSpace($k)) { $tri[$k] = $true }
    }
    $out = New-Object System.Collections.ArrayList
    foreach ($d in @(_SgFullesDef)) {
        if ($tri.ContainsKey((_NormalitzaText $d.Nom))) { [void]$out.Add($d) }
    }
    return $out.ToArray()
}

# Index (1-based) de la columna amb aquesta capcalera. La PRIMERA que hi
# coincideixi, com feia el MATCH de la plantilla: a la base de dades hi ha
# capceleres repetides ('Classificacio general annex' hi surt dues vegades) i la
# plantilla mostra sempre la primera. 0 si no hi es. $headers es 0-based.
function _SgColIndex($headers, [string]$nom) {
    $t = _NormalitzaText $nom
    $h = @($headers)
    for ($i = 0; $i -lt $h.Count; $i++) {
        if ((_NormalitzaText $h[$i]) -eq $t) { return ($i + 1) }
    }
    return 0
}

# Deixa les parelles de Camp Info en una llista PLANA de @{NomCol;ValorCol}.
#
# Per que cal: _FindCampInfoPairs (Informes.ps1) acaba amb 'return ,@($pairs)'.
# La coma hi es a posta (protegeix el cas d'UNA sola parella: sense ella el
# consumidor rebria el hashtable pelat i .Count li donaria el nombre de CLAUS),
# pero vol dir que s'ha de consumir SENSE @(): un @() al voltant hi torna a
# posar la capa i deixa un array d'UN element que conte l'array de parelles.
# Quan passava aixo, '$p.NomCol' dins del bucle feia enumeracio de membres i
# retornava un Object[], i '[int]$p.NomCol' petava amb
#   "No se puede convertir el valor System.Object[] ... al tipo System.Int32".
# Aixo es aplanar-ho una vegada al punt d'entrada, de manera que la logica
# funcioni amb les dues formes i el crash no es pugui repetir. Funcio PURA.
function _SgAplanaPairs($pairs) {
    $out = New-Object System.Collections.ArrayList
    if ($null -eq $pairs) { return $out.ToArray() }
    foreach ($p in @($pairs)) {
        if ($null -eq $p) { continue }
        if ($p -is [System.Collections.IDictionary]) { [void]$out.Add($p); continue }
        # No es un hashtable: es una col·leccio (la capa de mes). L'aplanem.
        if ($p -is [System.Collections.IEnumerable] -and $p -isnot [string]) {
            foreach ($q in $p) {
                if ($q -is [System.Collections.IDictionary]) { [void]$out.Add($q) }
            }
            continue
        }
        [void]$out.Add($p)
    }
    return $out.ToArray()
}

# Quina parella 'Camp Info N - Nom/Valor' d'aquesta fila val per al criteri.
# $pairs son les parelles de _FindCampInfoPairs (@{NomCol;ValorCol}, 1-based) i
# $fila es la fila de valors (0-based). Retorna @{NomCol;ValorCol} o $null.
# Es l'equivalent del MATCH(criteri, P:FZ, 0) de la plantilla.
function _SgCampInfoCoincident($pairs, $fila, [string]$camp) {
    if ($null -eq $pairs -or $null -eq $fila) { return $null }
    $t = _NormalitzaText $camp
    foreach ($p in @($pairs)) {
        $i = [int]$p.NomCol - 1
        if ($i -lt 0 -or $i -ge @($fila).Count) { continue }
        if ((_NormalitzaText $fila[$i]) -eq $t) { return $p }
    }
    return $null
}

# Criteri de la pestanya ANNEX II: classificacio 'II', i PROU. La plantilla de
# l'usuari demanava a mes la 'Descripcio lliure' amb contingut, i en quedaven
# fora una tercera part (a l'Excel del 17/11/2026, 49 de 71); l'usuari (novembre
# 2026): "que apareguin tots". Un APARCAMENT (apartat 12.46) no hi surt: no es
# annex II encara que el GIA el classifiqui aixi (l'usuari, desembre 2026: "els
# aparcaments no han de sortir a ANNEX II"). Hi ha dues columnes 'Classificacio general
# annex', identiques a les dades reals: ES MOSTRA la primera i el criteri mira
# totes dues (_SgFilesPerFulla).
function _SgAnnexCoincideix([string]$classificacio, [string]$apartat = '') {
    return ((_NormalitzaText $classificacio) -eq 'ii' -and -not (_EsAparcament $apartat))
}

# Criteri de LLICENCIES PROVISIONALS: al GIA no hi ha cap camp per a la
# llicencia provisional; l'administrativa posa "LLIC PROV" DAVANT del numero
# d'expedient (l'usuari, novembre 2026). S'accepta tambe "LLIC. PROV." i
# minuscules, i a qualsevol lloc del text. PURA.
function _SgLlicProvCoincideix([string]$expedient) {
    return ((_NormalitzaText $expedient) -match 'llic\.?\s*prov')
}

# Si una llicencia provisional porta control PERIODIC: els annexos II i III i
# les recreatives (Decret 112/2010: el mateix criteri que l'Excel errors,
# _ExEsD112). La resta, nomes el control inicial (l'usuari, novembre 2026:
# "control inicial sempre o control inicial + periodic en cas que sigui Annex
# III o Annex II", i a la guia: "O Recreatives"). Mai un APARCAMENT (_EsAparcament). PURA.
function _SgAmbControlPeriodic([string]$classificacio, [string]$apartat = '') {
    if (_EsAparcament $apartat) { return $false }
    $t = (_NormalitzaText $classificacio) -replace '^annex\s*', ''
    if ($t -eq 'ii' -or $t -eq 'iii') { return $true }
    return [bool](_ExEsD112 $classificacio $apartat)
}

# Una data de l'Excel (un numero OLE, "2026-06-29 00:00:00.0", "2026-06-29" o
# "29/06/2026"), o $null. PURA i sense dependre de l'idioma del Windows.
function _SgData($v) {
    if ($null -eq $v) { return $null }
    if ($v -is [double]) { try { return ([DateTime]::FromOADate($v)).Date } catch { return $null } }
    $s = ([string]$v).Trim()
    if ($s -eq '') { return $null }
    $s = $s -replace '\.\d+$', ''
    $dt = [datetime]::MinValue
    $ci = [System.Globalization.CultureInfo]::InvariantCulture
    foreach ($f in @('yyyy-MM-dd HH:mm:ss', 'yyyy-MM-dd', 'dd/MM/yyyy', 'd/M/yyyy')) {
        if ([datetime]::TryParseExact($s, $f, $ci, [System.Globalization.DateTimeStyles]::None, [ref]$dt)) { return $dt.Date }
    }
    return $null
}

# EL QUE ES MARCA A ANNEX II (l'usuari, novembre 2026), a partir dels valors de
# la fila tal com venen de l'Excel. $avui: el dia que es fa el fitxer. PURA.
# Torna @{ Proper; Inicial; Pendent } (booleans):
#   Proper  el 'Proper CP previst' ja ha passat (es anterior a $avui).
#   Inicial el control inicial s'ha fet fa mes de la 'Periodicitat CP' (anys) i
#           NO hi ha cap control periodic despres: el GIA calcula el proper a
#           partir de l'ULTIM control, o sigui que si n'hi ha un de periodic,
#           l'inicial ja no diu res. Sense periodicitat, no es marca: res de
#           posar 6 anys a ma.
#   Pendent sense control inicial i amb la 'Data registre entrada' de fa mes de
#           dos anys: a la cel.la del control inicial hi va "PENDENT".
# COM A MOLT UNA cel.la en vermell per fila (l'usuari, desembre 2026: amb el
# 'Proper CP previst' caducat, la data del control inicial tambe sortia en
# vermell "quan no cal"). Mana el PENDENT (no hi ha hagut mai control), despres
# el proper caducat, i nomes si no hi ha cap dels dos, l'inicial.
function _SgMarquesAnnex($inicial, $periodic, $periodicitat, $proper, $registre, [datetime]$avui) {
    $avui = $avui.Date
    $out = @{ Proper = $false; Inicial = $false; Pendent = $false }
    $dProper = _SgData $proper
    if ($null -ne $dProper -and $dProper -lt $avui) { $out.Proper = $true }
    $dIni = _SgData $inicial
    $dPer = _SgData $periodic
    $anys = 0
    $t = ([string]$periodicitat) -replace '[^\d]', ''
    if ($t -ne '') { $anys = [int]$t }
    if ($null -ne $dIni -and $anys -gt 0 -and ($null -eq $dPer -or $dPer -le $dIni) -and $dIni.AddYears($anys) -lt $avui) { $out.Inicial = $true }
    $dReg = _SgData $registre
    if ($null -eq $dIni -and $null -ne $dReg -and $dReg.AddYears(2) -lt $avui) { $out.Pendent = $true }
    if ($out.Pendent) { $out.Proper = $false; $out.Inicial = $false }
    elseif ($out.Proper) { $out.Inicial = $false }
    return $out
}

# L'APARTAT amb PUNT (l'usuari, desembre 2026: sortia "12,46", l'Excel el feia numero).
# La columna va com a TEXT (_SgColsText -> NumberFormat '@') i el valor, amb punt. PURES.
$Script:SgColApartat = 'Classificaci' + [char]0x00F3 + ' general Apartat'
function _SgApartatAmbPunt($v) { return (([string]$v) -replace ',', '.') }
function _SgColsText($def) {
    $c = @($def.Cols); return @(for ($k = 0; $k -lt $c.Count; $k++) { if ([string]$c[$k] -eq $Script:SgColApartat) { $k + 2 } })
}

# El text que va a la cel.la del control inicial quan falta i toca (Pendent).
$Script:SgTextPendent = 'PENDENT'

# Titol de la fila 1: "ACTIVITAT PRECINTADA? 30/07/2026".
function _SgTitolFulla($def, [datetime]$data) {
    return ([string]$def.Titol + ' ' + $data.ToString('dd/MM/yyyy'))
}

# Nom del fitxer de sortida (sense carpeta).
function _SgNomFitxer([datetime]$data, [string]$ext = 'xlsx') {
    # Data al principi i amb guio baix, com la resta de fitxers del programa
    # (novembre 2026; abans "2026-07-30 Seguiment GIA.xlsx").
    return ($data.ToString('yyyy-MM-dd') + '_SeguimentGIA.' + $ext)
}

# EL COS DE L'EINA, i es PUR: a partir de la taula ja llegida de l'Excel, en
# treu les files d'una pestanya.
#   $headers  capceleres (0-based)
#   $files    llista de files de valors (0-based cadascuna)
#   $pairs    parelles Camp Info (_FindCampInfoPairs)
# Retorna una llista d'arrays: [numero, ...columnes de $def.Cols...].
# Les files surten en l'ORDRE de la base de dades, com a la plantilla.
#   $marques  (opcional) llista on s'hi afegeixen les cel.les que s'han de pintar
#             en vermell i negreta: @{ Fila (1 = la primera de dades); Col
#             (1 = la 'N') }. Nomes a ANNEX II i LLICENCIES PROVISIONALS
#             (_SgMarquesAnnex).
#   $avui     el dia que es fa el fitxer (per a les marques).
function _SgFilesPerFulla($def, $headers, $files, $pairs, $marques = $null, [datetime]$avui = (Get-Date)) {
    $out = New-Object System.Collections.ArrayList
    if ($null -eq $files) { return $out.ToArray() }
    # Punt d'entrada de les parelles: les aplanem aqui i prou (vegeu
    # _SgAplanaPairs). Aixi tant se val com les hagi consumit qui ens crida.
    $pairs = _SgAplanaPairs $pairs

    # Index de cada columna de sortida, resolt UNA vegada (no per fila).
    $idx = @()
    foreach ($c in @($def.Cols)) { $idx += (_SgColIndex $headers $c) }
    $iGia = _SgColIndex $headers 'ID Activitat'
    $esData = @{}
    foreach ($d in @($def.DataCols)) { $esData[(_NormalitzaText $d)] = $true }

    # ANNEX II: la classificacio del CRITERI (n'hi ha dues, amb el mateix nom).
    # LLICENCIES PROVISIONALS te les mateixes columnes i les mateixes marques.
    $iClass = @()
    $ambControls = ($def.Tipus -eq 'annex' -or $def.Tipus -eq 'llicprov')
    $iExp = _SgColIndex $headers ('N' + [char]0x00FA + 'm. expedient')
    if ($ambControls) {
        $nomClass = _NormalitzaText ('Classificaci' + [char]0x00F3 + ' general annex')
        $h = @($headers)
        $iClass = @(for ($i = 0; $i -lt $h.Count; $i++) { if ((_NormalitzaText $h[$i]) -eq $nomClass) { $i + 1 } })
        # Les columnes de les marques (la periodicitat no es mostra, pero cal).
        $nomIni = 'Data control inicial/verificaci' + [char]0x00F3
        $nomPer = 'Data control peri' + [char]0x00F2 + 'dic'
        $iIni = _SgColIndex $headers $nomIni
        $iPer = _SgColIndex $headers $nomPer
        $iPeriodicitat = _SgColIndex $headers 'Periodicitat CP'
        $iApart = _SgColIndex $headers ('Classificaci' + [char]0x00F3 + ' general Apartat')
        $iProper = _SgColIndex $headers 'Proper CP previst'
        $iReg = _SgColIndex $headers 'Data registre entrada'
        $colsN = @(@($def.Cols) | ForEach-Object { _NormalitzaText $_ })
        $oIni = [array]::IndexOf($colsN, (_NormalitzaText $nomIni))
        $oProper = [array]::IndexOf($colsN, (_NormalitzaText 'Proper CP previst'))
        $oPer = [array]::IndexOf($colsN, (_NormalitzaText $nomPer))
    }

    $cel = {
        param($fila, $i)
        if ($i -le 0 -or $i -gt @($fila).Count) { return '' }
        $v = $fila[$i - 1]
        if ($null -eq $v) { return '' }
        return ([string]$v).Trim()
    }

    $n = 0
    foreach ($fila in @($files)) {
        if ((& $cel $fila $iGia) -eq '') { continue }   # fila sense activitat

        # Diuen el mateix; si mai no, val la que digui II (no "la segona").
        $classCrit = ''
        foreach ($ic in $iClass) {
            $vc = & $cel $fila $ic
            if ((_NormalitzaText $vc) -eq 'ii') { $classCrit = $vc; break }
            if ($classCrit -eq '') { $classCrit = $vc }
        }
        $ciPair = $null
        if ($def.Tipus -eq 'annex') {
            if (-not (_SgAnnexCoincideix $classCrit (& $cel $fila $iApart))) { continue }
        } elseif ($def.Tipus -eq 'llicprov') {
            if (-not (_SgLlicProvCoincideix (& $cel $fila $iExp))) { continue }
        } else {
            $ciPair = _SgCampInfoCoincident $pairs $fila $def.Camp
            if ($null -eq $ciPair) { continue }
        }

        $n++
        $rec = New-Object System.Collections.ArrayList
        [void]$rec.Add($n)
        for ($k = 0; $k -lt @($def.Cols).Count; $k++) {
            $nomCol = [string]@($def.Cols)[$k]
            # Les dues ultimes columnes d'una pestanya de Camp Info NO son
            # columnes fixes: son la parella que ha coincidit en AQUESTA fila.
            if ($null -ne $ciPair -and $nomCol -eq 'Camp Info 1 - Nom')   { [void]$rec.Add((& $cel $fila $ciPair.NomCol));   continue }
            if ($null -ne $ciPair -and $nomCol -eq 'Camp Info 1 - Valor') { [void]$rec.Add((& $cel $fila $ciPair.ValorCol)); continue }
            $v = & $cel $fila $idx[$k]
            if ($esData.ContainsKey((_NormalitzaText $nomCol))) { $v = _FormatDateOnly $v }
            if ($nomCol -eq $Script:SgColApartat) { $v = _SgApartatAmbPunt $v }
            [void]$rec.Add($v)
        }
        if ($ambControls) {
            $vPer = & $cel $fila $iPer; $vPeriodicitat = & $cel $fila $iPeriodicitat; $vProper = & $cel $fila $iProper
            # Llicencia provisional que no es annex II, III ni recreativa, o un
            # APARCAMENT: nomes control inicial. El periodic i el proper no hi
            # pinten res (ni es marquen). A ANNEX II els aparcaments ni hi surten.
            if ($def.Tipus -eq 'llicprov' -and -not (_SgAmbControlPeriodic $classCrit (& $cel $fila $iApart))) {
                $vPer = ''; $vPeriodicitat = ''; $vProper = ''
                if ($oPer -ge 0) { $rec[$oPer + 1] = '' }
                if ($oProper -ge 0) { $rec[$oProper + 1] = '' }
            }
            $mk = _SgMarquesAnnex (& $cel $fila $iIni) $vPer $vPeriodicitat $vProper (& $cel $fila $iReg) $avui
            # +1: la 'N' es la columna 0 de $rec (i la 1 de l'Excel).
            if ($mk.Pendent -and $oIni -ge 0) { $rec[$oIni + 1] = $Script:SgTextPendent }
            if ($null -ne $marques) {
                if ($mk.Proper -and $oProper -ge 0) { [void]$marques.Add(@{ Fila = $n; Col = $oProper + 2 }) }
                if (($mk.Inicial -or $mk.Pendent) -and $oIni -ge 0) { [void]$marques.Add(@{ Fila = $n; Col = $oIni + 2 }) }
            }
        }
        [void]$out.Add($rec.ToArray())
    }
    # Array PLA (no ,$ArrayList): aixi @() l'enumera fila a fila.
    return $out.ToArray()
}

# ----------------------------------------------------------------------------
# CONSTRUCCIO DEL LLIBRE (Excel COM)
# ----------------------------------------------------------------------------
# Constants d'Excel (per no dependre de les enumeracions amb nom).
$Script:SgXl = @{
    A3            = 8      # xlPaperA3
    Landscape     = 2      # xlLandscape
    Thin          = 2      # xlThin
    ContinuousLn  = 1      # xlContinuous
    OpenXMLBook   = 51     # xlOpenXMLWorkbook (.xlsx)
    TypePDF       = 0      # xlTypePDF
    EdgeLeft      = 7; EdgeTop = 8; EdgeBottom = 9; EdgeRight = 10
    InsideVert    = 11; InsideHoriz = 12
}

# COLORS, tal com son a la plantilla de l'usuari (trets del styles.xml).
# L'Excel els vol com a R + G*256 + B*65536 (BGR), no com un #RRGGBB.
#   Capcalera: lletra BLANCA sobre BLAU MARI. Al fitxer son colors indexats de
#   la paleta antiga: 'indexed 9' = FFFFFF i 'indexed 18' = 000080. (Aqui hi
#   havia un #D9E1F2 inventat per mi, que no s'assemblava a l'original.)
#   Files de dades: ratllat de zebra amb el 'theme 2' del tema del fitxer, que
#   val E8E8E8; la 1a fila de dades va ombrejada i despres una si una no.
$Script:SgColors = @{
    CapcaleraFons  = 8388608    # 000080 blau mari
    CapcaleraText  = 16777215   # FFFFFF blanc
    FilaAlterna    = 15263976   # E8E8E8 gris clar
}

# Text d'un error: el missatge, EN QUIN PAS estavem i la LINIA exacta del codi.
#
# Aquesta eina nomes es pot provar amb l'Excel de debo (fora de Windows no hi ha
# COM), o sigui que quan peta ha de dir tot el que sap. Amb el missatge pelat
# ("Unable to cast object of type X to type Y") toca endevinar quina de les
# vint crides a l'Excel ha estat, i cada intent costa una volta sencera.
function _SgTextError($err, [string]$pas) {
    $parts = New-Object System.Collections.ArrayList
    $msg = ''
    try { $msg = [string]$err.Exception.Message } catch { }
    if ([string]::IsNullOrWhiteSpace($msg)) { $msg = [string]$err }
    [void]$parts.Add($msg)
    if (-not [string]::IsNullOrWhiteSpace($pas)) { [void]$parts.Add(('Estava ' + $pas + '.')) }
    try {
        $inv = $err.InvocationInfo
        if ($null -ne $inv) {
            [void]$parts.Add(('SeguimentGia.ps1, linia ' + [string]$inv.ScriptLineNumber + ':' + "`n" + ([string]$inv.Line).Trim()))
        }
    } catch { }
    return ($parts -join "`n`n")
}

# Valor tal com s'ha d'escriure a una cel·la: SEMPRE una cadena.
#
# A l'Excel de l'usuari, escriure a Value2 qualsevol cosa que NO sigui una cadena
# peta. Ho hem vist dues vegades seguides, i la segona ho va deixar clar:
#   - $rang.Value2 = $matriu   -> "Unable to cast object of type
#     'System.Object[,]' to type 'System.String'"
#   - $cel.Value2  = 1         -> "Unable to cast object of type 'System.Int32'
#     to type 'System.String'"
# ...mentre que el titol i les capceleres (cadenes) sempre s'han escrit be. O
# sigui que l'adaptador COM d'aquest PowerShell resol el 'put' de Value2 com si
# demanes una cadena, i tot el que no ho es, peta.
#
# No es cap perdua: de tota la taula, l'UNIC valor que no era text ja era la
# columna 'N' (el numero de fila); tota la resta passa per $cel, que ja retorna
# cadenes. I l'Excel interpreta el text en assignar-lo igual que si l'escrivissis
# a ma, o sigui que "1" segueix sent el numero 1 i les dates, dates.
# Funcio PURA.
function _SgValorCella($v) {
    if ($null -eq $v) { return '' }
    return [string]$v
}

# Escriu una matriu [files x columnes] a la fulla, a partir de $filaInici i de la
# columna 1. Retorna com ho ha aconseguit ('bloc', 'bloc-invoke' o 'cel·la').
#
# Es proven tres maneres perque la primera es la rapida i les altres dues son el
# respatller (vegeu _SgValorCella per al perque). Si totes tres fallen, es llanca
# un error que diu que ha passat a cada una: aquesta eina nomes es pot provar amb
# l'Excel de debo, i un error mut costa una volta sencera amb l'usuari.
#
# El cami cel·la a cel·la aqui es pot permetre: aquests llistats son de desenes
# de files (26/24/48/8/51), no de milers. El "per matriu es de minuts a segons"
# valia per a la LECTURA de la base sencera (1.312 x 152), no per a aixo.
function _SgEscriuMatriu($sh, [int]$filaInici, $matriu) {
    $nf = $matriu.GetLength(0)
    $nc = $matriu.GetLength(1)
    $errors = New-Object System.Collections.ArrayList

    try {
        $dest = $sh.Range($sh.Cells.Item($filaInici, 1), $sh.Cells.Item($filaInici + $nf - 1, $nc))
        $dest.Value2 = $matriu
        return 'bloc'
    } catch { [void]$errors.Add('bloc: ' + $_.Exception.Message) }

    # El @(,$matriu) no es decoratiu: la llista d'arguments ha de portar la
    # matriu com un UNIC element; sense la coma, l'array es desenrotllaria.
    try {
        $dest = $sh.Range($sh.Cells.Item($filaInici, 1), $sh.Cells.Item($filaInici + $nf - 1, $nc))
        [void]$dest.GetType().InvokeMember('Value2',
            [System.Reflection.BindingFlags]::SetProperty, $null, $dest, @(, $matriu))
        return 'bloc-invoke'
    } catch { [void]$errors.Add('bloc-invoke: ' + $_.Exception.Message) }

    try {
        for ($i = 0; $i -lt $nf; $i++) {
            for ($j = 0; $j -lt $nc; $j++) {
                $sh.Cells.Item($filaInici + $i, $j + 1).Value2 = (_SgValorCella $matriu[$i, $j])
            }
        }
        return ('cel' + [char]0x00B7 + 'la')
    } catch { [void]$errors.Add('cel-la: ' + $_.Exception.Message) }

    throw ("No s'han pogut escriure les dades a la fulla de cap de les tres maneres:" + "`n" + ($errors -join "`n"))
}

# Deixa una pestanya de llistat amb el format i la configuracio d'impressio de
# la plantilla. Tot el que es veu (colors, amplades, marges, peu de pagina) surt
# d'aqui: si algun dia canvia, es canvia en un sol lloc.
function _SgFormatarFulla($sh, $def, [int]$nFiles, $excel) {
    $nCols = @($def.Cols).Count + 1
    $ampl  = @($def.Amplades)

    # --- Fila 1: titol en Arial 14 negreta VERMELLA ---
    $sh.Rows.Item(1).RowHeight = 18
    $t = $sh.Cells.Item(1, 1)
    $t.Font.Name = 'Arial'; $t.Font.Size = 14; $t.Font.Bold = $true
    $t.Font.Color = 255                                  # vermell (BGR)
    $t.VerticalAlignment = -4108                         # xlCenter

    # --- Fila 2: capceleres, amb els colors de la plantilla ---
    #     Lletra BLANCA sobre BLAU MARI, i el text AJUSTAT perque no es talli (la
    #     fila creix tota sola mes avall, quan les columnes ja tenen l'amplada
    #     definitiva). A la plantilla, la columna 'N' NO porta fons.
    $hdr = $sh.Range($sh.Cells.Item(2, 1), $sh.Cells.Item(2, $nCols))
    $hdr.Font.Name = 'Arial'; $hdr.Font.Size = 10; $hdr.Font.Bold = $true
    $hdr.HorizontalAlignment = -4108                      # xlCenter
    $hdr.VerticalAlignment = -4108
    $hdr.WrapText = $true
    if ($nCols -ge 2) {
        $hdrFons = $sh.Range($sh.Cells.Item(2, 2), $sh.Cells.Item(2, $nCols))
        $hdrFons.Interior.Color = $Script:SgColors.CapcaleraFons
        $hdrFons.Font.Color = $Script:SgColors.CapcaleraText
    }

    # --- Dades: vores fines i text ajustat a les columnes llargues ---
    $ultima = if ($nFiles -gt 0) { 2 + $nFiles } else { 2 }
    $tot = $sh.Range($sh.Cells.Item(2, 1), $sh.Cells.Item($ultima, $nCols))
    foreach ($e in @($Script:SgXl.EdgeLeft, $Script:SgXl.EdgeTop, $Script:SgXl.EdgeBottom,
                     $Script:SgXl.EdgeRight, $Script:SgXl.InsideVert, $Script:SgXl.InsideHoriz)) {
        try {
            $b = $tot.Borders.Item($e)
            $b.LineStyle = $Script:SgXl.ContinuousLn
            $b.Weight = $Script:SgXl.Thin
        } catch { }
    }

    # --- Amplades EXACTES de la plantilla (0 = deixar la de defecte) ---
    for ($c = 1; $c -le $nCols; $c++) {
        if ($c -gt $ampl.Count) { continue }
        $w = [double]$ampl[$c - 1]
        if ($w -le 0) { continue }
        $sh.Columns.Item($c).ColumnWidth = $w
    }

    # --- Text AJUSTAT a les columnes de text llarg (el que ha demanat l'usuari):
    #     'Camp Info 1 - Valor' i, a ANNEX II, 'Descripcio lliure'. Sempre son
    #     l'ultima columna de la pestanya.
    if ($nFiles -gt 0) {
        $colWrap = $nCols
        $rng = $sh.Range($sh.Cells.Item(3, $colWrap), $sh.Cells.Item($ultima, $colWrap))
        $rng.WrapText = $true
        $rng.VerticalAlignment = -4160                    # xlTop
        # Autoajust d'alcada: amb wrap, si no, el text queda tallat.
        try { $sh.Rows("3:$ultima").AutoFit() | Out-Null } catch { }
    }

    # --- Alcada de la CAPCALERA: ha d'anar DESPRES de les amplades, si no
    #     l'AutoFit calcularia l'alcada amb l'amplada que no toca i el text es
    #     tallaria igualment (que es el que passava).
    try { $sh.Rows.Item(2).AutoFit() | Out-Null } catch { }

    # --- Ratllat de zebra de les dades, com a la plantilla: la 1a fila de dades
    #     ombrejada i despres una si una no.
    if ($nFiles -gt 0) {
        for ($r = 3; $r -le $ultima; $r += 2) {
            try { $sh.Range($sh.Cells.Item($r, 1), $sh.Cells.Item($r, $nCols)).Interior.Color = $Script:SgColors.FilaAlterna } catch { }
        }
    }

    # --- Panells fixats a A3 (les dues primeres files sempre visibles) ---
    try {
        $sh.Activate()
        $sh.Range('A3').Select() | Out-Null
        $excel.ActiveWindow.FreezePanes = $true
    } catch { }

    # --- Autofiltre a la fila 2, sobre les columnes de dades (no la 'N') ---
    if ($nFiles -gt 0) {
        try { $sh.Range($sh.Cells.Item(2, 2), $sh.Cells.Item($ultima, $nCols)).AutoFilter() | Out-Null } catch { }
    }

    # --- IMPRESSIO: exactament el que te la plantilla ---
    #     horitzontal, A3, ajustat a 1 pagina d'AMPLE (i tantes d'alt com
    #     calgui), marges de 0,5 cm, files 1:2 repetides i peu amb el nom de la
    #     pestanya a l'esquerra i "Pagina N" a la dreta.
    try {
        $ps = $sh.PageSetup
        $ps.Orientation      = $Script:SgXl.Landscape
        $ps.PaperSize        = $Script:SgXl.A3
        $ps.Zoom             = $false
        $ps.FitToPagesWide   = 1
        $ps.FitToPagesTall   = $false
        $cm = { param($v) $excel.CentimetersToPoints($v) }
        $ps.LeftMargin   = & $cm 0.5
        $ps.RightMargin  = & $cm 0.5
        $ps.TopMargin    = & $cm 0.5
        $ps.BottomMargin = & $cm 0.5
        $ps.HeaderMargin = & $cm 0.8
        $ps.FooterMargin = & $cm 0.8
        $ps.PrintTitleRows = '$1:$2'
        $ps.CenterFooter = ''
        $ps.LeftFooter   = '&A'

        # --- PEU: la pagina DINS D'AQUESTA pestanya, no dins del PDF sencer ---
        # Per defecte l'Excel numera de correguda per tot el traball d'impressio:
        # si ANNEX II comenca a la pagina 540, el peu hi diria 540. Amb
        # FirstPageNumber = 1 cada pestanya torna a comencar per 1.
        $ps.FirstPageNumber = 1
        # I el TOTAL tampoc no pot ser '&N': en una exportacio de diverses
        # pestanyes, &N es el total del PDF sencer. El total d'aquesta pestanya
        # el sabem nosaltres amb Pages.Count, i s'ha de llegir AQUI, al final,
        # quan la paginacio ja esta decidida (orientacio, paper i ajust a
        # l'ample); si es llegis abans, el numero seria d'una altra pagina.
        $ps.RightFooter = ('P' + [char]0x00E0 + 'gina &P')
        try {
            $nPag = [int]$sh.PageSetup.Pages.Count
            if ($nPag -gt 0) { $ps.RightFooter = ('P' + [char]0x00E0 + 'gina &P de ' + $nPag) }
        } catch { }
    } catch { }
}

# Construeix el llibre amb les pestanyes TRIADES i el retorna (obert, sense
# desar). $seleccio son noms de _SgOpcionsExport; buit vol dir totes.
# Retorna @{ Ok; Error; Workbook; Excel; Resum } — $Resum = files per pestanya.
function _SgConstruirLlibre($seleccio) {
    if ($null -eq $seleccio -or @($seleccio).Count -eq 0) { $seleccio = @(_SgOpcionsExport) }
    $volEstes = _SgSeleccioTeEstes $seleccio
    $defs = @(_SgFullesTriades $seleccio)
    if (-not $volEstes -and $defs.Count -eq 0) {
        return @{ Ok=$false; Error="No s'ha triat cap pestanya per exportar." }
    }

    $latest = Find-LatestActivitatsExcel
    if ($null -eq $latest) { return @{ Ok=$false; Error="No s'ha trobat cap Excel d'activitats." } }

    $excel = $null
    try { $excel = New-Object -ComObject Excel.Application } catch { $excel = $null }
    if ($null -eq $excel) { return @{ Ok=$false; Error="No s'ha pogut iniciar Microsoft Excel." } }
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false

    # On som, per si peta: aquesta eina nomes es pot provar amb l'Excel de debo,
    # o sigui que quan falla ha de dir EXACTAMENT en quin punt i a quina pestanya.
    # Sense aixo, un error de COM nomes dona el missatge pelat i toca endevinar.
    $pas = "obrint l'Excel d'activitats"
    $wbOrig = $null
    try {
        $wbOrig = $excel.Workbooks.Open($latest.File.FullName, 0, $true)   # ReadOnly
        $pas = ("localitzant la fulla 'Est" + [char]0x00E8 + "s'")
        # NO passa per Read-FullaEstesa i es a posta: aquesta eina no nomes
        # LLEGEIX, tambe COPIA la fulla dins d'un llibre NOU amb la MATEIXA
        # instancia d'Excel, i despres l'exporta a PDF. Read-FullaEstesa tanca
        # l'Excel en sortir del cos, o sigui que aqui no hi cap. El que si que
        # comparteix es com es troba la fulla.
        $found = _TrobaFullaEstesa $wbOrig
        $shOrig = $found.Sheet
        if ($null -eq $shOrig) {
            return @{ Ok=$false; Error=("No s'ha trobat la fulla 'Est" + [char]0x00E8 + "s' a l'Excel d'activitats. Fulles disponibles: " + (@($found.Noms) -join ', ')) }
        }

        # 1) Llegim la taula sencera d'una sola vegada (molt mes rapid que anar
        #    cel·la a cel·la per COM). Nomes cal si s'ha triat algun LLISTAT: si
        #    l'usuari nomes vol la copia de la base, no te sentit llegir-la tota.
        $headers = @(); $pairs = @(); $files = New-Object System.Collections.ArrayList
        if ($defs.Count -gt 0) {
            $pas = "llegint les dades de l'Excel"
            $data = $shOrig.UsedRange.Value2
            if ($null -eq $data) { return @{ Ok=$false; Error="La fulla d'activitats es buida." } }
            $nRows = $data.GetLength(0); $nCols = $data.GetLength(1)
            for ($c = 1; $c -le $nCols; $c++) { $headers += [string]$data[1, $c] }
            # SENSE @(): _FindCampInfoPairs ja protegeix el seu retorn amb una coma
            # i un @() al voltant hi tornaria a posar la capa (vegeu _SgAplanaPairs).
            $pairs = _FindCampInfoPairs $headers
            Assert-ColumnesExcel @{ 'ID Activitat' = (_SgColIndex $headers 'ID Activitat') }
            for ($r = 2; $r -le $nRows; $r++) {
                $fila = New-Object object[] $nCols
                for ($c = 1; $c -le $nCols; $c++) { $fila[$c - 1] = $data[$r, $c] }
                [void]$files.Add($fila)
            }
        }

        # 2) Llibre nou. El full buit que hi ve de fabrica fa de PLACEHOLDER: un
        #    llibre no pot quedar-se sense cap fulla, o sigui que no s'esborra
        #    fins al final, quan ja hi ha les pestanyes de debo.
        $pas = 'creant el llibre nou'
        $wb = $excel.Workbooks.Add()
        while ($wb.Sheets.Count -gt 1) { $wb.Sheets.Item($wb.Sheets.Count).Delete() }
        if ($volEstes) {
            $pas = ("copiant la fulla 'Est" + [char]0x00E8 + "s' al llibre nou")
            $shOrig.Copy($wb.Sheets.Item(1))          # la posa ABANS del full buit
            $wb.Sheets.Item(1).Name = (_SgNomEstes)
            $wb.Sheets.Item($wb.Sheets.Count).Delete()   # fora el full buit que sobra
        }

        # 3) Les pestanyes de llistat que s'hagin triat
        $ara = Get-Date
        $resum = [ordered]@{}
        $avisos = New-Object System.Collections.ArrayList
        foreach ($def in $defs) {
            # Sheets.Add(Before, After, ...): per saltar-se 'Before' cal passar
            # Missing.Value, NO $null (amb $null el COM es pensa que li donem un
            # 'Before' buit i afegeix la pestanya al principi).
            $pas = ("creant la pestanya '" + [string]$def.Nom + "'")
            $sh = $wb.Sheets.Add([System.Reflection.Missing]::Value, $wb.Sheets.Item($wb.Sheets.Count))
            $sh.Name = [string]$def.Nom

            $pas = ("triant les activitats de '" + [string]$def.Nom + "'")
            $marques = New-Object System.Collections.ArrayList
            $rows = @(_SgFilesPerFulla $def $headers $files $pairs $marques $ara)
            $resum[[string]$def.Nom] = $rows.Count

            $pas = ("escrivint el titol i les capceleres de '" + [string]$def.Nom + "'")
            $sh.Cells.Item(1, 1).Value2 = (_SgTitolFulla $def $ara)
            $cols = @('N') + @($def.Cols)
            for ($c = 0; $c -lt $cols.Count; $c++) { $sh.Cells.Item(2, $c + 1).Value2 = [string]$cols[$c] }

            if ($rows.Count -gt 0) {
                $pas = ("muntant la matriu de '" + [string]$def.Nom + "' (" + $rows.Count + " files x " + $cols.Count + " columnes)")
                $m = New-Object 'object[,]' $rows.Count, $cols.Count
                for ($i = 0; $i -lt $rows.Count; $i++) {
                    $f = @($rows[$i])
                    for ($j = 0; $j -lt $cols.Count; $j++) { $m[$i, $j] = if ($j -lt $f.Count) { $f[$j] } else { '' } }
                }
                # Les dades comencen a la fila 3 (1 = titol, 2 = capceleres).
                $pas = ("bolcant les dades a '" + [string]$def.Nom + "'")
                foreach ($ct in @(_SgColsText $def)) { $sh.Range($sh.Cells.Item(3, $ct), $sh.Cells.Item(2 + $rows.Count, $ct)).NumberFormat = '@' }
                [void](_SgEscriuMatriu $sh 3 $m)
            }
            # El format es NOMES aparenca: si peta, val mes tenir el fitxer amb
            # les dades i un avis que no pas quedar-se sense res. (Mateixa lliço
            # que als reintents de la signatura: el try/catch va DINS del bucle,
            # perque una pestanya no s'endugui les altres.)
            $pas = ("donant format a '" + [string]$def.Nom + "'")
            try {
                _SgFormatarFulla $sh $def $rows.Count $excel
            } catch {
                [void]$avisos.Add((_SgTextError $_ $pas))
            }
            # Les dates fora de termini i els PENDENT, en vermell i negreta
            # (ANNEX II i LLICENCIES PROVISIONALS). Despres del format, que posa la lletra de tota la taula.
            if ($marques.Count -gt 0) {
                $pas = ("marcant en vermell les dates de '" + [string]$def.Nom + "'")
                try {
                    foreach ($mq in @($marques)) {
                        $cm = $sh.Cells.Item(2 + [int]$mq.Fila, [int]$mq.Col)
                        $cm.Font.Color = 255                  # vermell (BGR)
                        $cm.Font.Bold = $true
                    }
                } catch {
                    [void]$avisos.Add((_SgTextError $_ $pas))
                }
            }
        }

        # Si no s'ha triat la copia de la base, el full buit encara hi es: fora.
        if (-not $volEstes -and $wb.Sheets.Count -gt $defs.Count) {
            $pas = 'traient el full buit que sobra'
            $wb.Sheets.Item(1).Delete()
        }

        $wb.Sheets.Item(1).Activate()
        return @{ Ok=$true; Workbook=$wb; Excel=$excel; Resum=$resum; Origen=$latest.File.Name; Avisos=$avisos.ToArray() }
    } catch {
        try { if ($null -ne $wbOrig) { $wbOrig.Close($false) } } catch { }
        $wbOrig = $null
        if ($null -ne $excel) { [void](Close-AppOffice $excel 'Excel') }
        $excel = $null
        return @{ Ok=$false; Error=(_SgTextError $_ $pas) }
    } finally {
        try { if ($null -ne $wbOrig) { $wbOrig.Close($false) } } catch { }
        try { if ($null -ne $excel) { $excel.ScreenUpdating = $true } } catch { }
    }
}

# Carpeta de sortida de l'eina: local\seguiment-gia\ (fora del repositori).
function _SgCarpetaSortida {
    $d = Get-LocalSubdir $RepoRoot 'Seguiment'
    if (-not (Test-Path -LiteralPath $d)) { New-Item -ItemType Directory -Path $d -Force | Out-Null }
    return [string]$d
}

# Tanca l'Excel que hem obert, passi el que passi.
function _SgTancar($excel, $wb) {
    try { if ($null -ne $wb) { $wb.Close($false) } } catch { }
    $wb = $null
    if ($null -ne $excel) { [void](Close-AppOffice $excel 'Excel') }
}

# Genera i DESA el fitxer, SENSE CAP FINESTRA (la fan servir el boto i el mode
# automatic, SeguimentGiaAutomatic.ps1). $mode = 'excel' o 'pdf'; $seleccio,
# les pestanyes triades. Torna @{ Ok; Path; Error; Resum; Origen; Avisos }.
function _SgGeneraFitxer([string]$mode, $seleccio) {
    $r = _SgConstruirLlibre $seleccio
    if (-not $r.Ok) { return @{ Ok = $false; Error = [string]$r.Error } }
    $wb = $r.Workbook; $excel = $r.Excel
    $ara = Get-Date
    $dir = _SgCarpetaSortida
    $ext = if ($mode -eq 'pdf') { 'pdf' } else { 'xlsx' }
    # [string] a posta: _GetUniqueOutputPath torna la sortida de Join-Path, que
    # es un cmdlet i arriba embolcallada en un PSObject. Al COM li pot fer nosa.
    [string]$path = _GetUniqueOutputPath $dir (_SgNomFitxer $ara $ext)
    try {
        if ($mode -eq 'pdf') {
            # El llibre ja conte NOMES el que s'ha triat, o sigui que s'exporta
            # sencer. ExportAsFixedFormat es del WORKBOOK i respecta el PageSetup
            # de cada pestanya. Compte: $excel.ActiveWindow.SelectedSheets.ExportAsFixedFormat
            # NO existeix (SelectedSheets es una col·leccio 'Sheets'; el metode
            # nomes el tenen Workbook, Worksheet, Chart i Range) — l'Excel deia
            # "[System.__ComObject] no contiene ningun metodo llamado
            # 'ExportAsFixedFormat'".
            $wb.ExportAsFixedFormat($Script:SgXl.TypePDF, $path)
        } else {
            $wb.SaveAs($path, $Script:SgXl.OpenXMLBook)
        }
    } catch {
        $detall = _SgTextError $_ ("desant el fitxer en " + $ext)
        _SgTancar $excel $wb
        return @{ Ok = $false; Error = ("No s'ha pogut desar el fitxer:`n`n" + $detall) }
    }
    _SgTancar $excel $wb
    if ($mode -eq 'pdf') { [void](_SgAutoDesaEstat @{ ultim_pdf = $path; ultim_resum = (_SgResumAText $r.Resum); ultim_origen = [string]$r.Origen }) }
    return @{ Ok = $true; Path = $path; Error = ''; Resum = $r.Resum; Origen = $r.Origen; Avisos = @($r.Avisos) }
}

# El que diu el resum: activitats per pestanya. PURA.
function _SgResumText($resum) {
    if ($null -eq $resum) { return '' }
    return ((@($resum.Keys) | ForEach-Object { "  $_ : $($resum[$_])" }) -join "`n")
}

# El boto: genera, i ho diu. Retorna la ruta o '' si ha fallat.
function _SgExportar([string]$mode, $seleccio) {
    $g = _SgGeneraFitxer $mode $seleccio
    if (-not $g.Ok) {
        [System.Windows.Forms.MessageBox]::Show("No s'ha pogut generar el seguiment:`n$($g.Error)", 'Seguiment', 'OK', 'Error') | Out-Null
        return ''
    }
    $path = [string]$g.Path
    $msg = "Seguiment generat:`n$path`n`nActivitats per pestanya:`n$(_SgResumText $g.Resum)`n`nBase de dades: $($g.Origen)"
    # Si alguna pestanya s'ha quedat sense format, es diu (les dades hi son).
    $avisos = @($g.Avisos)
    if ($avisos.Count -gt 0) {
        $msg += "`n`nAVIS: hi ha " + $avisos.Count + " pestanya(es) sense format. Les dades hi son igualment.`n" + ($avisos -join "`n")
    }
    $msg += "`n`nVols obrir-lo ara?"
    $rc = [System.Windows.Forms.MessageBox]::Show($msg, 'Seguiment', 'YesNo', 'Information')
    if ($rc -eq [System.Windows.Forms.DialogResult]::Yes) {
        [void](Open-PerUsuari $path)
    }
    return $path
}

# ============================================================================
# EL CORREU DEL SEGUIMENT i l'estat de l'automatic (octubre 2026)
# ============================================================================
# Son aqui i no a SeguimentGiaAutomatic.ps1 perque els fan servir el boto
# "PDF i enviar" d'aquesta finestra i l'automatic: si fossin alla, aquest
# fitxer i aquell dependrien l'un de l'altre (el guard de cicles ho enxampa).
# L'estat, a local\seguiment-gia\seguiment-auto.json (vegeu
# SeguimentGiaAutomatic.ps1).
# ultim_*: el PDF de l'ultim llistat i el que en deia el resum, per al correu
# de PROVA (abans hi sortia "(n)" a cada llistat i "(Excel d'activitats)").
$Script:SgEstatPlantilla = Add-AutoReintentClaus ([ordered]@{ auto = $false; auto_el = ''; mode = ''; enviat_el = ''; ultim_pdf = ''; ultim_resum = ''; ultim_origen = '' })

# El resum (pestanya -> activitats) en text per a l'estat, i al reves. Una
# linia "NOM=n" per pestanya, en ordre. PURES.
function _SgResumAText($resum) {
    if ($null -eq $resum) { return '' }
    return ((@($resum.Keys) | ForEach-Object { [string]$_ + '=' + [string]$resum[$_] }) -join "`n")
}
function _SgResumDeText([string]$t) {
    $out = [ordered]@{}
    foreach ($l in @(([string]$t) -split "`r?`n")) {
        $i = $l.LastIndexOf('=')
        if ($i -le 0) { continue }
        $out[$l.Substring(0, $i)] = $l.Substring($i + 1)
    }
    return ,$out
}

# El cos SENSE les dades que no es coneixen (la prova, si encara no s'ha fet
# cap PDF des que es desa el resum): l'usuari, "o que surti be o no cal
# posar-ho". Treu les linies de {RESUM} i {ORIGEN}, l'etiqueta acabada en ':'
# just a sobre de {RESUM}, i els buits que quedin repetits. PURA.
function _SgCosSenseDades([string]$cos) {
    $ls = @(([string]$cos) -split "`r?`n")
    $out = New-Object System.Collections.ArrayList
    foreach ($l in $ls) {
        if ($l.Contains('{RESUM}')) {
            if ($out.Count -gt 0 -and ([string]$out[$out.Count - 1]).TrimEnd().EndsWith(':')) { $out.RemoveAt($out.Count - 1) }
            continue
        }
        if ($l.Contains('{ORIGEN}')) { continue }
        if ([string]::IsNullOrWhiteSpace($l) -and $out.Count -gt 0 -and [string]::IsNullOrWhiteSpace([string]$out[$out.Count - 1])) { continue }
        [void]$out.Add($l)
    }
    return ($out -join "`n")
}

function _SgAutoStatePath {
    try { return [string](Join-Path (Get-LocalSubdir $RepoRoot 'Seguiment') 'seguiment-auto.json') } catch { return '' }
}
function _SgAutoEstat { return (Read-EstatAuto (_SgAutoStatePath) $Script:SgEstatPlantilla) }
function _SgAutoDesaEstat($canvis) { return (Save-EstatAuto (_SgAutoStatePath) $canvis $Script:SgEstatPlantilla) }
# Les pestanyes de l'automatic: totes menys la copia de la fulla "Estes" (152
# columnes; al PDF no s'hi llegeix res). PURA.
function _SgSeleccioAuto {
    $estes = _NormalitzaText (_SgNomEstes)
    return @(@(_SgOpcionsExport) | Where-Object { (_NormalitzaText $_) -ne $estes })
}

# ----------------------------------------------------------------------------
# EL TEXT DEL CORREU
# ----------------------------------------------------------------------------
function _SgCorreuPath {
    $base = [string]$env:LOCALAPPDATA
    if ([string]::IsNullOrWhiteSpace($base)) { $base = [System.IO.Path]::GetTempPath() }
    return [string](Join-Path $base (Join-Path 'InformesCornella' 'seguiment-correu.json'))
}

function _SgCorreuDefecte {
    $cos = @(
        'Bon dia,'
        ''
        "Us fem arribar els llistats de seguiment de la base de dades del GIA d'avui, {DATA} (PDF adjunt)."
        ''
        'Activitats per llistat:'
        '{RESUM}'
        ''
        "Base de dades: {ORIGEN}"
        ''
        "Departament d'Activitats " + [char]0x00B7 + ' Ajuntament de Cornell' + [char]0x00E0 + ' de Llobregat'
    ) -join "`n"
    return [ordered]@{ assumpte = ('Llistats de seguiment del GIA ' + [char]0x00B7 + ' {DATA}'); cos = $cos }
}

function _SgCorreuAjuda {
    return ('Variables: {DATA} = la data d''avui  ' + [char]0x00B7 + '  {RESUM} = les activitats de cada llistat  ' + [char]0x00B7 +
            '  {ORIGEN} = l''Excel d''activitats   ' + [char]0x00B7 + '   **negreta**  //cursiva//   ' + [char]0x00B7 + '   el PDF va adjunt')
}

# El desat, damunt dels valors per defecte (com el de Controls periodics).
function _LoadSgCorreu {
    $d = _SgCorreuDefecte
    $o = Read-JsonFile (_SgCorreuPath)
    if ($null -ne $o) {
        foreach ($k in @($d.Keys)) {
            if ($o.PSObject.Properties[$k] -and -not [string]::IsNullOrEmpty([string]$o.$k)) { $d[$k] = [string]$o.$k }
        }
    }
    return ,$d
}

function _SaveSgCorreu($obj) { Write-JsonFile (_SgCorreuPath) $obj 5 }

# Les variables del correu. $resum: pestanya -> activitats. PURA.
function _SgFillPh([string]$text, $resum, [string]$origen, [datetime]$data) {
    $linies = @()
    if ($null -ne $resum) { $linies = @(@($resum.Keys) | ForEach-Object { '- ' + [string]$_ + ': ' + [string]$resum[$_] }) }
    return (_OmpleVariables $text ([ordered]@{
        '{DATA}'   = $data.ToString('dd/MM/yyyy')
        '{RESUM}'  = ($linies -join "`n")
        '{ORIGEN}' = $origen
    }))
}

function Invoke-SeguimentCorreuTextos {
    $textos = _LoadSgCorreu
    [void](Show-EditorAssumpteCos `
        -TextFinestra 'Text del correu (seguiment)' `
        -Titol 'Text del correu' `
        -Subtitol ('Llistats de seguiment del GIA ' + [char]0x00B7 + ' es desa en aquest ordinador') `
        -Ajuda (_SgCorreuAjuda) `
        -Assumpte ([string]$textos['assumpte']) `
        -Cos ([string]$textos['cos']) `
        -EtiquetaRestaurar 'Restaurar original' `
        -Restaurar {
            $r = [System.Windows.Forms.MessageBox]::Show('Vols recuperar el text original? (No es desa fins que premis Desar.)', 'Text del correu', 'YesNo', 'Question')
            if ($r -ne [System.Windows.Forms.DialogResult]::Yes) { return $null }
            return (_SgCorreuDefecte)
        } `
        -Desa {
            param($v)
            try {
                _SaveSgCorreu ([ordered]@{ assumpte = [string]$v['assumpte']; cos = [string]$v['cos'] })
                [System.Windows.Forms.MessageBox]::Show('Text desat en aquest ordinador.', 'Text del correu', 'OK', 'Information') | Out-Null
                return $true
            } catch {
                [System.Windows.Forms.MessageBox]::Show("No s'ha pogut desar:`n$($_.Exception.Message)", 'Text del correu', 'OK', 'Error') | Out-Null
                return $false
            }
        })
}

# ----------------------------------------------------------------------------
# L'ENVIAMENT
# ----------------------------------------------------------------------------
# Envia el PDF ($gen: el resultat de _SgGeneraFitxer) als destinataris de
# l'eina 'seguiment'. $silenci: l'automatic (els esborranys s'apunten perque el
# menu ho avisi). $ccoTriades: la CCO "a triar" marcada (nomes a ma). Torna
# @{ Ok; Text }.
function Send-SeguimentCorreu($gen, [bool]$silenci, $ccoTriades = @()) {
    $cfgE = Get-CorreuEina 'seguiment'
    $to = [string]$cfgE.Fixes
    if (-not $to) { return @{ Ok = $false; Text = ("No hi ha cap destinatari: posa'l a Configuraci" + [char]0x00F3 + " -> Configuraci" + [char]0x00F3 + " correu electr" + [char]0x00F2 + "nic -> Seguiment (adreces fixes).") } }
    $motiu = Test-CorreuViaLlest $cfgE.Via
    if ($motiu) { return @{ Ok = $false; Text = $motiu } }
    $t = _LoadSgCorreu
    $ara = Get-Date
    $assumpte = _SgFillPh ([string]$t['assumpte']) $gen.Resum ([string]$gen.Origen) $ara
    $html = _CosAHtml (_SgFillPh ([string]$t['cos']) $gen.Resum ([string]$gen.Origen) $ara)
    $cco = if ($null -ne $cfgE.Cco) { [string]$cfgE.Cco } else { '' }
    if (-not $silenci -and @($ccoTriades).Count -gt 0) { $cco = _CorreuCcoAmb $cco $ccoTriades }
    $ses = $null
    try {
        $ses = Open-CorreuSessio $cfgE.Via
        Send-CorreuSessio $ses $to $cco $assumpte $html '' @([string]$gen.Path)
        $esb = ($cfgE.Via -eq 'outlook-esborrany')
        if ($esb -and $silenci) { Add-CorreuEsborranysPendents 'Seguiment' @(("Llistats de seguiment (" + $to + ")")) }
        # Qui ha fet l'ultim enviament (la data de sota la rajola, verda o grisa).
        [void](_SgAutoDesaEstat @{ mode = $(if ($silenci) { 'auto' } else { 'manual' }); enviat_el = $ara.ToString('o') })
        return @{ Ok = $true; Text = ($(if ($esb) { "Correu desat a Esborranys de l'Outlook" } else { 'Correu enviat' }) + ' per a ' + $to + $(if ($cco) { ' (CCO: ' + $cco + ')' } else { '' }) + '.') }
    } catch {
        $txt = if ($null -eq $ses) { [string]$_.Exception.Message } else { _CorreuSessioError $ses $_ }
        return @{ Ok = $false; Text = $txt }
    } finally {
        Close-CorreuSessio $ses
    }
}


# ----------------------------------------------------------------------------
# Finestra de l'eina: les caselles del que es vol exportar + els dos botons
# ----------------------------------------------------------------------------
function Invoke-SeguimentGia {
    $form = _NewForm
    $form.Text = 'Seguiment'
    $form.ClientSize = New-Object System.Drawing.Size(470, 354)
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = New-Object System.Drawing.Point(20, 72)
    $lbl.Size = New-Object System.Drawing.Size(430, 34)
    $lbl.Text = ("Genera els llistats de seguiment a partir de la base de dades del GIA." + "`r`n" +
                 "Marca les pestanyes que vols exportar:")
    [void]$form.Controls.Add($lbl)

    # Caselles: una per pestanya, totes marcades de bon principi. La llista surt
    # de _SgOpcionsExport, que es la MATEIXA que fa servir la construccio del
    # llibre, o sigui que no es poden desincronitzar.
    # CheckOnClick: sense aixo cal clicar exactament el quadradet (el primer clic
    # nomes selecciona la fila), i es un embolic.
    $clb = New-Object System.Windows.Forms.CheckedListBox
    $clb.Location = New-Object System.Drawing.Point(20, 110)
    $clb.Size = New-Object System.Drawing.Size(430, 130)
    $clb.CheckOnClick = $true
    $clb.IntegralHeight = $false
    $clb.BorderStyle = 'FixedSingle'
    $clb.Font = New-Object System.Drawing.Font('Segoe UI', 9)
    foreach ($op in @(_SgOpcionsExport)) { [void]$clb.Items.Add([string]$op, $true) }
    [void]$form.Controls.Add($clb)

    $lnk = New-Object System.Windows.Forms.LinkLabel
    $lnk.Location = New-Object System.Drawing.Point(20, 244)
    $lnk.Size = New-Object System.Drawing.Size(200, 18)
    $lnk.Text = 'Marcar-les / desmarcar-les totes'
    $lnk.Font = New-Object System.Drawing.Font('Segoe UI', 8)
    $lnk.add_LinkClicked({
        # Si n'hi ha cap sense marcar, es marquen totes; si ja hi eren totes, es
        # desmarquen. Un sol enllac per als dos casos.
        $totes = $true
        for ($i = 0; $i -lt $clb.Items.Count; $i++) { if (-not $clb.GetItemChecked($i)) { $totes = $false; break } }
        for ($i = 0; $i -lt $clb.Items.Count; $i++) { $clb.SetItemChecked($i, (-not $totes)) }
    }.GetNewClosure())
    [void]$form.Controls.Add($lnk)

    $lbl2 = New-Object System.Windows.Forms.Label
    $lbl2.Location = New-Object System.Drawing.Point(20, 266)
    $lbl2.Size = New-Object System.Drawing.Size(430, 42)
    $lbl2.ForeColor = [System.Drawing.Color]::FromArgb(120, 128, 138)
    $lbl2.Font = New-Object System.Drawing.Font('Segoe UI', 8)
    $lbl2.Text = ("Els llistats surten en horitzontal i A3, ajustats a l'ample. La pestanya Est" + [char]0x00E8 +
                  "s son 152 columnes: per al PDF val m" + [char]0x00E9 + "s desmarcar-la." + "`r`n" +
                  "Necessita l'Excel treballant una estona: pot trigar.")
    [void]$form.Controls.Add($lbl2)

    $peu = _AddPeuBotons $form @(@{ Nom = 'Tanca'; Text = 'Tancar' }) @(
        @{ Nom = 'Env'; Text = 'PDF i enviar' },
        @{ Nom = 'Pdf'; Text = 'Exportar a PDF' },
        @{ Nom = 'Xls'; Text = 'Exportar a Excel'; Estil = 'primari' }) 310
    $btnXls = $peu.Xls; $btnPdf = $peu.Pdf; $btnTanca = $peu.Tanca; $btnEnv = $peu.Env

    $btnTanca.add_Click({ $form.Close() }.GetNewClosure())

    # Mentre l'Excel treballa, els botons queden desactivats i el cursor en
    # espera: si no, es pot clicar dues vegades i s'obren dos Excel.
    $ferExport = {
        param($mode)
        $sel = @($clb.CheckedItems | ForEach-Object { [string]$_ })
        if ($sel.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show('Marca almenys una pestanya per exportar.', 'Seguiment', 'OK', 'Information') | Out-Null
            return
        }
        $btnXls.Enabled = $false; $btnPdf.Enabled = $false
        $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        try { [void](_SgExportar $mode $sel) } finally {
            $form.Cursor = [System.Windows.Forms.Cursors]::Default
            $btnXls.Enabled = $true; $btnPdf.Enabled = $true
        }
    }.GetNewClosure()
    $btnXls.add_Click({ & $ferExport 'excel' }.GetNewClosure())
    # EL MATEIX QUE L'AUTOMATIC, ara: el PDF de les pestanyes marcades i el
    # correu als destinataris de Configuracio -> Correus de cada eina.
    $btnEnv.add_Click({
        $sel = @($clb.CheckedItems | ForEach-Object { [string]$_ })
        if ($sel.Count -eq 0) { return }
        # La CCO "a triar" (Correus de cada eina), abans de generar res.
        $ccoT = Select-CorreuCcoTria 'seguiment'
        if (-not $ccoT.Ok) { return }
        $btnXls.Enabled = $false; $btnPdf.Enabled = $false; $btnEnv.Enabled = $false
        $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        try {
            $g = _SgGeneraFitxer 'pdf' $sel
            if (-not $g.Ok) { [System.Windows.Forms.MessageBox]::Show("No s'ha pogut generar el seguiment:`n$($g.Error)", 'Seguiment', 'OK', 'Error') | Out-Null; return }
            $e = Send-SeguimentCorreu $g $false @($ccoT.Adreces)
            [System.Windows.Forms.MessageBox]::Show(("PDF: " + $g.Path + "`n`n" + $e.Text), 'Seguiment', 'OK', $(if ($e.Ok) { 'Information' } else { 'Warning' })) | Out-Null
        } finally {
            $form.Cursor = [System.Windows.Forms.Cursors]::Default
            $btnXls.Enabled = $true; $btnPdf.Enabled = $true; $btnEnv.Enabled = $true
        }
    }.GetNewClosure())
    $btnPdf.add_Click({ & $ferExport 'pdf' }.GetNewClosure())

    $sub = 'Llistats de seguiment des de la base de dades del GIA'
    [void](_AddBrandHeader $form 'Seguiment' $sub 56)
    [void]$form.ShowDialog()
    $form.Dispose()
}
