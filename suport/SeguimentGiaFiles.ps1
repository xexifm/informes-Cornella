#requires -Version 5.1
<#
  SeguimentGiaFiles.ps1 - Les pestanyes del "Seguiment" i les seves files: quines
  hi ha, quines activitats hi surten i que s'hi marca en vermell. Tot PUR (sense
  Excel ni finestres); el llibre, el PDF, el correu i la finestra son a
  SeguimentGia.ps1. Separat el desembre de 2026: tot junt passava de 1.200 linies.
  NOMES DEFINEIX FUNCIONS.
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
        # (l'ultima, CONTROLS PERIODICS RC112, es mes avall)
        [pscustomobject]@{ Nom=('LLIC' + [char]0x00C8 + 'NCIES PROVISIONALS'); Titol=('LLIC' + [char]0x00C8 + 'NCIES PROVISIONALS'); Tipus='llicprov'; Camp=''; Cols=$an; Amplades=$Script:SgAmpladesAnnex;
                           DataCols=@('Data registre entrada', ('Data control inicial/verificaci' + [char]0x00F3), ('Data control peri' + [char]0x00F2 + 'dic'), 'Proper CP previst') }
        # Les del Decret 112/2010 amb el control periodic caducat o l'inicial
        # PENDENT (l'usuari, desembre 2026). Les columnes, les d'ANNEX II.
        [pscustomobject]@{ Nom=('CONTROLS PERI' + [char]0x00D2 + 'DICS RC112'); Titol=('CONTROLS PERI' + [char]0x00D2 + 'DICS RC112'); Tipus='rc112'; Camp=''; Cols=$an; Amplades=$Script:SgAmpladesAnnex;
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
#   $aforaments  ID -> aforament (fulla Recreatives; nomes per a RC112).
function _SgFilesPerFulla($def, $headers, $files, $pairs, $marques = $null, [datetime]$avui = (Get-Date), $aforaments = $null) {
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
    $ambControls = (@('annex', 'llicprov', 'rc112') -contains [string]$def.Tipus)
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
        $iEstat = _SgColIndex $headers ("Estat de legalitzaci" + [char]0x00F3 + " de l'activitat")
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
        } elseif ($def.Tipus -eq 'rc112') {
            # QUINES: les mateixes de l'Excel "Bars i Restaurants" (_ExLlistatDe).
            $af = ''
            if ($null -ne $aforaments) { $af = [string]$aforaments[(Get-IdDeCella $fila[$iGia - 1])] }
            if ((_ExLlistatDe $classCrit (& $cel $fila $iApart) (& $cel $fila $iEstat) $af) -ne 'bars') { continue }
            # I d'aquestes, nomes les que tenen alguna cosa per reclamar.
            $mq = _SgMarquesAnnex (& $cel $fila $iIni) (& $cel $fila $iPer) (& $cel $fila $iPeriodicitat) (& $cel $fila $iProper) (& $cel $fila $iReg) $avui
            if (-not ($mq.Proper -or $mq.Inicial -or $mq.Pendent)) { continue }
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
