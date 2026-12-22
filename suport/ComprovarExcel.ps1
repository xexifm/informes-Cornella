#requires -Version 5.1
<#
.SYNOPSIS
  Eina "Inf → GIA Comprovar" (abans "Excel Comprovar" i, encara abans, "Comprovar Excel": l'usuari, novembre 2026, el trobava ambigu; menu, fila GIA): per cada activitat en estat
  "Precinte / Cessament" a la base d'informes, comprova que l'Excel d'activitats
  hi tingui el Camp Info corresponent amb un valor que comenci per SI.
  Criteri DIFERENT del de Seguiment (SeguimentGia.ps1), a posta: vegeu CLAUDE.md.
  Abans vivia a Informes.ps1 (revisio d'arquitectura, setembre 2026).
#>

# ----------------------------------------------------------------------------
# Inf → GIA Comprovar: noms de "Camp Info" que, a l'Excel d'activitats, marquen que
# una activitat esta requerida per decret / precintada. La comprovacio es fa
# sobre el NOM del camp (normalitzat, sense accents/majuscules; el '?' es
# conserva) i, a mes, el VALOR ha de comencar per "SI".
#
# ATENCIO: han de ser els noms EXACTES de les columnes de l'Excel. Aqui hi deia
# 'precinte?' quan a l'Excel el camp es 'PRECINTE ACTIVITAT?', i el resultat era
# que activitats correctament marcades sortien com a DESACTUALITZADES. La
# comparacio es exacta a proposit (un 'comenca per precinte' agafaria coses com
# 'PRECINTE AIXECAT?', que voldria dir justament el contrari). Per aixo el
# llistat del final del resum diu QUINS camps d'aquesta familia hi ha de debo a
# l'Excel: si algun dia es tornen a reanomenar, es veu de seguida.
$Script:ExcelPrecinteCampNoms = @('requerit per decret?', 'precinte activitat?')

# Etiqueta per als missatges: els noms de dalt, en majuscules i entre cometes.
function _ExcelPrecinteCampsText {
    return (($Script:ExcelPrecinteCampNoms | ForEach-Object { "'" + $_.ToUpperInvariant() + "'" }) -join ' o ')
}

# Camps "Camp Info" de l'Excel que parlen de precinte o de decret, siguin els
# que busquem o no. Serveix per DIAGNOSTICAR un canvi de nom: si el camp bo
# passa a dir-se d'una altra manera, aqui es veura. Funcio PURA.
#   $map = la taula GIA -> llista de @{ Nom; Valor } de _ReadExcelCampInfoPerGia.
function _ExcelCampsPrecinteTrobats($map) {
    $vistos = New-Object System.Collections.ArrayList
    if ($null -eq $map) { return $vistos.ToArray() }
    foreach ($gia in $map.Keys) {
        foreach ($p in @($map[$gia])) {
            $nom = [string]$p.Nom
            $n = _NormalitzaText $nom
            if ($n -notmatch 'precinte|decret') { continue }
            if (-not $vistos.Contains($nom)) { [void]$vistos.Add($nom) }
        }
    }
    return (@($vistos.ToArray()) | Sort-Object)
}

# PURA i testejable. $pairs = llista de @{ Nom; Valor } (els Camp Info d'una fila
# de l'Excel). Retorna $true si algun te el Nom entre els objectius I el Valor
# comenca per "SI". _NormalitzaText es de GenerarInforme.ps1 (ja dot-sourcejat).
function _ExcelActivitatActualitzada($pairs) {
    if ($null -eq $pairs) { return $false }
    foreach ($p in $pairs) {
        $nom = _NormalitzaText ([string]$p.Nom)
        if ($Script:ExcelPrecinteCampNoms -contains $nom) {
            $val = _NormalitzaText ([string]$p.Valor)
            if ($val -match '^si\b') { return $true }
        }
    }
    return $false
}

# ============================================================================
# EL NOM DE L'EINA, en un sol lloc: el menu, el titol de la finestra i els
# missatges el demanen aqui. Es una funcio i no una variable $Script: perque
# alguns missatges son dins de closures, on $Script: no es veu (CLAUDE.md). La
# fletxa amb [char]: res de caracters fora de l'ASCII al codi. L'usuari
# (novembre 2026): "Excel Comprovar" era ambigu; "Inf → GIA Comprovar", amb
# una fletxa de veritat.
function _CxNomEina { return ('Inf ' + [char]0x2192 + ' GIA Comprovar') }

# Inf → GIA Comprovar — eina INFORMES "Inf → GIA Comprovar"
# ============================================================================
# Llegeix els "Camp Info N - Nom/Valor" de la fulla "Estès" i els indexa per GIA
# (columna 1). Retorna @{ Ok; Map = @{ gia -> @(@{Nom;Valor}) }; Error }.
function _ReadExcelCampInfoPerGia($latest = $null) {
    if ($null -eq $latest) { $latest = Find-LatestActivitatsExcel }
    if ($null -eq $latest) { return @{ Ok = $false; Error = "No s'ha trobat cap Excel d'activitats." } }
    # Read-FullaEstesa LLANCA quan l'Excel no arrenca o la fulla no hi es; aqui
    # el crider espera un @{ Ok = $false; Error }, o sigui que s'hi posa un catch.
    try {
        return (Read-FullaEstesa $latest.File {
            param($x)
            $data = $x.Data; $rows = $x.Rows; $cols = $x.Cols; $headers = $x.Headers
            if ($null -eq $data) { return @{ Ok = $true; Map = @{}; DataControl = @{}; ColControl = $false; DataInspeccio = @{}; ColInspeccio = $false } }
            $pairs = _FindCampInfoPairs $headers
            # L'ID pel NOM, no a la columna 1 (Get-ColumnesActivitat, Excel.ps1).
            $colId = (Get-ColumnesActivitat $headers).ID
            if ($colId -eq 0) { return @{ Ok = $false; Error = ("No s'ha trobat la columna 'ID Activitat' a la fulla Est" + [char]0x00E8 + "s.") } }
            # La data del control (Inf → GIA Comprovar mira que hi consti la de la
            # visita d'inspeccio de l'informe). 0 si la columna no hi es.
            $colCtl = _FindColIndex $data $cols @('data control inicial') $null
            # La de les QUEIXES: 'Inspeccio', EXACTA (n'hi ha d'altres que porten
            # la paraula). 0 si no hi es.
            $colIns = 0
            $hdr = @($headers)
            for ($ci = 0; $ci -lt $hdr.Count; $ci++) { if ((_NormalitzaText ([string]$hdr[$ci])).Trim() -eq 'inspeccio') { $colIns = $ci + 1; break } }
            $map = @{}
            $ctl = @{}
            $ins = @{}
            for ($r = 2; $r -le $rows; $r++) {
                $cell = $data[$r, $colId]
                if ($null -eq $cell) { continue }
                $gia = if ($cell -is [double]) {
                    if ([math]::Floor($cell) -eq $cell) { [string][int]$cell } else { [string]$cell }
                } else { [string]$cell }
                $gia = $gia.Trim()
                if ($gia -eq '') { continue }
                $list = @()
                foreach ($p in $pairs) {
                    $nom = [string]$data[$r, $p.NomCol]
                    $val = [string]$data[$r, $p.ValorCol]
                    if (-not [string]::IsNullOrWhiteSpace($nom)) { $list += @{ Nom = $nom.Trim(); Valor = $val.Trim() } }
                }
                $map[$gia] = $list
                if ($colCtl -gt 0) { $ctl[$gia] = @(_DatesDeCella $data[$r, $colCtl]) }
                if ($colIns -gt 0) { $ins[$gia] = @(_DatesDeCella $data[$r, $colIns]) }
            }
            return @{ Ok = $true; Map = $map; DataControl = $ctl; ColControl = ($colCtl -gt 0); DataInspeccio = $ins; ColInspeccio = ($colIns -gt 0); File = [string]$latest.File.Name }
        })
    } catch {
        return @{ Ok = $false; Error = $_.Exception.Message }
    }
}

# ----------------------------------------------------------------------------
# LES DATES D'UNA CEL·LA: un Excel les dona com a numero (data d'Excel), com a
# DateTime o com a text (amb una o mes dates). Torna 'dd/MM/yyyy'. PURA.
function _DatesDeCella($v) {
    if ($null -eq $v) { return @() }
    if ($v -is [double]) {
        try { return @([datetime]::FromOADate([double]$v).ToString('dd/MM/yyyy')) } catch { return @() }
    }
    if ($v -is [datetime]) { return @(([datetime]$v).ToString('dd/MM/yyyy')) }
    # L'ExportacioActivitats_*.xls porta el text "2025-07-25 00:00:00.0"
    # (octubre 2026): _DatesDelText nomes enten dd/mm/aaaa i no hi veia cap
    # data, o sigui que totes les visites sortien com a no apuntades.
    $iso = _DataDeCella $v
    if ($null -ne $iso -and ([string]$v).Trim() -match '^\d{4}-') { return @($iso.ToString('dd/MM/yyyy')) }
    return @(_DatesDelText ([string]$v))
}

# LES VISITES PER MOTIU (octubre 2026). L'usuari: la data d'una visita per una
# QUEIXA ha de constar a la columna 'Inspeccio' de l'Excel, i la d'una visita
# del PLA DE VERIFICACIO, a 'Data control inicial/verificacio'; si es per totes
# dues, a totes dues. El motiu surt de l'Objecte de l'informe
# (_ExtractVisitaMotiu, camp 'visita_motiu' de la base). Torna la mes recent de
# cada: @{ Queixa; Pla; Sense } (@{ Data; Fitxer; Dt } o $null). 'Sense' = un
# informe d'abans, que no diu el motiu. PURA.
function _CxVisitesPerMotiu($act) {
    $out = @{ Queixa = $null; Pla = $null; Sense = $null }
    foreach ($inf in @($act.informes)) {
        if ($null -eq $inf -or [bool](_PropInf $inf 'ignorat')) { continue }
        $v = [string](_PropInf $inf 'visita')
        if (-not $v) { continue }
        $dt = [datetime]::MinValue
        if (-not [datetime]::TryParseExact($v, 'dd/MM/yyyy', [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$dt)) { continue }
        $m = _MotiuVisitaNet ([string](_PropInf $inf 'visita_motiu'))
        $vis = @{ Data = $v; Fitxer = [string]$inf.fitxer; Ruta = [string](_PropInf $inf 'ruta'); Dt = $dt }
        $quins = @()
        if ($m -match 'queixa') { $quins += 'Queixa' }
        if ($m -match 'pla') { $quins += 'Pla' }
        if ($m -eq '') { $quins += 'Sense' }
        foreach ($q in $quins) { if ($null -eq $out[$q] -or $dt -gt $out[$q].Dt) { $out[$q] = $vis } }
    }
    return $out
}

# TOTS ELS AVISOS de la comprovacio, cadascun amb una CLAU que no canvia d'una
# passada a l'altra (per poder-lo DESCARTAR, vegeu mes avall). $db: la base
# d'informes; $res: el que torna _ReadExcelCampInfoPerGia. Torna una llista de
# @{ Clau; Grup; Text }. PURA.
#   precinte  activitat en Precinte / Cessament sense el Camp Info amb SI
#   notrobat  aquella activitat no es a l'Excel
#   sensegia  aquella activitat no te GIA a la base
#   visita       la darrera visita del PLA DE VERIFICACIO ("Objecte: Visita
#                inspeccio 24/07/2026 - Pla de verificacio 2026") no consta a
#                'Data control inicial/verificacio'
#   visitaqueixa la darrera visita per QUEIXA no consta a 'Inspeccio'
#   visitasense  un informe d'abans (sense motiu), si es la visita mes nova:
#                ha de constar a l'una o a l'altra columna
#   Nomes la DARRERA de cada: les columnes porten la data mes nova; les visites
#   d'abans no hi han de ser per forca. La clau porta la data: una visita nova
#   torna a avisar.
function Get-ComprovacioExcelAvisos($db, $res) {
    $out = New-Object System.Collections.ArrayList
    $map = $res.Map
    $ctl = $res.DataControl
    $ins = if ($null -ne $res.DataInspeccio) { $res.DataInspeccio } else { @{} }
    $nomCtl = 'Data control inicial/verificaci' + [char]0x00F3
    $nomIns = 'Inspecci' + [char]0x00F3
    foreach ($act in @($db.activitats)) {
        if ($null -eq $act) { continue }
        $gia = [string]$act.id_gia
        $tit = [string]$act.titular
        $etiq = "GIA " + $gia + "  -  " + $tit
        if ([string]$act.estat_actual -eq $Script:EstatPrecinte) {
            $infEstat = _InformeQueDeterminaEstat $act
            $dataEstat = if ($null -ne $infEstat) { _DataInformeDdMmAaaa $infEstat.data } else { '' }
            $fitEstat = if ($null -ne $infEstat) { [string]$infEstat.fitxer } else { '' }
            $rutaEstat = if ($null -ne $infEstat) { [string](_PropInf $infEstat 'ruta') } else { '' }
            if ([string]::IsNullOrWhiteSpace($gia)) {
                [void]$out.Add((_CxAvis ('sensegia|' + [string]$act.carpeta) 'sensegia' ($tit + "  (carpeta: " + [string]$act.carpeta + ")") '' $tit '' '' '' $fitEstat $rutaEstat $dataEstat ("Est" + [char]0x00E0 + " en " + $Script:EstatPrecinte + " a la base d'informes, per" + [char]0x00F2 + " sense GIA: no es pot buscar a l'Excel (carpeta: " + [string]$act.carpeta + ").")))
            } elseif (-not $map.ContainsKey($gia)) {
                [void]$out.Add((_CxAvis ('notrobat|' + $gia) 'notrobat' $etiq $gia $tit 'ID Activitat' ('(no hi ' + [char]0x00E9 + 's)') $gia $fitEstat $rutaEstat $dataEstat ("Est" + [char]0x00E0 + " en " + $Script:EstatPrecinte + " a la base d'informes, per" + [char]0x00F2 + " aquest GIA no surt a la fulla Est" + [char]0x00E8 + "s.")))
            } elseif (-not (_ExcelActivitatActualitzada $map[$gia])) {
                $t = $etiq
                if ($dataEstat) { $t += " - INFORME ENGINYER " + $dataEstat }
                [void]$out.Add((_CxAvis ('precinte|' + $gia) 'precinte' $t $gia $tit ('Camp Info ' + (($Script:ExcelPrecinteCampNoms | ForEach-Object { $_.ToUpperInvariant() }) -join ' / ')) (_CxValorsPrecinte $map[$gia]) 'SI' $fitEstat $rutaEstat $dataEstat ("Est" + [char]0x00E0 + " en " + $Script:EstatPrecinte + " a la base d'informes" + $(if ($dataEstat) { " (l'ha decidit l'informe del " + $dataEstat + ")" } else { '' }) + ", per" + [char]0x00F2 + " a l'Excel no hi ha cap d'aquests camps amb SI.")))
            }
        }
        if ([string]::IsNullOrWhiteSpace($gia) -or -not $map.ContainsKey($gia)) { continue }
        $vm = _CxVisitesPerMotiu $act
        $ctlD = @(@($ctl[$gia]) | Where-Object { $_ }); $insD = @(@($ins[$gia]) | Where-Object { $_ })
        $hiDiu = { param($d) if (@($d).Count -gt 0) { @($d) -join ', ' } else { 'buit' } }
        # Pla de verificacio -> 'Data control inicial/verificacio'.
        if ($null -ne $vm.Pla -and [bool]$res.ColControl -and $ctlD -notcontains [string]$vm.Pla.Data) {
            $v = $vm.Pla
            [void]$out.Add((_CxAvis ('visita|' + $gia + '|' + [string]$v.Data) 'visita' ($etiq + " - visita Pla de verificaci" + [char]0x00F3 + " " + [string]$v.Data + " (" + [string]$v.Fitxer + "); a '" + $nomCtl + "' hi diu: " + (& $hiDiu $ctlD)) $gia $tit $nomCtl (& $hiDiu $ctlD) ([string]$v.Data) ([string]$v.Fitxer) ([string]$v.Ruta) ([string]$v.Data) ("La visita del Pla de verificaci" + [char]0x00F3 + " del " + [string]$v.Data + " ha de constar a '" + $nomCtl + "'.")))
        }
        # Queixa -> 'Inspeccio'.
        if ($null -ne $vm.Queixa -and [bool]$res.ColInspeccio -and $insD -notcontains [string]$vm.Queixa.Data) {
            $v = $vm.Queixa
            [void]$out.Add((_CxAvis ('visitaqueixa|' + $gia + '|' + [string]$v.Data) 'visitaqueixa' ($etiq + " - visita Queixa " + [string]$v.Data + " (" + [string]$v.Fitxer + "); a '" + $nomIns + "' hi diu: " + (& $hiDiu $insD)) $gia $tit $nomIns (& $hiDiu $insD) ([string]$v.Data) ([string]$v.Fitxer) ([string]$v.Ruta) ([string]$v.Data) ("La visita per la queixa del " + [string]$v.Data + " ha de constar a '" + $nomIns + "'.")))
        }
        # Un informe d'ABANS, sense motiu: nomes si es la visita mes nova, i val
        # qualsevol de les dues columnes (no se sap quina li toca). Mateixa clau
        # que abans: els avisos ja descartats segueixen descartats.
        $s = $vm.Sense
        $mesNova = ($null -ne $s) -and ($null -eq $vm.Pla -or $s.Dt -gt $vm.Pla.Dt) -and ($null -eq $vm.Queixa -or $s.Dt -gt $vm.Queixa.Dt)
        if ($mesNova -and ([bool]$res.ColControl -or [bool]$res.ColInspeccio) -and $ctlD -notcontains [string]$s.Data -and $insD -notcontains [string]$s.Data) {
            $txtIns = if ([bool]$res.ColInspeccio) { "; a '" + $nomIns + "': " + (& $hiDiu $insD) } else { '' }
            $campS = if ([bool]$res.ColControl -and [bool]$res.ColInspeccio) { $nomCtl + ' o ' + $nomIns } elseif ([bool]$res.ColControl) { $nomCtl } else { $nomIns }
            $valS = if ([bool]$res.ColControl -and [bool]$res.ColInspeccio) { 'control: ' + (& $hiDiu $ctlD) + '; inspecci' + [char]0x00F3 + ': ' + (& $hiDiu $insD) } elseif ([bool]$res.ColControl) { (& $hiDiu $ctlD) } else { (& $hiDiu $insD) }
            [void]$out.Add((_CxAvis ('visita|' + $gia + '|' + [string]$s.Data) 'visitasense' ($etiq + " - visita " + [string]$s.Data + " (" + [string]$s.Fitxer + ", sense motiu); a '" + $nomCtl + "' hi diu: " + (& $hiDiu $ctlD) + $txtIns) $gia $tit $campS $valS ([string]$s.Data) ([string]$s.Fitxer) ([string]$s.Ruta) ([string]$s.Data) ("Un informe d'abans, que no diu si la visita era per una queixa o pel pla: la data del " + [string]$s.Data + " ha de constar a l'una o a l'altra columna.")))
        }
    }
    return $out.ToArray()
}

# UN AVIS, amb els camps de la graella i de l'exportacio. La Clau i el Text son
# els de sempre (la clau es el que es desa en descartar-lo; el text, el que s'hi
# guarda per saber que era). PURA.
function _CxAvis([string]$clau, [string]$grup, [string]$text, [string]$gia, [string]$titular, [string]$camp, [string]$valor, [string]$esperat, [string]$informe, [string]$ruta, [string]$data, [string]$detall) {
    return @{ Clau = $clau; Grup = $grup; Text = $text; Gia = $gia; Titular = $titular; Camp = $camp; Valor = $valor; Esperat = $esperat; Informe = $informe; Ruta = $ruta; Data = $data; Detall = $detall }
}

# Que diuen a l'Excel els Camp Info de precinte d'una activitat ("PRECINTE
# ACTIVITAT? = NO"), o que no n'hi ha cap. PURA.
function _CxValorsPrecinte($pairs) {
    $l = @(foreach ($p in @($pairs)) {
        if ($null -eq $p) { continue }
        if ($Script:ExcelPrecinteCampNoms -contains (_NormalitzaText ([string]$p.Nom))) { [string]$p.Nom + ' = ' + $(if ([string]$p.Valor) { [string]$p.Valor } else { 'buit' }) }
    })
    if ($l.Count -eq 0) { return '(cap d' + [char]0x2019 + 'aquests camps)' }
    return ($l -join '; ')
}

# ----------------------------------------------------------------------------
# ELS AVISOS DESCARTATS (octubre 2026). L'usuari: "si surt un avis i jo
# considero que esta arreglat per una altra banda he de poder descartar-lo per
# la propera vegada". Es desen a local\base-dades-activitats (aquest PC; porten
# noms de titulars, mai al GitHub): { descartats: [ { clau; text; el } ] }.
# ----------------------------------------------------------------------------
function _CxDescartatsPath {
    if ([string]::IsNullOrWhiteSpace($LocalActivitatsDir)) { return '' }
    return [string](Join-Path $LocalActivitatsDir 'comprovar-excel-descartats.json')
}

# Llista de @{ Clau; Text; El }. Mai peta.
function Read-CxDescartats([string]$path = '') {
    if (-not $path) { $path = _CxDescartatsPath }
    $out = New-Object System.Collections.ArrayList
    if (-not $path) { return $out.ToArray() }
    $o = $null
    try { $o = Read-JsonFile $path } catch { $o = $null }
    foreach ($d in @(_PropInf $o 'descartats')) {
        if ($null -eq $d -or -not [string]$d.clau) { continue }
        [void]$out.Add(@{ Clau = [string]$d.clau; Text = [string](_PropInf $d 'text'); El = [string](Read-JsonIso (_PropInf $d 'el')) })
    }
    return $out.ToArray()
}

function Save-CxDescartats($llista, [string]$path = '') {
    if (-not $path) { $path = _CxDescartatsPath }
    if (-not $path) { throw "No hi ha carpeta local per desar els avisos descartats." }
    $dir = Split-Path -Parent $path
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    Write-JsonFile $path ([ordered]@{ descartats = @(@($llista) | ForEach-Object { [ordered]@{ clau = [string]$_.Clau; text = [string]$_.Text; el = [string]$_.El } }) }) 4
}

# Separa els avisos en els que s'han d'ensenyar i els descartats. Un descartat
# que ja no surt (l'Excel ja esta be) es treu de la llista: si mai tornes a
# passar, tornara a avisar. Torna @{ Actius; Amagats; Descartats (la llista
# neta per desar) }. PURA.
function _CxFiltraDescartats($avisos, $descartats) {
    $per = @{}
    foreach ($d in @($descartats)) { if ($null -ne $d) { $per[[string]$d.Clau] = $d } }
    $act = New-Object System.Collections.ArrayList
    $ama = New-Object System.Collections.ArrayList
    $nets = New-Object System.Collections.ArrayList
    foreach ($a in @($avisos)) {
        if ($null -eq $a) { continue }
        if ($per.ContainsKey([string]$a.Clau)) { [void]$ama.Add($a); [void]$nets.Add($per[[string]$a.Clau]) } else { [void]$act.Add($a) }
    }
    return @{ Actius = $act.ToArray(); Amagats = $ama.ToArray(); Descartats = $nets.ToArray() }
}

# Els titols de cada grup, en l'ordre en que surten.
$Script:CxGrups = [ordered]@{
    precinte = ("DESACTUALITZADES a l'Excel (precinte sense el Camp Info amb SI)")
    visita   = ("VISITA del PLA DE VERIFICACIO que no consta a 'Data control inicial/verificaci" + [char]0x00F3 + "'")
    visitaqueixa = ("VISITA per una QUEIXA que no consta a 'Inspecci" + [char]0x00F3 + "'")
    visitasense  = ("VISITA d'un informe sense motiu (d'abans) que no consta ni a 'Data control inicial/verificaci" + [char]0x00F3 + "' ni a 'Inspecci" + [char]0x00F3 + "'")
    notrobat = ("NO trobades a l'Excel (GIA inexistent a la fulla Est" + [char]0x00E8 + "s)")
    sensegia = ("NO verificables (activitat sense GIA a la base d'informes)")
}

# El nom curt de cada tipus, per a la columna "Tipus d'avis" de la graella i
# de l'Excel exportat (els de dalt son les caselles del filtre).
$Script:CxTipusCurt = [ordered]@{
    precinte     = ("Precinte sense SI a l'Excel")
    visita       = ('Visita del Pla no apuntada')
    visitaqueixa = ('Visita per queixa no apuntada')
    visitasense  = ('Visita (sense motiu) no apuntada')
    notrobat     = ("No surt a l'Excel")
    sensegia     = ('Sense GIA a la base')
}

# Quants avisos hi ha de cada tipus. PURA.
function _CxComptes($avisos) {
    $c = @{}
    foreach ($g in @($Script:CxGrups.Keys)) { $c[$g] = 0 }
    foreach ($a in @($avisos)) { if ($null -ne $a -and $c.ContainsKey([string]$a.Grup)) { $c[[string]$a.Grup]++ } }
    return $c
}

# Els avisos dels tipus triats, en l'ordre de la graella i de l'Excel: per
# tipus (l'ordre de $Script:CxGrups) i, dins de cada tipus, pel GIA com a
# numero (el 1000 despres del 999, no del 1). PURA.
function _CxOrdenats($avisos, $tipus) {
    $ordre = @{}; $i = 0
    foreach ($g in @($Script:CxGrups.Keys)) { $ordre[$g] = $i; $i++ }
    $sel = @(@($avisos) | Where-Object { $null -ne $_ -and @($tipus) -contains [string]$_.Grup })
    return @($sel | Sort-Object -Property @{ Expression = { $ordre[[string]$_.Grup] } }, @{ Expression = { $n = 0L; if ([int64]::TryParse([string]$_.Gia, [ref]$n)) { $n } else { [int64]::MaxValue } } }, @{ Expression = { [string]$_.Titular } }, @{ Expression = { [string]$_.Data } })
}

# L'EXCEL EXPORTAT: les mateixes columnes que la graella. $descartats = clau ->
# data en que es va descartar (la columna surt buida per als que no ho son). PURA.
$Script:CxExportCapcalera = @('ID GIA', 'Titular', ("Tipus d'av" + [char]0x00ED + 's'), "Camp de l'Excel", "Valor a l'Excel", 'Hi ha de dir', 'Informe', 'Data', 'Detall', 'Descartat el')
$Script:CxExportAmples = @(10, 34, 30, 34, 30, 14, 40, 12, 70, 14)
function _CxFilesExport($avisos, $descartats) {
    $desc = if ($null -ne $descartats) { $descartats } else { @{} }
    return @(@($avisos) | ForEach-Object {
        $el = if ($desc.ContainsKey([string]$_.Clau)) { _CxDataCurta ([string]$desc[[string]$_.Clau]) } else { '' }
        , @([string]$_.Gia, [string]$_.Titular, [string]$Script:CxTipusCurt[[string]$_.Grup], [string]$_.Camp, [string]$_.Valor, [string]$_.Esperat, [string]$_.Informe, [string]$_.Data, [string]$_.Detall, $el)
    })
}

# '2026-10-14T10:00:00' -> '14/10/2026'; el que no s'enten, tal qual. PURA.
function _CxDataCurta([string]$iso) {
    $d = [datetime]::MinValue
    if ([datetime]::TryParse($iso, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::RoundtripKind, [ref]$d)) { return $d.ToString('dd/MM/yyyy') }
    return $iso
}

function Export-CxAvisos([string]$desti, $avisos, $descartats) {
    $bytes = _NormativaXlsxBytes $Script:CxExportCapcalera @(_CxFilesExport $avisos $descartats) $Script:CxExportAmples 'Avisos'
    [System.IO.File]::WriteAllBytes($desti, $bytes)
    return $desti
}

# El peu de la finestra: el criteri i el DIAGNOSTIC dels noms dels camps. Si
# algun dia es reanomenen (va passar: 'PRECINTE?' -> 'PRECINTE ACTIVITAT?') el
# criteri deixa de trobar-los i tot surt com a desactualitzat; aixi es veu de
# seguida.
function _CxPeu($db, $res) {
    $nPrec = @(@($db.activitats) | Where-Object { $null -ne $_ -and [string]$_.estat_actual -eq $Script:EstatPrecinte }).Count
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine(("Precintes: les {0} activitats en Estat '{1}' han de tenir a l'Excel un Camp Info {2} amb valor que comenci per SI." -f $nPrec, $Script:EstatPrecinte, (_ExcelPrecinteCampsText)))
    [void]$sb.AppendLine("Visites: la darrera visita del Pla de verificaci" + [char]0x00F3 + " ha de constar a 'Data control inicial/verificaci" + [char]0x00F3 + "', i la darrera per una Queixa, a 'Inspecci" + [char]0x00F3 + "' (el motiu surt de l'Objecte de l'informe; els informes d'abans, sense motiu, valen a qualsevol de les dues).")
    if (-not [bool]$res.ColControl) { [void]$sb.AppendLine("   NO s'ha trobat la columna 'Data control inicial/verificaci" + [char]0x00F3 + "' a la fulla Est" + [char]0x00E8 + "s.") }
    if (-not [bool]$res.ColInspeccio) { [void]$sb.AppendLine("   NO s'ha trobat la columna 'Inspecci" + [char]0x00F3 + "' a la fulla Est" + [char]0x00E8 + "s.") }
    $campsExcel = @(_ExcelCampsPrecinteTrobats $res.Map)
    if ($campsExcel.Count -gt 0) {
        [void]$sb.AppendLine("Camps de l'Excel que parlen de precinte o decret (per si s'han reanomenat):")
        foreach ($c in $campsExcel) {
            $marca = if ($Script:ExcelPrecinteCampNoms -contains (_NormalitzaText $c)) { '  <-- es el que es comprova' } else { '' }
            [void]$sb.AppendLine("     - " + $c + $marca)
        }
    }
    return $sb.ToString()
}

# ----------------------------------------------------------------------------
# EL RESULTAT, de la memoria cau si res no ha canviat (desembre 2026)
# ----------------------------------------------------------------------------
# Els avisos surten de TRES fonts: la base d'informes, l'Excel d'activitats i
# el programa. Mentre l'empremta de les tres es la mateixa, es el que es va
# desar (MemoriaCau.ps1): ni es llegeix la base d'informes (un JSON gran, lent
# al PowerShell 5.1) ni l'Excel. Els descartats NO hi entren: es filtren
# despres. Torna @{ Ok; Error; SenseBase; Avisos; Peu; File }.
$Script:CxResultatVersio = 1
function Get-CxResultat {
    $dbPath = Get-InformesDbPath
    if (-not (Test-Path -LiteralPath $dbPath)) { return @{ Ok = $false; SenseBase = $true; Error = "Encara no hi ha cap base d'informes." } }
    $latest = Find-LatestActivitatsExcel
    if ($null -eq $latest) { return @{ Ok = $false; SenseBase = $false; Error = "No s'ha trobat cap Excel d'activitats." } }
    $codi = Get-EmpremtaCodi
    $eXl = Get-EmpremtaExcel $latest.File
    $clau = if ($codi -and $eXl) { (Get-EmpremtaFonts @($dbPath)) + ';' + $eXl + ';' + $codi } else { '' }
    $d = Read-ResultatDesat 'inf-gia-comprovar' $clau $Script:CxResultatVersio
    if ($null -ne $d) { return @{ Ok = $true; SenseBase = $false; Error = ''; Avisos = @($d.avisos); Peu = [string]$d.peu; File = [string]$d.file } }
    $db = $null
    # Strict: amb Read-JsonFile, una lectura fallida donava 'cap avis' i aixo es
    # quedava desat a la memoria cau fins que canviava l'Excel.
    try { $db = Read-JsonFileStrict $dbPath } catch { return @{ Ok = $false; SenseBase = $false; Error = ("No s'ha pogut llegir la base d'informes:`n" + $_.Exception.Message) } }
    $res = _ReadExcelCampInfoPerGia $latest
    if (-not $res.Ok) { return @{ Ok = $false; SenseBase = $false; Error = ("No s'ha pogut llegir l'Excel:`n" + [string]$res.Error) } }
    $avisos = @(Get-ComprovacioExcelAvisos $db $res)
    $peu = _CxPeu $db $res
    Save-ResultatDesat 'inf-gia-comprovar' $clau ([ordered]@{ avisos = $avisos; peu = $peu; file = [string]$res.File }) $Script:CxResultatVersio 4
    return @{ Ok = $true; SenseBase = $false; Error = ''; Avisos = $avisos; Peu = $peu; File = [string]$res.File }
}
