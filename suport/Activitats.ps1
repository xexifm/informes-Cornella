#requires -Version 5.1
<#
.SYNOPSIS
  Base de dades d'ACTIVITATS: l'Excel de la feina, la seva cache i l'exportacio
  al Google Drive (per al formulari del mobil).

.DESCRIPTION
  Busca l'Excel "AAAA-MM-DD ACTIVITATS.xls(x)" mes recent, primer a la carpeta
  de la feina ($ActivitatsDir, unitat de xarxa) i, si no hi ha acces, a la copia
  local (local\base-dades-activitats\). En llegeix la fulla "Estes"/"Estès",
  en valida les capceleres i en munta una CACHE per ID GIA que despres omple
  sola la capcalera de l'informe (Pas 2).

  Tambe puja aquestes dades (nomes les que necessita el mobil) a la carpeta
  Dades del Drive, i nomes quan l'Excel local es mes nou que el que hi ha.

  Ve de Motor.ps1: son ~380 linies d'un concepte propi (Excel + Drive) que no
  tenien res a veure amb la resta del motor. Es dot-sourceja des de Motor.ps1,
  o sigui que comparteix ambit i el comportament no canvia.
#>

# ----------------------------------------------------------------------------
# Activitats Excel database - precarrega + validacio
# ----------------------------------------------------------------------------
# LES COLUMNES es busquen PEL NOM de la capcalera: Get-ColumnesActivitat
# (Excel.ps1). Abans hi havia aqui una taula de NUMEROS (l'activitat a la 94,
# l'adreca a la 48-56...) que nomes es "validava" amb un avis: l'Excel del
# 02/12/2026 va correr tres columnes i la capcalera de l'informe va sortir amb
# l'activitat "Activitat industrial", que es el Sector (l'usuari: "Lliga-ho tot
# sempre al nom de les columnes, no al numero").

# Ruta de la base de dades LOCAL al clone. Si l'usuari executa el programa
# fora de la xarxa de la feina, pot copiar una "YYYY-MM-DD ACTIVITATS.xls"
# a aquesta carpeta i el programa la fara servir com a fallback. La carpeta
# es queda al clone (existeix amb un .gitkeep); els .xls/.xlsx de dins NO
# es pugen (estan al .gitignore).
$LocalActivitatsDir = Get-LocalSubdir $RepoRoot 'Activitats'

# L'Excel d'activitats mes recent d'una carpeta ('ExportacioActivitats_AAAAMMDD.xls'
# o l'antic 'AAAA-MM-DD ACTIVITATS.xls'): Find-LatestBaseExcelIn (Excel.ps1), la
# mateixa cerca que fa el proces de rutes. Retorna $null si no se'n troba cap.
function _FindLatestActivitatsIn($dir) {
    return (Find-LatestBaseExcelIn $dir 'ACTIVITATS')
}

# Cerca la base de dades a dues carpetes i torna LA MES RECENT (desembre 2026:
# la baixada automatica del GIA la deixa a la local):
#   1. $ActivitatsDir  (xarxa de la feina)
#   2. $LocalActivitatsDir  (la local del programa: la baixada automatica i el
#      respatller de fora de la feina)
# Retorna un PSCustomObject amb:
#   File   : System.IO.FileInfo
#   Date   : data parsejada del nom
#   Source : 'primary' (xarxa), 'local' (la local, mes nova que la de la xarxa)
#            o 'fallback' (la xarxa no en te cap: el respatller, amb avis)
# Si no se'n troba a cap, retorna $null. Vegeu Find-LatestBaseExcel (Excel.ps1).
function Find-LatestActivitatsExcel {
    return (Find-LatestBaseExcel @($ActivitatsDir, $LocalActivitatsDir) 'ACTIVITATS')
}

# Cerca l'index (1-based) de la columna a la fila de capcalera (fila 1) el text
# de la qual conte TOTS els termes de $mustContain i CAP dels de $mustNotContain
# (comparacio normalitzada: minuscules, sense accents). Retorna 0 si no es troba.
# El criteri es _ColumnaAmbTermes (Excel.ps1), el mateix que fa servir el
# proces de rutes: aqui nomes es treu la capcalera de la matriu.
function _FindColIndex($data, $cols, [string[]]$mustContain, [string[]]$mustNotContain) {
    $hdr = @(for ($c = 1; $c -le $cols; $c++) { [string]$data[1, $c] })
    return (_ColumnaAmbTermes $hdr $mustContain $mustNotContain)
}

# Converteix un valor de cel·la a text. Els enters d'Excel arriben com a double;
# els mostrem sense decimals ni notacio cientifica.
function _CellToString($v) {
    if ($null -eq $v) { return '' }
    if ($v -is [double]) {
        if ([math]::Floor($v) -eq $v) { return [string][int64]$v }
        return [string]$v
    }
    return ([string]$v).Trim()
}

# Formata una cel·la de data a "dd/MM/yyyy" descartant l'hora. A l'Excel les
# dates arriben com a double (numero de serie OLE); tambe acceptem text.
function _FormatDateOnly($v) {
    if ($null -eq $v) { return '' }
    if ($v -is [double]) {
        try { return ([DateTime]::FromOADate($v)).ToString('dd/MM/yyyy') } catch { return '' }
    }
    $s = ([string]$v).Trim()
    if ([string]::IsNullOrWhiteSpace($s)) { return '' }
    $dt = [datetime]::MinValue
    if ([datetime]::TryParse($s, [ref]$dt)) { return $dt.ToString('dd/MM/yyyy') }
    return $s.Split(' ')[0]  # si no es pot parsejar, agafem la part abans de l'hora
}

# Text de la linia "Classificacio:" de la capcalera de LLICENCIA, a partir de les
# dues columnes de l'Excel: "Classificacio general annex" i "... Apartat".
#
#   ('II', '12.25')  ->  "Llei 20/2009; II; Epigraf 12.25"
#   ('II', '')       ->  "Llei 20/2009; II"
#   ('', '')         ->  ""      (no s'inventa una classificacio que no hi es)
#
# El prefix i el "Epigraf" surten del Word que feia servir l'usuari
# ("Llei 20/2009; Annex II; Epigraf 12.25"); a l'Excel l'annex ja hi consta com
# a "II" o "III", i el text es completa aqui. Funcio PURA.
# LA LLEI LA DIU LA COLUMNA "Classificacio general annex":
#   comenca per L18 ("L18 Cert", "L18 Proj i Cert")  ->  Llei 18/2020, SENSE annex
#   II / III (o "Annex II")                          ->  Llei 20/2009; Annex <...>
# L'apartat sempre va al final com a "Epigraf <...>". Buit -> cadena buida.
function _ClassificacioText($annex, $apartat) {
    $a = ([string]$annex).Trim()
    $p = ([string]$apartat).Trim()
    if ([string]::IsNullOrWhiteSpace($a) -and [string]::IsNullOrWhiteSpace($p)) { return '' }
    $parts = New-Object System.Collections.ArrayList
    $esL18 = ($a -match '(?i)^l\s*18\b')
    if ($esL18) {
        # Llei 18/2020 (facilitacio de l'activitat economica): no hi ha annex;
        # el "Cert" / "Proj i Cert" es el TIPUS de tramit, no forma part de la
        # classificacio que surt a l'informe.
        [void]$parts.Add('Llei 18/2020')
    } else {
        [void]$parts.Add('Llei 20/2009')
        if (-not [string]::IsNullOrWhiteSpace($a)) {
            # Si a l'Excel ja hi diu "Annex II", no s'ha de repetir la paraula.
            if ($a -match '(?i)^annex\b') { [void]$parts.Add($a) } else { [void]$parts.Add('Annex ' + $a) }
        }
    }
    if (-not [string]::IsNullOrWhiteSpace($p)) {
        if ($p -match '(?i)^ep' + [char]0x00ED + 'graf\b') { [void]$parts.Add($p) }
        else { [void]$parts.Add('Ep' + [char]0x00ED + 'graf ' + $p) }
    }
    return ($parts -join '; ')
}

# Els avisos de les columnes que NO s'han trobat pel nom (la dada surt buida a
# la capcalera). $colsAct: Get-ColumnesActivitat. Llista (potser buida). PURA.
function _ValidateActivitatsHeaders($colsAct) {
    $warnings = New-Object System.Collections.ArrayList
    foreach ($k in @($Script:ColumnesActivitatNoms.Keys)) {
        if ([int]$colsAct[$k] -le 0) {
            [void]$warnings.Add("No s'ha trobat la columna '" + $Script:ColumnesActivitatNoms[$k] + "' a la fulla Est" + [char]0x00E8 + "s: aquesta dada sortir" + [char]0x00E0 + " buida.")
        }
    }
    return $warnings
}

# Precarrega TOTES les activitats de l'Excel en una hashtable indexada per ID.
# Es crida una sola vegada al comencar el Pas 2; despres les cerques son
# instantanies (no calen mes obertures d'Excel encara que l'usuari premi
# "Cercar" diverses vegades).
#
# Retorna un PSCustomObject amb:
#   File        : System.IO.FileInfo del fitxer Excel
#   Date        : data del fitxer (parsejada del nom)
#   ById        : hashtable [string ID] -> hashtable amb TITULAR, ADRECA,
#                 ACTIVITAT, EXP_NUM, NUM_ANOTACIO, DATA_ANOTACIO
#   Warnings    : llista de cadenes amb avisos de validacio de columnes
function Initialize-ActivitatsCache($excelFile) {
    # Igual que amb Word: si Excel no esta disponible, New-Object pot fallar o
    # retornar $null. Donem un missatge clar (aquest error es propaga a
    # Get-HeaderData, que ja mostra "Error llegint l'Excel").
    return (Read-FullaEstesa $excelFile {
        param($x)
        $data = $x.Data; $rows = $x.Rows; $cols = $x.Cols
        if ($null -eq $data) {
            return [pscustomobject]@{ ById = @{}; Warnings = @("L'Excel sembla buit.") }
        }

        # Avisos de validacio. Construim un ArrayList REAL aqui (no podem
        # assignar directament el retorn de _ValidateActivitatsHeaders: en
        # retornar un ArrayList, PowerShell el desempaqueta i, si es buit,
        # $warnings quedaria $null i $warnings.Add()/.ToArray() petarien).
        $warnings = New-Object System.Collections.ArrayList
        # La fila 1 tal com es, i d'aqui TOTES les columnes, pel nom.
        $hdrCt = @(for ($c = 1; $c -le $cols; $c++) { [string]$data[1, $c] })
        $ca = Get-ColumnesActivitat $hdrCt
        foreach ($w in (_ValidateActivitatsHeaders $ca)) {
            if ($null -ne $w) { [void]$warnings.Add($w) }
        }
        if ($ca.ID -eq 0) {
            return [pscustomobject]@{ ById = @{}; Warnings = $warnings.ToArray(); Contactes = @{} }
        }

        # Columnes localitzades pel TEXT de la capcalera (mes robust que un
        # index fix). Si l'Excel canvia l'ordre de columnes, segueix
        # funcionant mentre el nom es mantingui.
        $colExp  = _FindColIndex $data $cols @('expedient') $null
        $colNum  = _FindColIndex $data $cols @('registre','entrada') @('data')
        $colData = _FindColIndex $data $cols @('data','registre','entrada') $null
        # Classificacio de l'activitat, per a la capcalera de Llicencia.
        $colAnx  = _FindColIndex $data $cols @('classificacio general annex') $null
        $colApa  = _FindColIndex $data $cols @('classificacio general apartat') $null
        # Les columnes de CONTACTE (correus del titular i del representant, i
        # les del repas de contactes, ContactesDb.ps1): Get-ColumnesContacte
        # (Excel.ps1), les mateixes que la fitxa del Planol activitats. Van a
        # $cache.Contactes i NO a ById, que es el que es puja al Drive del
        # mobil (Export-ActivitatsToDrive); aixi no hi puja cap NIF ni telefon
        # mes dels que ja hi anaven.
        $colCt = Get-ColumnesContacte $hdrCt
        $colRaoMail = $colCt.EMAIL
        $colRepMail = $colCt.REP_EMAIL
        $contactes = @{}
        if ($colExp  -eq 0) { [void]$warnings.Add("No s'ha trobat la columna 'Num. expedient'.") }
        if ($colNum  -eq 0) { [void]$warnings.Add("No s'ha trobat la columna 'Num. registre entrada'.") }
        if ($colData -eq 0) { [void]$warnings.Add("No s'ha trobat la columna 'Data registre entrada'.") }

        # Index per ID (la columna 'ID Activitat', pel nom).
        # EL BUCLE ES LA PART LENTA DESPRES DE L'EXCEL (desembre 2026, l'usuari:
        # "triga molt en obrir la pestanya on es tria l'activitat"). Mesurat amb
        # 4.000 files: cridar el lector de cel·la ($x.Cel, un scriptblock) unes
        # 20 vegades per fila, un Where-Object per l'adreca i un New-Object per
        # fila (700 ms per 4.000 a pwsh 7: el cmdlet, no la llista) se'n
        # menjaven la major part. Ara les cel·les es llegeixen amb un for sobre
        # dues llistes paral·leles (claus i columnes): sense cap invocacio per
        # cel·la ni cap hashtable per parella, el PowerShell compila el bucle.
        # La classificacio (poques combinacions) es calcula un cop per combinacio.
        # El resultat ha de ser IDENTIC: ho vigila la prova de 11-contactes.
        $byId = @{}
        $adrCols = @($ca.TIPUS_VIA, $ca.CARRER, $ca.NUMERO, $ca.LLETRA, $ca.PIS, $ca.PORTA)
        $txtK = [string[]]@('TITULAR', 'MOBIL', 'EMAIL', 'EMAIL_REP', 'ACTIVITAT')
        $txtC = [int[]]@($ca.TITULAR, $colCt.MOBIL, $colRaoMail, $colRepMail, $ca.ACTIVITAT)
        $numK = [string[]]@('EXP_NUM', 'NUM_ANOTACIO', '_ANX', '_APA')
        $numC = [int[]]@($colExp, $colNum, $colAnx, $colApa)
        $ctK = [string[]]@($colCt.Keys)
        $ctC = [int[]]@(foreach ($k in $ctK) { $colCt[$k] })
        $classifs = @{}
        # Construim l'accent amb el codepoint Unicode explicit (U+00C0,
        # 'A' amb accent greu) per evitar que la lletra accentuada del
        # literal es corrompi segons l'encoding amb que PowerShell 5.1
        # llegeix aquest fitxer (sortia "CORNELLÃ€").
        $ciutat = "CORNELL$([char]0x00C0) DE LLOBREGAT"
        for ($r = 2; $r -le $rows; $r++) {
            $cell = $data[$r, $ca.ID]
            if ($null -eq $cell) { continue }
            $id = if ($cell -is [double]) {
                if ([math]::Floor($cell) -eq $cell) { [string][int]$cell } else { [string]$cell }
            } else { [string]$cell }
            if ([string]::IsNullOrWhiteSpace($id)) { continue }

            $fila = @{}
            for ($i = 0; $i -lt $txtK.Length; $i++) {
                $c = $txtC[$i]; $t = ''
                if ($c -ge 1 -and $c -le $cols) { $v = $data[$r, $c]; if ($null -ne $v) { $t = ([string]$v).Trim() } }
                $fila[$txtK[$i]] = $t
            }
            $parts = [System.Collections.Generic.List[string]]::new()
            foreach ($c in $adrCols) {
                if ($c -ge 1 -and $c -le $cols) {
                    $v = $data[$r, $c]
                    if ($null -ne $v) { $t = ([string]$v).Trim(); if ($t -ne '') { $parts.Add($t) } }
                }
            }
            $fila['ADRECA'] = ($parts -join ' ') + ", $ciutat"
            # _CellToString, escrita aqui a dins: cridar una funcio costa uns
            # 40 microsegons, i eren cinc per fila (mes de la meitat del temps
            # que quedava). La regla es la mateixa: un enter de l'Excel (double)
            # sense decimals; la resta, el text retallat.
            for ($i = 0; $i -lt $numK.Length; $i++) {
                $c = $numC[$i]; $t = ''
                if ($c -gt 0) {
                    $v = $data[$r, $c]
                    if ($null -ne $v) {
                        if ($v -is [double]) { $t = if ([math]::Floor($v) -eq $v) { [string][int64]$v } else { [string]$v } }
                        else { $t = ([string]$v).Trim() }
                    }
                }
                $fila[$numK[$i]] = $t
            }
            $t = ''
            if ($colData -gt 0) {
                $v = $data[$r, $colData]
                # El cas de sempre (una data de l'Excel) sense cridar res; un
                # text o un numero fora de rang, com sempre, per _FormatDateOnly.
                if ($v -is [double] -and $v -ge -657434 -and $v -lt 2958466) { $t = ([DateTime]::FromOADate($v)).ToString('dd/MM/yyyy') }
                elseif ($null -ne $v) { $t = _FormatDateOnly $v }
            }
            $fila['DATA_ANOTACIO'] = $t
            $anx = $fila['_ANX']; $apa = $fila['_APA']
            [void]$fila.Remove('_ANX'); [void]$fila.Remove('_APA')
            $kc = $anx + [char]1 + $apa
            if (-not $classifs.ContainsKey($kc)) { $classifs[$kc] = (_ClassificacioText $anx $apa) }
            $fila['CLASSIFICACIO'] = $classifs[$kc]
            $byId[$id] = $fila

            $ct = @{ TITULAR = $fila['TITULAR'] }
            for ($i = 0; $i -lt $ctK.Length; $i++) {
                $c = $ctC[$i]; $t = ''
                if ($c -ge 1 -and $c -le $cols) { $v = $data[$r, $c]; if ($null -ne $v) { $t = ([string]$v).Trim() } }
                $ct[$ctK[$i]] = $t
            }
            $contactes[$id] = $ct
        }
        return [pscustomobject]@{ ById = $byId; Warnings = $warnings.ToArray(); Contactes = $contactes }
    })
}

# ----------------------------------------------------------------------------
# LA BASE LLEGIDA, DESADA AL DISC (desembre 2026)
# ----------------------------------------------------------------------------
# L'usuari: "quan he de fer un informe triga molt en obrir la pestanya on es
# tria l'activitat segons l'ID". La cache de la sessio (a sota) nomes valia per
# a un mateix proces, i el que costa es obrir l'Excel (arrencar-lo, obrir un
# .xls de 4.000 files x 130 columnes, portar-ne les cel·les) i el bucle. Ara el
# resultat es desa a %LOCALAPPDATA%\InformesCornella\activitats-cache.json
# amb la CLAU de l'Excel (ruta, mida i data de modificacio): mentre l'Excel no
# canvia, es llegeix d'alla i l'Excel no s'obre. La fa a primera hora la
# baixada automatica del GIA (ExportaDades -Activitats, en un proces a part),
# o sigui que el primer informe del dia ja la troba feta.
# NO va a local\ (a la unitat de xarxa) ni al repositori: porta les dades de
# contacte dels titulars, i %LOCALAPPDATA% es el perfil de l'usuari al PC.
# Format compacte (llistes de valors en l'ordre de kById / kCt): els objectes
# amb nom per cada activitat es converteixen molt mes a poc a poc al PS 5.1.
$Script:ActCacheDiscVersio = 1

function _ActCacheDiscPath { return [string](Join-Path $AppDataDir 'activitats-cache.json') }

# La clau d'un Excel: ruta, mida i data de modificacio. '' si l'objecte no les
# te (els dobles de les proves): llavors no es fa servir el disc. PURA.
function _ActCacheClau($file) {
    if ($null -eq $file) { return '' }
    try {
        $len = $file.Length; $t = $file.LastWriteTimeUtc
        if ($null -eq $len -or -not ($t -is [datetime])) { return '' }
        return ('{0}|{1}|{2}' -f [string]$file.FullName, [int64]$len, $t.Ticks)
    } catch { return '' }
}

# La cache (ById, Contactes, Warnings) en el format del disc. PURA.
function ConvertTo-ActCacheDisc($cache, [string]$clau) {
    $ids = @($cache.ById.Keys)
    $kb = [string[]]@(); $kc = [string[]]@()
    if ($ids.Count -gt 0) {
        $kb = [string[]]@($cache.ById[$ids[0]].Keys | Sort-Object)
        if ($null -ne $cache.Contactes -and $cache.Contactes.ContainsKey($ids[0])) { $kc = [string[]]@($cache.Contactes[$ids[0]].Keys | Sort-Object) }
    }
    $files = [System.Collections.Generic.List[object]]::new()
    foreach ($id in $ids) {
        $a = $cache.ById[$id]
        $b = [string[]]@(foreach ($k in $kb) { [string]$a[$k] })
        $ct = $null
        if ($null -ne $cache.Contactes) { $ct = $cache.Contactes[$id] }
        $c = [string[]]@(foreach ($k in $kc) { if ($null -ne $ct) { [string]$ct[$k] } else { '' } })
        $files.Add(@([string]$id, $b, $c))
    }
    return [ordered]@{
        v = $Script:ActCacheDiscVersio; clau = $clau; kById = $kb; kCt = $kc
        avisos = [string[]]@($cache.Warnings); files = $files.ToArray()
    }
}

# El que s'ha llegit del disc, tornat a la cache de sempre, o $null si no es
# d'aquest Excel (una altra clau, una altra versio, malmes). PURA.
function ConvertFrom-ActCacheDisc($o, [string]$clau) {
    if ($null -eq $o -or [string]::IsNullOrWhiteSpace($clau)) { return $null }
    try {
        if ([int]$o.v -ne $Script:ActCacheDiscVersio -or [string]$o.clau -ne $clau) { return $null }
        $kb = [string[]]@($o.kById); $kc = [string[]]@($o.kCt)
        $byId = @{}; $contactes = @{}
        foreach ($f in @($o.files)) {
            $id = [string]$f[0]; $b = @($f[1]); $c = @($f[2])
            $h = @{}
            for ($i = 0; $i -lt $kb.Length; $i++) { $h[$kb[$i]] = [string]$b[$i] }
            $byId[$id] = $h
            if ($kc.Length -gt 0) {
                $hc = @{}
                for ($i = 0; $i -lt $kc.Length; $i++) { $hc[$kc[$i]] = [string]$c[$i] }
                $contactes[$id] = $hc
            }
        }
        if ($byId.Count -eq 0) { return $null }
        return [pscustomobject]@{ ById = $byId; Warnings = [string[]]@($o.avisos | Where-Object { $null -ne $_ }); Contactes = $contactes }
    } catch { return $null }
}

# LA BASE D'UN EXCEL: del disc si ja s'hi havia llegit aquest mateix fitxer;
# si no, de l'Excel (Initialize-ActivitatsCache), i es desa per a la propera.
# Ho fan servir tots els que abans cridaven Initialize-ActivitatsCache amb el
# fitxer de la base. Si el disc no es pot llegir o escriure, es com abans.
function Get-ActivitatsCacheFitxer($file) {
    $clau = _ActCacheClau $file
    if ($clau -ne '') {
        $c = ConvertFrom-ActCacheDisc (Read-JsonFile (_ActCacheDiscPath)) $clau
        if ($null -ne $c) { return $c }
    }
    $cache = Initialize-ActivitatsCache -excelFile $file
    if ($clau -ne '' -and $null -ne $cache -and $null -ne $cache.ById -and $cache.ById.Count -gt 0) {
        try { Write-JsonText (_ActCacheDiscPath) ((ConvertTo-ActCacheDisc $cache $clau) | ConvertTo-Json -Depth 5 -Compress) } catch { }
    }
    return $cache
}

# LA BASE D'ACTIVITATS DE LA SESSIO: es llegeix UNA sola vegada per sessio i
# per fitxer (l'Excel es la part lenta). Abans vivia dins de Get-HeaderData
# (Capcalera.ps1); ara la fan servir tambe la capcalera de les activitats
# extraordinaries (boto Cercar) i Llicencia ($script:_sessionActCache).
# Torna @{ Ok; Cache; Latest; Error; Avisos = @(@{ Titol; Text }) }. Els avisos
# (copia local, capcaleres que no quadren) nomes surten la vegada que es llegeix
# l'Excel: el cridador els ensenya. Latest = $null: no hi ha cap Excel.
function Get-ActivitatsCacheSessio {
    $avisos = New-Object System.Collections.ArrayList
    $latest = Find-LatestActivitatsExcel
    if ($null -eq $latest) { return @{ Ok = $false; Cache = $null; Latest = $null; Error = 'No hi ha cap Excel d''activitats.'; Avisos = @() } }
    $cacheKey = '{0}|{1}|{2}' -f $latest.File.FullName, $latest.File.Length, $latest.File.LastWriteTimeUtc.Ticks
    if ($script:_sessionActKey -eq $cacheKey -and $null -ne $script:_sessionActCache) {
        return @{ Ok = $true; Cache = $script:_sessionActCache; Latest = $latest; Error = ''; Avisos = @() }
    }
    if ($latest.Source -eq 'fallback') {
        [void]$avisos.Add(@{ Titol = 'Base de dades: copia local (fallback)'; Text = (
            "No s'ha trobat la base de dades a la xarxa.`n`n" +
            "S'usa la copia LOCAL del clone:`n  $($latest.File.FullName)`n`n" +
            "Comprova que sigui prou recent.") })
    }
    try {
        $actCache = Get-ActivitatsCacheFitxer $latest.File
    } catch {
        return @{ Ok = $false; Cache = $null; Latest = $latest; Error = [string]$_.Exception.Message; Avisos = $avisos.ToArray() }
    }
    if ($actCache.Warnings -and $actCache.Warnings.Count -gt 0) {
        [void]$avisos.Add(@{ Titol = 'Avisos'; Text = ("Avisos de validacio de l'Excel (l'auto-fill podria fallar):`n`n" + ($actCache.Warnings -join "`n")) })
    }
    $script:_sessionActCache = $actCache
    $script:_sessionActKey   = $cacheKey
    return @{ Ok = $true; Cache = $actCache; Latest = $latest; Error = ''; Avisos = $avisos.ToArray() }
}

# Cerca una activitat per ID al cache precarregat. Retorna $null si no es troba.
function Get-ActivitatFromCache($cache, $idGia) {
    if ($null -eq $cache -or $null -eq $cache.ById) { return $null }
    $key = [string]$idGia
    if ($cache.ById.ContainsKey($key)) { return $cache.ById[$key] }
    return $null
}

# Treu la data (yyyy-MM-dd) d'un objecte activitats.json ja existent: prefereix
# el camp SourceDate i, si no hi es (versions antigues), la treu del nom Source.
# Retorna [datetime]::MinValue si no en pot deduir cap.
function _ParseActivitatsDate($obj) {
    if ($null -eq $obj) { return [datetime]::MinValue }
    $d = [datetime]::MinValue
    if ($obj.SourceDate -and [datetime]::TryParseExact([string]$obj.SourceDate, 'yyyy-MM-dd', $null, [System.Globalization.DateTimeStyles]::None, [ref]$d)) {
        return $d
    }
    $ds = _ExcelBaseDataDeText ([string]$obj.Source)
    if ($ds -and [datetime]::TryParseExact($ds, 'yyyy-MM-dd', $null, [System.Globalization.DateTimeStyles]::None, [ref]$d)) { return $d }
    return [datetime]::MinValue
}

# Decideix si cal exportar la base d'activitats al Drive. Nomes cal si la base
# LOCAL es MES NOVA que la que ja hi ha al Drive. Si tenen la mateixa data (o
# la del Drive es mes nova), NO cal: ens estalviem obrir l'Excel i pujar un
# fitxer identic. Funcio pura (provable).
#   $localDate    : data del fitxer Excel local (del nom YYYY-MM-DD).
#   $existingDate : data de l'activitats.json que ja hi ha al Drive.
function Test-ShouldExportActivitats([datetime]$localDate, [datetime]$existingDate) {
    # Si no tenim una data local fiable, exportem (no podem decidir res).
    if ($localDate -le [datetime]::MinValue) { return $true }
    return ($localDate -gt $existingDate)
}

# Llegeix la data (SourceDate) de l'activitats.json que ja hi ha al Drive,
# SENSE obrir l'Excel. Funciona tant en mode API com en mode carpeta local
# sincronitzada. Retorna [datetime]::MinValue si no n'hi ha o no es pot llegir
# (es fail-safe: qualsevol error -> MinValue, que fa que s'exporti).
function Get-DriveActivitatsDate {
    try {
        if (Test-DriveApiConfigured) {
            if (-not $DriveDadesId) { return [datetime]::MinValue }
            $existingId = Find-DriveFileId 'activitats.json' $DriveDadesId
            if (-not $existingId) { return [datetime]::MinValue }
            $existing = (Get-DriveFileText $existingId) | ConvertFrom-Json
            return _ParseActivitatsDate $existing
        }
        $outFile = Join-Path $DriveDadesDir 'activitats.json'
        $existing = Read-JsonFile $outFile
        if ($null -ne $existing) { return _ParseActivitatsDate $existing }
        return [datetime]::MinValue
    } catch {
        return [datetime]::MinValue
    }
}

# Exporta la base de dades d'activitats (nomes els camps de capcalera, per ID
# GIA) a un JSON dins la carpeta PRIVADA de Drive, perque el mobil pugui
# auto-emplenar la capcalera. Aquestes dades son personals i NO van mai al
# GitHub public: nomes a Drive (compte privat de l'usuari). Es fail-safe:
# qualsevol error es registra i es retorna $false sense interrompre el flux.
#
# IMPORTANT: NO sobreescriu la base del Drive si la que ja hi ha es MES NOVA
# (pujada des d'un altre PC). Compara per data del nom del fitxer Excel.
function Export-ActivitatsToDrive($cache, $latest) {
    try {
        if ($null -eq $cache -or $null -eq $cache.ById) { return $false }
        $localDate = if ($latest -and $latest.Date) { $latest.Date } else { [datetime]::MinValue }

        # No tornar a exportar si el Drive ja te una base amb la MATEIXA data
        # (o mes nova, pujada des d'un altre PC). Aixi no es sobreescriu una
        # versio mes nova ni es perd temps pujant una d'identica. La data del
        # Drive es llegeix del propi activitats.json (camp SourceDate).
        $existingDate = Get-DriveActivitatsDate
        if (-not (Test-ShouldExportActivitats $localDate $existingDate)) {
            Write-Host ("  El Drive ja esta al dia ({0}); no cal tornar a exportar (local {1})." -f $existingDate.ToString('yyyy-MM-dd'), $localDate.ToString('yyyy-MM-dd'))
            return $true
        }

        $payload = [ordered]@{
            GeneratedAt = (Get-Date).ToString('o')
            Source      = if ($latest) { $latest.File.Name } else { '' }
            SourceDate  = $localDate.ToString('yyyy-MM-dd')
            Count       = $cache.ById.Count
            ById        = $cache.ById
        }
        $json = ($payload | ConvertTo-Json -Depth 6)

        # Per l'API (sense Drive d'escriptori) o a la carpeta sincronitzada:
        # Save-ADadesDrive tria. Si falla, el catch d'aqui sota ho diu.
        Save-ADadesDrive 'activitats.json' $json 'application/json; charset=UTF-8'
        return $true
    } catch {
        Write-Host "Avis: no s'ha pogut exportar les activitats a Drive ($($_.Exception.Message))."
        return $false
    }
}

# Desa un fitxer de TEXT a la carpeta privada Dades del Drive: per l'API si hi
# ha credencials, si no a la carpeta de Google Drive d'escriptori. Ho fan
# servir activitats.json i el planol del mobil (planol.html, octubre 2026): la
# tria "API o carpeta" es en un sol lloc. LLANCA si falla (decideix el cridador).
function Save-ADadesDrive([string]$nom, [string]$text, [string]$contentType) {
    if (Test-DriveApiConfigured) {
        if (-not $DriveDadesId) { throw "Hi ha credencials de Drive pero falta DRIVE_DADES_FOLDER_ID a docs/config.js." }
        Save-DriveText $nom $DriveDadesId $text $contentType | Out-Null
        return
    }
    if (-not (Test-Path -LiteralPath $DriveDadesDir)) {
        New-Item -ItemType Directory -Path $DriveDadesDir -Force | Out-Null
    }
    # Write-JsonText (Json.ps1) i NO un Set-Content: activitats.json era l'unic
    # lloc de tot el programa que escrivia un .json pel seu compte, i hi perdia
    # dues coses:
    #
    #   - Set-Content -Encoding UTF8 al PowerShell 5.1 hi posa BOM, mentre que
    #     el MATEIX contingut que puja a Drive per l'API no en porta: dues copies
    #     del mateix fitxer amb codificacio diferent.
    #   - No era atomic. I aixo es tota la base d'activitats del mobil: una
    #     escriptura interrompuda el deixa TRUNCAT, i tots els lectors tracten un
    #     JSON corrupte igual que un que no hi es, o sigui que el mobil es
    #     quedaria sense base SENSE DIR RES.
    # Serveix per a qualsevol text (atomic i sense BOM).
    Write-JsonText (Join-Path $DriveDadesDir $nom) $text
}
