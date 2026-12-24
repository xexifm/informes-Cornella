#requires -Version 5.1
<#
.SYNOPSIS
  La BASE DE DADES de llicencies: memoria de cada activitat entre informes.

.DESCRIPTION
  Un informe de llicencia gairebe mai va sol: primer el requeriment, despres el
  favorable pre-llicencia, despres el post. Fins ara la tria nomes es recordava
  mentre el programa estava obert ($st.MemAbans), o sigui que el segon informe
  de la mateixa llicencia tornava a demanar-ho TOT -inclosos els Id Firmadoc i
  els expedients, que ja s'havien escrit-.

  Aixo ho arregla igual que ho fan les activitats extraordinaries
  (Load-ActExtrRegistry a ActExtr.ps1): un JSON local, per ID GIA, amb tot el
  que l'assistent necessita per tornar-se a omplir sol.

  El fitxer viu a local\base-dades-llicencies\llicencies-db.json. 'local' es
  ignorada sencera pel git: la base porta noms de titulars i numeros
  d'expedient i NO ha de pujar mai al repositori public.

.NOTES
  Es carrega via dot-source des de Motor.ps1 (tambe en mode headless de
  proves). Les funcions de dades son PURES i es proven a Linux sense Word:
  nomes Show-LlicenciaDb toca WinForms.

  CONVENCIO ASCII: el codi no porta accents (PowerShell 5.1 els corromp segons
  amb quin encoding llegeixi el fitxer). El text accentuat que va a la pantalla
  es fa amb [char]0xNN.
#>

# ----------------------------------------------------------------------------
# On viu (per defecte local\base-dades-llicencies\, dins del clone pero fora
# del repositori). Es pot sobreescriure des de config.ps1 o des dels tests.
# ----------------------------------------------------------------------------
if (-not $Script:LlicDbDir) {
    $Script:LlicDbDir = if ($RepoRoot) { Get-LocalSubdir $RepoRoot 'Llicencies' } else { 'base-dades-llicencies' }
}
$Script:LlicDbFile = 'llicencies-db.json'

function Get-LlicenciaDbPath {
    return [string](Join-Path $Script:LlicDbDir $Script:LlicDbFile)
}

function New-LlicenciaDb {
    return [pscustomobject]@{ Version = 1; Llicencies = @() }
}

function Load-LlicenciaDb {
    # Si hi es i no es pot llegir, LLANCA (desembre 2026). Abans es comencava de
    # zero, i en generar l'informe es desava una base amb NOMES aquella
    # llicencia. L'informe es pot fer igual: qui crida ho recull i ho diu.
    $obj = Read-JsonFileStrict (Get-LlicenciaDbPath)
    if ($null -eq $obj) { return (New-LlicenciaDb) }
    if ($null -eq $obj.Llicencies) {
        Add-Member -InputObject $obj -NotePropertyName Llicencies -NotePropertyValue @() -Force
    }
    # ConvertFrom-Json desempaqueta els arrays d'un sol element.
    $obj.Llicencies = @($obj.Llicencies)
    return $obj
}

function Save-LlicenciaDb($db) {
    $db.Version = 1
    Write-JsonFile (Get-LlicenciaDbPath) $db 20
}

# ----------------------------------------------------------------------------
# Consulta i modificacio (PURES: nomes toquen l'objecte en memoria)
# ----------------------------------------------------------------------------
function Get-LlicenciaRecord($db, [string]$idGia) {
    if ($null -eq $db -or $null -eq $db.Llicencies) { return $null }
    $id = ([string]$idGia).Trim()
    if ([string]::IsNullOrWhiteSpace($id)) { return $null }
    foreach ($r in @($db.Llicencies)) {
        if (([string]$r.IdGia).Trim() -eq $id) { return $r }
    }
    return $null
}

# Insereix o SUBSTITUEIX per ID GIA (no en pot haver dues del mateix GIA).
function Set-LlicenciaRecord($db, $record) {
    if ($null -eq $db.Llicencies) {
        Add-Member -InputObject $db -NotePropertyName Llicencies -NotePropertyValue @() -Force
    }
    $id = ([string]$record.IdGia).Trim()
    $out = New-Object System.Collections.ArrayList
    $trobat = $false
    foreach ($r in @($db.Llicencies)) {
        if (([string]$r.IdGia).Trim() -eq $id) { [void]$out.Add($record); $trobat = $true }
        else { [void]$out.Add($r) }
    }
    if (-not $trobat) { [void]$out.Add($record) }
    $db.Llicencies = $out.ToArray()
    return $db
}

function Remove-LlicenciaRecord($db, [string]$idGia) {
    if ($null -eq $db -or $null -eq $db.Llicencies) { return $db }
    $id = ([string]$idGia).Trim()
    $out = New-Object System.Collections.ArrayList
    foreach ($r in @($db.Llicencies)) {
        if (([string]$r.IdGia).Trim() -eq $id) { continue }
        [void]$out.Add($r)
    }
    $db.Llicencies = $out.ToArray()
    return $db
}

# ----------------------------------------------------------------------------
# $st de l'assistent <-> fitxa de la base (totes dues PURES)
# ----------------------------------------------------------------------------
# La memoria d'un bloc de documentacio (ABANS o DESPRES) a una forma DESABLE.
#
# Els sub-punts es desen amb la CLAU EN TEXT ("0", "1"...): les claus d'un
# hashtable numeric no sobreviuen el pas per JSON, i tornarien com a text de
# totes maneres.
function ConvertTo-LlicenciaMemoria($mem) {
    $out = [ordered]@{}
    if ($null -eq $mem) { return $out }
    foreach ($k in @((ConvertTo-Mapa $mem).Keys)) {
        $e = ConvertTo-Mapa ((ConvertTo-Mapa $mem)[$k])
        $vals = [ordered]@{}
        foreach ($n in @((ConvertTo-Mapa $e['Valors']).Keys)) {
            $vals[[string]$n] = [string](ConvertTo-Mapa $e['Valors'])[$n]
        }
        $subs = [ordered]@{}
        foreach ($n in @((ConvertTo-Mapa $e['Subs']).Keys)) {
            $subs[[string]$n] = [bool](ConvertTo-Mapa $e['Subs'])[$n]
        }
        $out[[string]$k] = [ordered]@{
            Marcat = [bool]$e['Marcat']
            Estat  = [string]$e['Estat']
            Valors = $vals
            Subs   = $subs
        }
    }
    return $out
}

# ELS DOCUMENTS SIGNATS del tecnic redactor (Projecte / Planols / Annexos) a
# una forma DESABLE i de tornada: nom -> @{ Marcat; Id }. Funcio PURA.
#
# PER QUE: aixo no es desava enlloc, i cada informe de la mateixa llicencia
# obligava a tornar a marcar els documents i a reescriure els Id Firmadoc.
# Igual que la resta, ha de sobreviure el pas per JSON (que torna
# PSCustomObjects).
function ConvertTo-LlicenciaDocs($docs) {
    $out = [ordered]@{}
    foreach ($k in @((ConvertTo-Mapa $docs).Keys)) {
        $e = ConvertTo-Mapa ((ConvertTo-Mapa $docs)[$k])
        $out[[string]$k] = [ordered]@{
            Marcat = [bool]$e['Marcat']
            Id     = [string]$e['Id']
        }
    }
    return $out
}

# ...i de tornada: el que llegeix Select-LlicDocumentacio ($preSel). Les claus
# dels sub-punts tornen a ser NUMERIQUES, que es com les indexa la pantalla.
function ConvertFrom-LlicenciaMemoria($mem) {
    $out = @{}
    if ($null -eq $mem) { return $out }
    $m = ConvertTo-Mapa $mem
    foreach ($k in @($m.Keys)) {
        $e = ConvertTo-Mapa $m[$k]
        $vals = @{}
        $mv = ConvertTo-Mapa $e['Valors']
        foreach ($n in @($mv.Keys)) { $vals[[string]$n] = [string]$mv[$n] }
        $subs = @{}
        $ms = ConvertTo-Mapa $e['Subs']
        foreach ($n in @($ms.Keys)) {
            $i = 0
            if ([int]::TryParse([string]$n, [ref]$i)) { $subs[$i] = [bool]$ms[$n] }
        }
        $out[[string]$k] = @{ Marcat = [bool]$e['Marcat']; Estat = [string]$e['Estat']; Valors = $vals; Subs = $subs }
    }
    return $out
}

# L'estat de l'assistent -> la fitxa que es desa. PURA.
#
# $historial: les entrades que ja hi havia (per anar-hi afegint els informes
# generats sense perdre els anteriors).
function ConvertTo-LlicenciaRecord($st, $historial = @()) {
    $h = ConvertTo-Mapa $st
    $header = ConvertTo-Mapa $h['Header']
    $hist = New-Object System.Collections.ArrayList
    foreach ($x in @($historial)) { [void]$hist.Add($x) }
    # (Una VARIABLE i no un $(if ...) dins del literal: el $() desenrotlla, i
    # una llista buida hi arribaria com a $null i una d'un sol actor com a
    # text pelat.)
    $condA = $null
    if ($null -ne $h['CondActors']) { $condA = [string[]]@(@($h['CondActors']) | ForEach-Object { [string]$_ }) }
    return [ordered]@{
        IdGia         = [string]$header['ID_GIA']
        Actualitzat   = (Get-Date).ToString('o')
        Titular       = [string]$header['TITULAR']
        Adreca        = [string]$header['ADRECA']
        Activitat     = [string]$header['ACTIVITAT']
        Fase          = [string]$h['Fase']
        # Es una Modificacio Substancial de la Llei 20/2009 (desembre 2026): el
        # boto "Generar" ha d'obrir l'assistent de les modificacions.
        ModSubst      = [bool]$h['ModSubst']
        EsProvisional = [bool]$h['Prov']
        Classificacio = [string]$header['CLASSIFICACIO']
        Header        = (ConvertTo-Mapa $h['Header'])
        Abans         = (ConvertTo-LlicenciaMemoria $h['MemAbans'])
        Despres       = (ConvertTo-LlicenciaMemoria $h['MemDespres'])
        ProjKeys      = @($h['ProjKeys'])
        ProjVals      = (ConvertTo-Mapa $h['ProjVals'])
        Tecnic        = (ConvertTo-Mapa $h['Tecnic'])
        TecnicDocs    = (ConvertTo-LlicenciaDocs $h['TecnicDocs'])
        # Els ACTORS que posen condicions (OGAU, Agencia de Residus...), tal
        # com es van marcar. $null = aquell assistent no hi va passar mai (un
        # requeriment sol): no es el mateix que una llista buida, que vol dir
        # "s'hi va passar i no n'hi havia cap".
        CondicionsActors = $condA
        # El PDF de cada actor (la copia local): nom -> ruta.
        CondicionsPdf = (ConvertTo-Mapa $h['CondPdfs'])
        Historial     = $hist.ToArray()
    }
}

# Treu de $st tot el que es d'UNA llicencia (en canviar d'ID GIA a mitja sessio).
# Els catalegs carregats, la fase i la capcalera es queden.
function Clear-LlicenciaState($st) {
    foreach ($k in 'MemAbans','MemDespres','ProjKeys','ProjVals','ProjSel','TecnicDocs','CondActors','CondPdfs','CondAdjunts','MnsCondActors','Doc','Abans','Despres') { $st[$k] = $null }
    $st['LligatsFets'] = @{}
    $st['Tecnic'] = @{}
    $st['Fields'] = [ordered]@{}
    $st['MnsAdjunts'] = @()
    $st['MnsDesfavorable'] = $false
}

# Hi ha res marcat o omplert que es pugui perdre? PURA.
function _LlicTeFeina($st) {
    foreach ($k in 'MemAbans','MemDespres','MnsCondActors','CondActors') { if ($null -ne $st[$k]) { return $true } }
    return (@(@($st['ProjKeys']) | Where-Object { $_ }).Count -gt 0)
}

# ...i de tornada: omple $st amb el que consti a la fitxa. PURA (modifica el
# hashtable que se li passa i el retorna).
#
# La CAPCALERA no es toca: TITULAR, ADRECA i ACTIVITAT ja les omple l'Excel per
# ID GIA a Get-HeaderData, i el que hi ha a la base pot ser mes vell.
function Restore-LlicenciaState($record, $st) {
    if ($null -eq $record) { return $st }
    $r = ConvertTo-Mapa $record
    $st['MemAbans']   = ConvertFrom-LlicenciaMemoria $r['Abans']
    $st['MemDespres'] = ConvertFrom-LlicenciaMemoria $r['Despres']
    $st['LligatsFets'] = _LlicLligatsDeFitxa $st['MemAbans'] $st['MemDespres']
    $st['ProjKeys']   = @($r['ProjKeys'])
    $st['ProjVals']   = ConvertTo-Mapa $r['ProjVals']
    $st['Tecnic']     = ConvertTo-Mapa $r['Tecnic']
    $st['TecnicDocs'] = ConvertTo-LlicenciaDocs $r['TecnicDocs']
    # ELS ACTORS DE LES CONDICIONS: el pas va DESPRES de llegir la base, o
    # sigui que recuperar-los no trepitja res. Nomes si la fitxa en te una
    # llista (encara que sigui buida); si no, el pas en proposara segons el
    # bloc ABANS.
    if ($null -ne $r['CondicionsActors']) {
        $st['CondActors'] = @(@($r['CondicionsActors']) | ForEach-Object { [string]$_ })
    }
    if ($null -ne $r['CondicionsPdf']) { $st['CondPdfs'] = ConvertTo-Mapa $r['CondicionsPdf'] }
    return $st
}

# Una linia d'historial. PURA.
# $adjunts: els PDF que van DARRERE d'aquest informe (els dels organismes que
# posen condicions), en ordre. Es el que "Word a PDF" hi ajuntara.
function New-LlicenciaHistorial([string]$fase, [string]$fitxer, $adjunts = @()) {
    return [ordered]@{
        Data    = (Get-Date).ToString('o')
        Fase    = $fase
        Fitxer  = $fitxer
        Adjunts = [string[]]@(@($adjunts) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { [string]$_ })
    }
}

# Apunta un informe a l'HISTORIAL d'una llicencia SENSE tocar-ne res mes (la
# MNS amb condicions, octubre 2026: "Word a PDF" ha de trobar-hi els adjunts,
# i la MNS no te ni documentacio ni projecte -si es desava la fitxa sencera
# amb el seu estat, la llicencia perdria tot el que s'hi havia omplert-). Si
# encara no n'hi ha fitxa, se'n fa una amb el que hi ha a $st (com un
# requeriment sol). PURA: torna la base.
function Add-LlicenciaHistorial($db, $st, $entrada) {
    $h = ConvertTo-Mapa $st
    $id = [string](ConvertTo-Mapa $h['Header'])['ID_GIA']
    $vell = Get-LlicenciaRecord $db $id
    if ($null -eq $vell) { return (Set-LlicenciaRecord $db (ConvertTo-LlicenciaRecord $st @($entrada))) }
    # Mateix ordre de camps que tenia (la base es llegeix tambe a ull).
    $rec = [ordered]@{}
    if ($vell -is [System.Collections.IDictionary]) { foreach ($k in @($vell.Keys)) { $rec[[string]$k] = $vell[$k] } }
    else { foreach ($p in @($vell.PSObject.Properties)) { $rec[[string]$p.Name] = $p.Value } }
    $hist = New-Object System.Collections.ArrayList
    foreach ($x in @($rec['Historial'])) { if ($null -ne $x) { [void]$hist.Add($x) } }
    [void]$hist.Add($entrada)
    $rec['Historial'] = $hist.ToArray()
    $rec['Actualitzat'] = (Get-Date).ToString('o')
    return (Set-LlicenciaRecord $db ([pscustomobject]$rec))
}

# QUINS PDF VAN DARRERE D'UN INFORME. Funcio PURA (sobre la base ja carregada).
#
# Es busca l'informe PEL NOM DEL FITXER (sense la carpeta: l'usuari el pot haver
# mogut) a l'historial de totes les llicencies, i mana l'entrada MES NOVA. Si no
# hi es, o no porta adjunts, retorna una llista buida: no tots els informes en
# tenen, i els que no son de llicencia no hi son mai.
function Get-LlicenciaAdjuntsDeInforme($db, [string]$fitxer) {
    $fulla = [System.IO.Path]::GetFileNameWithoutExtension(([string]$fitxer).Replace('\', '/').Split('/')[-1])
    $millor = $null; $millorData = [datetime]::MinValue
    if ($null -eq $db) { return @() }
    foreach ($rec in @($db.Llicencies)) {
        $r = ConvertTo-Mapa $rec
        foreach ($h in @($r['Historial'])) {
            if ($null -eq $h) { continue }
            $hh = ConvertTo-Mapa $h
            $f = ([string]$hh['Fitxer']).Replace('\', '/').Split('/')[-1]
            if ([System.IO.Path]::GetFileNameWithoutExtension($f) -ine $fulla) { continue }
            $d = [datetime]::MinValue
            [void][datetime]::TryParse([string]$hh['Data'], [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::RoundtripKind, [ref]$d)
            if ($null -eq $millor -or $d -ge $millorData) { $millor = $hh; $millorData = $d }
        }
    }
    if ($null -eq $millor) { return @() }
    return [string[]]@(@($millor['Adjunts']) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { [string]$_ })
}

# La data d'actualitzacio d'una fitxa, en format llegible. PURA.
function Get-LlicenciaDataText($record) {
    if ($null -eq $record) { return '' }
    $r = ConvertTo-Mapa $record
    $d = [datetime]::MinValue
    if ([datetime]::TryParse([string]$r['Actualitzat'], [ref]$d)) { return $d.ToString('dd/MM/yyyy') }
    return ''
}

# El resum d'una fitxa per a la llista. PURA.
function Get-LlicenciaResum($record) {
    $r = ConvertTo-Mapa $record
    $nAb = @((ConvertTo-Mapa $r['Abans']).Keys | Where-Object { [bool](ConvertTo-Mapa ((ConvertTo-Mapa $r['Abans'])[$_]))['Marcat'] }).Count
    $nDe = @((ConvertTo-Mapa $r['Despres']).Keys | Where-Object { [bool](ConvertTo-Mapa ((ConvertTo-Mapa $r['Despres'])[$_]))['Marcat'] }).Count
    return [pscustomobject]@{
        IdGia     = [string]$r['IdGia']
        Titular   = [string]$r['Titular']
        Fase      = (_LlicFaseText ([string]$r['Fase']) ([bool]$r['ModSubst']))
        Data      = (Get-LlicenciaDataText $record)
        Punts     = ($nAb + $nDe)
        Informes  = @($r['Historial']).Count
    }
}

# La fase d'una fitxa tal com es llegeix a la llista: la d'una Modificacio
# Substancial L20/2009 porta "MS" davant (si no, es confon amb una llicencia).
# PURA.
function _LlicFaseText([string]$fase, [bool]$modSubst) {
    if ($modSubst -and -not [string]::IsNullOrWhiteSpace($fase)) { return ('MS ' + $fase) }
    return $fase
}

# EL BOTO "Generar" D'UNA FILA: amb que s'obre l'assistent. Funcio PURA.
#
# Retorna @{ Mns; ModSubst; Fase; Prov; Header } o $null:
#   Mns    = la fitxa es d'un informe curt (una modificacio o la Transmissio):
#            s'obre l'assistent de "Modificacio / Transmissio", no el de
#            Llicencia.
#   ModSubst = es una Modificacio Substancial L20/2009: tambe aquell
#            assistent, amb aquella opcio i la fase de llicencia ja triades.
#   Fase   = la de l'ultim informe, ja triada al Pas 1 (l'usuari la canvia alla
#            si toca la seguent: no es pot endevinar si ara va un altre
#            requeriment o el favorable).
#   Header = l'ID GIA i, per si l'Excel ja no porta l'activitat, el titular,
#            l'adreca, l'activitat i l'expedient de la fitxa. Get-HeaderData
#            -Cerca els torna a llegir de l'Excel, que mana perque es mes nou.
# La resta (documentacio, tecnic, projecte, condicions) ja la recupera
# l'assistent de la base per ID GIA, com quan s'hi arriba des del menu.
function Get-LlicenciaGenerarDades($record) {
    if ($null -eq $record) { return $null }
    $r = ConvertTo-Mapa $record
    $id = ([string]$r['IdGia']).Trim()
    if ([string]::IsNullOrWhiteSpace($id)) { return $null }
    $h = ConvertTo-Mapa $r['Header']
    $pre = [ordered]@{ ID_GIA = $id }
    foreach ($k in @(@{ H = 'TITULAR'; R = 'Titular' }, @{ H = 'ADRECA'; R = 'Adreca' },
                     @{ H = 'ACTIVITAT'; R = 'Activitat' }, @{ H = 'EXP_NUM'; R = '' })) {
        $v = [string]$h[[string]$k.H]
        if ([string]::IsNullOrWhiteSpace($v) -and $k.R) { $v = [string]$r[[string]$k.R] }
        if (-not [string]::IsNullOrWhiteSpace($v)) { $pre[[string]$k.H] = $v }
    }
    $fase = [string]$r['Fase']
    if ($fase -eq 'traspas') { $fase = 'trans' }   # el nom d'abans (octubre 2026)
    return @{
        Mns    = [bool](_MnsEsFase $fase)
        ModSubst = [bool]$r['ModSubst']
        Fase   = $fase
        Prov   = [bool]$r['EsProvisional']
        Header = $pre
    }
}

# ELS PUNTS DEL CATALEG amb els CAMPS que demana cadascun. Funcio PURA.
#
# PER QUE: la pantalla de consulta nomes sabia pintar les dades JA DESADES, o
# sigui que d'un punt que mai s'havia omplert no en sortia cap casella i no hi
# havia manera d'escriure-hi res (l'usuari nomes podia editar el punt de
# Compatibilitat, l'unic que tenia valors desats). Els noms dels camps surten
# del text "Es disposa..." del propi cataleg (_LlicCampsDelText), o sigui que
# si algu n'hi afegeix un a l'editor, aqui surt sol.
#
# Retorna @{ Abans = @(...); Despres = @(...) } amb @{ Clau; Titol; Camps }.
function Get-LlicenciaPuntsEditables($llic, $req1) {
    $out = [ordered]@{ Abans = @(); Despres = @() }
    if ($null -eq $llic) { return $out }
    $idx = _LlicIndexReq1 $req1
    foreach ($b in @(@{ P = 'Abans'; B = 'ABANS' }, @{ P = 'Despres'; B = 'DESPRES' })) {
        $llista = New-Object System.Collections.ArrayList
        $vistes = @{}
        # EL MATEIX ORDRE QUE L'INFORME: al bloc ABANS, primer els punts PROPIS
        # de Llicencia (la compatibilitat urbanistica) i despres els de REQ1
        # (Invoke-LlicenciaWizard: $st.AbansTots = PROPIS + ABANS). Abans aquests
        # dos punts no eren a la llista, i a la base de dades sortien al FINAL,
        # com a punts desconeguts i amb la clau interna ("#Annex II...") per nom.
        # Hi van tots dos (el d'Annex II i el de la provisional): aqui no se sap
        # quina llicencia es, i per defecte nomes es veuen els marcats.
        $punts = @((_LlicPuntsPerBloc $llic $idx ([string]$b.B) $req1).Punts)
        if ([string]$b.B -eq 'ABANS') { $punts = @((_LlicPuntsPerBloc $llic $idx 'PROPIS').Punts) + $punts }
        foreach ($p in $punts) {
            $clau = _LlicClauPunt $p
            if ($vistes.ContainsKey($clau)) { continue }
            $vistes[$clau] = $true
            [void]$llista.Add(@{
                Clau  = [string]$clau
                Titol = [string]$p.Titol
                Camps = @(_LlicCampsDelText $p.SiDisposa)
                # Per al filtre per marques i el color.
                El    = $p.Req1El
                Anc   = @((_ContenidorDeCataleg $req1 ([string]$p.Seccio)), $(if (-not [string]::IsNullOrWhiteSpace([string]$p.Subseccio)) { _ContenidorDeCataleg $req1 ([string]$p.Seccio) ([string]$p.Subseccio) }))
            })
        }
        $out[[string]$b.P] = $llista.ToArray()
    }
    return $out
}

# La memoria d'un bloc en hashtables plans i MODIFICABLES. El que ve del JSON
# son PSCustomObject i escriure-hi a sobre demanaria Add-Member a cada nivell.
function _LlicDbMemEditable($obj) {
    $out = @{}
    $m = ConvertTo-Mapa $obj
    foreach ($k in @($m.Keys)) {
        $e = ConvertTo-Mapa $m[$k]
        $vals = @{}
        foreach ($n in @((ConvertTo-Mapa $e['Valors']).Keys)) {
            $vals[[string]$n] = [string](ConvertTo-Mapa $e['Valors'])[$n]
        }
        $subs = @{}
        foreach ($n in @((ConvertTo-Mapa $e['Subs']).Keys)) {
            $subs[[string]$n] = [bool](ConvertTo-Mapa $e['Subs'])[$n]
        }
        $out[[string]$k] = @{
            Marcat = [bool]$e['Marcat']
            Estat  = [string]$e['Estat']
            Valors = $vals
            Subs   = $subs
        }
    }
    return $out
}

# ----------------------------------------------------------------------------
# PANTALLA DE CONSULTA (l'unica part que toca WinForms)
# ----------------------------------------------------------------------------
# Llistat de llicencies a l'esquerra i, a la dreta, el que se n'ha desat: els
# punts marcats de cada bloc amb les seves dades (Id Firmadoc, expedients...).
# Les dades son EDITABLES aqui mateix: quan una s'ha entrat malament, corregir-la
# aqui evita haver de refer l'informe per arreglar-la.
#
# S'hi entra pel xip "Dades" de la fila de Llicencia del menu principal.
function Show-LlicenciaDb {
    try { $db = Load-LlicenciaDb } catch {
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Base de dades de llic' + [char]0x00E8 + 'ncies', 'OK', 'Error') | Out-Null
        return $null
    }

    $form = _NewForm
    $form.Text = 'Base de dades de llic' + [char]0x00E8 + 'ncies'
    $form.ClientSize = New-Object System.Drawing.Size(1150, 660)
    $form.StartPosition = 'CenterScreen'
    $form.MinimumSize = New-Object System.Drawing.Size(930, 520)

    # Vegeu CLAUDE.md: les funcions de la pantalla van totes en un hashtable,
    # perque .GetNewClosure() nomes copia els locals i una closure que en cridi
    # una altra es quedaria amb $null.
    $fn = @{}
    # Pintat: l'ID GIA de la fitxa que hi ha al detall. Generar: el que torna la
    # pantalla quan es prem "Generar" (l'assistent l'obre Main, en tancar-la).
    $ui = @{ Busy = $false; Pintat = ''; Generar = $null }

    # ---- Esquerra: la llista ----------------------------------------------
    $panEsq = New-Object System.Windows.Forms.Panel
    $panEsq.Location = New-Object System.Drawing.Point(14, 66)
    $panEsq.Size = New-Object System.Drawing.Size(500, 520)
    $panEsq.Anchor = 'Top,Bottom,Left'
    [void]$form.Controls.Add($panEsq)

    $graella = New-Object System.Windows.Forms.DataGridView
    _StyleListGrid $graella          # posa Dock='Fill': ha d'anar DINS d'un panell
    $graella.ReadOnly = $true
    [void]$panEsq.Controls.Add($graella)
    foreach ($c in @(
        @{ N = 'IdGia';    T = 'ID GIA';  W = 70 },
        @{ N = 'Titular';  T = 'Titular'; W = 150 },
        @{ N = 'Fase';     T = 'Fase';    W = 95 },
        @{ N = 'Data';     T = 'Data';    W = 80 })) {
        $col = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
        $col.Name = [string]$c.N
        $col.HeaderText = [string]$c.T
        $col.Width = [int]$c.W
        [void]$graella.Columns.Add($col)
    }
    # UN BOTO A CADA FILA per fer l'informe seguent d'aquella activitat: obre
    # l'assistent (Llicencia o MNS/Transmissio, segons la fitxa) amb l'ID GIA ja
    # posat i la capcalera llegida de l'Excel. El titular s'emporta el que sobra
    # d'amplada (Fill): aixi el boto no queda mai tallat per la barra.
    $graella.Columns['Titular'].AutoSizeMode = 'Fill'
    $colGen = New-Object System.Windows.Forms.DataGridViewButtonColumn
    $colGen.Name = 'Generar'
    $colGen.HeaderText = 'Informe'
    $colGen.Text = 'Generar'
    $colGen.UseColumnTextForButtonValue = $true
    $colGen.Width = 72
    $colGen.FlatStyle = 'Flat'
    [void]$graella.Columns.Add($colGen)

    # ---- Dreta: el detall --------------------------------------------------
    $panDret = New-Object System.Windows.Forms.Panel
    $panDret.Location = New-Object System.Drawing.Point(526, 94)
    $panDret.Size = New-Object System.Drawing.Size(610, 492)
    $panDret.Anchor = 'Top,Bottom,Left,Right'
    $panDret.AutoScroll = $true
    $panDret.BorderStyle = 'FixedSingle'
    $panDret.BackColor = [System.Drawing.Color]::White
    [void]$form.Controls.Add($panDret)

    # Fila visible -> ID GIA (l'ordre de la graella pot no ser el de la base).
    $mapa = New-Object System.Collections.ArrayList

    $fn.Omple = {
        $ui.Busy = $true
        try {
            $graella.Rows.Clear()
            $mapa.Clear()
            $ordenades = @(@($db.Llicencies) | Sort-Object -Property @{ Expression = { [string]$_.Actualitzat }; Descending = $true })
            foreach ($r in $ordenades) {
                $res = Get-LlicenciaResum $r
                [void]$mapa.Add([string]$res.IdGia)
                [void]$graella.Rows.Add(@($res.IdGia, $res.Titular, $res.Fase, $res.Data))
            }
        } finally { $ui.Busy = $false }
    }.GetNewClosure()

    # ELS CONTROLS QUE S'ESTAN EDITANT: cadascun sap on va el seu valor.
    $edicions = New-Object System.Collections.ArrayList

    # EL CATALEG, per saber QUINS punts hi ha i QUINS camps demana cadascun.
    # Sense aixo la pantalla nomes sabia pintar el que ja estava desat i no hi
    # havia manera d'omplir un punt per primera vegada.
    $cat = $null
    try {
        $req1 = Get-ParsedCataleg -path (Join-Path $EstructuralsDir 'REQ1.json')
        $cat = Get-LlicenciaPuntsEditables (Read-LlicCataleg) $req1
    } catch { $cat = $null }

    $chkTots = New-Object System.Windows.Forms.CheckBox
    $chkTots.Location = New-Object System.Drawing.Point(526, 592)
    $chkTots.AutoSize = $true
    $chkTots.Anchor = 'Bottom,Left'
    $chkTots.Text = 'Mostra TOTS els punts del cat' + [char]0x00E0 + 'leg (no nom' + [char]0x00E9 + 's els marcats)'
    [void]$form.Controls.Add($chkTots)

    $fn.Pinta = {
        param($idGia)
        $panDret.Controls.Clear()
        $edicions.Clear()
        $ui.Pintat = ''
        $rec = Get-LlicenciaRecord $db ([string]$idGia)
        if ($null -ne $rec) { $ui.Pintat = [string]$idGia }
        if ($null -eq $rec) {
            # Mai en silenci: si no es troba la fitxa, que es vegi.
            $avis = New-Object System.Windows.Forms.Label
            $avis.Location = New-Object System.Drawing.Point(10, 10)
            $avis.AutoSize = $true
            $avis.ForeColor = [System.Drawing.Color]::DimGray
            $avis.Text = 'Tria una llic' + [char]0x00E8 + 'ncia de la llista.'
            [void]$panDret.Controls.Add($avis)
            return
        }
        $panDret.SuspendLayout()
        $y = 10

        $lb = New-Object System.Windows.Forms.Label
        $lb.Location = New-Object System.Drawing.Point(10, $y)
        $lb.MaximumSize = New-Object System.Drawing.Size(560, 0)
        $lb.AutoSize = $true
        $lb.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
        $lb.Text = ('ID GIA ' + [string]$rec.IdGia + '  ' + [char]0x00B7 + '  ' + [string]$rec.Titular)
        [void]$panDret.Controls.Add($lb)
        $y += [Math]::Max(24, $lb.PreferredHeight + 4)

        $lb2 = New-Object System.Windows.Forms.Label
        $lb2.Location = New-Object System.Drawing.Point(10, $y)
        $lb2.MaximumSize = New-Object System.Drawing.Size(560, 0)
        $lb2.AutoSize = $true
        $lb2.ForeColor = [System.Drawing.Color]::DimGray
        $lb2.Text = ([string]$rec.Activitat + '  ' + [char]0x00B7 + '  ' + [string]$rec.Adreca +
                     "`n" + 'Fase: ' + (_LlicFaseText ([string]$rec.Fase) ([bool]$rec.ModSubst)) + '   Actualitzat: ' + (Get-LlicenciaDataText $rec) +
                     '   Informes: ' + @($rec.Historial).Count)
        [void]$panDret.Controls.Add($lb2)
        $y += [Math]::Max(24, $lb2.PreferredHeight + 12)

        # ---- DOCUMENTACIO PROJECTE ------------------------------------------
        # VA LA PRIMERA, com a l'informe: qui ha signat el projecte, amb quin
        # numero de col-legiat i quins documents, amb el seu Id Firmadoc. Abans
        # sortia al final i com a TEXT: no s'hi podia tocar res.
        $lbPr = New-Object System.Windows.Forms.Label
        $lbPr.Location = New-Object System.Drawing.Point(10, $y)
        $lbPr.AutoSize = $true
        $lbPr.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
        $lbPr.Text = 'Documentaci' + [char]0x00F3 + ' PROJECTE'
        [void]$panDret.Controls.Add($lbPr)
        $y += 24

        $tec = ConvertTo-Mapa $rec.Tecnic
        foreach ($c in @(
            @{ K = 'Tecnic';  L = 'T' + [char]0x00E8 + 'cnic redactor:' },
            @{ K = 'NumCol';  L = 'N' + [char]0x00FA + 'm. col' + [char]0x00B7 + 'legiat:' },
            @{ K = 'Collegi'; L = 'Col' + [char]0x00B7 + 'legi:' },
            @{ K = 'Data';    L = 'Data de signatura:' })) {
            $lbT = New-Object System.Windows.Forms.Label
            $lbT.Location = New-Object System.Drawing.Point(20, ($y + 3))
            $lbT.Size = New-Object System.Drawing.Size(170, 20)
            $lbT.Text = [string]$c.L
            [void]$panDret.Controls.Add($lbT)
            $tbT = New-Object System.Windows.Forms.TextBox
            $tbT.Location = New-Object System.Drawing.Point(195, $y)
            $tbT.Size = New-Object System.Drawing.Size(360, 22)
            $tbT.Text = [string]$tec[[string]$c.K]
            [void]$panDret.Controls.Add($tbT)
            [void]$edicions.Add(@{ Ctrl = $tbT; Tipus = 'tecnic'; Nom = [string]$c.K })
            $y += 26
        }

        $docsRec = ConvertTo-Mapa $rec.TecnicDocs
        foreach ($d in @(_LlicDocsSignats)) {
            $e = ConvertTo-Mapa $docsRec[[string]$d]
            $cbD = New-Object System.Windows.Forms.CheckBox
            $cbD.Location = New-Object System.Drawing.Point(20, ($y + 2))
            $cbD.Size = New-Object System.Drawing.Size(120, 22)
            $cbD.Text = [string]$d
            $cbD.Checked = [bool]$e['Marcat']
            [void]$panDret.Controls.Add($cbD)
            [void]$edicions.Add(@{ Ctrl = $cbD; Tipus = 'docmarcat'; Nom = [string]$d })
            $lbI = New-Object System.Windows.Forms.Label
            $lbI.Location = New-Object System.Drawing.Point(148, ($y + 5))
            $lbI.Size = New-Object System.Drawing.Size(80, 20)
            $lbI.ForeColor = [System.Drawing.Color]::DimGray
            $lbI.Font = New-Object System.Drawing.Font('Segoe UI', 8)
            $lbI.Text = 'Id Firmadoc'
            [void]$panDret.Controls.Add($lbI)
            $tbI = New-Object System.Windows.Forms.TextBox
            $tbI.Location = New-Object System.Drawing.Point(232, $y)
            $tbI.Size = New-Object System.Drawing.Size(323, 22)
            $tbI.Text = [string]$e['Id']
            [void]$panDret.Controls.Add($tbI)
            [void]$edicions.Add(@{ Ctrl = $tbI; Tipus = 'docid'; Nom = [string]$d })
            $y += 26
        }
        $y += 10

        $tots = [bool]$chkTots.Checked
        $marques = Get-FiltreMarques
        foreach ($bloc in @(
            @{ Prop = 'Abans';   Titol = 'Documentaci' + [char]0x00F3 + ' ABANS de la resoluci' + [char]0x00F3 },
            @{ Prop = 'Despres'; Titol = 'Documentaci' + [char]0x00F3 + ' DESPR' + [char]0x00C9 + 'S de la resoluci' + [char]0x00F3 })) {
            $mem = _LlicDbMemEditable $rec.($bloc.Prop)

            # L'ORDRE ES EL DEL CATALEG; el que nomes es a la memoria (punts que
            # ja no hi son, o llegits d'un informe anterior) va al final, que
            # perdre'l de vista seria perdre'l.
            $fila = New-Object System.Collections.ArrayList
            $vistes = @{}
            $delCat = if ($null -ne $cat) { @($cat[[string]$bloc.Prop]) } else { @() }
            foreach ($c in $delCat) {
                $vistes[[string]$c.Clau] = $true
                [void]$fila.Add(@{ Clau = [string]$c.Clau; Titol = [string]$c.Titol; Camps = @($c.Camps); El = $c.El; Anc = $c.Anc })
            }
            foreach ($k in @($mem.Keys | Sort-Object)) {
                if ($vistes.ContainsKey([string]$k)) { continue }
                [void]$fila.Add(@{ Clau = [string]$k; Titol = ''; Camps = @() })
            }

            $capcalera = $false
            foreach ($f in $fila) {
                $clau = [string]$f.Clau
                $e = if ($mem.ContainsKey($clau)) { $mem[$clau] } else { @{ Marcat = $false; Estat = ''; Valors = @{} } }
                $marcat = [bool]$e['Marcat']
                if (-not $tots -and -not $marcat) { continue }
                if (-not $marcat -and -not (_PassaFiltreMarques $f.El $f.Anc $marques)) { continue }

                if (-not $capcalera) {
                    $capcalera = $true
                    $lbB = New-Object System.Windows.Forms.Label
                    $lbB.Location = New-Object System.Drawing.Point(10, $y)
                    $lbB.AutoSize = $true
                    $lbB.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
                    $lbB.Text = [string]$bloc.Titol
                    [void]$panDret.Controls.Add($lbB)
                    $y += 24
                }

                # MARCAT: la casella diu si el punt surt o no a l'informe.
                $cb = New-Object System.Windows.Forms.CheckBox
                $cb.Location = New-Object System.Drawing.Point(20, $y)
                $cb.MaximumSize = New-Object System.Drawing.Size(400, 0)
                $cb.AutoSize = $true
                $cb.Checked = $marcat
                switch ((_ClasseMarca $f.El $f.Anc).Classe) { 'favorit' { $cb.ForeColor = _ColorFavorit } 'nousat' { $cb.ForeColor = _ColorNoUsat } }
                $cb.Text = if ([string]::IsNullOrWhiteSpace([string]$f.Titol)) { $clau } else { [string]$f.Titol }
                [void]$panDret.Controls.Add($cb)
                [void]$edicions.Add(@{ Ctrl = $cb; Prop = [string]$bloc.Prop; Clau = $clau; Tipus = 'marcat' })

                # ESTAT: es disposa / no es disposa del document.
                $cbo = New-Object System.Windows.Forms.ComboBox
                $cbo.Location = New-Object System.Drawing.Point(425, ($y - 2))
                $cbo.Size = New-Object System.Drawing.Size(130, 22)
                $cbo.DropDownStyle = 'DropDownList'
                [void]$cbo.Items.Add('no es disposa')
                [void]$cbo.Items.Add('es disposa')
                $cbo.SelectedIndex = if ([string]$e['Estat'] -eq 'si') { 1 } else { 0 }
                [void]$panDret.Controls.Add($cbo)
                [void]$edicions.Add(@{ Ctrl = $cbo; Prop = [string]$bloc.Prop; Clau = $clau; Tipus = 'estat' })
                $y += [Math]::Max(24, $cb.PreferredHeight + 4)

                # ELS CAMPS: els del cataleg (Id Firmadoc, Expedient...) MES els
                # que ja estiguessin desats encara que el text ja no els demani.
                $vals = $e['Valors']
                $noms = New-Object System.Collections.ArrayList
                foreach ($n in @($f.Camps)) { if (-not $noms.Contains([string]$n)) { [void]$noms.Add([string]$n) } }
                foreach ($n in @($vals.Keys | Sort-Object)) { if (-not $noms.Contains([string]$n)) { [void]$noms.Add([string]$n) } }
                foreach ($nom in $noms) {
                    $lbN = New-Object System.Windows.Forms.Label
                    $lbN.Location = New-Object System.Drawing.Point(40, ($y + 3))
                    $lbN.Size = New-Object System.Drawing.Size(150, 20)
                    $lbN.Text = [string]$nom + ':'
                    [void]$panDret.Controls.Add($lbN)
                    $tb = New-Object System.Windows.Forms.TextBox
                    $tb.Location = New-Object System.Drawing.Point(195, $y)
                    $tb.Size = New-Object System.Drawing.Size(360, 22)
                    $tb.Text = [string]$vals[[string]$nom]
                    [void]$panDret.Controls.Add($tb)
                    [void]$edicions.Add(@{ Ctrl = $tb; Prop = [string]$bloc.Prop; Clau = $clau; Tipus = 'valor'; Nom = [string]$nom })
                    $y += 26
                }
                $y += 6
            }
            if ($capcalera) { $y += 8 }
        }
        # La RESTA del que es recorda: sense aixo la fitxa semblava buida encara
        # que hi hagues mitja llicencia desada.
        $altres = New-Object System.Collections.ArrayList
        $nProj = @($rec.ProjKeys).Count
        if ($nProj -gt 0) { [void]$altres.Add('Punts del projecte triats: ' + $nProj) }
        $actC = @(@($rec.CondicionsActors) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
        if ($actC.Count -gt 0) {
            [void]$altres.Add('Condicions de: ' + ($actC -join ', '))
        } elseif (-not [string]::IsNullOrWhiteSpace([string]$rec.Condicions)) {
            # Fitxes d'abans de la casella: hi havia el text de les condicions.
            $c = [string]$rec.Condicions
            if ($c.Length -gt 200) { $c = $c.Substring(0, 200) + [char]0x2026 }
            [void]$altres.Add('Condicions: ' + $c)
        }
        foreach ($h in @($rec.Historial)) {
            $hh = ConvertTo-Mapa $h
            [void]$altres.Add('Informe generat: ' + [string]$hh['Fase'] + '  ' + [char]0x00B7 + '  ' +
                              (Split-Path -Leaf ([string]$hh['Fitxer'])))
        }
        if ($altres.Count -gt 0) {
            $lbA = New-Object System.Windows.Forms.Label
            $lbA.Location = New-Object System.Drawing.Point(10, $y)
            $lbA.AutoSize = $true
            $lbA.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
            $lbA.Text = 'La resta de l' + [char]0x2019 + 'informe'
            [void]$panDret.Controls.Add($lbA)
            $y += 24
            foreach ($t in $altres) {
                $lbT = New-Object System.Windows.Forms.Label
                $lbT.Location = New-Object System.Drawing.Point(20, $y)
                $lbT.MaximumSize = New-Object System.Drawing.Size(550, 0)
                $lbT.AutoSize = $true
                $lbT.Text = [string]$t
                [void]$panDret.Controls.Add($lbT)
                $y += [Math]::Max(20, $lbT.PreferredHeight + 3)
            }
            $y += 8
        }
        if ($edicions.Count -eq 0 -and $altres.Count -eq 0) {
            $buit = New-Object System.Windows.Forms.Label
            $buit.Location = New-Object System.Drawing.Point(10, $y)
            $buit.AutoSize = $true
            $buit.ForeColor = [System.Drawing.Color]::DimGray
            $buit.Text = ("D'aquesta llic" + [char]0x00E8 + 'ncia no se n' + [char]0x2019 + 'ha desat cap dada de documentaci' + [char]0x00F3 +
                          '. Marca "Mostra TOTS els punts" per posar-n' + [char]0x2019 + 'hi.')
            [void]$panDret.Controls.Add($buit)
        }
        $panDret.ResumeLayout()
    }.GetNewClosure()

    # Escriu a la fitxa el que s'hagi canviat als controls i ho desa. El bloc es
    # torna a construir SENCER (les fitxes venen del JSON com a PSCustomObject i
    # escriure-hi a dins demanaria Add-Member a cada nivell).
    $fn.Desa = {
        param($idGia)
        $rec = Get-LlicenciaRecord $db ([string]$idGia)
        if ($null -eq $rec) { return 0 }
        $canvis = 0
        $mems = @{}
        foreach ($prop in @('Abans','Despres')) { $mems[$prop] = _LlicDbMemEditable $rec.$prop }
        # La documentacio del projecte va a part (no es un bloc de punts).
        $tecNou = @{}
        foreach ($k in @((ConvertTo-Mapa $rec.Tecnic).Keys)) { $tecNou[[string]$k] = [string](ConvertTo-Mapa $rec.Tecnic)[$k] }
        $docsNous = @{}
        foreach ($k in @((ConvertTo-Mapa $rec.TecnicDocs).Keys)) {
            $e = ConvertTo-Mapa ((ConvertTo-Mapa $rec.TecnicDocs)[$k])
            $docsNous[[string]$k] = @{ Marcat = [bool]$e['Marcat']; Id = [string]$e['Id'] }
        }
        $tocaProjecte = $false
        # LA DOCUMENTACIO DEL PROJECTE, PRIMER. Va amb 'if' i no amb un 'switch':
        # dins d'un switch, 'continue' NO continua el foreach de fora (nomes surt
        # del switch), i llavors aquestes entrades caurien al codi dels blocs de
        # punts -que no tenen- i petarien.
        foreach ($ed in $edicions) {
            $tp = [string]$ed.Tipus
            if ($tp -eq 'tecnic') {
                $nou = [string]$ed.Ctrl.Text
                if ([string]$tecNou[[string]$ed.Nom] -ne $nou) { $tecNou[[string]$ed.Nom] = $nou; $canvis++; $tocaProjecte = $true }
                continue
            }
            if ($tp -eq 'docmarcat' -or $tp -eq 'docid') {
                if (-not $docsNous.ContainsKey([string]$ed.Nom)) { $docsNous[[string]$ed.Nom] = @{ Marcat = $false; Id = '' } }
                if ($tp -eq 'docmarcat') {
                    $nou = [bool]$ed.Ctrl.Checked
                    if ([bool]$docsNous[[string]$ed.Nom]['Marcat'] -ne $nou) { $docsNous[[string]$ed.Nom]['Marcat'] = $nou; $canvis++; $tocaProjecte = $true }
                } else {
                    $nou = ([string]$ed.Ctrl.Text).Trim()
                    if ([string]$docsNous[[string]$ed.Nom]['Id'] -ne $nou) { $docsNous[[string]$ed.Nom]['Id'] = $nou; $canvis++; $tocaProjecte = $true }
                }
                continue
            }
            $mem = $mems[[string]$ed.Prop]
            $clau = [string]$ed.Clau
            if (-not $mem.ContainsKey($clau)) {
                $mem[$clau] = @{ Marcat = $false; Estat = ''; Valors = @{}; Subs = @{} }
            }
            $e = $mem[$clau]
            switch ([string]$ed.Tipus) {
                'marcat' {
                    $nou = [bool]$ed.Ctrl.Checked
                    if ([bool]$e['Marcat'] -ne $nou) { $e['Marcat'] = $nou; $canvis++ }
                }
                'estat' {
                    $nou = if ([int]$ed.Ctrl.SelectedIndex -eq 1) { 'si' } else { 'no' }
                    if ([string]$e['Estat'] -ne $nou) { $e['Estat'] = $nou; $canvis++ }
                }
                'valor' {
                    $nou = [string]$ed.Ctrl.Text
                    $ara = [string]$e['Valors'][[string]$ed.Nom]
                    if ($ara -ne $nou) { $e['Valors'][[string]$ed.Nom] = $nou; $canvis++ }
                }
            }
        }
        if ($canvis -gt 0) {
            foreach ($prop in @('Abans','Despres')) {
                Add-Member -InputObject $rec -NotePropertyName $prop `
                    -NotePropertyValue (ConvertTo-LlicenciaMemoria $mems[$prop]) -Force
            }
            if ($tocaProjecte) {
                $tecOrd = [ordered]@{}
                foreach ($k in @('Tecnic','NumCol','Collegi','Data')) { $tecOrd[$k] = [string]$tecNou[$k] }
                Add-Member -InputObject $rec -NotePropertyName 'Tecnic' -NotePropertyValue $tecOrd -Force
                Add-Member -InputObject $rec -NotePropertyName 'TecnicDocs' `
                    -NotePropertyValue (ConvertTo-LlicenciaDocs $docsNous) -Force
            }
            # Damunt del que hi ha ARA al disc: la finestra pot fer estona que
            # es oberta i un altre PC pot haver-hi desat una altra llicencia.
            $ara = Load-LlicenciaDb
            [void](Set-LlicenciaRecord $ara $rec)
            Save-LlicenciaDb $ara
        }
        return $canvis
    }.GetNewClosure()

    # QUINA FILA HI HA TRIADA. Mira CurrentRow i, si no n'hi ha, les
    # seleccionades: posar '.Selected = $true' a ma NO mou el CurrentRow, i la
    # pantalla es quedava sense saber quina fila mirar.
    $fn.IdTriat = {
        $i = $graella.CurrentRow
        if ($null -eq $i -and @($graella.SelectedRows).Count -gt 0) { $i = @($graella.SelectedRows)[0] }
        if ($null -eq $i -or $i.Index -lt 0 -or $i.Index -ge $mapa.Count) { return '' }
        return [string]$mapa[$i.Index]
    }.GetNewClosure()

    $graella.add_SelectionChanged({
        if ($ui.Busy) { return }
        & $fn.Pinta (& $fn.IdTriat)
    }.GetNewClosure())
    # ...i tambe al clic: si la fila JA estava seleccionada, SelectionChanged no
    # es dispara i el detall no es tornava a pintar mai.
    # El clic al boto "Generar" NO repinta: el detall ja es el d'aquella fila (el
    # clic l'ha seleccionada) i repintar-lo esborraria el que s'hi estigues
    # escrivint abans de desar-ho.
    $graella.add_CellClick({
        param($s, $e)
        if ($ui.Busy) { return }
        if ($e.ColumnIndex -eq $colGen.Index -and [string](& $fn.IdTriat) -eq [string]$ui.Pintat) { return }
        & $fn.Pinta (& $fn.IdTriat)
    }.GetNewClosure())

    $graella.add_CellContentClick({
        param($s, $e)
        if ($ui.Busy -or $e.RowIndex -lt 0 -or $e.ColumnIndex -ne $colGen.Index) { return }
        if ($e.RowIndex -ge $mapa.Count) { return }
        $id = [string]$mapa[$e.RowIndex]
        # EL QUE S'HAGI ESCRIT AL DETALL I NO S'HAGI DESAT, ES DESA: l'assistent
        # llegeix la fitxa de la base, i generar l'informe sense els Id Firmadoc
        # que s'acaben d'escriure seria el pitjor que podria passar.
        if ($id -eq [string]$ui.Pintat) {
            try { [void](& $fn.Desa $id) } catch {
                [System.Windows.Forms.MessageBox]::Show(
                    ("No s'han pogut desar els canvis de la fitxa:`n`n" + $_.Exception.Message),
                    'Base de dades', 'OK', 'Error') | Out-Null
                return
            }
        }
        $gen = Get-LlicenciaGenerarDades (Get-LlicenciaRecord $db $id)
        if ($null -eq $gen) { return }
        $ui.Generar = $gen
        $form.Close()
    }.GetNewClosure())

    # La PRIMERA fila: cal moure-hi el CurrentCell (no nomes .Selected), si no
    # CurrentRow es queda a $null i el detall surt buit.
    # Canviar el filtre ha de repintar el detall.
    # ABANS ES DESA el que s'hi hagi escrit (com fa "Generar"): repintar ho
    # llegeix de la fitxa, i canviar de vista no ha de fer perdre res.
    $fn.Repinta = {
        if ($ui.Busy) { return }
        $id = & $fn.IdTriat
        if (-not [string]::IsNullOrWhiteSpace($id) -and $id -eq [string]$ui.Pintat) {
            try { [void](& $fn.Desa $id) } catch {
                [System.Windows.Forms.MessageBox]::Show(
                    ("No s'han pogut desar els canvis de la fitxa:`n`n" + $_.Exception.Message),
                    'Base de dades', 'OK', 'Error') | Out-Null
                return
            }
        }
        & $fn.Pinta $id
    }.GetNewClosure()
    # El filtre per marques nomes te sentit amb TOTS els punts: sense, nomes hi
    # ha els marcats, que es veuen sempre.
    $panMarques = Add-FiltreMarques $form 526 66 { & $fn.Repinta }.GetNewClosure()
    $panMarques.Enabled = [bool]$chkTots.Checked
    $chkTots.add_CheckedChanged({ $panMarques.Enabled = [bool]$chkTots.Checked; & $fn.Repinta }.GetNewClosure())

    $fn.TriaPrimera = {
        if ($graella.Rows.Count -le 0) { $panDret.Controls.Clear(); return }
        try { $graella.CurrentCell = $graella.Rows[0].Cells[0] } catch { }
        $graella.Rows[0].Selected = $true
        & $fn.Pinta (& $fn.IdTriat)
    }.GetNewClosure()

    [void](& $fn.Omple)
    [void](& $fn.TriaPrimera)
    # El detall es torna a pintar quan la finestra ja te handle: abans de
    # mostrar-la, el CurrentCell encara pot no estar posat.
    $form.add_Shown({ & $fn.TriaPrimera }.GetNewClosure())

    # ---- Botons ------------------------------------------------------------
    $peu = _AddPeuBotons $form @(
        @{ Nom = 'Tancar'; Text = 'Tancar'; Clic = { $form.Close() }.GetNewClosure() },
        @{ Nom = 'Esborra'; Text = 'Esborrar la fitxa' }) @(
        @{ Nom = 'Desa'; Text = 'Desar els canvis'; Estil = 'primari' }) 606 -Ancorat
    $btnDesa = $peu.Desa; $btnEsb = $peu.Esborra
    $btnDesa.add_Click({
        $id = & $fn.IdTriat
        if ([string]::IsNullOrWhiteSpace($id)) { return }
        $n = & $fn.Desa $id
        $msg = if ($n -gt 0) { "S'han desat $n canvi(s)." } else { 'No hi havia res per canviar.' }
        [System.Windows.Forms.MessageBox]::Show($msg, 'Base de dades', 'OK', 'Information') | Out-Null
    }.GetNewClosure())

    $btnEsb.add_Click({
        $id = & $fn.IdTriat
        if ([string]::IsNullOrWhiteSpace($id)) { return }
        $r = [System.Windows.Forms.MessageBox]::Show(
            ("Segur que vols esborrar les dades desades de l'ID GIA " + $id + "?`n`n" +
             "Els informes ja generats NO es toquen; nomes es perd la memoria per al proper."),
            'Esborrar', 'YesNo', 'Warning')
        if ($r -ne 'Yes') { return }
        try {
            $ara = Load-LlicenciaDb
            [void](Remove-LlicenciaRecord $ara $id)
            Save-LlicenciaDb $ara
        } catch {
            [System.Windows.Forms.MessageBox]::Show(("No s'ha pogut esborrar:`n`n" + $_.Exception.Message), 'Esborrar', 'OK', 'Error') | Out-Null
            return
        }
        [void](Remove-LlicenciaRecord $db $id)
        & $fn.Omple
        $panDret.Controls.Clear()
        & $fn.TriaPrimera
    }.GetNewClosure())

    [void](_AddBrandHeader $form ('Base de dades de llic' + [char]0x00E8 + 'ncies') `
            ('El que es recorda de cada activitat per als informes seg' + [char]0x00FC + 'ents') 56)
    [void]$form.ShowDialog()
    $form.Dispose()
    # $null si s'ha tancat sense prem "Generar".
    return $ui.Generar
}
