#requires -Version 5.1
<#
  Eina "Revisar requeriments": les decisions (PURES; es proven a Linux). La
  finestra i la xarxa son a Revisio.ps1.

  Peticio de l'usuari (setembre 2026): una eina per mantenir el programa al dia
  que miri si la normativa dels requeriments encara es vigent, si els enllacos
  funcionen, si cal baixar normativa nova que substitueixi l'anterior i si tots
  els requeriments tenen la fitxa d'informacio (la i): n'hi va afegint de nous i
  no sempre la porten.

  QUE ES DERIVA D'ON:
    - la vigencia, de la pagina de cada norma (BOE: el text de la pagina;
      sense text consolidat, les "Referencias posteriores" de l'analisi);
      del Portal Juridic i el DOGC, primer les DADES OBERTES de la Generalitat
      (desembre 2026) i, si no la recullen, l'etiqueta VIGENT / DEROGAT del
      costat del titol, que es munta amb JavaScript i per aixo es llegeix del
      DOM de l'Edge;
    - la norma que la substitueix, del mateix BOE ("... por el Real Decreto X
      (Ref. BOE-A-...)");
    - els punts que la citen, de _NormativaPuntsReq1 (NormativaDades.ps1).
  Cap d'aquestes coses canvia REQ1 tota sola: l'informe diu que cal fer i on.
#>

# El text d'una pagina, sense etiquetes ni scripts. PURA.
function _RevTextDeHtml([string]$html) {
    if ([string]::IsNullOrWhiteSpace($html)) { return '' }
    $t = [regex]::Replace($html, '(?is)<(script|style)\b.*?</\1>', ' ')
    $t = [regex]::Replace($t, '<[^>]+>', ' ')
    $t = [System.Net.WebUtility]::HtmlDecode($t)
    return ($t -replace '\s+', ' ').Trim()
}

# La DATA en que fa efecte una derogacio, del text del BOE ("con efectos de 2
# enero de 2027", "con efectos desde el 1 de julio de 2027"). PURA. Torna
# 'AAAA-MM-DD' o '' si no n'hi ha.
function _RevDataEfecte([string]$text) {
    $n = [regex]::Match([string]$text, '(?i)\bcon\s+efectos?\s+(?:desde\s+)?(?:del?\s+|el\s+)?(\d{1,2})/(\d{1,2})/(\d{4})')
    # [datetime]::new i no Get-Date: Get-Date -Day 31 -Month 2 no peta, passa
    # al 3 de marc (mesurat).
    if ($n.Success) { try { return ((New-Object DateTime ([int]$n.Groups[3].Value), ([int]$n.Groups[2].Value), ([int]$n.Groups[1].Value)).ToString('yyyy-MM-dd')) } catch { return '' } }
    $m = [regex]::Match([string]$text, '(?i)\bcon\s+efectos?\s+(?:desde\s+|a\s+partir\s+)?(?:del?\s+|el\s+)?(\d{1,2})\s+(?:de\s+)?(enero|febrero|marzo|abril|mayo|junio|julio|agosto|se(?:p)?tiembre|octubre|noviembre|diciembre)\s+de\s+(\d{4})')
    if (-not $m.Success) { return '' }
    $mesos = @{ enero = 1; febrero = 2; marzo = 3; abril = 4; mayo = 5; junio = 6; julio = 7; agosto = 8; septiembre = 9; setiembre = 9; octubre = 10; noviembre = 11; diciembre = 12 }
    try { return ((New-Object DateTime ([int]$m.Groups[3].Value), ([int]$mesos[$m.Groups[2].Value.ToLowerInvariant()]), ([int]$m.Groups[1].Value)).ToString('yyyy-MM-dd')) } catch { return '' }
}

# Una derogacio que encara NO fa efecte (desembre 2026: el RD 115/2017 i el RD
# 830/2010 surten "derogats" al BOE, pero amb efectes del 2027: avui encara
# manen). PURA.
function _RevDerogacioPrevista($v, [datetime]$avui) {
    if ($null -eq $v -or [string]$v.Estat -ne 'derogada' -or -not [string]$v.Efecte) { return $false }
    try { return ([datetime]::ParseExact([string]$v.Efecte, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture) -gt $avui.Date) } catch { return $false }
}

# La norma que la substitueix ja es a la normativa i algun cataleg la cita
# ($normes: les actives, Get-NormativaActives). PURA. Es compara el numero
# ("1066/2026"): el nom ve del BOE en castella i l'Id de la normativa, no.
function _RevSubstitutaCitada($v, $normes) {
    $m = [regex]::Match([string]$v.Substituta, '\b(\d{1,4}/\d{4})\b')
    if (-not $m.Success) { return $false }
    foreach ($e in @($normes)) { if ($null -ne $e -and ([string]$e.Num).Trim() -eq $m.Groups[1].Value) { return $true } }
    return $false
}

# El tros de text des de la marca fins al "Ref. BOE-A-..." que la tanca (la
# frase sencera, sense el que hi ha al davant): abans eren 260 caracters a
# partir de 40 abans de la marca, i a l'Excel sortia "ANEXO V ANEXO VI Norma
# derogada..." tallat a mitja paraula. PURA.
function _RevFraseFinsRef([string]$t, [int]$ini) {
    $resta = $t.Substring($ini)
    $fi = [regex]::Match($resta, '(?i)Ref\.\s*BOE-A-\d{4}-\d+\)?\.?')
    if ($fi.Success -and $fi.Index -lt 600) { return $resta.Substring(0, $fi.Index + $fi.Length).Trim() }
    return $resta.Substring(0, [Math]::Min(260, $resta.Length)).Trim()
}

# VIGENT O DEROGADA, segons la pagina del BOE. PURA. Torna @{ Estat; Detall;
# Substituta; SubstitutaId; Efecte }. Estat: 'vigent' | 'derogada' | '?' (no es
# veu clar: val mes dir-ho que endevinar-ho). Efecte: 'AAAA-MM-DD' si la
# derogacio porta data. Una derogacio PARCIAL ("se deroga el art. 5") no fa
# derogada la norma.
function _RevEstatBoe([string]$html) {
    $t = _RevTextDeHtml $html
    $out = @{ Estat = '?'; Detall = ''; Substituta = ''; SubstitutaId = ''; Efecte = '' }
    if (-not $t) { return $out }
    # NOMES les marques d'ESTAT de la pagina: la capcalera "Norma derogada, con
    # efectos de..." i l'etiqueta "[Disposicion derogada]" del costat del titol.
    # Abans es buscava "norma anulada" o "fue derogada por" a TOT el text, i el
    # preambul en parla sovint d'ALTRES normes ("la version de la norma anulada",
    # "la Directiva 95/16/CE fue derogada por..."): el REBT, el reglament del gas,
    # el d'alta tensio i el d'ascensors sortien derogats (octubre 2026).
    # "Norma declarada inconstitucional y nula" (desembre 2026: la Llei
    # 13/2017 del cannabis; abans sortia vigent pel "texto consolidado").
    $derog = [regex]::Match($t, '(?i)\bnorma\s+declarada\s+inconstitucional\b|\bnorma\s+(derogada|anulada)\s*,?\s+con\s+efectos\b|\[\s*disposici[oó]n\s+(derogada|anulada)\s*\]|\bestado\s*:?\s*derogad[ao]\b')
    $ini = -1
    if ($derog.Success) { $ini = $derog.Index }
    else {
        # SENSE TEXT CONSOLIDAT (desembre 2026: el RD 1562/1998 i el RD
        # 1002/2002 sortien "la pagina del BOE no diu l'estat"): el BOE porta
        # a doc.php, que no te capcalera d'estat. L'analisi del final hi posa
        # les "Referencias posteriores", i una derogacio SENCERA hi surt com
        # "SE DEROGA, por..." / "SE DEROGA con efectos..." (la parcial: "SE
        # DEROGA el art. ..."). En MAJUSCULES: es el verb de l'analisi, no el
        # del text de la norma.
        $an = [regex]::Match($t, "AN[AÁ]LISIS\b")
        if ($an.Success) {
            $sd = [regex]::Match($t.Substring($an.Index), 'SE DEROGA(?:\s*,|\s+por\b|\s+con\s+efectos\b)')
            if ($sd.Success) { $ini = $an.Index + $sd.Index }
            elseif ($t -notmatch '(?i)\b(estado|situaci[oó]n)\s*:?\s*vigente\b|\bnorma\s+vigente\b|texto consolidado') {
                $out.Estat = 'vigent'
                $out.Detall = "Text no consolidat: l'anàlisi del BOE no en recull cap derogació."
                return $out
            }
        }
    }
    if ($ini -ge 0) {
        $out.Estat = 'derogada'
        $out.Detall = _RevFraseFinsRef $t $ini
        $out.Efecte = _RevDataEfecte $out.Detall
        # La que la substitueix: primer dins de la frase ("... del Real Decreto
        # 1066/2026, de 26 de noviembre. Ref. BOE-A-2026-24928", sense
        # parentesi); nomes si no hi es, mes enlla.
        $pPar = '(?i)\bpor\s+(?:el\s+|la\s+)?(.{5,200}?)\s*\(Ref\.\s*(BOE-A-\d{4}-\d+)\)'
        $sub = [regex]::Match($out.Detall, $pPar)
        if (-not $sub.Success) { $sub = [regex]::Match($out.Detall, '(?i)\b((?:Real Decreto(?:-ley| Legislativo)?|Ley(?: Org[a\u00E1]nica)?|Orden|Decreto)\s+[\w/.-]+\d(?:,\s*de\s+\d{1,2}\s+de\s+[a-z\u00E9]+)?)[^()]*?Ref\.\s*(BOE-A-\d{4}-\d+)') }
        if (-not $sub.Success) { $sub = [regex]::Match($t.Substring($ini), $pPar) }
        if ($sub.Success) { $out.Substituta = $sub.Groups[1].Value.Trim().TrimEnd(',', '.'); $out.SubstitutaId = $sub.Groups[2].Value }
        return $out
    }
    if ($t -match '(?i)\b(estado|situaci[oó]n)\s*:?\s*vigente\b' -or $t -match '(?i)\bnorma\s+vigente\b' -or $t -match '(?i)texto consolidado') { $out.Estat = 'vigent' }
    else { $out.Detall = "La pàgina del BOE no diu l'estat (potser l'enllaç és al text original i no al consolidat)." }
    return $out
}

# LES DADES OBERTES DEL PORTAL JURIDIC (desembre 2026). La revisio de l'usuari
# va sortir amb ~35 normes del Portal Juridic "mira-ho a ma": l'etiqueta
# VIGENT la dibuixa el JavaScript i, al PC, ni el servidor ni l'Edge la
# donaven. La Generalitat publica el mateix estat al conjunt de dades
# "Normativa del DOGC i del Portal Juridic de Catalunya" (n6hn-rmy7), amb una
# columna Vigent / Derogada, i aixo es llegeix amb una peticio normal.
$Script:RevDadesObertesUrl = 'https://analisi.transparenciacatalunya.cat/resource/n6hn-rmy7.json'

# Com comenca el titol de la norma a les dades obertes ("DECRET 130/2003,"):
# el tipus i el numero, en majuscules, i la coma (si no, el "Decret 13/2003"
# trobaria el 130/2003). PURA. '' si el tipus no es dels que hi son.
function _RevPrefixDadesObertes($e) {
    $tipus = ([string]$e.Tipus).Trim(); $num = ([string]$e.Num).Trim()
    if (-not $tipus -or -not $num) { return '' }
    if ($tipus -notmatch '^(?i)(llei|decret|decret legislatiu|decret llei|ordre)$') { return '' }
    return (($tipus -replace '\s+', ' ').ToUpperInvariant() + ' ' + $num.ToUpperInvariant() + ',')
}

# L'adreca de la consulta. PURA. El titol es compara en majuscules: n'hi ha
# d'escrits "Decret 203/2026, ...".
function _RevUrlDadesObertes([string]$prefix) {
    $w = "starts_with(upper(t_tol_de_la_norma),'" + $prefix.Replace("'", "''") + "')"
    return ($Script:RevDadesObertesUrl + '?$select=t_tol_de_la_norma,vig_ncia_de_la_norma&$where=' + [uri]::EscapeDataString($w) + '&$limit=10')
}

# VIGENT O DEROGADA segons la resposta de les dades obertes. PURA. Si no hi
# surt (o dos registres diuen coses diferents), '?': es mira per l'altre cami.
function _RevEstatDadesObertes([string]$json, [string]$prefix) {
    $out = @{ Estat = '?'; Detall = ''; Substituta = ''; SubstitutaId = ''; Efecte = '' }
    if ([string]::IsNullOrWhiteSpace($json) -or -not $prefix) { return $out }
    try { $regs = ConvertFrom-Json $json } catch { return $out }
    $estats = @{}
    foreach ($r in $regs) {
        if ($null -eq $r) { continue }
        if (-not ([string]$r.t_tol_de_la_norma).Trim().ToUpperInvariant().StartsWith($prefix)) { continue }
        $estats[([string]$r.vig_ncia_de_la_norma).Trim().ToLowerInvariant()] = $true
    }
    if ($estats.Count -ne 1) { return $out }
    $k = @($estats.Keys)[0]
    if ($k -eq 'vigent') { $out.Estat = 'vigent' }
    elseif ($k -eq 'derogada') { $out.Estat = 'derogada'; $out.Detall = 'Les dades obertes de la Generalitat (Portal Jurídic) la donen per derogada.' }
    return $out
}

# PER QUE NO ES SAP SI UNA NORMA DEL PORTAL JURIDIC ES VIGENT. PURA. $dom: el
# que ha tornat l'Edge; $errEdge: el seu error ('' si no n'hi ha); $nTextos:
# quantes respostes del servidor s'han mirat.
function _RevMotiuPjur([string]$dom, [string]$errEdge, [int]$nTextos) {
    if ($errEdge) { return ("L'Edge no ha pogut obrir la pàgina: " + $errEdge) }
    if (-not $dom) { return "L'Edge no ha tornat res." }
    $base = "La pàgina no mostra l'etiqueta VIGENT ni NO VIGENT"
    if ($nTextos -eq 0) { return ($base + " (i el servidor no ha respost sense l'Edge).") }
    return ($base + '.')
}

# VIGENT O DEROGADA, segons el Portal Juridic (el DOM ja dibuixat). PURA.
# L'etiqueta va entre la barra de descarregues ("Copia la URI ELI") i el titol,
# en MAJUSCULES; es mira NOMES alli, perque dins del text consolidat hi pot
# haver "(Derogat)" al costat d'un article, i aixo no vol dir que la norma ho
# sigui. Sense la barra, la primera etiqueta en majuscules que surti.
function _RevEstatPjur([string]$html) {
    $t = _RevTextDeHtml $html
    $out = @{ Estat = '?'; Detall = ''; Substituta = ''; SubstitutaId = '' }
    if (-not $t) { return $out }
    $zona = $t
    $m = [regex]::Match($t, '(?i)Copia la URI ELI')
    if ($m.Success) { $zona = $t.Substring($m.Index + $m.Length, [Math]::Min(160, $t.Length - $m.Index - $m.Length)) }
    $e = [regex]::Match($zona, '(?-i)\b(NO VIGENT|VIGENT|DEROGADA|DEROGAT|ANUL.LAT|ANUL.LADA)\b')
    if ($e.Success) {
        $out.Estat = if ($e.Groups[1].Value -eq 'VIGENT') { 'vigent' } else { 'derogada' }
        $out.Detall = $e.Groups[1].Value
    }
    return $out
}

# VIGENT O DEROGADA, segons les metadades ELI (RDF/TTL/XML del Portal Juridic).
# PURA. L'ontologia ELI ho diu amb un valor fix (eli:in_force):
#   ...#InForce-inForce | #InForce-notInForce | #InForce-partiallyInForce
# Parcialment vigent vol dir que la norma segueix: es 'vigent'.
function _RevEstatEli([string]$text) {
    $out = @{ Estat = '?'; Detall = ''; Substituta = ''; SubstitutaId = '' }
    # La pagina del Portal Juridic tal com la dona el servidor (sense l'Edge)
    # ja porta l'estat en una etiqueta <meta> ELI: content="in force" / "not in
    # force". No es llegia (desembre 2026: per aixo ~35 normes sortien "mira-ho
    # a ma"). N'hi ha una per a la norma i una per versio (".../dof",
    # ".../con/...", ".../cer"): mana la de la norma, la que no porta sufix.
    $tria = $null
    foreach ($tag in [regex]::Matches([string]$text, '(?i)<meta\b[^>]*ontology#in_force[^>]*>')) {
        $c = [regex]::Match($tag.Value, '(?i)\bcontent\s*=\s*"([^"]*)"')
        if (-not $c.Success -or -not $c.Groups[1].Value.Trim()) { continue }
        $ab = [regex]::Match($tag.Value, '(?i)\babout\s*=\s*"([^"]*)"').Groups[1].Value
        $esNorma = ($ab -notmatch '/(dof|con|cer|ofi)(/|$)')
        if ($null -eq $tria -or ($esNorma -and -not $tria.EsNorma)) { $tria = @{ Valor = $c.Groups[1].Value.Trim(); EsNorma = $esNorma } }
    }
    if ($null -ne $tria) {
        $out.Estat = if ($tria.Valor -match '(?i)\bnot\b') { 'derogada' } else { 'vigent' }
        $out.Detall = 'ELI (Portal Jurídic): ' + $tria.Valor
        return $out
    }
    $m = [regex]::Match([string]$text, '(?i)InForce-(notInForce|partiallyInForce|inForce)')
    if ($m.Success) {
        $v = $m.Groups[1].Value
        $out.Estat = if ($v -ieq 'notInForce') { 'derogada' } else { 'vigent' }
        $out.Detall = 'ELI: ' + $v
    }
    return $out
}

# ELS PUNTS SENSE FITXA D'INFORMACIO (la i del Pas 3). PURA, sobre el JSON del
# cataleg (el que torna Read-JsonFile). Nomes punts i sub-punts: les seccions i
# els textos no en porten.
function _RevPuntsSenseFitxa($o) {
    $out = New-Object System.Collections.ArrayList
    if ($null -eq $o) { return $out.ToArray() }
    $visita = $null
    $visita = {
        param($nodes, [string]$seccio)
        foreach ($n in @($nodes)) {
            if ($null -eq $n) { continue }
            $sec = if ([string]$n.tipus -eq 'seccio') { [string]$n.titol } else { $seccio }
            if (@('item', 'subitem') -contains [string]$n.tipus) {
                $a = $n.ajuda
                $buida = ($null -eq $a) -or ([string]::IsNullOrWhiteSpace([string]$a.norma) -and [string]::IsNullOrWhiteSpace([string]$a.criteri))
                if ($buida) { [void]$out.Add([pscustomobject]@{ Seccio = $sec; Punt = [string]$n.titol; Tipus = [string]$n.tipus }) }
            }
            if ($n.fills) { & $visita $n.fills $sec }
        }
    }
    & $visita $o.nodes ''
    return $out.ToArray()
}

# Les columnes de l'informe de la revisio.
$Script:RevCapcalera = @('Revisió', 'Catàleg', 'Punt', 'Què passa', 'Enllaç', 'Què cal fer')
$Script:RevAmples    = @(22, 10, 45, 70, 12, 60)

# L'Excel de l'informe de revisio. En una funcio perque qui el desa ho fa des
# d'una closure (el boto de la pantalla), on $Script:RevCapcalera i
# $Script:RevAmples valien buit: l'informe sortia sense capcalera ni amples.
function _RevInformeXlsxBytes($files) {
    return (_NormativaXlsxBytes $Script:RevCapcalera @($files) $Script:RevAmples 'Revisio')
}

function _RevFila([string]$revisio, [string]$cataleg, [string]$punt, [string]$que, [string]$url, [string]$fer) {
    $enllac = if ($url) { @{ Text = 'Obrir'; Link = $url } } else { '' }
    return , @($revisio, $cataleg, $punt, $que, $enllac, $fer)
}
