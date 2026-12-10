#requires -Version 5.1
<#
.SYNOPSIS
  El motor de composicio d'informes: el que TOTS els informes fan igual.

.DESCRIPTION
  Aqui hi va el que abans estava escrit una vegada a cada familia d'informe.
  Format.ps1 diu COM es veu cada paragraf; aquest modul diu COM ES MUNTA un
  document sencer, de manera que canviar-ho en un lloc afecti a tots.

  Punts d'entrada:
    Write-InformeDocx  -> obrir la plantilla, escriure el cos i desar
#>

# ----------------------------------------------------------------------------
# OBRIR, ESCRIURE I DESAR UN INFORME
# ----------------------------------------------------------------------------
# La capcalera del document i la carpeta de sortida
# ----------------------------------------------------------------------------
# Aixo vivia a Document.ps1 -el composador de REQ1- i era l'unic cicle de debo
# que quedava: Write-InformeDocx, que es el MOTOR, cridava cinc funcions del seu
# propi CLIENT. I cap no es de REQ1: _ResolveOutputDir la fan servir sis fitxers
# mes (Informes, ControlsPeriodics, EnviarCorreu, PdfSignar, Recordatoris,
# Seguiment), Apply-HeaderReplacements tres i Select-CapcaleraBlock dos. Eren
# alla nomes perque es on es van estrenar.
#
# Els helpers privats (_CapMarcador, _CapBlancsQueSobren, _CapNormalitzaFinal,
# _BuildOrigenText) venen amb elles: si es quedessin a Document.ps1, el motor hi
# seguiria depenent per un altre cami.

# Nom del paragraf marcador que separa els blocs de 0 CAPCALERA.docx. Funcio
# PURA: d'un text de paragraf en treu el TIPUS de bloc que comenca, o '' si
# aquell paragraf no es cap marcador.
#   "[[CAP:ACT_EXTR]]" -> 'ACT_EXTR'
function _CapMarcador([string]$text) {
    $t = ([string]$text).Trim()
    if ($t -match '^\[\[CAP:([A-Z_0-9]+)\]\]$') { return $Matches[1] }
    return ''
}

# Retalla 0 CAPCALERA.docx per quedar-se nomes amb el bloc de capcalera demanat.
#
# El document porta els blocs un darrere l'altre, separats per paragrafs
# marcadors "[[CAP:XXX]]". El PRIMER bloc (el de dalt, sense marcador) es el
# generic: REQ1, TERMINI i qualsevol cataleg nou. Els de sota son els especifics
# ('ACT_EXTR'; el 'LLIC' es va fondre amb el generic el desembre de 2026).
#
# Si el bloc demanat no hi es (capcalera antiga), es queda amb el generic: aixi
# una 0 CAPCALERA.docx que encara no tingui el bloc nou segueix funcionant, que
# es el que ha de passar mentre l'usuari no l'hagi actualitzada.
function Select-CapcaleraBlock($doc, [string]$which) {
    # Tots els marcadors, en ordre: @{ Tipus; Start; End } del seu paragraf.
    $marcadors = New-Object System.Collections.ArrayList
    foreach ($p in $doc.Paragraphs) {
        $t = $p.Range.Text.TrimEnd("`r", "`n", "`a", " ")
        $tipus = _CapMarcador $t
        if (-not [string]::IsNullOrWhiteSpace($tipus)) {
            [void]$marcadors.Add(@{ Tipus = $tipus; Start = $p.Range.Start; End = $p.Range.End })
        }
    }
    # Capcalera d'un sol bloc: no hi ha res a retallar, pero la linia en blanc
    # del final s'ha de normalitzar igualment.
    if ($marcadors.Count -eq 0) { _CapNormalitzaFinal $doc; return }

    # Quin tros ens quedem: [inici, fi) del bloc demanat.
    $iniciBloc = 0
    $fiBloc = [int]$marcadors[0].Start          # generic: fins al 1r marcador
    if (-not [string]::IsNullOrWhiteSpace($which)) {
        for ($i = 0; $i -lt $marcadors.Count; $i++) {
            if ([string]$marcadors[$i].Tipus -ne $which) { continue }
            $iniciBloc = [int]$marcadors[$i].End
            $fiBloc = if ($i -lt ($marcadors.Count - 1)) { [int]$marcadors[$i + 1].Start } else { [int]$doc.Content.End }
            break
        }
    }

    # S'esborra primer el tros de SOTA i despres el de sobre: si es fes al reves,
    # les posicions del de sota ja no servirien (el document s'escurca).
    if ($fiBloc -lt [int]$doc.Content.End) {
        $doc.Range($fiBloc, $doc.Content.End).Delete() | Out-Null
    }
    if ($iniciBloc -gt 0) {
        $doc.Range(0, $iniciBloc).Delete() | Out-Null
    }

    # I una sola linia en blanc al final, sigui quin sigui el bloc.
    _CapNormalitzaFinal $doc
}

# EXACTAMENT UNA LINIA EN BLANC entre la capcalera i el cos, a TOTS els informes.
#
# La plantilla no en porta les mateixes a cada bloc: el generic (REQ1, TERMINI) i
# el de LLIC n'hi tenen DUES despres d'"INFORME", i el d'ACT_EXTR, una. Per aixo
# uns informes sortien amb un forat mes gros que els altres.
#
# Es una regla de FORMAT, i per aixo viu al codi i no al .docx: aixi val per als
# tres blocs alhora i no pot tornar el dia que algu editi la capcalera amb el
# Word i hi deixi un paragraf buit de mes.
#
# PURA: rep els textos dels paragrafs i diu QUANTS blancs del final sobren.
function _CapBlancsQueSobren($textos) {
    $n = 0
    for ($i = @($textos).Count - 1; $i -ge 0; $i--) {
        $t = ([string]@($textos)[$i]).Trim([char]13, [char]10, [char]7, ' ')
        if ([string]::IsNullOrWhiteSpace($t)) { $n++ } else { break }
    }
    if ($n -le 1) { return 0 }
    return ($n - 1)
}

function _CapNormalitzaFinal($doc) {
    $textos = New-Object System.Collections.ArrayList
    foreach ($p in $doc.Paragraphs) { [void]$textos.Add([string]$p.Range.Text) }
    $sobren = _CapBlancsQueSobren $textos.ToArray()
    for ($k = 0; $k -lt $sobren; $k++) {
        $n = $doc.Paragraphs.Count
        if ($n -lt 2) { break }
        # S'esborra el PENULTIM: l'ultima marca de paragraf d'un document de Word
        # no es pot esborrar.
        $doc.Paragraphs.Item($n - 1).Range.Delete() | Out-Null
    }
}

# Munta el text de la linia "Objecte:" (placeholder <<ORIGEN>>) de la capcalera
# generica a partir de l'origen triat al Pas 2. Funcio PURA (nomes llegeix el
# hashtable/objecte $header), testejable en headless. Accents amb codepoint
# per no dependre de l'encoding amb que PowerShell 5.1 llegeix aquest fitxer.
#   'doc'  -> "Doc. aportada amb Num. d'anotacio <NUM_ANOTACIO> del <DATA_ANOTACIO>"
#   'insp' -> "Visita inspeccio <DATA_INSPECCIO>"
#   'cap'  -> '' (sense Objecte; p.ex. requeriments de control periodic)
# LES PLANTILLES, en UN sol lloc: les fa servir _BuildOrigenText per escriure
# la linia i _OrigenDesDeText (CorreuFormat.ps1) per llegir-la al reves -el
# correu del PC en treu si l'informe es de documentacio aportada o d'una visita-.
# Tambe es publiquen al mobil (docs\dades\capcalera.json, "Origen").
$Script:OrigenPlantilles = [ordered]@{
    doc  = ('Doc. aportada amb N' + [char]0x00FA + 'm. d' + [char]0x2019 + 'anotaci' + [char]0x00F3 + ' <<NUM_ANOTACIO>> del <<DATA_ANOTACIO>>')
    insp = ('Visita inspecci' + [char]0x00F3 + ' <<DATA_INSPECCIO>>')
}

# EL MOTIU DE LA VISITA (octubre 2026). L'usuari: "he de poder diferenciar si
# aquella visita es per una Queixa o pel Pla de verificacio 2026 [...] tambe
# hi ha d'haver l'opcio que sigui per totes dues (aprofito la queixa per fer el
# control inicial)". Va a la capcalera (MOTIU_VISITA = 'queixa', 'pla' o
# 'queixa+pla') i al text de l'Objecte:
#   Visita inspeccio 22/10/2026 - Queixa
#   Visita inspeccio 22/10/2026 - Pla de verificacio 2026
#   Visita inspeccio 22/10/2026 - Queixa + Pla de verificacio 2026
# Inf → GIA Comprovar el llegeix de l'informe: la queixa ha de constar a la columna
# 'Inspeccio' de l'Excel i el pla, a 'Data control inicial/verificacio'.
# L'any del pla es el de la data de la visita. La copia del mobil es
# docs\correu.js (motiuVisitaText; prova creuada).
$Script:MotiuVisitaTextos = [ordered]@{ queixa = 'Queixa'; pla = ('Pla de verificaci' + [char]0x00F3) }

# 'queixa', 'pla', 'queixa+pla' o '' a partir de qualsevol text que en parli
# (el valor desat, o el text de l'Objecte). PURA.
function _MotiuVisitaNet([string]$m) {
    $n = _NormalitzaText ([string]$m)
    $q = $n -match 'queixa'
    $p = ($n -match '\bpla\b')
    if ($q -and $p) { return 'queixa+pla' }
    if ($q) { return 'queixa' }
    if ($p) { return 'pla' }
    return ''
}

# El text del motiu ('' si no n'hi ha). $dataInsp: 'dd/MM/yyyy' (l'any del pla);
# sense data, $anyDefecte. PURA.
function _MotiuVisitaText([string]$motiu, [string]$dataInsp, [int]$anyDefecte = 0) {
    $m = _MotiuVisitaNet $motiu
    if ($m -eq '') { return '' }
    $any = if ([string]$dataInsp -match '(\d{4})\s*$') { $Matches[1] } elseif ($anyDefecte -gt 0) { [string]$anyDefecte } else { [string](Get-Date).Year }
    $parts = @()
    if ($m -match 'queixa') { $parts += [string]$Script:MotiuVisitaTextos['queixa'] }
    if ($m -match 'pla') { $parts += ([string]$Script:MotiuVisitaTextos['pla'] + ' ' + $any) }
    return ($parts -join ' + ')
}

# L'ADRECA DE LA CAPCALERA, SEMPRE AMB EL MUNICIPI (desembre 2026, l'usuari:
# "a Adreca s'ha d'afegir ', Cornella de Llobregat' a totes les capcaleres").
# Ve de llocs diferents i cada un ho feia a la seva manera: la de l'Excel
# d'activitats ja el porta (", CORNELLA DE LLOBREGAT", en majuscules), la de
# Controls periodics i la que s'escriu a ma no, i la plantilla d'activitats
# extraordinaries l'afegia escrit al .docx -o sigui que amb el boto Cercar
# sortia DUES vegades-. Ara es decideix aqui, a l'unic lloc per on passen
# totes les capcaleres (Apply-HeaderReplacements), i cap plantilla el porta.
# Si ja hi diu "Cornella de Llobregat" (amb accent o sense, en qualsevol
# majuscula) no es toca: nomes "Cornella" no n'hi ha prou, que hi ha carrers
# que es diuen aixi. Buida, buida. PURA.
function _AdrecaAmbMunicipi([string]$adreca) {
    $a = ([string]$adreca).Trim()
    if ($a -eq '') { return '' }
    if ((_NormalitzaText $a) -match 'cornella\s+de\s+llobregat') { return $a }
    return ($a.TrimEnd(',', ' ') + ', Cornell' + [char]0x00E0 + ' de Llobregat')
}

function _BuildOrigenText($header) {
    $get = {
        param($k)
        if ($null -eq $header) { return '' }
        if ($header -is [System.Collections.IDictionary]) { if ($header.Contains($k)) { return [string]$header[$k] }; return '' }
        if ($header.PSObject.Properties.Name -contains $k) { return [string]$header.$k }
        return ''
    }
    $tipus = (& $get 'ORIGEN_TIPUS'); if ([string]::IsNullOrWhiteSpace($tipus)) { $tipus = 'doc' }
    if ($tipus -eq 'cap')  { return '' }
    $pl = if ($tipus -eq 'insp') { [string]$Script:OrigenPlantilles['insp'] } else { [string]$Script:OrigenPlantilles['doc'] }
    $txt = [regex]::Replace($pl, '<<([A-Za-z0-9_]+)>>', { param($m) (& $get $m.Groups[1].Value) })
    # El motiu, darrere de la data (nomes a les visites).
    if ($tipus -eq 'insp') {
        $mt = _MotiuVisitaText (& $get 'MOTIU_VISITA') (& $get 'DATA_INSPECCIO')
        if ($mt -ne '') { $txt += ' - ' + $mt }
    }
    return $txt
}

function Apply-HeaderReplacements($doc, $header) {
    # Substituim els placeholders <<NOM>> de la capcalera pels valors del Pas 2.
    # Inclou els d'ACT_EXTR (<<DATES>>, <<AFORAMENT>>); si no apareixen a la
    # capcalera triada, simplement no es substitueix res.
    $get = {
        param($k)
        if ($null -eq $header) { return '' }
        if ($header -is [System.Collections.IDictionary]) { if ($header.Contains($k)) { return [string]$header[$k] }; return '' }
        if ($header.PSObject.Properties.Name -contains $k) { return [string]$header.$k }
        return ''
    }
    # <<ORIGEN>>: la linia "Objecte:" de la capcalera generica (REQ1) es
    # construeix segons el que s'ha triat al Pas 2 (documentacio aportada o
    # visita d'inspeccio). Vegeu _BuildOrigenText (funcio pura, testejable).
    $origen = _BuildOrigenText $header
    $map = @{
        '<<ID_GIA>>'         = (& $get 'ID_GIA')
        '<<EXP_NUM>>'        = (& $get 'EXP_NUM')
        '<<ADRECA>>'         = (_AdrecaAmbMunicipi (& $get 'ADRECA'))
        '<<ACTIVITAT>>'      = (& $get 'ACTIVITAT')
        '<<TITULAR>>'        = (& $get 'TITULAR')
        '<<ORIGEN>>'         = $origen
        '<<NUM_ANOTACIO>>'   = (& $get 'NUM_ANOTACIO')
        '<<DATA_ANOTACIO>>'  = (& $get 'DATA_ANOTACIO')
        '<<DATA_INSPECCIO>>' = (& $get 'DATA_INSPECCIO')
        '<<DATES>>'          = (& $get 'DATES')
        '<<AFORAMENT>>'      = (& $get 'AFORAMENT')
        # A totes les capcaleres des del desembre de 2026 (abans nomes Llicencia):
        # "Llei 20/2009; Annex II; Epigraf 12.25" (_ClassificacioText).
        '<<CLASSIFICACIO>>'  = (& $get 'CLASSIFICACIO')
    }
    foreach ($k in $map.Keys) {
        $find = $doc.Content.Find
        $find.ClearFormatting()
        $find.Replacement.ClearFormatting()
        $find.Text = $k
        $find.Replacement.Text = [string]$map[$k]
        $find.Forward = $true
        $find.Wrap = 1
        $find.MatchCase = $false
        $find.Execute([ref]$k, $false, $false, $false, $false, $false, $true, 1, $false, [string]$map[$k], 2) | Out-Null
    }
}


# Treu del nom els caracters que Windows no admet en un fitxer.
#
# Hi havia TRES llocs que ho feien i NO deien el mateix: _GetOutputFileName
# (Document.ps1) posava '_' i nomes sanejava el GIA, mentre que _LlicNomFitxer i
# _MnsNomFitxer posaven '-' i sanejaven el nom sencer. O sigui que el mateix
# caracter dolent donava un nom diferent segons quin informe fessis. Es queda
# el '-' -el que feien dos dels tres- i sobre el nom SENCER.
function _SanejaNomFitxer([string]$nom) {
    return [regex]::Replace([string]$nom, '[\\/:*?"<>|]', '-')
}

# El nom d'un informe: data_Curt_GIA n.docx (el tros del GIA nomes si n'hi ha).
#
# _LlicNomFitxer i _MnsNomFitxer eren la MATEIXA funcio: nomes es diferenciaven
# en com trien el $curt. Aixo es el que compartien; la tria es queda a cada una,
# que es l'unica cosa que difereix de debo.
function _NomInformeFitxer([datetime]$data, [string]$curt, [string]$idGia) {
    $parts = New-Object System.Collections.ArrayList
    [void]$parts.Add($data.ToString('yyyy-MM-dd'))
    [void]$parts.Add([string]$curt)
    if (-not [string]::IsNullOrWhiteSpace($idGia)) { [void]$parts.Add('GIA ' + $idGia.Trim()) }
    return ((_SanejaNomFitxer ($parts -join '_')) + '.docx')
}

# A partir del nom base, retorna la ruta a $targetDir que no col·lisioni amb
# cap fitxer existent. Si el primer ja existeix, prova "_2", "_3"... fins
# trobar-ne un de lliure. Aixi pots fer diversos informes del mateix GIA el
# mateix dia sense haver de tancar Word ni renombrar res manualment.
#
# Ex.: "2026-05-29_Req1_GIA 1379.docx" existeix
#      -> torna "2026-05-29_Req1_GIA 1379_2.docx"
function _GetUniqueOutputPath($targetDir, $baseFileName) {
    $candidate = Join-Path $targetDir $baseFileName
    if (-not (Test-Path -LiteralPath $candidate)) { return $candidate }
    $stem = [System.IO.Path]::GetFileNameWithoutExtension($baseFileName)
    $ext  = [System.IO.Path]::GetExtension($baseFileName)
    for ($i = 2; $i -lt 1000; $i++) {
        $candidate = Join-Path $targetDir ("{0}_{1}{2}" -f $stem, $i, $ext)
        if (-not (Test-Path -LiteralPath $candidate)) { return $candidate }
    }
    # Si arribem aqui es que hi ha mes de 999 informes pel mateix GIA i dia;
    # cas extrem, retornem un nom amb timestamp.
    return Join-Path $targetDir ("{0}_{1}{2}" -f $stem, (Get-Date -Format 'HHmmss'), $ext)
}

# Determina el directori de sortida: l'$OutputDir si es accessible, en cas
# contrari local\informes-generats\ (al
# costat dels .bat).
function _ResolveOutputDir {
    $targetDir = $OutputDir
    try {
        if (-not (Test-Path -LiteralPath $targetDir)) {
            New-Item -ItemType Directory -Path $targetDir -Force -ErrorAction Stop | Out-Null
        }
        return $targetDir
    } catch {
        $local = Get-LocalSubdir $RepoRoot 'Informes'
        if (-not (Test-Path -LiteralPath $local)) {
            New-Item -ItemType Directory -Path $local -Force | Out-Null
        }
        return $local
    }
}

# Obre el document Word a partir d'una copia LOCAL de la capcalera (per
# evitar la "Vista protegida" en unitats de xarxa). Retorna el doc obert i
# la ruta temporal.
function _OpenOutputDocument($word, $tempPath) {
    Copy-Item -LiteralPath $HeaderPath -Destination $tempPath -Force
    $doc = $word.Documents.Open($tempPath, $false, $false)
    try {
        if ($doc.ProtectedViewWindow -ne $null) {
            $doc = $doc.ProtectedViewWindow.Edit()
        }
    } catch { }
    return $doc
}

# ----------------------------------------------------------------------------
# La seqüencia que feien IGUAL les quatre families (REQ1/TERMINI, ACT_EXTR,
# Llicencia i MNS/Transmissio), ~20 linies copiades quatre vegades:
#
#   nom unic al directori de sortida -> copia a %TEMP% (si no, el Word obre el
#   fitxer en "Vista protegida" quan el desti es una unitat de xarxa) -> triar
#   el bloc de capcalera -> substituir els <<PLACEHOLDERS>> -> escriure el cos
#   -> desar, tancar i moure al desti.
#
#   $baseName : nom de fitxer ja calculat per la familia (cada una te el seu
#               patro; l'unic que comparteixen es la data al davant).
#   $capBloc  : quin bloc de '0 CAPCALERA.docx' (''=el generic, 'ACT_EXTR').
#               Si el bloc no hi es, Select-CapcaleraBlock es queda amb
#               el generic i l'informe surt igualment.
#   $cos      : scriptblock que rep la Selection ja col·locada al final del
#               document i hi escriu el cos.
#
# COMPTE: $cos NO ha de portar .GetNewClosure(). Ha de veure els locals del
# Build-* que el crea en TEMPS D'EXECUCIO, i .GetNewClosure() en copiaria els
# VALORS del moment de crear-lo (vegeu CLAUDE.md, "les dues cares de la
# closure").
#
# Si el cos peta, el document es TANCA abans de rellancar l'error: si no, es
# queda una instancia de Word amb un document obert i el %TEMP% brut. Nomes
# ACT_EXTR ho feia; les altres tres no.
function Write-InformeDocx($word, [string]$baseName, [string]$capBloc, $header, [scriptblock]$cos) {
    $targetDir = _ResolveOutputDir
    [string]$outPath = _GetUniqueOutputPath $targetDir $baseName
    $fileName = [System.IO.Path]::GetFileName($outPath)
    $tempPath = Join-Path $env:TEMP $fileName
    $doc = _OpenOutputDocument $word $tempPath
    try {
        # El corrector callat mentre s'escriu (un dialeg modal seu penja el Word,
        # vegeu Set-CorrectorDocument) i tornat a posar abans de desar: l'usuari
        # treballa l'informe i hi vol veure el subratllat.
        Set-CorrectorDocument $doc $false
        Select-CapcaleraBlock $doc $capBloc
        Apply-HeaderReplacements -doc $doc -header $header

        $doc.Activate()
        $sel = $word.Selection
        [void]$sel.EndKey(6)   # wdStory = 6

        & $cos $sel

        Set-CorrectorDocument $doc $true
        $doc.Save()
        $doc.Close($false)
    } catch {
        try { $doc.Close($false) } catch { }
        throw
    }
    # Al desti final (xarxa o local). Si no s'hi pot moure, es queda el temporal
    # i es retorna la seva ruta: val mes un informe a %TEMP% que cap informe.
    try { Move-Item -LiteralPath $tempPath -Destination $outPath -Force } catch { return $tempPath }
    return $outPath
}

# ----------------------------------------------------------------------------
# UNA LINIA DE CATALEG: text i enllacos barrejats ("[[URL]] ...")
# ----------------------------------------------------------------------------
# El text va com a cos i CADA enllac com a hipervincle en paragraf propi. Ho fa
# _BlocsDeLinia (mes avall). N'hi havia TRES copies -$emitLine (Document.ps1),
# _LlicEmetLinia (Llicencia) i _VLine (la vista, ja esborrat)-; despres va ser
# Write-Linia, que es va esborrar quan tots els informes van passar a blocs
# (revisio d'arquitectura, setembre 2026). La deduplicacio d'enllacos que
# necessita Llicencia es a _LlicBlocsDePunt.
#
# ELS ENLLACOS ES DETECTEN AMB _SplitTextAndUrls, MAI A MA. Llicencia va tenir
# un _EsUrl fet amb -like '[[URL]]*', i en un patro de -like '[[URL]' es una
# CLASSE DE CARACTERS: no coincidia mai, el marcador [[URL]] sortia TAL QUAL a
# l'informe i l'enllac no era hipervincle.

# ----------------------------------------------------------------------------
# EL MOTOR: UN DOCUMENT ES UNA LLISTA DE BLOCS
# ----------------------------------------------------------------------------
# Fins ara, "escriure un punt" (numero + cos + fills + enllacos) estava escrit
# TRES vegades: _WriteCatalegBody (Document.ps1), _LlicEscriuPunt (ara _LlicBlocsDePunt)
# (Llicencia.ps1) i _VistaCataleg (VistaWord.ps1). Les dues primeres son el
# mateix algorisme; la tercera tambe, nomes que amb el nivell d'esquema a sobre.
# I cada copia decidia pel seu compte l'aire i quin sub-punt era el primer.
#
# Ara la composicio es parteix en dos:
#   1. un Build-<Familia>Blocs PUR, que diu QUE s'escriu i EN QUIN ORDRE;
#   2. Write-Informe, que ho escriu i es l'UNIC que decideix l'aire, el
#      -First del primer sub-punt i el nivell d'esquema.
#
# El pas 1 es prova a Linux sense Word ni dobles: es una llista de hashtables.
#
# VOCABULARI (la clau 'T' de cada bloc):
#   titolbloc     Text                    titol de BLOC (MAJUSCULES i subratllat):
#                                         el nivell de dalt de Llicencia, i el
#                                         REQUERIMENT ANTERIOR / ACTUAL de REQ1
#   seccio        Text                    titol de seccio (MAJUSCULES)
#   subseccio     Text                    subseccio (subratllada)
#   etiqueta      Text                    rotul dins del cos
#   item          Num, Text               punt numerat
#   cos           Text, Fill, Negreta, Separat
#   pic           Text, Fill[, First]     vinyeta (el -First el posa el motor,
#                                         tret que el bloc ja el porti: ACT_EXTR)
#   nota          Text                    sub-paragraf sagnat sense pic
#   enllac        Url, Fill               hipervincle
#   pla           Text, Negreta, Cos      text pla (ANNEX 1)
#   continua      Text                    segueix el paragraf anterior
#   llista        Text                    paragraf de llista de Word (sol anar buit)
#   conclusio     Text
#   conclusiocap  Text                    el titol CONCLUSIONS
#   aire          Clau                    espai entre blocs SI la bandera ho diu
#   espai                                 linia en blanc SEMPRE (cos fix, ANNEX 1)
#   saltpagina                            pagina nova
#   separa                                linia en blanc NOMES si l'anterior no
#                                         ho es (davant de "Ho poso al seu
#                                         coneixement...", vegeu Format.ps1)
#   unitat        Blocs                   UN PUNT SENCER (vegeu mes avall)
#
# 'unitat' es el bloc que fa que aixo funcioni:
#   - obre un punt nou, o sigui que el primer 'pic' de dins es el PRIMER
#     sub-punt i se separa mes de l'item (-First: 12 pt en lloc de 6);
#   - quan es tanca, si ha escrit alguna cosa, hi posa l'aire d'item. Aixi
#     l'espai va despres de l'item COMPLET (amb els seus fills i enllacos), que
#     es el que abans feia el $itemWritten a ma a cada familia.
#
# -AmbNivells: a mes, posa el nivell d'esquema (OutlineLevel) a cada paragraf,
# que es el que fa navegable una VISTA de cataleg al panell del Word. Els
# informes NO el porten, i per aixo es una opcio i no el comportament normal.
$Script:NivellPerTipus = @{
    'titolbloc' = 1
    'seccio'    = 1
    'subseccio' = 2
    'item'      = 3
}

function _MiNivell([string]$tipus) {
    $n = $Script:NivellPerTipus[$tipus]
    if ($null -eq $n) { return $Script:WdOutlineBody }
    return [int]$n
}

function Write-Informe($sel, $blocs, [switch]$AmbNivells) {
    $estat = @{ PrimerFill = $false; Escrits = 0 }
    _WriteBlocs $sel $blocs $estat ([bool]$AmbNivells)
    return $estat.Escrits
}

# El bucle de debo. $estat es un hashtable a posta: els blocs 'unitat' criden
# aquesta funcio recursivament i han de compartir el comptador i el "el proper
# sub-punt es el primer" (un hashtable va per referencia; una variable, no).
function _WriteBlocs($sel, $blocs, $estat, [bool]$ambNivells) {
    foreach ($b in @($blocs)) {
        if ($null -eq $b) { continue }
        $t = [string]$b.T
        $fill = [bool]$b.Fill

        # Els contenidors i l'aire no son paragrafs: van a part.
        if ($t -eq 'unitat') {
            $abans = $estat.Escrits
            $estat.PrimerFill = $true          # el proper sub-punt obre llista
            _WriteBlocs $sel $b.Blocs $estat $ambNivells
            # L'aire va despres de la unitat SENCERA, i nomes si ha escrit res.
            if ($estat.Escrits -gt $abans) { Format-Aire $sel 'item' }
            continue
        }
        # L'aire i els espais son paragrafs BUITS, pero en una vista tambe han de
        # tornar el nivell d'esquema a cos: el Word l'HERETA, i un espaiador
        # despres d'un titol es quedaria a nivell 1 i sortiria com una entrada
        # buida al panell de navegacio.
        #
        # PERO NOMES SI L'AIRE S'HA ESCRIT. Si l'interruptor esta apagat no hi ha
        # paragraf nou, el cursor es encara al TITOL que s'acaba d'escriure, i
        # posar-li el nivell de cos el treia del panell de navegacio.
        if ($t -eq 'aire') {
            Format-Aire $sel ([string]$b.Clau)
            if ($ambNivells -and (Test-FormatAire ([string]$b.Clau))) { Format-Nivell $sel $Script:WdOutlineBody }
            continue
        }
        if ($t -eq 'espai') {
            Format-Spacer $sel
            if ($ambNivells) { Format-Nivell $sel $Script:WdOutlineBody }
            continue
        }
        if ($t -eq 'saltpagina') { Format-SaltPagina $sel; continue }
        if ($t -eq 'separa') {
            Format-SeparaAnterior $sel
            if ($ambNivells) { Format-Nivell $sel $Script:WdOutlineBody }
            continue
        }

        switch ($t) {
            'titolbloc'    { Format-BlockTitle $sel ([string]$b.Text) }
            'seccio'       { Format-Section $sel ([string]$b.Text) }
            'subseccio'    { Format-Subsection $sel ([string]$b.Text) }
            'etiqueta'     { Format-Label $sel ([string]$b.Text) }
            'item'         { Format-Item $sel ([string]$b.Num) ([string]$b.Text) }
            'nota'         { Format-Note $sel ([string]$b.Text) }
            'ajuda'        { Format-Ajuda $sel ([string]$b.Text) }
            'conclusio'    { Format-Conclusion $sel ([string]$b.Text) }
            'conclusiocap' { Format-ConclusionHeader $sel ([string]$b.Text) -DespresDeSalt:([bool]$b.DespresDeSalt) }
            'fotos'        { Format-Fotos $sel $b.Fila }
            'llista'       { Format-ListItem $sel ([string]$b.Text) -Pics:([bool]$b.Pics) }
            'continua'     { Format-Append $sel ([string]$b.Text) }
            'cos' {
                if ($fill) { Format-Body $sel ([string]$b.Text) -IsChild -Bold:([bool]$b.Negreta) -Separat:([bool]$b.Separat) -DespresDeSalt:([bool]$b.DespresDeSalt) }
                else       { Format-Body $sel ([string]$b.Text) -Bold:([bool]$b.Negreta) -Separat:([bool]$b.Separat) -DespresDeSalt:([bool]$b.DespresDeSalt) }
            }
            'enllac' {
                if ($fill) { Format-Url $sel ([string]$b.Url) -IsChild } else { Format-Url $sel ([string]$b.Url) }
            }
            'pla' {
                Format-Plain $sel ([string]$b.Text) -Bold:([bool]$b.Negreta) -Size ([int]$b.Cos)
            }
            'pic' {
                # EL -First EL DECIDEIX EL MOTOR, no qui munta els blocs: es
                # l'unic que sap si aquest sub-punt obre la llista d'una unitat.
                #
                # EXCEPCIO: un bloc pot portar el 'First' JA DECIDIT. Nomes ho fa
                # ACT_EXTR, que te una regla propia per saber que obre una unitat
                # (qualsevol text que no sigui sub-punt) i pics de 1r nivell que
                # no el porten mai.
                $primer = if ($b.ContainsKey('First')) { [bool]$b.First } else { [bool]$estat.PrimerFill }
                if ($fill) { Format-Bullet $sel ([string]$b.Text) -IsChild -First:$primer }
                else       { Format-Bullet $sel ([string]$b.Text) -First:$primer }
                $estat.PrimerFill = $false
            }
            default { throw ("Write-Informe: tipus de bloc desconegut '" + $t + "'") }
        }

        $estat.Escrits++
        if ($ambNivells) { Format-Nivell $sel (_MiNivell $t) }
    }
}

# ----------------------------------------------------------------------------
# ELS BLOCS D'UN CATALEG (REQ1, TERMINI... i la seva VISTA)
# ----------------------------------------------------------------------------
# Funcio PURA: no toca el Word. Es prova a Linux comptant blocs.
#
# La fan servir _WriteCatalegBody (l'informe) i _VistaCataleg (la vista en
# Word), que abans eren el MATEIX algorisme escrit dues vegades. Amb aixo la
# vista no pot dir una cosa i el document una altra: es el mateix codi.

# LA LLETRA D'UN PUNT ("A", "B"... "AA"). PURA. La fan servir la marca dels
# punts (_LlicMarca, LlicenciaBlocs.ps1), el nom dels adjunts (a.OGAU.pdf) i
# la llista dels que posen condicions (_LlicBlocsActorsCondicions). Viu al motor
# i no a LlicenciaDades.ps1 des que la llista la fa servir tambe la MNS
# (octubre 2026): ModTrans.ps1 no pot dependre de cap fitxer de Llicencia
# (LlicenciaDades ja depen d'ell, per _MnsFases) sense fer un cicle.
#
# EL BLOC PROJECTE VA AMB LLETRES i la resta amb numeros, i el motiu no es
# estetic: quan els requeriments de projecte queden resolts han de desapareixer
# de l'informe SENSE que la resta de la documentacio es renumeri. Amb tot
# numerat, el dia que el bloc PROJECTE marxa, l'"1." passa a ser una altra cosa
# i el titular no pot comparar-ho amb el que ja tenia.
#
# Passades les 26, segueix com les columnes de l'Excel: AA, AB... Aixi no hi ha
# cap topall amagat.
function _LlicLletra([int]$i) {
    if ($i -le 0) { return '' }
    $s = ''
    $n = $i
    while ($n -gt 0) {
        $n--
        $s = ([string][char](65 + ($n % 26))) + $s
        $n = [int][Math]::Floor($n / 26)
    }
    return $s
}

# LA LLISTA DELS QUE POSEN CONDICIONS, sota la frase que les anuncia: un punt
# per actor amb lletres minuscules (a., b., c.), com el Word de l'usuari. La
# lletra es la del PDF adjunt (_LlicNomAdjunt). La fan servir els favorables de
# llicencia i la MNS (octubre 2026): ha de ser la mateixa. PURA.
function _LlicBlocsActorsCondicions($actors) {
    $out = New-Object System.Collections.ArrayList
    $act = @(@($actors) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
    for ($i = 0; $i -lt $act.Count; $i++) {
        $item = @{ T = 'item'; Num = ((_LlicLletra ($i + 1)).ToLower() + '.'); Text = [string]$act[$i] }
        [void]$out.Add(@{ T = 'unitat'; Blocs = @($item) })
    }
    return $out.ToArray()
}

# UNA LLISTA BUIDA PER OMPLIR A MA (octubre 2026). Un paragraf del cataleg que
# sigui NOMES '[LLISTA]' surt a l'informe com un paragraf de llista de Word BUIT
# (com la MNS): l'inspector hi escriu els elements i, en prement Enter, el Word
# continua la llista sol. Primer cas: "Potencia cuina" (REQ1, Extraccio de fums).
# VA AMB PICS I NO NUMERADA: dins d'un requeriment, una llista auto-numerada
# 1., 2... el Seguiment la llegiria com a requeriments (_ClassifyParagraph i
# _CollectParaRecordsXml miren les llistes DECIMALS de nivell 0).
$Script:MarcaLlista = '[LLISTA]'

function _EsMarcaLlista([string]$linia) {
    return ([string]$linia).Trim() -ieq $Script:MarcaLlista
}

# Un text de cataleg -> els blocs 'cos' i 'enllac' que li toquen.
function _BlocsDeLinia([string]$linia, [bool]$fill) {
    $out = New-Object System.Collections.ArrayList
    if ([string]::IsNullOrWhiteSpace($linia)) { return $out.ToArray() }
    if (_EsMarcaLlista $linia) { return @(@{ T = 'llista'; Text = ''; Pics = $true; Fill = $fill }) }
    $parts = _SplitTextAndUrls $linia
    if (-not [string]::IsNullOrWhiteSpace($parts.Text)) {
        [void]$out.Add(@{ T = 'cos'; Text = $parts.Text; Fill = $fill })
    }
    foreach ($u in @($parts.Urls)) {
        [void]$out.Add(@{ T = 'enllac'; Url = $u; Fill = $fill })
    }
    return $out.ToArray()
}

# Un item del cataleg -> una 'unitat' amb el numero, el cos, els fills i els
# enllacos. $num es un comptador per referencia ([ref]) perque la numeracio va
# seguida de cap a peus del document, no per seccio.
# Les linies d'un node, amb els [CAMP:]/[OPCIO:] resolts o TAL QUAL.
#
# A l'informe es resolen (per BLOC, no linia a linia: un marcador pot ocupar dos
# paragrafs del cataleg). A la VISTA del cataleg NO: alli s'han de veure els
# marcadors, perque es una vista del cataleg i no l'informe d'una activitat
# concreta. Resoldre'ls amb un diccionari buit els deixaria en blanc i la vista
# perdria justament el que hi vas a mirar.
function _LiniesDeNode($node, $fields, [bool]$senseCamps) {
    if ($senseCamps) { return @(@($node.BodyLines) | ForEach-Object { [string]$_ }) }
    return @(Apply-FieldsToLines $node.BodyLines $fields)
}

# Els blocs de la FITXA D'AJUDA d'un node, o cap si no en te.
#
# $ambAjuda ES OBLIGATORI I PER DEFECTE FALS: la fitxa es material de consulta
# de l'inspector i no ha de sortir MAI a l'informe del titular. Fer-ho aixi -que
# l'informe no hagi de treure res, sino que la vista ho hagi d'afegir- vol dir
# que un oblit futur deixa la fitxa FORA, que es el costat segur de l'error.
function _BlocsDAjuda($node, [bool]$ambAjuda) {
    if (-not $ambAjuda) { return @() }
    $out = New-Object System.Collections.ArrayList
    foreach ($l in @(Format-AjudaLinies $node.Ajuda)) {
        [void]$out.Add(@{ T = 'ajuda'; Text = [string]$l })
        # L'ENLLAC AL TEXT CONSOLIDAT va just sota la linia de la norma, que es
        # a que es refereix, i com a bloc 'enllac': aixi el Word l'escriu amb
        # Format-Url -hipervincle de debo, clicable- i no com a text gris. Es el
        # mateix cami que ja fan els enllacos del cos del cataleg; una copia amb
        # el color a ma hauria divergit a la primera.
        if ($l -like 'Norma:*' -and -not [string]::IsNullOrWhiteSpace($node.Ajuda.Enllac)) {
            [void]$out.Add(@{ T = 'enllac'; Url = [string]$node.Ajuda.Enllac })
        }
    }
    return $out.ToArray()
}

function _BlocsDItem($el, $fields, [ref]$num, [bool]$senseCamps = $false, [bool]$ambAjuda = $false) {
    $dins = New-Object System.Collections.ArrayList
    $linies = @(_LiniesDeNode $el $fields $senseCamps)
    $fills = @($el.Children)
    $escrit = $false

    if (($el.Selected -or $fills.Count -gt 0) -and $linies.Count -gt 0) {
        $num.Value++
        # Un URL enganxat al text principal de l'item se separa del numero.
        $p0 = _SplitTextAndUrls ([string]$linies[0])
        [void]$dins.Add(@{ T = 'item'; Num = ("$($num.Value)."); Text = $p0.Text })
        foreach ($u in @($p0.Urls)) { [void]$dins.Add(@{ T = 'enllac'; Url = $u }) }
        for ($i = 1; $i -lt $linies.Count; $i++) {
            foreach ($x in @(_BlocsDeLinia ([string]$linies[$i]) $false)) { [void]$dins.Add($x) }
        }
        $escrit = $true
    }

    # La fitxa de l'item va DESPRES del seu text i ABANS dels sub-punts: el
    # criteri es de l'item sencer, i llegir-lo al final -despres dels fills- no
    # diria a que es refereix. Si l'item acaba no escrivint res, $dins es
    # descarta sencer i la fitxa se'n va amb ell.
    if ($escrit -or $fills.Count -gt 0) {
        foreach ($x in @(_BlocsDAjuda $el $ambAjuda)) { [void]$dins.Add($x) }
    }

    foreach ($ch in $fills) {
        $cl = @(_LiniesDeNode $ch $fields $senseCamps)
        if ($cl.Count -eq 0) { continue }
        # Un item sense linies propies pero AMB fills tambe consumeix numero.
        if (-not $escrit) { $num.Value++; $escrit = $true }
        # Els fills NO es numeren: van amb pic. El -First el posa el motor.
        $pc = _SplitTextAndUrls ([string]$cl[0])
        if (-not [string]::IsNullOrWhiteSpace($pc.Text)) {
            [void]$dins.Add(@{ T = 'pic'; Text = $pc.Text; Fill = $true })
        }
        foreach ($u in @($pc.Urls)) { [void]$dins.Add(@{ T = 'enllac'; Url = $u; Fill = $true }) }
        for ($i = 1; $i -lt $cl.Count; $i++) {
            foreach ($x in @(_BlocsDeLinia ([string]$cl[$i]) $true)) { [void]$dins.Add($x) }
        }
        foreach ($x in @(_BlocsDAjuda $ch $ambAjuda)) { [void]$dins.Add($x) }
    }

    if (-not $escrit) { return @() }
    return @(@{ T = 'unitat'; Blocs = $dins.ToArray() })
}

# REQUERIMENT ANTERIOR / REQUERIMENT ACTUAL (octubre 2026). Quan hi ha un
# requeriment anterior sense resposta, l'usuari hi enganxa el text LITERAL de
# l'anterior (el punt amb 'COPIAR REQUERIMENT') i en canvia els numeros 1, 2...
# per A1, A2... L'informe ha de quedar en dos blocs ben separats:
#   REQUERIMENT ANTERIOR   (titol de bloc, subratllat)
#   S'ha de donar resposta a l'anterior requeriment...   <- SENSE numero: no es
#   COPIAR REQUERIMENT (...)                                 una deficiencia
#   REQUERIMENT ACTUAL
#   S'han observat les seguents deficiencies...          <- la frase d'intro
#   SECCIONS de sempre, numerades des de l'1
# Abans el punt sortia com a "1." i les seccions noves comencaven pel 2, i el
# text enganxat duia la seva numeracio: 1, 1, 2, 2, 3...
# La seccio es reconeix per la marca del cataleg i no pel titol, que l'usuari
# pot canviar a l'editor. NOMES a l'informe: la vista del cataleg (-SenseCamps)
# el mostra com qualsevol altra seccio.
$Script:MarcaCopiarRequeriment = 'COPIAR REQUERIMENT'

# QUANTS PUNTS TENIA L'ANTERIOR (octubre 2026). L'usuari: "vull poder indicar
# [...] quants requeriments tenia l'anterior requeriment perque els nous
# requeriments comencin la numeracio correctament. Si marco que tenia 4, els
# seguents comencaran per 5, 6, 7...". Substitueix el recordatori de canviar 1,
# 2, 3 per A1, A2, A3: el text enganxat es queda amb la seva numeracio i el
# requeriment actual la continua.
# Al cataleg es una linia de la seccio de l'anterior amb un [CAMP:]
# ("Punts del requeriment anterior: [CAMP: ...]"), que surt a la pantalla de
# "Text i opcions" com qualsevol camp. AL DOCUMENT NO HI VA: se'n treu el
# numero i la linia es salta. Es reconeix pel PREFIX de la linia JA RESOLTA, i
# no pel [CAMP:] cru, a posta: el correu del mobil (docs/correu.js) nomes veu
# les linies resoltes, i la regla ha de ser la mateixa als dos llocs (prova
# creuada). Buit o sense numero = 0: es comenca per l'1, com abans.
$Script:PrefixPuntsAnterior = 'Punts del requeriment anterior:'

# -1 si la linia no es la dels punts; si ho es, el numero (0 si no n'hi ha).
# PURA.
function _PuntsAnteriorDeLinia([string]$l) {
    $t = ([string]$l).Trim()
    if (-not $t.StartsWith($Script:PrefixPuntsAnterior, [System.StringComparison]::OrdinalIgnoreCase)) { return -1 }
    $resta = $t.Substring($Script:PrefixPuntsAnterior.Length)
    if ($resta -match '\d+') { return [Math]::Min(999, [int]$Matches[0]) }
    return 0
}

function _EsSeccioReqAnterior($sec) {
    foreach ($el in @($sec.Items)) {
        if ([string]$el.Kind -eq 'subsection' -or [string]$el.Kind -eq 'intro') { continue }
        foreach ($l in @($el.BodyLines)) {
            if (([string]$l).Contains($Script:MarcaCopiarRequeriment)) { return $true }
        }
    }
    return $false
}

# $punts (per referencia): quants punts tenia l'anterior (la linia dels punts).
function _BlocsReqAnterior($sec, $fields, [ref]$punts) {
    $out = New-Object System.Collections.ArrayList
    [void]$out.Add(@{ T = 'titolbloc'; Text = 'Requeriment anterior' })
    [void]$out.Add(@{ T = 'aire'; Clau = 'seccio' })
    foreach ($el in @($sec.Items)) {
        if ([string]$el.Kind -eq 'subsection' -or [string]$el.Kind -eq 'intro') { continue }
        if (-not $el.Selected) { continue }
        $u = New-Object System.Collections.ArrayList
        foreach ($l in @(_LiniesDeNode $el $fields $false)) {
            $pa = _PuntsAnteriorDeLinia ([string]$l)
            if ($pa -ge 0) { if ($null -ne $punts -and $pa -gt $punts.Value) { $punts.Value = $pa }; continue }
            $bl = @(_BlocsDeLinia ([string]$l) $false)
            if ($bl.Count -eq 0) { continue }
            if ($u.Count -gt 0) { [void]$u.Add(@{ T = 'espai' }) }
            foreach ($x in $bl) { [void]$u.Add($x) }
        }
        if ($u.Count -gt 0) { [void]$out.Add(@{ T = 'unitat'; Blocs = $u.ToArray() }) }
    }
    return $out.ToArray()
}

function _BlocsReqActual([string]$introText) {
    $out = New-Object System.Collections.ArrayList
    [void]$out.Add(@{ T = 'titolbloc'; Text = 'Requeriment actual' })
    [void]$out.Add(@{ T = 'aire'; Clau = 'seccio' })
    if (-not [string]::IsNullOrWhiteSpace($introText)) {
        [void]$out.Add(@{ T = 'cos'; Text = $introText })
        [void]$out.Add(@{ T = 'aire'; Clau = 'introparagraf' })
    }
    return $out.ToArray()
}

# -AmbAjuda: hi afegeix les FITXES D'AJUDA dels requeriments (nomes les demana la
# vista en Word del cataleg; l'informe d'una activitat, mai).
function Build-CatalegBlocs($seccions, $fields, [string]$introText, [bool]$esCosFix = $false, $liniesCosFix = @(), [switch]$SenseCamps, [switch]$AmbAjuda) {
    $b = New-Object System.Collections.ArrayList
    $sc = [bool]$SenseCamps
    $aj = [bool]$AmbAjuda

    # Informe de COS FIX (TERMINI): no hi ha seccions ni items a numerar; el cos
    # son els paragrafs del cataleg amb els camps resolts.
    if ($esCosFix) {
        $linies = if ($sc) { @(@($liniesCosFix) | ForEach-Object { [string]$_ }) }
                  else      { @(Apply-FieldsToLines $liniesCosFix $fields) }
        for ($i = 0; $i -lt $linies.Count; $i++) {
            $l = [string]$linies[$i]
            if ([string]::IsNullOrWhiteSpace($l)) { continue }
            foreach ($x in @(_BlocsDeLinia $l $false)) { [void]$b.Add($x) }
            # SEMPRE, no per bandera: aqui la linia en blanc es part del text
            # del cataleg (son paragrafs solts, no blocs d'un informe).
            if ($i -lt ($linies.Count - 1)) { [void]$b.Add(@{ T = 'espai' }) }
        }
        return $b.ToArray()
    }

    # Si l'informe COMENCA pel requeriment anterior, la frase d'intro ("S'han
    # observat les seguents deficiencies...") no va a dalt: ja surt sota el
    # REQUERIMENT ACTUAL (l'usuari, octubre 2026: "no ha de sortir, perque ja
    # surt a sota REQUERIMENT ACTUAL").
    $primeraSec = @($seccions | Where-Object { $null -ne $_ } | Select-Object -First 1)
    $comencaAnterior = (-not $sc -and $primeraSec.Count -gt 0 -and (_EsSeccioReqAnterior $primeraSec[0]))
    if (-not [string]::IsNullOrWhiteSpace($introText) -and -not $comencaAnterior) {
        [void]$b.Add(@{ T = 'cos'; Text = $introText })
        [void]$b.Add(@{ T = 'aire'; Clau = 'introparagraf' })
    }

    $num = 0
    $darreraSeccio = $null
    $actualPendent = $false
    foreach ($sec in @($seccions)) {
        if (-not $sc -and (_EsSeccioReqAnterior $sec)) {
            $puntsAnt = 0
            foreach ($x in @(_BlocsReqAnterior $sec $fields ([ref]$puntsAnt))) { [void]$b.Add($x) }
            # El requeriment actual continua la numeracio de l'anterior.
            if ($puntsAnt -gt $num) { $num = $puntsAnt }
            $actualPendent = $true
            $darreraSeccio = $null
            continue
        }
        # El REQUERIMENT ACTUAL nomes surt si despres de l'anterior hi ha res.
        if ($actualPendent) {
            foreach ($x in @(_BlocsReqActual $introText)) { [void]$b.Add($x) }
            $actualPendent = $false
        }
        # "Seccio - Subseccio" (el que munta Build-SelectionFromKeys) o el titol
        # sol (el que arriba del cataleg sencer, a la vista).
        $parts = ([string]$sec.Title) -split ' - ', 2
        if ($parts.Count -eq 2) {
            $nomSec = $parts[0].Trim()
            if ($nomSec -ne $darreraSeccio) {
                [void]$b.Add(@{ T = 'seccio'; Text = $nomSec })
                [void]$b.Add(@{ T = 'aire'; Clau = 'seccio' })
                $darreraSeccio = $nomSec
            }
            [void]$b.Add(@{ T = 'subseccio'; Text = $parts[1].Trim() })
            [void]$b.Add(@{ T = 'aire'; Clau = 'subseccio' })
        } else {
            [void]$b.Add(@{ T = 'seccio'; Text = [string]$sec.Title })
            [void]$b.Add(@{ T = 'aire'; Clau = 'seccio' })
            $darreraSeccio = [string]$sec.Title
        }

        # Les subseccions i les intros s'emeten TARD: nomes quan ve un item de
        # debo que les segueix. Si una seccio te 3 subseccions i nomes s'ha
        # triat un item de la tercera, no han de sortir les dues primeres
        # buides.
        #
        # UN TEXT FIX ES DE LA SECCIO O DE LA SUBSECCIO, SEGONS ON ESTIGUI.
        # Abans, QUALSEVOL subseccio invalidava l'intro pendent. Amb aixo, un
        # text posat a la SECCIO -abans de la primera subseccio- no sortia MAI:
        # els seus items pengen de les subseccions, i el primer marcador de
        # subseccio ja se l'havia endut. Va passar de debo en moure el text de
        # l'article 4 de l'Ordenanca de dins de "Certificats d'inscripcio en el
        # RITSIC" a la seccio "Instal-lacions", que es on toca perque parla
        # tambe de les inspeccions: el text va DESAPAREIXER de tots els
        # informes, i nomes es va veure al fitxer d'or.
        #   - intro d'ABANS de la primera subseccio -> es de la SECCIO: sobreviu
        #     als canvis de subseccio i surt amb el PRIMER item que s'emeti.
        #   - intro de DINS d'una subseccio -> es d'aquella subseccio i mor amb
        #     ella (que es el que evitava que sortis damunt d'una altra).
        $subPendent = $null
        $introPendent = $null
        $introSeccio = $null
        $dinsSub = $false
        foreach ($el in @($sec.Items)) {
            if ([string]$el.Kind -eq 'subsection') {
                $subPendent = $el; $dinsSub = $true; $introPendent = $null; continue
            }
            if ([string]$el.Kind -eq 'intro') {
                if ($dinsSub) { $introPendent = $el } else { $introSeccio = $el }
                continue
            }

            $blocsItem = @(_BlocsDItem $el $fields ([ref]$num) $sc $aj)
            if ($blocsItem.Count -eq 0) { continue }

            # L'intro de la SECCIO va abans del titol de la subseccio: introdueix
            # tot el que ve despres, no nomes el primer grup.
            if ($null -ne $introSeccio) {
                foreach ($ln in @(_LiniesDeNode $introSeccio $fields $sc)) {
                    foreach ($x in @(_BlocsDeLinia ([string]$ln) $false)) { [void]$b.Add($x) }
                }
                [void]$b.Add(@{ T = 'aire'; Clau = 'intro' })
                $introSeccio = $null
            }
            if ($null -ne $subPendent) {
                [void]$b.Add(@{ T = 'subseccio'; Text = [string]$subPendent.Short })
                [void]$b.Add(@{ T = 'aire'; Clau = 'subseccio' })
                $subPendent = $null
            }
            if ($null -ne $introPendent) {
                foreach ($ln in @(_LiniesDeNode $introPendent $fields $sc)) {
                    foreach ($x in @(_BlocsDeLinia ([string]$ln) $false)) { [void]$b.Add($x) }
                }
                [void]$b.Add(@{ T = 'aire'; Clau = 'intro' })
                $introPendent = $null
            }
            foreach ($x in $blocsItem) { [void]$b.Add($x) }
        }
    }
    return $b.ToArray()
}
