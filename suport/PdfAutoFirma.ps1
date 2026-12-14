#requires -Version 5.1
# AUTOFIRMA: com se li parla. El separador dels extraParams, les opcions de
# compatibilitat (que la firma es validi als ordinadors dels altres), els
# arguments de l'ordre 'sign', la linia d'ordres i on es troba l'executable.
# Tret de PdfSignar.ps1 al desembre de 2026; abans de tocar-hi res, llegeix
# documentacio/signatura-pdf.md (sis rondes de diagnostic). Nomes defineix.


# SEPARADOR dels extraParams: els DOS CARACTERS barra-invertida + ena, NO un salt
# de linia real.
#
# Aixo NO es una suposicio: es el codi d'AutoFirma. L'ordre 'sign' munta els
# extraParams amb CommandLineLauncher.buildProperties(), que fa
#
#     while ((endIndex = params.indexOf("\\n", beginIndex)) != -1) { ... }
#
# i a Java el literal "\\n" son els dos caracters \ + n; indexOf busca una cadena
# LITERAL (no una expressio regular). El mateix codi ho diu al comentari:
# "La division no funciona correctamente con split porque el caracter salto de
# linea se protege al insertarse por consola, asi que lo hacemos manualmente."
#
# Amb salts de linia REALS el bucle no troba mai res i AutoFirma es queda amb UNA
# sola propietat: clau 'signaturePage' i com a valor TOTA la resta de la cadena.
# Resultat: signa be (codi 0) pero SENSE signatura visible. Es exactament el que
# passava: al PDF signat hi havia /Rect[0 0 0 0] i un /AP amb BBox [0 0 0 0].
$Script:AutoFirmaConfigSep = '\n'

# ----------------------------------------------------------------------------
# COMPATIBILITAT: que la firma es validi als ordinadors dels ALTRES
# ----------------------------------------------------------------------------
# EL PROBLEMA (mesurat, no suposat): els informes signats amb aquesta eina es
# validaven be al PC de l'usuari pero als dels companys -i al visor corporatiu
# de l'Ajuntament- hi sortia "La validez de la firma es DESCONOCIDA / la
# identidad del firmante es desconocida". Un informe signat a ma amb el MATEIX
# certificat si que s'hi validava.
#
# Es van comparar els dos PDF (el CMS de dins de /Contents):
#   - MATEIX certificat signant als dos (mateix numero de serie 49160A73...,
#     TCAT d'empleat public, emes per "SubCA SECTOR PUBLIC Q (G3) A.1"). O sigui
#     que el certificat NO era la diferencia.
#   - El nostre: SubFilter 'ETSI.CAdES.detached' i **3 certificats a dins**
#     (arrel + subCA + el signant), amb signingCertificateV2 i la politica de
#     firma de l'AGE.
#   - El que funciona: SubFilter 'adbe.pkcs7.detached' i **nomes 1 certificat**
#     (el signant). Cap dels dos porta segell de temps ni dades de revocacio.
#
# PER QUE ES CREU QUE ES AIXO: l'avis d'Adobe diu que no son de confianca "sus
# certificados PRINCIPALES", i els pares nomes els te perque ELS HI ENCASTEM
# NOSALTRES. Si en aquell ordinador l'ancoratge de confianca no es l'arrel de
# l'AOC sino la subCA (que es el que publica la Llista de Confianca europea),
# donar-li la cadena sencera el fa aturar-se en una arrel que no coneix. Sense
# pares, el validador busca l'emissor al seu propi magatzem i alli si que hi es.
# Que falli TAMBE al visor corporatiu -que es de servidor i te la llista de
# confianca ben posada- apunta a una cosa del FITXER, no de cada PC.
#
# MESURAT DESPRES (3a ronda, amb els dos PDF del MATEIX ordinador): ni el
# SubFilter ni la cadena encastada no eren la causa -els dos canvis van entrar i
# la signatura seguia sortint desconeguda- i l'OID de l'algorisme tampoc (es va
# provar canviant NOMES aquell byte al PDF ja signat: l'OpenSSL seguia validant
# el CMS i l'Adobe seguia dient desconegut).
#
# L'UNICA diferencia que queda es l'atribut ESS 'signingCertificateV2', que
# l'AutoFirma hi posa i l'Adobe no. I no nomes identifica el certificat: hi
# porta a dins un camp 'policies' amb les politiques del certificat, i el
# RFC 5035 diu que aixo NO es informatiu -obliga el validador a validar la
# cadena RESTRINGIDA a aquelles politiques. Al PC de l'usuari, que te tota la
# cadena de l'AOC instal·lada, la comprovacio passa; en un altre, no. Aixo
# explica per que canviar la cadena encastada no va servir de res: el que falla
# no es trobar els pares, es validar-los sota aquelles politiques.
#
# 'signingCertificateV2=false' li demana la versio ANTIGA de l'atribut
# (SigningCertificate, RFC 2634), que NO porta camp 'policies'. Es l'ultim
# recurs que no obliga a muntar la signatura nosaltres mateixos; si l'AutoFirma
# l'ignora (el registre ho dira) o si aixo tampoc no ho arregla, el cami que
# queda es signar des del programa, reproduint el que fa l'Adobe.
#
# Per aixo la firma es fa ara com la que funciona. Si algun dia es vol tornar
# enrere, es aquest hashtable i prou.
$Script:SignaturaCompat = @{
    # Nomes el certificat del signant dins de la firma (ni arrel ni subCA).
    NomesCertificatSignant = $true
    # SubFilter classic d'Adobe en lloc del PAdES/CAdES.
    SubFilterClassic       = $true
    # L'atribut ESS en la versio ANTIGA (SigningCertificate, RFC 2634) en lloc de
    # SigningCertificateV2 (RFC 5035). Vegeu el comentari de sota: es l'unica
    # diferencia que queda amb la signatura que SI es valida a tot arreu.
    SenseSigningCertV2     = $true
}

# Les linies de compatibilitat per al -config. Funcio PURA.
# ATENCIO al nom del parametre: al Client @firma esta escrit amb DUES ENES
# ("Signning"). No es una errada d'aqui; si es corregeix, AutoFirma l'ignora.
function _AutoFirmaCompatLines {
    $l = @()
    if ($Script:SignaturaCompat.SubFilterClassic) {
        $l += 'signatureSubFilter=adbe.pkcs7.detached'
    }
    if ($Script:SignaturaCompat.NomesCertificatSignant) {
        $l += 'includeOnlySignningCertificate=true'
    }
    if ($Script:SignaturaCompat.SenseSigningCertV2) {
        $l += 'signingCertificateV2=false'
    }
    return $l
}

# Construeix la cadena d'extraParams (TEXT PLA, determinista) per a una signatura
# VISIBLE PAdES amb el caixetí donat.
# Funció PURA. Caixetí buit -> '' (signatura invisible, com abans).
# Les linies de posicio, comunes a tots els modes. Funcio PURA.
function _AutoFirmaPosLines {
    $p = $Script:AutoFirmaCaixetiPos
    return @(
        "signaturePage=$($p.Page)"
        "signaturePositionOnPageLowerLeftX=$($p.LLX)"
        "signaturePositionOnPageLowerLeftY=$($p.LLY)"
        "signaturePositionOnPageUpperRightX=$($p.URX)"
        "signaturePositionOnPageUpperRightY=$($p.URY)"
    )
}

# $mode:
#   'text'   -> caixeti de TEXT (layer2Text). ATENCIO: ha d'anar en UNA SOLA
#               LINIA, perque el \n LITERAL es el separador de PROPIETATS: si
#               n'hi posessim un dins del layer2Text, AutoFirma tallaria per
#               alli i el tros seguent (sense cap '=') faria petar
#               keyValue.substring(0, keyValue.indexOf('=')) amb indexOf = -1.
#               Es exactament l'error del registre: "Error no reconocido:
#               begin 0, end -1, length 21", i 21 son els caracters de
#               "Enginyer d'Activitats", la 2a linia del caixeti.
#   'imatge' -> caixeti dibuixat com a IMATGE (signatureRubricImage, JPEG en
#               base64). Es l'unica manera de tenir-lo de VARIES LINIES.
#               El base64 (A-Z a-z 0-9 + / =) no pot contenir mai cap '\',
#               o sigui que no trenca el separador.
#   'defecte' -> NOMES la posicio: ni rubrica ni layer2Text. AutoFirma hi dibuixa
#               llavors el seu caixeti de sempre, que es el mateix que fa l'eina
#               "Utilizar un certificado" de l'Adobe. El text del caixeti no
#               s'hi fa servir; nomes serveix per saber que se'n vol un de
#               VISIBLE (buit = signatura invisible, com sempre).
function _AutoFirmaVisibleExtraParams([string]$caixeti, $ara = $null, [string]$mode = 'text') {
    if ([string]::IsNullOrWhiteSpace($caixeti)) { return '' }
    if ($null -eq $ara) { $ara = Get-Date }
    $resolt = _ResolveCaixetiDate $caixeti ([datetime]$ara)
    $lines = @(_AutoFirmaPosLines)
    if ($mode -eq 'defecte') {
        # Res mes: on va, i que se l'hi pinti ell.
        return ($lines -join $Script:AutoFirmaConfigSep)
    }
    if ($mode -eq 'imatge') {
        # El caixeti-imatge necessita System.Drawing, que nomes hi es a Windows.
        # El guard va AQUI i no dins de _BuildCaixetiImageBase64: alli no serviria
        # (l'excepcio del carregador de tipus salta en compilar-ne el cos, abans
        # de la primera linia). Fora de Windows -> '' i el crider prova el text.
        if ($env:OS -ne 'Windows_NT') { return '' }
        $b64 = _BuildCaixetiImageBase64 $resolt
        if ([string]::IsNullOrWhiteSpace($b64)) { return '' }
        $lines += "signatureRubricImage=$b64"
        return ($lines -join $Script:AutoFirmaConfigSep)
    }
    # Text: SEMPRE en una sola linia (vegeu el comentari de dalt).
    $unaLinia = _CaixetiUnaLinia $resolt
    $lines += 'layer2FontFamily=1'
    $lines += 'layer2FontSize=8'
    $lines += "layer2Text=$unaLinia"
    return ($lines -join $Script:AutoFirmaConfigSep)
}

# Els intents de caixeti, en ordre de preferencia, segons $Script:CaixetiAspecte.
# Funcio PURA (retorna un ARRAY PLA de @{ Nom; Text; Mode }).
#
# El crider hi afegeix sempre, al final, l'intent 'sense caixeti': val mes un PDF
# signat sense caixeti que cap PDF signat.
function _CaixetiCascada([string]$caixeti) {
    if ([string]::IsNullOrWhiteSpace($caixeti)) { return @() }
    if ([string]$Script:CaixetiAspecte -eq 'propi') {
        # 1r: IMATGE (l'unica manera de tenir-lo de diverses linies).
        # 2n: TEXT d'una linia (comprovat que AutoFirma l'accepta).
        return @(
            @{ Nom = 'caixeti (imatge)';             Text = $caixeti; Mode = 'imatge' }
            @{ Nom = 'caixeti (text d''una linia)';  Text = $caixeti; Mode = 'text' }
        )
    }
    # 'defecte': el d'AutoFirma, a les nostres coordenades.
    # Si l'AutoFirma el deixa invisible, el de TEXT d'una linia abans de
    # signar sense caixeti: val mes un caixeti amb un altre aspecte que cap.
    return @(
        @{ Nom = 'caixeti (aspecte per defecte)'; Text = $caixeti; Mode = 'defecte' }
        @{ Nom = 'caixeti (text d''una linia)';   Text = $caixeti; Mode = 'text' }
    )
}

# Construeix la LLISTA d'arguments (ARRAY PLA) per signar un PDF amb AutoFirma.
# Funció PURA. Operació 'sign', PAdES, magatzem 'windows'.
#
# PER QUE UN ARRAY: cada argument ha d'arribar SENCER a AutoFirma (les rutes
# porten espais). L'enquotat el fa _ArgvToCommandLine, no PowerShell.
# El valor de -config son els extraParams en TEXT PLA (CommandLineParameters.java
# el guarda tal qual, NO el descodifica de Base64) amb les propietats separades
# pel \n LITERAL (vegeu $Script:AutoFirmaConfigSep).
# IMPORTANT: retorna un array PLA (no ,$ArrayList): aixi @() l'enumera bé.
function _BuildAutoFirmaSignArgv([string]$inPdf, [string]$outPdf, [string]$filter, [string]$algorithm, [string]$caixeti = '', [string]$mode = 'text') {
    if ([string]::IsNullOrWhiteSpace($algorithm)) { $algorithm = 'SHA256withRSA' }
    $argv = @('sign', '-i', $inPdf, '-o', $outPdf, '-store', 'windows', '-format', 'pades', '-algorithm', $algorithm)
    if (-not [string]::IsNullOrWhiteSpace($filter)) { $argv += @('-filter', $filter) }
    # Les de compatibilitat hi van SEMPRE, tambe sense caixeti: abans el -config
    # nomes existia si hi havia caixeti, i llavors una signatura invisible no
    # se'n hauria beneficiat.
    $cfg = @(_AutoFirmaCompatLines)
    $ep = _AutoFirmaVisibleExtraParams $caixeti $null $mode
    if (-not [string]::IsNullOrWhiteSpace($ep)) { $cfg += $ep }
    if ($cfg.Count -gt 0) { $argv += @('-config', ($cfg -join $Script:AutoFirmaConfigSep)) }
    return $argv
}

# Representació llegible de l'argv per al registre de diagnòstic (els salts de
# línia del -config es mostren com a \n perquè el log quedi en una sola línia).
# IMPORTANT: els salts de línia REALS es mostren com a <LF> i els \n LITERALS es
# deixen tal qual. Abans tots dos sortien com a '\n' i el registre no permetia
# distingir-los, que és justament el que calia saber per depurar el caixetí.
function _AutoFirmaArgvToText($argv) {
    $parts = @()
    foreach ($a in @($argv)) {
        $s = ([string]$a) -replace "`r`n", '<LF>' -replace "`n", '<LF>'
        # La imatge del caixeti son milers de caracters en base64: al registre
        # nomes n'hi posem la mida, si no el fitxer es fa inservible.
        $s = [regex]::Replace($s, 'signatureRubricImage=([A-Za-z0-9+/=]+)', {
            param($m) 'signatureRubricImage=<imatge base64, ' + $m.Groups[1].Value.Length + ' car.>'
        })
        if ($s -match '\s') { $parts += ('"' + $s + '"') } else { $parts += $s }
    }
    return ($parts -join ' ')
}

# Converteix l'argv en la LINIA D'ORDRES real, amb les cometes posades per
# NOSALTRES. Funció PURA.
#
# PER QUE: a PowerShell 5.1, 'Start-Process -ArgumentList @(...)' NO enquota res:
# ajunta els elements amb espais. Amb rutes com "5.- Nom Cognom" AutoFirma
# rebia la ruta TALLADA al primer espai i responia "El fichero de entrada no
# existe: I:\...\5.-". Per això construïm la línia i l'enquotem aquí.
# Els salts de línia del -config es conserven DINS de les cometes (Windows només
# separa arguments per espais i tabuladors, no per salts de línia).
function _ArgvToCommandLine($argv) {
    $parts = @()
    foreach ($a in @($argv)) {
        $s = [string]$a
        # Cal enquotar si porta espais, tabuladors, salts de línia o ja va buit.
        if ($s -eq '' -or $s -match '[\s"]') {
            $s = $s -replace '"', '\"'
            # Barres invertides FINALS: dins de cometes, la barra escaparia la
            # cometa de tancament (p. ex. "C:\carpeta\" -> el Windows llegiria
            # una cometa literal). Es dupliquen, que és el que espera
            # CommandLineToArgvW.
            $m = [regex]::Match($s, '\\+$')
            if ($m.Success) { $s = $s.Substring(0, $m.Index) + ($m.Value + $m.Value) }
            $parts += ('"' + $s + '"')
        } else {
            $parts += $s
        }
    }
    return ($parts -join ' ')
}

# AutoFirma pot signar PERFECTAMENT (codi de sortida 0) i deixar la signatura
# INVISIBLE: si els extraParams no li arriben bé, es limita a posar un widget amb
# /Rect[0 0 0 0] i una aparença /Form amb /BBox[0 0 0 0]. Sense aquesta
# comprovació el programa donava el fitxer per bo i l'usuari no veia el caixetí
# enlloc, sense cap avís.
#
# Funció PURA sobre el TEXT del tros afegit pel signador (la revisió
# incremental), per poder-la provar sense Word ni AutoFirma.
function _PdfTextCaixetiInvisible([string]$txt) {
    if ([string]::IsNullOrEmpty($txt)) { return $false }
    return ([regex]::IsMatch($txt, '/BBox\s*\[\s*0\s+0\s+0\s+0\s*\]'))
}

# PRIMER es llegeix el PDF de debo (Get-PdfSignaturesVisibles: el /Rect del
# widget de la signatura i el /BBox de la seva aparenca). Abans nomes es mirava
# el tros afegit al final ($lenOriginal en endavant), suposant que l'AutoFirma
# fa una revisio incremental. NO LA FA quan el PDF no te cap signatura previa:
# el REESCRIU sencer (un sol %%EOF, fluxos d'objectes) i l'aparenca buida queda
# al principi del fitxer, fora del tros mirat. Va passar amb la MNS del GIA 132
# (octubre 2026): signada amb /Rect[0 0 0 0] i el programa la va donar per bona.
# El text del final queda com a respatller si el PDF no es pot llegir.
function _PdfCaixetiEsInvisible([string]$pathSignat, [long]$lenOriginal) {
    try {
        $v = Get-PdfSignaturesVisibles $pathSignat
        if ([int]$v.Signatures -gt 0) { return ([int]$v.Visibles -eq 0) }
    } catch { }
    try {
        $bytes = [System.IO.File]::ReadAllBytes($pathSignat)
        $desde = [int]([Math]::Max(0, $lenOriginal))
        if ($desde -ge $bytes.Length) { $desde = 0 }
        # ISO-8859-1: 1 byte = 1 caràcter, no falla mai amb dades binàries.
        $txt = [System.Text.Encoding]::GetEncoding(28591).GetString($bytes, $desde, $bytes.Length - $desde)
        return (_PdfTextCaixetiInvisible $txt)
    } catch { return $false }
}

# Rutes candidates on sol estar instal·lat AutoFirma.exe a Windows. Si les
# variables d'entorn no hi son (p. ex. proves a Linux), s'usen els camins
# literals habituals de Windows perque la funció sempre retorni candidats.
# Retorna un array pla de cadenes (NO un ArrayList amb ,$out: aixi @() sempre
# l'enumera bé i el bucle rep cadenes, no la llista sencera).
#
# Els camins es munten amb [System.IO.Path]::Combine, NO amb Join-Path: Join-Path
# resol la UNITAT i, en provar-ho fora de Windows, peta amb "Cannot find drive. A
# drive with the name 'C' does not exist" (i, a sobre, torna la ruta dins d'un
# PSObject). Combine és un mètode .NET: no toca el sistema de fitxers.
function _AutoFirmaCandidatePaths {
    $pf  = if ([string]::IsNullOrWhiteSpace($env:ProgramFiles))       { 'C:\Program Files' }       else { $env:ProgramFiles }
    $px  = if ([string]::IsNullOrWhiteSpace(${env:ProgramFiles(x86)})) { 'C:\Program Files (x86)' } else { ${env:ProgramFiles(x86)} }
    $paths = @(
        [System.IO.Path]::Combine($pf, 'AutoFirma\AutoFirma\AutoFirma.exe')
        [System.IO.Path]::Combine($pf, 'AutoFirma\AutoFirma.exe')
        [System.IO.Path]::Combine($px, 'AutoFirma\AutoFirma\AutoFirma.exe')
        [System.IO.Path]::Combine($px, 'AutoFirma\AutoFirma.exe')
    )
    if (-not [string]::IsNullOrWhiteSpace($env:LOCALAPPDATA)) {
        $paths += [System.IO.Path]::Combine($env:LOCALAPPDATA, 'AutoFirma\AutoFirma\AutoFirma.exe')
    }
    return $paths
}

# Localitza AutoFirma.exe. Retorna SEMPRE una cadena (la ruta o ''). $preferit
# té prioritat (ruta desada per l'usuari).
function _FindAutoFirmaExe([string]$preferit) {
    if (-not [string]::IsNullOrWhiteSpace($preferit) -and (Test-Path -LiteralPath $preferit)) { return [string]$preferit }
    foreach ($c in @(_AutoFirmaCandidatePaths)) {
        $cs = [string]$c
        if (Test-Path -LiteralPath $cs) { return $cs }
    }
    return ''
}

# Extreu el "nom comú" (CN) d'un subjecte de certificat (DN). Funció PURA.
# "CN=NOM COGNOM - 12345678Z, O=..., C=ES" -> "NOM COGNOM - 12345678Z".
function _CertCommonName([string]$subject) {
    if ([string]::IsNullOrWhiteSpace($subject)) { return '' }
    $m = [regex]::Match($subject, 'CN=([^,]+)')
    if ($m.Success) { return $m.Groups[1].Value.Trim() }
    return ([string]$subject).Trim()
}
