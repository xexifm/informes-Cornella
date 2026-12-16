#requires -Version 5.1
# EL CAIXETI de la signatura visible: el text per defecte, la posicio, l'estil,
# els intents (imatge a diverses resolucions, text) i el dibuix de la imatge.
# Tret de PdfSignar.ps1 al desembre de 2026 (passava de 1.400 linies); abans de
# tocar-hi res, llegeix documentacio/signatura-pdf.md. Nomes defineix funcions i
# variables: el carrega Motor.ps1 abans de PdfAutoFirma.ps1 i PdfSignar.ps1.
#
# _BuildCaixetiImageBase64 fa servir System.Drawing: el guard de plataforma va al
# CRIDADOR (vegeu la regla 11 de CLAUDE.md).


# Text per defecte del CAIXETÍ de la signatura visible (reprodueix l'aspecte
# "CERTIFICAT SENSE DNI" de l'usuari: nom / càrrec / organisme / data, SENSE DNI).
# La data la posa AutoFirma amb el marcador $$SIGNDATE=...$$.
#
# EL NOM no hi es escrit (desembre 2026, repas de seguretat: era el de l'usuari,
# en un repositori public). El caixeti que es fa servir es el DESAT a
# pdf-signar-state.json, que porta el nom des de la primera signatura; en un PC
# nou, el marcador $Script:CaixetiNomPendent es canvia pel nom del certificat
# triat (_CaixetiAmbNom), en clicar Comença.
$Script:CaixetiNomPendent = '[Nom i cognoms]'
function _DefaultCaixeti {
    return (@(
        $Script:CaixetiNomPendent
        "Enginyer d'Activitats"
        'Aj.Cornellà de Llobregat'
        '$$SIGNDATE=yyyy.MM.dd HH:mm:ss$$'
    ) -join "`n")
}

# El nom de la persona a partir del CN del certificat: sense el DNI ('NOM
# COGNOM - 12345678Z'), sense el que va entre parentesis i en majuscula
# inicial. PURA.
function _CaixetiNomDelCert([string]$cn) {
    $n = ([string]$cn) -replace '\([^)]*\)', ''
    $n = ($n -split '\s+-\s+')[0]
    $n = ($n -replace '\s+', ' ').Trim()
    if (-not $n) { return '' }
    return ((Get-Culture).TextInfo.ToTitleCase($n.ToLower()))
}

# El caixeti amb el nom posat: si encara porta el marcador i hi ha nom, el
# canvia; si no, el deixa tal qual. PURA.
function _CaixetiAmbNom([string]$caixeti, [string]$nom) {
    if ([string]::IsNullOrWhiteSpace($nom) -or -not ([string]$caixeti).Contains($Script:CaixetiNomPendent)) { return [string]$caixeti }
    return ([string]$caixeti).Replace($Script:CaixetiNomPendent, $nom.Trim())
}

# Posició del caixetí a la pàgina (A4 595x842 pt): a DALT A LA DRETA, ALINEAT amb
# la capçalera de l'informe. L'alçada són 48 pt per a 4 línies (abans 75): amb 75
# les línies quedaven molt separades i el caixetí, innecessàriament alt.
#
# Els dos números d'alineació NO són a ull: surten de mesurar un informe ja
# generat (es descomprimeix el flux de contingut de la pàgina 1 del PDF).
#   · Dalt (URY = 800) = la punta de l'escut de la capçalera. Compte, que NO és
#     el 806,52 on està col·locada la imatge del logo: aquella imatge porta 18
#     píxels de blanc a dalt (de 199), que a la pàgina són 6,5 pt. Alineant amb
#     el 806,52 el caixetí hauria quedat mig dit massa amunt.
#   · Dreta = el marge dret del text. Aquest NO va escrit a pel: es calcula de
#     l'amplada de l'A4 menys PageMarginRightPt de Format.ps1, que es qui mana en
#     el format del document. Quan l'usuari va passar els marges de 1,5 a 2,5 cm
#     (agost 2026), amb el 552 escrit al codi el caixeti s'hauria quedat 28 pt a
#     la dreta del text i ningu no ho hauria dit.
$Script:A4AmplePt = 595.276      # 21 cm

# ELS QUATRE VALORS HAN DE SER ENTERS. AutoFirma llegeix
# signaturePositionOnPage* com a NOMBRES ENTERS, i un "324.48" no li val: es
# queda sense la configuracio del caixeti i la signatura surt INVISIBLE, sense
# dir res. Va passar exactament aixo en fer que la dreta sortis del marge: el
# calcul donava 524,476 i el caixeti va desapareixer.
#
# Mig punt no es veu, o sigui que arrodonir no costa res; el que costava era
# el decimal.
function _CaixetiPosDefecte {
    $cfg = $Script:ReportFormatConfig
    $dreta = if ($null -ne $cfg -and $null -ne $cfg.PageMarginRightPt) {
        [int][Math]::Round($Script:A4AmplePt - [double]$cfg.PageMarginRightPt, 0)
    } else { 552 }
    # L'amplada del requadre (200 pt) i l'alcada (48) no depenen del marge.
    return @{ Page = 1; LLX = ([int]$dreta - 200); LLY = 752; URX = [int]$dreta; URY = 800 }
}

$Script:AutoFirmaCaixetiPos = _CaixetiPosDefecte

# Aspecte del caixetí-imatge. Tot el que es pot tocar sense entrar al codi.
$Script:CaixetiEstil = @{
    # Proporció de la mida de lletra respecte de l'alçada de línia. Com més
    # alta, més omplen les lletres i menys espai buit queda entremig (era 0,58).
    FactorLletra   = 0.72
    # Contorn del requadre: gris fosc, gruix en píxels per unitat d'escala.
    ContornRGB     = @(64, 64, 64)
    ContornGruix   = 1
    # Escut de fons, a la dreta. Opacitat baixa perquè el text hi pugui passar
    # per sobre i seguir llegint-se.
    EscutOpacitat  = 0.35
    EscutFitxer    = 'cornella.ico'
    MargePt        = 2
}

# Intents de generació de la imatge, EN ORDRE de preferència. Es va provant fins
# que el base64 hi cap (vegeu $Script:MaxCaixetiBase64).
#
# NOMÉS JPEG. Es va provar de fer-ho en PNG (no perd qualitat i, amb text pla,
# comprimeix molt millor: la mateixa imatge feia 24.352 caràcters en PNG i
# 35.060 en JPEG) i **AutoFirma no el va acceptar**: el caixetí no va sortir i la
# signatura va caure al respatller de text d'una línia. No ho diu cap missatge
# d'error — simplement l'intent amb imatge falla. Per tant: la rúbrica es passa
# SEMPRE en JPEG, que és l'únic format que s'ha vist funcionar de debò.
#
# La nitidesa, doncs, ha de sortir de la RESOLUCIÓ i de la QUALITAT, no del
# format: abans anava a escala x2 i qualitat 70, i el JPEG a qualitat baixa
# deixa halos al voltant del text negre sobre blanc — això era la borrositat.
# Es va de mes a menys i es fa servir el PRIMER que hi capiga; hi ha forca
# graons perque no se sap exactament quant ocupara cada JPEG fins que el Windows
# no el genera (el seu codificador no dona la mateixa mida que cap altre).
# Mesurat de debo: al Windows de l'usuari, l'escala x3 amb qualitat 92 ha ocupat
# 26.416 caracters (el JPEG del Windows surt ~20% mes petit del que estimaven les
# meves proves). Amb el topall a 30.500, doncs, l'escala x4 hi cap fins a
# qualitat 85, i mes resolucio val mes que mes qualitat quan el que hi ha es
# TEXT: 800x192 son 288 ppp, davant dels 216 de la x3.
$Script:CaixetiIntents = @(
    @{ Format = 'jpeg'; Escala = 4; Qualitat = 88 }
    @{ Format = 'jpeg'; Escala = 4; Qualitat = 85 }
    @{ Format = 'jpeg'; Escala = 4; Qualitat = 80 }
    @{ Format = 'jpeg'; Escala = 3; Qualitat = 92 }
    @{ Format = 'jpeg'; Escala = 3; Qualitat = 86 }
    @{ Format = 'jpeg'; Escala = 2; Qualitat = 95 }
)

# ----------------------------------------------------------------------------
# QUIN ASPECTE TE EL CAIXETI
# ----------------------------------------------------------------------------
#   'defecte' -> el que dibuixa AutoFirma tot sol: el mateix que surt amb l'eina
#                "Utilizar un certificado" de l'Adobe ("Firmado digitalmente por
#                NOM / Fecha: ..."). NOMES se li diu ON va (les mateixes
#                coordenades de sempre), res mes.
#   'propi'   -> el caixeti dibuixat per nosaltres: la lletra, l'interlineat, el
#                contorn i l'escut de l'Ajuntament de fons (tot el que hi ha a
#                $Script:CaixetiEstil, _BuildCaixetiImageBase64, _IcoTriaFrame...).
#
# PER QUE ES A 'defecte': als ordinadors dels companys la signatura sortia com a
# desconeguda i, provat tot el que era del CERTIFICAT sense sort, l'usuari va
# demanar de deixar-hi la signatura tal com la fa l'Adobe, a les mateixes
# coordenades. NOTA, perque no s'oblidi: l'ASPECTE no pot canviar la validesa
# -el que es valida es el certificat i la seva cadena, no el dibuix-, aixi que
# si aixo tampoc no ho arregla, el problema segueix sent un altre.
#
# NO S'HA ESBORRAT RES del caixeti propi: es tot al fitxer i es recupera posant
# aquesta variable a 'propi'.
$Script:CaixetiAspecte = 'defecte'

# Quin intent ha entrat, per al registre. Serveix per saber, sense endevinar, si
# el caixetí ha sortit com a imatge i amb quina resolució.
$Script:CaixetiUltimIntent = ''
# Si l'escut no s'ha pogut dibuixar, per què. Va al registre: la primera vegada
# l'escut no sortia i no ho deia enlloc, perquè el dibuix va dins d'un try/catch.
$Script:CaixetiAvisEscut = ''
# Cert si l'escut s'ha arribat a pintar. Igual que l'avis: sense aixo, que no hi
# fos no es notava fins que algu mirava el PDF amb lupa.
$Script:CaixetiEscutDibuixat = $false

# Límit REAL de Windows per a una línia d'ordres: 32767 caràcters. Deixem marge
# per a les rutes (que poden ser llargues, en xarxa) i per al filtre del
# certificat. Si un intent no hi cap, se salta (mai es prova i peta).
$Script:MaxCommandLine = 32000
# Mida màxima del base64 de la imatge del caixetí. Amb el marge de dalt, la
# imatge no pot passar d'aquí o l'ordre no hi cabria.
#
# Eren 20000 "per si de cas", i era MOLT curt: amb l'escut de fons només hi
# cabia l'escala x2, que és justament la borrosa. Amb una ordre real del registre
# de l'usuari (rutes a la unitat de xarxa `I:\...\5.- Nom Cognom\...`, filtre
# amb el CN sencer i les 6 propietats de posició), tot el que NO és la imatge
# ocupa **628 caràcters**. O sigui que del límit dur de Windows (32767) en sobren
# més de 30.000 per a la imatge, i el topall es pot pujar sense por.
# Si algun dia una ruta fos molt més llarga, la comprovació de
# $Script:MaxCommandLine salta l'intent abans d'executar-lo: aquest topall no és
# l'única xarxa de seguretat.
$Script:MaxCaixetiBase64 = 30500

# Resol els marcadors de data del caixetí NOSALTRES, en lloc de deixar-los a
# AutoFirma. Funció PURA (per això la data entra com a paràmetre).
#
# PER QUE: amb '$$SIGNDATE=yyyy.MM.dd HH:mm:ss$$' dins de layer2Text, AutoFirma
# petava amb "Error no reconocido: begin 0, end -1, length 21" (un substring amb
# un índex no trobat) i no signava. Resolent la data aquí, AutoFirma no veu mai
# cap marcador '$$...$$' i ens estalviem tot aquest camí de codi seu. La data
# surt igual de bé: és el moment en què llancem la signatura.
function _ResolveCaixetiDate([string]$caixeti, [datetime]$ara) {
    $s = [string]$caixeti
    if ([string]::IsNullOrEmpty($s)) { return '' }
    $rx = [regex]'\$\$SIGNDATE=([^$]*)\$\$'
    for ($n = 0; $n -lt 10; $n++) {
        $m = $rx.Match($s)
        if (-not $m.Success) { break }
        $fmt = $m.Groups[1].Value
        $val = ''
        try { $val = $ara.ToString($fmt) } catch { $val = $ara.ToString('yyyy.MM.dd HH:mm:ss') }
        $s = $s.Substring(0, $m.Index) + $val + $s.Substring($m.Index + $m.Length)
    }
    # Qualsevol altre marcador que quedi es treu: AutoFirma no els paeix.
    return [regex]::Replace($s, '\$\$[A-Z]+(=[^$]*)?\$\$', '')
}

# Dibuixa el caixetí com a IMATGE i la retorna en JPEG/base64, que és el que
# demana 'signatureRubricImage' d'AutoFirma. És l'ÚNICA manera de tenir el
# caixetí de diverses línies (el layer2Text de text només admet una línia).
# Reprodueix l'aspecte "CERTIFICAT SENSE DNI": una línia per fila, alineades a
# l'esquerra, sobre fons blanc. Només Windows (System.Drawing); si peta, retorna
# '' i el crider passa al mode de text.
#
# NO LA CRIDIS FORA DE WINDOWS: el guard ha d'anar al CRIDADOR (vegeu
# _AutoFirmaVisibleExtraParams). Motiu: PowerShell compila el cos sencer de la
# funcio la primera vegada que s'invoca, i en compilar-lo resol els literals de
# tipus [System.Drawing.*]; aixo dispara l'inicialitzador estatic de GDI+, que
# fora de Windows llanca PlatformNotSupportedException embolcallada en una
# TypeInitializationException. Aquesta excepcio surt ABANS de la primera linia
# del cos, o sigui que ni un 'if' de guard aqui dins ni el try/catch la poden
# aturar: s'enduia tota la suite de proves quan s'executa en un Linux.
function _BuildCaixetiImageBase64([string]$caixeti) {
    try {
        Add-Type -AssemblyName System.Drawing -ErrorAction Stop
        $lines = @((([string]$caixeti -replace "`r`n", "`n") -split "`n") | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        if ($lines.Count -eq 0) { return '' }
        # Es prova de mes nitid a menys, i ens quedem amb el PRIMER que hi cap:
        # la imatge viatja en base64 dins de la linia d'ordres, i Windows no
        # admet mes de 32767 caracters (amb l'escala x4 en JPEG, AutoFirma ni
        # s'arrencava: "El nombre del archivo o la extension es demasiado
        # largo"). Aixi es fa servir sempre la millor qualitat possible en lloc
        # d'anar a la fixa amb la pitjor.
        $Script:CaixetiUltimIntent = ''
        $Script:CaixetiAvisEscut = ''
        $Script:CaixetiEscutDibuixat = $false
        $provats = New-Object System.Collections.ArrayList
        foreach ($intent in $Script:CaixetiIntents) {
            $b64 = _CaixetiImatgeIntent $lines $intent
            $etiq = ([string]$intent.Format + ' x' + [string]$intent.Escala +
                     $(if ($null -ne $intent.Qualitat) { ' q' + [string]$intent.Qualitat } else { '' }))
            if ([string]::IsNullOrWhiteSpace($b64)) { [void]$provats.Add($etiq + ': no s''ha pogut dibuixar'); continue }
            [void]$provats.Add($etiq + ': ' + $b64.Length + ' car.')
            if ($b64.Length -le $Script:MaxCaixetiBase64) {
                $Script:CaixetiUltimIntent = $etiq + ' (' + $b64.Length + ' car.)'
                if (-not [string]::IsNullOrWhiteSpace($Script:CaixetiAvisEscut)) {
                    $Script:CaixetiUltimIntent += ' [' + $Script:CaixetiAvisEscut + ']'
                } elseif (-not $Script:CaixetiEscutDibuixat) {
                    $Script:CaixetiUltimIntent += ' [SENSE escut]'
                }
                return $b64
            }
        }
        # Cap no hi cap: es deixa dit al registre amb les mides de tots, que es
        # l'unica manera de saber per que el caixeti ha sortit en text.
        $Script:CaixetiUltimIntent = 'CAP (topall ' + $Script:MaxCaixetiBase64 + '): ' + ($provats -join ' | ')
        return ''
    } catch {
        return ''
    }
}

# Ruta de l'escut de l'Ajuntament. Es al costat del codi, a suport\.
function _CaixetiEscutPath {
    $d = $PSScriptRoot
    if ([string]::IsNullOrWhiteSpace($d)) { $d = Join-Path $RepoRoot 'suport' }
    return [string](Join-Path $d $Script:CaixetiEstil.EscutFitxer)
}

# NOTA: _IcoTriaFrame (llegir la taula d'un .ico i triar-ne la millor imatge)
# ha passat a UiComuns.ps1: la fa servir tambe la icona de les finestres i de la
# barra de tasques, i alli es on van els helpers compartits.

# Dibuixa el caixeti amb UN intent concret i el retorna en base64 ('' si falla).
# Separat de _BuildCaixetiImageBase64 perque aquella nomes decideix quin intent
# es queda; aqui hi ha tot el dibuix.
function _CaixetiImatgeIntent($lines, $intent) {
    $p    = $Script:AutoFirmaCaixetiPos
    $est  = $Script:CaixetiEstil
    $esc  = [int]$intent.Escala
    $w    = [int](([int]$p.URX - [int]$p.LLX) * $esc)
    $h    = [int](([int]$p.URY - [int]$p.LLY) * $esc)
    if ($w -le 0 -or $h -le 0) { return '' }

    $bmp = New-Object System.Drawing.Bitmap($w, $h)
    try {
        $g = [System.Drawing.Graphics]::FromImage($bmp)
        try {
            $g.Clear([System.Drawing.Color]::White)
            $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
            $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
            # AntiAlias (no AntiAliasGridFit): la imatge es reescala dins del PDF,
            # i l'ajust a la graella de pixels que fa el GridFit hi queda pitjor.
            $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAlias

            $marge = [int]([double]$est.MargePt * $esc)

            # --- ESCUT de fons, a la dreta. Va PRIMER perque el text hi passi per
            #     sobre (l'usuari ja ho ha donat per bo). Amb poca opacitat, si no
            #     es menja les lletres.
            try {
                $ico = _CaixetiEscutPath
                if (Test-Path -LiteralPath $ico) {
                    $sz = $h - (2 * $marge)
                    if ($sz -gt 0) {
                        # Llegim el .ico a ma i n'agafem el PNG que toca (vegeu
                        # _IcoTriaFrame): amb Icon.ToBitmap() l'escut sortia buit.
                        $raw = [System.IO.File]::ReadAllBytes($ico)
                        $fr = _IcoTriaFrame $raw $sz
                        $imgE = $null
                        if ($null -ne $fr -and $fr.EsPng) {
                            $tros = New-Object byte[] ([int]$fr.Mida)
                            [Array]::Copy($raw, [int]$fr.Offset, $tros, 0, [int]$fr.Mida)
                            $msE = New-Object System.IO.MemoryStream(, $tros)
                            $imgE = [System.Drawing.Image]::FromStream($msE)
                        }
                        # Respatller: si no era PNG (un .ico amb imatges DIB de
                        # tota la vida), que ho provi el .NET a la seva manera.
                        if ($null -eq $imgE) {
                            $icona = New-Object System.Drawing.Icon($ico, (New-Object System.Drawing.Size($sz, $sz)))
                            try { $imgE = $icona.ToBitmap() } finally { $icona.Dispose() }
                        }
                        if ($null -ne $imgE) {
                            try {
                                # Matrix33 es el canal ALFA: amb 1 es veuria opac.
                                $cmx = New-Object System.Drawing.Imaging.ColorMatrix
                                $cmx.Matrix33 = [single]$est.EscutOpacitat
                                $ia = New-Object System.Drawing.Imaging.ImageAttributes
                                $ia.SetColorMatrix($cmx)
                                $rc = New-Object System.Drawing.Rectangle(($w - $marge - $sz), $marge, $sz, $sz)
                                $g.DrawImage($imgE, $rc, 0, 0, $imgE.Width, $imgE.Height,
                                             [System.Drawing.GraphicsUnit]::Pixel, $ia)
                                $ia.Dispose()
                                $Script:CaixetiEscutDibuixat = $true
                            } finally { $imgE.Dispose() }
                        }
                    }
                }
            } catch {
                # No es prou greu per deixar el caixeti sense fer, pero SI que
                # s'ha de saber: sense aixo, l'escut no sortia i no ho deia ningu.
                $Script:CaixetiAvisEscut = "no s'ha pogut dibuixar l'escut: " + $_.Exception.Message
            }

            # --- CONTORN gris fosc. El requadre es dibuixa cap endins mig gruix:
            #     si no, la meitat del trac cauria fora de la imatge i es veuria
            #     mes prim per dos costats.
            try {
                $gruix = [single][Math]::Max(1, ([int]$est.ContornGruix * $esc))
                $col = [System.Drawing.Color]::FromArgb([int]$est.ContornRGB[0], [int]$est.ContornRGB[1], [int]$est.ContornRGB[2])
                $pen = New-Object System.Drawing.Pen($col, $gruix)
                try {
                    $o = $gruix / 2.0
                    $g.DrawRectangle($pen, [single]$o, [single]$o, [single]($w - $gruix), [single]($h - $gruix))
                } finally { $pen.Dispose() }
            } catch { }

            # --- TEXT. L'alcada de linia es reparteix l'espai util i la lletra
            #     n'ocupa FactorLletra: com mes alt el factor, menys espai buit
            #     queda entre linia i linia.
            $util = $h - (2 * $marge)
            $alcadaLinia = [double]$util / [double]@($lines).Count
            $mida = [int][Math]::Max(6, [Math]::Floor($alcadaLinia * [double]$est.FactorLletra))
            $font = New-Object System.Drawing.Font('Arial', $mida, [System.Drawing.GraphicsUnit]::Pixel)
            try {
                # GenericTypographic: sense el farciment extra que hi posa el
                # format de defecte, que separava mes les linies.
                $sf = [System.Drawing.StringFormat]::GenericTypographic
                $y = [double]$marge
                foreach ($l in $lines) {
                    $g.DrawString([string]$l, $font, [System.Drawing.Brushes]::Black,
                                  [single]($marge + $esc), [single]($y + ($alcadaLinia - $mida) / 2.0), $sf)
                    $y += $alcadaLinia
                }
            } finally { $font.Dispose() }
        } finally { $g.Dispose() }

        $ms = New-Object System.IO.MemoryStream
        try {
            if ([string]$intent.Format -eq 'png') {
                $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
            } else {
                $codec = [System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() |
                         Where-Object { $_.MimeType -eq 'image/jpeg' } | Select-Object -First 1
                if ($null -ne $codec) {
                    $ep = New-Object System.Drawing.Imaging.EncoderParameters(1)
                    $ep.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter(
                                        [System.Drawing.Imaging.Encoder]::Quality, [long]$intent.Qualitat)
                    $bmp.Save($ms, $codec, $ep)
                    $ep.Dispose()
                } else {
                    $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Jpeg)
                }
            }
            return [System.Convert]::ToBase64String($ms.ToArray())
        } finally { $ms.Dispose() }
    } catch {
        return ''
    } finally { $bmp.Dispose() }
}

# El caixetí en UNA SOLA línia, per al mode de text.
# Trosseja tant pels salts de línia REALS com pel \n LITERAL: el \n literal és el
# separador de propietats d'AutoFirma i no en pot quedar cap dins del valor.
# Per si de cas, al final es treu qualsevol barra invertida que hi quedi.
function _CaixetiUnaLinia([string]$caixeti) {
    $s = ([string]$caixeti -replace "`r`n", "`n") -replace '\\n', "`n"
    $parts = @(($s -split "`n") | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    $linia = ($parts -join (' ' + [char]0x00B7 + ' '))
    return ($linia -replace '\\', '')
}
