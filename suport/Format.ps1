#requires -Version 5.1
<#
.SYNOPSIS
  Format del document Word per als informes.

.DESCRIPTION
  Modul de format reutilitzable per a diferents tipus d'informes. Es carrega
  via dot-sourcing (. .\Format.ps1) i ofereix funcions per escriure els
  components estructurats del document a partir d'una Selection de Word
  ja preparada al final del cos.

  Tota la configuracio (sangries, mides, espaiat) es centralitza a la
  variable $ReportFormatConfig. Es pot sobreescriure abans de cridar les
  funcions (per exemple, des d'un altre script base per a un altre tipus
  d'informe).

  Punts d'entrada principals:
    Format-Section $sel "..."        -> titol de seccio (MAJUSCULES, sense negreta)
    Format-Subsection $sel "..."     -> subseccio (subratllat)
    Format-Item $sel "1." "..."      -> item numerat (numero en negreta + text)
    Format-Item $sel "1.1." "..." -IsChild   -> sub-item amb sangria
    Format-Body $sel "..."           -> linia normal d'un item
    Format-Url  $sel "https://..."   -> URL com a hyperlink
    Format-Spacer $sel               -> linia buida per separar blocs
    Format-Conclusion $sel "..."     -> paragraf de conclusio

  Totes les funcions Format-X comencen amb _NouParagraf (paragraf nou, format
  de caracter net i sagnia) i escriuen amb _EscriuRang, que retorna el rang
  escrit: la negreta, el subratllat, la mida o el color es posen AL RANG, mai
  al cursor (vegeu _EscriuRang).

.NOTES
  Les sangries es defineixen en centimetres a $ReportFormatConfig. La
  funcio _CmToPoints fa la conversio a punts que utilitza Word internament
  (1 cm = 28.346 punts).
#>

# LES SAGNIES QUE HAN DE COINCIDIR, escrites UN sol cop. Abans cada clau
# portava el seu numero i el comentari deia "ha de ser el mateix que...": si
# algu en canviava una, les altres no la seguien i els blocs quedaven
# desalineats sense que res petes. Les claus es mantenen (cada una es pot seguir
# tocant a part, i Seguiment.ps1 i les proves les fan servir); el que es
# comparteix es el valor PER DEFECTE.
#   PIC  : el text dels punts amb pic de 1r nivell, les notes i les anotacions
#          del seguiment d'un sub-punt (1,25 cm = 709 twips).
#   FILL : les sub-linies, els enllacos i les vinyetes dels FILLS d'un item
#          (1 cm = 567 twips).
$Script:FmtSagniaPicCm  = 1.25
$Script:FmtSagniaFillCm = 1.0

# Configuracio per defecte. Es pot modificar abans de cridar Build-Document.
$Script:ReportFormatConfig = @{
    # Mides de font
    BodyFontSize         = 11
    UrlFontSize          = 10

    # TIPOGRAFIA BASE del document. A l'informe ve heretada de la plantilla
    # (Build-Document COPIA '0 CAPCALERA.docx', que porta Bookman Old Style i
    # justificat), pero un document NOU de Word faria servir Calibri alineat a
    # l'esquerra. Per aixo es declara aqui: aixi les VISTES dels catalegs
    # (VistaWord.ps1) es veuen igual que l'informe. Els valors son EXACTAMENT
    # els de la plantilla (word/document.xml + sectPr).
    BodyFontName         = 'Bookman Old Style'
    BodyAlignment        = 3        # 3 = wdAlignParagraphJustify (a la plantilla: jc="both")
    BaseLineSpacing      = 1.15     # plantilla: w:line="276" lineRule="auto" -> 1,15 linies
    # Marges de pagina en PUNTS. Han de quadrar amb el sectPr de
    # '0 CAPCALERA.docx' (en twips: 1417/1416/993/1418; 20 twips = 1 pt): la
    # plantilla mana a l'informe -que la copia- i aquests valors manen a les
    # VISTES, que surten d'un document nou. Si divergeixen, la vista deixa de
    # semblar-se a l'informe.
    # Esquerra i dreta: 2,5 cm (agost 2026; abans 3,0 / 1,5).
    PageMarginTopPt      = 70.85
    PageMarginRightPt    = 70.80
    PageMarginBottomPt   = 49.65
    PageMarginLeftPt     = 70.90

    # Sangries (cm) a l'esquerra
    SectionIndentCm      = 0
    SubsectionIndentCm   = 0
    ItemIndentCm         = 0
    ChildIndentCm        = $Script:FmtSagniaFillCm
    ConclusionIndentCm   = 0

    # Vinyetes (Format-Bullet): sangria francesa (hanging) i espaiat propi,
    # per reproduir el format de llista de l'informe favorable (pic al primer
    # nivell de sangria i text al segon; separacio per SpaceBefore, sense
    # linies en blanc entre punts). Valors en cm / punts.
    BulletIndentCm       = $Script:FmtSagniaPicCm   # sangria esquerra del text (1r nivell)
    BulletHangCm         = 0.62   # sangria francesa (el pic queda a l'esquerra)
    # Sub-nivell (els FILLS d'un item numerat). El text s'alinea a 1 cm, igual
    # que ChildIndentCm, que es el que fan servir les sub-linies i els enllacos
    # del fill (Format-Body/-Url -IsChild): aixi tot el bloc del fill queda
    # alineat. Al XML: w:ind left="567" hanging="283".
    BulletChildIndentCm  = $Script:FmtSagniaFillCm
    BulletChildHangCm    = 0.5
    BulletSpaceBeforePt  = 6      # separacio entre punts (en lloc de linia buida)
    NoteIndentCm         = $Script:FmtSagniaPicCm   # sub-paragraf sagnat sense pic (Format-Note)
    LabelSpaceAfterPt    = 12     # espai sota una etiqueta de subseccio (Format-Label)

    # FITXA D'AJUDA d'un requeriment (Format-Ajuda). NOMES SURT A LES VISTES
    # dels catalegs, mai a l'informe d'una activitat: es material de consulta de
    # l'inspector. Va en gris i mes petita justament perque, si algu la veu en
    # un full imprès, es vegi a l'acte que no forma part del requeriment.
    # SENSE SANGRIA, com la resta del cos. Anava a 1,25 cm perque semblava que
    # una nota havia de quedar "endins", pero al costat d'items que comencen a 0
    # el bloc gris quedava desplaçat i feia dents de serra a cada requeriment.
    AjudaIndentCm        = 0
    AjudaFontSize        = 9
    AjudaSpaceBeforePt   = 4
    # 8421504 = 0x808080 = wdColorGray50. El Word el vol en BGR, pero en un gris
    # els tres canals son iguals i per tant BGR i RGB donen el mateix: aixo
    # estalvia l'error classic de posar-hi un color i veure'l canviat de to.
    AjudaColorRgb        = 8421504

    # Separacio entre un item numerat i el seu PRIMER sub-punt. Sense aixo el
    # sub-punt queda enganxat al text de l'item (12 pt = 240 twips al XML).
    # Els sub-punts entre ells segueixen amb BulletSpaceBeforePt.
    # S'APLICA COM A ESPAI ABANS del sub-punt (i de la linia "Es disposa..." de
    # Llicencia, Format-Body -Separat). Es deia ItemSpaceAfterPt, que diu el
    # contrari del que fa: canviat de nom en unificar el format.
    PrimerSubpuntSpaceBeforePt = 12

    # Anotacions datades de l'informe de SEGUIMENT. Seguiment.ps1 escriu el XML
    # directament (sense Word), pero els valors de FORMAT viuen aqui: el format
    # del document es cosa d'aquest modul.
    #   - L'anotacio d'un SUB-PUNT s'alinea amb els punts de llista
    #     (1,25 cm = 709 twips, el mateix que BulletIndentCm). Cal posar-la
    #     EXPLICITA perque, en forcar numId=0 perque l'anotacio no s'enumeri, es
    #     perd la sagnia que aportava la numeracio.
    #   - L'anotacio d'un requeriment de primer nivell NO se sagna.
    AnnotationIndentCm      = $Script:FmtSagniaPicCm
    AnnotationSpaceBeforePt = 10
    AnnotationSpaceAfterPt  = 12

    # Espaiat (linia buida entre elements)
    SpacerAfterIntroParagraph     = $true   # despres de la frase intro del cataleg
    SpacerAfterSection            = $true   # entre seccio i el que ve a sota
    SpacerAfterSubsection         = $true   # entre subseccio i el que ve a sota
    SpacerAfterIntro              = $true   # entre intro i el primer item
    SpacerAfterItem               = $true   # despres de cada item complet
    SpacerBeforeConclusionsBlock  = $true

    # Separacio entre conclusions: en lloc d'inserir paragrafs buits
    # (que el Word pot col·lapsar visualment), apliquem "Space After"
    # propi a cada conclusio. Mes robust i sempre visible.
    ConclusionSpaceAfterPt        = 12      # punts despres de cada conclusio (0 = enganxades)
    # Espai sota el titol CONCLUSIONS. Va A PART del d'una conclusio: son dues
    # coses diferents (separar el titol del bloc / separar dues conclusions) i
    # ajuntar-les voldria dir no poder tocar l'una sense l'altra.
    ConclusionHeaderSpaceAfterPt  = 12
}

function _CmToPoints { param([double]$cm) return ($cm * 28.346456692913385) }

# Conversions a TWIPS (la unitat del XML del Word: w:ind, w:spacing). Les fa
# servir Seguiment.ps1, que escriu el XML directament pero ha de respectar els
# valors d'aquesta configuracio de format.
#   1 polzada = 1440 twips = 2,54 cm = 72 pt  ->  1 cm = 566,93 twips; 1 pt = 20.
function _PtToTwips { param([double]$pt) return [int][Math]::Round($pt * 20) }
function _CmToTwips { param([double]$cm) return [int][Math]::Round($cm * 1440 / 2.54) }

# wdColorAutomatic: el color "heretat" (negre, en aquests documents).
$Script:WdColorAutomatic = -16777216

function _Reset-Char($sel) {
    $sel.Font.Bold = 0
    $sel.Font.Italic = 0
    $sel.Font.Underline = 0  # wdUnderlineNone
    $sel.Font.Size = $Script:ReportFormatConfig.BodyFontSize
    # EL COLOR TAMBE. Aixo hi faltava, i fins que no va haver-hi un Format-* que
    # en posava un (Format-Ajuda, el gris de la fitxa) no podia fer mal: amb el
    # gris, en canvi, el Word se l'encomana al paragraf seguent i la vista
    # sencera es tornava grisa a partir de la primera fitxa. La resta de
    # Format-* ja donaven per fet que comencen en color automatic; ara es
    # veritat.
    try { $sel.Font.Color = $Script:WdColorAutomatic } catch { }
    # Tipus de lletra EXPLICIT a cada text: mai ha de sortir la Calibri del tema
    # d'un document nou. A l'informe coincideix amb el que ja hereta de la
    # plantilla, o sigui que no en canvia res.
    try { $sel.Font.Name = $Script:ReportFormatConfig.BodyFontName } catch { }
}

function _Apply-Indent($sel, $cm) {
    # FORA LA NUMERACIO AUTOMATICA que hagi deixat un Format-ListItem: si no, el
    # paragraf seguent continuaria la llista. Va PRIMER perque el Word, en
    # treure la numeracio, tambe toca la sagnia del paragraf i aqui de seguida
    # se li torna a posar la bona.
    try { $sel.Range.ListFormat.RemoveNumbers() } catch { }
    _FormatParagrafCos $sel $cm 0
}

# EL FORMAT DE PARAGRAF DEL COS, segons la configuracio: sagnia (amb sagnia
# francesa $hangCm si n'hi ha), alineat i cap espai propi. El fan servir
# _Apply-Indent (tots els paragrafs normals) i Format-ListItem.
function _FormatParagrafCos($sel, $cm, $hangCm) {
    $sel.ParagraphFormat.LeftIndent = (_CmToPoints $cm)
    $sel.ParagraphFormat.FirstLineIndent = (- (_CmToPoints $hangCm))
    # Justificat EXPLICIT (com la plantilla). Els qui volen una altra cosa
    # (Format-ConclusionHeader, centrat) l'apliquen DESPRES d'aquesta crida.
    try { $sel.ParagraphFormat.Alignment = $Script:ReportFormatConfig.BodyAlignment } catch { }
    # Reset de l'espaiat propi (SpaceBefore/After) per no heretar el de les
    # vinyetes (Format-Bullet/Note) o el d'una etiqueta (Format-Label) quan ve
    # un paragraf normal a continuacio.
    try { $sel.ParagraphFormat.SpaceBefore = 0 } catch { }
    try { $sel.ParagraphFormat.SpaceAfter  = 0 } catch { }
}

# ============================================================================
# LES DUES PECES QUE FAN SERVIR TOTS ELS Format-*
# ============================================================================
# _NouParagraf: paragraf nou, format de caracter net i sagnia. Era el mateix
# pròleg de tres linies copiat a CATORZE funcions.
#
# L'ORDRE COMPTA: primer la sagnia (que treu la numeracio) i DESPRES el format de
# caracter. Treure la numeracio a un paragraf que ve d'un Format-ListItem el
# passa d'estil "Paragraf de llista" a Normal, i el Word torna el format del
# cursor al de l'estil: la Bookman que s'hi acabava de posar es perdia i el text
# sortia amb la Calibri del tema (el "i un cop avaluades..." de la MNS, octubre
# 2026).
function _NouParagraf($sel, $cm) {
    [void]$sel.TypeParagraph()
    _Apply-Indent $sel $cm
    _Reset-Char $sel
}

# _EscriuRang: escriu el text i en RETORNA EL RANG, per aplicar-hi el format A
# SOBRE (negreta, subratllat, mida, color...). $null si no s'ha escrit res.
#
# EL FORMAT ES POSA AL RANG, MAI AL CURSOR. Activar-lo al punt d'insercio
# ($sel.Font.Bold = 1), escriure i desactivar-lo es la trampa que feia sortir
# items SENCERS en negreta: el "desactivar" actua sobre el format d'escriptura
# del cursor i el Word no sempre l'hi aplica. Format-Item ja s'havia arreglat
# aixi; el titol de bloc, el de CONCLUSIONS, la mida dels enllacos i la
# negreta/cursiva del text encara ho feien al cursor. Hi ha guard que ho vigila.
#
# -Pla: el text tal qual (sense **negreta** ni //cursiva//).
function _EscriuRang($sel, [string]$text, [switch]$Pla) {
    if ([string]::IsNullOrEmpty($text)) { return $null }
    $ini = $sel.Range.Start
    if ($Pla) { $sel.TypeText($text) } else { Type-RichText $sel $text }
    $fi = $sel.Range.End
    if ($fi -le $ini) { return $null }
    try { return $sel.Document.Range($ini, $fi) } catch { return $null }
}

# La sagnia d'una linia normal o d'un FILL.
function _SagniaLinia([bool]$fill) {
    if ($fill) { return $Script:ReportFormatConfig.ChildIndentCm }
    return $Script:ReportFormatConfig.ItemIndentCm
}


# Deixa un document NOU amb la MATEIXA base que la plantilla de l'informe:
# Bookman Old Style, cos 11, justificat, interlineat 1,15 i els marges de la
# plantilla. Sense aixo, un document creat amb Documents.Add() surt en Calibri
# alineat a l'esquerra i no s'assembla gens a l'informe.
#
# A l'informe NO cal cridar-la (Build-Document copia '0 CAPCALERA.docx' i ja ho
# hereta tot); qui la fa servir es el generador de VISTES dels catalegs.
function Format-ApplyBaseStyle($doc) {
    $cfg = $Script:ReportFormatConfig
    try {
        $normal = $doc.Styles.Item(-1)          # -1 = wdStyleNormal
        $normal.Font.Name = $cfg.BodyFontName
        $normal.Font.Size = $cfg.BodyFontSize
        $normal.ParagraphFormat.Alignment = $cfg.BodyAlignment
        $normal.ParagraphFormat.SpaceBefore = 0
        $normal.ParagraphFormat.SpaceAfter = 0
        # wdLineSpaceMultiple = 5; amb aquesta regla, LineSpacing va en punts on
        # 12 pt = 1 linia (1,15 linies -> 13,8).
        $normal.ParagraphFormat.LineSpacingRule = 5
        $normal.ParagraphFormat.LineSpacing = ([double]$cfg.BaseLineSpacing * 12)
    } catch { }
    # Que la Calibri del TEMA no s'escoli enlloc.
    try {
        $doc.Content.Font.Name = $cfg.BodyFontName
        $doc.Content.Font.Size = $cfg.BodyFontSize
    } catch { }
    try {
        $ps = $doc.PageSetup
        $ps.TopMargin    = [double]$cfg.PageMarginTopPt
        $ps.RightMargin  = [double]$cfg.PageMarginRightPt
        $ps.BottomMargin = [double]$cfg.PageMarginBottomPt
        $ps.LeftMargin   = [double]$cfg.PageMarginLeftPt
    } catch { }
}

function Format-Section {
    param($sel, $text)
    _NouParagraf $sel $Script:ReportFormatConfig.SectionIndentCm
    [void](_EscriuRang $sel ([string]$text).ToUpper() -Pla)
}

# SUBSECCIO: text normal, sense subratllat (decisio de l'usuari, agost 2026).
# El subratllat ha passat al TITOL DE BLOC, que es el nivell de mes amunt.
function Format-Subsection {
    param($sel, $text)
    _NouParagraf $sel $Script:ReportFormatConfig.SubsectionIndentCm
    [void](_EscriuRang $sel ([string]$text) -Pla)
}

# TITOL DE BLOC: el nivell de MES AMUNT d'un informe, per sobre de les seccions
# del cataleg. MAJUSCULES i SUBRATLLAT.
#
# Els informes de Llicencia en tenen quatre -DOCUMENTACIO PROJECTE, PROJECTE i
# les dues de DOCUMENTACIO NECESSARIA ABANS/DESPRES- i, a dins de cada un, hi
# van les seccions i subseccions de REQ1. Sense aquest nivell, el titol del bloc
# i la seccio de REQ1 es veien igual i no es distingia que penjava de que.
#
# La jerarquia sencera:
#   Format-BlockTitle   MAJUSCULES + subratllat   (bloc de l'informe)
#   Format-Section      MAJUSCULES                (seccio del cataleg)
#   Format-Subsection   tal qual                  (subseccio del cataleg)
function Format-BlockTitle {
    param($sel, $text)
    _NouParagraf $sel $Script:ReportFormatConfig.SectionIndentCm
    $r = _EscriuRang $sel ([string]$text).ToUpper() -Pla
    if ($null -ne $r) { try { $r.Font.Underline = 1 } catch { } }   # 1 = wdUnderlineSingle
}

function Format-Item {
    param($sel, [string]$number, [string]$text, [switch]$IsChild)
    _NouParagraf $sel (_SagniaLinia $IsChild)
    # El numero en negreta PEL RANG (vegeu _EscriuRang): nomes pot tocar el
    # numero, i el cos no se la pot encomanar.
    $rNum = _EscriuRang $sel ("$number ") -Pla
    [void](_EscriuRang $sel $text)
    if ($null -ne $rNum) { try { $rNum.Font.Bold = $true } catch { } }
}

# -Bold: negreta a TOT el paragraf. Nomes el fa servir l'informe de LLICENCIA
# (el comentari "No es disposa..." de cada punt). Per defecte no s'hi toca res,
# o sigui que enlloc mes no canvia absolutament res.
#
# S'aplica al RANG que s'acaba d'escriure, no amb $sel.Font.Bold abans de
# teclejar: aixo ultim toca el format del PUNT D'INSERCIO, i el Word no sempre
# l'aplica (es la mateixa trampa que feia sortir en negreta tot un item a
# Format-Item).
# -Separat: hi posa al davant l'espai que separa un ITEM del que hi penja
# (PrimerSubpuntSpaceBeforePt, els mateixos 12 pt que Format-Bullet -First). El fa servir
# la linia "No es disposa... / Es disposa..." de cada punt de Llicencia, que a
# l'informe fet a ma va separada del cos del punt.
#
# VA A SpaceBefore D'AQUESTA LINIA i no a SpaceAfter de l'anterior, pel mateix
# motiu que ja hi ha escrit a Format-Bullet -First: entre l'item i el comentari
# hi pot haver linies de cos, sub-punts o un enllac, i llavors l'espai separaria
# l'item del seu propi cos.
#
# -DespresDeSalt: el primer paragraf d'una pagina nova (Format-SaltPagina ja
# deixa el cursor en un paragraf buit; fer-ne un altre deixaria una linia en
# blanc damunt). El mateix que Format-ConclusionHeader.
function Format-Body {
    param($sel, [string]$text, [switch]$IsChild, [switch]$Bold, [switch]$Separat, [switch]$DespresDeSalt)
    if ($DespresDeSalt) { _Apply-Indent $sel (_SagniaLinia $IsChild); _Reset-Char $sel } else { _NouParagraf $sel (_SagniaLinia $IsChild) }
    if ($Separat) {
        try { $sel.ParagraphFormat.SpaceBefore = [double]$Script:ReportFormatConfig.PrimerSubpuntSpaceBeforePt } catch { }
    }
    $r = _EscriuRang $sel $text
    if ($Bold -and $null -ne $r) { try { $r.Font.Bold = $true } catch { } }
}

# Item amb pic (vinyeta) en lloc de numero. S'usa per a llistes que han d'anar
# amb punts i no numerades (p.ex. l'informe favorable d'activitat
# extraordinaria). El pic es escriu com a text (com el numero a Format-Item),
# coherent amb la manera com el motor marca les llistes (sense numeracio
# automatica de Word). -IsChild aplica la sangria de sub-nivell.
#
# -First marca el PRIMER punt d'una llista (el que penja directament d'un item
# numerat): en lloc de la separacio curta entre punts (BulletSpaceBeforePt) hi
# posa PrimerSubpuntSpaceBeforePt, perque el sub-punt no quedi enganxat al text de l'item.
function Format-Bullet {
    param($sel, [string]$text, [switch]$IsChild, [switch]$First)
    # Sangria francesa: el text va a LeftIndent i el pic queda a
    # LeftIndent-Hang (a l'esquerra). El tabulador despres del pic salta al
    # LeftIndent (el Word posa una parada de tabulacio implicita alli).
    $left = if ($IsChild) { $Script:ReportFormatConfig.BulletChildIndentCm }
            else          { $Script:ReportFormatConfig.BulletIndentCm }
    $hang = if ($IsChild) { $Script:ReportFormatConfig.BulletChildHangCm }
            else          { $Script:ReportFormatConfig.BulletHangCm }
    # EL PROLEG DE TOTS (_NouParagraf: fora numeracio, alineat i espaiat de la
    # configuracio, lletra del cos) i despres la sagnia francesa. Abans feia el
    # seu propi TypeParagraph + _Reset-Char i no treia la numeracio: un pic
    # despres d'un paragraf de llista (Format-ListItem) l'hauria continuada.
    _NouParagraf $sel $left
    $sel.ParagraphFormat.FirstLineIndent = (- (_CmToPoints $hang))
    # Separacio entre punts amb SpaceBefore (no linies en blanc): aixi la
    # llista surt compacta i amb el mateix aire que el document de referencia.
    # El primer punt de la llista se separa mes (PrimerSubpuntSpaceBeforePt) de l'item.
    $before = if ($First) { $Script:ReportFormatConfig.PrimerSubpuntSpaceBeforePt }
              else        { $Script:ReportFormatConfig.BulletSpaceBeforePt }
    try { $sel.ParagraphFormat.SpaceBefore = [double]$before } catch { }
    # Pic Unicode (U+2022) escrit per codepoint per no dependre de l'encoding.
    [void](_EscriuRang $sel ([string]([char]0x2022) + "`t") -Pla)
    [void](_EscriuRang $sel $text)
}

# Sub-paragraf sagnat SENSE pic (p.ex. la nota del "Dret d'admissio" a
# l'informe favorable): mateixa sangria que un punt pero sense vinyeta.
function Format-Note {
    param($sel, [string]$text)
    _NouParagraf $sel $Script:ReportFormatConfig.NoteIndentCm
    try { $sel.ParagraphFormat.SpaceBefore = [double]$Script:ReportFormatConfig.BulletSpaceBeforePt } catch { }
    [void](_EscriuRang $sel $text)
}

# Una linia de la FITXA D'AJUDA d'un requeriment ("Norma: ...", "Criteri: ...").
# Gris i mes petita que el cos, sagnada com una nota.
#
# NO ES TEXT DE L'INFORME. Nomes la crida la VISTA en Word d'un cataleg
# (VistaWord.ps1), que es el document de consulta de l'inspector; l'informe que
# es dona al titular no la pot arribar a demanar mai perque Build-CatalegBlocs
# nomes emet els blocs d'ajuda quan se li passa -AmbAjuda, i qui genera
# l'informe no ho fa. El gris no es decoracio: es el que fa que, en un full
# imprès, es vegi de cop que allo no forma part del requeriment.
#
# El color es posa al RANG del que s'acaba d'escriure i no a la Selection
# sencera: si es deixes enganxat a $sel, el paragraf seguent l'heretaria, que es
# el mateix parany que ja documenta Format-Nivell amb l'OutlineLevel.
function Format-Ajuda {
    param($sel, [string]$text)
    _NouParagraf $sel $Script:ReportFormatConfig.AjudaIndentCm
    try { $sel.ParagraphFormat.SpaceBefore = [double]$Script:ReportFormatConfig.AjudaSpaceBeforePt } catch { }
    $r = _EscriuRang $sel $text
    if ($null -ne $r) {
        try {
            $r.Font.Size   = [double]$Script:ReportFormatConfig.AjudaFontSize
            $r.Font.Italic = $true
            $r.Font.Color  = [int]$Script:ReportFormatConfig.AjudaColorRgb
        } catch { }
    }
}

# Etiqueta de subseccio dins del cos (p.ex. "RETOLS INFORMATIUS"): text normal
# (no negreta) amb un espai a sota per separar-la del que ve. S'usa quan una
# seccio te un rotul propi seguit del seu contingut sense linia en blanc.
function Format-Label {
    param($sel, [string]$text)
    _NouParagraf $sel 0
    try { $sel.ParagraphFormat.SpaceAfter = [double]$Script:ReportFormatConfig.LabelSpaceAfterPt } catch { }
    [void](_EscriuRang $sel $text)
}

function Format-Url {
    param($sel, [string]$url, [switch]$IsChild)
    _NouParagraf $sel (_SagniaLinia $IsChild)
    $r = _EscriuRang $sel $url -Pla
    if ($null -eq $r) { return }
    # La mida, AL RANG (abans es canviava la del cursor i es tornava a posar).
    try { $r.Font.Size = [double]$Script:ReportFormatConfig.UrlFontSize } catch { }
    try {
        $h = $sel.Document.Hyperlinks.Add($r, $url)
        # L'hipervincle pot tornar a escriure el text: la mida, un altre cop.
        try { $h.Range.Font.Size = [double]$Script:ReportFormatConfig.UrlFontSize } catch { }
    } catch { }
}

# Paragraf PLA: sense sagnia, sense pic, sense numero i sense espaiats propis.
# El fa servir l'ANNEX 1 de Llicencia, que a la plantilla de l'usuari es text
# corrent (i el full de signatures del final, a cos 9).
#   -Bold  : tot el paragraf en negreta (els dos titols de l'annex)
#   -Size  : cos en punts (0 = el del document)
function Format-Plain {
    param($sel, [string]$text, [switch]$Bold, [int]$Size = 0)
    _NouParagraf $sel 0
    $r = _EscriuRang $sel $text
    if ($null -eq $r) { return }
    if ($Bold) { try { $r.Font.Bold = $true } catch { } }
    if ($Size -gt 0) { try { $r.Font.Size = $Size } catch { } }
}

# CONTINUA EL PARAGRAF que s'acaba d'escriure, en comptes d'obrir-ne un de nou.
# Tots els altres Format-* comencen amb TypeParagraph; aquest no, i per aixo
# serveix per a l'aclariment que a la plantilla va DINS del punt de l'ANNEX 1.
function Format-Append {
    param($sel, [string]$text)
    if ([string]::IsNullOrWhiteSpace($text)) { return }
    Type-RichText $sel $text
}

# UN PARAGRAF DE LLISTA DE WORD DE VERITAT (numeracio automatica), no un numero
# escrit com a text.
#
# PER QUE: a la resta de l'informe el numero s'escriu (Format-Item teclegia
# "N. ") perque el document ja surt fet i ningu hi ha d'afegir res. Aqui es al
# reves: el paragraf surt BUIT i l'usuari hi escriu les modificacions o les
# observacions un cop generat el Word, i llavors vol que en prement Enter el
# Word li continui la llista sol.
#
# PERO EL FORMAT EL DIU AQUEST MODUL, NO EL WORD. ApplyNumberDefault posa la
# llista per defecte del Word: canvia l'estil del paragraf ("Paragraf de
# llista"), la sagnia (la seva, 0,63 / 1,27 cm) i el format del cursor. Era
# l'unic Format-* que deixava decidir el Word, i d'aqui va sortir la MNS
# d'octubre de 2026: el paragraf seguent, en treure-li la numeracio, quedava en
# Calibri. Ara, DESPRES d'aplicar la numeracio, es torna a posar el que mana la
# configuracio: la lletra del cos (_Reset-Char) i la geometria de les LLISTES
# de l'informe, la mateixa que els punts amb pic (Format-Bullet de 1r nivell):
# el numero a BulletIndentCm - BulletHangCm i el text a BulletIndentCm.
#
# -Pics: la mateixa llista pero amb pics (la marca [LLISTA] del cataleg, dins
# d'un requeriment: numerada, el Seguiment la confondria amb requeriments).
# AMB AIRE AL DAMUNT (PrimerSubpuntSpaceBeforePt, com el primer sub-punt), pero
# posat com a espai DESPRES del paragraf d'abans i no com a espai abans del de la
# llista: l'usuari hi escriu i prem Enter, i el Word copia el format del paragraf
# al seguent; amb "espai abans" a la llista, CADA element en tindria (petició de
# l'usuari, octubre 2026: nomes abans de la llista).
function Format-ListItem {
    param($sel, [string]$text = '', [switch]$Pics)
    # L'aire de damunt la llista nomes si el paragraf d'abans te TEXT. Si es
    # una linia en blanc (l'aire d'item de la MNS/MS, desembre 2026: "hi ha un
    # espacio despues del parrafo que em sobra"), la separacio ja hi es i els
    # 12 pt hi afegien mitja linia mes.
    if ($Pics -and -not (_ParagrafActualBuit $sel)) {
        $aire = [double]$Script:ReportFormatConfig.PrimerSubpuntSpaceBeforePt
        try { if ([double]$sel.ParagraphFormat.SpaceAfter -lt $aire) { $sel.ParagraphFormat.SpaceAfter = $aire } } catch { }
    }
    _NouParagraf $sel 0
    try {
        if ($Pics) { $sel.Range.ListFormat.ApplyBulletDefault() }
        else       { $sel.Range.ListFormat.ApplyNumberDefault() }
    } catch { }
    _Reset-Char $sel
    _FormatParagrafCos $sel $Script:ReportFormatConfig.BulletIndentCm $Script:ReportFormatConfig.BulletHangCm
    [void](_EscriuRang $sel $text)
}

function Format-Spacer {
    param($sel)
    _NouParagraf $sel 0
}

# LA FRASE DE TANCAMENT ("Ho poso al seu coneixement als efectes oportuns,")
# VA SEMPRE SEPARADA de la frase d'abans per UNA linia en blanc (petició de
# l'usuari, setembre 2026: a molts informes quedava enganxada a la conclusio).
#
# Cada informe hi arriba per un cami diferent (les conclusions de REQ1/TERMINI/
# MNS, el tancament de Llicencia, els dos d'ACT_EXTR) i en uns hi havia ja un
# paragraf buit al davant i en altres no. Per aixo no es posa un espai a cegues:
# Format-SeparaAnterior mira el paragraf on es (l'ultim escrit) i nomes n'hi
# posa un si NO es buit. Aixi sempre n'hi ha exactament un, vingui d'on vingui.
#
# _EsFraseTancament es PURA: la frase es reconeix pel principi, sense
# negretes ni majuscules, perque ve del cataleg i s'hi pot editar.
function _EsFraseTancament([string]$text) {
    $t = ([string]$text).Replace('**', '').Replace('//', '').Trim().ToLowerInvariant()
    return $t.StartsWith('ho poso al seu coneixement')
}

# El paragraf on es el cursor (l'ultim escrit) es una linia en blanc? Si no es
# pot llegir, es diu que NO: es el costat que deixa les coses com eren.
function _ParagrafActualBuit($sel) {
    $t = ''
    try { $t = [string]$sel.Paragraphs.Item(1).Range.Text } catch { return $false }
    return [string]::IsNullOrWhiteSpace($t.Trim([char]13, [char]10, [char]7, [char]11, [char]12, ' ', [char]9))
}

function Format-SeparaAnterior {
    param($sel)
    if (_ParagrafActualBuit $sel) { return }
    Format-Spacer $sel
}

# L'AIRE ENTRE BLOCS, PER NOM. Abans cada informe escrivia
#   if ($cfg.SpacerAfterSection) { Format-Spacer $sel }
# i n'hi havia TRENTA-QUATRE d'aquests escampats per Document.ps1,
# Llicencia.ps1, ModTrans.ps1 i VistaWord.ps1. Amb aixo, afegir una bandera
# nova volia dir trobar-los tots, i cap dels que ACT_EXTR posava a la fixa no
# la mirava.
#
# Ara la clau es el NOM del bloc que s'acaba d'escriure i la bandera es resol
# en un sol lloc. Canviar l'aire d'un tipus de bloc es tocar $ReportFormatConfig
# i prou.
$Script:AireFlagPerClau = @{
    'seccio'        = 'SpacerAfterSection'
    'subseccio'     = 'SpacerAfterSubsection'
    'item'          = 'SpacerAfterItem'
    'intro'         = 'SpacerAfterIntro'
    'introparagraf' = 'SpacerAfterIntroParagraph'
    'conclusions'   = 'SpacerBeforeConclusionsBlock'
}

# Hi va aire despres d'un bloc d'aquesta mena? PURA: es pot provar sense Word.
# Una clau desconeguda retorna $false -mai un espai per sorpresa- i tampoc no
# peta: un informe no s'ha de perdre per un nom mal escrit.
function Test-FormatAire([string]$clau) {
    $flag = $Script:AireFlagPerClau[([string]$clau).ToLower()]
    if ([string]::IsNullOrWhiteSpace($flag)) { return $false }
    return [bool]$Script:ReportFormatConfig.$flag
}

function Format-Aire($sel, [string]$clau) {
    if (Test-FormatAire $clau) { Format-Spacer $sel }
}

# SALT DE PAGINA. El fa servir l'ANNEX 1 de Llicencia (el full de signatures
# comenca en pagina nova). Aqui, i no al cridador, perque tocar el Word per
# format nomes ho fa aquest modul.
$Script:WdPageBreak = 7        # wdPageBreak

function Format-SaltPagina($sel) {
    try { [void]$sel.InsertBreak($Script:WdPageBreak) } catch { }
}

# UNA FILA DEL REPORTATGE FOTOGRAFIC (Fotos.ps1): una foto, o dues verticals de
# costat, centrades; i a sota "Foto n" de cada una, al mateix centre. $fila:
# @{ Fotos = @( @{ Path; Num; AmpleCm } ) }.
# Sense taula: dues TABULACIONS CENTRADES (al mig de la pagina, o a 3,25 cm a
# cada costat del mig si n'hi ha dues), les mateixes a la linia de les fotos i
# a la del peu: la foto inline es comporta com un caracter i queda centrada a la
# tabulacio, i el "Foto n" de sota hi queda exactament a sota. L'ample es fixa
# amb la proporcio bloquejada (l'alt el posa el Word). L'interlineat, senzill: un
# "exacte" retallaria la foto.
$Script:WdAlignTabCenter = 1   # wdAlignTabCenter
$Script:WdLineSpaceSingle = 0  # wdLineSpaceSingle
$Script:FotosSeparacioCm = 3.25
function _FotosTabulacions($sel, $centres) {
    try { $sel.ParagraphFormat.TabStops.ClearAll() } catch { }
    foreach ($c in @($centres)) { try { [void]$sel.ParagraphFormat.TabStops.Add([double]$c, $Script:WdAlignTabCenter) } catch { } }
    try { $sel.ParagraphFormat.LineSpacingRule = $Script:WdLineSpaceSingle } catch { }
}

function Format-Fotos($sel, $fila) {
    $fotos = @($fila.Fotos)
    if ($fotos.Count -eq 0) { return }
    $ample = 0
    try { $ample = [double]$sel.PageSetup.PageWidth - [double]$sel.PageSetup.LeftMargin - [double]$sel.PageSetup.RightMargin } catch { $ample = 0 }
    if ($ample -le 0) { $ample = (_CmToPoints 16) }
    $mig = $ample / 2
    $centres = if ($fotos.Count -ge 2) { @(($mig - (_CmToPoints $Script:FotosSeparacioCm)), ($mig + (_CmToPoints $Script:FotosSeparacioCm))) } else { @($mig) }
    _NouParagraf $sel 0
    _FotosTabulacions $sel $centres
    try { $sel.ParagraphFormat.SpaceBefore = [double]$Script:ReportFormatConfig.ConclusionSpaceAfterPt } catch { }
    foreach ($f in $fotos) {
        $sel.TypeText("`t")
        $shp = $sel.InlineShapes.AddPicture([string]$f.Path, $false, $true)
        try { $shp.LockAspectRatio = -1 } catch { }   # msoTrue
        $shp.Width = (_CmToPoints ([double]$f.AmpleCm))
        $fi = $shp.Range.End
        $sel.SetRange($fi, $fi)
    }
    _NouParagraf $sel 0
    _FotosTabulacions $sel $centres
    try { $sel.ParagraphFormat.SpaceAfter = [double]$Script:ReportFormatConfig.ConclusionSpaceAfterPt } catch { }
    [void](_EscriuRang $sel ((@($fotos | ForEach-Object { "`t" + 'Foto ' + [string]$_.Num })) -join '') -Pla)
}

# NIVELL D'ESQUEMA (OutlineLevel) del paragraf que s'acaba d'escriure. NO canvia
# com es veu: nomes el fa sortir al panell de navegacio del Word. El fan servir
# les VISTES dels catalegs.
#
# COMPTE: el Word HERETA el nivell al paragraf seguent, o sigui que el cos l'ha
# de tornar sempre a $WdOutlineBody. Posar-lo un sol cop al final no serveix.
$Script:WdOutlineBody = 10     # wdOutlineLevelBodyText

function Format-Nivell($sel, [int]$n) {
    try { $sel.ParagraphFormat.OutlineLevel = $n } catch { }
}

function Format-Conclusion {
    param($sel, [string]$text)
    _NouParagraf $sel $Script:ReportFormatConfig.ConclusionIndentCm
    # "Space After" propi del paragraf (en punts). Es robust a la
    # compactacio visual del Word que feia que els paragrafs buits no
    # es veiessin entre conclusions.
    try { $sel.ParagraphFormat.SpaceAfter = [double]$Script:ReportFormatConfig.ConclusionSpaceAfterPt } catch { }
    [void](_EscriuRang $sel $text)
}

# Titol del bloc de conclusions: text centrat i en negreta.
# NO fem reset d'alignment al final (anava AL MATEIX paragraf i feia que
# 'CONCLUSIONS' sortis alineat a l'esquerra). En lloc d'aixo, Format-Conclusion
# i la resta de Format-* es defineixen amb el seu Alignment explicit.
#
# -DespresDeSalt: just darrere d'un Format-SaltPagina. El Word, en inserir el
# salt, ja deixa el cursor en un paragraf NOU i buit a la pagina seguent; fer-ne
# un altre deixava una linia en blanc de mes damunt del titol (REPORTATGE
# FOTOGRAFIC, octubre 2026). Aqui s'escriu al paragraf on es.
function Format-ConclusionHeader {
    param($sel, [string]$text, [switch]$DespresDeSalt)
    if ($DespresDeSalt) { _Apply-Indent $sel 0; _Reset-Char $sel } else { _NouParagraf $sel 0 }
    try { $sel.ParagraphFormat.Alignment = 1 } catch { }   # 1 = wdAlignParagraphCenter
    try { $sel.ParagraphFormat.SpaceAfter = [double]$Script:ReportFormatConfig.ConclusionHeaderSpaceAfterPt } catch { }
    $r = _EscriuRang $sel $text -Pla
    if ($null -ne $r) { try { $r.Font.Bold = $true } catch { } }
}

# Type-RichText: escriu text al document interpretant marcadors inline:
#   **negreta**   -> text en negreta
#   //cursiva//   -> text en cursiva
# La resta s'escriu normal. Es respecta el format de paragraf actual.
function Type-RichText {
    param($sel, [string]$text)
    if ([string]::IsNullOrEmpty($text)) { return }
    # Primer s'escriu TOT el text (sense les marques) apuntant on comenca i on
    # acaba cada tros marcat; la negreta i la cursiva es posen DESPRES, al rang
    # de cada tros. Mai al cursor: vegeu _EscriuRang.
    $rx = [regex]'\*\*(.+?)\*\*|//(.+?)//'
    $trossos = New-Object System.Collections.ArrayList
    $pos = 0
    foreach ($m in $rx.Matches($text)) {
        if ($m.Index -gt $pos) { $sel.TypeText($text.Substring($pos, $m.Index - $pos)) }
        $negreta = $m.Groups[1].Success
        $t = if ($negreta) { $m.Groups[1].Value } else { $m.Groups[2].Value }
        $ini = $sel.Range.Start
        $sel.TypeText($t)
        [void]$trossos.Add(@{ Ini = $ini; Fi = $sel.Range.End; Negreta = $negreta })
        $pos = $m.Index + $m.Length
    }
    if ($pos -lt $text.Length) { $sel.TypeText($text.Substring($pos)) }
    foreach ($t in $trossos) {
        if ($t.Fi -le $t.Ini) { continue }
        try {
            $r = $sel.Document.Range($t.Ini, $t.Fi)
            if ($t.Negreta) { $r.Font.Bold = $true } else { $r.Font.Italic = $true }
        } catch { }
    }
}
