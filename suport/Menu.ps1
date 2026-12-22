#requires -Version 5.1
<#
.SYNOPSIS
  El menu principal del programa (Pas 1) i el segell d'ultima execucio.

.DESCRIPTION
  Select-Mode vivia dins de Seguiment.ps1 -el fitxer de l'eina "Informe de
  seguiment"-, i son 550 linies que no hi tenen res a veure: es LA PRIMERA
  PANTALLA del programa, la que crida Main (Wizard.ps1) i des d'on surten totes
  les eines. Que estava mal posat ho deia la propia suite: QUATRE dels sis
  guards que llegien Seguiment.ps1 eren guards del MENU (el titol acotat pel
  xip, el $result.Choice amb closure, el boto de la carpeta i l'ordre dels
  informes).

  Ve amb ell el SEGELL d'ultima execucio, que nomes serveix per pintar la data
  sota cada rajola.

  Nomes defineix; les dues variables de nivell superior
  ($Script:AccionsSenseSegell i $Script:SegellPropi) son llistes, no calculen res.
#>

# Pantalla inicial (Pas 1): un sol menu que fusiona la tria de MODE i la de
# CATALEG. Cada boto mostra un nom amic (negre) i, en GRIS, el nom del document
# d'ESTRUCTURALS entre parentesis perque no destaqui tant.
#
# Formata una marca de temps ISO per mostrar-la (petita) sota les rajoles del
# menu. '(mai)' si es buida o no es pot llegir. Funcio PURA (testejable).
#
# $ambHora = $false dona NOMES LA DATA. La fa servir la rajola "Copiar informes",
# que a l'espai de l'hora hi te l'interruptor A/M (l'hora, alli, no interessa).
function _FormatRunStamp([string]$iso, [bool]$ambHora = $true) {
    if ([string]::IsNullOrWhiteSpace($iso)) { return '(mai)' }
    $fmt = if ($ambHora) { 'dd/MM/yy HH:mm' } else { 'dd/MM/yy' }
    try { return ([datetime]::Parse($iso)).ToString($fmt) } catch { return '(mai)' }
}

# Llegeix una marca de temps d'"ultima execucio" d'un JSON d'estat. Torna el
# text ISO tal qual (o '' si no hi es): QUI la formata decideix si vol l'hora,
# i aixi el segell normal i el de l'interruptor llegeixen pel mateix cami.
function _LastRunIso($jsonPath, $prop) {
    if ([string]::IsNullOrWhiteSpace($jsonPath) -or -not (Test-Path -LiteralPath $jsonPath -ErrorAction SilentlyContinue)) { return '' }
    try {
        $o = Read-JsonFile $jsonPath
        if ($null -ne $o -and $o.PSObject.Properties[$prop]) {
            # Read-JsonIso (Json.ps1): el 5.1 deixa la marca com a cadena i el
            # pwsh 7 la converteix a [datetime], i un [datetime] a [string] surt
            # en el format de la CULTURA de la maquina -que _FormatRunStamp ja no
            # sap tornar a parsejar-. Normalitzar-ho es de tothom qui llegeix una
            # data d'un estat, per aixo es fa en UN sol lloc.
            return [string](Read-JsonIso $o.$prop)
        }
    } catch { }
    return ''
}


# ----------------------------------------------------------------------------
# SEGELL D'ULTIMA EXECUCIO DE LES EINES
# ----------------------------------------------------------------------------
# Sota cada rajola del menu hi surt quan es va fer servir aquella eina per
# ultima vegada. Un SOL registre per a totes, indexat per ACCIO:
#
#     local\base-dades-activitats\eines-state.json   ->  { "<accio>": "<ISO>" }
#
# Abans cada segell tenia el seu fitxer i el seu nom de propietat i el menu els
# llegia un per un; amb onze rajoles aixo seria pura duplicitat. Es marca en UN
# SOL LLOC: al despatxador de Main (Wizard.ps1), quan l'eina torna. Per tant la
# data vol dir "l'ultima vegada que has obert i tancat aquesta eina".
#
# Accions que NO son eines (tipus d'informe i pantalles de sistema): no porten
# segell. Qualsevol rajola NOVA en te automaticament, sense tocar cap llista.
$Script:AccionsSenseSegell = @('nou', 'seguiment', 'actextr', 'llicencia', 'modtrans', 'llicdb', 'config', 'editcataleg')

# Excepcio: dues eines ja escriuen la seva PROPIA marca quan han treballat de
# debo (la necessiten per anar en incremental), i aquella data es mes precisa que
# "has obert l'eina". Es llegeix primer i, si no hi es, es cau al registre.
$Script:SegellPropi = @{
    informesdb     = @{ Fitxer = 'informes-db.json';          Prop = 'actualitzat_el' }
    copiarinformes = @{ Fitxer = 'copia-informes-state.json'; Prop = 'copiat_el' }
    revisarmobil   = @{ Fitxer = 'mobil-state.json';          Prop = 'revisat_el' }
}

function _EinesStatePath {
    if ([string]::IsNullOrWhiteSpace($LocalActivitatsDir)) { return '' }
    return [string](Join-Path $LocalActivitatsDir 'eines-state.json')
}

# Apunta que aquesta eina s'acaba de fer servir. No llanca mai: si la carpeta no
# hi es (unitat de xarxa fora de servei), el menu ha de seguir funcionant igual.
function _MarcaEinaUsada([string]$accio) {
    if ([string]::IsNullOrWhiteSpace($accio)) { return }
    try {
        $p = _EinesStatePath
        if ([string]::IsNullOrWhiteSpace($p)) { return }
        $dir = Split-Path -Parent $p
        if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        $dades = [ordered]@{}
        $o = Read-JsonFile $p
        if ($null -ne $o) {
            foreach ($pr in $o.PSObject.Properties) { $dades[$pr.Name] = [string]$pr.Value }
        }
        $dades[$accio] = (Get-Date).ToString('o')
        # [pscustomobject] (i no el diccionari pelat): es l'idioma que ja fa
        # servir la resta del programa i a PowerShell 5.1 serialitza segur com un
        # objecte JSON, conservant l'ordre.
        Write-JsonFile $p ([pscustomobject]$dades) 5
    } catch { }
}

# La marca (ISO) del segell d'una eina, i el text que se'n pinta. Van partides
# perque l'interruptor de "Copiar informes" vol LA MATEIXA marca amb un altre
# format (data sola): duplicar la cerca hauria estat la manera que un dia els
# dos segells diguessin coses diferents.
function _LastRunIsoEina([string]$accio) {
    if ([string]::IsNullOrWhiteSpace($accio)) { return '' }
    if ($Script:SegellPropi.Contains($accio) -and -not [string]::IsNullOrWhiteSpace($LocalActivitatsDir)) {
        $d = $Script:SegellPropi[$accio]
        $t = _LastRunIso (Join-Path $LocalActivitatsDir $d.Fitxer) $d.Prop
        if (-not [string]::IsNullOrWhiteSpace($t)) { return $t }
    }
    return (_LastRunIso (_EinesStatePath) $accio)
}

function _LastRunEina([string]$accio) {
    return (_FormatRunStamp (_LastRunIsoEina $accio))
}

# ----------------------------------------------------------------------------
# L'AJUDA DE CADA EINA (el "?" petit de la cantonada de cada rajola)
# ----------------------------------------------------------------------------
# Una o dues frases que diuen QUE FA l'eina, indexades per ACCIO, com el segell.
# Clicar el "?" mostra el text i NO obre l'eina. Hi ha prova que CADA rajola del
# menu en te: una eina nova sense text fa petar les proves, no surt sense ajuda.
# Cometes dobles i apostrof recte: el tipografic tanca un literal amb '...'.
$Script:AjudaEines = @{
    ruta              = "Escrius els ID GIA de les activitats que vols visitar i et calcula la ruta més curta des de la base, amb un mapa numerat que pots imprimir."
    planol            = "Pinta les parcel·les amb activitats del color del seu estat i amb els ID GIA, i en puja una còpia al Drive per al mòbil. L'interruptor A/M de sota el fa sol [PROGRAMACIO]."
    coordenades       = "Repassa per zones, sobre un mapa, on hi ha cada activitat i et deixa corregir-ne la posició. Et baixes un Excel amb les coordenades noves: no toca l'Excel d'activitats."
    precintades       = "Obre al navegador el mapa i el llistat públic de les activitats precintades."
    controlsperiodics = "Activitats de l'annex II, III o apartat 561 amb les dates dels controls periòdics; en fa els informes i els correus. En A, [PROGRAMACIO] deixa a Esborranys els correus dels vençuts."
    recordatoris      = "Envia recordatoris periòdics per correu als titulars que tenen un requeriment o un precinte pendent, segons la base d'informes."
    informesdb        = "Recorre la carpeta dels informes fets i n'actualitza la base: la data, l'ID GIA i la conclusió de cada un. L'interruptor A/M de sota ho fa sol [PROGRAMACIO]."
    informesdbedit    = "Mostra la base d'informes amb l'estat de cada activitat, amb filtres i exportació a CSV. Hi pots corregir la conclusió breu d'un informe o fer que s'ignori."
    plaverificacio    = "Els indicadors de la Memòria del Pla de verificació d'un any (previstes, realitzades, denúncies, EC-PCA i greus), en el format del programa, per copiar-los al Word."
    copiarinformes    = "Copia els informes nous a la carpeta de còpia, tots junts, sense esborrar mai res. L'interruptor A/M de sota ho fa sol [PROGRAMACIO]."
    convertirpdf      = "Converteix un informe de Word (o una carpeta sencera) a PDF i, si ho marques, el signa amb AutoFirma."
    comprovarexcel    = "Comprova que les activitats que la base d'informes té en Precinte / Cessament també ho tinguin marcat a l'Excel d'activitats, i que hi consti la data de la darrera visita d'inspecció. Et llista les que no."
    giabase           = "Entra al GIA i baixa els Excel d'Activitats i d'Establiments a la carpeta del programa. En A, [PROGRAMACIO]; si la web no respon, ho torna a provar al cap d'una hora."
    excelerrors       = "Busca errors a l'Excel d'activitats (dades que falten, mal escrites o del tècnic) i els exporta per tipus. En A, [PROGRAMACIO] envia per correu els tres llistats."
    salut             = "Envia al departament de Salut l'Excel amb la fulla Salut de la base i les altes, els canvis de titular i les baixes des de l'últim correu. En A, ho envia sol [PROGRAMACIO]."
    seguimentgia      = "Llistats de seguiment del GIA (precintes, denúncies, decret, sonometria, annex II, controls del RC112) en Excel o PDF, i per correu. En A, cada dues setmanes s'envia sol."
    emailtextos       = "Edita l'assumpte i el text de TOTS els correus del programa: el de l'informe (mòbil i Enviar correu), els recordatoris, els controls periòdics i el seguiment."
    enviarcorreu      = "Envia al titular, des de l'ordinador, el correu amb els requeriments de qualsevol informe ja fet (el tries; el més recent surt triat), amb el mateix format que el del mòbil."
    normativa         = "Baixa a la carpeta local\normativa el text vigent de totes les normes (les de REQ1 i les dels marcadors), cada una amb un nom que diu de quin tema és, i en fa un índex en Excel."
    revisio           = "Mira si la normativa dels requeriments encara és vigent, si els enllaços funcionen i si tots els punts de REQ1 tenen la fitxa d'informació. Pot baixar també la normativa nova. Ho deixa en un Excel."
    revisarmobil      = "Tot el que arriba del mòbil (per Google Drive): en fa els informes en Word i n'envia els correus. L'interruptor A/M de sota ho fa sol cada 5 minuts, mentre el programa és obert."
}

function _AjudaEina([string]$accio) {
    if ([string]::IsNullOrWhiteSpace($accio) -or -not $Script:AjudaEines.Contains($accio)) { return '' }
    # [PROGRAMACIO]: quan es fa sol aquell automatisme ("cada dia a les 13:00",
    # "cada dilluns a les 13:00"; ModeAutomatic.ps1, que es carrega DESPRES
    # d'aquest fitxer i es pot canviar a Configuracio): es resol en ensenyar-lo.
    return ([string]$Script:AjudaEines[$accio]).Replace('[PROGRAMACIO]', (Get-ProgramacioText $accio)).Replace('[HORA_AUTO]', (Get-AutoHoraText))
}

# ON VA CADA GRUP D'EINES (pura: es prova sense WinForms).
#
# Abans les eines anaven SOTA els tipus d'informe, un grup per fila: la
# finestra feia ~980 px d'alt i en un portatil (o amb el Windows al 125%)
# calia fer scroll. Ara van en una COLUMNA a la dreta, en una GRAELLA de
# quatre rajoles d'ample (octubre 2026: l'usuari va demanar que tot quedes
# alineat, i amb files de 5, 4, 2+2 i 3 rajoles no hi havia graella). Els
# grups son de quatre (CARRER, TITULARS, BASE D'INFORMES) i els de dues
# comparteixen fila (GIA | NORMATIVA): com que entre grups hi ha el MATEIX
# espai que entre rajoles, NORMATIVA cau just a la tercera columna.
#
# Rep el nombre de rajoles de cada grup i les mides; torna, per a cada grup i
# en el mateix ordre, @{ X; Fila }: la X relativa a la columna i la fila (0, 1,
# ...). L'alcada de cada fila la decideix el menu, que les estira fins a quadrar
# amb el darrer boto d'informe. Un grup mai es parteix entre dues files, i un
# grup mes ample que la columna surt sol a la seva fila (no es perd).
function _MenuDisposaGrups([int[]]$rajoles, [int]$ampleMax, [int]$tileW, [int]$tileGap) {
    $out = New-Object System.Collections.ArrayList
    $x = 0; $fila = 0
    foreach ($n in @($rajoles)) {
        $w = ([Math]::Max(1, $n) * $tileW) + (([Math]::Max(1, $n) - 1) * $tileGap)
        if ($x -gt 0 -and ($x + $w) -gt $ampleMax) { $x = 0; $fila++ }
        [void]$out.Add(@{ X = $x; Fila = $fila })
        $x += $w + $tileGap
    }
    return ,($out.ToArray())
}

# On comenca cada fila de rajoles (pura). Les files s'ESTIREN perque la de baix
# acabi a la mateixa alcada que el darrer boto d'informe ($fi); si no hi caben
# amb el pas minim, el pas minim mana (i la columna d'eines sera la mes alta).
function _MenuFilesY([int]$files, [int]$y0, [int]$fi, [int]$altRajola, [int]$pasMinim) {
    if ($files -le 0) { return ,@() }
    $out = New-Object System.Collections.ArrayList
    if ($files -eq 1) { [void]$out.Add($y0); return ,($out.ToArray()) }
    $pas = [Math]::Max([double]$pasMinim, ([double]($fi - $y0 - $altRajola) / ($files - 1)))
    for ($i = 0; $i -lt $files; $i++) { [void]$out.Add([int]($y0 + [Math]::Round($i * $pas))) }
    return ,($out.ToArray())
}

# Retorna @{ Action='nou'|'seguiment'|'actextr'; Cataleg=<FileInfo|$null> }.
# Per a 'nou', Cataleg es el .docx triat (ja no cal un segon pas de tria).
# Tancar la finestra (X) torna Action='repos': el programa queda a la safata.
# Un boto de la BANDA superior granat. Els quatre (Ajuda, Configuracio, la
# carpeta i Actualitzar) repetien les MATEIXES onze linies: nomes hi canviava la
# icona, l'amplada, la posicio i que fan en clicar.
#
# LA POSICIO LA PORTA LA TIRA i no el cridador. $tira.X es la vora dreta lliure;
# cada boto se'n menja l'amplada i deixa 8 px per al seguent, de DRETA a
# ESQUERRA. Abans cada un portava la seva resta escrita a ma ($wForm - 50, - 88,
# - 126...) i les restes NO seguien l'ordre del codi: per afegir-ne un calia
# tornar a comptar, i si et descomptaves se'n trepitjaven dos. Les posicions que
# surten son les mateixes pixel a pixel.
#
# Viu aqui i no a UiComuns.ps1 a posta: nomes la fa servir aquesta pantalla, i
# un helper compartit amb un sol client no simplifica res (vegeu CLAUDE.md).
function _BotoBanda($band, $tira, [int]$amplada, $clic) {
    $tira.X -= $amplada
    $b = New-Object System.Windows.Forms.Button
    $b.Size = New-Object System.Drawing.Size($amplada, 30)
    $b.Location = New-Object System.Drawing.Point($tira.X, 13)
    $b.Anchor = 'Top,Right'
    $b.FlatStyle = 'Flat'
    $b.ForeColor = [System.Drawing.Color]::White
    $b.BackColor = $Script:BrandMaroonBand
    $b.FlatAppearance.BorderSize = 0
    $b.FlatAppearance.MouseOverBackColor = $Script:BrandMaroonDark
    if ($null -ne $clic) { $b.add_Click($clic) }
    [void]$band.Controls.Add($b)
    $tira.X -= 8
    return $b
}

# El boto "Aturar" de la banda: atura el que corre en segon pla (els processos
# del programa i els Word/Excel que ha obert ell) i, si es vol, posa tots els
# automatismes en M. L'usuari (octubre 2026): "tots aquests errors del Word
# estan fent que no pugui ni treballar". Que es para ho decideixen
# Get-ProcessosSegonPla / _ProcesEsDelSegonPla (ModeAutomatic.ps1).
function Invoke-AturarSegonPla {
    $titol = 'Aturar el segon pla'
    $ps = @(Get-ProcessosSegonPla)
    $nProg = @($ps | Where-Object { $_.Tipus -eq 'segonpla' }).Count
    $nOff = @($ps | Where-Object { $_.Tipus -eq 'office' }).Count
    $res = $null
    if ($ps.Count -gt 0) {
        $r = [System.Windows.Forms.MessageBox]::Show(
            ("Ara mateix corren en segon pla:`n`n" +
             "  - processos del programa (automatismes): $nProg`n" +
             "  - Word o Excel oberts pel programa: $nOff`n`n" +
             "Vols aturar-los tots? Els Word i Excel que hagis obert tu NO es toquen (pero si en tens algun d'obert pel programa, perdras el que no s'hagi desat)."),
            $titol, 'YesNo', 'Question')
        if ($r -eq [System.Windows.Forms.DialogResult]::Yes) { $res = Stop-ProcessosSegonPla $ps }
    } else {
        [System.Windows.Forms.MessageBox]::Show("No hi ha res del programa corrent en segon pla.", $titol, 'OK', 'Information') | Out-Null
    }
    $r2 = [System.Windows.Forms.MessageBox]::Show(
        ("Vols posar tambe TOTS els automatismes en M (manual)?`n`nAixi no es tornaran a engegar sols fins que els tornis a posar en A (l'interruptor de sota cada rajola, o Configuraci" + [char]0x00F3 + " -> Automatismes)."),
        $titol, 'YesNo', 'Question')
    $nApagats = 0
    if ($r2 -eq [System.Windows.Forms.DialogResult]::Yes) { $nApagats = Disable-TotsAutomatismes }
    $msg = ''
    if ($null -ne $res) { $msg += "Processos aturats: $($res.Aturats)" + $(if ($res.Errors -gt 0) { " (no se n'han pogut aturar $($res.Errors): fes-ho al Gestor de tasques)" } else { '' }) + "`n" }
    if ($r2 -eq [System.Windows.Forms.DialogResult]::Yes) { $msg += "Automatismes posats en M: $nApagats`n" }
    if ($msg -ne '') { [System.Windows.Forms.MessageBox]::Show($msg, $titol, 'OK', 'Information') | Out-Null }
}

function Select-Mode {
    # Catalegs disponibles a ESTRUCTURALS (REQ1.json, TERMINI.json...). Es
    # descobreixen sols; els noms amics dels coneguts es defineixen mes avall.
    $catalegs = @(Get-Catalegs)
    $byName = @{}
    foreach ($c in $catalegs) { $byName[$c.BaseName] = $c }

    # Noms accentuats fets amb codepoint (Seguiment.ps1 no porta BOM: un literal
    # accentuat es corromp segons l'encoding amb que PowerShell 5.1 llegeix el
    # fitxer). U+00F3 = 'o' accent tancat; U+00E0 = 'a' accent obert.
    $aG = [char]0x00E0   # a accent obert
    $eG = [char]0x00E8   # e accent obert
    $oG = [char]0x00F3   # o accent tancat
    $oT = [char]0x00F3   # o accent tancat
    $ampliacio      = 'Ampliaci' + $oT + ' termini'
    $extraordinaria = 'Activitats extraordin' + $aG + 'ries'

    # Icones (emoji astral -> ConvertFromUtf32). Es pinten al xip granat suau.
    $icoNou = [System.Char]::ConvertFromUtf32(0x1F4DD)   # 📝
    $icoSeg = [System.Char]::ConvertFromUtf32(0x1F504)   # 🔄
    $icoTer = [System.Char]::ConvertFromUtf32(0x23F1)    # ⏱
    $icoExt = [System.Char]::ConvertFromUtf32(0x1F3AA)   # 🎪
    $icoLlic = [System.Char]::ConvertFromUtf32(0x1F4DC)  # rotlle: llicencia
    $icoMns  = [System.Char]::ConvertFromUtf32(0x1F504)  # fletxes: modificacio / transmissio
    # Des del desembre de 2026, "Modificacio / Transmissio": no substancials i
    # substancials, de la Llei 20/2009 i de la 18/2020 (_ModFases).
    $mnsNom  = (_MnsNomMenu)

    # Menu ORDENAT. Cada entrada: Action, Label (nom amic), Sub (descripcio
    # curta en gris), Icon (emoji del xip), Doc (xip del document a la dreta) i,
    # per a 'nou', el Cataleg (FileInfo). Els 'nou' nomes surten si el .docx hi es.
    $menu = New-Object System.Collections.ArrayList
    # L'ORDRE DEL MENU EL DECIDEIX L'USUARI i es aquest (agost 2026):
    #   1 Requeriment - Nou   2 Requeriment - Seguiment   3 Llicencia
    #   4 Activitats extraordinaries   5 MNS / Transmissio   6 Ampliacio termini
    if ($byName.ContainsKey('REQ1'))    { [void]$menu.Add(@{ Action='nou'; Label='Requeriment - Nou'; Sub=('Cat' + $aG + 'leg de defici' + $eG + 'ncies'); Icon=$icoNou; Doc='REQ1'; Cataleg=$byName['REQ1'] }) }
    [void]$menu.Add(@{ Action='seguiment'; Label='Requeriment - Seguiment'; Sub='Sobre un informe ja fet'; Icon=$icoSeg; Doc=''; Cataleg=$null })
    # Llicencia: NO passa el cataleg (LLIC no es un cataleg de deficiencies sino
    # la capa propia de Llicencia sobre REQ1; vegeu Llicencia.ps1).
    $llicNom = 'Llic' + $eG + 'ncia (Annex II / LL Prov)'
    # 'Extra': un SEGON xip clicable a la mateixa fila, a l'esquerra del de
    # ✏️ LLIC. Obre la base de dades de llicencies (el que es recorda de cada
    # activitat per als informes seguents).
    [void]$menu.Add(@{ Action='llicencia'; Label=$llicNom; Sub='Requeriment i favorables'; Icon=$icoLlic; Doc='LLIC'; Cataleg=$null;
                       Extra=@{ Text='Dades'; Icon=([System.Char]::ConvertFromUtf32(0x1F5C2) + [char]0xFE0F); Action='llicdb' } })
    [void]$menu.Add(@{ Action='actextr'; Label=$extraordinaria; Sub='Decret 112/2010'; Icon=$icoExt; Doc='ACT_EXTR'; Cataleg=$null })
    # MNS / TRANSMISSIO: ENTRADA PROPIA. Abans s'hi arribava des de dins de
    # Llicencia (el pas 1 oferia les cinc fases juntes) i no es veia des del
    # menu. Comparteixen capcalera, tramit i base de dades amb Llicencia -per
    # aixo passen pel mateix assistent-, pero son informes a part.
    [void]$menu.Add(@{ Action='modtrans'; Label=$mnsNom; Sub=('No substancial, substancial i transmissi' + $oG); Icon=$icoMns; Doc='MODTRANS'; Cataleg=$null })
    if ($byName.ContainsKey('TERMINI')) { [void]$menu.Add(@{ Action='nou'; Label=$ampliacio; Sub='Informe de cos fix'; Icon=$icoTer; Doc='TERMINI'; Cataleg=$byName['TERMINI'] }) }
    # Qualsevol altre cataleg no llistat (p.ex. un REQ2 nou) s'afegeix al final.
    foreach ($c in $catalegs) {
        if ($c.BaseName -in 'REQ1','TERMINI') { continue }
        [void]$menu.Add(@{ Action='nou'; Label=$c.BaseName; Sub=''; Icon=$icoNou; Doc=$c.BaseName; Cataleg=$c })
    }

    $form = _NewForm
    $form.Text = 'Informes Cornella - Pas 1'
    $form.StartPosition = 'CenterScreen'

    # Banda de capcalera GRANAT (color corporatiu + titol de l'app). Nomes
    # desplaca cap avall el punt de partida ($headerHeight): la resta del menu
    # (tots els botons, ja calculats amb $y +=) no s'ha de retocar.
    $headerHeight = 56
    # LA LINIA DELS TITOLS: el de l'esquerra (INFORMES) i els de la dreta
    # (CARRER...) son a la mateixa alcada i amb el mateix estil, i les rajoles
    # i els botons comencen tots a $yContingut. Abans "Que vols fer?" anava amb
    # una altra lletra i les rajoles comencaven 5 px mes amunt que els botons.
    $yTitols = $headerHeight + 23
    $yContingut = $yTitols + 22
    $fTitolGrup = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $colTitolGrup = $Script:BrandMaroonDark
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = 'INFORMES'
    $lbl.Font = $fTitolGrup
    $lbl.ForeColor = $colTitolGrup
    $lbl.Location = New-Object System.Drawing.Point(20, $yTitols)
    $lbl.AutoSize = $true
    $form.Controls.Add($lbl)

    $fMain = New-Object System.Drawing.Font('Segoe UI', 12.5, [System.Drawing.FontStyle]::Bold)
    $fDet  = New-Object System.Drawing.Font('Segoe UI', 9.5,  [System.Drawing.FontStyle]::Regular)
    $fIcon = New-Object System.Drawing.Font('Segoe UI Emoji', 15, [System.Drawing.FontStyle]::Regular)
    $fEmoS = New-Object System.Drawing.Font('Segoe UI Emoji', 9, [System.Drawing.FontStyle]::Regular)
    $pencil = [string][char]0x270F + [char]0xFE0F   # emoji d'editar
    $emoXip = 16    # els emojis dels xips (llapis, Dades), en px
    $flags = [System.Windows.Forms.TextFormatFlags]::NoPadding
    $flagsC = [System.Windows.Forms.TextFormatFlags]::HorizontalCenter -bor [System.Windows.Forms.TextFormatFlags]::VerticalCenter -bor [System.Windows.Forms.TextFormatFlags]::NoPadding
    $colGranat = $Script:BrandMaroon
    $colSoft   = $Script:BrandMaroonSoft
    # DINS D'UNA CLOSURE, $Script:X NO es la variable de l'script: llegir-la
    # torna buit (vegeu CLAUDE.md, i hi ha un guard d'AST que no en deixa cap).
    # El ratoli sobre una rajola es pinta dins de $addTileRow, que es una
    # closure, o sigui que el color s'ha de CAPTURAR aqui, en un local, com ja
    # es fa amb la vora. Sense aixo el color arriba buit i no es veu res.
    $colTileHover  = $Script:BrandMaroonTile
    $colTileBorder = [System.Drawing.Color]::FromArgb(214, 219, 225)
    $colInk    = [System.Drawing.Color]::FromArgb(29, 39, 51)
    $colSub    = [System.Drawing.Color]::FromArgb(107, 116, 128)

    # Dibuix propietari del boto de generacio (protagonista): xip granat suau amb
    # icona a l'esquerra, titol + subtitol al centre-esquerra, i xip del document
    # a la dreta.
    $paintHandler = {
        param($sender, $e)
        $entry = $sender.Tag
        $g = $e.Graphics
        $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
        $rect = $sender.ClientRectangle
        $main = [string]$entry.Label
        $sub  = [string]$entry.Sub
        $ico  = [string]$entry.Icon
        $doc  = [string]$entry.Doc

        # Xip d'icona a l'esquerra.
        $chip = 42
        $cx = 12; $cy = [int](($rect.Height - $chip) / 2)
        $bSoft = New-Object System.Drawing.SolidBrush($colSoft)
        $g.FillRectangle($bSoft, $cx, $cy, $chip, $chip)
        $bSoft.Dispose()
        if ($ico) {
            # En COLOR (imatge): vegeu _DibuixaEmoji (UiFinestra.ps1).
            _DibuixaEmoji $g $ico (New-Object System.Drawing.Rectangle(($cx + 8), ($cy + 8), ($chip - 16), ($chip - 16))) $fIcon $colGranat
        }

        # ELS XIPS PRIMER, i despres el titol dins del que quedi: si es dibuixa
        # el titol sense limit, un nom llarg passa PER SOTA dels xips (el xip
        # "Dades" tapava el "LL Prov" de Llicencia). Amb EndEllipsis el text es
        # retalla amb punts suspensius i no pot solapar-se MAI, digui el que
        # digui i hi hagi els xips que hi hagi.
        # Xip del document a la dreta. Es CLICABLE: obre l'editor de catalegs
        # (hi dibuixem un emoji d'editar ✏️ i en guardem el rectangle per al
        # hit-test del clic, a $entry.DocChipRect).
        $entry.DocChipRect = $null
        $entry.ExtraChipRect = $null
        if (-not [string]::IsNullOrWhiteSpace($doc)) {
            $szP = New-Object System.Drawing.Size($emoXip, $emoXip)
            $szD = [System.Windows.Forms.TextRenderer]::MeasureText($g, $doc, $fDet, [System.Drawing.Size]::Empty, $flags)
            $pad = 9; $gap = 5
            $cw = $pad + $szP.Width + $gap + $szD.Width + $pad
            $chH = $szD.Height + 8
            $dx = $rect.Width - $cw - 14
            $dy = [int](($rect.Height - $chH) / 2)
            # En passar-hi el ratolí (ChipHover) es ressalta com un botó: fons més
            # intens + vora granat (el cursor passa a "mà" al MouseMove).
            $chipBg = if ($entry.ChipHover) { [System.Drawing.Color]::FromArgb(238, 208, 213) } else { $colSoft }
            $bD = New-Object System.Drawing.SolidBrush($chipBg)
            $g.FillRectangle($bD, $dx, $dy, $cw, $chH)
            $bD.Dispose()
            if ($entry.ChipHover) {
                $penH = New-Object System.Drawing.Pen($colGranat)
                $g.DrawRectangle($penH, $dx, $dy, ($cw - 1), ($chH - 1))
                $penH.Dispose()
            }
            _DibuixaEmoji $g $pencil (New-Object System.Drawing.Rectangle(($dx + $pad), ($dy + [int](($chH - $emoXip) / 2)), $emoXip, $emoXip)) $fEmoS $colGranat
            [System.Windows.Forms.TextRenderer]::DrawText($g, $doc, $fDet, (New-Object System.Drawing.Point(($dx + $pad + $szP.Width + $gap), ($dy + 4))), $colGranat, $flags)
            $entry.DocChipRect = New-Object System.Drawing.Rectangle($dx, $dy, $cw, $chH)

            # Xip EXTRA (opcional), just a l'esquerra del del document. Mateix
            # aspecte i mateix hit-test; el seu rectangle va a $entry.ExtraChipRect.
            if ($null -ne $entry.Extra) {
                $et = [string]$entry.Extra.Text
                $ei = [string]$entry.Extra.Icon
                $szEI = New-Object System.Drawing.Size($emoXip, $emoXip)
                $szET = [System.Windows.Forms.TextRenderer]::MeasureText($g, $et, $fDet, [System.Drawing.Size]::Empty, $flags)
                $ew = $pad + $szEI.Width + $gap + $szET.Width + $pad
                $ex = $dx - $ew - 8
                $exBg = if ($entry.ExtraHover) { [System.Drawing.Color]::FromArgb(238, 208, 213) } else { $colSoft }
                $bE = New-Object System.Drawing.SolidBrush($exBg)
                $g.FillRectangle($bE, $ex, $dy, $ew, $chH)
                $bE.Dispose()
                if ($entry.ExtraHover) {
                    $penE = New-Object System.Drawing.Pen($colGranat)
                    $g.DrawRectangle($penE, $ex, $dy, ($ew - 1), ($chH - 1))
                    $penE.Dispose()
                }
                _DibuixaEmoji $g $ei (New-Object System.Drawing.Rectangle(($ex + $pad), ($dy + [int](($chH - $emoXip) / 2)), $emoXip, $emoXip)) $fEmoS $colGranat
                [System.Windows.Forms.TextRenderer]::DrawText($g, $et, $fDet, (New-Object System.Drawing.Point(($ex + $pad + $szEI.Width + $gap), ($dy + 4))), $colGranat, $flags)
                $entry.ExtraChipRect = New-Object System.Drawing.Rectangle($ex, $dy, $ew, $chH)
            }
        }

        # Titol + subtitol, ACOTATS pel xip mes a l'esquerra.
        $tx = $cx + $chip + 14
        $limit = $rect.Width - 14
        if ($null -ne $entry.ExtraChipRect) { $limit = $entry.ExtraChipRect.Left }
        elseif ($null -ne $entry.DocChipRect) { $limit = $entry.DocChipRect.Left }
        $ampleText = [Math]::Max(40, $limit - $tx - 10)
        $flagsT = $flags -bor [System.Windows.Forms.TextFormatFlags]::EndEllipsis
        if (-not [string]::IsNullOrWhiteSpace($sub)) {
            $rT = New-Object System.Drawing.Rectangle($tx, 11, $ampleText, 24)
            $rS = New-Object System.Drawing.Rectangle($tx, 35, $ampleText, 20)
            [System.Windows.Forms.TextRenderer]::DrawText($g, $main, $fMain, $rT, $colInk, $flagsT)
            [System.Windows.Forms.TextRenderer]::DrawText($g, $sub,  $fDet,  $rS, $colSub, $flagsT)
        } else {
            $szM = [System.Windows.Forms.TextRenderer]::MeasureText($g, $main, $fMain, [System.Drawing.Size]::Empty, $flags)
            $rT = New-Object System.Drawing.Rectangle($tx, [int](($rect.Height - $szM.Height) / 2), $ampleText, $szM.Height)
            [System.Windows.Forms.TextRenderer]::DrawText($g, $main, $fMain, $rT, $colInk, $flagsT)
        }
    }

    $result = @{ Choice = $null }

    # ELS DOS DOCUMENTS QUE SON DE TOTS ELS INFORMES: la capcalera i les
    # conclusions. No son de cap tipus d'informe en concret -per aixo no tenen
    # xip a cap rajola- i fins ara no s'hi podia arribar des d'enlloc. Van al
    # costat de "Que vols fer?", com va demanar l'usuari.
    #
    # VA DESPRES DE $result I AMB .GetNewClosure(): un scriptblock SENSE closure
    # no veu els LOCALS de la funcio que el crea (nomes l'ambit de l'script), o
    # sigui que "$result.Choice = ..." queia sobre $null, el menu es tancava i el
    # programa sortia sense fer res. Va passar de debo.
    #
    # I SENSE EMOJI: un LinkLabel te UNA sola lletra per a tot el text, i amb la
    # Segoe UI del programa el llapis surt com un quadrat. Als xips de les
    # rajoles si que hi es perque alla el dibuixem a part, amb Segoe UI Emoji.
    # ALINEATS A LA DRETA de la columna d'informes (el marge dret dels botons),
    # a la linia dels titols: es posen despres, quan ja se'n sap l'amplada.
    $llsComuns = New-Object System.Collections.ArrayList
    foreach ($d in @(
        @{ Doc = '0 CAPCALERA';   Text = ('Cap' + [char]0x00E7 + 'alera') },
        @{ Doc = '0 CONCLUSIONS'; Text = 'Conclusions' })) {
        $ll = New-Object System.Windows.Forms.LinkLabel
        $ll.Text = [string]$d.Text
        $ll.AutoSize = $true
        $ll.Font = $fDet
        $ll.LinkColor = $colGranat
        $ll.ActiveLinkColor = $Script:BrandMaroonDark
        $ll.LinkBehavior = 'HoverUnderline'
        $ll.Tag = [string]$d.Doc
        [void]$form.Controls.Add($ll)
        $ll.add_LinkClicked({
            param($snd, $ev)
            $result.Choice = @{ Action = 'editcataleg'; Doc = [string]$snd.Tag; Cataleg = $null }
            $form.DialogResult = 'OK'
            $form.Close()
        }.GetNewClosure())
        [void]$llsComuns.Add($ll)
    }
    $xComuns = 20 + 560
    for ($il = $llsComuns.Count - 1; $il -ge 0; $il--) {
        $xComuns -= $llsComuns[$il].PreferredWidth
        $llsComuns[$il].Location = New-Object System.Drawing.Point($xComuns, ($yTitols - 1))
        $xComuns -= 14
    }
    $y = $yContingut
    foreach ($entry in $menu) {
        $btn = New-Object System.Windows.Forms.Button
        $btn.Text = ''
        $btn.Tag = $entry
        $btn.Location = New-Object System.Drawing.Point(20, $y)
        $btn.Size = New-Object System.Drawing.Size(560, 62)
        $btn.FlatStyle = 'Flat'
        $btn.BackColor = [System.Drawing.Color]::White
        $btn.FlatAppearance.BorderColor = $colTileBorder
        $btn.FlatAppearance.MouseOverBackColor = $colTileHover
        $btn.add_Paint($paintHandler)
        # Clic amb coordenades: si es damunt del xip del document (✏️), obre
        # l'editor de catalegs; si no, tria el tipus d'informe com sempre.
        $btn.add_MouseClick({
            param($s, $e)
            $en = $s.Tag
            $rc = $en.DocChipRect
            $rx = $en.ExtraChipRect
            if ($null -ne $rx -and $rx.Contains($e.Location)) {
                $result.Choice = @{ Action = [string]$en.Extra.Action; Doc = [string]$en.Doc; Cataleg = $null }
            } elseif ($null -ne $rc -and $rc.Contains($e.Location)) {
                $result.Choice = @{ Action = 'editcataleg'; Doc = [string]$en.Doc; Cataleg = $null }
            } else {
                $result.Choice = $en
            }
            $form.DialogResult = 'OK'
            $form.Close()
        }.GetNewClosure())
        # Feedback de que el xip ✏️ es clicable: cursor "mà" i ressaltat quan el
        # ratolí hi és a sobre (nomes es repinta quan l'estat de hover canvia).
        $btn.add_MouseMove({
            param($s, $e)
            $en = $s.Tag
            $rc = $en.DocChipRect
            $rx = $en.ExtraChipRect
            $over  = ($null -ne $rc -and $rc.Contains($e.Location))
            $overX = ($null -ne $rx -and $rx.Contains($e.Location))
            if ($over -ne [bool]$en.ChipHover -or $overX -ne [bool]$en.ExtraHover) {
                $en.ChipHover = $over
                $en.ExtraHover = $overX
                $s.Cursor = if ($over -or $overX) { [System.Windows.Forms.Cursors]::Hand } else { [System.Windows.Forms.Cursors]::Default }
                $s.Invalidate()
            }
        }.GetNewClosure())
        $btn.add_MouseLeave({
            param($s, $e)
            $en = $s.Tag
            if ([bool]$en.ChipHover -or [bool]$en.ExtraHover) {
                $en.ChipHover = $false; $en.ExtraHover = $false
                $s.Cursor = [System.Windows.Forms.Cursors]::Default; $s.Invalidate()
            }
        }.GetNewClosure())
        [void]$form.Controls.Add($btn)
        $y += 70
    }

    # ---- Eines: en una COLUMNA a la dreta dels tipus d'informe ---------------
    # (vegeu _MenuDisposaGrups: a sota no hi cabien sense fer scroll)
    $fiInformes = $y - 8     # on acaba el darrer boto (pas de 70, boto de 62)

    # LES EINES, PER MOMENT DE LA FEINA (octubre 2026, amb l'usuari): abans
    # s'agrupaven per d'on treuen les dades i sortien files de 5, 4, 2+2 i 3;
    # ara son quatre grups de quatre i fan una graella. Comportament per
    # rajola: 'action' tanca el menu amb l'accio; 'url' obre l'enllac public
    # SENSE tancar el menu (precintades).
    $urlPrec = 'https://xexifm.github.io/informes-Cornella/precintades.html'
    $tiPin   = [System.Char]::ConvertFromUtf32(0x1F4CD)   # 📍
    $tiLock  = [System.Char]::ConvertFromUtf32(0x1F512)   # 🔒
    $tiBox   = [System.Char]::ConvertFromUtf32(0x1F5C3)   # 🗃
    $tiClip  = [System.Char]::ConvertFromUtf32(0x1F4CB)   # 📋
    $tiInbox = [System.Char]::ConvertFromUtf32(0x1F4E5)   # 📥
    $tiCopy  = [System.Char]::ConvertFromUtf32(0x1F4C1)   # 📁
    $tiCheck = [System.Char]::ConvertFromUtf32(0x2705)    # ✅
    $tiCal   = [System.Char]::ConvertFromUtf32(0x1F4C5)   # 📅
    $tiPdf   = [System.Char]::ConvertFromUtf32(0x1F4C4)   # 📄
    $tiMail  = [System.Char]::ConvertFromUtf32(0x1F4E7)   # 📧
    $tiSobre = [System.Char]::ConvertFromUtf32(0x2709)    # ✉
    $tiList  = [System.Char]::ConvertFromUtf32(0x1F4CA)   # 📊
    $tiAvis  = [System.Char]::ConvertFromUtf32(0x26A0)    # ⚠
    $tiMap   = [System.Char]::ConvertFromUtf32(0x1F5FA)   # 🗺
    $tiBell  = [System.Char]::ConvertFromUtf32(0x1F514)   # 🔔
    $tiLlibres = [System.Char]::ConvertFromUtf32(0x1F4DA) # 📚
    $tiLupa    = [System.Char]::ConvertFromUtf32(0x1F50D) # 🔍
    $tiCases   = [System.Char]::ConvertFromUtf32(0x1F3D8) # 🏘
    $tiGrafic  = [System.Char]::ConvertFromUtf32(0x1F4C8) # 📈
    $tiBaixa   = [System.Char]::ConvertFromUtf32(0x2B07)  # ⬇ (la base del GIA, baixada sola)
    $tiSalut   = [System.Char]::ConvertFromUtf32(0x1F3E5) # 🏥
    # CARRER: preparar la inspeccio i el que es porta del carrer amb el mobil.
    $carrer = @(
        @{ Emoji = $tiCases; Label = ('Pl' + [char]0x00E0 + 'nol activitats'); Kind = 'action'; Action = 'planol'; Interruptor = $true }
        @{ Emoji = $tiPin;   Label = 'Generar ruta';           Kind = 'action'; Action = 'ruta' }
        @{ Emoji = $tiMap;   Label = 'Coordenades';            Kind = 'action'; Action = 'coordenades' }
        # 'Action' tambe a la rajola d'enllac: no despatxa res, pero es la clau
        # del seu segell d'ultima execucio.
        @{ Emoji = $tiLock;  Label = 'Activitats precintades'; Kind = 'url';    Action = 'precintades'; Url = $urlPrec }
        @{ Emoji = $tiInbox; Label = ('Revisar m' + [char]0x00F2 + 'bil'); Kind = 'action'; Action = 'revisarmobil'; Interruptor = $true }
    )
    # TITULARS: el que s'envia o es reclama als titulars.
    $titulars = @(
        @{ Emoji = $tiMail;  Label = 'Enviar correu';     Kind = 'action'; Action = 'enviarcorreu' }
        @{ Emoji = $tiSobre; Label = 'Textos del correu'; Kind = 'action'; Action = 'emailtextos' }
        @{ Emoji = $tiBell;  Label = 'Recordatoris';      Kind = 'action'; Action = 'recordatoris'; Interruptor = $true }
        @{ Emoji = $tiCal;   Label = ('Controls peri' + [char]0x00F2 + 'dics'); Kind = 'action'; Action = 'controlsperiodics'; Interruptor = $true }
    )
    # BASE D'INFORMES: eines de la base d'informes + conversio a PDF.
    $reports = @(
        # Les rajoles amb INTERRUPTOR: sota seu, on les altres tenen l'hora, hi
        # va el commutador A/M del mode automatic (vegeu mes avall i
        # $Script:ModesAuto a ModeAutomatic.ps1).
        @{ Emoji = $tiBox;   Label = 'Actualitzar base'; Kind = 'action'; Action = 'informesdb'; Interruptor = $true }
        @{ Emoji = $tiClip;  Label = 'Editar base';      Kind = 'action'; Action = 'informesdbedit' }
        @{ Emoji = $tiGrafic; Label = ('Pla verificaci' + [char]0x00F3); Kind = 'action'; Action = 'plaverificacio' }
        @{ Emoji = $tiCopy;  Label = 'Copiar informes';  Kind = 'action'; Action = 'copiarinformes'; Interruptor = $true }
        @{ Emoji = $tiPdf;   Label = 'Word a PDF';       Kind = 'action'; Action = 'convertirpdf' }
    )
    # GIA: eines que parlen de la base de dades d'ACTIVITATS (el GIA), no dels
    # informes. Fins al desembre de 2026 compartia fila amb NORMATIVA; amb
    # "Baixar base GIA" ja no hi caben (5 columnes) i NORMATIVA va a la seva.
    $gia = @(
        @{ Emoji = $tiList;  Label = 'Seguiment';       Kind = 'action'; Action = 'seguimentgia'; Interruptor = $true }
        @{ Emoji = $tiCheck; Label = (_CxNomEina); Kind = 'action'; Action = 'comprovarexcel' }
        @{ Emoji = $tiAvis;  Label = 'Excel Errors';    Kind = 'action'; Action = 'excelerrors'; Interruptor = $true }
        @{ Emoji = $tiSalut; Label = 'Correu Salut';    Kind = 'action'; Action = 'salut'; Interruptor = $true }
        @{ Emoji = $tiBaixa; Label = 'Baixar base GIA'; Kind = 'action'; Action = 'giabase'; Interruptor = $true }
    )
    # NORMATIVA: la normativa dels requeriments i mantenir-los al dia.
    $normativaRow = @(
        @{ Emoji = $tiLlibres; Label = 'Normativa'; Kind = 'action'; Action = 'normativa' }
        @{ Emoji = $tiLupa;    Label = 'Revisar requeriments'; Kind = 'action'; Action = 'revisio' }
    )
    $fTileIco   = New-Object System.Drawing.Font('Segoe UI Emoji', 14, [System.Drawing.FontStyle]::Regular)
    $fTileTxt   = New-Object System.Drawing.Font('Segoe UI', 8, [System.Drawing.FontStyle]::Regular)
    $tileBorder = $colTileBorder
    $tileTxtCol = [System.Drawing.Color]::FromArgb(63, 73, 85)
    $fAjuda        = New-Object System.Drawing.Font('Segoe UI', 7, [System.Drawing.FontStyle]::Bold)
    $colAjuda      = $Script:BrandMaroonSoft
    $colAjudaHover = $Script:BrandMaroon
    $tilePaint = {
        param($s, $e)
        $t = $s.Tag
        $g = $e.Graphics
        $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
        $rc = $s.ClientRectangle
        $flW = [System.Windows.Forms.TextFormatFlags]::HorizontalCenter -bor [System.Windows.Forms.TextFormatFlags]::WordBreak -bor [System.Windows.Forms.TextFormatFlags]::NoPadding
        # L'emoji EN COLOR (imatge, vegeu _DibuixaEmoji) i l'etiqueta a sota.
        _DibuixaEmoji $g ([string]$t.Emoji) (New-Object System.Drawing.Rectangle(0, 6, $rc.Width, 22)) $fTileIco ([System.Drawing.Color]::Black)
        $lbRect = New-Object System.Drawing.Rectangle(4, 31, ($rc.Width - 8), ($rc.Height - 33))
        [System.Windows.Forms.TextRenderer]::DrawText($g, $t.Label, $fTileTxt, $lbRect, $tileTxtCol, $flW)
        # El "?" de l'ajuda, a la cantonada de dalt a la dreta: rodona granat
        # suau, i granat plena quan hi passa el ratoli (com els xips de dalt).
        # Un "?" normal, no un emoji: amb la Segoe UI surt sempre.
        $t.AjudaRect = $null
        if (-not [string]::IsNullOrWhiteSpace([string]$t.Ajuda)) {
            $hr = New-Object System.Drawing.Rectangle(($rc.Width - 17), 3, 14, 14)
            $bH = New-Object System.Drawing.SolidBrush($(if ($t.AjudaHover) { $colAjudaHover } else { $colAjuda }))
            $g.FillEllipse($bH, $hr)
            $bH.Dispose()
            $flH = [System.Windows.Forms.TextFormatFlags]::HorizontalCenter -bor [System.Windows.Forms.TextFormatFlags]::VerticalCenter -bor [System.Windows.Forms.TextFormatFlags]::NoPadding
            $colQ = if ($t.AjudaHover) { [System.Drawing.Color]::White } else { $colAjudaHover }
            [System.Windows.Forms.TextRenderer]::DrawText($g, '?', $fAjuda, $hr, $colQ, $flH)
            # Una mica mes gran que el dibuix: 14 pixels son poc per encertar-hi.
            $t.AjudaRect = New-Object System.Drawing.Rectangle(($hr.X - 3), 0, ($hr.Width + 6), ($hr.Height + 6))
        }
    }.GetNewClosure()
    $tileClick = {
        param($s, $e)
        $t = $s.Tag
        # Clic al "?": nomes l'explicacio, l'eina NO s'obre. El Click no porta
        # coordenades; les donen la posicio del ratoli i el rectangle que ha
        # guardat el Paint.
        $pos = $s.PointToClient([System.Windows.Forms.Control]::MousePosition)
        if ($null -ne $t.AjudaRect -and $t.AjudaRect.Contains($pos)) {
            [System.Windows.Forms.MessageBox]::Show([string]$t.Ajuda, [string]$t.Label, 'OK', 'Information') | Out-Null
            return
        }
        if ($t.Kind -eq 'url') {
            try {
                Start-Process $t.Url | Out-Null
                # Aquesta rajola NO tanca el menu, o sigui que no passa pel
                # despatxador: el segell s'apunta i es refresca aqui mateix.
                _MarcaEinaUsada ([string]$t.Action)
                if ($null -ne $t.StampLabel) { $t.StampLabel.Text = [string](_LastRunEina ([string]$t.Action)) }
            } catch {
                [System.Windows.Forms.MessageBox]::Show("No s'ha pogut obrir l'enllac:`n$($t.Url)", 'Eina', 'OK', 'Error') | Out-Null
            }
        } else {
            $result.Choice = @{ Action = $t.Action; Cataleg = $null }
            $form.DialogResult = 'OK'
            $form.Close()
        }
    }.GetNewClosure()
    # El "?" es ressalta i el cursor passa a "ma" quan el ratoli hi es a sobre
    # (nomes es repinta quan canvia, com el xip de l'editor de catalegs).
    $tileMove = {
        param($s, $e)
        $t = $s.Tag
        $sobre = ($null -ne $t.AjudaRect -and $t.AjudaRect.Contains($e.Location))
        if ($sobre -ne [bool]$t.AjudaHover) {
            $t.AjudaHover = $sobre
            $s.Cursor = if ($sobre) { [System.Windows.Forms.Cursors]::Hand } else { [System.Windows.Forms.Cursors]::Default }
            $s.Invalidate()
        }
    }.GetNewClosure()
    $tileLeave = {
        param($s, $e)
        $t = $s.Tag
        if ([bool]$t.AjudaHover) { $t.AjudaHover = $false; $s.Cursor = [System.Windows.Forms.Cursors]::Default; $s.Invalidate() }
    }.GetNewClosure()
    # CINC columnes (octubre 2026: CARRER en te cinc, amb el Planol activitats).
    # 84 + 8: deixa 76 px de text, on encara hi caben 'Activitats precintades',
    # 'Revisar requeriments' i 'Controls periodics' en dues linies sense trencar
    # cap paraula ('requeriments', la mes llarga, fa ~64 px a Segoe UI 8).
    # Totes les files igual d'estretes, perque la graella segueixi alineada.
    $tileW = 84; $tileH = 62; $tileGap = 8
    $Script:MenuColumnes = 5
    # Sota CADA rajola, en petit, l'ultima vegada que s'ha fet servir l'eina
    # ('(mai)' si encara no). El segell es llegeix per l'ACCIO de la rajola (la
    # clau del registre), no per la posicio dins de la fila: abans els indexs
    # anaven a pinyo fix contra una fila concreta i, en moure 'Comprovar Excel'
    # de fila, el segell hauria anat a la rajola equivocada.
    $fStamp = New-Object System.Drawing.Font('Segoe UI', 7)
    $colStamp = [System.Drawing.Color]::FromArgb(120, 128, 138)
    $ttEines = New-Object System.Windows.Forms.ToolTip
    # ------------------------------------------------------------------------
    # L'INTERRUPTOR A/M del mode automatic ("Copiar informes", "Actualitzar base")
    # ------------------------------------------------------------------------
    # Cada eina que en te s'apunta a $Script:ModesAuto (ModeAutomatic.ps1) i la
    # seva rajola porta 'Interruptor = $true'; el menu no sap res mes de cap.
    #
    # Va A L'ESPAI DEL SEGELL d'aquella rajola: la data on hi havia la data i el
    # commutador on hi havia l'hora, que es el que l'usuari va demanar (l'hora
    # de l'ultima copia no li interessa). No ocupa ni un pixel mes que les
    # altres rajoles.
    #
    #   A (verd)  mode automatic: cada dia a la seva hora amb el programa obert
    #             i, si aquell venciment no s'ha servit, en obrir el programa.
    #             Es fa en segon pla i no s'hi veu res (SiToca del registre).
    #   M (gris)  mode manual: nomes es fa quan cliques la rajola.
    #
    # I LA DATA DIU QUI VA FER L'ULTIMA PASSADA: verda si la va fer el mode
    # automatic, grisa si la vas fer tu. Aixi, d'un cop d'ull, se sap si
    # l'automatic esta treballant de debo o nomes esta ences.
    #
    # LA RAJOLA SEGUEIX FUNCIONANT SEMPRE, digui el que digui l'interruptor: el
    # commutador es un control a part (el clic es mira contra el seu rectangle),
    # o sigui que clicar la rajola mai el toca ni al reves.
    $colAuto     = [System.Drawing.Color]::FromArgb(46, 160, 67)    # verd de la pastilla
    $colAutoText = [System.Drawing.Color]::FromArgb(26, 122, 55)    # el mateix verd, mes fosc: a 7pt el clar no es llegeix
    $colManual   = [System.Drawing.Color]::FromArgb(150, 155, 163)  # gris de la pastilla
    $fSwitch = New-Object System.Drawing.Font('Segoe UI', 6, [System.Drawing.FontStyle]::Bold)

    # L'estat que pinta cada interruptor, en UN hashtable PER RAJOLA, al Tag del
    # seu Panel: aixi el rellotge i el clic el refresquen sense tornar a muntar
    # cap control, i els mateixos scriptblocks serveixen per a totes les
    # rajoles. $autos: tots, per al rellotge.
    #   @{ Accio; Mode (l'entrada del registre); On; Data; Verd; Ctl; Rect; Tip }
    # El registre es CAPTURA en una variable: dins d'una closure, $Script: no es
    # el de l'script (vegeu CLAUDE.md).
    $modesAuto = $Script:ModesAuto
    $autos = New-Object System.Collections.ArrayList
    $refrescaAuto = {
        param($auto)
        $m = $auto.Mode
        $auto.On   = [bool](& $m.Actiu)
        $auto.Verd = ([string](& $m.UltimMode) -eq 'auto')
        $auto.Data = [string](_FormatRunStamp (_LastRunIsoEina ([string]$auto.Accio)) $false)
        if ($null -ne $auto.Ctl) {
            $auto.Ctl.Invalidate()
            if ($null -ne $auto.Tip) {
                # TipA es un bloc: la programacio es pot haver canviat (Configuracio).
                $q = if ($auto.On) { [string](& $m.TipA) } else { [string]$m.TipM }
                $auto.Tip.SetToolTip($auto.Ctl, $q)
            }
        }
    }.GetNewClosure()

    # La pastilla es dibuixa amb DOS SEMICERCLES I UN RECTANGLE: el GDI+ no te
    # rectangle arrodonit i muntar-ne un amb GraphicsPath serien vint linies mes
    # per a 24x12 pixels.
    $autoPaint = {
        param($s, $e)
        $auto = $s.Tag
        if ($null -eq $auto) { return }
        $g = $e.Graphics
        $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
        $rc = $s.ClientRectangle
        $flN = [System.Windows.Forms.TextFormatFlags]::NoPadding
        $flC = [System.Windows.Forms.TextFormatFlags]::HorizontalCenter -bor [System.Windows.Forms.TextFormatFlags]::VerticalCenter -bor $flN
        $flV = [System.Windows.Forms.TextFormatFlags]::VerticalCenter -bor $flN
        $pw = 24; $ph = 12; $gap = 5
        $txt = [string]$auto.Data
        $szT = [System.Windows.Forms.TextRenderer]::MeasureText($g, $txt, $fStamp, [System.Drawing.Size]::Empty, $flN)
        $x0 = [int](($rc.Width - ($szT.Width + $gap + $pw)) / 2)
        if ($x0 -lt 0) { $x0 = 0 }

        # La data, verda si l'ultima passada la va fer el mode automatic.
        $colTxt = if ($auto.Verd) { $colAutoText } else { $colStamp }
        $rT = New-Object System.Drawing.Rectangle($x0, 0, $szT.Width, $rc.Height)
        [System.Windows.Forms.TextRenderer]::DrawText($g, $txt, $fStamp, $rT, $colTxt, $flV)

        $px = $x0 + $szT.Width + $gap
        $py = [int](($rc.Height - $ph) / 2)
        $col = if ($auto.On) { $colAuto } else { $colManual }
        $br = New-Object System.Drawing.SolidBrush($col)
        $g.FillEllipse($br, $px, $py, $ph, $ph)
        $g.FillEllipse($br, ($px + $pw - $ph), $py, $ph, $ph)
        $g.FillRectangle($br, ($px + [int]($ph / 2)), $py, ($pw - $ph), $ph)
        $br.Dispose()

        # El boto blanc al costat que toca i la lletra a l'altre: A a l'esquerra
        # amb el boto a la dreta (ences), M a la dreta amb el boto a l'esquerra.
        $kn = $ph - 4
        $kx = if ($auto.On) { $px + $pw - $ph + 2 } else { $px + 2 }
        $bw = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
        $g.FillEllipse($bw, $kx, ($py + 2), $kn, $kn)
        $bw.Dispose()
        $lletra = if ($auto.On) { 'A' } else { 'M' }
        $lx = if ($auto.On) { $px } else { $px + $pw - $ph }
        $rLl = New-Object System.Drawing.Rectangle($lx, $py, $ph, $ph)
        [System.Windows.Forms.TextRenderer]::DrawText($g, $lletra, $fSwitch, $rLl, [System.Drawing.Color]::White, $flC)

        # El rectangle del clic el guarda el PAINT (com els xips de les rajoles):
        # es l'unic lloc que sap on ha quedat la pastilla despres de centrar-ho
        # tot segons l'ample que ocupi la data.
        $auto.Rect = New-Object System.Drawing.Rectangle(($px - 3), 0, ($pw + 6), $rc.Height)
    }.GetNewClosure()

    $autoClick = {
        param($s, $e)
        $auto = $s.Tag
        if ($null -eq $auto -or $null -eq $auto.Rect -or -not $auto.Rect.Contains($e.Location)) { return }
        $nou = -not $auto.On
        $m = $auto.Mode
        # Si li falta la configuracio (la carpeta de copia, la d'informes),
        # deixar-ho ences seria un automatic que no fa res i no ho diu.
        if ($nou) {
            $req = [string](& $m.Requisit)
            if ($req -ne '') {
                [System.Windows.Forms.MessageBox]::Show($req, [string]$m.Titol, 'OK', 'Information') | Out-Null
                return
            }
        }
        [void](& $m.DesaActiu $nou)
        & $refrescaAuto $auto
        # En engegar-lo, si el venciment d'avui ja ha passat i ningu no l'ha
        # servit, la passada surt ARA (esperar a dema no seria "automatic").
        if ($nou) { [void](& $m.SiToca) }
    }.GetNewClosure()

    # Feedback de que es clicable, igual que el xip de l'editor de catalegs.
    $autoMove = {
        param($s, $e)
        $auto = $s.Tag
        $sobre = ($null -ne $auto -and $null -ne $auto.Rect -and $auto.Rect.Contains($e.Location))
        $c = if ($sobre) { [System.Windows.Forms.Cursors]::Hand } else { [System.Windows.Forms.Cursors]::Default }
        if ($s.Cursor -ne $c) { $s.Cursor = $c }
    }.GetNewClosure()

    # Dibuixa les rajoles d'un grup amb el seu segell a partir de ($xRow, $yRow)
    # i retorna la $y de sota (helper unic: el fan servir tots els grups).
    $addTileRow = {
        param($items, $xRow, $yRow)
        $tx = $xRow
        foreach ($tool in $items) {
            $tb = New-Object System.Windows.Forms.Button
            $tb.Text = ''
            $tb.Tag = $tool
            $tb.Location = New-Object System.Drawing.Point($tx, $yRow)
            $tb.Size = New-Object System.Drawing.Size($tileW, $tileH)
            $tb.FlatStyle = 'Flat'
            $tb.BackColor = [System.Drawing.Color]::White
            $tb.FlatAppearance.BorderColor = $tileBorder
            $tb.FlatAppearance.MouseOverBackColor = $colTileHover
            $tool.Ajuda = _AjudaEina ([string]$tool.Action)
            $tb.add_Paint($tilePaint)
            $tb.add_Click($tileClick)
            $tb.add_MouseMove($tileMove)
            $tb.add_MouseLeave($tileLeave)
            [void]$form.Controls.Add($tb)

            if ([bool]$tool.Interruptor -and $modesAuto.Contains([string]$tool.Action)) {
                # MATEIX ESPAI que el segell de les altres: data + interruptor
                # A/M alla on elles tenen data + hora. Es un Panel dibuixat a ma
                # (un Label no pot portar la pastilla) i el clic es mira contra
                # el rectangle del commutador, no contra tot el control.
                $pnS = New-Object System.Windows.Forms.Panel
                $pnS.Location = New-Object System.Drawing.Point($tx, ($yRow + $tileH + 1))
                $pnS.Size = New-Object System.Drawing.Size($tileW, 15)
                $pnS.BackColor = $form.BackColor
                $auto = @{ Accio = [string]$tool.Action; Mode = $modesAuto[[string]$tool.Action]
                           On = $false; Data = '(mai)'; Verd = $false; Ctl = $pnS; Rect = $null; Tip = $ttEines }
                $pnS.Tag = $auto
                [void]$autos.Add($auto)
                $pnS.add_Paint($autoPaint)
                $pnS.add_MouseClick($autoClick)
                $pnS.add_MouseMove($autoMove)
                [void]$form.Controls.Add($pnS)
                & $refrescaAuto $auto
            } else {
                $lblS = New-Object System.Windows.Forms.Label
                $lblS.Text = [string](_LastRunEina ([string]$tool.Action))
                $lblS.Font = $fStamp
                $lblS.ForeColor = $colStamp
                $lblS.TextAlign = 'MiddleCenter'
                $lblS.Location = New-Object System.Drawing.Point($tx, ($yRow + $tileH + 2))
                $lblS.Size = New-Object System.Drawing.Size($tileW, 14)
                [void]$form.Controls.Add($lblS)
                # El guardem a la propia rajola: la d'enllac (precintades) no tanca
                # el menu i s'ha de poder refrescar el seu segell alli mateix.
                $tool.StampLabel = $lblS
            }

            $tx += $tileW + $tileGap
        }
        return ($yRow + $tileH + 20)
    }.GetNewClosure()
    $grups = @(
        @{ Titol = 'CARRER';    Items = $carrer }
        @{ Titol = 'TITULARS';  Items = $titulars }
        @{ Titol = ('BASE D' + [char]39 + 'INFORMES'); Items = $reports }
        @{ Titol = 'GIA';       Items = $gia }
        @{ Titol = 'NORMATIVA'; Items = $normativaRow }
    )
    # LA GRAELLA: cinc columnes a la dreta dels botons, separades per una
    # ratlla. La primera fila de rajoles comenca a $yContingut, com el primer
    # boto, i les files s'estiren fins que la de baix -amb el seu segell- acaba
    # on acaba el darrer boto (_MenuFilesY). Els titols van 22 px per sobre de
    # cada fila, com el d'INFORMES.
    $xEines = 20 + 560 + 40
    $ampleEines = ($Script:MenuColumnes * $tileW) + (($Script:MenuColumnes - 1) * $tileGap)
    $altSegell = 16
    $posGrups = _MenuDisposaGrups ([int[]]@($grups | ForEach-Object { @($_.Items).Count })) $ampleEines $tileW $tileGap
    $nFiles = 1 + (($posGrups | ForEach-Object { [int]$_.Fila } | Measure-Object -Maximum).Maximum)
    $filesY = _MenuFilesY $nFiles $yContingut $fiInformes ($tileH + $altSegell) ($tileH + $altSegell + 30)
    $yFiEines = $yContingut
    for ($ig = 0; $ig -lt $grups.Count; $ig++) {
        $gx = $xEines + [int]$posGrups[$ig].X
        $gy = [int]$filesY[[int]$posGrups[$ig].Fila]
        $sep = New-Object System.Windows.Forms.Label
        $sep.Text = [string]$grups[$ig].Titol
        $sep.Font = $fTitolGrup
        $sep.ForeColor = $colTitolGrup
        $sep.Location = New-Object System.Drawing.Point($gx, ($gy - 22))
        $sep.AutoSize = $true
        [void]$form.Controls.Add($sep)
        [void](& $addTileRow $grups[$ig].Items $gx $gy)
        $yFiEines = [Math]::Max($yFiEines, ($gy + $tileH + $altSegell))
        # Un grup que comparteix fila (NORMATIVA) porta una ratlla fina al
        # davant, al mig de l'espai entre columnes.
        if ([int]$posGrups[$ig].X -gt 0) {
            $rg = New-Object System.Windows.Forms.Label
            $rg.BackColor = [System.Drawing.Color]::FromArgb(230, 233, 237)
            $rg.Location = New-Object System.Drawing.Point(($gx - [int]($tileGap / 2) - 1), ($gy - 20))
            $rg.Size = New-Object System.Drawing.Size(1, ($tileH + 18))
            [void]$form.Controls.Add($rg)
        }
    }
    $yFi = [Math]::Max($fiInformes, $yFiEines)

    # Una ratlla fina separa les dues columnes, de la linia dels titols a baix.
    $ratlla = New-Object System.Windows.Forms.Label
    $ratlla.BackColor = $tileBorder
    $ratlla.Location = New-Object System.Drawing.Point((20 + 560 + 20), $yTitols)
    $ratlla.Size = New-Object System.Drawing.Size(1, ($yFi - $yTitols))
    [void]$form.Controls.Add($ratlla)
    $y = $yFi + 8

    # (Configuracio i Ajuda ja no son botons grans: van DISCRETS a la cantonada
    #  de la banda granat, mes avall.)
    $urlAjuda = 'https://github.com/xexifm/informes-cornella/blob/main/LLEGEIX-ME.md'

    $form.ClientSize = New-Object System.Drawing.Size(($xEines + $ampleEines + 20), ($y + 12))

    # Banda de capcalera GRANAT amb escut blanc (helper comu del redisseny).
    # S'afegeix al final (Dock=Top) per no desplacar els controls ja posicionats.
    $subTitle = 'Ajuntament de Cornell' + [char]0x00E0 + ' de Llobregat'
    $band = _AddBrandHeader $form "Generador d'informes" $subTitle $headerHeight

    # Botons DISCRETS a la cantonada dreta de la banda: Ajuda (?), Configuracio
    # (rosca), la carpeta dels informes i Actualitzar. Fons granat una mica mes
    # clar, text blanc, sense vora. Ancorats a la dreta perque segueixin la
    # cantonada si es maximitza, i acabant al MATEIX marge dret (20) que les
    # rajoles.
    #
    # LA PELL ES DE _BotoBanda I LA POSICIO LA PORTA LA TIRA. Abans els quatre
    # repetien les MATEIXES onze linies i cada un portava la seva resta escrita
    # a ma ($wForm - 50, - 88, - 126, i el quart calculat des del tercer).
    # Aquelles restes estaven DESORDENADES respecte del codi, o sigui que
    # afegir-ne un volia tornar a comptar a ma i es podia trepitjar amb un
    # altre. La tira va de dreta a esquerra i cada boto nomes diu que ampla es.
    $wForm = $form.ClientSize.Width
    $fBandIco = New-Object System.Drawing.Font('Segoe UI Emoji', 11, [System.Drawing.FontStyle]::Regular)
    $tira = @{ X = $wForm - 20 }
    $btnAjuda = _BotoBanda $band $tira 30 {
        try { Start-Process $urlAjuda | Out-Null } catch {
            [System.Windows.Forms.MessageBox]::Show("No s'ha pogut obrir l'enllac:`n$urlAjuda", 'Ajuda', 'OK', 'Error') | Out-Null
        }
    }.GetNewClosure()
    $btnAjuda.Text = [string][char]0x2753
    $btnAjuda.Font = $fBandIco

    $btnConfig = _BotoBanda $band $tira 30 {
        $result.Choice = @{ Action = 'config'; Cataleg = $null }
        $form.DialogResult = 'OK'
        $form.Close()
    }.GetNewClosure()
    $btnConfig.Text = [string][char]0x2699
    $btnConfig.Font = $fBandIco

    # CARPETA DELS INFORMES GENERATS. La ruta surt de _ResolveOutputDir, o sigui
    # que es EXACTAMENT la que hi ha a Configuracio (i el respatller local si
    # aquella no s'hi pot arribar): aqui no hi ha cap ruta escrita.
    #
    # El menu NO es tanca: obrir una carpeta no es triar cap opcio.
    #
    # L'EMOJI DE CARPETA ES ASTRAL (U+1F4C1): [char] es de 16 bits i no hi cap
    # -aixo ja va deixar el programa sense arrencar un cop-, per aixo va amb
    # ConvertFromUtf32. Ho vigila una prova.
    $btnCarpeta = _BotoBanda $band $tira 30 {
        try {
            $carpeta = [string](_ResolveOutputDir)
            if ([string]::IsNullOrWhiteSpace($carpeta)) { throw "no hi ha cap carpeta de sortida configurada" }
            if (-not (Test-Path -LiteralPath $carpeta)) { throw ("no existeix: " + $carpeta) }
            Start-Process -FilePath 'explorer.exe' -ArgumentList ('"' + $carpeta + '"') | Out-Null
        } catch {
            [System.Windows.Forms.MessageBox]::Show(
                ("No s'ha pogut obrir la carpeta dels informes:`n`n" + $_.Exception.Message +
                 "`n`nLa pots canviar al boto de Configuracio."),
                'Informes generats', 'OK', 'Warning') | Out-Null
        }
    }.GetNewClosure()
    $btnCarpeta.Text = [System.Char]::ConvertFromUtf32(0x1F4C1)
    $btnCarpeta.Font = $fBandIco
    $ttBand = New-Object System.Windows.Forms.ToolTip
    $ttBand.SetToolTip($btnCarpeta, 'Obre la carpeta dels informes generats')
    $ttBand.SetToolTip($btnAjuda, 'Ajuda')
    $ttBand.SetToolTip($btnConfig, 'Configuracio')

    # ACTUALITZAR, amb text i no nomes la icona: l'usuari el fa servir molt i
    # abans era a Configuracio (dos clics endins). Fa EXACTAMENT el mateix que
    # aquell boto (Invoke-ActualitzarPrograma, Configuracio.ps1): demana
    # confirmacio, llanca Actualitzar.bat i tanca el programa. La fletxa en
    # cercle no es a la Segoe UI: va amb _PosaIcona.
    $btnActualitzarM = _BotoBanda $band $tira 118 { Invoke-ActualitzarPrograma }
    $btnActualitzarM.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Regular)
    $btnActualitzarM.TextAlign = 'MiddleCenter'
    _PosaIcona $btnActualitzarM ([string][char]0x21BB) ' Actualitzar'
    $ttBand.SetToolTip($btnActualitzarM, 'Baixa la versio nova del programa (Actualitzar.bat) i el torna a obrir')

    # ATURAR: el que corre en segon pla (vegeu Invoke-AturarSegonPla). El
    # quadrat d'aturar no es a la Segoe UI: va amb _PosaIcona.
    $btnAturar = _BotoBanda $band $tira 92 { Invoke-AturarSegonPla; try { $form.Refresh() } catch { } }.GetNewClosure()
    $btnAturar.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Regular)
    $btnAturar.TextAlign = 'MiddleCenter'
    _PosaIcona $btnAturar ([string][char]0x23F9) ' Aturar'
    $ttBand.SetToolTip($btnAturar, 'Atura el que el programa fa en segon pla (automatismes, Word i Excel que ha obert ell) i, si vols, posa tots els automatismes en M')

    # ------------------------------------------------------------------------
    # EL RELLOTGE dels modes automatics ("Copiar informes", "Actualitzar base")
    # ------------------------------------------------------------------------
    # Un Timer de WinForms i no un bucle: el menu ha de seguir responent. Cada
    # minut demana a cada eina del registre (SiToca) si toca la passada -ella ho
    # decideix tot: si l'interruptor esta ences i si el venciment de la seva
    # hora encara no s'ha servit- i despres refresca els segells, que es l'unica
    # cosa que es veu quan la passada ja s'ha fet.
    #
    # LA PRIMERA COMPROVACIO ES AL 'Shown', no aqui: es la de "en obrir el
    # programa". Com que el menu es torna a obrir a cada volta de Main, tambe
    # es mira en tornar de qualsevol eina; repetir-ho no costa res perque la
    # marca 'auto_el' ja diu que aquell venciment esta servit.
    $tmrAuto = New-Object System.Windows.Forms.Timer
    $tmrAuto.Interval = 60000
    # El que fa cada minut es Invoke-RellotgeAutomatismes (Safata.ps1): el mateix
    # que fa el programa quan es a la safata, sense cap finestra.
    $tmrAuto.add_Tick({
        Invoke-RellotgeAutomatismes
        foreach ($a in @($autos)) { & $refrescaAuto $a }
    }.GetNewClosure())
    $form.add_Shown({
        Invoke-RellotgeAutomatismes
        $tmrAuto.Start()
    }.GetNewClosure())
    # El rellotge MOR AMB LA FINESTRA: un Timer viu que dispari sobre controls
    # ja destruits es una excepcio dins del bucle de missatges.
    $form.add_FormClosed({ try { $tmrAuto.Stop(); $tmrAuto.Dispose() } catch { } }.GetNewClosure())
    # Hi ha una versio nova a GitHub? Pregunta si s'actualitza (ComprovaActualitzacio.ps1).
    Add-AvisActualitzacio $form

    $res = $form.ShowDialog()
    # Tancar el menu ja no tanca el programa: el deixa a la safata (Safata.ps1).
    if ($res -ne 'OK' -or $null -eq $result.Choice) { return @{ Action = 'repos'; Cataleg = $null; Doc = $null } }
    $ch = $result.Choice
    return @{ Action = $ch.Action; Cataleg = $ch.Cataleg; Doc = $ch.Doc }
}
