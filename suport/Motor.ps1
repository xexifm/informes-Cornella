#requires -Version 5.1
<#
.SYNOPSIS
  MOTOR del generador d'informes de l'Ajuntament de Cornella: rutes,
  configuracio i carrega dels moduls.

.DESCRIPTION
  Aquest fitxer NOMES DEFINEIX: rutes, configuracio i unes quantes funcions de
  base. Carregar-lo (dot-source) no obre cap finestra ni genera cap informe. Qui
  l'arrenca es GenerarInforme.ps1 (el punt d'entrada, que fa doble clic
  l'usuari); qui el reutilitza com a biblioteca son mobil/Vigilant.ps1,
  mobil/ExportaDades.ps1 i les proves de suport/tests/.

  MAPA DELS MODULS. Motor.ps1 havia arribat a 3.300 linies i 70 funcions, amb
  tot barrejat. Ara cada concepte te el seu fitxer i aqui nomes queda la base:

    -- el fil de l'aplicacio --
    Wizard.ps1          Main (el despatxador) i l'assistent de "Requeriment - Nou"
    Menu.ps1            Pas 1: la pantalla inicial (Select-Mode) i el segell
                        d'ultima execucio de cada eina
    Seguiment.ps1       l'informe de seguiment (anotacions sobre un d'anterior)
    SeguimentRegles.ps1 ...on tallar les conclusions, que es mante, familia i nom (PURES)
    Paquet.ps1          generar sense assistent, des d'un paquet del mobil

    -- els passos de l'assistent --
    Capcalera.ps1       Pas 2: dades de l'activitat
    SeleccioItems.ps1   Pas 3 i Pas 5: triar deficiencies i conclusions
    Camps.ps1           [CAMP:]/[OPCIO:], text ric i separacio d'enllacos
    Document.ps1        Pas 6: composicio del .docx final
    Format.ps1          COM es veu el document (lletra, sangries, espaiats)

    -- dades --
    CatalegJson.ps1     lectura dels catalegs (ESTRUCTURALS\*.json)
    Activitats.ps1      Excel d'activitats: cache per ID GIA + pujada a Drive
    OfficeProces.ps1    tancar DE DEBO el Word i l'Excel del programa (Close-AppOffice)
    InformesClassificacio.ps1 que diu cada informe (conclusio, tipus) i l'estat de l'activitat
    Informes.ps1        GIA/expedient del text, edicions a ma + editor de la base
    InformesEscaneig.ps1 "Actualitzar base": llegeix els informes i munta informes-db.json
    Contactes*.ps1      el repas de contactes d'"Actualitzar base": Extraccio (que diu
                        cada document), Regles (de qui es cada dada, avisos), Db
                        (contactes-db.json, correccions a ma) i Pantalla
    CopiaInformes.ps1   eina "Copiar informes" (a ma i automatic)
    ComprovarExcel.ps1  eina "Inf → GIA Comprovar" (precintes i visites contra l'Excel)
    ExcelErrors.ps1     eina "Excel Errors" (les dades que falten o no son bones a l'Excel)
                        (+ ExcelErrorsLlistats.ps1, els tres llistats per correu;
                        ExcelErrorsPantalla.ps1, la finestra; ExcelErrorsAutomatic.ps1, A/M)
    PlaVerificacio.ps1  eina "Pla verificacio" (indicadors de la Memoria del Pla;
                        + PlaVerificacioPantalla.ps1, la finestra)
    Migracio.ps1        rutes de local\ i endrec de les carpetes velles

    -- eines del menu --
    EditorCatalegs.ps1  editar els catalegs   VistaWord.ps1     vistes en Word
    CatalegFavorits.ps1  els requeriments FAVORITS (en vermell al Pas 3)
    ComprovaActualitzacio.ps1  en obrir el menu: hi ha actualitzacio? la fa
    PdfSignar.ps1       Word a PDF + signar   ActExtr*.ps1      act. extraordinaries
    PdfCaixeti.ps1      el caixeti de la signatura (text, posicio, imatge)
    PdfAutoFirma.ps1    com es parla amb AutoFirma (arguments, compatibilitat)
                        (Dades, Blocs, Pantalles i l'orquestrador, com Llicencia)
    Normativa*.ps1      eina Normativa: Dades (cataleg, noms, index; pur) i les baixades
    Revisio*.ps1        eina Revisar requeriments (vigencia, enllacos, fitxes)
    DevTools.ps1        governar un Edge sense finestra (protocol DevTools)
    GiaBaixada*.ps1     "Baixar base GIA": entrar al GIA i baixar-ne els Excels
                        (sol, cada dia), la contrasenya xifrada i la finestra
    Publicacio.ps1      publicar al mobil i a la web (el mapa de precintades, les
                        dades dels catalegs) sense Actualitzar.bat: git amb compte
    CorreuMobilCua.ps1  els correus del mobil: el mobil els deixa al Drive i el PC
                        els envia amb la clau privada (CorreuMobilAuto.ps1)
    PublicacioFiltre.ps1 QUE es pot pujar sol (nom i contingut: cap correu,
                        telefon ni DNI); tambe el fa servir Actualitzar.bat
    Enllacos.ps1        els enllacos dels catalegs i si responen (tambe per consola)
    PdfUnio.ps1         ajuntar l'informe de llicencia amb els PDF dels organismes
    PdfText.ps1         el text d'un PDF generat (Tj/TJ, ToUnicode), per als contactes
    Llicencia*.ps1      Dades (pures), Blocs (l'informe), Pantalles i l'assistent
    LlicenciaDb.ps1     la memoria de cada llicencia entre informes
    ControlsPeriodics.ps1 + ControlsCpEmail.ps1                 controls periodics
                        (+ ControlsPeriodicsAutomatic.ps1, l'interruptor A/M)
    EmailTextos.ps1     textos del correu     Configuracio.ps1  rutes d'aquest PC
    CorreuMobil.ps1     el correu de l'app del mobil (a qui va, CCO, el prompt)
    EnviarCorreu.ps1    enviar el correu      EmailQuota.ps1    quota d'EmailJS
    CorreuVia.ps1       per on surten els correus: EmailJS o Outlook (i l'Outlook, nomes aqui)
    CorreuEines.ps1     els correus de cada eina: via, destinataris, CCO, prova
                        (+ CorreuEinesPantalla.ps1, la finestra de Configuracio,
                        i CorreuCcoTria.ps1, la CCO a triar abans d'enviar)
    CorreuFormat.ps1    el format del correu (el de REQ1; el mateix al mobil)
    Recordatoris.ps1    recordatoris periodics als titulars (+ RecordatorisAuto.ps1,
                        que corre sol des d'una tasca del Windows; la finestra,
                        a RecordatorisPantalla.ps1)
    rutes\Ruta.ps1      planificador de rutes (proces a part)
    rutes\Coordenades.ps1  mapa per repassar la geolocalitzacio dels establiments

    -- comu --
    UiComuns.ps1        finestres, la banda granat, _AddConfigRow (el peu de
                        botons i els estils, a UiFinestra.ps1)
    Docx.ps1            llegir/editar un .docx SENSE Word (ZIP + WordprocessingML)
    Excel.ps1           llegir la fulla "Estes" de l'Excel d'activitats
    Settings.ps1        settings.json d'aquest ordinador
    DriveApi.ps1        client de Google Drive
    Xifrat.ps1          xifrar els secrets per a aquest usuari del Windows (DPAPI)

  Tot va amb DOT-SOURCE al mateix ambit: una funcio d'un modul veu les dels
  altres i les variables d'aqui. Per aixo l'ORDRE de carrega importa nomes per
  als moduls que calculen alguna cosa EN CARREGAR-SE (Activitats.ps1 i
  ActExtrDades.ps1 en calculen rutes): han d'anar despres del bloc de rutes.

  Flux del programa:
    1. Trias mode i cataleg (Seguiment.ps1, Select-Mode).
    2. Dades de la capcalera (ID GIA, EXP_NUM...), que s'omplen soles amb
       l'Excel d'activitats si el GIA hi es.
    3. Arbre amb les deficiencies del cataleg; en marcar-ne una, el text surt al
       panell de detall i els [OPCIO:]/[CAMP:] s'omplen ALLA MATEIX.
    4. Conclusions del tipus d'informe, tambe amb els camps inline.
    5. Document final: capcalera + items numerats 1..N + conclusions.

.NOTES
  Configuracio: config.ps1 (opcional, al costat d'aquest fitxer) i, per sobre,
  settings.json d'aquest ordinador (pantalla Configuracio).

  Estat a %LOCALAPPDATA%\InformesCornella\ (mai al repositori):
    lastreport.json  dades de l'ULTIM informe generat amb exit (Enviar correu).
    lastreport-tipus.json  l'ultim de CADA TIPUS d'informe, per poder-lo
                     replicar des del Pas 2 ("Recuperar dades ultim informe").
    running.pid      PID de la instancia viva (instancia unica + perque
                     Actualitzar.bat pugui tancar el programa abans d'actualitzar).
    settings.json    rutes d'AQUEST ordinador (Settings.ps1).
  NO hi ha cap "sessio recuperable" pas a pas: si es tanca el programa a mig
  assistent, es torna a comencar (amb l'ultim informe com a plantilla).

  El que es d'aquest ordinador (informes generats, Excel, vistes en Word...) va
  a local\, que el .gitignore exclou sencera. Vegeu local\README.txt.

  Placeholders del cos dels catalegs:
    [CAMP: nom]                 -> demana 'nom'
    [CAMP: nom (hint d'ajuda)]  -> demana 'nom', el hint apareix sota el camp
    [OPCIO: nom | A | B]        -> desplegable
    Mateix nom = mateix valor (es demana un sol cop).
#>


$ErrorActionPreference = 'Stop'

# IMPORTANT (rendiment): a Windows PowerShell 5.1, Invoke-RestMethod/
# Invoke-WebRequest dibuixen una barra de progres ("Llegint resposta web...")
# que actualitza byte a byte i fa que una descarrega de pocs KB trigui SEGONS.
# Silenciant el progres, les crides a Google Drive (p.ex. llegir activitats.json
# per saber-ne la data) passen a ser gairebe instantanies. Ho posem global
# perque afecti tambe DriveApi.ps1 (que es dot-source a la mateixa sessio).
$global:ProgressPreference = 'SilentlyContinue'

# Mode "sense interficie": NO carreguem WinForms/Drawing. Nomes afecta el
# dibuix; les funcions del motor es defineixen sempre. Dues maneres d'activar-lo:
#   $env:GENINFORME_TEST  -> proves automatiques (poden correr en un Linux sense
#                            Windows/Office, per provar les funcions pures).
#   $MotorSenseGui = $true -> scripts de consola que reutilitzen el motor com a
#                            biblioteca (mobil/Vigilant.ps1, mobil/ExportaDades.ps1).
#                            El posen ABANS del dot-source d'aquest fitxer.
# El motor no executa res per si sol, aixi que aquesta bandera NOMES parla de
# la interficie: ja no serveix per evitar que s'arrenqui el programa.
$Script:HeadlessTest = [bool]$env:GENINFORME_TEST -or [bool]$MotorSenseGui
if (-not $Script:HeadlessTest) {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()

    # ELS ERRORS DELS HANDLERS, AMB FITXER I LINIA.
    #
    # Una excepcio dins d'un handler de WinForms (un clic, un CheckedChanged...)
    # NO arriba al try/catch de qui va obrir la finestra: la para el bucle de
    # missatges, que ensenya el seu dialeg gris en l'idioma del Windows i sense
    # dir on ha passat. Amb aixo surt el mateix format que la resta del
    # programa -missatge + fitxer + linia-, que es l'unic que permet arreglar-ho.
    [System.Windows.Forms.Application]::SetUnhandledExceptionMode('CatchException')
    [System.Windows.Forms.Application]::add_ThreadException({
        param($errSender, $errArgs)
        $ex = $errArgs.Exception
        $on = ''
        if ($null -ne $ex.ErrorRecord -and $null -ne $ex.ErrorRecord.InvocationInfo) {
            $ii = $ex.ErrorRecord.InvocationInfo
            $on = "`n`n" + (Split-Path -Leaf ([string]$ii.ScriptName)) + ', linia ' + $ii.ScriptLineNumber
        }
        [System.Windows.Forms.MessageBox]::Show(
            ($ex.Message + $on), 'Error', 'OK', 'Error') | Out-Null
    })
}

$ScriptRoot      = Split-Path -Parent $MyInvocation.MyCommand.Path
# Arrel del clone (un nivell amunt: suport/.. = informes-Cornella/).
# Aixi pots moure la carpeta informes-Cornella on vulguis i tot segueix
# funcionant; nomes la base de dades d'activitats (ActivitatsDir) es una
# ruta absoluta externa que no es mou.
$RepoRoot        = Split-Path -Parent $ScriptRoot

# ----------------------------------------------------------------------------
# Helpers d'interficie compartits (UiComuns.ps1)
# ----------------------------------------------------------------------------
# Es carrega el PRIMER de tots els moduls: nomes depen de WinForms i de
# $ScriptRoot / $Script:HeadlessTest (definits just aqui sobre), i en canvi el
# fan servir gairebe tots els altres (_NewForm, la banda granat, els estils de
# boto, _MakeMultiFilter, _AddConfigRow...). Tenir-los en un modul propi evita
# que un modul hagi de dependre del punt d'entrada per dibuixar una pantalla.
. (Join-Path $ScriptRoot 'UiComuns.ps1')

# Llegir i escriure JSON: una sola manera per a tot el programa (sense BOM i
# atomic). Va TAN AMUNT perque Settings.ps1 el fa servir mentre es carrega:
# Load-AppSettings es crida al bloc de configuracio de mes avall.
. (Join-Path $ScriptRoot 'Json.ps1')

# Xifrar els secrets (contrasenya del GIA, clau privada d'EmailJS, permis del
# Drive) per a aquest usuari del Windows: un sol lloc (Xifrat.ps1).
. (Join-Path $ScriptRoot 'Xifrat.ps1')

# Lector de docs\config.js (les claus de servei del mobil). Va aqui perque el
# bloc de configuracio de mes avall n'hi treu els IDs de les carpetes de Drive.
. (Join-Path $ScriptRoot 'ConfigJs.ps1')

# Tancar DE DEBO el Word i l'Excel del programa (Close-AppOffice): sense aixo
# es quedaven mig tancats i penjaven l'explorador fins que es tancava el
# programa. Nomes defineix funcions; el carrega tambe rutes\Ruta.ps1.
. (Join-Path $ScriptRoot 'OfficeProces.ps1')

# Lector de la fulla "Estes" de l'Excel d'activitats, i _NormalitzaText. Va TAN
# AMUNT perque el fa servir mig programa i perque nomes defineix funcions: es el
# mateix fitxer que carrega rutes\Ruta.ps1, que corre en un proces a part.
. (Join-Path $ScriptRoot 'Excel.ps1')


# ----------------------------------------------------------------------------
# Eines integrades al menu (Pas 1): planificador de rutes i revisio del mobil.
# Es llancen des del menu (botons). La revisio del mobil es una comprovacio
# d'UN SOL COP: mira si han arribat paquets del mobil (via Drive), els genera i
# surt. Ja no hi ha cap vigilant en segon pla ni polling ni interruptor.
# ----------------------------------------------------------------------------

# Revisa UNA vegada si han arribat informes del mobil i els genera. Llanca
# mobil/Vigilant.ps1 (mode d'un sol cop), espera que acabi i mostra un resum.
# Normalment SENSE finestra de consola; nomes visible el primer cop, si cal
# autoritzar Google Drive (mode API), perque l'usuari pugui completar-ho.
function Invoke-RevisarMobil {
    $vig = Join-Path $ScriptRoot (Join-Path 'mobil' 'Vigilant.ps1')
    if (-not (Test-Path -LiteralPath $vig)) {
        [System.Windows.Forms.MessageBox]::Show("No s'ha trobat mobil\Vigilant.ps1.", 'Revisar mobil', 'OK', 'Error') | Out-Null
        return
    }
    # Cal autoritzar Drive (primer cop, mode API)? Aleshores ho fem visible.
    $needsAuth = $false
    try { $needsAuth = ($DriveEntradaId -and -not (Test-DriveApiConfigured)) } catch { $needsAuth = $false }

    $resFile = Join-Path $env:TEMP ("revisarmobil_" + [guid]::NewGuid().ToString() + ".json")
    $psArgs = "-NoProfile -ExecutionPolicy Bypass -File `"$vig`" -ResultFile `"$resFile`""
    try {
        if ($needsAuth) {
            Start-Process -FilePath 'powershell.exe' -ArgumentList $psArgs -Wait | Out-Null
        } else {
            Start-Process -FilePath 'powershell.exe' -ArgumentList $psArgs -WindowStyle Hidden -Wait | Out-Null
        }
    } catch {
        [System.Windows.Forms.MessageBox]::Show("No s'ha pogut revisar el mobil:`n$($_.Exception.Message)", 'Revisar mobil', 'OK', 'Error') | Out-Null
        return
    }

    # Llegim el resum que ha deixat Vigilant.ps1.
    $ok = 0; $err = 0; $pend = 0
    try {
        if (Test-Path -LiteralPath $resFile) {
            $r = Read-JsonFile $resFile
            $ok = [int]$r.ok; $err = [int]$r.err; $pend = [int]$r.pending
            Remove-Item -LiteralPath $resFile -Force -ErrorAction SilentlyContinue
        }
    } catch { }

    if ($pend -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("No hi havia entrades pendents del mobil.", 'Revisar mobil', 'OK', 'Information') | Out-Null
    } else {
        $icon = if ($err -gt 0) { 'Warning' } else { 'Information' }
        [System.Windows.Forms.MessageBox]::Show(
            "Revisio completada.`n`nInformes generats: $ok`nErrors: $err",
            'Revisar mobil', 'OK', $icon) | Out-Null
    }
}

# Obre una eina de 'rutes/' (Ruta, Coordenades, Planol) EN EL MATEIX PROCES, no
# en una finestra/consola a part. L'operador '&' executa el script en un AMBIT
# AILLAT: aixi les seves variables ($ScriptRoot, etc.) NO contaminen el
# generador, pero la finestra forma part del mateix programa (mateix escut a la
# barra de tasques) i, en acabar o premer Enrere, es torna al menu. Les eines
# fan servir 'return' (mai 'exit'), aixi que en cancel.lar tornen al menu sense
# tancar el generador.
#
# Eren dues funcions identiques (Start-RutaTool, Start-CoordenadesTool) i el
# Planol n'hauria estat la tercera: nomes canviaven el fitxer i el titol.
function Start-EinaRutes([string]$fitxer, [string]$titol) {
    $eina = Join-Path $ScriptRoot (Join-Path 'rutes' $fitxer)
    if (-not (Test-Path -LiteralPath $eina)) {
        [System.Windows.Forms.MessageBox]::Show("No s'ha trobat $fitxer.", $titol, 'OK', 'Error') | Out-Null
        return
    }
    try {
        & $eina
    } catch {
        [System.Windows.Forms.MessageBox]::Show("Error a l'eina '$titol':`n$($_.Exception.Message)", $titol, 'OK', 'Error') | Out-Null
    }
}

# Carreguem el modul de format (Format.ps1). Conte les funcions Format-Section,
# Format-Item, etc. i $ReportFormatConfig. Reutilitzable per altres tipus
# d'informes.
. (Join-Path $ScriptRoot 'Format.ps1')

# I el motor de COMPOSICIO (MotorInforme.ps1): el que tots els informes fan
# igual (obrir la plantilla, escriure el cos, desar). Va just despres de
# Format.ps1 -Format.ps1 diu com es veu un paragraf; aquest, com es munta un
# document sencer-. Nomes defineix funcions, o sigui que l'ordre de carrega no
# li importa mes enlla d'aixo.
. (Join-Path $ScriptRoot 'MotorInforme.ps1')

# Llegir i editar un .docx SENSE Word (ZIP + WordprocessingML). Va ABANS de
# Seguiment.ps1 i d'Informes.ps1, que son els dos que en fan servir les
# primitives. Nomes defineix.
. (Join-Path $ScriptRoot 'Docx.ps1')

# Carreguem el modul de seguiment (Seguiment.ps1). Conte el mode "Informe de
# seguiment" (afegir anotacions de resolucio sobre un informe anterior). Es
# carrega tambe en mode headless perque les seves funcions pures es puguin
# provar des dels tests.
. (Join-Path $ScriptRoot 'Seguiment.ps1')
. (Join-Path $ScriptRoot 'SeguimentRegles.ps1')  # on tallar, que es mante, familia i nom del fitxer

# El menu principal (Select-Mode, Pas 1) i el segell d'ultima execucio de les
# eines. Vivia dins de Seguiment.ps1 i no hi tenia res a veure: es la primera
# pantalla del programa, la que crida Main (Wizard.ps1).
. (Join-Path $ScriptRoot 'Menu.ps1')

# Client de Google Drive per API (per al mode mobil SENSE Drive d'escriptori).
# Nomes defineix funcions; no fa res en carregar-se. Les credencials viuen a
# %LOCALAPPDATA% (fora del repo) i les posa Authorize-Drive.ps1.
. (Join-Path $ScriptRoot 'DriveApi.ps1')

# ESTRUCTURALS viu a l'arrel del clone (al costat dels .bat), no dins de
# suport/. Hi ha NOMES LES FONTS dels catalegs: els .json (que edita l'editor de
# catalegs) i '0 CAPCALERA.docx', l'unica plantilla de Word de veritat. Les
# vistes en Word dels catalegs son derivades i viuen a local\vistes-catalegs\.
$EstructuralsDir = Join-Path $RepoRoot 'ESTRUCTURALS'
$HeaderPath      = Join-Path $EstructuralsDir '0 CAPCALERA.docx'
$ConclusionsPath = Join-Path $EstructuralsDir '0 CONCLUSIONS.json'

# Carpeta 'local\': TOT el que es d'aquest ordinador i no va al repositori.
# Defineix Get-LocalSubdir (les rutes) i Invoke-MigracioLocal (que hi mou el que
# abans estava escampat per l'arrel). Es carrega aqui perque les linies de sota
# ja en necessiten les rutes.
. (Join-Path $ScriptRoot 'Migracio.ps1')

# ----------------------------------------------------------------------------
# Configuracio per defecte. Es pot sobreescriure des de config.ps1 (opcional)
# al costat del .ps1 (dins de suport/).
# ----------------------------------------------------------------------------
# OutputDir per defecte: local\informes-generats\, dins del clone pero fora del
# repositori (local\ s'ignora sencera). Es pot canviar a la Configuracio.
$OutputDir              = Get-LocalSubdir $RepoRoot 'Informes'
$ActivitatsDir          = Get-ActivitatsDirDefault $RepoRoot
$AlwaysConclusionsCount = 2

# Carpeta on l'eina "Copiar informes" (menu INFORMES) fa una copia de seguretat
# PLANA (tots els Word a una sola carpeta) de la carpeta d'informes. Sense valor
# per defecte: l'usuari l'ha de triar a la pantalla Configuracio. Es pot
# sobreescriure a config.ps1 o a settings.json (per ordinador).
$CopiaInformesDir       = ''

# Carpeta ARREL dels informes ja generats (per l'escaner "Actualitzar base
# d'informes" del menu). El valor per defecte es deriva de $ActivitatsDir DESPRES
# de carregar config.ps1 (mes avall), aixi respecta un $ActivitatsDir o un
# $InformesDir personalitzats al config.
$InformesDir            = $null

# Mobil (Google Drive). Carpeta sincronitzada al PC amb el Google Drive
# d'escriptori. Conte tres subcarpetes:
#   Entrada/    -> paquets JSON que arriben del mobil (els llegeix Vigilant.ps1)
#   Processats/ -> paquets ja generats (s'hi mouen despres)
#   Dades/      -> base de dades d'activitats per al mobil (PRIVADA: noms i
#                  adreces de ciutadans NO van mai al GitHub public)
# El default apunta a la ubicacio tipica del Drive d'escriptori. Es pot
# sobreescriure $DriveBaseDir a config.ps1. El guard de $env:USERPROFILE evita
# que el dot-source falli en entorns sense aquesta variable (tests a Linux).
$DriveBaseDir = if ($env:USERPROFILE) {
    Join-Path $env:USERPROFILE (Join-Path 'Google Drive' 'Informes-Cornella')
} else {
    Join-Path $RepoRoot 'Drive-Local'
}

# Mode mobil SENSE Drive d'escriptori (accés a Drive per API). IDs de les
# carpetes de Drive (es treuen de la URL de cada carpeta). Si estan buits i no
# hi ha credencials (Authorize-Drive.ps1), s'usa el mode de carpeta local de
# dalt. Es poden sobreescriure a config.ps1.
# Surten de docs\config.js, que es l'UNIC lloc on s'escriuen: el navegador ja
# els necessita alli, i tenir-ne una copia aqui volia dir que l'usuari havia
# d'escriure els mateixos IDs dues vegades, en dos formats i dos blocs separats
# del manual (DESPLEGAMENT-MOBIL.md C.5 i G.3). Es poden seguir sobreescrivint
# a config.ps1 si algun dia cal.
$Script:ConfigJs   = Read-ConfigJs
$DriveEntradaId    = Get-ConfigJsValue $Script:ConfigJs 'DRIVE_ENTRADA_FOLDER_ID'
$DriveProcessatsId = Get-ConfigJsValue $Script:ConfigJs 'DRIVE_PROCESSATS_FOLDER_ID'
$DriveDadesId      = Get-ConfigJsValue $Script:ConfigJs 'DRIVE_DADES_FOLDER_ID'

# Mode "Informe de seguiment": frases que marquen l'inici del bloc de
# conclusions a esborrar de l'informe anterior. La deteccio es insensible a
# accents/majuscules. Es pot sobreescriure des de config.ps1.
$SeguimentConclusionPhrases = @(
    "Vist l'anterior",
    'Ho poso al seu coneixement',
    'Cornella de Llobregat,'
)

$configPath = Join-Path $ScriptRoot 'config.ps1'
if (Test-Path -LiteralPath $configPath) {
    . $configPath
}

# Carpeta arrel dels informes: si el config no l'ha fixat, la derivem de
# $ActivitatsDir (germana '...\Informes'). IMPORTANT: fem servir NOMES operacions
# de cadena (System.IO.Path), NO Split-Path/Join-Path, perque aquests resolen la
# UNITAT del cami i peten si no existeix (p.ex. la I: de la feina quan treballes
# fora). Aixi el programa arrenca igual encara que la I: no hi sigui.
if (-not $InformesDir) {
    try {
        $parentDir = [System.IO.Path]::GetDirectoryName($ActivitatsDir)
        if (-not [string]::IsNullOrWhiteSpace($parentDir)) {
            $InformesDir = [System.IO.Path]::Combine($parentDir, 'Informes')
        }
    } catch { $InformesDir = $null }
}

# Configuracio LOCAL d'aquest ordinador (Settings.ps1 + pantalla Configuracio):
# una capa MES per sobre de config.ps1, nomes d'aquest PC (%LOCALAPPDATA%, mai
# es puja a git). Primer capturem els valors "de repositori" (config.ps1 o
# hardcodejats) ABANS de sobreescriure'ls, perque la pantalla de Configuracio
# els pugui mostrar com a "valor per defecte" i el boto "Restaura" hi torni.
. (Join-Path $ScriptRoot 'Settings.ps1')

$Script:DefaultInformesDir     = $InformesDir
$Script:DefaultActivitatsDir   = $ActivitatsDir
$Script:DefaultOutputDir       = $OutputDir
$Script:DefaultDriveBaseDir    = $DriveBaseDir
$Script:DefaultCopiaInformesDir = $CopiaInformesDir
# $RutesOutputDir no el fa servir aquest script (nomes rutes/Ruta.ps1), pero
# es mostra/edita des de la mateixa pantalla de Configuracio: el calculem amb
# el mateix valor per defecte que fa servir Ruta.ps1.
$Script:DefaultRutesOutputDir = Get-LocalSubdir $RepoRoot 'Rutes'

$Script:AppSettings = Load-AppSettings
$InformesDir      = _ResolveEffectiveValue $AppSettings.InformesDir      $InformesDir
$ActivitatsDir    = _ResolveEffectiveValue $AppSettings.ActivitatsDir    $ActivitatsDir
$OutputDir        = _ResolveEffectiveValue $AppSettings.OutputDir        $OutputDir
$DriveBaseDir     = _ResolveEffectiveValue $AppSettings.DriveBaseDir     $DriveBaseDir
$CopiaInformesDir = _ResolveEffectiveValue $AppSettings.CopiaInformesDir $CopiaInformesDir

# Endrec de la carpeta 'local': si encara hi ha les carpetes velles a l'arrel
# del clone (o vistes .docx a ESTRUCTURALS), s'hi mouen. Va DESPRES de carregar
# el settings.json perque, si l'usuari hi tenia desada una ruta antiga, es pugui
# reescriure. Es idempotent i molt barat: si ja esta fet, nomes son uns quants
# Test-Path. En headless no cal (els tests no volen tocar el disc del clone).
if (-not $Script:HeadlessTest) { [void](Invoke-MigracioLocal $RepoRoot) }

# Carreguem el modul ACT_EXTR (ActExtr*.ps1): mode "Activitats extraordinaries"
# (Decret 112/2010). Es carrega DESPRES de $RepoRoot, $EstructuralsDir i del
# config (perque pugui calcular les rutes del registre/plantilles i deixar que
# config.ps1 les sobreescrigui). Tambe en headless, per als tests de la logica.
. (Join-Path $ScriptRoot 'ActExtrDades.ps1')     # calcula les rutes: el primer
. (Join-Path $ScriptRoot 'ActExtrBlocs.ps1')
. (Join-Path $ScriptRoot 'ActExtrPantalles.ps1')
. (Join-Path $ScriptRoot 'ActExtr.ps1')

# El comu dels modes automatics (Copiar informes, Actualitzar base): quan toca,
# l'estat, el registre i el proces a part. Nomes defineix, i va ABANS de les
# eines perque cada una s'hi registra en carregar-se ($Script:ModesAuto).
. (Join-Path $ScriptRoot 'ModeAutomatic.ps1')
# L'avis abans d'un automatisme (la base del GIA esta al dia?): el criden els
# SiToca de les eines i el rellotge (Safata.ps1).
. (Join-Path $ScriptRoot 'AvisAbansAuto.ps1')

# Carreguem el modul d'escaneig d'informes (Informes.ps1): construeix la base de
# dades JSON (ID GIA + data + conclusio) a partir de la carpeta d'informes. Es
# carrega tambe en headless perque els tests provin la logica de text pura.
. (Join-Path $ScriptRoot 'InformesClassificacio.ps1')
. (Join-Path $ScriptRoot 'Informes.ps1')
# El que llegeix els informes del disc i munta la base ("Actualitzar base").
. (Join-Path $ScriptRoot 'InformesEscaneig.ps1')
# El repas de CONTACTES que fa "Actualitzar base" al final: que diu cada
# document (pur), de qui es cada dada i els avisos (pur), i la base
# contactes-db.json. La finestra "Contactes" es a ContactesPantalla.ps1.
. (Join-Path $ScriptRoot 'ContactesExtraccio.ps1')
. (Join-Path $ScriptRoot 'ContactesRegles.ps1')
. (Join-Path $ScriptRoot 'ContactesDb.ps1')
. (Join-Path $ScriptRoot 'ContactesPantalla.ps1')
# Les dues eines que vivien dins d'Informes.ps1 (revisio d'arquitectura):
. (Join-Path $ScriptRoot 'CopiaInformes.ps1')
# El mode automatic (setmanal) del Planol activitats: s'apunta al registre.
. (Join-Path $ScriptRoot 'PlanolAutomatic.ps1')
. (Join-Path $ScriptRoot 'ComprovarExcel.ps1')
# L'eina "Excel Errors" (fila GIA): els errors de la fulla Estes. Els tres
# llistats per correu, la finestra i l'automatic, despres de CorreuEines.ps1.
. (Join-Path $ScriptRoot 'ExcelErrors.ps1')
# L'eina "Pla verificacio" (fila BASE D'INFORMES): els indicadors de la
# Memoria anual, de l'Excel d'activitats i la base d'informes.
. (Join-Path $ScriptRoot 'PlaVerificacio.ps1')
. (Join-Path $ScriptRoot 'PlaVerificacioPantalla.ps1')

# Lector dels ESTRUCTURALS en JSON (format estandard unic). Nomes defineix
# funcions; segur en headless. Es carrega abans que s'usi (Get-ParsedCataleg/
# Read-Conclusions/Parse-ActExtrTemplate), que llegeixen els .json.
. (Join-Path $ScriptRoot 'CatalegJson.ps1')

# ----------------------------------------------------------------------------
# Els TROSSOS DEL MOTOR (abans, tot dins d'aquest fitxer)
# ----------------------------------------------------------------------------
# Motor.ps1 havia arribat a 3.300 linies i 70 funcions: hi convivien la
# configuracio, l'Excel d'activitats, el Drive, la pantalla de seleccio, els
# camps, les conclusions, la construccio del document, el mode mobil i el menu.
# Ara cada concepte te el seu fitxer i aqui nomes queda el que fa de BASE:
# rutes, carrega de moduls, estat, instancia unica, Word i acces al cataleg.
#
# COM QUE TOT VA AMB DOT-SOURCE AL MATEIX AMBIT, moure una funcio d'un fitxer a
# un altre NO en canvia el comportament. L'unic que compta es l'ORDRE: aquests
# moduls s'han de carregar DESPRES del bloc de rutes de mes amunt, perque algun
# hi calcula una ruta en carregar-se (p. ex. $LocalActivitatsDir a Activitats).
. (Join-Path $ScriptRoot 'Activitats.ps1')      # Excel d'activitats + cache + Drive
. (Join-Path $ScriptRoot 'Capcalera.ps1')       # Pas 2: formulari de la capcalera
. (Join-Path $ScriptRoot 'Camps.ps1')           # [CAMP:]/[OPCIO:] i el text ric
. (Join-Path $ScriptRoot 'SeleccioItems.ps1')   # Pas 3 i Pas 5: les pantalles de tria
. (Join-Path $ScriptRoot 'Fotos.ps1')           # el reportatge fotografic (visita d'inspeccio)
. (Join-Path $ScriptRoot 'Document.ps1')        # Pas 6: composicio del .docx
. (Join-Path $ScriptRoot 'Paquet.ps1')          # mode "des de paquet" (mobil)
. (Join-Path $ScriptRoot 'Wizard.ps1')          # Main + assistent de passos

# Editor visual dels ESTRUCTURALS (Editar catalegs). Funcions pures (model<->JSON)
# testejables; la finestra WinForms nomes s'executa a Windows.
. (Join-Path $ScriptRoot 'EditorCatalegs.ps1')
# Els requeriments FAVORITS (en vermell a les pantalles de tria). Fa
# servir el serialitzador de l'editor: va DESPRES d'EditorCatalegs.ps1.
. (Join-Path $ScriptRoot 'CatalegFavorits.ps1')
# En obrir el menu, mira si hi ha una actualitzacio a GitHub i ofereix fer-la.
. (Join-Path $ScriptRoot 'ComprovaActualitzacio.ps1')

# Generador de les VISTES en Word dels catalegs (des dels JSON). Els .docx
# d'ESTRUCTURALS ja no son plantilles: son vistes per consultar (excepte
# '0 CAPCALERA.docx'). Funcions pures testejables; Word (COM) nomes a Windows.
. (Join-Path $ScriptRoot 'VistaWord.ps1')

# Eina "Convertir informes a PDF (i signar)". Funcions pures (rutes, arguments
# d'AutoFirma) testejables; Word (COM) i AutoFirma nomes s'executen a Windows.
# PdfUnio.ps1 ajunta l'informe de llicencia amb els informes dels organismes
# (nomes defineix: el C# es compila el primer cop que es fa servir).
. (Join-Path $ScriptRoot 'PdfUnio.ps1')
# El text d'un PDF (repas de contactes): compila amb PdfUnio, que en te el lector.
. (Join-Path $ScriptRoot 'PdfText.ps1')
. (Join-Path $ScriptRoot 'PdfCms.ps1')
. (Join-Path $ScriptRoot 'PdfCaixeti.ps1')
. (Join-Path $ScriptRoot 'PdfAutoFirma.ps1')
. (Join-Path $ScriptRoot 'PdfSignar.ps1')

# Eina "Normativa": el cataleg suport\normativa.json, el nom de cada fitxer i
# l'index en Excel son funcions pures; les baixades (xarxa i Edge), nomes a Windows.
. (Join-Path $ScriptRoot 'NormativaDades.ps1')
. (Join-Path $ScriptRoot 'Normativa.ps1')
# Eina "Revisar requeriments": vigencia de la normativa, enllacos i fitxes.
. (Join-Path $ScriptRoot 'Enllacos.ps1')
. (Join-Path $ScriptRoot 'RevisioDades.ps1')
. (Join-Path $ScriptRoot 'Revisio.ps1')

# Eina "Seguiment" (fila GIA): els cinc llistats de seguiment de la base de
# dades d'activitats, en Excel o en PDF. Les funcions de dades son pures i es
# proven en headless; nomes la construccio del llibre fa servir Excel (COM).
. (Join-Path $ScriptRoot 'SeguimentGia.ps1')
# La BASE DE DADES de llicencies (local\base-dades-llicencies): la memoria de
# cada activitat entre informes consecutius. Abans que Llicencia.ps1, que la fa
# servir per tornar a omplir l'assistent tot sol.
# L'acces directe del programa (per ancorar-lo a la barra de tasques). Nomes hi
# ha funcions; carregar-lo no crea res.
. (Join-Path $ScriptRoot 'AccesDirecte.ps1')
# La capcalera dels informes en JSON (el .docx mana en el format, el JSON en el
# text). Va ABANS de l'editor de catalegs, que la sincronitza en obrir-se.
. (Join-Path $ScriptRoot 'CapcaleraJson.ps1')
. (Join-Path $ScriptRoot 'LlicenciaDb.ps1')
# Llicencia son QUATRE fitxers, un per cosa: les dades (pures), els blocs de
# l'informe, les pantalles i l'assistent. Van en aquest ordre per llegibilitat;
# nomes defineixen funcions, o sigui que l'ordre no canvia res.
. (Join-Path $ScriptRoot 'LlicenciaDades.ps1')
. (Join-Path $ScriptRoot 'LlicenciaBlocs.ps1')
. (Join-Path $ScriptRoot 'LlicenciaPantalles.ps1')
. (Join-Path $ScriptRoot 'Llicencia.ps1')
# Els dos informes CURTS de llicencia (Modificacio NO Substancial i Transmissio).
# Van despres de Llicencia.ps1: la pantalla del pas 1 hi ajunta les seves fases.
. (Join-Path $ScriptRoot 'ModTrans.ps1')

# Editor dels textos del correu del mobil (docs\dades\email-textos.json).
# Funcions pures testejables; la finestra (WinForms) nomes a Windows.
# Els correus de CADA EINA: via, destinataris, CCO i el correu de prova
# (correus.json, %LOCALAPPDATA%). Nomes defineix funcions; la finestra, a part.
. (Join-Path $ScriptRoot 'CorreuEines.ps1')
. (Join-Path $ScriptRoot 'CorreuEinesPantalla.ps1')
# La finestreta de la CCO "a triar" abans d'una tanda enviada a ma.
. (Join-Path $ScriptRoot 'CorreuCcoTria.ps1')
. (Join-Path $ScriptRoot 'EmailTextos.ps1')
# El correu de l'app del MOBIL des de Configuracio (a qui va, la CCO, el prompt).
. (Join-Path $ScriptRoot 'CorreuMobil.ps1')

# Comptador d'enviaments d'EmailJS (200/mes al pla gratuit, limit de seguretat
# 150). Va ABANS d'EnviarCorreu.ps1, que hi suma cada correu que surt.
. (Join-Path $ScriptRoot 'EmailQuota.ps1')

# El FORMAT del correu (el de l'informe de REQ1), comu al PC i al mobil. Nomes
# defineix funcions; va abans d'EnviarCorreu.ps1, que el fa servir.
. (Join-Path $ScriptRoot 'CorreuFormat.ps1')

# Eina "Enviar correu": obre la web del mobil precarregada amb l'ultim informe
# per enviar el correu (mateix EmailJS que el mobil; no cal Private key).
. (Join-Path $ScriptRoot 'EnviarCorreu.ps1')
# Per on surten els correus del PC: EmailJS o l'Outlook de l'ordinador (es
# tria a Configuracio o a "Enviar correu"). L'Outlook s'obre NOMES aqui.
. (Join-Path $ScriptRoot 'CorreuVia.ps1')

# Carreguem l'eina "Controls periodics" (llistat d'activitats amb control
# periodic a partir de l'Excel). Nomes defineix funcions; segur en headless.
. (Join-Path $ScriptRoot 'ControlsPeriodics.ps1')

# Avisos de control periodic per correu (esborranys a Outlook) des de l'eina
# Controls periodics. Funcions pures testejables; Outlook (COM)/WinForms a Windows.
. (Join-Path $ScriptRoot 'ControlsCpEmail.ps1')
# El mode automatic dels Controls periodics (esborranys dels controls vencuts
# cada setmana). DESPRES de ControlsCpEmail.ps1 i de ModeAutomatic.ps1.
. (Join-Path $ScriptRoot 'ControlsPeriodicsAutomatic.ps1')

# El Seguiment automatic (cada dues setmanes) i el correu amb el PDF dels
# llistats. DESPRES de CorreuEines.ps1: s'hi registra la prova i el text.
. (Join-Path $ScriptRoot 'SeguimentGiaAutomatic.ps1')

# Els tres llistats d'"Excel Errors" per correu (Innocues, Bars i Restaurants,
# Annexos II i III), la seva finestra i el seu automatic. DESPRES de
# CorreuEines.ps1: s'hi registra la prova i el text.
. (Join-Path $ScriptRoot 'ExcelErrorsLlistats.ps1')
. (Join-Path $ScriptRoot 'ExcelErrorsPantalla.ps1')
. (Join-Path $ScriptRoot 'ExcelErrorsAutomatic.ps1')

# BAIXAR LA BASE DEL GIA SOLA (desembre 2026): l'Edge sense finestra governat
# pel protocol DevTools, la baixada (i el seu automatic, que fa esperar els que
# llegeixen la base) i la finestra de la rajola. DESPRES d'AvisAbansAuto.ps1
# (s'apunta als seus ganxos) i dels altres automatismes (va l'ultim del rellotge).
. (Join-Path $ScriptRoot 'DevTools.ps1')
. (Join-Path $ScriptRoot 'PublicacioFiltre.ps1')
. (Join-Path $ScriptRoot 'Publicacio.ps1')
. (Join-Path $ScriptRoot 'GiaBaixada.ps1')
. (Join-Path $ScriptRoot 'GiaBaixadaPantalla.ps1')
# Els correus del mobil, que ara envia el PC (desembre 2026): la cua del Drive
# i el seu ganxo al rellotge. Despres de CorreuVia/EnviarCorreu (l'enviament i
# la finestra de la clau) i de DriveApi.
. (Join-Path $ScriptRoot 'CorreuMobilCua.ps1')

# Eina "Recordatoris": avisos periodics als titulars amb tramits pendents, a
# partir de l'estat de la base d'informes. Nomes defineix funcions.
. (Join-Path $ScriptRoot 'Recordatoris.ps1')
. (Join-Path $ScriptRoot 'RecordatorisPantalla.ps1')

# Carreguem la pantalla de Configuracio (rutes d'aquest PC + actualitzar el
# programa). Nomes defineix funcions (WinForms), segur en headless.
. (Join-Path $ScriptRoot 'Configuracio.ps1')

# Subcarpetes de Drive derivades de $DriveBaseDir (despres del config, perque
# n'hi hagi prou amb sobreescriure $DriveBaseDir a config.ps1).
$DriveEntradaDir    = Join-Path $DriveBaseDir 'Entrada'
$DriveProcessatsDir = Join-Path $DriveBaseDir 'Processats'
$DriveDadesDir      = Join-Path $DriveBaseDir 'Dades'

# Estat persistent. Es guarda a %LOCALAPPDATA% per no embrutar el repositori
# i no haver de tocar .gitignore. lastreport.json conte les dades de l'ULTIM
# informe generat amb exit, per poder-lo replicar des del Pas 2.
$AppDataDir     = Join-Path $env:LOCALAPPDATA 'InformesCornella'
$LastReportPath = Join-Path $AppDataDir 'lastreport.json'
$LastReportTipusPath = Join-Path $AppDataDir 'lastreport-tipus.json'

function Ensure-AppDataDir {
    if (-not (Test-Path -LiteralPath $AppDataDir)) {
        New-Item -ItemType Directory -Path $AppDataDir -Force | Out-Null
    }
}

# ----------------------------------------------------------------------------
# Llancar un script d'aquest mateix 'suport' EN SEGON PLA: Start-ScriptSegonPla
# viu a SegonPla.ps1 (octubre 2026), perque el Planol activitats, que corre en
# un altre proces i no pot carregar aquest fitxer, tambe en llanca un (la copia
# del planol per al mobil).
# ----------------------------------------------------------------------------
. (Join-Path $ScriptRoot 'SegonPla.ps1')
. (Join-Path $ScriptRoot 'Safata.ps1')


# ----------------------------------------------------------------------------
# Una sola instancia del programa
# ----------------------------------------------------------------------------
# Si el programa ja esta obert i es torna a llancar, en lloc d'obrir una segona
# finestra portem al davant la que ja hi ha i sortim. Fem servir un MUTEX amb
# nom (Windows destrueix el mutex automaticament quan el proces propietari mor,
# fins i tot si es tanca amb 'exit' o el mata Actualitzar.bat, aixi la deteccio
# sempre es correcta) i un PIDFILE amb el PID del proces viu (perque la segona
# instancia sapiga quina finestra enfocar i perque Actualitzar.bat pugui tancar
# el programa abans d'actualitzar).
$Script:AppMutex    = $null
$Script:PidFilePath = Join-Path $AppDataDir 'running.pid'

# Retorna $true si som la (unica) instancia i podem continuar; $false si ja n'hi
# ha una d'oberta (l'hem enfocada i el qui crida ha de sortir sense fer res).
# -SenseObrir: la que arrenca a la safata (inici del Windows) no ha de fer
# saltar el menu de la que ja hi era.
function Enter-SingleInstance([switch]$SenseObrir) {
    Ensure-AppDataDir
    $createdNew = $false
    try {
        $Script:AppMutex = New-Object System.Threading.Mutex($true, 'Local\InformesCornellaGenerador', [ref]$createdNew)
    } catch {
        # Si el mutex falla per qualsevol motiu, no bloquegem l'arrencada.
        return $true
    }
    if ($createdNew) {
        # Som la primera instancia: desem el nostre PID i programem la neteja
        # del pidfile en sortir (el mutex el neteja sol el sistema operatiu).
        try { Set-Content -LiteralPath $Script:PidFilePath -Value ([string]$PID) -Encoding ASCII } catch { }
        try {
            $Global:CornellaPidFile = $Script:PidFilePath
            Register-EngineEvent -SourceIdentifier ([System.Management.Automation.PsEngineEvent]::Exiting) -Action {
                try { if ($Global:CornellaPidFile -and (Test-Path -LiteralPath $Global:CornellaPidFile)) { Remove-Item -LiteralPath $Global:CornellaPidFile -Force } } catch { }
            } | Out-Null
        } catch { }
        return $true
    }
    # Ja hi ha una instancia viva: li demanem que ensenyi el menu (si era a la
    # safata, Safata.ps1) i el portem al davant; i aquesta surt.
    $otherPid = $null
    try { $otherPid = [int]((Get-Content -LiteralPath $Script:PidFilePath -Raw -ErrorAction Stop).Trim()) } catch { $otherPid = $null }
    if ($otherPid -and -not $SenseObrir) { [void](Send-SafataObrir $otherPid) }
    return $false
}

# ----------------------------------------------------------------------------
# Word COM helpers
# ----------------------------------------------------------------------------
function New-WordApp {
    # -Opcional: retorna $null en lloc d'avisar i sortir. Ho fa servir qui pot
    # continuar SENSE Word (mobil/ExportaDades.ps1 nomes el necessita per llegir
    # els <<...>> de 0 CAPCALERA.docx; el cataleg i les conclusions son JSON ->
    # JSON purs). Abans no hi havia manera de dir-ho i qualsevol consulta a Word
    # s'enduia tot el proces al davant.
    param([switch]$Opcional)

    # Crea la instancia de Word. En alguns equips (Word no instal-lat, primera
    # execucio pendent, activacio, o COM trencat) New-Object pot FALLAR o
    # retornar $null sense llançar excepcio. Ho detectem aqui i donem un
    # missatge clar, en lloc de petar 800 linies mes avall amb un
    # "metode sobre NULL" criptic.
    $w = $null
    try { $w = New-Object -ComObject Word.Application } catch { $w = $null }
    if ($null -eq $w) {
        if ($Opcional) { return $null }
        [System.Windows.Forms.MessageBox]::Show(
            "No s'ha pogut iniciar Microsoft Word." + [Environment]::NewLine + [Environment]::NewLine +
            "Comprova que:" + [Environment]::NewLine +
            "  - Word estigui instal-lat en aquest equip." + [Environment]::NewLine +
            "  - L'hagis obert almenys un cop (per completar la primera" + [Environment]::NewLine +
            "    configuracio i l'activacio)." + [Environment]::NewLine +
            "  - No quedi cap finestra de Word bloquejada o demanant accio" + [Environment]::NewLine +
            "    (tanca-les des del Gestor de tasques si cal)." + [Environment]::NewLine + [Environment]::NewLine +
            "Aquest programa necessita Microsoft Word per generar els informes.",
            'Microsoft Word no disponible', 'OK', 'Error') | Out-Null
        Stop-FluxAvisat
    }
    $w.Visible = $false
    # Un titol unic: es com Close-AppOffice (OfficeProces.ps1) en troba el
    # PROCES per esperar que surti de debo. Nomes dura la sessio.
    try { $w.Caption = (_OfficeTitolNou) } catch { }
    $w.DisplayAlerts = 0  # wdAlertsNone
    # Evita que Word obri els fitxers de xarxa en "Vista protegida", que
    # bloqueja InsertParagraphAfter i altres operacions de modificacio.
    try { $w.AutomationSecurity = 1 } catch { }  # msoAutomationSecurityLow
    return $w
}

# EL CORRECTOR NO POT PARLAR MENTRE EL PROGRAMA ESCRIU (desembre 2026). Amb
# la vista de REQ1 (centenars de punts en catala, i el corrector del Word en
# castella), el Word del programa va obrir "Hay demasiados errores ortograficos
# o gramaticales en Documento3 para continuar mostrandolos": un dialeg MODAL
# que el DisplayAlerts no treu. Amb ell obert el Word rebutja totes les crides
# (RPC_E_CALL_REJECTED, la vista no es va desar) i tampoc no es pot tancar
# ("hay un cuadro de dialogo abierto"). Aquell avis nomes surt si el document
# ENSENYA els errors: amagats, el Word no hi arriba.
#
# Es per DOCUMENT i es desa amb ell; NO es toca Options.CheckSpellingAsYouType,
# que es una preferencia de l'usuari i el Word la recorda per a tots els seus
# documents. Un informe els torna a ensenyar abans de desar-se (l'usuari hi
# escriu i vol veure el subratllat); la vista, no (no s'edita).
function Set-CorrectorDocument($doc, [bool]$mostra) {
    if ($null -eq $doc) { return }
    try { $doc.ShowSpellingErrors = $mostra } catch { }
    try { $doc.ShowGrammaticalErrors = $mostra } catch { }
}

# EL WORD NO OBRE MAI UN FITXER DE LA XARXA PER LLEGIR-LO: n'obre una COPIA
# LOCAL (%TEMP%). Un Word que llegeix de la unitat I: (o F:) hi escriu els seus
# temporals (~WRS{...}.tmp) i, a la primera interrupcio de la xarxa, ensenya
# "Word ha realizado una lectura doble de su archivo ~WRS...", "Word perdio
# datos debido a una conexion de red incorrecta..." o "Word no puede abrir el
# archivo ~WRS...": finestres que NO treu el DisplayAlerts i que deixen el proces
# esperant un clic. Va passar primer amb els .doc antics de la base d'informes i
# despres (octubre 2026, l'usuari: "em continuen sortint quan faig Actualitzar
# base") amb els PDF escanejats del repas de contactes, que en llegir les
# subcarpetes son molts mes. Copiar el fitxer es una lectura de xarxa sense
# Word. Les contrasenyes de mentida ('x') fan que un document protegit doni un
# error en lloc de demanar-la i esperar. Torna @{ Doc; Tmp }: el tanca i esborra
# la copia Close-WordCopiaLocal (al finally de qui l'obre).
function Open-WordCopiaLocal($wordApp, [string]$path) {
    $tmp = Join-Path ([System.IO.Path]::GetTempPath()) ('informes-word-' + [guid]::NewGuid().ToString('N') + [System.IO.Path]::GetExtension($path))
    Copy-Item -LiteralPath $path -Destination $tmp -Force
    $h = @{ Doc = $null; Tmp = [string]$tmp }
    try { $h.Doc = $wordApp.Documents.Open($tmp, $false, $true, $false, 'x', '', $false, 'x', '') }
    catch { Close-WordCopiaLocal $h; throw }
    return $h
}

function Close-WordCopiaLocal($h) {
    if ($null -eq $h) { return }
    if ($null -ne $h.Doc) { try { $h.Doc.Close($false) } catch { }; $h.Doc = $null }
    if ([string]$h.Tmp -ne '') { try { Remove-Item -LiteralPath $h.Tmp -Force -ErrorAction SilentlyContinue } catch { } }
}

# L'INFORME GENERAT, A L'USUARI: es tanca el Word del programa i el document
# s'obre com si l'usuari hi hagues fet doble clic, en un Word SEU. Abans es feia
# $word.Visible = $true i s'hi obria el document: l'usuari treballava al Word
# d'AUTOMATITZACIO del programa (sense avisos -DisplayAlerts = 0, o sigui que
# tancar sense desar no preguntava-, amb les macros permeses per
# l'AutomationSecurity) i, mentre el programa ensenyava el dialeg seguent, no hi
# podia anar: "he de tancar el programa" (octubre 2026).
function Show-InformeAlUsuari($word, [string]$path) {
    if ($null -ne $word) { Close-WordApp $word }
    [void](Open-PerUsuari $path)
}

# Tanca el Word del programa I ESPERA QUE EL PROCES SURTI (Close-AppOffice,
# OfficeProces.ps1). Abans nomes feia Quit + ReleaseComObject de l'aplicacio, i
# un WINWORD.EXE mig tancat penjava l'explorador i el Word de l'usuari fins que
# es tancava el programa. Show-InformeAlUsuari obre l'informe DESPRES d'aixo.
function Close-WordApp($word) {
    if ($null -ne $word) { [void](Close-AppOffice $word 'Word') }
}

# ----------------------------------------------------------------------------
# Persistencia de l'ultim informe (per replicar-lo)
# ----------------------------------------------------------------------------
# Format del lastreport.json (versio 1):
#   {
#     "Version": 1,
#     "Timestamp": "<ISO 8601>",
#     "CatalegBaseName": "REQ1",
#     "Header": { "ID_GIA": "...", ... },
#     "SelectedKeys": [ "SectionTitle::ItemShort", ... ],
#     "FieldValues":  { "nom": "valor", ... },
#     "ConclusionTexts": [ "text1", ... ],
#     "Tipus": "REQ1"      (el tipus de "Recuperar dades ultim informe")
#   }
# lastreport-tipus.json: { "<tipus>": <el mateix objecte>, ... }
#
# UN PER TIPUS D'INFORME (desembre 2026). L'usuari: "quan marco 'Recuperar
# dades ultim informe' em marca l'ultim informe que he fet un 'Requeriment -
# Nou'". Era UN sol fitxer per a tot, i nomes hi escrivien el Requeriment - Nou
# i la Llicencia: des d'una MNS el boto portava el darrer requeriment. Ara
# $tipus diu de quin es (el BaseName del cataleg -REQ1, TERMINI...- o el de
# _LlicTipusRecupera: LLIC, MS20, MNS, MNS18, MS18, TRANS) i cada tipus te el
# seu a lastreport-tipus.json.
#
# lastreport.json es queda com era -l'ultim de tots, sigui del tipus que sigui-
# perque "Enviar correu" n'aprofita la capcalera (EnviarCorreu.ps1).
function Save-LastReport($state, [string]$tipus = '') {
    try {
        Ensure-AppDataDir
        $state.Version   = 1
        $state.Timestamp = (Get-Date).ToString('o')
        if ($tipus) { $state.Tipus = $tipus }
        Write-JsonFile $LastReportPath $state 10
        if ($tipus) {
            $map = Set-LastReportTipus (Read-JsonFile $LastReportTipusPath) $tipus $state
            Write-JsonFile $LastReportTipusPath $map 12
        }
    } catch {
        # Si no podem desar, no es un error fatal. Continuem en silenci.
    }
}

# Sense $tipus, l'ultim de tots (el d'"Enviar correu"); amb $tipus, l'ultim
# d'AQUELL tipus o $null.
function Load-LastReport([string]$tipus = '') {
    $ultim = Read-JsonFile $LastReportPath
    if (-not $tipus) { return $ultim }
    return (Get-LastReportTipus (Read-JsonFile $LastReportTipusPath) $tipus $ultim)
}

# El mapa tipus -> informe amb el d'aquest tipus posat. PURA (en fa una copia:
# el que arriba pot ser el PSCustomObject del JSON).
function Set-LastReportTipus($map, [string]$tipus, $state) {
    $out = [ordered]@{}
    $m = ConvertTo-Mapa $map
    foreach ($k in @($m.Keys | Sort-Object)) { $out[[string]$k] = $m[$k] }
    $out[$tipus] = $state
    return $out
}

# L'ultim informe d'un tipus. PURA.
#
# Si el mapa encara no el porta (la primera vegada despres d'aquest canvi), val
# lastreport.json NOMES si es d'aquest tipus: el seu 'Tipus' o, en un de vell,
# el cataleg (REQ1, TERMINI, LLIC... que eren els unics que s'hi desaven, i
# per als dos assistents que ho feien coincideix amb el tipus d'ara).
function Get-LastReportTipus($map, [string]$tipus, $ultim = $null) {
    $m = ConvertTo-Mapa $map
    if ($m.ContainsKey($tipus) -and $null -ne $m[$tipus]) { return $m[$tipus] }
    if ($null -eq $ultim) { return $null }
    $u = ConvertTo-Mapa $ultim
    $deQui = if (-not [string]::IsNullOrWhiteSpace([string]$u['Tipus'])) { [string]$u['Tipus'] } else { [string]$u['CatalegBaseName'] }
    if ($deQui -eq $tipus) { return $ultim }
    return $null
}

# Construeix la clau "Seccio::Item" o "Seccio::Item::Fill" usada per
# identificar de manera unica un element seleccionat al Pas 3.
function _ItemKey($sectionTitle, $itemShort, $childShort = $null) {
    if ($childShort) { return "$sectionTitle::$itemShort::$childShort" }
    return "$sectionTitle::$itemShort"
}

# ----------------------------------------------------------------------------
# Step 1 - Cataleg picker
# ----------------------------------------------------------------------------
function Get-Catalegs {
    # Catalegs = fitxers .JSON d'ESTRUCTURALS que NO comencin amb "0 " (fixos:
    # capcalera, conclusions) i que NO siguin plantilles del mode ACT_EXTR
    # (ACT_EXTR_REQ / ACT_EXTR_FAV), que no son catalegs del wizard normal sino
    # que les gestiona el mode "Activitats extraordinaries".
    #
    # ATENCIO: la font de veritat es el .JSON, no el .docx. Abans aixo llistava
    # '*.docx' i, quan l'usuari va apartar els .docx (que ja no servien per
    # generar), van DESAPAREIXER del menu "Requeriment - Nou" i "Ampliacio de
    # termini". Els .docx d'ESTRUCTURALS son ara nomes VISTES generades des dels
    # JSON (vegeu VistaWord.ps1); l'unic .docx que encara es una plantilla de
    # veritat es '0 CAPCALERA.docx'.
    # LLIC.json tampoc: no es un cataleg de deficiencies sino la capa propia de
    # Llicencia (per cada requeriment de REQ1, el "No es disposa", el "Es
    # disposa" i el "Quan:"). Els seus items NO tenen text propi -el treuen de
    # REQ1 en viu-, o sigui que triar-lo aqui donaria un informe buit.
    # MODTRANS.json tampoc: es el text FIX dels informes curts de Modificacio /
    # Transmissio, no una llista de deficiencies (ni els seus noms antics,
    # MNSTRANS i MNSTRAS, si encara no s'han jubilat: Migracio.ps1).
    Get-ChildItem -LiteralPath $EstructuralsDir -Filter '*.json' |
        Where-Object {
            $_.Name -notlike '0 *' -and $_.Name -notlike '0_*' -and
            $_.Name -notlike 'ACT_EXTR*' -and $_.Name -ne 'LLIC.json' -and
            $_.Name -ne 'MODTRANS.json' -and $_.Name -ne 'MNSTRANS.json' -and $_.Name -ne 'MNSTRAS.json' -and
            -not $_.Name.StartsWith('~$')
        } |
        Sort-Object Name
}

# NOTA: la tria de cataleg ja no es un pas a part. Ara la pantalla inicial
# (Select-Mode, a Seguiment.ps1) fusiona la tria de MODE i la de CATALEG en un
# sol menu (Pas 1), i passa el cataleg triat directament al wizard
# (Invoke-NouWizard). Get-Catalegs (a dalt) segueix sent la font de catalegs.

# ----------------------------------------------------------------------------
# Step 3 - Lectura del cataleg
# ----------------------------------------------------------------------------

# Cache en memoria del cataleg parsejat durant l'execucio del programa.
# Clau = ruta del JSON + data de modificacio + mida: si es genera un segon
# informe del mateix cataleg en la mateixa sessio no cal tornar a llegir-lo, i
# si l'usuari l'edita (l'editor de catalegs reescriu el .json) la clau canvia i
# es torna a llegir sol.
$Script:_parseCache = @{}

# Llegeix un cataleg. La FONT DE VERITAT es el .json d'ESTRUCTURALS.
#
# Abans hi havia un "respatller segur" que, si el JSON no hi era o no es podia
# llegir, obria el .docx del mateix nom amb el Word i el parsejava pels estils
# (Titol 1 / Titol 2). Es va treure, i no per estalviar codi: els .docx ja NO
# son catalegs, son VISTES generades en format d'informe (VistaWord.ps1). El
# respatller, doncs, no hauria fallat: hauria llegit la vista i hauria generat
# un informe silenciosament EQUIVOCAT. Val mes petar aqui, amb un missatge clar.
function Get-ParsedCataleg($path) {
    $jsonPath = if ([System.IO.Path]::GetExtension($path) -ieq '.json') { $path }
                else { [System.IO.Path]::ChangeExtension($path, '.json') }
    if (-not (Test-Path -LiteralPath $jsonPath)) {
        throw "No s'ha trobat el cataleg: $jsonPath"
    }
    $fi = Get-Item -LiteralPath $jsonPath -ErrorAction Stop
    $key = "json|$jsonPath|$($fi.LastWriteTimeUtc.Ticks)|$($fi.Length)"
    if ($Script:_parseCache.ContainsKey($key)) { return $Script:_parseCache[$key] }
    $parsed = Read-CatalegJson $jsonPath
    $Script:_parseCache[$key] = $parsed
    return $parsed
}

# ----------------------------------------------------------------------------
# Step 5 - Conclusions
# ----------------------------------------------------------------------------
# Llegeix '0 CONCLUSIONS.json' i retorna un PSCustomObject amb:
#
#   HeaderText : titol del bloc de conclusions (sol ser 'CONCLUSIONS').
#   Selectable : conclusions triables al Pas 5. Cada element: { Title; Body }.
#   Always     : frases fixes (tipus 'sempre'), que hi van sempre al final.
#
# Les conclusions depenen del TIPUS D'INFORME: el fitxer s'organitza en seccions
# (una per tipus) i $reportType (el BaseName del cataleg: 'REQ1', 'TERMINI'...)
# tria quina secció va a Selectable. Buit -> totes (ho fa servir l'export del
# mobil).
#
# Nomes JSON: igual que Get-ParsedCataleg, aqui hi havia un respatller que obria
# '0 CONCLUSIONS.docx' amb el Word. Aquell .docx ja no es una font, es una VISTA
# generada, o sigui que el respatller hauria donat conclusions equivocades sense
# dir res. Es va treure.
function Read-Conclusions($path, $reportType = $null) {
    $jsonPath = if ([System.IO.Path]::GetExtension($path) -ieq '.json') { $path }
                else { [System.IO.Path]::ChangeExtension($path, '.json') }
    if (-not (Test-Path -LiteralPath $jsonPath)) {
        return [pscustomobject]@{ HeaderText=''; Selectable=@(); Always=@() }
    }
    return (Read-ConclusionsJson $jsonPath $reportType)
}
