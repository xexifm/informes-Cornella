#requires -Version 5.1
<#
.SYNOPSIS
  Eina "Copiar informes" (menu, fila INFORMES): copia PLANA i INCREMENTAL dels
  informes de $InformesDir a $CopiaInformesDir, a ma (la rajola) o en AUTOMATIC
  (l'interruptor A/M, que ho fa en un proces a part: CopiaInformesAuto.ps1).

  La feina viu en quatre funcions SENSE finestra (_CopiaInformesPrepara, -Cerca,
  -Tria, -Copia); el que difereix entre el manual i l'automatic (avisar,
  preguntar, la barra) es queda a la crida. Hi ha UNA sola copia de fitxer en aquest
  fitxer, i un guard ho vigila. Abans vivia a Informes.ps1 (revisio
  d'arquitectura, setembre 2026: cada fitxer, una cosa).
#>

# ============================================================================
# Copiar informes — eina INFORMES "Copiar informes"
# ============================================================================
# Còpia PLANA i incremental dels INFORMES Word de $InformesDir a
# $CopiaInformesDir:
#  - NOMÉS es consideren informes: *.doc / *.docx (ignora els temporals ~$...)
#    AMB DATA AL PRINCIPI DEL NOM (AAAA-MM-DD, AA_MM_DD, etc.) — mateix criteri
#    que "Actualitzar base" (_ParseDataInformeFromName). Qualsevol altre Word
#    (plantilles, esborranys, documents diversos) NO es copia;
#  - es copia tot informe que NO sigui al destí (pel NOM), sigui de quan sigui
#    (desembre 2026: vegeu _CopiaInformesTria; abans només es miraven els
#    modificats després de l'última còpia i se'n perdien);
#  - si el fitxer ja és al destí (mateix nom), NO es torna a copiar;
#  - MAI esborra res del destí (còpia additiva).
#
# LA MATEIXA CÒPIA ES FA DE DUES MANERES, i per això la feina viu en quatre
# trossos que no saben res de cap finestra (_CopiaInformesPrepara,
# _CopiaInformesCerca, _CopiaInformesTria i _CopiaInformesCopia):
#
#   MANUAL     Invoke-CopiarInformes — la rajola del menú. Finestra de progrés
#              amb CANCEL·LAR i confirmació amb el nombre d'informes abans de
#              copiar: mai comença "a cegues".
#   AUTOMÀTIC  Invoke-CopiarInformesAuto — l'interruptor A/M del menú. Cap
#              finestra i cap pregunta, i corre en un PROCÉS A PART
#              (CopiaInformesAuto.ps1) perquè recórrer la carpeta d'informes
#              (unitat de xarxa, recursiu) no deixi el menú congelat.
#
# El que difereix —avisar, preguntar, pintar la barra— es queda a la crida, en
# scriptblocks; la còpia de debò està escrita UN sol cop.

# ----------------------------------------------------------------------------
# L'ESTAT: copia-informes-state.json
# ----------------------------------------------------------------------------
#   generat_el  quan es va crear l'estat (informatiu, ve de sempre)
#   copiat_el   l'última còpia ACABADA  ·  desti: a quina carpeta anava
#   mode        'auto' | 'manual': qui va fer aquella última còpia. El menú
#               pinta la data en VERD si va ser automàtica i en gris si no.
#   auto        l'interruptor A/M del menú (mode automàtic engegat o no)
#   auto_el     l'última PASSADA automàtica, encara que no copiés res. És el
#               que evita que es repeteixi a cada obertura del menú, i el que
#               fa que una passada perduda (PC apagat) es recuperi en obrir.
function _CopiaInformesStatePath {
    if ([string]::IsNullOrWhiteSpace($LocalActivitatsDir)) { return '' }
    return [string](Join-Path $LocalActivitatsDir 'copia-informes-state.json')
}

# L'estat, amb les eines comunes dels modes automatics (ModeAutomatic.ps1):
# SEMPRE el diccionari sencer, i en desar NOMES les claus que es donen.
$Script:CopiaEstatPlantilla = [ordered]@{ generat_el = ''; copiat_el = ''; desti = ''; mode = ''; auto = $false; auto_el = '' }

function _CopiaInformesEstat {
    return (Read-EstatAuto (_CopiaInformesStatePath) $Script:CopiaEstatPlantilla)
}

function _CopiaInformesDesaEstat($canvis) {
    return (Save-EstatAuto (_CopiaInformesStatePath) $canvis $Script:CopiaEstatPlantilla)
}

# ----------------------------------------------------------------------------
# EL NUCLI (sense cap finestra): el comparteixen el mode manual i l'automàtic
# ----------------------------------------------------------------------------
# Comprova la configuració i prepara la carpeta destí.
# Retorna @{ Ok; Error; Icona } — el manual en fa un MessageBox amb la seva
# icona; l'automàtic escriu l'error al registre i no fa res més.
function _CopiaInformesPrepara {
    if ([string]::IsNullOrWhiteSpace($CopiaInformesDir)) {
        return @{ Ok = $false; Icona = 'Information'; Error = "No s'ha configurat cap carpeta de còpia.`n`nVes a Configuració (el botó de la roda, a dalt a la dreta) i indica 'Carpeta on copiar els informes'." }
    }
    if ([string]::IsNullOrWhiteSpace($InformesDir) -or -not (Test-Path -LiteralPath $InformesDir -ErrorAction SilentlyContinue)) {
        return @{ Ok = $false; Icona = 'Warning'; Error = "No s'ha trobat la carpeta d'informes:`n$InformesDir" }
    }
    if ([System.IO.Path]::GetFullPath($CopiaInformesDir).TrimEnd('\') -ieq [System.IO.Path]::GetFullPath($InformesDir).TrimEnd('\')) {
        return @{ Ok = $false; Icona = 'Warning'; Error = "La carpeta de còpia no pot ser la mateixa que la carpeta d'informes." }
    }
    try {
        if (-not (Test-Path -LiteralPath $CopiaInformesDir)) {
            New-Item -ItemType Directory -Path $CopiaInformesDir -Force -ErrorAction Stop | Out-Null
        }
    } catch {
        return @{ Ok = $false; Icona = 'Error'; Error = "No s'ha pogut crear la carpeta destí:`n$($_.Exception.Message)" }
    }
    return @{ Ok = $true; Icona = 'Information'; Error = '' }
}

# Enumera els INFORMES de $InformesDir. Retorna @{ Files; Cancelled }.
#
# $onProgres (opcional) es crida cada 200 fitxers explorats amb
# (explorats, trobats) i ha de tornar $false per aturar la cerca: el mode manual
# hi refresca la finestra i hi mira el botó Cancel·lar, i l'automàtic no en
# passa cap (no hi ha res per cancel·lar).
#
# EL 'do { } while ($false)' NO ES DECORATIU. Un 'break' dins d'un ForEach-Object
# atura el pipeline i, si no troba un bucle SEU, se'n va cap amunt i trenca el
# bucle de qui ha cridat la funció: cancel·lar la cerca es carregava el
# 'while ($true)' de Main i tancava el programa sencer. El bucle fals li dona
# aquí mateix un bucle per trencar. (Comprovat executant-ho, no deduït.)
function _CopiaInformesCerca($onProgres) {
    $files = New-Object System.Collections.ArrayList
    $seen = 0
    $stop = $false
    do {
        Get-ChildItem -LiteralPath $InformesDir -Recurse -File -ErrorAction SilentlyContinue | ForEach-Object {
            $seen++
            if ($null -ne $onProgres -and ($seen % 200) -eq 0) {
                if (-not (& $onProgres $seen $files.Count)) { $stop = $true; break }
            }
            if ($_.Name -notlike '~$*' -and
                ($_.Extension -ieq '.docx' -or $_.Extension -ieq '.doc') -and
                $null -ne (_ParseDataInformeFromName $_.Name)) {
                [void]$files.Add($_)
            }
        }
    } while ($false)
    return @{ Files = $files; Cancelled = $stop }
}

# Quins cal copiar de veritat: TOTS els que encara no siguin al destí (mai
# recopiem ni esborrem). Retorna @{ ToCopy; Skipped }.
#
# PEL NOM, NO PER LA DATA (desembre 2026). Abans només es miraven els fitxers
# modificats DESPRÉS de l'última còpia, i se'n perdien: l'informe es genera a
# la carpeta de sortida (local\Informes) i l'usuari el MOU després a la
# carpeta de l'activitat. Moure'l (o copiar-lo amb l'Explorador) conserva la
# data de modificació, que és la de quan es va generar: si entremig hi havia
# hagut una còpia, quedava "més vell" que la còpia i no es copiava MAI. Va
# passar amb "2026-12-14_Llic_Req1_GIA 1567". Ara es mira el destí UN cop (un
# sol llistat, no un Test-Path per fitxer, que a la xarxa és lent) i es copia
# tot el que no hi és, sigui de quan sigui; així també es recuperen els que
# s'havien perdut. Un mateix nom a dues carpetes es copia una sola vegada.
function _CopiaInformesTria($files, [string]$desti) {
    $toCopy = New-Object System.Collections.ArrayList
    $skipped = 0
    $hiSon = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    if (-not [string]::IsNullOrWhiteSpace($desti) -and (Test-Path -LiteralPath $desti)) {
        foreach ($d in @(Get-ChildItem -LiteralPath $desti -File -ErrorAction SilentlyContinue)) { [void]$hiSon.Add($d.Name) }
    }
    foreach ($f in @($files)) {
        if (-not $hiSon.Add([string]$f.Name)) { $skipped++; continue }
        [void]$toCopy.Add($f)
    }
    return @{ ToCopy = $toCopy; Skipped = $skipped }
}

# Copia la llista. $onProgres (opcional) es crida a cada fitxer amb
# (fets, total, copiats, errors) i ha de tornar $false per aturar.
# Retorna @{ Copied; Errors; Cancelled }.
function _CopiaInformesCopia($toCopy, [string]$desti, $onProgres) {
    $copied = 0; $errors = 0; $done = 0
    $cancelled = $false
    foreach ($f in @($toCopy)) {
        $dest = [System.IO.Path]::Combine($desti, $f.Name)
        try { Copy-Item -LiteralPath $f.FullName -Destination $dest -ErrorAction Stop; $copied++ }
        catch { $errors++ }
        $done++
        if ($null -ne $onProgres) {
            if (-not (& $onProgres $done @($toCopy).Count $copied $errors)) { $cancelled = $true; break }
        }
    }
    return @{ Copied = $copied; Errors = $errors; Cancelled = $cancelled }
}

# ----------------------------------------------------------------------------
# MODE MANUAL (la rajola del menú): finestra de progrés + confirmació
# ----------------------------------------------------------------------------
# La rajola SEMPRE fa la còpia, tant si l'interruptor està en A com en M: el
# mode automàtic no treu res a l'usuari, només afegeix una passada sola cada dia.
function Invoke-CopiarInformes {
    $prep = _CopiaInformesPrepara
    if (-not $prep.Ok) {
        [System.Windows.Forms.MessageBox]::Show([string]$prep.Error, 'Copiar informes', 'OK', [string]$prep.Icona) | Out-Null
        return
    }

    # ---- Finestra de progrés amb CANCEL·LAR --------------------------------
    # Running: mentre és cert, la X de la finestra es tracta com a "cancel·lar"
    # (no es tanca de debò fins al 'finally'), així el bucle no toca mai controls
    # ja destruïts.
    $cancel = @{ Flag = $false; Running = $true }
    $form = _NewForm
    $form.Text = 'Copiar informes'
    $form.Size = New-Object System.Drawing.Size(560, 190)
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = New-Object System.Drawing.Point(20, 18)
    $lbl.Size = New-Object System.Drawing.Size(510, 60)
    $lbl.Text = "Cercant informes a:`n$InformesDir"
    $form.Controls.Add($lbl)
    $bar = New-Object System.Windows.Forms.ProgressBar
    $bar.Location = New-Object System.Drawing.Point(20, 88)
    $bar.Size = New-Object System.Drawing.Size(510, 22)
    $bar.Style = 'Marquee'
    $form.Controls.Add($bar)
    [void](_AddPeuBotons $form @(@{ Nom = 'Cancel'; Text = 'Cancel·lar'; Clic = { $cancel.Flag = $true }.GetNewClosure() }) @() 116)
    # Nomes la X val com a "cancel·lar": cancel·lar TOTS els motius de
    # tancament impedia sortir del programa i apagar el Windows mentre la tanda
    # corria (vegeu Show-ProgresCancel, UiComuns.ps1). El tancament real el fa
    # el 'finally'.
    $form.add_FormClosing({
        param($s, $e)
        if ($cancel.Running) {
            $cancel.Flag = $true
            if ($e.CloseReason -eq [System.Windows.Forms.CloseReason]::UserClosing) { $e.Cancel = $true }
        }
    }.GetNewClosure())
    $pare = [System.Windows.Forms.Form]::ActiveForm
    if ($null -ne $pare -and $pare -ne $form) { $form.Owner = $pare; $form.ShowInTaskbar = $false }
    $form.Show()
    [System.Windows.Forms.Application]::DoEvents()

    $copied = 0; $skipped = 0; $errors = 0
    $cancelled = $false
    $nothing = $false
    $trobats = 0
    try {
        # 1. Enumerar només els INFORMES. El nucli ens avisa cada 200 fitxers
        #    perquè la finestra respongui i es pugui cancel·lar.
        # $nTrobats i no $trobats: el parametre TAPARIA la variable de fora que
        # despres fa servir el missatge final, i seria una d'aquelles coses que
        # no fallen, nomes surten malament.
        $cerca = _CopiaInformesCerca {
            param($vistos, $nTrobats)
            $lbl.Text = "Cercant informes...`n$vistos fitxers explorats  ·  $nTrobats informes trobats"
            [System.Windows.Forms.Application]::DoEvents()
            return (-not $cancel.Flag)
        }.GetNewClosure()
        $trobats = @($cerca.Files).Count

        if ($cerca.Cancelled -or $cancel.Flag) {
            $cancelled = $true
        } else {
            # 2. Quins cal copiar de veritat.
            $lbl.Text = "Preparant la llista d'informes a copiar..."
            [System.Windows.Forms.Application]::DoEvents()
            $tria = _CopiaInformesTria $cerca.Files $CopiaInformesDir
            $skipped = [int]$tria.Skipped
            $toCopy = @($tria.ToCopy)

            if ($toCopy.Count -eq 0) {
                $nothing = $true
            } else {
                # 3. Confirmació explícita ABANS de copiar res.
                $rc = [System.Windows.Forms.MessageBox]::Show(
                    "Es copiaran $($toCopy.Count) informes (de $trobats trobats; $skipped ja hi són).`n`nDestí: $CopiaInformesDir`n`nVols continuar?",
                    'Copiar informes', 'YesNo', 'Question')
                if ($rc -ne [System.Windows.Forms.DialogResult]::Yes) {
                    $cancelled = $true
                } else {
                    # 4. Còpia amb barra de progrés i cancel·lació.
                    $bar.Style = 'Continuous'; $bar.Minimum = 0; $bar.Maximum = [Math]::Max(1, $toCopy.Count); $bar.Value = 0
                    $res = _CopiaInformesCopia $toCopy $CopiaInformesDir {
                        param($fets, $total, $copiats, $fallats)
                        if ($bar.Value -lt $bar.Maximum) { $bar.Value = $fets }
                        $lbl.Text = "Copiant informes...  $fets de $total`nCopiats: $copiats   Errors: $fallats"
                        [System.Windows.Forms.Application]::DoEvents()
                        return (-not $cancel.Flag)
                    }.GetNewClosure()
                    $copied = [int]$res.Copied
                    $errors = [int]$res.Errors
                    if ($res.Cancelled) { $cancelled = $true }
                }
            }
        }
    } finally {
        $cancel.Running = $false   # permet el tancament real de la finestra
        try { $form.Close() } catch { }
    }

    if ($nothing) {
        [System.Windows.Forms.MessageBox]::Show(
            "No hi ha informes nous per copiar.`n`nInformes trobats: $trobats  (ja copiats: $skipped)`nDestí: $CopiaInformesDir",
            'Copiar informes', 'OK', 'Information') | Out-Null
        return
    }

    # 5. Desem l'estat NOMÉS si s'ha completat (si s'ha cancel·lat, deixem la
    #    data com estava perquè la propera vegada es tornin a comprovar els que
    #    faltaven; els ja copiats se saltaran igualment per existència).
    if (-not $cancelled) {
        _CopiaInformesDesaEstat @{ copiat_el = (Get-Date).ToString('o'); desti = $CopiaInformesDir; mode = 'manual' } | Out-Null
    }

    $titol = if ($cancelled) { 'Còpia cancel·lada' } else { 'Còpia completada' }
    [System.Windows.Forms.MessageBox]::Show(
        "$titol`n`nInformes copiats: $copied`nJa existents (omesos): $skipped`nErrors: $errors`n`nDestí: $CopiaInformesDir",
        'Copiar informes', 'OK', 'Information') | Out-Null
}

# ----------------------------------------------------------------------------
# MODE AUTOMÀTIC: quan toca (la part PURA)
# ----------------------------------------------------------------------------
# L'usuari ho va demanar així: cada dia a l'hora dels modes automàtics
# ($Script:AutoHora, ModeAutomatic.ps1: les 13:00) si el programa està obert i,
# si l'última vegada que tocava no es va arribar a fer, en obrir el programa.
#
# LES DUES COSES SÓN LA MATEIXA PREGUNTA i per això hi ha una sola funció: "des
# de l'últim VENCIMENT (les 13:00 que toquen), s'ha fet cap passada automàtica?"
#   · menú obert a les 13:00      -> el venciment passa a ser el d'avui i toca
#   · ahir el PC estava apagat    -> el venciment d'ahir no es va servir, toca
#   · obres a les 16:00 i el d'avui no s'ha fet -> toca (no s'espera a demà)
# Amb dues regles separades (una per al rellotge i una per a l'arrencada) el
# tercer cas es perdia fins l'endemà.
# L'últim venciment que ja hauria d'estar servit a l'hora $ara, i si toca.
# PURES (la regla és la de tots els modes automàtics: ModeAutomatic.ps1).
# Amb la programacio de 'copiarinformes' (per defecte cada dia a les 13:00; es
# canvia a Configuracio).
function _CopiaAutoVenciment([datetime]$ara) {
    return (Get-ProgramacioVenciment 'copiarinformes' $ara)
}

# $ultimAuto: la marca 'auto_el' de l'estat (text ISO; buida si no s'ha fet mai).
function _CopiaAutoToca([datetime]$ara, $ultimAuto) {
    return (Test-ProgramacioToca 'copiarinformes' $ara $ultimAuto)
}

# L'interruptor A/M del menú.
function _CopiaAutoActiu {
    $est = _CopiaInformesEstat
    return [bool]$est['auto']
}

function _CopiaAutoDesaActiu([bool]$on) {
    return (_CopiaInformesDesaEstat @{ auto = $on })
}

# 'auto' | 'manual' | '' : qui va fer l'última còpia (el menú hi pinta la data
# en verd o en gris).
function _CopiaInformesUltimMode {
    $est = _CopiaInformesEstat
    return [string]$est['mode']
}

# ----------------------------------------------------------------------------
# MODE AUTOMÀTIC: la passada (sense cap finestra)
# ----------------------------------------------------------------------------
# La crida CopiaInformesAuto.ps1, que és qui corre en segon pla. Retorna
# @{ Ok; Copiats; Omesos; Errors; Trobats; Motiu }.
#
# APUNTA 'auto_el' SEMPRE, fins i tot quan no hi ha res a copiar o la
# configuració no hi és: és la marca que diu que el venciment d'avui ja s'ha
# servit. Si només s'apuntés quan copia, el menú tornaria a llançar la passada
# cada minut i cada vegada que hi tornessis.
function Invoke-CopiarInformesAuto {
    $ini = @{ auto_el = (Get-Date).ToString('o') }
    $prep = _CopiaInformesPrepara
    if (-not $prep.Ok) {
        _CopiaInformesDesaEstat $ini | Out-Null
        _CopiaAutoLog ('ATURAT: ' + ([string]$prep.Error -replace "`r?`n", ' '))
        return @{ Ok = $false; Copiats = 0; Omesos = 0; Errors = 0; Trobats = 0; Motiu = [string]$prep.Error }
    }

    $cerca = _CopiaInformesCerca $null
    $tria  = _CopiaInformesTria $cerca.Files $CopiaInformesDir
    $toCopy = @($tria.ToCopy)
    $res = _CopiaInformesCopia $toCopy $CopiaInformesDir $null

    # 'mode' i 'copiat_el' NOMÉS quan ha copiat alguna cosa: si una passada que
    # no troba res reescrivís el mode, la data verda del menú deixaria de dir
    # quan es va copiar per última vegada i qui ho va fer.
    $canvis = $ini
    if ([int]$res.Copied -gt 0) {
        $canvis = @{ auto_el = $ini['auto_el']; copiat_el = (Get-Date).ToString('o'); desti = $CopiaInformesDir; mode = 'auto' }
    }
    _CopiaInformesDesaEstat $canvis | Out-Null

    _CopiaAutoLog ("Passada automatica: trobats=$(@($cerca.Files).Count) copiats=$($res.Copied) " +
                   "omesos=$($tria.Skipped) errors=$($res.Errors) desti=$CopiaInformesDir")
    return @{ Ok = $true; Copiats = [int]$res.Copied; Omesos = [int]$tria.Skipped
              Errors = [int]$res.Errors; Trobats = @($cerca.Files).Count; Motiu = '' }
}

# Registre de diagnòstic del mode automàtic (com el dels recordatoris: si no es
# veu res, l'única manera de saber què ha passat és aquest fitxer).
function _CopiaAutoLog([string]$msg) { Write-AutoLog 'copia-informes-log.txt' $msg }

# Llança la passada automàtica EN SEGON PLA i torna de seguida. El menú no es
# pot quedar congelat mentre es recorre la carpeta d'informes, i tampoc no pot
# fer la còpia dins d'un tick del rellotge: amb els DoEvents de WinForms
# l'usuari podria obrir una eina a mig copiar.
#
# NOMÉS UN A LA VEGADA: si l'anterior encara corre (el menú es torna a obrir a
# cada volta de Main), no se'n llança un altre.
function Start-CopiaInformesAuto {
    return (Start-ProcesAutoUnic 'copia' 'CopiaInformesAuto.ps1')
}

# El menú ho crida en obrir-se i a cada minut: si l'interruptor està en A i el
# venciment de les 13:00 encara no s'ha servit, engega la passada.
function Invoke-CopiaAutoSiToca {
    $est = _CopiaInformesEstat
    if (-not [bool]$est['auto']) { return $false }
    if (-not (_CopiaAutoToca (Get-Date) $est['auto_el'])) { return $false }
    return (Invoke-AutoConfirmat 'copiarinformes' { Start-CopiaInformesAuto })
}

# L'interruptor A/M de la rajola (ModeAutomatic.ps1: el registre) i la seva
# programacio per defecte (Configuracio la pot canviar).
Register-ProgramacioAuto 'copiarinformes' 'Copiar informes'
$Script:ModesAuto['copiarinformes'] = @{
    Titol     = 'Copiar informes'
    Actiu     = { _CopiaAutoActiu }
    DesaActiu = { param($on) _CopiaAutoDesaActiu $on }
    UltimMode = { _CopiaInformesUltimMode }
    SiToca    = { Invoke-CopiaAutoSiToca }
    # Sense carpeta de copia no hi ha res a automatitzar, i deixar-ho ences
    # sense desti seria un automatic que no fa res i no ho diu.
    Requisit  = {
        if (-not [string]::IsNullOrWhiteSpace($CopiaInformesDir)) { return '' }
        return ("Per copiar els informes sols cal dir on s'han de copiar.`n`nVes a Configuraci" + [char]0x00F3 + " (el bot" + [char]0x00F3 + " de la roda, a dalt a la dreta) i indica 'Carpeta on copiar els informes'.")
    }
    # Un bloc i no un text: la programacio es pot canviar amb el programa obert.
    TipA      = { Get-AutoTipText 'es copia sol' 'copiarinformes' }
    TipM      = "Mode MANUAL: nomes es copia quan cliques la rajola. Clica per posar-ho en automatic."
}
