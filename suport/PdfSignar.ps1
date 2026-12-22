#requires -Version 5.1
<#
.SYNOPSIS
  Eina "Convertir informes a PDF (i signar)": passa tots els Word d'una carpeta a
  PDF i, opcionalment, els signa amb AutoFirma (certificat del magatzem de
  Windows).

.DESCRIPTION
  - Converteix cada .doc/.docx d'una carpeta (i subcarpetes) a PDF, al MATEIX
    lloc i amb el mateix nom (informe.docx -> informe.pdf), fent servir Word (COM,
    ExportAsFixedFormat). Salta els que ja tenen un PDF al dia (si no es marca
    "sobreescriure").
  - Si es demana signar, crida AutoFirma per linia de comandes (operacio 'sign',
    format PAdES, magatzem 'windows') per a cada PDF. Un filtre de certificat
    (text del titular, p. ex. el NOM o el NIF) permet que AutoFirma triï el
    certificat sol, sense diàleg. El PDF signat substitueix el sense signar.

  Per què AutoFirma amb el magatzem de Windows? Reutilitza EXACTAMENT el mateix
  certificat que ja fas servir a Windows, és l'eina oficial (la signatura és
  vàlida per a l'administració) i sap fer PAdES correctament. Només cal tenir
  AutoFirma instal·lat (habitual a l'administració).

  Les funcions PURES (rutes, decisió de conversió, arguments d'AutoFirma) son
  testejables en headless; el Word (COM) i AutoFirma només s'executen a Windows.
#>

# ----------------------------------------------------------------------------
# FUNCIONS PURES (testejables)
# ----------------------------------------------------------------------------

# Ruta del PDF corresponent a un document (mateixa carpeta, extensió .pdf).
function _PdfPathForDoc([string]$docPath) {
    return [System.IO.Path]::ChangeExtension($docPath, '.pdf')
}

# Decideix si cal (re)generar el PDF. Funció PURA.
#   $overwrite  -> sempre.
#   PDF no existeix -> sí.
#   El Word és més nou que el PDF -> sí (regenerar).
#   Altrament -> no (ja està al dia).
function _PdfShouldConvert([bool]$pdfExists, [datetime]$docTimeUtc, [datetime]$pdfTimeUtc, [bool]$overwrite) {
    if ($overwrite) { return $true }
    if (-not $pdfExists) { return $true }
    return ($docTimeUtc -gt $pdfTimeUtc)
}

# Valor del filtre de certificat d'AutoFirma a partir d'un text del titular.
# Buit -> '' (sense filtre). Altrament 'subject.contains:TEXT' (AutoFirma triarà
# el certificat el subjecte del qual contingui aquest text, p. ex. el NIF/nom).
function _CertFilterValue([string]$text) {
    $t = ([string]$text).Trim()
    if ([string]::IsNullOrWhiteSpace($t)) { return '' }
    return 'subject.contains:' + $t
}

# El caixeti (PdfCaixeti.ps1) i com es parla amb AutoFirma (PdfAutoFirma.ps1)
# viuen a part des del desembre de 2026; aqui queden l'estat, el dialeg i
# l'execucio.

# Amplada del dialeg de "Convertir informes a PDF". La mana la fila del
# selector de carpeta/document (_AddConfigRow), que acaba a x=536.
$Script:PdfDlgAmple = 550

# ----------------------------------------------------------------------------
# Estat desat (carpeta, opcions de signatura). Sidecar JSON, ignorat per git.
# ----------------------------------------------------------------------------
function _PdfSignarStatePath {
    $dir = if ($LocalActivitatsDir) { $LocalActivitatsDir } else { $env:TEMP }
    return (Join-Path $dir 'pdf-signar-state.json')
}

# Carpeta on el programa DESA els informes que genera, SENSE crear-la.
# Es la mateixa cascada que _ResolveOutputDir (Motor.ps1) pero en mode NOMES
# LECTURA: aqui nomes volem mirar-hi, i obrir el dialeg no ha de crear carpetes.
# Retorna '' si no n'hi ha cap d'accessible (p. ex. sense la unitat de xarxa).
function _CarpetaInformesGenerats {
    try {
        if (-not [string]::IsNullOrWhiteSpace([string]$OutputDir) -and (Test-Path -LiteralPath $OutputDir)) {
            return [string]$OutputDir
        }
    } catch { }
    try {
        $local = Get-LocalSubdir $RepoRoot 'Informes'
        if (Test-Path -LiteralPath $local) { return [string]$local }
    } catch { }
    return ''
}

# L'ULTIM INFORME GENERAT: el .docx (o .doc) mes NOU de la carpeta de sortida.
# Es el valor per defecte del quadre de l'eina "Word a PDF": el cas real es
# sempre el mateix (acabes de generar un informe i el vols passar a PDF i
# signar-lo), i abans tocava anar-hi a buscar cada vegada.
#
# SENSE -Recurse: els informes es desen PLANS a l'arrel de la carpeta.
# Se salten els temporals de Word (~$...) i tot el que no sigui Word.
# $dir buit -> _CarpetaInformesGenerats (el parametre hi es per poder provar-la).
# Retorna '' si no hi ha cap informe o si la carpeta no es accessible.
function _UltimInformeGenerat([string]$dir = '') {
    try {
        $d = if ([string]::IsNullOrWhiteSpace($dir)) { _CarpetaInformesGenerats } else { $dir }
        if ([string]::IsNullOrWhiteSpace($d) -or -not (Test-Path -LiteralPath $d -PathType Container)) { return '' }
        $ultim = Get-ChildItem -LiteralPath $d -File -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -notlike '~$*' -and ($_.Extension -ieq '.docx' -or $_.Extension -ieq '.doc') } |
            Sort-Object LastWriteTime -Descending | Select-Object -First 1
        if ($null -eq $ultim) { return '' }
        return [string]$ultim.FullName
    } catch { return '' }
}

# Registre de diagnòstic de les crides a AutoFirma (argv exacte + codi de sortida
# + sortida del programa). Serveix per saber QUE ha passat quan la signatura
# visible no surt, sense haver d'endevinar.
function _PdfSignarLogPath {
    $dir = if ($LocalActivitatsDir) { $LocalActivitatsDir } else { $env:TEMP }
    return (Join-Path $dir 'pdf-signar-log.txt')
}

# Executa AutoFirma amb la línia d'ordres que construïm nosaltres (amb cometes)
# i en recull el codi de sortida i el que hagi escrit. Retorna @{ExitCode;Output}.
# Fem servir ProcessStartInfo (i no Start-Process) perquè volem controlar
# EXACTAMENT la línia d'ordres: vegeu _ArgvToCommandLine.
function _RunAutoFirma([string]$afExe, $argv) {
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $afExe
    $psi.Arguments = (_ArgvToCommandLine $argv)
    $psi.UseShellExecute = $false
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.CreateNoWindow = $true
    $p = [System.Diagnostics.Process]::Start($psi)
    # Sense ReadToEnd() directe: bloquejava el fil de les finestres mentre
    # l'AutoFirma signava (vegeu Wait-ProcesCapturat, SegonPla.ps1).
    $sortida = Wait-ProcesCapturat $p
    $out = (([string]$sortida.Out) + "`n" + ([string]$sortida.Err)).Trim()
    $codi = [int]$p.ExitCode
    return @{ ExitCode = (_AutoFirmaCodiEfectiu $codi $out); CodiOriginal = $codi; Output = $out }
}

# EL CODI 259 NO ES UN ERROR DE L'AUTOFIRMA (octubre 2026). Es STILL_ACTIVE, el
# "encara corre" del Windows: el llancador de l'AutoFirma (un .exe que obre el
# Java) deixa d'esperar el Java al cap d'uns 30 s i surt amb el codi que el
# Windows li dona d'un proces que encara no ha acabat. El Java segueix, acaba be
# i escriu "La operacion ha terminado correctamente". Va passar amb una MNS amb
# un PDF adjunt (3 pagines, 35 s): el caixeti es va donar per fallat, el PDF
# BO es va llencar i es va tornar a signar SENSE caixeti -la signatura
# invisible que l'usuari va veure-. Per aixo: 259 + que l'AutoFirma digui que
# ha acabat be = 0. Que el fitxer hi sigui i que el caixeti es vegi ho segueix
# comprovant el cridador, com amb qualsevol 0. PURA.
function _AutoFirmaCodiEfectiu([int]$codi, [string]$sortida) {
    if ($codi -eq 259 -and ([string]$sortida) -match '(?i)(terminado|finalizado)\s+correctamente') { return 0 }
    return $codi
}

function _PdfSignarLog([string]$text) {
    try {
        $line = ('[' + (Get-Date).ToString('yyyy-MM-dd HH:mm:ss') + '] ' + $text)
        Add-Content -LiteralPath (_PdfSignarLogPath) -Value $line -Encoding UTF8
    } catch { }
}

function _LoadPdfSignarState {
    $p = _PdfSignarStatePath
    $def = @{ folder = ''; sign = $false; certFilter = ''; autofirma = ''; overwrite = $false; visibleSign = $true; caixeti = (_DefaultCaixeti) }
    $o = Read-JsonFile $p
    if ($null -eq $o) { return $def }
    try {
        foreach ($k in @('folder','certFilter','autofirma','caixeti')) { if ($o.PSObject.Properties[$k]) { $def[$k] = [string]$o.$k } }
        if ($o.PSObject.Properties['sign'])        { $def['sign'] = [bool]$o.sign }
        if ($o.PSObject.Properties['overwrite'])   { $def['overwrite'] = [bool]$o.overwrite }
        if ($o.PSObject.Properties['visibleSign']) { $def['visibleSign'] = [bool]$o.visibleSign }
        if ([string]::IsNullOrWhiteSpace([string]$def['caixeti'])) { $def['caixeti'] = (_DefaultCaixeti) }
    } catch { }
    return $def
}

function _SavePdfSignarState($state) {
    try {
        Write-JsonFile (_PdfSignarStatePath) $state 5
    } catch { }
}

# ----------------------------------------------------------------------------
# Diàleg d'opcions (carpeta + signatura). Retorna @{Folder;Sign;CertText;
# Overwrite;AutoFirma} o $null si es cancel·la.
# ----------------------------------------------------------------------------
function _ShowConvertPdfOptions {
    $st = _LoadPdfSignarState
    # Per defecte, L'ULTIM INFORME GENERAT: es el que gairebe sempre es vol
    # signar. Si no n'hi ha cap (o la carpeta no es accessible), es recupera el
    # comportament d'abans: l'ultima ruta que s'hi va fer servir i, si tampoc,
    # la carpeta d'informes.
    $ultim = _UltimInformeGenerat
    $folder = if (-not [string]::IsNullOrWhiteSpace($ultim)) { [string]$ultim }
              elseif (-not [string]::IsNullOrWhiteSpace($st.folder) -and (Test-Path -LiteralPath $st.folder)) { [string]$st.folder }
              elseif ($InformesDir -and (Test-Path -LiteralPath $InformesDir)) { [string]$InformesDir }
              else { '' }
    $autofirma = _FindAutoFirmaExe $st.autofirma

    # Certificats disponibles al magatzem de Windows (per triar-lo d'una llista,
    # en lloc d'escriure text). Primer element: deixar-ho a AutoFirma.
    $certOpts = New-Object System.Collections.ArrayList
    [void]$certOpts.Add(@{ Display = ('(triar-lo a AutoFirma en signar)'); Filter = ''; Thumb = '' })
    try {
        Get-ChildItem 'Cert:\CurrentUser\My' -ErrorAction SilentlyContinue |
            Where-Object { $_.HasPrivateKey } | Sort-Object NotAfter -Descending | ForEach-Object {
                $cn = _CertCommonName ([string]$_.Subject)
                $exp = ''
                try { $exp = $_.NotAfter.ToString('dd/MM/yyyy') } catch { }
                # Thumb: cal per recuperar el certificat i refer el CMS
                # nosaltres (PdfCms.ps1). El Filter nomes serveix per a AutoFirma.
                [void]$certOpts.Add(@{ Display = ("{0}  (fins {1})" -f $cn, $exp); Filter = (_CertFilterValue $cn); Thumb = [string]$_.Thumbprint })
            }
    } catch { }

    $form = _NewForm
    $form.Text = 'Convertir informes a PDF'
    # AMPLADA 550: la fila de dalt (quadre + 'Carpeta' + 'Document') acaba a
    # x=536 (_AddConfigRow, UiComuns.ps1) i amb 510 el boto 'Document' quedava
    # TALLAT. L'ALCADA es recalcula al final a partir de la ultima fila: aixi,
    # afegir-hi controls no pot tornar a deixar els botons fora de la finestra.
    $form.ClientSize = New-Object System.Drawing.Size($Script:PdfDlgAmple, 476)
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false

    # Carpeta: mateix format que la Configuració (quadre editable + "..." +
    # indicador ✓/⚠ en viu). Helper comú _AddConfigRow (Configuracio.ps1).
    # Es pot triar una CARPETA (tots els Word de dins i subcarpetes) o UN SOL
    # DOCUMENT Word: el segon boto obre el dialeg de fitxers. El quadre ve ple
    # amb l'ultim informe generat, pero es pot canviar (o escriure-hi a ma).
    $row = _AddConfigRow $form 70 ('Carpeta o document (Word) ' + [char]0x2014 + " per defecte, l'ultim informe generat:") $folder 'Documents Word|*.docx;*.doc|Tots els fitxers|*.*'
    $tbF = $row.TextBox
    $y = [int]$row.NextY

    $cbOver = New-Object System.Windows.Forms.CheckBox
    $cbOver.Text = 'Tornar a generar els PDF que ja existeixen'
    $cbOver.Location = New-Object System.Drawing.Point(14, $y)
    $cbOver.AutoSize = $true
    $cbOver.Checked = [bool]$st.overwrite
    [void]$form.Controls.Add($cbOver)
    $y += 30

    $cbSign = New-Object System.Windows.Forms.CheckBox
    $cbSign.Text = 'Signar els PDF amb AutoFirma'
    $cbSign.Location = New-Object System.Drawing.Point(14, $y)
    $cbSign.AutoSize = $true
    $cbSign.Checked = [bool]$st.sign
    [void]$form.Controls.Add($cbSign)
    $y += 26

    # NOMES AUTOFIRMA (setembre 2026, decisio de l'usuari). Hi havia tambe
    # "amb l'Adobe, a ma", de quan la signatura de l'AutoFirma no es validava
    # fora d'aquest ordinador; des que el programa la refa com la de l'Adobe
    # (PdfCms.ps1) no calia, i l'usuari ja no la feia servir.
    $lblC = New-Object System.Windows.Forms.Label
    $lblC.Text = 'Certificat amb què signar:'
    $lblC.Location = New-Object System.Drawing.Point(34, $y)
    $lblC.AutoSize = $true
    [void]$form.Controls.Add($lblC)
    $y += 20

    $cbCert = New-Object System.Windows.Forms.ComboBox
    $cbCert.DropDownStyle = 'DropDownList'
    $cbCert.Location = New-Object System.Drawing.Point(34, $y)
    $cbCert.Size = New-Object System.Drawing.Size(($Script:PdfDlgAmple - 62), 24)
    foreach ($o in $certOpts) { [void]$cbCert.Items.Add([string]$o.Display) }
    $selIdx = 0
    for ($i = 0; $i -lt $certOpts.Count; $i++) { if ([string]$certOpts[$i].Filter -eq [string]$st.certFilter -and [string]$st.certFilter -ne '') { $selIdx = $i } }
    if ($cbCert.Items.Count -gt 0) { $cbCert.SelectedIndex = $selIdx }
    [void]$form.Controls.Add($cbCert)
    $y += 30

    $lblAF = New-Object System.Windows.Forms.Label
    $lblAF.Location = New-Object System.Drawing.Point(34, $y)
    $lblAF.MaximumSize = New-Object System.Drawing.Size(($Script:PdfDlgAmple - 62), 0)
    $lblAF.AutoSize = $true
    $lblAF.Font = New-Object System.Drawing.Font('Segoe UI', 8.5, [System.Drawing.FontStyle]::Regular)
    if ([string]::IsNullOrWhiteSpace($autofirma)) {
        $lblAF.ForeColor = [System.Drawing.Color]::Firebrick
        _PosaIcona $lblAF ([string][char]0x26A0) 'AutoFirma no trobat. Instal·la''l o desmarca la signatura.'
    } else {
        $lblAF.ForeColor = [System.Drawing.Color]::SeaGreen
        _PosaIcona $lblAF ([string][char]0x2713) ('AutoFirma: ' + $autofirma)
    }
    [void]$form.Controls.Add($lblAF)
    $y += 40

    # Signatura VISIBLE (caixetí a dalt a la dreta). El caixetí el dibuixa
    # l'AutoFirma ($Script:CaixetiAspecte = 'defecte'), o sigui que el quadre per
    # escriure'n el text -que la mateixa etiqueta deia que "ara no s'usa"- ja no
    # hi es. El text desat es conserva a l'estat (tornaria a servir amb 'propi').
    $cbVis = New-Object System.Windows.Forms.CheckBox
    $cbVis.Text = 'Signatura visible (caixetí a dalt a la dreta)'
    $cbVis.Location = New-Object System.Drawing.Point(34, $y)
    $cbVis.AutoSize = $true
    $cbVis.Checked = [bool]$st.visibleSign
    [void]$form.Controls.Add($cbVis)
    $y += 26

    $syncSign = {
        $on = $cbSign.Checked
        $lblC.Enabled = $on; $cbCert.Enabled = $on; $lblAF.Enabled = $on
        $cbVis.Enabled = $on
    }.GetNewClosure()
    $cbSign.add_CheckedChanged($syncSign)
    & $syncSign

    # La finestra CREIX segons el contingut (aqui $y ja es sota de l'ultim
    # control). Abans els botons anaven clavats a y=438 i, en afegir-hi els dos
    # radios del mode de signatura, van quedar FORA de la finestra.
    $yBotons = $y + 14
    $form.ClientSize = New-Object System.Drawing.Size($Script:PdfDlgAmple, ($yBotons + 44))

    $peu = _AddPeuBotons $form @(@{ Nom = 'Tanca'; Text = 'Tanca' }) @(
        @{ Nom = 'Go'; Text = ('Comen' + [char]0x00E7 + 'a'); Estil = 'primari' }) $yBotons -Ancorat
    $btnGo = $peu.Go; $btnCancel = $peu.Tanca

    $btnCancel.add_Click({ $form.DialogResult = 'Cancel'; $form.Close() }.GetNewClosure())

    $result = @{ Value = $null }
    $btnGo.add_Click({
        $f = [string]$tbF.Text
        if ([string]::IsNullOrWhiteSpace($f) -or -not (Test-Path -LiteralPath $f)) {
            [System.Windows.Forms.MessageBox]::Show('Tria una carpeta o un document vàlids.', 'Convertir informes a PDF', 'OK', 'Warning') | Out-Null
            return
        }
        if ($cbSign.Checked -and [string]::IsNullOrWhiteSpace($autofirma)) {
            [System.Windows.Forms.MessageBox]::Show("No s'ha trobat AutoFirma. Desmarca la signatura (es faran només els PDF) o instal·la AutoFirma.", 'Convertir informes a PDF', 'OK', 'Warning') | Out-Null
            return
        }
        $certFilter = ''
        $certThumb  = ''
        if ($cbCert.SelectedIndex -ge 0 -and $cbCert.SelectedIndex -lt $certOpts.Count) {
            $certFilter = [string]$certOpts[$cbCert.SelectedIndex].Filter
            $certThumb  = [string]$certOpts[$cbCert.SelectedIndex].Thumb
        }
        # Sense certificat triat, la signatura NO es pot refer (PdfCms.ps1) i el
        # PDF nomes es validara EN AQUEST ordinador -que es exactament el
        # problema que es va patir-. S'avisa ARA, no despres de signar-ho tot.
        if ($cbSign.Checked -and [string]::IsNullOrWhiteSpace($certThumb)) {
            $respCert = [System.Windows.Forms.MessageBox]::Show(
                ("No has triat cap certificat del desplegable." + [Environment]::NewLine + [Environment]::NewLine +
                 "Sense aixo la signatura NO es pot refer com la de l'Adobe i nomes sera valida en AQUEST ordinador." + [Environment]::NewLine + [Environment]::NewLine +
                 'Vols continuar igualment?'),
                'Signatura', 'YesNo', 'Warning')
            if ($respCert -ne 'Yes') { return }
        }
        $caixeti = [string]$st.caixeti
        # En un PC nou el caixeti per defecte no porta cap nom: el del certificat.
        if ($certFilter) { $caixeti = _CaixetiAmbNom $caixeti (_CaixetiNomDelCert ($certFilter -replace '^subject\.contains:', '')) }
        $result.Value = @{
            Folder = $f; Sign = [bool]$cbSign.Checked
            CertFilter = $certFilter; CertThumb = $certThumb
            Overwrite = [bool]$cbOver.Checked; AutoFirma = [string]$autofirma
            VisibleSign = [bool]$cbVis.Checked; Caixeti = $caixeti
        }
        _SavePdfSignarState @{ folder = $f; sign = [bool]$cbSign.Checked; certFilter = $certFilter; autofirma = [string]$autofirma; overwrite = [bool]$cbOver.Checked; visibleSign = [bool]$cbVis.Checked; caixeti = $caixeti }
        $form.DialogResult = 'OK'; $form.Close()
    }.GetNewClosure())

    [void](_AddBrandHeader $form 'Convertir informes a PDF' ('PDF a la mateixa carpeta ' + [char]0x00B7 + ' signatura opcional'))
    [void]$form.ShowDialog()
    $v = $result.Value
    $form.Dispose()
    return $v
}

# ----------------------------------------------------------------------------
# Execució: converteix (i signa) amb barra de progrés i cancel·lació.
# ----------------------------------------------------------------------------
# ELS ADJUNTS D'UN INFORME DE LLICENCIA: els PDF dels organismes que posen les
# condicions, que van DARRERE de l'informe (vegeu Copy-LlicAdjunts,
# Llicencia.ps1). Quins son ho diu l'historial de la base de llicencies, pel
# nom del .docx. Retorna @{ Fet; Adjunts; Error; Info }:
#   Fet = $false i Error buit -> aquest informe no en porta (el cas normal);
#   Error ple                 -> NO s'ha ajuntat, i no s'ha de signar: un
#                                informe que anuncia uns adjunts que no hi son
#                                no pot sortir signat com si fos complet.
# $db es pot passar ja carregada (les proves); si no, es llegeix.
function _PdfAdjuntaLlicencia([string]$docPath, [string]$pdf, $db = $null) {
    $res = @{ Fet = $false; Adjunts = @(); Error = ''; Info = $null }
    # Si la base no es pot llegir no se sap si en porta: es diu, i no se signa.
    if ($null -eq $db) { try { $db = Load-LlicenciaDb } catch { $res.Error = $_.Exception.Message; return $res } }
    $adj = @(Get-LlicenciaAdjuntsDeInforme $db $docPath)
    if ($adj.Count -eq 0) { return $res }
    $res.Adjunts = $adj
    $falten = @($adj | Where-Object { -not (Test-Path -LiteralPath $_ -PathType Leaf) })
    if ($falten.Count -gt 0) {
        $res.Error = ('falten adjunts: ' + ((@($falten) | ForEach-Object { Split-Path -Leaf $_ }) -join ', '))
        return $res
    }
    # A un fitxer temporal i despres al seu lloc: si peta a mitges, el PDF de
    # l'informe es queda com estava.
    $tmp = $pdf + '.ajuntant.pdf'
    try {
        $res.Info = Join-PdfAmbAdjunts $pdf $adj $tmp
        Move-Item -LiteralPath $tmp -Destination $pdf -Force
        $res.Fet = $true
    } catch {
        $res.Error = $_.Exception.Message
        try { if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force } } catch { }
    }
    return $res
}

function _RunConvertPdf($opts) {
    # Defensa: si $opts arribés embolcallat en un array, agafem l'element real.
    if ($opts -is [System.Array]) { $opts = @($opts)[-1] }
    $folderPath = [string]$opts.Folder
    $afExe      = [string]$opts.AutoFirma
    # Pot ser UN SOL DOCUMENT o una CARPETA (llavors, tots els Word de dins i de
    # les subcarpetes, saltant els temporals ~$).
    $esFitxer = $false
    try { $esFitxer = Test-Path -LiteralPath $folderPath -PathType Leaf } catch { }
    $files = New-Object System.Collections.ArrayList
    if ($esFitxer) {
        $fi = Get-Item -LiteralPath $folderPath -ErrorAction SilentlyContinue
        if ($null -ne $fi -and ($fi.Extension -ieq '.docx' -or $fi.Extension -ieq '.doc')) { [void]$files.Add($fi) }
    } else {
        Get-ChildItem -LiteralPath $folderPath -Recurse -File -ErrorAction SilentlyContinue | ForEach-Object {
            if ($_.Name -notlike '~$*' -and ($_.Extension -ieq '.docx' -or $_.Extension -ieq '.doc')) {
                [void]$files.Add($_)
            }
        }
    }
    if ($files.Count -eq 0) {
        $qui = if ($esFitxer) { "El fitxer triat no es un Word (.doc/.docx)." } else { "No s'ha trobat cap Word (.doc/.docx) a la carpeta." }
        [System.Windows.Forms.MessageBox]::Show($qui, 'Convertir informes a PDF', 'OK', 'Information') | Out-Null
        return
    }

    $rc = [System.Windows.Forms.MessageBox]::Show(
        ("S'han trobat {0} documents Word.`n`nEs generaran els PDF a la mateixa carpeta{1}.`n`nVols continuar?" -f $files.Count, $(if ($opts.Sign) { ' i es signaran amb AutoFirma' } else { '' })),
        'Convertir informes a PDF', 'YesNo', 'Question')
    if ($rc -ne [System.Windows.Forms.DialogResult]::Yes) { return }

    # ---- Finestra de progrés amb cancel·lació ----
    $cancel = @{ Flag = $false; Running = $true }
    $form = _NewForm
    $form.Text = 'Convertir informes a PDF'
    $form.Size = New-Object System.Drawing.Size(580, 200)
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = New-Object System.Drawing.Point(20, 18)
    $lbl.Size = New-Object System.Drawing.Size(530, 60)
    $lbl.Text = 'Preparant...'
    $form.Controls.Add($lbl)
    $bar = New-Object System.Windows.Forms.ProgressBar
    $bar.Location = New-Object System.Drawing.Point(20, 92)
    $bar.Size = New-Object System.Drawing.Size(530, 22)
    $bar.Style = 'Continuous'; $bar.Minimum = 0; $bar.Maximum = [Math]::Max(1, $files.Count); $bar.Value = 0
    $form.Controls.Add($bar)
    $btnCancel = (_AddPeuBotons $form @(@{ Nom = 'Cancel'; Text = ('Cancel' + [char]0x00B7 + 'lar') }) @() 122).Cancel
    $btnCancel.add_Click({ $cancel.Flag = $true }.GetNewClosure())
    # Nomes la X val com a "cancel·lar": cancel·lar TOTS els motius de
    # tancament impedia sortir del programa i apagar el Windows mentre la tanda
    # corria (vegeu Show-ProgresCancel, UiComuns.ps1).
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

    $filter = [string]$opts.CertFilter
    # Caixetí de signatura visible (buit = signatura invisible, com abans).
    $caixeti = if ([bool]$opts.VisibleSign) { [string]$opts.Caixeti } else { '' }
    $converted = 0; $skipped = 0; $signed = 0; $errors = 0; $done = 0
    # Informes de llicencia amb els PDF dels organismes ajuntats al darrere.
    $ambAdjunts = 0
    # El certificat amb que refarem el CMS (PdfCms.ps1). Si no se n'ha triat cap
    # del desplegable no es pot refer: AutoFirma el triaria ell i aqui no sabem
    # quin es. En aquest cas es deixa la signatura tal com la fa l'AutoFirma.
    $certRefer = $null
    $refets = 0
    $thumb = [string]$opts.CertThumb
    if (-not [string]::IsNullOrWhiteSpace($thumb)) {
        try { $certRefer = Get-Item -LiteralPath ("Cert:\CurrentUser\My\" + $thumb) -ErrorAction Stop } catch { $certRefer = $null }
        if ($null -eq $certRefer) { _PdfSignarLog ("AVIS: no trobo el certificat " + $thumb + " al magatzem; no podre refer el CMS.") }
        else { _PdfSignarLog ("Refare cada signatura amb el certificat: " + $certRefer.Subject) }
    } elseif ([bool]$opts.Sign) {
        _PdfSignarLog "AVIS: cap certificat triat al desplegable; la signatura es quedara la que faci l'AutoFirma (nomes es valida a aquest PC)."
    }

    # Quants s'han hagut de signar SENSE caixeti perque el visible ha fallat.
    $senseCaixeti = 0
    $errDetalls = New-Object System.Collections.ArrayList
    $word = $null
    try {
        $word = New-WordApp
        if ($null -eq $word) { return }   # New-WordApp ja avisa

        foreach ($f in $files) {
            if ($cancel.Flag) { break }
            $done++
            $bar.Value = [Math]::Min($bar.Maximum, $done)
            $lbl.Text = ("Processant {0} de {1}...`n{2}" -f $done, $files.Count, $f.Name)
            [System.Windows.Forms.Application]::DoEvents()

            $pdf = _PdfPathForDoc $f.FullName
            $pdfExists = Test-Path -LiteralPath $pdf
            $pdfTime = if ($pdfExists) { (Get-Item -LiteralPath $pdf).LastWriteTimeUtc } else { [datetime]::MinValue }

            # 1. Conversió a PDF (si cal).
            if (_PdfShouldConvert $pdfExists $f.LastWriteTimeUtc $pdfTime ([bool]$opts.Overwrite)) {
                try {
                    $doc = $word.Documents.Open($f.FullName, $false, $true)   # ReadOnly
                    try {
                        $doc.ExportAsFixedFormat($pdf, 17)   # 17 = wdExportFormatPDF
                    } finally {
                        $doc.Close($false)
                    }
                    $converted++
                    $pdfExists = $true
                } catch {
                    $errors++
                    [void]$errDetalls.Add(("PDF: {0} -> {1}" -f $f.Name, $_.Exception.Message))
                    continue
                }
                # 1b. Els ADJUNTS (nomes informes de llicencia amb condicions),
                # ABANS de signar: la firma ha de cobrir el document sencer. Si
                # no es poden ajuntar, aquest PDF NO es signa.
                $lbl.Text = ("Ajuntant els informes adjunts {0} de {1}...`n{2}" -f $done, $files.Count, $f.Name)
                [System.Windows.Forms.Application]::DoEvents()
                $aj = _PdfAdjuntaLlicencia $f.FullName $pdf
                if ($aj.Error) {
                    $errors++
                    [void]$errDetalls.Add(("Adjunts: {0} -> {1} (NO s'ha signat)" -f $f.Name, $aj.Error))
                    _PdfSignarLog ("ADJUNTS NO AJUNTATS " + $f.Name + " -> " + $aj.Error)
                    # El PDF sense els adjunts NO s'ha de quedar: la passada
                    # seguent el veia "al dia", se saltava la unio i el signava
                    # sense avisar (auditoria, desembre 2026).
                    try { Remove-Item -LiteralPath $pdf -Force -ErrorAction Stop } catch {
                        [void]$errDetalls.Add(("Adjunts: esborra a ma {0}, que es incomplet" -f (Split-Path -Leaf $pdf)))
                        _PdfSignarLog ("AVIS: no s'ha pogut esborrar el PDF incomplet " + $pdf + " -> " + $_.Exception.Message)
                    }
                    continue
                }
                if ($aj.Fet) {
                    $ambAdjunts++
                    _PdfSignarLog ("ADJUNTS " + $f.Name + ": " + @($aj.Adjunts).Count + " PDF, " + $aj.Info.Pagines +
                                   " pagines, " + $aj.Info.Aplanades + " signatures aplanades")
                }
            } else {
                $skipped++
            }

            # 2. Signatura amb AutoFirma (si es demana i el PDF existeix).
            if ($opts.Sign -and $pdfExists) {
                if ($cancel.Flag) { break }
                $lbl.Text = ("Signant {0} de {1}...`n{2}" -f $done, $files.Count, $f.Name)
                [System.Windows.Forms.Application]::DoEvents()
                $tmpSigned = $pdf + '.signat.pdf'
                try { if (Test-Path -LiteralPath $tmpSigned) { Remove-Item -LiteralPath $tmpSigned -Force } } catch { }
                try {
                    # Intents en ordre de preferència. Si el caixetí multilínia
                    # falla, provem el d'UNA LÍNIA (així sabem si el problema son
                    # els salts de línia) i, si tampoc, SENSE caixetí: val més un
                    # PDF signat sense caixetí que cap PDF signat.
                    $intents = New-Object System.Collections.ArrayList
                    if ($caixeti) {
                        [void]$intents.AddRange(@(_CaixetiCascada $caixeti))
                    }
                    [void]$intents.Add(@{ Nom = 'sense caixeti'; Text = ''; Mode = 'text' })

                    $res = $null; $argv = @(); $usat = ''
                    foreach ($intent in $intents) {
                        try { if (Test-Path -LiteralPath $tmpSigned) { Remove-Item -LiteralPath $tmpSigned -Force } } catch { }
                        $usat = [string]$intent.Nom
                        # IMPORTANT: el try/catch va DINS del bucle. Si una
                        # excepcio d'un intent sortia fora, s'enduia TOTS els
                        # intents i el fitxer es quedava sense signar (va passar
                        # amb la imatge: "El nombre del archivo o la extension es
                        # demasiado largo").
                        try {
                            $argv = @(_BuildAutoFirmaSignArgv $pdf $tmpSigned $filter '' ([string]$intent.Text) ([string]$intent.Mode))
                            # Windows no admet linies d'ordres de mes de 32767
                            # caracters. Si l'intent no hi cabria, ni el provem.
                            $llarg = (_ArgvToCommandLine $argv).Length
                            if ($llarg -gt $Script:MaxCommandLine) {
                                _PdfSignarLog ("AVIS: l'intent '" + $usat + "' no hi cap a la linia d'ordres (" + $llarg + " car.); el salto.")
                                $res = @{ ExitCode = -1; Output = 'ordre massa llarga' }
                                continue
                            }
                            $res = _RunAutoFirma $afExe $argv
                            if ($null -ne $res.CodiOriginal -and [int]$res.CodiOriginal -ne [int]$res.ExitCode) {
                                _PdfSignarLog ("AVIS: l'AutoFirma ha sortit amb codi " + $res.CodiOriginal + " (el llancador no ha esperat el Java) pero diu que ha acabat be: es dona per bo si el PDF hi es (" + $usat + ", " + $f.Name + ")")
                            }
                        } catch {
                            $res = @{ ExitCode = -1; Output = $_.Exception.Message }
                        }
                        if ($res.ExitCode -eq 0 -and (Test-Path -LiteralPath $tmpSigned)) {
                            # Codi 0 NO vol dir caixeti visible: si els
                            # extraParams no li arriben be, AutoFirma signa
                            # igualment pero amb /BBox[0 0 0 0] (invisible).
                            $volCaixeti = -not [string]::IsNullOrWhiteSpace([string]$intent.Text)
                            $lenOrig = 0
                            try { $lenOrig = (Get-Item -LiteralPath $pdf).Length } catch { }
                            if ($volCaixeti -and (_PdfCaixetiEsInvisible $tmpSigned $lenOrig)) {
                                _PdfSignarLog ("AVIS: l'intent '" + $usat + "' ha signat pero el caixeti ha quedat INVISIBLE (/BBox[0 0 0 0]) a " + $f.Name)
                                _PdfSignarLog ("   ordre: " + (_AutoFirmaArgvToText $argv))
                                continue
                            }
                            break
                        }
                        _PdfSignarLog ("AVIS: ha fallat l'intent '" + $usat + "' (codi " + $res.ExitCode + ") a " + $f.Name)
                        _PdfSignarLog ("   ordre: " + (_AutoFirmaArgvToText $argv))
                        if ($res.Output) { _PdfSignarLog ("   sortida: " + $res.Output) }
                        # Quina variant d'imatge s'ha fet servir (o per que cap):
                        # sense aixo, quan el caixeti sortia en text calia
                        # endevinar si era la mida o el format.
                        if ([string]$intent.Mode -eq 'imatge' -and -not [string]::IsNullOrWhiteSpace($Script:CaixetiUltimIntent)) {
                            _PdfSignarLog ("   imatge: " + $Script:CaixetiUltimIntent)
                        }
                    }
                    if ($usat -eq 'sense caixeti' -and $res.ExitCode -eq 0) {
                        $senseCaixeti++
                        # Signat, pero SENSE la signatura visible que s'havia
                        # demanat: compta com a error (el resum es curt i
                        # nomes diu generats, signats i errors). Abans nomes
                        # ho deia el registre i l'usuari no ho va saber fins
                        # que va obrir el PDF (octubre 2026).
                        if ($caixeti) {
                            $errors++
                            [void]$errDetalls.Add(("Signatura: {0} -> signat SENSE la signatura visible (l'AutoFirma no l'ha posada; el detall, al registre)" -f $f.Name))
                        }
                    }
                    if ($res.ExitCode -eq 0 -and (Test-Path -LiteralPath $tmpSigned)) {
                        Move-Item -LiteralPath $tmpSigned -Destination $pdf -Force
                        $signed++
                        # LA SIGNATURA ES REFA AQUI (PdfCms.ps1). L'AutoFirma ha
                        # muntat el PDF -que aixo ho fa be- pero el CMS que hi
                        # posa nomes es valida a l'ordinador que signa. Se li
                        # reemplaca pel nostre, amb la mateixa estructura que fa
                        # l'Adobe. No es toca ni un byte del document: el
                        # /ByteRange no canvia i el forat del /Contents ja hi es.
                        # Si falla, es queda la de l'AutoFirma i s'apunta al
                        # registre: val mes una signatura que es validi nomes
                        # aqui que cap signatura.
                        if ($null -ne $certRefer) {
                            $rp = Repack-PdfFirmaComAdobe $pdf $certRefer
                            if ($rp.Ok) {
                                $refets++
                                _PdfSignarLog ("REFETA I COMPROVADA  " + $f.Name + "  ::  " + $rp.Motiu)
                            } else {
                                _PdfSignarLog ("AVIS: no s'ha pogut refer el CMS de " + $f.Name + " -> " + $rp.Motiu)
                            }
                        }
                        # Nomes la primera: serveix per comprovar l'ordre exacta.
                        if ($signed -eq 1) {
                            _PdfSignarLog ("OK (" + $usat + ")  " + $f.Name + "  ::  " + (_AutoFirmaArgvToText $argv))
                            if ($usat -like 'caixeti (imatge)*' -and -not [string]::IsNullOrWhiteSpace($Script:CaixetiUltimIntent)) {
                                _PdfSignarLog ("   imatge: " + $Script:CaixetiUltimIntent)
                            }
                        }
                    } else {
                        $errors++
                        [void]$errDetalls.Add(("Signatura: {0} (codi {1})" -f $f.Name, $res.ExitCode))
                        _PdfSignarLog ("ERROR codi " + $res.ExitCode + "  " + $f.Name + "  ::  " + (_AutoFirmaArgvToText $argv))
                        if ($res.Output) { _PdfSignarLog ("   sortida: " + $res.Output) }
                        try { if (Test-Path -LiteralPath $tmpSigned) { Remove-Item -LiteralPath $tmpSigned -Force } } catch { }
                    }
                } catch {
                    $errors++
                    [void]$errDetalls.Add(("Signatura: {0} -> {1}" -f $f.Name, $_.Exception.Message))
                    _PdfSignarLog ("EXCEPCIO " + $f.Name + " -> " + $_.Exception.Message)
                }
            }
        }
    } finally {
        if ($null -ne $word) { Close-WordApp $word; $word = $null }
        $cancel.Running = $false
        $form.Close(); $form.Dispose()
    }

    # ---- Resum ----
    # CURT (setembre 2026, decisio de l'usuari): quants PDF i quants signats, i
    # els errors. Els detalls de la signatura (refeta i comprovada, sense
    # caixeti, nomes valida en aquest PC...) eren d'una epoca en que no anava
    # be; segueixen al registre, _PdfSignarLogPath, per si mai cal mirar-ho.
    $msg = New-Object System.Text.StringBuilder
    if ($cancel.Flag) { [void]$msg.AppendLine('Cancel·lat.') ; [void]$msg.AppendLine('') }
    [void]$msg.AppendLine(("PDF generats: {0}" -f $converted))
    if ($opts.Sign) { [void]$msg.AppendLine(("PDF signats: {0}" -f $signed)) }
    if ($errors -gt 0) {
        [void]$msg.AppendLine(("Errors: {0}" -f $errors))
        [void]$msg.AppendLine('')
        $mostra = @($errDetalls) | Select-Object -First 8
        foreach ($e in $mostra) { [void]$msg.AppendLine('  - ' + $e) }
        if ($errDetalls.Count -gt 8) { [void]$msg.AppendLine(('  ... i {0} més.' -f ($errDetalls.Count - 8))) }
    }
    $icon = if ($errors -gt 0) { 'Warning' } else { 'Information' }
    [System.Windows.Forms.MessageBox]::Show($msg.ToString(), 'Convertir informes a PDF', 'OK', $icon) | Out-Null
}

# Punt d'entrada de l'eina (des del menú principal).
function Invoke-ConvertirPdf {
    $opts = _ShowConvertPdfOptions
    if ($null -eq $opts) { return }
    _RunConvertPdf $opts
}
