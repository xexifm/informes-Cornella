#requires -Version 5.1
<#
.SYNOPSIS
  Pantalla "Configuracio": rutes d'aquest PC + actualitzar el programa.

.DESCRIPTION
  Finestra WinForms (boto "Configuracio" del menu principal) on l'usuari pot
  veure i sobreescriure, NOMES per a aquest ordinador, les carpetes que el
  programa fa servir (informes, Excel d'activitats, sortida d'informes,
  sortida de rutes, Drive d'escriptori). Els canvis es desen amb
  Save-AppSettings (Settings.ps1) a %LOCALAPPDATA%\InformesCornella\settings.json
  -- mai a suport/config.ps1 (que es comparteix via git). Aixo permet fer
  servir el mateix clone a diversos ordinadors (p.ex. feina i casa) sense que
  la configuracio d'un trepitgi la de l'altre.

  Tambe inclou una seccio "Manteniment" amb un boto per llancar Actualitzar.bat
  (mateixa logica que el .bat de sempre, nomes que es pot obrir des de dins del
  programa; segueix funcionant igual fent-hi doble clic per fora).

  Nomes defineix funcions (cap execucio en carregar-se): segur en mode headless.
#>

# ($Script:ConfigUiAccent, el granat d'aquesta pantalla, era el CINQUE literal
# de la paleta i no el llegia ningu. Fora: si algun dia cal, es $Script:BrandMaroon.)

# _AddConfigRow (fila per triar una carpeta) viu ara a UiComuns.ps1: el fa
# servir tambe PdfSignar.ps1, i un modul no ha de dependre d'aquesta pantalla
# per dibuixar un selector de carpeta.

# ACTUALITZAR EL PROGRAMA: llanca Actualitzar.bat i tanca el programa. Un sol
# lloc per als dos botons que ho fan -el de Configuracio i el de la banda del
# menu principal (octubre 2026: l'usuari el fa servir molt i era dos clics
# endins)-, perque el missatge i la manera de tancar no es puguin separar.
# ON VA CADA GRUP de la finestra de Configuracio. PURA (es prova a Linux).
# Esquerra: les carpetes (fins a FiCarp). Dreta, de dalt a baix: el boto del
# correu electronic (l'usuari, octubre 2026: "tot el bloc que hi ha sobre
# Automatismes, que es converteixi en un boto Configuracio correu
# electronic"), els automatismes (una fila per cada un; s'estira perque les
# dues columnes acabin a la mateixa alcada) i el manteniment. Torna els
# rectangles i la mida.
function _ConfigGeometria([int]$nAuto) {
    $xEsq = 14; $xDre = 542; $amplCol = 514; $yTop = 66
    $fiCarp = 588
    $hCorreu = 44; $hInf = 106; $hMant = 96; $sep = 8
    # Una fila de capcaleres (Cada, Dia, Hora, Avis), la dels minuts de l'avis i
    # la nota de baix, de tres linies.
    $altAuto = 134 + 30 * $nAuto
    # "Informes programa" (octubre 2026), entre el correu i els automatismes.
    $yInf = $yTop + $hCorreu + $sep
    $yAuto = $yInf + $hInf + $sep
    $hAuto = [math]::Max(($altAuto - 8), ($fiCarp - $yAuto - $sep - $hMant))
    $yMant = $yAuto + $hAuto + $sep
    $fi = [math]::Max($fiCarp, ($yMant + $hMant))
    return @{
        XEsq = $xEsq; XDre = $xDre; AmplCol = $amplCol; YTop = $yTop; FiCarp = $fiCarp
        Correu = @{ X = $xDre; Y = $yTop; W = $amplCol; H = $hCorreu }
        Informes = @{ X = $xDre; Y = $yInf; W = $amplCol; H = $hInf }
        Auto   = @{ X = $xDre; Y = $yAuto; W = $amplCol; H = $hAuto }
        Mant   = @{ X = $xDre; Y = $yMant; W = $amplCol; H = $hMant }
        Ample  = ($xDre + $amplCol + 14); Alt = ($fi + 12 + 52)
    }
}

# L'ORDRE DELS AUTOMATISMES a Configuracio: el mateix que les eines de la
# finestra del correu (l'usuari, octubre 2026: "posa els Automatismes en el
# mateix ordre que Correus de cada eina"), i despres els que no envien cap
# correu, en l'ordre del registre. $autos: les claus de
# $Script:ProgramacionsAuto; $correus: les de $Script:CorreuEines. PURA.
function _ConfigOrdreAutomatismes($autos, $correus) {
    $deCorreu = @{ 'rec-requeriments' = 'recordatoris'; 'rec-precintes' = 'recordatoris'; 'controls' = 'controlsperiodics'; 'seguiment' = 'seguimentgia'; 'excelerrors' = 'excelerrors'; 'salut' = 'salut' }
    $tots = @(@($autos) | ForEach-Object { [string]$_ })
    $out = New-Object System.Collections.ArrayList
    foreach ($c in @($correus)) {
        $a = [string]$deCorreu[[string]$c]
        if ($a -and $tots -contains $a -and -not $out.Contains($a)) { [void]$out.Add($a) }
    }
    foreach ($a in $tots) { if (-not $out.Contains($a)) { [void]$out.Add($a) } }
    return $out.ToArray()
}

# -SenseConfirmar: l'avis d'en obrir el menu (ComprovaActualitzacio.ps1) ja ha
# preguntat; no es torna a preguntar.
function Invoke-ActualitzarPrograma([switch]$SenseConfirmar) {
    $batPath = Join-Path $RepoRoot 'Actualitzar.bat'
    if (-not (Test-Path -LiteralPath $batPath)) {
        [System.Windows.Forms.MessageBox]::Show("No s'ha trobat Actualitzar.bat a:`n$batPath", 'Actualitzar el programa', 'OK', 'Error') | Out-Null
        return
    }
    if (-not $SenseConfirmar) {
        $rr = [System.Windows.Forms.MessageBox]::Show(
            "S'obrira una finestra per actualitzar el programa des de GitHub. El programa es tancara mentre s'actualitza i, en acabar (quan premis una tecla), es tornara a obrir ja actualitzat.`n`nVols continuar?",
            'Actualitzar el programa', 'YesNo', 'Question')
        if ($rr -ne [System.Windows.Forms.DialogResult]::Yes) { return }
    }
    try {
        Start-Process -FilePath $batPath -WorkingDirectory $RepoRoot
    } catch {
        [System.Windows.Forms.MessageBox]::Show("No s'ha pogut obrir Actualitzar.bat:`n$($_.Exception.Message)", 'Actualitzar el programa', 'OK', 'Error') | Out-Null
        return
    }
    # Tanquem el programa DES DE DINS del gestor de clic. Fer servir 'exit'
    # aqui llenca una excepcio de PowerShell que la bomba de missatges de
    # WinForms mostra com a "Excepcio no controlada en un component"; en
    # canvi [Environment]::Exit acaba el proces directament, sense l'error.
    # Exit-ProgramaResident (Safata.ps1) ho fa aixi i, abans, treu la icona de
    # la safata.
    Exit-ProgramaResident
}
function Invoke-ConfiguracioScreen {
    # Llegim els overrides ACTUALS d'aquest PC (poden haver canviat des de
    # l'arrencada si l'usuari torna a obrir aquesta pantalla) i en derivem el
    # valor EFECTIU de cada camp per preomplir els textbox.
    $current = Load-AppSettings
    $effInformesDir    = _ResolveEffectiveValue $current.InformesDir    $Script:DefaultInformesDir
    $effActivitatsDir  = _ResolveEffectiveValue $current.ActivitatsDir  $Script:DefaultActivitatsDir
    $effOutputDir      = _ResolveEffectiveValue $current.OutputDir      $Script:DefaultOutputDir
    $effRutesOutputDir = _ResolveEffectiveValue $current.RutesOutputDir $Script:DefaultRutesOutputDir
    $effDriveBaseDir   = _ResolveEffectiveValue $current.DriveBaseDir   $Script:DefaultDriveBaseDir
    $effCopiaInformesDir = _ResolveEffectiveValue $current.CopiaInformesDir $Script:DefaultCopiaInformesDir

    $form = _NewForm
    $form.Text = 'Configuracio'
    # EN HORITZONTAL, com el menu principal (octubre 2026): dues columnes. A
    # l'esquerra les carpetes; a la dreta, de dalt a baix, els correus, els
    # automatismes i el manteniment (l'usuari: "que tot el relacionat amb
    # correu electronic estigui a la part dreta", sobre els automatismes). On
    # va cada grup ho decideix _ConfigGeometria (pura, amb prova).
    $geo = _ConfigGeometria @($Script:ProgramacionsAuto.Keys).Count
    $xEsq = $geo.XEsq; $xDre = $geo.XDre; $amplCol = $geo.AmplCol; $yTop = $geo.YTop
    $fiCarp = $geo.FiCarp
    $altGrpAuto = $geo.Auto.H
    $form.ClientSize = New-Object System.Drawing.Size($geo.Ample, $geo.Alt)
    $form.MinimumSize = New-Object System.Drawing.Size(640, 480)
    $form.StartPosition = 'CenterScreen'

    # ---- Carpetes principals -------------------------------------------
    $y = 12
    $grpPrincipals = New-Object System.Windows.Forms.GroupBox
    $grpPrincipals.Text = 'Carpetes principals'
    $grpPrincipals.Location = New-Object System.Drawing.Point($xEsq, $yTop)
    $grpPrincipals.Size = New-Object System.Drawing.Size($amplCol, 172)
    $grpPrincipals.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left

    $r = _AddConfigRow $grpPrincipals 24 "Carpeta on hi ha els informes ja generats" $effInformesDir
    $tbInformes = $r.TextBox
    $r = _AddConfigRow $grpPrincipals $r.NextY "Carpeta de l'Excel d'activitats" $effActivitatsDir
    $tbActivitats = $r.TextBox

    # ---- Carpetes addicionals ------------------------------------------
    $grpAddicionals = New-Object System.Windows.Forms.GroupBox
    $grpAddicionals.Text = 'Carpetes addicionals'
    $grpAddicionals.Location = New-Object System.Drawing.Point($xEsq, ($yTop + 180))
    $grpAddicionals.Size = New-Object System.Drawing.Size($amplCol, ($fiCarp - $yTop - 180))
    $grpAddicionals.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left

    $r = _AddConfigRow $grpAddicionals 24 "Carpeta on desar els informes que generis" $effOutputDir
    $tbOutput = $r.TextBox
    $r = _AddConfigRow $grpAddicionals $r.NextY "Carpeta on desar els mapes de ruta" $effRutesOutputDir
    $tbRutes = $r.TextBox
    $r = _AddConfigRow $grpAddicionals $r.NextY "Carpeta del Drive d'escriptori (per al mobil)" $effDriveBaseDir
    $tbDrive = $r.TextBox
    $r = _AddConfigRow $grpAddicionals $r.NextY "Carpeta on copiar els informes (copia de seguretat)" $effCopiaInformesDir
    $tbCopia = $r.TextBox

    # ---- El correu electronic (octubre 2026) ---------------------------
    # Abans aqui hi havia tot un grup (Correus de cada eina, el remitent i el
    # correu del mobil). L'usuari: "tot el bloc que hi ha sobre Automatismes,
    # que es converteixi en un boto Configuracio correu electronic": ara tot
    # (el remitent i l'app del mobil inclosos) es a aquella finestra
    # (CorreuEinesPantalla.ps1). "Publicar ara" es Actualitzar, que viu aqui.
    $btnCorreus = New-Object System.Windows.Forms.Button
    $btnCorreus.Location = New-Object System.Drawing.Point($geo.Correu.X, ($geo.Correu.Y + 4))
    $btnCorreus.Size = New-Object System.Drawing.Size(260, 34)
    _StyleSecondaryButton $btnCorreus
    _PosaIcona $btnCorreus ([string][char]0x2709) ('Configuraci' + [char]0x00F3 + ' correu electr' + [char]0x00F2 + 'nic')
    $btnCorreus.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left
    $btnCorreus.add_Click({ Show-CorreuEinesConfig { Start-Publicacio 'cataleg' } })
    $lblCorreuNota = New-Object System.Windows.Forms.Label
    $lblCorreuNota.Text = ("Des d'on surten, per on, a qui van, la CCO, el text i la prova de cada correu (tamb" + [char]0x00E9 + " l'app del m" + [char]0x00F2 + "bil).")
    $lblCorreuNota.Location = New-Object System.Drawing.Point(($geo.Correu.X + 270), $geo.Correu.Y)
    $lblCorreuNota.Size = New-Object System.Drawing.Size(($geo.Correu.W - 270), 42)
    $lblCorreuNota.ForeColor = [System.Drawing.Color]::FromArgb(90, 90, 90)
    $lblCorreuNota.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left

    # ---- Informes programa (octubre 2026) ------------------------------
    # L'usuari: "ara mateix no estic enviant correus [...] vull que es pugui
    # marcar o no si vull que aparegui la finestra d'enviar correu al fer un
    # informe. Ara mateix no vull que estigui l'opcio activa perque sempre
    # cancelo". Sense la clau als settings, no surt (_OferirCorreuInforme).
    $grpInf = New-Object System.Windows.Forms.GroupBox
    $grpInf.Text = 'Informes programa'
    $grpInf.Location = New-Object System.Drawing.Point($geo.Informes.X, $geo.Informes.Y)
    $grpInf.Size = New-Object System.Drawing.Size($geo.Informes.W, $geo.Informes.H)
    $grpInf.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left
    $chkCorreuInf = New-Object System.Windows.Forms.CheckBox
    $chkCorreuInf.Text = "En acabar un informe, obrir la finestra d'enviar-lo per correu"
    $chkCorreuInf.Location = New-Object System.Drawing.Point(12, 22); $chkCorreuInf.Size = New-Object System.Drawing.Size(($geo.Informes.W - 24), 24)
    $chkCorreuInf.Checked = (_OferirCorreuInforme $current)
    [void]$grpInf.Controls.Add($chkCorreuInf)
    # Obrir el programa en iniciar el Windows (desembre 2026): la drecera a la
    # carpeta d'inici (AccesDirecte.ps1). L'estat es el fitxer, no els settings.
    # I com (desembre 2026): "que es pugui triar si s'inicia amb Windows en segon
    # terme o no" -> -SegonPla a la drecera (nomes la icona de la safata).
    $chkIniciWin = New-Object System.Windows.Forms.CheckBox
    $chkIniciWin.Text = 'Obrir el programa en iniciar el Windows'
    $chkIniciWin.Location = New-Object System.Drawing.Point(12, 48); $chkIniciWin.Size = New-Object System.Drawing.Size(($geo.Informes.W - 24), 24)
    $chkIniciSegonPla = New-Object System.Windows.Forms.CheckBox
    $chkIniciSegonPla.Text = ("...en segon pla: nom" + [char]0x00E9 + "s la icona al costat del rellotge, sense obrir el men" + [char]0x00FA)
    $chkIniciSegonPla.Location = New-Object System.Drawing.Point(32, 74); $chkIniciSegonPla.Size = New-Object System.Drawing.Size(($geo.Informes.W - 44), 24)
    $iniciWinAbans = [string](Get-IniciAmbWindowsMode)
    $chkIniciWin.Checked = ($iniciWinAbans -ne '')
    $chkIniciSegonPla.Checked = ($iniciWinAbans -eq 'segonpla')
    $chkIniciSegonPla.Enabled = $chkIniciWin.Checked
    $chkIniciWin.add_CheckedChanged({ $chkIniciSegonPla.Enabled = $chkIniciWin.Checked }.GetNewClosure())
    [void]$grpInf.Controls.Add($chkIniciWin)
    [void]$grpInf.Controls.Add($chkIniciSegonPla)

    # ---- Automatismes (octubre 2026) ----------------------------------
    # L'usuari: "aquests automatismes, com son ja uns quants, haurien de ser
    # configurables des de la configuracio". Una fila per cada automatisme del
    # registre (ModeAutomatic.ps1): engegat o no (el mateix que l'interruptor
    # A/M del menu), cada dia o un dia de la setmana, i l'hora. Es desa a
    # settings.json (nomes el que difereix del per defecte) i s'aplica en viu.
    $grpAuto = New-Object System.Windows.Forms.GroupBox
    $grpAuto.Text = 'Automatismes'
    $grpAuto.Location = New-Object System.Drawing.Point($geo.Auto.X, $geo.Auto.Y)
    $grpAuto.Size = New-Object System.Drawing.Size($geo.Auto.W, $geo.Auto.H)
    $grpAuto.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left
    $modesAuto = $Script:ModesAuto
    $progDefs = @{}
    $autoCtl = [ordered]@{}
    $dies = @('dilluns', 'dimarts', 'dimecres', 'dijous', 'divendres', 'dissabte', 'diumenge')
    # Les capcaleres de les columnes: "Cada [N] [hores|dies|setmanes]", el dia
    # (nomes per setmanes) i l'hora (per hores, des de quan es compten).
    # AVIS (desembre 2026, AvisAbansAuto.ps1): abans de fer-ho, preguntar si la
    # base del GIA esta al dia. Per fer-hi lloc, el dia i l'hora s'estrenyen.
    foreach ($cap in @(@('Cada', 176, 132), @('Dia', 312, 88), @('Hora', 404, 70), @(('Av' + [char]0x00ED + 's'), 476, 36))) {
        $lc = New-Object System.Windows.Forms.Label
        $lc.Text = [string]$cap[0]
        $lc.Location = New-Object System.Drawing.Point([int]$cap[1], 20); $lc.Size = New-Object System.Drawing.Size([int]$cap[2], 16)
        $lc.ForeColor = [System.Drawing.Color]::FromArgb(90, 90, 90)
        [void]$grpAuto.Controls.Add($lc)
    }
    $ttAv = New-Object System.Windows.Forms.ToolTip
    $ya = 38
    foreach ($k in @(_ConfigOrdreAutomatismes @($Script:ProgramacionsAuto.Keys) @($Script:CorreuEines.Keys))) {
        $def = $Script:ProgramacionsAuto[$k]
        $progDefs[$k] = $def
        $pr = Get-ProgramacioAuto $k $current
        $c = @{ Clau = $k }
        if ($modesAuto.Contains($k)) {
            $chk = New-Object System.Windows.Forms.CheckBox
            $chk.Text = [string]$def.Titol
            $chk.Location = New-Object System.Drawing.Point(12, $ya)
            $chk.Size = New-Object System.Drawing.Size(160, 24)
            $chk.Checked = [bool](& $modesAuto[$k].Actiu)
            $c.Chk = $chk; $c.Abans = $chk.Checked
            [void]$grpAuto.Controls.Add($chk)
        }
        if ($modesAuto.Contains($k) -and -not $Script:AvisAbansNoAplica.Contains($k)) {
            $chkAv = New-Object System.Windows.Forms.CheckBox
            $chkAv.Location = New-Object System.Drawing.Point(484, ($ya + 2))
            $chkAv.Size = New-Object System.Drawing.Size(20, 20)
            $chkAv.Checked = [bool](Get-AvisAbansAuto $k $current)
            $ttAv.SetToolTip($chkAv, ("Abans de fer-ho, pregunta si la base de dades del GIA est" + [char]0x00E0 + " actualitzada (i diu la data de l'" + [char]0x00FA + "ltima). No es fa fins que ho confirmes."))
            $c.Avis = $chkAv
            [void]$grpAuto.Controls.Add($chkAv)
        }
        if (-not $modesAuto.Contains($k)) {
            # Els recordatoris s'engeguen a la seva eina (la tasca del Windows):
            # aqui nomes quan.
            $lbl = New-Object System.Windows.Forms.Label
            $lbl.Text = [string]$def.Titol
            $lbl.Location = New-Object System.Drawing.Point(30, ($ya + 4))
            $lbl.Size = New-Object System.Drawing.Size(142, 20)
            [void]$grpAuto.Controls.Add($lbl)
        }
        # Cada N (camp lliure, 1..$Script:AutoCadaMax) hores / dies / setmanes.
        $nud = New-Object System.Windows.Forms.NumericUpDown
        $nud.Minimum = 1; $nud.Maximum = $Script:AutoCadaMax
        $nud.Value = [math]::Max(1, [math]::Min($Script:AutoCadaMax, [int]$pr.Cada))
        $nud.TextAlign = 'Right'
        $nud.Location = New-Object System.Drawing.Point(176, ($ya + 1)); $nud.Size = New-Object System.Drawing.Size(44, 24)
        $cbU = New-Object System.Windows.Forms.ComboBox
        $cbU.DropDownStyle = 'DropDownList'
        [void]$cbU.Items.AddRange(@($Script:UnitatsAuto))
        $cbU.SelectedIndex = _UnitatIndex ([string]$pr.Unitat)
        $cbU.Location = New-Object System.Drawing.Point(224, $ya); $cbU.Size = New-Object System.Drawing.Size(84, 24)
        $cbD = New-Object System.Windows.Forms.ComboBox
        $cbD.DropDownStyle = 'DropDownList'
        [void]$cbD.Items.AddRange($dies)
        $cbD.SelectedIndex = [math]::Max(0, [math]::Min(6, [int]$pr.Dia - 1))
        $cbD.Location = New-Object System.Drawing.Point(312, $ya); $cbD.Size = New-Object System.Drawing.Size(88, 24)
        # El dia de la setmana nomes compta "cada N setmanes" (l'ultim de la llista).
        $cbD.Enabled = ($cbU.SelectedIndex -eq 2)
        $cbU.add_SelectedIndexChanged({ $cbD.Enabled = ($cbU.SelectedIndex -eq 2) }.GetNewClosure())
        $dt = New-Object System.Windows.Forms.DateTimePicker
        $dt.Format = 'Custom'; $dt.CustomFormat = 'HH:mm'; $dt.ShowUpDown = $true
        $hm = ([string]$pr.Hora).Split(':')
        $dt.Value = (Get-Date).Date.AddHours([int]$hm[0]).AddMinutes([int]$hm[1])
        $dt.Location = New-Object System.Drawing.Point(404, $ya); $dt.Size = New-Object System.Drawing.Size(70, 24)
        $c.Cada = $nud; $c.Unitat = $cbU; $c.Dia = $cbD; $c.Hora = $dt
        [void]$grpAuto.Controls.Add($nud); [void]$grpAuto.Controls.Add($cbU); [void]$grpAuto.Controls.Add($cbD); [void]$grpAuto.Controls.Add($dt)
        $autoCtl[$k] = $c
        $ya += 30
    }
    # Els minuts fins a tornar a preguntar: un sol valor per a tots (l'usuari).
    $lblMin = New-Object System.Windows.Forms.Label
    $lblMin.Text = ("Amb av" + [char]0x00ED + "s, si respons que encara no, torna a preguntar al cap de")
    $lblMin.Location = New-Object System.Drawing.Point(12, ($ya + 6)); $lblMin.Size = New-Object System.Drawing.Size(392, 20)
    $nudMin = New-Object System.Windows.Forms.NumericUpDown
    $nudMin.Minimum = 1; $nudMin.Maximum = $Script:AvisAbansMinutsMax; $nudMin.TextAlign = 'Right'
    $nudMin.Value = [int](Get-AvisAbansMinuts $current)
    $nudMin.Location = New-Object System.Drawing.Point(404, ($ya + 3)); $nudMin.Size = New-Object System.Drawing.Size(50, 24)
    $lblMin2 = New-Object System.Windows.Forms.Label
    $lblMin2.Text = 'min'
    $lblMin2.Location = New-Object System.Drawing.Point(458, ($ya + 6)); $lblMin2.Size = New-Object System.Drawing.Size(40, 20)
    [void]$grpAuto.Controls.Add($lblMin); [void]$grpAuto.Controls.Add($nudMin); [void]$grpAuto.Controls.Add($lblMin2)
    $ya += 30
    $lblAutoNota = New-Object System.Windows.Forms.Label
    $lblAutoNota.Text = ("Per hores, l'hora es des de quan es compten (cada 4 hores des de les 13:00: 13, 17, 21...). " +
        "Si a l'hora que toca el programa (o el PC) estava tancat, es fa en obrir-lo. Els recordatoris s'engeguen a la seva eina.")
    $lblAutoNota.Location = New-Object System.Drawing.Point(12, ($ya + 6))
    $lblAutoNota.Size = New-Object System.Drawing.Size(488, 50)
    $lblAutoNota.ForeColor = [System.Drawing.Color]::FromArgb(90, 90, 90)
    [void]$grpAuto.Controls.Add($lblAutoNota)

    # ---- Manteniment: info de versio + actualitzar ----------------------
    $grpMant = New-Object System.Windows.Forms.GroupBox
    $grpMant.Text = 'Manteniment'
    $grpMant.Location = New-Object System.Drawing.Point($geo.Mant.X, $geo.Mant.Y)
    $grpMant.Size = New-Object System.Drawing.Size($geo.Mant.W, $geo.Mant.H)
    $grpMant.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left

    $branch = ''
    $commit = ''
    try {
        $branch = ((& git -C $RepoRoot branch --show-current 2>$null) | Select-Object -First 1)
        $commit = ((& git -C $RepoRoot log -1 --format='%h  %s' 2>$null) | Select-Object -First 1)
    } catch { }
    $verText = if ([string]::IsNullOrWhiteSpace($branch) -and [string]::IsNullOrWhiteSpace($commit)) {
        "Informacio del programa no disponible (git no trobat)."
    } else {
        "Branca: $branch" + $(if ($commit) { "   .   Ultim commit: $commit" } else { '' })
    }
    $lblVer = New-Object System.Windows.Forms.Label
    $lblVer.Text = $verText
    $lblVer.Location = New-Object System.Drawing.Point(14, 26)
    $lblVer.Size = New-Object System.Drawing.Size(486, 20)
    $lblVer.ForeColor = [System.Drawing.Color]::FromArgb(90, 90, 90)
    $lblVer.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    [void]$grpMant.Controls.Add($lblVer)

    $btnActualitzar = New-Object System.Windows.Forms.Button
    $btnActualitzar.Location = New-Object System.Drawing.Point(14, 52)
    $btnActualitzar.Size = New-Object System.Drawing.Size(260, 32)
    _StyleSecondaryButton $btnActualitzar
    _PosaIcona $btnActualitzar ([string][char]0x21BB) 'Actualitzar el programa'
    $btnActualitzar.add_Click({ Invoke-ActualitzarPrograma })
    [void]$grpMant.Controls.Add($btnActualitzar)

    # ---- Barra inferior: Tancar / Restaura ... Desar ---------------------
    $botPanel = New-Object System.Windows.Forms.Panel
    $botPanel.Dock = 'Bottom'
    $botPanel.Height = 52

    $peu = _AddPeuBotons $form @(
        @{ Nom = 'Tancar'; Text = 'Tancar' },
        @{ Nom = 'Restaura'; Text = 'Restaura els valors per defecte' }) @(
        @{ Nom = 'Desar'; Text = 'Desar'; Estil = 'primari' }) 10 $botPanel
    $btnTancar = $peu.Tancar; $btnRestaura = $peu.Restaura; $btnDesar = $peu.Desar

    # ELS VALORS PER DEFECTE, CAPTURATS AQUI. Dins d'una closure (.GetNewClosure)
    # $Script: no es el d'aquest script sino el d'un modul nou: els
    # $Script:Default* hi valien buit. "Restaura" deixava totes les caselles en
    # blanc i "Desar" comparava amb uns valors per defecte buits, o sigui que
    # desava TOTES les rutes com si fossin d'aquest PC (vegeu CLAUDE.md).
    $defs = @{
        InformesDir      = $Script:DefaultInformesDir
        ActivitatsDir    = $Script:DefaultActivitatsDir
        OutputDir        = $Script:DefaultOutputDir
        RutesOutputDir   = $Script:DefaultRutesOutputDir
        DriveBaseDir     = $Script:DefaultDriveBaseDir
        CopiaInformesDir = $Script:DefaultCopiaInformesDir
    }

    # L'avis per defecte, capturat aqui pel mateix motiu ($Script: dins la closure).
    $avisDefecte = @($Script:AvisAbansPerDefecte); $minDefecte = [int]$Script:AvisAbansMinutsPerDefecte

    # Els valors amb que s'ha obert la pantalla: si no se'n toca cap, no cal reiniciar.
    $inicials = @{
        InformesDir = $effInformesDir; ActivitatsDir = $effActivitatsDir; OutputDir = $effOutputDir
        RutesOutputDir = $effRutesOutputDir; DriveBaseDir = $effDriveBaseDir; CopiaInformesDir = $effCopiaInformesDir
    }

    $btnRestaura.add_Click({
        $tbInformes.Text   = $defs.InformesDir
        $tbActivitats.Text = $defs.ActivitatsDir
        $tbOutput.Text     = $defs.OutputDir
        $tbRutes.Text      = $defs.RutesOutputDir
        $tbDrive.Text      = $defs.DriveBaseDir
        $tbCopia.Text      = $defs.CopiaInformesDir
        # La programacio per defecte de cada automatisme (l'interruptor no es toca).
        foreach ($k in @($autoCtl.Keys)) {
            $c = $autoCtl[$k]; $d = $progDefs[$k]
            $c.Cada.Value = [math]::Max(1, [int]$d.Cada)
            $c.Unitat.SelectedIndex = _UnitatIndex ([string]$d.Unitat)
            $c.Dia.SelectedIndex = [math]::Max(0, [int]$d.Dia - 1)
            $hm = ([string]$d.Hora).Split(':')
            $c.Hora.Value = (Get-Date).Date.AddHours([int]$hm[0]).AddMinutes([int]$hm[1])
            if ($null -ne $c.Avis) { $c.Avis.Checked = ($avisDefecte -contains $k) }
        }
        $nudMin.Value = $minDefecte
    }.GetNewClosure())

    $btnTancar.add_Click({ $form.Close() }.GetNewClosure())

    $btnDesar.add_Click({
        $values = @{
            InformesDir      = $tbInformes.Text.Trim()
            ActivitatsDir    = $tbActivitats.Text.Trim()
            OutputDir        = $tbOutput.Text.Trim()
            RutesOutputDir   = $tbRutes.Text.Trim()
            DriveBaseDir     = $tbDrive.Text.Trim()
            CopiaInformesDir = $tbCopia.Text.Trim()
        }
        $overrides = _BuildSettingsOverrides $values $defs
        # Els automatismes: la programacio (nomes la que difereix) i els
        # interruptors (el mateix que el menu; si no es pot engegar, ho diu).
        $progs = @{}
        foreach ($k in @($autoCtl.Keys)) {
            $c = $autoCtl[$k]
            $progs[$k] = @{ Cada = [int]$c.Cada.Value; Unitat = (_UnitatDeIndex $c.Unitat.SelectedIndex); Dia = ($c.Dia.SelectedIndex + 1); Hora = $c.Hora.Value.ToString('HH:mm') }
        }
        $autoSet = ConvertTo-AutomatismesSettings $progs
        if ($autoSet.Count -gt 0) { $overrides['Automatismes'] = $autoSet }
        # L'avis abans de cada automatisme i els minuts (AvisAbansAuto.ps1).
        $avis = [ordered]@{}
        foreach ($k in @($autoCtl.Keys)) { if ($null -ne $autoCtl[$k].Avis) { $avis[$k] = [bool]$autoCtl[$k].Avis.Checked } }
        $overrides['AvisAbansAuto'] = $avis
        $overrides['AvisAbansMinuts'] = [int]$nudMin.Value
        # Aquest "Desar" reescriu settings.json sencer: la via dels correus i
        # el remitent hi han de ser, si no es perdrien. Es llegeixen ARA: s'han
        # pogut canviar a la finestra del correu amb aquesta oberta.
        $overrides = _SettingsAmbCorreuDeAra $overrides (Load-AppSettings)
        $overrides = _SettingsAmbClau $overrides 'OferirCorreuInforme' $(if ($chkCorreuInf.Checked) { 'si' } else { '' })
        if (-not (Save-AppSettings $overrides)) {
            [System.Windows.Forms.MessageBox]::Show("No s'ha pogut desar la configuracio.", 'Configuracio', 'OK', 'Error') | Out-Null
            return
        }
        $iniciWinAra = _IniciModeTriat $chkIniciWin.Checked $chkIniciSegonPla.Checked
        if ($iniciWinAra -ne $iniciWinAbans) {
            $ri = Set-IniciAmbWindows ($iniciWinAra -ne '') $RepoRoot $null ($iniciWinAra -eq 'segonpla')
            if (-not [bool]$ri.Ok) {
                [System.Windows.Forms.MessageBox]::Show(("No s'ha pogut canviar l'inici amb el Windows.`n`n" + [string]$ri.Error), 'Configuracio', 'OK', 'Warning') | Out-Null
            }
        }
        foreach ($k in @($autoCtl.Keys)) {
            $c = $autoCtl[$k]
            if ($null -eq $c.Chk -or $c.Chk.Checked -eq $c.Abans) { continue }
            if ($c.Chk.Checked) {
                $req = [string](& $modesAuto[$k].Requisit)
                if ($req -ne '') { [System.Windows.Forms.MessageBox]::Show($req, [string]$modesAuto[$k].Titol, 'OK', 'Warning') | Out-Null; continue }
            }
            [void](& $modesAuto[$k].DesaActiu $c.Chk.Checked)
        }
        try { Update-RecordatorisTascaSiCal -Forca } catch { }
        # Les carpetes demanen reiniciar; els automatismes no (es llegeixen en viu).
        $carpetesIguals = $true
        foreach ($k in @($values.Keys)) { if ([string]$values[$k] -ne [string]$inicials[$k]) { $carpetesIguals = $false } }
        if ($carpetesIguals) {
            [System.Windows.Forms.MessageBox]::Show("Configuracio desada. Els automatismes ja fan servir la programacio nova.", 'Configuracio', 'OK', 'Information') | Out-Null
            $form.Close()
            return
        }
        $rr = [System.Windows.Forms.MessageBox]::Show(
            "Configuracio desada.`n`nCal reiniciar el programa perque els canvis s'apliquin a totes les pantalles. Vols reiniciar ara?",
            'Configuracio', 'YesNo', 'Information')
        if ($rr -eq [System.Windows.Forms.DialogResult]::Yes) {
            try {
                Start-Process -FilePath 'wscript.exe' -ArgumentList ('"' + (Join-Path $ScriptRoot 'GenerarInforme.vbs') + '"')
            } catch { }
            # Mateix motiu que a "Actualitzar el programa": acabem el proces amb
            # [Environment]::Exit i no amb 'exit' (que petaria dins del gestor).
            Exit-ProgramaResident
        } else {
            $form.Close()
        }
    }.GetNewClosure())

    [void]$form.Controls.Add($grpPrincipals)
    [void]$form.Controls.Add($grpAddicionals)
    [void]$form.Controls.Add($btnCorreus)
    [void]$form.Controls.Add($lblCorreuNota)
    [void]$form.Controls.Add($grpInf)
    [void]$form.Controls.Add($grpAuto)
    [void]$form.Controls.Add($grpMant)
    [void]$form.Controls.Add($botPanel)
    [void](_AddBrandHeader $form ('Configuraci' + [char]0x00F3) ("Nom" + [char]0x00E9 + "s afecta aquest ordinador: no es comparteix ni es puja a GitHub.") 56)

    [void]$form.ShowDialog()
}
