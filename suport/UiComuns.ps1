#requires -Version 5.1
<#
.SYNOPSIS
  Helpers d'interficie (WinForms) COMPARTITS per tot el programa.

.DESCRIPTION
  Aquest modul conte la "carcassa" visual comuna: l'escut i la icona de la
  barra de tasques, la finestra estandard (_NewForm), la banda granat de
  capcalera (_AddBrandHeader), la barra de passos (_AddStepBar), els estils de
  boto i els dos controls compostos que es repeteixen a diverses pantalles:

    _MakeMultiFilter  desplegable de seleccio multiple (Editar base d'informes,
                      Controls periodics)
    _AddConfigRow     fila "quadre editable + ... + indicador ✓/⚠" per triar
                      una carpeta (Configuracio, Word a PDF)

  PER QUE UN MODUL A PART: abans _MakeMultiFilter vivia al punt d'entrada
  (GenerarInforme.ps1) i _AddConfigRow a Configuracio.ps1, pero els feien
  servir moduls que es carreguen abans o que no en depenen conceptualment
  (Informes.ps1, ControlsPeriodics.ps1, PdfSignar.ps1). Nomes funcionava
  perque el dot-source ho aboca tot al mateix ambit global. Aixi la dependencia
  va en la direccio correcta: els moduls depenen d'UiComuns, mai del programa.

.NOTES
  Es carrega el PRIMER des de Motor.ps1. Nomes depen de WinForms/Drawing,
  de $ScriptRoot i de $Script:HeadlessTest (en headless no dibuixa res).
  No coneix res del motor d'informes: no hi posis logica de negoci.
#>

# Tria la millor imatge de dins d'un .ico i en retorna @{ Offset; Mida; Amplada;
# EsPng } (o $null si el fitxer no es un .ico valid).
#
# Per que ens ho fem nosaltres: un .ico es un CONTENIDOR amb diverses mides a
# dins, i el de l'Ajuntament les porta TOTES set comprimides en PNG (16, 24, 32,
# 48, 64, 128 i 256 px). El .NET, amb icones aixi, va maldestre:
# Icon.ToBitmap() no les descomprimeix be i el resultat surt buit — que es
# exactament el que passava, l'escut no apareixia al caixeti i no ho deia
# ningu, perque el dibuix va dins d'un try/catch. Llegint nosaltres la taula del
# .ico podem agafar el PNG que ens convé i passar-lo a Image.FromStream, que si
# que el sap llegir.
#
# Format del .ico: capcalera de 6 bytes (reservat, tipus, nombre d'imatges) i
# despres una entrada de 16 bytes per imatge; l'amplada i l'alcada hi van en UN
# sol byte, i el 0 vol dir 256. Funcio PURA (rep els bytes).
function _IcoTriaFrame($bytes, [int]$midaVolguda) {
    if ($null -eq $bytes -or $bytes.Length -lt 22) { return $null }
    if ($bytes[0] -ne 0 -or $bytes[1] -ne 0 -or $bytes[2] -ne 1 -or $bytes[3] -ne 0) { return $null }
    $n = [int]$bytes[4] + ([int]$bytes[5] * 256)
    if ($n -le 0) { return $null }
    $millor = $null
    for ($i = 0; $i -lt $n; $i++) {
        $o = 6 + ($i * 16)
        if (($o + 16) -gt $bytes.Length) { break }
        $ampl = [int]$bytes[$o]
        if ($ampl -eq 0) { $ampl = 256 }
        $mida = [BitConverter]::ToInt32($bytes, $o + 8)
        $desp = [BitConverter]::ToInt32($bytes, $o + 12)
        if ($mida -le 0 -or $desp -lt 0 -or ($desp + $mida) -gt $bytes.Length) { continue }
        $esPng = ($mida -gt 8 -and $bytes[$desp] -eq 0x89 -and $bytes[$desp + 1] -eq 0x50 -and
                  $bytes[$desp + 2] -eq 0x4E -and $bytes[$desp + 3] -eq 0x47)
        $cand = @{ Offset = $desp; Mida = $mida; Amplada = $ampl; EsPng = $esPng }
        if ($null -eq $millor) { $millor = $cand; continue }
        # La mes petita que ja sigui prou gran; si cap no hi arriba, la mes gran
        # (val mes reduir una imatge gran que no pas estirar-ne una de petita).
        $mA = [int]$millor.Amplada
        if ($mA -lt $midaVolguda) {
            if ($ampl -gt $mA) { $millor = $cand }
        } elseif ($ampl -ge $midaVolguda -and $ampl -lt $mA) {
            $millor = $cand
        }
    }
    return $millor
}

# UNA ICONA DE VERITAT a partir del .ico. Retorna $null si no se'n pot fer cap.
#
# PER QUE NO N'HI HA PROU AMB "New-Object System.Drawing.Icon($path)": el .ico de
# l'Ajuntament porta TOTES les mides comprimides en PNG, i el GDI+ no les sap
# descomprimir -el mateix que ja feia sortir l'escut BUIT al caixeti de la
# signatura-. La finestra i la barra de tasques es quedaven sense escut, i com
# que abans la barra agrupava el programa sota el PowerShell no es notava: hi
# sortia la icona blava d'ell. En posar-hi AppUserModelID propi, la barra va
# passar a fer servir la icona de la finestra... que era buida.
#
# Aixi que es llegeix la taula del .ico, s'agafa el PNG de la mida que toca i
# se'n fa una icona amb GetHicon/FromHandle.
function _IconaDeIco([string]$path, [int]$mida = 32) {
    if (-not (Test-Path -LiteralPath $path)) { return $null }
    $bytes = $null
    try { $bytes = [System.IO.File]::ReadAllBytes($path) } catch { return $null }
    $fr = _IcoTriaFrame $bytes $mida
    # Un .ico amb imatges DIB de tota la vida: que ho faci el .NET, que ho sap.
    if ($null -eq $fr -or -not $fr.EsPng) {
        try { return (New-Object System.Drawing.Icon($path, (New-Object System.Drawing.Size($mida, $mida)))) } catch { return $null }
    }
    $tros = New-Object byte[] ([int]$fr.Mida)
    [Array]::Copy($bytes, [int]$fr.Offset, $tros, 0, [int]$fr.Mida)
    $ms = $null; $img = $null; $bmp = $null; $ic = $null
    try {
        $ms = New-Object System.IO.MemoryStream(, $tros)
        $img = [System.Drawing.Image]::FromStream($ms)
        $bmp = New-Object System.Drawing.Bitmap($img, $mida, $mida)
        $h = $bmp.GetHicon()
        # Icon.FromHandle NO es fa seva la nansa: se'n fa una copia gestionada
        # (Clone) i s'allibera la nansa nativa de seguida, o si no es filtra.
        $ic = [System.Drawing.Icon]::FromHandle($h)
        $copia = [System.Drawing.Icon]$ic.Clone()
        try { [void][CornellaApp.Icones]::DestroyIcon($h) } catch { }
        return $copia
    } catch {
        return $null
    } finally {
        if ($null -ne $ic)  { try { $ic.Dispose() } catch { } }
        if ($null -ne $bmp) { try { $bmp.Dispose() } catch { } }
        if ($null -ne $img) { try { $img.Dispose() } catch { } }
        if ($null -ne $ms)  { try { $ms.Dispose() } catch { } }
    }
}

# Icona corporativa (escut de Cornella) per a TOTES les finestres i la
# miniatura de la barra de tasques de Windows. Nomes en mode interactiu (en
# headless no hi ha System.Drawing carregat). Es carrega un sol cop.
$Script:AppIcon = $null
# L'AppUserModelID viu a AccesDirecte.ps1 i NOMES alli: es el mateix que es posa
# a la drecera de la barra de tasques, i si els dos no coincideixen Windows els
# tracta com dues aplicacions diferents. AccesDirecte.ps1 no depen de res, o
# sigui que carregar-lo aqui es segur (i Motor.ps1 el torna a carregar despres,
# que es idempotent).
if (-not (Get-Command Get-AccesDirecteObjectiu -ErrorAction SilentlyContinue)) {
    try { . (Join-Path $ScriptRoot 'AccesDirecte.ps1') } catch { }
}
# L'ajust de la finestra a la pantalla viu a part perque el fa servir tambe el
# planificador de rutes, que corre en un PROCES propi i no pot carregar aquest
# modul (aqui s'hi executen coses: AppUserModelID, icona).
if (-not (Get-Command _AjustaFinestraAPantalla -ErrorAction SilentlyContinue)) {
    . (Join-Path $ScriptRoot 'UiFinestra.ps1')
}
if (-not $Script:HeadlessTest) {
    # AppUserModelID propi: sense aixo, la barra de tasques agrupa la finestra
    # sota el proces amfitrio (PowerShell) i mostra la SEVA icona blava. Amb un
    # ID propi, Windows tracta el programa com una app a part i la barra de
    # tasques fa servir la icona de la finestra (l'escut). Cal fer-ho ABANS de
    # crear cap finestra.
    try {
        Add-Type -Namespace CornellaApp -Name Shell -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("shell32.dll", SetLastError=true)]
public static extern void SetCurrentProcessExplicitAppUserModelID([System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.LPWStr)] string AppID);
'@ -ErrorAction Stop
        [CornellaApp.Shell]::SetCurrentProcessExplicitAppUserModelID([string]$Script:AppUserModelId)
    } catch { }
    try {
        Add-Type -Namespace CornellaApp -Name Icones -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("user32.dll", SetLastError=true)]
public static extern bool DestroyIcon(System.IntPtr hIcon);
'@ -ErrorAction SilentlyContinue
    } catch { }
    try {
        $iconPath = Join-Path $ScriptRoot 'cornella.ico'
        # 32 px: es la mida que fa servir la barra de tasques (Windows l'escala
        # sol per al titol de la finestra i per als DPI grans).
        $Script:AppIcon = _IconaDeIco $iconPath 32
    } catch { $Script:AppIcon = $null }

    # Escut BLANC (per a la banda granat de capcalera de totes les pantalles).
    # Es un PNG amb fons transparent; es carrega un sol cop.
    $Script:EscutBlanc = $null
    try {
        $escutPath = Join-Path $ScriptRoot 'escut-blanc.png'
        if (Test-Path -LiteralPath $escutPath) { $Script:EscutBlanc = [System.Drawing.Image]::FromFile($escutPath) }
    } catch { $Script:EscutBlanc = $null }

    # Helper user32 per portar a primer pla la finestra d'una instancia ja oberta
    # del programa (una sola instancia: si es torna a llancar, s'enfoca la que
    # ja hi ha en lloc d'obrir-ne una segona). Donat el PID del proces de la
    # instancia viva, busca la seva finestra de nivell superior visible i la
    # restaura + la posa al davant.
    try {
        Add-Type -Namespace CornellaApp -Name Win -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("user32.dll")] static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, System.IntPtr lParam);
delegate bool EnumWindowsProc(System.IntPtr hWnd, System.IntPtr lParam);
[System.Runtime.InteropServices.DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint pid);
[System.Runtime.InteropServices.DllImport("user32.dll")] static extern bool IsWindowVisible(System.IntPtr hWnd);
[System.Runtime.InteropServices.DllImport("user32.dll")] static extern bool ShowWindow(System.IntPtr hWnd, int nCmdShow);
[System.Runtime.InteropServices.DllImport("user32.dll")] static extern bool SetForegroundWindow(System.IntPtr hWnd);
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool AllowSetForegroundWindow(int dwProcessId);
[System.Runtime.InteropServices.DllImport("user32.dll")] static extern System.IntPtr GetWindow(System.IntPtr hWnd, uint uCmd);
const int SW_RESTORE = 9;
static System.IntPtr _found;
static uint _target;
static bool _Cb(System.IntPtr h, System.IntPtr l) {
    uint p; GetWindowThreadProcessId(h, out p);
    // GW_OWNER = 4: nomes finestres de nivell superior (sense propietari).
    if (p == _target && IsWindowVisible(h) && GetWindow(h, 4) == System.IntPtr.Zero) { _found = h; return false; }
    return true;
}
public static bool FocusProcessWindow(int pid) {
    _found = System.IntPtr.Zero; _target = (uint)pid;
    EnumWindows(_Cb, System.IntPtr.Zero);
    if (_found == System.IntPtr.Zero) return false;
    ShowWindow(_found, SW_RESTORE);
    SetForegroundWindow(_found);
    return true;
}
'@ -ErrorAction Stop
    } catch { }
}

# Crea una finestra estandard de l'app: centrada, MINIMITZABLE, MAXIMITZABLE i
# tancable, amb l'escut de Cornella al titol i a la barra de tasques. Totes les
# pantalles del programa (inclos Seguiment i ACT_EXTR) la fan servir, aixi el
# logo i els botons de finestra son consistents a tot arreu.
function _NewForm {
    $f = New-Object System.Windows.Forms.Form
    $f.StartPosition = 'CenterScreen'
    _SegueixPantalla $f   # sempre a la mateixa pantalla (UiFinestra.ps1)
    $f.MinimizeBox = $true
    $f.MaximizeBox = $true
    if ($null -ne $Script:AppIcon) { $f.Icon = $Script:AppIcon }
    # Cada finestra es comprova a si mateixa en obrir-se (vegeu mes avall) i
    # s'ajusta a la pantalla: SCROLL VERTICAL i, si cal, encongir-se perque hi
    # capiga. En una pantalla mes baixa hi ha pantalles d'aquest programa que
    # surten mes altes que l'area de treball i els botons de baix quedaven fora.
    # Va al Shown i no aqui perque el ClientSize encara no es el definitiu.
    $f.add_Shown({ param($s, $e) _AvisaSolapaments $s; _AjustaFinestraAPantalla $s }.GetNewClosure())
    return $f
}

# ----------------------------------------------------------------------------
# CONTROLS QUE ES TREPITGEN: detectar-ho SOL, a totes les pantalles
# ----------------------------------------------------------------------------
# Els solapaments son el defecte recurrent d'aquest programa: coordenades
# posades a ma, i un text que creix o un control nou que hi passa per sobre. El
# darrer va ser el xip "Dades" tapant el "LL Prov" del menu.
#
# Les proves no ho poden veure -les finestres nomes es dibuixen a Windows-, o
# sigui que qui ho ha de veure es EL PROGRAMA MATEIX: cada finestra es mira en
# obrir-se i, si hi ha controls germans que es trepitgen, ho diu amb els noms i
# les coordenades. Val mes un avis lleig un cop que una pantalla mig tapada
# durant setmanes.

# La part de decisio es PURA i es prova a Linux: rebre rectangles i dir quins
# parells es trepitgen.
#
# $rects: llista de @{ Nom; X; Y; W; H }.
#
# NO es solapament:
#   - que un CONTINGUI l'altre del tot (un fons a posta);
#   - que nomes es toquin per la vora;
#   - i, sobretot, que es TOQUIN DE POC. Aquesta ultima condicio es la que fa
#     que la comprovacio serveixi de res: un Label amb AutoSize reserva mes
#     alcada de la que pinta (la del descens de les lletres), o sigui que dues
#     linies apilades a la distancia normal es "solapen" 1-5 px SEMPRE. Sense
#     tolerancia, la meitat de les pantalles del programa donaven avis i
#     l'usuari deixava de mirar-los -que es pitjor que no tenir-ne cap-.
$Script:SolapMinPx = 8      # ha de trepitjar com a minim aixo en LES DUES direccions
$Script:SolapMinPct = 0.15  # ...i cobrir aquesta part del control mes petit
function _TrobaSolapaments($rects) {
    $out = New-Object System.Collections.ArrayList
    $l = @($rects)
    for ($i = 0; $i -lt $l.Count; $i++) {
        for ($j = $i + 1; $j -lt $l.Count; $j++) {
            $a = $l[$i]; $b = $l[$j]
            $ax2 = [int]$a.X + [int]$a.W; $ay2 = [int]$a.Y + [int]$a.H
            $bx2 = [int]$b.X + [int]$b.W; $by2 = [int]$b.Y + [int]$b.H
            if (-not ([int]$a.X -lt $bx2 -and [int]$b.X -lt $ax2 -and
                      [int]$a.Y -lt $by2 -and [int]$b.Y -lt $ay2)) { continue }
            # Un dins de l'altre del tot: es un fons, no un error.
            $aDinsB = ([int]$b.X -le [int]$a.X -and [int]$b.Y -le [int]$a.Y -and $bx2 -ge $ax2 -and $by2 -ge $ay2)
            $bDinsA = ([int]$a.X -le [int]$b.X -and [int]$a.Y -le [int]$b.Y -and $ax2 -ge $bx2 -and $ay2 -ge $by2)
            if ($aDinsB -or $bDinsA) { continue }
            # Es toquen de poc: no molesta ningu.
            $ampleTrepitjat = [Math]::Min($ax2, $bx2) - [Math]::Max([int]$a.X, [int]$b.X)
            $altTrepitjada  = [Math]::Min($ay2, $by2) - [Math]::Max([int]$a.Y, [int]$b.Y)
            if ($ampleTrepitjat -lt $Script:SolapMinPx -or $altTrepitjada -lt $Script:SolapMinPx) { continue }
            $areaMinima = [Math]::Min(([int]$a.W * [int]$a.H), ([int]$b.W * [int]$b.H))
            if ($areaMinima -le 0) { continue }
            if ((($ampleTrepitjat * $altTrepitjada) / [double]$areaMinima) -lt $Script:SolapMinPct) { continue }
            [void]$out.Add(('{0} [{1},{2} {3}x{4}] i {5} [{6},{7} {8}x{9}]' -f `
                $a.Nom, $a.X, $a.Y, $a.W, $a.H, $b.Nom, $b.X, $b.Y, $b.W, $b.H))
        }
    }
    return $out.ToArray()
}

# El nom amb que surt un control a l'avis: el text si en te, si no el tipus.
function _NomControl($c) {
    $t = ''
    try { $t = ([string]$c.Text -replace '\s+', ' ').Trim() } catch { $t = '' }
    $tipus = $c.GetType().Name
    if ([string]::IsNullOrWhiteSpace($t)) { return $tipus }
    if ($t.Length -gt 28) { $t = $t.Substring(0, 28) + [char]0x2026 }
    return ($tipus + " '" + $t + "'")
}

# Recorre l'arbre de controls d'un contenidor i compara NOMES ELS GERMANS (dins
# d'un contenidor les coordenades son relatives a ell: comparar-les entre
# contenidors diferents no vol dir res).
function _SolapamentsDeContenidor($cont) {
    $out = New-Object System.Collections.ArrayList
    $fills = New-Object System.Collections.ArrayList
    foreach ($c in $cont.Controls) {
        if (-not $c.Visible) { continue }
        # Els Dock els col-loca WinForms; per definicio no es trepitgen.
        try { if ([string]$c.Dock -ne 'None') { continue } } catch { }
        [void]$fills.Add(@{ Nom = (_NomControl $c); X = $c.Left; Y = $c.Top; W = $c.Width; H = $c.Height })
    }
    foreach ($s in @(_TrobaSolapaments $fills)) { [void]$out.Add($s) }
    foreach ($c in $cont.Controls) {
        if ($c.Controls.Count -gt 0) {
            foreach ($s in @(_SolapamentsDeContenidor $c)) { [void]$out.Add($s) }
        }
    }
    return $out.ToArray()
}

# Nomes s'avisa UNA vegada per pantalla i sessio: si no, un formulari que es
# repinta seria inaguantable.
$Script:SolapamentsAvisats = @{}
function _AvisaSolapaments($form) {
    if ($Script:HeadlessTest) { return }
    try {
        $clau = [string]$form.Text
        if ($Script:SolapamentsAvisats.ContainsKey($clau)) { return }
        $Script:SolapamentsAvisats[$clau] = $true
        $sol = @(_SolapamentsDeContenidor $form)
        if ($sol.Count -eq 0) { return }
        [System.Windows.Forms.MessageBox]::Show(
            ("A la pantalla '" + $clau + "' hi ha " + $sol.Count + " control(s) que es trepitgen:`n`n  " +
             (($sol | Select-Object -First 8) -join "`n  ") +
             "`n`nL'informe es genera igual; digues-ho perque ho arreglin."),
            'Pantalla mal col-locada', 'OK', 'Warning') | Out-Null
    } catch { }   # una comprovacio no pot impedir obrir una finestra
}

# La paleta de la marca viu a UiFinestra.ps1 (ja carregat aqui dalt): alla la
# comparteixen els DOS processos, i aquest modul no el pot carregar el de rutes.
# EL GUARD DE HEADLESS ES AQUI i no dins de la funcio: el tipus
# [System.Drawing.Color] es resol en compilar-ne el cos, abans de la primera
# linia (vegeu-hi el comentari).
if (-not $Script:HeadlessTest) { Initialize-BrandColors }

# Afegeix a $form una BANDA superior granat (Dock=Top) amb l'escut blanc,
# un titol i un subtitol opcional. Retorna el Panel (per si el qui crida hi vol
# afegir botons a la dreta). Es la capcalera comuna del redisseny; totes les
# pantalles l'han de fer servir per unificar l'aspecte.
#   S'ha d'afegir DESPRES dels controls posicionats en absolut (com fan els
#   Dock=Top/Bottom) perque no els desplaci.
function _AddBrandHeader($form, [string]$title, [string]$subtitle, [int]$height = 56) {
    $band = New-Object System.Windows.Forms.Panel
    $band.Dock = 'Top'
    $band.Height = $height
    $band.BackColor = $Script:BrandMaroon
    $xText = 18
    if ($null -ne $Script:EscutBlanc) {
        $escH = [int]($height - 22); if ($escH -lt 18) { $escH = 18 }
        $escW = [int]([double]$Script:EscutBlanc.Width / $Script:EscutBlanc.Height * $escH)
        $pic = New-Object System.Windows.Forms.PictureBox
        $pic.Size = New-Object System.Drawing.Size($escW, $escH)
        $pic.Location = New-Object System.Drawing.Point(16, [int](($height - $escH) / 2))
        $pic.SizeMode = 'Zoom'
        $pic.BackColor = [System.Drawing.Color]::Transparent
        $pic.Image = $Script:EscutBlanc
        [void]$band.Controls.Add($pic)
        $sep = New-Object System.Windows.Forms.Panel
        $sep.Size = New-Object System.Drawing.Size(1, [int]($height - 24))
        $sep.Location = New-Object System.Drawing.Point((16 + $escW + 12), 12)
        $sep.BackColor = [System.Drawing.Color]::FromArgb(206, 138, 148)
        [void]$band.Controls.Add($sep)
        $xText = 16 + $escW + 24
    }
    $lblT = New-Object System.Windows.Forms.Label
    $lblT.Text = $title
    $lblT.ForeColor = [System.Drawing.Color]::White
    $lblT.Font = New-Object System.Drawing.Font('Segoe UI', 14, [System.Drawing.FontStyle]::Bold)
    $lblT.AutoSize = $true
    $lblT.BackColor = [System.Drawing.Color]::Transparent
    if ([string]::IsNullOrWhiteSpace($subtitle)) {
        $lblT.Location = New-Object System.Drawing.Point($xText, [int](($height - 26) / 2))
        [void]$band.Controls.Add($lblT)
    } else {
        $lblT.Location = New-Object System.Drawing.Point($xText, 7)
        [void]$band.Controls.Add($lblT)
        $lblS = New-Object System.Windows.Forms.Label
        $lblS.Text = $subtitle
        $lblS.ForeColor = [System.Drawing.Color]::FromArgb(232, 210, 215)
        $lblS.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Regular)
        $lblS.AutoSize = $true
        $lblS.BackColor = [System.Drawing.Color]::Transparent
        $lblS.Location = New-Object System.Drawing.Point(($xText + 2), 33)
        [void]$band.Controls.Add($lblS)
    }
    [void]$form.Controls.Add($band)
    return $band
}

# Barra de PASSOS del wizard (1 Tipus · 2 Dades · 3 Deficiencies · 4 Conclusions).
# Es un Panel Dock=Top; el pas actiu ($active, 1..4) surt en granat i negreta.
# S'ha d'afegir ABANS de la banda (perque la banda quedi a dalt de tot).
function _AddStepBar($form, [int]$active) {
    $bar = New-Object System.Windows.Forms.Panel
    $bar.Dock = 'Top'
    $bar.Height = 34
    $bar.BackColor = [System.Drawing.Color]::White
    # El pas de les FOTOS nomes surt a la barra quan l'informe es d'una visita
    # d'inspeccio (Fotos.ps1): l'assistent ho diu amb $Script:PassosAmbFotos.
    $steps = @('Tipus', 'Dades', 'Deficiències', 'Conclusions')
    if ($Script:PassosAmbFotos) { $steps += 'Fotos' }
    $fA = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    $fI = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Regular)
    $granat = $Script:BrandMaroon
    $idle   = [System.Drawing.Color]::FromArgb(140, 148, 158)
    $bar.Tag = @{ Steps=$steps; Active=$active; FA=$fA; FI=$fI; Granat=$granat; Idle=$idle }
    $bar.add_Paint({
        param($s, $e)
        $t = $s.Tag
        $g = $e.Graphics
        $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
        $rc = $s.ClientRectangle
        $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(214, 219, 225))
        $g.DrawLine($pen, 0, ($rc.Height - 1), $rc.Width, ($rc.Height - 1)); $pen.Dispose()
        $fl = [System.Windows.Forms.TextFormatFlags]::NoPadding
        $x = 16
        $nPassos = @($t.Steps).Count
        for ($i = 0; $i -lt $nPassos; $i++) {
            $isA = (($i + 1) -eq $t.Active)
            $f = if ($isA) { $t.FA } else { $t.FI }
            $col = if ($isA) { $t.Granat } else { $t.Idle }
            $txt = [string]($i + 1) + '  ' + $t.Steps[$i]
            $sz = [System.Windows.Forms.TextRenderer]::MeasureText($g, $txt, $f, [System.Drawing.Size]::Empty, $fl)
            [System.Windows.Forms.TextRenderer]::DrawText($g, $txt, $f, (New-Object System.Drawing.Point($x, 9)), $col, $fl)
            $x += $sz.Width + 10
            if ($i -lt ($nPassos - 1)) {
                [System.Windows.Forms.TextRenderer]::DrawText($g, ([string][char]0x203A), $t.FI, (New-Object System.Drawing.Point($x, 9)), $t.Idle, $fl)
                $x += 18
            }
        }
    })
    [void]$form.Controls.Add($bar)
    return $bar
}

# Filtre desplegable de SELECCIO MULTIPLE (WinForms no en te de natiu): un boto
# que sembla un desplegable i, en clicar-lo, obre un menu amb items marcables
# (checkbox). El menu no es tanca en marcar (nomes en clicar fora / Escape).
# Retorna @{ Button; Menu; GetSelected } on GetSelected torna l'array de textos
# marcats (buit = cap filtre = totes les files passen). $onChange es crida a
# cada canvi. S'afegeix a $parent a la posicio i amplada donades.
function _MakeMultiFilter($parent, [int]$x, [int]$y, [int]$width, [string]$allLabel, $options, [scriptblock]$onChange) {
    $btn = New-Object System.Windows.Forms.Button
    $btn.FlatStyle = 'Flat'
    $btn.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(180, 180, 180)
    $btn.BackColor = [System.Drawing.Color]::White
    $btn.TextAlign = 'MiddleLeft'
    $btn.Padding = New-Object System.Windows.Forms.Padding(6, 0, 4, 0)
    $btn.Font = New-Object System.Drawing.Font('Segoe UI', 9)
    $btn.Location = New-Object System.Drawing.Point($x, $y)
    $btn.Size = New-Object System.Drawing.Size($width, 24)

    $menu = New-Object System.Windows.Forms.ContextMenuStrip
    # No tancar el menu en marcar un item (per poder-ne triar diversos).
    $menu.add_Closing({
        param($s, $e)
        if ($e.CloseReason -eq [System.Windows.Forms.ToolStripDropDownCloseReason]::ItemClicked) { $e.Cancel = $true }
    }.GetNewClosure())

    $arrow = [char]0x25BE   # ▾
    $refresh = {
        $sel = @()
        foreach ($it in $menu.Items) { if ($it.Checked) { $sel += [string]$it.Text } }
        $txt = if ($sel.Count -eq 0) { $allLabel } elseif ($sel.Count -le 2) { ($sel -join ', ') } else { ('' + $sel.Count + ' triats') }
        _PosaIcona $btn ([string]$arrow) ($txt + '  ') -Despres
    }.GetNewClosure()

    foreach ($opt in $options) {
        $it = New-Object System.Windows.Forms.ToolStripMenuItem
        $it.Text = [string]$opt
        $it.CheckOnClick = $true
        $it.add_CheckedChanged({ & $refresh; if ($onChange) { & $onChange } }.GetNewClosure())
        [void]$menu.Items.Add($it)
    }
    $btn.add_Click({ $menu.Show($btn, (New-Object System.Drawing.Point(0, $btn.Height))) }.GetNewClosure())
    & $refresh
    [void]$parent.Controls.Add($btn)

    $getSel = {
        $s = @()
        foreach ($it in $menu.Items) { if ($it.Checked) { $s += [string]$it.Text } }
        return , ([string[]]$s)
    }.GetNewClosure()

    return @{ Button = $btn; Menu = $menu; GetSelected = $getSel }
}

# ----------------------------------------------------------------------------
# Graelles de llistat (DataGridView)
# ----------------------------------------------------------------------------
# Les pantalles "Editar base d'informes" (Informes.ps1) i "Controls periodics"
# (ControlsPeriodics.ps1) son totes dues un llistat amb cerca, filtres i ordre
# per capcalera. NO comparteixen un widget unic: les columnes, el criteri de
# filtratge i el d'ordenacio son massa diferents (l'una agrupa SEMPRE per
# activitat, l'altra ordena per data real i te una casella de seleccio), i un
# "constructor de graelles" generic acabaria sent mes complicat que les dues
# pantalles juntes. El que si compartim son les peces que estaven copiades
# literalment: la carcassa, la caixa de cerca i l'ordre per capcalera.

# Carcassa comuna d'una graella de llistat (nomes lectura de files, seleccio
# de fila sencera, sense capcaleres de fila). Les columnes les afegeix qui
# crida, DESPRES.
function _StyleListGrid($grid) {
    $grid.Dock = 'Fill'
    $grid.AllowUserToAddRows = $false
    $grid.AllowUserToDeleteRows = $false
    $grid.RowHeadersVisible = $false
    $grid.SelectionMode = 'FullRowSelect'
    $grid.MultiSelect = $false
    $grid.AutoSizeColumnsMode = 'None'
    $grid.BackgroundColor = [System.Drawing.Color]::White
}

# Etiqueta + caixa de cerca. Retorna el TextBox (el qui crida el llegeix des
# del seu $fill). $onChange es crida a cada tecla.
function _AddSearchBox($parent, [int]$x, [int]$y, [int]$width, [string]$labelText, [scriptblock]$onChange) {
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = $labelText
    $lbl.AutoSize = $true
    $lbl.Location = New-Object System.Drawing.Point($x, ($y + 3))
    [void]$parent.Controls.Add($lbl)

    $tb = New-Object System.Windows.Forms.TextBox
    $tb.Location = New-Object System.Drawing.Point(($x + 52), $y)
    $tb.Width = $width
    [void]$parent.Controls.Add($tb)
    if ($onChange) { $tb.add_TextChanged($onChange) }
    return $tb
}

# Pinta la fletxa d'ordenacio NOMES a la columna activa (WinForms no ho fa sol
# quan l'ordenacio es programatica).
function _SetSortGlyph($grid, [int]$colIdx, [bool]$asc) {
    foreach ($c in $grid.Columns) { $c.HeaderCell.SortGlyphDirection = [System.Windows.Forms.SortOrder]::None }
    if ($colIdx -lt 0 -or $colIdx -ge $grid.Columns.Count) { return }
    $grid.Columns[$colIdx].HeaderCell.SortGlyphDirection =
        if ($asc) { [System.Windows.Forms.SortOrder]::Ascending } else { [System.Windows.Forms.SortOrder]::Descending }
}

# Ordre per clic a la capcalera, en mode PROGRAMATIC: clicar una columna la
# tria com a columna d'ordre; tornar-hi a clicar alterna asc/desc. Desa l'estat
# a $state.SortColIdx / $state.SortAsc i despres crida $onSort (que ha de
# reomplir la graella). Les columnes amb index < $minCol i les de $skipCols
# no s'ordenen (caselles, botons).
#   IMPORTANT: qui cridi aixo ha de posar SortMode='Programmatic' a les
#   columnes ordenables, si no WinForms ordenaria pel seu compte.
function _EnableHeaderSort($grid, $state, [int]$minCol = 0, $skipCols = @(), [scriptblock]$onSort) {
    $grid.add_ColumnHeaderMouseClick({
        param($s, $e)
        if ($e.ColumnIndex -lt $minCol) { return }
        if ($skipCols -contains $e.ColumnIndex) { return }
        if ($state.SortColIdx -eq $e.ColumnIndex) { $state.SortAsc = (-not $state.SortAsc) }
        else { $state.SortColIdx = $e.ColumnIndex; $state.SortAsc = $true }
        _SetSortGlyph $grid $state.SortColIdx ([bool]$state.SortAsc)
        & $onSort
    }.GetNewClosure())
}

# NOTA: per al filtre de text lliure de les graelles NO hi ha cap helper nou
# aqui: ja existeix _TextMatches a Motor.ps1 (el fa servir tambe el cercador
# del TreeView de catalegs) i el reutilitzem. Els qui criden li passen el text
# de cerca JA net (.Trim()), que es el seu contracte.

# Codi C# (COM) del navegador de carpetes MODERN (IFileOpenDialog amb
# FOS_PICKFOLDERS): el diàleg estil Explorer amb barra d'adreça (on es pot
# enganxar la ruta), panell lateral d'unitats/xarxa i cerca. Es compila EN VIU
# el primer cop que es fa servir (mai en headless).
$Script:FolderPickerCSharp = @"
using System;
using System.Runtime.InteropServices;
namespace CornellaShell {
  [ComImport, ClassInterface(ClassInterfaceType.None), Guid("DC1C5A9C-E88A-4DDE-A5A1-60F82A20AEF7")]
  internal class FileOpenDialogRCW { }

  [ComImport, Guid("43826D1E-E718-42EE-BC55-A1E261C37BFE"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
  internal interface IShellItem {
    void BindToHandler(IntPtr pbc, ref Guid bhid, ref Guid riid, out IntPtr ppv);
    void GetParent(out IShellItem ppsi);
    void GetDisplayName(uint sigdnName, [MarshalAs(UnmanagedType.LPWStr)] out string ppszName);
    void GetAttributes(uint sfgaoMask, out uint psfgaoAttribs);
    void Compare(IShellItem psi, uint hint, out int piOrder);
  }

  [ComImport, Guid("42F85136-DB7E-439C-85F1-E4075D135FC8"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
  internal interface IFileDialog {
    [PreserveSig] int Show(IntPtr parent);
    void SetFileTypes(uint cFileTypes, IntPtr rgFilterSpec);
    void SetFileTypeIndex(uint iFileType);
    void GetFileTypeIndex(out uint piFileType);
    void Advise(IntPtr pfde, out uint pdwCookie);
    void Unadvise(uint dwCookie);
    void SetOptions(uint fos);
    void GetOptions(out uint fos);
    void SetDefaultFolder(IShellItem psi);
    void SetFolder(IShellItem psi);
    void GetFolder(out IShellItem ppsi);
    void GetCurrentSelection(out IShellItem ppsi);
    void SetFileName([MarshalAs(UnmanagedType.LPWStr)] string pszName);
    void GetFileName([MarshalAs(UnmanagedType.LPWStr)] out string pszName);
    void SetTitle([MarshalAs(UnmanagedType.LPWStr)] string pszTitle);
    void SetOkButtonLabel([MarshalAs(UnmanagedType.LPWStr)] string pszText);
    void SetFileNameLabel([MarshalAs(UnmanagedType.LPWStr)] string pszLabel);
    void GetResult(out IShellItem ppsi);
    void AddPlace(IShellItem psi, uint fdap);
    void SetDefaultExtension([MarshalAs(UnmanagedType.LPWStr)] string pszDefaultExtension);
    void Close(int hr);
    void SetClientGuid(ref Guid guid);
    void ClearClientData();
    void SetFilter(IntPtr pFilter);
  }

  public static class FolderPicker {
    [DllImport("shell32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
    private static extern void SHCreateItemFromParsingName(
      [MarshalAs(UnmanagedType.LPWStr)] string pszPath, IntPtr pbc,
      ref Guid riid, [MarshalAs(UnmanagedType.Interface)] out IShellItem ppv);

    public static string Pick(string initialPath, string title, IntPtr owner) {
      IFileDialog dlg = (IFileDialog)new FileOpenDialogRCW();
      uint opts;
      dlg.GetOptions(out opts);
      // FOS_PICKFOLDERS=0x20 | FOS_FORCEFILESYSTEM=0x40 | FOS_PATHMUSTEXIST=0x800
      dlg.SetOptions(opts | 0x20 | 0x40 | 0x800);
      if (!string.IsNullOrEmpty(title)) { try { dlg.SetTitle(title); } catch {} }
      if (!string.IsNullOrEmpty(initialPath)) {
        try {
          Guid iid = new Guid("43826D1E-E718-42EE-BC55-A1E261C37BFE");
          IShellItem item;
          SHCreateItemFromParsingName(initialPath, IntPtr.Zero, ref iid, out item);
          if (item != null) dlg.SetFolder(item);
        } catch {}
      }
      int hr = dlg.Show(owner);
      if (hr != 0) return "";   // S_OK=0; cancel·lat o error -> buit
      IShellItem res;
      dlg.GetResult(out res);
      string path;
      res.GetDisplayName(0x80058000u, out path);   // SIGDN_FILESYSPATH
      return path == null ? "" : path;
    }
  }
}
"@

# Obre el navegador de carpetes MODERN i retorna la ruta triada (o '' si es
# cancel·la). Compila el codi COM el primer cop. Si res falla (Windows molt
# antic, etc.) recorre al FolderBrowserDialog classic com a xarxa de seguretat.
function _PickFolderModern([string]$initialPath, [string]$title, $ownerForm) {
    try {
        if (-not ([System.Management.Automation.PSTypeName]'CornellaShell.FolderPicker').Type) {
            Add-Type -TypeDefinition $Script:FolderPickerCSharp -ErrorAction Stop
        }
        $owner = [IntPtr]::Zero
        if ($null -ne $ownerForm) { try { $owner = $ownerForm.Handle } catch { $owner = [IntPtr]::Zero } }
        return [string][CornellaShell.FolderPicker]::Pick($initialPath, $title, $owner)
    } catch {
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        if (-not [string]::IsNullOrWhiteSpace($title)) { $dlg.Description = $title }
        try { if (-not [string]::IsNullOrWhiteSpace($initialPath) -and (Test-Path -LiteralPath $initialPath)) { $dlg.SelectedPath = $initialPath } } catch { }
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { return [string]$dlg.SelectedPath }
        return ''
    }
}

# Fila d'una carpeta configurable: etiqueta + textbox + boto "..." (Explora, amb
# el navegador MODERN _PickFolderModern) + indicador d'estat en viu (Test-Path).
# Afegeix els controls a $parent i retorna @{ TextBox = ...; NextY = ... } per
# encadenar files. TOTS els selectors de carpeta del programa fan servir aquest
# format (pantalla Configuracio, Word a PDF...).
# $fileFilter (opcional): si s'indica (p. ex. 'Documents Word|*.docx;*.doc'),
# s'afegeix un SEGON boto que obre un dialeg de FITXERS, de manera que al mateix
# quadre s'hi pot posar una CARPETA o un DOCUMENT concret (ho fa servir Word a PDF).
function _AddConfigRow($parent, [int]$y, [string]$labelText, [string]$initialValue, [string]$fileFilter = '') {
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = $labelText
    $lbl.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $lbl.Location = New-Object System.Drawing.Point(14, $y)
    $lbl.AutoSize = $true
    [void]$parent.Controls.Add($lbl)
    $y += 20

    # Amb filtre de fitxer hi ha DOS botons (carpeta + document): el quadre es
    # fa una mica mes estret per encabir-los tots dos.
    $ambFitxer = (-not [string]::IsNullOrWhiteSpace($fileFilter))
    $tbWidth = if ($ambFitxer) { 386 } else { 432 }

    $tb = New-Object System.Windows.Forms.TextBox
    $tb.Location = New-Object System.Drawing.Point(14, $y)
    $tb.Size = New-Object System.Drawing.Size($tbWidth, 24)
    $tb.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $tb.Text = $initialValue
    [void]$parent.Controls.Add($tb)

    $btn = New-Object System.Windows.Forms.Button
    $btn.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    if ($ambFitxer) {
        $btn.Text = 'Carpeta'
        $btn.Location = New-Object System.Drawing.Point(404, ($y - 1))
        $btn.Size = New-Object System.Drawing.Size(58, 24)
    } else {
        $btn.Text = '...'
        $btn.Location = New-Object System.Drawing.Point(452, ($y - 1))
        $btn.Size = New-Object System.Drawing.Size(36, 24)
    }
    [void]$parent.Controls.Add($btn)

    if ($ambFitxer) {
        $btnFile = New-Object System.Windows.Forms.Button
        $btnFile.Text = 'Document'
        $btnFile.Location = New-Object System.Drawing.Point(466, ($y - 1))
        $btnFile.Size = New-Object System.Drawing.Size(70, 24)
        $btnFile.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
        [void]$parent.Controls.Add($btnFile)
        $btnFile.add_Click({
            $dlg = New-Object System.Windows.Forms.OpenFileDialog
            $dlg.Title = $labelText
            $dlg.Filter = $fileFilter
            $dlg.CheckFileExists = $true
            try {
                $cur = [string]$tb.Text
                if (-not [string]::IsNullOrWhiteSpace($cur)) {
                    if (Test-Path -LiteralPath $cur -PathType Container) { $dlg.InitialDirectory = $cur }
                    elseif (Test-Path -LiteralPath $cur) { $dlg.InitialDirectory = (Split-Path -Parent $cur) }
                }
            } catch { }
            if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $tb.Text = $dlg.FileName }
        }.GetNewClosure())
    }
    $y += 28

    $status = New-Object System.Windows.Forms.Label
    $status.Location = New-Object System.Drawing.Point(14, $y)
    $status.AutoSize = $true
    $status.Font = New-Object System.Drawing.Font('Segoe UI', 8.5, [System.Drawing.FontStyle]::Regular)
    [void]$parent.Controls.Add($status)
    $y += 22

    $refreshStatus = {
        $p = $tb.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($p)) {
            _TreuIcona $status
            $status.Text = "(buit: es fara servir el valor per defecte)"
            $status.ForeColor = [System.Drawing.Color]::Gray
            return
        }
        $ok = $false
        try { $ok = Test-Path -LiteralPath $p } catch { $ok = $false }
        if ($ok) {
            $esFitxer = $false
            try { $esFitxer = Test-Path -LiteralPath $p -PathType Leaf } catch { }
            $status.ForeColor = [System.Drawing.Color]::SeaGreen
            _PosaIcona $status ([string][char]0x2713) $(if ($esFitxer) { 'Document trobat' } else { 'Trobada' })
        } else {
            $status.ForeColor = [System.Drawing.Color]::DarkOrange
            _PosaIcona $status ([string][char]0x26A0) 'No trobada ara (es pot desar igualment)'
        }
    }.GetNewClosure()
    $tb.add_TextChanged($refreshStatus)
    & $refreshStatus

    $btn.add_Click({
        $sel = _PickFolderModern $tb.Text $labelText $parent
        if (-not [string]::IsNullOrWhiteSpace($sel)) { $tb.Text = $sel }
    }.GetNewClosure())

    return @{ TextBox = $tb; NextY = ($y + 8) }
}

# ----------------------------------------------------------------------------
# Editor d'ASSUMPTE + COS d'un correu
# ----------------------------------------------------------------------------
# Hi havia TRES pantalles gairebe iguals, amb les MATEIXES coordenades:
#
#   Invoke-EmailTextos            (EmailTextos.ps1)     textos del mobil
#   Invoke-ControlsCpEmailTextos  (ControlsCpEmail.ps1) avis de control periodic
#   Invoke-RecordatorisTextos     (Recordatoris.ps1)    text d'una campanya
#
# ~100 linies cadascuna per pintar el mateix: dues etiquetes, un quadre d'una
# linia, un de gran, una linia d'ajuda i tres botons. La regla del projecte ja hi
# era: un helper d'interficie que fan servir dues pantalles va a UiComuns.
#
# EL QUE DIFEREIX DE DEBO ES QUEDA A LA CRIDA, i son dues coses: QUE VOL DIR
# DESAR (una eina valida que el cos porti {REQUERIMENTS}, una altra escriu a
# %LOCALAPPDATA%, una altra a la configuracio d'una campanya) i QUE VOL DIR
# RESTAURAR (rellegir el fitxer desat, o tornar als valors de fabrica). Totes
# dues arriben com a scriptblock, aixi que aquesta funcio no sap res de cap eina.
#
# Diferencies que NO s'han conservat perque eren desviacio i no decisio: la de
# recordatoris tenia l'ajuda a SOTA del quadre gran (les altres dues, a sobre,
# que es on es llegeix abans d'escriure), la lletra Consolas en lloc de la del
# programa, i no normalitzava els salts de linia.
#
# ELS SALTS DE LINIA: el TextBox multilinia de WinForms nomes ensenya els salts
# com a CRLF, i els cossos es desen amb LF. Es normalitza en pintar i es desfa en
# desar, en UN sol lloc; abans cada pantalla ho havia de recordar (i la de
# recordatoris no ho feia).
#
# Torna $true si s'ha desat alguna vegada.
function Show-EditorAssumpteCos {
    param(
        [string]$TextFinestra,
        [string]$Titol,
        [string]$Subtitol,
        [string]$Ajuda,
        [string]$Assumpte,
        [string]$Cos,
        [string]$EtiquetaRestaurar = '',
        [scriptblock]$Restaurar = $null,
        [scriptblock]$Desa,
        # Els correus als TITULARS: sense text no diuen res i no porten cap adjunt.
        # Es diu, en lloc de desar-ho i tornar a posar l'original en silenci.
        [switch]$TextObligatori
    )

    # Hashtable i no una variable solta: les closures dels handlers copien els
    # VALORS dels locals, i un hashtable si que es captura per referencia (es la
    # trampa de .GetNewClosure() que ja hi ha documentada al CLAUDE.md).
    $estat = @{ Desat = $false }

    $form = _NewForm
    $form.Text = $TextFinestra
    $form.ClientSize = New-Object System.Drawing.Size(760, 620)
    $form.MinimumSize = New-Object System.Drawing.Size(620, 470)

    $lblA = New-Object System.Windows.Forms.Label
    $lblA.Text = 'Assumpte del correu:'
    $lblA.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $lblA.Location = New-Object System.Drawing.Point(16, 70)
    $lblA.AutoSize = $true
    [void]$form.Controls.Add($lblA)

    $tbA = New-Object System.Windows.Forms.TextBox
    $tbA.Location = New-Object System.Drawing.Point(16, 92)
    $tbA.Size = New-Object System.Drawing.Size(728, 24)
    $tbA.Anchor = 'Top, Left, Right'
    $tbA.Text = [string]$Assumpte
    [void]$form.Controls.Add($tbA)

    $lblC = New-Object System.Windows.Forms.Label
    $lblC.Text = 'Cos del correu:'
    $lblC.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $lblC.Location = New-Object System.Drawing.Point(16, 126)
    $lblC.AutoSize = $true
    [void]$form.Controls.Add($lblC)

    $lblH = New-Object System.Windows.Forms.Label
    $lblH.Text = [string]$Ajuda
    $lblH.Font = New-Object System.Drawing.Font('Segoe UI', 8, [System.Drawing.FontStyle]::Italic)
    $lblH.ForeColor = [System.Drawing.Color]::FromArgb(120, 128, 138)
    $lblH.Location = New-Object System.Drawing.Point(16, 146)
    $lblH.AutoSize = $false
    $lblH.Size = New-Object System.Drawing.Size(728, 16)
    $lblH.Anchor = 'Top, Left, Right'
    [void]$form.Controls.Add($lblH)

    $tbC = New-Object System.Windows.Forms.TextBox
    $tbC.Location = New-Object System.Drawing.Point(16, 166)
    $tbC.Size = New-Object System.Drawing.Size(728, 396)
    $tbC.Anchor = 'Top, Bottom, Left, Right'
    $tbC.Multiline = $true
    $tbC.ScrollBars = 'Vertical'
    $tbC.WordWrap = $true
    $tbC.AcceptsReturn = $true
    $tbC.Font = New-Object System.Drawing.Font('Segoe UI', 9.5)
    $tbC.Text = ([string]$Cos -replace "`r?`n", "`r`n")
    [void]$form.Controls.Add($tbC)

    # El boto de restaurar nomes hi es si qui crida sap restaurar (un $null a la
    # llista, _AddPeuBotons se'l salta).
    $specRest = $null
    if ($null -ne $Restaurar -and -not [string]::IsNullOrWhiteSpace($EtiquetaRestaurar)) {
        $specRest = @{ Nom = 'Rest'; Text = [string]$EtiquetaRestaurar }
    }
    $peu = _AddPeuBotons $form @(@{ Nom = 'Enrere'; Text = (_TxtEnrere) }, $specRest) @(
        @{ Nom = 'Desar'; Text = 'Desar'; Estil = 'primari' }) 578 -Ancorat
    $btnBack = $peu.Enrere; $btnRest = $peu.Rest; $btnSave = $peu.Desar

    if ($null -ne $Restaurar -and -not [string]::IsNullOrWhiteSpace($EtiquetaRestaurar)) {
        $btnRest.add_Click({
            $nou = & $Restaurar
            if ($null -eq $nou) { return }
            $tbA.Text = [string]$nou['assumpte']
            $tbC.Text = ([string]$nou['cos'] -replace "`r?`n", "`r`n")
        }.GetNewClosure())
    }

    [void](_AddBrandHeader $form $Titol $Subtitol)

    $btnBack.add_Click({ $form.Close() }.GetNewClosure())
    $estat.Text = [string]$tbA.Text + "`0" + [string]$tbC.Text   # el que hi ha desat
    $desaText = {
        $valors = [ordered]@{
            assumpte = [string]$tbA.Text
            cos      = ([string]$tbC.Text -replace "`r`n", "`n")
        }
        if ($TextObligatori -and ([string]::IsNullOrWhiteSpace($valors['assumpte']) -or [string]::IsNullOrWhiteSpace($valors['cos']))) {
            [System.Windows.Forms.MessageBox]::Show(("Aquest correu va als titulars i no pot anar sense assumpte o sense text. No s'ha desat."), $TextFinestra, 'OK', 'Warning') | Out-Null
            return
        }
        if (& $Desa $valors) { $estat.Desat = $true; $estat.Text = [string]$tbA.Text + "`0" + [string]$tbC.Text }
    }.GetNewClosure()
    $btnSave.add_Click({ & $desaText }.GetNewClosure())
    # Enrere (o la X) amb canvis: es pregunta, com a l'editor de catalegs.
    $form.add_FormClosing({
        param($s, $e)
        if (([string]$tbA.Text + "`0" + [string]$tbC.Text) -ceq $estat.Text) { return }
        $q = [System.Windows.Forms.MessageBox]::Show('Hi ha canvis sense desar. Vols desar-los?', $TextFinestra, 'YesNoCancel', 'Warning')
        if ($q -eq 'No') { return }
        if ($q -eq 'Yes') { & $desaText }
        # Cancel·lar, o un desat que no ha anat be: la finestra es queda.
        if (([string]$tbA.Text + "`0" + [string]$tbC.Text) -cne $estat.Text) { $e.Cancel = $true }
    }.GetNewClosure())

    [void]$form.ShowDialog()
    $form.Dispose()
    return $estat.Desat
}

# ----------------------------------------------------------------------------
# Finestra de progres amb Cancel.lar
# ----------------------------------------------------------------------------
# La carcassa era IDENTICA -23 linies, fins a les coordenades- a "Enviar correu
# (esborranys)" (ControlsCpEmail.ps1) i a "Generar informes" (ControlsPeriodics.ps1):
# nomes canviava el titol de la finestra.
#
# El que en fa una peca i no una copia mes es que el detall delicat es aqui: el
# hashtable $cancel -hashtable i no una variable solta, perque les closures dels
# handlers copien els VALORS dels locals- i el FormClosing, que impedeix tancar
# la finestra mentre la tanda corre i ho converteix en una cancel.lacio. Fer-ho
# malament no dona un error, deixa el programa penjat.
#
# NO hi entren les altres dues finestres amb Cancel.lar: "Copiar informes"
# (Informes.ps1) comenca en marquee i passa a continua a mig cami despres d'una
# confirmacio, i la de "Word a PDF" (PdfSignar.ps1) es d'una altra mida i porta
# la seva propia comptabilitat. Son parents, no la mateixa finestra.
#
# Torna @{ Form; Label; Bar; Cancel }. El crider mou $r.Bar.Value i $r.Label.Text,
# mira $r.Cancel.Flag a cada volta i, en acabar, ha de fer
# $r.Cancel.Running = $false abans de $r.Form.Close().
function Show-ProgresCancel([string]$titol, [int]$maxim) {
    $cancel = @{ Flag = $false; Running = $true }

    $form = _NewForm
    $form.Text = [string]$titol
    $form.Size = New-Object System.Drawing.Size(560, 170)
    $form.FormBorderStyle = 'FixedDialog'; $form.MaximizeBox = $false

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = New-Object System.Drawing.Point(20, 18); $lbl.Size = New-Object System.Drawing.Size(510, 40)
    $lbl.Text = 'Preparant...'
    $form.Controls.Add($lbl)

    $bar = New-Object System.Windows.Forms.ProgressBar
    $bar.Location = New-Object System.Drawing.Point(20, 66); $bar.Size = New-Object System.Drawing.Size(510, 22)
    $bar.Style = 'Continuous'; $bar.Minimum = 0; $bar.Maximum = [Math]::Max(1, $maxim)
    $form.Controls.Add($bar)

    $btnCancel = (_AddPeuBotons $form @(@{ Nom = 'Cancel'; Text = ('Cancel' + [char]0x00B7 + 'lar') }) @() 96).Cancel
    $btnCancel.add_Click({ $cancel.Flag = $true }.GetNewClosure())

    # LA X VAL COM A "CANCEL.LA LA TANDA", PERO NOMES LA X.
    #
    # Abans aqui hi havia "if ($cancel.Running) { $e.Cancel = $true }" a seques,
    # i el CloseReason no es mirava. Un FormClosing que cancel.la TOTS els
    # motius no nomes atura la X: atura tambe ApplicationExitCall (sortir del
    # programa) i WindowsShutDown (apagar l'ordinador). O sigui que, mentre una
    # tanda corria, el programa NO ES PODIA TANCAR i Windows no es podia apagar
    # -i des de fora aixo es veu com que "no em deixa sortir".
    # La bandera es posa igualment en tots els casos: si ens estan tancant, la
    # tanda s'ha d'aturar; el que no es fa es impedir-ho.
    $form.add_FormClosing({
        param($s, $e)
        if ($cancel.Running) {
            $cancel.Flag = $true
            if ($e.CloseReason -eq [System.Windows.Forms.CloseReason]::UserClosing) { $e.Cancel = $true }
        }
    }.GetNewClosure())
    # LLIGADA A LA FINESTRA QUE L'HA OBERTA, i sense boto propi a la barra de
    # tasques. Sense Owner son DUES finestres de primer nivell: la graella (que
    # segueix oberta i modal) i aquesta. Llavors la barra de tasques ensenya
    # DOS botons del programa i, clicant el de la graella -que la modal te
    # inhabilitada-, Windows no hi pot anar i ho diu PARPELLEJANT la finestra i
    # posant el boto en taronja. Amb Owner, el parell es comporta com una sola
    # finestra i el boto es el del pare.
    $pare = [System.Windows.Forms.Form]::ActiveForm
    if ($null -ne $pare -and $pare -ne $form) {
        $form.Owner = $pare
        $form.ShowInTaskbar = $false
    }
    $form.Show()
    [System.Windows.Forms.Application]::DoEvents()

    return @{ Form = $form; Label = $lbl; Bar = $bar; Cancel = $cancel }
}

# ----------------------------------------------------------------------------
# LA FITXA D'AJUDA D'UN REQUERIMENT
# ----------------------------------------------------------------------------
# El boto d'informacio del Pas 3 i la finestra que obre. Viuen aqui i no a
# SeleccioItems.ps1 perque no son del Pas 3: son "ensenyar una fitxa d'ajuda", i
# l'editor de catalegs tambe la vol per previsualitzar el que s'hi acaba
# d'escriure. Si es quedessin alla, la segona pantalla en faria una copia -que
# es exactament com van neixer les tres copies d'escriure una linia de cataleg.

# La icona (i) de 16x16 es DIBUIXA, no es un fitxer.
#
# Un .png al repositori voldria dir un binari que ningu no pot revisar en un
# diff, que s'ha de refer a ma si canvia el color de la casa i que cal recordar
# d'empaquetar. Son quatre linies de GDI+ i el color surt de $Script:BrandMaroon
# i prou.
#
# L'INDEX 0 ES UNA IMATGE BUIDA a posta: un TreeView amb ImageList pinta la
# imatge 0 a TOTS els nodes que no en demanen cap altra. Amb un buit a l'index 0
# i la (i) a l'1, els requeriments sense fitxa surten nets i -com que l'espai
# queda reservat igual- els titols de tots els nodes segueixen alineats.
function _AjudaImageList {
    $il = New-Object System.Windows.Forms.ImageList
    $il.ImageSize = New-Object System.Drawing.Size(16, 16)
    $il.ColorDepth = 'Depth32Bit'

    $buit = New-Object System.Drawing.Bitmap 16, 16
    $il.Images.Add($buit)

    $bmp = New-Object System.Drawing.Bitmap 16, 16
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    try {
        $g.SmoothingMode = 'AntiAlias'
        $g.TextRenderingHint = 'AntiAliasGridFit'
        $blau = [System.Drawing.Color]::FromArgb(0, 102, 178)
        $pinzell = New-Object System.Drawing.SolidBrush $blau
        try { $g.FillEllipse($pinzell, 0, 0, 15, 15) } finally { $pinzell.Dispose() }
        $lletra = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
        $blanc = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)
        $fmt = New-Object System.Drawing.StringFormat
        $fmt.Alignment = 'Center'; $fmt.LineAlignment = 'Center'
        try {
            $rect = New-Object System.Drawing.RectangleF 0, 0, 16, 16
            $g.DrawString('i', $lletra, $blanc, $rect, $fmt)
        } finally { $lletra.Dispose(); $blanc.Dispose(); $fmt.Dispose() }
    } finally { $g.Dispose() }
    $il.Images.Add($bmp)

    return $il
}

$Script:AjudaImgBuida = 0
$Script:AjudaImgInfo  = 1

# Finestra de la fitxa: el titol del requeriment i les linies "Etiqueta: valor".
#
# El text va en un TextBox de nomes lectura i no en Labels: aixi es pot
# SELECCIONAR I COPIAR -que es la meitat de la gracia, enganxar la referencia de
# la norma al requeriment- i, si la fitxa es llarga, surt barra de desplacament
# en lloc de desbordar la finestra.
# $favorit: @{ Valor = [bool]; Canvia = { param([bool]$v) -> [bool] desat } }
# (Get-OpcioFavorit, CatalegFavorits.ps1), o $null. Si hi es, la finestra
# porta la casella «Favorit» al costat del titol: es el lloc "discret" que va
# proposar l'usuari per marcar un requeriment. Si no s'ha pogut desar, la
# casella torna on era.
function Show-Ajuda([string]$titol, $ajuda, $owner = $null, $favorit = $null) {
    $linies = @(Format-AjudaLinies $ajuda)
    if ($linies.Count -eq 0) { return }

    $form = _NewForm
    $form.Text = 'Quan s''ha de requerir'
    $form.Size = New-Object System.Drawing.Size(660, 460)
    $form.MinimumSize = New-Object System.Drawing.Size(460, 300)

    $lblTitol = New-Object System.Windows.Forms.Label
    $lblTitol.Text = [string]$titol
    $lblTitol.Location = New-Object System.Drawing.Point(14, 14)
    $lblTitol.Size = New-Object System.Drawing.Size(620, 40)
    $lblTitol.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
    $lblTitol.Anchor = 'Top, Left, Right'
    $form.Controls.Add($lblTitol)

    if ($null -ne $favorit) {
        $lblTitol.Width = 480
        $chkImp = New-Object System.Windows.Forms.CheckBox
        $chkImp.Text = 'Favorit'
        $chkImp.AutoSize = $true
        $chkImp.Location = New-Object System.Drawing.Point(530, 18)
        $chkImp.Anchor = 'Top, Right'
        $chkImp.Checked = [bool]$favorit.Valor
        $chkImp.ForeColor = [System.Drawing.Color]::FromArgb(192, 0, 0)
        $estatImp = @{ Busy = $false }
        $canvia = $favorit.Canvia
        $chkImp.add_CheckedChanged({
            if ($estatImp.Busy) { return }
            if (-not [bool](& $canvia $chkImp.Checked)) {
                $estatImp.Busy = $true
                $chkImp.Checked = -not $chkImp.Checked
                $estatImp.Busy = $false
            }
        }.GetNewClosure())
        $form.Controls.Add($chkImp)
    }

    $tb = New-Object System.Windows.Forms.TextBox
    $tb.Multiline = $true
    $tb.ReadOnly = $true
    $tb.ScrollBars = 'Vertical'
    $tb.BackColor = [System.Drawing.Color]::White
    $tb.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Regular)
    $tb.Location = New-Object System.Drawing.Point(14, 60)
    $tb.Size = New-Object System.Drawing.Size(620, 310)
    $tb.Anchor = 'Top, Bottom, Left, Right'
    # Una linia en blanc entre camps: son cinc blocs de text, no una llista.
    $tb.Text = ($linies -join ([Environment]::NewLine + [Environment]::NewLine))
    $tb.Select(0, 0)
    $form.Controls.Add($tb)

    # OBRIR EL TEXT CONSOLIDAT de la norma. Es el motiu de tenir l'enllac: quan
    # el criteri no resol el dubte, el pas seguent es llegir l'article, i haver
    # d'anar a buscar-lo al cercador del BOE o del Portal Juridic es justament el
    # que fa que no s'hi vagi. Nomes surt si la fitxa en porta: no totes en
    # poden tenir -una ordenança municipal o una norma UNE no tenen permalink-.
    $urlNorma = if ($null -eq $ajuda) { '' } else { [string]$ajuda.Enllac }
    $specNorma = $null
    if (-not [string]::IsNullOrWhiteSpace($urlNorma)) {
        $specNorma = @{ Nom = 'Norma'; Text = 'Obre la norma'; Icona = [System.Char]::ConvertFromUtf32(0x1F517); Clic = {
            # Start-Process amb l'URL obre el navegador per defecte. Dins d'un
            # try: si el sistema no te cap navegador associat, val mes no fer res
            # que rebentar la finestra d'ajuda.
            try { Start-Process $urlNorma } catch { }
        }.GetNewClosure() }
    }
    # EL PDF DESAT de la norma (eina Normativa, local\normativa): nomes si la
    # carpeta ja el te. Obre la copia local, que es llegeix sense connexio i es
    # la mateixa versio que hi havia el dia que es va baixar.
    $pdfNorma = if ($null -eq $ajuda) { '' } else { [string](Get-NormativaPdfDeText ([string]$ajuda.Norma)) }
    $specPdf = $null
    if ($pdfNorma) {
        $specPdf = @{ Nom = 'Pdf'; Text = 'Obre el PDF desat'; Icona = [System.Char]::ConvertFromUtf32(0x1F4C4); Clic = {
            [void](Open-PerUsuari $pdfNorma)
        }.GetNewClosure() }
    }
    # Tanca es l'unica sortida: Intro i Esc.
    $peu = _AddPeuBotons $form @(
        @{ Nom = 'Tanca'; Text = 'Tanca'; Resultat = 'OK'; Intro = $true; Esc = $true }, $specNorma, $specPdf) @() 382 -Ancorat
    if ($null -ne $specNorma) {
        $darrer = if ($null -ne $specPdf) { $peu.Pdf } else { $peu.Norma }
        $lblUrl = New-Object System.Windows.Forms.Label
        $lblUrl.Text = $urlNorma
        $lblUrl.Location = New-Object System.Drawing.Point(($darrer.Right + 10), 389)
        $lblUrl.Size = New-Object System.Drawing.Size(([Math]::Max(40, [int]$form.ClientSize.Width - $darrer.Right - 25)), 18)
        $lblUrl.AutoEllipsis = $true
        $lblUrl.ForeColor = [System.Drawing.Color]::DimGray
        $lblUrl.Anchor = 'Bottom, Left'
        $form.Controls.Add($lblUrl)
    }

    if ($null -ne $owner) { [void]$form.ShowDialog($owner) } else { [void]$form.ShowDialog() }
}
