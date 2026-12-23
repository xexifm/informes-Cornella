#requires -Version 5.1
<#
.SYNOPSIS
  Que una finestra HI CAPIGA sempre: scroll vertical i ajust a la pantalla.

.DESCRIPTION
  Problema real: en una pantalla mes baixa (el PC de casa, o el Windows amb
  escalat al 125%), diverses pantalles del programa son MES ALTES que l'area de
  treball. Llavors la part de baix -que es on van els botons Enrere/Seguent- no
  es pot veure ni arribar-hi: la finestra no es pot encongir perque te
  MinimumSize, i el que sobresurt queda fora de la pantalla.

  Aixo es arregla en DOS temps, i calen tots dos:

    1. AutoScroll a TOTES les finestres: si s'encongeixen i algun control queda
       per sota, surt la barra VERTICAL i s'hi arriba. Es deixa que el WinForms
       calculi sol la zona a recorrer, aixi una graella Dock='Fill' segueix
       encongint-se com sempre en lloc d'estrenar una barra que no calia.

    2. Nomes quan la finestra NO hi cap: encongir-la fins a l'area i, ABANS,
       BAIXAR-NE EL MinimumSize -si no, el Windows es nega a encongir-la-. En
       aquest cas s'hi fixa AutoScrollMinSize = l'alcada de DISSENY, que es
       l'unica manera de garantir que s'arriba a tot el que hi havia, tambe al
       que estigui ancorat a baix (que si no puja i es comprimeix). L'amplada es
       deixa a 0: els controls ancorats a la dreta ja s'estrenyen sols i posar-hi
       l'amplada de disseny trauria una barra HORITZONTAL que no cal.

  NO ES CARREGA RES EN AQUEST FITXER: nomes defineix funcions. Es a posta,
  perque el fan servir DOS PROCESSOS -el programa (via UiComuns.ps1) i el
  planificador de rutes (rutes/Ruta.ps1, que no carrega UiComuns perque aquell
  si que te efectes en carregar-se: AppUserModelID, icona...)-. Un modul amb
  efectes no es pot compartir entre processos sense arrossegar-los.
#>

# ----------------------------------------------------------------------------
# La DECISIO es pura: rebre mides i tornar què s'ha d'aplicar. Es prova a Linux.
# ----------------------------------------------------------------------------
# Entrada: la mida que vol la finestra, el seu MinimumSize i l'area de treball
# de la pantalla (la de debo, sense la barra de tasques).
# Sortida: @{ W; H; MinW; MinH; X; Y; Cal } -Cal = $false si ja hi cabia i no
# s'ha de tocar res-.
#
# Regles:
#   - el MinimumSize no pot passar de l'area: si hi passa, el Windows no deixa
#     encongir la finestra i tot plegat no serveix;
#   - la mida es retalla a l'area;
#   - i la posicio es corre perque la finestra quedi SENCERA a dins (una finestra
#     centrada que sobresurt per baix tambe sobresurt per dalt, i llavors ni la
#     barra de titol es pot agafar).
function _MidaFinestraDinsPantalla([int]$w, [int]$h, [int]$minW, [int]$minH,
                                   [int]$x, [int]$y,
                                   [int]$areaX, [int]$areaY, [int]$areaW, [int]$areaH) {
    $nMinW = if ($minW -gt $areaW) { $areaW } else { $minW }
    $nMinH = if ($minH -gt $areaH) { $areaH } else { $minH }
    $nW = if ($w -gt $areaW) { $areaW } else { $w }
    $nH = if ($h -gt $areaH) { $areaH } else { $h }
    if ($nW -lt $nMinW) { $nW = $nMinW }
    if ($nH -lt $nMinH) { $nH = $nMinH }

    $nX = $x
    $nY = $y
    if (($nX + $nW) -gt ($areaX + $areaW)) { $nX = $areaX + $areaW - $nW }
    if (($nY + $nH) -gt ($areaY + $areaH)) { $nY = $areaY + $areaH - $nH }
    if ($nX -lt $areaX) { $nX = $areaX }
    if ($nY -lt $areaY) { $nY = $areaY }

    return @{
        W = $nW; H = $nH; MinW = $nMinW; MinH = $nMinH; X = $nX; Y = $nY
        Cal = (($nW -ne $w) -or ($nH -ne $h) -or ($nMinW -ne $minW) -or
               ($nMinH -ne $minH) -or ($nX -ne $x) -or ($nY -ne $y))
    }
}

# ----------------------------------------------------------------------------
# L'APLICACIO (WinForms). Es crida des del Shown, quan la disposicio ja es
# definitiva: abans, el ClientSize encara pot canviar.
# ----------------------------------------------------------------------------
# L'alcada de DISSENY es la que te la finestra en obrir-se, ABANS de retallar-la:
# es la que ha de poder recorrer la barra de desplacament.
# ----------------------------------------------------------------------------
# CAP FINESTRA DEL PROGRAMA PENJADA D'UNA FINESTRA D'UN ALTRE PROGRAMA
# ----------------------------------------------------------------------------
# L'usuari (novembre 2026, amb un video): clica la carpeta de l'explorador i
# aquesta s'activa un instant, pero es queda DARRERE del menu, i el menu torna a
# ser l'actiu en menys d'un quart de segon; "no em deixa fer res a la carpeta
# fins que no tanqui el programa" i el programa "ressalta en vermell" a la barra.
# Es el comportament d'una finestra que te l'explorador com a PROPIETARI: el
# Windows la manté sempre per sobre del seu propietari i els dos fils comparteixen
# l'entrada (el teclat i el focus).
# Com hi pot arribar: ShowDialog() i MessageBox.Show() sense propietari agafen
# la FINESTRA ACTIVA del moment (GetActiveWindow). Normalment es una del mateix
# programa o cap, pero si l'entrada del programa esta enganxada a la d'un altre
# (una sola finestra penjada d'una altra n'hi ha prou), pot ser la de
# l'explorador, i a partir d'aqui cada finestra nova s'hi torna a penjar.
# El remei: en obrir-se, cada finestra mira el seu propietari i, si es d'un
# altre proces, es DESPENJA (GWL_HWNDPARENT = 0). Sense cap finestra penjada,
# l'entrada es desenganxa i la cadena es trenca. I s'apunta a
# %LOCALAPPDATA%\InformesCornella\finestres-log.txt, amb el programa i la
# finestra de qui penjava: si torna a passar, aquell fitxer diu d'on ve.
function _FinestresWin32 {
    if ('CornellaApp.Propietari' -as [type]) { return $true }
    try {
        Add-Type -Namespace CornellaApp -Name Propietari -MemberDefinition @"
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern System.IntPtr GetWindow(System.IntPtr hWnd, uint uCmd);
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint pid);
[System.Runtime.InteropServices.DllImport("user32.dll", EntryPoint = "SetWindowLong")] public static extern int SetWindowLong32(System.IntPtr hWnd, int nIndex, int dwNewLong);
[System.Runtime.InteropServices.DllImport("user32.dll", EntryPoint = "SetWindowLongPtr")] public static extern System.IntPtr SetWindowLongPtr64(System.IntPtr hWnd, int nIndex, System.IntPtr dwNewLong);
[System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)] public static extern int GetWindowText(System.IntPtr hWnd, System.Text.StringBuilder s, int n);
[System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)] public static extern int GetClassName(System.IntPtr hWnd, System.Text.StringBuilder s, int n);
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool IsWindowEnabled(System.IntPtr hWnd);
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool EnableWindow(System.IntPtr hWnd, bool enable);
[System.Runtime.InteropServices.DllImport("user32.dll", EntryPoint = "SetWindowsHookExW")] static extern System.IntPtr SetWindowsHookEx(int id, GanxoProc p, System.IntPtr modul, uint fil);
[System.Runtime.InteropServices.DllImport("user32.dll")] static extern System.IntPtr CallNextHookEx(System.IntPtr h, int n, System.IntPtr w, System.IntPtr l);
[System.Runtime.InteropServices.DllImport("user32.dll")] static extern bool GetWindowRect(System.IntPtr h, out Marc r);
[System.Runtime.InteropServices.DllImport("user32.dll")] static extern bool SetWindowPos(System.IntPtr h, System.IntPtr despres, int x, int y, int w, int a, uint flags);
[System.Runtime.InteropServices.DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
public delegate System.IntPtr GanxoProc(int n, System.IntPtr w, System.IntPtr l);
public struct Marc { public int L, T, R, B; }
static GanxoProc _ganxo;
static Marc _area;
// Un avis de l'aplicacio (classe #32770) que s'activa fora de l'area: al mig d'ella.
static System.IntPtr Ganxo(int n, System.IntPtr w, System.IntPtr l) {
    try {
        if (n == 5) {   // HCBT_ACTIVATE: just abans de veure's
            System.Text.StringBuilder c = new System.Text.StringBuilder(64);
            GetClassName(w, c, 64);
            Marc r;
            if (c.ToString() == "#32770" && GetWindowRect(w, out r)) {
                int x, y;
                if (Recol(r, _area, out x, out y)) { SetWindowPos(w, System.IntPtr.Zero, x, y, 0, 0, 0x0015); }
            }
        }
    } catch { }
    return CallNextHookEx(System.IntPtr.Zero, n, w, l);
}
public static bool Recol(Marc r, Marc a, out int x, out int y) {
    int mx = r.L + (r.R - r.L) / 2, my = r.T + (r.B - r.T) / 2;
    x = System.Math.Max(a.L, a.L + ((a.R - a.L) - (r.R - r.L)) / 2);
    y = System.Math.Max(a.T, a.T + ((a.B - a.T) - (r.B - r.T)) / 2);
    return !(mx >= a.L && mx < a.R && my >= a.T && my < a.B);
}
public static void AreaAvisos(int x, int y, int w, int h) {
    Marc a; a.L = x; a.T = y; a.R = x + w; a.B = y + h; _area = a;
    if (_ganxo == null) { _ganxo = Ganxo; SetWindowsHookEx(5, _ganxo, System.IntPtr.Zero, GetCurrentThreadId()); }
}
public static void Despenja(System.IntPtr h) {
    if (System.IntPtr.Size == 8) { SetWindowLongPtr64(h, -8, System.IntPtr.Zero); } else { SetWindowLong32(h, -8, 0); }
}
"@ -ErrorAction Stop
        return $true
    } catch { return $false }
}

# Cal despenjar? Nomes si hi ha propietari i es d'un ALTRE proces. PURA.
function _CalDespenjar([int64]$ownerHwnd, [int]$ownerPid, [int]$elMeuPid) {
    return ($ownerHwnd -ne 0 -and $ownerPid -gt 0 -and $ownerPid -ne $elMeuPid)
}

function _DesenganxaPropietariAlie($f) {
    if ($null -eq $f) { return }
    try {
        if (-not (_FinestresWin32)) { return }
        $h = $f.Handle
        $own = [CornellaApp.Propietari]::GetWindow($h, 4)   # GW_OWNER
        if ($own -eq [System.IntPtr]::Zero) { return }
        $p = [uint32]0
        [void][CornellaApp.Propietari]::GetWindowThreadProcessId($own, [ref]$p)
        if (-not (_CalDespenjar ([int64]$own) ([int]$p) $PID)) { return }
        $tit = New-Object System.Text.StringBuilder 256; [void][CornellaApp.Propietari]::GetWindowText($own, $tit, 256)
        $cls = New-Object System.Text.StringBuilder 256; [void][CornellaApp.Propietari]::GetClassName($own, $cls, 256)
        $nom = ''; try { $nom = (Get-Process -Id ([int]$p) -ErrorAction Stop).ProcessName } catch { }
        [CornellaApp.Propietari]::Despenja($h)
        # Si el propietari havia quedat desactivat (un MessageBox penjat d'ell
        # el desactiva), se li torna l'entrada: no es cap finestra del programa.
        $desactivat = -not [CornellaApp.Propietari]::IsWindowEnabled($own)
        if ($desactivat) { [void][CornellaApp.Propietari]::EnableWindow($own, $true) }
        try {
            $base = [string]$env:LOCALAPPDATA
            if (-not [string]::IsNullOrWhiteSpace($base)) {
                $dir = Join-Path $base 'InformesCornella'
                if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
                Add-Content -LiteralPath (Join-Path $dir 'finestres-log.txt') -Encoding UTF8 -Value ('[' + (Get-Date).ToString('yyyy-MM-dd HH:mm:ss') + '] "' + [string]$f.Text + '" penjava de ' + $nom + ' (PID ' + $p + ', ' + $cls.ToString() + ' "' + $tit.ToString() + '")' + $(if ($desactivat) { '; estava DESACTIVADA i se li ha tornat' } else { '' }) + ': despenjada.')
            }
        } catch { }
    } catch { }
}

# ----------------------------------------------------------------------------
# DUES PANTALLES: TOT A LA MATEIXA (l'usuari, desembre 2026)
# ----------------------------------------------------------------------------
# "Estic treballant en una pantalla i de sobre em salta un avis a l'altra, o la
# seguent seccio em canvia de pantalla". El 'CenterScreen' del WinForms centra a
# la pantalla ON HI HA EL RATOLI en aquell moment, i un MessageBox sense finestra
# activa (entre dues pantalles de l'assistent, o amb l'usuari en un altre
# programa) surt a la PRINCIPAL.
#
# El remei: es recorda la pantalla de l'ultima finestra del programa (tambe si
# l'usuari l'arrossega), i la seguent s'hi obre. Els avisos i els dialegs
# d'arxiu els hi porta un ganxo WH_CBT NOMES D'AQUEST FIL (_FinestresWin32), que
# aixi val per als mes de 200 MessageBox sense tocar-ne cap. Es desa per
# ordinador (LOCALAPPDATA), o sigui que l'endema s'obre alla mateix. Si aquella
# pantalla ja no hi es (el portatil sol), tot com sempre.

# On va una finestra de $w x $h centrada dins d'una area. PURA.
function _CentreDArea([int]$w, [int]$h, [int]$ax, [int]$ay, [int]$aw, [int]$ah) {
    return @{ X = [int][math]::Max($ax, $ax + [math]::Floor(($aw - $w) / 2)); Y = [int][math]::Max($ay, $ay + [math]::Floor(($ah - $h) / 2)) }
}

function _PantallaFitxer {
    if ([string]::IsNullOrWhiteSpace([string]$env:LOCALAPPDATA)) { return '' }
    return [string](Join-Path (Join-Path $env:LOCALAPPDATA 'InformesCornella') 'pantalla.txt')
}

# El nom de la pantalla recordada ('' = cap).
function Get-PantallaPrograma {
    if ($null -eq $Script:PantallaPrograma) {
        $Script:PantallaPrograma = ''
        try { $p = _PantallaFitxer; if ($p -ne '' -and (Test-Path -LiteralPath $p)) { $Script:PantallaPrograma = ([System.IO.File]::ReadAllText($p)).Trim() } } catch { }
    }
    return [string]$Script:PantallaPrograma
}

function Set-PantallaPrograma([string]$nom) {
    if ($nom -eq (Get-PantallaPrograma)) { return }
    $Script:PantallaPrograma = $nom
    try {
        $p = _PantallaFitxer
        if ($p -eq '') { return }
        [void][System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($p))
        [System.IO.File]::WriteAllText($p, $nom)
    } catch { }
}

function _PosaAPantalla($f) {
    try {
        $nom = Get-PantallaPrograma
        $scr = @([System.Windows.Forms.Screen]::AllScreens | Where-Object { [string]$_.DeviceName -eq $nom })
        if ($scr.Count -eq 0) { return }
        $a = $scr[0].WorkingArea
        $c = _CentreDArea ([int]$f.Width) ([int]$f.Height) ([int]$a.X) ([int]$a.Y) ([int]$a.Width) ([int]$a.Height)
        $f.Location = New-Object System.Drawing.Point([int]$c.X, [int]$c.Y)
    } catch { }
}

function _RecordaPantalla($f) {
    try {
        # Minimitzada, el Windows la te a (-32000, -32000): no diu res.
        if (-not $f.Visible -or [string]$f.WindowState -eq 'Minimized') { return }
        $scr = [System.Windows.Forms.Screen]::FromControl($f)
        Set-PantallaPrograma ([string]$scr.DeviceName)
        $a = $scr.WorkingArea
        if (_FinestresWin32) { [CornellaApp.Propietari]::AreaAvisos([int]$a.X, [int]$a.Y, [int]$a.Width, [int]$a.Height) }
    } catch { }
}

# TOTA finestra del programa hi passa en crear-se (_NewForm i les fetes a ma).
# Al Load i no al Shown: el WinForms ja l'ha centrat i encara no es veu, o sigui
# que no fa cap salt. El Deactivate salta just abans que surti un avis o la
# finestra seguent.
function _SegueixPantalla($f) {
    $f.add_Load({ param($s, $e) _PosaAPantalla $s }.GetNewClosure())
    $recorda = { param($s, $e) _RecordaPantalla $s }.GetNewClosure()
    $f.add_Shown($recorda)
    $f.add_ResizeEnd($recorda)
    $f.add_Deactivate($recorda)
    $f.add_FormClosing($recorda)
}

function _AjustaFinestraAPantalla($f) {
    if ($null -eq $f) { return }
    # El primer, abans de mides: cap finestra del programa penjada d'una
    # finestra d'un altre programa (vegeu _DesenganxaPropietariAlie). Va aqui
    # perque es l'unic lloc per on passen TOTES les finestres en obrir-se (les
    # de _NewForm i les fetes a ma, tambe les del proces de rutes).
    _DesenganxaPropietariAlie $f
    try {
        # L'alcada de DISSENY s'ha de llegir ABANS de tocar res.
        $altDisseny = [int]$f.ClientSize.Height

        # Scroll SEMPRE: si l'usuari encongeix la finestra i algun control queda
        # per sota, surt la barra i s'hi pot arribar. Amb AutoScrollMinSize a
        # zero, el WinForms calcula la zona a recorrer dels controls mateixos, o
        # sigui que una graella Dock='Fill' segueix ENCONGINT-SE com fins ara i
        # no apareix cap barra que abans no hi era.
        $f.AutoScroll = $true

        $area = ([System.Windows.Forms.Screen]::FromControl($f)).WorkingArea
        $r = _MidaFinestraDinsPantalla ([int]$f.Width) ([int]$f.Height) `
                                       ([int]$f.MinimumSize.Width) ([int]$f.MinimumSize.Height) `
                                       ([int]$f.Left) ([int]$f.Top) `
                                       ([int]$area.X) ([int]$area.Y) ([int]$area.Width) ([int]$area.Height)
        if (-not $r.Cal) { return }

        # Aqui si: la finestra NO hi cabia i la retallem. Llavors s'hi fixa
        # l'alcada de disseny com a zona recorrible, que es l'unica manera de
        # garantir que s'arriba a TOT el que hi havia -tambe al que estigui
        # ancorat a baix, que si no simplement pujaria i es comprimiria-.
        $f.AutoScrollMinSize = New-Object System.Drawing.Size(0, $altDisseny)
        # El MinimumSize PRIMER: si no, el Windows no deixa encongir la finestra.
        $f.MinimumSize = New-Object System.Drawing.Size([int]$r.MinW, [int]$r.MinH)
        $f.Size = New-Object System.Drawing.Size([int]$r.W, [int]$r.H)
        $f.Location = New-Object System.Drawing.Point([int]$r.X, [int]$r.Y)
    } catch { }
}

# ----------------------------------------------------------------------------
# LA PALETA DE LA MARCA
# ----------------------------------------------------------------------------
# Els QUATRE granats del programa, en un sol lloc. Abans n'hi havia dos amb
# constant (BrandMaroon, BrandMaroonSoft, a UiComuns.ps1) i dos escrits a ma: el
# fosc (138,20,38) a SET llocs i el de la banda (150,45,60) a QUATRE.
#
# Que era un defecte i no estetica ho deia _StylePrimaryButton aqui sota: dues
# linies seguides, una llegia la constant i la seguent es clavava el color del
# ratoli a sobre. Canviar el granat en un lloc no canviava el programa.
#
# ES UNA FUNCIO, i no quatre assignacions al cos del fitxer, per dos motius:
#   - aquest fitxer NOMES DEFINEIX (el carreguen DOS processos; vegeu la
#     capcalera), i
#   - al cos del fitxer, [System.Drawing.Color] s'avalua EN CARREGAR, i en
#     headless (Actualitzar.bat, RecordatorisAuto, les proves) el Windows
#     PowerShell 5.1 no te System.Drawing carregat i peta el motor SENCER. Ja va
#     passar: l'usuari es va quedar sense vistes en Word, sense dades del mobil
#     i sense refresc del Drive (vegeu documentacio/eines.md).
#
# EL GUARD DE HEADLESS VA AL CRIDADOR, NO AQUI DINS. El tipus es resol en
# COMPILAR el cos de la funcio, ABANS de la primera linia: un "if headless
# { return }" aqui dins no aturaria res, ni un try/catch tampoc. Es exactament
# la trampa de _BuildCaixetiImageBase64 (PdfSignar.ps1), i per aixo alla el
# guard tambe es al cridador.
#
# En headless les quatre variables no arriben a existir, que es llegeix com a
# $null -igual que abans, quan es declaraven a $null expressament- i cap
# Format-*/Style-* no s'executa sense interficie.
#
# Dins d'una funcio, $Script: SI que es la variable de l'script (mateix patro
# que Reset-NormativaCaches; vegeu CLAUDE.md).
function Initialize-BrandColors {
    $Script:BrandMaroon     = [System.Drawing.Color]::FromArgb(166, 26, 47)    # el granat corporatiu
    $Script:BrandMaroonSoft = [System.Drawing.Color]::FromArgb(247, 231, 234)  # el fons clar
    $Script:BrandMaroonDark = [System.Drawing.Color]::FromArgb(138, 20, 38)    # el ratoli a sobre, i els titols de grup
    $Script:BrandMaroonBand = [System.Drawing.Color]::FromArgb(150, 45, 60)    # els botons de DINS de la banda
    $Script:BrandMaroonTile = [System.Drawing.Color]::FromArgb(250, 240, 242)  # el ratoli sobre una rajola del menu
}

# Estil de boto PRIMARI (granat ple, text blanc) i SECUNDARI (blanc, text/vora
# granat). Reutilitzables a totes les pantalles del redisseny.
#
# Viuen AQUI i no a UiComuns.ps1 perque els fa servir _AddPeuBotons, que tambe
# corre al proces de rutes. Ara la paleta tambe es d'aqui, o sigui que els
# botons del peu de Ruta i Coordenades surten granats com els de la resta del
# programa. Abans no: alla $Script:BrandMaroon no existia i quedaven amb
# l'aspecte del sistema... pero amb el ratoli a sobre es tornaven granats
# igualment, perque aquell color si que estava clavat aqui.
function _StylePrimaryButton($btn) {
    $btn.FlatStyle = 'Flat'
    $btn.BackColor = $Script:BrandMaroon
    $btn.ForeColor = [System.Drawing.Color]::White
    $btn.FlatAppearance.BorderSize = 0
    $btn.FlatAppearance.MouseOverBackColor = $Script:BrandMaroonDark
    $btn.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    $btn.Cursor = 'Hand'
}
# Boto d'ACCENT amb un color propi (blau mari per confirmar, vermell per
# descartar...). Mateixa carcassa que _StylePrimaryButton: aixi el color es
# l'unica cosa que canvia i no hi ha una tercera copia de l'estil escampada.
function _StyleAccentButton($btn, $fons, $fonsHover) {
    $btn.FlatStyle = 'Flat'
    $btn.BackColor = $fons
    $btn.ForeColor = [System.Drawing.Color]::White
    $btn.FlatAppearance.BorderSize = 0
    if ($null -ne $fonsHover) { $btn.FlatAppearance.MouseOverBackColor = $fonsHover }
    $btn.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    $btn.Cursor = 'Hand'
}
function _StyleSecondaryButton($btn) {
    $btn.FlatStyle = 'Flat'
    $btn.BackColor = [System.Drawing.Color]::White
    $btn.ForeColor = $Script:BrandMaroon
    $btn.FlatAppearance.BorderColor = $Script:BrandMaroon
    $btn.FlatAppearance.MouseOverBackColor = $Script:BrandMaroonSoft
    $btn.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Regular)
    $btn.Cursor = 'Hand'
}

# ----------------------------------------------------------------------------
# EL PEU DE BOTONS, igual a totes les finestres
# ----------------------------------------------------------------------------
# Abans cada finestra se'l feia a ma: 18 "Enrere", 11 "Continuar/Seguent" i 21
# "Cancel.lar/Tancar", cadascun amb la seva mida (28, 30, 32 o 34 d'alt), la
# seva posicio, el seu estil (o cap: n'hi havia sense estil) i el sortir a
# l'esquerra en unes finestres i a la dreta en d'altres.
#
# LA CONVENCIO, una per a totes:
#   - a l'ESQUERRA, el que fa SORTIR o TORNAR (Enrere, Tancar, Cancel.lar) i, al
#     costat, les accions auxiliars (Marcar-ho tot, Exportar, Esborrar...);
#   - a la DRETA, el que fa AVANCAR; l'accio principal, la del tot a la dreta i
#     en granat ple;
#   - 32 d'alt, 15 de marge, 10 entre botons i l'amplada que demana el text;
#   - Intro = l'accio principal, Esc = sortir (qui ho vol, ho diu a l'spec).
#
# Cada boto es un hashtable:
#   Nom        clau amb que es torna (per activar-lo, desactivar-lo...)
#   Text       el que hi posa
#   Estil      'primari' | 'secundari' (per defecte) | 'accent'
#   Fons, FonsHover  nomes per a 'accent'
#   Resultat   DialogResult ('OK', 'Cancel', 'Retry'...), si en porta
#   Clic       scriptblock del Click, si en porta
#   Intro/Esc  $true -> AcceptButton / CancelButton de la finestra
#   Ample      amplada fixa (si no, la del text)
#   Icona      un emoji o simbol al davant del text (vegeu _PosaIcona)
# Torna un hashtable Nom -> boto.
#
# $form es la finestra (per a l'Intro i l'Esc; en una pestanya, la pestanya);
# $pare, on van els botons (la finestra o un panell de peu); $y, la fila.
# -Ancorat els enganxa a baix (per a finestres que es poden fer mes grans).

# EMOJIS I SIMBOLS DINS D'UN BOTO O D'UNA ETIQUETA (setembre 2026).
# Un control de WinForms te UNA sola lletra per a tot el text, i la del programa
# (Segoe UI) no porta els emojis ni una colla de simbols: "Obre la norma" amb la
# cadena d'enllac, "Recuperar dades" amb la fletxa en cercle, els vistos i els
# avisos de Configuracio... sortien amb un QUADRAT. Els que si que es veien son
# els que es dibuixen amb 'Segoe UI Emoji': les icones de les rajoles del menu i
# els botons d'un sol emoji de la banda granat.
#
# _PosaIcona fa el mateix per a qualsevol control: dibuixa el simbol a part,
# amb aquella lletra i el color del text, en una imatge que es posa AL COSTAT
# del text. Les fletxes <- -> i les de pujar i baixar si que hi son a la Segoe
# UI i no cal (les fan servir tots els peus de botons). Hi ha guard
# (06-guards.ps1): cap simbol mes enlla d'aquelles fletxes pot anar al .Text
# d'un control si no passa per aqui o per la lletra d'emojis.
$Script:IconaLletra = 'Segoe UI Emoji'

# EMOJIS EN COLOR (octubre 2026). El GDI de WinForms -TextRenderer i
# DrawString- NO sap pintar les lletres de colors: amb 'Segoe UI Emoji' tots
# els emojis del programa sortien com un contorn d'un sol color, i l'usuari
# veia en un esbos fet amb el navegador els mateixos emojis en color ("jo no
# els veig aixi"). Per aixo cada emoji que fa servir la interficie es una
# imatge PNG a suport\emojis\ (64x64, fons transparent, generades amb Noto
# Color Emoji; vegeu el LLEGEIX-ME d'alla) i es dibuixa la imatge.
#
# El nom del fitxer surt de l'emoji (_EmojiFitxer, pura): els punts de codi
# en hexadecimal, sense el selector de variant FE0F. Si un emoji no te imatge
# es dibuixa amb la lletra com sempre: un emoji nou mai no queda en blanc. Hi
# ha guard (06-guards.ps1) que cada emoji del menu tingui la seva imatge.
#
# Els SIMBOLS (vist, avis, la i d'informacio, fletxes) NO hi son a posta: van
# del color del text i en un boto han de seguir el color del boto.
$Script:EmojiDir = Join-Path $PSScriptRoot 'emojis'
$Script:EmojiCache = @{}

function _EmojiFitxer([string]$emoji) {
    if ([string]::IsNullOrEmpty($emoji)) { return '' }
    $cps = New-Object System.Collections.ArrayList
    try {
        for ($i = 0; $i -lt $emoji.Length; $i++) {
            $cp = [char]::ConvertToUtf32($emoji, $i)
            if ([char]::IsHighSurrogate($emoji[$i])) { $i++ }
            if ($cp -eq 0xFE0F) { continue }
            [void]$cps.Add(('{0:x}' -f $cp))
        }
    } catch { return '' }
    if ($cps.Count -eq 0) { return '' }
    return (($cps -join '-') + '.png')
}

# La imatge de l'emoji, o $null si no n'hi ha. Es llegeix UN cop (cache).
# A MEMORIA i no amb Image.FromFile: aquell deixa el fitxer AGAFAT mentre el
# programa es obert, i el clone viu en una unitat de xarxa on Actualitzar.bat
# l'ha de poder sobreescriure.
function _EmojiImatge([string]$emoji) {
    $nom = _EmojiFitxer $emoji
    if ([string]::IsNullOrEmpty($nom)) { return $null }
    if ($Script:EmojiCache.ContainsKey($nom)) { return $Script:EmojiCache[$nom] }
    $img = $null
    $ruta = Join-Path $Script:EmojiDir $nom
    if (Test-Path -LiteralPath $ruta) {
        $ms = $null; $tmp = $null
        try {
            $ms = New-Object System.IO.MemoryStream(, [System.IO.File]::ReadAllBytes($ruta))
            $tmp = [System.Drawing.Image]::FromStream($ms)
            # Copia propia: la del FromStream necessita el stream obert per sempre.
            $img = New-Object System.Drawing.Bitmap($tmp)
        } catch { $img = $null } finally {
            if ($null -ne $tmp) { $tmp.Dispose() }
            if ($null -ne $ms) { $ms.Dispose() }
        }
    }
    $Script:EmojiCache[$nom] = $img
    return $img
}

# Dibuixa l'emoji QUADRAT i centrat dins de $rect. Sense imatge, el text amb
# $lletra i $color (el comportament d'abans).
function _DibuixaEmoji($g, [string]$emoji, [System.Drawing.Rectangle]$rect, $lletra, [System.Drawing.Color]$color) {
    $img = _EmojiImatge $emoji
    if ($null -eq $img) {
        $fl = [System.Windows.Forms.TextFormatFlags]::HorizontalCenter -bor [System.Windows.Forms.TextFormatFlags]::VerticalCenter -bor [System.Windows.Forms.TextFormatFlags]::NoPadding
        [System.Windows.Forms.TextRenderer]::DrawText($g, $emoji, $lletra, $rect, $color, $fl)
        return
    }
    $m = [Math]::Min($rect.Width, $rect.Height)
    $dest = New-Object System.Drawing.Rectangle(($rect.X + [int](($rect.Width - $m) / 2)), ($rect.Y + [int](($rect.Height - $m) / 2)), $m, $m)
    $abans = $g.InterpolationMode
    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    try { $g.DrawImage($img, $dest) } finally { $g.InterpolationMode = $abans }
}

function _BitmapIcona([string]$simbol, [single]$midaPt, [System.Drawing.Color]$color) {
    $f = New-Object System.Drawing.Font($Script:IconaLletra, $midaPt, [System.Drawing.FontStyle]::Regular, [System.Drawing.GraphicsUnit]::Point)
    $fmt = [System.Drawing.StringFormat]::GenericTypographic
    try {
        # Si es un emoji amb imatge, la imatge EN COLOR, de l'alcada de la lletra.
        $emo = _EmojiImatge $simbol
        if ($null -ne $emo) {
            $h = [Math]::Max(8, [int]$f.Height)
            $bmp = New-Object System.Drawing.Bitmap($h, $h)
            $g = [System.Drawing.Graphics]::FromImage($bmp)
            try {
                $g.Clear([System.Drawing.Color]::Transparent)
                _DibuixaEmoji $g $simbol (New-Object System.Drawing.Rectangle(1, 1, ($h - 2), ($h - 2))) $f $color
            } finally { $g.Dispose() }
            $bmp.Tag = 'icona'
            return $bmp
        }
        # Mida amb la MATEIXA API que dibuixa (GDI+): la de TextRenderer (GDI)
        # dona una amplada diferent i el simbol quedava retallat.
        $tmp = New-Object System.Drawing.Bitmap(1, 1)
        $gm = [System.Drawing.Graphics]::FromImage($tmp)
        try { $mida = $gm.MeasureString($simbol, $f, 400, $fmt) } finally { $gm.Dispose(); $tmp.Dispose() }
        $w = [int][Math]::Ceiling($mida.Width) + 2
        $h = [int][Math]::Ceiling($mida.Height) + 2
        $bmp = New-Object System.Drawing.Bitmap([Math]::Max(1, $w), [Math]::Max(1, $h))
        $g = [System.Drawing.Graphics]::FromImage($bmp)
        try {
            # Fons TRANSPARENT i suavitzat en grisos (no ClearType): el boto
            # canvia de color en passar-hi el ratoli i la imatge l'ha de seguir.
            $g.Clear([System.Drawing.Color]::Transparent)
            $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
            $br = New-Object System.Drawing.SolidBrush($color)
            try { $g.DrawString($simbol, $f, $br, 1, 1, $fmt) } finally { $br.Dispose() }
        } finally { $g.Dispose() }
        $bmp.Tag = 'icona'
        return $bmp
    } finally { $f.Dispose() }
}

# Treu la icona que hi hagi posat _PosaIcona (un estat que ja no en porta).
function _TreuIcona($ctl) {
    $vella = $ctl.Image
    $ctl.Image = $null
    if ($null -ne $vella -and [string]$vella.Tag -eq 'icona') { $vella.Dispose() }
}

# Posa $simbol com a imatge al costat del text d'un boto (o casella) o d'una
# etiqueta. $text, si hi es, substitueix el text del control. -Despres, el
# simbol va al darrere (el triangle d'un desplegable). Crida-la DESPRES de
# posar el color del text: la icona el copia.
function _PosaIcona($ctl, [string]$simbol, $text = $null, [switch]$Despres) {
    _TreuIcona $ctl
    if ($null -ne $text) { $ctl.Text = [string]$text }
    $color = $ctl.ForeColor
    if ($color.IsEmpty) { $color = [System.Drawing.SystemColors]::ControlText }
    $img = _BitmapIcona $simbol ([single]$ctl.Font.SizeInPoints) $color
    if ($ctl -is [System.Windows.Forms.ButtonBase]) {
        $ctl.Image = $img
        $ctl.ImageAlign = $ctl.TextAlign
        $ctl.TextImageRelation = if ($Despres) { 'TextBeforeImage' } else { 'ImageBeforeText' }
        return
    }
    # Una ETIQUETA no sap posar la imatge al costat del text: la dibuixa a sobre.
    # Se li deixa lloc amb espais, que es l'unica cosa que no depen de la mida
    # de l'etiqueta (n'hi ha d'AutoSize i de mida fixa).
    $ctl.Image = $img
    $ctl.ImageAlign = if ($Despres) { 'TopRight' } else { 'TopLeft' }
    $espai = [Math]::Max(1, [System.Windows.Forms.TextRenderer]::MeasureText('a a', $ctl.Font).Width - [System.Windows.Forms.TextRenderer]::MeasureText('aa', $ctl.Font).Width)
    $n = [int][Math]::Ceiling(($img.Width + 3) / $espai)
    $buit = ([string][char]0x00A0) * $n
    $ctl.Text = if ($Despres) { [string]$ctl.Text + $buit } else { $buit + [string]$ctl.Text }
}

# Una (i) amb l'explicacio d'un camp: surt en passar-hi el ratoli i, com que un
# globus es pot no veure (o desapareix abans d'haver-lo llegit), tambe en
# clicar-la. El simbol passa per _PosaIcona (amb la lletra del programa la (i)
# surt com un quadrat). Torna l'etiqueta.
function _AddInfoIcona($parent, [int]$x, [int]$y, [string]$titol, [string]$text) {
    $l = New-Object System.Windows.Forms.Label
    $l.Location = New-Object System.Drawing.Point($x, $y)
    $l.Size = New-Object System.Drawing.Size(18, 18)
    $l.Cursor = [System.Windows.Forms.Cursors]::Hand
    _PosaIcona $l ([string][char]0x24D8) ''
    $tt = New-Object System.Windows.Forms.ToolTip
    $tt.AutoPopDelay = 30000
    $tt.SetToolTip($l, $text)
    $l.Tag = $tt
    $l.add_Click({ [System.Windows.Forms.MessageBox]::Show($text, $titol, 'OK', 'Information') | Out-Null }.GetNewClosure())
    $parent.Controls.Add($l)
    return $l
}

function _TxtEnrere  { return ([string][char]0x2190 + ' Enrere') }
function _TxtSeguent { return ('Seg' + [char]0x00FC + 'ent ' + [char]0x2192) }

# On va cada boto. PURA (es prova a Linux): rep l'amplada del contenidor i les
# de cada grup, i torna les X. El grup de la dreta es llegeix d'esquerra a
# dreta, com es veura: el darrer es el que queda enganxat al marge.
function _PeuPosicions([int]$ample, [int[]]$esquerra, [int[]]$dreta, [int]$marge = 15, [int]$sep = 10) {
    $xe = New-Object System.Collections.ArrayList
    $x = $marge
    foreach ($w in @($esquerra)) { [void]$xe.Add($x); $x += $w + $sep }
    $xd = New-Object System.Collections.ArrayList
    $x = $ample - $marge
    $amples = @($dreta)
    for ($i = $amples.Count - 1; $i -ge 0; $i--) { $x -= $amples[$i]; [void]$xd.Insert(0, $x); $x -= $sep }
    return @{ Esquerra = $xe.ToArray(); Dreta = $xd.ToArray() }
}

# L'amplada minima del contenidor perque els dos grups NO es trepitgin: els
# marges, els botons, les separacions i 20 px entre grup i grup. A Seguiment el
# peu tenia quatre botons en una finestra de 470 i "PDF i enviar" queia sobre
# "Tancar" (octubre 2026). PURA.
function _PeuAmpleMinim([int[]]$esquerra, [int[]]$dreta, [int]$marge = 15, [int]$sep = 10) {
    $suma = { param($l) $t = 0; foreach ($w in @($l)) { $t += [int]$w }; if (@($l).Count -gt 1) { $t += $sep * (@($l).Count - 1) }; return $t }
    $e = & $suma $esquerra; $d = & $suma $dreta
    $entre = if (@($esquerra).Count -gt 0 -and @($dreta).Count -gt 0) { 20 } else { 0 }
    return ($marge + $e + $entre + $d + $marge)
}

# L'amplada d'un boto amb aquest text: la que demana el text i, com a minim,
# 100 (que "OK" i "Tancar" no quedin esquifits). PURA si se li dona la mida
# del text.
function _PeuAmple([int]$ampleText, [int]$fix = 0) {
    if ($fix -gt 0) { return $fix }
    return [Math]::Max(100, $ampleText + 32)
}

function _AddPeuBotons($form, $esquerra, $dreta, [int]$y, $pare = $null, [switch]$Ancorat) {
    if ($null -eq $pare) { $pare = $form }
    $out = @{}
    $fets = @{ Left = (New-Object System.Collections.ArrayList); Right = (New-Object System.Collections.ArrayList) }
    foreach ($g in @(@{ Specs = @($esquerra); Costat = 'Left' }, @{ Specs = @($dreta); Costat = 'Right' })) {
        foreach ($s in @($g.Specs)) {
            if ($null -eq $s) { continue }
            $b = New-Object System.Windows.Forms.Button
            $b.Text = [string]$s.Text
            $estil = if ($s.Estil) { [string]$s.Estil } else { 'secundari' }
            if ($null -ne $Script:BrandMaroon) {
                switch ($estil) {
                    'primari' { _StylePrimaryButton $b }
                    'accent'  { _StyleAccentButton $b $s.Fons $s.FonsHover }
                    default   { _StyleSecondaryButton $b }
                }
            }
            $ampleText = [System.Windows.Forms.TextRenderer]::MeasureText($b.Text, $b.Font).Width
            if ($s.Icona -and $null -ne $Script:BrandMaroon) {
                _PosaIcona $b ([string]$s.Icona)
                $ampleText += $b.Image.Width + 4
            }
            $b.Size = New-Object System.Drawing.Size((_PeuAmple $ampleText ([int]$s.Ample)), 32)
            if ($s.Resultat) { $b.DialogResult = [string]$s.Resultat }
            if ($s.Clic) { $b.add_Click($s.Clic) }
            if ($s.Intro) { $form.AcceptButton = $b }
            if ($s.Esc) { $form.CancelButton = $b }
            $out[[string]$s.Nom] = $b
            [void]$fets[$g.Costat].Add($b)
        }
    }
    $amplesE = [int[]]@($fets.Left | ForEach-Object { [int]$_.Width })
    $amplesD = [int[]]@($fets.Right | ForEach-Object { [int]$_.Width })
    # ELS DE LA DRETA ES RECOLOQUEN A CADA CANVI DE MIDA, no amb l'Anchor.
    # L'ancoratge a la dreta es calcula contra l'amplada que el contenidor te
    # EN AQUELL MOMENT, i un panell de peu amb Dock (o una pestanya) encara no
    # te la bona quan s'hi posen els botons: fa 200 d'ample, i un boto posat a
    # x=900 s'hi quedaria a -700 de la vora per sempre. Recalcular-ho al Resize
    # no depen de quan s'ha fet el layout.
    $vert = if ($Ancorat) { 'Bottom' } else { 'Top' }
    $col = @{ Pare = $pare; Esq = @($fets.Left); Dre = @($fets.Right); AE = $amplesE; AD = $amplesD }
    $col.Posa = {
        $pos = _PeuPosicions ([int]$col.Pare.ClientSize.Width) $col.AE $col.AD
        for ($i = 0; $i -lt $col.Dre.Count; $i++) { $col.Dre[$i].Left = [int]$pos.Dreta[$i] }
        return $pos
    }.GetNewClosure()
    # Si no hi caben, la FINESTRA s'eixampla (nomes quan el peu va directament
    # a la finestra: dins d'un panell, qui mana es el panell).
    $minim = _PeuAmpleMinim $amplesE $amplesD
    if ($pare -eq $form -and [int]$form.ClientSize.Width -lt $minim) {
        $form.ClientSize = New-Object System.Drawing.Size($minim, [int]$form.ClientSize.Height)
    }
    $pos = & $col.Posa
    for ($i = 0; $i -lt $col.Esq.Count; $i++) {
        $b = $col.Esq[$i]
        $b.Location = New-Object System.Drawing.Point([int]$pos.Esquerra[$i], $y)
        $b.Anchor = ($vert + ', Left')
        [void]$pare.Controls.Add($b)
    }
    for ($i = 0; $i -lt $col.Dre.Count; $i++) {
        $b = $col.Dre[$i]
        $b.Location = New-Object System.Drawing.Point([int]$pos.Dreta[$i], $y)
        $b.Anchor = ($vert + ', Left')
        [void]$pare.Controls.Add($b)
    }
    if ($col.Dre.Count -gt 0) { $pare.add_Resize({ [void](& $col.Posa) }.GetNewClosure()) }
    return $out
}
