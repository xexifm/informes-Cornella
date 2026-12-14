#requires -Version 5.1
<#
.SYNOPSIS
  El programa RESIDENT: la icona a la safata del sistema (al costat del
  rellotge) i el que vol dir "tancar" una finestra.

.DESCRIPTION
  L'usuari (desembre 2026): "Vull que el programa sempre estigui actiu en segon
  pla encara que el tanqui (que es pugui tancar des del menu d'icones ocult). I
  que es pugui triar si s'inicia amb Windows en segon terme o no".

  Per que: els automatismes (Copiar informes, Actualitzar base, el Planol...)
  els dispara el rellotge del programa. Amb el programa tancat no corria cap.

  COM ES FA. El programa es una cadena de finestres modals (Select-Mode i cada
  eina amb el seu ShowDialog). No s'ha refet: quan es tanca el menu (o la X de
  qualsevol pas d'un assistent) el programa passa a REPOS (Wait-SafataRepos):
  cap finestra, nomes la icona, i un bucle que atén els missatges
  (DoEvents) i passa el rellotge dels automatismes cada minut. Un clic a la
  icona (o tornar a obrir el programa des de la drecera) torna al menu.

  Per que DoEvents i no Application.Run: Application.Run, en acabar, desmunta el
  context del fil i no es de fiar que la NotifyIcon el sobrevisqui. I per que no
  una finestra amagada amb ShowDialog: una finestra "invisible" segueix sent
  visible per a l'EnumWindows, i FocusProcessWindow (la segona instancia) la
  trobaria a ella en lloc del menu.

  "TANCAR" ES TORNAR A LA SAFATA. Abans la X d'un pas de l'assistent feia
  'exit 0' i s'enduia el programa sencer. Ara fa Stop-FluxTancat: una excepcio
  amb una marca propia que Main reconeix (Test-FluxTancat) i converteix en
  repos. Els 'catch' que hi ha pel cami (l'assistent, Seguiment, Llicencia)
  l'han de deixar passar sense ensenyar cap error: hi ha guard.

  SORTIR de debo nomes es pot des de la icona (clic dret, Sortir).

  CONVENCIO ASCII: el codi no porta accents.
#>

$Script:SenyalTancaFlux = 'CORNELLA-TANCA-FLUX'
# El senyal amb que una SEGONA instancia (la drecera, l'inici del Windows) demana
# a la que ja corre que torni a ensenyar el menu. Un esdeveniment amb nom: el
# mateix patro que el mutex d'Enter-SingleInstance.
$Script:SafataEventNom = 'Local\InformesCornellaObrirMenu'
$Script:Safata = $null

# Tancar una finestra d'un flux: torna a la safata en lloc d'acabar el programa.
function Stop-FluxTancat {
    throw (New-Object System.OperationCanceledException $Script:SenyalTancaFlux)
}

# Es el tancament d'una finestra (i no un error de debo)? Mira tambe les
# excepcions de dins: si l'excepcio travessa un scriptblock cridat des de .NET,
# arriba embolcallada.
function Test-FluxTancat($err) {
    if ($null -eq $err) { return $false }
    $ex = $err
    if ($err -is [System.Management.Automation.ErrorRecord]) { $ex = $err.Exception }
    $n = 0
    while ($null -ne $ex -and $n -lt 10) {
        if ($ex -is [System.OperationCanceledException] -and [string]$ex.Message -eq $Script:SenyalTancaFlux) { return $true }
        $ex = $ex.InnerException
        $n++
    }
    return $false
}

# Un flux que s'atura DESPRES D'AVISAR (no troba l'Excel, no hi ha Word): el
# missatge ja s'ha vist; es torna al MENU (no a la safata) i ningu no diu res mes.
function Stop-FluxAvisat([string]$motiu = 'avisat') {
    $ex = New-Object System.Exception $motiu
    $ex.Data['CornellaMostrat'] = $true
    throw $ex
}

# L'error ja l'ha ensenyat qui l'ha capturat? (l'assistent i el Seguiment diuen
# "Error: ..." i el rellancen; Main no l'ha de tornar a dir).
function Set-ErrorMostrat($err) {
    try { $err.Exception.Data['CornellaMostrat'] = $true } catch { }
}
function Test-ErrorMostrat($err) {
    if ($null -eq $err) { return $false }
    $ex = $err
    if ($err -is [System.Management.Automation.ErrorRecord]) { $ex = $err.Exception }
    $n = 0
    while ($null -ne $ex -and $n -lt 10) {
        try { if ([bool]$ex.Data['CornellaMostrat']) { return $true } } catch { }
        $ex = $ex.InnerException
        $n++
    }
    return $false
}

# EL RELLOTGE DELS AUTOMATISMES, en un sol lloc: el criden el Timer del menu i
# el repos. Cada eina decideix si li toca (Test-ProgramacioToca).
function Invoke-RellotgeAutomatismes {
    # Els ganxos (ModeAutomatic.ps1): l'avis abans d'un automatisme
    # (AvisAbansAuto.ps1) atura la volta mentre la pregunta es oberta i, despres
    # dels SiToca, fa UNA pregunta per a tots els pendents.
    foreach ($g in @($Script:RellotgeGanxos.Abans)) { try { if ((& $g) -eq $false) { return } } catch { } }
    foreach ($m in @($Script:ModesAuto.Values)) {
        try { [void](& $m.SiToca) } catch { }
    }
    foreach ($g in @($Script:RellotgeGanxos.Despres)) { try { [void](& $g) } catch { } }
    # Els recordatoris que la tasca del Windows ha deixat a Esborranys de
    # l'Outlook (CorreuVia.ps1): ningu no els veu si el programa no ho diu.
    try { Show-AvisEsborranysSiCal } catch { }
}

function Initialize-Safata {
    if ($null -ne $Script:Safata) { return }
    $estat = @{ Accio = ''; EnRepos = $false; AvisFet = $false }
    $ev = $null
    try { $ev = New-Object System.Threading.EventWaitHandle($false, [System.Threading.EventResetMode]::AutoReset, $Script:SafataEventNom) } catch { $ev = $null }

    $ni = New-Object System.Windows.Forms.NotifyIcon
    if ($null -ne $Script:AppIcon) { $ni.Icon = $Script:AppIcon } else { $ni.Icon = [System.Drawing.SystemIcons]::Application }
    $ni.Text = ("Generador d'informes Cornell" + [char]0x00E0)
    $menu = New-Object System.Windows.Forms.ContextMenuStrip
    $itObrir = $menu.Items.Add('Obrir el programa')
    $itObrir.Font = New-Object System.Drawing.Font($menu.Font, [System.Drawing.FontStyle]::Bold)
    [void]$menu.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
    $itSortir = $menu.Items.Add('Sortir')
    $ni.ContextMenuStrip = $menu

    $obrir = {
        if ($estat.EnRepos) { $estat.Accio = 'obrir' }
        else { try { [void][CornellaApp.Win]::FocusProcessWindow($PID) } catch { } }
    }.GetNewClosure()
    $itObrir.add_Click($obrir)
    $ni.add_MouseClick({
        param($s, $e)
        if ($e.Button -eq [System.Windows.Forms.MouseButtons]::Left) { & $obrir }
    }.GetNewClosure())
    $itSortir.add_Click({ Invoke-SafataSortir }.GetNewClosure())

    $ni.Visible = $true
    $Script:Safata = @{ Icona = $ni; Menu = $menu; Estat = $estat; Event = $ev }
}

# Clic dret -> Sortir. Pregunta sempre: amb el programa tancat no corre cap
# automatisme, i si hi ha una finestra oberta el que s'hi estigui fent es perd.
function Invoke-SafataSortir {
    $s = $Script:Safata
    if ($null -eq $s) { return }
    $a = [string][char]0x00E0
    $txt = "Vols tancar el programa?`n`nMentre estigui tancat no s'executar" + $a + " cap automatisme."
    if (-not $s.Estat.EnRepos) {
        $txt = "Vols tancar el programa?`n`nHi ha una finestra del programa oberta: el que hi estiguis fent es perdr" + $a + ". Mentre estigui tancat no s'executar" + $a + " cap automatisme."
    }
    $r = [System.Windows.Forms.MessageBox]::Show($txt, "Generador d'informes", 'YesNo', 'Question')
    if ($r -ne [System.Windows.Forms.DialogResult]::Yes) { return }
    if ($s.Estat.EnRepos) { $s.Estat.Accio = 'sortir'; return }
    Exit-ProgramaResident
}

# Acabar el proces des de qualsevol lloc (Sortir amb una finestra oberta,
# Actualitzar el programa, reiniciar des de Configuracio). [Environment]::Exit
# no passa pel PowerShell: ni el 'Exiting' que esborra el running.pid ni res que
# tregui la icona (es quedaria a la safata fins que hi passessis el ratoli).
function Exit-ProgramaResident([int]$codi = 0) {
    Close-Safata
    try { if ($Script:PidFilePath -and (Test-Path -LiteralPath $Script:PidFilePath)) { Remove-Item -LiteralPath $Script:PidFilePath -Force } } catch { }
    [System.Environment]::Exit($codi)
}

function Close-Safata {
    $s = $Script:Safata
    if ($null -eq $s) { return }
    $Script:Safata = $null
    try { $s.Icona.Visible = $false } catch { }
    try { $s.Icona.Dispose() } catch { }
    try { $s.Menu.Dispose() } catch { }
    try { if ($null -ne $s.Event) { $s.Event.Dispose() } } catch { }
}

# EL REPOS: cap finestra, la icona i el rellotge. Torna 'obrir' o 'sortir'.
function Wait-SafataRepos {
    $s = $Script:Safata
    if ($null -eq $s) { return 'sortir' }
    $s.Estat.Accio = ''
    $s.Estat.EnRepos = $true
    # Un "obre't" que hagi arribat amb el menu obert ja esta servit.
    try { if ($null -ne $s.Event) { [void]$s.Event.Reset() } } catch { }
    if (-not $s.Estat.AvisFet) {
        $s.Estat.AvisFet = $true
        try {
            $s.Icona.ShowBalloonTip(5000, "Generador d'informes",
                ("El programa segueix obert aqu" + [char]0x00ED + ", amb els automatismes. Per tornar-hi, clica la icona; per tancar-lo, clic dret i Sortir."),
                [System.Windows.Forms.ToolTipIcon]::Info)
        } catch { }
    }
    $proxim = Get-Date
    try {
        while ($true) {
            [System.Windows.Forms.Application]::DoEvents()
            if ($s.Estat.Accio) { break }
            if ($null -ne $s.Event -and $s.Event.WaitOne(0)) { $s.Estat.Accio = 'obrir'; break }
            if ((Get-Date) -ge $proxim) {
                Invoke-RellotgeAutomatismes
                $proxim = (Get-Date).AddSeconds(60)
            }
            Start-Sleep -Milliseconds 100
        }
    } finally {
        $s.Estat.EnRepos = $false
    }
    return [string]$s.Estat.Accio
}

# La SEGONA instancia (Enter-SingleInstance): demana a la que corre que torni a
# ensenyar el menu. Si era a la safata, el menu triga una mica a sortir: s'espera
# fins a 3 s per portar-lo al davant (aquesta instancia, que l'ha obert l'usuari,
# si que te dret a posar finestres al davant; l'altra, no).
function Send-SafataObrir([int]$altrePid) {
    try { [void][CornellaApp.Win]::AllowSetForegroundWindow($altrePid) } catch { }
    try {
        $ev = [System.Threading.EventWaitHandle]::OpenExisting($Script:SafataEventNom)
        [void]$ev.Set()
        $ev.Dispose()
    } catch { }
    for ($i = 0; $i -lt 30; $i++) {
        $ok = $false
        try { $ok = [bool][CornellaApp.Win]::FocusProcessWindow($altrePid) } catch { }
        if ($ok) { return $true }
        Start-Sleep -Milliseconds 100
    }
    return $false
}
