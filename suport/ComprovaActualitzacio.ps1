#requires -Version 5.1
<#
.SYNOPSIS
  En obrir el programa, mira si hi ha una versio nova a GitHub i, si n'hi ha,
  pregunta si s'actualitza ara.

.DESCRIPTION
  L'usuari (desembre 2026): «Pots fer que cada vegada que s'obre el programa
  (si s'obre en segon pla, en obrir la pantalla) que indiqui que hi ha una
  actualització i em doni l'opció d'actualitzar directament».

  QUAN: cada vegada que el MENU s'obre "de nou" -en arrencar el programa, o en
  tornar-hi des de la safata (Main crida Request-ComprovacioActualitzacio)-.
  NO cada vegada que es torna al menu despres d'un informe: preguntar-ho a cada
  volta seria soroll. Si s'arrenca en segon pla, la primera es en obrir la
  pantalla des de la icona, que es el que va demanar.

  COM, SENSE ATURAR RES: el 'git fetch' va a la xarxa (GitHub) des d'un clone
  que viu en una unitat de xarxa, i pot trigar segons o no respondre. Per aixo
  es llanca com a PROCES A PART, sense finestra, i el menu el consulta amb un
  Timer cada segon (Add-AvisActualitzacio): el menu es pot fer servir mentre.
  Quan acaba, comptar els commits nous ja es local (rev-list) i es immediat.
  Si no hi ha xarxa, o git no hi es, NO es diu res: no es un error de l'usuari
  i el programa funciona igual.

  El fetch porta el manteniment del git desactivat (-c maintenance.auto=false
  -c gc.auto=0) i GIT_TERMINAL_PROMPT=0 / GIT_ASK_YESNO=false: al clone de la
  unitat de xarxa el 'geometric-repack' falla i PREGUNTA (vegeu CLAUDE.md), i
  aqui no hi ha cap consola on contestar.

  ACTUALITZAR es el mateix de sempre: Invoke-ActualitzarPrograma
  (Configuracio.ps1), que llanca Actualitzar.bat i tanca el programa; el .bat
  el torna a obrir quan acaba. Aqui ja s'ha preguntat, i no es torna a
  preguntar (-SenseConfirmar).
#>

$Script:Actualitzacio = @{ Pendent = $false; Proces = $null }

# Que el proper cop que s'obri el menu es miri si hi ha actualitzacio.
function Request-ComprovacioActualitzacio {
    $Script:Actualitzacio.Pendent = $true
}

# Els arguments del 'git fetch'. PURA. El clone pot tenir espais a la ruta.
function _ArgsFetchActualitzacio([string]$repo) {
    return ('-C "' + $repo.TrimEnd('\', '/') + '" -c maintenance.auto=false -c gc.auto=0 fetch --quiet origin main')
}

# Engega el fetch en segon pla, si toca. No espera ni llanca mai.
function Start-ComprovacioActualitzacio([string]$repo = $RepoRoot) {
    $a = $Script:Actualitzacio
    if (-not $a.Pendent -or $null -ne $a.Proces) { return }
    $a.Pendent = $false
    try {
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = 'git'
        $psi.Arguments = _ArgsFetchActualitzacio $repo
        $psi.UseShellExecute = $false
        $psi.CreateNoWindow = $true
        $psi.EnvironmentVariables['GIT_TERMINAL_PROMPT'] = '0'
        $psi.EnvironmentVariables['GIT_ASK_YESNO'] = 'false'
        $a.Proces = [System.Diagnostics.Process]::Start($psi)
        $a.Repo = $repo
    } catch {
        $a.Proces = $null   # sense git: no es diu res
    }
}

# Els commits de GitHub que aquest clone encara no te (els titols, el mes nou
# primer). Local i rapid: el fetch ja s'ha fet. Buit si no n'hi ha o si git
# falla.
function Get-ActualitzacioPendent([string]$repo = $RepoRoot) {
    try {
        $titols = @(& git -C $repo log --format=%s 'HEAD..origin/main' 2>$null)
        if ($LASTEXITCODE -ne 0) { return ,[string[]]@() }
        return ,[string[]]@($titols | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
    } catch { return ,[string[]]@() }
}

# $null mentre el fetch corre (o si no n'hi ha cap); quan acaba, els titols
# dels commits nous (pot ser una llista buida). Nomes ho torna UN cop.
function Test-ComprovacioActualitzacio {
    $a = $Script:Actualitzacio
    $p = $a.Proces
    if ($null -eq $p) { return $null }
    try { if (-not $p.HasExited) { return $null } } catch { }
    $a.Proces = $null
    $ok = $false
    try { $ok = ($p.ExitCode -eq 0) } catch { }
    try { $p.Dispose() } catch { }
    if (-not $ok) { return ,[string[]]@() }
    return ,(Get-ActualitzacioPendent ([string]$a.Repo))
}

# El text de la pregunta. PURA. Els titols dels canvis, perque es vegi QUE porta
# l'actualitzacio (com a molt 6; la resta, comptada).
function _TextAvisActualitzacio([string[]]$titols) {
    $titols = @($titols)
    $n = $titols.Count
    $nl = [Environment]::NewLine
    $cap = if ($n -eq 1) { "Hi ha una actualitzaci" + [char]0x00F3 + " del programa (1 canvi nou):" }
           else { "Hi ha una actualitzaci" + [char]0x00F3 + " del programa ($n canvis nous):" }
    $llista = @($titols | Select-Object -First 6 | ForEach-Object { '  - ' + [string]$_ })
    if ($n -gt 6) { $llista += ('  ... i ' + ($n - 6) + ' m' + [char]0x00E9 + 's') }
    return ($cap + $nl + $nl + ($llista -join $nl) + $nl + $nl +
            "Vols actualitzar ara? El programa es tancar" + [char]0x00E0 + ", s'actualitzar" + [char]0x00E0 +
            " i es tornar" + [char]0x00E0 + " a obrir sol.")
}

# Al MENU: engega la comprovacio en mostrar-se i, quan acaba, pregunta. El
# Timer mor amb la finestra; si el menu es tanca abans que acabi el fetch, el
# proces segueix i la pregunta surt el proxim cop que s'obri el menu.
function Add-AvisActualitzacio($form) {
    $tmr = New-Object System.Windows.Forms.Timer
    $tmr.Interval = 1000
    $tmr.add_Tick({
        $titols = Test-ComprovacioActualitzacio
        if ($null -eq $titols) { return }
        $tmr.Stop()
        if (@($titols).Count -eq 0) { return }
        $r = [System.Windows.Forms.MessageBox]::Show($form, (_TextAvisActualitzacio $titols),
            'Actualitzar el programa', 'YesNo', 'Information')
        if ($r -eq [System.Windows.Forms.DialogResult]::Yes) { Invoke-ActualitzarPrograma -SenseConfirmar }
    }.GetNewClosure())
    $form.add_Shown({ Start-ComprovacioActualitzacio; $tmr.Start() }.GetNewClosure())
    $form.add_FormClosed({ try { $tmr.Stop(); $tmr.Dispose() } catch { } }.GetNewClosure())
}
