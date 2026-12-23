#requires -Version 5.1
<#
.SYNOPSIS
  La finestra de la rajola "Baixar base GIA": l'usuari i la contrasenya del GIA,
  com va la baixada i el boto "Baixar ara".

.DESCRIPTION
  La baixada (GiaBaixada.ps1) es fa SEMPRE en segon pla, tambe la del boto: aixi
  el que es prova a ma es exactament el que fa l'automatic, i es pot tancar la
  finestra mentre baixa. La finestra nomes llegeix l'estat (gia-baixada.json)
  cada segon.

  LA CONTRASENYA: el camp no l'ensenya mai (ni la desada: es deixa buit i, si es
  deixa buit, es conserva la que hi ha). Es desa xifrada (Save-GiaAcces).
  NOMES DEFINEIX FUNCIONS.
#>

# Una data ISO de l'estat en text curt ('' si no n'hi ha). PURA.
function _GiaDataText([string]$iso) {
    if ([string]::IsNullOrWhiteSpace($iso)) { return '' }
    try { return ([datetime]::Parse($iso)).ToString('dd/MM/yyyy HH:mm') } catch { return '' }
}

# El que diu la finestra de l'estat. $corrent: si ara baixa. $base: @{ Nom;
# Data } de l'Excel d'activitats que fa servir el programa (o $null). PURA.
function _GiaEstatText($est, [bool]$corrent, $base, [string]$usuari) {
    $l = New-Object System.Collections.ArrayList
    if ([string]::IsNullOrWhiteSpace($usuari)) { [void]$l.Add("Encara no hi ha cap usuari del GIA desat.") }
    else { [void]$l.Add("Usuari del GIA: " + $usuari + " (la contrasenya, desada i xifrada)") }
    [void]$l.Add('')
    $ok = _GiaDataText ([string]$est['ok_el'])
    if ($ok -ne '') {
        $qui = if ([string]$est['mode'] -eq 'auto') { 'sola' } else { 'a m' + [char]0x00E0 }
        [void]$l.Add([char]0x00DA + "ltima baixada bona: " + $ok + " (" + $qui + ")")
    } else { [void]$l.Add("Encara no s'ha baixat mai.") }
    $err = _GiaDataText ([string]$est['error_el'])
    if ($err -ne '') {
        [void]$l.Add("Ha fallat el " + $err + ": " + [string]$est['error'])
        if ([string]$est['error_tipus'] -eq 'credencials') { [void]$l.Add("No es tornar" + [char]0x00E0 + " a provar sola fins que desis l'usuari i la contrasenya.") }
        elseif ([string]$est['error_tipus'] -eq 'bloquejat') {
            [void]$l.Add("Clica " + [char]0x00AB + "Baixar-la jo" + [char]0x00BB + ": hi entres amb el teu navegador, baixes els dos Excels com sempre i el programa els recull sol.")
        }
        elseif ([bool]$est['auto']) { [void]$l.Add("Es tornar" + [char]0x00E0 + " a provar sola al cap d'una hora.") }
    }
    if ($corrent) {
        $f = [string]$est['fase']
        $que = switch ($f) { 'entrant' { "entrant al GIA" } 'activitats' { "exportant les activitats" } 'establiments' { "exportant els establiments" } 'desant' { "desant els Excels" } default { "comen" + [char]0x00E7 + "ant" } }
        [void]$l.Add('')
        if ($f -like 'esperant *') { $que = "esperant que baixis l'Excel de " + $f.Substring(9) + " amb el teu navegador" }
        [void]$l.Add("ARA: " + $que + "... (pots tancar la finestra, segueix sola)")
    }
    [void]$l.Add('')
    if ($null -ne $base) { [void]$l.Add("La base que fa servir el programa: " + [string]$base.Nom + " (" + ([datetime]$base.Data).ToString('dd/MM/yyyy') + ")") }
    else { [void]$l.Add("El programa no troba cap Excel d'activitats.") }
    return ($l.ToArray() -join "`n")
}

function _GiaBaseActual {
    try { $x = Find-LatestActivitatsExcel; if ($null -ne $x) { return @{ Nom = [string]$x.File.Name; Data = $x.Date } } } catch { }
    return $null
}

function _GiaEstatPantallaText {
    return (_GiaEstatText (Get-GiaBaixadaEstat) (Test-GiaBaixadaCorrent) (_GiaBaseActual) (Get-GiaAccesUsuari))
}

# L'usuari i la contrasenya. Torna $true si s'han desat.
function Show-GiaAccesDialeg {
    $form = _NewForm
    $form.Text = 'Usuari i contrasenya del GIA'
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false
    $form.ClientSize = New-Object System.Drawing.Size(480, 300)
    $teClau = $null -ne (Read-JsonFile (_GiaAccesPath))
    $info = New-Object System.Windows.Forms.Label
    $info.Location = New-Object System.Drawing.Point(20, 70)
    $info.Size = New-Object System.Drawing.Size(440, 48)
    $info.Text = ("Els de l'entrada de la Diputaci" + [char]0x00F3 + " (dibaaps.diba.cat). Es desen en aquest PC, xifrats amb el teu usuari del Windows: no van enlloc m" + [char]0x00E9 + "s.")
    [void]$form.Controls.Add($info)
    $lu = New-Object System.Windows.Forms.Label
    $lu.Location = New-Object System.Drawing.Point(20, 130); $lu.AutoSize = $true; $lu.Text = 'Usuari'
    $tu = New-Object System.Windows.Forms.TextBox
    $tu.Location = New-Object System.Drawing.Point(130, 127); $tu.Width = 220; $tu.Text = (Get-GiaAccesUsuari)
    $lp = New-Object System.Windows.Forms.Label
    $lp.Location = New-Object System.Drawing.Point(20, 166); $lp.AutoSize = $true; $lp.Text = 'Contrasenya'
    $tp = New-Object System.Windows.Forms.TextBox
    $tp.Location = New-Object System.Drawing.Point(130, 163); $tp.Width = 220; $tp.UseSystemPasswordChar = $true
    $nota = New-Object System.Windows.Forms.Label
    $nota.Location = New-Object System.Drawing.Point(130, 190); $nota.Size = New-Object System.Drawing.Size(330, 34)
    $nota.ForeColor = [System.Drawing.Color]::DimGray
    $nota.Text = $(if ($teClau) { "Ja n'hi ha una de desada: deixa-ho buit per conservar-la." } else { '' })
    foreach ($c in @($lu, $tu, $lp, $tp, $nota)) { [void]$form.Controls.Add($c) }
    $res = @{ Desat = $false }
    $peu = _AddPeuBotons $form @(@{ Nom = 'Cancel'; Text = ('Cancel' + [char]0x00B7 + 'la') }) @(@{ Nom = 'Ok'; Text = 'Desa'; Estil = 'primari' }) 244
    $peu.Cancel.add_Click({ $form.Close() }.GetNewClosure())
    $peu.Ok.add_Click({
        $u = [string]$tu.Text
        $p = [string]$tp.Text
        if ($p -eq '' -and $teClau) { $vell = Get-GiaAcces; if ($null -ne $vell) { $p = [string]$vell.Contrasenya } }
        if ([string]::IsNullOrWhiteSpace($u) -or $p -eq '') {
            [void][System.Windows.Forms.MessageBox]::Show("Cal l'usuari i la contrasenya.", 'GIA', 'OK', 'Warning'); return
        }
        $res.Desat = [bool](Save-GiaAcces $u $p)
        $p = $null; $tp.Text = ''
        if (-not $res.Desat) { [void][System.Windows.Forms.MessageBox]::Show("No s'han pogut desar.", 'GIA', 'OK', 'Error'); return }
        $form.Close()
    }.GetNewClosure())
    [void](_AddBrandHeader $form ('Acc' + [char]0x00E9 + 's al GIA') 'Usuari i contrasenya' 56)
    $form.AcceptButton = $peu.Ok
    _AjustaFinestraAPantalla $form
    [void]$form.ShowDialog()
    $form.Dispose()
    return [bool]$res.Desat
}

# LA RAJOLA "Baixar base GIA".
function Invoke-GiaBaixadaEina {
    if ([string]::IsNullOrWhiteSpace((Get-GiaAccesUsuari))) {
        if (-not (Show-GiaAccesDialeg)) { return }
    }
    $form = _NewForm
    $form.Text = 'Baixar base GIA'
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false
    $form.ClientSize = New-Object System.Drawing.Size(820, 380)
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = New-Object System.Drawing.Point(20, 72)
    $lbl.Size = New-Object System.Drawing.Size(780, 250)
    $lbl.Text = (_GiaEstatPantallaText)
    [void]$form.Controls.Add($lbl)
    $peu = _AddPeuBotons $form @(@{ Nom = 'Tancar'; Text = 'Tancar' }, @{ Nom = 'Acces'; Text = 'Usuari i contrasenya' }, @{ Nom = 'Carpeta'; Text = 'Obrir la carpeta' }, @{ Nom = 'Foto'; Text = 'Qu' + [char]0x00E8 + ' veu el programa' }) @(
        @{ Nom = 'Jo'; Text = 'Baixar-la jo' },
        @{ Nom = 'Baixar'; Text = 'Baixar ara'; Estil = 'primari' }) 332
    $foto = Get-GiaCapturaPath; $web = [string]$Script:GiaUrlEntrada
    $refresca = {
        $lbl.Text = (_GiaEstatPantallaText)
        $lliure = -not (Test-GiaBaixadaCorrent)
        $peu.Baixar.Enabled = $lliure
        # Mentre espera els Excels, el boto torna a obrir la web.
        $peu.Jo.Enabled = $lliure -or ([string](Get-GiaBaixadaEstat)['fase'] -like 'esperant *')
        $peu.Foto.Enabled = Test-Path -LiteralPath $foto
    }.GetNewClosure()
    $peu.Tancar.add_Click({ $form.Close() }.GetNewClosure())
    $peu.Acces.add_Click({ [void](Show-GiaAccesDialeg); & $refresca }.GetNewClosure())
    $carpetaBase = [string]$LocalActivitatsDir   # dins d'una closure, nomes locals
    $peu.Carpeta.add_Click({ [void](Open-PerUsuari $carpetaBase) }.GetNewClosure())
    $peu.Foto.add_Click({ [void](Open-PerUsuari $foto) }.GetNewClosure())
    $peu.Jo.add_Click({
        if (-not (Test-GiaBaixadaCorrent)) { [void](Start-GiaRecull) }
        [void](Open-PerUsuari $web)
        & $refresca
    }.GetNewClosure())
    $peu.Baixar.add_Click({
        if ($null -eq (Get-GiaAcces)) { [void][System.Windows.Forms.MessageBox]::Show("Primer desa l'usuari i la contrasenya del GIA.", 'GIA', 'OK', 'Warning'); return }
        [void](Start-GiaBaixada $true)
        & $refresca
    }.GetNewClosure())
    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = 1000
    $timer.add_Tick({ & $refresca }.GetNewClosure())
    [void](_AddBrandHeader $form 'Baixar base GIA' ('Activitats i Establiments, a la carpeta local del programa') 56)
    & $refresca
    _AjustaFinestraAPantalla $form
    $timer.Start()
    [void]$form.ShowDialog()
    $timer.Stop(); $timer.Dispose()
    $form.Dispose()
}
