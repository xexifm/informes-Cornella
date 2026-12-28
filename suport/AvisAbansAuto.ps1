#requires -Version 5.1
<#
.SYNOPSIS
  LA BASE DEL DIA: un automatisme marcat no es fa fins que la base de dades del
  GIA es la d'avui, i mentrestant el programa ho avisa.

.DESCRIPTION
  L'usuari (desembre 2026): "jo he d'anar actualitzant la base de dades del GIA
  manualment... a vegades fa uns dies que no he actualitzat la base de dades i
  per tant hi ha errors que potser ja formen part del passat. Vull que el
  programa envii un avis abans d'enviar per correu Seguiment i Excel Errors...
  per jo confirmar que la base de dades esta actualitzada i ho envii o que em
  pregunti un altre cop al cap de 5 minuts... Fins que no confirmi que no
  s'envii." I: "que em digui la data de l'ultima base de dades".

  I despres (28/12/2026): "deixa'm marcar els automatismes per si necessiten la
  base de dades actualitzada del dia en que s'executen i que em surti un avis...
  Fins que la base no estigui actualitzada que no s'executin." Abans l'avis
  tenia un "Si, envia-ho" que ho feia amb la base vella: JA NO HI ES. L'unica
  porta es la data de l'Excel (o desmarcar-ho a Configuracio, o fer-ho a ma).

  COM: el SiToca de cada automatisme, quan toca, en lloc de llancar la passada
  crida Invoke-AutoConfirmat. Si no demana la base del dia (Configuracio ->
  Automatismes, columna Base), o la base ja es d'avui, es llanca. Si no, es
  queda PENDENT, i despres de recorrer-los tots el rellotge
  (Invoke-RellotgeAutomatismes, Safata.ps1) fa UN sol avis amb tots els
  pendents, i el repeteix cada N minuts (Configuracio, un sol valor per a tots).
  Quan arriba la base, a la volta seguent es llancen sols, sense cap clic.
  No es desa res al disc: si el programa es tanca, en tornar-lo a obrir el
  SiToca els torna a veure pendents.

  ELS RECORDATORIS els envia una tasca del Windows: si falta la base, la tasca
  no envia res, ho deixa apuntat i el rellotge del programa ho acaba
  (Recordatoris.ps1, espera_base).
  NOMES DEFINEIX FUNCIONS (i l'estat, buit).
#>

# Els que demanen avis si l'usuari no ho ha canviat mai a Configuracio: els
# que envien dades de la base del GIA per correu.
$Script:AvisAbansPerDefecte = @('seguimentgia', 'excelerrors', 'salut')
$Script:AvisAbansMinutsPerDefecte = 5
# Els automatismes on l'avis no te sentit (no hi surt la casella): la baixada
# de la base del GIA (preguntar si la base esta al dia abans de baixar-la).
$Script:AvisAbansNoAplica = New-Object System.Collections.ArrayList
$Script:AvisAbansMinutsMax = 240

# ABANS DE LLANCAR (desembre 2026): ganxos { param($clau, $ara) } -> $true si
# aquest automatisme s'ha d'esperar (no es llanca ni es pregunta res; es torna
# a mirar a la volta seguent). La baixada automatica del GIA (GiaBaixada.ps1)
# hi fa esperar els que llegeixen la base mentre la baixa. Un registre i no una
# crida directa: la porta no ha de saber res de qui la fa esperar.
$Script:AutoAbansDeLlancar = New-Object System.Collections.ArrayList

# El boto "Baixar-la jo" de l'avis: { } que ho engega (hi posa GiaBaixada.ps1,
# que ja depen d'aquest fitxer). $null: el boto no surt.
$Script:AvisAbansBaixar = $null

# Pendents: les claus que esperen la base. Propera: abans d'aquesta hora no es
# torna a avisar.
$Script:AvisAbans = @{ Pendents = [ordered]@{}; Propera = [datetime]::MinValue; Obert = $false }

# Aquest automatisme demana avis? PURA (amb $settings donat).
function Get-AvisAbansAuto([string]$clau, $settings = $null) {
    if ($Script:AvisAbansNoAplica.Contains($clau)) { return $false }
    if ($null -eq $settings) { try { $settings = Load-AppSettings } catch { $settings = $null } }
    $m = $null
    try { if ($null -ne $settings) { $m = $settings.AvisAbansAuto } } catch { $m = $null }
    if ($null -ne $m) {
        $v = $null
        if ($m -is [System.Collections.IDictionary]) { if ($m.Contains($clau)) { $v = $m[$clau] } }
        elseif ($null -ne $m.PSObject.Properties[$clau]) { $v = $m.$clau }
        if ($null -ne $v) { return [bool]$v }
    }
    return ($Script:AvisAbansPerDefecte -contains $clau)
}

# Els minuts fins a tornar a preguntar (1..$Script:AvisAbansMinutsMax). PURA.
function Get-AvisAbansMinuts($settings = $null) {
    if ($null -eq $settings) { try { $settings = Load-AppSettings } catch { $settings = $null } }
    $n = 0
    try { if ($null -ne $settings) { $n = [int]$settings.AvisAbansMinuts } } catch { $n = 0 }
    if ($n -lt 1) { return $Script:AvisAbansMinutsPerDefecte }
    return [math]::Min($n, $Script:AvisAbansMinutsMax)
}

# Li falta la base del dia? $true si l'automatisme esta marcat i l'Excel
# d'activitats no es d'avui (o no n'hi ha). $baseData: per a les proves.
function Test-AutoFaltaBase([string]$clau, $settings = $null, $ara = $null, $baseData = $null) {
    if (-not (Get-AvisAbansAuto $clau $settings)) { return $false }
    if ($null -eq $ara) { $ara = Get-Date }
    if ($null -eq $baseData) { try { $l = Find-LatestActivitatsExcel; if ($null -ne $l) { $baseData = $l.Date } } catch { } }
    return ($null -eq $baseData -or ([datetime]$baseData).Date -lt ([datetime]$ara).Date)
}

# LA PORTA. La criden els SiToca quan toca. $llanca: el que es faria sense la
# condicio (Start-...). Torna el que torni $llanca, o $false si es queda pendent.
function Invoke-AutoConfirmat([string]$clau, [scriptblock]$llanca, $settings = $null, $ara = $null, $baseData = $null) {
    if ($null -eq $ara) { $ara = Get-Date }
    foreach ($g in @($Script:AutoAbansDeLlancar)) {
        try { if ([bool](& $g $clau $ara)) { return $false } } catch { }
    }
    if (-not (Test-AutoFaltaBase $clau $settings $ara $baseData)) { return (& $llanca) }
    $Script:AvisAbans.Pendents[$clau] = $true
    return $false
}

# A cada volta del rellotge es tornen a omplir des de zero: un automatisme que
# s'ha apagat o que ja no toca no pot quedar a la pregunta.
function Clear-AvisAbansPendents { $Script:AvisAbans.Pendents = [ordered]@{} }

# El ganxo d'ABANS del rellotge: amb la pregunta oberta, la volta no es fa (el
# Timer del menu segueix saltant mentre la finestra espera).
function Start-AvisAbansVolta {
    if ($Script:AvisAbans.Obert) { return $false }
    Clear-AvisAbansPendents
    return $true
}

# LA RESPOSTA: 'baixar' obre la web i engega el recull; en tots els casos es
# torna a avisar al cap de $minuts si encara falta la base.
function Resolve-AvisAbans([string]$resposta, [datetime]$ara, [int]$minuts) {
    $Script:AvisAbans.Propera = $ara.AddMinutes($minuts)
    if ($resposta -eq 'baixar' -and $null -ne $Script:AvisAbansBaixar) { try { [void](& $Script:AvisAbansBaixar) } catch { } }
}

# EL TEXT DE L'AVIS. $base: @{ Nom; Data } de l'ultim Excel d'activitats
# (o $null si no n'hi ha cap). PURA.
function _AvisAbansText($titols, $base, [datetime]$ara) {
    $t = "Toca fer sol:`n"
    foreach ($x in @($titols)) { $t += ('    ' + [char]0x2022 + ' ' + [string]$x + "`n") }
    $t += "`n"
    if ($null -eq $base -or $null -eq $base.Data) {
        $t += "No trobo cap Excel d'activitats (la base de dades del GIA).`n"
    } else {
        $d = ([datetime]$base.Data).Date
        $dies = [int]($ara.Date - $d).TotalDays
        $fa = switch ($dies) { 0 { 'avui' } 1 { 'ahir' } default { 'fa ' + $dies + ' dies' } }
        $t += ("Data de l'" + [char]0x00FA + 'ltima base de dades: ' + $d.ToString('dd/MM/yyyy') + ' (' + $fa + ")`n")
        $t += ('    ' + [string]$base.Nom + "`n")
    }
    $t += "`nNo es far" + [char]0x00E0 + " fins que la base sigui la d'avui. Quan ho sigui, es far" + [char]0x00E0 + ' sol.'
    return $t
}

# L'avis, si n'hi ha cap de pendent i ja toca. La crida el rellotge.
function Show-AvisAbansSiCal($ara = $null) {
    if ($null -eq $ara) { $ara = Get-Date }
    if ($Script:AvisAbans.Obert -or $Script:AvisAbans.Pendents.Count -eq 0 -or $ara -lt $Script:AvisAbans.Propera) { return }
    $Script:AvisAbans.Obert = $true
    try {
        $settings = Load-AppSettings
        $minuts = Get-AvisAbansMinuts $settings
        $titols = @(@($Script:AvisAbans.Pendents.Keys) | ForEach-Object {
            if ($Script:ModesAuto.Contains($_)) { [string]$Script:ModesAuto[$_].Titol } else { [string]$_ } })
        $base = $null
        try {
            $l = Find-LatestActivitatsExcel
            if ($null -ne $l) { $base = @{ Nom = [string]$l.File.Name; Data = $l.Date } }
        } catch { $base = $null }
        $resp = Show-AvisAbansDialeg (_AvisAbansText $titols $base $ara) $minuts ($null -ne $Script:AvisAbansBaixar)
        [void](Resolve-AvisAbans $resp (Get-Date) $minuts)
    } finally { $Script:AvisAbans.Obert = $false }
}

# Al rellotge (ModeAutomatic.ps1). Criden funcions: no son closures.
[void]$Script:RellotgeGanxos.Abans.Add({ Start-AvisAbansVolta })
[void]$Script:RellotgeGanxos.Despres.Add({ Show-AvisAbansSiCal })

# La finestra: per damunt de tot (pot sortir amb el programa a la safata).
# Torna 'baixar' o 'despres'.
function Show-AvisAbansDialeg([string]$text, [int]$minuts, [bool]$ambBaixar = $true) {
    $form = _NewForm
    $form.Text = "Falta la base d'avui"
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false
    $form.TopMost = $true
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = New-Object System.Drawing.Point(20, 72)
    $lbl.MaximumSize = New-Object System.Drawing.Size(500, 0)
    $lbl.AutoSize = $true
    $lbl.Text = $text
    [void]$form.Controls.Add($lbl)
    $yBotons = [math]::Max(200, 72 + $lbl.PreferredHeight + 18)
    $form.ClientSize = New-Object System.Drawing.Size(540, ($yBotons + 32 + 16))
    $res = @{ Resp = 'despres' }
    $peu = _AddPeuBotons $form @(@{ Nom = 'Despres'; Text = ("Recorda-m'ho d'aqu" + [char]0x00ED + ' a ' + $minuts + ' min') }) @(
        @{ Nom = 'Baixar'; Text = 'Baixar-la jo'; Estil = 'primari' }) $yBotons
    $peu.Baixar.Visible = $ambBaixar
    $peu.Baixar.add_Click({ $res.Resp = 'baixar'; $form.Close() }.GetNewClosure())
    $peu.Despres.add_Click({ $form.Close() }.GetNewClosure())
    [void](_AddBrandHeader $form "Falta la base d'avui" 'Hi ha automatismes que esperen la base de dades del GIA' 56)
    $form.add_Shown({ $form.Activate() }.GetNewClosure())
    [void]$form.ShowDialog()
    $form.Dispose()
    return [string]$res.Resp
}
