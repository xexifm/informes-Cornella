#requires -Version 5.1
<#
.SYNOPSIS
  L'AVIS ABANS D'UN AUTOMATISME: el programa pregunta si la base de dades del
  GIA esta actualitzada i no ho fa fins que es confirma.

.DESCRIPTION
  L'usuari (desembre 2026): "jo he d'anar actualitzant la base de dades del GIA
  manualment... a vegades fa uns dies que no he actualitzat la base de dades i
  per tant hi ha errors que potser ja formen part del passat. Vull que el
  programa envii un avis abans d'enviar per correu Seguiment i Excel Errors...
  per jo confirmar que la base de dades esta actualitzada i ho envii o que em
  pregunti un altre cop al cap de 5 minuts... Fins que no confirmi que no
  s'envii." I: "que em digui la data de l'ultima base de dades".

  COM: el SiToca de cada automatisme, quan toca, en lloc de llancar la passada
  crida Invoke-AutoConfirmat. Si l'automatisme no demana avis (Configuracio ->
  Automatismes, columna Avis), es llanca com sempre. Si en demana, es queda
  PENDENT. Despres de recorrer-los tots, el rellotge (Invoke-RellotgeAutomatismes,
  Safata.ps1) fa UNA sola pregunta amb tots els pendents: si dos van
  programats igual, surten junts; si no, cadascun quan li toca.
    Si   -> es llancen, i es recorda que aquest VENCIMENT ja esta confirmat
            (mentre la passada corre, el SiToca la segueix veient pendent: el
            seu estat no s'apunta fins que acaba).
    No   -> es torna a preguntar al cap de N minuts (Configuracio, un sol valor
            per a tots). Tancar la finestra es el mateix.
  No es desa res al disc: si el programa es tanca sense confirmar, en tornar-lo
  a obrir es torna a preguntar (no s'ha enviat res).

  ELS RECORDATORIS no hi son: els envia una tasca del Windows, no el rellotge.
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

# Pendents: clau -> @{ Llanca; Venc }. Confirmats: clau -> el venciment
# confirmat. Propera: abans d'aquesta hora no es torna a preguntar.
$Script:AvisAbans = @{ Pendents = [ordered]@{}; Confirmats = @{}; Propera = [datetime]::MinValue; Obert = $false }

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

# LA PORTA. La criden els SiToca quan toca. $llanca: el que es faria sense avis
# (Start-...). Torna el que torni $llanca, o $false si es queda pendent.
#
# SI LA BASE ES D'AVUI (desembre 2026) no es pregunta: la pregunta es justament
# si esta al dia, i ho esta (l'ha baixada el programa sol, o l'usuari). $baseData:
# la data de l'Excel d'activitats (per a les proves; si no, es busca).
function Invoke-AutoConfirmat([string]$clau, [scriptblock]$llanca, $settings = $null, $ara = $null, $baseData = $null) {
    if ($null -eq $ara) { $ara = Get-Date }
    foreach ($g in @($Script:AutoAbansDeLlancar)) {
        try { if ([bool](& $g $clau $ara)) { return $false } } catch { }
    }
    if (-not (Get-AvisAbansAuto $clau $settings)) { return (& $llanca) }
    if ($null -eq $baseData) { try { $l = Find-LatestActivitatsExcel; if ($null -ne $l) { $baseData = $l.Date } } catch { } }
    if ($null -ne $baseData -and ([datetime]$baseData).Date -eq ([datetime]$ara).Date) { return (& $llanca) }
    $venc = Get-ProgramacioVenciment $clau $ara $settings
    $conf = $Script:AvisAbans.Confirmats[$clau]
    if ($null -ne $conf -and [datetime]$conf -eq $venc) { return (& $llanca) }
    $Script:AvisAbans.Pendents[$clau] = @{ Llanca = $llanca; Venc = $venc }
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

# LA RESPOSTA. 'si': es confirmen i es llancen tots els pendents. Qualsevol
# altra cosa: es torna a preguntar al cap de $minuts.
function Resolve-AvisAbans([string]$resposta, [datetime]$ara, [int]$minuts) {
    if ($resposta -ne 'si') { $Script:AvisAbans.Propera = $ara.AddMinutes($minuts); return @() }
    $fets = New-Object System.Collections.ArrayList
    foreach ($k in @($Script:AvisAbans.Pendents.Keys)) {
        $p = $Script:AvisAbans.Pendents[$k]
        $Script:AvisAbans.Confirmats[$k] = $p.Venc
        try { [void](& $p.Llanca) } catch { }
        [void]$fets.Add($k)
    }
    $Script:AvisAbans.Pendents = [ordered]@{}
    $Script:AvisAbans.Propera = [datetime]::MinValue
    return $fets.ToArray()
}

# EL TEXT DE LA PREGUNTA. $base: @{ Nom; Data } de l'ultim Excel d'activitats
# (o $null si no n'hi ha cap). PURA.
function _AvisAbansText($titols, $base, [datetime]$ara) {
    $t = "Toca fer sol i enviar per correu:`n"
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
    $t += "`nLa base de dades del GIA est" + [char]0x00E0 + ' actualitzada?'
    return $t
}

# La pregunta, si n'hi ha cap de pendent i ja toca. La crida el rellotge.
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
        $resp = Show-AvisAbansDialeg (_AvisAbansText $titols $base $ara) $minuts
        [void](Resolve-AvisAbans $resp (Get-Date) $minuts)
    } finally { $Script:AvisAbans.Obert = $false }
}

# Al rellotge (ModeAutomatic.ps1). Criden funcions: no son closures.
[void]$Script:RellotgeGanxos.Abans.Add({ Start-AvisAbansVolta })
[void]$Script:RellotgeGanxos.Despres.Add({ Show-AvisAbansSiCal })

# La finestra: per damunt de tot (pot sortir amb el programa a la safata).
# Torna 'si' o 'despres'.
function Show-AvisAbansDialeg([string]$text, [int]$minuts) {
    $form = _NewForm
    $form.Text = "Abans d'enviar"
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
    $peu = _AddPeuBotons $form @(@{ Nom = 'Despres'; Text = ("Encara no: pregunta-m'ho d'aqu" + [char]0x00ED + ' a ' + $minuts + ' min') }) @(
        @{ Nom = 'Ok'; Text = ("S" + [char]0x00ED + ", envia-ho"); Estil = 'primari' }) $yBotons
    $peu.Ok.add_Click({ $res.Resp = 'si'; $form.Close() }.GetNewClosure())
    $peu.Despres.add_Click({ $form.Close() }.GetNewClosure())
    [void](_AddBrandHeader $form "Abans d'enviar" 'Comprova la base de dades del GIA' 56)
    $form.add_Shown({ $form.Activate() }.GetNewClosure())
    [void]$form.ShowDialog()
    $form.Dispose()
    return [string]$res.Resp
}
