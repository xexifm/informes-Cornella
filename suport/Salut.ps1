#requires -Version 5.1
<#
  Salut.ps1 - El correu al departament de SALUT: el text, l'enviament, la
  finestra de la rajola i l'AUTOMATIC (l'interruptor A/M). Les dades i la
  comparacio son a SalutDades.ps1; la passada en segon pla, a SalutAuto.ps1.

  Les adreces: Configuracio -> correu electronic -> Salut (adreces fixes). Cada
  quan: Configuracio -> Automatismes (per defecte, cada dues setmanes, dilluns).
  La FOTO amb que es compara la propera vegada nomes es desa si el correu ha
  sortit (o ha quedat a Esborranys): si falla, les altes surten al seguent.
  Es carrega DESPRES de CorreuEines.ps1 i ModeAutomatic.ps1.
#>

$Script:SalutMutexNom = 'Global\InformesCornella.Salut'
$Script:SalutEstatPlantilla = Add-AutoReintentClaus ([ordered]@{ auto = $false; auto_el = ''; mode = ''; enviat_el = '' })
function _SalutAutoStatePath { $d = _SalutDir; if ($d) { return [string](Join-Path $d 'salut-auto.json') }; return '' }
function _SalutAutoEstat { return (Read-EstatAuto (_SalutAutoStatePath) $Script:SalutEstatPlantilla) }
function _SalutAutoDesaEstat($canvis) { return (Save-EstatAuto (_SalutAutoStatePath) $canvis $Script:SalutEstatPlantilla) }
function _SalutLog([string]$msg) { Write-AutoLog 'salut-log.txt' $msg }

# ----------------------------------------------------------------------------
# EL TEXT DEL CORREU
# ----------------------------------------------------------------------------
function _SalutCorreuPath {
    $base = [string]$env:LOCALAPPDATA
    if ([string]::IsNullOrWhiteSpace($base)) { $base = [System.IO.Path]::GetTempPath() }
    return [string](Join-Path $base (Join-Path 'InformesCornella' 'salut-correu.json'))
}
function _SalutCorreuDefecte {
    $cos = @(
        'Bon dia,'
        ''
        ("Us enviem l'Excel amb les activitats de Salut de la base de dades d'activitats a {DATA}, amb les noves altes, els canvis de nom i les baixes des del {DESDE}.")
        ''
        '{RESUM}'
        ''
        ("Departament d'Activitats " + [char]0x00B7 + ' Ajuntament de Cornell' + [char]0x00E0 + ' de Llobregat')
    ) -join "`n"
    return [ordered]@{ assumpte = ('Activitats de Salut ' + [char]0x00B7 + ' {DATA}'); cos = $cos }
}
function _LoadSalutCorreu {
    $d = _SalutCorreuDefecte
    $o = Read-JsonFile (_SalutCorreuPath)
    if ($null -ne $o) { foreach ($k in @($d.Keys)) { if ($o.PSObject.Properties[$k] -and -not [string]::IsNullOrEmpty([string]$o.$k)) { $d[$k] = [string]$o.$k } } }
    return ,$d
}
# PURA. Sense res per comparar, {DESDE} no pot quedar buit a mitja frase.
function _SalutFillPh([string]$text, $res, [datetime]$data) {
    $linies = @(); $desde = ''
    if ($null -ne $res -and $res.Ok) { $linies = @(@($res.Resum.Keys) | ForEach-Object { '- ' + [string]$_ + ': ' + [string]$res.Resum[$_] }); $desde = [string]$res.Desde }
    if ($desde -eq '') { $desde = '(sense cap base anterior per comparar)' }
    return (_OmpleVariables $text ([ordered]@{ '{DATA}' = $data.ToString('dd/MM/yyyy'); '{DESDE}' = $desde; '{RESUM}' = ($linies -join "`n") }))
}
function Invoke-SalutCorreuTextos {
    $textos = _LoadSalutCorreu
    [void](Show-EditorAssumpteCos `
        -TextFinestra 'Text del correu (Salut)' `
        -Titol 'Text del correu' `
        -Subtitol ('Activitats de Salut ' + [char]0x00B7 + ' es desa en aquest ordinador') `
        -Ajuda ('Variables: {DATA} = la data d''avui  ' + [char]0x00B7 + '  {DESDE} = la data de l''' + [char]0x00FA + 'ltim correu  ' + [char]0x00B7 + '  {RESUM} = quantes altes, canvis i baixes   ' + [char]0x00B7 + '   **negreta**  //cursiva//   ' + [char]0x00B7 + '   l''Excel va adjunt') `
        -Assumpte ([string]$textos['assumpte']) `
        -Cos ([string]$textos['cos']) `
        -EtiquetaRestaurar 'Restaurar original' `
        -Restaurar {
            $r = [System.Windows.Forms.MessageBox]::Show('Vols recuperar el text original? (No es desa fins que premis Desar.)', 'Text del correu', 'YesNo', 'Question')
            if ($r -ne [System.Windows.Forms.DialogResult]::Yes) { return $null }
            return (_SalutCorreuDefecte)
        } `
        -Desa {
            param($v)
            try {
                Write-JsonFile (_SalutCorreuPath) ([ordered]@{ assumpte = [string]$v['assumpte']; cos = [string]$v['cos'] }) 5
                [System.Windows.Forms.MessageBox]::Show('Text desat en aquest ordinador.', 'Text del correu', 'OK', 'Information') | Out-Null
                return $true
            } catch {
                [System.Windows.Forms.MessageBox]::Show("No s'ha pogut desar:`n$($_.Exception.Message)", 'Text del correu', 'OK', 'Error') | Out-Null
                return $false
            }
        })
}

# ----------------------------------------------------------------------------
# L'ENVIAMENT (el boto i l'automatic). Torna @{ Ok; Text }.
# ----------------------------------------------------------------------------
function _SalutSenseDestinatari { return ("No hi ha cap destinatari: posa'l a Configuraci" + [char]0x00F3 + " -> Configuraci" + [char]0x00F3 + " correu electr" + [char]0x00F2 + "nic -> Salut (adreces fixes).") }
function Send-SalutCorreu($res, [bool]$silenci, $ccoTriades = @()) {
    $cfgE = Get-CorreuEina 'salut'
    $to = [string]$cfgE.Fixes
    if (-not $to) { return @{ Ok = $false; Text = (_SalutSenseDestinatari) } }
    $motiu = Test-CorreuViaLlest $cfgE.Via
    if ($motiu) { return @{ Ok = $false; Text = $motiu } }
    $t = _LoadSalutCorreu
    $quan = Get-Date
    $cco = if ($null -ne $cfgE.Cco) { [string]$cfgE.Cco } else { '' }
    if (-not $silenci -and @($ccoTriades).Count -gt 0) { $cco = _CorreuCcoAmb $cco $ccoTriades }
    $ses = $null
    try {
        $fitxer = New-SalutExcel $res
        $ses = Open-CorreuSessio $cfgE.Via
        Send-CorreuSessio $ses $to $cco (_SalutFillPh ([string]$t['assumpte']) $res $quan) (_CosAHtml (_SalutFillPh ([string]$t['cos']) $res $quan)) '' @([string]$fitxer)
    } catch {
        return @{ Ok = $false; Text = $(if ($null -eq $ses) { [string]$_.Exception.Message } else { _CorreuSessioError $ses $_ }) }
    } finally { Close-CorreuSessio $ses }
    # A PARTIR D'AQUI EL CORREU JA HA SORTIT: res no pot fer que es torni a enviar.
    $esb = ($cfgE.Via -eq 'outlook-esborrany')
    $txt = ($(if ($esb) { "Correu desat a Esborranys de l'Outlook" } else { 'Correu enviat' }) + ' per a ' + $to + $(if ($cco) { ' (CCO: ' + $cco + ')' } else { '' }) + '.')
    try { Save-SalutFoto $res.Ara ([string]$res.Origen) $quan }
    catch { $txt += " ATENCI$([char]0x00D3): no s'ha pogut apuntar amb quina base s'ha enviat, i el proper correu repetir$([char]0x00E0) aquests canvis: " + $_.Exception.Message }
    try {
        if ($esb -and $silenci) { Add-CorreuEsborranysPendents 'Salut' @(('Activitats de Salut (' + $to + ')')) }
        [void](_SalutAutoDesaEstat @{ mode = $(if ($silenci) { 'auto' } else { 'manual' }); enviat_el = $quan.ToString('o') })
    } catch { }
    return @{ Ok = $true; Text = $txt }
}

# ----------------------------------------------------------------------------
# L'AUTOMATIC
# ----------------------------------------------------------------------------
# La passada (SalutAuto.ps1). Torna @{ Ok; Error }.
function Invoke-SalutAuto {
    $caixa = @{ Ok = $false; Text = '' }
    $lliure = Invoke-AmbMutexUnic $Script:SalutMutexNom {
        $res = Get-SalutResultat
        if (-not $res.Ok) { $caixa.Text = [string]$res.Error }
        elseif ($res.Sospita) { $caixa.Text = ("No s'ha enviat: " + $res.Sospita + ". Mira-ho a la rajola 'Correu Salut'.") }
        else {
            $e = Send-SalutCorreu $res $true
            $caixa.Ok = [bool]$e.Ok; $caixa.Text = [string]$e.Text
            if ($e.Ok) { _SalutLog ((@($res.Resum.Keys) | ForEach-Object { [string]$_ + ': ' + [string]$res.Resum[$_] }) -join '; ') }
        }
    }
    [void](_SalutAutoDesaEstat $(if ($lliure) { Get-AutoResultatEstat (_SalutAutoEstat) $caixa.Ok $caixa.Text (Get-Date) } else { @{ auto_el = (Get-Date).ToString('o') } }))
    if (-not $lliure) { $caixa.Text = "ja se n'esta fent una" }
    _SalutLog ($(if ($caixa.Ok) { '' } else { 'ATURAT: ' }) + ($caixa.Text -replace "`r?`n", ' '))
    return @{ Ok = $caixa.Ok; Error = $(if ($caixa.Ok) { '' } else { $caixa.Text }) }
}
function Start-SalutAuto { return (Start-ProcesAutoUnic 'salut' 'SalutAuto.ps1') }
function Invoke-SalutAutoSiToca {
    $est = _SalutAutoEstat
    if (-not [bool]$est['auto']) { return $false }
    if (-not (Test-ProgramacioToca 'salut' (Get-Date) $est['auto_el']) -and -not (Test-AutoReintentToca $est (Get-Date))) { return $false }
    return (Invoke-AutoConfirmat 'salut' { Start-SalutAuto })
}

[void]$Script:RellotgeGanxos.Despres.Add({ Show-AutoFallatSiCal 'Correu Salut' (_SalutAutoEstat) { param($c) _SalutAutoDesaEstat $c } })
Register-ProgramacioAuto 'salut' 'Correu Salut' 2 'setmanes' 1
$Script:ModesAuto['salut'] = @{
    Titol     = 'Correu Salut'
    Actiu     = { $e = _SalutAutoEstat; [bool]$e['auto'] }
    DesaActiu = { param($on) _SalutAutoDesaEstat @{ auto = [bool]$on } }
    UltimMode = { $e = _SalutAutoEstat; [string]$e['mode'] }
    SiToca    = { Invoke-SalutAutoSiToca }
    Requisit  = { if ([string](Get-CorreuEina 'salut').Fixes) { return '' }; return (_SalutSenseDestinatari) }
    TipA      = { Get-AutoTipText "s'envia al departament de Salut l'Excel amb les altes, els canvis de nom i les baixes" 'salut' }
    TipM      = ("Mode MANUAL: nom" + [char]0x00E9 + "s s'envia quan ho fas des de la rajola. Clica per posar-ho en autom" + [char]0x00E0 + "tic.")
}

# El correu de prova: tot igual, pero a l'adreca de prova i SENSE desar la foto.
$Script:CorreuProves['salut'] = {
    param($gia, $cache, $cfgE)
    $t = _LoadSalutCorreu
    $quan = Get-Date
    $res = Get-SalutResultat
    $adj = @()
    if ($res.Ok) { try { $adj = @(New-SalutExcel $res) } catch { $res = @{ Ok = $false; Error = [string]$_.Exception.Message } } }
    $html = _CosAHtml (_SalutFillPh ([string]$t['cos']) $res $quan)
    if (-not $res.Ok) { $html = '<p><i>(Sense adjunt: no s''ha pogut fer l''Excel. ' + [System.Net.WebUtility]::HtmlEncode(([string]$res.Error -replace "`r?`n", ' ')) + ')</i></p>' + $html }
    return @{ Assumpte = (_SalutFillPh ([string]$t['assumpte']) $res $quan); Html = $html; Destinataris = @(_CorreuLlistaAdreces ([string]$cfgE.Fixes)); Adjunts = $adj; CcoAbans = '' }
}
$Script:CorreuCcoAbans['salut'] = { '' }
$Script:CorreuTextosEditors['salut'] = @{ Desc = "El correu al departament de Salut amb les altes, els canvis de nom i les baixes."; Obre = { Invoke-SalutCorreuTextos } }

# ----------------------------------------------------------------------------
# LA FINESTRA DE LA RAJOLA
# ----------------------------------------------------------------------------
function Invoke-Salut {
    $titol = 'Correu Salut'
    [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::WaitCursor
    $res = Get-SalutResultat
    [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::Default
    if (-not $res.Ok) { [System.Windows.Forms.MessageBox]::Show("No s'han pogut llegir les activitats de Salut:`n`n" + $res.Error, $titol, 'OK', 'Warning') | Out-Null; return }
    $form = _NewForm
    $form.Text = $titol
    $form.ClientSize = New-Object System.Drawing.Size(540, 320)
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false
    $to = [string](Get-CorreuEina 'salut').Fixes
    $l = New-Object System.Windows.Forms.Label
    $l.Location = New-Object System.Drawing.Point(20, 74)
    $l.Size = New-Object System.Drawing.Size(500, 190)
    $l.Text = (@(
        ('Base de dades: ' + $res.Origen)
        $(if ($res.Desde) { 'Es compara amb: ' + $res.Desde } else { 'No hi ha cap base anterior per comparar: nomes hi anira la fulla Salut.' })
        ''
        @(@($res.Resum.Keys) | ForEach-Object { '    ' + [string]$_ + ': ' + [string]$res.Resum[$_] })
        ''
        $(if ($to) { 'Per a: ' + $to } else { _SalutSenseDestinatari })
        $(if ($res.Sospita) { 'ATENCI' + [char]0x00D3 + ': ' + $res.Sospita + '.' })
    ) -join "`r`n")
    [void]$form.Controls.Add($l)
    [void](_AddPeuBotons $form @(@{ Nom = 'Tanca'; Text = 'Tancar'; Clic = { $form.Close() }.GetNewClosure() }) @(
        @{ Nom = 'Xls'; Text = "Fer l'Excel"; Clic = {
            try { [void](Open-PerUsuari (New-SalutExcel $res)) } catch { [System.Windows.Forms.MessageBox]::Show("No s'ha pogut fer l'Excel:`n" + $_.Exception.Message, $titol, 'OK', 'Error') | Out-Null }
        }.GetNewClosure() },
        @{ Nom = 'Env'; Text = 'Enviar per correu'; Estil = 'primari'; Clic = {
            if ($res.Sospita -and [System.Windows.Forms.MessageBox]::Show(($res.Sospita + ".`n`nVols enviar-ho igualment?"), $titol, 'YesNo', 'Warning') -ne [System.Windows.Forms.DialogResult]::Yes) { return }
            $ccoT = Select-CorreuCcoTria 'salut'
            if (-not $ccoT.Ok) { return }
            $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
            try { $e = Send-SalutCorreu $res $false @($ccoT.Adreces) } finally { $form.Cursor = [System.Windows.Forms.Cursors]::Default }
            [System.Windows.Forms.MessageBox]::Show([string]$e.Text, $titol, 'OK', $(if ($e.Ok) { 'Information' } else { 'Warning' })) | Out-Null
            # Enviat: el que es veu ja no es el que toca comparar.
            if ($e.Ok) { $form.Close() }
        }.GetNewClosure() }) 276)
    [void](_AddBrandHeader $form $titol ("Altes, canvis de nom i baixes des de l'" + [char]0x00FA + "ltim correu") 56)
    [void]$form.ShowDialog()
    $form.Dispose()
}
