#requires -Version 5.1
<#
  Publicacio.ps1 - PUBLICAR AL MOBIL I A LA WEB sense Actualitzar.bat
  (desembre 2026).

  L'usuari: "imagina't que el programa ja es perfecte i no s'ha de tornar a
  actualitzar mai mes: hi ha alguna cosa que es faci en el proces
  d'actualitzacio que faci que el programa estigui desactualitzat?". N'hi
  havia dues, i nomes les feia Actualitzar.bat:
    - el MAPA PUBLIC de precintades (docs/dades/precintades.json, el serveix
      GitHub Pages): es refeia amb l'ultima base i es pujava;
    - les DADES DEL MOBIL que surten dels cataleg (docs/dades/cataleg-*.json,
      conclusions, capcalera, correu-format) i a qui va el correu del mobil
      (email-textos.json): el mobil no veia un cataleg editat fins que
      s'actualitzava.
  Ara les fa aquesta passada, en un proces a part (PublicacioAuto.ps1):
    - quan acaba be cada baixada del GIA (GiaBaixada.ps1): 'tot' (cada dia);
    - en tancar l'editor de catalegs i en desar a qui va el correu del mobil:
      'cataleg' (el mapa no, que vol l'Excel i no ha canviat).
  Actualitzar.bat ja no fa ni el mapa ni la pujada de les activitats al Drive
  (aquesta, la fa la baixada del GIA).

  EL GIT, AMB COMPTE (vegeu documentacio/actualitzar-i-catalegs.md):
    - nomes a la branca main, sense un rebase o merge a mitges, i nomes si a
      l'index no hi ha res mes que el que es publica;
    - nomes .json d'ESTRUCTURALS i de docs/dades: MAI '0 CAPCALERA.docx' (un
      binari que canvia a les dues bandes no es pot fusionar: aixo ho decideix
      Actualitzar.bat, amb la copia i l'avis);
    - si el push no va (GitHub te coses que aquest PC encara no te: hi ha una
      actualitzacio pendent; o no hi ha xarxa), el commit es DESFA amb un
      'reset --soft': els fitxers queden com estaven (canviats, a l'index) i
      Actualitzar.bat els tracta com sempre (copia, commit, pull). Un commit
      sense pujar seria perillos: la copia de seguretat d'Actualitzar.bat
      nomes mirava el 'git status' (ara tambe mira els commits sense pujar,
      Invoke-CatalegsBackup, per si de cas);
    - mai demana res (GIT_TERMINAL_PROMPT=0, GCM_INTERACTIVE=never) i cada
      ordre te temps maxim.

  NOMES DEFINEIX FUNCIONS (i el registre del ganxo).
#>

$Script:PubMutexNom = 'Global\InformesCornella.Publicacio'
$Script:PubMissatge = 'Mobil i web publicats des del programa'

function _PubLog([string]$msg) { Write-AutoLog 'publicacio-log.txt' $msg }

# Un fitxer es pot publicar sol? PURA. Nomes els .json de dalt de tot
# d'ESTRUCTURALS i de docs/dades (el que Actualitzar.bat ja pujava).
function _PubEsPublicable([string]$ruta) {
    $p = ([string]$ruta).Trim().Trim('"').Replace('\', '/')
    return ($p -match '^(ESTRUCTURALS|docs/dades)/[^/]+\.json$')
}

# Que impedeix publicar? PURA: torna el motiu o ''.
function _PubMotiuNoEsPot([string]$branca, [bool]$aMitges, [string[]]$altresAlIndex) {
    if ([string]::IsNullOrWhiteSpace($branca)) { return "no es un clone de git (o el git no hi es)" }
    if ($branca.Trim() -ne 'main') { return ("el clone es a la branca '" + $branca.Trim() + "', no a main") }
    if ($aMitges) { return "hi ha un rebase o un merge a mitges (ho resol Actualitzar.bat)" }
    $a = @($altresAlIndex | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    if ($a.Count -gt 0) { return ("a l'index hi ha altres canvis (" + ($a -join ', ') + "): ho fa Actualitzar.bat") }
    return ''
}

# Una ordre de git, sense finestra, sense preguntar res i amb temps maxim.
# Torna @{ Codi; Out; Err } (Codi -1: no ha arrencat o no ha acabat a temps).
function _PubGit([string]$repo, [string[]]$parts, [int]$segons = 60) {
    $r = @{ Codi = -1; Out = ''; Err = '' }
    try {
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = 'git'
        $a = @('-C', $repo.TrimEnd('\', '/'), '-c', 'maintenance.auto=false', '-c', 'gc.auto=0', '-c', 'core.quotePath=false') + @($parts)
        $psi.Arguments = (($a | ForEach-Object { $x = [string]$_; if ($x -match '[\s"*]' -or $x -eq '') { '"' + $x.Replace('"', '\"') + '"' } else { $x } }) -join ' ')
        $psi.UseShellExecute = $false
        $psi.CreateNoWindow = $true
        $psi.RedirectStandardOutput = $true
        $psi.RedirectStandardError = $true
        $psi.EnvironmentVariables['GIT_TERMINAL_PROMPT'] = '0'
        $psi.EnvironmentVariables['GIT_ASK_YESNO'] = 'false'
        $psi.EnvironmentVariables['GCM_INTERACTIVE'] = 'never'
        $p = [System.Diagnostics.Process]::Start($psi)
        $tOut = $p.StandardOutput.ReadToEndAsync()
        $tErr = $p.StandardError.ReadToEndAsync()
        if (-not $p.WaitForExit($segons * 1000)) { try { $p.Kill() } catch { }; $r.Err = 'temps esgotat'; return $r }
        $p.WaitForExit()
        $r.Out = [string]$tOut.Result; $r.Err = [string]$tErr.Result; $r.Codi = [int]$p.ExitCode
    } catch { $r.Err = [string]$_.Exception.Message }
    return $r
}

function _PubLinies([string]$t) { return @(([string]$t) -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' }) }

# EL GIT: commit dels .json canviats i push. Torna @{ Estat; Detall }:
#   'res'      no hi havia res de nou;
#   'pujat'    publicat;
#   'pendent'  no s'ha pogut pujar: el commit s'ha desfet i es pujara la
#              propera vegada (o amb Actualitzar.bat);
#   'no'       no s'ha tocat res (motiu al Detall).
function Invoke-PublicacioGit([string]$repo, [string]$missatge = $Script:PubMissatge) {
    $b = _PubGit $repo @('rev-parse', '--abbrev-ref', 'HEAD') 20
    $branca = if ($b.Codi -eq 0) { ([string]$b.Out).Trim() } else { '' }
    $gd = Join-Path $repo '.git'
    $aMitges = $false
    foreach ($m in @('rebase-merge', 'rebase-apply', 'MERGE_HEAD', 'index.lock')) { if (Test-Path -LiteralPath (Join-Path $gd $m)) { $aMitges = $true } }
    $ix = _PubGit $repo @('diff', '--cached', '--name-only') 20
    $altres = @(_PubLinies $ix.Out | Where-Object { -not (_PubEsPublicable $_) })
    $motiu = _PubMotiuNoEsPot $branca $aMitges $altres
    if ($motiu -ne '') { return @{ Estat = 'no'; Detall = $motiu } }

    # Les linies del status SENSE retallar: la primera columna pot ser un espai
    # (' M ruta') i la ruta comenca sempre a la quarta. -uall: un fitxer nou
    # dins d'una carpeta nova surt pel seu nom, no com la carpeta.
    $st = _PubGit $repo @('status', '--porcelain', '-uall', '--', 'ESTRUCTURALS', 'docs/dades') 30
    $nous = @(([string]$st.Out) -split "`r?`n" | Where-Object { $_.Length -gt 3 } | ForEach-Object { $_.Substring(3).Trim().Trim('"') } | Where-Object { _PubEsPublicable $_ })
    if ($nous.Count -eq 0) { return @{ Estat = 'res'; Detall = '' } }
    # El CONTINGUT (PublicacioFiltre.ps1): el repositori es public, i un .json
    # amb correus, telefons o DNI no puja mai sol, encara que el nom quadri.
    $motius = @(foreach ($n in $nous) {
        $t = ''
        try { $t = [System.IO.File]::ReadAllText((Join-Path $repo $n)) } catch { ($n + ": no s'ha pogut llegir"); continue }
        $m = Get-PubMotiuFitxer $n $t (Get-PubTextGit $repo 'origin/main' $n).Text
        if ($m -ne '') { $m }
    })
    if ($motius.Count -gt 0) { return @{ Estat = 'no'; Detall = ('no es puja res: ' + ($motius -join '; ')) } }
    $add = _PubGit $repo (@('add', '--') + $nous) 30
    if ($add.Codi -ne 0) { return @{ Estat = 'no'; Detall = ('git add: ' + ([string]$add.Err).Trim()) } }
    $c = _PubGit $repo @('-c', "user.name=Generador d'informes", '-c', 'user.email=generador@local', 'commit', '-q', '-m', $missatge) 30
    if ($c.Codi -ne 0) { return @{ Estat = 'no'; Detall = ('git commit: ' + ([string]$c.Err + [string]$c.Out).Trim()) } }
    $sha = ([string](_PubGit $repo @('rev-parse', 'HEAD') 20).Out).Trim()
    # El push puja TAMBE els commits d'abans que no havien pujat (p. ex. els que
    # Actualitzar.bat ha aturat): es miren tots.
    $pend = Get-PubMotiusCommits $repo
    $dol = @(@($pend.Final) + @($pend.Mig) | Select-Object -Unique)
    if ($dol.Count -gt 0) {
        [void](_PubGit $repo @('reset', '--soft', 'HEAD~1') 30)
        return @{ Estat = 'no'; Detall = ('no es puja res, hi ha commits pendents que no es poden fer publics: ' + ($dol -join '; ')) }
    }
    $p = _PubGit $repo @('push', 'origin', 'main') 120
    if ($p.Codi -eq 0) { return @{ Estat = 'pujat'; Detall = ($nous -join ', ') } }
    # No ha pujat: es desfa el commit (nomes si encara es el nostre).
    $ara = ([string](_PubGit $repo @('rev-parse', 'HEAD') 20).Out).Trim()
    if ($ara -ne '' -and $ara -eq $sha) { [void](_PubGit $repo @('reset', '--soft', 'HEAD~1') 30) }
    return @{ Estat = 'pendent'; Detall = ([string]$p.Err).Trim() }
}

# SI EL FILTRE HO ATURA, S'HA DE VEURE (desembre 2026): corre en un proces sense
# finestra i nomes ho sabia el registre. Es deixa escrit i el menu ho ensenya un
# cop (el rellotge). Una passada bona ho esborra.
function _PubAvisFitxer { return [string](Join-Path $Script:SettingsDir 'publicacio-avis.txt') }
function Set-PubAvis($r) {
    $f = _PubAvisFitxer
    try {
        if ([string]$r.Estat -eq 'no' -and ([string]$r.Detall).StartsWith('no es puja res')) {
            [System.IO.File]::WriteAllText($f, [string]$r.Detall, (New-Object System.Text.UTF8Encoding($false)))
        } elseif (@('res', 'pujat') -contains [string]$r.Estat -and (Test-Path -LiteralPath $f)) { Remove-Item -LiteralPath $f -Force }
    } catch { _PubLog ("L'avis no s'ha pogut desar: " + $_.Exception.Message) }
}
# El text pendent d'ensenyar, o ''. El treu del disc: surt una sola vegada.
function Read-PubAvis {
    $f = _PubAvisFitxer
    if (-not (Test-Path -LiteralPath $f)) { return '' }
    try { $t = [System.IO.File]::ReadAllText($f); Remove-Item -LiteralPath $f -Force -ErrorAction Stop } catch { return '' }
    return ("Els canvis no s'han publicat al m" + [char]0x00F2 + "bil ni a la web: hi ha dades que no es poden fer p" + [char]0x00FA + "bliques.`n`n" + $t +
            "`n`nTreu-les del cat" + [char]0x00E0 + "leg i es tornar" + [char]0x00E0 + " a provar en tancar l'editor.")
}

# LA PASSADA. $parts: 'tot' (el mapa de precintades + les dades dels catalegs)
# o 'cataleg' (nomes les dades dels catalegs). Mai llanca.
function Invoke-PublicacioPassada([string]$parts = 'tot') {
    $caixa = @{ R = $null }
    $lliure = Invoke-AmbMutexUnic $Script:PubMutexNom {
        $fets = New-Object System.Collections.ArrayList
        if ($parts -eq 'tot') {
            $c = Invoke-ScriptAmagat (Join-Path 'rutes' 'Precintades.ps1') @() 15
            if ($c -ne 0) { _PubLog ("El mapa de precintades no s'ha pogut refer (codi " + $c + ').') } else { [void]$fets.Add('mapa de precintades') }
        }
        $c = Invoke-ScriptAmagat (Join-Path 'mobil' 'ExportaDades.ps1') @('-Plantilles') 15
        if ($c -ne 0) { _PubLog ("Les dades dels catalegs per al mobil no s'han pogut refer (codi " + $c + ').') } else { [void]$fets.Add('dades dels catalegs') }
        $caixa.R = Invoke-PublicacioGit $RepoRoot
        Set-PubAvis $caixa.R
        _PubLog (($fets -join ' + ') + ' -> ' + [string]$caixa.R.Estat + $(if ([string]$caixa.R.Detall) { ': ' + [string]$caixa.R.Detall } else { '' }))
    }
    if (-not $lliure) { _PubLog 'Ja se n''esta fent una, no es fa res.'; return @{ Estat = 'ocupat'; Detall = '' } }
    return $caixa.R
}

# Des del programa (l'editor, el correu): en segon pla, sense esperar.
function Start-Publicacio([string]$parts = 'cataleg') {
    return ($null -ne (Start-ScriptSegonPla 'PublicacioAuto.ps1' @($parts)))
}

function Show-PubAvisSiCal {
    $t = Read-PubAvis
    if ($t -ne '') { [void][System.Windows.Forms.MessageBox]::Show($t, 'Publicar al mobil i a la web', 'OK', 'Warning') }
}
[void]$Script:RellotgeGanxos.Despres.Add({ Show-PubAvisSiCal })
