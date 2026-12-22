#requires -Version 5.1
<#
.SYNOPSIS
  QUE es pot pujar sol al GitHub (public): el nom i el contingut.

.DESCRIPTION
  Desembre 2026 (repas de seguretat amb l'usuari): la publicacio automatica
  (Publicacio.ps1) i Actualitzar.bat pujaven QUALSEVOL .json d'ESTRUCTURALS i
  de docs/dades sense mirar-ne el contingut, i el repositori es PUBLIC. Un dia
  que s'hi deixes per error un fitxer amb dades de debo (una exportacio, una
  llista de correus) sortiria a internet sense que ningu el revises. Ja havia
  passat: la llista de copia oculta del mobil, amb quatre correus de la
  feina, va arribar a l'historial.

  Ara:
    - NOM: una llista tancada (Test-PubNomPermes). Un fitxer nou a docs/dades
      no es puja fins que s'afegeix aqui, a posta.
    - CONTINGUT: cap correu, telefon ni DNI/NIE (Get-PubDadesPersonals), i
      l'activitats.json de docs/dades nomes si es la DEMO (les de debo van al
      Drive privat).

  NOMES DEFINEIX (regla 5 de CLAUDE.md): el carreguen Motor.ps1 (per a
  Publicacio.ps1) i ComprovaPublicacio.ps1 (per a Actualitzar.bat), que corre
  sol.
#>

# Els fitxers que es poden pujar sols. ESTRUCTURALS: els catalegs (.json de
# dalt de tot, n'hi pot haver de nous) i la capcalera en Word (Actualitzar.bat
# la puja amb 'add -u'). docs/dades: nomes els que fa el programa.
$Script:PubDadesPermesos = @('activitats.json', 'capcalera.json', 'conclusions.json', 'correu-format.json', 'email-textos.json', 'manifest.json', 'precintades.json')

function Test-PubNomPermes([string]$ruta) {
    $p = ([string]$ruta).Trim().Trim('"').Replace('\', '/')
    if ($p -match '^ESTRUCTURALS/[^/]+\.json$') { return $true }
    if ($p -eq 'ESTRUCTURALS/0 CAPCALERA.docx') { return $true }
    if ($p -match '^docs/dades/([^/]+)$') {
        $n = $Matches[1]
        return (($Script:PubDadesPermesos -contains $n) -or ($n -match '^cataleg-[A-Za-z0-9_ -]+\.json$'))
    }
    return $false
}

$Script:PubTelefonsPublics = @('933770212')

# Les dades personals que hi ha en un text: una llista de motius curts, buida
# si no n'hi ha. Els correus d'exemple de la documentacio (exemple.cat,
# example.com) no compten.
function Get-PubDadesPersonals([string]$text) {
    $out = New-Object System.Collections.Generic.List[string]
    if ([string]::IsNullOrEmpty($text)) { return @() }
    foreach ($m in [regex]::Matches($text, '[A-Za-z0-9._%+-]+@([A-Za-z0-9-]+\.)+[A-Za-z]{2,}')) {
        if ($m.Value -match '@(exemple|example)\.') { continue }
        [void]$out.Add('un correu (' + $m.Value + ')')
    }
    # Telefon: 9 xifres que comencen per 6, 7, 8 o 9, agrupades com sigui (612 34
    # 56 78, 93-377-02-12, +34 6...), i que no siguin el tros d'un numero mes
    # llarg (una coordenada, un identificador). El de l'Ajuntament es public i
    # surt al peu dels correus.
    foreach ($m in [regex]::Matches($text, '(?<![0-9.,\-/])(?:(?:\+|00)34[ .\-]?)?([6789](?:[ .\-]?[0-9]){8})(?![0-9])')) {
        if ($Script:PubTelefonsPublics -contains ($m.Groups[1].Value -replace '[^0-9]', '')) { continue }
        [void]$out.Add('un telefon (' + $m.Value + ')')
    }
    # DNI/NIE. Escrit seguit i en majuscula, sempre; amb punts, espais o en
    # minuscula, nomes si la LLETRA QUADRA (si no, "10.000.000 a" en seria un).
    foreach ($m in [regex]::Matches($text, '(?i)(?<![A-Z0-9.,])([XYZ][ .\-]?[0-9]\.?[0-9]{3}\.?[0-9]{3}|[0-9]{1,2}\.?[0-9]{3}\.?[0-9]{3})[ .\-]?([A-Z])(?![A-Z0-9])')) {
        $seguit = $m.Value -cmatch '^([0-9]{8}|[XYZ][0-9]{7})-?[A-Z]$'
        $num = ($m.Groups[1].Value.ToUpper() -replace '[^0-9XYZ]', '').Replace('X', '0').Replace('Y', '1').Replace('Z', '2')
        $quadra = ('TRWAGMYFPDXBNJZSQVHLCKE'[[int]([long]$num % 23)] -eq $m.Groups[2].Value.ToUpper()[0])
        if ($seguit -or $quadra) { [void]$out.Add('un DNI/NIE (' + $m.Value + ')') }
    }
    # CIF d'empresa (no els d'administracions, P/Q/S) i compte bancari.
    foreach ($m in [regex]::Matches($text, '(?<![A-Za-z0-9])[ABCDEFGHJNRUVW][ \-]?[0-9]{2}\.?[0-9]{3}\.?[0-9]{2}[0-9A-J](?![A-Za-z0-9])')) {
        [void]$out.Add('un CIF (' + $m.Value + ')')
    }
    foreach ($m in [regex]::Matches($text, '(?i)(?<![A-Z0-9])ES[0-9]{2}(?:[ \-]?[0-9]{4}){5}(?![0-9])')) {
        [void]$out.Add('un compte bancari')
    }
    return @($out)
}

# Motiu per no pujar AQUEST fitxer, o '' si es pot. $text: el contingut (si es
# un binari permes, no se'n mira el contingut).
function Get-PubMotiuFitxer([string]$ruta, [string]$text) {
    $p = ([string]$ruta).Trim().Trim('"').Replace('\', '/')
    if (-not (Test-PubNomPermes $p)) { return ($p + ': no es a la llista del que es pot pujar sol') }
    if ($p -notmatch '\.json$') { return '' }
    if ($p -eq 'docs/dades/activitats.json' -and $text -notmatch '"Source"\s*:\s*"DEMO"') {
        return ($p + ": no es la DEMO (les activitats de debo van al Drive privat, mai al GitHub)")
    }
    $d = @(Get-PubDadesPersonals $text)
    if ($d.Count -gt 0) {
        $mostra = @($d | Select-Object -First 3) -join ', '
        return ($p + ': porta ' + $mostra + $(if ($d.Count -gt 3) { ' i ' + ($d.Count - 3) + ' mes' } else { '' }))
    }
    return ''
}

# ELS COMMITS QUE ES PUJARIEN (origin/main..HEAD), un per un. Un 'push' puja tota
# la historia: si un commit porta una dada i el seguent la treu, el resultat
# final es net pero la dada queda publicada (desembre 2026: nomes es mirava el
# resultat final). Torna @{ Final; Mig }: els motius de com queden els fitxers
# i els dels commits de pel mig. Si git no respon, es un motiu: davant del
# dubte no es puja res.
function Get-PubMotiusCommits([string]$repo) {
    $final = New-Object System.Collections.Generic.List[string]
    $mig = New-Object System.Collections.Generic.List[string]
    $ErrorActionPreference = 'Continue'
    $shas = @(& git -C $repo rev-list --no-merges origin/main..HEAD 2>$null)
    if ($LASTEXITCODE -ne 0) { [void]$final.Add("no s'han pogut mirar els commits pendents de pujar"); return @{ Final = $final.ToArray(); Mig = @() } }
    $mira = {
        param([string]$ref, $noms, $llista)
        foreach ($n in @($noms)) {
            $n = ([string]$n).Trim()
            if ($n -eq '') { continue }
            $text = ''
            if ($n -match '\.json$') {
                $text = (@(& git -C $repo show ($ref + ':' + $n) 2>$null) -join "`n")
                if ($LASTEXITCODE -ne 0) { [void]$llista.Add($n + ": no s'ha pogut llegir"); continue }
            }
            $m = Get-PubMotiuFitxer $n $text
            if ($m -ne '' -and -not $llista.Contains($m)) { [void]$llista.Add($m) }
        }
    }
    & $mira 'HEAD' @(& git -C $repo -c core.quotePath=false diff --name-only --diff-filter=d origin/main HEAD -- ESTRUCTURALS docs/dades 2>$null) $final
    foreach ($s in $shas) {
        & $mira ([string]$s) @(& git -C $repo -c core.quotePath=false diff-tree --root --no-commit-id --name-only -r --diff-filter=d $s -- ESTRUCTURALS docs/dades 2>$null) $mig
    }
    return @{ Final = $final.ToArray(); Mig = $mig.ToArray() }
}
