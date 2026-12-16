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
    # Telefon: 9 xifres que comencen per 6, 7, 8 o 9, amb o sense espais o
    # punts entre grups, i que no siguin el tros d'un numero mes llarg (una
    # coordenada, un identificador).
    foreach ($m in [regex]::Matches($text, '(?<![0-9.,])[6789][0-9]{2}([ .]?[0-9]{2,3}){3}(?![0-9])')) {
        $x = $m.Value -replace '[ .]', ''
        if ($x.Length -eq 9) { [void]$out.Add('un telefon (' + $m.Value + ')') }
    }
    foreach ($m in [regex]::Matches($text, '(?<![A-Za-z0-9])([0-9]{8}|[XYZ][0-9]{7})-?[A-Z](?![A-Za-z0-9])')) {
        [void]$out.Add('un DNI/NIE (' + $m.Value + ')')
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
