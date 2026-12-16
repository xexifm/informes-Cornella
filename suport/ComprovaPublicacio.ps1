#requires -Version 5.1
<#
.SYNOPSIS
  Actualitzar.bat, ABANS de pujar: el que es pujaria es pot fer public?

.DESCRIPTION
  Desembre 2026 (repas de seguretat). Mira els fitxers d'ESTRUCTURALS i de
  docs/dades que han canviat als commits locals (origin/main..HEAD), tal com
  son al commit, amb les mateixes regles que la publicacio del programa
  (PublicacioFiltre.ps1). Si n'hi ha cap que no es pot pujar, ho diu i surt
  amb codi 1: el .bat llavors NO fa el push i els commits es queden en local.
#>
param([string]$Repo)

$ErrorActionPreference = 'Continue'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $Repo) { $Repo = Split-Path -Parent $here }
. (Join-Path $here 'PublicacioFiltre.ps1')

$noms = @(& git -C $Repo -c core.quotePath=false diff --name-only --diff-filter=d origin/main HEAD -- ESTRUCTURALS docs/dades 2>$null)
$motius = New-Object System.Collections.Generic.List[string]
foreach ($n in $noms) {
    $n = ([string]$n).Trim()
    if ($n -eq '') { continue }
    $text = ''
    if ($n -match '\.json$') {
        $text = (@(& git -C $Repo show ("HEAD:" + $n) 2>$null) -join "`n")
    }
    $m = Get-PubMotiuFitxer $n $text
    if ($m -ne '') { [void]$motius.Add($m) }
}
if ($motius.Count -eq 0) { exit 0 }
Write-Host ''
Write-Host ' ATURAT: no es puja res al GitHub (el repositori es public).' -ForegroundColor Red
foreach ($m in $motius) { Write-Host ('   - ' + $m) -ForegroundColor Red }
Write-Host ' Els canvis es queden en aquest PC. Treu les dades del fitxer i torna a executar Actualitzar.bat.'
exit 1
