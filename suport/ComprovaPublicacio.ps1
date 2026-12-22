#requires -Version 5.1
<#
.SYNOPSIS
  Actualitzar.bat, ABANS de pujar: el que es pujaria es pot fer public?

.DESCRIPTION
  Desembre 2026 (repas de seguretat). Mira els fitxers d'ESTRUCTURALS i de
  docs/dades que han canviat als commits locals (origin/main..HEAD), CADA
  COMMIT i el resultat final, amb les mateixes regles que la publicacio del programa
  (PublicacioFiltre.ps1). Si n'hi ha cap que no es pot pujar, ho diu i surt
  amb codi 1: el .bat llavors NO fa el push i els commits es queden en local.
  Si el resultat final es net pero un commit de pel mig no ho era (la dada ja
  s'ha tret), els commits locals s'ajunten en un de sol, que ja no la porta.
#>
param([string]$Repo)

$ErrorActionPreference = 'Continue'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $Repo) { $Repo = Split-Path -Parent $here }
# Per comparar amb els noms del GIA (la copia de l'Excel d'aquest PC).
foreach ($f in @('Json.ps1', 'MemoriaCau.ps1', 'Excel.ps1')) { . (Join-Path $here $f) }
. (Join-Path $here 'PublicacioFiltre.ps1')

$r = Get-PubMotiusCommits $Repo
$motius = @($r.Final)
if ($motius.Count -eq 0 -and @($r.Mig).Count -eq 0) { exit 0 }
if ($motius.Count -eq 0) {
    # Nomes es pot ajuntar si som damunt d'origin/main i no hi ha res a mitges.
    & git -C $Repo merge-base --is-ancestor origin/main HEAD 2>$null
    $damunt = ($LASTEXITCODE -eq 0)
    & git -C $Repo diff --cached --quiet 2>$null
    if ($damunt -and $LASTEXITCODE -eq 0) {
        $abans = ([string](& git -C $Repo rev-parse HEAD)).Trim()
        & git -C $Repo reset -q --soft origin/main
        & git -C $Repo diff --cached --quiet 2>$null
        if ($LASTEXITCODE -ne 0) { & git -C $Repo -c user.name="Generador d'informes" -c user.email=generador@local commit -q -m 'Catalegs i dades del mobil actualitzats' 2>$null }
        $r = Get-PubMotiusCommits $Repo
        if (@($r.Final).Count -eq 0 -and @($r.Mig).Count -eq 0) { exit 0 }
        & git -C $Repo reset -q --soft $abans
    }
    $motius = @($r.Mig) + @($r.Final)
}
Write-Host ''
Write-Host ' ATURAT: no es puja res al GitHub (el repositori es public).' -ForegroundColor Red
foreach ($m in $motius) { Write-Host ('   - ' + $m) -ForegroundColor Red }
Write-Host ' Els canvis es queden en aquest PC. Treu les dades del fitxer i torna a executar Actualitzar.bat.'
exit 1
