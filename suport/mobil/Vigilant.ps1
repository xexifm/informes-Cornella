#requires -Version 5.1
<#
.SYNOPSIS
  Revisa UNA vegada si han arribat informes del mobil (via Drive) i els genera.

.DESCRIPTION
  Mira la carpeta d'entrada ($DriveEntradaDir, sincronitzada amb el Google Drive
  d'escriptori) o la carpeta de Drive per API. Per cada paquet *.json pendent
  (preparat al mobil), crida GenerarInforme.ps1 -DesDePaquet per generar el .docx
  complet i mou el paquet a Processats. Fa NOMES una passada i surt: no es queda
  vigilant en segon pla ni fa polling. El programa el llanca (una vegada) des del
  boto "Revisar entrades del mobil" del menu.

.PARAMETER ResultFile
  Ruta (opcional) on escriure el resum en JSON ({ ok, err, pending }) perque el
  programa que l'ha llancat el pugui mostrar.
#>
param(
    [string]$ResultFile
)

$ErrorActionPreference = 'Stop'
$ScriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
# Aquest script viu a suport/mobil/. El motor compartit (GenerarInforme.ps1)
# viu a suport/, que es el directori pare.
$SuportDir  = Split-Path -Parent $ScriptRoot

# Carreguem el MOTOR (nomes definicions) per obtenir les rutes de Drive
# ($DriveEntradaDir, $DriveProcessatsDir...). Som un script de consola: no
# volem WinForms. La generacio real es fa cridant GenerarInforme.ps1 com a
# proces independent (amb -DesDePaquet), per aïllar cada informe.
$MotorSenseGui = $true
. (Join-Path $SuportDir 'Motor.ps1')

$GenerarPs1 = Join-Path $SuportDir 'GenerarInforme.ps1'

# Comptadors del resum d'aquesta passada.
$Script:GeneratsOk  = 0
$Script:GeneratsErr = 0
$Script:Pendents    = 0
$Script:Esperen     = 0   # es queden a l'Entrada i es tornen a provar

# Genera l'informe en un proces a part amb el mode paquet. -ExecutionPolicy
# Bypass perque funcioni sense tocar politiques. Llanca si falla.
function _GeneraPaquet([string]$ruta) {
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $GenerarPs1 -DesDePaquet $ruta | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "GenerarInforme.ps1 ha retornat codi $LASTEXITCODE" }
}

# El que ha passat amb un paquet (Invoke-MobilPaquet, MobilCua.ps1) -> comptadors.
function _ComptaPaquet([string]$nom, [string]$que) {
    switch ($que) {
        'ok'     { $Script:GeneratsOk++ }
        'error'  { $Script:GeneratsErr++ }
        'espera' { $Script:Esperen++ }
    }
    Write-Host ("[{0}] {1}: {2}" -f (Get-Date -Format 'HH:mm:ss'), $nom, $que)
}

function _EnsureDir($d) {
    if (-not (Test-Path -LiteralPath $d)) { New-Item -ItemType Directory -Path $d -Force | Out-Null }
}

function Process-Pending {
    _EnsureDir $DriveEntradaDir
    _EnsureDir $DriveProcessatsDir
    # Els 'correu_*.json' son correus del mobil, no paquets: els envia el PC
    # (CorreuMobilCua.ps1).
    $pending = @(Get-ChildItem -LiteralPath $DriveEntradaDir -Filter '*.json' -File -ErrorAction SilentlyContinue |
               Where-Object { -not (Test-CorreuCuaNom $_.Name) } | Sort-Object LastWriteTime)
    $Script:Pendents += $pending.Count
    foreach ($f in $pending) {
        Write-Host ("[{0}] Paquet detectat: {1}" -f (Get-Date -Format 'HH:mm:ss'), $f.Name)
        # Sense reserva: la carpeta del Drive d'escriptori no en te (el mutex de
        # MobilAuto.ps1 ja evita fer-ho dues vegades en aquest PC).
        _ComptaPaquet $f.Name (Invoke-MobilPaquet @{ Id = $f.Name; Name = $f.Name; Fitxer = $f } @{
            Baixa  = { param($p) if (-not (Test-Path -LiteralPath $p.Fitxer.FullName)) { throw 'el fitxer ja no hi es' }; $p.Fitxer.FullName }
            Genera = { param($r) _GeneraPaquet $r }
            Mou    = {
                param($p)
                $dest = Join-Path $DriveProcessatsDir $p.Name
                if (Test-Path -LiteralPath $dest) {
                    $dest = Join-Path $DriveProcessatsDir ("{0}_{1}{2}" -f $p.Fitxer.BaseName, (Get-Date).ToString('yyyyMMdd-HHmmss'), $p.Fitxer.Extension)
                }
                Move-Item -LiteralPath $p.Fitxer.FullName -Destination $dest -Force -ErrorAction Stop
            }
            MouError = { param($p) Move-Item -LiteralPath $p.Fitxer.FullName -Destination (Join-Path $DriveProcessatsDir ($p.Fitxer.BaseName + '.error' + $p.Fitxer.Extension)) -Force -ErrorAction Stop }
        })
    }
}

# Mode API (mobil SENSE Drive d'escriptori): recull els paquets directament de
# la carpeta Entrada de Drive, els genera i els mou a Processats.
function Process-PendingApi {
    if (-not $DriveEntradaId -or -not $DriveProcessatsId) {
        Write-Host "Falten \$DriveEntradaId/\$DriveProcessatsId a config.ps1." -ForegroundColor Red
        return
    }
    $pending = @(Get-DriveChildren $DriveEntradaId '.json' | Where-Object { -not (Test-CorreuCuaNom $_.Name) })
    $Script:Pendents += $pending.Count
    foreach ($f in $pending) {
        Write-Host ("[{0}] Paquet detectat (Drive): {1}" -f (Get-Date -Format 'HH:mm:ss'), $f.Name)
        $tmp = Join-Path $env:TEMP ("paquet_" + [guid]::NewGuid().ToString() + ".json")
        try {
            _ComptaPaquet $f.Name (Invoke-MobilPaquet $f @{
                Reserva = { param($p) Lock-MobilCua $p.Id }
                Baixa   = {
                    param($p)
                    $content = Get-DriveFileText $p.Id
                    if ([string]::IsNullOrWhiteSpace($content)) { throw 'ha arribat buit' }
                    Set-Content -LiteralPath $tmp -Value $content -Encoding UTF8 -ErrorAction Stop
                    $tmp
                }
                Genera   = { param($r) _GeneraPaquet $r }
                Mou      = { param($p) Move-DriveFile $p.Id $DriveProcessatsId $DriveEntradaId }
                MouError = { param($p) Move-DriveFile $p.Id $DriveProcessatsId $DriveEntradaId }
            })
        } finally {
            if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
        }
    }
}

# Comprovacio inicial: si hi ha carpetes de Drive configurades (mode API) pero
# aquest PC encara NO esta autoritzat, llancem l'autorització abans de comencar.
# Aixi, en un PC nou, el Vigilant et demana el Secret un sol cop i continua.
if ($DriveEntradaId -and -not (Test-DriveApiConfigured)) {
    Write-Host ""
    Write-Host "Aquest PC encara NO esta autoritzat a Google Drive." -ForegroundColor Yellow
    Write-Host "Iniciem l'autoritzacio (et demanara el Secret un sol cop i s'obrira el navegador)..." -ForegroundColor Yellow
    Write-Host ""
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $ScriptRoot 'Authorize-Drive.ps1')
    Write-Host ""
    if (Test-DriveApiConfigured) {
        Write-Host "Autoritzacio correcta. Continuem amb la revisio." -ForegroundColor Green
    } else {
        Write-Host "No s'ha completat l'autoritzacio. Es treballara en mode carpeta local." -ForegroundColor Yellow
    }
    Write-Host ""
}

$UsaApi = Test-DriveApiConfigured

Write-Host "Revisar entrades del mobil (una passada)"
if ($UsaApi) {
    Write-Host "  Mode:       Google Drive per API (sense Drive d'escriptori)"
    Write-Host "  Entrada:    carpeta Drive $DriveEntradaId"
    Write-Host "  Processats: carpeta Drive $DriveProcessatsId"
} else {
    Write-Host "  Mode:       carpeta local de Drive d'escriptori"
    Write-Host "  Entrada:    $DriveEntradaDir"
    Write-Host "  Processats: $DriveProcessatsDir"
}

function Process-All {
    if ($UsaApi) { Process-PendingApi } else { Process-Pending }
}

# UNA sola passada i sortim (no hi ha bucle ni polling).
try { Process-All } catch { Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red; $Script:GeneratsErr++ }

Write-Host ""
Write-Host ("Fet. Pendents: {0}  -  Generats: {1}  -  Errors: {2}  -  Es tornaran a provar: {3}" -f $Script:Pendents, $Script:GeneratsOk, $Script:GeneratsErr, $Script:Esperen) -ForegroundColor Cyan

# Resum en JSON per al programa que ens ha llancat (si ens ha passat -ResultFile).
if (-not [string]::IsNullOrWhiteSpace($ResultFile)) {
    try {
        Write-JsonFile $ResultFile ([pscustomobject]@{ ok = $Script:GeneratsOk; err = $Script:GeneratsErr; pending = $Script:Pendents; esperen = $Script:Esperen }) 5
    } catch { }
}
