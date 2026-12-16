#requires -Version 5.1
<#
.SYNOPSIS
  Xifrar un secret per a AQUEST usuari del Windows (DPAPI), en un sol lloc.

.DESCRIPTION
  Desembre 2026 (repas de seguretat amb l'usuari): la contrasenya del GIA ja
  anava xifrada, pero la clau privada d'EmailJS era en clar a
  local\emailjs.json -dins de la carpeta del programa, a la UNITAT DE XARXA,
  on la pot llegir qualsevol que tingui acces a la carpeta- i el permis del
  Google Drive (client_secret + refresh_token, que obre TOT el Drive del
  compte) era en clar a %LOCALAPPDATA%. Ara tots tres passen per aqui.

  DPAPI amb CurrentUser: nomes ho pot desxifrar el mateix usuari del Windows
  al mateix PC. Un fitxer copiat a un altre PC, a un altre usuari o des d'una
  copia de seguretat no serveix de res. L'$proposit va d'entropia: un secret
  desat per a una cosa no es desxifra demanant-lo per a una altra.

  NOMES DEFINEIX (regla 5 de CLAUDE.md): el carreguen Motor.ps1 i
  mobil\Authorize-Drive.ps1, que corre sol. Les proves (Linux, sense DPAPI)
  redefineixen Protect-TextUsuari / Unprotect-TextUsuari.
#>

function _XifratEntropia([string]$proposit) {
    return [System.Text.Encoding]::UTF8.GetBytes('InformesCornella.' + $proposit)
}

# El text xifrat, en base64. Llanca si no es pot (fora de Windows).
function Protect-TextUsuari([string]$text, [string]$proposit) {
    Add-Type -AssemblyName System.Security
    $b = [System.Security.Cryptography.ProtectedData]::Protect([System.Text.Encoding]::UTF8.GetBytes($text), (_XifratEntropia $proposit), [System.Security.Cryptography.DataProtectionScope]::CurrentUser)
    return [Convert]::ToBase64String($b)
}

# El text desxifrat. Llanca si no es d'aquest usuari, d'aquest PC o d'aquest
# proposit.
function Unprotect-TextUsuari([string]$b64, [string]$proposit) {
    Add-Type -AssemblyName System.Security
    $b = [System.Security.Cryptography.ProtectedData]::Unprotect([Convert]::FromBase64String($b64), (_XifratEntropia $proposit), [System.Security.Cryptography.DataProtectionScope]::CurrentUser)
    return [System.Text.Encoding]::UTF8.GetString($b)
}

# Esborra un fitxer que portava un secret en clar, sense deixar-lo a la
# paperera. Primer l'omple de zeros (a una unitat de xarxa no es garantia de
# res, pero no costa). Torna $true si ja no hi es.
function Remove-FitxerSecret([string]$ruta) {
    if ([string]::IsNullOrWhiteSpace($ruta) -or -not (Test-Path -LiteralPath $ruta)) { return $true }
    try {
        $n = (Get-Item -LiteralPath $ruta).Length
        if ($n -gt 0) { [System.IO.File]::WriteAllBytes($ruta, (New-Object byte[] $n)) }
    } catch { }
    try { Remove-Item -LiteralPath $ruta -Force -ErrorAction Stop; return $true } catch { return $false }
}
