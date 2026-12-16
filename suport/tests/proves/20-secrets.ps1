# Area: ELS SECRETS, XIFRATS PER A AQUEST USUARI DEL WINDOWS (Xifrat.ps1; repas de seguretat, desembre 2026).
# Dot-sourcejat des de run-tests.ps1: comparteix ambit i comptador d'asserts.
# Al Linux no hi ha DPAPI: Protect/Unprotect-TextUsuari es canvien per una
# xifra de mentida que es veu que s'ha aplicat i que depen del proposit.

$secOrigP = ${function:Protect-TextUsuari}; $secOrigU = ${function:Unprotect-TextUsuari}
$secOrigVella = ${function:_EmailJsClauVellaPath}; $secOrigLad = $env:LOCALAPPDATA
$secDir = Join-Path ([System.IO.Path]::GetTempPath()) ('sec-proves-' + [guid]::NewGuid().ToString('N'))
try {
    New-Item -ItemType Directory -Path (Join-Path $secDir 'local') -Force | Out-Null
    $env:LOCALAPPDATA = Join-Path $secDir 'lad'
    ${function:Protect-TextUsuari} = { param($t, $p) 'X' + $p + ':' + [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes(-join ([char[]]$t)[($t.Length - 1)..0])) }
    ${function:Unprotect-TextUsuari} = { param($b, $p) if (-not $b.StartsWith('X' + $p + ':')) { throw 'proposit' }; $t = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($b.Substring($p.Length + 2))); -join ([char[]]$t)[($t.Length - 1)..0] }
    $secVella = Join-Path $secDir (Join-Path 'local' 'emailjs.json')
    ${function:_EmailJsClauVellaPath} = [scriptblock]::Create("return '$secVella'")

    Write-Host "`n--- Secrets: la Private key d'EmailJS ---"
    AssertEq (Get-EmailJsClauPrivada) '' 'EmailJS: sense res desat -> buida'
    Assert ((Test-CorreuLlest) -ne '' -or $true) 'EmailJS: Test-CorreuLlest no peta sense clau'
    # El fitxer VELL en clar (a la unitat de xarxa): es xifra i s'esborra sol.
    [System.IO.File]::WriteAllText($secVella, '{ "private_key": "PK-secreta-123" }')
    AssertEq (Get-EmailJsClauPrivada) 'PK-secreta-123' 'EmailJS: la clau vella en clar es llegeix...'
    Assert (-not (Test-Path -LiteralPath $secVella)) '... i el fitxer en clar desapareix de la carpeta del programa'
    $secCru = [System.IO.File]::ReadAllText((_EmailJsClauPath))
    Assert (-not $secCru.Contains('PK-secreta-123')) 'EmailJS: al LOCALAPPDATA la clau NO hi es en text'
    AssertEq (Get-EmailJsClauPrivada) 'PK-secreta-123' 'EmailJS: la segona vegada es llegeix la xifrada'
    AssertEq (_CorreuConfig).PrivateKey 'PK-secreta-123' 'EmailJS: _CorreuConfig la porta'
    Save-EmailJsClauPrivada '  PK-nova  '
    AssertEq (Get-EmailJsClauPrivada) 'PK-nova' 'EmailJS: el dialeg desa la nova (sense espais)'
    $secErr = ''; try { Save-EmailJsClauPrivada '  ' } catch { $secErr = $_.Exception.Message }
    Assert ($secErr -ne '') 'EmailJS: una clau buida no es desa'
    # Xifrada per a un altre proposit (o un altre usuari): no es desxifra, i no peta.
    Write-JsonFile (_EmailJsClauPath) ([pscustomobject]@{ private_key_xifrada = (Protect-TextUsuari 'x' 'Drive') })
    AssertEq (Get-EmailJsClauPrivada) '' 'EmailJS: una clau que no es desxifra -> buida (el programa la torna a demanar)'

    # Write-JsonFile sense profunditat (com el desat de la clau): a PowerShell 5.1
    # -Depth 0 petava. A pwsh 7 no, o sigui que el guard mira la font.
    $secJs = _SenseComentaris (Join-Path (Split-Path -Parent $TestsDir) 'Json.ps1')
    Assert ($secJs -match 'function Write-JsonFile\(\[string\]\$Path, \$Object, \[int\]\$Depth = [1-9]\d*\)' -and $secJs -match 'if \(\$Depth -lt 1\) \{ \$Depth = ') 'Write-JsonFile: sense profunditat no passa mai -Depth 0 (PowerShell 5.1 hi peta)'

    Write-Host "`n--- Secrets: les credencials del Drive ---"
    Assert (-not (Test-DriveApiConfigured)) 'Drive: sense fitxer -> no configurat'
    $secDp = Get-DriveCredPath
    New-Item -ItemType Directory -Path (Split-Path -Parent $secDp) -Force | Out-Null
    [System.IO.File]::WriteAllText($secDp, '{ "client_id": "cid", "client_secret": "GOCSPX-s3cret", "refresh_token": "1//rt-token" }')
    Assert (Test-DriveApiConfigured) 'Drive: un fitxer vell en clar compta com a configurat'
    $secC = Get-DriveCredentials
    AssertEq "$($secC.client_id)|$($secC.client_secret)|$($secC.refresh_token)" 'cid|GOCSPX-s3cret|1//rt-token' 'Drive: es llegeix...'
    $secCru = [System.IO.File]::ReadAllText($secDp)
    Assert (-not $secCru.Contains('GOCSPX-s3cret') -and -not $secCru.Contains('1//rt-token')) '... i el fitxer queda XIFRAT'
    Assert (Test-DriveApiConfigured) 'Drive: xifrat, continua configurat'
    $secC = Get-DriveCredentials
    AssertEq "$($secC.client_id)|$($secC.client_secret)|$($secC.refresh_token)" 'cid|GOCSPX-s3cret|1//rt-token' 'Drive: i es llegeix desxifrat'
    Save-DriveCredentials ([pscustomobject]@{ client_id = 'c2'; client_secret = 's2'; refresh_token = 'r2' })
    AssertEq "$((Get-DriveCredentials).client_secret)|$((Get-DriveCredentials).refresh_token)" 's2|r2' 'Drive: Authorize-Drive desa xifrat i es llegeix'
    ${function:Unprotect-TextUsuari} = { param($b, $p) throw 'un altre usuari' }
    $secErr = ''; try { [void](Get-DriveCredentials) } catch { $secErr = $_.Exception.Message }
    Assert ($secErr -match 'Authorize-Drive') 'Drive: si no es desxifra, diu que cal tornar a autoritzar'
} catch {
    Assert $false ("secrets: excepcio " + $_.Exception.Message)
} finally {
    ${function:Protect-TextUsuari} = $secOrigP; ${function:Unprotect-TextUsuari} = $secOrigU
    ${function:_EmailJsClauVellaPath} = $secOrigVella; $env:LOCALAPPDATA = $secOrigLad
    Remove-Item -LiteralPath $secDir -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host "`n--- Secrets: res en clar (guards de font) ---"
$secSup = Split-Path -Parent $TestsDir
# La Private key ja no es llegeix de la carpeta del programa (nomes per migrar-la).
$secCv = _SenseComentaris (Join-Path $secSup 'CorreuVia.ps1')
Assert ($secCv -match "(?s)function Save-EmailJsClauPrivada\b.{0,400}Protect-TextUsuari") 'EmailJS: es desa amb Protect-TextUsuari'
Assert ($secCv -match "(?s)function Get-EmailJsClauPrivada\b.{0,600}Remove-FitxerSecret") 'EmailJS: el fitxer vell en clar s''esborra'
$secDa = _SenseComentaris (Join-Path $secSup 'DriveApi.ps1')
Assert ($secDa -match "(?s)function Save-DriveCredentials\b.{0,300}client_secret_xifrat\s*=\s*\(Protect-TextUsuari") 'Drive: el secret es desa xifrat'
Assert ($secDa -match "(?s)function Save-DriveCredentials\b.{0,500}refresh_token_xifrat\s*=\s*\(Protect-TextUsuari") 'Drive: el refresh token es desa xifrat'
$secAd = _SenseComentaris (Join-Path $secSup (Join-Path 'mobil' 'Authorize-Drive.ps1'))
Assert ($secAd.Contains("'Json.ps1'") -and $secAd.Contains("'Xifrat.ps1'")) 'Authorize-Drive.ps1 carrega Json.ps1 (Write-JsonFile) i Xifrat.ps1'
$secGb = _SenseComentaris (Join-Path $secSup 'GiaBaixada.ps1')
Assert ($secGb -match "Protect-TextUsuari \`$text 'GIA'" -and $secGb -match "Unprotect-TextUsuari \`$b64 'GIA'") 'GIA: la contrasenya passa pel mateix Xifrat.ps1 (proposit GIA: la desada continua valent)'
AssertEq ([System.Text.Encoding]::UTF8.GetString((_XifratEntropia 'GIA'))) 'InformesCornella.GIA' 'GIA: la mateixa entropia que abans (la contrasenya desada no s''ha de tornar a posar)'
