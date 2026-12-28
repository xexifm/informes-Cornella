# Area: BAIXAR LA BASE DEL GIA SOLA (GiaBaixada.ps1, DevTools.ps1; desembre 2026).
# Dot-sourcejat des de run-tests.ps1: comparteix ambit i comptador d'asserts.

Write-Host "`n--- GIA: el nom del fitxer, si es un Excel, els que sobren ---"
$giaD = New-Object datetime(2026, 12, 14)
AssertEq (_GiaNomFitxer 'ExportacioActivitats_20261213.xls' 'ACTIVITATS' $giaD) 'ExportacioActivitats_20261213.xls' 'nom: el del GIA, si el programa ja el reconeix, es queda'
AssertEq (_GiaNomFitxer 'llistat.xls' 'ESTABLIMENTS' $giaD) 'ExportacioEstabliments_20261214.xls' 'nom: un que no reconeix -> el de sempre amb la data d''avui'
AssertEq (_GiaNomFitxer 'x.XLSX' 'ACTIVITATS' $giaD) 'ExportacioActivitats_20261214.xlsx' 'nom: conserva .xlsx'
AssertEq (_GiaNomFitxer 'ExportacioActivitats_20261213.xls' 'ESTABLIMENTS' $giaD) 'ExportacioEstabliments_20261214.xls' 'nom: el d''activitats no val per als establiments'
$giaOle = [byte[]](0xD0, 0xCF, 0x11, 0xE0, 0, 0, 0, 0)
AssertEq (_GiaMotiuFitxerDolent $giaOle 5000) '' 'Excel: OLE (xls) -> bo'
AssertEq (_GiaMotiuFitxerDolent ([byte[]](0x50, 0x4B, 3, 4)) 5000) '' 'Excel: PK (xlsx) -> bo'
AssertEq (_GiaMotiuFitxerDolent ([System.Text.Encoding]::UTF8.GetBytes('<html><table><tr><td>1</td></tr></table>')) 5000) '' 'Excel: un full en HTML -> bo'
Assert ((_GiaMotiuFitxerDolent ([System.Text.Encoding]::UTF8.GetBytes('<html><form action="login.asp"><input type="password">')) 5000) -match 'entrada') 'Excel: la pagina d''entrada -> dolent'
Assert ((_GiaMotiuFitxerDolent $giaOle 300) -match 'petit') 'Excel: massa petit -> dolent'
Assert ((_GiaMotiuFitxerDolent ([System.Text.Encoding]::UTF8.GetBytes('hola que tal')) 5000) -match 'no sembla') 'Excel: res que s''hi assembli -> dolent'
$giaTmp = Join-Path ([System.IO.Path]::GetTempPath()) ('gia-proves-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $giaTmp | Out-Null
try {
    foreach ($d in 1..12) { Set-Content -LiteralPath (Join-Path $giaTmp ('ExportacioActivitats_202612' + ('{0:00}' -f $d) + '.xls')) -Value 'x' }
    Set-Content -LiteralPath (Join-Path $giaTmp 'ExportacioEstabliments_20261201.xls') -Value 'x'
    Set-Content -LiteralPath (Join-Path $giaTmp 'meu.xlsx') -Value 'x'
    AssertEq ((@(_GiaSobrants $giaTmp 'ACTIVITATS' 10) | ForEach-Object { $_.Name } | Sort-Object) -join ',') 'ExportacioActivitats_20261201.xls,ExportacioActivitats_20261202.xls' 'sobrants: els dos mes vells d''activitats (es queden 10)'
    AssertEq (@(_GiaSobrants $giaTmp 'ESTABLIMENTS' 10).Count) 0 'sobrants: d''establiments n''hi ha un, no en sobra cap (i mai un fitxer que no es de la base)'
} finally { Remove-Item -LiteralPath $giaTmp -Recurse -Force -ErrorAction SilentlyContinue }

Write-Host "`n--- GIA: la copia setmanal ---"
AssertEq ((_GiaDillunsDe (New-Object datetime(2026, 12, 14))).ToString('yyyy-MM-dd')) '2026-12-14' 'setmana: un dilluns es el seu dilluns'
AssertEq ((_GiaDillunsDe (New-Object datetime(2026, 12, 20, 18, 0, 0))).ToString('yyyy-MM-dd')) '2026-12-14' 'setmana: el diumenge es de la setmana del dilluns d''abans'
AssertEq ((_GiaDillunsDe (New-Object datetime(2027, 1, 1))).ToString('yyyy-MM-dd')) '2026-12-28' 'setmana: el canvi d''any no la parteix'
$giaTmp = Join-Path ([System.IO.Path]::GetTempPath()) ('gia-copies-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $giaTmp | Out-Null
try {
    $giaCp = Join-Path $giaTmp 'copies'
    $giaF = { param($n) $p = Join-Path $giaTmp $n; Set-Content -LiteralPath $p -Value $n; $p }
    $c1 = _GiaCopiaSetmanal (& $giaF 'ExportacioActivitats_20261214.xls') $giaCp 'ACTIVITATS' 52
    AssertEq (Split-Path -Leaf $c1) 'ExportacioActivitats_20261214.xls' 'copia: la primera de la setmana es copia (i la carpeta es crea)'
    AssertEq (_GiaCopiaSetmanal (& $giaF 'ExportacioActivitats_20261218.xls') $giaCp 'ACTIVITATS' 52) '' 'copia: una altra de la mateixa setmana, no'
    AssertEq (Split-Path -Leaf (_GiaCopiaSetmanal (& $giaF 'ExportacioEstabliments_20261216.xls') $giaCp 'ESTABLIMENTS' 52)) 'ExportacioEstabliments_20261216.xls' 'copia: cada tipus te la seva'
    AssertEq (Split-Path -Leaf (_GiaCopiaSetmanal (& $giaF 'ExportacioActivitats_20261221.xls') $giaCp 'ACTIVITATS' 52)) 'ExportacioActivitats_20261221.xls' 'copia: la setmana seguent, si'
    AssertEq (Test-Path -LiteralPath (Join-Path $giaTmp 'ExportacioActivitats_20261221.xls')) $true 'copia: l''original es queda on era'
    [void](_GiaCopiaSetmanal (& $giaF 'ExportacioActivitats_20261228.xls') $giaCp 'ACTIVITATS' 2)
    AssertEq ((@(Get-ChildItem -LiteralPath $giaCp -File -Filter 'ExportacioActivitats_*') | ForEach-Object { $_.Name } | Sort-Object) -join ',') 'ExportacioActivitats_20261221.xls,ExportacioActivitats_20261228.xls' 'copia: se''n queden les N ultimes setmanes'
    AssertEq (@(Get-ChildItem -LiteralPath $giaCp -File -Filter 'ExportacioEstabliments_*').Count) 1 'copia: la poda d''un tipus no toca l''altre'
} finally { Remove-Item -LiteralPath $giaTmp -Recurse -Force -ErrorAction SilentlyContinue }
AssertEq ([string]$Script:LocalSubdirs['CopiesBase']) 'copies-base-dades' 'copia: a local\copies-base-dades (Get-LocalSubdir)'
AssertEq $Script:GiaCopiesQuedar 52 'copia: un any de setmanes'

AssertEq (_GiaFraseCredencials "Benvingut`nUsuari o contrasenya incorrectes.`nHas oblidat") 'Usuari o contrasenya incorrectes.' 'credencials: la frase de la web'
AssertEq (_GiaFraseCredencials "La contrasenya ha caducat") 'La contrasenya ha caducat' 'credencials: caducada'
AssertEq (_GiaFraseCredencials "Benvingut a la Xarxa Telematica") '' 'credencials: una pagina normal, res'
AssertEq (_DtUrlDelFitxerPort "53211`n/devtools/browser/abc-1") 'ws://127.0.0.1:53211/devtools/browser/abc-1' 'DevToolsActivePort: port i cami'
AssertEq (_DtUrlDelFitxerPort "53211`n") '' 'DevToolsActivePort: a mig escriure -> res'
AssertEq (_DtUrlDelFitxerPort "x`n/devtools/browser/a") '' 'DevToolsActivePort: sense port -> res'

Write-Host "`n--- GIA: quan toca (i el reintent al cap d'una hora) ---"
$giaSet = [pscustomobject]@{}
$giaAra = New-Object datetime(2026, 12, 14, 12, 40, 0)
$giaEst = { param($h) $e = [ordered]@{}; foreach ($k in $Script:GiaEstatPlantilla.Keys) { $e[$k] = $Script:GiaEstatPlantilla[$k] }; foreach ($k in $h.Keys) { $e[$k] = $h[$k] }; $e }
AssertEq (Get-ProgramacioText (Get-ProgramacioAuto 'giabase' $giaSet)) 'cada dia a les 12:30' 'per defecte cada dia a les 12:30 (abans dels altres, a les 13:00)'
AssertEq (Test-GiaBaixadaToca (& $giaEst @{}) $giaAra $giaSet) $false 'interruptor apagat -> no'
AssertEq (Test-GiaBaixadaToca (& $giaEst @{ auto = $true }) $giaAra $giaSet) $true 'encesa i mai baixada -> si'
AssertEq (Test-GiaBaixadaToca (& $giaEst @{ auto = $true; ok_el = $giaAra.AddMinutes(-5).ToString('o') }) $giaAra $giaSet) $false 'ja baixada despres de les 12:30 -> no'
AssertEq (Test-GiaBaixadaToca (& $giaEst @{ auto = $true; ok_el = $giaAra.AddDays(-1).ToString('o'); error_el = $giaAra.AddMinutes(-20).ToString('o'); error_tipus = 'web' }) $giaAra $giaSet) $false 'ha fallat fa 20 minuts -> encara no'
AssertEq (Test-GiaBaixadaToca (& $giaEst @{ auto = $true; ok_el = $giaAra.AddDays(-1).ToString('o'); error_el = $giaAra.AddMinutes(-61).ToString('o'); error_tipus = 'web' }) $giaAra $giaSet) $true 'ha fallat fa mes d''una hora -> torna a provar'
AssertEq (Test-GiaBaixadaToca (& $giaEst @{ auto = $true; ok_el = $giaAra.AddDays(-1).ToString('o'); error_el = $giaAra.AddDays(-1).ToString('o'); error_tipus = 'credencials' }) $giaAra $giaSet) $false 'la contrasenya no va -> no es torna a provar sola (podria bloquejar el compte)'
AssertEq (_GiaAvisText (& $giaEst @{ error_el = 'x'; error = 'e'; error_tipus = 'web'; fallades = '2' })) '' 'avis: dues fallades de la web, encara no'
Assert ((_GiaAvisText (& $giaEst @{ error_el = 'x'; error = 'e'; error_tipus = 'web'; fallades = '3' })) -match '3 vegades') 'avis: a la tercera, si'
Assert ((_GiaAvisText (& $giaEst @{ error_el = 'x'; error = 'e'; error_tipus = 'credencials'; fallades = '1' })) -match 'desar') 'avis: la contrasenya, a la primera'
AssertEq (_GiaAvisText (& $giaEst @{ error_el = 'x'; error = 'e'; error_tipus = 'credencials'; fallades = '1'; avisat = 'x' })) '' 'avis: el mateix error, nomes un cop'
Assert ($Script:ModesAuto.Contains('giabase') -and $Script:ScriptsSegonPla -contains 'GiaBaixadaAuto.ps1') 'giabase: al registre dels automatismes i al boto Aturar'
AssertEq (_ProcesEsDelSegonPla 'msedge.exe' ('msedge.exe --headless=new --user-data-dir="C:\Temp\' + $Script:GiaPerfilMarca + 'abc"')) 'segonpla' 'Aturar: l''Edge de la baixada del GIA'
AssertEq (_ProcesEsDelSegonPla 'msedge.exe' 'msedge.exe --profile-directory=Default') '' 'Aturar: l''Edge de l''usuari, mai'
AssertEq (Get-AvisAbansAuto 'giabase' ([pscustomobject]@{ AvisAbansAuto = [pscustomobject]@{ giabase = $true } })) $false 'l''avis abans no s''aplica a la baixada mateixa'

Write-Host "`n--- GIA: els altres automatismes s'esperen la baixada; la base d'avui no pregunta ---"
$giaOrigEstat = ${function:Get-GiaBaixadaEstat}; $giaOrigAcces = ${function:Get-GiaAcces}
try {
    ${function:Get-GiaAcces} = { @{ Usuari = 'u'; Contrasenya = 'p' } }
    ${function:Get-GiaBaixadaEstat} = { $e = [ordered]@{}; foreach ($k in $Script:GiaEstatPlantilla.Keys) { $e[$k] = $Script:GiaEstatPlantilla[$k] }; $e['auto'] = $true; $e }
    $Script:AvisAbans.Pendents = [ordered]@{}
    $giaLl = @{ N = 0 }
    $giaLlanca = { $giaLl.N++; $true }.GetNewClosure()
    AssertEq "$(Invoke-AutoConfirmat 'seguimentgia' $giaLlanca $giaSet $giaAra)|$($giaLl.N)|$($Script:AvisAbans.Pendents.Count)" 'False|0|0' 'la baixada toca: el Seguiment s''espera (ni es llanca ni pregunta)'
    AssertEq "$(Invoke-AutoConfirmat 'copiarinformes' $giaLlanca $giaSet $giaAra)|$($giaLl.N)" 'True|1' 'Copiar informes no llegeix la base: no s''espera'
    ${function:Get-GiaBaixadaEstat} = { $e = [ordered]@{}; foreach ($k in $Script:GiaEstatPlantilla.Keys) { $e[$k] = $Script:GiaEstatPlantilla[$k] }; $e['auto'] = $true; $e['ok_el'] = (Get-Date).ToString('o'); $e }
    AssertEq "$(Invoke-AutoConfirmat 'seguimentgia' $giaLlanca $giaSet $giaAra $giaAra.Date)|$($giaLl.N)|$($Script:AvisAbans.Pendents.Count)" 'True|2|0' 'baixada feta i base d''avui: el Seguiment es llanca sense preguntar'
    AssertEq "$(Invoke-AutoConfirmat 'seguimentgia' $giaLlanca $giaSet $giaAra $giaAra.Date.AddDays(-3))|$($giaLl.N)|$($Script:AvisAbans.Pendents.Count)" 'False|2|1' 'base de fa tres dies: no es llanca, queda pendent'
} finally {
    ${function:Get-GiaBaixadaEstat} = $giaOrigEstat; ${function:Get-GiaAcces} = $giaOrigAcces
    $Script:AvisAbans.Pendents = [ordered]@{}
}

Write-Host "`n--- GIA: l'acces es desa xifrat i treu el bloqueig ---"
$giaOrigX = ${function:_GiaXifra}; $giaOrigD = ${function:_GiaDesxifra}; $giaOrigLad = $env:LOCALAPPDATA; $giaOrigLocal = $LocalActivitatsDir
$giaLad = Join-Path ([System.IO.Path]::GetTempPath()) ('gia-lad-' + [guid]::NewGuid().ToString('N'))
try {
    # Al Linux no hi ha DPAPI: una xifra de mentida que es veu que s'ha aplicat.
    ${function:_GiaXifra} = { param($t) 'X:' + [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes(-join ([char[]]$t)[($t.Length - 1)..0])) }
    ${function:_GiaDesxifra} = { param($b) $t = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($b.Substring(2))); -join ([char[]]$t)[($t.Length - 1)..0] }
    $env:LOCALAPPDATA = $giaLad
    Set-Variable -Name LocalActivitatsDir -Value (Join-Path $giaLad 'base') -Scope Script
    [void](_GiaDesaEstat @{ error_tipus = 'credencials'; error_el = 'x'; error = 'e' })
    AssertEq $null (Get-GiaAcces) 'sense res desat -> cap acces'
    Assert (-not (Save-GiaAcces 'USR' '')) 'sense contrasenya no es desa'
    Assert (Save-GiaAcces ' USR ' 'Clau.123') 'es desa'
    $giaCru = [System.IO.File]::ReadAllText((_GiaAccesPath))
    Assert (-not $giaCru.Contains('Clau.123')) 'al fitxer la contrasenya NO hi es en text'
    AssertEq "$((Get-GiaAcces).Usuari)|$((Get-GiaAcces).Contrasenya)|$(Get-GiaAccesUsuari)" 'USR|Clau.123|USR' 'es llegeix desxifrada (i l''usuari sense espais)'
    AssertEq "$((Get-GiaBaixadaEstat)['error_tipus'])|$((Get-GiaBaixadaEstat)['error_el'])" '|' 'desar l''acces treu el bloqueig per contrasenya'
    ${function:_GiaDesxifra} = { param($b) throw 'no es d''aquest usuari' }
    AssertEq $null (Get-GiaAcces) 'si no es pot desxifrar (un altre usuari o PC) -> cap acces, sense petar'
} finally {
    ${function:_GiaXifra} = $giaOrigX; ${function:_GiaDesxifra} = $giaOrigD
    $env:LOCALAPPDATA = $giaOrigLad
    Set-Variable -Name LocalActivitatsDir -Value $giaOrigLocal -Scope Script
    Remove-Item -LiteralPath $giaLad -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host "`n--- GIA: el tallafoc, i recollir els que baixa l'usuari ---"
$giaBl = { param($auto, $err) & $giaEst @{ auto = $true; ok_el = $giaAra.AddDays(-1).ToString('o'); auto_el = $auto; error_el = $err; error_tipus = 'bloquejat'; error = 'e'; fallades = '1' } }
AssertEq (Test-GiaBaixadaToca (& $giaBl '' $giaAra.AddMinutes(-1).ToString('o')) $giaAra.AddHours(5) $giaSet) $false 'bloquejat: no s''hi insisteix cada hora'
AssertEq (Test-GiaBaixadaToca (& $giaBl '' $giaAra.ToString('o')) $giaAra.AddDays(1) $giaSet) $true '...pero l''endema es torna a provar, per si ja ho han obert'
Assert ((_GiaAvisText (& $giaBl '' 'x')) -match 'Baixar-la jo') 'bloquejat: s''avisa a la primera, i diu que s''ha de fer'
Assert ((_GiaEstatText (& $giaBl '' $giaAra.ToString('o')) $false $null 'u') -match 'Baixar-la jo' -and (_GiaEstatText (& $giaEst @{ fase = 'esperant activitats' }) $true $null 'u') -match "esperant que baixis l'Excel de activitats") 'la finestra ho diu tambe'
AssertEq (_GiaTextBloqueig 'Usuari Contrasenya') '' 'una pagina normal no es un bloqueig'
$rcA = Join-Path ([System.IO.Path]::GetTempPath()) ('gia-rec-' + [guid]::NewGuid().ToString('N')); $rcB = Join-Path $rcA 'baix'; $rcD = Join-Path $rcA 'base'
try {
    foreach ($d in $rcB, $rcD) { New-Item -ItemType Directory -Path $d -Force | Out-Null }
    $avui = (Get-Date).ToString('yyyyMMdd')
    $rcF = { param($dir, $nom, $lletra, [int]$mida = 5000) $x = New-Object byte[] $mida; $x[0] = 0xD0; $x[1] = 0xCF; $x[2] = 0x11; $x[3] = 0xE0; if ($mida -gt 10) { $x[10] = [byte][char]$lletra }; [System.IO.File]::WriteAllBytes((Join-Path $dir $nom), $x) }
    & $rcF $rcB 'ExportacioActivitats_20200101.xls' 'v'
    & $rcF $rcB ('ExportacioActivitats_' + $avui + ' (1).xls') 'a'
    $rcFases = New-Object System.Collections.ArrayList
    $rc1 = Invoke-GiaRecull $rcB $rcD { param($t) [void]$rcFases.Add($t) } '' 1 100
    AssertEq "$($rc1.Ok)|$($rc1.Tipus)|$($rc1.Error -match 'Establiments')|$($rc1.Error -match 'Activitats i')" 'False|bloquejat|True|False' 'recull: si nomes arriba un, diu quin falta'
    AssertEq (@(Get-ChildItem -LiteralPath $rcD -File | ForEach-Object Name) -join ',') ('ExportacioActivitats_' + $avui + '.xls') 'recull: el que ha arribat ja es desa (nomes el d''avui, i sense el (1))'
    AssertEq "$($rcFases[0]) / $($rcFases[-1])" 'esperant activitats i establiments / esperant establiments' 'recull: diu que espera'
    AssertEq (@(Get-ChildItem -LiteralPath $rcB -File).Count) 2 'recull: els de Baixades no es toquen'
    AssertEq $null (_GiaPerRecollir $rcB $rcD 'ACTIVITATS' (Get-Date).AddSeconds(2)) 'recull: el que ja s''ha recollit avui no es torna a agafar'
    & $rcF $rcB ('ExportacioEstabliments_' + $avui + '.xls') 'e' 200
    AssertEq "$((Invoke-GiaRecull $rcB $rcD { } '' 1 100).Error -match 'massa petit')|$(@(Get-ChildItem -LiteralPath $rcD -File).Count)" 'True|1' 'recull: un fitxer dolent no entra, i es diu per que'
    Start-Sleep -Milliseconds 50
    (Get-Item -LiteralPath (Join-Path $rcB ('ExportacioActivitats_' + $avui + ' (1).xls'))).LastWriteTime = (Get-Date).AddSeconds(5)
    & $rcF $rcB ('ExportacioEstabliments_' + $avui + '.xls') 'e'
    $rc2 = Invoke-GiaRecull $rcB $rcD { } '' 10 100
    AssertEq "$($rc2.Ok)|$($rc2.Error)|$(@($rc2.Fitxers).Count)|$(@(Get-ChildItem -LiteralPath $rcD -File).Count)" 'True||2|2' 'recull: amb els dos, fet'
} finally { Remove-Item -LiteralPath $rcA -Recurse -Force -ErrorAction SilentlyContinue }

# ----------------------------------------------------------------------------
# DE DEBO: un navegador de veritat contra un GIA de mentida
# ----------------------------------------------------------------------------
# Nomes on hi ha un Chromium (aquest contenidor; al PC de la feina no hi ha
# pwsh 7). INFORMES_NAVEGADOR el pot donar; si no, el de Playwright.
$giaNav = $env:INFORMES_NAVEGADOR
if ([string]::IsNullOrWhiteSpace($giaNav)) { $giaNav = '/opt/pw-browsers/chromium-1243/chrome-linux64/chrome' }
if (-not $IsLinux -or -not (Test-Path -LiteralPath $giaNav)) {
    Write-Host "  (sense navegador: no es prova la baixada de debo)"
} else {
    Write-Host "`n--- GIA: la baixada sencera, amb un Chromium de debo i un GIA de mentida ---"
    $giaOrigExtra = $Script:DevToolsArgsExtra; $giaOrigEnv = $env:INFORMES_NAVEGADOR
    $giaArrel = Join-Path ([System.IO.Path]::GetTempPath()) ('gia-sim-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $giaArrel | Out-Null
    $giaServidors = New-Object System.Collections.ArrayList
    $giaEngega = {
        param([switch]$Caigut, [switch]$Lent, [switch]$Rara, [switch]$Barrat)
        $l = [System.Net.Sockets.TcpListener]::new([System.Net.IPAddress]::Loopback, 0); $l.Start(); $port = $l.LocalEndpoint.Port; $l.Stop()
        $fi = Join-Path $giaArrel ('fi-' + $port)
        $a = @('-NoProfile', '-File', (Join-Path $TestsDir (Join-Path 'dades' 'gia-simulat.ps1')), '-Port', $port, '-Fi', $fi)
        if ($Caigut) { $a += '-Caigut' }; if ($Lent) { $a += '-Lent' }; if ($Rara) { $a += '-Rara' }; if ($Barrat) { $a += '-Barrat' }
        $p = Start-Process -FilePath (Get-Process -Id $PID).Path -ArgumentList $a -PassThru
        [void]$giaServidors.Add(@{ P = $p; Fi = $fi })
        $url = "http://127.0.0.1:$port/vus/login.asp"
        for ($i = 0; $i -lt 50; $i++) { try { $c = [System.Net.Sockets.TcpClient]::new('127.0.0.1', $port); $c.Dispose(); break } catch { Start-Sleep -Milliseconds 200 } }
        return $url
    }.GetNewClosure()
    try {
        $env:INFORMES_NAVEGADOR = $giaNav
        $giaOrigEsp = $Script:GiaEsperaEntrada; $Script:GiaEsperaEntrada = 5   # les proves no han d'esperar 40 segons
        $Script:DevToolsArgsExtra = @('--no-sandbox', '--no-proxy-server')
        $giaUrl = & $giaEngega
        $giaDesti = Join-Path $giaArrel 'base'
        $giaFases = New-Object System.Collections.ArrayList
        $giaR = Invoke-GiaBaixada @{ Usuari = 'USR'; Contrasenya = 'CLAU' } $giaDesti { param($t) [void]$giaFases.Add($t) }.GetNewClosure() $giaUrl (Join-Path $giaArrel 'copies')
        AssertEq "$($giaR.Ok)|$($giaR.Error)" 'True|' 'de debo: entra, va al GIA (finestra nova inclosa) i baixa els dos Excels'
        AssertEq "$(@($giaR.Copies).Count)|$(@($giaR.Avisos).Count)|$(@(Get-ChildItem -LiteralPath (Join-Path $giaArrel 'copies') -File).Count)" '2|0|2' 'de debo: la primera de la setmana va tambe a la copia setmanal (els dos tipus)'
        $giaNoms = @(Get-ChildItem -LiteralPath $giaDesti -File | ForEach-Object { $_.Name } | Sort-Object)
        AssertEq ($giaNoms -join ',') ('ExportacioActivitats_20261214.xls,ExportacioEstabliments_' + (Get-Date).ToString('yyyyMMdd') + '.xls') 'de debo: a la carpeta local, amb el nom que el programa reconeix'
        AssertEq ($giaFases -join ',') 'entrant,activitats,establiments,desant' 'de debo: les fases que ensenya la finestra'
        $giaB = [System.IO.File]::ReadAllBytes((Join-Path $giaDesti $giaNoms[1]))
        AssertEq "$($giaB.Length)|$([char]$giaB[10])" '5000|e' 'de debo: el dels establiments es el dels establiments, sencer'
        AssertEq (Find-LatestBaseExcel @($giaDesti) 'ESTABLIMENTS').File.Name $giaNoms[1] 'de debo: la cerca de la base el troba'
        AssertEq (@(Get-ChildItem -LiteralPath ([System.IO.Path]::GetTempPath()) -Directory -Filter ($Script:GiaPerfilMarca + '*') -ErrorAction SilentlyContinue).Count) 0 'de debo: el perfil de l''Edge s''esborra'

        $giaR2 = Invoke-GiaBaixada @{ Usuari = 'USR'; Contrasenya = 'dolenta' } (Join-Path $giaArrel 'b2') $null $giaUrl
        AssertEq "$($giaR2.Ok)|$($giaR2.Tipus)" 'False|credencials' 'de debo: contrasenya dolenta -> credencials (no es torna a provar sola)'
        Assert ($giaR2.Error -match 'incorrectes') 'de debo: i diu el que diu la web'

        $giaUrlC = & $giaEngega -Caigut
        $giaR3 = Invoke-GiaBaixada @{ Usuari = 'USR'; Contrasenya = 'CLAU' } (Join-Path $giaArrel 'b3') $null $giaUrlC
        AssertEq "$($giaR3.Ok)|$($giaR3.Tipus)" 'False|web' 'de debo: la web caiguda -> web (es torna a provar d''aqui a una hora)'
        Assert (-not (Test-Path -LiteralPath (Join-Path $giaArrel 'b3'))) 'de debo: si falla, no deixa res a la carpeta'

        # L'ENTRADA QUE TRIGA (desembre 2026: «la web no esta caiguda, he pogut
        # entrar be tot el mati»): els camps s'esperen, tambe dins d'un marc.
        $giaR5 = Invoke-GiaBaixada @{ Usuari = 'USR'; Contrasenya = 'CLAU' } (Join-Path $giaArrel 'b5') $null (& $giaEngega -Lent)
        AssertEq "$($giaR5.Ok)|$($giaR5.Error)" 'True|' 'de debo: si els camps de l''entrada triguen o son en un marc, s''esperen'
        # I si no hi son, es diu que hi ha i se'n desa la foto.
        $giaR6 = Invoke-GiaBaixada @{ Usuari = 'USR'; Contrasenya = 'CLAU' } (Join-Path $giaArrel 'b6') $null (& $giaEngega -Rara)
        AssertEq "$($giaR6.Ok)|$($giaR6.Tipus)" 'False|web' 'de debo: una entrada sense camps -> web'
        Assert ($giaR6.Error -like '*Accepta les condicions*' -and $giaR6.Error -notlike '*caiguda*') 'de debo: i l''avis diu que ensenya la pagina'
        Assert ($giaR6.Captura.Length -gt 100 -and [Convert]::FromBase64String($giaR6.Captura)[1] -eq 0x50) 'de debo: i en queda la foto'

        # EL TALLAFOC (desembre 2026): es reconeix, i no es torna a provar cada hora.
        $giaR7 = Invoke-GiaBaixada @{ Usuari = 'USR'; Contrasenya = 'CLAU' } (Join-Path $giaArrel 'b7') $null (& $giaEngega -Barrat)
        AssertEq "$($giaR7.Ok)|$($giaR7.Tipus)|$($giaR7.Error -match '20000051')|$($giaR7.Error -match '192.0.2')" 'False|bloquejat|True|False' 'de debo: el bloqueig del tallafoc -> bloquejat, amb el codi i sense la IP'

        $giaR4 = Invoke-GiaBaixada $null $giaDesti $null $giaUrl
        AssertEq "$($giaR4.Ok)|$($giaR4.Tipus)" 'False|credencials' 'sense acces desat -> credencials, sense obrir el navegador'
    } catch {
        Assert $false ('GIA de debo: ha petat ' + $_.Exception.Message + ' @ ' + $_.InvocationInfo.ScriptLineNumber)
    } finally {
        $Script:GiaEsperaEntrada = $giaOrigEsp; $Script:DevToolsArgsExtra = $giaOrigExtra; $env:INFORMES_NAVEGADOR = $giaOrigEnv
        foreach ($s in $giaServidors) { Set-Content -LiteralPath $s.Fi -Value 'fi'; try { if (-not $s.P.WaitForExit(5000)) { $s.P.Kill() } } catch { } }
        Remove-Item -LiteralPath $giaArrel -Recurse -Force -ErrorAction SilentlyContinue
    }
}
