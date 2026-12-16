# Area: LA MEMORIA CAU (MemoriaCau.ps1) I LA COPIA DE L'EXCEL (Excel.ps1,
# Get-LlibreExcel), desembre 2026. L'usuari: "que es carregui cada vegada que
# hi ha algun canvi en alguna font de dades [...] sense duplicitats".
# Dot-sourcejat des de run-tests.ps1: comparteix ambit i comptador d'asserts.
# L'Excel es un DOBLE de COM (com a 06-guards): es compta quantes vegades s'obre.

$mcOrigDir = $Script:MemoriaCauDir
$mcDir = Join-Path ([System.IO.Path]::GetTempPath()) ('mc-proves-' + [guid]::NewGuid().ToString('N'))
$mcOrigCom = ${function:_AmbLlibreExcel}
try {
    New-Item -ItemType Directory -Path $mcDir -Force | Out-Null
    $Script:MemoriaCauDir = Join-Path $mcDir 'cau'

    Write-Host "`n--- MemoriaCau: l'empremta de les fonts ---"
    $mcF1 = Join-Path $mcDir 'font1.json'; Set-Content -LiteralPath $mcF1 -Value 'a'
    $mcE1 = Get-EmpremtaFonts @($mcF1)
    Assert ($mcE1 -ne '' -and $mcE1.Contains('font1.json')) 'empremta: d''un fitxer (ruta, mida i data)'
    AssertEq (Get-EmpremtaFonts @((Get-Item -LiteralPath $mcF1))) $mcE1 'empremta: igual amb la ruta o amb el FileInfo'
    $mcNo = Join-Path $mcDir 'no-hi-es.json'
    AssertEq (Get-EmpremtaFonts @($mcNo)) ($mcNo + '|-') 'empremta: un fitxer que no hi es tambe en te (si apareix, canvia)'
    AssertEq (Get-EmpremtaFonts @([pscustomobject]@{ FullName = 'x.xls' })) '' 'empremta: un doble sense mida ni data no en te (no es desa res)'
    Set-Content -LiteralPath $mcF1 -Value 'un contingut mes llarg'
    Assert ((Get-EmpremtaFonts @($mcF1)) -ne $mcE1) 'empremta: si el fitxer canvia, canvia'
    AssertEq (Get-EmpremtaExcel 'ExportacioActivitats_20261027.xls') '' 'empremta de l''Excel: un nom en text (que no es un fitxer) no en te'
    AssertEq (Get-EmpremtaExcel ([System.IO.FileInfo](Join-Path $mcDir 'no-hi-es.xls'))) '' 'empremta de l''Excel: un Excel que no hi es no en te (no es pot llegir)'
    AssertEq (Get-EmpremtaExcel (Get-Item -LiteralPath $mcF1)) (Get-EmpremtaFonts @($mcF1)) 'empremta de l''Excel: d''un fitxer que hi es, la de sempre'
    $mcCodi = Get-EmpremtaCodi
    Assert ($mcCodi -match '^[0-9A-F]{40}$') 'empremta del programa: un resum dels .ps1'
    AssertEq (Get-EmpremtaCodi) $mcCodi 'empremta del programa: la mateixa durant el proces'

    Write-Host "`n--- MemoriaCau: un resultat desat amb la seva empremta ---"
    Save-ResultatDesat 'prova' 'clau-1' ([ordered]@{ n = 3; llista = @('a', 'b') })
    $mcR = Read-ResultatDesat 'prova' 'clau-1'
    AssertEq "$($mcR.n)|$(@($mcR.llista) -join ',')" '3|a,b' 'resultat: es torna a llegir igual'
    Assert ($null -eq (Read-ResultatDesat 'prova' 'clau-2')) 'resultat: amb unes altres fonts (una altra clau), no val'
    Assert ($null -eq (Read-ResultatDesat 'prova' 'clau-1' 2)) 'resultat: amb una altra versio del format, no val'
    Assert ($null -eq (Read-ResultatDesat 'prova' '')) 'resultat: sense clau, res'
    Assert ($null -eq (Read-ResultatDesat 'cap' 'clau-1')) 'resultat: sense fitxer, res (i no peta)'
    Save-ResultatDesat 'buida' '' @{ x = 1 }
    Assert (-not (Test-Path -LiteralPath (Join-Path $Script:MemoriaCauDir 'buida.json'))) 'resultat: sense clau no es desa'
    Set-Content -LiteralPath (Join-Path $Script:MemoriaCauDir 'malmes.json') -Value '{ no es json'
    Assert ($null -eq (Read-ResultatDesat 'malmes' 'k')) 'resultat: un fitxer malmes no peta: es torna a calcular'
    AssertEq ([System.IO.Path]::GetFileName((_MemoriaCauFitxer 'a/b:c.json'))) 'a_b_c.json' 'el nom del fitxer, sense barres ni dos punts'

    Write-Host "`n--- La copia de l'Excel: el format (C#) ---"
    Assert (_CopiaExcelTipus) 'copia: el tipus de C# es compila'
    $mcM = [Array]::CreateInstance([object], [int[]]@(3, 4), [int[]]@(1, 1))
    $mcM[1, 1] = 'ID Activitat'; $mcM[1, 2] = ('Est' + [char]0x00E0 + 's ' + [char]0x2019); $mcM[1, 4] = 'Data'
    $mcM[2, 1] = [double]1557; $mcM[2, 2] = ''; $mcM[2, 3] = $true; $mcM[2, 4] = [double]45000.5
    $mcM[3, 1] = '1558'; $mcM[3, 3] = [int]-2146826281
    $mcBin = Join-Path $mcDir 'llibre.bin'
    [CornellaApp.CopiaExcel]::Desa($mcBin, 'k1', [string[]]@('Estes', 'Grafic'), [object[]]@($mcM, $null))
    $mcO = [CornellaApp.CopiaExcel]::Llegeix($mcBin, 'k1')
    $mcL = $mcO[1][0]
    AssertEq "$($mcL.GetLowerBound(0))|$($mcL.GetLowerBound(1))|$($mcL.GetLength(0))|$($mcL.GetLength(1))" '1|1|3|4' 'copia: la matriu torna 1-based i de la mateixa mida (com Value2)'
    $mcTipus = @(for ($r = 1; $r -le 3; $r++) { for ($c = 1; $c -le 4; $c++) { $v = $mcL[$r, $c]; if ($null -eq $v) { 'null' } else { $v.GetType().Name + '=' + [string]$v } } }) -join ';'
    $mcEsperat = @(for ($r = 1; $r -le 3; $r++) { for ($c = 1; $c -le 4; $c++) { $v = $mcM[$r, $c]; if ($null -eq $v) { 'null' } else { $v.GetType().Name + '=' + [string]$v } } }) -join ';'
    AssertEq $mcTipus $mcEsperat 'copia: cada cel·la torna IGUAL, amb el seu tipus (text, double, bool, error, buit, text buit)'
    AssertEq "$(@($mcO[0]) -join ',')|$($null -eq $mcO[1][1])" 'Estes,Grafic|True' 'copia: els noms de les fulles, i una fulla buida torna buida'
    Assert ($null -eq [CornellaApp.CopiaExcel]::Llegeix($mcBin, 'k2')) 'copia: d''un altre Excel (una altra clau) no val'

    Write-Host "`n--- La copia de l'Excel: l'Excel s'obre UNA vegada ---"
    # El doble de COM: un llibre amb dues fulles. Es compta cada obertura.
    $mcObre = @{ N = 0 }
    $mcEstes = [Array]::CreateInstance([object], [int[]]@(3, 2), [int[]]@(1, 1))
    $mcEstes[1, 1] = 'ID Activitat'; $mcEstes[1, 2] = 'Nom'; $mcEstes[2, 1] = [double]1; $mcEstes[2, 2] = ' u '; $mcEstes[3, 1] = [double]2; $mcEstes[3, 2] = 'dos'
    $mcWb = [pscustomobject]@{ Sheets = @(
        [pscustomobject]@{ Name = ('Est' + [char]0x00E8 + 's'); UsedRange = [pscustomobject]@{ Value2 = $mcEstes } },
        [pscustomobject]@{ Name = 'Recreatives'; UsedRange = [pscustomobject]@{ Value2 = 'una sola cel.la' } }) }
    ${function:_AmbLlibreExcel} = { param($excelFile, [scriptblock]$fes, [switch]$Escriure) $mcObre.N++; return (& $fes $mcWb) }.GetNewClosure()
    $mcXls = Join-Path $mcDir 'ExportacioActivitats_20261216.xls'
    Set-Content -LiteralPath $mcXls -Value 'x'
    $mcCos = { param($x) return ("{0}|{1}|{2}|{3}" -f $x.Rows, (& $x.Cel 2 2), (@($x.Noms) -join ','), $x.Headers[1]) }
    $mcA = Read-FullaEstesa (Get-Item -LiteralPath $mcXls) $mcCos
    $mcB = Read-FullaEstesa (Get-Item -LiteralPath $mcXls) $mcCos
    AssertEq "$mcA" ('3|u|Est' + [char]0x00E8 + 's,Recreatives|Nom') 'Read-FullaEstesa: el cos rep el mateix context de sempre'
    AssertEq "$($mcObre.N)|$mcB" "1|$mcA" 'Read-FullaEstesa: el segon cop surt de la copia, sense obrir l''Excel, i dona el mateix'
    Assert (Test-Path -LiteralPath (Join-Path $Script:MemoriaCauDir 'llibre-exportacioactivitats.bin')) 'copia: un fitxer per tipus d''Excel (sense la data)'
    $mcRec = Get-FullaLlibre (Get-LlibreExcel (Get-Item -LiteralPath $mcXls)) 'recreatives'
    AssertEq "$($mcRec.Rank)|$($mcRec[1, 1])" '2|una sola cel.la' 'una fulla d''una sola cel·la es una matriu 1x1 (Value2 la dona pelada)'
    $mcD = Read-FullaEstesa (Get-Item -LiteralPath $mcXls) { param($x) return "$($x.Rows)|$($null -eq (Get-FullaLlibre $x.Llibre 'no-hi-es'))" } -Fulla 'Recreatives'
    AssertEq $mcD '1|True' 'Read-FullaEstesa -Fulla: una altra fulla del mateix llibre, de la copia'
    $mcErr = ''
    try { Read-FullaEstesa (Get-Item -LiteralPath $mcXls) { param($x) 1 } -Fulla 'Resum' } catch { $mcErr = $_.Exception.Message }
    Assert ($mcErr.Contains('Recreatives')) 'Read-FullaEstesa: si la fulla no hi es (tambe de la copia), diu quines hi ha'
    Set-Content -LiteralPath $mcXls -Value 'un Excel nou, mes llarg'
    [void](Read-FullaEstesa (Get-Item -LiteralPath $mcXls) $mcCos)
    AssertEq $mcObre.N 2 'Read-FullaEstesa: si l''Excel canvia, es torna a obrir'
    [void](Read-FullaEstesa (Get-Item -LiteralPath $mcXls) $mcCos -Desa)
    AssertEq $mcObre.N 3 'Read-FullaEstesa -Desa: sempre l''Excel de debo (hi escriu)'
    Set-Content -LiteralPath (Join-Path $Script:MemoriaCauDir 'llibre-exportacioactivitats.bin') -Value 'malmes'
    $mcC = Read-FullaEstesa (Get-Item -LiteralPath $mcXls) $mcCos
    AssertEq "$($mcObre.N)|$mcC" "4|$mcA" 'Read-FullaEstesa: una copia malmesa no peta: es torna a llegir l''Excel'
    $Script:MemoriaCauDir = ''
    $mcSenseDir = $env:LOCALAPPDATA; $env:LOCALAPPDATA = ''
    try {
        [void](Read-FullaEstesa (Get-Item -LiteralPath $mcXls) $mcCos)
        AssertEq $mcObre.N 5 'sense carpeta de memoria cau, com abans: l''Excel cada vegada'
    } finally { $env:LOCALAPPDATA = $mcSenseDir; $Script:MemoriaCauDir = Join-Path $mcDir 'cau' }
} catch {
    Assert $false ("memoria cau: excepcio " + $_.Exception.Message + ' @ ' + $_.InvocationInfo.ScriptLineNumber)
} finally {
    Set-Item -Path function:_AmbLlibreExcel -Value $mcOrigCom
    $Script:MemoriaCauDir = $mcOrigDir
    Remove-Item -LiteralPath $mcDir -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host "`n--- Les eines llegeixen pel mateix cami (guards) ---"
# Un $x.Sheet fora de -Desa seria $null (la copia no te fulla de COM): l'unic
# cos que en fa servir es el de l'"Excel per importar" de Coordenades, que
# escriu. Validat injectant-lo a ExcelErrors.ps1.
$mcSheet = @()
foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $rootRepo 'suport') -Recurse -Filter '*.ps1' | Where-Object { $_.FullName -notmatch '[\\/]tests[\\/]' })) {
    if ($f.Name -eq 'CoordenadesImportar.ps1') { continue }
    if ((_SenseComentaris $f.FullName) -match '\$x\.Sheet\b') { $mcSheet += $f.Name }
}
AssertEq ($mcSheet -join ',') '' 'cap cos de lectura fa servir $x.Sheet (no hi es amb la copia): la resta de fulles, Get-FullaLlibre $x.Llibre'
# Els resultats desats: la finestra, els llistats del correu i l'automatic de
# l'Excel Errors passen per Get-ExcelErrorsResultat, i ningu mes torna a fer
# Get-ExcelErrors pel seu compte (seria un segon cami, sense memoria cau).
$mcGe = @()
foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $rootRepo 'suport') -Filter '*.ps1')) {
    $t = _SenseComentaris $f.FullName
    if ($f.Name -ne 'ExcelErrors.ps1' -and ($t -match '(?<!function\s)\bGet-ExcelErrors\s' -or $t -match '\b_ReadExcelErrors\b')) { $mcGe += $f.Name }
}
AssertEq ($mcGe -join ',') '' 'l''Excel Errors es calcula NOMES a Get-ExcelErrorsResultat'
$mcCx = @()
foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $rootRepo 'suport') -Filter '*.ps1')) {
    if ($f.Name -eq 'ComprovarExcel.ps1') { continue }
    if ((_SenseComentaris $f.FullName) -match '\bGet-ComprovacioExcelAvisos\b|\b_ReadExcelCampInfoPerGia\b') { $mcCx += $f.Name }
}
AssertEq ($mcCx -join ',') '' 'l''Inf -> GIA Comprovar es calcula NOMES a Get-CxResultat'
