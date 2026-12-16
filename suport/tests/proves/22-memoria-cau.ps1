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

    Write-Host "`n--- La taula desada: tornen els mateixos TIPUS (les dates, sobretot) ---"
    # Com es comparen: cada valor amb el seu tipus, i les dates amb els ticks i
    # el Kind (una data que tornes en text o en UTC canviaria l'ordre i el vermell).
    $mcSig = {
        param($l)
        (@(foreach ($o in @($l)) {
            $ps = if ($o -is [System.Collections.IDictionary]) { @($o.Keys | Sort-Object | ForEach-Object { @{ N = $_; V = $o[$_] } }) } else { @($o.PSObject.Properties | ForEach-Object { @{ N = $_.Name; V = $_.Value } }) }
            (@(foreach ($p in $ps) { $v = $p.V; $p.N + '=' + $(if ($null -eq $v) { 'null' } elseif ($v -is [datetime]) { 'DateTime:' + $v.Ticks + ':' + $v.Kind } else { $v.GetType().Name + ':' + [string]$v }) }) -join ',')
        }) -join ' | ')
    }
    $mcD1 = [datetime]::new(2026, 3, 4); $mcD2 = [datetime]::new(2025, 12, 31, 10, 30, 0, [System.DateTimeKind]::Local); $mcD3 = [datetime]::new(2024, 1, 2, 0, 0, 0, [System.DateTimeKind]::Utc)
    $mcObjs = @(
        [pscustomobject]@{ Id = '12'; Nom = ('Caf' + [char]0x00E8 + ' ' + [char]0x2019); Proper = '04/03/2026'; KProper = $mcD1; IsII = $true; N = [int]3; L = [long]9000000000; X = [double]1.5; Q = [decimal]2.25; Buit = $null; Avisat = '' },
        [pscustomobject]@{ Id = '7'; Nom = ''; Proper = ''; KProper = $null; IsII = $false; N = [int]-1; L = [long]0; X = [double]3; Q = [decimal]0; Buit = $null; Avisat = 'x' },
        [pscustomobject]@{ Id = '8'; Nom = 'z'; Proper = '31/12/2025'; KProper = $mcD2; IsII = $false; N = $null; L = $null; X = $null; Q = $null; Buit = $null; Avisat = '' })
    Save-ResultatDesat 'taula' 'k' ([ordered]@{ files = (ConvertTo-TaulaDesada $mcObjs) }) 1 5
    $mcTorna = ConvertFrom-TaulaDesada (Read-ResultatDesat 'taula' 'k').files
    AssertEq (& $mcSig $mcTorna) (& $mcSig $mcObjs) 'taula: objectes amb text, bool, enters, double, decimal, dates i buits tornen IGUALS (passant pel JSON)'
    AssertEq (@($mcTorna[0].PSObject.Properties | ForEach-Object { $_.Name }) -join ',') 'Id,Nom,Proper,KProper,IsII,N,L,X,Q,Buit,Avisat' 'taula: les propietats, en el mateix ordre (les columnes de la graella)'
    $mcH = @(@{ Gia = '5'; Data = $mcD3; Visita = $null; Breu = 'Precinte' }, @{ Gia = '6'; Data = $mcD1; Visita = $mcD2; Breu = '' })
    Save-ResultatDesat 'taulah' 'k' ([ordered]@{ files = (ConvertTo-TaulaDesada $mcH) }) 1 5
    $mcTornaH = ConvertFrom-TaulaDesada (Read-ResultatDesat 'taulah' 'k').files
    AssertEq "$($mcTornaH[0] -is [hashtable])|$(& $mcSig $mcTornaH)" ('True|' + (& $mcSig $mcH)) 'taula: hashtables tornen hashtables iguals (la data UTC, UTC)'
    $mcBuida = ConvertFrom-TaulaDesada (ConvertTo-TaulaDesada @())
    Assert ($null -ne $mcBuida -and @($mcBuida).Count -eq 0) 'taula: una llista buida torna buida (no $null: no es "no es pot")'
    Assert ($null -eq (ConvertTo-TaulaDesada @([pscustomobject]@{ A = 'x' }, [pscustomobject]@{ A = [double]2 }))) 'taula: una columna que barreja tipus NO es desa (tornaria diferent)'
    Assert ($null -eq (ConvertTo-TaulaDesada @([pscustomobject]@{ A = @(1, 2) }))) 'taula: un valor que no es escalar NO es desa'
    Assert ($null -eq (ConvertTo-TaulaDesada @(@{ A = 1 }, [pscustomobject]@{ A = 1 }))) 'taula: hashtables i objectes barrejats NO es desen'
    Assert ($null -eq (ConvertFrom-TaulaDesada ([pscustomobject]@{ dic = $false; claus = @('A', 'B'); tipus = @('string'); files = @() }))) 'taula malmesa (claus i tipus no quadren): $null, es torna a calcular'
    Assert ($null -eq (ConvertFrom-TaulaDesada ([pscustomobject]@{ dic = $false; claus = @('A'); tipus = @('string'); files = @(, @('a', 'b')) }))) 'taula malmesa (una fila mes llarga): $null'
    Assert ($null -eq (ConvertFrom-TaulaDesada ([pscustomobject]@{ dic = $false; claus = @('A'); tipus = @('cap'); files = @() }))) 'taula malmesa (un tipus que no existeix): $null'

    Write-Host "`n--- Controls periodics i el Pla: el resultat desat ---"
    $mcXlsCp = Join-Path $mcDir 'ExportacioActivitats_20261217.xls'
    Set-Content -LiteralPath $mcXlsCp -Value 'x'
    $mcOrigFind = ${function:Find-LatestActivitatsExcel}; $mcOrigCp = ${function:_ReadControlsPeriodics}
    $mcOrigPv = ${function:_ReadPlaVerificacio}; $mcOrigPvI = ${function:_ReadPvInformes}
    $mcN = @{ Cp = 0; Pv = 0; PvI = 0; Inf = $true }
    try {
        ${function:Find-LatestActivitatsExcel} = { return @{ File = (Get-Item -LiteralPath $mcXlsCp); Source = 'xarxa' } }.GetNewClosure()
        ${function:_ReadControlsPeriodics} = { param($latest) $mcN.Cp++; return @{ Ok = $true; File = $latest.File.Name; Rows = @(
            [pscustomobject]@{ Id = '1'; ProperCP = '04/03/2026'; KProperCP = $mcD1; IsII = $true; Avisat = ''; Sel = $false },
            [pscustomobject]@{ Id = '2'; ProperCP = ''; KProperCP = $null; IsII = $false; Avisat = ''; Sel = $false }) } }.GetNewClosure()
        $mcCp1 = Get-ControlsPeriodicsResultat
        $mcCp1.Rows[0].Avisat = 'tocat per la finestra'
        $mcCp2 = Get-ControlsPeriodicsResultat
        AssertEq "$($mcN.Cp)|$($mcCp2.Ok)|$($mcCp2.File)" '1|True|ExportacioActivitats_20261217.xls' 'Controls periodics: el segon cop surt del resultat desat (no es recorre l''Excel)'
        AssertEq (& $mcSig $mcCp2.Rows) ('Id=String:1,ProperCP=String:04/03/2026,KProperCP=DateTime:' + $mcD1.Ticks + ':Unspecified,IsII=Boolean:True,Avisat=String:,Sel=Boolean:False | Id=String:2,ProperCP=String:,KProperCP=null,IsII=Boolean:False,Avisat=String:,Sel=Boolean:False') 'Controls periodics: les files tornen iguals, amb la data com a data (i el que toca la finestra no es desa)'
        Set-Content -LiteralPath $mcXlsCp -Value 'un Excel nou, mes llarg'
        [void](Get-ControlsPeriodicsResultat)
        AssertEq $mcN.Cp 2 'Controls periodics: si l''Excel canvia, es torna a calcular'

        ${function:_ReadPlaVerificacio} = { param($latest) $mcN.Pv++; return @{ Ok = $true; File = $latest.File.Name; Col = @{ ID = 1; ANNEX = 3; CONTROL = 0 }; Files = @(
            @{ Id = '1'; Annex = 'II'; Control = $mcD1; Inspeccio = $null }) } }.GetNewClosure()
        ${function:_ReadPvInformes} = { $mcN.PvI++; if (-not $mcN.Inf) { return $null }; $h = @{}; $h['1'] = New-Object System.Collections.ArrayList
            [void]$h['1'].Add(@{ Data = $mcD1; Breu = 'Precinte'; Fitxer = 'a.docx'; Visita = $mcD3; Motiu = '' }); [void]$h['1'].Add(@{ Data = $mcD3; Breu = ''; Fitxer = 'b.docx'; Visita = $null; Motiu = 'queixa' })
            $h['2'] = New-Object System.Collections.ArrayList; [void]$h['2'].Add(@{ Data = $mcD2; Breu = ''; Fitxer = 'c.docx'; Visita = $null; Motiu = '' }); return $h }.GetNewClosure()
        $mcPv1 = Get-PvResultat
        $mcPv2 = Get-PvResultat
        AssertEq "$($mcN.Pv)|$($mcN.PvI)|$($mcPv2.Ok)" '1|1|True' 'Pla: el segon cop surt del resultat desat (ni l''Excel ni la base d''informes)'
        AssertEq "$($mcPv2.Col -is [hashtable])|$(& $mcSig @($mcPv2.Col))|$(& $mcSig $mcPv2.Files)" ("True|$(& $mcSig @($mcPv1.Col))|$(& $mcSig $mcPv1.Files)") 'Pla: les files i les columnes tornen iguals (les columnes, hashtable d''enters)'
        $mcInfSig = { param($inf) (@($inf.Keys | Sort-Object | ForEach-Object { $_ + ':' + (& $mcSig $inf[$_]) }) -join ' || ') }
        AssertEq (& $mcInfSig $mcPv2.Informes) (& $mcInfSig $mcPv1.Informes) 'Pla: els informes per GIA tornen iguals, en el mateix ordre i amb les dates'
        Assert ($mcPv2.Informes['1'] -is [System.Collections.ArrayList] -and -not $mcPv2.Informes['1'][0].ContainsKey('Gia')) 'Pla: cada GIA torna la seva llista, sense la columna de desar'
        $mcN.Inf = $false
        Set-Content -LiteralPath $mcXlsCp -Value 'un altre Excel'
        $mcPv3 = Get-PvResultat; $mcPv4 = Get-PvResultat
        AssertEq "$($mcN.Pv)|$($null -eq $mcPv3.Informes)|$($null -eq $mcPv4.Informes)" '2|True|True' 'Pla: sense base d''informes tambe es desa, i torna sense base'
    } finally {
        Set-Item -Path function:Find-LatestActivitatsExcel -Value $mcOrigFind; Set-Item -Path function:_ReadControlsPeriodics -Value $mcOrigCp
        Set-Item -Path function:_ReadPlaVerificacio -Value $mcOrigPv; Set-Item -Path function:_ReadPvInformes -Value $mcOrigPvI
    }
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
# Controls periodics (la finestra i l'automatic) i el Pla, igual: un sol cami.
$mcCpPv = @()
foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $rootRepo 'suport') -Filter '*.ps1')) {
    $t = _SenseComentaris $f.FullName
    if ($f.Name -ne 'ControlsPeriodics.ps1' -and $t -match '\b_ReadControlsPeriodics\b') { $mcCpPv += $f.Name }
    if ($f.Name -ne 'PlaVerificacio.ps1' -and $t -match '\b_ReadPlaVerificacio\b|\b_ReadPvInformes\b') { $mcCpPv += $f.Name }
}
AssertEq ($mcCpPv -join ',') '' 'Controls periodics i el Pla es calculen NOMES a Get-ControlsPeriodicsResultat / Get-PvResultat'
