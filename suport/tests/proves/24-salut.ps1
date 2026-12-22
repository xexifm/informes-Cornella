# El correu al departament de Salut i els afegits del Seguiment (desembre 2026)
#
# Es DOT-SOURCE des de run-tests.ps1. Tot amb dades inventades.

Write-Host "`n--- Seguiment: CONTROLS PERIODICS RC112 i els colors de la base ---"
$saO = [string][char]0x00F3
$saRc = @(_SgFullesDef | Where-Object { $_.Tipus -eq 'rc112' })
AssertEq "$(@($saRc).Count)|$(@($saRc[0].Cols) -join ',')" "1|$(@(@(_SgFullesDef)[4].Cols) -join ',')" 'RC112: una pestanya amb les columnes d ANNEX II'
Assert ($saRc[0].Nom.Length -le 31) 'RC112: el nom cap en una pestanya de l Excel'
Assert (@(_SgSeleccioAuto) -contains $saRc[0].Nom) 'RC112: va al correu automatic'
$saH = @('ID Activitat', 'Data registre entrada', ("Classificaci" + $saO + " general annex"), ("Classificaci" + $saO + " general Apartat"), ("Estat de legalitzaci" + $saO + " de l'activitat"), ("Data control inicial/verificaci" + $saO), ('Data control peri' + [char]0x00F2 + 'dic'), 'Periodicitat CP', 'Proper CP previst')
$saSel = { param($files, $af) $mq = New-Object System.Collections.ArrayList; $r = @(_SgFilesPerFulla $saRc[0] $saH $files @() $mq ([datetime]'2026-12-22') $af); (@($r | ForEach-Object { $_[1] }) -join ',') + '|' + @($mq).Count }
$saAp = @('L18-Proj. i Cert.', '561')
$saF = @(
    @('1', '2010-01-01 00:00:00.0', $saAp[0], $saAp[1], '', '2015-01-01 00:00:00.0', '2019-01-01 00:00:00.0', '4', '2023-01-01 00:00:00.0'),
    @('2', '2010-01-01 00:00:00.0', $saAp[0], $saAp[1], '', '', '', '4', ''),
    @('3', '2010-01-01 00:00:00.0', $saAp[0], $saAp[1], '', '2025-01-01 00:00:00.0', '', '4', '2029-01-01 00:00:00.0'),
    @('5', '2010-01-01 00:00:00.0', $saAp[0], $saAp[1], '', '', '', '4', ''),
    @('4', '2010-01-01 00:00:00.0', 'II', '5.17.b', '', '', '', '4', '2020-01-01 00:00:00.0')
)
AssertEq (& $saSel $saF @{ '1' = '50'; '2' = '50'; '3' = '50'; '5' = '0' }) '1,2|2' 'RC112: el caducat i el PENDENT; ni el que va al dia, ni un annex II, ni un 561 sense public'
$saCel = { param($idx, $fons, $txt) [pscustomobject]@{ Interior = [pscustomobject]@{ ColorIndex = $idx; Color = [double]$fons }; Font = [pscustomobject]@{ Color = [double]$txt } } }
$saFull = { param($cels) $c = [pscustomobject]@{ L = $cels }; $c | Add-Member ScriptMethod Item { param($r, $k) $this.L[$k - 1] }; [pscustomobject]@{ Cells = $c } }
$saK = _SgColorsCapcalera (& $saFull @((& $saCel 5 100 7), (& $saCel -4142 16777215 0))) @('A', 'B') @('B', 'A', 'no hi es')
AssertEq "$($saK[0].Fons)|$($saK[1].Fons),$($saK[1].Text)|$($null -eq $saK[2])" '-1|100,7|True' 'colors: els de la base, pel nom de la columna'
AssertEq ($null -eq (_SgColorsCapcalera (& $saFull @(, (& $saCel -4142 0 0))) @('A') @('A'))) $true 'colors: si la base no en porta cap, els de sempre'

Write-Host "`n--- Salut: altes, canvis de titular i baixes ---"
$saM = {
    param($files)
    $m = [Array]::CreateInstance([object], [int[]]@(@($files).Count, @($files[0]).Count), [int[]]@(1, 1))
    for ($r = 0; $r -lt @($files).Count; $r++) { for ($c = 0; $c -lt @($files[0]).Count; $c++) { $m[($r + 1), ($c + 1)] = $files[$r][$c] } }
    return , $m
}
$saCap = @('ID Activitat', ('N' + [char]0x00FA + 'm. expedient '), ('Ra' + $saO + ' social'), 'Nom comercial activitat ', 'Data registre entrada')
$saLl = {
    param($estes, $salut)
    $e = & $saM (@(, $saCap) + @($estes)); $s = & $saM (@(, @('Nom comercial activitat ', 'ID Activitat')) + @($salut))
    return @{ Noms = [string[]]@(('Est' + [char]0x00E8 + 's'), 'Salut'); Fulles = [object[]]@($e, $s) }
}
$saV = Get-SalutDeLlibre (& $saLl @(@(1.0, 'E1', 'BAR U, S.L.', 'BAR U', '2020-01-02 00:00:00.0'), @(2.0, 'E2', 'TITULAR DOS', 'BAR DOS', ''), @(3.0, 'E3', 'TITULAR TRES', 'TRES', ''), @(4.0, 'E4', 'TITULAR QUATRE', 'QUATRE', ''), @(5.0, 'E5', 'TITULAR CINC', 'CINC', '')) @(@('BAR U', 1.0), @('BAR DOS', 2.0), @('TRES', 3.0), @('QUATRE', 4.0)))
$saN = Get-SalutDeLlibre (& $saLl @(@(1.0, 'E1', 'Bar U SL', 'NOM NOU', '2020-01-02 00:00:00.0'), @(2.0, 'E2', 'TITULAR NOU', 'BAR DOS', ''), @(4.0, 'E4', 'TITULAR QUATRE', 'QUATRE', ''), @(5.0, 'E5', 'TITULAR CINC', 'CINC', ''), @(6.0, 'E6', 'TITULAR SIS', 'SIS <&>', '')) @(@('NOM NOU', 1.0), @('BAR DOS', 2.0), @('CINC', 5.0), @('SIS <&>', 6.0)))
$saD = Compare-Salut $saV $saN
AssertEq ((@($saD.Altes) | ForEach-Object { $_.A.Id + ':' + $_.Motiu.Substring(0, 2) }) -join ',') '5:Ja,6:No' 'altes: els IDs que no hi eren (i si ja era al GIA, ho diu)'
AssertEq ((@($saD.Canvis) | ForEach-Object { $_.A.Id + ':' + $_.Abans + '>' + $_.A.Titular }) -join ',') '2:TITULAR DOS>TITULAR NOU' 'canvis: nomes el titular (ni el nom comercial ni "S.L."/"SL")'
AssertEq ((@($saD.Baixes) | ForEach-Object { $_.A.Id + ':' + $_.A.Titular + ':' + $_.Motiu.Substring(0, 2) }) -join ',') '3:TITULAR TRES:Ba,4:TITULAR QUATRE:Co' 'baixes: els IDs que ja no hi son, amb les dades d abans'
AssertEq $saV.Acts['1'].Registre '02/01/2020' 'la data del GIA, com a dd/MM/aaaa'
foreach ($saMal in @((& $saLl @(, @(1.0, 'E', 'T', 'N', '')) @(, @('X', ''))), @{ Noms = [string[]]@('Estes'); Fulles = [object[]]@(, (& $saM @(, $saCap))) })) {
    $saErr = ''; try { [void](Get-SalutDeLlibre $saMal) } catch { $saErr = $_.Exception.Message }
    Assert ($saErr -like "*'Salut'*") ('fulla Salut buida o absent: es para i ho diu (' + $saErr + ')')
}
AssertEq (Get-SalutSospita $saD $saV) '' 'sospita: poques baixes, cap'
$saG = @{ Acts = [ordered]@{}; Gia = @{} }; foreach ($i in 1..100) { $saG.Acts[[string]$i] = @{ Id = [string]$i; Titular = 'T' } }
Assert ((Get-SalutSospita (Compare-Salut $saG $saN) $saG) -ne '') 'sospita: una base incompleta no s envia sola'

$saTmp = Join-Path ([System.IO.Path]::GetTempPath()) ('salut-' + [guid]::NewGuid().ToString('N'))
[void][System.IO.Directory]::CreateDirectory($saTmp)
$saOrig = @{}
foreach ($f in @('_SalutDir', 'Find-LatestActivitatsExcel', 'Get-LlibreExcel', 'Read-LlibreExcelDirecte', 'Get-CorreuEina', 'Test-CorreuViaLlest', 'Open-CorreuSessio', 'Send-CorreuSessio', 'Close-CorreuSessio')) { $saOrig[$f] = (Get-Item ('function:' + $f)).ScriptBlock }
$saLocal = $LocalActivitatsDir; $saXarxa = $ActivitatsDir
try {
    # LA FOTO, anada i tornada.
    $saP = Join-Path $saTmp 'foto.json'
    AssertEq ($null -eq (Read-SalutFoto $saP)) $true 'foto: sense cap correu, res'
    Save-SalutFoto $saV 'base.xlsx' ([datetime]'2026-12-08T13:00:00') $saP
    $saR = Read-SalutFoto $saP
    $saD2 = Compare-Salut $saR $saN
    AssertEq "$($saR.Enviat.ToString('yyyy-MM-dd'))|$(@($saD2.Altes).Count),$(@($saD2.Canvis).Count),$(@($saD2.Baixes).Count)|$($saD2.Baixes[1].Motiu.Substring(0, 2))" '2026-12-08|2,1,2|Co' 'foto: comparar-hi dona el mateix que amb l Excel'
    [System.IO.File]::WriteAllText($saP, '{ trencat')
    $saErr = ''; try { [void](Read-SalutFoto $saP) } catch { $saErr = 'llanca' }
    AssertEq $saErr 'llanca' 'foto trencada: es para (no es compara amb una altra data)'

    # L'EXCEL: quatre fulles i XML valid.
    $saRes = @{ Ok = $true; Ara = $saN; Dif = $saD; Desde = '08/12/2026'; Resum = [ordered]@{ 'Noves altes' = 2 }; Origen = 'x.xlsx' }
    $saX = New-SalutExcel $saRes $saTmp ([datetime]'2026-12-22')
    AssertEq (Split-Path -Leaf $saX) '2026-12-22_Salut.xlsx' 'Excel: el nom'
    $saZ = [System.IO.Compression.ZipFile]::OpenRead($saX)
    try {
        $saT = @{}; foreach ($en in $saZ.Entries) { $sr = New-Object System.IO.StreamReader($en.Open()); $saT[$en.FullName] = $sr.ReadToEnd(); $sr.Dispose() }
    } finally { $saZ.Dispose() }
    foreach ($k in @($saT.Keys)) { $okX = $true; try { [void][xml]$saT[$k] } catch { $okX = $false }; Assert $okX ('Excel: XML valid a ' + $k) }
    AssertEq ((@(([xml]$saT['xl/workbook.xml']).workbook.sheets.sheet) | ForEach-Object { $_.name }) -join '|') 'Salut|Noves altes|Canvis de nom|Baixes' 'Excel: les quatre fulles, en ordre'
    Assert ($saT['xl/workbook.xml'].Contains("'Noves altes'!`$A`$1:`$H`$3")) 'Excel: el filtre d una fulla amb espais, entre cometes'
    Assert ($saT['xl/worksheets/sheet3.xml'].Contains('TITULAR DOS') -and $saT['xl/worksheets/sheet4.xml'].Contains('TITULAR TRES') -and $saT['xl/worksheets/sheet1.xml'].Contains('SIS &lt;&amp;&gt;')) 'Excel: cada cosa a la seva fulla'
    $saBuit = @(Get-SalutFulles $saN (Compare-Salut $saN $saN) '08/12/2026')
    AssertEq "$(@($saBuit[1].Files).Count)|$(@($saBuit[1].Files[0]).Count)|$($saBuit[1].Files[0][0])" '1|8|Cap des del 08/12/2026' 'Excel: sense cap alta, ho diu'
    AssertEq (@((Get-SalutFulles $saN @{ Altes = @($saD.Altes[0]); Canvis = @(); Baixes = @() } 'x')[1].Files)[0][0]) '5' 'Excel: una sola alta es una fila'

    # LA BASE DE FA UN TEMPS.
    AssertEq (_SalutObjectiu ([datetime]'2026-12-22') @{ Cada = 2; Unitat = 'setmanes' }).ToString('yyyy-MM-dd') '2026-12-08' 'objectiu: dues setmanes enrere'
    $saBase = Join-Path $saTmp 'bases'; [void][System.IO.Directory]::CreateDirectory($saBase)
    foreach ($d in @('2026-11-20', '2026-12-05', '2026-12-15', '2026-12-22')) { [System.IO.File]::WriteAllText((Join-Path $saBase ($d + ' ACTIVITATS.xlsx')), 'x') }
    $saQ = { param($o) $x = Find-BaseExcelDeData @($saBase, '') ([datetime]$o) ([datetime]'2026-12-22'); if ($x) { $x.Date.ToString('MM-dd') } else { 'cap' } }
    AssertEq "$(& $saQ '2026-12-08')|$(& $saQ '2026-01-01')" '12-05|11-20' 'base anterior: la mes nova que no passi de la data; si no, la mes vella'
    AssertEq ($null -eq (Find-BaseExcelDeData @($saBase) ([datetime]'2026-12-08') ([datetime]'2026-11-20'))) $true 'base anterior: la d avui no val'

    # EL PROCES SENCER, amb l'Excel i l'Outlook de mentida.
    $LocalActivitatsDir = $saBase; $ActivitatsDir = ''
    $Script:saEnv = New-Object System.Collections.ArrayList; $Script:saPeta = $false; $Script:saBaseLlegida = ''
    Set-Item function:_SalutDir { return $saTmp }
    Set-Item function:Find-LatestActivitatsExcel { return @{ File = (Get-Item (Join-Path $saBase '2026-12-22 ACTIVITATS.xlsx')); Date = [datetime]'2026-12-22' } }
    Set-Item function:Get-LlibreExcel { param($f) return (& $saLl @(@(1.0, 'E1', 'U', 'U', ''), @(6.0, 'E6', 'SIS', 'S', '')) @(@('U', 1.0), @('S', 6.0))) }
    Set-Item function:Read-LlibreExcelDirecte { param($f) $Script:saBaseLlegida = $f.Name; return (& $saLl @(, @(1.0, 'E1', 'U', 'U', '')) @(, @('U', 1.0))) }
    Set-Item function:Get-CorreuEina { param($c) return @{ Via = 'outlook'; Fixes = 'salut@exemple.test'; Cco = '' } }
    Set-Item function:Test-CorreuViaLlest { param($v) return '' }
    Set-Item function:Open-CorreuSessio { param($v) return @{ Via = $v } }
    Set-Item function:Close-CorreuSessio { param($s) }
    Set-Item function:Send-CorreuSessio { param($s, $to, $cco, $as, $html, $rt, $adj) if ($Script:saPeta) { throw 'Outlook tancat' }; [void]$Script:saEnv.Add(@{ To = $to; Html = $html; Adj = @($adj) }) }
    $sa1 = Get-SalutResultat
    AssertEq "$($sa1.Ok)|$(@($sa1.Dif.Altes).Count)|$($sa1.Error)" 'True|1|' 'primer correu: es compara amb una base vella'
    Assert ($Script:saBaseLlegida -like '2026-*' -and $Script:saBaseLlegida -notlike '2026-12-22*') ('primer correu: la base es ' + $Script:saBaseLlegida)
    $Script:saPeta = $true
    $saE0 = Send-SalutCorreu $sa1 $true
    AssertEq "$($saE0.Ok)|$(Test-Path (_SalutFotoPath))" 'False|False' 'si l enviament falla, no es desa la foto (les altes surten al seguent)'
    $Script:saPeta = $false
    $saE1 = Send-SalutCorreu $sa1 $true
    AssertEq "$($saE1.Ok)|$(@($Script:saEnv).Count)|$(@($Script:saEnv[0].Adj).Count)|$(Test-Path (_SalutFotoPath))" 'True|1|1|True' 'enviat: un correu, un Excel i la foto desada'
    Assert ($Script:saEnv[0].Html.Contains('Noves altes: 1') -and -not $Script:saEnv[0].Html.Contains('{')) 'el text: el resum i cap variable per omplir'
    $sa2 = Get-SalutResultat
    AssertEq "$($sa2.Ok)|$($sa2.Desde -eq (Get-Date).ToString('dd/MM/yyyy'))|$(@($sa2.Dif.Altes).Count)" 'True|True|0' 'el seguent es compara amb l ultim correu: res de repetit'
} finally {
    foreach ($f in @($saOrig.Keys)) { Set-Item ('function:' + $f) $saOrig[$f] }
    $LocalActivitatsDir = $saLocal; $ActivitatsDir = $saXarxa
    Remove-Item -LiteralPath $saTmp -Recurse -Force -ErrorAction SilentlyContinue
}
AssertEq (Get-ProgramacioText (Get-ProgramacioAuto 'salut' ([pscustomobject]@{}))) 'cada 2 setmanes, el dilluns, a les 13:00' 'Salut: per defecte cada dues setmanes'
Assert ($Script:ScriptsSegonPla -contains 'SalutAuto.ps1' -and $Script:CorreuProves.Contains('salut') -and $Script:CorreuTextosEditors.Contains('salut')) 'Salut: boto Aturar, prova i text editable'
