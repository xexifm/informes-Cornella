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
$saCap = @('ID Activitat', ('N' + [char]0x00FA + 'm. expedient '), ('Ra' + $saO + ' social'), 'Nom comercial activitat ', 'Data registre entrada', 'Emp. Carrer', 'Emp. Tipus via', ('Emp. N' + [char]0x00BA + ' Local'))
$saLl = {
    param($estes, $salut)
    $e = & $saM (@(, $saCap) + @($estes | ForEach-Object { , @(@($_) + @('MAJOR', 'C', '3')) })); $s = & $saM (@(, @('Observacions Salut', 'ID Activitat', 'Salut')) + @($salut | ForEach-Object { , @($_[0], $_[1], $(if ($_.Count -gt 2) { $_[2] } else { 'S' + [char]0x00ED })) }))
    return @{ Noms = [string[]]@(('Est' + [char]0x00E8 + 's'), 'Salut'); Fulles = [object[]]@($e, $s) }
}
$saV = Get-SalutDeLlibre (& $saLl @(@(1.0, 'E1', 'BAR U, S.L.', 'BAR U', '2020-01-02 00:00:00.0'), @(2.0, 'E2', 'TITULAR DOS', 'BAR DOS', ''), @(3.0, 'E3', 'TITULAR TRES', 'TRES', ''), @(4.0, 'E4', 'TITULAR QUATRE', 'QUATRE', ''), @(5.0, 'E5', 'TITULAR CINC', 'CINC', '')) @(@('BAR U', 1.0), @('BAR DOS', 2.0), @('TRES', 3.0), @('QUATRE', 4.0), @('CINC', 5.0, 'No')))
$saN = Get-SalutDeLlibre (& $saLl @(@(1.0, 'E1', 'Bar U SL', 'NOM NOU', '2020-01-02 00:00:00.0'), @(2.0, 'E2', 'TITULAR NOU', 'BAR DOS', ''), @(4.0, 'E4', 'TITULAR QUATRE', 'QUATRE', ''), @(5.0, 'E5', 'TITULAR CINC', 'CINC', ''), @(6.0, 'E6', 'TITULAR SIS', 'SIS <&>', '')) @(@('NOM NOU', 1.0), @('BAR DOS', 2.0), @('QUATRE', 4.0, 'No'), @('CINC', 5.0), @('SIS <&>', 6.0)))
$saD = Compare-Salut $saV $saN
AssertEq ((@($saD.Altes) | ForEach-Object { $_.A.Id + ':' + $_.Motiu.Substring(0, 2) }) -join ',') '5:Ja,6:No' 'altes: els IDs que no hi eren (i si ja era al GIA, ho diu)'
AssertEq ((@($saD.Canvis) | ForEach-Object { $_.A.Id + ':' + $_.Abans + '>' + $_.A.Titular }) -join ',') '2:TITULAR DOS>TITULAR NOU' 'canvis: nomes el titular (ni el nom comercial ni "S.L."/"SL")'
AssertEq ((@($saD.Baixes) | ForEach-Object { $_.A.Id + ':' + $_.A.Titular + ':' + $_.Motiu.Substring(0, 2) }) -join ',') '3:TITULAR TRES:Ba,4:TITULAR QUATRE:Co' 'baixes: els IDs que ja no hi son, amb les dades d abans'
AssertEq (@($saV.Acts.Keys) -join ',') '1,2,3,4' 'nomes les que tenen Si a la columna Salut (exacta, no Observacions Salut)'
AssertEq $saV.Acts['1'].Registre '02/01/2020' 'la data del GIA, com a dd/MM/aaaa'
foreach ($saMal in @((& $saLl @(, @(1.0, 'E', 'T', 'N', '')) @(, @('X', ''))), (& $saLl @(, @(1.0, 'E', 'T', 'N', '')) @(, @('X', 1.0, 'No'))), @{ Noms = [string[]]@('Estes'); Fulles = [object[]]@(, (& $saM @(, $saCap))) })) {
    $saErr = ''; try { [void](Get-SalutDeLlibre $saMal) } catch { $saErr = $_.Exception.Message }
    Assert ($saErr -like "*'Salut'*") ('fulla Salut buida o absent: es para i ho diu (' + $saErr + ')')
}
AssertEq (Get-SalutSospita $saD $saV) '' 'sospita: poques baixes, cap'
$saG = @{ Acts = [ordered]@{}; Gia = @{} }; foreach ($i in 1..100) { $saG.Acts[[string]$i] = @{ Id = [string]$i; Titular = 'T' } }
Assert ((Get-SalutSospita (Compare-Salut $saG $saN) $saG) -ne '') 'sospita: una base incompleta no s envia sola'

$saTmp = Join-Path ([System.IO.Path]::GetTempPath()) ('salut-' + [guid]::NewGuid().ToString('N'))
[void][System.IO.Directory]::CreateDirectory($saTmp)
$saOrig = @{}
foreach ($f in @('_SalutDir', 'Find-LatestActivitatsExcel', 'Get-LlibreExcel', 'Read-LlibreExcelDirecte', '_AmbLlibreExcel', 'Get-CorreuEina', 'Test-CorreuViaLlest', 'Open-CorreuSessio', 'Send-CorreuSessio', 'Close-CorreuSessio')) { $saOrig[$f] = (Get-Item ('function:' + $f)).ScriptBlock }
$saLocal = $LocalActivitatsDir; $saXarxa = $ActivitatsDir
try {
    # LA FOTO, anada i tornada.
    $saP = Join-Path $saTmp 'foto.json'
    AssertEq ($null -eq (Read-SalutFoto $saP)) $true 'foto: sense cap correu, res'
    Save-SalutFoto $saV 'base.xlsx' ([datetime]'2026-12-08T13:00:00') $saP
    $saR = Read-SalutFoto $saP
    $saD2 = Compare-Salut $saR $saN
    AssertEq "$($saR.Acts['1'].Emp['CARRER'])$($saR.Enviat.ToString('yyyy-MM-dd'))|$(@($saD2.Altes).Count),$(@($saD2.Canvis).Count),$(@($saD2.Baixes).Count)|$($saD2.Baixes[1].Motiu.Substring(0, 2))" 'MAJOR2026-12-08|2,1,2|Co' 'foto: comparar-hi dona el mateix que amb l Excel'
    [System.IO.File]::WriteAllText($saP, '{ trencat')
    $saErr = ''; try { [void](Read-SalutFoto $saP) } catch { $saErr = 'llanca' }
    AssertEq $saErr 'llanca' 'foto trencada: es para (no es compara amb una altra data)'

    # L'EXCEL, amb un Excel de mentida: el format de cada cel.la es una etiqueta.
    if (-not ('SaFals.Llibre' -as [type])) { Add-Type -TypeDefinition @'
using System; using System.Collections; using System.Collections.Generic; using System.Linq;
namespace SaFals {
  public class Cel { public object V; public string F = ""; public string N = "General"; }
  public class App { public Llibres Workbooks = new Llibres(); public bool ScreenUpdating { get; set; } }
  public class Llibres { public Llibre Ultim; public Llibre Add() { Ultim = new Llibre(); Ultim.Posa(new Full("Full1", Ultim)); return Ultim; } }
  public class Llibre { public App Application = new App(); public Fulls Sheets; public string Desat = ""; public bool Tancat;
    public Llibre() { Sheets = new Fulls(this); } public void Posa(Full f) { Sheets.L.Add(f); }
    public void SaveAs(string p, int f) { Desat = p + "|" + f; } public void Close(bool b) { Tancat = true; } }
  public class Fulls : IEnumerable { public List<Full> L = new List<Full>(); Llibre w; public Fulls(Llibre x) { w = x; }
    public int Count { get { return L.Count; } } public Full Item(int i) { return L[i - 1]; } public IEnumerator GetEnumerator() { return L.GetEnumerator(); }
    public Full Add(object abans, object despres) { var f = new Full("nou", w); L.Insert(L.IndexOf((Full)despres) + 1, f); return f; } }
  public class Celles { Full f; public Celles(Full x) { f = x; } public void Clear() { f.D.Clear(); } public double ColumnWidth { set { f.Ample.Clear(); } } public Rang Item(int r, int c) { return new Rang(f, r, c, r, c); } }
  public class Full { public string Name { get; set; } public Llibre W; public SortedDictionary<int, SortedDictionary<int, Cel>> D = new SortedDictionary<int, SortedDictionary<int, Cel>>();
    public Dictionary<int, double> Ample = new Dictionary<int, double>(); public bool FilterMode { get; set; } public bool AutoFilterMode { get; set; } public bool Mostrat;
    public Full(string n, Llibre w) { Name = n; W = w; } public Celles Cells { get { return new Celles(this); } }
    public Cel C(int r, int c) { if (!D.ContainsKey(r)) D[r] = new SortedDictionary<int, Cel>(); if (!D[r].ContainsKey(c)) D[r][c] = new Cel(); return D[r][c]; }
    public void ShowAllData() { FilterMode = false; Mostrat = true; } public void Activate() { } public void Delete() { W.Sheets.L.Remove(this); }
    public void Copy(Full abans) { var n = new Full(Name, abans.W); n.FilterMode = FilterMode; foreach (var r in D) foreach (var c in r.Value) { var k = n.C(r.Key, c.Key); k.V = c.Value.V; k.F = c.Value.F; k.N = c.Value.N; } abans.W.Sheets.L.Insert(abans.W.Sheets.L.IndexOf(abans), n); }
    public Rang UsedRange { get { return new Rang(this, 1, 1, D.Keys.Max(), D.Values.Max(x => x.Keys.Max())); } }
    public Rang Range(string s) { var p = s.Split(':'); return new Rang(this, int.Parse(p[0]), 1, int.Parse(p[1]), 0); }
    public Rang Range(Rang a, Rang b) { return new Rang(this, a.R1, a.C1, b.R2, b.C2); } }
  public class Rang { public Full S; public int R1, C1, R2, C2; public Rang(Full s, int a, int b, int c, int d) { S = s; R1 = a; C1 = b; R2 = c; C2 = d; }
    public int Row { get { return R1; } } public double RowHeight { get; set; }
    public double ColumnWidth { get { return S.Ample.ContainsKey(C1) ? S.Ample[C1] : 8; } set { S.Ample[C1] = value; } }
    public string NumberFormat { set { for (int r = R1; r <= R2; r++) for (int c = C1; c <= C2; c++) S.C(r, c).N = value; } }
    public void Copy(Rang d) { var o = S.C(R1, C1); for (int r = d.R1; r <= d.R2; r++) for (int c = d.C1; c <= d.C2; c++) { var k = d.S.C(r, c); k.V = o.V; k.F = o.F; k.N = o.N; } }
    public void Delete() { int n = R2 - R1 + 1; var nd = new SortedDictionary<int, SortedDictionary<int, Cel>>(); foreach (var r in S.D) { if (r.Key < R1) nd[r.Key] = r.Value; else if (r.Key > R2) nd[r.Key - n] = r.Value; } S.D = nd; }
    public object Value2 { get { var m = (object[,])Array.CreateInstance(typeof(object), new[] { R2 - R1 + 1, C2 - C1 + 1 }, new[] { 1, 1 }); for (int r = R1; r <= R2; r++) for (int c = C1; c <= C2; c++) m[r - R1 + 1, c - C1 + 1] = S.C(r, c).V; return m; }
      set { var m = value as object[,]; if (m == null) { S.C(R1, C1).V = value; return; } int a = m.GetLowerBound(0), b = m.GetLowerBound(1); for (int r = R1; r <= R2; r++) for (int c = C1; c <= C2; c++) S.C(r, c).V = m[r - R1 + a, c - C1 + b]; } } }
}
'@ }
    $saFulla = {
        param($wb, [string]$nom, $files)
        $f = New-Object SaFals.Full($nom, $wb)
        for ($r = 0; $r -lt @($files).Count; $r++) { for ($c = 0; $c -lt @($files[0]).Count; $c++) { $k = $f.C($r + 1, $c + 1); $k.V = $files[$r][$c]; $k.F = $nom + $(if ($r) { 'D' } else { 'C' }) + ($c + 1) } }
        for ($c = 1; $c -le @($files[0]).Count; $c++) { $f.Ample[$c] = 20 + $c }
        $wb.Posa($f)
    }
    $saSi = 'S' + [char]0x00ED
    $saWb = New-Object SaFals.Llibre
    & $saFulla $saWb ('Est' + [char]0x00E8 + 's') @($saCap, @(1.0, 'E1', 'U', 'N', '2020-01-02 00:00:00.0', 'MAJOR', 'C', '3'))
    & $saFulla $saWb 'Salut' @(@('ID Activitat', ('Ra' + $saO + ' social'), 'Observacions Salut', 'Salut'), @(1.0, 'U', '', 'No'), @(2.0, 'DOS', '', $saSi), @(3.0, 'TRES', '', 'No'), @(4.0, 'QUATRE', '', 'No'), @(5.0, 'CINC', '', 'SI'), @('', '', '', ''))
    $saWb.Sheets.Item(2).FilterMode = $true
    AssertEq ((Get-SalutBlocsFora (_MatriuDeValue2 $saWb.Sheets.Item(2).UsedRange.Value2)) -join ' ') '7:7 4:5 2:2' 'files fora: les que no tenen Si, en blocs i de baix a dalt'
    Write-SalutLlibre $saWb @(Get-SalutFulles $saD '08/12/2026' $saN.Adreca) 'x.xlsx'
    $saNou = $saWb.Application.Workbooks.Ultim
    AssertEq ((@($saNou.Sheets) | ForEach-Object { $_.Name }) -join '|') 'Salut|Noves altes|Canvis de nom|Baixes' 'Excel: les quatre fulles, en ordre'
    AssertEq "$($saNou.Desat)|$($saNou.Tancat)|$($saWb.Tancat)" 'x.xlsx|51|True|False' 'Excel: desat com a .xlsx i tancat'
    $saF1 = $saNou.Sheets.Item(1)
    AssertEq "$((@($saF1.D.Keys) | ForEach-Object { [string]$saF1.C($_, 2).V }) -join ',')|$($saF1.C(2, 2).F)|$($saF1.Mostrat)" "Ra$saO social,DOS,CINC|SalutD2|True" 'fulla Salut: la de la base, amb el seu format i nomes les del Si'
    AssertEq @($saWb.Sheets.Item(2).D.Keys).Count 7 'la base no es toca'
    $saF2 = $saNou.Sheets.Item(2)
    AssertEq "$($saF2.C(1, 1).F),$($saF2.C(1, 2).F),$($saF2.C(1, 3).F),$($saF2.C(1, 10).F)|$($saF2.C(3, 3).F),$($saF2.C(3, 9).F),$($saF2.C(3, 10).F)" ("SalutC1,Est" + [char]0x00E8 + "sC2,SalutC2,|SalutD2,Est" + [char]0x00E8 + "sD5,") 'Noves altes: el format de la mateixa columna de la base; Motiu, sense'
    AssertEq "$($saF2.C(1, 3).V)|$($saF2.C(3, 1).V)|$($saF2.C(3, 3).V)|$($saF2.C(3, 2).N)|$($saF2.C(3, 1).N)|$($saF2.Ample[3])" "Ra$saO social|6|TITULAR SIS|@|General|22" 'Noves altes: les dades, l expedient com a text i l amplada de la base'
    AssertEq "$($saNou.Sheets.Item(3).C(2, 3).V)|$($saNou.Sheets.Item(3).C(2, 4).V)|$($saNou.Sheets.Item(3).C(2, 4).F)|$($saNou.Sheets.Item(4).C(2, 3).V)" 'TITULAR DOS|TITULAR NOU|SalutD2|TITULAR TRES' 'Canvis i Baixes: cada cosa al seu lloc'
    AssertEq ((1..11 | ForEach-Object { [string]$saF2.C(1, $_).V }) -join '|') ("ID Activitat|N" + [char]0x00FA + "m. expedient|Ra$saO social|Nom comercial activitat|Emp. Carrer|Emp. Tipus via|Emp. N" + [char]0x00BA + " Local|Activitat principal|Data registre entrada|Motiu|") 'Noves altes: les columnes de la base, l adreca camp per camp i en el seu ordre'
    AssertEq "$($saF2.C(3, 5).V)|$($saF2.C(3, 6).V)|$($saF2.C(3, 7).V)|$($saF2.C(1, 5).F)|$($saF2.C(4, 1).V)$($saF2.C(4, 1).F)" ("MAJOR|C|3|Est" + [char]0x00E8 + 'sC6|') 'l adreca: el valor i el color de cada columna d Estes, i cap resta de la copia'
    $saSrcX = _SenseComentaris (Join-Path (Split-Path -Parent $TestsDir) 'SalutExcel.ps1')
    Assert (-not ($saSrcX -match 'FreezePanes|SplitRow') -and $saSrcX.Contains('$sal.Copy(')) 'la capcalera fixa ve de la copia, mai posada a ma (l Excel demanava reparar el fitxer)'
    $saBuit = @(Get-SalutFulles (Compare-Salut $saN $saN) '08/12/2026' $saN.Adreca)
    AssertEq "$(@($saBuit[0].Files).Count)|$(@($saBuit[0].Files[0]).Count)|$($saBuit[0].Files[0][0])" '1|10|Cap des del 08/12/2026' 'Excel: sense cap alta, ho diu'
    AssertEq (@((Get-SalutFulles @{ Altes = @($saD.Altes[0]); Canvis = @(); Baixes = @() } 'x' $saN.Adreca)[0].Files)[0][0]) '5' 'Excel: una sola alta es una fila'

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
    Set-Item function:_AmbLlibreExcel { param($f, $fes) & $fes $saWb }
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
    # Una foto del primer dia (amb totes les activitats): val la seva data, no la llista.
    Write-JsonFile (_SalutFotoPath) ([ordered]@{ enviat_el = '2026-12-10T13:00:00'; base = 'x'; activitats = @(1..90 | ForEach-Object { [ordered]@{ id = [string]$_; titular = 'T' } }); gia = @('1') }) 5
    $sa3 = Get-SalutResultat
    AssertEq "$($sa3.Ok)|$($sa3.Desde)|$(@($sa3.Dif.Baixes).Count)|$(@($sa3.Dif.Altes).Count)|$($sa3.Error)" 'True|05/12/2026|0|1|' 'una foto d abans no dona baixes falses: es compara amb la base d aquell dia'
} finally {
    foreach ($f in @($saOrig.Keys)) { Set-Item ('function:' + $f) $saOrig[$f] }
    $LocalActivitatsDir = $saLocal; $ActivitatsDir = $saXarxa
    Remove-Item -LiteralPath $saTmp -Recurse -Force -ErrorAction SilentlyContinue
}
AssertEq (Get-ProgramacioText (Get-ProgramacioAuto 'salut' ([pscustomobject]@{}))) 'cada 2 setmanes, el dilluns, a les 13:00' 'Salut: per defecte cada dues setmanes'
Assert ($Script:ScriptsSegonPla -contains 'SalutAuto.ps1' -and $Script:CorreuProves.Contains('salut') -and $Script:CorreuTextosEditors.Contains('salut')) 'Salut: boto Aturar, prova i text editable'
