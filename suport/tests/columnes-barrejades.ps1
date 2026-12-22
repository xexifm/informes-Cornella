# UNA BASE INVENTADA AMB LES COLUMNES EN QUALSEVOL ORDRE (desembre 2026).
#
# L'usuari: "res ha d'agafar posicio de columnes, sino per nom de capcalera".
# La prova que ho diu de debo: el mateix Excel amb les columnes en l'ordre del
# GIA, del reves i barrejades. Cada eina n'ha de treure EXACTAMENT el mateix.
# Ho carreguen la suite principal i les de rutes/.
$cbA = [char]0x00F3
$Script:CbFiles = @(
    [ordered]@{ 'ID Activitat' = 101.0; 'Num. expedient' = 'E/1'; 'Data registre entrada' = '2020-01-02 00:00:00.0'; "N$([char]0x00FA)m. registre entrada" = 'R1'
        'UTM X' = 424456.0; 'UTM Y' = 4578205.5; "Ra$cbA social" = 'BAR PROVA SL'; "Ra$cbA soc. NIF" = 'B12345674'; "Ra$cbA soc. Carrer" = 'ALTRE'; "Ra$cbA soc. E-mail" = 'bar@exemple.cat'; "Ra$cbA soc. M$([char]0x00F2)bil" = '612345678'
        'Representant legal' = 'Pere Prova Exemple'; 'Rep. Leg. NIF' = '12345678Z'; 'Rep. Leg. E-mail' = 'rep@exemple.cat'; "Rep. Leg. M$([char]0x00F2)bil" = '612345679'
        'Emp. Tipus via' = 'C'; 'Emp. Carrer' = 'MAJOR'; "Emp. N$([char]0x00FA)mero" = '5'; 'Emp. Lletra' = 'B'; 'Emp. Pis' = '1'; 'Emp. Porta' = '2'; 'Ref. cadastral' = '4582301DF2748D'
        'Sector' = 'Activitat industrial'; 'Activitat principal' = 'BAR'; 'Nom comercial activitat' = 'EL BAR'; 'CCAE Codi' = '5610'
        "Classificaci$cbA general annex" = 'II'; "Classificaci$cbA general Apartat" = '12.25'; "Data llic$([char]0x00E8)ncia/comunicaci$cbA" = '2019-05-01 00:00:00.0'
        'Data control inicial/funcionament/verificaci' = '1999-09-09 00:00:00.0'; "Data control inicial/verificaci$cbA" = '2025-03-24 00:00:00.0'; "Data control peri$([char]0x00F2)dic" = '2024-02-02 00:00:00.0'
        "Data inspecci$cbA sanitat" = '1998-08-08 00:00:00.0'; "Inspecci$cbA" = '2025-02-10 00:00:00.0'; 'Periodicitat CP' = '6'; 'Proper CP previst' = '2030-01-01 00:00:00.0'
        "Superf$([char]0x00ED)cie edificada" = '80'; 'Camp Info 1 - Nom' = 'SONOMETRIA?'; 'Camp Info 1 - Valor' = 'NO'; 'Camp Info 2 - Nom' = 'PRECINTE ACTIVITAT?'; 'Camp Info 2 - Valor' = 'SI, total' }
    [ordered]@{ 'ID Activitat' = 102.0; 'Num. expedient' = 'E/2'; 'UTM X' = 424500.0; 'UTM Y' = 4578300.0; "Ra$cbA social" = 'TALLER PROVA SA'; 'Emp. Tipus via' = 'AV'; 'Emp. Carrer' = 'BAIX'; "Emp. N$([char]0x00FA)mero" = '12'
        'Activitat principal' = 'TALLER'; "Classificaci$cbA general annex" = 'III'; "Classificaci$cbA general Apartat" = '7.1'; "Data control inicial/verificaci$cbA" = '2025-06-01 00:00:00.0'; 'Periodicitat CP' = '8' }
)
# El llibre (com Get-LlibreExcel) amb les columnes en un ordre: 'gia', 'reves' o
# 'barreja'. $treu: columnes que no hi son.
function New-LlibreColumnes([string]$ordre, [string[]]$treu = @()) {
    $n = @(@($Script:CbFiles[0].Keys) | Where-Object { $treu -notcontains $_ })
    if ($ordre -eq 'reves') { [array]::Reverse($n) }
    if ($ordre -eq 'barreja') { $n = @($n | Sort-Object { ([int][char]$_[$_.Length - 1] * 31 + $_.Length * 17) % 23 }, { $_ }) }
    $m = [Array]::CreateInstance([object], [int[]]@(($Script:CbFiles.Count + 1), $n.Count), [int[]]@(1, 1))
    for ($c = 0; $c -lt $n.Count; $c++) {
        $m.SetValue($n[$c], 1, $c + 1)
        for ($r = 0; $r -lt $Script:CbFiles.Count; $r++) { $m.SetValue($Script:CbFiles[$r][$n[$c]], $r + 2, $c + 1) }
    }
    return @{ Noms = [string[]]@('Est' + [char]0x00E8 + 's'); Fulles = [object[]](, $m) }
}
# El resultat d'un lector amb cada ordre, com a text (les claus, ordenades).
function _CbText($o) {
    if ($null -eq $o) { return '-' }
    if ($o -is [datetime]) { return $o.ToString('s') }
    if ($o -is [string] -or $o -is [ValueType]) { return [string]$o }
    if ($o -is [System.Collections.IDictionary]) { return '{' + ((@($o.Keys) | Sort-Object { [string]$_ } | ForEach-Object { "$_=" + (_CbText $o[$_]) }) -join ';') + '}' }
    if ($o -is [System.Collections.IEnumerable]) { return '[' + ((@($o) | ForEach-Object { _CbText $_ }) -join ',') + ']' }
    return '{' + ((@($o.PSObject.Properties) | Sort-Object Name | ForEach-Object { $_.Name + '=' + (_CbText $_.Value) }) -join ';') + '}'
}
# $llegeix rep un fitxer fals; Get-LlibreExcel es substitueix (cap Excel).
function Test-ColumnesBarrejades([string]$eina, [scriptblock]$llegeix, [string]$hiHa) {
    $orig = ${function:Get-LlibreExcel}
    $f = [pscustomobject]@{ Name = 'ExportacioActivitats_20261201.xls'; FullName = 'x.xls' }
    try {
        $t = @{}
        foreach ($o in 'gia', 'reves', 'barreja') {
            $Script:CbLlibre = New-LlibreColumnes $o
            Set-Item -Path function:script:Get-LlibreExcel -Value { param($x) return $Script:CbLlibre }
            $t[$o] = _CbText (& $llegeix $f)
        }
        Assert ($t['gia'].Contains($hiHa)) ("columnes: $eina llegeix '$hiHa'")
        AssertEq $t['reves'] $t['gia'] "columnes: $eina, amb les columnes del reves, el mateix"
        AssertEq $t['barreja'] $t['gia'] "columnes: $eina, amb les columnes barrejades, el mateix"
        $Script:CbLlibre = New-LlibreColumnes 'gia' @('ID Activitat')
        $e = ''; try { $x = & $llegeix $f; if ($x -is [hashtable] -and $x.Contains('Error')) { $e = [string]$x.Error } elseif ($null -ne $x -and $x.PSObject.Properties['Warnings']) { $e = @($x.Warnings) -join ' ' } } catch { $e = $_.Exception.Message }
        Assert ($e.Contains('ID Activitat')) "columnes: $eina, sense la columna de l'ID, ho diu (no n'agafa cap altra)"
    } finally { Set-Item -Path function:script:Get-LlibreExcel -Value $orig }
}
