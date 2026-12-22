#requires -Version 5.1
<#
  SalutExcel.ps1 - L'Excel del correu al departament de SALUT.

  L'usuari (22/12/2026): "la fulla de Salut ha de ser identica que la de la base
  de dades (em refereixo al format). Les fulles que genera el programa tambe,
  menys si hi ha una columna que sigui Motiu". Per aixo:
    - la fulla Salut es una COPIA de la de la base, amb les files sense "Si" fora;
    - les altres agafen el format cel.la a cel.la (capcalera i dades) de la mateixa
      columna de la base: la fulla Salut i, el que no hi es, la fulla Estes.
  Cal l'Excel (abans s'escrivia el .xlsx a ma, que no pot copiar cap format).
  Range.Copy va AMB desti: no toca el porta-retalls de l'usuari.
  NOMES DEFINEIX FUNCIONS.
#>

# $wb: la base oberta. $fulles: Get-SalutFulles. Desa el llibre nou a $desti.
function Write-SalutLlibre($wb, $fulles, [string]$desti) {
    $excel = $wb.Application
    $origens = @(foreach ($n in @('salut', 'estes')) {
        $f = (_TrobaFullaEstesa $wb $n).Sheet
        if ($null -eq $f) { throw ("L'Excel d'activitats no t" + [char]0x00E9 + " la fulla '" + $n + "'.") }
        $mf = _MatriuDeValue2 $f.UsedRange.Value2
        @{ Sheet = $f; Cap = (_HeadersDeFila1 $mf $mf.GetLength(1)) }
    })
    $nou = $null
    try {
        try { $excel.ScreenUpdating = $false } catch { }
        $nou = $excel.Workbooks.Add()
        while ($nou.Sheets.Count -gt 1) { [void]$nou.Sheets.Item($nou.Sheets.Count).Delete() }
        [void]$origens[0].Sheet.Copy($nou.Sheets.Item(1))
        $sal = $nou.Sheets.Item(1)
        # Amb un filtre posat, esborrar files nomes tocaria les que es veuen.
        if ([bool]$sal.FilterMode) { [void]$sal.ShowAllData() }
        $us = $sal.UsedRange
        foreach ($b in @(Get-SalutBlocsFora (_MatriuDeValue2 $us.Value2) ([int]$us.Row))) { [void]$sal.Range([string]$b).Delete() }

        foreach ($fl in @($fulles)) {
            # UNA COPIA BUIDADA de la fulla Salut i no una fulla nova: porta la capcalera
            # fixa. Posada a ma (FreezePanes), amb l'Excel amagat el fitxer sortia amb la
            # vista trencada i l'Excel demanava reparar-lo (l'usuari, 22/12/2026).
            # El full buit del llibre nou va sempre l'ultim, i s'esborra al final.
            [void]$sal.Copy($nou.Sheets.Item($nou.Sheets.Count))
            $sh = $nou.Sheets.Item($nou.Sheets.Count - 1)
            if ([bool]$sh.AutoFilterMode) { $sh.AutoFilterMode = $false }
            [void]$sh.Cells.Clear()
            $sh.Cells.ColumnWidth = 10
            $sh.Name = [string]$fl.Nom
            $files = @($fl.Files); $nc = @($fl.Cap).Count; $fi = 1 + $files.Count
            for ($c = 1; $c -le $nc; $c++) {
                $ample = [double]$fl.Amples[$c - 1]
                $dades = $sh.Range($sh.Cells.Item(2, $c), $sh.Cells.Item($fi, $c))
                $nom = [string]$fl.Orig[$c - 1]
                foreach ($o in $origens) {
                    $i = if ($nom) { Find-HeaderColumn $o.Cap $nom } else { 0 }
                    if ($i -le 0) { continue }
                    [void]$o.Sheet.Cells.Item(1, $i).Copy($sh.Cells.Item(1, $c))
                    [void]$o.Sheet.Cells.Item(2, $i).Copy($dades)
                    $w = [double]$o.Sheet.Cells.Item(1, $i).ColumnWidth
                    if ($w -gt 0) { $ample = $w }   # 0 = columna amagada a la base
                    break
                }
                # Com a TEXT: un expedient o una data no els ha de reinterpretar
                # l'Excel. L'ID, un numero, com a la base.
                if ($c -gt 1) { $dades.NumberFormat = '@' }
                $sh.Cells.Item(1, $c).ColumnWidth = $ample
                $sh.Cells.Item(1, $c).Value2 = [string]$fl.Cap[$c - 1]
            }
            $m = New-Object 'object[,]' $files.Count, $nc
            for ($r = 0; $r -lt $files.Count; $r++) { for ($c = 0; $c -lt $nc; $c++) { $m[$r, $c] = [string]$files[$r][$c] } }
            [void](_SgEscriuMatriu $sh 2 $m)
            _SalutVistaIgual $sal $sh $fi $nc
        }
        [void]$nou.Sheets.Item($nou.Sheets.Count).Delete()
        [void]$sal.Activate()
        [void]$nou.SaveAs($desti, 51)   # xlOpenXMLWorkbook (.xlsx)
    } finally {
        if ($null -ne $nou) { try { [void]$nou.Close($false) } catch { } }
    }
}

# L'alcada de les files i el filtre, com a la fulla Salut. Son detalls: si un no es pot posar, l'Excel surt igualment.
function _SalutVistaIgual($sal, $sh, [int]$fi, [int]$nc) {
    try {
        $sh.Cells.Item(1, 1).RowHeight = [double]$sal.Cells.Item(1, 1).RowHeight
        $sh.Range($sh.Cells.Item(2, 1), $sh.Cells.Item($fi, 1)).RowHeight = [double]$sal.Cells.Item(2, 1).RowHeight
    } catch { }
    try { if ([bool]$sal.AutoFilterMode) { [void]$sh.Range($sh.Cells.Item(1, 1), $sh.Cells.Item($fi, $nc)).AutoFilter() } } catch { }
}

# Desa l'Excel a local\salut. $res: Get-SalutResultat. Torna la ruta.
function New-SalutExcel($res, [string]$dir = '', [datetime]$data = (Get-Date)) {
    if (-not $dir) { $dir = _SalutDir }
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    [string]$desti = _GetUniqueOutputPath $dir ($data.ToString('yyyy-MM-dd') + '_Salut.xlsx')
    $fulles = @(Get-SalutFulles $res.Dif ([string]$res.Desde) $res.Ara.Adreca)
    # Variables amb nom propi: $fes s'executa dins d'_AmbLlibreExcel i veuria les seves.
    $salutFulles = $fulles; $salutDesti = $desti
    [void](_AmbLlibreExcel $res.Fitxer { param($wb) Write-SalutLlibre $wb $salutFulles $salutDesti })
    return $desti
}
