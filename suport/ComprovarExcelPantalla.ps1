#requires -Version 5.1
<#
.SYNOPSIS
  La FINESTRA de l'eina "Inf -> GIA Comprovar" i el seu punt d'entrada.

.DESCRIPTION
  L'usuari (desembre 2026): "necessitaria que tingues un disseny com el de
  'Excel errors' per jo poder veure quin tipus d'errors hi ha, quin te cada
  ID GIA en format taula, quin camp falla, quines s'han tret dels llistats".
  Abans era una llista de textos amb caselles. Ara es com l'Excel Errors: els
  tipus a dalt (amb el recompte, per filtrar), una graella amb una fila per
  avis i el peu amb els botons.

  Les comprovacions (pures) son a ComprovarExcel.ps1; aqui nomes la finestra,
  com ExcelErrors.ps1 / ExcelErrorsPantalla.ps1.

  ELS DESCARTATS es veuen a la mateixa graella, en gris, si es marca "Mostra
  els descartats": son "els que s'han tret" d'aquesta eina. Amb una finestra a
  part (com les "Tretes dels llistats" de l'Excel Errors) no es veia quin camp
  els feia saltar.
#>

function Show-CxFinestra($resultat, [string]$peu, [string]$descPath, [string]$fileName) {
    $titol = (_CxNomEina)
    $grups = $Script:CxGrups
    $claus = @($grups.Keys)
    # Dins d'una closure, $Script: NO es la de l'script (CLAUDE.md): capturat aqui.
    $curts = $Script:CxTipusCurt
    $st = @{ R = $resultat; Loading = $false; Canvi = $null }

    $form = _NewForm
    $form.Text = $titol
    $form.Size = New-Object System.Drawing.Size(1180, 760)
    $form.MinimumSize = New-Object System.Drawing.Size(820, 560)
    $form.StartPosition = 'CenterScreen'

    # ---- A dalt: els tipus d'avis, per filtrar -----------------------------
    $top = New-Object System.Windows.Forms.Panel
    $top.Dock = 'Top'; $top.Height = 196
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.AutoSize = $true; $lbl.Location = New-Object System.Drawing.Point(10, 8)
    $lbl.Text = ("Tipus d'av" + [char]0x00ED + "s (marca els que vols veure i exportar):")
    $top.Controls.Add($lbl)
    $clb = New-Object System.Windows.Forms.CheckedListBox
    $clb.Location = New-Object System.Drawing.Point(10, 28); $clb.Size = New-Object System.Drawing.Size(1140, 116)
    $clb.Anchor = 'Top, Left, Right'
    $clb.CheckOnClick = $true; $clb.IntegralHeight = $false
    $clb.MultiColumn = $true; $clb.ColumnWidth = 560
    $top.Controls.Add($clb)
    $chkDesc = New-Object System.Windows.Forms.CheckBox
    $chkDesc.AutoSize = $true; $chkDesc.Location = New-Object System.Drawing.Point(10, 154)
    $top.Controls.Add($chkDesc)
    $lblCompte = New-Object System.Windows.Forms.Label
    $lblCompte.AutoSize = $true
    $lblCompte.ForeColor = [System.Drawing.Color]::FromArgb(90, 90, 90)
    $lblCompte.Location = New-Object System.Drawing.Point(640, 156)
    $top.Controls.Add($lblCompte)

    # ---- La graella (dins d'un panell: _StyleListGrid fa Dock=Fill) --------
    $mig = New-Object System.Windows.Forms.Panel
    $mig.Dock = 'Fill'
    $grid = New-Object System.Windows.Forms.DataGridView
    _StyleListGrid $grid
    $grid.ReadOnly = $true
    $grid.MultiSelect = $true
    foreach ($c in @(@{ H = 'ID GIA'; W = 70 }, @{ H = 'Titular'; W = 190 }, @{ H = ("Tipus d'av" + [char]0x00ED + 's'); W = 200 }, @{ H = "Camp de l'Excel"; W = 200 },
                     @{ H = "Valor a l'Excel"; W = 170 }, @{ H = 'Hi ha de dir'; W = 90 }, @{ H = 'Informe'; W = 220 }, @{ H = 'Data'; W = 80 }, @{ H = 'Detall'; W = 380 }, @{ H = 'Descartat el'; W = 90 })) {
        $col = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
        $col.HeaderText = $c.H; $col.Width = $c.W; $col.SortMode = 'NotSortable'
        [void]$grid.Columns.Add($col)
    }
    $mig.Controls.Add($grid)
    $txtCerca = _AddSearchBox $top 300 151 300 'Cerca:' $null

    # Els tipus marcats. L'ItemCheck salta ABANS del canvi: $st.Canvi el porta.
    $triatsAra = {
        $out = @()
        for ($i = 0; $i -lt $clb.Items.Count; $i++) {
            $m = $clb.GetItemChecked($i)
            if ($null -ne $st.Canvi -and [int]$st.Canvi.I -eq $i) { $m = [bool]$st.Canvi.V }
            if ($m) { $out += $claus[$i] }
        }
        return ,$out
    }.GetNewClosure()

    # La data en que es va descartar cada clau (per a la columna i l'Excel).
    $descEl = {
        $h = @{}
        foreach ($d in @($st.R.Descartats)) { if ($null -ne $d) { $h[[string]$d.Clau] = [string]$d.El } }
        return $h
    }.GetNewClosure()

    # El que es veu ara: els actius i, si es demana, els descartats.
    $visibles = {
        $l = @($st.R.Actius)
        if ($chkDesc.Checked) { $l += @($st.R.Amagats) }
        return ,@(_CxOrdenats $l (& $triatsAra))
    }.GetNewClosure()

    # Les etiquetes de les caselles (amb el recompte) i la de "Mostra els descartats".
    $etiquetes = {
        $cA = _CxComptes @($st.R.Actius)
        $cD = _CxComptes @($st.R.Amagats)
        $st.Loading = $true
        try {
            for ($i = 0; $i -lt $claus.Count; $i++) {
                $k = $claus[$i]
                $t = [string]$grups[$k] + '  (' + [int]$cA[$k] + $(if ([int]$cD[$k] -gt 0) { ' + ' + [int]$cD[$k] + ' descartats' } else { '' }) + ')'
                # Canviar el text d'un element no ha de canviar si es marcat: es
                # desa i es torna a posar.
                if ([string]$clb.Items[$i] -ne $t) { $m = $clb.GetItemChecked($i); $clb.Items[$i] = $t; $clb.SetItemChecked($i, $m) }
            }
        } finally { $st.Loading = $false }
        $chkDesc.Text = ('Mostra els descartats (' + @($st.R.Amagats).Count + ')')
    }.GetNewClosure()

    $fill = {
        if ($st.Loading) { return }
        $grid.Rows.Clear()
        $n = ([string]$txtCerca.Text).Trim().ToLower()
        $desc = & $descEl
        $nf = 0; $gias = @{}
        $vis = & $visibles
        foreach ($a in $vis) {
            $esDesc = $desc.ContainsKey([string]$a.Clau)
            $fila = @([string]$a.Gia, [string]$a.Titular, [string]$curts[[string]$a.Grup], [string]$a.Camp, [string]$a.Valor, [string]$a.Esperat, [string]$a.Informe, [string]$a.Data, [string]$a.Detall, $(if ($esDesc) { _CxDataCurta ([string]$desc[[string]$a.Clau]) } else { '' }))
            if ($n -ne '' -and -not (_TextMatches ($fila -join ' ') $n)) { continue }
            $ix = $grid.Rows.Add($fila)
            $grid.Rows[$ix].Tag = $a
            if ($esDesc) { $grid.Rows[$ix].DefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(150, 150, 150) }
            if ([string]$a.Ruta) { $grid.Rows[$ix].Cells[6].ToolTipText = ("Doble clic per obrir l'informe:`n" + [string]$a.Ruta) }
            $nf++
            $gias[([string]$a.Gia + '|' + [string]$a.Titular)] = $true
        }
        $nAct = @($st.R.Actius).Count
        $lblCompte.Text = ([string]$nf + ' files ' + [char]0x00B7 + ' ' + $gias.Count + ' activitats' + ' ' + [char]0x00B7 + ' ' + $nAct + ' av' + [char]0x00ED + 's pendents' + $(if (@($st.R.Amagats).Count -gt 0) { ' ' + [char]0x00B7 + ' ' + @($st.R.Amagats).Count + ' descartats' } else { '' }))
    }.GetNewClosure()

    foreach ($k in $claus) { $i = $clb.Items.Add([string]$grups[$k]); $clb.SetItemChecked($i, $true) }
    & $etiquetes

    $clb.add_ItemCheck({
        param($s, $e)
        if ($st.Loading) { return }
        $st.Canvi = @{ I = $e.Index; V = ($e.NewValue -eq [System.Windows.Forms.CheckState]::Checked) }
        try { & $fill } finally { $st.Canvi = $null }
    }.GetNewClosure())
    $txtCerca.add_TextChanged({ & $fill }.GetNewClosure())
    $chkDesc.add_CheckedChanged({ & $fill }.GetNewClosure())

    # Doble clic: obre l'informe que fa saltar l'avis.
    $grid.add_CellDoubleClick({
        param($s, $e)
        if ($e.RowIndex -lt 0) { return }
        $a = $s.Rows[$e.RowIndex].Tag
        $ruta = [string]$a.Ruta
        if ([string]::IsNullOrWhiteSpace($ruta) -or -not (Test-Path -LiteralPath $ruta)) {
            [System.Windows.Forms.MessageBox]::Show(("No s'ha trobat l'informe" + $(if ($ruta) { ":`n" + $ruta } else { '.' })), $titol, 'OK', 'Information') | Out-Null
            return
        }
        [void](Open-PerUsuari $ruta)
    }.GetNewClosure())

    # Desa la llista nova de descartats i torna a pintar.
    $desaDesc = {
        param($nous)
        try { Save-CxDescartats @($nous) $descPath } catch {
            [System.Windows.Forms.MessageBox]::Show("No s'han pogut desar:`n" + $_.Exception.Message, $titol, 'OK', 'Error') | Out-Null
            return
        }
        $tots = @(@($st.R.Actius) + @($st.R.Amagats))
        $st.R = _CxFiltraDescartats $tots @($nous)
        & $etiquetes
        & $fill
    }.GetNewClosure()
    $seleccio = { return ,@(@($grid.SelectedRows) | ForEach-Object { $_.Tag } | Where-Object { $null -ne $_ }) }.GetNewClosure()

    # ---- El peu: el criteri i el diagnostic, i els botons ------------------
    $baix = New-Object System.Windows.Forms.Panel
    $baix.Dock = 'Bottom'; $baix.Height = 132
    $tbPeu = New-Object System.Windows.Forms.TextBox
    $tbPeu.Multiline = $true; $tbPeu.ReadOnly = $true; $tbPeu.ScrollBars = 'Vertical'
    $tbPeu.Location = New-Object System.Drawing.Point(10, 4); $tbPeu.Size = New-Object System.Drawing.Size(1140, 76)
    $tbPeu.Anchor = 'Top, Left, Right'
    $tbPeu.BackColor = [System.Drawing.Color]::White
    $tbPeu.Text = $peu
    $baix.Controls.Add($tbPeu)
    $peuB = _AddPeuBotons $form @(
        @{ Nom = 'Tancar'; Text = 'Tancar'; Clic = { $form.Close() }.GetNewClosure() }) @(
        @{ Nom = 'Recup'; Text = 'Recuperar'; Clic = {
            $desc = & $descEl
            $tria = & $seleccio
            $sel = @($tria | Where-Object { $desc.ContainsKey([string]$_.Clau) })
            if ($sel.Count -eq 0) {
                [System.Windows.Forms.MessageBox]::Show(("Marca 'Mostra els descartats' i tria a la llista (en gris) els que vols que tornin a avisar."), $titol, 'OK', 'Information') | Out-Null
                return
            }
            $treu = @($sel | ForEach-Object { [string]$_.Clau })
            & $desaDesc @(@($st.R.Descartats) | Where-Object { $treu -notcontains [string]$_.Clau })
        }.GetNewClosure() },
        # L'usuari (octubre 2026): "si surt un avis i jo considero que esta
        # arreglat per una altra banda he de poder descartar-lo".
        @{ Nom = 'Desc'; Text = 'Descartar'; Clic = {
            $desc = & $descEl
            $tria = & $seleccio
            $sel = @($tria | Where-Object { -not $desc.ContainsKey([string]$_.Clau) })
            if ($sel.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show(("Tria a la llista els av" + [char]0x00ED + "s que ja estan arreglats per una altra banda."), $titol, 'OK', 'Information') | Out-Null; return }
            $ara = (Get-Date).ToString('o')
            & $desaDesc (@($st.R.Descartats) + @($sel | ForEach-Object { @{ Clau = [string]$_.Clau; Text = [string]$_.Text; El = $ara } }))
        }.GetNewClosure() },
        @{ Nom = 'Export'; Text = 'Exportar a Excel'; Estil = 'primari'; Clic = {
            $l = & $visibles
            if ($l.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show(("No hi ha cap av" + [char]0x00ED + "s per exportar amb els tipus marcats."), $titol, 'OK', 'Information') | Out-Null; return }
            $dlg = New-Object System.Windows.Forms.SaveFileDialog
            $dlg.Filter = 'Excel (*.xlsx)|*.xlsx'
            $dlg.FileName = (Get-Date).ToString('yyyy-MM-dd') + '_InfGiaComprovar.xlsx'
            try { $dlg.InitialDirectory = _ResolveOutputDir } catch { }
            if ($dlg.ShowDialog() -ne 'OK') { return }
            try {
                [void](Export-CxAvisos $dlg.FileName $l (& $descEl))
                [void](Open-PerUsuari $dlg.FileName)
            } catch { [System.Windows.Forms.MessageBox]::Show("No s'ha pogut exportar:`n" + $_.Exception.Message, $titol, 'OK', 'Error') | Out-Null }
        }.GetNewClosure() }) 84 $baix
    $tt = New-Object System.Windows.Forms.ToolTip
    $tt.SetToolTip($peuB.Desc, ("Els av" + [char]0x00ED + "s triats no tornaran a sortir (fins que en surti un de nou per a aquella activitat)."))
    $tt.SetToolTip($peuB.Recup, ("Els descartats triats (en gris) tornen a avisar."))
    $tt.SetToolTip($peuB.Export, ("Un Excel amb el que es veu a la llista (els tipus marcats i, si es mostren, els descartats)."))

    # L'ordre compta (Dock): el que s'afegeix l'ultim es col·loca el primer.
    $form.Controls.Add($mig)
    $form.Controls.Add($top)
    $form.Controls.Add($baix)
    [void](_AddBrandHeader $form $titol ("Precintes i visites d'inspecci" + [char]0x00F3 + " dels informes que no consten al GIA " + [char]0x00B7 + ' ' + $fileName) 56)
    _AjustaFinestraAPantalla $form
    & $fill
    [void]$form.ShowDialog()
    $form.Dispose()
}

# ----------------------------------------------------------------------------
# Punt d'entrada (menu, fila GIA). Avisos de la base d'informes contra l'Excel
# (precintes i visites).
#
# Aqui hi havia un _SaveRunTimestamp que escrivia 'comprovat_el' a
# comprovar-excel-state.json. Es va treure: el segell d'"ultima execucio" del
# menu el porta un SOL registre per a totes les eines (_MarcaEinaUsada),
# apuntat des del despatxador.
# ----------------------------------------------------------------------------
function Invoke-ComprovarExcel {
    $titol = (_CxNomEina)
    $outPath = Get-InformesDbPath
    if (-not (Test-Path -LiteralPath $outPath)) {
        [System.Windows.Forms.MessageBox]::Show(
            "Encara no hi ha cap base d'informes.`n`nExecuta primer 'Actualitzar base'.",
            $titol, 'OK', 'Information') | Out-Null
        return
    }
    try {
        $db = Read-JsonFile $outPath
    } catch {
        [System.Windows.Forms.MessageBox]::Show("No s'ha pogut llegir la base d'informes:`n$($_.Exception.Message)", $titol, 'OK', 'Error') | Out-Null
        return
    }
    $res = _ReadExcelCampInfoPerGia
    if (-not $res.Ok) {
        [System.Windows.Forms.MessageBox]::Show("No s'ha pogut llegir l'Excel:`n$($res.Error)", $titol, 'OK', 'Error') | Out-Null
        return
    }
    $avisos = @(Get-ComprovacioExcelAvisos $db $res)
    $descPath = _CxDescartatsPath
    $r = _CxFiltraDescartats $avisos @(Read-CxDescartats $descPath)
    # Els descartats que ja no surten es treuen del fitxer (vegeu _CxFiltraDescartats).
    try { if ($descPath -and (Test-Path -LiteralPath $descPath)) { Save-CxDescartats @($r.Descartats) $descPath } } catch { }
    Show-CxFinestra $r (_CxPeu $db $res) $descPath ([string]$res.File)
}
