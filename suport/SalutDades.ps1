#requires -Version 5.1
<#
  SalutDades.ps1 - El correu al departament de SALUT: les DADES.

  L'usuari (desembre 2026): un correu amb la fulla "Salut" de la base
  d'activitats i, des de l'ultim correu, les noves altes, els canvis de nom i les
  baixes. La fulla Salut porta TOTES les activitats: les de Salut son les que
  tenen "Si" a la columna "Salut" (l'usuari, 22/12/2026). Segons ell:
    alta          un ID que abans no hi era;
    canvi de nom  nomes el TITULAR (rao social);
    baixa         l'ID ja no hi es (el GIA no exporta les donades de baixa).
  Una activitat tambe pot passar de "No" a "Si" (o al reves) sense ser alta ni
  baixa al GIA: la columna "Motiu" ho distingeix.

  AMB QUE ES COMPARA. En enviar es desa una FOTO de la base d'aquell dia
  (local\salut\ultim-correu.json: el que cal comparar i prou). Una foto i no
  l'Excel: dels Excels nomes se'n guarden 10 i una copia per setmana, i el del dia
  del correu podria no ser-hi. Si encara no hi ha cap correu, la base de fa el
  temps que digui la programacio de l'automatisme (Find-BaseExcelDeData).

  Porta dades personals: tot es queda a local\, mai al GitHub.
  NOMES DEFINEIX FUNCIONS.
#>

function _SalutDir { try { return [string](Get-LocalSubdir $RepoRoot 'Salut') } catch { return '' } }
function _SalutFotoPath { $d = _SalutDir; if ($d) { return [string](Join-Path $d 'ultim-correu.json') }; return '' }

# ELS CAMPS DE L'ADRECA de la fulla Estes, cadascun a la seva columna (l'usuari,
# 22/12/2026: "no posis columnes que no existeixen com ADRECA").
$Script:SalutAdreca = [ordered]@{
    VIA = 'Emp. Tipus via'; CARRER = 'Emp. Carrer'; NUMERO = ('Emp. N' + [char]0x00FA + 'mero'); LLETRA = 'Emp. Lletra'; BLOC = 'Emp. Bloc'
    LOCAL = ('Emp. N' + [char]0x00BA + ' Local'); ESCALA = 'Emp. Escala'; PIS = 'Emp. Pis'; PORTA = 'Emp. Porta'
}
# Els que hi ha a la base, en el seu ordre: clau -> la capcalera tal com es. PURA.
function _SalutAdrecaDe($headers) {
    $out = [ordered]@{}
    foreach ($x in @(@($Script:SalutAdreca.Keys) | ForEach-Object {
        $i = Find-HeaderColumn $headers $Script:SalutAdreca[$_]
        if ($i -eq 0 -and $_ -eq 'LOCAL') { $i = Find-HeaderColumn $headers 'Emp. N Local' }
        [pscustomobject]@{ Clau = $_; I = $i }
    } | Where-Object { $_.I -gt 0 } | Sort-Object I)) { $out[[string]$x.Clau] = [string]$headers[$x.I - 1] }
    return $out
}

# De les dues fulles d'un llibre, el que cal comparar:
#   @{ Acts = ordered ID -> @{ Id; Expedient; Titular; Nom; Emp (clau -> valor); Activitat; Registre }
#      Gia = @{ ID -> $true } (tots els de la fulla Estes); Adreca = _SalutAdrecaDe }
# Llanca si no hi ha la fulla, la columna de l'ID o cap activitat: una base mal
# llegida diria que TOT s'ha donat de baixa. PURA.
function Get-SalutDeLlibre($llibre) {
    $ms = Get-FullaLlibre $llibre 'salut'
    if ($null -eq $ms) { throw ("L'Excel d'activitats no t" + [char]0x00E9 + " la fulla 'Salut'. Fulles: " + (@($llibre.Noms) -join ', ')) }
    $me = Get-FullaLlibre $llibre 'estes'
    if ($null -eq $me) { throw ("L'Excel d'activitats no t" + [char]0x00E9 + " la fulla 'Est" + [char]0x00E8 + "s'.") }
    $llegeix = {
        param($m)
        $h = _HeadersDeFila1 $m $m.GetLength(1)
        $c = Get-ColumnesActivitat $h
        $c.EXP = Get-ColumnaEstes $h 'EXP'; $c.REG = Get-ColumnaEstes $h 'REG_DATA'
        $c.NOM = _ColumnaPelNom $h 'Nom comercial activitat' @('nom comercial')
        $emp = @{}; foreach ($k in @($Script:SalutAdreca.Keys)) { $emp[$k] = 0 }
        $adr = _SalutAdrecaDe $h
        foreach ($k in @($adr.Keys)) { $emp[$k] = Find-HeaderColumn $h $adr[$k] }
        $c.EMP = $emp
        return @{ H = $h; C = $c; Adreca = $adr }
    }
    $s = & $llegeix $ms; $e = & $llegeix $me
    if ([int]$s.C.ID -le 0) { throw "A la fulla 'Salut' no hi ha la columna 'ID Activitat'. Comprova si el GIA li ha canviat el nom." }
    # Exacta: "Observacions Salut" i altres tambe porten la paraula.
    $iSi = Find-HeaderColumn $s.H 'Salut'
    if ($iSi -le 0) { throw "A la fulla 'Salut' no hi ha la columna 'Salut' (Si / No). Comprova si el GIA li ha canviat el nom." }
    Assert-ColumnesExcel ([ordered]@{ 'ID Activitat' = $e.C.ID; ('Ra' + [char]0x00F3 + ' social') = $e.C.TITULAR })
    $fitxa = {
        param($m, [int]$r, $c)
        $v = { param([int]$i) if ($i -le 0 -or $null -eq $m[$r, $i]) { '' } else { (_SalutText $m[$r, $i]) } }
        $emp = @{}; foreach ($k in @($c.EMP.Keys)) { $emp[$k] = (& $v $c.EMP[$k]) }
        return @{ Expedient = (& $v $c.EXP); Titular = (& $v $c.TITULAR); Nom = (& $v $c.NOM); Emp = $emp; Activitat = (& $v $c.ACTIVITAT); Registre = (& $v $c.REG) }
    }
    $gia = @{}
    for ($r = 2; $r -le $me.GetLength(0); $r++) { $id = Get-IdDeCella $me[$r, $e.C.ID]; if ($id -ne '' -and -not $gia.ContainsKey($id)) { $gia[$id] = $r } }
    $acts = [ordered]@{}
    for ($r = 2; $r -le $ms.GetLength(0); $r++) {
        $id = Get-IdDeCella $ms[$r, $s.C.ID]
        if ($id -eq '' -or -not (_SalutEsSi $ms[$r, $iSi])) { continue }
        if ($acts.Contains($id)) { continue }
        # Les dades, de la fulla Estes, que es la que te segur les columnes.
        $f = if ($gia.ContainsKey($id)) { & $fitxa $me $gia[$id] $e.C } else { & $fitxa $ms $r $s.C }
        $f.Id = $id
        $acts[$id] = $f
    }
    if ($acts.Count -eq 0) { throw "La fulla 'Salut' de l'Excel d'activitats no t$([char]0x00E9) cap activitat amb 'S$([char]0x00ED)' a la columna 'Salut'." }
    return @{ Acts = $acts; Gia = $gia; Adreca = $e.Adreca }
}
function _SalutEsSi($v) { return ((_NormalitzaText $v) -eq 'si') }

# LES FILES de la fulla Salut que no hi han d'anar (sense "Si"), en blocs
# "primera:ultima" i DE BAIX A DALT: esborrar un bloc no mou els que queden.
# $primera: la fila del full on comenca la matriu. PURA.
function Get-SalutBlocsFora($m, [int]$primera = 1) {
    $h = _HeadersDeFila1 $m $m.GetLength(1)
    $iSi = Find-HeaderColumn $h 'Salut'; $iId = (Get-ColumnesActivitat $h).ID
    if ($iSi -le 0 -or $iId -le 0) { throw "A la fulla 'Salut' no hi ha la columna 'Salut' o 'ID Activitat'." }
    $out = New-Object System.Collections.Generic.List[string]
    $fi = 0
    for ($r = $m.GetLength(0); $r -ge 1; $r--) {
        $fora = ($r -ge 2) -and ((Get-IdDeCella $m[$r, $iId]) -eq '' -or -not (_SalutEsSi $m[$r, $iSi]))
        if ($fora) { if ($fi -eq 0) { $fi = $r }; continue }
        if ($fi -ne 0) { $out.Add([string]($r + $primera) + ':' + [string]($fi + $primera - 1)); $fi = 0 }
    }
    return $out.ToArray()
}

# Una cel.la com a text: les dates del GIA ("2026-01-02 00:00:00.0") com a
# dd/MM/aaaa i els numeros sense dependre de l'idioma del Windows. PURA.
function _SalutText($v) {
    if ($null -eq $v) { return '' }
    if ($v -is [double]) { return $v.ToString('0.##########', [System.Globalization.CultureInfo]::InvariantCulture) }
    $t = ([string]$v).Trim()
    if ($t -match '^(\d{4})-(\d\d)-(\d\d) \d\d:\d\d:\d\d(\.\d+)?$') { return ($Matches[3] + '/' + $Matches[2] + '/' + $Matches[1]) }
    return $t
}

# El titular per comparar: "BAR PROVA, S.L." i "Bar Prova SL" son el mateix. PURA.
function _SalutNomClau([string]$t) { return ((_NormalitzaText $t) -replace '[^a-z0-9]', '') }

# LA COMPARACIO. $abans i $ara: @{ Acts; Gia }. $abans pot ser $null (no hi ha res
# amb que comparar): tot buit. Torna @{ Altes; Canvis; Baixes }. PURA.
function Compare-Salut($abans, $ara) {
    $al = New-Object System.Collections.ArrayList; $ca = New-Object System.Collections.ArrayList; $ba = New-Object System.Collections.ArrayList
    if ($null -ne $abans) {
        foreach ($id in @($ara.Acts.Keys)) {
            $a = $ara.Acts[[string]$id]
            if (-not $abans.Acts.Contains([string]$id)) {
                $motiu = if ($abans.Gia.ContainsKey([string]$id)) { 'Ja era al GIA; ara consta com a activitat de Salut' } else { 'Nova al GIA' }
                [void]$al.Add(@{ A = $a; Motiu = $motiu })
            } else {
                $v = $abans.Acts[[string]$id]
                if ((_SalutNomClau $v.Titular) -ne (_SalutNomClau $a.Titular)) { [void]$ca.Add(@{ A = $a; Abans = [string]$v.Titular }) }
            }
        }
        foreach ($id in @($abans.Acts.Keys)) {
            if ($ara.Acts.Contains([string]$id)) { continue }
            $motiu = if ($ara.Gia.ContainsKey([string]$id)) { 'Continua al GIA; ja no consta com a activitat de Salut' } else { 'Baixa al GIA' }
            [void]$ba.Add(@{ A = $abans.Acts[[string]$id]; Motiu = $motiu })
        }
    }
    return @{ Altes = $al.ToArray(); Canvis = $ca.ToArray(); Baixes = $ba.ToArray() }
}

# Una base a mig exportar donaria una allau de baixes falses, i el correu va a un
# altre departament. PURA: el motiu o ''.
function Get-SalutSospita($dif, $abans) {
    if ($null -eq $abans) { return '' }
    $n = @($dif.Baixes).Count; $t = @($abans.Acts.Keys).Count
    if ($n -le 20 -or $n -le ($t * 0.2)) { return '' }
    return ("surten " + $n + " baixes de " + $t + " activitats: potser l'Excel del GIA s'ha exportat incomplet")
}

# LA FOTO de l'ultim correu. Read- torna @{ Enviat; Base; Acts; Gia; NomesSi }, o $null si
# no n'hi ha cap. Si hi es i no es pot llegir, LLANCA: comparar amb una altra data
# enviaria altes repetides o se'n deixaria.
function Read-SalutFoto([string]$path = '') {
    if (-not $path) { $path = _SalutFotoPath }
    if (-not $path) { return $null }
    $o = Read-JsonFileStrict $path
    if ($null -eq $o) { return $null }
    $acts = [ordered]@{}; $gia = @{}
    foreach ($a in @($o.activitats)) {
        if ($null -eq $a) { continue }
        # Les primeres fotos portaven l'adreca sencera en un sol text.
        $emp = if ($a.PSObject.Properties['emp']) { ConvertTo-Mapa $a.emp } else { @{ CARRER = [string]$a.adreca } }
        $acts[[string]$a.id] = @{ Id = [string]$a.id; Expedient = [string]$a.expedient; Titular = [string]$a.titular; Nom = [string]$a.nom; Emp = $emp; Activitat = [string]$a.activitat; Registre = [string]$a.registre }
    }
    foreach ($i in @($o.gia)) { $gia[[string]$i] = $true }
    $d = [datetime]::MinValue
    if (-not [datetime]::TryParse([string](Read-JsonIso $o.enviat_el), [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::RoundtripKind, [ref]$d) -or $acts.Count -eq 0) { throw ("El registre de l'" + [char]0x00FA + "ltim correu de Salut no " + [char]0x00E9 + "s bo: " + $path) }
    # Les fotos d'abans del 23/12/2026 portaven TAMBE les que no son de Salut.
    return @{ Enviat = $d; Base = [string]$o.base; Acts = $acts; Gia = $gia; NomesSi = [bool]$o.nomes_si }
}
function Save-SalutFoto($ara, [string]$base, [datetime]$quan, [string]$path = '') {
    if (-not $path) { $path = _SalutFotoPath }
    if (-not $path) { throw 'No hi ha carpeta local.' }
    $dir = Split-Path -Parent $path
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    Write-JsonFile $path ([ordered]@{
        enviat_el = $quan.ToString('o'); base = $base; nomes_si = $true
        activitats = @(@($ara.Acts.Values) | ForEach-Object { [ordered]@{ id = $_.Id; expedient = $_.Expedient; titular = $_.Titular; nom = $_.Nom; emp = $_.Emp; activitat = $_.Activitat; registre = $_.Registre } })
        gia = @(@($ara.Gia.Keys) | Sort-Object)
    }) 5
}

# El dia de fa "una programacio" (2 setmanes, 10 dies...). PURA.
function _SalutObjectiu([datetime]$ara, $p) {
    switch ([string]$p.Unitat) {
        'setmanes' { return $ara.AddDays(-7 * [int]$p.Cada) }
        'hores'    { return $ara.AddHours(-1 * [int]$p.Cada) }
    }
    return $ara.AddDays(-1 * [int]$p.Cada)
}

# LES FULLES que calcula el programa (la de Salut es una copia de la base).
# Orig: la columna de la base de la qual cada una agafa el FORMAT ('' = cap).
# Els NOMS son els de la base. $adreca: _SalutAdrecaDe. $dif: Compare-Salut; $desde: el text de la referencia. PURA.
function Get-SalutFulles($dif, [string]$desde, $adreca) {
    $rao = 'Ra' + [char]0x00F3 + ' social'
    $kAdr = @($adreca.Keys)
    $nAdr = @($kAdr | ForEach-Object { [string]$adreca[$_] })
    $cap = @('ID Activitat', ('N' + [char]0x00FA + 'm. expedient'), $rao, 'Nom comercial activitat') + $nAdr + @('Activitat principal', 'Data registre entrada')
    $amples = @(12, 18, 38, 30) + @($nAdr | ForEach-Object { 12 }) + @(34, 14)
    $base = { param($a) @($a.Id, $a.Expedient, $a.Titular, $a.Nom) + @($kAdr | ForEach-Object { [string]$a.Emp[$_] }) + @($a.Activitat, $a.Registre) }
    $res = { param($files, $n) if (@($files).Count -gt 0) { return ,@($files) }; $t = if ($desde) { 'Cap des del ' + $desde } else { 'No hi ha cap base anterior per comparar' }; return ,@(, (@($t) + @('') * ($n - 1))) }
    $n = $cap.Count
    $fA = & $res @($dif.Altes | ForEach-Object { , @((& $base $_.A) + @($_.Motiu)) }) ($n + 1)
    $fB = & $res @($dif.Baixes | ForEach-Object { , @((& $base $_.A) + @($_.Motiu)) }) ($n + 1)
    # Els canvis: les mateixes columnes i, davant de la rao social, l'anterior.
    $fC = & $res @($dif.Canvis | ForEach-Object { $x = & $base $_.A; , @($x[0..1] + @($_.Abans) + $x[2..($n - 1)]) }) ($n + 1)
    $capM = [string[]]($cap + @('Motiu')); $origM = [string[]]($cap + @('')); $amM = [int[]]($amples + @(48))
    return @(
        @{ Nom = 'Noves altes'; Cap = $capM; Orig = $origM; Files = $fA; Amples = $amM }
        @{ Nom = 'Canvis de nom'; Cap = [string[]]($cap[0..1] + @($rao + ' anterior') + $cap[2..($n - 1)]); Orig = [string[]]($cap[0..1] + @($rao) + $cap[2..($n - 1)]); Files = $fC; Amples = [int[]]($amples[0..1] + @(38) + $amples[2..($n - 1)]) }
        @{ Nom = 'Baixes'; Cap = $capM; Orig = $origM; Files = $fB; Amples = $amM }
    )
}

# TOT, sense finestra (el boto, l'automatic i la prova): llegeix la base d'avui,
# troba amb que comparar i calcula. Torna @{ Ok; Error; Ara; Dif; Desde ('' = res
# per comparar); Origen; Sospita; Resum }.
function Get-SalutResultat {
    try {
        $latest = Find-LatestActivitatsExcel
        if ($null -eq $latest) { throw "No s'ha trobat cap Excel d'activitats." }
        $ara = Get-SalutDeLlibre (Get-LlibreExcel $latest.File)
        $abans = Read-SalutFoto; $desde = ''
        if ($null -ne $abans) { $desde = $abans.Enviat.ToString('dd/MM/yyyy') }
        $dies = @((_SalutObjectiu (Get-Date) (Get-ProgramacioAuto 'salut')), $latest.Date)
        # Una foto de les d'abans no diu quines eren de Salut: la base d'aquell dia.
        if ($null -ne $abans -and -not $abans.NomesSi) { $dies = @($abans.Enviat, $latest.Date.AddDays(1)); $abans = $null; $desde = '' }
        if ($null -eq $abans) {
            $dirs = @($LocalActivitatsDir, $ActivitatsDir, (Get-LocalSubdir $RepoRoot 'CopiesBase'))
            $v = Find-BaseExcelDeData $dirs $dies[0] $dies[1]
            if ($null -ne $v) { $abans = Get-SalutDeLlibre (Read-LlibreExcelDirecte $v.File); $desde = $v.Date.ToString('dd/MM/yyyy') }
        }
        $dif = Compare-Salut $abans $ara
        $resum = [ordered]@{ 'Activitats de Salut' = $ara.Acts.Count }
        if ($desde) { $resum['Noves altes'] = @($dif.Altes).Count; $resum['Canvis de nom'] = @($dif.Canvis).Count; $resum['Baixes'] = @($dif.Baixes).Count }
        return @{ Ok = $true; Error = ''; Ara = $ara; Dif = $dif; Desde = $desde; Origen = [string]$latest.File.Name; Fitxer = $latest.File; Sospita = (Get-SalutSospita $dif $abans); Resum = $resum }
    } catch { return @{ Ok = $false; Error = [string]$_.Exception.Message } }
}
