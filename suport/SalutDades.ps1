#requires -Version 5.1
<#
  SalutDades.ps1 - El correu al departament de SALUT: les DADES.

  L'usuari (desembre 2026): un correu amb la fulla "Salut" de la base
  d'activitats i, des de l'ultim correu, les noves altes, els canvis de nom i les
  baixes. La fulla Salut nomes porta les activitats que el GIA considera de Salut
  (restauracio, supermercats, tatuatges, centres sanitaris...). Segons ell:
    alta          un ID que abans no hi era;
    canvi de nom  nomes el TITULAR (rao social);
    baixa         l'ID ja no hi es (el GIA no exporta les donades de baixa).
  Una activitat tambe pot entrar o sortir de la fulla sense ser alta ni baixa al
  GIA (canvia de classificacio): la columna "Motiu" ho distingeix.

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

# De les dues fulles d'un llibre, el que cal comparar:
#   @{ Acts = ordered ID -> @{ Id; Expedient; Titular; Nom; Adreca; Activitat; Registre }
#      Gia = @{ ID -> $true } (tots els de la fulla Estes); Cap; Files (fulla Salut) }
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
        return @{ H = $h; C = $c }
    }
    $s = & $llegeix $ms; $e = & $llegeix $me
    if ([int]$s.C.ID -le 0) { throw "A la fulla 'Salut' no hi ha la columna 'ID Activitat'. Comprova si el GIA li ha canviat el nom." }
    Assert-ColumnesExcel ([ordered]@{ 'ID Activitat' = $e.C.ID; ('Ra' + [char]0x00F3 + ' social') = $e.C.TITULAR })
    $fitxa = {
        param($m, [int]$r, $c)
        $v = { param([int]$i) if ($i -le 0 -or $null -eq $m[$r, $i]) { '' } else { (_SalutText $m[$r, $i]) } }
        $adr = @(@($c.TIPUS_VIA, $c.CARRER, $c.NUMERO, $c.LLETRA, $c.PIS, $c.PORTA) | ForEach-Object { & $v $_ } | Where-Object { $_ -ne '' }) -join ' '
        return @{ Expedient = (& $v $c.EXP); Titular = (& $v $c.TITULAR); Nom = (& $v $c.NOM); Adreca = $adr; Activitat = (& $v $c.ACTIVITAT); Registre = (& $v $c.REG) }
    }
    $gia = @{}
    for ($r = 2; $r -le $me.GetLength(0); $r++) { $id = Get-IdDeCella $me[$r, $e.C.ID]; if ($id -ne '' -and -not $gia.ContainsKey($id)) { $gia[$id] = $r } }
    $acts = [ordered]@{}; $files = New-Object System.Collections.ArrayList
    $nc = $ms.GetLength(1)
    for ($r = 2; $r -le $ms.GetLength(0); $r++) {
        $id = Get-IdDeCella $ms[$r, $s.C.ID]
        if ($id -eq '') { continue }
        [void]$files.Add(@(for ($c = 1; $c -le $nc; $c++) { _SalutText $ms[$r, $c] }))
        if ($acts.Contains($id)) { continue }
        # Les dades, de la fulla Estes, que es la que te segur les columnes.
        $f = if ($gia.ContainsKey($id)) { & $fitxa $me $gia[$id] $e.C } else { & $fitxa $ms $r $s.C }
        $f.Id = $id
        $acts[$id] = $f
    }
    if ($acts.Count -eq 0) { throw "La fulla 'Salut' de l'Excel d'activitats no t$([char]0x00E9) cap activitat." }
    return @{ Acts = $acts; Gia = $gia; Cap = [string[]]$s.H; Files = $files.ToArray() }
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

# LA FOTO de l'ultim correu. Read- torna @{ Enviat; Base; Acts; Gia }, o $null si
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
        $acts[[string]$a.id] = @{ Id = [string]$a.id; Expedient = [string]$a.expedient; Titular = [string]$a.titular; Nom = [string]$a.nom; Adreca = [string]$a.adreca; Activitat = [string]$a.activitat; Registre = [string]$a.registre }
    }
    foreach ($i in @($o.gia)) { $gia[[string]$i] = $true }
    $d = [datetime]::MinValue
    if (-not [datetime]::TryParse([string](Read-JsonIso $o.enviat_el), [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::RoundtripKind, [ref]$d) -or $acts.Count -eq 0) { throw ("El registre de l'" + [char]0x00FA + "ltim correu de Salut no " + [char]0x00E9 + "s bo: " + $path) }
    return @{ Enviat = $d; Base = [string]$o.base; Acts = $acts; Gia = $gia }
}
function Save-SalutFoto($ara, [string]$base, [datetime]$quan, [string]$path = '') {
    if (-not $path) { $path = _SalutFotoPath }
    if (-not $path) { throw 'No hi ha carpeta local.' }
    $dir = Split-Path -Parent $path
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    Write-JsonFile $path ([ordered]@{
        enviat_el = $quan.ToString('o'); base = $base
        activitats = @(@($ara.Acts.Values) | ForEach-Object { [ordered]@{ id = $_.Id; expedient = $_.Expedient; titular = $_.Titular; nom = $_.Nom; adreca = $_.Adreca; activitat = $_.Activitat; registre = $_.Registre } })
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

# LES FULLES de l'Excel. $dif: Compare-Salut; $desde: el text de la referencia. PURA.
function Get-SalutFulles($ara, $dif, [string]$desde) {
    $o = [string][char]0x00F3
    $cap = @('ID Activitat', ('N' + [char]0x00FA + 'm. expedient'), 'Titular', 'Nom comercial', ('Adre' + [char]0x00E7 + 'a'), 'Activitat', 'Data registre')
    $amples = [int[]]@(12, 18, 38, 30, 38, 34, 14)
    $base = { param($a) @($a.Id, $a.Expedient, $a.Titular, $a.Nom, $a.Adreca, $a.Activitat, $a.Registre) }
    $res = { param($files, $n) if (@($files).Count -gt 0) { return ,@($files) }; $t = if ($desde) { 'Cap des del ' + $desde } else { 'No hi ha cap base anterior per comparar' }; return ,@(, (@($t) + @('') * ($n - 1))) }
    $fA = & $res @($dif.Altes | ForEach-Object { , @((& $base $_.A) + @($_.Motiu)) }) 8
    $fB = & $res @($dif.Baixes | ForEach-Object { , @((& $base $_.A) + @($_.Motiu)) }) 8
    $fC = & $res @($dif.Canvis | ForEach-Object { $x = & $base $_.A; , @($x[0], $x[1], $_.Abans, $x[2], $x[3], $x[4], $x[5]) }) 7
    $amS = [int[]]@(for ($c = 0; $c -lt $ara.Cap.Count; $c++) {
        $m = ([string]$ara.Cap[$c]).Length
        foreach ($f in @($ara.Files | Select-Object -First 300)) { $l = ([string]$f[$c]).Length; if ($l -gt $m) { $m = $l } }
        [math]::Min(45, [math]::Max(9, $m + 2))
    })
    return @(
        @{ Nom = 'Salut'; Cap = $ara.Cap; Files = $ara.Files; Amples = $amS }
        @{ Nom = 'Noves altes'; Cap = [string[]]($cap + @('Motiu')); Files = $fA; Amples = [int[]]($amples + @(48)) }
        @{ Nom = 'Canvis de nom'; Cap = [string[]]@($cap[0], $cap[1], 'Titular anterior', 'Titular actual', $cap[3], $cap[4], $cap[5]); Files = $fC; Amples = [int[]]@(12, 18, 38, 38, 30, 38, 34) }
        @{ Nom = 'Baixes'; Cap = [string[]]($cap + @('Motiu')); Files = $fB; Amples = [int[]]($amples + @(48)) }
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
        else {
            $dirs = @($LocalActivitatsDir, $ActivitatsDir, (Get-LocalSubdir $RepoRoot 'CopiesBase'))
            $v = Find-BaseExcelDeData $dirs (_SalutObjectiu (Get-Date) (Get-ProgramacioAuto 'salut')) $latest.Date
            if ($null -ne $v) { $abans = Get-SalutDeLlibre (Read-LlibreExcelDirecte $v.File); $desde = $v.Date.ToString('dd/MM/yyyy') }
        }
        $dif = Compare-Salut $abans $ara
        $resum = [ordered]@{ 'Activitats de Salut' = $ara.Acts.Count }
        if ($desde) { $resum['Noves altes'] = @($dif.Altes).Count; $resum['Canvis de nom'] = @($dif.Canvis).Count; $resum['Baixes'] = @($dif.Baixes).Count }
        return @{ Ok = $true; Error = ''; Ara = $ara; Dif = $dif; Desde = $desde; Origen = [string]$latest.File.Name; Sospita = (Get-SalutSospita $dif $abans); Resum = $resum }
    } catch { return @{ Ok = $false; Error = [string]$_.Exception.Message } }
}

# Desa l'Excel a local\salut. Torna la ruta.
function New-SalutExcel($res, [string]$dir = '', [datetime]$data = (Get-Date)) {
    if (-not $dir) { $dir = _SalutDir }
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $p = [string](_GetUniqueOutputPath $dir ($data.ToString('yyyy-MM-dd') + '_Salut.xlsx'))
    [System.IO.File]::WriteAllBytes($p, (_XlsxLlibreBytes @(Get-SalutFulles $res.Ara $res.Dif ([string]$res.Desde))))
    return $p
}
