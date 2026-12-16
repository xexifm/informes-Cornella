#requires -Version 5.1
<#
.SYNOPSIS
  LA MEMORIA CAU DEL PROGRAMA: el que ja s'ha calculat no es torna a calcular
  mentre les fonts d'on surt no canvien.

.DESCRIPTION
  L'usuari (desembre 2026): "hi ha moltes eines del programa (per exemple Excel
  Errors) que cada vegada que s'obren tarden molt en carregar [...] que es
  carregui cada vegada que hi ha algun canvi en alguna font de dades de la que
  depen l'eina", i despres: "fes-ho de manera optima perque hi hagi les menys
  transformacions de dades possibles i es pugui reaprofitar per tot el programa
  sense duplicitats".

  DUES PECES, i nomes aquestes dues, per a tot el programa:

  1. L'EMPREMTA de les fonts (Get-EmpremtaFonts): ruta, mida i data de
     modificacio de cada fitxer d'on surt una cosa. Si l'empremta es la mateixa,
     el que es va calcular amb aquelles fonts encara val. Hi entra tambe, si es
     vol, l'empremta del PROGRAMA (Get-EmpremtaCodi): un resultat calculat amb
     una versio vella de les regles no val despres d'un Actualitzar.bat.

  2. EL DESAT D'UN RESULTAT amb la seva empremta (Read-ResultatDesat /
     Save-ResultatDesat), a %LOCALAPPDATA%\InformesCornella\memoria-cau\.

  Qui les fa servir:
    - La COPIA DE L'EXCEL (Excel.ps1, Get-LlibreExcel): totes les eines que
      llegeixen l'Excel d'activitats o d'establiments passen per
      Read-FullaEstesa, i aquesta llegeix la copia en lloc d'obrir l'Excel.
    - Els resultats que costen de calcular: la base d'activitats per ID GIA
      (Activitats.ps1), l'Excel Errors, l'Inf -> GIA Comprovar, Controls
      periodics i el Pla de verificacio (aquests dos, amb dates: la TAULA
      DESADA, ConvertTo-/ConvertFrom-TaulaDesada).

  NO VA A local\ (es a la unitat de xarxa) NI AL REPOSITORI: hi ha noms,
  adreces i contactes dels titulars. %LOCALAPPDATA% es el perfil de l'usuari
  al PC, com la resta d'estat d'usuari.

.NOTES
  NOMES DEFINEIX FUNCIONS (i dues variables): la carreguen els dos processos,
  el programa (Motor.ps1) i el de rutes (rutes/Ruta.ps1), abans d'Excel.ps1.
#>

# La carpeta del codi, per a l'empremta del programa. $PSScriptRoot es la
# carpeta d'AQUEST fitxer (suport\), el carregui qui el carregui.
$Script:MemoriaCauSuport = $PSScriptRoot

# ----------------------------------------------------------------------------
# L'EMPREMTA
# ----------------------------------------------------------------------------
# L'empremta d'una llista de fonts (FileInfo o rutes). Un fitxer que no hi es
# compta com a "no hi es" (si despres apareix, l'empremta canvia). '' si
# alguna font no te ni ruta ni mida ni data (els dobles de les proves): llavors
# no es desa ni es llegeix res. PURA llevat de mirar el disc.
function Get-EmpremtaFonts($fonts) {
    $parts = New-Object System.Collections.Generic.List[string]
    foreach ($f in @($fonts)) {
        if ($null -eq $f) { continue }
        if ($f -is [string]) {
            if ([string]::IsNullOrWhiteSpace($f)) { continue }
            $fi = $null
            try { if (Test-Path -LiteralPath $f -PathType Leaf) { $fi = Get-Item -LiteralPath $f } } catch { $fi = $null }
            if ($null -eq $fi) { $parts.Add($f + '|-'); continue }
            $f = $fi
        }
        try {
            $len = $f.Length; $t = $f.LastWriteTimeUtc; $nom = [string]$f.FullName
            if ($null -eq $len -or -not ($t -is [datetime]) -or $nom -eq '') { return '' }
            $parts.Add(('{0}|{1}|{2}' -f $nom, [int64]$len, $t.Ticks))
        } catch { return '' }
    }
    return ($parts -join ';')
}

# L'empremta de l'EXCEL d'on es llegeix (la font principal): nomes si es un
# fitxer de debo que hi es. Un Excel que no existeix no es pot llegir, o sigui
# que no hi ha res a desar ni a reaprofitar (a les proves, un nom de mentida en
# text tornava un resultat desat per una prova anterior). '' = no es desa res.
function Get-EmpremtaExcel($file) {
    if (-not ($file -is [System.IO.FileInfo])) { return '' }
    try { if (-not $file.Exists) { return '' } } catch { return '' }
    return (Get-EmpremtaFonts @($file))
}

# L'empremta del PROGRAMA: els .ps1 de suport\ (nom, mida i data). Es calcula
# un sol cop per proces: el codi no canvia mentre corre.
function Get-EmpremtaCodi {
    if ($Script:EmpremtaCodi) { return $Script:EmpremtaCodi }
    $e = ''
    try {
        $fs = @(Get-ChildItem -LiteralPath $Script:MemoriaCauSuport -Filter '*.ps1' -File -ErrorAction Stop | Sort-Object Name)
        $sha = [System.Security.Cryptography.SHA1]::Create()
        try {
            $txt = ($fs | ForEach-Object { $_.Name + '|' + $_.Length + '|' + $_.LastWriteTimeUtc.Ticks }) -join ';'
            $e = [System.BitConverter]::ToString($sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($txt))).Replace('-', '')
        } finally { $sha.Dispose() }
    } catch { $e = '' }
    $Script:EmpremtaCodi = $e
    return $e
}

# ----------------------------------------------------------------------------
# ON ES DESA
# ----------------------------------------------------------------------------
# '' = no es desa res (sense %LOCALAPPDATA%). Les proves hi posen una carpeta
# propia amb $Script:MemoriaCauDir.
function _MemoriaCauDir {
    if ($Script:MemoriaCauDir) { return [string]$Script:MemoriaCauDir }
    if ([string]::IsNullOrWhiteSpace($env:LOCALAPPDATA)) { return '' }
    return [string](Join-Path (Join-Path $env:LOCALAPPDATA 'InformesCornella') 'memoria-cau')
}

# La ruta d'un fitxer de la memoria cau ('' si no n'hi ha). El nom, nomes amb
# lletres, xifres, guions i punts.
function _MemoriaCauFitxer([string]$nom) {
    $dir = _MemoriaCauDir
    if ($dir -eq '' -or [string]::IsNullOrWhiteSpace($nom)) { return '' }
    return [string](Join-Path $dir ([regex]::Replace($nom, '[^A-Za-z0-9._-]', '_')))
}

# ----------------------------------------------------------------------------
# UN RESULTAT DESAT AMB LA SEVA EMPREMTA
# ----------------------------------------------------------------------------
# { v; clau; dades } en JSON. La 'v' es la versio del FORMAT de qui el desa: si
# canvia com es guarda, el vell no val. Torna les dades o $null si no n'hi ha,
# si son d'unes altres fonts o si no es pot llegir. Mai llanca.
function Read-ResultatDesat([string]$nom, [string]$clau, [int]$versio = 1) {
    if ([string]::IsNullOrWhiteSpace($clau)) { return $null }
    $p = _MemoriaCauFitxer ($nom + '.json')
    if ($p -eq '' -or -not (Test-Path -LiteralPath $p)) { return $null }
    try {
        $o = Read-JsonFile $p
        if ($null -eq $o -or [int]$o.v -ne $versio -or [string]$o.clau -ne $clau) { return $null }
        return $o.dades
    } catch { return $null }
}

# Desa el resultat amb la seva empremta. Mai llanca: si no es pot desar, la
# propera vegada es torna a calcular i prou.
function Save-ResultatDesat([string]$nom, [string]$clau, $dades, [int]$versio = 1, [int]$Depth = 8) {
    if ([string]::IsNullOrWhiteSpace($clau)) { return }
    $p = _MemoriaCauFitxer ($nom + '.json')
    if ($p -eq '') { return }
    try {
        $dir = Split-Path -Parent $p
        if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        Write-JsonText $p ([ordered]@{ v = $versio; clau = $clau; dades = $dades } | ConvertTo-Json -Depth $Depth -Compress)
    } catch { }
}

# ----------------------------------------------------------------------------
# UNA LLISTA D'OBJECTES, desada sense perdre cap TIPUS (desembre 2026)
# ----------------------------------------------------------------------------
# Controls periodics i el Pla de verificacio tornen files amb DATES, i ordenen
# i pinten de vermell per data. El JSON no te dates: una DateTime hi entra en
# text i en torna en text (al 5.1, "\/Date(...)\/" i en UTC), i un enter torna
# Int64 al pwsh 7 i Int32 al 5.1. Una data que tornes en text no petaria:
# canviaria l'ordre i el vermell en silenci. Per aixo, en una sola funcio per
# a totes les eines: les claus un sol cop, el TIPUS de cada clau, i una fila
# (array) per objecte; la data, amb ToBinary (els ticks i el Kind: en text,
# perque el JSON del 5.1 no perdi xifres d'un enter tan llarg). Res de
# New-Object per a cada data: costava 0,1 ms cadascuna (mesurat).
#
# Torna $null (i llavors NO es desa res: es torna a calcular i prou) si hi ha
# cap valor que no sigui text, bool, enter, decimal o data, o si una clau
# barreja tipus: millor no desar-ho que tornar-ho diferent. Totes les files
# han de ser del mateix tipus (hashtable o objecte) i tenir les claus de la
# primera. PURA.
$Script:TaulaTipus = @('string', 'bool', 'int', 'long', 'double', 'decimal', 'date')
function ConvertTo-TaulaDesada($objs) {
    $llista = New-Object System.Collections.Generic.List[object]
    foreach ($o in @($objs)) { if ($null -ne $o) { $llista.Add($o) } }
    $dic = ($llista.Count -gt 0 -and $llista[0] -is [System.Collections.IDictionary])
    $claus = [string[]]@()
    if ($llista.Count -gt 0) {
        if ($dic) { $claus = [string[]]@($llista[0].Keys | ForEach-Object { [string]$_ } | Sort-Object) }
        else { $claus = [string[]]@($llista[0].PSObject.Properties | ForEach-Object { $_.Name }) }
    }
    $n = $claus.Length
    $tipus = New-Object string[] $n
    $files = New-Object System.Collections.Generic.List[object]
    # Sense cap funcio per cel·la: a 1.500 files x 23 claus, una crida per
    # cel·la doblava el temps (mesurat).
    foreach ($o in $llista) {
        if (($o -is [System.Collections.IDictionary]) -ne $dic) { return $null }
        $f = New-Object object[] $n
        if ($dic) { for ($i = 0; $i -lt $n; $i++) { $f[$i] = $o[$claus[$i]] } }
        else { $i = 0; foreach ($pr in $o.PSObject.Properties) { if ($i -ge $n -or $pr.Name -ne $claus[$i]) { return $null }; $f[$i] = $pr.Value; $i++ }; if ($i -ne $n) { return $null } }
        for ($i = 0; $i -lt $n; $i++) {
            $v = $f[$i]
            if ($null -eq $v) { continue }
            $t = if ($v -is [string]) { 'string' } elseif ($v -is [bool]) { 'bool' } elseif ($v -is [datetime]) { 'date' } elseif ($v -is [int]) { 'int' } elseif ($v -is [long]) { 'long' } elseif ($v -is [double]) { 'double' } elseif ($v -is [decimal]) { 'decimal' } else { return $null }
            if ($null -eq $tipus[$i]) { $tipus[$i] = $t } elseif ($tipus[$i] -ne $t) { return $null }
            if ($t -eq 'date') { $f[$i] = [string]$v.ToBinary() }
        }
        $files.Add($f)
    }
    for ($i = 0; $i -lt $n; $i++) { if ($null -eq $tipus[$i]) { $tipus[$i] = 'string' } }
    return [ordered]@{ dic = $dic; claus = $claus; tipus = [string[]]$tipus; files = $files.ToArray() }
}

# La llista tal com era (hashtables o PSCustomObject amb les claus en el mateix
# ordre), o $null si el que es va desar no quadra. Torna la llista AMB COMA:
# assigna-la (`$x = ConvertFrom-TaulaDesada $t`), no la cridis dins d'un @().
function ConvertFrom-TaulaDesada($t) {
    if ($null -eq $t) { return $null }
    try {
        $claus = [string[]]@($t.claus | Where-Object { $null -ne $_ }); $tipus = [string[]]@($t.tipus | Where-Object { $null -ne $_ })
        if ($claus.Length -ne $tipus.Length) { return $null }
        $codi = New-Object int[] $tipus.Length
        for ($i = 0; $i -lt $tipus.Length; $i++) { $codi[$i] = [array]::IndexOf($Script:TaulaTipus, $tipus[$i]); if ($codi[$i] -lt 0) { return $null } }
        $dic = [bool]$t.dic
        # Nomes es converteix el que el JSON no torna igual (dates i nombres):
        # el text i els bool ja tornen com eren.
        $conv = @(for ($i = 0; $i -lt $codi.Length; $i++) { if ($codi[$i] -ge 2) { $i } })
        $n = $claus.Length
        $out = New-Object System.Collections.Generic.List[object]
        foreach ($f in @($t.files)) {
            $vals = [object[]]@($f)
            if ($vals.Length -ne $n) { return $null }
            foreach ($i in $conv) {
                $v = $vals[$i]
                if ($null -eq $v) { continue }
                switch ($codi[$i]) {
                    2 { $vals[$i] = [int]$v }
                    3 { $vals[$i] = [long]$v }
                    4 { $vals[$i] = [double]$v }
                    5 { $vals[$i] = [decimal]$v }
                    6 { $vals[$i] = [datetime]::FromBinary([long]$v) }
                }
            }
            $h = if ($dic) { @{} } else { [ordered]@{} }
            for ($i = 0; $i -lt $n; $i++) { $h[$claus[$i]] = $vals[$i] }
            if ($dic) { $out.Add($h) } else { $out.Add([pscustomobject]$h) }
        }
        return ,($out.ToArray())
    } catch { return $null }
}
