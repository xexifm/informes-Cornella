# Guards de font: el que no pot tornar a passar
#
# Es DOT-SOURCE des de run-tests.ps1: mateix ambit, mateixes variables i el
# mateix comptador d'asserts. No s'executa sol.

Write-Host "`n--- Guard: una llista que surt d'un if, amb l'@() per FORA ---"
# "$x = if (...) { @(...) } else { @() }" desenrotlla la llista d'UN element, i al
# PowerShell 5.1 un [pscustomobject] solt no te .Count ni es pot indexar: un informe
# de llicencia amb un sol requeriment de projecte sortia sense ell (desembre 2026).
# Aqui (PowerShell 7) aixo NO es reprodueix; per aixo es mira el codi. Validat
# tornant a posar el defecte als quatre llocs on era.
function _GuardLlistesDIf([string]$codi) {
    $tk = $null; $er = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseInput($codi, [ref]$tk, [ref]$er)
    $funcio = { param($n) $p = $n.Parent; while ($null -ne $p -and $p -isnot [System.Management.Automation.Language.FunctionDefinitionAst]) { $p = $p.Parent }; if ($null -eq $p) { -1 } else { $p.Extent.StartOffset } }
    $asg = @{}
    foreach ($a in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] }, $true)) {
        $c = [string](& $funcio $a) + '|' + [string]$a.Left
        if (-not $asg.ContainsKey($c)) { $asg[$c] = New-Object System.Collections.ArrayList }
        [void]$asg[$c].Add($a)
    }
    $usos = @($ast.FindAll({ param($n)
        ($n -is [System.Management.Automation.Language.MemberExpressionAst] -and [string]$n.Member -eq 'Count' -and $n.Expression -is [System.Management.Automation.Language.VariableExpressionAst]) -or
        ($n -is [System.Management.Automation.Language.IndexExpressionAst] -and $n.Target -is [System.Management.Automation.Language.VariableExpressionAst]) }, $true))
    foreach ($u in $usos) {
        $v = if ($u -is [System.Management.Automation.Language.IndexExpressionAst]) { [string]$u.Target } else { [string]$u.Expression }
        $c = [string](& $funcio $u) + '|' + $v
        if (-not $asg.ContainsKey($c)) { continue }
        $a = @($asg[$c] | Where-Object { $_.Extent.StartOffset -lt $u.Extent.StartOffset } | Sort-Object { $_.Extent.StartOffset }) | Select-Object -Last 1
        if ($null -eq $a -or $a.Right -isnot [System.Management.Automation.Language.IfStatementAst]) { continue }
        if ([string]$a.Right -match '\{\s*@\(') { [string]$a.Extent.StartLineNumber + ' ' + $v }
    }
}
$glDef = 'function f { $x = if ($a) { @($b) } else { @() }; if ($x.Count -gt 0) { 1 } }'
AssertEq @(_GuardLlistesDIf $glDef).Count 1 'el guard veu el defecte'
AssertEq @(_GuardLlistesDIf 'function f { $x = @(if ($a) { $b }); $x.Count; $x[0] }').Count 0 '...i amb l''@() per fora, no'
$glMals = @(foreach ($f in @(Get-ChildItem -LiteralPath (Split-Path -Parent $TestsDir) -Filter '*.ps1' -File)) {
    foreach ($m in @(_GuardLlistesDIf ([System.IO.File]::ReadAllText($f.FullName)))) { $f.Name + ':' + $m }
})
AssertEq ($glMals -join ', ') '' 'cap llista que surti d''un if es compta o s''indexa sense l''@() per fora'

Write-Host "`n--- El menu: hi cap sencer, sense scroll, i tot alineat ---"
# Les eines anaven sota els informes, un grup per fila, i la finestra feia
# ~980 px d'alt: en un portatil no hi cabia i calia fer scroll. Despres van
# anar a una columna a la dreta, i l'usuari va demanar que tot quedes ALINEAT:
# ara son una graella de quatre columnes (_MenuDisposaGrups) i les files
# s'estiren fins a quadrar amb el darrer boto d'informe (_MenuFilesY).
# Dins d'un try: una excepcio aqui mataria la resta de la suite amb "0 FAIL".
try {
$fmtPos = { param($ps) (@($ps) | ForEach-Object { [string]$_.X + ',' + [string]$_.Fila }) -join ' ' }
$dg = _MenuDisposaGrups ([int[]]@(4, 4, 4, 2, 2)) 430 100 10
AssertEq (& $fmtPos $dg) '0,0 0,1 0,2 0,3 220,3' '_MenuDisposaGrups: tres files de quatre i GIA | NORMATIVA a la quarta, NORMATIVA just a la tercera columna'
$dg1 = _MenuDisposaGrups ([int[]]@(2)) 430 100 10
AssertEq @($dg1).Count 1 '_MenuDisposaGrups: un sol grup torna un array d''UN element (no desenrotllat)'
$dgA = _MenuDisposaGrups ([int[]]@(6, 1)) 430 100 10
AssertEq (& $fmtPos $dgA) '0,0 0,1' '_MenuDisposaGrups: un grup mes ample que la columna surt sol (no es perd) i el seguent baixa'
$dg0 = _MenuDisposaGrups ([int[]]@()) 430 100 10
AssertEq @($dg0).Count 0 '_MenuDisposaGrups: sense grups, res (i no peta)'
# Les files: la de baix (rajola + segell = 78) acaba on acaba el darrer boto.
$fy = _MenuFilesY 4 101 513 78 108
AssertEq (@($fy) -join ',') '101,212,324,435' '_MenuFilesY: quatre files estirades; la darrera acaba a 513 (435 + 78)'
$fyC = _MenuFilesY 4 101 300 78 108
AssertEq (@($fyC) -join ',') '101,209,317,425' '_MenuFilesY: si no hi caben, mana el pas minim'
$fy1 = _MenuFilesY 1 101 513 78 108
AssertEq (@($fy1) -join ',') '101' '_MenuFilesY: una sola fila, a dalt'
$fy0 = _MenuFilesY 0 101 513 78 108
AssertEq @($fy0).Count 0 '_MenuFilesY: cap fila, res'
# L'ALCADA REAL, calculada del codi del menu: les rajoles de cada grup i les
# entrades d'informe. Ha de cabre en una pantalla de 768 px (barra de tasques
# i titol de la finestra a part). Validat injectant-hi entrades d'informe fins
# a passar de l'alcada i un grup de massa rajoles.
$srcMenuH = [System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent $TestsDir) 'Menu.ps1'))
$nGrup = {
    param($nom)
    $m = [regex]::Match($srcMenuH, '(?s)\$' + $nom + ' = @\((.*?)\n\s*\)')
    @([regex]::Matches($m.Groups[1].Value, '@\{ Emoji =')).Count
}
$rajGrups = [int[]]@((& $nGrup 'carrer'), (& $nGrup 'titulars'), (& $nGrup 'reports'), (& $nGrup 'gia'), (& $nGrup 'normativaRow'))
Assert ((($rajGrups | Measure-Object -Sum).Sum) -ge 16) ('menu: es troben les rajoles dels cinc grups (' + ($rajGrups -join ',') + ')')
# L'ample de la graella surt del codi del menu (columnes, rajola i espai), no
# d'uns numeros copiats aqui: si algu canvia el menu, la prova ho segueix.
$colsMenu = [int]([regex]::Match($srcMenuH, '\$Script:MenuColumnes = (\d+)').Groups[1].Value)
$mTile = [regex]::Match($srcMenuH, '\$tileW = (\d+); \$tileH = \d+; \$tileGap = (\d+)')
$twMenu = [int]$mTile.Groups[1].Value; $tgMenu = [int]$mTile.Groups[2].Value
Assert ($colsMenu -ge 4 -and $twMenu -gt 0) ('menu: es troben les columnes i la mida de les rajoles (' + $colsMenu + ' x ' + $twMenu + ')')
AssertEq (@($rajGrups | Where-Object { $_ -gt $colsMenu }).Count) 0 ('menu: cap grup passa de ' + $colsMenu + ' rajoles, l''ample de la graella (' + ($rajGrups -join ',') + ')')
$ampleMenu = ($colsMenu * $twMenu) + (($colsMenu - 1) * $tgMenu)
$posH = _MenuDisposaGrups $rajGrups $ampleMenu $twMenu $tgMenu
AssertEq (@($posH | ForEach-Object { [int]$_.Fila }) -join ',') '0,1,2,3,4' 'menu: CARRER, TITULARS, BASE D''INFORMES i GIA una fila cada un (des de la rajola Baixar base GIA, desembre 2026, GIA ja no hi cap amb NORMATIVA)'
# El text mes llarg d'una rajola ha de cabre en dues linies sense trencar cap
# paraula: amb 76 px de text hi cap 'requeriments' (~64 px a Segoe UI 8). No es
# pot mesurar el GDI aqui; es vigila que la rajola no s'estrenyi mes.
Assert ($twMenu -ge 84) ('menu: les rajoles fan com a minim 84 px d''ample (ara ' + $twMenu + ')')
$nFilesH = 1 + (($posH | ForEach-Object { [int]$_.Fila } | Measure-Object -Maximum).Maximum)
$nInformes = @([regex]::Matches($srcMenuH, '\[void\]\$menu\.Add\(')).Count
$fiInf = 101 + ($nInformes * 70) - 8
$fyH = _MenuFilesY $nFilesH 101 $fiInf 78 108
$altMenu = [Math]::Max($fiInf, (@($fyH)[-1] + 78)) + 20
Assert ($altMenu -le 680) ('menu: la finestra fa ' + $altMenu + ' px d''alt i ha de cabre en una pantalla de 768 sense scroll')
Assert ($srcMenuH.Contains('_MenuDisposaGrups (') -and $srcMenuH.Contains('_MenuFilesY $nFiles $yContingut $fiInformes')) 'menu: la graella surt de _MenuDisposaGrups i les files arriben fins al darrer boto (_MenuFilesY)'
Assert ($srcMenuH.Contains('$y = $yContingut')) 'menu: els botons d''informe comencen a la mateixa alcada que les rajoles'

# ELS EMOJIS EN COLOR: el GDI els pinta d'un sol color, o sigui que cada emoji
# del menu ha de tenir la seva imatge a suport\emojis (si no, surt en gris i
# ningu no se n'adona). Validat esborrant-ne una.
AssertEq (_EmojiFitxer ([System.Char]::ConvertFromUtf32(0x1F4DD))) '1f4dd.png' '_EmojiFitxer: emoji astral'
AssertEq (_EmojiFitxer ([string][char]0x270F + [char]0xFE0F)) '270f.png' '_EmojiFitxer: sense el selector de variant FE0F'
AssertEq (_EmojiFitxer '') '' '_EmojiFitxer: buit -> buit'
AssertEq (_EmojiFitxer ([string][char]0xFE0F)) '' '_EmojiFitxer: nomes el selector -> buit'
$dirEmo = Join-Path (Split-Path -Parent $TestsDir) 'emojis'
$cpsMenu = @([regex]::Matches($srcMenuH, 'ConvertFromUtf32\(0x([0-9A-Fa-f]+)\)') | ForEach-Object { $_.Groups[1].Value }) + @('270F')
$cpsMenu = @($cpsMenu | Sort-Object -Unique)
$senseImg = @($cpsMenu | Where-Object { -not (Test-Path -LiteralPath (Join-Path $dirEmo (_EmojiFitxer ([System.Char]::ConvertFromUtf32([Convert]::ToInt32($_, 16)))))) })
Assert ($cpsMenu.Count -ge 20) ('emojis: es troben els del menu (' + $cpsMenu.Count + ')')
AssertEq ($senseImg -join ', ') '' 'emojis: cada emoji del menu te la seva imatge en color a suport\emojis'
Assert (-not ($srcMenuH -match 'DrawText\(\$g, (\$t\.Emoji|\$ico|\$pencil|\$ei),')) 'emojis: el menu no pinta cap emoji amb TextRenderer (sortiria d''un sol color): passa per _DibuixaEmoji'
$srcUiF = [System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent $TestsDir) 'UiFinestra.ps1'))
Assert ($srcUiF.Contains('ReadAllBytes($ruta)') -and -not $srcUiF.Contains('Image]::FromFile')) 'emojis: les imatges es llegeixen a memoria (FromFile deixaria el fitxer agafat i Actualitzar.bat no el podria canviar)'

# ACTUALITZAR, a la banda del menu i a Configuracio: UNA sola funcio.
$srcConfA = [System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent $TestsDir) 'Configuracio.ps1'))
Assert ($srcMenuH.Contains('_BotoBanda $band $tira 118 { Invoke-ActualitzarPrograma }')) 'menu: el boto Actualitzar de la banda crida Invoke-ActualitzarPrograma'
Assert ($srcConfA.Contains('add_Click({ Invoke-ActualitzarPrograma })')) 'Configuracio: el seu boto tambe'
AssertEq @([regex]::Matches(($srcMenuH + $srcConfA), "Join-Path \`$RepoRoot 'Actualitzar\.bat'")).Count 1 'Actualitzar.bat es llanca des d''un sol lloc'
} catch {
    Assert $false ('menu sense scroll: la prova ha petat: ' + $_.Exception.Message)
}

Write-Host "`n--- El menu: ordre dels informes ---"
$segSrc = Get-Content -LiteralPath (Join-Path (Split-Path -Parent $TestsDir) 'Menu.ps1') -Raw
$q = [char]39
$rxMenu = '\$menu\.Add\(@\{\s*Action\s*=\s*' + $q + '([a-z]+)' + $q
$accions = @([regex]::Matches($segSrc, $rxMenu) | ForEach-Object { $_.Groups[1].Value })
# Les SIS entrades fixes, en ordre. La setena 'nou' que hi ha al codi es el
# bucle del final ("qualsevol altre cataleg no llistat s'afegeix al final") i
# no forma part de l'ordre.
$ordreEsperat = @('nou', 'seguiment', 'llicencia', 'actextr', 'modtrans', 'nou')
AssertEq (@($accions | Select-Object -First 6) -join ',') ($ordreEsperat -join ',') 'Menu: Nou, Seguiment, Llicencia, Act. extraordinaries, MNS/Transmissio, Ampliacio termini'
# MNS/Transmissio ha de tenir entrada propia i el seu despatx.
Assert ([bool]($accions -contains 'modtrans')) 'Menu: MNS/Transmissio te entrada propia (ja no s''hi arriba des de dins de Llicencia)'
$wizSrc = Get-Content -LiteralPath (Join-Path (Split-Path -Parent $TestsDir) 'Wizard.ps1') -Raw
Assert ([bool]($wizSrc -match ($q + 'modtrans' + $q + '\s*\{'))) 'Menu: ...i el despatxador la coneix'
# I cada entrada ofereix NOMES les seves fases.
AssertEq (@(_LlicFases).Count) 3 'Llicencia: tres fases (requeriment i els dos favorables)'
AssertEq (@(_MnsFases).Count) 4  'Modificacio / Transmissio: quatre informes curts'
AssertEq (@(_ModFases).Count) 5  'Modificacio / Transmissio: el menu, cinc opcions (els quatre curts i la Modificacio Substancial L20/2009)'
# QUINA FASE SURT MARCADA. Aqui hi havia un 'requeriment' escrit al codi com a
# respatller i, des que MNS/Transmissio te entrada propia -i la seva llista no en te
# cap-, la pantalla petava amb "La propiedad 'Checked' no se encuentra en este
# objeto". Cap llista de fases pot donar per fet quines fases porta.
AssertEq (_LlicFasePerDefecte (_LlicFases) 'requeriment') 'requeriment' 'Fase per defecte: si la preferida hi es, aquella'
AssertEq (_LlicFasePerDefecte (_MnsFases) 'requeriment') 'mns' 'Fase per defecte: si NO hi es, la primera de la llista'
AssertEq (_LlicFasePerDefecte (_MnsFases) 'trans') 'trans' 'Fase per defecte: respecta el que ja s''havia triat'
AssertEq (_LlicFasePerDefecte @() 'requeriment') '' 'Fase per defecte: llista buida, cadena buida (i no peta)'
AssertEq (_LlicFasePerDefecte (_LlicFases) '') 'requeriment' 'Fase per defecte: sense preferencia, la primera'
# I que no torni a apareixer cap clau de fase escrita a pel com a respatller.
$rxRad = '\$radios\[' + $q + '[a-z-]+' + $q + '\]'
$radLit = @()
foreach ($ln in ((_SrcLlicencia) -split "`r?`n")) {
    if ($ln.TrimStart().StartsWith('#')) { continue }   # els comentaris no compten
    if ([regex]::IsMatch($ln, $rxRad)) { $radLit += $ln.Trim() }
}
AssertEq $radLit.Count 0 ('Select-LlicFase: cap radio buscat per una clau escrita al codi' + $(if ($radLit.Count) { ' -> ' + ($radLit -join ' | ') } else { '' }))
AssertEq (@(_LlicTotesLesFases).Count) 7 '_LlicTotesLesFases: segueix ajuntant-les (la fan servir la base de dades i la vista)'
foreach ($f in @(_MnsFases)) {
    Assert (-not (@(_LlicFases) | Where-Object { [string]$_.Clau -eq [string]$f.Clau })) ('Llicencia no ofereix la fase "' + $f.Clau + '"')
}

# ============================================================================
# GUARDS AFEGITS DESPRES DE L'AUDITORIA D'ARQUITECTURA
# ============================================================================

Write-Host "`n--- Tots els .ps1 PARSEGEN (guard) ---"
# PER QUE. RecordatorisAuto.ps1 va estar-se amb un ParserError: hi havia
# "$clau: ..." dins d'una cadena, i alli els dos punts els menja el parser com a
# prefix d'ambit ($global:, $env:...). El fitxer NO es podia carregar de cap
# manera, o sigui que el mode automatic dels recordatoris -el que corre sol des
# d'una tasca del Windows- no havia funcionat mai. Cap prova el tocava perque
# cap prova el CARREGAVA. Aquest guard els carrega tots, sense executar-ne res.
$rootRepo = Split-Path -Parent (Split-Path -Parent $TestsDir)
# node_modules: la prova del mapa al navegador (tests/navegador) hi instal.la el
# Playwright, que porta .ps1 seus. No son nostres i no es pugen (.gitignore).
$ps1Tots  = @(Get-ChildItem -Path (Join-Path $rootRepo 'suport') -Recurse -Filter *.ps1 -File |
              Where-Object { $_.FullName -notmatch '[\\/]node_modules[\\/]' })
Assert ($ps1Tots.Count -gt 40) "el guard de parseig veu tots els .ps1 ($($ps1Tots.Count))"
$ambErrors = @()
foreach ($f in $ps1Tots) {
    $errsP = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$null, [ref]$errsP)
    if ($errsP -and $errsP.Count -gt 0) {
        $ambErrors += ('{0}:{1} {2}' -f $f.Name, $errsP[0].Extent.StartLineNumber, $errsP[0].Message)
    }
}
AssertEq $ambErrors.Count 0 ('cap .ps1 amb errors de sintaxi' + $(if ($ambErrors.Count) { ' -> ' + ($ambErrors -join ' | ') } else { '' }))

Write-Host "`n--- Tots els .ps1 tenen BOM (guard) ---"
# PER QUE. El Windows PowerShell 5.1 llegeix un .ps1 SENSE BOM com a ANSI i
# corromp els literals accentuats. Precintades.ps1 documentava aquesta trampa i
# la incomplia ell mateix: el missatge d'error de la fulla "Estes"/"Estes"
# sortia amb mojibake a l'usuari. Amb BOM a tots, no pot tornar a passar.
$senseBom = @()
foreach ($f in $ps1Tots) {
    $b3 = [System.IO.File]::ReadAllBytes($f.FullName)
    if ($b3.Length -lt 3 -or $b3[0] -ne 0xEF -or $b3[1] -ne 0xBB -or $b3[2] -ne 0xBF) { $senseBom += $f.Name }
}
AssertEq $senseBom.Count 0 ('cap .ps1 sense BOM' + $(if ($senseBom.Count) { ' -> ' + ($senseBom -join ', ') } else { '' }))

Write-Host "`n--- `$Script: dins d'una closure (.GetNewClosure) NO es el de l'script (guard) ---"
# PER QUE. .GetNewClosure() fa un modul nou, i dins seu $Script: es l'arrel
# D'AQUELL MODUL: llegir un $Script:X hi dona buit i escriure-hi es perd. No
# peta mai: simplement no fa res. Ho van patir cinc pantalles a la vegada
# (octubre 2026): "Restaura els valors per defecte" de Configuracio buidava les
# caselles, el "Continuar" del dialeg de Ruta tornava 'cancel', l'informe de
# Revisio sortia sense capcalera i sense reiniciar la memoria de la normativa,
# i l'enllac a l'index de Normativa no anava. A les closures s'hi passa el
# valor CAPTURAT en una variable local (o un hashtable, per escriure-hi), o es
# crida una funcio, que si que veu el seu $Script:.
#
# Primer la mesura del llenguatge (en un proces a part: aqui dins, $Script: es
# el del runner i podria enganyar):
$mesuraCl = 'function F { $Script:X = ''s''; $c = { "[$Script:X]" }.GetNewClosure(); & $c; $nc = { "[$Script:X]" }; & $nc }; F'
$encCl = [Convert]::ToBase64String([System.Text.Encoding]::Unicode.GetBytes($mesuraCl))
$outCl = @(& (Get-Process -Id $PID).Path -NoProfile -NonInteractive -EncodedCommand $encCl)
AssertEq ($outCl -join ',') '[],[s]' 'llenguatge: dins d''una closure $Script:X val buit; fora (scriptblock normal), el de l''script'
# ...i despres el guard: cap $Script: dins de cap closure del programa.
$clMal = New-Object System.Collections.ArrayList
foreach ($fCl in @(Get-ChildItem -LiteralPath (Join-Path $rootRepo 'suport') -Recurse -Filter '*.ps1' -File | Where-Object { $_.FullName -notmatch '[\\/]tests[\\/]' })) {
    $astCl = [System.Management.Automation.Language.Parser]::ParseFile($fCl.FullName, [ref]$null, [ref]$null)
    $cls = $astCl.FindAll({ param($a) $a -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and
        [string]$a.Member.Value -eq 'GetNewClosure' -and $a.Expression -is [System.Management.Automation.Language.ScriptBlockExpressionAst] }, $true)
    foreach ($c in $cls) {
        foreach ($v in $c.Expression.FindAll({ param($a) $a -is [System.Management.Automation.Language.VariableExpressionAst] -and
                ([string]$a.VariablePath.UserPath) -match '^(?i)script:' }, $true)) {
            [void]$clMal.Add($fCl.Name + ':' + $v.Extent.StartLineNumber + ' ' + $v.Extent.Text)
        }
    }
}
AssertEq $clMal.Count 0 ('cap $Script: dins d''una closure' + $(if ($clMal.Count) { ' -> ' + ($clMal -join ', ') } else { '' }))

Write-Host "`n--- Una funcio que torna la llista AMB COMA no es crida dins d'un @() (guard) ---"
# PER QUE. "return ,@($llista)" torna la llista com UN sol objecte, perque
# arribi sencera a "$x = F". Si a sobre la crida fa "@(F)", la torna a
# embolcallar: queda una llista d'UN element que les conte totes. No peta enlloc;
# simplement tot surt malament. Va passar al Planol activitats (octubre 2026):
# "@(Read-EstablimentsExcel ...)" i TOTES les activitats sortien "sense
# establiment". Primer la mesura i despres el guard sobre tot suport/.
function _ProvaComa { $l = @([pscustomobject]@{ a = 1 }, [pscustomobject]@{ a = 2 }); return ,@($l) }
AssertEq "$(@(_ProvaComa).Count)|$((_ProvaComa).Count)" '1|2' 'llenguatge: @(F) amb "return ,@()" dona UN element; "$x = F", la llista'
$comaF = @{}; $comaAst = @{}
foreach ($fC in @(Get-ChildItem -LiteralPath (Join-Path $rootRepo 'suport') -Recurse -Filter '*.ps1' -File | Where-Object { $_.FullName -notmatch '[\\/]tests[\\/]' })) {
    $aC = [System.Management.Automation.Language.Parser]::ParseFile($fC.FullName, [ref]$null, [ref]$null)
    $comaAst[$fC.Name] = $aC
    foreach ($fn in $aC.FindAll({ param($x) $x -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) {
        foreach ($rt in $fn.Body.FindAll({ param($x) $x -is [System.Management.Automation.Language.ReturnStatementAst] -and $null -ne $x.Pipeline }, $true)) {
            # Nomes els return de la FUNCIO, no els dels scriptblocks de dins.
            $o = $rt.Parent; $deFn = $true
            while ($null -ne $o -and $o -ne $fn.Body) { if ($o -is [System.Management.Automation.Language.ScriptBlockExpressionAst]) { $deFn = $false; break }; $o = $o.Parent }
            if (-not $deFn) { continue }
            $el = $rt.Pipeline.PipelineElements[0]
            if ($el -is [System.Management.Automation.Language.CommandExpressionAst] -and $el.Expression -is [System.Management.Automation.Language.ArrayLiteralAst] -and @($el.Expression.Elements).Count -eq 1) { $comaF[$fn.Name] = $true }
        }
    }
}
Assert ($comaF.ContainsKey('Read-EstablimentsExcel')) 'el guard veu les funcions que tornen amb coma (Read-EstablimentsExcel n es una)'
$dobles = New-Object System.Collections.ArrayList
foreach ($nC in $comaAst.Keys) {
    foreach ($ae in $comaAst[$nC].FindAll({ param($x) $x -is [System.Management.Automation.Language.ArrayExpressionAst] }, $true)) {
        $stC = @($ae.SubExpression.Statements)
        if ($stC.Count -ne 1 -or $stC[0] -isnot [System.Management.Automation.Language.PipelineAst] -or @($stC[0].PipelineElements).Count -ne 1) { continue }
        $cmd = $stC[0].PipelineElements[0]
        if ($cmd -is [System.Management.Automation.Language.CommandAst] -and $comaF.ContainsKey([string]$cmd.GetCommandName())) { [void]$dobles.Add($nC + ':' + $ae.Extent.StartLineNumber + ' ' + $ae.Extent.Text) }
    }
}
AssertEq ($dobles -join ' | ') '' 'cap @(F) sobre una funcio que ja torna la llista amb coma'

Write-Host "`n--- L'estat d'una activitat es demana amb l'ACTIVITAT, no amb la llista d'informes (guard) ---"
# PER QUE. _InformeQueDeterminaEstat i _EstatActualActivitat abans rebien la
# LLISTA d'informes; des de l'octubre de 2026 reben l'ACTIVITAT, perque una
# activitat extraordinaria nomes decideix l'estat si l'activitat no te GIA. Una
# crida que es quedes amb la forma d'abans ("$act.informes") passaria la llista
# i decidiria l'estat sense saber el GIA: l'estadi tornaria a tenir l'estat del
# requeriment d'un concert, i el Recordatori, la data d'aquell informe. La
# funcio peta si li arriba una llista, pero nomes quan s'hi passa; aquest guard
# ho mira a TOTES les crides de suport/ sense haver-les d'executar.
$estatMal = New-Object System.Collections.ArrayList
$nCridesEstat = 0
foreach ($fE in @(Get-ChildItem -LiteralPath (Join-Path $rootRepo 'suport') -Recurse -Filter '*.ps1' -File | Where-Object { $_.FullName -notmatch '[\\/]tests[\\/]' })) {
    $aE = [System.Management.Automation.Language.Parser]::ParseFile($fE.FullName, [ref]$null, [ref]$null)
    foreach ($cE in $aE.FindAll({ param($x) $x -is [System.Management.Automation.Language.CommandAst] -and @('_InformeQueDeterminaEstat', '_EstatActualActivitat') -contains [string]$x.GetCommandName() }, $true)) {
        $nCridesEstat++
        $argsE = @($cE.CommandElements | Select-Object -Skip 1)
        $txt = if ($argsE.Count -eq 1) { [string]$argsE[0].Extent.Text } else { '' }
        $esLlista = ($argsE.Count -ne 1) -or
                    ($argsE[0] -is [System.Management.Automation.Language.MemberExpressionAst] -and [string]$argsE[0].Member.Extent.Text -ieq 'informes') -or
                    ($argsE[0] -is [System.Management.Automation.Language.ArrayExpressionAst]) -or
                    ($txt -match '^\$(infs|informes|ordered|fiables)$')
        if ($esLlista) { [void]$estatMal.Add($fE.Name + ':' + $cE.Extent.StartLineNumber + ' ' + $cE.Extent.Text) }
    }
}
Assert ($nCridesEstat -ge 6) ('el guard troba les crides a l''estat de l''activitat (' + $nCridesEstat + ')')
AssertEq ($estatMal -join ' | ') '' 'cap crida a _InformeQueDeterminaEstat / _EstatActualActivitat amb la llista d''informes'

Write-Host "`n--- Copiar informes: manual i automatic, una sola copia ---"
# PER QUE. L'eina es fa de dues maneres (la rajola, amb finestra i confirmacio,
# i la passada automatica de les 13:00, muda i en un proces a part). Si cada una
# es munta el seu bucle de copia, un dia divergiran: la de sempre passa per
# aqui, la nova no, i els informes copiats deixen de ser els mateixos. Nomes hi
# ha UN Copy-Item a tot el fitxer i es el del nucli (_CopiaInformesCopia).
$srcInf = [System.IO.File]::ReadAllText((Join-Path $rootRepo (Join-Path 'suport' 'CopiaInformes.ps1')))
AssertEq (@([regex]::Matches($srcInf, 'Copy-Item')).Count) 1 'Copiar informes: un sol Copy-Item a CopiaInformes.ps1 (el del nucli)'
foreach ($fn in @('_CopiaInformesPrepara', '_CopiaInformesCerca', '_CopiaInformesTria', '_CopiaInformesCopia')) {
    Assert ($srcInf.Contains('function ' + $fn)) ("Copiar informes: el nucli sense finestres te " + $fn)
}
# El mode AUTOMATIC no ensenya res: "es fara en segon pla (no es veura res)".
$iAuto = $srcInf.IndexOf('function Invoke-CopiarInformesAuto')
Assert ($iAuto -gt 0) 'Copiar informes: hi ha la passada automatica'
$trosAuto = $srcInf.Substring($iAuto, [Math]::Min(2000, $srcInf.Length - $iAuto))
Assert (-not $trosAuto.Contains('MessageBox')) 'Copiar informes (auto): cap finestra ni cap pregunta'
Assert (-not $trosAuto.Contains('_NewForm'))   'Copiar informes (auto): ...ni cap formulari'

# EL 'break' DINS D'UN ForEach-Object NO ES LOCAL. Aixo no es una preferencia:
# es el llenguatge, i aqui es va emportar el programa sencer. La cerca
# d'informes es cancel-lable i el 'break' que aturava el pipeline, en no trobar
# cap bucle dins de la funcio, se n'anava cap amunt i trencava el 'while ($true)'
# de Main: cancel-lar la cerca TANCAVA EL PROGRAMA. El 'do { } while ($false)'
# li dona un bucle per trencar alli mateix.
#
# Primer la comprovacio del propi llenguatge (mesurar-ho, no deduir-ho):
$provaBrk = New-Object System.Collections.ArrayList
function _ProvaBreakSenseBucle { 1..5 | ForEach-Object { if ($_ -eq 2) { break } } }
function _ProvaBreakAmbBucle   { do { 1..5 | ForEach-Object { if ($_ -eq 2) { break } } } while ($false) }
foreach ($v in 1..3) {
    _ProvaBreakAmbBucle
    [void]$provaBrk.Add($v)
}
AssertEq ($provaBrk -join ',') '1,2,3' "'break' dins d'un ForEach-Object amb do/while(false): el bucle de fora sobreviu"
$provaBrk2 = New-Object System.Collections.ArrayList
foreach ($v in 1..3) {
    # L'Add va ABANS: el 'break' se'n va sense tornar, o sigui que el que hi
    # hagues despres de la crida no s'executaria mai (una altra manera de
    # perdre feina sense veure cap error).
    [void]$provaBrk2.Add($v)
    _ProvaBreakSenseBucle
}
AssertEq ($provaBrk2 -join ',') '1' "'break' dins d'un ForEach-Object SENSE bucle propi: es carrega el foreach de fora (per aixo hi ha el do/while)"
# ...i despres el guard sobre el codi que ho patia.
$iCerca = $srcInf.IndexOf('function _CopiaInformesCerca')
Assert ($iCerca -gt 0) 'Copiar informes: hi ha la cerca'
$trosCerca = $srcInf.Substring($iCerca, [Math]::Min(1400, $srcInf.Length - $iCerca))
$iDo  = $trosCerca.IndexOf('do {')
$iGci = $trosCerca.IndexOf('Get-ChildItem')
$iBrk = $trosCerca.IndexOf('break')
$iWhl = $trosCerca.IndexOf('} while ($false)')
Assert ($iDo -ge 0 -and $iGci -gt $iDo -and $iBrk -gt $iGci -and $iWhl -gt $iBrk) 'la cerca cancel-lable te el seu bucle propi (do/while(false)) al voltant del pipeline'

Write-Host "`n--- El menu: l'interruptor A/M i la rajola son coses diferents ---"
# PER QUE. L'usuari ho va dir amb totes les lletres: "independentment de si esta
# en automatic o manual, si es clica l'eina s'ha d'executar igualment". El
# commutador es un control A PART (el segell de sota la rajola) i el seu clic
# es mira contra el SEU rectangle; el de la rajola no el consulta per res.
$srcMenu4 = [System.IO.File]::ReadAllText((Join-Path $rootRepo (Join-Path 'suport' 'Menu.ps1')))
$iTileClick = $srcMenu4.IndexOf('$tileClick = {')
Assert ($iTileClick -gt 0) 'menu: hi ha el clic de les rajoles'
$trosTile = $srcMenu4.Substring($iTileClick, [Math]::Min(900, $srcMenu4.Length - $iTileClick))
Assert (-not $trosTile.Contains('$auto.')) 'menu: el clic de la rajola no mira l''interruptor (copia sempre)'
$iAutoClick = $srcMenu4.IndexOf('$autoClick = {')
Assert ($iAutoClick -gt 0) 'menu: hi ha el clic de l''interruptor'
$trosAutoClick = $srcMenu4.Substring($iAutoClick, [Math]::Min(400, $srcMenu4.Length - $iAutoClick))
Assert ($trosAutoClick.Contains('$auto.Rect.Contains($e.Location)')) 'menu: l''interruptor nomes reacciona dins del seu rectangle'
# CADA RAJOLA AMB INTERRUPTOR TE LA SEVA EINA AL REGISTRE ($Script:ModesAuto):
# sense, el menu no li posa el commutador i l'usuari no sabria per que. I al
# reves: una eina registrada sense 'Interruptor' a la rajola no es podria engegar.
$accInt = @([regex]::Matches($srcMenu4, 'Action = ''([a-z]+)''; Interruptor = \$true') | ForEach-Object { $_.Groups[1].Value })
AssertEq (($accInt | Sort-Object) -join ',') ((@($Script:ModesAuto.Keys) | Sort-Object) -join ',') 'menu: les rajoles amb interruptor A/M son exactament les del registre'
# L'automatic de la base tampoc no ensenya res (com el de la copia).
$srcEsc = [System.IO.File]::ReadAllText((Join-Path $rootRepo (Join-Path 'suport' 'InformesEscaneig.ps1')))
foreach ($fnA in @('function Invoke-InformesDbEscaneig', 'function Invoke-InformesDbAuto')) {
    $iA = $srcEsc.IndexOf($fnA)
    Assert ($iA -gt 0) ("Actualitzar base: hi ha " + $fnA.Substring(9))
    $iFi = $srcEsc.IndexOf("`nfunction ", $iA + 10)
    if ($iFi -lt 0) { $iFi = $srcEsc.Length }
    $trosA = $srcEsc.Substring($iA, $iFi - $iA)
    Assert (-not ($trosA.Contains('MessageBox') -or $trosA.Contains('_NewForm') -or $trosA.Contains('System.Windows.Forms'))) ("Actualitzar base: " + $fnA.Substring(9) + " no obre cap finestra (el fa servir l'automatic)")
}
# El rellotge ha de morir amb la finestra: un Timer viu disparant sobre controls
# destruits peta dins del bucle de missatges, on ningu no el veu.
Assert ($srcMenu4.Contains('$form.add_FormClosed({ try { $tmrAuto.Stop(); $tmrAuto.Dispose() } catch { } }')) 'menu: el rellotge de l''automatic s''atura en tancar el menu'

Write-Host "`n--- Llancar un script en segon pla: un sol lloc ---"
# PER QUE. Les cometes del Start-Process a PowerShell 5.1 (-ArgumentList no
# enquota res, i el clone de l'usuari te espais a la ruta) son prou fines per no
# tenir-les escrites dues vegades. Les vistes en Word i la copia automatica en
# depenen; Invoke-RevisarMobil NO hi entra i esta dit per que (espera el resultat,
# li passa arguments i de vegades ha de ser visible).
$srcMotor4 = [System.IO.File]::ReadAllText((Join-Path $rootRepo (Join-Path 'suport' 'Motor.ps1')))
$srcSegon4 = [System.IO.File]::ReadAllText((Join-Path $rootRepo (Join-Path 'suport' 'SegonPla.ps1')))
Assert ($srcSegon4.Contains('function Start-ScriptSegonPla') -and $srcMotor4.Contains("'SegonPla.ps1'")) 'Start-ScriptSegonPla viu a SegonPla.ps1 i el Motor el carrega'
$srcPlanol4 = [System.IO.File]::ReadAllText((Join-Path $rootRepo (Join-Path 'suport' (Join-Path 'rutes' 'Planol.ps1'))))
Assert ($srcPlanol4.Contains('Start-ScriptSegonPla') -and -not ($srcPlanol4 -match "Start-Process -FilePath 'powershell")) 'el Planol puja la copia del mobil amb Start-ScriptSegonPla'
$srcEdit4 = [System.IO.File]::ReadAllText((Join-Path $rootRepo (Join-Path 'suport' 'EditorCatalegs.ps1')))
Assert ($srcEdit4.Contains('Start-ScriptSegonPla')) 'les vistes en Word passen per Start-ScriptSegonPla'
Assert (-not ($srcEdit4 -match "Start-Process -FilePath 'powershell\.exe'")) 'EditorCatalegs.ps1 ja no es munta el llancador pel seu compte'

Write-Host "`n--- docs/app.js: paritat amb el motor del PC (guards) ---"
# PER QUE. app.js diu que "replica EXACTAMENT" la logica del PC, pero no hi ha
# cap prova que ho comprovi i havia divergit en quatre punts, tots ells defectes
# que el PC ja havia patit, diagnosticat i corregit. Aquests guards no proven el
# comportament del JavaScript (no hi ha arnes JS al projecte); vigilen que els
# quatre arranjaments no es desfacin sense adonar-se'n.
$appJs = Get-Content -LiteralPath (Join-Path $rootRepo (Join-Path 'docs' 'app.js')) -Raw

# 1) Una opcio BUIDA es una opcio (Camps.ps1:45-53). Filtrar-la treia la manera
#    de dir "res" i el text sortia SEMPRE.
Assert (-not ($appJs.Contains('if (o !== "") opts.push(o)'))) 'app.js: parseOpcio no filtra les opcions buides'
Assert ($appJs.Contains('OPCIO_ETIQUETA_BUIDA')) 'app.js: hi ha etiqueta per a l''opcio buida'
Assert ($appJs.Contains('op.textContent = opcioEtiqueta(o)')) 'app.js: el desplegable pinta l''etiqueta i desa el valor'

# 2) Els camps es resolen PER BLOC (Apply-FieldsToLines, Camps.ps1:132-149). Un
#    [OPCIO:] partit per un Enter no es resol linia a linia i surt CRU al correu.
Assert ($appJs.Contains('function applyFieldsToLines')) 'app.js: existeix applyFieldsToLines'
Assert (-not ($appJs.Contains('applyFields(l, values)'))) 'app.js: cap camp resolt linia a linia'

# 3) richTextOf uneix amb SALT DE LINIA (_RichTextOfBodyLines, Camps.ps1:327-337):
#    el que es detecta i el que es resol han de veure el mateix text.
Assert ($appJs.Contains('return parts.join("\n");')) 'app.js: richTextOf uneix amb salt de linia'

# 4) Un text fix es de la SECCIO o de la SUBSECCIO segons on estigui
#    (Build-CatalegBlocs, MotorInforme.ps1:373-412). Hi ha DUES copies del
#    recorregut del cataleg al mobil -la llista en text pla (app.js) i els
#    blocs del correu (correu.js)- i totes dues ho han de fer igual.
$correuJs = [System.IO.File]::ReadAllText((Join-Path $rootRepo (Join-Path 'docs' 'correu.js')))
$mobilJs = $appJs + "`n" + $correuJs
AssertEq ([regex]::Matches($mobilJs, 'introSeccio').Count -gt 0) $true 'mobil: distingeix l''intro de SECCIO'
AssertEq ([regex]::Matches($mobilJs, 'dinsSub = true').Count) 2 'mobil: les DUES copies del recorregut marquen dinsSub'
AssertEq ([regex]::Matches($mobilJs, 'introSeccio = el').Count) 2 'mobil: les DUES copies recullen l''intro de seccio'
# Les conclusions NO van al correu (peticio de l'usuari, setembre 2026): el PC
# s'atura al titol CONCLUSIONS del .docx i el mobil no les ha d'afegir.
$fnCorreuMobil = [regex]::Match($appJs, '(?s)function buildEmailBody\(.*?function buildEmailHTML\(.*?\n  \}')
Assert $fnCorreuMobil.Success 'mobil: es troben buildEmailBody i buildEmailHTML'
Assert (-not (($fnCorreuMobil.Value -replace '(?m)^\s*//.*$', '') -match '(?i)conclusi')) 'mobil: el correu NO porta conclusions (ni en HTML ni en text pla)'

# 4. CODI MORT I DEFECTES SILENCIOSOS D'app.js (bloc P1 de l'auditoria).
#    Els quatre venien de la mateixa familia: no peten, nomes fan una cosa
#    diferent de la que sembla, i cap prova de PowerShell mira el comportament
#    del JavaScript. Per aixo hi arriba el text del fitxer.
#
# 4a. 'prev-requeriments' es un <div>. Assignar-li '.value' NO fa res: la vista
#     previa del correu es quedava a la pantalla en fer "Fet" i l'informe nou
#     ensenyava el correu de l'anterior. Els tres altres punts del fitxer que hi
#     escriuen ja feien servir .innerHTML; nomes el reinici anava amb .value.
Assert (-not ($appJs.Contains('$("prev-requeriments").value'))) 'app.js: prev-requeriments es un div, mai .value'
Assert ($appJs.Contains('$("prev-requeriments").innerHTML = "";')) 'app.js: el reinici buida la vista previa'

# 4b. El comptador de passos ha de comptar els ABASTABLES. PASSOS en te 5 i el
#     de cataleg se salta quan nomes n'hi ha un: deia "Pas 1 / 5" i no s'hi
#     arribava mai. Amb passosAbastables() la navegacio i el comptador surten
#     del MATEIX lloc i no es poden desincronitzar.
Assert ($appJs.Contains('function passosAbastables')) 'app.js: el comptador compta els passos abastables'
Assert ($appJs.Contains('"Pas " + (pos + 1) + " / " + abast.length')) 'app.js: el comptador fa servir els abastables'
Assert (-not ($appJs.Contains('" / " + PASSOS.length'))) 'app.js: el comptador no fa servir el total cru'
# 4b'. "Fet" torna al PRIMER pas abastable. El reinici feia anarA(0) des del pas
#      final: amb un sol cataleg el 0 se salta i, com que 0 < passActual, el salt
#      anava ENRERE fins a -1, una pantalla buida que deia "Pas 0 / 4".
Assert (-not ($appJs.Contains('anarA(0)'))) 'app.js: el reinici no va a l''index 0 a cegues'
Assert ($appJs.Contains('anarA(passosAbastables()[0])')) 'app.js: el reinici va al primer pas abastable'

# 4c. Un ternari '? true : true' es una condicio que no decideix res -els dos
#     costats son iguals-. Aqui amagava que #navegacio no s'amaga mai: es mostra
#     un sol cop en carregar. La condicio feia pensar el contrari.
Assert (-not ($appJs.Contains('? true : true'))) 'app.js: cap ternari amb les dues branques iguals'

# 4d. Codi mort: collectFields/passId no els crida ningu, i estat.fieldOrder /
#     fieldDefs no els llegeix ningu (els camps s'omplen INLINE, ja no tenen un
#     pas propi). Els deixava aqui la versio del pas 5 que es va treure.
foreach ($mort in @('function collectFields', 'function passId', 'fieldOrder', 'fieldDefs')) {
    Assert (-not ($appJs.Contains($mort))) "app.js: no torna el codi mort del pas 5 ($mort)"
}

# 4e. ORIGEN, DATES i CLASSIFICACIO son <<placeholders>> de la capcalera que
#     l'usuari NO omple: el mobil els pintava com a quadres de text buits. Es
#     comprova contra el capcalera.json de debo, que es d'on surten.
$capMobil = Read-JsonFile (Join-Path $rootRepo (Join-Path 'docs' (Join-Path 'dades' 'capcalera.json')))
Assert ($null -ne $capMobil) 'app.js: hi ha docs/dades/capcalera.json'
foreach ($ph in @('ORIGEN', 'DATES', 'CLASSIFICACIO')) {
    Assert (@($capMobil.Placeholders) -contains $ph) "capcalera.json: encara publica $ph"
    Assert ($appJs -match ("(?m)^\s*ORIGEN: 1, DATES: 1, CLASSIFICACIO: 1")) "app.js: HEADER_SKIP_GENERIC salta $ph"
}

Write-Host "`n--- docs/dades: el cataleg derivat no pot quedar-se enrere (guard) ---"
# PER QUE. docs/dades/cataleg-REQ1.json es una copia DERIVADA d'ESTRUCTURALS que
# viu al git, i es va quedar 6 commits enrere: al mobil hi faltaven 53
# requeriments (la seccio de VMP sencera) i encara citava normativa d'incendis
# DEROGADA, mentre el PC generava be perque llegeix ESTRUCTURALS directament.
# La regeneracio no es disparava mai quan el cataleg arribava per 'git pull'.
# Aquesta prova compara els titols dels dos costats: si algu torna a publicar
# una copia endarrerida, surt aqui i no a mans d'un titular.
function _TitolsOrigen($node, $acc) {
    foreach ($n in @($node)) {
        if ($null -eq $n) { continue }
        $t = [string]$n.titol
        if (-not [string]::IsNullOrWhiteSpace($t)) { [void]$acc.Add($t.Trim()) }
        if ($n.fills) { _TitolsOrigen $n.fills $acc }
    }
}
function _TitolsDerivat($cat, $acc) {
    foreach ($sec in @($cat.Sections)) {
        if ($null -eq $sec) { continue }
        $t = [string]$sec.Title
        if (-not [string]::IsNullOrWhiteSpace($t)) { [void]$acc.Add($t.Trim()) }
        foreach ($it in @($sec.Items)) {
            if ($null -eq $it) { continue }
            $s = [string]$it.Short
            if (-not [string]::IsNullOrWhiteSpace($s)) { [void]$acc.Add($s.Trim()) }
            foreach ($ch in @($it.Children)) {
                if ($null -eq $ch) { continue }
                $cs = [string]$ch.Short
                if (-not [string]::IsNullOrWhiteSpace($cs)) { [void]$acc.Add($cs.Trim()) }
            }
        }
    }
}
$dirDades = Join-Path $rootRepo (Join-Path 'docs' 'dades')
$derivats = @(Get-ChildItem -Path $dirDades -Filter 'cataleg-*.json' -File -ErrorAction SilentlyContinue)
Assert ($derivats.Count -ge 1) "hi ha catalegs derivats a docs/dades ($($derivats.Count))"
foreach ($d in $derivats) {
    $base = $d.BaseName -replace '^cataleg-', ''
    $orig = Join-Path $rootRepo (Join-Path 'ESTRUCTURALS' ($base + '.json'))
    Assert (Test-Path -LiteralPath $orig) "$base : el derivat te el seu origen a ESTRUCTURALS"
    if (-not (Test-Path -LiteralPath $orig)) { continue }
    $oJson = Get-Content -LiteralPath $orig -Raw -Encoding UTF8 | ConvertFrom-Json
    $dJson = Get-Content -LiteralPath $d.FullName -Raw -Encoding UTF8 | ConvertFrom-Json
    $tO = New-Object System.Collections.ArrayList
    $tD = New-Object System.Collections.ArrayList
    _TitolsOrigen $oJson.nodes $tO
    _TitolsDerivat $dJson $tD
    $falten = @(@($tO) | Where-Object { $tD -notcontains $_ })
    $sobren = @(@($tD) | Where-Object { $tO -notcontains $_ })
    AssertEq $falten.Count 0 ("$base : cap titol de l'origen falta al derivat" + $(if ($falten.Count) { " (n'hi falten $($falten.Count), p.ex. '" + $falten[0] + "')" } else { '' }))
    AssertEq $sobren.Count 0 ("$base : el derivat no te titols que ja no son a l'origen" + $(if ($sobren.Count) { " (n'hi sobren $($sobren.Count), p.ex. '" + $sobren[0] + "')" } else { '' }))
}



Write-Host "`n--- Json.ps1: ConvertTo-Mapa ---"
# Una sola funcio per a tot el que llegeix un mapa del JSON (abans n'hi havia
# tres copies). Els quatre casos que es troba de debo.
AssertEq (ConvertTo-Mapa $null).Count 0 'ConvertTo-Mapa: $null -> mapa buit'
$cmJ = ConvertTo-Mapa ('{"361":{"a":1},"b":"x"}' | ConvertFrom-Json)
Assert ($cmJ -is [hashtable]) 'ConvertTo-Mapa: un PSCustomObject del JSON -> hashtable'
Assert ($cmJ.ContainsKey('361')) 'ConvertTo-Mapa: ...indexable per GIA (clau en text)'
AssertEq ([string]$cmJ['b']) 'x' 'ConvertTo-Mapa: ...amb els valors'
$cmH = ConvertTo-Mapa @{ 0 = 'zero' }
Assert ($cmH.ContainsKey('0')) 'ConvertTo-Mapa: claus numeriques d''un hashtable -> text'
$cmO = ConvertTo-Mapa ([ordered]@{ k = 'v' })
AssertEq (@($cmO.Keys) -join ',') 'k' 'ConvertTo-Mapa: un [ordered] es un diccionari, no un objecte (no surten Count/Keys...)'

Write-Host "`n--- Json.ps1: Read-JsonFile / Write-JsonFile ---"
# PER QUE. Abans cada modul llegia i escrivia JSON pel seu compte: 17 llocs amb
# BOM i 7 sense, cap escriptura atomica, i el mateix esquelet "carrega o valor
# per defecte" copiat quatre cops. El perill de debo no era l'estetica: un desat
# interromput deixa el fitxer TRUNCAT, i com que tots els lectors tracten un JSON
# corrupte igual que un que no hi es, la base de llicencies es podia perdre
# SENSE CAP AVIS.
$jsDir = Join-Path ([System.IO.Path]::GetTempPath()) ('json-test-' + [Guid]::NewGuid().ToString('N'))
try {
    # --- Read-JsonFile: els quatre casos en que no hi ha res utilitzable ---
    Assert ($null -eq (Read-JsonFile (Join-Path $jsDir 'no-hi-es.json'))) 'Read-JsonFile: fitxer inexistent -> $null'
    Assert ($null -eq (Read-JsonFile '')) 'Read-JsonFile: ruta buida -> $null'
    [void](New-Item -ItemType Directory -Path $jsDir -Force)
    $jsBuit = Join-Path $jsDir 'buit.json'
    [System.IO.File]::WriteAllText($jsBuit, '')
    Assert ($null -eq (Read-JsonFile $jsBuit)) 'Read-JsonFile: fitxer buit -> $null'
    [System.IO.File]::WriteAllText($jsBuit, "   `n  ")
    Assert ($null -eq (Read-JsonFile $jsBuit)) 'Read-JsonFile: nomes espais -> $null'
    $jsMal = Join-Path $jsDir 'corrupte.json'
    [System.IO.File]::WriteAllText($jsMal, '{"a": 1, tallat')
    Assert ($null -eq (Read-JsonFile $jsMal)) 'Read-JsonFile: JSON truncat -> $null (no peta)'

    # --- Write-JsonFile: anada i tornada, sense BOM, i crea la carpeta ---
    $jsSub = Join-Path (Join-Path $jsDir 'a') 'b'
    $jsOut = Join-Path $jsSub 'dades.json'
    $jsObj = [pscustomobject]@{
        Version = 1
        Nom     = "Accents: cal que hi siguin"
        Llista  = @('u', 'dos')
        Nested  = [pscustomobject]@{ Fons = [pscustomobject]@{ Valor = 42 } }
    }
    Write-JsonFile $jsOut $jsObj 8
    Assert (Test-Path -LiteralPath $jsOut) 'Write-JsonFile: crea la carpeta de desti si cal'

    $jsBytes = [System.IO.File]::ReadAllBytes($jsOut)
    $jsTeBom = ($jsBytes.Length -ge 3 -and $jsBytes[0] -eq 0xEF -and $jsBytes[1] -eq 0xBB -and $jsBytes[2] -eq 0xBF)
    AssertEq $jsTeBom $false 'Write-JsonFile: escriu UTF-8 SENSE BOM'

    $jsLlegit = Read-JsonFile $jsOut
    Assert ($null -ne $jsLlegit) 'Write-JsonFile + Read-JsonFile: anada i tornada'
    AssertEq ([int]$jsLlegit.Version) 1 'anada i tornada: valor simple'
    AssertEq ([string]$jsLlegit.Nom) 'Accents: cal que hi siguin' 'anada i tornada: accents intactes'
    AssertEq (@($jsLlegit.Llista).Count) 2 'anada i tornada: la llista es conserva'
    AssertEq ([int]$jsLlegit.Nested.Fons.Valor) 42 'anada i tornada: la -Depth arriba al fons'

    # --- No queda cap temporal, i sobreescriure funciona ---
    AssertEq (@(Get-ChildItem -Path $jsSub -Filter '*.tmp' -File).Count) 0 'Write-JsonFile: no deixa cap .tmp enrere'
    Write-JsonFile $jsOut ([pscustomobject]@{ Version = 2 }) 4
    AssertEq ([int](Read-JsonFile $jsOut).Version) 2 'Write-JsonFile: sobreescriu el fitxer existent'
    AssertEq (@(Get-ChildItem -Path $jsSub -Filter '*.tmp' -File).Count) 0 'Write-JsonFile: tampoc en deixa en sobreescriure'

    # --- La -Depth es del crider: massa poca TRUNCA (per aixo no te valor per defecte) ---
    $jsFons = Join-Path $jsSub 'fons.json'
    Write-JsonFile $jsFons $jsObj 2
    Assert (([string](Read-JsonFile $jsFons).Nested.Fons) -notmatch '^\s*$') 'Write-JsonFile: amb -Depth curta el fons es trunca (contracte del crider)'
} finally {
    if (Test-Path -LiteralPath $jsDir) { Remove-Item -LiteralPath $jsDir -Recurse -Force -ErrorAction SilentlyContinue }
}



Write-Host "`n--- ConfigJs.ps1: PowerShell llegint docs/config.js ---"
# PER QUE. _CorreuConfig portava QUATRE expressions regulars escampades, una per
# clau, i cadascuna exigia cometes DOBLES i el nom literal. Amb cometes simples,
# amb la clau comentada o amb una plantilla, la clau es quedava BUIDA en silenci
# i l'enviament de correu deixava de funcionar sense dir per que. Zero proves.
#
# Aquesta prova fa correr el lector contra el docs/config.js DE DEBO: si algu el
# reformata, ho diu la suite abans que es trenqui res.
$cjRoot = Split-Path -Parent (Split-Path -Parent $TestsDir)
$cjReal = Read-ConfigJs
foreach ($cjK in @('EMAILJS_PUBLIC_KEY','EMAILJS_SERVICE_ID','EMAILJS_TEMPLATE_ID','EMAIL_FROM_NAME',
                   'DRIVE_ENTRADA_FOLDER_ID','DRIVE_PROCESSATS_FOLDER_ID','DRIVE_DADES_FOLDER_ID',
                   'GOOGLE_CLIENT_ID')) {
    Assert (-not [string]::IsNullOrWhiteSpace((Get-ConfigJsValue $cjReal $cjK))) ("config.js real: hi ha " + $cjK)
}

# Els tres IDs de Drive han de venir d'AQUI i de cap altre lloc: abans estaven
# duplicats a suport/config.ps1 i el manual demanava escriure'ls dues vegades.
AssertEq (Get-ConfigJsValue $cjReal 'DRIVE_ENTRADA_FOLDER_ID') ([string]$DriveEntradaId) 'DriveEntradaId surt de config.js'
AssertEq (Get-ConfigJsValue $cjReal 'DRIVE_PROCESSATS_FOLDER_ID') ([string]$DriveProcessatsId) 'DriveProcessatsId surt de config.js'
AssertEq (Get-ConfigJsValue $cjReal 'DRIVE_DADES_FOLDER_ID') ([string]$DriveDadesId) 'DriveDadesId surt de config.js'

# I que cap dels tres no torni a apareixer escrit a suport/config.ps1.
$cjCfgPs1 = Get-Content -LiteralPath (Join-Path (Join-Path $cjRoot 'suport') 'config.ps1') -Raw -Encoding UTF8
$cjDup = @()
foreach ($cjV in @([string]$DriveEntradaId, [string]$DriveProcessatsId, [string]$DriveDadesId)) {
    if (-not [string]::IsNullOrWhiteSpace($cjV) -and $cjCfgPs1.Contains($cjV)) { $cjDup += $cjV }
}
AssertEq $cjDup.Count 0 ('cap ID de Drive duplicat a config.ps1' + $(if ($cjDup.Count) { ' -> ' + ($cjDup -join ', ') } else { '' }))

# --- Formats que el lector ha d'aguantar ---
$cjText = @'
// Un comentari qualsevol.
window.CONFIG = {
  AMB_DOBLES: "valor-doble",
  AMB_SIMPLES: 'valor-simple',
  // COMENTADA: "no-hauria-de-sortir",
  BUIDA: "",
  AMB_ESPAIS   :   "amb-espais"
};
'@
$cjP = Read-ConfigJs $cjText
AssertEq (Get-ConfigJsValue $cjP 'AMB_DOBLES') 'valor-doble' 'Read-ConfigJs: cometes dobles'
AssertEq (Get-ConfigJsValue $cjP 'AMB_SIMPLES') 'valor-simple' 'Read-ConfigJs: cometes SIMPLES (abans es perdia)'
AssertEq (Get-ConfigJsValue $cjP 'AMB_ESPAIS') 'amb-espais' 'Read-ConfigJs: espais al voltant dels dos punts'
AssertEq (Get-ConfigJsValue $cjP 'COMENTADA' '(cap)') '(cap)' 'Read-ConfigJs: una linia comentada NO compta'
AssertEq (Get-ConfigJsValue $cjP 'BUIDA' '(defecte)') '(defecte)' 'Get-ConfigJsValue: clau buida -> valor per defecte'
AssertEq (Get-ConfigJsValue $cjP 'NO_HI_ES' '(defecte)') '(defecte)' 'Get-ConfigJsValue: clau inexistent -> valor per defecte'
AssertEq ((Read-ConfigJs "// nomes un comentari`nres a veure").Count) 0 'Read-ConfigJs: text sense claus -> res, i no peta'


Write-Host "`n--- Excel.ps1: la seqüencia compartida de la fulla Estesa ---"
# PER QUE. Set funcions obrien l'Excel, buscaven la fulla "Estes", en llegien la
# matriu i tancaven, cada una amb la seva copia de vint linies. Ara la seqüencia
# es UNA, i aquestes proves la fan correr amb un DOBLE de COM -pscustomobject +
# Add-Member, el mateix patro que la prova de Write-InformeDocx-, que es l'unica
# manera de provar-la en un Linux sense Excel.
#
# TOT EL BLOC VA DINS D'UN try. Sense aixo, una excepcio que s'escapi -per
# exemple si el tancament de Read-FullaEstesa tornes a petar dins del finally-
# MATA el bloc sencer i les asercions de despres no s'executen mai... i la suite
# segueix dient "0 FAIL", perque nomes compta el que s'ha arribat a comprovar.
# Es la mateixa lliçó del throw que va matar mitja suite (vegeu CLAUDE.md).
{
  try {
    # L'Excel torna una matriu 2D amb els indexs comencant per 1. PowerShell no
    # tria l'overload de tres arguments d'Array::CreateInstance (aplana els dos
    # int[] en un de sol), aixi que la demanem per reflexio. I la coma del
    # 'return' es obligatoria: una matriu 2D retornada d'una funcio l'aplana el
    # pipeline igual que una llista.
    $ci = [Array].GetMethod('CreateInstance', [Type[]]@([Type], [int[]], [int[]]))
    function _XlMatriu([int]$files, [int]$cols) {
        return ,($ci.Invoke($null, @([object], [int[]]@($files, $cols), [int[]]@(1, 1))))
    }
    function _XlDoble([int]$nFiles, [int]$nCols, [string]$nomFulla = 'Estes') {
        $m = $null
        if ($nFiles -ge 0) {
            $m = _XlMatriu ($nFiles + 1) $nCols
            for ($c = 1; $c -le $nCols; $c++) { $m[1, $c] = "H$c" }
            # PARENTESIS a ($i+1): la coma lliga mes fort que el +, i "$m[$i+1, $c]"
            # es llegiria com "$m[$i + (1,$c)]". Trampa ja documentada al CLAUDE.md.
            for ($i = 1; $i -le $nFiles; $i++) {
                for ($c = 1; $c -le $nCols; $c++) { $m[($i + 1), $c] = "r${i}c$c" }
            }
        }
        $sh = [pscustomobject]@{ Name = $nomFulla; UsedRange = [pscustomobject]@{ Value2 = $m } }
        $wb = [pscustomobject]@{ Sheets = @($sh) }
        $wb | Add-Member ScriptMethod Close { param($q) $script:_xlTancat++ } -Force
        $wb | Add-Member ScriptMethod Save { $script:_xlDesat++ } -Force
        $wbs = [pscustomobject]@{}
        # Un HASHTABLE capturat i no $script: dins del bloc: amb .GetNewClosure()
        # el $script: es el de la closure, no el d'aquestes proves.
        $obert = @{ NomesLectura = $null }
        $script:_xlObert = $obert
        $wbs | Add-Member ScriptMethod Open { param($p, $a, $b) $obert.NomesLectura = $b; $wb }.GetNewClosure() -Force
        $ex = [pscustomobject]@{ Visible = $true; DisplayAlerts = $true; Workbooks = $wbs }
        $ex | Add-Member ScriptMethod Quit { $script:_xlQuit++ } -Force
        $script:_xlFals = $ex; $script:_xlTancat = 0; $script:_xlQuit = 0; $script:_xlDesat = 0
    }
    # Substitueix NOMES la creacio de l'Excel; tota la resta de Read-FullaEstesa
    # es el codi de produccio tal qual.
    $srcXl = Get-Content -LiteralPath (Join-Path $rootRepo (Join-Path 'suport' 'Excel.ps1')) -Raw
    $srcXl = $srcXl.Replace(
        'try { $excel = New-Object -ComObject Excel.Application } catch { $excel = $null }',
        '$excel = $script:_xlFals')
    Invoke-Expression $srcXl
    $fx = [pscustomobject]@{ FullName = 'prova.xlsx' }

    # 1. LA FORMA DE CONSUMIR-LA. El cos torna ,@(...) i el crider ASSIGNA i
    #    torna ,@($out). El cas d'UN SOL registre es l'unic que distingeix la
    #    forma bona de la dolenta: amb 'return (Read-FullaEstesa ...)' directe
    #    hi arribava l'objecte PELAT en lloc d'un array.
    function _XlLlegeix($f) {
        $out = Read-FullaEstesa $f {
            param($x)
            $recs = @()
            for ($r = 2; $r -le $x.Rows; $r++) { $recs += [pscustomobject]@{ Id = $x.Data[$r, 1] } }
            return ,@($recs)
        }
        return ,@($out)
    }
    # S'ASSIGNA primer, que es com ho fan els tres criders de debo
    # (Precintades:249, Ruta:977, Coordenades:1344). Amb '@(_XlLlegeix $fx).Count'
    # a pel el compte dona SEMPRE 1: el pipeline desenrotlla el resultat i l'@()
    # el torna a embolcallar. La regla val tambe aqui.
    foreach ($n in 0, 1, 2, 5) {
        _XlDoble $n 2
        $recs = _XlLlegeix $fx
        AssertEq (@($recs).Count) $n "Read-FullaEstesa: $n registres arriben sencers al crider"
    }
    _XlDoble 1 2
    $un = _XlLlegeix $fx
    AssertEq ([string](@($un)[0].Id)) 'r1c1' 'Read-FullaEstesa: amb UN registre no arriba l''objecte pelat'

    # 1b. EL LECTOR DE CEL.LA ve amb el context. Estava copiat als CINC cossos
    #     -Activitats, ControlsPeriodics, Ruta, Precintades i Coordenades-,
    #     identic fins a l'espaiat. Es comprova que retalla, que tolera els
    #     nulls i el fora de rang, i -aixo es el que calia mesurar- que el
    #     $data i el $cols que el COS es declara pel seu compte NO el despisten:
    #     el bloc porta .GetNewClosure() i es queda els de Read-FullaEstesa.
    _XlDoble 2 2
    $celR = Read-FullaEstesa $fx {
        param($x)
        $get = $x.Cel
        $data = 'JO SOC UN ALTRE'; $cols = 1
        return "[$(& $get 2 1)][$(& $get 2 9)][$(& $get 3 2)]"
    }
    AssertEq $celR '[r1c1][][r2c2]' '$x.Cel: llegeix, i el $data del cos no el despista'

    # 2. Les capcaleres de la fila 1, consumides dins del cos.
    foreach ($nc in 1, 2, 5) {
        _XlDoble 2 $nc
        $h = Read-FullaEstesa $fx { param($x) return "$(@($x.Headers).Count)|$($x.Headers[0])" }
        AssertEq $h "$nc|H1" "_HeadersDeFila1: $nc columnes (el cas d'1 es el que enxampa la cadena pelada)"
    }

    # 3. Un Excel BUIT no es un error: el cos es crida igual i decideix ell.
    _XlDoble -1 0
    $buit = Read-FullaEstesa $fx { param($x) "$($x.Rows)|$($x.Cols)|$(@($x.Headers).Count)" }
    AssertEq $buit '0|0|0' 'Read-FullaEstesa: Excel buit -> el cos rep 0 files i decideix'

    # 4. EL DEFECTE DE L'ORFE. Les tres copies de rutes/ feien el Close i el Quit
    #    SENSE try: si el Close petava, el Quit no s'executava i quedava un
    #    EXCEL.EXE corrent amb el fitxer agafat. Aqui es comprova que es tanca
    #    tot i que el cos LLANCI.
    _XlDoble 3 2
    $peto = ''
    try { Read-FullaEstesa $fx { param($x) throw 'el cos peta' } } catch { $peto = $_.Exception.Message }
    AssertEq $peto 'el cos peta' 'Read-FullaEstesa: l''error del cos es propaga'
    AssertEq $script:_xlTancat 1 'Read-FullaEstesa: tanca el llibre encara que el cos peti'
    AssertEq $script:_xlQuit   1 'Read-FullaEstesa: ...i surt de l''Excel (res d''EXCEL.EXE orfe)'

    # 5. Si la fulla no hi es, el missatge diu com es diuen les que hi ha.
    _XlDoble 2 2 'Resum'
    $errF = ''
    try { Read-FullaEstesa $fx { param($x) 1 } } catch { $errF = $_.Exception.Message }
    Assert ($errF.Contains('Resum')) 'Read-FullaEstesa: si no troba la fulla, diu quines hi ha'

    # 5b. -Desa (l'"Excel per importar" de Coordenades). Sense, el llibre s'obre
    #     NOMES LECTURA i no es desa mai; amb, s'obre per escriure i es desa
    #     un cop, nomes si el cos acaba be.
    _XlDoble 2 2
    [void](Read-FullaEstesa $fx { param($x) 1 })
    AssertEq "$($script:_xlObert.NomesLectura)|$($script:_xlDesat)" 'True|0' 'Read-FullaEstesa: per defecte, nomes lectura i sense desar'
    _XlDoble 2 2
    [void](Read-FullaEstesa $fx { param($x) 1 } -Desa)
    AssertEq "$($script:_xlObert.NomesLectura)|$($script:_xlDesat)|$($script:_xlTancat)" 'False|1|1' 'Read-FullaEstesa -Desa: obre per escriure, desa un cop i tanca'
    _XlDoble 2 2
    try { [void](Read-FullaEstesa $fx { param($x) throw 'a mig escriure' } -Desa) } catch { }
    AssertEq "$($script:_xlDesat)|$($script:_xlTancat)|$($script:_xlQuit)" '0|1|1' 'Read-FullaEstesa -Desa: si el cos peta NO desa, pero tanca i surt'

    # 6. _NormalitzaText: un sol normalitzador per als DOS processos.
    AssertEq (_NormalitzaText ('  Est' + [char]0x00E8 + 's  ')) 'estes' '_NormalitzaText: sense accents, sense espais, en minuscules'
    AssertEq (_NormalitzaText $null) '' '_NormalitzaText: $null -> cadena buida'
  } catch {
    Assert $false ("Excel.ps1: una excepcio s'ha escapat del bloc de proves -> " + $_.Exception.Message)
  }
}.Invoke() | Out-Null

Write-Host "`n--- Nomes Excel.ps1 obre l'Excel per COM (guard) ---"
# PER QUE. Set funcions creaven la seva propia instancia d'Excel i tres d'elles
# ni comprovaven el $null ni protegien el tancament. Amb un sol lloc, arreglar-ho
# alla val per a totes; aquest guard es el que impedeix que en torni a apareixer
# una de nova sense adonar-se'n.
#
# SeguimentGia.ps1 es l'UNICA excepcio, i esta raonada al seu codi: no nomes
# llegeix, tambe copia la fulla dins d'un llibre NOU amb la mateixa instancia i
# l'exporta a PDF, o sigui que necessita l'Excel obert mes enlla del cos.
# Es mira NOMES el codi de produccio: les proves parlen del literal per forca
# (l'han de substituir pel doble), i comptar-les seria un fals positiu.
$excelPermes = @('Excel.ps1', 'SeguimentGia.ps1')
$obrenExcel = @()
foreach ($f in $ps1Tots) {
    if ($f.FullName -like ('*' + [System.IO.Path]::DirectorySeparatorChar + 'tests' + [System.IO.Path]::DirectorySeparatorChar + '*')) { continue }
    $t = [System.IO.File]::ReadAllText($f.FullName)
    if ($t.Contains('New-Object -ComObject Excel.Application') -and ($excelPermes -notcontains $f.Name)) {
        $obrenExcel += $f.Name
    }
}
AssertEq $obrenExcel.Count 0 ('nomes Excel.ps1 (i SeguimentGia) obren l''Excel' + $(if ($obrenExcel.Count) { ' -> ' + ($obrenExcel -join ', ') } else { '' }))

Write-Host "`n--- Nomes Motor.ps1 obre el Word per COM (guard) ---"
# PER QUE. New-WordApp (Motor.ps1) ja feia tres coses que calen sempre: la guarda
# del $null amb un missatge que diu que passa, Visible/DisplayAlerts, i
# AutomationSecurity = 1, que es el que impedeix que el Word obri en VISTA
# PROTEGIDA els fitxers d'una unitat de xarxa. QUATRE llocs se la saltaven amb un
# New-Object a pel:
#
#   EnviarCorreu.ps1       sense CAP guarda del $null, i sense AutomationSecurity
#   VistaWord.ps1          guarda propia, sense AutomationSecurity
#   Informes.ps1           guarda propia, sense AutomationSecurity  (.doc antics)
#   ControlsPeriodics.ps1  copia sencera, amb un missatge pitjor
#
# I els informes viuen a "I:\...", que es exactament el cas per al qual
# New-WordApp porta aquella linia. Aquest guard es el que impedeix que en torni a
# apareixer un de nou sense adonar-se'n.
$wordPermes = @('Motor.ps1')
$obrenWord = @()
foreach ($f in $ps1Tots) {
    if ($f.FullName -like ('*' + [System.IO.Path]::DirectorySeparatorChar + 'tests' + [System.IO.Path]::DirectorySeparatorChar + '*')) { continue }
    $t = [System.IO.File]::ReadAllText($f.FullName)
    if ($t.Contains('New-Object -ComObject Word.Application') -and ($wordPermes -notcontains $f.Name)) {
        $obrenWord += $f.Name
    }
}
AssertEq $obrenWord.Count 0 ('nomes Motor.ps1 obre el Word' + $(if ($obrenWord.Count) { ' -> ' + ($obrenWord -join ', ') } else { '' }))

# I que New-WordApp segueixi fent les tres coses: si algu li tragues
# l'AutomationSecurity, els quatre criders ho perdrien tots alhora i en silenci.
$srcMotor = [System.IO.File]::ReadAllText((Join-Path $rootRepo (Join-Path 'suport' 'Motor.ps1')))
Assert ($srcMotor.Contains('$w.AutomationSecurity = 1')) 'New-WordApp posa AutomationSecurity (res de Vista protegida)'
Assert ($srcMotor.Contains('param([switch]$Opcional)')) 'New-WordApp te -Opcional (qui pot continuar sense Word)'

# I L'OUTLOOK, igual: en un sol lloc (New-OutlookApp, CorreuVia.ps1). Fins a
# l'octubre de 2026 nomes l'obria Controls periodics; amb la tria EmailJS /
# Outlook (Enviar correu i Recordatoris) en serien tres, i cada un s'hauria fet
# la seva guarda del $null i el seu "no facis Quit()". Nomes es mira el CODI
# (regla 9: els comentaris poden citar el que ja no hi es).
$outlookPermes = @('CorreuVia.ps1')
$obrenOutlook = @()
foreach ($f in $ps1Tots) {
    if ($f.FullName -like ('*' + [System.IO.Path]::DirectorySeparatorChar + 'tests' + [System.IO.Path]::DirectorySeparatorChar + '*')) { continue }
    $codi = (@([System.IO.File]::ReadAllLines($f.FullName)) | Where-Object { -not $_.TrimStart().StartsWith('#') }) -join "`n"
    if ($codi -match 'ComObject\s+Outlook\.Application' -and ($outlookPermes -notcontains $f.Name)) { $obrenOutlook += $f.Name }
}
AssertEq ($obrenOutlook -join ', ') '' 'nomes CorreuVia.ps1 obre l''Outlook (New-OutlookApp)'


Write-Host "`n--- El correu: una manera de fer HTML i una d'omplir variables ---"
# PER QUE. _RecCosHtml (Recordatoris) i _ControlsCpEmailHtml (Controls
# periodics) eren IDENTIQUES linia a linia, estil inline inclos; i hi havia TRES
# bucles iguals per substituir les variables {X}. Ara l'HTML el fa _CosAHtml i el
# bucle _OmpleVariables; el MAPA de variables el segueix posant cada eina, que es
# l'unica cosa que difereix de debo.

# ELS DOS URLs A LA MATEIXA LINIA. Aquest era un DEFECTE REAL, no una millora:
# la cursiva es "//...//" i un "https://" en porta un "//" a dins, o sigui que
# amb dues adreces seguides l'expressio es menjava tot el tros d'una a l'altra i
# les destrossava totes dues. _TextToHtml ja la feien servir els recordatoris,
# amb un text que l'usuari pot editar. Ara els URLs s'aparten abans de mirar la
# negreta i la cursiva, i es tornen a posar al final.
$dosUrls = _TextToHtml 'Mira https://a.cat i tambe https://b.cat aqui'
Assert ($dosUrls.Contains('<a href="https://a.cat">')) 'dos URLs a una linia: el primer segueix sent un enllac'
Assert ($dosUrls.Contains('<a href="https://b.cat">')) 'dos URLs a una linia: i el segon tambe'
Assert (-not $dosUrls.Contains('<i>')) 'dos URLs a una linia: el "//" d''un http ja no obre cap cursiva'
AssertEq (_TextToHtml 'amb //cursiva// de debo') 'amb <i>cursiva</i> de debo' 'la cursiva de debo segueix funcionant'
AssertEq (_TextToHtml 'i **negreta** amb https://x.cat/a?b=1&c=2') 'i <b>negreta</b> amb <a href="https://x.cat/a?b=1&amp;c=2">https://x.cat/a?b=1&amp;c=2</a>' 'negreta i URL amb & escapat, tot alhora'
AssertEq (_TextToHtml '') '' '_TextToHtml: text buit -> buit'

# _OmpleVariables: nomes el bucle; el mapa el posa el crider.
AssertEq (_OmpleVariables 'GIA {A} i {B}' ([ordered]@{ '{A}' = '1'; '{B}' = 'dos' })) 'GIA 1 i dos' '_OmpleVariables: substitueix les claus del mapa'
AssertEq (_OmpleVariables 'sense res' ([ordered]@{})) 'sense res' '_OmpleVariables: mapa buit -> text igual'
AssertEq (_OmpleVariables 'queda {NOCONEC}' ([ordered]@{ '{A}' = '1' })) 'queda {NOCONEC}' '_OmpleVariables: una clau que no hi es es queda tal qual'
AssertEq (_OmpleVariables 'text' $null) 'text' '_OmpleVariables: sense mapa no peta'

# Guard: cap tercera copia de l'estil inline del cos del correu.
$copiesEstil = 0
foreach ($f in $ps1Tots) {
    if ($f.FullName -like ('*' + [System.IO.Path]::DirectorySeparatorChar + 'tests' + [System.IO.Path]::DirectorySeparatorChar + '*')) { continue }
    $t = [System.IO.File]::ReadAllText($f.FullName)
    $copiesEstil += ([regex]::Matches($t, 'font-family:Segoe UI,Arial,sans-serif;font-size:11pt')).Count
}
AssertEq $copiesEstil 1 'l''estil del cos del correu viu en UN sol lloc (_CosAHtml)'


Write-Host "`n--- L'editor d'assumpte + cos: una sola pantalla ---"
# PER QUE. Hi havia TRES pantalles gairebe iguals, amb les MATEIXES coordenades
# (textos del mobil, avis de control periodic, text d'una campanya de
# recordatoris): ~100 linies cadascuna per pintar dues etiquetes, dos quadres,
# una linia d'ajuda i tres botons. Ara la pantalla es Show-EditorAssumpteCos
# (UiComuns.ps1) i cada eina hi posa NOMES el que difereix de debo: que vol dir
# DESAR i que vol dir RESTAURAR, tots dos com a scriptblock.
#
# La finestra es WinForms i no es pot obrir aqui; el que si que es pot provar es
# el mecanisme del qual depen tot: que un scriptblock passat com a PARAMETRE
# segueixi veient els LOCALS de la funcio que el va escriure quan qui el crida es
# un handler d'una altra funcio. Si no fos aixi, el bloc -Desa dels textos del
# mobil rebria un $textos buit i DESAR S'ENDURIA LA LLISTA DE CCO en silenci.
# Esta MESURAT que funciona sense .GetNewClosure() -per aixo no se n'hi ha posat
# cap-, i aquesta prova ho deixa clavat: validada substituint el bloc per un de
# fet amb [scriptblock]::Create, que no te scope de definicio, i comprovant que
# el valor arriba BUIT.
{
  try {
    function _EacMotor([scriptblock]$Desa, [scriptblock]$Restaurar) {
        # El handler SI que porta closure, com els de la pantalla de debo.
        $h = { "$(& $Desa 'v') | $(& $Restaurar)" }.GetNewClosure()
        return (& $h)
    }
    function _EacCrider {
        $textos = @{ bcc = 'CCO' }
        $clau   = 'requeriments'
        return (_EacMotor -Desa { param($v) "desa:$($textos.bcc)/$v" } -Restaurar { "rest:$clau" })
    }
    AssertEq (_EacCrider) 'desa:CCO/v | rest:requeriments' 'un scriptblock parametre veu els locals de qui el va escriure'
  } catch {
    Assert $false ("editor assumpte+cos: excepcio -> " + $_.Exception.Message)
  }
}.Invoke() | Out-Null

# Les tres eines han de passar per la pantalla compartida, i cap d'elles pot
# tornar a muntar-se la seva.
$eacFitxers = @{
    'EmailTextos.ps1'     = 'Invoke-EmailTextos'
    'ControlsCpEmail.ps1' = 'Invoke-ControlsCpEmailTextos'
    'Recordatoris.ps1'    = 'Invoke-RecordatorisTextos'
}
foreach ($nom in $eacFitxers.Keys) {
    $t = [System.IO.File]::ReadAllText((Join-Path $rootRepo (Join-Path 'suport' $nom)))
    Assert ($t.Contains('Show-EditorAssumpteCos')) "$nom : $($eacFitxers[$nom]) passa per la pantalla compartida"
    Assert (-not ($t -match "(?m)^\s*\`$lblH\.Font\s*=")) "$nom : ja no es torna a muntar la pantalla pel seu compte"
}
# ...i la pantalla viu en UN sol lloc.
$copiesEac = 0
foreach ($f in $ps1Tots) {
    if ($f.FullName -like ('*' + [System.IO.Path]::DirectorySeparatorChar + 'tests' + [System.IO.Path]::DirectorySeparatorChar + '*')) { continue }
    $copiesEac += ([regex]::Matches([System.IO.File]::ReadAllText($f.FullName), 'function Show-EditorAssumpteCos')).Count
}
AssertEq $copiesEac 1 'Show-EditorAssumpteCos esta definida UNA sola vegada'

# El TextBox multilinia de WinForms nomes ensenya CRLF i els cossos es desen amb
# LF. Ara la conversio es fa en UN sol lloc (abans cada pantalla ho havia de
# recordar, i la de recordatoris NO ho feia).
$srcUi = [System.IO.File]::ReadAllText((Join-Path $rootRepo (Join-Path 'suport' 'UiComuns.ps1')))
Assert ($srcUi.Contains('$Cos -replace "`r?`n", "`r`n"')) 'l''editor normalitza a CRLF en pintar'
Assert ($srcUi.Contains('$tbC.Text -replace "`r`n", "`n"')) 'l''editor torna a LF en desar'


Write-Host "`n--- Cap .json s'escriu fora de Json.ps1 (guard) ---"
# PER QUE. Quan tot el JSON va passar per Json.ps1 en va quedar UN de fora:
# Activitats.ps1 escrivia activitats.json amb 'Set-Content -Encoding UTF8'. Hi
# perdia dues coses i les dues es noten al disc:
#
#   1. BOM. Set-Content -Encoding UTF8 al PowerShell 5.1 n'hi posa, i el MATEIX
#      contingut que puja a Drive (Save-DriveJson) no en porta: dues copies del
#      mateix fitxer amb codificacio diferent.
#   2. No era ATOMIC. I activitats.json es tota la base d'activitats del mobil:
#      una escriptura interrompuda el deixa truncat, i tots els lectors tracten
#      un JSON corrupte igual que un que no hi es. El mobil es quedaria sense
#      base sense dir res.
#
# Es mira el codi de produccio: una linia amb Set-Content o WriteAllText que
# tingui '.json' a la vista (la mateixa linia o les tres anteriors, que es on hi
# sol anar el Join-Path del nom).
$jsonAPel = @()
foreach ($f in $ps1Tots) {
    if ($f.FullName -like ('*' + [System.IO.Path]::DirectorySeparatorChar + 'tests' + [System.IO.Path]::DirectorySeparatorChar + '*')) { continue }
    if ($f.Name -eq 'Json.ps1') { continue }
    $ln = [System.IO.File]::ReadAllLines($f.FullName)
    # Els comentaris de BLOC compten: la capcalera de Settings.ps1 explicava
    # com es desava ABANS i el guard la va enxampar. (El comentari estava
    # desfasat de debo -deia Set-Content i el codi ja feia Write-JsonFile-, o
    # sigui que el guard va servir d'alguna cosa; pero no ha de mirar text.)
    $dinsBloc = $false
    for ($i = 0; $i -lt $ln.Count; $i++) {
        $l = $ln[$i]
        if ($l -match '<#') { $dinsBloc = $true }
        if ($dinsBloc) { if ($l -match '#>') { $dinsBloc = $false }; continue }
        if ($l -match '^\s*#') { continue }
        if ($l -notmatch 'Set-Content|WriteAllText') { continue }
        $desde = [Math]::Max(0, $i - 3)
        $ctx = ($ln[$desde..$i] -join "`n")
        if ($ctx -match '\.json') { $jsonAPel += ($f.Name + ':' + ($i + 1)) }
    }
}
AssertEq $jsonAPel.Count 0 ('cap .json escrit fora de Json.ps1' + $(if ($jsonAPel.Count) { ' -> ' + ($jsonAPel -join ', ') } else { '' }))

# I que activitats.json hi passi de debo.
$srcAct = [System.IO.File]::ReadAllText((Join-Path $rootRepo (Join-Path 'suport' 'Activitats.ps1')))
# Des de l'octubre de 2026 el desa Save-ADadesDrive (tambe el planol del mobil).
Assert ($srcAct.Contains("Save-ADadesDrive 'activitats.json'") -and $srcAct.Contains('Write-JsonText (Join-Path $DriveDadesDir $nom) $text')) 'activitats.json s''escriu amb Write-JsonText (UTF-8 sense BOM i atomic), via Save-ADadesDrive'


Write-Host "`n--- El nom del fitxer de sortida: un sol sanejat ---"
# PER QUE. Hi havia TRES funcions que feien el nom i NO deien el mateix:
# _GetOutputFileName (Document.ps1) posava '_' i nomes sanejava el GIA;
# _LlicNomFitxer i _MnsNomFitxer posaven '-' i sanejaven el nom sencer. El
# MATEIX caracter dolent donava un nom diferent segons quin informe fessis.
# Ara el sanejat es un (_SanejaNomFitxer) i les dues bessones -que nomes es
# diferenciaven en com trien el $curt- comparteixen _NomInformeFitxer.
AssertEq (_SanejaNomFitxer 'a/b:c*d?e"f<g>h|i\i') 'a-b-c-d-e-f-g-h-i-i' '_SanejaNomFitxer: tots els caracters que Windows no admet'
AssertEq (_SanejaNomFitxer 'sense res a treure') 'sense res a treure' '_SanejaNomFitxer: no toca el que ja va be'
AssertEq (_NomInformeFitxer ([datetime]'2026-09-04') 'LlicReq' '1433') '2026-09-04_LlicReq_GIA 1433.docx' '_NomInformeFitxer: data_curt_GIA'
AssertEq (_NomInformeFitxer ([datetime]'2026-09-04') 'LlicReq' '')     '2026-09-04_LlicReq.docx'          '_NomInformeFitxer: sense GIA, sense el tros del GIA'

# LES TRES han de sanejar IGUAL: es el que no passava.
$sanejats = @(
    (_GetOutputFileName 'REQ1' 'A/B'),
    (_LlicNomFitxer ([datetime]'2026-09-04') 'requeriment' 'A/B'),
    (_MnsNomFitxer  ([datetime]'2026-09-04') 'mns' 'A/B')
)
foreach ($n in $sanejats) { Assert ($n.Contains('A-B')) "les tres families sanegen igual ('-'): $n" }
Assert (-not (($sanejats -join '') -match 'A_B')) 'cap familia sanejant amb "_" (era la discrepancia)'

# El parametre $titular de _LlicNomFitxer era MORT: el crider i les proves el
# passaven i el cos no el feia servir mai. Fora.
$srcLlic = _SrcLlicencia
Assert (-not ($srcLlic -match 'function _LlicNomFitxer\([^)]*titular')) '_LlicNomFitxer ja no te el parametre mort $titular'


# ELS COMENTARIS CITEN EL CODI DOLENT, i han de poder fer-ho: aquests guards i
# els fitxers que vigilen expliquen com era abans, amb el codi defectuos escrit
# a dins. Un guard que llegeixi el text cru s'enganxa al comentari -hi han caigut
# les primeres versions de dos d'ells-. Per aixo es mira NOMES el codi.
function _SenseComentaris([string]$ruta) {
    $sb = New-Object System.Text.StringBuilder
    $dinsComentari = $false
    foreach ($l in [System.IO.File]::ReadAllLines($ruta)) {
        if ($dinsComentari) { if ($l.Contains('#>')) { $dinsComentari = $false }; continue }
        if ($l.TrimStart().StartsWith('<#')) { if (-not $l.Contains('#>')) { $dinsComentari = $true }; continue }
        if ($l.TrimStart().StartsWith('#')) { continue }
        [void]$sb.AppendLine($l)
    }
    return $sb.ToString()
}

# LA BASE D'ACTIVITATS, SEMPRE PER LA COPIA DEL DISC (desembre 2026): qui
# cridi Initialize-ActivitatsCache directament torna a obrir l'Excel cada
# vegada, que es el que feia lenta la pestanya de l'ID GIA. Fora
# d'Activitats.ps1, nomes Get-ActivitatsCacheFitxer.
$crInit = @(Get-ChildItem -LiteralPath (Split-Path -Parent $TestsDir) -Filter '*.ps1' -Recurse |
    Where-Object { $_.FullName -notmatch '[\\/]tests[\\/]' -and $_.Name -ne 'Activitats.ps1' } |
    Where-Object { (_SenseComentaris $_.FullName) -match 'Initialize-ActivitatsCache' } | ForEach-Object { $_.Name })
AssertEq ($crInit -join ',') '' 'la base d''activitats nomes es llegeix per Get-ActivitatsCacheFitxer (amb la copia del disc)'

# MODTRANS: la tria favorable / desfavorable del final (desembre 2026).
$srcLl = _SenseComentaris (Join-Path (Split-Path -Parent $TestsDir) 'Llicencia.ps1')
Assert ($srcLl.Contains('Desfavorable = [bool]$st.MnsDesfavorable') -and $srcLl.Contains('Select-LlicFase $pre $false (_MnsOpcionsSentit)')) 'l''assistent fa la tria del final i la passa al document'
Assert (($srcLl -match '\$st\.MnsAdjunts = @\(\)\s+\$step = 23') -and $srcLl.Contains('$step = _MnsPasDespresSentit ([string]$st.Fase) ([bool]$st.MnsDesfavorable)')) 'dels punts es va a la tria (23), i d''alla a les condicions nomes si es favorable'
Assert ($srcLl.Contains('-not $st.MnsDesfavorable -and $null -ne $st.MnsCondActors')) 'en generar, un desfavorable no s''enduu les condicions triades abans'

Write-Host "`n--- Totes les eines automatiques, el MATEIX criteri (guard) ---"
# PER QUE (l'usuari, octubre 2026): "l'eina Recordatoris, que te un estat manual
# i un automatic, aplica el mateix criteri que la resta (Planol activitats,
# Actualitzar base i Copiar informes)".
#
# Recordatoris s'encenia des d'un boto "Automatic..." DINS de l'eina, amb un
# quadre de Si/No/Cancel.lar, mentre les altres tres es commuten des de la
# rajola del menu: la mateixa cosa amb dues interficies. Aquest guard mira les
# DUES bandes, que es el que ho hauria enxampat d'entrada.
$menuAuto = _SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' 'Menu.ps1'))
$rajolesInterruptor = @([regex]::Matches($menuAuto, "Action = '([a-z]+)'; Interruptor = \`$true") | ForEach-Object { $_.Groups[1].Value })
$registreClaus = @($Script:ModesAuto.Keys | ForEach-Object { [string]$_ })
AssertEq (@($rajolesInterruptor | Sort-Object) -join ',') (@($registreClaus | Sort-Object) -join ',') 'cada rajola amb interruptor te entrada al registre, i cada entrada la seva rajola'
Assert ($registreClaus -contains 'recordatoris') 'Recordatoris es commuta des de la rajola, com les altres tres'
# Cada entrada ha de portar el contracte SENCER: si en falta una clau, el menu
# peta en pintar la rajola o -pitjor- l'interruptor no fa res i no ho diu.
foreach ($clau in $registreClaus) {
    $m = $Script:ModesAuto[$clau]
    foreach ($k in @('Titol', 'Actiu', 'DesaActiu', 'UltimMode', 'SiToca', 'Requisit', 'TipA', 'TipM')) {
        Assert ($m.Contains($k)) "el mode automatic '$clau' porta la clau $k"
    }
}
# I no pot quedar la SEGONA interficie: cap boto dins de l'eina que faci el
# mateix que l'interruptor.
$recSrc = _SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' 'Recordatoris.ps1'))
# Compte: el radio 'Automatic' de CADA CAMPANYA es queda, i es un altre
# concepte (si aquella campanya entra a la tanda automatica o no). El que no hi
# pot ser es el BOTO del peu que creava la tasca.
# La finestra viu a RecordatorisPantalla.ps1 (octubre 2026): el guard la mira alla.
$recPantSrc = _SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' 'RecordatorisPantalla.ps1'))
Assert ($recPantSrc.Contains("Nom = 'Send'")) 'el peu de la finestra de Recordatoris es on el guard el busca'
Assert (-not (($recSrc + $recPantSrc) -match "Nom = 'Auto'")) 'Recordatoris ja no te el boto "Automatic..." al peu de l''eina'
Assert (-not ($recPantSrc.Contains("'Campanya activa'"))) 'Recordatoris ja no te la casella "Campanya activa" (el Manual/Automatic ho decideix tot)'
Assert (-not ($recSrc.Contains('function Invoke-RecordatorisTasca'))) 'i la funcio que el servia ja no hi es'
# La comprovacio de les claus d'EmailJS, UNA: la fan servir l'enviament (per
# aturar una tanda) i el Requisit de l'interruptor (per no encendre un automatic
# que no pot enviar res). Si fossin dues, es podria encendre amb unes claus que
# l'enviament no accepta.
# (Octubre 2026: la tanda hi passa per Test-CorreuViaLlest, que per EmailJS
# es Test-CorreuLlest i prou -- l'Outlook no te claus. Viu a CorreuVia.ps1 amb
# _CorreuConfig, que es qui les llegeix.)
$cvSrc = _SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' 'CorreuVia.ps1'))
Assert ($cvSrc.Contains('function Test-CorreuLlest') -and $cvSrc.Contains('function _CorreuConfig')) 'la comprovacio de les claus d''EmailJS viu amb qui les llegeix'
Assert ($cvSrc -match '(?s)function Test-CorreuViaLlest\b.{0,200}?return \(Test-CorreuLlest\)') 'per EmailJS, la via fa la MATEIXA comprovacio (Test-CorreuLlest)'
AssertEq (@([regex]::Matches($recSrc, 'Test-Correu(Via)?Llest')).Count) 2 'Recordatoris hi passa des dels DOS llocs (la tanda i el Requisit)'

# CONTROLS PERIODICS NOMES DESA ESBORRANYS, triis la via que triis: l'usuari
# els revisa i els envia ell. Des que passa per la sessio de CorreuVia.ps1
# (octubre 2026, pel remitent), n'hi hauria prou de canviar-li la via o de
# posar-hi un .Send() perque sortissin sols cap als titulars.
$cceSrc = _SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' 'ControlsCpEmail.ps1'))
$cceObre = @([regex]::Matches($cceSrc, 'Open-CorreuSessio\s+(\S+)') | ForEach-Object { $_.Groups[1].Value })
AssertEq ($cceObre -join ',') "'outlook-esborrany'" 'Controls periodics obre la sessio NOMES en mode esborrany'
Assert (-not ($cceSrc -match '\.Send\(')) 'Controls periodics no envia mai (cap .Send())'

# ELS ESBORRANYS DE LA TASCA AUTOMATICA NO ES PODEN QUEDAR SENSE AVIS: la
# tanda els apunta i el menu ho diu (en obrir-se i al rellotge, perque la
# tasca en pot deixar amb el programa obert). Si un dels dos extrems es
# perdes, els recordatoris es quedarien a Esborranys i constarien com a fets.
$recTandaSrc = _SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' 'Recordatoris.ps1'))
Assert ($recTandaSrc -match '\$silenci[^\n]*Add-CorreuEsborranysPendents') 'la tanda automatica apunta els esborranys pendents'
$menuAvisSrc = _SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' 'Menu.ps1'))
# (Desembre 2026) el rellotge es Invoke-RellotgeAutomatismes (Safata.ps1), el
# mateix al menu i a la safata: l'avis hi ha de ser.
$rellSrc = _SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' 'Safata.ps1'))
AssertEq (@([regex]::Matches($menuAvisSrc, 'Invoke-RellotgeAutomatismes')).Count) 2 'el menu passa el rellotge en obrir-se i cada minut'
Assert ($rellSrc -match '(?s)function Invoke-RellotgeAutomatismes \{.*?Show-AvisEsborranysSiCal.*?\n\}') 'el rellotge (menu i safata) avisa dels esborranys'
# L'AVIS ABANS (desembre 2026): el rellotge buida els pendents, passa els
# SiToca i fa UNA pregunta; i tots els automatismes del rellotge passen per la
# porta (si un la saltes, enviaria sense preguntar).
Assert ($rellSrc -match '(?s)function Invoke-RellotgeAutomatismes \{.*?RellotgeGanxos\.Abans.*?-eq \$false\) \{ return \}.*?SiToca.*?RellotgeGanxos\.Despres.*?\n\}') 'el rellotge: els ganxos d''abans (poden aturar la volta) i els de despres dels SiToca'
AssertEq "$(@($Script:RellotgeGanxos.Abans | ForEach-Object { $_.ToString().Trim() }) -join ',')|$(@($Script:RellotgeGanxos.Despres | ForEach-Object { ($_.ToString().Trim() -split ' ')[0] }) -join ',')" 'Start-AvisAbansVolta|Show-AvisAbansSiCal,Show-AutoFallatSiCal,Show-AutoFallatSiCal,Show-AutoFallatSiCal,Show-AutoFallatSiCal,Show-PubAvisSiCal,Show-GiaBaixadaAvisSiCal,Show-CorreuCuaAvisSiCal,Show-MobilAvisSiCal' 'l''avis abans es al rellotge: pendents nous a cada volta i una sola pregunta despres dels SiToca (i els avisos del mobil, despres)'
foreach ($avPar in @(@('Salut.ps1', 'salut', 'Start-SalutAuto'), @('ExcelErrorsAutomatic.ps1', 'excelerrors', 'Start-ExcelErrorsAuto'), @('SeguimentGiaAutomatic.ps1', 'seguimentgia', 'Start-SeguimentAuto'),
                     @('ControlsPeriodicsAutomatic.ps1', 'controlsperiodics', 'Start-ControlsPeriodicsAuto'), @('PlanolAutomatic.ps1', 'planol', 'Start-PlanolAuto'),
                     @('CopiaInformes.ps1', 'copiarinformes', 'Start-CopiaInformesAuto'), @('InformesEscaneig.ps1', 'informesdb', 'Start-InformesDbAuto'),
                     @('GiaBaixada.ps1', 'giabase', 'Start-GiaBaixada $false'), @('MobilAutomatic.ps1', 'revisarmobil', 'Start-MobilAuto'))) {
    $avSrc = _SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' $avPar[0]))
    Assert ($avSrc.Contains("return (Invoke-AutoConfirmat '" + $avPar[1] + "' { " + $avPar[2] + " })") -and -not ($avSrc -match ('return \(' + [regex]::Escape($avPar[2]) + '\)'))) ($avPar[0] + ': el SiToca passa per l''avis (Invoke-AutoConfirmat)')
}
AssertEq (@($Script:ModesAuto.Keys | Where-Object { $_ -ne 'recordatoris' }) | Sort-Object) (@('controlsperiodics', 'copiarinformes', 'excelerrors', 'giabase', 'informesdb', 'planol', 'revisarmobil', 'salut', 'seguimentgia')) 'els automatismes del rellotge son els nou de la porta (un de nou s''hi ha d''afegir)'
$cfgAvSrc = _SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' 'Configuracio.ps1'))
Assert ($cfgAvSrc.Contains("`$overrides['AvisAbansAuto'] = `$avis") -and $cfgAvSrc.Contains("`$overrides['AvisAbansMinuts'] = [int]`$nudMin.Value")) 'Configuracio desa l''avis de cada automatisme i els minuts'

Write-Host "`n--- La biblioteca del mapa, fixada en un sol lloc (guard) ---"
# PER QUE. La versio del Leaflet i el seu SRI estaven a QUATRE llocs
# independents: els dos mapes de plantilla, l'HTML que es fa Ruta.ps1 i
# docs/precintades.html. I DOS dels quatre no tenien el respatller de jsDelivr.
# Si divergeixen no passa res VISIBLE: el navegador troba un hash que no quadra,
# no carrega el fitxer i NO ho diu; la pagina surt amb "No s'ha pogut carregar
# el mapa" com si fos la connexio.
$mapaHtmlSrc = _SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' (Join-Path 'rutes' 'MapaHtml.ps1')))
$lfVersio = [regex]::Match($mapaHtmlSrc, "\`$Script:LeafletVersio\s*=\s*'([^']+)'").Groups[1].Value
$lfSriCss = [regex]::Match($mapaHtmlSrc, "\`$Script:LeafletSriCss\s*=\s*'([^']+)'").Groups[1].Value
$lfSriJs  = [regex]::Match($mapaHtmlSrc, "\`$Script:LeafletSriJs\s*=\s*'([^']+)'").Groups[1].Value
Assert ($lfVersio -ne '' -and $lfSriCss -ne '' -and $lfSriJs -ne '') 'la versio del Leaflet i els seus SRI son a MapaHtml.ps1'
# A suport/ no hi pot quedar cap pin escrit a ma: tot passa per alla.
$lfFora = New-Object System.Collections.ArrayList
foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $rootRepo 'suport') -Recurse -File | Where-Object { ($_.Extension -in '.ps1', '.html', '.js') -and $_.FullName -notmatch '[\\/](tests|node_modules)[\\/]' })) {
    if ($f.Name -eq 'MapaHtml.ps1') { continue }
    if ([System.IO.File]::ReadAllText($f.FullName) -match 'leaflet@[\d.]+') { [void]$lfFora.Add($f.Name) }
}
AssertEq ($lfFora -join ', ') '' 'cap mapa de suport/ fixa el Leaflet pel seu compte'
# docs/precintades.html NO es pot omplir des del PowerShell -la serveix GitHub
# Pages-, o sigui que alla s'escriu a ma i el guard comprova que coincideixi.
$precHtml = [System.IO.File]::ReadAllText((Join-Path $rootRepo (Join-Path 'docs' 'precintades.html')))
AssertEq (@([regex]::Matches($precHtml, [regex]::Escape('leaflet@' + $lfVersio))).Count) 4 'docs/precintades.html fixa la MATEIXA versio del Leaflet (css i js, amb respatller)'
Assert ($precHtml.Contains($lfSriCss)) 'docs/precintades.html: el SRI del full d''estil coincideix'
Assert ($precHtml.Contains($lfSriJs)) 'docs/precintades.html: el SRI de la biblioteca coincideix'
# I els QUATRE mapes tenen el respatller: n'hi havia dos que no.
Assert ($precHtml.Contains('cdn.jsdelivr.net/npm/leaflet')) 'docs/precintades.html te el respatller de jsDelivr'
foreach ($nom in @('CoordenadesMapa.html', 'PlanolMapa.html')) {
    $t = [System.IO.File]::ReadAllText((Join-Path $rootRepo (Join-Path 'suport' (Join-Path 'rutes' $nom))))
    Assert ($t.Contains('{{leafletCss}}') -and $t.Contains('{{leafletJs}}')) "$nom demana el Leaflet a la plantilla"
}
Assert ((_SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' (Join-Path 'rutes' 'Ruta.ps1')))) -match '\$leafletCss\s*=\s*Get-MapaLeafletCss') 'el mapa de Ruta.ps1 tambe el demana (abans no tenia respatller)'

Write-Host "`n--- docs/ tambe te sostre de mida (guard) ---"
# PER QUE. suport/ te el limit de 1.200 linies des de la primera auditoria, pero
# docs/ -el programa del MOBIL- no en tenia cap, i app.js ja es a 1.167: el
# fitxer mes gros del projecte despres dels de proves. Es el que decideix que
# va dins del paquet que el PC converteix en .docx, o sigui que si creix sense
# mirar-s'ho acabara tenint el mateix problema que va tenir Motor.ps1.
# Mateix disseny que a suport/: un limit i excepcions amb sostre PROPI, un pel
# damunt del que fan ara, perque tampoc no creixin sense pensar-hi.
$docsMaxLinies = 1200
$docsExcepcions = @{ 'app.js' = 1250 }   # el formulari sencer del mobil
$docsGrans = New-Object System.Collections.ArrayList
foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $rootRepo 'docs') -Filter '*.js' -File)) {
    $n = @([System.IO.File]::ReadAllLines($f.FullName)).Count
    $max = if ($docsExcepcions.ContainsKey($f.Name)) { $docsExcepcions[$f.Name] } else { $docsMaxLinies }
    if ($n -gt $max) { [void]$docsGrans.Add($f.Name + " ($n > $max)") }
}
AssertEq ($docsGrans -join ', ') '' ('cap .js de docs/ passa de ' + $docsMaxLinies + ' linies (o del sostre de la seva excepcio)')

Write-Host "`n--- L'arrencada de les eines de rutes/ (EinaBase.ps1) ---"
# PER QUE. Les tres eines de rutes/ corren en un proces propi i totes tres
# carreguen Ruta.ps1 nomes per tenir-ne les funcions, enganyant-lo amb
# $env:RUTA_TEST = '1'. Si la variable es queda posada, la RESTA del proces es
# pensa que corre en mode de proves i no obre cap finestra: l'eina no fa res i
# no peta. Aquell ball estava escrit TRES vegades, identic menys el nom de la
# variable.
#
# EL DOT-SOURCE NO HI POT ENTRAR, i esta MESURAT: ". fitxer.ps1" dins d'una
# funcio carrega a l'ambit de la FUNCIO i les definicions desapareixen en
# tornar. Per aixo a cada eina hi queda el ". Ruta.ps1" amb el seu try/finally,
# i el que es comparteix es la part delicada: el desa/restaura.
. (Join-Path (Split-Path -Parent $TestsDir) (Join-Path 'rutes' 'EinaBase.ps1'))
# Cas 1: la variable NO hi era -> s'ha d'ESBORRAR, no deixar-la buida.
Remove-Item Env:\RUTA_TEST -ErrorAction SilentlyContinue
$ebPrev = Enter-RutaHeadless
AssertEq $env:RUTA_TEST '1' 'Enter-RutaHeadless posa RUTA_TEST a 1'
Exit-RutaHeadless $ebPrev
Assert ($null -eq $env:RUTA_TEST) 'Exit-RutaHeadless deixa la variable com no hi era'
# ...I AQUESTA PROVA NO POT VEURE EL DEFECTE, comprovat: al pwsh 7 de Linux
# "$env:X = $null" ESBORRA la variable, o sigui que escriure Exit-RutaHeadless
# sense el cas del $null passaria igualment aqui. Al Windows PowerShell 5.1 la
# deixa BUIDA, que no es el mateix. Es la mateixa classe de trampa que
# [System.Drawing.Color], que al Linux resol i al 5.1 no. Per tant el cas del
# $null es vigila sobre la FONT, que es l'unic que diu la veritat a les dues
# plataformes.
$ebSrcNull = _SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' (Join-Path 'rutes' 'EinaBase.ps1')))
Assert ($ebSrcNull -match 'if \(\$null -eq \$prev\)[^}]*Remove-Item Env:\\RUTA_TEST') 'Exit-RutaHeadless ESBORRA la variable si abans no hi era (al 5.1, assignar-hi $null la deixaria BUIDA)'
# Cas 2: la variable hi era amb un valor propi -> s'ha de tornar TAL QUAL.
$env:RUTA_TEST = 'valor-de-l-usuari'
$ebPrev = Enter-RutaHeadless
AssertEq $env:RUTA_TEST '1' 'Enter-RutaHeadless la posa a 1 encara que ja hi fos'
Exit-RutaHeadless $ebPrev
AssertEq $env:RUTA_TEST 'valor-de-l-usuari' 'Exit-RutaHeadless torna el valor que hi havia'
Remove-Item Env:\RUTA_TEST -ErrorAction SilentlyContinue
# I que les tres eines hi passin, amb el try/finally: sense ell, si Ruta.ps1
# peta carregant-se la variable es queda posada i el proces segueix mut.
foreach ($nom in @('Precintades.ps1', 'Planol.ps1', 'Coordenades.ps1')) {
    $t = _SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' (Join-Path 'rutes' $nom)))
    Assert ($t -match 'try \{ \. \(Join-Path \$ScriptRoot ''Ruta\.ps1''\) \} finally \{ Exit-RutaHeadless \$prevRuta \}') "$nom carrega Ruta.ps1 amb Enter/Exit-RutaHeadless i try/finally"
    Assert (-not ($t -match 'Remove-Item Env:\\RUTA_TEST')) "$nom no es torna a escriure el desa/restaura pel seu compte"
}
# El fitxer comu NOMES DEFINEIX (el carreguen tres eines en tres processos).
$ebSrc = _SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' (Join-Path 'rutes' 'EinaBase.ps1')))
# Sense SANGRIA: el que compta es que no s'executi res AL NIVELL SUPERIOR. Dins
# d'una funcio, l'Add-Type hi es a posta (Initialize-EinaWinForms). La primera
# versio d'aquest assert mirava '^\s*' i s'enganxava al cos de la funcio.
$ebTopLevel = @([regex]::Matches($ebSrc, '(?m)^(?![\s}])(?!function\b)\S.*$') | ForEach-Object { $_.Value.Trim() })
AssertEq ($ebTopLevel -join ' | ') '' 'EinaBase.ps1 nomes defineix funcions (res al nivell superior)'

Write-Host "`n--- Coses que no tenien un sol lloc (guards) ---"
# 1. LA BASE D'INFORMES. "informes-db.json" es construia a CINC llocs amb el seu
#    Join-Path (InformesEscaneig, Informes, ComprovarExcel, Recordatoris i
#    rutes/Planol). Els noms de les CARPETES de local\ ja vivien nomes a
#    Migracio.ps1; el del FITXER no havia rebut el mateix tracte.
$dbFora = New-Object System.Collections.ArrayList
foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $rootRepo 'suport') -Recurse -Filter '*.ps1' -File | Where-Object { $_.FullName -notmatch '[\\/]tests[\\/]' })) {
    if ($f.Name -eq 'Migracio.ps1') { continue }
    if ((_SenseComentaris $f.FullName) -match "Join-Path[^\r\n]*'informes-db\.json'") { [void]$dbFora.Add($f.Name) }
}
AssertEq ($dbFora -join ', ') '' 'el nom d''informes-db.json nomes es a Migracio.ps1 (Get-InformesDbPath)'
Assert ((_SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' 'Migracio.ps1'))).Contains('function Get-InformesDbPath')) 'Get-InformesDbPath viu amb els noms de les carpetes de local\'

# 2. EL NAVEGADOR QUE DIEM QUE SOM. N'hi havia DOS, iguals menys el sufix
#    ' Edg/126.0': el dia que un servidor es queixes se'n canviaria un de sol.
$uaFitxers = New-Object System.Collections.ArrayList
foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $rootRepo 'suport') -Recurse -Filter '*.ps1' -File | Where-Object { $_.FullName -notmatch '[\\/]tests[\\/]' })) {
    if ((_SenseComentaris $f.FullName) -match "=\s*'Mozilla/5\.0") { [void]$uaFitxers.Add($f.Name) }
}
AssertEq ($uaFitxers -join ', ') 'NormativaDades.ps1' 'un sol user-agent a tot el programa'

# 3. LA FILA "etiqueta + quadre" de Capcalera i d'ActExtrPantalles. NO es fonen
#    -la geometria difereix de debo i la generica demanaria set parametres, que
#    es pitjor que les dues copies-, pero l'ORDRE DELS PARAMETRES ha de ser el
#    mateix: abans una tenia ($label,$y,$tbWidth,$key) i l'altra
#    ($label,$key,$width,$yPos), o sigui que copiar una linia de crida d'una a
#    l'altra COMPILA i posa la clau on va la y.
$filaCap = _SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' 'Capcalera.ps1'))
$filaAct = _SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' 'ActExtrPantalles.ps1'))
$ordreCap = [regex]::Match($filaCap, '\$addRow = \{\s*param\(([^)]*)\)').Groups[1].Value -replace '\s', ''
$ordreAct = [regex]::Match($filaAct, '\$addRow = \{\s*param\(([^)]*)\)').Groups[1].Value -replace '\s', ''
Assert ($ordreCap -ne '' -and $ordreAct -ne '') 'les dues pantalles tenen la seva fila $addRow'
AssertEq $ordreCap $ordreAct 'les dues files "etiqueta + quadre" tenen el MATEIX ordre de parametres'

# 4. ELS NOMS DELS ESTATS. 'Precinte / Cessament' es tornava a escriure a ma a
#    Informes, ComprovarExcel, Recordatoris i rutes/PlanolDades. Tots quatre
#    comparen contra estat_actual: reanomenant un estat, el Where-Object no
#    troba res i l'eina diu "no hi ha cap activitat" en lloc de petar.
#    (Compte: 'Requeriment' tot sol NO entra aqui. A ControlsPeriodics, ModTrans
#    i LlicenciaDades es un TITOL del cataleg de conclusions i una fase de
#    llicencia: un altre concepte, i fondre'ls seria el defecte contrari.)
$estFora = New-Object System.Collections.ArrayList
foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $rootRepo 'suport') -Recurse -Filter '*.ps1' -File | Where-Object { $_.FullName -notmatch '[\\/]tests[\\/]' })) {
    if ($f.Name -eq 'InformesClassificacio.ps1') { continue }
    if ((_SenseComentaris $f.FullName).Contains("'Precinte / Cessament'")) { [void]$estFora.Add($f.Name) }
}
AssertEq ($estFora -join ', ') '' 'cap nom d''estat escrit a ma fora d''InformesClassificacio.ps1'
$clsSrc = _SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' 'InformesClassificacio.ps1'))
Assert ($clsSrc.Contains('$Script:ConclusioBreuOpcions = @(' + "`r`n" + '    $Script:EstatRequeriment,') -or $clsSrc -match '\$Script:ConclusioBreuOpcions = @\(\s*\$Script:EstatRequeriment') 'la llista d''estats es fa amb els noms, no amb literals'
# El proces de rutes/ ha de poder llegir els noms: Planol.ps1 carrega el
# classificador (nomes defineix cadenes i funcions pures).
Assert ((_SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' (Join-Path 'rutes' 'Planol.ps1')))).Contains("'InformesClassificacio.ps1'")) 'el Planol carrega el classificador per saber els noms dels estats'

Write-Host "`n--- Els botons de la banda: una pell i una tira (guard) ---"
# PER QUE. Els quatre (Ajuda, Configuracio, la carpeta i Actualitzar) repetien
# les MATEIXES onze linies de pell, i cada un portava la seva posicio com una
# resta escrita a ma des de la vora dreta: $wForm - 50, - 88, - 126, i el quart
# calculat des del tercer. Les restes NO seguien l'ordre del codi, o sigui que
# afegir-ne un volia tornar a comptar a ma i es podien trepitjar dos botons.
# Ara la pell es de _BotoBanda i la posicio la porta la tira ($tira.X), que va
# de dreta a esquerra. Les posicions que en surten son les mateixes pixel a
# pixel: 20 de marge i 8 entre botons.
$bandaSrc = _SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' 'Menu.ps1'))
Assert ($bandaSrc.Contains('function _BotoBanda')) 'la pell dels botons de la banda es a _BotoBanda'
AssertEq (@([regex]::Matches($bandaSrc, '_BotoBanda \$band \$tira')).Count) 5 'els CINC botons de la banda (amb Aturar) passen per _BotoBanda'
# Cap posicio escrita a ma: ni restes des de la vora dreta, ni des d'un altre boto.
Assert (-not ($bandaSrc -match '\$wForm - \d+\s*\)\s*,\s*13')) 'cap boto de la banda amb la posicio calculada a ma des de la vora'
Assert (-not ($bandaSrc -match '\$btn\w+\.Left - \d+')) 'cap boto de la banda col.locat a partir d''un altre boto'
# La tira comenca al marge de les rajoles i la pell no es repeteix.
Assert ($bandaSrc.Contains('$tira = @{ X = $wForm - 20 }')) 'la tira comenca al mateix marge dret que les rajoles (20)'
# La pell de la BANDA nomes dins de _BotoBanda. (Les rajoles tenen la seva, amb
# un altre color: $Script:BrandMaroonTile. Comptar tots els MouseOverBackColor
# del fitxer barrejaria les dues coses -la primera versio d'aquest assert ho
# feia i donava 3-.)
$iBB = $bandaSrc.IndexOf('function _BotoBanda')
$cosBB = $bandaSrc.Substring($iBB, $bandaSrc.IndexOf('function Select-Mode') - $iBB)
Assert ($cosBB.Contains('$b.BackColor = $Script:BrandMaroonBand') -and $cosBB.Contains('$b.FlatAppearance.MouseOverBackColor = $Script:BrandMaroonDark')) 'la pell del boto de la banda (fons i ratoli a sobre) s''escriu dins de _BotoBanda'
$foraBB = $bandaSrc.Remove($iBB, $cosBB.Length)
Assert (-not ($foraBB.Contains('$Script:BrandMaroonBand'))) 'cap boto de la banda es pinta el fons pel seu compte'

Write-Host "`n--- La paleta de la marca viu en un sol lloc (guard) ---"
# PER QUE. Hi havia QUATRE granats i nomes dos tenien constant: el fosc
# (138,20,38) estava escrit a SET llocs i el de la banda (150,45,60) a QUATRE.
# Que no era estetica sino un defecte ho deia _StylePrimaryButton (UiFinestra):
# dues linies seguides, una llegia $Script:BrandMaroon i la seguent es clavava
# el color del ratoli a sobre. "Canviar-ho en un lloc i que afecti a tot" no era
# veritat per a la meitat de la paleta.
$palColors = @('166, 26, 47', '247, 231, 234', '138, 20, 38', '150, 45, 60')
$palFora = New-Object System.Collections.ArrayList
foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $rootRepo 'suport') -Recurse -Filter '*.ps1' -File | Where-Object { $_.FullName -notmatch '[\\/]tests[\\/]' })) {
    $rel = $f.FullName.Substring((Join-Path $rootRepo 'suport').Length + 1).Replace('\', '/')
    if ($rel -eq 'UiFinestra.ps1') { continue }   # l'unic lloc on hi poden ser
    $t = _SenseComentaris $f.FullName
    foreach ($c in $palColors) {
        if ($t -match ([regex]::Escape('FromArgb(' + $c + ')'))) { [void]$palFora.Add($rel + ' -> ' + $c) }
    }
}
AssertEq ($palFora -join ', ') '' 'cap granat de la marca escrit a ma fora d''Initialize-BrandColors'
$palSrc = _SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' 'UiFinestra.ps1'))
Assert ($palSrc.Contains('function Initialize-BrandColors')) 'la paleta es a UiFinestra.ps1, que carreguen els DOS processos'
foreach ($v in @('BrandMaroon', 'BrandMaroonSoft', 'BrandMaroonDark', 'BrandMaroonBand')) {
    Assert ($palSrc -match ('\$Script:' + $v + '\s*=\s*\[System\.Drawing\.Color\]')) "la paleta defineix $v"
}
# EL GUARD DE HEADLESS VA AL CRIDADOR. El tipus [System.Drawing.Color] es resol
# en COMPILAR el cos de la funcio, abans de la primera linia: un "if headless
# { return }" a dins no aturaria res (la trampa de _BuildCaixetiImageBase64, i
# el dia que un color va caure al cos d'un fitxer el motor sencer va petar en
# headless i l'usuari es va quedar sense vistes ni dades del mobil).
Assert (-not ($palSrc -match '(?s)function Initialize-BrandColors\s*\{[^}]*HeadlessTest')) 'Initialize-BrandColors NO es guarda ella mateixa del headless (el tipus es resol en compilar)'
foreach ($nom in @('UiComuns.ps1', 'rutes/Ruta.ps1')) {
    $t = _SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' $nom))
    Assert ($t -match 'if \(-not \$Script:HeadlessTest\) \{ Initialize-BrandColors \}') "$nom crida la paleta amb el guard de headless al cridador"
}

Write-Host "`n--- Les finestres de progres no segresten el programa (guard) ---"
# PER QUE (l'usuari, octubre 2026): "a vegades el programa no em deixa sortir
# del programa i quan clico fora em parpelleja i es posa vermell l'icona".
#
# Les tres finestres de progres amb Cancel.lar tenien un FormClosing aixi:
#
#     if ($cancel.Running) { $cancel.Flag = $true; $e.Cancel = $true }
#
# ...sense mirar el CloseReason. Un FormClosing que cancel.la TOTS els motius no
# nomes atura la X de l'usuari: atura ApplicationExitCall (sortir del programa)
# i WindowsShutDown (apagar l'ordinador). Mentre una tanda corria, el programa
# NO ES PODIA TANCAR.
#
# I sense Owner eren finestres de PRIMER NIVELL: amb la graella encara oberta i
# modal, la barra de tasques ensenyava DOS botons del programa; clicant el de la
# graella -que la modal te inhabilitada- Windows no hi podia anar i ho deia
# PARPELLEJANT i posant el boto en taronja.
$progFitxers = @('UiComuns.ps1', 'CopiaInformes.ps1', 'PdfSignar.ps1')
foreach ($nom in $progFitxers) {
    $t = _SenseComentaris (Join-Path $rootRepo (Join-Path 'suport' $nom))
    Assert ($t.Contains('[System.Windows.Forms.Form]::ActiveForm')) "$nom : la finestra de progres es lliga a la que l'ha oberta (Owner)"
    Assert ($t.Contains('$form.ShowInTaskbar = $false')) "$nom : i no estrena un segon boto a la barra de tasques"
}
# Cada "si la tanda corre, cancel.la el tancament" ha de mirar el MOTIU.
$cancelSenseMotiu = New-Object System.Collections.ArrayList
foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $rootRepo 'suport') -Recurse -Filter '*.ps1' -File | Where-Object { $_.FullName -notmatch '[\\/]tests[\\/]' })) {
    $t = _SenseComentaris $f.FullName
    foreach ($m in [regex]::Matches($t, '(?s)\$cancel\.Running.{0,400}?\$e\.Cancel = \$true')) {
        if (-not $m.Value.Contains('UserClosing')) { [void]$cancelSenseMotiu.Add($f.Name) }
    }
}
AssertEq ($cancelSenseMotiu -join ', ') '' 'cap finestra de tanda bloqueja el tancament sense mirar el CloseReason'

Write-Host "`n--- Dos blocs mes que eren el mateix ---"
# 1. LA CARCASSA DE LA FINESTRA DE PROGRES AMB CANCEL.LAR era identica -23
#    linies, fins a les coordenades- a "Enviar correu (esborranys)" i a "Generar
#    informes": nomes canviava el titol. Ara es Show-ProgresCancel (UiComuns.ps1).
#    El que en fa una peca de debo es el detall delicat: el hashtable $cancel i
#    el FormClosing que converteix el tancament en cancel.lacio mentre la tanda
#    corre. Fer-ho malament no dona error, deixa el programa penjat.
#    Les altres dues finestres amb Cancel.lar NO hi entren, i es a posta:
#    "Copiar informes" (CopiaInformes.ps1) comenca en marquee i passa a continua a
#    mig cami despres d'una confirmacio, i la de "Word a PDF" (PdfSignar.ps1) es
#    d'una altra mida i porta la seva comptabilitat. Son parents, no la mateixa
#    finestra. Per aixo el guard no compta copies: diu QUI ha de passar-hi i qui
#    no pot tornar a muntar-se-la.
$srcProg = [System.IO.File]::ReadAllText((Join-Path $rootRepo (Join-Path 'suport' 'UiComuns.ps1')))
Assert ($srcProg.Contains('function Show-ProgresCancel')) 'la finestra de progres amb Cancel.lar viu a UiComuns.ps1'
foreach ($nom in @('ControlsCpEmail.ps1', 'ControlsPeriodics.ps1')) {
    $t = [System.IO.File]::ReadAllText((Join-Path $rootRepo (Join-Path 'suport' $nom)))
    Assert ($t.Contains('Show-ProgresCancel')) "$nom passa per Show-ProgresCancel"
    Assert (-not ($t.Contains('$cancel.Running) { $cancel.Flag = $true; $e.Cancel = $true }'))) "$nom ja no es munta la carcassa pel seu compte"
}

# 2. EL MODEL DE LA TRIA. _SeccionsTriades converteix l'estat de les caselles en
#    la llista de seccions, i estava copiada linia a linia (42) a Paquet.ps1: la
#    pantalla del Pas 3 i el cami "des d'un paquet del mobil" muntaven el mateix
#    model pel seu compte. Si divergissin, el mobil i el PC generarien informes
#    DIFERENTS amb la mateixa tria. Es pura, o sigui que es pot provar aqui.
$secProva = @(
    [pscustomobject]@{ Title = 'Incendis'; Items = @(
        [pscustomobject]@{ Kind='intro'; Short='intro'; BodyLines=@('text'); Children=@() },
        [pscustomobject]@{ Kind='item'; Short='BIE'; BodyLines=@('cos'); Children=@(
            [pscustomobject]@{ Kind='child'; Short='fill1'; BodyLines=@('c1') },
            [pscustomobject]@{ Kind='child'; Short='fill2'; BodyLines=@('c2') }) },
        [pscustomobject]@{ Kind='item'; Short='Extintors'; BodyLines=@('cos'); Children=@() }
    )}
)
$cs = @{}
$cs[(_ItemKey 'Incendis' 'BIE')] = $true
$cs[(_ItemKey 'Incendis' 'BIE' 'fill2')] = $true
$tri = @(_SeccionsTriades $secProva $cs)
AssertEq $tri.Count 1 '_SeccionsTriades: nomes la seccio que te alguna cosa triada'
$itemsTri = @($tri[0].Items | Where-Object { $_.Kind -eq 'item' })
AssertEq $itemsTri.Count 1 '_SeccionsTriades: nomes l''item marcat'
AssertEq ([string]$itemsTri[0].Short) 'BIE' '_SeccionsTriades: i es el que toca'
AssertEq (@($itemsTri[0].Children).Count) 1 '_SeccionsTriades: nomes el fill marcat'
AssertEq ([string]@($itemsTri[0].Children)[0].Short) 'fill2' '_SeccionsTriades: i es el fill que toca'
Assert ([bool](@($tri[0].Items | Where-Object { $_.Kind -eq 'intro' }).Count -ge 1)) '_SeccionsTriades: l''intro de la seccio es conserva'
AssertEq (@(_SeccionsTriades $secProva @{}).Count) 0 '_SeccionsTriades: res marcat -> cap seccio'

# ----------------------------------------------------------------------------
# GUARD: System.Drawing / WinForms NO es poden TOCAR en carregar el fitxer
# ----------------------------------------------------------------------------
# En headless (Actualitzar.bat, RecordatorisAuto, les proves) Motor.ps1 NO fa
# l'Add-Type de System.Windows.Forms ni System.Drawing. Un
# [System.Drawing.Color] a AMBIT D'SCRIPT s'avalua EN CARREGAR el fitxer i
# llavors peta amb "No se encuentra el tipo [System.Drawing.Color]" -- i s'endu
# el motor SENCER, no nomes aquella eina.
#
# Va passar de debo (setembre 2026): quatre colors de botons a EnviarCorreu.ps1
# a ambit d'script van deixar l'usuari sense vistes en Word, sense dades del
# mobil i sense refresc del Drive a cada Actualitzar.bat. La suite NO ho va
# veure perque al pwsh 7 de Linux System.Drawing.Color viu a
# System.Drawing.Primitives (sempre carregada) i al PowerShell 5.1 del Windows
# viu a System.Drawing.dll (que allà no s'ha carregat).
#
# La convencio del projecte ja hi era ($Script:BrandMaroon a UiComuns.ps1):
# declarar a $null i omplir dins d'un "if (-not $Script:...Headless...)".
# Dins d'una FUNCIO si que hi poden anar: nomes s'avalua quan es crida, i
# aquestes nomes les crida la interficie.
Write-Host "`n--- Guard: cap System.Drawing/WinForms avaluat en carregar ---"
$dwFora = New-Object System.Collections.ArrayList
$dwArrel = Split-Path -Parent $TestsDir
Get-ChildItem -Recurse -Filter '*.ps1' $dwArrel |
    Where-Object { $_.FullName -notmatch '[\\/]tests[\\/]' } | ForEach-Object {
    $dwF = $_
    $dwAst = [System.Management.Automation.Language.Parser]::ParseFile($dwF.FullName, [ref]$null, [ref]$null)
    foreach ($dwT in $dwAst.FindAll({ param($x) $x -is [System.Management.Automation.Language.TypeExpressionAst] }, $true)) {
        $dwNom = [string]$dwT.TypeName.FullName
        if ($dwNom -notmatch '^System\.(Drawing|Windows\.Forms)\.') { continue }
        # Pujant per l'arbre: dins d'una funcio -> be (no s'avalua en carregar);
        # dins d'un if que miri una bandera de headless -> be (esta protegit).
        $dwP = $dwT.Parent
        $dwOk = $false
        while ($null -ne $dwP) {
            if ($dwP -is [System.Management.Automation.Language.FunctionDefinitionAst]) { $dwOk = $true; break }
            if ($dwP -is [System.Management.Automation.Language.IfStatementAst]) {
                foreach ($dwC in $dwP.Clauses) {
                    if ([string]$dwC.Item1.Extent.Text -match 'Headless') { $dwOk = $true; break }
                }
                if ($dwOk) { break }
            }
            $dwP = $dwP.Parent
        }
        if (-not $dwOk) {
            [void]$dwFora.Add(($dwF.Name + ':' + $dwT.Extent.StartLineNumber + ' ' + $dwNom))
        }
    }
}
Assert ($dwFora.Count -eq 0) ("System.Drawing/WinForms avaluat en carregar (peta en headless): " + ($dwFora -join '; '))

Write-Host "`n--- La FITXA D'AJUDA no pot arribar a l'informe del titular ---"
# PER QUE UN GUARD I NO NOMES LA PROVA DE COMPOSICIO. La prova de 05 comprova el
# comportament d'AVUI: que sense -AmbAjuda no s'emet res. El que ha de durar es
# que NINGU no posi mai aquell interruptor al cami de l'informe. La fitxa porta
# el criteri intern ("competencia: Industria; l'Ajuntament nomes ho constata") i
# a l'informe del titular seria un document municipal explicant per que no pot
# exigir el que hi acaba de demanar.
$fitxersPs = @(Get-ChildItem -Path (Join-Path $rootRepo 'suport') -Filter '*.ps1' -Recurse -File |
               Where-Object { $_.FullName -notmatch '[\\/]tests[\\/]' })
# Es busquen les CRIDES (una linia que crida Build-CatalegBlocs passant-li
# -AmbAjuda), no la paraula: la declaracio de la funcio i els comentaris que
# expliquen l'interruptor tambe la porten i no son cap perill.
$ambAjuda = @()
foreach ($f in $fitxersPs) {
    foreach ($ln in @([System.IO.File]::ReadAllLines($f.FullName))) {
        if ($ln -match 'Build-CatalegBlocs' -and $ln -match '\-AmbAjuda') { $ambAjuda += $f.Name; break }
    }
}
AssertEq ($ambAjuda -join ',') 'VistaWord.ps1' 'Build-CatalegBlocs -AmbAjuda nomes es crida a VistaWord.ps1 (la vista de consulta)'

# I el cataleg que es publica al mobil tampoc no se l'endu: alla el formulari
# nomes ha de tenir el text del requeriment.
$dirDadesAj = Join-Path $rootRepo (Join-Path 'docs' 'dades')
foreach ($d in @(Get-ChildItem -Path $dirDadesAj -Filter 'cataleg-*.json' -File -ErrorAction SilentlyContinue)) {
    $cru = [System.IO.File]::ReadAllText($d.FullName)
    Assert (-not ($cru -match '"[Aa]juda"')) ($d.Name + ' : el cataleg del mobil no porta fitxes d''ajuda')
}

Write-Host "`n--- Les fitxes d'ajuda dels ESTRUCTURALS estan ben formades ---"
# Un camp mal escrit ("competència" amb accent, "revisió" en lloc de "revisat")
# no peta: es llegeix com a buit i la fitxa surt incompleta SENSE dir res. Aixo
# ho caca aqui.
$camps = @('norma', 'enllac', 'criteri', 'vigencia', 'aplica', 'competencia', 'revisat')
function _GuardAjuda($nodes, $ruta, $acc) {
    foreach ($n in @($nodes)) {
        if ($null -eq $n) { continue }
        $on = ($ruta + ' > ' + [string]$n.titol)
        if ($null -ne $n.ajuda) {
            $claus = @($n.ajuda.PSObject.Properties.Name)
            foreach ($k in $claus) {
                if ($camps -notcontains $k) { [void]$acc.Add($on + ' : camp desconegut "' + $k + '"') }
            }
            if ([string]::IsNullOrWhiteSpace([string]$n.ajuda.norma))    { [void]$acc.Add($on + ' : fitxa sense norma') }
            if ([string]::IsNullOrWhiteSpace([string]$n.ajuda.criteri))  { [void]$acc.Add($on + ' : fitxa sense criteri') }
            if ([string]::IsNullOrWhiteSpace([string]$n.ajuda.vigencia)) { [void]$acc.Add($on + ' : fitxa sense vigencia') }
            # L'enllac pot ser BUIT -una ordenança municipal o una norma UNE no
            # tenen text consolidat en linia-, pero si hi es ha de ser un URL:
            # una referencia a mitges no obriria res i no es veuria fins que algu
            # hi cliques.
            $urlAj = [string]$n.ajuda.enllac
            if (-not [string]::IsNullOrWhiteSpace($urlAj) -and $urlAj -notmatch '^https://') {
                [void]$acc.Add($on + ' : l''enllac ha de comencar per https:// i es "' + $urlAj + '"')
            }
            $rev = [string]$n.ajuda.revisat
            if (-not [string]::IsNullOrWhiteSpace($rev) -and $rev -notmatch '^\d{4}-\d{2}$') {
                [void]$acc.Add($on + ' : "revisat" ha de ser AAAA-MM i es "' + $rev + '"')
            }
            if ([string]$n.tipus -notin @('item', 'subitem')) {
                [void]$acc.Add($on + ' : nomes els items i subitems poden portar fitxa (es "' + [string]$n.tipus + '")')
            }
        }
        if ($n.fills) { _GuardAjuda $n.fills $on $acc }
    }
}
$problemes = New-Object System.Collections.ArrayList
foreach ($j in @(Get-ChildItem -Path (Join-Path $rootRepo 'ESTRUCTURALS') -Filter '*.json' -File)) {
    $oj = Get-Content -LiteralPath $j.FullName -Raw -Encoding UTF8 | ConvertFrom-Json
    _GuardAjuda $oj.nodes $j.BaseName $problemes
}
AssertEq $problemes.Count 0 ("cap fitxa d'ajuda mal formada" + $(if ($problemes.Count) { " (n'hi ha $($problemes.Count), p.ex. " + $problemes[0] + ')' } else { '' }))

Write-Host "`n--- El Pas 3 no ha de tornar a tenir tooltip als nodes ---"
# Amb 254 punts a l'arbre, el globus del tooltip saltava mentre baixaves la
# llista i tapava els punts del costat. El text del requeriment es llegeix al
# panell de la dreta i el criteri, a la fitxa d'ajuda: cap dels dos vol un
# tooltip. Es un canvi facil de desfer sense adonar-se'n (una linia), per aixo
# hi ha guard.
$srcSel = [System.IO.File]::ReadAllText((Join-Path $rootRepo (Join-Path 'suport' 'SeleccioItems.ps1')))
Assert (-not ($srcSel -match 'ShowNodeToolTips')) 'SeleccioItems.ps1: l''arbre del Pas 3 no activa els tooltips de node'
Assert (-not ($srcSel -match '\.ToolTipText\s*=')) 'SeleccioItems.ps1: cap node del Pas 3 no posa ToolTipText'
# ...pero el de Llicencia SI que en te: alli l'arbre es d'un sol informe i el
# tooltip hi segueix sent util. Si aixo canvies, el guard de dalt seria mentida.
$srcLl = _SrcLlicencia
Assert ($srcLl -match 'ShowNodeToolTips') 'Llicencia.ps1: l''arbre de Llicencia si que conserva els tooltips'

Write-Host "`n--- La VERSIO de les vistes puja quan canvia com es veuen ---"
# Les vistes nomes es regeneren si el JSON es mes nou que el .docx; si canvia el
# FORMAT i no es puja la versio, les que ja existeixen es queden amb l'aspecte
# antic per sempre. Va passar amb la fitxa d'ajuda: el gris no sortia perque el
# .docx de l'usuari no es refeia mai.
$srcVw = [System.IO.File]::ReadAllText((Join-Path $rootRepo (Join-Path 'suport' 'VistaWord.ps1')))
Assert ($srcVw -match 'Format-Ajuda|AmbAjuda') 'VistaWord.ps1: la vista demana la fitxa d''ajuda'
Assert ([bool]($Script:VistaWordVersio -ge 11)) ('VistaWordVersio >= 11 (la vista de LLIC ja no escriu "[[URL]]" com a text); ara es ' + $Script:VistaWordVersio)

Write-Host "`n--- Llicencia: els camps de cada punt NO es sincronitzen amb els dels altres ---"
# El registre de camps (Camps.ps1) SINCRONITZA els controls que porten el mateix
# nom: a REQ1 es el que toca, un camp val el mateix a tot l'informe. A la
# pantalla de documentacio de Llicencia cada punt es un document diferent i el
# seu "Id Firmadoc" tambe. El registre era UN per a tota la pantalla, i els
# quadres dels punts ja visitats (trets del panell pero vius) rebien el que
# s'escrivia al punt nou: l'informe del GIA 924 va sortir amb el mateix Id
# Firmadoc als cinc punts d'ABANS.
#
# LA REGLA, dita pel parser: a Llicencia.ps1, el registre que es passa a
# _RenderRichInto s'ha de crear (_NewFieldRegistry) DINS del mateix scriptblock
# que el fa servir -la pintada d'un sol punt-, no a fora.
$astLlR = [System.Management.Automation.Language.Parser]::ParseInput((_SrcLlicencia), [ref]$null, [ref]$null)
$crRender = @($astLlR.FindAll({ param($a)
    $a -is [System.Management.Automation.Language.CommandAst] -and $a.GetCommandName() -eq '_RenderRichInto' }, $true))
Assert ($crRender.Count -ge 1) 'Llicencia.ps1: el guard troba les crides a _RenderRichInto'
$malRegistre = @()
foreach ($cr in $crRender) {
    $els = @($cr.CommandElements)
    $argReg = $els[$els.Count - 1]
    if (-not ($argReg -is [System.Management.Automation.Language.VariableExpressionAst])) {
        $malRegistre += ('linia ' + $cr.Extent.StartLineNumber + ': el registre no es una variable'); continue
    }
    $nomReg = $argReg.VariablePath.UserPath
    # El scriptblock mes proper que conte la crida.
    $blocR = $cr.Parent
    while ($null -ne $blocR -and -not ($blocR -is [System.Management.Automation.Language.ScriptBlockAst])) { $blocR = $blocR.Parent }
    $creat = @($blocR.FindAll({ param($a)
        $a -is [System.Management.Automation.Language.AssignmentStatementAst] -and
        $a.Left -is [System.Management.Automation.Language.VariableExpressionAst] -and
        $a.Left.VariablePath.UserPath -eq $nomReg -and
        $a.Right.Extent.Text -match '_NewFieldRegistry' }, $true))
    if ($creat.Count -eq 0) { $malRegistre += ('linia ' + $cr.Extent.StartLineNumber + ': $' + $nomReg + ' ve de fora de la pintada') }
}
AssertEq $malRegistre.Count 0 ('Llicencia.ps1: cada pintada fa el SEU registre de camps' + $(if ($malRegistre.Count) { ' -> ' + ($malRegistre -join ' | ') } else { '' }))

Write-Host "`n--- 'Ho poso al seu coneixement' sempre separat de la frase d'abans ---"
# Peticio de l'usuari (setembre 2026): la frase de tancament quedava enganxada
# a la conclusio. Cada informe hi arriba per un cami diferent (conclusions de
# REQ1/TERMINI/MNS, tancament de Llicencia, els dos d'ACT_EXTR), o sigui que es
# vigila sobre els FITXERS D'OR de tots els informes: just davant de la frase hi
# ha d'haver la crida a Format-SeparaAnterior (que posa la linia en blanc si no
# n'hi ha ja una). Les vistes no hi entren: no son informes.
$dirOr = Join-Path $TestsDir 'dades'
$senseSep = @()
$ambFrase = 0
foreach ($fo in @(Get-ChildItem -LiteralPath $dirOr -Filter 'emit-*.txt' | Where-Object { $_.Name -notlike 'emit-vista-*' })) {
    $lin = @([System.IO.File]::ReadAllLines($fo.FullName))
    for ($i = 0; $i -lt $lin.Count; $i++) {
        if ($lin[$i] -notmatch '\|Ho poso al seu coneixement') { continue }
        $ambFrase++
        if ($i -eq 0 -or $lin[$i - 1] -ne 'SEPARA|') { $senseSep += $fo.Name }
    }
}
Assert ($ambFrase -ge 10) "el guard troba la frase de tancament als informes ($ambFrase)"
AssertEq ($senseSep -join ', ') '' 'tots els informes separen "Ho poso al seu coneixement" de la frase d''abans'
Assert (_EsFraseTancament '**Ho poso al seu coneixement als efectes oportuns,**') '_EsFraseTancament: la reconeix amb negreta'
Assert (-not (_EsFraseTancament 'Cornella de Llobregat,')) '_EsFraseTancament: la resta no'

Write-Host "`n--- Format.ps1: el format va AL RANG, mai al cursor ---"
# LA TRAMPA: activar el format al cursor ($sel.Font.Bold = 1), escriure i
# desactivar-lo. El "desactivar" actua sobre el format d'escriptura del punt
# d'insercio i el Word no sempre l'hi aplica: sortien items SENCERS en negreta.
# Format-Item es va arreglar; el titol de bloc, el de CONCLUSIONS, la mida dels
# enllacos i la negreta/cursiva del text (Type-RichText) encara ho feien aixi
# fins que es va unificar tot a _EscriuRang.
#
# Aqui es fan servir les funcions DE DEBO de Format.ps1 (no els dobles de
# FormatDoubles.ps1) contra un Word SIMULAT que apunta cada canvi de format i a
# qui s'ha fet: al cursor ("cursor.") o a un tros de text ("rang[a,b].").
if (-not ('FakeWordSel' -as [type])) {
    Add-Type -TypeDefinition @'
using System; using System.Collections.Generic; using System.Text;
public class FakeLog { public List<string> L = new List<string>(); }
public class FakeFont {
    FakeLog log; string qui;
    public FakeFont(FakeLog l, string q) { log = l; qui = q; }
    void P(string n, object v) { log.L.Add(qui + "." + n + "=" + Convert.ToString(v, System.Globalization.CultureInfo.InvariantCulture)); }
    object b, i, u, s, c, n;
    public object Bold { get { return b; } set { b = value; P("Bold", value); } }
    public object Italic { get { return i; } set { i = value; P("Italic", value); } }
    public object Underline { get { return u; } set { u = value; P("Underline", value); } }
    public object Size { get { return s; } set { s = value; P("Size", value); } }
    public object Color { get { return c; } set { c = value; P("Color", value); } }
    public object Name { get { return n; } set { n = value; } }
}
public class FakeListFormat { public void RemoveNumbers() { } public void ApplyNumberDefault() { } }
public class FakeRange {
    public int Start; public int End; public FakeFont Font; public FakeListFormat ListFormat = new FakeListFormat(); public string Text;
}
public class FakeHyperlink { public FakeRange Range; }
public class FakeHyperlinks { FakeDoc d; public FakeHyperlinks(FakeDoc x) { d = x; } public FakeHyperlink Add(FakeRange r, string url) { d.Log.L.Add("enllac[" + r.Start + "," + r.End + "]"); FakeHyperlink h = new FakeHyperlink(); h.Range = r; return h; } }
public class FakeDoc {
    public StringBuilder Text = new StringBuilder(); public FakeLog Log = new FakeLog(); public FakeHyperlinks Hyperlinks;
    public FakeDoc() { Hyperlinks = new FakeHyperlinks(this); }
    public FakeRange Range(int a, int b) { FakeRange r = new FakeRange(); r.Start = a; r.End = b; r.Font = new FakeFont(Log, "rang[" + a + "," + b + "]"); r.Text = Text.ToString(a, b - a); return r; }
}
public class FakePara { public double LeftIndent, FirstLineIndent, SpaceBefore, SpaceAfter; public object Alignment, OutlineLevel; }
public class FakeParagraphs { FakeDoc d; public FakeParagraphs(FakeDoc x) { d = x; }
    public FakeRange Item(int i) { string t = d.Text.ToString(); int k = t.LastIndexOf('\r'); FakeRange r = new FakeRange(); r.Text = t.Substring(k + 1) + "\r"; return r; } }
public class FakeWordSel {
    public FakeDoc Document = new FakeDoc(); public FakeFont Font; public FakePara ParagraphFormat = new FakePara(); public FakeParagraphs Paragraphs;
    public FakeWordSel() { Font = new FakeFont(Document.Log, "cursor"); Paragraphs = new FakeParagraphs(Document); }
    public FakeRange Range { get { int p = Document.Text.Length; FakeRange r = new FakeRange(); r.Start = p; r.End = p; r.Font = Font; return r; } }
    public void TypeText(string t) { Document.Text.Append(t); }
    public void TypeParagraph() { Document.Text.Append('\r'); }
}
'@
}
& {
    # Les funcions DE DEBO, en aquest ambit (tapen els dobles nomes aqui dins).
    . (Join-Path (Split-Path -Parent $TestsDir) 'Format.ps1')
    $fs = New-Object FakeWordSel
    Format-Item $fs '1.' 'Cal **aportar** el //certificat// ara'
    Format-BlockTitle $fs 'Documentacio abans'
    Format-ConclusionHeader $fs 'CONCLUSIONS'
    Format-Url $fs 'https://exemple.cat/x'
    Format-Body $fs 'No es disposa' -Bold
    Format-Plain $fs 'Petit' -Size 9
    Format-Ajuda $fs 'Fitxa'
    Format-Bullet $fs 'Un **pic**' -IsChild -First
    Format-Section $fs 'seccio'; Format-Subsection $fs 'Sub'; Format-Note $fs 'nota'; Format-Label $fs 'etiqueta'
    Format-Conclusion $fs 'Ho poso'; Format-ListItem $fs 'l'; Format-Spacer $fs
    $log = @($fs.Document.Log.L)
    $txt = $fs.Document.Text.ToString()
    # Cap format ACTIVAT al cursor: nomes els "=0" del reset i la mida del cos.
    $cursorMal = @($log | Where-Object { $_ -match '^cursor\.(Bold|Italic|Underline)=(?!0$)' -or ($_ -match '^cursor\.Size=' -and $_ -ne ('cursor.Size=' + $Script:ReportFormatConfig.BodyFontSize)) -or ($_ -match '^cursor\.Color=' -and $_ -ne ('cursor.Color=' + $Script:WdColorAutomatic)) })
    AssertEq ($cursorMal -join ' | ') '' 'Format.ps1: cap Format-* activa negreta/cursiva/subratllat/mida AL CURSOR'
    # I el que toca, al RANG EXACTE.
    function _RangDe([string]$tros) { $i = $txt.IndexOf($tros); return ('rang[' + $i + ',' + ($i + $tros.Length) + ']') }
    Assert ($txt.Contains('1. Cal aportar el certificat ara')) 'Format.ps1: el text surt sense les marques ** i //'
    Assert ($log -contains ((_RangDe '1. ') + '.Bold=True')) 'Format-Item: el numero en negreta, al seu rang'
    Assert ($log -contains ((_RangDe 'aportar') + '.Bold=True')) 'Type-RichText: la **negreta** al rang del tros'
    Assert ($log -contains ((_RangDe 'certificat') + '.Italic=True')) 'Type-RichText: la //cursiva// al rang del tros'
    # (Amb .StartsWith i no amb -like: "rang[12,20]" porta claudators, i en un
    # patro de -like son una CLASSE DE CARACTERS -la trampa de sempre-.)
    $negOk = @('1. ', 'aportar', 'CONCLUSIONS', 'No es disposa', 'pic') | ForEach-Object { (_RangDe $_) + '.Bold=True' }
    $negAltres = @($log | Where-Object { $_.StartsWith('rang') -and $_.EndsWith('.Bold=True') -and -not ($negOk -contains $_) })
    AssertEq ($negAltres -join ' | ') '' 'Format.ps1: cap altre tros en negreta'
    Assert ($log -contains ((_RangDe 'DOCUMENTACIO ABANS') + '.Underline=1')) 'Format-BlockTitle: el subratllat, al rang del titol'
    Assert ($log -contains ((_RangDe 'CONCLUSIONS') + '.Bold=True')) 'Format-ConclusionHeader: la negreta, al rang'
    Assert ($log -contains ((_RangDe 'https://exemple.cat/x') + '.Size=' + $Script:ReportFormatConfig.UrlFontSize)) 'Format-Url: la mida de l''enllac, al rang'
    Assert ($log -contains ('enllac[' + $txt.IndexOf('https://exemple.cat/x') + ',' + ($txt.IndexOf('https://exemple.cat/x') + 21) + ']')) 'Format-Url: l''hipervincle, sobre el mateix rang'
    Assert ($log -contains ((_RangDe 'No es disposa') + '.Bold=True')) 'Format-Body -Bold: al rang'
    Assert ($log -contains ((_RangDe 'Petit') + '.Size=9')) 'Format-Plain -Size: al rang'
    Assert ($log -contains ((_RangDe 'Fitxa') + '.Italic=True')) 'Format-Ajuda: la cursiva grisa, al rang'
    Assert ($txt.Contains([string]([char]0x2022) + "`tUn pic")) 'Format-Bullet: pic + tabulador + text'
    AssertEq ([regex]::Matches($txt, "`r").Count) 15 'Format.ps1: cada Format-* obre UN paragraf (15 crides, 15 paragrafs)'
}
# I el guard de font, per si algu hi torna: cap activacio al cursor a Format.ps1.
$srcFmt = [System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent $TestsDir) 'Format.ps1'))
$alCursor = @([regex]::Matches($srcFmt, '(?m)^[^#\r\n]*\$sel\.Font\.(Bold|Italic|Underline)\s*=\s*(1|\$true)') | ForEach-Object { $_.Value.Trim() })
AssertEq ($alCursor -join ' | ') '' 'Format.ps1: cap "$sel.Font.X = 1" (el format va al rang)'

Write-Host "`n--- Llicencia es munta amb BLOCS, i la regla de seccions es UNA ---"
# Llicencia escrivia el document pel seu compte, i la regla de seccions,
# subseccions i textos fixos era a TRES llocs (REQ1, l'informe i la vista de
# LLIC.json) que s'havien de tocar alhora: un text fix va arribar a sortir tres
# vegades, i la vista escrivia "[[URL]]" com a text. Ara l'informe i la vista
# fan servir _LlicBlocsPunts i Write-Informe.
# I LES TRES FAMILIES QUE ESCRIVIEN PEL SEU COMPTE (Llicencia, MNS/Transmissio i
# ACT_EXTR) ja no ho fan: els seus Build-*Blocs son purs i escriu Write-Informe.
foreach ($fam in @($Script:FitxersLlicencia + @('ModTrans.ps1', 'ActExtr.ps1', 'ActExtrDades.ps1', 'ActExtrBlocs.ps1', 'ActExtrPantalles.ps1'))) {
    $astLl = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $rootRepo (Join-Path 'suport' $fam)), [ref]$null, [ref]$null)
    $fmtLl = @($astLl.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and ([string]$a.GetCommandName()) -like 'Format-*' }, $true) |
              ForEach-Object { $_.GetCommandName() + ' (linia ' + $_.Extent.StartLineNumber + ')' })
    AssertEq ($fmtLl -join ', ') '' ($fam + ': cap Format-* directe (tot passa per Write-Informe)')
}
# I LES VISTES: tenien onze embolcalls propis (_VSection, _VBody...) que repetien
# el motor. L'unic Format-* que hi queda es l'estil base del document nou.
$astVw = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $rootRepo (Join-Path 'suport' 'VistaWord.ps1')), [ref]$null, [ref]$null)
$fmtVw = @($astVw.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and ([string]$a.GetCommandName()) -like 'Format-*' -and $a.GetCommandName() -ne 'Format-ApplyBaseStyle' }, $true) |
          ForEach-Object { $_.GetCommandName() + ' (linia ' + $_.Extent.StartLineNumber + ')' })
AssertEq ($fmtVw -join ', ') '' 'VistaWord.ps1: cap Format-* directe (les vistes son blocs + Write-Informe -AmbNivells)'
foreach ($fv in @(@('VistaWord.ps1', 'MotorInforme.ps1', 'Document.ps1') + $Script:FitxersLlicencia)) {
    $astV = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $rootRepo (Join-Path 'suport' $fv)), [ref]$null, [ref]$null)
    $usos = @($astV.FindAll({ param($a) $a -is [System.Management.Automation.Language.VariableExpressionAst] -and $a.VariablePath.UserPath -eq 'introSecAra' }, $true))
    $fns = @($usos | ForEach-Object { $x = $_.Parent; while ($null -ne $x -and -not ($x -is [System.Management.Automation.Language.FunctionDefinitionAst])) { $x = $x.Parent }; if ($x) { $x.Name } } | Select-Object -Unique)
    $esperat = if ($fv -eq 'LlicenciaBlocs.ps1') { '_LlicBlocsPunts' } else { '' }
    AssertEq ($fns -join ',') $esperat ("la regla del text fix de SECCIO de Llicencia nomes a _LlicBlocsPunts ($fv)")
}

Write-Host "`n--- Perque no torni a creixer: mida maxima per fitxer i noms de funcio unics ---"
# Llicencia.ps1 va arribar a 2.550 linies (dades + blocs + cinc pantalles +
# l'assistent) i Informes.ps1 a 1.800 (quatre eines en un fitxer) abans no es
# van partir. A partir de 1.200 linies un fitxer ja fa mes d'una cosa: si en
# necessites mes, parteix-lo per responsabilitats (mira LlicenciaDades/Blocs/
# Pantalles) en lloc d'apujar el limit. Les EXCEPCIONS tenen sostre propi, un
# pel damunt del que fan ara, perque tampoc no creixin sense pensar-hi:
#   EditorCatalegs.ps1  una sola finestra amb molts controls WinForms
# (PdfSignar.ps1 n'era una altra fins al desembre de 2026: es va partir en
# PdfCaixeti, PdfAutoFirma i PdfSignar.)
$Script:MidaMaxFitxer = 1200
$Script:MidaExcepcions = @{
    'EditorCatalegs.ps1'    = 1450
}
$arrelSuport = Join-Path $rootRepo 'suport'
$massaGrans = New-Object System.Collections.ArrayList
$fnsVistes = @{}
$fnsRepes = New-Object System.Collections.ArrayList
$astsGuard = @{}
foreach ($f in @(Get-ChildItem -Path $arrelSuport -Recurse -Filter *.ps1 -File)) {
    $rel = $f.FullName.Substring($arrelSuport.Length + 1).Replace('\', '/')
    if ($rel.StartsWith('tests/')) { continue }
    $n = @([System.IO.File]::ReadAllLines($f.FullName)).Count
    $max = if ($Script:MidaExcepcions.ContainsKey($rel)) { $Script:MidaExcepcions[$rel] } else { $Script:MidaMaxFitxer }
    if ($n -gt $max) { [void]$massaGrans.Add("$rel ($n > $max)") }
    # Tot va amb dot-source al MATEIX ambit: dues funcions amb el mateix nom no
    # donen cap error, guanya la darrera carregada i l'altra desapareix en silenci.
    $astF = [System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$null, [ref]$null)
    $astsGuard[$rel] = $astF
    foreach ($fd in @($astF.FindAll({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true))) {
        if ($fnsVistes.ContainsKey($fd.Name) -and $fnsVistes[$fd.Name] -ne $rel) {
            [void]$fnsRepes.Add($fd.Name + ' (' + $fnsVistes[$fd.Name] + ' i ' + $rel + ')')
        }
        $fnsVistes[$fd.Name] = $rel
    }
}
AssertEq ($massaGrans -join ', ') '' ('cap fitxer de suport/ passa de ' + $Script:MidaMaxFitxer + ' linies (o del sostre de la seva excepcio)')
AssertEq ($fnsRepes -join ', ') '' 'cap nom de funcio definit a dos fitxers (el darrer carregat guanyaria en silenci)'

# CAP CICLE ENTRE FITXERS. Si A crida B i B crida A, cap dels dos no es pot
# entendre ni provar sol, i el seguent canvi els acaba barrejant. L'unic cicle
# que hi havia (LlicenciaDades <-> LlicenciaBlocs, per _LlicLletra) es va trencar
# movent la funcio a les dades. Si en surt un, la funcio compartida va al fitxer
# de mes avall (el generic), no al client.
$depsFitxer = @{}
foreach ($rel in $astsGuard.Keys) {
    $depsFitxer[$rel] = @{}
    foreach ($ca in @($astsGuard[$rel].FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] }, $true))) {
        $nm = $ca.GetCommandName()
        if ($nm -and $fnsVistes.ContainsKey($nm) -and $fnsVistes[$nm] -ne $rel) { $depsFitxer[$rel][$fnsVistes[$nm]] = $true }
    }
}
$cicles = New-Object System.Collections.ArrayList
foreach ($a in @($depsFitxer.Keys | Sort-Object)) {
    foreach ($b in @($depsFitxer[$a].Keys | Sort-Object)) {
        if ($a -ge $b -and $depsFitxer.ContainsKey($b) -and $depsFitxer[$b].ContainsKey($a)) { continue }   # la parella ja s'ha dit
        # Arriba $b a $a? (recorregut en amplada)
        $vist = @{ $b = $true }
        $cua = New-Object System.Collections.Queue
        $cua.Enqueue($b)
        $torna = $false
        while ($cua.Count -gt 0 -and -not $torna) {
            $x = $cua.Dequeue()
            if (-not $depsFitxer.ContainsKey($x)) { continue }
            foreach ($y in @($depsFitxer[$x].Keys)) {
                if ($y -eq $a) { $torna = $true; break }
                if (-not $vist.ContainsKey($y)) { $vist[$y] = $true; $cua.Enqueue($y) }
            }
        }
        if ($torna) { [void]$cicles.Add("$a -> $b -> ... -> $a") }
    }
}
AssertEq ($cicles -join ' | ') '' 'cap cicle de dependencies entre fitxers de suport/'

# EL PEU DE BOTONS ES UN DE SOL (_AddPeuBotons, UiFinestra.ps1). Abans cada
# finestra se'l feia: mides de 28 a 34, el sortir a l'esquerra o a la dreta
# segons la finestra, i n'hi havia sense estil. Un boto de peu fet a ma
# ("$btn.Text = 'Enrere'") tornaria a comencar-ho.
$peuAMa = New-Object System.Collections.ArrayList
foreach ($f in @(Get-ChildItem -Path $arrelSuport -Recurse -Filter *.ps1 -File)) {
    $rel = $f.FullName.Substring($arrelSuport.Length + 1).Replace('\', '/')
    if ($rel.StartsWith('tests/') -or $rel -eq 'UiFinestra.ps1') { continue }
    # Nomes les variables que SON botons (un "$form.Text = 'Seguiment'" no ho es).
    $linies = [System.IO.File]::ReadAllLines($f.FullName)
    $botons = @{}
    foreach ($l in $linies) {
        if ($l -match '^\s*\$(\w+)\s*=\s*New-Object\s+(System\.)?Windows\.Forms\.Button') { $botons[$Matches[1]] = $true }
    }
    for ($nL = 0; $nL -lt $linies.Count; $nL++) {
        if ($linies[$nL] -match '^\s*\$(\w+)\.Text\s*=.*(Enrere|Continuar|Seg\S*ent|Tancar|Tanca''|Cancel|Desar|No enviar)' -and $botons.ContainsKey($Matches[1])) {
            [void]$peuAMa.Add($rel + ':' + ($nL + 1))
        }
    }
}
AssertEq ($peuAMa -join ', ') '' 'cap boto de peu fet a ma: tots passen per _AddPeuBotons'

# L'EDITOR DE CATALEGS: "Enrere" tapava "Treure" (6 px, desembre 2026) perque
# l'arbre tenia l'alcada a ma. Ara tot surt de $yPeu, de baix a dalt.
$srcEdPeu = [System.IO.File]::ReadAllText((Join-Path $arrelSuport 'EditorCatalegs.ps1'))
Assert ($srcEdPeu.Contains('$yStruct = $yPeu - 8 - (68 + 28)') -and $srcEdPeu.Contains('($yStruct - 8 - ($yTop + 36))') -and $srcEdPeu.Contains('$yPeu -Ancorat')) 'editor de catalegs: els botons de sota l''arbre es compten des del peu (Enrere no tapa Treure)'

Write-Host "`n--- Cap emoji ni simbol al text d'un control sense _PosaIcona (guard) ---"
# PER QUE. Un control de WinForms te UNA sola lletra per a tot el text, i la del
# programa (Segoe UI) no porta els emojis ni molts simbols: "Obre la norma" amb
# la cadena d'enllac, "Recuperar dades" amb la fletxa en cercle, els vistos de
# Configuracio... sortien amb un QUADRAT (l'usuari, setembre 2026). Ara passen
# per _PosaIcona (UiFinestra.ps1), que el dibuixa amb 'Segoe UI Emoji'. Les
# fletxes <- -> amunt i avall SI que hi son a la Segoe UI i es poden fer servir.
# Les linies que es permeten: les que ja passen per _PosaIcona (o per la clau
# Icona d'un peu de botons) i les del menu que es dibuixen amb la lletra
# d'emojis (icones de les rajoles i botons d'un sol emoji de la banda).
$simbPermes = { param([int]$cp) ($cp -lt 0x2100) -or ($cp -ge 0x2190 -and $cp -le 0x2193) -or ($cp -eq 0xFE0F) }
$liniaPermesa = '_PosaIcona|Icona\s*=|\$ico\w*\s*=|\$ti\w+\s*=|\$pencil\s*=|Icon\s*=|\$arrow\s*=|\$btn(Ajuda|Carpeta|Config)\.Text'
$simbDolents = New-Object System.Collections.ArrayList
foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $rootRepo 'suport') -Recurse -Filter '*.ps1' -File | Where-Object { $_.FullName -notmatch '[\\/]tests[\\/]' })) {
    $n = 0
    $dinsComentari = $false
    foreach ($l in [System.IO.File]::ReadAllLines($f.FullName)) {
        $n++
        if ($dinsComentari) { if ($l.Contains('#>')) { $dinsComentari = $false }; continue }
        if ($l.TrimStart().StartsWith('<#')) { if (-not $l.Contains('#>')) { $dinsComentari = $true }; continue }
        if ($l.TrimStart().StartsWith('#')) { continue }
        if ($l -match $liniaPermesa) { continue }
        $cps = New-Object System.Collections.ArrayList
        foreach ($m in [regex]::Matches($l, 'ConvertFromUtf32\(\s*0x([0-9A-Fa-f]+)\s*\)|\[char\]\s*0x([0-9A-Fa-f]{4})')) {
            $hex = if ($m.Groups[1].Success) { $m.Groups[1].Value } else { $m.Groups[2].Value }
            [void]$cps.Add([Convert]::ToInt32($hex, 16))
        }
        for ($i = 0; $i -lt $l.Length; $i++) {
            $c = [int]$l[$i]
            if ([char]::IsHighSurrogate($l[$i]) -and $i + 1 -lt $l.Length) { [void]$cps.Add([char]::ConvertToUtf32($l[$i], $l[$i + 1])); $i++; continue }
            [void]$cps.Add($c)
        }
        foreach ($cp in $cps) {
            if (-not (& $simbPermes $cp)) { [void]$simbDolents.Add(('{0}:{1} U+{2:X4}' -f $f.Name, $n, $cp)); break }
        }
    }
}
AssertEq ($simbDolents -join ', ') '' 'cap emoji ni simbol al text d''un control sense _PosaIcona'


Write-Host "`n--- Aturar el segon pla (el boto de la banda) ---"
AssertEq (_ProcesEsDelSegonPla 'powershell.exe' 'powershell.exe -NoProfile -File "I:\x\suport\BaseInformesAuto.ps1"') 'segonpla' '_ProcesEsDelSegonPla: la passada automatica de la base'
AssertEq (_ProcesEsDelSegonPla 'powershell.exe' 'powershell.exe -File "I:\x\suport\GenerarInforme.ps1"') '' '_ProcesEsDelSegonPla: el programa (la finestra) no'
AssertEq (_ProcesEsDelSegonPla 'WINWORD.EXE' '"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE" /Automation -Embedding') 'office' '_ProcesEsDelSegonPla: el Word obert per COM'
AssertEq (_ProcesEsDelSegonPla 'WINWORD.EXE' '"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE" /n "C:\Users\x\informe.docx"') '' '_ProcesEsDelSegonPla: el Word que obre l''usuari, no'
AssertEq (_ProcesEsDelSegonPla 'OUTLOOK.EXE' 'OUTLOOK.EXE -Embedding') '' '_ProcesEsDelSegonPla: l''Outlook, mai'
# Tots els scripts que es llancen en segon pla han de ser a la llista (si no, el
# boto no aturaria un automatisme nou).
$llancats = New-Object System.Collections.ArrayList
foreach ($f in @(Get-ChildItem -LiteralPath (Split-Path -Parent $TestsDir) -Filter *.ps1 -File)) {
    foreach ($m in [regex]::Matches([System.IO.File]::ReadAllText($f.FullName), "(?:Start-ProcesAutoUnic '\w+'|Start-ScriptSegonPla) '(\w+\.ps1)'")) { [void]$llancats.Add($m.Groups[1].Value) }
}
$falten = @($llancats | Select-Object -Unique | Where-Object { $Script:ScriptsSegonPla -notcontains $_ })
Assert ($llancats.Count -ge 5) 'Aturar: es troben els scripts que es llancen en segon pla'
AssertEq ($falten -join ',') '' 'Aturar: tots els scripts que es llancen en segon pla son a $Script:ScriptsSegonPla'
$srcMenuAt = [System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent $TestsDir) 'Menu.ps1'))
Assert ($srcMenuAt.Contains('_BotoBanda $band $tira 92 { Invoke-AturarSegonPla')) 'menu: hi ha el boto Aturar a la banda'

Write-Host "`n--- La CCO a triar: a ma es pregunta, en automatic mai (guard) ---"
# L'usuari: CCO "sempre" o "a triar cada vegada". Les a triar NOMES quan hi ha
# algu per triar-les: cada enviament a ma passa per la tria i cap automatic no
# l'obre (una finestra en una tasca del Windows es quedaria esperant sola).
$ccoDir = Split-Path -Parent $TestsDir
foreach ($cas in @(@{ F = 'RecordatorisPantalla.ps1'; T = "Select-CorreuCcoTria ('rec-' + `$clau)" },
                   @{ F = 'ControlsCpEmail.ps1'; T = "Select-CorreuCcoTria 'controls'" },
                   @{ F = 'SeguimentGia.ps1'; T = "Select-CorreuCcoTria 'seguiment'" },
                   @{ F = 'Salut.ps1'; T = "Select-CorreuCcoTria 'salut'" },
                   @{ F = 'EnviarCorreu.ps1'; T = '_CorreuCcoOpcions ([string]$ccoE.Sempre) ([string]$ccoE.Tria)' })) {
    Assert ((_SenseComentaris (Join-Path $ccoDir $cas.F)).Contains($cas.T)) ("CCO a triar: " + $cas.F + " l'ofereix en enviar a ma")
}
foreach ($f in @('RecordatorisAuto.ps1', 'SeguimentGiaAutomatic.ps1', 'ControlsPeriodicsAutomatic.ps1', 'ControlsPeriodicsAuto.ps1', 'ExcelErrorsAutomatic.ps1', 'ExcelErrorsAuto.ps1', 'SalutAuto.ps1', 'BaseInformesAuto.ps1', 'CopiaInformesAuto.ps1', 'PlanolAuto.ps1')) {
    Assert (-not (_SenseComentaris (Join-Path $ccoDir $f)).Contains('Select-CorreuCcoTria')) ("CCO a triar: " + $f + " (automatic) no obre la tria")
}
$ccoRec = _SenseComentaris (Join-Path $ccoDir 'Recordatoris.ps1')
$ccoSg = _SenseComentaris (Join-Path $ccoDir 'SeguimentGia.ps1')
Assert ($ccoRec.Contains('if (-not $silenci -and @($ccoTriades).Count -gt 0) { $bcc = _CorreuCcoAmb $bcc $ccoTriades }')) 'CCO a triar: els recordatoris automatics no hi posen mai les triades'
Assert ($ccoSg.Contains('if (-not $silenci -and @($ccoTriades).Count -gt 0) { $cco = _CorreuCcoAmb $cco $ccoTriades }')) 'CCO a triar: el seguiment automatic no hi posa mai les triades'

Write-Host "`n--- El correu del mobil es configura des del programa (guard) ---"
$cmEt = _SenseComentaris (Join-Path $ccoDir 'EmailTextos.ps1')
Assert ($cmEt.Contains("`$out['dest'] = [string[]]@(`$textos['dest'])")) 'Textos del correu: en desar els textos, no s''enduu a qui va el correu del mobil'
Assert ((_SenseComentaris (Join-Path $ccoDir 'Configuracio.ps1')).Contains('Show-CorreuEinesConfig { Start-Publicacio ''cataleg'' }')) 'Configuracio: la finestra del correu (amb l''app del mobil) publica sola (Start-Publicacio)'
$cmApp = [System.IO.File]::ReadAllText((Join-Path $rootRepo (Join-Path 'docs' 'app.js')))
Assert ($cmApp.Contains('dest: obj.dest == null ? ["titular"] : asArray(obj.dest)')) 'mobil: llegeix a qui va de email-textos.json (sense la clau, el titular)'
Assert ($cmApp.Contains('estat.header.EMAIL_REP = act.EMAIL_REP || "";') -and $cmApp.Contains('destinatariPerDefecte() ||')) 'mobil: el destinatari per defecte surt de dest (titular i/o representant)'
$cmPant = _SenseComentaris (Join-Path $ccoDir 'CorreuEinesPantalla.ps1')
Assert ($cmPant.Contains('try { & $eds[$clau].Obre }') -and $cmPant.Contains('$r = Save-CorreuMobilConfig $st.MobAbans $ara') -and $cmPant.Contains('[void](& $publica)')) 'finestra del correu: s''hi edita el text de cada correu i el correu del mobil, i es publica'
# Les proves de Seguiment i Excel Errors fan el document ARA (l'usuari,
# octubre 2026: "s'envia l'ultim arxiu que jo he creat a ma"), mai el darrer
# de la carpeta.
$cmSgA = _SenseComentaris (Join-Path $ccoDir 'SeguimentGiaAutomatic.ps1')
Assert ($cmSgA.Contains("try { `$gen = _SgGeneraFitxer 'pdf' @(_SgSeleccioAuto) }") -and -not $cmSgA.Contains('ultim_pdf') -and -not $cmSgA.Contains('Get-ChildItem')) 'prova del Seguiment: fa el PDF del dia, no adjunta el darrer'
$cmExL = _SenseComentaris (Join-Path $ccoDir 'ExcelErrorsLlistats.ps1')
Assert ($cmExL.Contains('try { $gen = Invoke-ExcelErrorsLlistats }') -and -not $cmExL.Contains("-Filter '*.xlsx'")) 'prova d''Excel Errors: fa els tres Excels del dia, no adjunta els darrers'
Assert ((_SenseComentaris (Join-Path $ccoDir 'UiFinestra.ps1')).Contains('$minim = _PeuAmpleMinim $amplesE $amplesD')) 'peu de botons: si no hi caben, la finestra s''eixampla (no es trepitgen)'

Write-Host "`n--- Que el programa no deixi penjades les finestres dels altres (guard) ---"
# L'usuari (octubre 2026): "no em deixa fer servir finestres fora de
# l'aplicacio: la carpeta de Windows, la finestra de Word de l'informe (he de
# tancar el programa)". Tres coses que ho feien, i cap pot tornar:
$wDir = Split-Path -Parent $TestsDir
$wInvoke = New-Object System.Collections.ArrayList
$wVisible = New-Object System.Collections.ArrayList
$wRead = New-Object System.Collections.ArrayList
foreach ($f in @(Get-ChildItem -LiteralPath $wDir -Recurse -Filter *.ps1 -File | Where-Object { $_.FullName -notlike '*tests*' })) {
    $t = _SenseComentaris $f.FullName
    # 1. El document de l'usuari s'obre des d'un ALTRE proces (Open-PerUsuari):
    #    un Invoke-Item fa la conversa amb el Word des del fil de les finestres.
    if ($f.Name -ne 'SegonPla.ps1' -and $t -match '(?m)\bInvoke-Item\b') { [void]$wInvoke.Add($f.Name) }
    # 2. L'usuari mai treballa al Word d'automatitzacio del programa.
    if ($t -match '(?i)\$word\.Visible\s*=\s*\$true') { [void]$wVisible.Add($f.Name) }
    # 3. Cap ReadToEnd() d'un proces que bloquegi el fil de les finestres.
    if ($f.Name -ne 'SegonPla.ps1' -and $t -match '\.Standard(Output|Error)\.ReadToEnd\(\)') { [void]$wRead.Add($f.Name) }
}
AssertEq ($wInvoke -join ', ') '' 'cap Invoke-Item fora de SegonPla.ps1 (els fitxers de l''usuari, amb Open-PerUsuari)'
AssertEq ($wVisible -join ', ') '' 'cap $word.Visible = $true: l''informe s''obre al Word de l''usuari (Show-InformeAlUsuari)'
AssertEq ($wRead -join ', ') '' 'cap ReadToEnd() d''un proces al fil de les finestres (Wait-ProcesCapturat)'
$wWiz = _SenseComentaris (Join-Path $wDir 'Wizard.ps1')
AssertEq ([regex]::Matches($wWiz, 'New-WordApp').Count) 1 'Requeriment: el Word nomes s''arrenca per generar (pas 5), no mentre es tria'
foreach ($wF in @('Wizard.ps1', 'Llicencia.ps1', 'ActExtr.ps1')) { Assert ((_SenseComentaris (Join-Path $wDir $wF)).Contains('Show-InformeAlUsuari $word')) ("$wF obre l'informe al Word de l'usuari") }
Assert ((_SenseComentaris (Join-Path $wDir 'Seguiment.ps1')).Contains('[void](Open-PerUsuari $outPath)')) 'Seguiment obre l''informe des d''un altre proces'

# 4. (novembre 2026, la mateixa queixa una altra vegada: "no puc treballar a la
#    carpeta de Windows fins que no tanqui el programa"). Un Word o un Excel
#    tancat nomes amb .Quit() es queda MIG MORT mentre el programa te
#    referencies COM vives (documents, fulls, rangs), i penja l'explorador i el
#    Word de l'usuari. Tots es tanquen per Close-AppOffice (OfficeProces.ps1):
#    allibera, fa passar el recollidor i ESPERA que el proces surti.
$wQuit = New-Object System.Collections.ArrayList
foreach ($f in @(Get-ChildItem -LiteralPath $wDir -Recurse -Filter *.ps1 -File | Where-Object { $_.FullName -notlike '*tests*' -and $_.Name -ne 'OfficeProces.ps1' })) {
    if ((_SenseComentaris $f.FullName) -match '\.Quit\(\)') { [void]$wQuit.Add($f.Name) }
}
AssertEq ($wQuit -join ', ') '' 'cap .Quit() fora d''OfficeProces.ps1 (el Word i l''Excel es tanquen amb Close-AppOffice)'
$wOff = _SenseComentaris (Join-Path $wDir 'OfficeProces.ps1')
Assert ($wOff.Contains('FinalReleaseComObject') -and $wOff.Contains('[System.GC]::WaitForPendingFinalizers()') -and $wOff.Contains('$p.WaitForExit(200)')) 'Close-AppOffice: allibera del tot, recull les referencies i espera que el proces surti'
$wMotor = _SenseComentaris (Join-Path $wDir 'Motor.ps1')
Assert ($wMotor.Contains('$w.Caption = (_OfficeTitolNou)')) 'New-WordApp posa el titol unic (per trobar-ne el proces en tancar-lo)'
Assert ($wMotor.Contains("[void](Close-AppOffice `$word 'Word')")) 'Close-WordApp passa per Close-AppOffice'
$wShow = [regex]::Match($wMotor, '(?s)function Show-InformeAlUsuari.*?\n}').Value
Assert ($wShow.IndexOf('Close-WordApp') -ge 0 -and $wShow.IndexOf('Close-WordApp') -lt $wShow.IndexOf('Open-PerUsuari')) 'Show-InformeAlUsuari: primer tanca (i espera) el Word del programa, despres obre l''informe'
Assert ((_SenseComentaris (Join-Path $wDir 'Excel.ps1')).Contains("[void](Close-AppOffice `$excel 'Excel')")) 'Read-FullaEstesa: l''Excel surt de debo (Close-AppOffice)'
Assert ((_SenseComentaris (Join-Path $wDir (Join-Path 'rutes' 'Ruta.ps1'))).Contains("'OfficeProces.ps1'")) 'el proces de rutes tambe carrega OfficeProces.ps1 (hi llegeix l''Excel)'

# 5. (novembre 2026, video de l'usuari) Cap finestra del programa penjada d'una
#    finestra d'un ALTRE programa: el menu es quedava per sobre de l'explorador
#    i li prenia el focus. Totes les finestres passen per _AjustaFinestraAPantalla
#    en obrir-se, i aquesta comenca despenjant-les.
$wFin = _SenseComentaris (Join-Path $wDir 'UiFinestra.ps1')
$wAjusta = [regex]::Match($wFin, '(?s)function _AjustaFinestraAPantalla\(\$f\) \{.*?\n\}').Value
Assert ($wAjusta -match '(?s)^function _AjustaFinestraAPantalla\(\$f\) \{\s*if \(\$null -eq \$f\) \{ return \}\s*_DesenganxaPropietariAlie \$f') 'en obrir-se, cada finestra es despenja d''un propietari d''un altre programa (_DesenganxaPropietariAlie, el primer)'
Assert ($wFin.Contains('[CornellaApp.Propietari]::Despenja($h)') -and $wFin.Contains('finestres-log.txt')) '_DesenganxaPropietariAlie despenja i ho apunta (finestres-log.txt)'
# DUES PANTALLES (desembre 2026): tota finestra segueix la del programa. Validat
# traient-ne la crida d'una.
$dpC = _CentreDArea 940 738 1920 -100 1920 1040
AssertEq "$($dpC.X),$($dpC.Y)" '2410,51' 'dues pantalles: al mig de la segona'
$dpC = _CentreDArea 1160 1200 -1366 0 1366 728
AssertEq "$($dpC.X),$($dpC.Y)" '-1263,0' 'dues pantalles: si es mes alta, la barra de titol no queda fora'
AssertEq (_FinestresWin32) $true 'dues pantalles: el C# del ganxo compila'
$dpM = { param($l, $t, $r, $b) $m = New-Object 'CornellaApp.Propietari+Marc'; $m.L = $l; $m.T = $t; $m.R = $r; $m.B = $b; $m }
$dpX = 0; $dpY = 0
AssertEq ([CornellaApp.Propietari]::Recol((& $dpM 800 400 1200 600), (& $dpM 1920 0 3840 1040), [ref]$dpX, [ref]$dpY)) $true 'un avis a la principal, amb el programa a l''altra: es mou'
AssertEq "$dpX,$dpY" '2680,420' '...al mig de la del programa'
AssertEq ([CornellaApp.Propietari]::Recol((& $dpM 2000 400 2400 600), (& $dpM 1920 0 3840 1040), [ref]$dpX, [ref]$dpY)) $false 'un avis que ja surt on toca no es mou'
$dpSup = Split-Path -Parent $TestsDir
$dpMals = @(foreach ($f in @(Get-ChildItem -LiteralPath $dpSup, (Join-Path $dpSup 'rutes') -Filter '*.ps1' -File)) {
    $t = _SenseComentaris $f.FullName
    if ([regex]::Matches($t, 'New-Object System\.Windows\.Forms\.Form\b').Count -ne [regex]::Matches($t, '(?m)^\s*_SegueixPantalla \$').Count) { $f.Name }
})
AssertEq ($dpMals -join ', ') '' 'dues pantalles: cap finestra feta a ma sense _SegueixPantalla'
$dpLa = $env:LOCALAPPDATA; $dpT = Join-Path ([System.IO.Path]::GetTempPath()) ('pant-' + [guid]::NewGuid().ToString('N'))
try {
    $env:LOCALAPPDATA = $dpT; $Script:PantallaPrograma = $null
    $dp0 = Get-PantallaPrograma; Set-PantallaPrograma '\\.\DISPLAY2'; $Script:PantallaPrograma = $null
    AssertEq "$dp0|$(Get-PantallaPrograma)" '|\\.\DISPLAY2' 'dues pantalles: es recorda d''un dia per l''altre'
} finally { $env:LOCALAPPDATA = $dpLa; $Script:PantallaPrograma = $null; Remove-Item -LiteralPath $dpT -Recurse -Force -ErrorAction SilentlyContinue }
AssertEq (_CalDespenjar 0 0 100) $false 'sense propietari: res a fer'
AssertEq (_CalDespenjar 12345 100 100) $false 'propietari del mateix programa: es queda'
AssertEq (_CalDespenjar 12345 4321 100) $true 'propietari d''un altre programa (l''explorador): es despenja'

Write-Host "`n--- El corrector del Word no pot penjar el Word del programa (guard) ---"
# Desembre 2026: generant la vista de REQ1, el Word va obrir "Hay demasiados
# errores ortograficos..." (modal) i va rebutjar totes les crides. Cada
# document que el programa ESCRIU amb el Word ha d'amagar els errors abans
# d'escriure-hi res.
$cvVista = _SenseComentaris (Join-Path (Split-Path -Parent $TestsDir) 'VistaWord.ps1')
Assert ([bool]($cvVista -match '(?s)\$doc = \$word\.Documents\.Add\(\)\s*try \{\s*Set-CorrectorDocument \$doc \$false')) 'vista en Word: el corrector callat abans d''escriure-hi'
$cvMotor = _SenseComentaris (Join-Path (Split-Path -Parent $TestsDir) 'MotorInforme.ps1')
Assert ([bool]($cvMotor -match '(?s)_OpenOutputDocument \$word \$tempPath\s*try \{\s*Set-CorrectorDocument \$doc \$false')) 'Write-InformeDocx: el corrector callat abans d''escriure-hi'
$cvTots = @(Get-ChildItem -LiteralPath (Split-Path -Parent $TestsDir) -Recurse -Filter '*.ps1' | Where-Object { $_.FullName -notmatch '[\\/]tests[\\/]' } |
            Where-Object { (_SenseComentaris $_.FullName) -match 'Documents\.Add\(' } | ForEach-Object { $_.Name })
AssertEq ($cvTots -join ', ') 'VistaWord.ps1' 'nomes la vista crea documents nous amb el Word (si n''hi ha un altre, que calli el corrector)'
$cvM = _SenseComentaris (Join-Path (Split-Path -Parent $TestsDir) 'Motor.ps1')
Assert (-not ($cvM -match 'CheckSpellingAsYouType|CheckGrammarAsYouType')) 'el corrector es calla per DOCUMENT, mai a les preferencies del Word de l''usuari'

Write-Host "`n--- Close-AppOffice: tancar i ESPERAR el proces (amb processos de debo) ---"
try {
    $offDoble = [pscustomobject]@{ Caption = 'Microsoft Word' }
    $offQuit = @{ N = 0 }
    $offDoble | Add-Member ScriptMethod Quit { $offQuit.N++ }.GetNewClosure() -Force
    AssertEq (Get-PidAppOffice $offDoble) 0 'Get-PidAppOffice: sense Hwnd ni el titol del programa, no se sap (0)'
    AssertEq (Close-AppOffice $offDoble 'Word') $true 'Close-AppOffice: sense proces conegut, tanca i torna $true'
    AssertEq $offQuit.N 1 'Close-AppOffice: fa el Quit'
    Assert ((_OfficeTitolNou).StartsWith($Script:OfficeTitolPrefix) -and (_OfficeTitolNou) -ne (_OfficeTitolNou)) 'el titol del Word del programa es unic cada vegada'
    $offExe = (Get-Process -Id $PID).Path
    # Un proces que surt sol en 0,4 s: Close-AppOffice l'espera i torna $true.
    $offP1 = Start-Process -FilePath $offExe -ArgumentList @('-NoProfile', '-Command', 'Start-Sleep -Milliseconds 400') -PassThru
    $offT = [System.Diagnostics.Stopwatch]::StartNew()
    AssertEq (Close-AppOffice $offDoble 'Word' $offP1.Id) $true 'Close-AppOffice: espera que el proces surti'
    Assert ($offP1.HasExited) 'i quan torna, el proces ja ha sortit'
    # Un que no surt: torna $false passat el temps (i no s'hi queda per sempre).
    $offP2 = Start-Process -FilePath $offExe -ArgumentList @('-NoProfile', '-Command', 'Start-Sleep -Seconds 30') -PassThru
    $offT.Restart()
    AssertEq (Close-AppOffice $offDoble 'Word' $offP2.Id 600) $false 'Close-AppOffice: un proces que no surt -> $false'
    Assert ($offT.ElapsedMilliseconds -lt 5000) ('i no espera mes del limit (' + $offT.ElapsedMilliseconds + ' ms)')
    try { $offP2.Kill() } catch { }
} catch {
    Assert $false ("Close-AppOffice: excepcio no controlada: " + $_.Exception.Message + ' @ ' + $_.InvocationInfo.ScriptLineNumber)
}

Write-Host "`n--- Comprovar Excel: la visita d'inspeccio arriba a la base (guard) ---"
$cxEsc = _SenseComentaris (Join-Path (Split-Path -Parent $TestsDir) 'InformesEscaneig.ps1')
Assert ($cxEsc.Contains('$visita = _ExtractVisitaInspeccio $lines') -and $cxEsc.Contains('Visita            = $visita')) 'Actualitzar base: cada informe llegit porta la data de la visita'
Assert ($cxEsc.Contains('if ($null -eq $r.Visita) {')) 'Actualitzar base: els informes de la base d''abans (sense el camp) la llegeixen sense reclassificar-se'

Write-Host "`n--- Conclusions: la tria arriba SENSE embolcallar (guard + comportament) ---"
# Select-Conclusions tornava Data=(,$llista): sense cap conclusio marcada sortia
# el titol CONCLUSIONS amb un paragraf buit, i amb dues, enganxades (novembre
# 2026, GIA 1545).
$scSrc = _SenseComentaris (Join-Path (Split-Path -Parent $TestsDir) 'SeleccioItems.ps1')
Assert ($scSrc.Contains("return [pscustomobject]@{ Nav='next'; Data=`$selected.ToArray() }")) 'Select-Conclusions: torna la llista tal qual'
Assert (-not $scSrc.Contains('Data=(,')) 'Select-Conclusions: cap coma que embolcalli la llista'
$scForma = { param($n) $l = New-Object System.Collections.ArrayList; for ($i = 0; $i -lt $n; $i++) { [void]$l.Add([pscustomobject]@{ Title = "t$i"; Body = "Conclusio $i" }) }; [pscustomobject]@{ Nav = 'next'; Data = $l.ToArray() } }
$scBl = { param($r) (@(_BlocsConclusions 'CONCLUSIONS' @(_ConclusionsAmbFotos $r.Data @()) @('Ho poso al seu coneixement') @{}) | ForEach-Object { $_.T + ':' + $_.Text }) -join ' | ' }
AssertEq (& $scBl (& $scForma 0)) 'separa: | conclusio:Ho poso al seu coneixement' 'Conclusions: cap marcada -> ni titol ni paragraf buit'
AssertEq (& $scBl (& $scForma 2)) 'aire: | conclusiocap:CONCLUSIONS | conclusio:Conclusio 0 | conclusio:Conclusio 1 | separa: | conclusio:Ho poso al seu coneixement' 'Conclusions: dues marcades -> dos paragrafs'

Write-Host "`n--- L'Excel d'activitats es llegeix PEL NOM de les columnes (guard) ---"
# L'exportacio del 02/12/2026 va correr tres columnes i el programa, que en
# llegia algunes per numero, va posar el Sector com a activitat. Cap lectura
# de cel.la amb una columna escrita en xifres ni cap numero de respatller.
$colFixes = New-Object System.Collections.ArrayList
$arrelSuport = Split-Path -Parent $TestsDir
foreach ($f in @(Get-ChildItem -LiteralPath $arrelSuport -Recurse -Filter '*.ps1' | Where-Object { $_.FullName -notmatch '[\\/]tests[\\/]' })) {
    $src = _SenseComentaris $f.FullName
    foreach ($m in [regex]::Matches($src, '& \$(get|cel) \$r[a-z]* [0-9]+\b|\$data\[\$r[a-z]*, *[0-9]+\]|if \(\$c[A-Za-z]+ -eq 0\) \{ *\$c[A-Za-z]+ = [0-9]+|\$(mail|mob) = [0-9]+ \}|\$C\.[A-Z]+ = [0-9]|\b(?:ID|UTMX|UTMY|TIPUS_VIA|CARRER|NUMERO|LLETRA) += [0-9]+|\.ID = [1-9]|\$arr\[[1-9][0-9]*\]|\.Headers\[[0-9]+\]')) {
        [void]$colFixes.Add($f.Name + ': ' + $m.Value)
    }
}
AssertEq ($colFixes -join ' ; ') '' 'Cap columna de l''Excel llegida per numero (Get-ColumnesActivitat / Get-ColumnesContacte, pel nom)'

Write-Host "`n--- Obrir el programa en iniciar el Windows (guard) ---"
# Desembre 2026: la casella de Configuracio. L'estat es la drecera de la
# carpeta d'inici i la fa el mateix New-AccesDirecteInformes (escut i
# AppUserModelID), mai una segona manera de fer dreceres.
$srcCfgIni = _SenseComentaris (Join-Path (Split-Path -Parent $TestsDir) 'Configuracio.ps1')
Assert ($srcCfgIni -match '(?s)\$iniciWinAbans = \[string\]\(Get-IniciAmbWindowsMode\).*?\$iniciWinAra = _IniciModeTriat \$chkIniciWin\.Checked \$chkIniciSegonPla\.Checked\s*if \(\$iniciWinAra -ne \$iniciWinAbans\) \{\s*\$ri = Set-IniciAmbWindows \(\$iniciWinAra -ne ''''\) \$RepoRoot \$null \(\$iniciWinAra -eq ''segonpla''\)') 'Configuracio: l''inici amb Windows llegeix la drecera (amb el mode) i nomes la toca si canvia'
$srcADIni = _SenseComentaris (Join-Path (Split-Path -Parent $TestsDir) 'AccesDirecte.ps1')
Assert ($srcADIni -match '(?s)function Set-IniciAmbWindows.*?New-AccesDirecteInformes \$repoRoot @\(\$ruta\)') 'inici amb Windows: la drecera la fa New-AccesDirecteInformes (escut i AppUserModelID inclosos), no una copia'
# El mode: -SegonPla a la drecera, i res mes.
AssertEq "$(_IniciModeDeArguments '"C:\x\GenerarInforme.vbs" -SegonPla')|$(_IniciModeDeArguments '"C:\x\GenerarInforme.vbs"')|$(_IniciModeDeArguments '')|$(_IniciModeDeArguments '"C:\-SegonPlax\a.vbs"')" 'segonpla|menu|menu|menu' '_IniciModeDeArguments: nomes -SegonPla com a argument sencer'
AssertEq "$(_IniciModeTriat $false $true)|$(_IniciModeTriat $true $false)|$(_IniciModeTriat $true $true)" '|menu|segonpla' '_IniciModeTriat: sense inici, res (encara que el segon pla estigui marcat)'
$tmpIniM = Join-Path ([System.IO.Path]::GetTempPath()) ('inim-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tmpIniM -Force | Out-Null
try {
    AssertEq (Get-IniciAmbWindowsMode $tmpIniM) '' 'Get-IniciAmbWindowsMode: sense drecera, buit'
    Set-Content -LiteralPath (Join-Path $tmpIniM $Script:AccesDirecteNom) -Value 'x'
    AssertEq (Get-IniciAmbWindowsMode $tmpIniM) 'menu' 'Get-IniciAmbWindowsMode: amb drecera que no es pot llegir, menu (mai buit: hi es)'
} finally { Remove-Item -LiteralPath $tmpIniM -Recurse -Force -ErrorAction SilentlyContinue }
$srcVbs = [System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent $TestsDir) 'GenerarInforme.vbs'))
Assert ($srcVbs.Contains('WScript.Arguments(i)') -and $srcVbs.Contains('& """" & extra, 0, False')) 'GenerarInforme.vbs: passa els arguments (-SegonPla) al PowerShell'
$srcGI = _SenseComentaris (Join-Path (Split-Path -Parent $TestsDir) 'GenerarInforme.ps1')
Assert ($srcGI.Contains('[switch]$SegonPla') -and $srcGI.Contains('if (Enter-SingleInstance -SenseObrir:$SegonPla) { Main -SegonPla:$SegonPla }')) 'GenerarInforme.ps1: -SegonPla arriba a Main (i no fa saltar el menu d''una instancia que ja hi era)'

Write-Host "`n--- El programa RESIDENT: tancar = safata (Safata.ps1) ---"
# Desembre 2026: "Vull que el programa sempre estigui actiu en segon pla encara
# que el tanqui". Tancar una finestra ja no pot acabar el proces.
$errFT = $null; try { Stop-FluxTancat } catch { $errFT = $_ }
AssertEq (Test-FluxTancat $errFT) $true 'Test-FluxTancat: reconeix el tancament'
$errAl = $null; try { throw 'un error de debo' } catch { $errAl = $_ }
AssertEq (Test-FluxTancat $errAl) $false 'Test-FluxTancat: un error de debo no es un tancament'
$errEmb = $null; try { ({ Stop-FluxTancat }).Invoke() } catch { $errEmb = $_ }
AssertEq (Test-FluxTancat $errEmb) $true 'Test-FluxTancat: tambe embolcallat (scriptblock cridat des de .NET)'
AssertEq "$(Test-FluxTancat $null)|$(Test-ErrorMostrat $errAl)" 'False|False' 'Test-FluxTancat / Test-ErrorMostrat: sense res, fals'
Set-ErrorMostrat $errAl
AssertEq (Test-ErrorMostrat $errAl) $true 'Set-ErrorMostrat: Main no el torna a ensenyar'
$errAv = $null; try { Stop-FluxAvisat 'no hi ha Excel' } catch { $errAv = $_ }
AssertEq "$(Test-ErrorMostrat $errAv)|$(Test-FluxTancat $errAv)" 'True|False' 'Stop-FluxAvisat: ja avisat, i torna al menu (no a la safata)'
$errAvE = $null; try { ({ Stop-FluxAvisat }).Invoke() } catch { $errAvE = $_ }
AssertEq (Test-ErrorMostrat $errAvE) $true 'Test-ErrorMostrat: tambe embolcallat'
# Cap 'exit' dins d'una funcio del programa (tancaria el proces resident). Nomes
# el de Main abans d'arrencar (sense la capcalera no hi ha programa).
$exitsF = New-Object System.Collections.ArrayList
foreach ($fEx in Get-ChildItem -LiteralPath (Split-Path -Parent $TestsDir) -Filter *.ps1) {
    $astEx = [System.Management.Automation.Language.Parser]::ParseFile($fEx.FullName, [ref]$null, [ref]$null)
    foreach ($nEx in $astEx.FindAll({ param($n) $n -is [System.Management.Automation.Language.ExitStatementAst] }, $true)) {
        $pEx = $nEx.Parent; $fnEx = ''
        while ($pEx) { if ($pEx -is [System.Management.Automation.Language.FunctionDefinitionAst]) { $fnEx = $pEx.Name; break }; $pEx = $pEx.Parent }
        if ($fnEx -and -not ($fEx.Name -eq 'Wizard.ps1' -and $fnEx -eq 'Main')) { [void]$exitsF.Add(($fEx.Name + ':' + $nEx.Extent.StartLineNumber + ' ' + $fnEx)) }
    }
}
AssertEq ($exitsF -join ' ; ') '' 'Cap exit dins de cap funcio del programa: la X torna a la safata (Stop-FluxTancat)'
# [Environment]::Exit nomes a Exit-ProgramaResident (que treu la icona abans).
$envExit = @(Get-ChildItem -LiteralPath (Split-Path -Parent $TestsDir) -Filter *.ps1 | Where-Object { (_SenseComentaris $_.FullName).Contains('Environment]::Exit(') } | ForEach-Object { $_.Name })
AssertEq ($envExit -join ',') 'Safata.ps1' '[Environment]::Exit nomes a Safata.ps1 (Exit-ProgramaResident)'
# Els catch que hi ha pel cami deixen passar el tancament sense dir "Error".
foreach ($fCt in @('Wizard.ps1', 'Seguiment.ps1', 'Llicencia.ps1')) {
    $srcCt = _SenseComentaris (Join-Path (Split-Path -Parent $TestsDir) $fCt)
    Assert ($srcCt -match '\} catch \{\s*if \(Test-FluxTancat \$_\) \{ throw \}' -or $srcCt -match 'catch \{\s*if \(-not \(Test-FluxTancat \$_\) -and -not \(Test-ErrorMostrat \$_\)\) \{\s*\[System\.Windows\.Forms\.MessageBox\]') ($fCt + ': el catch del flux deixa passar la X sense dir Error')
}
$srcMainW = _SenseComentaris (Join-Path (Split-Path -Parent $TestsDir) 'Wizard.ps1')
Assert ($srcMainW -match '(?s)Initialize-Safata.*?if \(\[string\]\$sel\.Action -eq ''repos''\) \{ \$repos = \$true; continue \}.*?if \(Test-FluxTancat \$_\) \{ \$repos = \$true; continue \}.*?finally \{\s*Close-Safata') 'Main: tancar el menu o una finestra va a la safata, i en sortir es treu la icona'
$srcMenuR = _SenseComentaris (Join-Path (Split-Path -Parent $TestsDir) 'Menu.ps1')
Assert ($srcMenuR.Contains("{ return @{ Action = 'repos'; Cataleg = `$null; Doc = `$null } }") -and $srcMenuR.Contains('Invoke-RellotgeAutomatismes')) 'Select-Mode: la X torna repos, i el rellotge es el mateix que el de la safata'
$srcSaf = _SenseComentaris (Join-Path (Split-Path -Parent $TestsDir) 'Safata.ps1')
Assert ($srcSaf -match '(?s)function Wait-SafataRepos.*?DoEvents\(\).*?Invoke-RellotgeAutomatismes') 'Wait-SafataRepos: a la safata tambe corren els automatismes'

Write-Host "`n--- Els FAVORITS a TOTES les pantalles de tria de REQ (guard) ---"
# L'usuari: «El mateix a qualsevol pantalla del programa on s'hagin de triar
# requeriments del llistat REQ». Son dues: el Pas 3 (Select-Items, que fan
# servir l'assistent, la MNS/Transmissio i el pas Projecte de Llicencia) i la
# documentacio de Llicencia. Cada una ha de PINTAR, tenir el CLIC DRET i passar
# la casella a la finestra de la (i).
$dirImp = Split-Path -Parent $TestsDir
$srcSelI = _SenseComentaris (Join-Path $dirImp 'SeleccioItems.ps1')
Assert ($srcSelI -match '_PintaArbre \$tv\s*\} finally') 'Pas 3: en acabar de muntar l''arbre, el pinta (vermell i gris)'
Assert ($srcSelI -match '(?m)^\s*Add-MenuFavorit \$tv\s*$') 'Pas 3: clic dret per marcar favorit o no usat (i sense el "per defecte", que alli no fa res)'
Assert ($srcSelI.Contains('Show-Ajuda ([string]$el.Short) $el.Ajuda $form (Get-OpcioFavorit $node)')) 'Pas 3: la finestra de la (i) porta la casella Favorit'
$srcLlP = _SenseComentaris (Join-Path $dirImp 'LlicenciaPantalles.ps1')
Assert ($srcLlP -match '_PintaArbre \$arbre\s*\} finally') 'Documentacio de Llicencia: en acabar de muntar l''arbre, el pinta'
Assert ($srcLlP.Contains('Add-MenuFavorit $arbre -PerDefecte:$ambPerDefecte')) 'Documentacio de Llicencia: clic dret, i "per defecte"'
Assert ($srcLlP.Contains('Marcat = ($ambPerDefecte -and (Test-ElementMarca $p.Req1El ''PerDefecte''))')) 'Documentacio de Llicencia: de sortida nomes hi ha marcat el que ho te al cataleg'
AssertEq ([regex]::Matches($srcLlP, 'Show-Ajuda \(\[string\]\$pA\.Titol\) \$pA\.Ajuda \$form \(Get-OpcioFavorit ').Count) 2 'Documentacio de Llicencia: la (i) (clic i F1) porta la casella Favorit'
# Cada punt de Llicencia que ve de REQ1 porta el seu element: sense ell, ni
# vermell ni clic dret. Son TRES llocs que munten el punt (vegeu IntroDeSeccio a
# CLAUDE.md: ja es va oblidar un camp en dos d'ells).
$srcLlD = _SenseComentaris (Join-Path $dirImp 'LlicenciaDades.ps1')
AssertEq ([regex]::Matches($srcLlD, 'Req1El\s+=').Count) 3 'Llicencia: els tres llocs que munten un punt de REQ1 hi posen Req1El'
# UN SOL SERIALITZADOR del cataleg: l'editor i la marca escriuen igual.
$modelToJson = @(Get-ChildItem -LiteralPath $dirImp -Filter *.ps1 | ForEach-Object {
    $t = _SenseComentaris $_.FullName
    $n = [regex]::Matches($t, '_Ed_ModelToJson ').Count
    if ($_.Name -eq 'EditorCatalegs.ps1') { $n-- }   # la de dins de _Ed_JsonDeModel
    if ($n -gt 0) { $_.Name + ':' + $n }
})
AssertEq ($modelToJson -join ',') '' 'Cap fitxer serialitza el cataleg pel seu compte: tots per _Ed_JsonDeModel'
$srcCI = _SenseComentaris (Join-Path $dirImp 'CatalegFavorits.ps1')
Assert ($srcCI.Contains('$json = _Ed_JsonDeModel $model') -and $srcCI.Contains('Write-JsonText $fitxer $json')) 'Set-CatalegMarca: escriu amb el serialitzador de l''editor'
$srcEdI = _SenseComentaris (Join-Path $dirImp 'EditorCatalegs.ps1')
Assert ($srcEdI.Contains('$json = _Ed_JsonDeModel $state.Model')) 'Editor: desa amb _Ed_JsonDeModel'
# I AL MOBIL: l'exportacio tria els camps un a un, i abans la marca no hi
# arribava. Seccio, punt i sub-punt (la subseccio es un punt del cataleg pla).
$srcExpF = _SenseComentaris (Join-Path $dirImp (Join-Path 'mobil' 'ExportaDades.ps1'))
AssertEq ([regex]::Matches($srcExpF, '\(_AmbFavorit \(').Count) 3 'ExportaDades: la marca de favorit arriba al mobil (seccio, punt i sub-punt)'
$appJsF = [System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent $dirImp) (Join-Path 'docs' 'app.js')))
AssertEq ([regex]::Matches($appJsF, '\+ classeMarca\(').Count) 3 'app.js: el mobil pinta la marca de la seccio, la subseccio i el punt'

Write-Host "`n--- ENRERE NO PERD LA TRIA (guard) ---"
# L'usuari: «He posat un requeriment (classificacio L20/09) i no em surt a
# l'informe». L'unic cami que el perdia en silenci: marcar-lo, tornar enrere a
# corregir un altre pas, i avancar. Cada pas ha de recordar la tria ABANS de
# decidir cap a on va, i cada pantalla l'ha de tornar tambe amb Enrere.
# La navegacio sencera es prova a 25-navegacio.ps1; aqui, que cap PANTALLA (que
# a Linux no s'obren) no torni un Enrere buit.
$enrereBuit = @(Get-ChildItem -LiteralPath $dirImp -Filter *.ps1 | ForEach-Object {
    $n = $_.Name; [regex]::Matches((_SenseComentaris $_.FullName), "@\{\s*Nav\s*=\s*'(back|stay)'\s*\}") | ForEach-Object { $n + ': ' + $_.Value }
})
# L'unic que no en porta es l'objecte $res de Select-LlicFase, que s'omple en tancar.
AssertEq ($enrereBuit -join ' ; ') "LlicenciaPantalles.ps1: @{ Nav = 'back' }" 'Cap pantalla torna un Enrere sense el que hi havia escrit'
AssertEq ([regex]::Matches($srcLlP, 'add_FormClosing\(').Count) ([regex]::Matches($srcLlP, '\(_TxtEnrere\)').Count) 'Llicencia: cada pantalla amb Enrere recull el que hi ha EN TANCAR-SE (tambe amb la X)'
$srcTxt = _SenseComentaris (Join-Path $dirImp 'UiComuns.ps1')
Assert ($srcTxt -match '(?s)add_FormClosing\(\{\s*param\(\$s, \$e\)\s*if \(\(\[string\]\$tbA\.Text.*?YesNoCancel') 'Textos de correu: Enrere amb canvis pregunta si es volen desar'

Write-Host "`n--- L'avis d'actualitzacio: en obrir el programa i en tornar de la safata (guard) ---"
# L'usuari: «cada vegada que s'obre el programa (si s'obre en segon pla, en
# obrir la pantalla) que indiqui que hi ha una actualitzacio». Main ho DEMANA
# (en arrencar i en sortir de la safata) i el menu ho FA (Add-AvisActualitzacio).
$srcWiz = _SenseComentaris (Join-Path $dirImp 'Wizard.ps1')
$posIni = $srcWiz.IndexOf('Initialize-Safata')
$posBucle = $srcWiz.IndexOf('while ($true)')
Assert ($posIni -ge 0 -and $posBucle -gt $posIni -and $srcWiz.Substring($posIni, $posBucle - $posIni).Contains('Request-ComprovacioActualitzacio')) 'Main: en arrencar demana mirar si hi ha actualitzacio'
Assert ([regex]::IsMatch($srcWiz, "\(Wait-SafataRepos\) -eq 'sortir'\) \{ return \}\s*\`$repos = \`$false\s*Request-ComprovacioActualitzacio")) 'Main: en tornar de la safata (obrir la pantalla) torna a demanar-ho'
$srcMenu = _SenseComentaris (Join-Path $dirImp 'Menu.ps1')
$posAvis = $srcMenu.IndexOf('Add-AvisActualitzacio $form')
Assert ($posAvis -ge 0 -and $posAvis -lt $srcMenu.IndexOf('$res = $form.ShowDialog()')) 'Menu: el menu porta l''avis d''actualitzacio (abans de mostrar-se)'
$srcAct = _SenseComentaris (Join-Path $dirImp 'ComprovaActualitzacio.ps1')
Assert ($srcAct.Contains('Invoke-ActualitzarPrograma -SenseConfirmar')) 'Avis d''actualitzacio: el Si actualitza amb el mateix Actualitzar.bat, sense tornar a preguntar'
Assert ($srcAct.Contains('CreateNoWindow = $true') -and $srcAct.Contains("EnvironmentVariables['GIT_TERMINAL_PROMPT'] = '0'")) 'Avis d''actualitzacio: el fetch no obre cap finestra ni pregunta res'
