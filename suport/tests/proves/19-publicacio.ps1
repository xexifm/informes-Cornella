# Area: PUBLICAR AL MOBIL I A LA WEB SENSE ACTUALITZAR (Publicacio.ps1; desembre 2026).
# Dot-sourcejat des de run-tests.ps1: comparteix ambit i comptador d'asserts.

Write-Host "`n--- Publicacio: que es publica i quan no es pot ---"
Assert (_PubEsPublicable 'ESTRUCTURALS/REQ1.json') 'publicable: un cataleg'
Assert (_PubEsPublicable 'docs/dades/precintades.json') 'publicable: el mapa de precintades'
Assert (_PubEsPublicable '"ESTRUCTURALS/0 CONCLUSIONS.json"') 'publicable: un nom amb espais (git l''enquota)'
Assert (-not (_PubEsPublicable 'ESTRUCTURALS/0 CAPCALERA.docx')) 'NO publicable: la capcalera en Word (un binari: ho decideix Actualitzar.bat)'
Assert (-not (_PubEsPublicable 'ESTRUCTURALS/REQ1.json.bak')) 'NO publicable: les copies de l''editor'
Assert (-not (_PubEsPublicable 'docs/app.js')) 'NO publicable: el codi del mobil'
Assert (-not (_PubEsPublicable 'docs/dades/sub/x.json')) 'NO publicable: res de les subcarpetes'
Assert (-not (_PubEsPublicable 'suport/Motor.ps1')) 'NO publicable: el codi'
AssertEq (_PubMotiuNoEsPot 'main' $false @()) '' 'es pot: a main, res a mitges, index net'
Assert ((_PubMotiuNoEsPot '' $false @()) -match 'git') 'no es pot: sense git'
Assert ((_PubMotiuNoEsPot 'claude/x' $false @()) -match 'main') 'no es pot: una altra branca'
Assert ((_PubMotiuNoEsPot 'main' $true @()) -match 'mitges') 'no es pot: un rebase a mitges'
Assert ((_PubMotiuNoEsPot 'main' $false @('suport/Motor.ps1')) -match 'Motor') 'no es pot: a l''index hi ha altres coses'

Write-Host "`n--- Publicacio: QUE es pot pujar sol (nom i contingut; desembre 2026) ---"
Assert (Test-PubNomPermes 'ESTRUCTURALS/REQ1.json') 'llista: un cataleg'
Assert (Test-PubNomPermes 'ESTRUCTURALS/0 CAPCALERA.docx') 'llista: la capcalera en Word (Actualitzar.bat la puja)'
Assert (Test-PubNomPermes 'docs/dades/cataleg-REQ1.json') 'llista: les dades d''un cataleg per al mobil'
Assert (Test-PubNomPermes 'docs/dades/precintades.json') 'llista: el mapa de precintades'
Assert (-not (Test-PubNomPermes 'docs/dades/contactes.json')) 'llista: un fitxer nou a docs/dades NO puja sol'
Assert (-not (Test-PubNomPermes 'ESTRUCTURALS/llistat.xlsx')) 'llista: un Excel a ESTRUCTURALS NO puja'
AssertEq @(Get-PubDadesPersonals '{"t":"Llei 20/2009, art. 59.1.d; 41.3567891, 2.0912345; GIA 1345; 2026-12-10"}').Count 0 'contingut: un cataleg normal no porta res (lleis, coordenades, dates, GIA)'
AssertEq @(Get-PubDadesPersonals 'escriu a nom.cognom@exemple.cat o a algu@example.com').Count 0 'contingut: els correus d''exemple no compten'
Assert ((@(Get-PubDadesPersonals 'cco: algu@aj-cornella.cat') -join '') -match 'correu') 'contingut: un correu de debo, si'
Assert ((@(Get-PubDadesPersonals 'tel. 612 34 56 78') -join '') -match 'telefon') 'contingut: un mobil amb espais'
Assert ((@(Get-PubDadesPersonals 'tel: 933771234.') -join '') -match 'telefon') 'contingut: un fix enganxat'
Assert ((@(Get-PubDadesPersonals 'DNI 12345678Z') -join '') -match 'DNI') 'contingut: un DNI'
Assert ((@(Get-PubDadesPersonals 'NIE X1234567L') -join '') -match 'DNI') 'contingut: un NIE'
AssertEq @(Get-PubDadesPersonals '"lat": 41.369876543, "id": 1234567890123').Count 0 'contingut: el tros d''un numero mes llarg no es un telefon'
AssertEq (Get-PubMotiuFitxer 'ESTRUCTURALS/REQ1.json' '{"t":"res"}') '' 'motiu: un cataleg net es pot pujar'
Assert ((Get-PubMotiuFitxer 'docs/dades/email-textos.json' '{"cco":"a.b@aj-cornella.cat"}') -match 'correu') 'motiu: els textos del correu amb una copia oculta de debo NO pugen'
Assert ((Get-PubMotiuFitxer 'docs/dades/activitats.json' '{"Source":"2026-12-10","ById":{}}') -match 'DEMO') 'motiu: unes activitats que no son la DEMO NO pugen mai'
AssertEq (Get-PubMotiuFitxer 'docs/dades/activitats.json' '{"Source": "DEMO"}') '' 'motiu: la DEMO si'
AssertEq (Get-PubMotiuFitxer 'ESTRUCTURALS/0 CAPCALERA.docx' '') '' 'motiu: la capcalera en Word (binari) no es llegeix'
# I contra els fitxers de DEBO del repositori: tots han de poder pujar, si no la
# publicacio quedaria aturada el primer dia.
$pubArrelRepo = Split-Path -Parent (Split-Path -Parent $TestsDir)
$pubDolents = @(foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $pubArrelRepo 'ESTRUCTURALS') -Filter *.json) + @(Get-ChildItem -LiteralPath (Join-Path $pubArrelRepo 'docs/dades') -File)) {
    $rel = ($f.FullName.Substring($pubArrelRepo.Length + 1)).Replace('\', '/')
    $m = Get-PubMotiuFitxer $rel ([System.IO.File]::ReadAllText($f.FullName))
    if ($m -ne '') { $m }
})
AssertEq ($pubDolents -join ' | ') '' 'els fitxers que ja hi ha a ESTRUCTURALS i docs/dades es poden pujar tots'

Write-Host "`n--- Publicacio: el git de debo (clone, GitHub de mentida) ---"
$pubGit = $null
try { $pubGit = (Get-Command git -ErrorAction Stop).Source } catch { $pubGit = $null }
if ($null -eq $pubGit) {
    Write-Host '  (sense git en aquesta maquina: no es prova el git de debo)'
} else {
    $pubArrel = Join-Path ([System.IO.Path]::GetTempPath()) ('pub-proves-' + [guid]::NewGuid().ToString('N'))
    try {
        New-Item -ItemType Directory -Path $pubArrel | Out-Null
        $remot = Join-Path $pubArrel 'remot.git'
        $clone = Join-Path $pubArrel 'clone'
        $altre = Join-Path $pubArrel 'altre'
        $g = { param($dir) $a = @($args); & git -C $dir -c user.name=t -c user.email=t@t -c init.defaultBranch=main @a 2>&1 | Out-Null }
        & git init -q --bare -b main $remot 2>&1 | Out-Null
        & git -c init.defaultBranch=main clone -q $remot $clone 2>&1 | Out-Null
        foreach ($d in @('ESTRUCTURALS', 'docs/dades', 'suport')) { New-Item -ItemType Directory -Path (Join-Path $clone $d) -Force | Out-Null }
        Set-Content -LiteralPath (Join-Path $clone 'ESTRUCTURALS/REQ1.json') -Value '{"v":1}'
        Set-Content -LiteralPath (Join-Path $clone 'ESTRUCTURALS/0 CAPCALERA.docx') -Value 'docx1'
        Set-Content -LiteralPath (Join-Path $clone 'docs/dades/precintades.json') -Value '[]'
        Set-Content -LiteralPath (Join-Path $clone 'suport/Motor.ps1') -Value '# 1'
        & $g $clone add -A; & $g $clone commit -q -m inicial; & $g $clone push -q origin main
        $sha0 = ([string](& git -C $clone rev-parse HEAD)).Trim()

        AssertEq (Invoke-PublicacioGit $clone).Estat 'res' 'git: res de nou -> res (cap commit)'

        Set-Content -LiteralPath (Join-Path $clone 'ESTRUCTURALS/REQ1.json') -Value '{"v":2}'
        Set-Content -LiteralPath (Join-Path $clone 'docs/dades/precintades.json') -Value '[1]'
        Set-Content -LiteralPath (Join-Path $clone 'ESTRUCTURALS/0 CAPCALERA.docx') -Value 'docx2'
        Set-Content -LiteralPath (Join-Path $clone 'suport/Motor.ps1') -Value '# 2'
        $r = Invoke-PublicacioGit $clone
        AssertEq $r.Estat 'pujat' 'git: un cataleg i el mapa canviats -> pujat'
        $alRemot = @(& git -C $remot show --name-only --format= main)
        AssertEq (($alRemot | Sort-Object) -join ',') 'docs/dades/precintades.json,ESTRUCTURALS/REQ1.json' 'git: al GitHub hi van NOMES els .json (ni la capcalera en Word ni el codi)'
        $brut = @(& git -C $clone -c core.quotePath=false status --porcelain | ForEach-Object { $_.Substring(3).Trim('"') } | Sort-Object)
        AssertEq ($brut -join ',') 'ESTRUCTURALS/0 CAPCALERA.docx,suport/Motor.ps1' 'git: la capcalera i el codi es queden com eren (per a Actualitzar.bat)'

        # El GitHub te coses que aquest PC no te (una actualitzacio pendent).
        & git clone -q $remot $altre 2>&1 | Out-Null
        Set-Content -LiteralPath (Join-Path $altre 'suport/Motor.ps1') -Value '# remot'
        & $g $altre commit -q -am remot; & $g $altre push -q origin main
        Set-Content -LiteralPath (Join-Path $clone 'ESTRUCTURALS/REQ1.json') -Value '{"v":3}'
        $abans = ([string](& git -C $clone rev-parse HEAD)).Trim()
        $r = Invoke-PublicacioGit $clone
        AssertEq $r.Estat 'pendent' 'git: el push no va (GitHub va per davant) -> pendent'
        AssertEq ([string](& git -C $clone rev-parse HEAD)).Trim() $abans 'git: el commit es DESFA (cap commit sense pujar, que la copia d''Actualitzar no veuria)'
        AssertEq ((Get-Content -LiteralPath (Join-Path $clone 'ESTRUCTURALS/REQ1.json') -Raw).Trim()) '{"v":3}' 'git: el cataleg de l''usuari es queda tal qual'
        Assert (@(& git -C $clone status --porcelain -- ESTRUCTURALS/REQ1.json).Count -eq 1) 'git: i surt com a canviat (el Backup d''Actualitzar el copia)'

        # Un .json amb un correu de debo: no es puja res (ni els altres).
        Set-Content -LiteralPath (Join-Path $clone 'docs/dades/email-textos.json') -Value '{"cco":"algu@aj-cornella.cat"}'
        $abans = ([string](& git -C $clone rev-parse HEAD)).Trim()
        $r = Invoke-PublicacioGit $clone
        AssertEq "$($r.Estat)|$([string]$r.Detall -match 'correu')" 'no|True' 'git: un .json amb un correu -> no es puja res, i diu per que'
        AssertEq ([string](& git -C $clone rev-parse HEAD)).Trim() $abans 'git: ... i no fa cap commit'
        Remove-Item -LiteralPath (Join-Path $clone 'docs/dades/email-textos.json')

        # Quan a l'index hi ha una altra cosa, no es toca res.
        & git -C $clone add -- suport/Motor.ps1
        AssertEq (Invoke-PublicacioGit $clone).Estat 'no' 'git: hi ha codi a l''index -> no es toca res'
        & git -C $clone reset -q -- suport/Motor.ps1

        # Una altra branca: res.
        & $g $clone checkout -q -b prova
        AssertEq (Invoke-PublicacioGit $clone).Estat 'no' 'git: una altra branca -> no'
        & $g $clone checkout -q main
        Assert ($sha0 -ne '') 'git: el clone de prova tenia historia'

        # ComprovaPublicacio.ps1 (Actualitzar.bat, abans del push): mira els
        # commits locals tal com son al commit.
        $pubPs = (Get-Process -Id $PID).Path
        $pubComp = Join-Path (Split-Path -Parent $TestsDir) 'ComprovaPublicacio.ps1'
        & $g $clone fetch -q origin; & $g $clone reset -q --hard origin/main
        Set-Content -LiteralPath (Join-Path $clone 'ESTRUCTURALS/REQ1.json') -Value '{"v":10}'
        & $g $clone commit -q -am net
        & $pubPs -NoProfile -File $pubComp -Repo $clone | Out-Null
        AssertEq $LASTEXITCODE 0 'ComprovaPublicacio: un commit local net -> es pot pujar (0)'
        Set-Content -LiteralPath (Join-Path $clone 'ESTRUCTURALS/REQ1.json') -Value '{"t":"truca al 612345678"}'
        & $g $clone commit -q -am brut
        $pubSort = (& $pubPs -NoProfile -File $pubComp -Repo $clone 6>&1 2>&1 | Out-String)
        AssertEq $LASTEXITCODE 1 'ComprovaPublicacio: un telefon en un commit local -> ATURAT (1)'
        Assert ($pubSort -match 'REQ1\.json' -and $pubSort -match 'telefon') 'ComprovaPublicacio: diu quin fitxer i que porta'
    } catch {
        Assert $false ("git de debo: excepcio " + $_.Exception.Message)
    } finally {
        Remove-Item -LiteralPath $pubArrel -Recurse -Force -ErrorAction SilentlyContinue
    }
}

Write-Host "`n--- Publicacio: qui la llanca i que ja no fa Actualitzar.bat ---"
$pubSup = Split-Path -Parent $TestsDir
$pubBat = Get-Content -LiteralPath (Join-Path (Split-Path -Parent $pubSup) 'Actualitzar.bat') -Raw
$pubBatCodi = (($pubBat -split "`r?`n") | Where-Object { $_ -notmatch '^\s*REM\b' }) -join "`n"
$pubCodi = { param($nom) ((Get-Content -LiteralPath (Join-Path $pubSup $nom)) | Where-Object { $_ -notmatch '^\s*#' }) -join "`n" }
Assert (-not $pubBatCodi.Contains('Precintades.ps1')) 'Actualitzar.bat: ja no refa el mapa de precintades (ho fa la publicacio)'
Assert (-not $pubBatCodi.Contains('ExportaDades.ps1" -Activitats')) 'Actualitzar.bat: ja no puja les activitats al Drive (ho fa la baixada del GIA)'
Assert ($pubBatCodi.Contains('ExportaDades.ps1" -Plantilles')) 'Actualitzar.bat: les dades dels catalegs que porta l''actualitzacio, si'
Assert ((& $pubCodi 'GiaBaixada.ps1').Contains("Start-Publicacio 'tot'")) 'baixada del GIA: en acabar be, publica (mapa + catalegs)'
Assert ((& $pubCodi 'EditorCatalegs.ps1').Contains("Start-Publicacio 'cataleg'")) 'editor de catalegs: en tancar, publica les dades del mobil'
Assert ((& $pubCodi 'EmailTextos.ps1').Contains("Start-Publicacio 'cataleg'")) 'textos del correu del mobil: en desar, es publiquen'
Assert ($Script:ScriptsSegonPla -contains 'PublicacioAuto.ps1') 'Aturar: la publicacio es un proces del programa'
# L'HISTORIAL REESCRIT (desembre 2026): si suport\historial.txt del GitHub no
# es el del clone, cap rebase (tornaria a apilar l'historial vell, amb les
# dades que es volien treure) sino reset a origin/main; i el pull de sempre,
# nomes a l'altra branca.
$pubHist = ([System.IO.File]::ReadAllText((Join-Path $pubSup 'historial.txt'))).Trim()
Assert ($pubHist -match '^\d+$') 'historial.txt: un numero i prou (el .bat el compara tal qual)'
Assert ($pubBatCodi -match "git show HEAD:suport/historial\.txt" -and $pubBatCodi -match "git show origin/main:suport/historial\.txt") 'Actualitzar.bat: compara el numero del clone i el del GitHub'
Assert ($pubBatCodi -match '(?s)if "!REESCRIT!"=="1" \((?:(?!git pull).)*?git reset --hard origin/main\s*(?:echo[^\r\n]*\s*)*\) else \(.*?git pull --rebase origin main') 'Actualitzar.bat: historial reescrit -> reset sense pull; si no, el pull de sempre'
Assert ($pubBatCodi -match '(?s)git pull --rebase origin main.*?git reset --hard origin/main\s*set "PROTEGITS_CANVIATS=1"') 'Actualitzar.bat: si el pull no acaba, els catalegs committejats sense pujar es tornen a aplicar'
Assert ($pubBatCodi.IndexOf('REESCRIT') -lt $pubBatCodi.IndexOf('git pull --rebase')) 'Actualitzar.bat: es mira ABANS del pull'
Assert ($pubBatCodi -match '(?s)ComprovaPublicacio\.ps1.{0,200}PUBLICABLE=0.{0,200}"%PUBLICABLE%"=="1" \(\s*echo Pujant[^\n]*\n\s*git push origin main') 'Actualitzar.bat: el push nomes si ComprovaPublicacio.ps1 ho deixa'
Assert ((Get-Content -LiteralPath (Join-Path $pubSup 'PublicacioAuto.ps1') -Raw).Contains('Invoke-PublicacioPassada')) 'PublicacioAuto.ps1: fa la passada'
