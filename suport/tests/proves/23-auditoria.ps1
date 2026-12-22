# Area: ELS ARRANJAMENTS DE L'AUDITORIA (desembre 2026): cada prova es un cas en
# que el programa perdia, barrejava o publicava dades sense dir-ho.
# Dot-sourcejat des de run-tests.ps1: comparteix ambit i comptador d'asserts.

$auOrigLad = $env:LOCALAPPDATA
$auOrigLlic = $Script:LlicDbDir
$auOrigAct = $script:ActExtrRegistryDir
$auOrigLocal = $LocalActivitatsDir
$auOrigMutex = $Script:BaseMutexNom
$auDir = Join-Path ([System.IO.Path]::GetTempPath()) ('aud-proves-' + [guid]::NewGuid().ToString('N'))
try {
    New-Item -ItemType Directory -Path $auDir -Force | Out-Null
    $env:LOCALAPPDATA = $auDir
    $LocalActivitatsDir = $auDir
    $Script:BaseMutexNom = 'Global\InformesCornella.Prova' + $PID   # el de debo el pot tenir una altra suite

    Write-Host "`n--- Auditoria: una lectura fallida no buida res ---"
    $auJ = Join-Path $auDir 'x.json'
    [System.IO.File]::WriteAllText($auJ, '{"bo": 1}')
    $Script:JsonNoLlegits[$auJ] = 'lectura'   # com si la xarxa hagues fallat en llegir-lo
    $auE = ''; try { Write-JsonFile $auJ @{ nou = 1 } } catch { $auE = $_.Exception.Message }
    Assert ($auE -match 'no s.hi desa res') 'JSON: si la lectura d abans va fallar, no s hi escriu (i es diu)'
    AssertEq ([int](Read-JsonFile $auJ).bo) 1 'JSON: ...i el que hi havia segueix alli'
    Write-JsonFile $auJ @{ nou = 1 }
    AssertEq ([int](Read-JsonFile $auJ).nou) 1 'JSON: despres d una lectura bona, es torna a poder desar'
    [System.IO.File]::WriteAllText($auJ, '{"bo": 1, tallat')
    [void](Read-JsonFile $auJ)
    Write-JsonFile $auJ @{ nou = 2 }
    $auMal = @(Get-ChildItem -LiteralPath $auDir -Filter 'x.json.malmes-*')
    AssertEq $auMal.Count 1 'JSON: un fitxer malmes es guarda a part abans de sobreescriure l'
    Assert ([System.IO.File]::ReadAllText($auMal[0].FullName).Contains('tallat')) 'JSON: ...tal com era'

    $Script:LlicDbDir = $auDir; $script:ActExtrRegistryDir = $auDir
    foreach ($auC in @(
            @{ Nom = 'llicencies'; Path = (Get-LlicenciaDbPath); Fes = { Load-LlicenciaDb } },
            @{ Nom = 'extraordinaries'; Path = (Get-ActExtrRegistryPath); Fes = { Load-ActExtrRegistry } },
            @{ Nom = 'recordatoris'; Path = (_RecPath); Fes = { _RecLlegeix } },
            @{ Nom = 'controls periodics'; Path = (_CpAvisatsPath); Fes = { Read-CpAvisats } })) {
        $auP = [string]$auC.Path
        New-Item -ItemType Directory -Path (Split-Path -Parent $auP) -Force | Out-Null
        $auT = ''; try { [void](& $auC.Fes) } catch { $auT = 'peta' }
        AssertEq $auT '' ($auC.Nom + ': sense fitxer, buit')
        [System.IO.File]::WriteAllText($auP, '{ tallat')
        $auT = ''; try { [void](& $auC.Fes) } catch { $auT = 'peta' }
        AssertEq $auT 'peta' ($auC.Nom + ': il-legible, s atura (mai "no n hi ha cap")')
        Remove-Item -LiteralPath $auP -Force
    }

    Write-Host "`n--- Auditoria: Recordatoris, cada canvi toca nomes el seu tros ---"
    $auCl = [string]@(_RecCampanyes)[0].Clau
    $auVell = _RecLlegeix                       # la pantalla s obre ara...
    [void](_RecDesaEnviament $auCl '361' '2026-12-01')   # ...i l automatic envia mentrestant
    $auCfg = $auVell.campanyes[$auCl]; $auCfg['maxPerTanda'] = 7
    [void](_RecDesaConfig $auCl $auCfg)
    $auAra = _RecLlegeix
    AssertEq "$($auAra.campanyes[$auCl]['maxPerTanda'])|$([string]$auAra.historial[$auCl]['361'].ultim -like '2026-12-01*')" '7|True' 'recordatoris: desar la configuracio no s endu l historial de l automatic'
    [void](_RecDesaExclou $auCl '362' $true)
    $auAra = _RecLlegeix
    AssertEq "$([bool]$auAra.historial[$auCl]['362'].excloure)|$([int]$auAra.historial[$auCl]['361'].compte)" 'True|1' 'recordatoris: excloure una activitat no toca les altres'

    Write-Host "`n--- Auditoria: l'editor de la base obert a dos PC ---"
    $auB = Join-Path $auDir 'informes-db.json'
    $auInf = { param($r) [pscustomobject]@{ ruta = $r; data = '2026-01-01'; conclusio = ''; conclusio_breu = 'Requeriment'; ignorat = $false; editat_a_ma = $false } }
    Write-JsonFile $auB ([pscustomobject]@{ actualitzat_el = 'x'; activitats = @(
        [pscustomobject]@{ id_gia = '1'; estat_actual = 'Requeriment'; informes = @((& $auInf 'a')) },
        [pscustomobject]@{ id_gia = '2'; estat_actual = 'Requeriment'; informes = @((& $auInf 'b')) }) }) 8
    $auObre = { $d = Read-JsonFile $auB; @{ Db = $d; Path = $auB; Segell = (_SegellBase $d); Firma = (_FirmaFitxer $auB); Ini = (_EdicionsBase $d) } }
    $auPc1 = & $auObre; $auPc2 = & $auObre
    $auI = $auPc1.Db.activitats[0].informes[0]; _MarcaEditatAMa $auI; $auI.conclusio_breu = 'Favorable'
    AssertEq (Save-BaseEditada $auPc1) 'desat' 'dos PC: el primer desa'
    Start-Sleep -Milliseconds 20
    $auI = $auPc2.Db.activitats[1].informes[0]; _MarcaEditatAMa $auI; $auI.conclusio_breu = 'FI Requeriment'
    AssertEq (Save-BaseEditada $auPc2) 'fusionat' 'dos PC: el segon veu que ha canviat'
    AssertEq (@((Read-JsonFile $auB).activitats | ForEach-Object { $_.informes[0].conclusio_breu }) -join '|') 'Favorable|FI Requeriment' 'dos PC: hi son les correccions de TOTS DOS'
    $auPc3 = & $auObre
    $auI = $auPc3.Db.activitats[0].informes[0]; $auI.ignorat = $true
    [void](Save-BaseEditada $auPc3); $auI.ignorat = $false
    AssertEq (Save-BaseEditada $auPc3) 'desat' 'un sol PC: desar dues vegades seguides no es cap fusio'
    [System.IO.File]::WriteAllText($auB, '{ tallat')
    $auE = ''; try { [void](Save-BaseEditada $auPc3) } catch { $auE = 'peta' }
    AssertEq "$auE|$([System.IO.File]::ReadAllText($auB))" 'peta|{ tallat' 'base il-legible: no s hi escriu a sobre'

    Write-Host "`n--- Auditoria: els paquets del mobil ---"
    $auSt = @{ Fets = 0; Mous = 0; Falla = $false; MouFalla = $false }
    $auFns = @{
        Reserva = { param($f) $true }
        Baixa   = { param($f) 'ruta' }
        Genera  = { param($r) if ($auSt.Falla) { throw 'el Word no respon' }; $auSt.Fets++ }.GetNewClosure()
        Mou     = { param($f) if ($auSt.MouFalla) { throw 'xarxa' }; $auSt.Mous++ }.GetNewClosure()
        MouError = { param($f) $auSt.Mous++ }.GetNewClosure()
    }
    $auF = [pscustomobject]@{ Id = 'p1'; Name = 'paquet_1.json' }
    $auSt.MouFalla = $true
    AssertEq (Invoke-MobilPaquet $auF $auFns) 'ok' 'paquet: fet, encara que no s hagi pogut moure'
    $auSt.MouFalla = $false
    AssertEq "$(Invoke-MobilPaquet $auF $auFns)|$($auSt.Fets)" 'mogut|1' 'paquet: a la volta seguent nomes es mou, NO se n fa un altre informe'
    $auSt.Falla = $true
    $auF2 = [pscustomobject]@{ Id = 'p2'; Name = 'paquet_2.json' }
    AssertEq ((1..3 | ForEach-Object { Invoke-MobilPaquet $auF2 $auFns }) -join ',') 'espera,espera,error' 'paquet: tres intents abans de donar-lo per perdut'
    Assert ([string](Get-MobilEstat)['avis_informes'] -match 'paquet_2') 'paquet: ...i el programa ho dira'
    $auFns.Reserva = { param($f) $false }
    AssertEq (Invoke-MobilPaquet ([pscustomobject]@{ Id = 'p3'; Name = 'p3.json' }) $auFns) 'altre' 'paquet: el que ha agafat un altre PC no es toca'
    $auNow = [datetime]'2026-12-20T10:00:00'
    Assert (-not (_MobilCuaLliure ([pscustomobject]@{ pc = 'PC2'; pcEl = '2026-12-20T09:30:00Z' }) 'PC1' $auNow)) 'reserva: d un altre PC i recent, no'
    Assert (_MobilCuaLliure ([pscustomobject]@{ pc = 'PC2'; pcEl = '2026-12-20T07:00:00Z' }) 'PC1' $auNow) 'reserva: abandonada, si'
    $auSec = @([pscustomobject]@{ Title = 'S'; Items = @([pscustomobject]@{ Kind = 'item'; Short = 'P'; Children = @() }) })
    $auFa = Get-PaquetFaltes $auSec @([pscustomobject]@{ Title = 'C1' }) @((_ItemKey 'S' 'P'), (_ItemKey 'S' 'Reanomenat')) @('C1', 'C2')
    AssertEq "$(@($auFa.Punts).Count)|$(@($auFa.Conclusions) -join ',')" '1|C2' 'paquet: el que el PC no te es diu'
    $auMou = @{ N = 0; E = 0 }
    $auCua = @{
        Llista = { @([pscustomobject]@{ Id = 'c1'; Name = 'correu_1.json' }) }; Llegeix = { param($id) '{ "Tipus": "correu", "To": "a@exemple.cat", "Assumpte": "x", "Html": "y" }' }
        Config = { @{ PublicKey = 'p'; ServiceId = 's'; TemplateId = 't'; PrivateKey = 'k' } }; Envia = { param($c, $m) $auMou.E++ }.GetNewClosure()
        Mou = { param($id) throw 'xarxa' }; EsFet = { param($id) Test-MobilCuaFet $id }; ApuntaFet = { param($id) Add-MobilCuaFet $id } }
    [void](Invoke-CorreuCuaPassada $auCua); [void](Invoke-CorreuCuaPassada $auCua)
    AssertEq $auMou.E 1 'correu del mobil: si no es pot moure, NO es torna a enviar'

    Write-Host "`n--- Auditoria: els automatismes que fallen ---"
    $auPl = Add-AutoReintentClaus ([ordered]@{ auto = $true; auto_el = '' })
    $auT0 = [datetime]'2026-12-14T08:00:00'
    foreach ($auK in 1..3) {
        $auCv = Get-AutoResultatEstat $auPl $false 'sense xarxa' $auT0.AddHours(2 * $auK)
        foreach ($auKk in $auCv.Keys) { $auPl[$auKk] = $auCv[$auKk] }
        AssertEq (Test-AutoReintentToca $auPl $auT0.AddHours(2 * $auK).AddMinutes(5)) $false "auto: fallada $auK, no es repeteix de seguida"
        AssertEq (Test-AutoReintentToca $auPl $auT0.AddHours(2 * $auK).AddMinutes(61)) ($auK -lt 3) "auto: fallada $auK, al cap d una hora"
        AssertEq ((Get-AutoFallatText 'X' $auPl) -ne '') ($auK -eq 3) "auto: fallada $auK, avis al programa"
    }
    $auCv = Get-AutoResultatEstat $auPl $true '' $auT0.AddDays(1); foreach ($auKk in $auCv.Keys) { $auPl[$auKk] = $auCv[$auKk] }
    AssertEq "$(Get-AutoFallatText 'X' $auPl)|$(Test-AutoReintentToca $auPl $auT0.AddDays(2))" '|False' 'auto: quan va be, es neteja'
    foreach ($auN in 'SgEstatPlantilla', 'ExEstatPlantilla', 'CpEstatPlantilla') { Assert ((Get-Variable $auN -Scope Script -ValueOnly).Contains('fallades')) ($auN + ': l estat guarda les fallades') }

    Write-Host "`n--- Auditoria: textos i dades que es perdien ---"
    AssertEq (_SplitTextAndUrls 'Vegeu https://a.cat/x per al model {{MODEL}}.').Text 'Vegeu per al model {{MODEL}}.' 'enllac: el text de darrere hi es'
    AssertEq (_NormalitzaExpedient '2025/01/00012345678901') '2025-1-12345678901' 'expedient: mes de 10 xifres no peta'
    AssertEq (_NormalitzaExpedient '0/000') '0-0' 'expedient: els zeros sols es queden'
    Assert (_CapcaleraDUnAltreGia '361' '362') 'capcalera: les dades son d un altre GIA'
    Assert (-not (_CapcaleraDUnAltreGia '' '362')) 'capcalera: escrites a ma, no se n diu res'
    $auLl = @{ Tecnic = @{ Nom = 'x' }; ProjKeys = @('a'); CondActors = @('b'); Fase = 'PRE' }
    Clear-LlicenciaState $auLl
    AssertEq "$($auLl.Tecnic.Count)|$($null -eq $auLl.ProjKeys)|$($null -eq $auLl.CondActors)|$($auLl.Fase)" '0|True|True|PRE' 'llicencia: en canviar de GIA no queda res de l altra (la fase, si)'
    AssertEq (_ActExtrAvisMobilitat @('PAU')) '' 'extraordinaries: sense mobilitat pendent, cap avis'
    Assert ((_ActExtrAvisMobilitat @('MOBILITAT')) -match 'SENSE CAP PUNT') 'extraordinaries: nomes la mobilitat -> avisa que sortiria buit'

    $auPdfA = Join-Path $auDir 'a.pdf'; $auPdfB = Join-Path $auDir 'b.pdf'
    [System.IO.File]::WriteAllText($auPdfA, '%PDF-1.4 un'); [System.IO.File]::WriteAllText($auPdfB, '%PDF-1.4 dos')
    $auC1 = Copy-LlicAdjunts '9' @('OGAU') @{ OGAU = $auPdfA }
    $auC2 = Copy-LlicAdjunts '9' @('OGAU') @{ OGAU = $auPdfB }
    AssertEq "$([System.IO.File]::ReadAllText($auC1.Llista[0]))|$([System.IO.File]::ReadAllText($auC2.Llista[0]))" '%PDF-1.4 un|%PDF-1.4 dos' 'adjunts: el segon informe no substitueix el PDF del primer'
    AssertEq (Copy-LlicAdjunts '9' @('OGAU') @{ OGAU = $auPdfB }).Llista[0] $auC2.Llista[0] 'adjunts: el mateix PDF no es torna a copiar'

    $auSig = 'xxxx/ByteRange [0 60 70 10]' + (' ' * 33) + '<aaaaaaaa>' + (' ' * 30)
    $auSig2 = $auSig.Substring(0, 100) + '/ByteRange [0 150 160 20]' + (' ' * 25) + '<bbbbbbbb>' + (' ' * 20)
    $auFi = _PdfTrobaFirma ([System.Text.Encoding]::ASCII.GetBytes($auSig2))
    AssertEq "$($auFi.Ok)|$($auFi.HexStart)" 'True|151' 'PDF signat dos cops: es treballa amb l ultima signatura'

    Write-Host "`n--- Auditoria: Seguiment, un pendent sense comentari ---"
    $auW = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    $auP = { param($t, $neg) '<w:p><w:r><w:rPr>' + $(if ($neg) { '<w:b/>' }) + '</w:rPr><w:t xml:space="preserve">' + $t + '</w:t></w:r></w:p>' }
    $auN = { param($n, $t) '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">' + $n + '. </w:t></w:r><w:r><w:t>' + $t + '</w:t></w:r></w:p>' }
    $auAn = { param($t, $neg) '<w:p><w:r><w:t xml:space="preserve">16/09/2026: </w:t></w:r><w:r><w:rPr>' + $(if ($neg) { '<w:b/>' }) + '</w:rPr><w:t>' + $t + '</w:t></w:r></w:p>' }
    $auX = New-XmlInfoFromString ('<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="' + $auW + '"><w:body>' + (& $auP 'Capcalera') +
        (& $auN 1 'Soroll.') + (& $auAn "No s'aporta." $true) + (& $auN 2 'Baixa tensio.') + (& $auAn "S'aporta." $false) + (& $auP 'Ho poso al seu coneixement.') +
        '<w:sectPr/></w:body></w:document>')
    $auBp = @(_BodyParagraphsXml $auX)
    $auMo = _BuildSeguimentModel @(_CollectParaRecordsXml $auX $auBp)
    AssertEq (@($auMo.Requirements | ForEach-Object { [bool]$_.WasResolved }) -join ',') 'False,True' 'seguiment: d entrada, un pendent i un resolt'
    _ApplySeguimentTransform -xmlInfo $auX -bodyParas $auBp -model $auMo -conclusionStartIndex 6 `
        -decisions @([pscustomobject]@{ Resolved = $false; NewComment = '' }, [pscustomobject]@{ Resolved = $false; NewComment = ' ' }) `
        -dateStr '22/12/2026' -conclHeaderText 'CONCLUSIONS' -selectedConclusions @() -alwaysConclusions @() -fields ([ordered]@{})
    $auMo2 = _BuildSeguimentModel @(_CollectParaRecordsXml $auX @(_BodyParagraphsXml $auX))
    AssertEq (@($auMo2.Requirements | Select-Object -First 2 | ForEach-Object { [bool]$_.WasResolved }) -join ',') 'False,False' 'seguiment: a la ronda seguent, tots dos segueixen PENDENTS'

    Write-Host "`n--- Auditoria: l'editor de catalegs ---"
    $auPerd = @()
    foreach ($auFx in @(Get-ChildItem -LiteralPath (Join-Path $RepoRoot 'ESTRUCTURALS') -Filter '*.json')) {
        $auO = Read-JsonFile $auFx.FullName
        if ($null -eq $auO.nodes) { continue }
        foreach ($auX1 in @(_Ed_TextsQueNoSortirien (_Ed_JsonToModel $auO))) { $auPerd += ($auFx.Name + ': ' + $auX1) }
    }
    AssertEq ($auPerd -join ' | ') '' 'catalegs de debo: no hi ha cap text que no surti (i es poden desar)'
    $auNode = { param($t, $tit, $cos, $fills) @{ tipus = $t; titol = $tit; cos = @($cos | ForEach-Object { @{ runs = @(@{ t = $_ }) } }); fills = @($fills) } }
    $auM = @{ familia = 'cataleg'; nodes = @((& $auNode 'seccio' 'S' @() @((& $auNode 'item' 'I' @('a') @((& $auNode 'item' 'F' @('b') @((& $auNode 'item' 'NET' @('c') @()))))))) ) }
    AssertEq @(_Ed_TextsQueNoSortirien $auM).Count 1 'editor: un sub-punt de tercer nivell es refusa'
    $auM = @{ familia = 'conclusions'; nodes = @((& $auNode 'seccio' 'S' @() @((& $auNode 'item' 'C' @('un', 'dos') @()), (& $auNode 'item' 'D' @('un', '') @())))) }
    AssertEq @(_Ed_TextsQueNoSortirien $auM).Count 1 'editor: una conclusio de dos paragrafs es refusa (un paragraf buit no compta)'
    $auJs = _Ed_JsonDeModel (_Ed_JsonToModel ('{"tipus":"t","familia":"cataleg","intro":[],"nodes":[{"tipus":"seccio","titol":"S","camp_nou":"hola","cos":[],"fills":[]}]}' | ConvertFrom-Json))
    Assert ($auJs -match '"camp_nou":\s*"hola"') 'editor: desar conserva els camps que no coneix'

    Write-Host "`n--- Auditoria: el que no es pot publicar ---"
    # Dades inventades. El DNI 12345678Z es l'exemple de sempre.
    foreach ($auD in @('+34 612 345 678', '93-377-12-34', '612.34.56.78', '93 377 12 34', '12.345.678-Z', '12345678 z', 'x-1234567-l', 'B-12345678', 'ES12 3456 7890 1234 5678 9012')) {
        Assert (@(Get-PubDadesPersonals ('text ' + $auD + ' text')).Count -gt 0) ('publicacio: detecta ' + $auD)
    }
    foreach ($auD in @('truqueu al 93 377 02 12', '10.000.000 a repartir', 'Decret 112/2010, de 31', '41.356789123, 2.079876543', '2026-12-22')) {
        AssertEq @(Get-PubDadesPersonals $auD).Count 0 ('publicacio: no es cap dada personal: ' + $auD)
    }
    if (Get-Command git -ErrorAction SilentlyContinue) {
        $auR = Join-Path $auDir 'remot.git'; $auCl1 = Join-Path $auDir 'clone'
        $auG = { $a = @($args); & git -C $auCl1 -c user.name=t -c user.email=t@t @a 2>&1 | Out-Null }
        & git init -q --bare -b main $auR 2>&1 | Out-Null
        & git -c init.defaultBranch=main clone -q $auR $auCl1 2>&1 | Out-Null
        $auCat = Join-Path $auCl1 'ESTRUCTURALS/REQ1.json'
        New-Item -ItemType Directory -Path (Split-Path -Parent $auCat) -Force | Out-Null
        [System.IO.File]::WriteAllText($auCat, '{"v":1}'); & $auG add -A; & $auG commit -q -m a; & $auG push -q origin main
        [System.IO.File]::WriteAllText($auCat, '{"v":"612 345 678"}'); & $auG commit -q -am b
        [System.IO.File]::WriteAllText($auCat, '{"v":3}'); & $auG commit -q -am c
        $auMc = Get-PubMotiusCommits $auCl1
        AssertEq "$(@($auMc.Final).Count)|$(@($auMc.Mig).Count)" '0|1' 'publicacio: el resultat es net pero un commit de pel mig no'
        [System.IO.File]::WriteAllText($auCat, '{"v":4}')
        AssertEq "$((Invoke-PublicacioGit $auCl1).Estat)|$(([string](& git -C $auR log --format=%s main)).Trim())" 'no|a' 'publicacio del programa: no puja els commits pendents que no es poden publicar'
        & $auG checkout -q -- ESTRUCTURALS; & $auG reset -q --hard
        [System.IO.File]::WriteAllText($auCat, '{"v":3}')
        & (Get-Process -Id $PID).Path -NoProfile -File (Join-Path (Split-Path -Parent $TestsDir) 'ComprovaPublicacio.ps1') -Repo $auCl1 | Out-Null
        AssertEq $LASTEXITCODE 0 'ComprovaPublicacio: la dada ja s ha tret -> es pot pujar'
        $auHist = (& git -C $auCl1 log -p --format=%s origin/main..HEAD) -join "`n"
        Assert ($auHist -notmatch '612 345 678') 'ComprovaPublicacio: ...i la historia que es puja ja no la porta'
        AssertEq ([System.IO.File]::ReadAllText($auCat).Trim()) '{"v":3}' 'ComprovaPublicacio: el cataleg es queda com estava'
    }

    Write-Host "`n--- L'Excel, pel NOM de les columnes: l'ordre no hi fa res ---"
    . (Join-Path $TestsDir 'columnes-barrejades.ps1')
    Test-ColumnesBarrejades 'la capcalera (Pas 2)' { param($f) Initialize-ActivitatsCache $f } 'C MAJOR 5 B 1 2'
    Test-ColumnesBarrejades 'Controls periodics' { param($f) _ReadControlsPeriodics @{ File = $f } } 'DataControlIni=24/03/2025'
    Test-ColumnesBarrejades 'Pla de verificacio' { param($f) _ReadPlaVerificacio @{ File = $f } | ForEach-Object { $_.Remove('Col'); $_ } } 'Control=2025-03-24'
    Test-ColumnesBarrejades 'Excel Errors' { param($f) _ReadExcelErrors @{ File = $f } | ForEach-Object { $_.Remove('Col'); $_ } } 'UTMX=424456'
    $auSg = {
        param($ordre, $def)
        $m = (New-LlibreColumnes $ordre).Fulles[0]
        $h = _HeadersDeFila1 $m $m.GetLength(1)
        $fs = @(for ($r = 2; $r -le $m.GetLength(0); $r++) { , @(for ($c = 1; $c -le $m.GetLength(1); $c++) { $m[$r, $c] }) })
        _CbText @(_SgFilesPerFulla $def $h $fs (_FindCampInfoPairs $h) $null ([datetime]'2026-12-22'))
    }
    foreach ($d in @(_SgFullesDef | Where-Object { @('PRECINTES', 'ANNEX II') -contains $_.Nom })) {
        $g = & $auSg 'gia' $d
        Assert ($g.Contains('BAR PROVA SL') -and -not $g.Contains('TALLER')) ('columnes: Seguiment, ' + $d.Nom)
        AssertEq "$((& $auSg 'reves' $d) -eq $g)|$((& $auSg 'barreja' $d) -eq $g)" 'True|True' ('columnes: Seguiment, ' + $d.Nom + ', en qualsevol ordre el mateix')
    }
    $auCc = @('Data control inicial/funcionament/verificaci', ('Data control inicial/verificaci' + [char]0x00F3))
    AssertEq "$(Get-ColumnaEstes $auCc 'CONTROL')|$(Get-ColumnaEstes @($auCc[1], $auCc[0]) 'CONTROL')" '2|1' 'columnes: el nom exacte mana sobre un que s hi assembla'

    Write-Host "`n--- L'aforament amb comes es un error (Excel Errors) ---"
    foreach ($auP in @(@('1.200,5', $true), @('35,0', $true), @('1.200', $true), @('12.5', $true), @('35', $false), @('35.0', $false), @('0', $false), @('', $false))) {
        AssertEq (@(Get-ExcelErrorsFila @{ AFORAMENT = $auP[0] } @{} | Where-Object { $_.Tipus -eq 'aforament' }).Count -gt 0) $auP[1] ("aforament '" + $auP[0] + "'")
    }
    Assert ($Script:ExTipus.Contains('aforament')) 'aforament: surt com a tipus a la finestra'

    Write-Host "`n--- El filtre: tota la informacio sensible ---"
    # Tot inventat.
    $auRuta = 'ESTRUCTURALS/REQ1.json'
    $auDins = { param($t) '{"cos":[{"runs":[{"t":"' + $t + '"}]}]}' }
    $auIdx = New-PubIndexNoms @('OBRADOR INVENTAT DEL BARRI SL', 'ZURBANO IMAGINARI, WENCESLAU', 'AJUNTAMENT DE CORNELLA', 'MERCAT')
    $Script:PubConegutsLlegits = $true; $Script:PubConeguts = $auIdx
    foreach ($auD in @(
            'la titular Maria Prova Exemple', 'MARIA PROVA EXEMPLE', 'a nom de Wenceslau Imaginari', "l'Obrador Inventat del Barri, S.L. ha presentat", 'en Wenceslau Zurbano Imaginari',
            'al carrer Major, 5', "a l'avinguda del Baix Llobregat, 12-14", 'C MAJOR 5 B', 'ID GIA: 1234', 'GIA n\u00fam. 361',
            'matricula 1234-BCD', '4582301DF2748D0001AB', '4111 1111 1111 1111', 'contrasenya: Secreta99', ('AIza' + ('x' * 35)), 'tel. 612 34 56 78')) {
        Assert ((Get-PubMotiuFitxer $auRuta (& $auDins $auD)) -ne '') ('filtre: atura "' + $(if ($auD.Length -gt 60) { 'una clau' } else { $auD }) + '"')
    }
    Assert ((Get-PubMotiuFitxer $auRuta '{"runs":[{"t":"612 34"},{"b":true,"t":" 56 78"}]}') -ne '') 'filtre: un telefon partit en dos trossos tambe'
    Assert ((Get-PubMotiuFitxer $auRuta '{"TITULAR":"Qui sigui"}') -match 'TITULAR') 'filtre: un camp de titular ple'
    foreach ($auD in @('l\u0027Ajuntament de Cornella demana', 'al carrer Major', 'el carrer de 5 m d\u0027amplada', 'Decret 112/2010, de 31 d\u0027agost', 'article 5 de la Llei 20/2009', '<<TITULAR>> i <<ID_GIA>>', 'el Mercat municipal', 'UNE-EN 12464-1:2022', 'BOE-A-2006-5515')) {
        AssertEq (Get-PubMotiuFitxer $auRuta (& $auDins $auD)) '' ('filtre: deixa passar "' + $auD + '"')
    }
    $auJa = & $auDins 'Carrer del Mig, 97'
    AssertEq (Get-PubMotiuFitxer $auRuta $auJa $auJa) '' 'filtre: una adreca que ja es publica no torna a aturar'
    Assert ((Get-PubMotiuFitxer $auRuta (& $auDins '612 34 56 78') (& $auDins '612 34 56 78')) -ne '') 'filtre: un telefon, encara que ja hi fos, si'
    $auMapa = '{"Activitats":[{"id":"1","activitat":"BAR","adreca":"C MAJOR 5","lat":41.3,"lon":2.0}]}'
    AssertEq (Get-PubMotiuFitxer 'docs/dades/precintades.json' $auMapa) '' 'filtre: el mapa public porta l adreca a posta'
    Assert ((Get-PubMotiuFitxer 'docs/dades/precintades.json' $auMapa.Replace('"lat"', '"titular":"X","lat"')) -ne '') 'filtre: ...pero cap camp mes'
    $auMal = @(); foreach ($auFx in @(Get-ChildItem -LiteralPath (Join-Path $RepoRoot 'ESTRUCTURALS') -Filter '*.json')) { $x = Get-PubMotiuFitxer ('ESTRUCTURALS/' + $auFx.Name) ([System.IO.File]::ReadAllText($auFx.FullName)); if ($x) { $auMal += $x } }
    AssertEq ($auMal -join ' ; ') '' 'filtre: els catalegs de debo passen tots (cap falsa alarma)'
    # Els noms surten de la copia de l'Excel, sense obrir-lo.
    $auMcd = $Script:MemoriaCauDir; $Script:MemoriaCauDir = Join-Path $auDir 'cau'; New-Item -ItemType Directory -Path $Script:MemoriaCauDir | Out-Null
    try {
        $auLl = New-LlibreColumnes 'reves'
        if (_CopiaExcelTipus) {
            [CornellaApp.CopiaExcel]::Desa((_MemoriaCauFitxer 'llibre-exportacioactivitats.bin'), 'k', [string[]]$auLl.Noms, [object[]]$auLl.Fulles)
            $Script:PubConegutsLlegits = $false; $Script:PubConeguts = $null
            $auIx = Get-PubConeguts
            AssertEq "$($auIx.ContainsKey('bar prova'))|$($auIx.ContainsKey('pere prova'))" 'True|True' 'filtre: els titulars i representants, de la copia de l Excel'
        }
    } finally { $Script:MemoriaCauDir = $auMcd; $Script:PubConegutsLlegits = $false; $Script:PubConeguts = $null }

    # Si el filtre atura la publicacio, el menu ho diu (un cop).
    $auSd = $Script:SettingsDir; $Script:SettingsDir = $auDir
    try {
        Set-PubAvis @{ Estat = 'no'; Detall = 'no es puja res: REQ1.json: porta un telefon' }
        Assert ((Read-PubAvis).Contains('REQ1.json')) 'publicacio aturada pel filtre: el menu ho diu'
        AssertEq (Read-PubAvis) '' 'publicacio aturada: l avis surt una vegada'
        Set-PubAvis @{ Estat = 'no'; Detall = 'no es puja res: X' }; Set-PubAvis @{ Estat = 'pujat'; Detall = '' }
        AssertEq (Read-PubAvis) '' 'publicacio: si despres va be, cap avis'
    } finally { $Script:SettingsDir = $auSd }
} catch {
    Assert $false ('Auditoria: la prova ha petat: ' + $_.Exception.Message + ' (linia ' + $_.InvocationInfo.ScriptLineNumber + ')')
} finally {
    $env:LOCALAPPDATA = $auOrigLad
    $Script:LlicDbDir = $auOrigLlic; $script:ActExtrRegistryDir = $auOrigAct
    $LocalActivitatsDir = $auOrigLocal; $Script:BaseMutexNom = $auOrigMutex
    Remove-Item -LiteralPath $auDir -Recurse -Force -ErrorAction SilentlyContinue
}
