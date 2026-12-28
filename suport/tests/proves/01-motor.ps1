# El motor: text, camps, enllacos, Seguiment i mode paquet
#
# Es DOT-SOURCE des de run-tests.ps1: mateix ambit, mateixes variables i el
# mateix comptador d'asserts. No s'executa sol.

Write-Host "`n--- _NormalitzaText ---"
AssertEq (_NormalitzaText 'Estès')            'estes'           '_NormalitzaText treu accents i minuscula'
AssertEq (_NormalitzaText '  ÀCTIVITAT  ')    'activitat'       '_NormalitzaText trim + accents'
AssertEq (_NormalitzaText $null)              ''                '_NormalitzaText null -> buit'

Write-Host "`n--- _CellToString ---"
AssertEq (_CellToString ([double]1000))      '1000'            '_CellToString enter sense decimals'
AssertEq (_CellToString ([double]12.5))      '12.5'            '_CellToString decimal'
AssertEq (_CellToString '  hola ')           'hola'            '_CellToString string trim'
AssertEq (_CellToString $null)               ''                '_CellToString null -> buit'

Write-Host "`n--- _FormatDateOnly ---"
# 45000 (serial OLE) = 2023-03-15. Comprovem nomes que NO porti hora i tingui forma de data.
$d = _FormatDateOnly ([double]45000)
Assert ($d -match '^\d{2}/\d{2}/\d{4}$') "_FormatDateOnly serial OLE -> dd/MM/yyyy (obtingut '$d')"
$d2 = _FormatDateOnly '15/03/2023 9:30:00'
Assert ($d2 -match '^\d{2}/\d{2}/\d{4}$') "_FormatDateOnly text amb hora -> nomes data (obtingut '$d2')"
AssertEq (_FormatDateOnly $null)             ''                '_FormatDateOnly null -> buit'

Write-Host "`n--- _FindLatestActivitatsIn: el nom nou i l'antic (octubre 2026) ---"
$flDir = Join-Path ([System.IO.Path]::GetTempPath()) ('flact-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $flDir -Force | Out-Null
try {
    foreach ($n in @('2026-09-01 ACTIVITATS.xlsx', 'ExportacioActivitats_20261014.xls', 'ExportacioEstabliments_20261020.xls', '~$ExportacioActivitats_20261030.xls')) { Set-Content -LiteralPath (Join-Path $flDir $n) -Value 'x' }
    AssertEq (_FindLatestActivitatsIn $flDir).File.Name 'ExportacioActivitats_20261014.xls' 'el programa troba ExportacioActivitats_AAAAMMDD (no el dels establiments ni el temporal ~$)'
    AssertEq ((_FindLatestActivitatsIn $flDir).Date.ToString('yyyy-MM-dd')) '2026-10-14' 'i la data, del nom'
} finally { Remove-Item -LiteralPath $flDir -Recurse -Force -ErrorAction SilentlyContinue }
AssertEq ((_ParseActivitatsDate ([pscustomobject]@{ Source = 'ExportacioActivitats_20261014.xls' })).ToString('yyyy-MM-dd')) '2026-10-14' '_ParseActivitatsDate: la data del Source amb el nom nou'

Write-Host "`n--- _ParseActivitatsDate (data de l'activitats.json del Drive) ---"
$pd1 = _ParseActivitatsDate ([pscustomobject]@{ SourceDate = '2026-06-01' })
AssertEq ($pd1.ToString('yyyy-MM-dd')) '2026-06-01' '_ParseActivitatsDate llegeix SourceDate'
$pd2 = _ParseActivitatsDate ([pscustomobject]@{ Source = '2026-05-29 ACTIVITATS.xlsx' })
AssertEq ($pd2.ToString('yyyy-MM-dd')) '2026-05-29' '_ParseActivitatsDate fallback al nom Source'
Assert ((_ParseActivitatsDate ([pscustomobject]@{ x = 1 })) -eq [datetime]::MinValue) '_ParseActivitatsDate sense data -> MinValue'
Assert ((_ParseActivitatsDate $null) -eq [datetime]::MinValue) '_ParseActivitatsDate null -> MinValue'

Write-Host "`n--- Test-ShouldExportActivitats (skip si el Drive ja esta al dia) ---"
$dLocal = [datetime]'2026-06-01'
Assert (-not (Test-ShouldExportActivitats $dLocal ([datetime]'2026-06-01'))) 'mateixa data -> NO exporta (skip)'
Assert (-not (Test-ShouldExportActivitats $dLocal ([datetime]'2026-06-05'))) 'Drive mes nou -> NO exporta'
Assert (Test-ShouldExportActivitats $dLocal ([datetime]'2026-05-20'))        'local mes nova -> exporta'
Assert (Test-ShouldExportActivitats $dLocal ([datetime]::MinValue))          'Drive sense base -> exporta'
Assert (Test-ShouldExportActivitats ([datetime]::MinValue) ([datetime]'2026-06-01')) 'sense data local fiable -> exporta (per seguretat)'

Write-Host "`n--- _ItemKey ---"
AssertEq (_ItemKey 'Sec' 'Item')             'Sec::Item'       '_ItemKey 2 parts'
AssertEq (_ItemKey 'Sec' 'Item' 'Fill')      'Sec::Item::Fill' '_ItemKey 3 parts'

Write-Host "`n--- _TextMatches ---"
Assert (_TextMatches 'Autoritzacions' 'auto')   '_TextMatches conte (case-insensitive)'
Assert (_TextMatches 'Sanitat' '')              '_TextMatches needle buit -> sempre cert'
Assert (-not (_TextMatches 'Sanitat' 'zzz'))    '_TextMatches no conte -> fals'

Write-Host "`n--- _FindColIndex (cerca columna per text de capcalera) ---"
# Construim una fila de capcalera 1-based com la que retorna Excel (.Value2).
$headers = @('ID Activitat','Num. expedient','Rao social','Num. registre entrada','Data registre entrada')
$cols = $headers.Count
$data = [Array]::CreateInstance([object], [int[]]@(1,$cols), [int[]]@(1,1))
for ($c = 1; $c -le $cols; $c++) { $data.SetValue($headers[$c-1], 1, $c) }
AssertEq (_FindColIndex $data $cols @('expedient') $null)               2 '_FindColIndex troba "expedient"'
AssertEq (_FindColIndex $data $cols @('registre','entrada') @('data'))  4 '_FindColIndex "registre entrada" exclou "data"'
AssertEq (_FindColIndex $data $cols @('data','registre','entrada') $null) 5 '_FindColIndex "data registre entrada"'
AssertEq (_FindColIndex $data $cols @('inexistent') $null)              0 '_FindColIndex no trobat -> 0'

Write-Host "`n--- Les columnes de l'activitat, SEMPRE PEL NOM (Get-ColumnesActivitat) ---"
# L'exportacio del 02/12/2026 va afegir tres columnes a la 66 i tot va correr
# tres llocs: a la 94, on el programa llegia l'Activitat principal, hi va quedar
# 'Sector' i la capcalera deia "Activitat industrial". Aqui, les dues formes.
$fesCap = { param($posicions, $n)
    $h = @(for ($i = 0; $i -lt $n; $i++) { "Altra $i" })
    foreach ($k in $posicions.Keys) { $h[$posicions[$k] - 1] = $k }
    ,$h }
$capVella = & $fesCap ([ordered]@{ 'ID Activitat' = 1; ('Ra' + [char]0x00F3 + ' social') = 10; ('Ra' + [char]0x00F3 + ' soc. M' + [char]0x00F2 + 'bil') = 23; 'Emp. Tipus via' = 48; 'Emp. Carrer' = 49; ('Emp. N' + [char]0x00FA + 'mero') = 50; 'Emp. Lletra' = 52; 'Emp. Pis' = 55; 'Emp. Porta' = 56; 'Activitat principal' = 94 }) 134
$capNova  = & $fesCap ([ordered]@{ 'ID Activitat' = 1; ('Ra' + [char]0x00F3 + ' social') = 10; ('Ra' + [char]0x00F3 + ' soc. M' + [char]0x00F2 + 'bil') = 23; 'Emp. Tipus via' = 48; 'Emp. Carrer' = 49; ('Emp. N' + [char]0x00FA + 'mero') = 50; 'Emp. Lletra' = 52; 'Emp. Pis' = 55; 'Emp. Porta' = 56; 'Sector' = 94; 'Activitat principal' = 97 }) 137
$caV = Get-ColumnesActivitat $capVella
$caN = Get-ColumnesActivitat $capNova
AssertEq "$($caV.ID)|$($caV.TITULAR)|$($caV.TIPUS_VIA)|$($caV.CARRER)|$($caV.NUMERO)|$($caV.LLETRA)|$($caV.PIS)|$($caV.PORTA)|$($caV.ACTIVITAT)" '1|10|48|49|50|52|55|56|94' 'Get-ColumnesActivitat: l''Excel d''abans'
AssertEq $caN.ACTIVITAT 97 'Get-ColumnesActivitat: l''Excel del 02/12/2026, l''Activitat principal a la 97 (a la 94 hi ha Sector)'
AssertEq (Get-ColumnesContacte $capNova).MOBIL 23 'Get-ColumnesContacte: el mobil, pel nom'
AssertEq @(_ValidateActivitatsHeaders $caN).Count 0 'Sense avisos quan totes les columnes hi son'
$capSense = @($capNova | Where-Object { $_ -ne 'Activitat principal' })
$avSense = @(_ValidateActivitatsHeaders (Get-ColumnesActivitat $capSense))
AssertEq $avSense.Count 1 'Una columna que falta: un avis'
Assert ([string]$avSense[0]).Contains('Activitat principal') 'i l''avis diu quina columna'
AssertEq (Get-ColumnesContacte @('ID Activitat')).MOBIL 0 'Get-ColumnesContacte: sense la capcalera, 0 (ja no hi ha el 23 de respatller)'
$warnings = New-Object System.Collections.ArrayList
foreach ($w in (_ValidateActivitatsHeaders $caN)) { if ($null -ne $w) { [void]$warnings.Add($w) } }
$ok = $true; try { [void]$warnings.ToArray() } catch { $ok = $false }
Assert $ok '_ValidateActivitatsHeaders + ArrayList: .ToArray() no peta amb capcaleres correctes'

Write-Host "`n--- Get-FieldsFromSelection + Apply-Fields ([CAMP: ...]) ---"
$sec = [pscustomobject]@{
    Title = 'Sec'
    Items = @(
        [pscustomobject]@{ Kind='item'; Short='it1'; Selected=$true;
            BodyLines=@('Text amb [CAMP: Grup CAPCA] i [CAMP: Organ (ajuda)]');
            Children=@() }
    )
}
$fields = Get-FieldsFromSelection @($sec)
Assert ($fields.Contains('Grup CAPCA')) 'Get-FieldsFromSelection detecta "Grup CAPCA"'
Assert ($fields.Contains('Organ'))      'Get-FieldsFromSelection separa el hint entre parentesis'
AssertEq $fields['Organ'].Hint 'ajuda'  'Get-FieldsFromSelection captura el hint'
$fields['Grup CAPCA'].Value = 'ABC'
$fields['Organ'].Value = 'XYZ'
AssertEq (Apply-Fields 'a [CAMP: Grup CAPCA] b [CAMP: Organ (ajuda)] c' $fields) 'a ABC b XYZ c' 'Apply-Fields substitueix pels valors'

Write-Host "`n--- _SplitTextAndUrls (separar enllac del text de l'item) ---"
$r1 = _SplitTextAndUrls 'Instal·lacio de baixa tensio https://canalempresa.gencat.cat/baixa/'
AssertEq $r1.Text 'Instal·lacio de baixa tensio' '_SplitTextAndUrls separa el text'
AssertEq $r1.Urls.Count 1                         '_SplitTextAndUrls detecta 1 URL'
AssertEq $r1.Urls[0] 'https://canalempresa.gencat.cat/baixa/' '_SplitTextAndUrls captura l URL'
$r2 = _SplitTextAndUrls 'Text sense cap enllac'
AssertEq $r2.Text 'Text sense cap enllac'          '_SplitTextAndUrls sense URL -> tot text'
AssertEq $r2.Urls.Count 0                          '_SplitTextAndUrls sense URL -> 0 urls'
$r3 = _SplitTextAndUrls 'https://nomes.url/aqui'
AssertEq $r3.Text ''                               '_SplitTextAndUrls nomes URL -> text buit'
AssertEq $r3.Urls.Count 1                          '_SplitTextAndUrls nomes URL -> 1 url'
$r4 = _SplitTextAndUrls 'Veure http://a.cat/x i http://b.cat/y'
AssertEq $r4.Text 'Veure'                          '_SplitTextAndUrls text abans de diversos URLs'
AssertEq $r4.Urls.Count 2                          '_SplitTextAndUrls detecta 2 URLs'

Write-Host "`n--- Regressio: text de l'item i URL en paragrafs separats (build emit) ---"
# Dobles de les funcions Format (de Word) per capturar que reben, sense COM.
. (Join-Path $TestsDir 'FormatDoubles.ps1')
$sel = [pscustomobject]@{}
$cfg = $Script:ReportFormatConfig
# Item amb el text i l'URL en linies SEPARADES (estructura real del REQ1).
$secs = @(
  [pscustomobject]@{ Title='Instal·lacions'; Items=@(
     [pscustomobject]@{ Kind='item'; Short='bt'; Selected=$true; Children=@();
        BodyLines=@('Instal·lació de baixa tensió','https://exemple.cat/baixa') }
  )}
)
$fbuild = Get-FieldsFromSelection $secs
$threw = $false
try { _WriteCatalegBody $sel $cfg $secs $fbuild '' } catch { $threw = $true; Write-Host "    EXCEPCIO: $($_.Exception.Message)" -ForegroundColor Red }
Assert (-not $threw) '_WriteCatalegBody no llanca excepcio (Substring) amb text+URL separats'
$itemCall = $global:emitCalls | Where-Object { $_ -like 'ITEM|*' } | Select-Object -First 1
$urlCall  = $global:emitCalls | Where-Object { $_ -like 'URL|*' }  | Select-Object -First 1
AssertEq $itemCall 'ITEM|1.|Instal·lació de baixa tensió' "Format-Item rep nomes el text de l'item (sense URL)"
AssertEq $urlCall  'URL|https://exemple.cat/baixa'        "Format-Url rep l'URL en paragraf propi"

Write-Host "`n--- [OPCIO: ...] desplegables ---"
$op = _ParseOpcio "Destinatari | a l'ajuntament (Annex II) | a l'ACA"
AssertEq $op.Name 'Destinatari'                       '_ParseOpcio extreu el nom'
AssertEq $op.Options.Count 2                          '_ParseOpcio extreu 2 opcions'
AssertEq $op.Options[0] "a l'ajuntament (Annex II)"   '_ParseOpcio opcio 1 (amb parentesis)'
AssertEq $op.Options[1] "a l'ACA"                      '_ParseOpcio opcio 2'

$secO = [pscustomobject]@{
    Title = 'Sec'
    Items = @(
        [pscustomobject]@{ Kind='item'; Short='it'; Selected=$true; Children=@();
            BodyLines=@('Presentar projecte [OPCIO: Destinatari | ajuntament | ACA] amb el contingut.') }
    )
}
$fo = Get-FieldsFromSelection @($secO)
Assert ($fo.Contains('Destinatari'))                 'Get-FieldsFromSelection detecta el desplegable'
AssertEq $fo['Destinatari'].Type 'choice'            'El camp es de tipus choice'
AssertEq $fo['Destinatari'].Options.Count 2          'El desplegable te 2 opcions'
AssertEq $fo['Destinatari'].Value 'ajuntament'       'Per defecte tria la primera opcio'
$fo['Destinatari'].Value = 'ACA'
AssertEq (Apply-Fields 'Presentar projecte [OPCIO: Destinatari | ajuntament | ACA] amb el contingut.' $fo) 'Presentar projecte ACA amb el contingut.' 'Apply-Fields substitueix el desplegable per l opcio triada'

Write-Host "`n--- _SplitTextAndUrls amb marcador [[URL]] (estil Cita) ---"
$cita1 = _SplitTextAndUrls '[[URL]] https://example.com/path'
AssertEq $cita1.Text ''                                '[[URL]] tota la linia es URL: Text buit'
AssertEq $cita1.Urls.Count 1                           '[[URL]] genera 1 url'
AssertEq $cita1.Urls[0] 'https://example.com/path'     '[[URL]] captura l URL'
# Sense http (per quan l'usuari posi un text amb estil Cita): tambe ha de funcionar
$cita2 = _SplitTextAndUrls '[[URL]] www.exemple.cat'
AssertEq $cita2.Urls.Count 1                           '[[URL]] tambe accepta www sense http'
AssertEq $cita2.Urls[0] 'www.exemple.cat'              '[[URL]] captura www correctament'
# Cas retrocompatible: sense marcador, http al mig (continua funcionant)
$noflag = _SplitTextAndUrls 'Veure https://x.cat/y al web'
AssertEq $noflag.Text 'Veure al web'                   'Sense [[URL]]: el text de darrere de l''enllac no es perd'
AssertEq $noflag.Urls.Count 1                          'Sense [[URL]]: 1 url detectada per contingut'

Write-Host "`n--- Fills sense numeracio (build emit) ---"
. (Join-Path $TestsDir 'FormatDoubles.ps1')   # reinicia $global:emitCalls

$sec3 = [pscustomobject]@{ Title='X'; Items=@(
  [pscustomobject]@{ Kind='item'; Short='pare'; Selected=$true;
    BodyLines=@('Text pare.');
    Children=@(
      [pscustomobject]@{ Kind='child'; Short='f1'; BodyLines=@('Fill A.'); Children=@() }
      [pscustomobject]@{ Kind='child'; Short='f2'; BodyLines=@('Fill B.'); Children=@() }
    )
  }
)}
$f3 = Get-FieldsFromSelection @($sec3)
$global:emitCalls.Clear()
_WriteCatalegBody ([pscustomobject]@{}) $Script:ReportFormatConfig @($sec3) $f3 ''
$itemCalls = @($global:emitCalls | Where-Object { $_ -like 'ITEM|*' })
$bulletChildCalls = @($global:emitCalls | Where-Object { $_ -like 'BULLET/CH*' })
AssertEq $itemCalls.Count 1                "Nomes 1 ITEM (el pare); cap ITEM per als fills"
AssertEq $bulletChildCalls.Count 2         "Els 2 fills surten com a BULLET (punt de llista) amb sagnia de fill"
AssertEq $bulletChildCalls[0] 'BULLET/CH/1r|Fill A.' "Primer fill: punt de llista, marcat -First (se separa de l'item)"
AssertEq $bulletChildCalls[1] 'BULLET/CH|Fill B.'    "Segon fill: punt de llista, separacio normal entre punts"
# Cap fill ha de tenir patro de numeracio "X.Y."
$childHasNum = @($global:emitCalls | Where-Object { $_ -match 'ITEM\|\d+\.\d+\.' }).Count
AssertEq $childHasNum 0                    "Cap fill amb numeracio jerarquica (X.Y.)"

Write-Host "`n--- Sangries de la vinyeta d'un fill (twips del Word) ---"
# Els valors del cataleg es guarden en cm, pero el que es veu al .docx son
# twips. Aquests son els que ha de produir el Word (mateixos que el document de
# referencia corregit a ma: w:ind left="567" hanging="283").
$cfgB = $Script:ReportFormatConfig
AssertEq (_CmToTwips $cfgB.BulletChildIndentCm) 567 'Fill: sangria esquerra 1 cm = 567 twips'
AssertEq (_CmToTwips $cfgB.BulletChildHangCm)   283 'Fill: sangria francesa 0,5 cm = 283 twips'
AssertEq (_CmToTwips $cfgB.ChildIndentCm)       567 'Fill: la vinyeta s alinea amb les sub-linies i els enllacos del fill'
AssertEq (_PtToTwips $cfgB.PrimerSubpuntSpaceBeforePt)    240 'Fill: separacio amb l item = 12 pt = 240 twips'
AssertEq (_PtToTwips $cfgB.BulletSpaceBeforePt) 120 'Fill: separacio entre punts = 6 pt = 120 twips'

Write-Host "`n--- OPCIO se substitueix dins emit (regressio) ---"
$global:emitCalls.Clear()
$secO = [pscustomobject]@{ Title='Y'; Items=@(
  [pscustomobject]@{ Kind='item'; Short='it'; Selected=$true; Children=@();
    BodyLines=@('Presentar a [OPCIO: Lloc | ajuntament | ACA] amb el contingut.')
  }
)}
$fO = Get-FieldsFromSelection @($secO)
$fO['Lloc'].Value = 'ACA'
_WriteCatalegBody ([pscustomobject]@{}) $Script:ReportFormatConfig @($secO) $fO ''
$itemCalls = @($global:emitCalls | Where-Object { $_ -like 'ITEM|*' })
$itemTxt = [string]$itemCalls[0]
Assert ($itemTxt -notmatch '\[OPCIO:')        "L'OPCIO NO ha de quedar literal al text de l'item"
Assert ($itemTxt.Contains('ACA'))             "El valor triat (ACA) apareix al text de l'item"
Assert ($itemTxt.Contains('Presentar a ACA')) "L'OPCIO substituit forma una frase coherent"

# UN [OPCIO:] QUE OCUPA DOS PARAGRAFS DEL CATALEG (cas real del GIA 1463).
#
# Cada paragraf es una BodyLine. Si algu prem Enter dins del marcador -l'editor
# ho permet-, cap de les dues linies en te un de SENCER: resolent linia a linia
# no hi havia res a substituir i el [OPCIO: ...] anava al Word TAL QUAL. La
# deteccio, en canvi, si que funcionava (Get-FieldsFromSelection ajunta les
# linies), o sigui que el desplegable sortia a la pantalla i tot semblava be.
#
# I una opcio BUIDA es una opcio: "Afegito? | | text" vol dir "res o el text".
$Global:_lnPartit = @(
    ('L' + [char]0x2019 + 'activitat esta classificada segons ' + [char]0x2019 + "l'Annex III, epigraf 12.3."),
    '[OPCIO: Afegito? | | Article 7.2 de la LLEI 20/2009:',
    '2. Si una mateixa persona sol.licita diverses activitats...]'
)
$fP = [ordered]@{}
_AddFieldsFromText $fP ($Global:_lnPartit -join [char]10)
AssertEq (@($fP['Afegito?'].Options).Count) 2 '_ParseOpcio: l''opcio BUIDA compta com a opcio'
AssertEq ([string]@($fP['Afegito?'].Options)[0]) '' '_ParseOpcio: i es la primera'
AssertEq ([string]$fP['Afegito?'].Value) '' '_ParseOpcio: per defecte, cap afegito'
AssertEq (_OpcioEtiqueta '') '(res)' '_OpcioEtiqueta: l''opcio buida es veu com a (res)'
AssertEq (_OpcioEtiqueta ("a`nb")) 'a b' '_OpcioEtiqueta: els salts es col-lapsen per cabre a la fila'
AssertEq (_OpcioEtiqueta 'Normal') 'Normal' '_OpcioEtiqueta: la resta, igual'

# Amb el defecte (res): nomes queda la linia de la classificacio.
$resRes = @(Apply-FieldsToLines $Global:_lnPartit $fP | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
AssertEq $resRes.Count 1 'Apply-FieldsToLines: amb (res) nomes queda la classificacio'
Assert ($resRes[0] -notmatch '\[OPCIO:') 'Apply-FieldsToLines: cap marcador literal'

# Triant l'afegito: el salt de linia de DINS del valor torna a ser un paragraf.
$fP['Afegito?'].Value = [string]@($fP['Afegito?'].Options)[1]
$resAfe = @(Apply-FieldsToLines $Global:_lnPartit $fP | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
AssertEq $resAfe.Count 3 'Apply-FieldsToLines: l''afegito surt en DOS paragrafs, no un'
Assert ($resAfe[1].StartsWith('Article 7.2')) 'Apply-FieldsToLines: el primer paragraf de l''afegito'
Assert ($resAfe[2].StartsWith('2. Si una mateixa')) 'Apply-FieldsToLines: i el segon, a part'
Assert (-not (@($resAfe) | Where-Object { $_ -match '\[OPCIO:' })) 'Apply-FieldsToLines: cap marcador literal'

# Una linia normal no s'ha de tocar gens.
AssertEq ((Apply-FieldsToLines @('Text sense cap marcador.') $fP) -join '|') 'Text sense cap marcador.' 'Apply-FieldsToLines: sense marcadors, identica'
AssertEq (@(Apply-FieldsToLines @() $fP).Count) 1 'Apply-FieldsToLines: llista buida -> una linia buida (els cridadors la salten)'

# I EL MATEIX, PASSANT PEL GENERADOR (dobles de Format-*).
$global:emitCalls.Clear()
$secP = [pscustomobject]@{ Title='CLASSIFICACIO'; Items=@(
  [pscustomobject]@{ Kind='item'; Short='cl'; Selected=$true; Children=@(); BodyLines=$Global:_lnPartit }
)}
$fG = Get-FieldsFromSelection @($secP)
_WriteCatalegBody ([pscustomobject]@{}) $Script:ReportFormatConfig @($secP) $fG ''
$emP = @($global:emitCalls)
Assert (-not (@($emP) | Where-Object { $_ -match '\[OPCIO:|\[CAMP:' })) 'Generacio: cap marcador literal amb (res)'
AssertEq (@($emP | Where-Object { $_ -like 'BODY|*' }).Count) 0 'Generacio: amb (res) no s''escriu cap paragraf d''afegito'

$global:emitCalls.Clear()
$fG['Afegito?'].Value = [string]@($fG['Afegito?'].Options)[1]
_WriteCatalegBody ([pscustomobject]@{}) $Script:ReportFormatConfig @($secP) $fG ''
$emP2 = @($global:emitCalls)
Assert (-not (@($emP2) | Where-Object { $_ -match '\[OPCIO:|\[CAMP:' })) 'Generacio: cap marcador literal amb l''afegito'
AssertEq (@($emP2 | Where-Object { $_ -like 'BODY|*' }).Count) 2 'Generacio: l''afegito son DOS paragrafs de cos'

Write-Host "`n--- Llistes d'opcions: [OPCIO: nom | | @L20] (epigrafs.json) ---"
$loFalsa = @{ X = @('1.1 (a)', '1.2 (b)') }
AssertEq (_ExpandLlistesText 'Segons [OPCIO: Ep | | @X] de la llei' $loFalsa) 'Segons [OPCIO: Ep | | 1.1 (a) | 1.2 (b)] de la llei' '_ExpandLlistesText: les opcions de la llista, amb la buida al davant'
AssertEq (_ExpandLlistesText 'a@X.cat i [OPCIO: c | a@X | b]' $loFalsa) 'a@X.cat i [OPCIO: c | a@X | b]' '_ExpandLlistesText: una arrova qualsevol no es una llista'
$loErr = ''
try { [void](_ExpandLlistesText '[OPCIO: Ep | @NOHIES]' $loFalsa) } catch { $loErr = [string]$_.Exception.Message }
Assert ($loErr -match '@NOHIES') '_ExpandLlistesText: una llista que no hi es ho diu, no surt a l''informe'

$loLlistes = Read-LlistesOpcions (Join-Path $ScriptRoot 'epigrafs.json')
foreach ($loNom in 'L20', 'L18', 'D112') {
    $loOps = @($loLlistes[$loNom])
    Assert ($loOps.Count -gt 20) "epigrafs.json: la llista $loNom hi es ($($loOps.Count))"
    AssertEq (@($loOps | Select-Object -Unique).Count) $loOps.Count "epigrafs.json: $loNom, cap opcio repetida"
    # Un '|' o un ']' partiria el marcador; '**' i '//' son format.
    AssertEq (@($loOps | Where-Object { $_ -match '[|\[\]]|\*\*|//' -or [string]::IsNullOrWhiteSpace($_) }).Count) 0 "epigrafs.json: $loNom, cap caracter que trenqui el marcador"
}
# De punta a punta: el REQ1 de debo, triant un epigraf.
$loPath = Join-Path $EstructuralsDir 'REQ1.json'
$loSec = @((Get-ParsedCataleg -path $loPath).Sections | Where-Object { $_.Title -like 'Classificaci*' })[0]
foreach ($loCas in @(@('L20/2009', 'L20', '12.25 de l'), @('L18/2020', 'L18', '561 ('), @('D112/2010', 'D112', 'III.2.a.3 ('))) {
    $loIt = @($loSec.Items | Where-Object { ([string]$_.Short).EndsWith($loCas[0]) })[0]
    $loF = Get-FieldsFromSelection @([pscustomobject]@{ Items = @($loIt) })
    $loCamp = @($loF.Values | Where-Object { @($_.Options).Count -gt 20 })[0]
    AssertEq @($loCamp.Options).Count (@($loLlistes[$loCas[1]]).Count + 1) "REQ1, $($loCas[0]): tota la llista i l'opcio buida"
    AssertEq ([string]$loCamp.Value) '' "REQ1, $($loCas[0]): cap epigraf triat d'entrada"
    $loCamp.Value = [string]@($loCamp.Options | Where-Object { $_.StartsWith($loCas[2]) })[0]
    $loTxt = @(Apply-FieldsToLines $loIt.BodyLines $loF) -join ' '
    Assert ($loTxt.Contains($loCas[2]) -and $loTxt -notmatch '\[OPCIO|@') "REQ1, $($loCas[0]): l'epigraf triat surt a l'informe"
}
Assert ([string]((Read-CatalegJson $loPath).Sections | Where-Object { $_.Title -like 'Classificaci*' }).Items[0].BodyLines[0]).Contains('@L20') 'Read-CatalegJson (editor i vista): la referencia, sense expandir'
Assert (-not (Get-Content -LiteralPath (Join-Path (Split-Path -Parent $ScriptRoot) 'docs/dades/cataleg-REQ1.json') -Raw -Encoding UTF8).Contains('| @')) 'El cataleg del mobil porta les llistes expandides'

Write-Host "`n--- Subseccions buides NO s'emeten (regressio) ---"
# Cas real: secció "Instal·lacions" amb 3 ::SUB:: (Legalitzacions,
# Inspeccions inicials, Inspeccions periòdiques). L'usuari només
# selecciona 1 item sota "Inspeccions periòdiques". Han de sortir:
#   SECT "Instal·lacions"
#   SUB  "Inspeccions periòdiques"
#   ITEM "PCI..."
# NO han de sortir "Legalitzacions" ni "Inspeccions inicials".
$global:emitCalls = New-Object System.Collections.ArrayList
$secSub = [pscustomobject]@{ Title='Instal·lacions'; Items=@(
  [pscustomobject]@{ Kind='subsection'; Short='Legalitzacions';        BodyLines=@(); Children=@(); Selected=$false }
  [pscustomobject]@{ Kind='subsection'; Short='Inspeccions inicials';  BodyLines=@(); Children=@(); Selected=$false }
  [pscustomobject]@{ Kind='subsection'; Short='Inspeccions periòdiques'; BodyLines=@(); Children=@(); Selected=$false }
  [pscustomobject]@{ Kind='item'; Short='PCI'; Selected=$true; Children=@();
    BodyLines=@('PCI. Real Decreto 513/2017.')
  }
)}
_WriteCatalegBody ([pscustomobject]@{}) $Script:ReportFormatConfig @($secSub) ([ordered]@{}) ''
$subCalls = @($global:emitCalls | Where-Object { $_ -like 'SUB|*' })
AssertEq $subCalls.Count 1                              'Nomes 1 subseccio emesa (la de l item triat)'
AssertEq $subCalls[0]    'SUB|Inspeccions periòdiques' 'La subseccio emesa es la correcta'
Assert (-not ($subCalls -contains 'SUB|Legalitzacions'))       'Legalitzacions NO surt (no te items triats)'
Assert (-not ($subCalls -contains 'SUB|Inspeccions inicials')) 'Inspeccions inicials NO surt'

# Segon cas: 2 subseccions diferents, cada una amb un item triat.
# Han de sortir TOTES DUES (i en l'ordre correcte).
$global:emitCalls.Clear()
$secMix = [pscustomobject]@{ Title='Instal·lacions'; Items=@(
  [pscustomobject]@{ Kind='subsection'; Short='Legalitzacions';        BodyLines=@(); Children=@(); Selected=$false }
  [pscustomobject]@{ Kind='item'; Short='A'; Selected=$true; Children=@(); BodyLines=@('Text A.') }
  [pscustomobject]@{ Kind='subsection'; Short='Inspeccions periòdiques'; BodyLines=@(); Children=@(); Selected=$false }
  [pscustomobject]@{ Kind='item'; Short='B'; Selected=$true; Children=@(); BodyLines=@('Text B.') }
)}
_WriteCatalegBody ([pscustomobject]@{}) $Script:ReportFormatConfig @($secMix) ([ordered]@{}) ''
$subCalls2 = @($global:emitCalls | Where-Object { $_ -like 'SUB|*' })
AssertEq $subCalls2.Count 2                          'Les 2 subseccions amb items triats SI surten'
AssertEq $subCalls2[0] 'SUB|Legalitzacions'          'Primera subseccio en l ordre del doc'
AssertEq $subCalls2[1] 'SUB|Inspeccions periòdiques' 'Segona subseccio en l ordre del doc'

Write-Host "`n--- _GetUniqueOutputPath (sufixos _2, _3 quan ja existeix) ---"
$tmpDir = Join-Path ([System.IO.Path]::GetTempPath()) ("uniquetest_" + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tmpDir | Out-Null
try {
    $p1 = _GetUniqueOutputPath $tmpDir '2026-05-29_Req1_GIA 1379.docx'
    AssertEq ([System.IO.Path]::GetFileName($p1)) '2026-05-29_Req1_GIA 1379.docx' 'Primer informe: nom base sense sufix'
    # "Creem" el primer perque el seguent l'hagi d'evitar
    Set-Content -LiteralPath $p1 -Value 'x'
    $p2 = _GetUniqueOutputPath $tmpDir '2026-05-29_Req1_GIA 1379.docx'
    AssertEq ([System.IO.Path]::GetFileName($p2)) '2026-05-29_Req1_GIA 1379_2.docx' 'Segon informe del mateix dia: sufix _2'
    Set-Content -LiteralPath $p2 -Value 'x'
    $p3 = _GetUniqueOutputPath $tmpDir '2026-05-29_Req1_GIA 1379.docx'
    AssertEq ([System.IO.Path]::GetFileName($p3)) '2026-05-29_Req1_GIA 1379_3.docx' 'Tercer informe del mateix dia: sufix _3'
    # GIA diferent ha de quedar net (no afectat)
    $p4 = _GetUniqueOutputPath $tmpDir '2026-05-29_Req1_GIA 9999.docx'
    AssertEq ([System.IO.Path]::GetFileName($p4)) '2026-05-29_Req1_GIA 9999.docx' 'GIA diferent: sense sufix'
} finally {
    Remove-Item -LiteralPath $tmpDir -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host "`n--- _AdrecaAmbMunicipi (l'adreca de TOTES les capcaleres porta el municipi) ---"
$munG = ('Cornell' + [char]0x00E0 + ' de Llobregat')
AssertEq (_AdrecaAmbMunicipi 'C/ Major 5') ('C/ Major 5, ' + $munG) '_AdrecaAmbMunicipi: escrita a ma, sense municipi -> s''hi afegeix'
AssertEq (_AdrecaAmbMunicipi 'C MAJOR 5, ') ('C MAJOR 5, ' + $munG) '_AdrecaAmbMunicipi: sense doble coma si ja acabava en coma'
AssertEq (_AdrecaAmbMunicipi ('C MAJOR 5, CORNELL' + [char]0x00C0 + ' DE LLOBREGAT')) ('C MAJOR 5, CORNELL' + [char]0x00C0 + ' DE LLOBREGAT') '_AdrecaAmbMunicipi: la de l''Excel ja el porta (majuscules) -> igual'
AssertEq (_AdrecaAmbMunicipi 'Av. Pais 3, Cornella de Llobregat') 'Av. Pais 3, Cornella de Llobregat' '_AdrecaAmbMunicipi: sense accent tambe compta'
AssertEq (_AdrecaAmbMunicipi 'Carretera de Cornella 12') ('Carretera de Cornella 12, ' + $munG) '_AdrecaAmbMunicipi: un carrer que es diu "Cornella" no n''hi ha prou'
AssertEq (_AdrecaAmbMunicipi '  ') '' '_AdrecaAmbMunicipi: buida -> buida (no "Cornella" sol)'
Assert ((Get-Content -LiteralPath (Join-Path (Split-Path -Parent $TestsDir) 'MotorInforme.ps1') -Raw).Contains("'<<ADRECA>>'         = (_AdrecaAmbMunicipi")) 'Apply-HeaderReplacements passa l''adreca per _AdrecaAmbMunicipi'

Write-Host "`n--- _BuildOrigenText (linia Objecte: segons origen triat al Pas 2) ---"
$uG = [char]0x00FA; $oG = [char]0x00F3; $apG = [char]0x2019
AssertEq (_BuildOrigenText @{ ORIGEN_TIPUS='doc'; NUM_ANOTACIO='A-123'; DATA_ANOTACIO='10/06/2025' }) `
    ("Doc. aportada amb N${uG}m. d${apG}anotaci${oG} A-123 del 10/06/2025") '_BuildOrigenText doc -> Doc. aportada amb Num. anotacio'
AssertEq (_BuildOrigenText @{ ORIGEN_TIPUS='insp'; DATA_INSPECCIO='18/07/2026' }) `
    ("Visita inspecci${oG} 18/07/2026") '_BuildOrigenText insp -> Visita inspeccio DATA'
AssertEq (_BuildOrigenText @{ NUM_ANOTACIO='A-9'; DATA_ANOTACIO='01/01/2026' }) `
    ("Doc. aportada amb N${uG}m. d${apG}anotaci${oG} A-9 del 01/01/2026") '_BuildOrigenText sense tipus -> doc per defecte'
AssertEq (_BuildOrigenText @{ ORIGEN_TIPUS='insp'; DATA_INSPECCIO='' }) `
    ("Visita inspecci${oG} ") '_BuildOrigenText insp sense data -> nomes el prefix'
AssertEq (_BuildOrigenText @{ ORIGEN_TIPUS='cap' }) '' '_BuildOrigenText cap -> buit (sense Objecte)'
# El MOTIU de la visita (octubre 2026): darrere de la data, i el Pla porta
# l'any de la visita (2026 ara; 2027 l'any vinent).
$plaG = "Pla de verificaci${oG}"
AssertEq (_BuildOrigenText @{ ORIGEN_TIPUS='insp'; DATA_INSPECCIO='22/10/2026'; MOTIU_VISITA='queixa' }) `
    ("Visita inspecci${oG} 22/10/2026 - Queixa") '_BuildOrigenText insp + Queixa'
AssertEq (_BuildOrigenText @{ ORIGEN_TIPUS='insp'; DATA_INSPECCIO='22/10/2026'; MOTIU_VISITA='pla' }) `
    ("Visita inspecci${oG} 22/10/2026 - $plaG 2026") '_BuildOrigenText insp + Pla de verificacio (any de la visita)'
AssertEq (_BuildOrigenText @{ ORIGEN_TIPUS='insp'; DATA_INSPECCIO='12/01/2027'; MOTIU_VISITA='queixa+pla' }) `
    ("Visita inspecci${oG} 12/01/2027 - Queixa + $plaG 2027") '_BuildOrigenText insp + totes dues (l''any canvia amb la visita)'
AssertEq (_BuildOrigenText @{ ORIGEN_TIPUS='doc'; NUM_ANOTACIO='A-1'; DATA_ANOTACIO='01/01/2026'; MOTIU_VISITA='queixa' }) `
    ("Doc. aportada amb N${uG}m. d${apG}anotaci${oG} A-1 del 01/01/2026") '_BuildOrigenText doc: el motiu no hi surt'
AssertEq (_MotiuVisitaText 'pla' '' 2031) "$plaG 2031" '_MotiuVisitaText: sense data, l''any per defecte'
AssertEq (_MotiuVisitaText '' '22/10/2026') '' '_MotiuVisitaText: sense motiu, buit'
AssertEq ((@('Queixa', "$plaG 2026", "queixa + $plaG 2026", 'QUEIXA+PLA', 'plaça', '') | ForEach-Object { _MotiuVisitaNet $_ }) -join ',') 'queixa,pla,queixa+pla,queixa+pla,,' '_MotiuVisitaNet: tolera majuscules i accents; "plaça" no es el pla'
AssertEq ((@(@($true,$false), @($false,$true), @($true,$true), @($false,$false)) | ForEach-Object { _MotiuVisitaDeCaselles $_[0] $_[1] }) -join ',') 'queixa,pla,queixa+pla,' '_MotiuVisitaDeCaselles: les dues caselles del Pas 2'

Write-Host "`n--- Camps detectats a conclusions (Add-FieldsFromConclusions) ---"
$fc = [ordered]@{}
$selectedConcl = @(
    [pscustomobject]@{ Title='C1'; Body='Termini [OPCIO: Mesos | un | dos] segons cas.' }
)
$alwaysConcl = @('Ho poso al seu coneixement. [CAMP: lloc]')
Add-FieldsFromConclusions $fc $selectedConcl $alwaysConcl
AssertEq $fc.Count 2                       'Detectats 2 camps a les conclusions (OPCIO + CAMP)'
Assert ($fc.Contains('Mesos'))             "Detectat l'OPCIO 'Mesos'"
AssertEq $fc['Mesos'].Type 'choice'        "'Mesos' es desplegable"
AssertEq $fc['Mesos'].Options.Count 2      "'Mesos' te 2 opcions"
Assert ($fc.Contains('lloc'))              "Detectat el CAMP 'lloc'"
AssertEq $fc['lloc'].Type 'text'           "'lloc' es camp de text"

# Tambe ha de fer servir el cos ($c.Body) i no el titol
$fc2 = [ordered]@{}
Add-FieldsFromConclusions $fc2 @([pscustomobject]@{ Title='[CAMP: NoVull]'; Body='Cap camp aqui.' }) @()
AssertEq $fc2.Count 0                      "Add-FieldsFromConclusions IGNORA el Title (nomes mira Body)"

Write-Host "`n--- Type-RichText (negreta **text** i cursiva //text//) ---"
# Mock minim de $sel: apunta cada tros escrit i els RANGS on es posa negreta o
# cursiva. $global:typed diu el format FINAL de cada tros ("B-", "-I", "--"),
# que es el que importa -no com s'hi arriba-. Abans el mock mirava l'estat del
# CURSOR en escriure; des que el format va al rang (Format.ps1, _EscriuRang)
# aquella manera de mirar-ho ja no diu res.
$global:typed = New-Object System.Collections.ArrayList
$global:rtTrossos = New-Object System.Collections.ArrayList
$global:rtRangs = New-Object System.Collections.ArrayList
$global:rtPos = 0
$selMock = New-Object PSObject -Property @{ Font = New-Object PSObject -Property @{ Bold = 0; Italic = 0 } }
Add-Member -InputObject $selMock -MemberType ScriptMethod -Name TypeText -Value {
    param($t)
    [void]$global:rtTrossos.Add(@{ A = $global:rtPos; B = $global:rtPos + $t.Length; T = $t })
    $global:rtPos += $t.Length
}
Add-Member -InputObject $selMock -MemberType ScriptProperty -Name Range -Value { [pscustomobject]@{ Start = $global:rtPos; End = $global:rtPos } }
$docMock = New-Object PSObject
Add-Member -InputObject $docMock -MemberType ScriptMethod -Name Range -Value {
    param($a, $b)
    $r = [pscustomobject]@{ A = $a; B = $b; Font = [pscustomobject]@{ Bold = $false; Italic = $false } }
    [void]$global:rtRangs.Add($r)
    return $r
}
Add-Member -InputObject $selMock -MemberType NoteProperty -Name Document -Value $docMock
function _RtResultat {
    foreach ($t in $global:rtTrossos) {
        $b = '-'; $i = '-'
        foreach ($r in $global:rtRangs) {
            if ($r.A -le $t.A -and $r.B -ge $t.B) {
                if ([bool]$r.Font.Bold) { $b = 'B' }
                if ([bool]$r.Font.Italic) { $i = 'I' }
            }
        }
        [void]$global:typed.Add(("{0}{1}:{2}" -f $b, $i, $t.T))
    }
}
function _RtBuida { $global:typed.Clear(); $global:rtTrossos.Clear(); $global:rtRangs.Clear(); $global:rtPos = 0 }

# Cas 1: tot text normal
_RtBuida
Type-RichText $selMock 'text normal'
_RtResultat
AssertEq ($global:typed -join '|') '--:text normal' 'Type-RichText: text normal'

# Cas 2: negreta entremig
_RtBuida
Type-RichText $selMock 'abans **negreta** despres'
_RtResultat
AssertEq ($global:typed -join '|') '--:abans |B-:negreta|--: despres' 'Type-RichText: negreta entremig'

# Cas 3: cursiva al final
_RtBuida
Type-RichText $selMock 'abans //cursiva//'
_RtResultat
AssertEq ($global:typed -join '|') '--:abans |-I:cursiva' 'Type-RichText: cursiva al final'

# Cas 4: barreja
_RtBuida
Type-RichText $selMock '**neg** mig //cur//'
_RtResultat
AssertEq ($global:typed -join '|') 'B-:neg|--: mig |-I:cur' 'Type-RichText: barreja de negreta i cursiva'

# Cas 5: cap marcador, text buit
_RtBuida
Type-RichText $selMock ''
_RtResultat
AssertEq $global:typed.Count 0 'Type-RichText: text buit no fa res'

Write-Host "`n--- Find-LatestActivitatsExcel (primary -> fallback local) ---"
$tmpRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("xlsdb_" + [Guid]::NewGuid().ToString('N'))
$tmpPrimary  = Join-Path $tmpRoot 'primary'
$tmpFallback = Join-Path $tmpRoot 'fallback'
New-Item -ItemType Directory -Path $tmpPrimary, $tmpFallback | Out-Null
try {
    # Sobreescrivim les variables que llegeix Find-LatestActivitatsExcel
    $savedAD = $ActivitatsDir
    $savedLD = $LocalActivitatsDir
    Set-Variable -Name ActivitatsDir      -Value $tmpPrimary  -Scope Script
    Set-Variable -Name LocalActivitatsDir -Value $tmpFallback -Scope Script

    # Cas A: cap fitxer enlloc
    Assert ($null -eq (Find-LatestActivitatsExcel)) 'A: cap fitxer enlloc -> null'

    # Cas B: nomes al fallback -> Source=fallback
    Set-Content -LiteralPath (Join-Path $tmpFallback '2023-01-15 ACTIVITATS.xlsx') -Value 'x'
    $rB = Find-LatestActivitatsExcel
    Assert ($null -ne $rB)               'B: trobat (fallback)'
    AssertEq $rB.Source 'fallback'       'B: Source = fallback'
    AssertEq $rB.File.Name '2023-01-15 ACTIVITATS.xlsx' 'B: fitxer correcte'

    # Cas C: hi ha al primary (encara que el fallback tambe en tingui) -> primary guanya
    Set-Content -LiteralPath (Join-Path $tmpPrimary '2024-03-20 ACTIVITATS.xls') -Value 'x'
    Set-Content -LiteralPath (Join-Path $tmpPrimary '2024-08-01 ACTIVITATS.xlsx') -Value 'x'
    $rC = Find-LatestActivitatsExcel
    AssertEq $rC.Source 'primary'                       'C: primary guanya sobre fallback'
    AssertEq $rC.File.Name '2024-08-01 ACTIVITATS.xlsx' 'C: agafa el mes recent del primary'

    # Cas C2 (desembre 2026): la local en te un de MES NOU (la baixada
    # automatica del GIA) -> guanya la local, i no es cap respatller.
    Set-Content -LiteralPath (Join-Path $tmpFallback 'ExportacioActivitats_20241001.xls') -Value 'x'
    $rC2 = Find-LatestActivitatsExcel
    AssertEq $rC2.File.Name 'ExportacioActivitats_20241001.xls' 'C2: la local mes nova guanya'
    AssertEq $rC2.Source 'local' 'C2: Source = local (no fallback: la xarxa tambe en te)'
    # A la mateixa data, mana la xarxa.
    Set-Content -LiteralPath (Join-Path $tmpPrimary 'ExportacioActivitats_20241001.xls') -Value 'x'
    AssertEq (Find-LatestActivitatsExcel).Source 'primary' 'C2: a la mateixa data, la xarxa'
    # ESTABLIMENTS pel mateix cami (el Planol, rutes\Ruta.ps1).
    Set-Content -LiteralPath (Join-Path $tmpFallback 'ExportacioEstabliments_20241002.xls') -Value 'x'
    $rE = Find-LatestBaseExcel @($tmpPrimary, $tmpFallback) 'ESTABLIMENTS'
    AssertEq $rE.File.Name 'ExportacioEstabliments_20241002.xls' 'C2: establiments, de la local'
    AssertEq $rE.Source 'fallback' 'C2: establiments: la xarxa no en te cap -> fallback'

    # Cas D: primary inaccessible -> cau al fallback
    Remove-Item -LiteralPath $tmpPrimary -Recurse -Force
    $rD = Find-LatestActivitatsExcel
    AssertEq $rD.Source 'fallback'  'D: primary no existeix -> fallback'

    Set-Variable -Name ActivitatsDir      -Value $savedAD -Scope Script
    Set-Variable -Name LocalActivitatsDir -Value $savedLD -Scope Script
} finally {
    Remove-Item -LiteralPath $tmpRoot -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host "`n--- Seguiment: _ClassifyParagraph ---"
$cReq = _ClassifyParagraph '1. Baixa tensio. Cal legalitzar.' ''
AssertEq $cReq.Kind 'requirement'      '_ClassifyParagraph requeriment literal -> requirement'
AssertEq $cReq.Number 1                '_ClassifyParagraph captura el numero del requeriment'
Assert (-not $cReq.ViaList)            '_ClassifyParagraph requeriment literal: ViaList=false'
$cAnn = _ClassifyParagraph "01/06/2026: No s'entrega." ''
AssertEq $cAnn.Kind 'annotation'       '_ClassifyParagraph anotacio datada -> annotation'
AssertEq $cAnn.Date '01/06/2026'       '_ClassifyParagraph normalitza la data'
$cAnn2 = _ClassifyParagraph '3/6/2026: ok' ''
AssertEq $cAnn2.Date '03/06/2026'      '_ClassifyParagraph normalitza data d/M -> dd/MM'
$cOther = _ClassifyParagraph 'Text qualsevol sense numero' ''
AssertEq $cOther.Kind 'other'          '_ClassifyParagraph text normal -> other'
$cList = _ClassifyParagraph 'Baixa tensio sense numero literal' '1.'
AssertEq $cList.Kind 'requirement'     '_ClassifyParagraph auto-numerat per ListString -> requirement'
AssertEq $cList.Number 1               '_ClassifyParagraph ListString aporta el numero'
Assert ($cList.ViaList)                '_ClassifyParagraph auto-numerat: ViaList=true'
# A1, A2...: els punts del REQUERIMENT ANTERIOR enganxats i renumerats a ma.
$cA1 = _ClassifyParagraph 'A1. Instal.lacio de baixa tensio' ''
AssertEq "$($cA1.Kind)|$($cA1.Number)" 'requirement|A1' '_ClassifyParagraph: A1. tambe es un requeriment'
AssertEq "$((_ClassifyParagraph 'a12. x' '').Number)" 'A12' '_ClassifyParagraph: a12. -> A12'
AssertEq (_ClassifyParagraph 'A. Text' '').Kind 'other' '_ClassifyParagraph: A. sol (sense numero) no ho es'
AssertEq (_ClassifyParagraph 'Avis 1. Text' '').Kind 'other' '_ClassifyParagraph: una paraula davant del numero no ho es'
AssertEq (_SeguimentParentTopic 'A2. Baixa Tensio. L activitat...') 'Baixa Tensio' '_SeguimentParentTopic: treu tambe l A2.'
$mA = _BuildSeguimentModel @(
    [pscustomobject]@{ Index = 1; Text = 'A1. Instal.lacio de baixa tensio'; ListString = ''; Bold = 0; IsBulletChild = $false },
    [pscustomobject]@{ Index = 2; Text = 'A2. Baixa Tensio. Inspeccio inicial.'; ListString = ''; Bold = 0; IsBulletChild = $false },
    [pscustomobject]@{ Index = 3; Text = 'REQUERIMENT ACTUAL'; ListString = ''; Bold = 0; IsBulletChild = $false },
    [pscustomobject]@{ Index = 4; Text = '1. Gas. Inspeccio inicial.'; ListString = ''; Bold = 0; IsBulletChild = $false })
AssertEq (@(@($mA.Requirements) | ForEach-Object { [string]$_.Number }) -join ',') 'A1,A2,1' 'Seguiment: llegeix A1, A2 i l 1 del requeriment actual'

Write-Host "`n--- Seguiment: _InferResolvedFromBold / _ShouldBeBold ---"
# _ShouldBeBold era una COPIA OMBRA: la regla "mentre no estigui resolt, en
# negreta" la feia el motor INLINE ('$commentBold = (-not $nowResolved)') i
# aquesta funcio nomes la tenien viva les seves proves. O sigui que canviar-la
# no canviava el document i la prova seguia verda. Ara el motor la crida.
Assert (_InferResolvedFromBold 0)          '_InferResolvedFromBold 0 (res negreta) -> resolt'
Assert (-not (_InferResolvedFromBold -1))  '_InferResolvedFromBold -1 (tot negreta) -> pendent'
Assert (-not (_InferResolvedFromBold 9999999)) '_InferResolvedFromBold 9999999 (mixt) -> pendent'
Assert (_ShouldBeBold $false)              '_ShouldBeBold: no resolt -> negreta'
Assert (-not (_ShouldBeBold $true))        '_ShouldBeBold: resolt -> sense negreta'

Write-Host "`n--- Seguiment: _ShortenText / _SeguimentParentTopic ---"
AssertEq (_ShortenText 'abc' 10) 'abc' '_ShortenText curt -> igual'
AssertEq (_ShortenText 'abcdefghij' 5) ('abcde' + [char]0x2026) '_ShortenText llarg -> talla amb ...'
AssertEq (_SeguimentParentTopic '1. Elements de coccio. Segons article 11.') 'Elements de coccio' '_SeguimentParentTopic treu el num i agafa la 1a frase'

Write-Host "`n--- Seguiment: _BuildSeguimentModel (fills / sub-punts) ---"
$recs = @(
    [pscustomobject]@{ Index=1; Text='1. Elements de coccio. Segons article.'; ListString=''; Bold=-1; IsBulletChild=$false }
    [pscustomobject]@{ Index=2; Text='Retirar la fregidora.';                   ListString=''; Bold=-1; IsBulletChild=$true }
    [pscustomobject]@{ Index=3; Text='Presentar certificat.';                   ListString=''; Bold=-1; IsBulletChild=$true }
    [pscustomobject]@{ Index=4; Text='2. Calor. Incompleix article.';           ListString=''; Bold=-1; IsBulletChild=$false }
)
$m = _BuildSeguimentModel $recs
$u = @($m.Requirements)
AssertEq $u.Count 3 '_BuildSeguimentModel: req amb 2 fills + req sense fills -> 3 unitats'
AssertEq ([bool]$u[0].IsChild) $true  '_BuildSeguimentModel: la 1a unitat es un fill'
AssertEq $u[0].ParaIndex 2            '_BuildSeguimentModel: el fill apunta al seu paragraf (2)'
AssertEq ([bool]($u[0].Label -like 'Req. 1 (*): Retirar*')) $true '_BuildSeguimentModel: etiqueta del fill amb num i tema del pare'
AssertEq ([bool]$u[2].IsChild) $false '_BuildSeguimentModel: el req sense fills NO es child'
AssertEq $u[2].ParaIndex 4            '_BuildSeguimentModel: req sense fills apunta al seu paragraf (4)'
AssertEq $m.LastReqParaIndex 4        '_BuildSeguimentModel: LastReqParaIndex = ultim paragraf de unitat'
# Les anotacions van al fill correcte i en determinen l'estat.
$recs2 = @(
    [pscustomobject]@{ Index=1; Text='1. Punt amb fills.';    ListString=''; Bold=-1; IsBulletChild=$false }
    [pscustomobject]@{ Index=2; Text='Fill A.';               ListString=''; Bold=-1; IsBulletChild=$true }
    [pscustomobject]@{ Index=3; Text="01/06/2026: S'aporta."; ListString=''; Bold=0;  IsBulletChild=$false }
    [pscustomobject]@{ Index=4; Text='Fill B.';               ListString=''; Bold=-1; IsBulletChild=$true }
)
$u2 = @((_BuildSeguimentModel $recs2).Requirements)
AssertEq $u2.Count 2                      '_BuildSeguimentModel: 1 req amb 2 fills -> 2 unitats'
AssertEq (@($u2[0].Annotations).Count) 1  '_BuildSeguimentModel: l''anotacio va al fill A'
AssertEq ([bool]$u2[0].WasResolved) $true '_BuildSeguimentModel: fill A amb anotacio no-negreta -> resolt'
AssertEq ([bool]$u2[1].WasResolved) $false '_BuildSeguimentModel: fill B sense anotacio -> pendent'

Write-Host "`n--- Seguiment: _FindConclusionStartIndex ---"
$pt = @(
    '1. Baixa tensio. Vist l anterior cal aportar.',  # frase DINS un requeriment (no ha de disparar)
    '01/06/2026: No s entrega.',
    "Vist l'anterior, cal requerir l'esmena.",          # inici real de conclusions (paragraf 3)
    'Ho poso al seu coneixement als efectes oportuns,',
    'Cornella de Llobregat,'
)
AssertEq (_FindConclusionStartIndex $pt 1 $SeguimentConclusionPhrases) 3 '_FindConclusionStartIndex ancora despres de l ultim requeriment'
$ptAcc = @('1. req', "CORNELLÀ DE LLOBREGAT,")
AssertEq (_FindConclusionStartIndex $ptAcc 1 @('Cornella de Llobregat,')) 2 '_FindConclusionStartIndex insensible a accents/majuscules'
$ptNone = @('1. req', 'res a veure aqui')
AssertEq (_FindConclusionStartIndex $ptNone 1 $SeguimentConclusionPhrases) -1 '_FindConclusionStartIndex sense frase -> -1'
# El titol CONCLUSIONS: s'agafa sol, sense preguntar (novembre 2026). El cas de
# la captura de l'usuari: un enllac i un "S'aporta" abans del titol.
# (Parentesis a les concatenacions: dins d'un @(...) la coma lliga mes que el +.)
$ptCap = @('1. Requeriment', 'https://interior.gencat.cat/web/.content/bombers', ('09/03/2026: S' + [char]0x2019 + 'aporta.'), 'CONCLUSIONS', ('Vist l' + [char]0x2019 + 'anterior...'), 'Ho poso al seu coneixement als efectes oportuns,')
AssertEq (_TitolConclusionsIndex $ptCap 1) 4 'Seguiment: el titol CONCLUSIONS es troba sol'
AssertEq (_TitolConclusionsIndex @('1. R', 'Conclusions:') 1) 2 'Seguiment: "Conclusions:" (majuscules i dos punts) tambe'
AssertEq (_TitolConclusionsIndex @('1. R', 'Vist les conclusions anteriors', 'Ho poso') 1) -1 'Seguiment: una frase que nomes conte la paraula no es el titol'
AssertEq (_TitolConclusionsIndex @('CONCLUSIONS', '1. R') 1) -1 'Seguiment: nomes despres de l''ultim requeriment'
AssertEq ([int](Confirm-ConclusionDeletion -paraTexts $ptCap -lastReqEndIndex 1 -detectedStart 5).StartIndex) 4 'Seguiment: amb el titol CONCLUSIONS no surt el selector (s''esborra des del titol)'
# L'avis del 59.1.d d'una MNS es MANTE en fer-ne el seguiment (novembre 2026).
# El cas de l'informe de l'usuari (MNS del GIA 341).
$f591 = @(_FrasesConclusioPermanents)
Assert (@($f591 | Where-Object { $_ -like '*59.1.d*' }).Count -eq 1) 'Seguiment: la frase permanent es el 59.1.d de la MNS (del cataleg de conclusions)'
$ptMns = @('INFORME', '1. Neteja. Segons l...', '', 'CONCLUSIONS', [string]$f591[0], ('Vist l' + [char]0x2019 + 'anterior, cal requerir l' + [char]0x2019 + 'esmena...'), '', 'Ho poso al seu coneixement als efectes oportuns,')
$mant = @(_ConclusionsQueEsMantenen $ptMns 4 $f591)
AssertEq $mant.Count 1 'Seguiment: del bloc esborrat es mante el 59.1.d (i res mes)'
Assert ([string]$mant[0]).Contains('59.1.d') 'Seguiment: ...amb el text de l''informe'
AssertEq (@(_ConclusionsQueEsMantenen $ptMns 6 $f591)).Count 0 'Seguiment: nomes del bloc que s''esborra'
AssertEq (@(_ConclusionsQueEsMantenen $ptMns -1 $f591)).Count 0 'Seguiment: sense esborrar res, no cal mantenir res'
AssertEq (@(_ConclusionsQueEsMantenen @('CONCLUSIONS', 'Vist l anterior') 1 $f591)).Count 0 'Seguiment: un informe que no es una MNS no en porta cap'
# Una MNS d'ABANS del programa d'ara (la del GIA 341 de juliol): no porta el
# 59.1.d, pero el seguiment l'ha de posar igualment.
$ptVella = @('Activitats i Ordenances C' + [char]0x00ED + 'viques', ('ASSUMPTE Informe - Modificaci' + [char]0x00F3 + ' NO Substancial'), 'ID GIA:341', 'INFORME',
             ('En relaci' + [char]0x00F3 + ' a la sol' + [char]0x00B7 + 'licitud de Modificaci' + [char]0x00F3 + ' NO Substancial presentada...'), 'Han habido pequenos cambios', '1. Neteja...', 'Ho poso al seu coneixement als efectes oportuns,')
AssertEq (_EsInformeMns $ptVella 6) $true 'Seguiment: una MNS es reconeix pel text d''abans del primer requeriment'
AssertEq (_EsInformeMns @('INFORME', 'S''han observat les seguents deficiencies:', ('1. Cal presentar una Modificaci' + [char]0x00F3 + ' NO Substancial')) 3) $false 'Seguiment: un requeriment que demana una MNS no es una MNS'
AssertEq (@(_ConclusionsQueEsMantenen $ptVella 8 $f591)).Count 0 'Seguiment: la MNS vella no porta el 59.1.d (el posa el cataleg)'
$segSrcMns = [System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent $TestsDir) 'Seguiment.ps1'))
Assert ($segSrcMns.Contains('if ($mantenir.Count -eq 0 -and (_EsInformeMns $paraTexts $primerReq)) { $mantenir = $frasesMns }')) 'Seguiment: si l''informe es una MNS i no porta el 59.1.d, es posa el del cataleg'
$segSrc = [System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent $TestsDir) 'Seguiment.ps1'))
Assert ($segSrc.Contains('-selectedConclusions $conclFinals') -and $segSrc.Contains('$conclFinals = @($mantenir) + @($st.Conclusions')) 'Seguiment: el 59.1.d va el primer, davant de les conclusions del seguiment'
# La llista de modificacions de la MNS, AMB PICS: el Seguiment llegeix com a
# requeriment qualsevol llista DECIMAL de nivell 0.
Assert (([System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent $TestsDir) 'ModTrans.ps1'))).Contains("@{ T = 'llista'; Text = ''; Pics = `$true }")) 'MNS: la llista de modificacions amb pics (no la llegeix el Seguiment)'

Write-Host "`n--- Seguiment: _ValidateRoundDate ---"
$vd1 = _ValidateRoundDate '01/06/2026'
Assert $vd1.Ok                              '_ValidateRoundDate data valida -> Ok'
AssertEq $vd1.Normalized '01/06/2026'       '_ValidateRoundDate conserva la data valida'
$vd2 = _ValidateRoundDate '3/6/2026'
AssertEq $vd2.Normalized '03/06/2026'       '_ValidateRoundDate normalitza d/M/yyyy'
$vd3 = _ValidateRoundDate '32/13/2026'
Assert (-not $vd3.Ok)                       '_ValidateRoundDate data impossible -> no Ok'
$vd4 = _ValidateRoundDate ''
Assert $vd4.Ok                              '_ValidateRoundDate buit -> Ok (avui)'
Assert ($vd4.Normalized -match '^\d{2}/\d{2}/\d{4}$') '_ValidateRoundDate buit -> forma dd/MM/yyyy'


Write-Host "`n--- Seguiment: _SeguimentOutputName ---"
$d = [datetime]'2026-06-05'
AssertEq (_SeguimentOutputName '2026-05-29_Req1_GIA 1379' $d) '2026-06-05_Req2_GIA 1379.docx' '_SeguimentOutputName Req1 -> Req2, data avui'
AssertEq (_SeguimentOutputName '2026-06-05_Req2_GIA 1379' $d) '2026-06-05_Req3_GIA 1379.docx' '_SeguimentOutputName Req2 -> Req3'
AssertEq (_SeguimentOutputName '2026-05-15_Req_SELECTIUM CORNELLA' $d) '2026-06-05_Req2_SELECTIUM CORNELLA.docx' '_SeguimentOutputName Req sense numero -> Req2 (requeriment antic)'
AssertEq (_SeguimentOutputName 'Informe antic fet a ma' $d) '2026-06-05_Seguiment_Informe antic fet a ma.docx' '_SeguimentOutputName sense Req ni GIA -> prefix Seguiment'
# Novembre 2026: data_[Tipus_]ReqN_GIA n. El cas de l'usuari.
AssertEq (_SeguimentOutputName '2026-07-01_D112_MNS_OK_JOSE_PEREZ_FERNANDEZ' ([datetime]'2026-11-23') 'MNS' '341') '2026-11-23_MNS_Req2_GIA 341.docx' '_SeguimentOutputName: una MNS antiga -> MNS_Req2_GIA 341'
AssertEq (_SeguimentOutputName '2026-07-01_MNS_Req1_GIA 341' ([datetime]'2026-11-23') 'MNS' '341') '2026-11-23_MNS_Req2_GIA 341.docx' '_SeguimentOutputName: MNS_Req1 -> MNS_Req2'
AssertEq (_SeguimentOutputName '2026-07-01_Llic_Req1_GIA 5' ([datetime]'2026-11-23') '' '5') '2026-11-23_Llic_Req2_GIA 5.docx' '_SeguimentOutputName: Llic_Req1 -> Llic_Req2'
AssertEq (_SeguimentOutputName '2026-07-01_D112_REQUERIMENT_X' ([datetime]'2026-11-23') '' '77') '2026-11-23_Req2_GIA 77.docx' '_SeguimentOutputName: un requeriment antic amb GIA -> Req2_GIA'
# El titular del final dels noms antics, substituit pel GIA (l'usuari, novembre 2026).
AssertEq (_SeguimentOutputName '2026-04-01_Req_SERVICIOS Y DISTRIBUCIONES TECNICAS' ([datetime]'2026-11-23') '' '1234') '2026-11-23_Req2_GIA 1234.docx' '_SeguimentOutputName: Req_TITULAR -> Req2_GIA n'
AssertEq (_SeguimentOutputName '2026-05-10_Req2_BAR EL RACO' ([datetime]'2026-11-23') '' '88') '2026-11-23_Req3_GIA 88.docx' '_SeguimentOutputName: Req2_TITULAR -> Req3_GIA n'
AssertEq (_SeguimentOutputName '2026-05-29_Req1_GIA 1379_2' ([datetime]'2026-11-23') '' '1379') '2026-11-23_Req2_GIA 1379.docx' '_SeguimentOutputName: el _2 d''unicitat de l''original no passa al seguiment'
AssertEq (_SeguimentOutputName '2026-04-01_Req_JOSE PEREZ' ([datetime]'2026-11-23') 'MNS' '341') '2026-11-23_MNS_Req2_GIA 341.docx' '_SeguimentOutputName: Req_TITULAR d''una MNS -> MNS_Req2_GIA n'
AssertEq (_FamiliaSeguiment $ptVella 6) 'MNS' '_FamiliaSeguiment: MNS'
AssertEq (_FamiliaSeguiment @('INFORME', ('En relaci' + [char]0x00F3 + ' a la sol' + [char]0x00B7 + 'licitud de transmissi' + [char]0x00F3 + ' de la titularitat...'), '1. Neteja') 3) 'Trans' '_FamiliaSeguiment: Transmissio'
AssertEq (_FamiliaSeguiment @('INFORME', 'S''han observat les seguents deficiencies:', '1. Neteja') 3) '' '_FamiliaSeguiment: un requeriment normal, sense prefix'
# LES MODIFICACIONS DE LA LLEI 18/2020 (desembre 2026): es reconeixen pels
# criteris de l'article 53 del Decret 131/2022, i NO porten el 59.1.d (que es de
# la Llei 20/2009): el seguiment no l'hi ha de posar.
$crit18 = ('i un cop avaluades seguint els criteris de l' + [char]0x2019 + 'article 53 del DECRET 131/2022, de 5 de juliol, del Reglament...:')
$ptMns18 = @('INFORME', ('En relaci' + [char]0x00F3 + ' a la sol' + [char]0x00B7 + 'licitud de Modificaci' + [char]0x00F3 + ' NO Substancial presentada...'), 'Canvis', $crit18, '1. Neteja')
$ptMs18 = @('INFORME', ('En relaci' + [char]0x00F3 + ' a la sol' + [char]0x00B7 + 'licitud de Modificaci' + [char]0x00F3 + ' Substancial presentada...'), 'Canvis', $crit18, '1. Neteja')
AssertEq "$(_ModalitatModificacio $ptVella 6)|$(_ModalitatModificacio $ptMns18 5)|$(_ModalitatModificacio $ptMs18 5)" 'MNS|MNS18|MS18' '_ModalitatModificacio: MNS L20/2009, MNS L18/2020 i MS L18/2020'
AssertEq (_EsInformeMns $ptMns18 5) $false 'Seguiment: la MNS de la Llei 18/2020 no es "una MNS" per al 59.1.d'
AssertEq (_EsInformeMns $ptMs18 5) $false 'Seguiment: ...ni la substancial'
AssertEq "$(_FamiliaSeguiment $ptMns18 5)|$(_FamiliaSeguiment $ptMs18 5)" 'MNS18|MS18' '_FamiliaSeguiment: el prefix de cada modificacio de la Llei 18/2020 (el de _MnsNomFitxer)'
AssertEq (_ModalitatModificacio @('INFORME', 'S''han observat les seguents deficiencies:', ('1. Cal presentar una sol' + [char]0x00B7 + 'licitud de Modificaci' + [char]0x00F3 + ' Substancial'), $crit18) 3) '' '_ModalitatModificacio: un requeriment que en parla, no ho es'
AssertEq (_SeguimentOutputName 'a/b:c' $d) '2026-06-05_Seguiment_a_b_c.docx' '_SeguimentOutputName saneja caracters il-legals'

Write-Host "`n--- Seguiment: _BuildSeguimentModel ---"
$recs = @(
    [pscustomobject]@{ Index=1; Text='Capcalera intro';                 ListString=''; Bold=0 }
    [pscustomobject]@{ Index=2; Text='1. Baixa tensio. Cal legalitzar.'; ListString=''; Bold=9999999 }
    [pscustomobject]@{ Index=3; Text='01/06/2026: No s entrega.';        ListString=''; Bold=-1 }
    [pscustomobject]@{ Index=4; Text='03/06/2026: Falten dades.';        ListString=''; Bold=-1 }
    [pscustomobject]@{ Index=5; Text='2. Alta tensio. Cal projecte.';    ListString=''; Bold=0 }
    [pscustomobject]@{ Index=6; Text='05/06/2026: S aporta.';            ListString=''; Bold=0 }
    [pscustomobject]@{ Index=7; Text="Vist l'anterior, cal requerir.";   ListString=''; Bold=0 }
)
$model = _BuildSeguimentModel $recs
AssertEq $model.Requirements.Count 2          '_BuildSeguimentModel detecta 2 requeriments'
AssertEq $model.LastReqParaIndex 5            '_BuildSeguimentModel ultim requeriment a l index 5'
AssertEq $model.Requirements[0].ParaIndex 2   '_BuildSeguimentModel req1 a l index 2'
AssertEq $model.Requirements[0].Annotations.Count 2 '_BuildSeguimentModel req1 amb 2 anotacions'
AssertEq $model.Requirements[0].Annotations[1].ParaIndex 4 '_BuildSeguimentModel anotacio 2 del req1 a l index 4'
Assert (-not $model.Requirements[0].WasResolved) '_BuildSeguimentModel req1 (bold mixt, amb anotacions) -> pendent'
Assert ($model.Requirements[1].WasResolved)      '_BuildSeguimentModel req2 (bold 0, amb anotacio) -> resolt'
$startC = _FindConclusionStartIndex (@($recs | ForEach-Object { $_.Text })) $model.LastReqParaIndex $SeguimentConclusionPhrases
AssertEq $startC 7                            '_BuildSeguimentModel + deteccio: conclusions a l index 7'

# Requeriment FRESC (sense anotacions) -> pendent encara que bold=0
$recsFresh = @(
    [pscustomobject]@{ Index=1; Text='1. Cal aportar X.'; ListString=''; Bold=0 }
)
$mFresh = _BuildSeguimentModel $recsFresh
Assert (-not $mFresh.Requirements[0].WasResolved) '_BuildSeguimentModel requeriment fresc (sense anotacions) -> pendent'

Write-Host "`n--- Seguiment XML: helpers de lectura (text, negreta, body) ---"
$W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
function New-XmlInfoFromString($xmlText, $numFmt=@{}, $styleNum=@{}) {
    $xml = New-Object System.Xml.XmlDocument
    $xml.PreserveWhitespace = $true
    $xml.LoadXml($xmlText)
    $ns = _NewWordNsMgr $xml
    return [pscustomobject]@{ Path=''; Xml=$xml; Ns=$ns; Body=$xml.SelectSingleNode('//w:body',$ns); NumFmt=$numFmt; StyleNum=$styleNum }
}
# Validacio ESTRICTA (com fa el Word, no com el XmlDocument tolerant): parseig
# complet amb XmlReader + cap prefix il-legal per al namespace XML reservat.
function Test-StrictXml([string]$xmlText) {
    if ([regex]::Matches($xmlText, 'xmlns:\w+="http://www\.w3\.org/XML/1998/namespace"').Count -gt 0) { return $false }
    try {
        $rd = [System.Xml.XmlReader]::Create((New-Object System.IO.StringReader($xmlText)))
        while ($rd.Read()) { }
        $rd.Close()
        return $true
    } catch { return $false }
}
$docStr = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="$W"><w:body>
<w:p><w:r><w:t>Capcalera</w:t></w:r></w:p>
<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">1.</w:t></w:r><w:r><w:tab/><w:t>Baixa tensio.</w:t></w:r></w:p>
<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">2. </w:t></w:r><w:r><w:t>Alta tensio.</w:t></w:r></w:p>
<w:p><w:r><w:t>Vist l anterior, cal requerir.</w:t></w:r></w:p>
<w:p><w:r><w:t>Ho poso al seu coneixement.</w:t></w:r></w:p>
<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>
</w:body></w:document>
"@
$xi = New-XmlInfoFromString $docStr
$bp = @(_BodyParagraphsXml $xi)
AssertEq $bp.Count 5                            'Seguiment XML: 5 paragrafs directes al body (taules/sectPr fora)'
AssertEq (_ParagraphTextXml $bp[1] $xi.Ns) "1.`tBaixa tensio." 'Seguiment XML: _ParagraphTextXml inclou el tab entre numero i text'
AssertEq (_ParagraphBoldStateXml $bp[0] $xi.Ns) 0      'Seguiment XML: paragraf sense negreta -> 0'
AssertEq (_ParagraphBoldStateXml $bp[1] $xi.Ns) 9999999 'Seguiment XML: numero negreta + text no -> mixt (9999999)'

Write-Host "`n--- Seguiment XML: model + deteccio de conclusions ---"
$records = _CollectParaRecordsXml $xi $bp
$model   = _BuildSeguimentModel $records
AssertEq $model.Requirements.Count 2     'Seguiment XML: 2 requeriments detectats (amb tab i amb espai)'
AssertEq $model.LastReqParaIndex 3       'Seguiment XML: ultim requeriment a l index 3'
$paraTexts = @($records | ForEach-Object { $_.Text })
AssertEq (_FindConclusionStartIndex $paraTexts $model.LastReqParaIndex @("Vist l anterior","Ho poso al seu coneixement")) 4 'Seguiment XML: conclusions detectades a l index 4'

Write-Host "`n--- Seguiment XML: _SetParagraphBoldXml on/off ---"
_SetParagraphBoldXml $xi $bp[0] $true
Assert ($null -ne $bp[0].SelectSingleNode('w:r/w:rPr/w:b', $xi.Ns)) '_SetParagraphBoldXml on: afegeix <w:b>'
AssertEq (_ParagraphBoldStateXml $bp[0] $xi.Ns) (-1) '_SetParagraphBoldXml on: tot negreta (-1)'
_SetParagraphBoldXml $xi $bp[0] $false
$bOff = $bp[0].SelectSingleNode('w:r/w:rPr/w:b', $xi.Ns)
AssertEq ($bOff.GetAttribute('val',$W)) 'false' '_SetParagraphBoldXml off: <w:b w:val="false">'
AssertEq (_ParagraphBoldStateXml $bp[0] $xi.Ns) 0 '_SetParagraphBoldXml off: sense negreta (0)'

Write-Host "`n--- Seguiment: una paraula en negreta NO fa pendent una anotacio resolta ---"
# Cas real (octubre 2026): "16/09/2026: S'aporta. L'horari sera DIURN (fins les
# 23h)." amb DIURN en negreta es llegia com a PENDENT (paragraf mixt) i el
# seguiment seguent hi escrivia "No s'aporta.". Ara mana el COMENTARI.
try {
$tP = { param($d, $c, [bool]$bD, [bool]$bC) ,@(@{ T = $d; B = $bD }, @{ T = $c; B = $bC }) }
Assert (_AnotacioPendent (& $tP '04/06/2026: ' "No s'aporta." $false $true)) '_AnotacioPendent: data normal + comentari en negreta (la marca del programa) -> pendent'
Assert (-not (_AnotacioPendent (& $tP '04/06/2026: ' "S'aporta." $false $false))) '_AnotacioPendent: res en negreta -> resolt'
Assert (_AnotacioPendent (& $tP '04/06/2026: ' "No s'aporta." $true $true)) '_AnotacioPendent: tot en negreta (seguiments antics) -> pendent'
Assert (-not (_AnotacioPendent (& $tP '04/06/2026: ' "S'aporta." $true $false))) '_AnotacioPendent: nomes la data en negreta -> resolt (la data no compta)'
$trU = @(@{ T = '16/09/2026: '; B = $false }, @{ T = "S'aporta. L'horari sera "; B = $false }, @{ T = 'DIURN'; B = $true }, @{ T = ' (fins les 23h).'; B = $false })
Assert (-not (_AnotacioPendent $trU)) '_AnotacioPendent: una paraula destacada dins d''un comentari resolt -> RESOLT'
$trV = @(@{ T = '16/09/2026: '; B = $false }, @{ T = "No s'aporta el "; B = $true }, @{ T = 'certificat'; B = $false }, @{ T = ' de la instal·lacio.'; B = $true })
Assert (_AnotacioPendent $trV) '_AnotacioPendent: un pendent amb una paraula sense negreta -> segueix PENDENT (majoria)'
Assert (_AnotacioPendent @(@{ T = '16/09/2026:'; B = $true })) '_AnotacioPendent: sense comentari, mana el paragraf (tot negreta -> pendent)'
Assert (-not (_AnotacioPendent @())) '_AnotacioPendent: res -> no pendent (i no peta)'

$docStrU = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="$W"><w:body>
<w:p><w:r><w:t>Capcalera</w:t></w:r></w:p>
<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">1. </w:t></w:r><w:r><w:t>Soroll.</w:t></w:r></w:p>
<w:p><w:r><w:t xml:space="preserve">16/09/2026: </w:t></w:r><w:r><w:t xml:space="preserve">S'aporta. L'horari sera </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>DIURN</w:t></w:r><w:r><w:t xml:space="preserve"> (fins les 23h).</w:t></w:r></w:p>
<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">2. </w:t></w:r><w:r><w:t>Baixa tensio.</w:t></w:r></w:p>
<w:p><w:r><w:t xml:space="preserve">16/09/2026: </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>No s'aporta.</w:t></w:r></w:p>
<w:p><w:r><w:t>Ho poso al seu coneixement.</w:t></w:r></w:p>
<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>
</w:body></w:document>
"@
$xiU = New-XmlInfoFromString $docStrU
$bpU = @(_BodyParagraphsXml $xiU)
$recU = @(_CollectParaRecordsXml $xiU $bpU)
Assert ($recU[2].Trossos -is [array]) '_CollectParaRecordsXml: cada registre porta els trossos (array)'
AssertEq @($recU[2].Trossos).Count 4 '_ParagraphTrossosXml: un tros per run amb text'
$trUn = $recU[0].Trossos
AssertEq @($trUn).Count 1 '_ParagraphTrossosXml: un sol run -> array d''UN element (no desenrotllat)'
$modelU = _BuildSeguimentModel $recU
AssertEq $modelU.Requirements.Count 2 'Negreta destacada: 2 requeriments'
Assert ([bool]$modelU.Requirements[0].WasResolved) 'Negreta destacada: el punt amb DIURN en negreta es RESOLT'
Assert (-not [bool]$modelU.Requirements[1].WasResolved) 'Negreta destacada: el pendent del programa segueix PENDENT'
$decU = @(
    [pscustomobject]@{ Resolved=$true;  NewComment="S'aporta." },
    [pscustomobject]@{ Resolved=$false; NewComment="No s'aporta." }
)
_ApplySeguimentTransform -xmlInfo $xiU -bodyParas $bpU -model $modelU -conclusionStartIndex 6 `
    -decisions $decU -dateStr '29/09/2026' -conclHeaderText 'CONCLUSIONS' `
    -selectedConclusions @() -alwaysConclusions @() -fields ([ordered]@{})
$afterU = @(_BodyParagraphsXml $xiU | ForEach-Object { [pscustomobject]@{ T=(_ParagraphTextXml $_ $xiU.Ns); B=(_ParagraphBoldStateXml $_ $xiU.Ns); N=$_ } })
$tU = @($afterU | ForEach-Object { $_.T })
Assert (-not ($tU -contains "29/09/2026: S'aporta.")) 'Negreta destacada: un punt ja resolt que segueix resolt no rep cap linia nova'
$diurn = @($afterU | Where-Object { $_.T -like '16/09/2026: S*DIURN*' })[0]
AssertEq $diurn.B 9999999 'Negreta destacada: la paraula que l''usuari va posar en negreta ES CONSERVA'
$velle = @($afterU | Where-Object { $_.T -eq "16/09/2026: No s'aporta." })[0]
AssertEq $velle.B 0 'Negreta destacada: l''anterior pendent del programa SI que es des-negreta'
Assert ($tU -contains "29/09/2026: No s'aporta.") 'Negreta destacada: el pendent rep la seva anotacio nova'
} catch {
    Assert $false ('Seguiment negreta destacada: la prova ha petat: ' + $_.Exception.Message + ' (linia ' + $_.InvocationInfo.ScriptLineNumber + ')')
}

Write-Host "`n--- Seguiment XML: transformacio completa (blocs, seccions i subseccions) ---"
# Doc realista: req1 + sub-linia + enllac, ESPAIADOR, SECCIO (negreta), ESPAIADOR,
# SUBSECCIO (subratllat), ESPAIADOR, req2, i bloc de conclusions.
$docStr2 = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="$W"><w:body>
<w:p><w:r><w:t>Capcalera</w:t></w:r></w:p>
<w:p><w:pPr><w:pStyle w:val="Prrafodelista"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">1. </w:t></w:r><w:r><w:t>Baixa tensio.</w:t></w:r></w:p>
<w:p><w:pPr><w:pStyle w:val="Prrafodelista"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr></w:pPr><w:r><w:t>- Subdocument A</w:t></w:r></w:p>
<w:p><w:r><w:t>https://exemple.cat/x</w:t></w:r></w:p>
<w:p/>
<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Instal·lacions</w:t></w:r></w:p>
<w:p/>
<w:p><w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>Inspeccions inicials</w:t></w:r></w:p>
<w:p/>
<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">2. </w:t></w:r><w:r><w:t>Alta tensio.</w:t></w:r></w:p>
<w:p><w:r><w:t>Vist l anterior, cal requerir.</w:t></w:r></w:p>
<w:p><w:r><w:t>Ho poso al seu coneixement.</w:t></w:r></w:p>
<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>
</w:body></w:document>
"@
$xi2 = New-XmlInfoFromString $docStr2
$bp2 = @(_BodyParagraphsXml $xi2)
$model2 = _BuildSeguimentModel (_CollectParaRecordsXml $xi2 $bp2)
AssertEq $model2.Requirements.Count 2 'Transform: 2 requeriments detectats'
Assert (_IsUrlParagraphXml $bp2[3] $xi2.Ns)        '_IsUrlParagraphXml: el paragraf de l enllac -> true'
Assert (-not (_IsUrlParagraphXml $bp2[1] $xi2.Ns)) '_IsUrlParagraphXml: el requeriment -> false'
Assert (_IsSubsectionXml $bp2[7] $xi2.Ns)          '_IsSubsectionXml: subseccio subratllada -> true'
Assert (-not (_IsSubsectionXml $bp2[5] $xi2.Ns))   '_IsSubsectionXml: seccio (negreta) -> false'

$dec = @(
    [pscustomobject]@{ Resolved=$false; NewComment="No s'aporta." },
    [pscustomobject]@{ Resolved=$true;  NewComment="S'aporta." }
)
$flds = [ordered]@{}; $flds['lloc'] = [pscustomobject]@{ Type='text'; Value='Cornella'; Hint=$null; Options=$null }
$concl = @([pscustomobject]@{ Title='C'; Body='Cos **negreta** aqui.' })
$always = @('Ho poso, [CAMP: lloc].')
_ApplySeguimentTransform -xmlInfo $xi2 -bodyParas $bp2 -model $model2 -conclusionStartIndex 11 `
    -decisions $dec -dateStr '04/06/2026' -conclHeaderText 'CONCLUSIONS' `
    -selectedConclusions $concl -alwaysConclusions $always -fields $flds
$afterN = @(_BodyParagraphsXml $xi2)
$after = @($afterN | ForEach-Object { [pscustomobject]@{ T=(_ParagraphTextXml $_ $xi2.Ns); B=(_ParagraphBoldStateXml $_ $xi2.Ns) } })
$texts = @($after | ForEach-Object { $_.T })

Assert ($texts -contains "04/06/2026: No s'aporta.")          'Transform: anotacio del req1 inserida'
Assert ($texts -contains "04/06/2026: S'aporta.")             'Transform: anotacio del req2 inserida'
Assert (-not ($texts -contains 'Vist l anterior, cal requerir.')) 'Transform: conclusio antiga esborrada'
Assert ($texts -contains 'CONCLUSIONS')                       'Transform: titol de conclusions afegit'
Assert ($texts -contains 'Ho poso, Cornella.')               'Transform: [CAMP: lloc] resolt a "Cornella"'

# PUNT 1: l'anotacio del req1 va despres de l enllac i ABANS de la seccio
$idxUrl    = [array]::IndexOf($texts, 'https://exemple.cat/x')
$idxAnnot1 = [array]::IndexOf($texts, "04/06/2026: No s'aporta.")
$idxSecc   = [array]::IndexOf($texts, 'Instal·lacions')
$idxSubs   = [array]::IndexOf($texts, 'Inspeccions inicials')
Assert ($idxAnnot1 -gt $idxUrl)  'Transform (punt 1): l anotacio va despres de l enllac'
Assert ($idxAnnot1 -lt $idxSecc) 'Transform (punt 1): l anotacio va ABANS de la seccio (no la traspassa)'

# La SECCIO i la SUBSECCIO NO s han de tocar (segueixen negreta/subratllat)
AssertEq $after[$idxSecc].B (-1)                   'Transform: la seccio segueix en negreta (no es modifica)'
Assert (_IsSubsectionXml $afterN[$idxSubs] $xi2.Ns) 'Transform: la subseccio segueix subratllada (no es modifica)'

# NOMES el comentari de l'anotacio va en negreta (si pendent). NI requeriment,
# NI sub-linia, NI enllac, NI la data.
$idxSub  = [array]::IndexOf($texts, '- Subdocument A')
AssertEq $after[$idxSub].B 0 'Transform: la sub-linia NO es posa en negreta'
AssertEq $after[$idxUrl].B 0 'Transform: l enllac MAI en negreta'
# Anotacio PENDENT (req1): data normal + comentari negreta -> paragraf mixt
AssertEq $after[$idxAnnot1].B 9999999 'Transform: anotacio pendent -> nomes el comentari en negreta (mixt)'
$annRuns = @($afterN[$idxAnnot1].SelectNodes('w:r', $xi2.Ns))
AssertEq $annRuns.Count 2 'Transform: anotacio amb 2 runs (data + comentari)'
Assert ($null -eq $annRuns[0].SelectSingleNode('w:rPr/w:b', $xi2.Ns)) 'Transform: el run de la DATA NO porta negreta'
Assert ($null -ne $annRuns[1].SelectSingleNode('w:rPr/w:b', $xi2.Ns)) 'Transform: el run del COMENTARI porta negreta'

# req2 resolt -> l'anotacio NO porta cap negreta
$idxAnnot2 = [array]::IndexOf($texts, "04/06/2026: S'aporta.")
AssertEq $after[$idxAnnot2].B 0  'Transform: anotacio resolta -> cap negreta'

# PUNT 2: l anotacio NO s ha d enumerar -> numPr amb numId=0
$annotNode = $afterN[$idxAnnot1]
$nid = $annotNode.SelectSingleNode('w:pPr/w:numPr/w:numId', $xi2.Ns)
Assert ($null -ne $nid -and $nid.GetAttribute('val',$W) -eq '0') 'Transform (punt 2): l anotacio te numId=0 (sense numeracio)'

# Espai a sobre de la primera anotacio (separacio amb el cos)
$sp = $annotNode.SelectSingleNode('w:pPr/w:spacing', $xi2.Ns)
Assert ($null -ne $sp -and [int]$sp.GetAttribute('before',$W) -gt 0) 'Transform: la primera anotacio te espai a sobre'

# PUNT 6: font Bookman Old Style a l anotacio i a la conclusio
$annFont = $annotNode.SelectSingleNode('w:r/w:rPr/w:rFonts', $xi2.Ns)
Assert ($null -ne $annFont -and $annFont.GetAttribute('ascii',$W) -eq 'Bookman Old Style') 'Transform (punt 6): anotacio en Bookman Old Style'
$idxConcl = [array]::IndexOf($texts, 'Cos negreta aqui.')
Assert ($idxConcl -ge 0) 'Transform: conclusio nova present (markdown processat)'
$concFont = $afterN[$idxConcl].SelectSingleNode('w:r/w:rPr/w:rFonts', $xi2.Ns)
Assert ($null -ne $concFont -and $concFont.GetAttribute('ascii',$W) -eq 'Bookman Old Style') 'Transform (punt 6): conclusio en Bookman Old Style'
$concJc = $afterN[$idxConcl].SelectSingleNode('w:pPr/w:jc', $xi2.Ns)
Assert ($null -ne $concJc -and $concJc.GetAttribute('val',$W) -eq 'both') 'Transform (punt 6): conclusio justificada'

# sectPr preservat + XML estrictament valid (com l obre el Word)
Assert ($null -ne $xi2.Body.SelectSingleNode('w:sectPr', $xi2.Ns)) 'Transform: <w:sectPr> preservat'
$swT = New-Object System.IO.StringWriter; $xi2.Xml.Save($swT)
Assert (Test-StrictXml $swT.ToString()) 'Transform: el document.xml resultant es estrictament valid (Word)'

Write-Host "`n--- Seguiment XML: format de l'anotacio d'un SUB-PUNT ---"
# Requeriment numerat amb 2 sub-punts en una llista REAL del Word (numId=33, la
# sagnia la posa la numeracio i NO hi ha cap <w:ind>). En forcar numId=0 perque
# l'anotacio no s'enumeri es perdia aquella sagnia i l'anotacio quedava
# desalineada; a mes el sub-punt seguent li quedava enganxat.
$docChild = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="$W"><w:body>
<w:p><w:pPr><w:pStyle w:val="Prrafodelista"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">1. </w:t></w:r><w:r><w:t>Elements de coccio.</w:t></w:r></w:p>
<w:p><w:pPr><w:pStyle w:val="Prrafodelista"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="33"/></w:numPr></w:pPr><w:r><w:t>Retirar la fregidora.</w:t></w:r></w:p>
<w:p><w:pPr><w:pStyle w:val="Prrafodelista"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="34"/></w:numPr><w:ind w:left="1134"/></w:pPr><w:r><w:t>Presentar certificat.</w:t></w:r></w:p>
<w:p/>
<w:p><w:r><w:t>Vist l anterior, cal requerir.</w:t></w:r></w:p>
<w:sectPr/>
</w:body></w:document>
"@
$xiC = New-XmlInfoFromString $docChild @{ '33' = 'bullet'; '34' = 'bullet' }
$bpC = @(_BodyParagraphsXml $xiC)
$modelC = _BuildSeguimentModel (_CollectParaRecordsXml $xiC $bpC)
$uC = @($modelC.Requirements)
AssertEq $uC.Count 2                  'Sub-punt: el req amb 2 sub-punts dona 2 unitats'
AssertEq ([bool]$uC[0].IsChild) $true 'Sub-punt: la 1a unitat es un fill'
_ApplySeguimentTransform -xmlInfo $xiC -bodyParas $bpC -model $modelC -conclusionStartIndex 5 `
    -decisions @(
        [pscustomobject]@{ Resolved=$true; NewComment="S'aporta." },
        [pscustomobject]@{ Resolved=$true; NewComment="S'aporta certificat." }
    ) -dateStr '27/07/2026' -conclHeaderText '' -selectedConclusions @() -alwaysConclusions @() -fields ([ordered]@{})
$afterC = @(_BodyParagraphsXml $xiC)
$textsC = @($afterC | ForEach-Object { _ParagraphTextXml $_ $xiC.Ns })
$iA1 = [array]::IndexOf($textsC, "27/07/2026: S'aporta.")
$iA2 = [array]::IndexOf($textsC, "27/07/2026: S'aporta certificat.")
Assert ($iA1 -ge 0 -and $iA2 -ge 0) 'Sub-punt: les dues anotacions inserides'
# 1r sub-punt: sense <w:ind> propi -> cal posar la sagnia EXPLICITA (1,25 cm)
$indC1 = $afterC[$iA1].SelectSingleNode('w:pPr/w:ind', $xiC.Ns)
Assert ($null -ne $indC1) "Sub-punt: l'anotacio d'un sub-punt sense sagnia propia en rep una d'explicita"
AssertEq ([int]$indC1.GetAttribute('left',$W)) (_CmToTwips $Script:ReportFormatConfig.AnnotationIndentCm) 'Sub-punt: la sagnia es AnnotationIndentCm (1,25 cm = 709 twips)'
$spC1 = $afterC[$iA1].SelectSingleNode('w:pPr/w:spacing', $xiC.Ns)
AssertEq ([int]$spC1.GetAttribute('after',$W)) (_PtToTwips $Script:ReportFormatConfig.AnnotationSpaceAfterPt) 'Sub-punt: espai a sota = AnnotationSpaceAfterPt (12 pt = 240)'
AssertEq ([int]$spC1.GetAttribute('before',$W)) (_PtToTwips $Script:ReportFormatConfig.AnnotationSpaceBeforePt) 'Sub-punt: espai a sobre = AnnotationSpaceBeforePt (10 pt = 200)'
# 2n sub-punt: JA porta <w:ind w:left="1134"> -> es respecta (no es trepitja)
$indC2 = $afterC[$iA2].SelectSingleNode('w:pPr/w:ind', $xiC.Ns)
AssertEq ([int]$indC2.GetAttribute('left',$W)) 1134 "Sub-punt: si el sub-punt ja porta sagnia propia, es conserva"
# Ordre OOXML dins de <w:pPr>: numPr, spacing, ind (si no, el Word es queixa)
$namesC = @($afterC[$iA1].SelectSingleNode('w:pPr', $xiC.Ns).ChildNodes | ForEach-Object { $_.LocalName })
AssertEq ($namesC -join ',') 'pStyle,numPr,spacing,ind' 'Sub-punt: ordre correcte dels elements dins de <w:pPr>'
$swC = New-Object System.IO.StringWriter; $xiC.Xml.Save($swC)
Assert (Test-StrictXml $swC.ToString()) 'Sub-punt: document.xml estrictament valid'

Write-Host "`n--- Seguiment XML: estat resolt/pendent guardat a la negreta del comentari ---"
# req1 ja RESOLT (anotacio previa amb comentari SENSE negreta).
# req2 PENDENT (anotacio previa amb comentari EN negreta).
$rb = '<w:rPr><w:rFonts w:ascii="Bookman Old Style"/></w:rPr>'
$docState = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="$W"><w:body>
<w:p><w:r><w:t>1. Cal aportar X.</w:t></w:r></w:p>
<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr></w:pPr><w:r>$rb<w:t xml:space="preserve">10/06/2026: </w:t></w:r><w:r>$rb<w:t>S'aporta.</w:t></w:r></w:p>
<w:p/>
<w:p><w:r><w:t>2. Cal aportar Y.</w:t></w:r></w:p>
<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr></w:pPr><w:r>$rb<w:t xml:space="preserve">10/06/2026: </w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Bookman Old Style"/><w:b/><w:bCs/></w:rPr><w:t>No s'aporta.</w:t></w:r></w:p>
<w:p/>
<w:p><w:r><w:t>Vist l anterior, cal requerir.</w:t></w:r></w:p>
<w:sectPr/>
</w:body></w:document>
"@
$xiS = New-XmlInfoFromString $docState
$bpS = @(_BodyParagraphsXml $xiS)
$modelS = _BuildSeguimentModel (_CollectParaRecordsXml $xiS $bpS)
AssertEq $modelS.Requirements.Count 2 'Estat: 2 requeriments'
Assert ($modelS.Requirements[0].WasResolved)        'Estat: req1 amb comentari no-negreta -> RESOLT'
Assert (-not $modelS.Requirements[1].WasResolved)   'Estat: req2 amb comentari en negreta -> PENDENT'

# Transform: tots dos es marquen Resolt. req1 ja ho estava -> NO s afegeix linia.
# req2 passa de pendent a resolt -> s afegeix "S'aporta." i es des-negreta l antic.
$decS = @(
    [pscustomobject]@{ Resolved=$true; NewComment="S'aporta." },
    [pscustomobject]@{ Resolved=$true; NewComment="S'aporta." }
)
_ApplySeguimentTransform -xmlInfo $xiS -bodyParas $bpS -model $modelS -conclusionStartIndex 7 `
    -decisions $decS -dateStr '20/06/2026' -conclHeaderText '' -selectedConclusions @() -alwaysConclusions @() -fields ([ordered]@{})
$afterS = @(_BodyParagraphsXml $xiS | ForEach-Object { [pscustomobject]@{ T=(_ParagraphTextXml $_ $xiS.Ns); B=(_ParagraphBoldStateXml $_ $xiS.Ns) } })
$textsS = @($afterS | ForEach-Object { $_.T })
$nAnnot = @($textsS | Where-Object { $_ -match "^\s*\d{1,2}/\d{1,2}/\d{4}\s*:" }).Count
AssertEq $nAnnot 3 'D: req1 (ja resolt) NO afegeix linia; req2 si -> 2+1 = 3 anotacions'
$nNew20 = @($textsS | Where-Object { $_ -eq "20/06/2026: S'aporta." }).Count
AssertEq $nNew20 1 'D: nomes req2 afegeix una linia nova del 20/06'
# L antic "No s'aporta." de req2 ara queda SENSE negreta (historic)
$idxOld = [array]::IndexOf($textsS, "10/06/2026: No s'aporta.")
AssertEq $afterS[$idxOld].B 0 'C: el comentari pendent anterior es des-negreta en resoldre-s'

Write-Host "`n--- Seguiment XML: numeracio AUTOMATICA del Word (numId via estil) ---"
# Requeriments sense numero al text: la numeracio ve de l'estil (numId=5 decimal),
# com als informes fets amb numeracio automatica del Word.
$numFmt   = @{ '5' = 'decimal'; '3' = 'bullet' }
$styleNum = @{ 'Prrafodelista' = @{ NumId='5'; Ilvl=0 } }
$docAuto = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="$W"><w:body>
<w:p><w:pPr><w:pStyle w:val="Prrafodelista"/></w:pPr><w:r><w:t>Vector Aigua. Cal aportar X.</w:t></w:r></w:p>
<w:p><w:pPr><w:pStyle w:val="Prrafodelista"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr></w:pPr><w:r><w:t>https://exemple.cat/aigua</w:t></w:r></w:p>
<w:p/>
<w:p><w:pPr><w:pStyle w:val="Prrafodelista"/></w:pPr><w:r><w:t>Vector Residus. Cal aportar Y.</w:t></w:r></w:p>
<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr><w:r><w:t>Un bullet, no requeriment.</w:t></w:r></w:p>
<w:sectPr/>
</w:body></w:document>
"@
$xiA = New-XmlInfoFromString $docAuto $numFmt $styleNum
$bpA = @(_BodyParagraphsXml $xiA)
$recA = @(_CollectParaRecordsXml $xiA $bpA)
AssertEq $recA[0].ListString '1.' 'Auto-num: requeriment 1 detectat via estil (ListString=1.)'
AssertEq $recA[1].ListString ''   'Auto-num: URL amb numId=0 -> no numerat'
AssertEq $recA[3].ListString '2.' 'Auto-num: requeriment 2 detectat (ListString=2.)'
AssertEq $recA[4].ListString ''   'Auto-num: bullet (numId=3) -> NO es requeriment'
$modelA = _BuildSeguimentModel $recA
AssertEq $modelA.Requirements.Count 2 'Auto-num: 2 requeriments detectats per numeracio d estil'
AssertEq $modelA.Requirements[0].Text 'Vector Aigua. Cal aportar X.' 'Auto-num: text del requeriment 1'
Assert (-not $modelA.Requirements[0].WasResolved) 'Auto-num: requeriment fresc (sense anotacions) -> pendent per defecte'

Write-Host "`n--- _StripMarkers (treu ** i // per a la previsualitzacio) ---"
AssertEq (_StripMarkers 'text **negreta** i //cursiva//') 'text negreta i cursiva' '_StripMarkers: parells nets'
AssertEq (_StripMarkers '**ampliar el termini ')          'ampliar el termini '   '_StripMarkers: marcador partit (orfe) tambe es treu'
AssertEq (_StripMarkers $null)                            ''                      '_StripMarkers: null -> buit'

Write-Host "`n--- _SegmentRichText (camps inline al Pas 3 i conclusions) ---"
$segA = @(_SegmentRichText 'es valora **ampliar el termini [OPCIO: Mesos ampliacio | un mes | dos mesos]**.')
AssertEq $segA.Count 3                       '_SegmentRichText: 3 trossos (text, opcio, text)'
AssertEq $segA[0].Kind 'text'                '_SegmentRichText: 1r tros es text'
AssertEq $segA[0].Text 'es valora ampliar el termini ' '_SegmentRichText: text sense marcadors **'
AssertEq $segA[1].Kind 'opcio'               '_SegmentRichText: 2n tros es opcio'
AssertEq $segA[1].Name 'Mesos ampliacio'     '_SegmentRichText: nom de l opcio'
AssertEq $segA[1].Options.Count 2            '_SegmentRichText: 2 opcions'
AssertEq $segA[1].Options[0] 'un mes'        '_SegmentRichText: 1a opcio'
AssertEq $segA[2].Kind 'text'                '_SegmentRichText: 3r tros es text (.)'

$segB = @(_SegmentRichText 'precintar [CAMP: que es precinta] fins esmenar')
AssertEq $segB.Count 3                       '_SegmentRichText: camp lliure -> 3 trossos'
AssertEq $segB[1].Kind 'camp'                '_SegmentRichText: tros central es camp'
AssertEq $segB[1].Name 'que es precinta'     '_SegmentRichText: nom del camp'

$segH = @(_SegmentRichText '[CAMP: data (dd/mm/aaaa)]')
AssertEq $segH.Count 1                       '_SegmentRichText: nomes el camp'
AssertEq $segH[0].Name 'data'                '_SegmentRichText: nom sense el hint'
AssertEq $segH[0].Hint 'dd/mm/aaaa'          '_SegmentRichText: hint separat'

AssertEq (@(_SegmentRichText 'sense cap camp').Count) 1 '_SegmentRichText: text pla -> 1 tros'
AssertEq (@(_SegmentRichText '').Count)               0 '_SegmentRichText: buit -> cap tros'

Write-Host "`n--- Format-Section: MAJUSCULES sense negreta ---"
# Re-carreguem Format.ps1 perque tests anteriors han estubat Format-Section.
. (Join-Path (Split-Path -Parent $TestsDir) 'Format.ps1')
# Estubem $sel amb totes les propietats que _Reset-Char i _Apply-Indent toquen.
$global:secOps = New-Object System.Collections.ArrayList
$selSec = New-Object PSObject -Property @{
    Font = New-Object PSObject -Property @{ Bold = 0; Italic = 0; Underline = 0; Size = 11 }
    ParagraphFormat = New-Object PSObject -Property @{
        LeftIndent = 0; FirstLineIndent = 0; Alignment = 3; SpaceAfter = 0
    }
}
Add-Member -InputObject $selSec -MemberType ScriptMethod -Name TypeParagraph -Value {}
Add-Member -InputObject $selSec -MemberType ScriptMethod -Name TypeText -Value {
    param($t)
    $b = if ($this.Font.Bold -eq 1) { 'B' } else { '-' }
    [void]$global:secOps.Add(("{0}:{1}" -f $b, $t))
}
Format-Section $selSec 'Instal·lacions'
AssertEq $global:secOps.Count 1                          'Format-Section: 1 sola crida a TypeText'
AssertEq $global:secOps[0]    '-:INSTAL·LACIONS'         'Format-Section: text en MAJUSCULES, SENSE negreta'

# _GetItemTooltip ja no existeix: el Pas 3 no te tooltip (el globus saltava
# tota l'estona amb 254 punts a l'arbre). El text del requeriment es llegeix
# al panell de la dreta i el criteri, a la fitxa d'ajuda. Vegeu el guard de
# 06-guards.ps1, que vigila que no hi torni.

Write-Host "`n--- Mode paquet: Build-SelectionFromKeys (reconstruir Pas 3 sense UI) ---"
# Cataleg de prova amb 2 seccions, items, un fill i una subseccio.
$secA = [pscustomobject]@{ Title='Instal·lacions'; Items=(New-Object System.Collections.ArrayList) }
[void]$secA.Items.Add([pscustomobject]@{ Kind='subsection'; Short='Legalitzacions'; BodyLines=@(); Children=@() })
$itBT = [pscustomobject]@{ Kind='item'; Short='Baixa tensio'; BodyLines=@('Cal legalitzar.'); Children=(New-Object System.Collections.ArrayList) }
[void]$itBT.Children.Add([pscustomobject]@{ Kind='child'; Short='Memoria'; BodyLines=@('Memoria tecnica.'); Children=@() })
[void]$secA.Items.Add($itBT)
[void]$secA.Items.Add([pscustomobject]@{ Kind='item'; Short='Gas'; BodyLines=@('Revisar gas.'); Children=(New-Object System.Collections.ArrayList) })
$secB = [pscustomobject]@{ Title='Sanitat'; Items=(New-Object System.Collections.ArrayList) }
[void]$secB.Items.Add([pscustomobject]@{ Kind='item'; Short='Aigua'; BodyLines=@('Potabilitat.'); Children=(New-Object System.Collections.ArrayList) })
$sectionsTest = @($secA, $secB)

# Selecciono nomes "Baixa tensio" i "Aigua" (no "Gas").
$sel = Build-SelectionFromKeys $sectionsTest @('Instal·lacions::Baixa tensio','Sanitat::Aigua')
AssertEq $sel.Count 2                                    'Build-SelectionFromKeys: 2 seccions amb items reals'
AssertEq $sel[0].Title 'Instal·lacions'                 'Build-SelectionFromKeys: 1a seccio'
# La subseccio es conserva sempre; despres l'item seleccionat.
$itemsA = @($sel[0].Items | Where-Object { $_.Kind -eq 'item' })
AssertEq $itemsA.Count 1                                 'Build-SelectionFromKeys: nomes 1 item triat a la seccio A'
AssertEq $itemsA[0].Short 'Baixa tensio'                'Build-SelectionFromKeys: item correcte'
$hasSub = @($sel[0].Items | Where-Object { $_.Kind -eq 'subsection' }).Count
AssertEq $hasSub 1                                       'Build-SelectionFromKeys: la subseccio es conserva'

# Round-trip: les claus del resultat coincideixen amb les demanades (mes el fill, que no vam triar -> no hi es).
$keys = Get-SelectedKeysFromResult $sel
Assert ($keys -contains 'Instal·lacions::Baixa tensio') 'Build-SelectionFromKeys: round-trip conté l''item'
Assert ($keys -contains 'Sanitat::Aigua')               'Build-SelectionFromKeys: round-trip conté l''altre item'
Assert (-not ($keys -contains 'Instal·lacions::Gas'))   'Build-SelectionFromKeys: NO conté l''item no triat'

# Si nomes triem el fill, l'item pare s'inclou (Selected=$false) per portar-lo.
$selChild = Build-SelectionFromKeys $sectionsTest @('Instal·lacions::Baixa tensio::Memoria')
$itemsChild = @($selChild[0].Items | Where-Object { $_.Kind -eq 'item' })
AssertEq $itemsChild.Count 1                             'Build-SelectionFromKeys: nomes fill -> pare inclos'
AssertEq ([bool]$itemsChild[0].Selected) $false         'Build-SelectionFromKeys: pare amb Selected=false'
AssertEq $itemsChild[0].Children.Count 1                'Build-SelectionFromKeys: el fill triat hi es'

# Cap clau -> cap seccio.
$selNone = Build-SelectionFromKeys $sectionsTest @()
AssertEq $selNone.Count 0                                'Build-SelectionFromKeys: cap clau -> resultat buit'

Write-Host "`n--- Mode paquet: Build-ConclusionsFromTitles ---"
$selectable = @(
    [pscustomobject]@{ Title='Terrassa projecte'; Body='La terrassa...' },
    [pscustomobject]@{ Title='Requeriment';        Body='Vist l''anterior...' },
    [pscustomobject]@{ Title='Arxiu';              Body='S''arxiva...' }
)
$concl = Build-ConclusionsFromTitles $selectable @('Requeriment','Terrassa projecte')
AssertEq $concl.Count 2                                  'Build-ConclusionsFromTitles: 2 triades'
# Es preserva l'ordre del FITXER (selectable), no l'ordre dels titols demanats.
AssertEq $concl[0].Title 'Terrassa projecte'            'Build-ConclusionsFromTitles: ordre del fitxer (1)'
AssertEq $concl[1].Title 'Requeriment'                  'Build-ConclusionsFromTitles: ordre del fitxer (2)'
AssertEq $concl[0].Body 'La terrassa...'                'Build-ConclusionsFromTitles: conserva el Body'
AssertEq (Build-ConclusionsFromTitles $selectable @()).Count 0 'Build-ConclusionsFromTitles: cap titol -> buit'

Write-Host "`n--- Mode paquet: Build-FieldsFromPaquet (camps + valors) ---"
# Item amb un [CAMP:] i un [OPCIO:]; conclusio amb un altre [CAMP:].
$secF = [pscustomobject]@{ Title='S'; Items=(New-Object System.Collections.ArrayList) }
[void]$secF.Items.Add([pscustomobject]@{ Kind='item'; Short='X';
    BodyLines=@('Cal aportar el [CAMP: certificat] [OPCIO: Termini | 1 mes | 3 mesos].'); Children=@() })
$selF = @($secF)
$conclF = @([pscustomobject]@{ Title='C'; Body='Signat per [CAMP: tecnic].' })
# Valors com a hashtable (cas Vigilant) i deixant un camp sense valor (->default).
$fv = @{ 'certificat'='ISO-9001'; 'tecnic'='Joan' }
$fields = Build-FieldsFromPaquet $selF $conclF @() $fv
Assert ($fields.Contains('certificat'))                 'Build-FieldsFromPaquet: detecta CAMP del REQ'
Assert ($fields.Contains('Termini'))                    'Build-FieldsFromPaquet: detecta OPCIO del REQ'
Assert ($fields.Contains('tecnic'))                     'Build-FieldsFromPaquet: detecta CAMP de la conclusio'
AssertEq $fields['certificat'].Value 'ISO-9001'         'Build-FieldsFromPaquet: aplica valor de text'
AssertEq $fields['tecnic'].Value 'Joan'                 'Build-FieldsFromPaquet: aplica valor de conclusio'
AssertEq $fields['Termini'].Value '1 mes'               'Build-FieldsFromPaquet: OPCIO sense valor -> 1a opcio'

# Tambe ha d'acceptar un PSCustomObject (cas ConvertFrom-Json del paquet real).
$fvObj = [pscustomobject]@{ certificat='X'; tecnic='Y'; Termini='3 mesos' }
$fields2 = Build-FieldsFromPaquet $selF $conclF @() $fvObj
AssertEq $fields2['certificat'].Value 'X'               'Build-FieldsFromPaquet: valors des de PSCustomObject'
AssertEq $fields2['Termini'].Value '3 mesos'            'Build-FieldsFromPaquet: OPCIO amb valor del paquet'
