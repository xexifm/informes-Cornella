# Proves automatiques de les funcions PURES de l'eina Coordenades
# (rutes/Coordenades.ps1 + rutes/Geocodificador.ps1).
#
# NO prova la part d'Excel (COM), la crida al Cadastre (xarxa) ni les finestres
# (WinForms): aixo nomes funciona a Windows / amb connexio. Aqui es valida la
# logica: parseig de la resposta INSPIRE, tria del portal, la guardia de
# distancia, la memoria cau, la deteccio d'activitats apilades i l'HTML del mapa.
#
# La resposta d'exemple del Cadastre es a dades/wfsAD-exemple.xml. ATENCIO:
# NO es una resposta gravada del servei real (des de l'entorn on es va escriure
# el codi el host del Cadastre estava bloquejat), sino un fitxer muntat seguint
# l'esquema INSPIRE Addresses. Per validar-lo contra el servei de veritat, fes
# doble clic a suport\rutes\Provar-Cadastre.bat
#
# Execucio (Windows o Linux amb pwsh):
#   pwsh -File tests/run-tests-coordenades.ps1

$ErrorActionPreference = 'Stop'
# A Linux no existeix LOCALAPPDATA; el donem perque el dot-source no falli
# (mateix guard que run-tests.ps1 i run-tests-actextr.ps1).
if ([string]::IsNullOrEmpty($env:LOCALAPPDATA)) { $env:LOCALAPPDATA = [System.IO.Path]::GetTempPath() }
$env:COORDENADES_TEST = '1'   # mode headless: nomes defineix funcions

$scriptPath = Join-Path (Split-Path -Parent $PSScriptRoot) (Join-Path 'rutes' 'Coordenades.ps1')
. $scriptPath

. (Join-Path $PSScriptRoot 'TestLib.ps1')   # Assert / AssertEq / AssertNear / Write-TestSummary

$fixture = Get-Content -LiteralPath (Join-Path $PSScriptRoot (Join-Path 'dades' 'wfsAD-exemple.xml')) -Raw -Encoding UTF8

Write-Host "`n--- Get-RefcatParcel ---"
AssertEq (Get-RefcatParcel '2295827DF2729E0011RQ') '2295827DF2729E' 'referencia de 20 -> parcel.la de 14'
AssertEq (Get-RefcatParcel '4091106DF2749A')       '4091106DF2749A' 'referencia de 14 es queda igual'
AssertEq (Get-RefcatParcel '2295827df2729e0011rq') '2295827DF2729E' 'minuscules -> majuscules'
AssertEq (Get-RefcatParcel ' 2295827DF2729E 0011 ') '2295827DF2729E' 'espais i simbols fora'
AssertEq (Get-RefcatParcel '2295827DF272')         ''               'massa curta -> buida'
AssertEq (Get-RefcatParcel '')                     ''               'buida -> buida'
AssertEq (Get-RefcatParcel $null)                  ''               'null -> buida'

Write-Host "`n--- Get-NumeroPortal ---"
AssertEq (Get-NumeroPortal '147')     '147' 'numero simple'
AssertEq (Get-NumeroPortal '147-179') '147' 'rang -> el primer'
AssertEq (Get-NumeroPortal '13 B')    '13'  'numero amb lletra'
AssertEq (Get-NumeroPortal '1-3')     '1'   'rang curt'
AssertEq (Get-NumeroPortal 'S/N')     ''    'sense numero'
AssertEq (Get-NumeroPortal '')        ''    'buit'
AssertEq (Get-NumeroPortal $null)     ''    'null'

Write-Host "`n--- Get-ViaNormalitzada ---"
AssertEq (Get-ViaNormalitzada 'C/ CADIS')     'CADIS' 'treu el tipus de via abreujat'
AssertEq (Get-ViaNormalitzada 'CALLE CADIS')  'CADIS' 'treu el tipus de via sencer'
AssertEq (Get-ViaNormalitzada 'CARRER CADIS') 'CADIS' 'i el catala'
AssertEq (Get-ViaNormalitzada 'CARRETERA HOSPITALET') 'HOSPITALET' 'CARRETERA no es confon amb CARRER'
AssertEq (Get-ViaNormalitzada 'Doctor Ferran') 'DOCTOR FERRAN' 'majuscules'
AssertEq (Get-ViaNormalitzada 'Muntanya  del   Vent') 'MUNTANYA DEL VENT' 'espais collapsats'
AssertEq (Get-ViaNormalitzada '') '' 'buida'
AssertEq (Get-ViaNormalitzada $null) '' 'null'
# LES SIGLES DEL CADASTRE. Aquesta es la prova que hauria evitat que cap adreca
# coincidis mai per carrer: el Cadastre escriu 'CL CADIS' i, sense 'CL' a la
# llista, no es convertia en 'CADIS'. La tria del portal es feia nomes pel
# numero i s'agafava el del carrer del costat.
AssertEq (Get-ViaNormalitzada 'CL CADIS')  'CADIS'  'CL (calle, com ho escriu el Cadastre)'
AssertEq (Get-ViaNormalitzada 'CL CADIS')  (Get-ViaNormalitzada 'C CADIS') 'el Cadastre i l Excel han de coincidir'
AssertEq (Get-ViaNormalitzada 'CL HUELVA') 'HUELVA' 'l altre carrer de la illa'
AssertEq (Get-ViaNormalitzada 'PZ CATALUNYA') 'CATALUNYA' 'PZ (plaza)'
AssertEq (Get-ViaNormalitzada 'TR MIG')       'MIG'       'TR (travesia)'
AssertEq (Get-ViaNormalitzada 'GL ESPANYA')   'ESPANYA'   'GL (glorieta)'
AssertEq (Get-ViaNormalitzada 'CL DE LA PAU') 'DE LA PAU' 'nomes es treu la PRIMERA paraula'

Write-Host "`n--- ConvertFrom-CatastroAdXml (fixture INSPIRE) ---"
$portals = @(ConvertFrom-CatastroAdXml $fixture)
AssertEq $portals.Count 5 'la fixture porta 5 portals'
AssertEq (($portals | ForEach-Object { $_.Numero }) -join ',') '1,3,5,6,8' 'numeros, en ordre del document'
AssertEq $portals[0].Via 'CALLE CADIS'  'el nom de via es resol pel xlink:href'
AssertEq $portals[3].Via 'CALLE HUELVA' 'i el de l altre carrer tambe'
AssertNear $portals[0].X 421960.10 0.001 'X del primer portal'
AssertNear $portals[0].Y 4579500.20 0.001 'Y del primer portal'
# El parseig ha d'aguantar qualsevol cosa sense petar: si no s'enten, cap portal
# (i llavors cada activitat es queda amb la coordenada de l'Excel de sempre).
AssertEq @(ConvertFrom-CatastroAdXml 'aixo no es XML').Count 0 'text que no es XML -> cap portal'
AssertEq @(ConvertFrom-CatastroAdXml '').Count                0 'buit -> cap portal'
AssertEq @(ConvertFrom-CatastroAdXml $null).Count             0 'null -> cap portal'
AssertEq @(ConvertFrom-CatastroAdXml '<a><b/></a>').Count      0 'XML sense adreces -> cap portal'
# Adreca sense <pos>: s'omet, pero les altres s'han de llegir igualment.
$senseP = '<c xmlns:ad="urn:x"><ad:Address><ad:locator><ad:designator>9</ad:designator></ad:locator></ad:Address></c>'
AssertEq @(ConvertFrom-CatastroAdXml $senseP).Count 0 'adreca sense coordenades -> s omet'

Write-Host "`n--- ConvertFrom-CatastroAdXml: guardia d'eixos ---"
# En UTM 31N l'est (~420.000) va molt per sota del nord (~4.578.000). Si algun
# dia el servei els servis a l'inreves, s'han de tornar a posar al seu lloc.
$girat = $fixture -replace '<gml:pos>421960\.10 4579500\.20</gml:pos>', '<gml:pos>4579500.20 421960.10</gml:pos>'
$pg = @(ConvertFrom-CatastroAdXml $girat)
AssertNear $pg[0].X 421960.10  0.001 'eixos girats: X torna al seu lloc'
AssertNear $pg[0].Y 4579500.20 0.001 'eixos girats: Y torna al seu lloc'

Write-Host "`n--- Select-PortalFacana ---"
$t = Select-PortalFacana $portals 'CADIS' '3'
AssertEq $t.Precisio 'facana' 'Cadis 3: numero exacte'
AssertNear $t.X 421971.45 0.001 'Cadis 3: el portal que toca'
# El mateix numero existeix als dos carrers de la illa: el carrer ha de manar.
$t = Select-PortalFacana $portals 'HUELVA' '6'
AssertEq $t.Precisio 'facana' 'Huelva 6: numero exacte'
AssertNear $t.X 421944.20 0.001 'Huelva 6: el carrer desambigua'
# Un numero que no hi es: el mes proper de la MATEIXA BANDA del carrer.
$t = Select-PortalFacana $portals 'CADIS' '7'
AssertEq $t.Precisio 'facana-aprox' 'Cadis 7: no hi es, s aproxima'
AssertNear $t.X 421982.90 0.001 'Cadis 7 -> el 5 (senar, mateixa banda)'
$t = Select-PortalFacana $portals '' '2'
AssertNear $t.X 421944.20 0.001 'sense carrer, 2 -> el 6 (parell mes proper)'
$t = Select-PortalFacana $portals '' '7'
AssertNear $t.X 421982.90 0.001 'sense carrer, 7 -> el 5'
# Un carrer que no hi es no ha de descartar-ho tot: es cau als portals de la parcel.la.
$t = Select-PortalFacana $portals 'AVINGUDA INVENTADA' '3'
AssertEq $t.Precisio 'facana' 'carrer desconegut: encara val el numero de la parcel.la'
Assert ($null -eq (Select-PortalFacana @() 'CADIS' '3')) 'sense portals -> null'
Assert ($null -eq (Select-PortalFacana $null 'CADIS' '3')) 'portals null -> null'
# Un sol portal i cap numero: es pot fer servir, pero marcat com a aproximat.
$unic = @([pscustomobject]@{ Numero=''; Via='CALLE CADIS'; X=421960.0; Y=4579500.0 })
$t = Select-PortalFacana $unic 'CADIS' ''
AssertEq $t.Precisio 'facana-aprox' 'un sol portal sense numero -> aproximat'
# Diversos portals sense numero i sense saber el numero: NO ens la juguem.
$dos = @(
    [pscustomobject]@{ Numero=''; Via=''; X=421960.0; Y=4579500.0 }
    [pscustomobject]@{ Numero=''; Via=''; X=421980.0; Y=4579520.0 }
)
Assert ($null -eq (Select-PortalFacana $dos '' '')) 'ambigu del tot -> null'
# DOS portals amb el MATEIX numero al mateix carrer: la tria es una moneda a
# l'aire i s'ha de dir. Passa de debo a la illa de Cadis, on n'hi ha dos amb
# l'1 i un d'ells cau al centre de la parcel.la.
$repetit = @(
    [pscustomobject]@{ Numero='1'; Via='CL CADIS'; X=422069.174; Y=4579449.952 }
    [pscustomobject]@{ Numero='1'; Via='CL CADIS'; X=421968.090; Y=4579505.550 }
    [pscustomobject]@{ Numero='3'; Via='CL CADIS'; X=422060.714; Y=4579461.182 }
)
$t = Select-PortalFacana $repetit 'CADIS' '1'
AssertEq $t.Precisio 'facana-dubtosa' 'dos portals amb el numero 1 -> dubtos'
$t = Select-PortalFacana $repetit 'CADIS' '3'
AssertEq $t.Precisio 'facana' 'i el que nomes hi es un cop, segueix sent fiable'

Write-Host "`n--- Zones (graella de 400 m ancorada a un origen FIX) ---"
# L'ancoratge es constant a proposit: si la graella sortis del minim de les
# dades, una activitat nova mes a l'oest desplacaria TOTES les zones i 'la zona
# C6' voldria dir una altra cosa que la setmana passada.
AssertEq (Get-ZonaDeCoord 421968.09 4579505.55) 'F2' 'la illa de Cadis/Huelva es la F2'
AssertEq (Get-ZonaDeCoord 423912.16 4578928.25) 'E7' 'Ctra. de l Hospitalet 147 es la E7'
AssertEq (Get-ZonaDeCoord 421200.0  4577200.0)  'A1' 'el canto de la graella es A1'
AssertEq (Get-ZonaDeCoord 421599.9  4577599.9)  'A1' 'i tot el quadre de 400 m tambe'
AssertEq (Get-ZonaDeCoord 421600.0  4577600.0)  'B2' 'el quadre seguent, en diagonal'
AssertEq (Get-ZonaDeCoord 421200.0  4587200.0)  'Z1'  'la fila 25 es la Z'
AssertEq (Get-ZonaDeCoord 421200.0  4587600.0)  'AA1' 'i passada la Z, AA (no es queda sense lletres)'

Assert (Test-CoordPlausible 421968.09 4579505.55) 'una coordenada de Cornella es plausible'
# El GIA 1009 (Quintana i Millas 9) porta X=423,37 Y=4578,81: les xifres bones
# dividides per mil. Si es cola, el mapa s'estira fins a l'Atlantic.
Assert (-not (Test-CoordPlausible 423.37 4578.81)) 'les xifres partides per mil, NO'
Assert (-not (Test-CoordPlausible 0 0))            'l origen, NO'
Assert (-not (Test-CoordPlausible 421968.09 12.5)) 'una Y impossible, NO'

$regsZ = @(
    [pscustomobject]@{ Id='1'; Rc='2295827DF2729E0011RQ'; Carrer='CADIS';  Numero='19'; UtmX=421968.09; UtmY=4579505.55 }
    [pscustomobject]@{ Id='2'; Rc='2295827DF2729E0008RQ'; Carrer='HUELVA'; Numero='6';  UtmX=421968.09; UtmY=4579505.55 }
    [pscustomobject]@{ Id='3'; Rc='2295827DF2729E0003XL'; Carrer='HUELVA'; Numero='16'; UtmX=421970.00; UtmY=4579500.00 }
    [pscustomobject]@{ Id='4'; Rc='4091106DF2749A0006XJ'; Carrer='HOSPITALET'; Numero='147'; UtmX=423912.16; UtmY=4578928.25 }
    [pscustomobject]@{ Id='5'; Rc='XXXX'; Carrer='ENLLOC'; Numero='1'; UtmX=423.37; UtmY=4578.81 }
)
$zones = @(Get-ZonesAmbActivitats $regsZ)
AssertEq $zones.Count 2 'dues zones (la impossible no compta)'
AssertEq $zones[0].Nom 'F2' 'primer la que en te mes'
AssertEq $zones[0].Comptador 3 'i en te tres'
AssertEq $zones[0].Carrers 'HUELVA / CADIS' 'el nom de la zona surt dels carrers, el mes repetit primer'
AssertEq $zones[1].Nom 'E7' 'i la segona zona'
AssertEq $zones[1].Comptador 1 'amb una activitat'
AssertEq @(Get-ZonesAmbActivitats @()).Count 0 'sense registres, cap zona'
AssertEq (Get-CarrersDominants @()) '' 'sense carrers, nom buit'
AssertEq (Get-CarrersDominants $regsZ 1) 'HUELVA' 'el carrer mes repetit de tots'

Write-Host "`n--- Get-UtmDistanceM ---"
AssertNear (Get-UtmDistanceM 0 0 3 4) 5 0.0001 'triangle 3-4-5'
AssertNear (Get-UtmDistanceM 421960 4579500 421960 4579500) 0 0.0001 'mateix punt -> 0'

Write-Host "`n--- Resolve-CoordEstabliment (guardia de distancia) ---"
$r = Resolve-CoordEstabliment $portals 'CADIS' '3' 421968.09 4579505.55
AssertEq $r.Precisio 'facana' 'un portal a prop s accepta'
AssertNear $r.X 421971.45 0.001 'i es fa servir la seva X'
# Un portal a 8 km NO es d'aquesta parcel.la: val mes un marcador imprecis que
# un marcador mentider.
$lluny = @([pscustomobject]@{ Numero='3'; Via='CALLE CADIS'; X=430000.0; Y=4579500.0 })
$r = Resolve-CoordEstabliment $lluny 'CADIS' '3' 421968.09 4579505.55
AssertEq $r.Precisio 'cadastre' 'un portal a 8 km es descarta'
AssertNear $r.X 421968.09 0.001 'i es conserva la coordenada de l Excel'
$r = Resolve-CoordEstabliment @() 'CADIS' '3' 421968.09 4579505.55
AssertEq $r.Precisio 'cadastre' 'sense portals -> coordenada de l Excel'


Write-Host "`n--- Build-CatastroAdUrl ---"
$url = Build-CatastroAdUrl '2295827DF2729E'
Assert ($url -match 'wfsAD')             'la URL apunta al servei d adreces'
Assert ($url -match '2295827DF2729E')    'porta la referencia cadastral'
Assert ($url -match '25831')             'demana les coordenades en EPSG:25831'
Assert ($url -notmatch '\{0\}')          'la plantilla queda substituida'

Write-Host "`n--- Test-GeoCacheEntryValida ---"
$ara = [datetime]'2026-08-19T10:00:00'
$unPortal = @([pscustomobject]@{ Numero='1'; Via='X'; X=1.0; Y=2.0 })
$fresca  = [pscustomobject]@{ Data = '2026-08-01T10:00:00'; Portals = $unPortal }
$vella   = [pscustomobject]@{ Data = '2024-01-01T10:00:00'; Portals = $unPortal }
$buidaOk = [pscustomobject]@{ Data = '2026-08-10T10:00:00'; Portals = @() }
$buidaKo = [pscustomobject]@{ Data = '2026-05-01T10:00:00'; Portals = @() }
Assert (Test-GeoCacheEntryValida $fresca $ara)          'entrada recent amb portals: val'
Assert (-not (Test-GeoCacheEntryValida $vella $ara))    'entrada de fa dos anys: caducada'
Assert (Test-GeoCacheEntryValida $buidaOk $ara)         'entrada buida recent: val'
Assert (-not (Test-GeoCacheEntryValida $buidaKo $ara))  'entrada buida de fa mesos: es torna a provar'
Assert (-not (Test-GeoCacheEntryValida $null $ara))     'null: no val'
Assert (-not (Test-GeoCacheEntryValida ([pscustomobject]@{ Data='ahir'; Portals=@() }) $ara)) 'data illegible: no val'
Assert (-not (Test-GeoCacheEntryValida ([pscustomobject]@{ Data='2027-01-01T00:00:00'; Portals=$unPortal }) $ara)) 'data del futur: no val'

Write-Host "`n--- Get-ClauCoord / Get-RegistresApilats / Get-RefcatsAConsultar ---"
AssertEq (Get-ClauCoord 421968.09 4579505.55) '421968.09|4579505.55' 'clau amb 2 decimals'
AssertEq (Get-ClauCoord 421968.094 4579505.551) (Get-ClauCoord 421968.09 4579505.55) 'arrodoneix al centimetre'
AssertEq (Get-ClauCoord 421968 4579505) '421968.00|4579505.00' 'sempre amb 2 decimals (punt, no coma)'

# Tres activitats al mateix punt, dues a un altre, i una de sola.
$recs = @(
    [pscustomobject]@{ Id='1'; Rc='2295827DF2729E0011RQ'; Carrer='CADIS';  Numero='19'; UtmX=421968.09; UtmY=4579505.55; Adreca='C CADIS 19';  Activitat='A'; Titular='BAR EL RACO SL'; AdrecaTitular='AV PAISOS CATALANS 5, Esc. B, Pl. 2, Pt. 1' }
    [pscustomobject]@{ Id='2'; Rc='2295827DF2729E0008RQ'; Carrer='HUELVA'; Numero='6';  UtmX=421968.09; UtmY=4579505.55; Adreca='C HUELVA 6';  Activitat='B' }
    [pscustomobject]@{ Id='3'; Rc='2295827DF2729E0003XL'; Carrer='HUELVA'; Numero='16'; UtmX=421968.09; UtmY=4579505.55; Adreca='C HUELVA 16'; Activitat='C' }
    [pscustomobject]@{ Id='4'; Rc='3085213DF2738E0116ZL'; Carrer='FERROCARRILS CATALANS'; Numero='177'; UtmX=422811.94; UtmY=4578281.76; Adreca='PG FC 177'; Activitat='D' }
    [pscustomobject]@{ Id='5'; Rc='3085213DF2738E0283QX'; Carrer='FERROCARRILS CATALANS'; Numero='117'; UtmX=422811.94; UtmY=4578281.76; Adreca='PG FC 117'; Activitat='E' }
    [pscustomobject]@{ Id='6'; Rc='2895225DF2729F0001XE'; Carrer='DOCTOR FERRAN'; Numero='13'; UtmX=422689.00; UtmY=4579272.54; Adreca='C DR FERRAN 13'; Activitat='F' }
)
$apilats = @(Get-RegistresApilats $recs)
AssertEq $apilats.Count 5 'els apilats son 5 (3 + 2); el que va sol queda fora'
AssertEq (($apilats | ForEach-Object { $_.Id }) -join ',') '1,2,3,4,5' 'i conserven l ordre d entrada'
AssertEq @(Get-RegistresApilats @()).Count 0 'llista buida -> buida'
$soles = @([pscustomobject]@{ Id='9'; Rc='X'; UtmX=1.0; UtmY=2.0 })
AssertEq @(Get-RegistresApilats $soles).Count 0 'una sola activitat mai esta apilada'

$refcats = @(Get-RefcatsAConsultar $recs)
AssertEq $refcats.Count 3 'les 6 activitats son de 3 parcel.les'
AssertEq ($refcats -join ',') '2295827DF2729E,2895225DF2729F,3085213DF2738E' 'parcel.les uniques i ordenades'
$senseRc = @([pscustomobject]@{ Id='9'; Rc=''; UtmX=1.0; UtmY=2.0 })
AssertEq @(Get-RefcatsAConsultar $senseRc).Count 0 'sense referencia cadastral no es consulta res'

Write-Host "`n--- New-ItemCoordenades ---"
$it = New-ItemCoordenades $recs[0] $portals
AssertEq $it.Id '1' 'conserva l ID'
AssertEq $it.Zona 'F2' 'i porta la seva zona (per al mapa i per a l Excel)'
AssertEq $it.Precisio 'facana-aprox' 'Cadis 19 no hi es: agafa el portal senar mes proper'
AssertNear $it.XExcel  421968.09 0.001 'la coordenada de l Excel es conserva intacta'
AssertNear $it.XFacana 421982.90 0.001 'i la nova es la del portal'
# Les dues coordenades han de venir tambe en graus, per al mapa.
AssertNear $it.LatExcel  41.363279 0.000001 'lat de l Excel (contrastada amb la inversa de Convert-UtmToLatLon)'
AssertNear $it.LonExcel  2.067034  0.000001 'lon de l Excel'
Assert ($it.LatFacana -ne $it.LatExcel) 'la lat de facana es diferent de la de l Excel'
AssertEq $it.Titular 'BAR EL RACO SL' 'porta el titular (la rao social)'
# EL PUNT DEL CADASTRE i "ja corregida" (l'Excel ja no hi es).
AssertEq "$($null -eq $it.Cadastre)|$($it.Corregida)" 'True|False' 'sense el punt del Cadastre: no se sap, no es corregida'
$itIgual = New-ItemCoordenades $recs[0] $portals @(421968.39, 4579505.55)
AssertEq "$($itIgual.Corregida)|$([math]::Round($itIgual.DistCadastre, 2))" 'False|0.3' 'a 0,3 m del punt del Cadastre: no corregida (la tolerancia es d 1 m)'
$itCor = New-ItemCoordenades $recs[0] $portals @(421988.09, 4579505.55)
AssertEq "$($itCor.Corregida)|$([math]::Round($itCor.DistCadastre, 1))" 'True|20' 'a 20 m: ja corregida'
Assert ($itCor.Cadastre.Lat -gt 41 -and $itCor.Cadastre.Lon -gt 2) 'i porta el punt del Cadastre en graus, per al mapa'

Write-Host "`n--- Get-RegistresPerAbast (el filtre de la tria de zones) ---"
AssertEq (@(Get-RegistresPerAbast $recs 'apilades' | ForEach-Object { $_.Id }) -join ',') '1,2,3,4,5' 'apilades: les que comparteixen punt'
AssertEq (@(Get-RegistresPerAbast $recs 'noapilades' | ForEach-Object { $_.Id }) -join ',') '6' 'no apilades: la resta'
AssertEq @(Get-RegistresPerAbast $recs 'totes').Count 6 'totes'
AssertEq @(Get-RegistresPerAbast @() 'noapilades').Count 0 'cap registre: cap'
AssertEq (New-ItemCoordenades $recs[1] @()).Titular '' 'sense titular, buit (no peta)'

Write-Host "`n--- Get-ColumnaTitular (la rao social, per al mapa) ---"
AssertEq (Get-ColumnaTitular @('ID Activitat', 'Rao social', 'Rao social mail')) 2 'pel nom exacte'
AssertEq (Get-ColumnaTitular @('ID Activitat', ('Ra' + [char]0x00F3 + ' social'))) 2 'amb accent'
AssertEq (Get-ColumnaTitular @('ID', 'Rao soc. mail', 'Rao soc. Mobil', 'Rao soc. nom')) 4 'sense el nom exacte: la que no es el correu ni el mobil'
AssertEq (Get-ColumnaTitular @('a','b','c','d','e','f','g','h','i','Rao')) 0 'mai per posicio: la 10 ja no hi fa res'
AssertEq (Get-ColumnaTitular @('a','b','c')) 0 'cap: 0 (el mapa surt sense titular)'
# L'adreca del titular porta columnes "Rao soc. ...": cap no es el nom.
$capRao = @('ID Activitat', 'Rao soc. Tipus via', 'Rao soc. Carrer', ('Ra' + [char]0x00F3 + ' soc. N' + [char]0x00FA + 'mero'), 'Rao soc. Escala', 'Rao soc. Pis', 'Rao soc. Porta', 'h', 'i', ('Ra' + [char]0x00F3 + ' soc. Nom'))
AssertEq (Get-ColumnaTitular $capRao) 10 'amb l adreca del titular al davant: el nom, no "Rao soc. Tipus via"'
AssertEq (Get-ColumnaTitular @('ID', 'Rao soc. Carrer', 'Rao soc. Nom')) 3 'sigui on sigui, la que no es adreca'

Write-Host "`n--- Format-AdrecaSencera (tota l'adreca) ---"
AssertEq (Format-AdrecaSencera 'C CADIS 19' '' '1' '2' '3') 'C CADIS 19, Esc. 1, Pl. 2, Pt. 3' 'carrer i numero, i escala, pis i porta'
AssertEq (Format-AdrecaSencera 'C CADIS 19' 'B' '' '' '') 'C CADIS 19, Bl. B' 'amb el bloc'
AssertEq (Format-AdrecaSencera 'C CADIS 19' '' '' '' '') 'C CADIS 19' 'sense res mes, com abans'
AssertEq (Format-AdrecaSencera '' '' '' 'BX' '') 'Pl. BX' 'sense carrer, el que hi hagi'
# Sense portals, el punt verd ha de coincidir EXACTAMENT amb el vermell: aixi
# al mapa surt a sobre i l'usuari el pot arrossegar on toqui.
$itSense = New-ItemCoordenades $recs[5] @()
AssertEq $itSense.Precisio 'cadastre' 'sense portals -> cadastre'
AssertNear $itSense.XFacana $itSense.XExcel 0.0000001 'el verd comenca sobre el vermell (X)'
AssertNear $itSense.YFacana $itSense.YExcel 0.0000001 'el verd comenca sobre el vermell (Y)'
AssertNear $itSense.LatFacana $itSense.LatExcel 0.0000001 'i tambe en graus'

Write-Host "`n--- Get-ResumPrecisio ---"
$resum = Get-ResumPrecisio @($it, $itSense, $it)
AssertEq $resum['facana-aprox']   2 'compta els aproximats'
AssertEq $resum['cadastre']       1 'compta els que es queden al cadastre'
AssertEq $resum['facana']         0 'i els exactes, encara que siguin zero'
AssertEq $resum['facana-dubtosa'] 0 'i els dubtosos'

Write-Host "`n--- Build-CoordenadesHtml ---"
$items = @($it, $itSense)
$portalsMapa = @(
    [pscustomobject]@{ Numero='19'; Via='CL CADIS';  Lat=41.36537; Lon=2.06765 }
    [pscustomobject]@{ Numero='6';  Via='CL HUELVA'; Lat=41.36452; Lon=2.06780 }
)
$html = Build-CoordenadesHtml $items 'Base de dades: 2026-08-18 ACTIVITATS.xls' 'F2 (apilades)' '2026-08-18 ACTIVITATS.xls' $portalsMapa
Assert ($html -match 'leaflet')                 'inclou Leaflet'
Assert ($html -match '"id":"1"')                'inclou l ID de l activitat'
Assert ($html -match '"titular":"BAR EL RACO SL"') 'inclou el titular'
Assert ($html -match '"adt":"AV PAISOS CATALANS 5, Esc. B, Pl. 2, Pt. 1"') 'i l adreca del titular'
Assert ($html.Contains('var FILTRE_INICIAL = "tots";')) 'per defecte el mapa s obre amb tots els punts'
$htmlCor = Build-CoordenadesHtml @($itCor) 'db' 'abast' 'font.xls' @() 'avis'
Assert ($htmlCor.Contains('var FILTRE_INICIAL = "avis";')) 'amb "nomes per revisar", s obre amb aquell filtre'
Assert ($html.Contains('var TRIA = null;')) 'sense "triar-les al planol", cap graella al mapa'
$htmlTria = Build-CoordenadesHtml $items 'db' 'abast' 'font.xls' @() 'tots' $true @('C2', 'D3')
Assert ($htmlTria.Contains(('var TRIA = {"x0":' + $CoordZonaX0 + ',"y0":' + $CoordZonaY0 + ',"m":' + $CoordZonaMetres + ',"inicials":["C2","D3"]};'))) 'triar-les al planol: la graella amb el MATEIX origen i mida que Get-ZonaDeCoord, i les zones ja marcades'
$htmlTria1 = Build-CoordenadesHtml $items 'db' 'abast' 'font.xls' @() 'tots' $true @('C2')
Assert ($htmlTria1.Contains('"inicials":["C2"]')) 'una sola zona marcada: segueix sent una llista'
Assert ($htmlCor -match '"xc":[0-9.]+,"yc":[0-9.]+') 'una corregida porta el punt del Cadastre en METRES (per tornar-hi sense reprojectar)'
Assert ($htmlCor -match '"cor":1' -and $htmlCor -match '"dc":20' -and $htmlCor -match '"latc":41\.') 'la ja corregida porta el punt del Cadastre i la distancia'
Assert ($html -match '"latc":null' -and $html -match '"cor":0') 'sense punt del Cadastre: null, i no corregida'
Assert ($html -match '421968\.09')              'inclou la coordenada de l Excel'
Assert ($html -match '421982\.9')               'inclou la coordenada de facana'
Assert ($html -match 'baixaExcel')              'inclou el boto de baixar l Excel'
Assert ($html -match 'draggable: true')         'el punt verd es pot arrossegar'
Assert ($html -match 'latLonToUtm31')           'inclou la projeccio per als punts moguts'
Assert ($html -match 'localStorage')            'les correccions es recorden al navegador'
Assert ($html -match 'validaVisibles')          'hi ha el boto de validar tot el que es veu'
Assert ($html -match 'ZOOM_NUMS')               'els numeros de portal tenen llindar de zoom'
Assert ($html -match 'chkNums')                 'i una casella per apagar-los'
Assert ($html -match '"zona":"F2"')             'cada activitat porta la seva zona al JSON'
# Els portals han d'arribar a la pagina amb el seu numero: son el que et deixa
# dir si un punt esta ben posat.
Assert ($html -match 'var PORTALS = (\[.*?\]);') 'hi ha la llista de portals'
$jsonP = $Matches[1]
$parsedP = $null
try { $parsedP = $jsonP | ConvertFrom-Json } catch { $parsedP = $null }
Assert ($null -ne $parsedP) 'el JSON dels portals es valid'
AssertEq @($parsedP).Count 2 'hi son els dos portals'
AssertEq $parsedP[0].n '19' 'amb el seu numero'
Assert ($html -match 'ACTIVITATS\.xls')         'inclou el nom de la base de dades'
Assert ($html -match '<meta charset="utf-8">')  'declara la codificacio'
# El JSON que s'incrusta ha de ser valid: si no, la pagina no arrenca.
Assert ($html -match 'var ITEMS   = (\[.*?\]);') 'hi ha la llista d items'
$json = $Matches[1]
$parsed = $null
try { $parsed = $json | ConvertFrom-Json } catch { $parsed = $null }
Assert ($null -ne $parsed) 'el JSON incrustat es valid'
AssertEq @($parsed).Count 2 'hi son les dues activitats'
AssertEq $parsed[0].prec 'facana-aprox' 'el JSON porta la precisio'
# AMB UNA SOLA ACTIVITAT. Aquesta es la prova que fallava de debo: el guard
# mirava el NOMBRE d'elements donant per fet que ConvertTo-Json en desembolcalla
# un de sol, i en el PowerShell de l'usuari NO ho fa -- sortia [[{...}]] i la
# pagina no arrencava. Ara es mira la SORTIDA, que es el que compta, i tant se
# val com es comporti cada versio. Amb zones petites, aixo passara sovint.
$html1 = Build-CoordenadesHtml @($it) 'db' 'abast' 'font.xls' @()
Assert ($html1 -match 'var ITEMS   = \[\{') 'amb un sol item, el JSON segueix sent una llista'
Assert ($html1 -notmatch 'var ITEMS   = \[\[') 'i NO queda embolcallat dues vegades'
# I sense cap activitat, la pagina no ha de petar.
$html0 = Build-CoordenadesHtml @() 'db' 'abast' 'font.xls' @()
Assert ($html0 -match 'var PORTALS = \[\];') 'sense portals, llista buida'
Assert ($html0 -match 'var ITEMS   = \[\];') 'sense activitats, llista buida'

Write-Host "`n--- La plantilla del mapa (CoordenadesMapa.html) ---"
# L'HTML del mapa viu en un fitxer a part i es llegeix en UTF-8 explicit. Si es
# llegis com a ANSI (el que fa el 5.1 si no se li diu res), els accents sortirien
# com 'Ã '. 'repàs' es a la plantilla i no a cap dada.
Assert ($html.Contains('Esborrar el meu rep' + [char]0x00E0 + 's')) 'la plantilla es llegeix en UTF-8 (accents intactes)'
Assert (-not $html.Contains('{{')) 'no queda cap marca {{...}} sense omplir'
Assert ($html.TrimEnd().EndsWith('</html>')) 'la pagina acaba amb </html>'

# Una sola passada: un valor que porta el text d'una marca NO s'ha de tornar a
# substituir (el nom de la base ve de l'Excel i podria portar qualsevol cosa).
$exp = Expand-PlantillaHtml 'A={{a}} B={{b}}' @{ a = '{{b}}'; b = 'x' }
AssertEq $exp 'A={{b}} B=x' 'Expand-PlantillaHtml: una sola passada'
AssertEq (Expand-PlantillaHtml 'sense marques' @{}) 'sense marques' 'sense marques, el text tal qual'
$petat = $false
try { [void](Expand-PlantillaHtml 'x {{falta}}' @{}) } catch { $petat = $true }
Assert $petat 'una marca sense valor llança (una pagina amb {{...}} a la vista no surt mai)'

# Un '</script>' a les dades tancaria l'etiqueta <script> i la pagina no
# arrencaria. Al JSON ha d'anar com '<\/', que es el mateix caracter.
$itTrampa = New-ItemCoordenades $recs[5] @()
$itTrampa.Adreca = 'C/ Falsa 1 </script><b>'
$htmlT = Build-CoordenadesHtml @($itTrampa) 'db' 'abast' 'font.xls' @()
Assert ($htmlT -match 'var ITEMS   = (\[.*?\]);') 'amb </script> a les dades, hi ha la llista d items'
$parsedT = $null
try { $parsedT = $Matches[1] | ConvertFrom-Json } catch { $parsedT = $null }
Assert ($null -ne $parsedT) 'i el JSON segueix sent valid'
AssertEq @($parsedT)[0].adreca 'C/ Falsa 1 </script><b>' 'amb l adreca intacta un cop llegida'
AssertEq ([regex]::Matches($htmlT, '</script>').Count) ([regex]::Matches($html0, '</script>').Count) 'cap </script> de mes a la pagina'

Write-Host "`n--- Cadastre.ps1: el bucle comu (memoria cau, fallades, Cancel.lar) ---"
# Un servei FALS i una carpeta temporal: es prova el bucle de debo sense xarxa.
# Les funcions es redefineixen dins d'aquest script, que es on es busquen.
$tmpCad = Join-Path ([System.IO.Path]::GetTempPath()) ('cad-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tmpCad -Force | Out-Null
$Script:CadCrides = New-Object System.Collections.ArrayList
$Script:CadRespostes = @{}
function Get-CacheCadastrePath([string]$fitxer) { return (Join-Path $tmpCad $fitxer) }
function Invoke-CadastreGet([string]$url) {
    [void]$Script:CadCrides.Add($url)
    foreach ($k in @($Script:CadRespostes.Keys)) { if ($url.Contains($k)) { return $Script:CadRespostes[$k] } }
    return $null
}
try {
    $Script:CadRespostes['2295827DF2729E'] = $fixture        # cinc portals
    $Script:CadRespostes['1111111DF1111A'] = '<buit/>'      # resposta sense cap portal
    $pp = Get-PortalsPerParcelles @('2295827DF2729E', '1111111DF1111A', '9999999DF9999Z')
    AssertEq @($pp['2295827DF2729E']).Count 5 'portals: la parcel.la amb cinc portals en porta cinc'
    AssertEq @($pp['1111111DF1111A']).Count 0 'portals: resposta sense portals -> llista BUIDA (no @($null))'
    AssertEq @($pp['9999999DF9999Z']).Count 0 'portals: servei caigut -> llista buida, i no peta'
    $cacheJs = Get-Content -LiteralPath (Join-Path $tmpCad 'portals.json') -Raw | ConvertFrom-Json
    Assert ($null -ne $cacheJs.Parcelles.'2295827DF2729E') 'portals.json: mateix format de sempre (Parcelles / Portals)'
    Assert ($null -eq $cacheJs.Parcelles.PSObject.Properties['9999999DF9999Z']) 'una consulta FALLADA no s escriu a la memoria cau'
    $Script:CadCrides.Clear()
    $pp2 = Get-PortalsPerParcelles @('2295827DF2729E', '1111111DF1111A')
    AssertEq $Script:CadCrides.Count 0 'la segona vegada surt tot de la memoria cau: cap consulta'
    AssertEq @($pp2['2295827DF2729E']).Count 5 'i amb els mateixos portals'
    AssertEq ([string]@($pp2['2295827DF2729E'])[0].Numero) ([string]@($pp['2295827DF2729E'])[0].Numero) 'llegits de la memoria cau, iguals'
    # Cancel.lar: el bloc de progres torna $false a la segona clau.
    $Script:CadCrides.Clear()
    $talla = { param($f, $t, $k) return ($f -lt 2) }
    $pp3 = Get-PortalsPerParcelles @('5555555DF5555A', '6666666DF6666A', '7777777DF7777A') $talla
    AssertEq "$($pp3.Count)|$($Script:CadCrides.Count)" '1|1' 'Cancel.lar atura el bucle: nomes s ha fet la primera'
    # Terminis: una entrada amb resultat val un any; una de buida, trenta dies.
    $araC = [datetime]'2026-10-05T10:00:00'
    AssertEq (Test-CacheCadastreValida ([pscustomobject]@{ Data = '2026-01-01T00:00:00'; G = @(1) }) $araC 'G' 365 30) $true 'amb resultat, de fa 9 mesos: val'
    AssertEq (Test-CacheCadastreValida ([pscustomobject]@{ Data = '2026-08-01T00:00:00'; G = $null }) $araC 'G' 365 30) $false 'sense resultat, de fa 2 mesos: es torna a provar'
    AssertEq (Test-CacheCadastreValida ([pscustomobject]@{ Data = '2026-09-20T00:00:00'; G = $null }) $araC 'G' 365 30) $true 'sense resultat, de fa 15 dies: val'
} catch {
    Assert $false ("Cadastre.ps1: una excepcio s'ha escapat del bloc de proves -> " + $_.Exception.Message)
} finally {
    Remove-Item -LiteralPath $tmpCad -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host "`n--- Get-IdDeCella ---\"
AssertEq (Get-IdDeCella ([double]101)) '101' 'un numero de l Excel (101.0) -> 101, sense decimals'
AssertEq (Get-IdDeCella ' 7 ') '7' 'un text, retallat'
AssertEq (Get-IdDeCella $null) '' 'una cel.la buida -> cadena buida'

Write-Host "`n--- L'Excel per importar: llegir el repas (Read-RepasXlsx) ---"
# Dos fitxers que han de donar EXACTAMENT el mateix: el que es baixa del mapa
# (ZIP sense comprimir, textos inline) i el mateix desat de nou com ho fa l'Excel
# (deflate, sharedStrings.xml i la fulla amb un altre nom intern). Els va generar
# la prova del navegador (tests/navegador, COORD_DESA_FIXTURES).
$dirDades = Join-Path $PSScriptRoot 'dades'
$repasNav = @(Read-RepasXlsx (Join-Path $dirDades 'repas-navegador.xlsx'))
$repasXl  = @(Read-RepasXlsx (Join-Path $dirDades 'repas-desat-excel.xlsx'))
AssertEq $repasNav.Count 3 'el repas del mapa: capcalera + 2 activitats'
AssertEq $repasNav[0].Cells[0] 'ID GIA' 'la primera columna es l ID GIA'
AssertEq $repasNav[0].Cells[10] 'Base de dades' 'i l ultima, la base de dades'
AssertEq $repasNav[2].Cells[6] ([double]421946.53) 'les coordenades arriben com a numero'
AssertEq ($repasXl | ForEach-Object { ($_.Cells | ForEach-Object { [string]$_ }) -join '|' }) `
         ($repasNav | ForEach-Object { ($_.Cells | ForEach-Object { [string]$_ }) -join '|' }) `
         'el mateix fitxer desat amb l Excel (deflate + sharedStrings) es llegeix igual'
AssertEq (_XlsxColumna 'A1') 0 '_XlsxColumna: A -> 0'
AssertEq (_XlsxColumna 'K12') 10 '_XlsxColumna: K -> 10'
AssertEq (_XlsxColumna 'AA3') 26 '_XlsxColumna: AA -> 26'

Write-Host "`n--- Get-CorreccionsDelRepas ---"
$corr = Get-CorreccionsDelRepas $repasNav '2026-08-18 ACTIVITATS.xls'
AssertEq (@($corr.PerId.Keys) | Sort-Object) @('101', '102') 'les dues activitats repassades canvien de coordenada'
AssertNear $corr.PerId['102'].XNova 421946.53 0.001 'amb la coordenada nova'
AssertNear $corr.PerId['102'].XVella 421968.09 0.001 'i la que hi havia a l Excel quan es va repassar'
$corrAltra = Get-CorreccionsDelRepas $repasNav '2026-10-01 ACTIVITATS.xls'
AssertEq "$($corrAltra.PerId.Count)|$($corrAltra.AltraBase)|$(@($corrAltra.Bases) -join ',')" '0|2|2026-08-18 ACTIVITATS.xls' `
         'un repas d una ALTRA base no s aplica, i diu de quina es'
# Files fetes a ma: validada sense moure, sense coordenada, i un fitxer d'abans
# de la columna 'Base de dades' (no se sap de quina base es: s'accepta).
$fet = @(
    [pscustomobject]@{ Cells = @('ID GIA', 'UTM X (Excel)', 'UTM Y (Excel)', 'UTM X (nova)', 'UTM Y (nova)') }
    [pscustomobject]@{ Cells = @([double]201, [double]421968.09, [double]4578100.5, [double]421968.09, [double]4578100.5) }
    [pscustomobject]@{ Cells = @('202', [double]421968.09, [double]4578100.5, $null, $null) }
    [pscustomobject]@{ Cells = @('203', [double]421968.09, [double]4578100.5, '421990,10', '4578111,20') }
    [pscustomobject]@{ Cells = @('204', $null, $null, [double]423.37, [double]4578.81) }
)
$corrFet = Get-CorreccionsDelRepas $fet 'qualsevol.xls'
AssertEq "$($corrFet.SenseCanvi)|$($corrFet.Invalides)" '1|2' 'validada sense moure no es canvi; sense coordenada o impossible, invalida'
AssertEq (@($corrFet.PerId.Keys) -join ',') '203' 'sense la columna de la base, s accepta (fitxers d abans)'
AssertNear $corrFet.PerId['203'].XNova 421990.10 0.001 'i una coordenada escrita a ma amb coma tambe es llegeix'
# PER REVISAR: una fila nomes marcada (sense coordenada nova) no es correccio ni
# invalida; una de validada I marcada es corregeix com sempre.
$fetR = @(
    [pscustomobject]@{ Cells = @('ID GIA', 'UTM X (Excel)', 'UTM Y (Excel)', 'UTM X (nova)', 'UTM Y (nova)', 'Per revisar') }
    [pscustomobject]@{ Cells = @('301', [double]421968.09, [double]4578100.5, $null, $null, 'punt estrany') }
    [pscustomobject]@{ Cells = @('302', [double]421968.09, [double]4578100.5, [double]421990.1, [double]4578111.2, 'Si') }
    [pscustomobject]@{ Cells = @('303', [double]421968.09, [double]4578100.5, $null, $null, '') }
)
$corrR = Get-CorreccionsDelRepas $fetR 'qualsevol.xls'
AssertEq "$(@($corrR.PerId.Keys) -join ',')|$($corrR.PerRevisar)|$($corrR.Invalides)" '302|2|1' 'per revisar: nomes la validada es corregeix; la nomes marcada no es invalida (la buida si)'
$petat = $false
try { [void](Get-CorreccionsDelRepas @([pscustomobject]@{ Cells = @('Nom', 'Cognom') }) 'x.xls') } catch { $petat = $_.Exception.Message.Contains('ID GIA') }
Assert $petat 'un Excel que no es un repas: llança dient quines columnes hi falten'

Write-Host "`n--- Format-CoordComOriginal: el mateix TIPUS que hi havia a la base ---"
AssertEq (Format-CoordComOriginal ([double]421968.09) 421946.531) ([double]421946.53) 'numero -> numero, a 2 decimals'
AssertEq (Format-CoordComOriginal '421968,09' 421946.5) "'421946,50" 'text amb coma -> text amb coma (i l apostrof perque l Excel no el converteixi)'
AssertEq (Format-CoordComOriginal '421968.09' 421946.5) "'421946.50" 'text amb punt -> text amb punt'

Write-Host "`n--- Get-EscripturesCoordenades: quines cel.les de la base s'escriuen ---"
$mat = [Array]::CreateInstance([object], @(7, 4), @(1, 1))
$capB = @('ID Activitat', 'Nom', 'UTM X', 'UTM Y')
for ($c = 1; $c -le 4; $c++) { $mat[1, $c] = $capB[$c - 1] }
$filesB = @(
    @([double]101, 'A', [double]421968.09, [double]4578100.5),     # numeros, com quan es va repassar
    @('102', 'B', '421968,09', '4578100,50'),                       # text amb coma
    @('103', 'C', [double]422500, [double]4578000),                 # la base ja ha canviat
    @('105', 'E', [double]421000, [double]4577000),                 # no es al repas
    @($null, '', $null, $null),                                     # fila buida
    @('106', 'F', [double]421968.09, [double]4578100.5)             # al repas sense coordenada vella
)
for ($i = 0; $i -lt $filesB.Count; $i++) { for ($c = 1; $c -le 4; $c++) { $mat[($i + 2), $c] = $filesB[$i][$c - 1] } }
$perIdB = @{
    '101' = [pscustomobject]@{ XNova = 422008.09; YNova = 4578125.5; XVella = 421968.09; YVella = 4578100.5 }
    '102' = [pscustomobject]@{ XNova = 421946.53; YNova = 4578110.4; XVella = 421968.09; YVella = 4578100.5 }
    '103' = [pscustomobject]@{ XNova = 421900;    YNova = 4578000;   XVella = 421968.09; YVella = 4578100.5 }
    '104' = [pscustomobject]@{ XNova = 421900;    YNova = 4578000;   XVella = 421968.09; YVella = 4578100.5 }
    '106' = [pscustomobject]@{ XNova = 421970;    YNova = 4578101;   XVella = $null;     YVella = $null }
}
$pla = Get-EscripturesCoordenades $mat 7 $capB $perIdB
AssertEq (@($pla.Aplicades) -join ',') '101,102,106' 's apliquen les que encara tenen la coordenada de quan es van repassar (i les que no en porten)'
AssertEq (@($pla.JaCanviades) -join ',') '103' 'la que a la base ja te una altra coordenada NO es toca'
AssertEq (@($pla.NoTrobades) -join ',') '104' 'i la que no es a la base es diu'
AssertEq (@($pla.Escriptures | ForEach-Object { "$($_.Fila),$($_.Col)=$($_.Valor)" }) -join ' ') `
         "2,3=422008.09 2,4=4578125.5 3,3='421946,53 3,4='4578110,40 7,3=421970 7,4=4578101" `
         'escriu NOMES les cel.les UTM X i UTM Y d aquelles files, amb el tipus que tenien'
$petatB = $false
try { [void](Get-EscripturesCoordenades $mat 7 @('ID Activitat', 'Nom', 'X', 'Y') $perIdB) } catch { $petatB = $true }
Assert $petatB 'si la base no te les columnes UTM X / UTM Y, llança (no escriu a cegues)'

Write-Host "`n--- Get-NomExcelImportar ---"
AssertEq (Get-NomExcelImportar '2026-08-18 ACTIVITATS.xls' ([datetime]'2026-10-05T10:30:00')) `
         '2026-08-18 ACTIVITATS - coordenades corregides 2026-10-05 1030.xls' 'el mateix nom i la mateixa extensio, amb l afegit'

Write-Host "`n--- L'Excel, pel NOM de les columnes ---"
. (Join-Path $PSScriptRoot 'columnes-barrejades.ps1')
Test-ColumnesBarrejades 'Coordenades' { param($f) Read-CoordenadesFromExcel $f } 'BAR PROVA SL'

exit (Write-TestSummary 'RESULTAT')
