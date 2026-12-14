# Notes per a Claude (mantenir entre sessions)

## LLEGEIX AIXO PRIMER: hi ha documents a part

Aquest fitxer s'havia fet de **2.750 linies** i ja no es podia llegir sencer, que
es justament el que el feia inutil. Les tres histories mes llargues -i son
llargues perque cada una recull diverses rondes de diagnostic amb l'usuari, amb
hipotesis ja descartades- viuen ara a part:

| Abans de tocar... | Llegeix |
|---|---|
| `suport/PdfSignar.ps1`, `suport/PdfCms.ps1` (Word a PDF, AutoFirma, la validesa de la signatura) | **`suport/documentacio/signatura-pdf.md`** |
| `suport/Llicencia*.ps1` (Dades, Blocs, Pantalles i l'assistent), `LlicenciaDb.ps1`, `ModTrans.ps1`, `ESTRUCTURALS/LLIC.json` | **`suport/documentacio/llicencia.md`** |
| `suport/rutes/` (rutes, coordenades, el Plànol activitats, el planol public de precintades) | **`suport/documentacio/rutes-i-mapes.md`** |
| Posar el mobil en marxa (Drive, EmailJS, GitHub Pages) | **`suport/documentacio/DESPLEGAMENT-MOBIL.md`** |
| Provar el programa al PC despres d'una tanda de canvis | **`suport/documentacio/provar-al-pc.md`** (porta un prompt per enganxar) |
| `Seguiment.ps1`, `SeguimentGia.ps1`, `EnviarCorreu.ps1`, `CorreuVia.ps1` (EmailJS / Outlook), `Informes.ps1`, `InformesClassificacio.ps1`, `InformesEscaneig.ps1` (base d'informes), `ControlsPeriodics.ps1` (+ `ControlsPeriodicsAutomatic.ps1`), `ExcelErrors*.ps1`, `PlaVerificacio*.ps1`, `EditorCatalegs.ps1`, `Recordatoris.ps1`, `Contactes*.ps1` i `PdfText.ps1` (el repàs de contactes) | **`suport/documentacio/eines.md`** |
| El mapa de mòduls, qui depèn de qui i les simplificacions pendents | **`suport/documentacio/arquitectura.md`** |
| Revisar i simplificar l'arquitectura (quan el programa hagi crescut) | **`suport/documentacio/revisio-arquitectura.md`** (prompt per enganxar) |
| Millorar l'eina «Coordenades» (fiabilitat, no perdre el repàs, repàs més ràpid) | **`suport/documentacio/millorar-coordenades.md`** (prompt per enganxar) |

**No hi son per estalviar espai, hi son perque es llegeixin.** Si toques un
d'aquells fitxers sense llegir el seu document, et trobaras reproduint una cosa
que ja es va provar i descartar: la signatura en porta SIS rondes, i Llicencia,
tres informes que resulta que son el mateix document.

El que queda aqui es el que val per a TOT el projecte: com executar les proves,
les trampes del llenguatge, `local/` i la privadesa, l'arquitectura, i les
lliçons que no son de cap modul concret.

## LES REGLES D'ARQUITECTURA (i com es fan complir)

Surten d'un repàs sencer del projecte i de les coses que s'hi van trobar. **No
són preferències d'estil: cada una ve d'un defecte real que hi havia**, i la
majoria tenen un *guard* a la suite que les vigila. Si escrius codi nou aquí,
segueix-les; si en trobes una que no es compleix, és un defecte, no una
excepció.

### 1. Una cosa, un sol lloc — i si n'hi ha dues, compara-les

La lliçó de tot el repàs: **quan una cosa està escrita dues vegades, les dues
còpies ja han divergit**, i les diferències no són variants volgudes sinó
defectes. Va passar amb tot el que es va mirar:

- Els textos del correu (tres còpies) → **el JSON ja tenia un enllaç que les
  altres dues havien perdut**.
- Set lectors de l'Excel → **tres deixaven un `EXCEL.EXE` orfe** i no
  comprovaven el `$null`.
- Cinc obertures del Word → **tres es deixaven l'`AutomationSecurity`**, que és
  el que evita la Vista protegida a la unitat de xarxa.
- Dues funcions d'HTML del correu → en unificar-les va sortir que **dos URLs a
  la mateixa línia es destrossaven**.

**Per tant: abans d'escriure una funció, `grep` del que vulguis fer.** I si
n'has d'unificar dues, **compara-les línia a línia primer**: la diferència sol
ser el defecte que busques.

### 2. Unifica el que és igual; deixa a la crida el que difereix

L'error contrari també es paga. Una funció compartida amb vuit paràmetres per
cobrir tres casos és pitjor que les tres còpies. La regla que ha funcionat:

- **El que és literalment el mateix** (obrir l'Excel, muntar l'HTML d'un cos,
  pintar una pantalla d'assumpte + cos) va a un sol lloc.
- **El que difereix de debò** es queda a la crida, sovint com a **scriptblock**:
  què vol dir «desar», quines columnes es llegeixen, quin mapa de variables.

I hi ha coses que **NO s'han d'unificar, i queda escrit per què**: les dues
graelles (el genèric sortiria més complicat que les dues pantalles juntes) i les
finestres de progrés (només dues són iguals, i amb geometries diferents). **Una
decisió de no fer-ho també s'escriu**, si no algú la refarà a cegues.

### 3. Un mòdul no pot dependre del seu client

`Write-InformeDocx` (el motor) cridava cinc funcions de `Document.ps1` (un dels
seus clients). Si el genèric necessita alguna cosa del particular, **la cosa és
del genèric i s'ha de moure**, amb els seus helpers privats.

**Moure funcions entre fitxers és barat i segur** —tot va amb dot-source al
mateix àmbit—, i hi ha dues comprovacions que ho demostren i s'han de fer:

1. La **llista de noms de funció** de tot `suport/` idèntica abans i després.
2. Els **19 fitxers d'or** idèntics.

### 4. Cada fitxer, una cosa

`Seguiment.ps1` tenia l'informe de seguiment, les primitives d'OOXML **i el menú
principal del programa**. El senyal d'alarma no va ser la mida: va ser que
**quatre dels sis guards que llegien aquell fitxer eren guards del menú**.

Si per parlar del que fa un fitxer necessites la paraula «i», mira-t'ho.

### 5. El que és de dos processos, en un fitxer que NOMÉS defineix

`rutes/Ruta.ps1` corre en un procés propi i **no pot carregar `UiComuns.ps1`**,
que executa coses en carregar-se (AppUserModelID, icona). Per això
`UiFinestra.ps1`, `Json.ps1`, `Excel.ps1` i `Docx.ps1` **només defineixen
funcions**: és l'única manera que els puguin compartir els dos processos. Si
escrius un fitxer compartit, que no executi res en carregar-se.

### 6. Un guard per cada cosa que es pot desfer sense adonar-se'n

El projecte té l'historial de defectes que **no fallen, empitjoren en silenci**.
Contra això la suite té *guards* de font: cap Excel fora d'`Excel.ps1`, cap Word
fora de `Motor.ps1`, cap format fora de `Format.ps1`, l'estil del correu en un
sol lloc, tots els `.ps1` parsegen i tenen BOM…

**Un guard nou s'ha de VALIDAR INJECTANT EL DEFECTE** i comprovant que passa a
vermell. Un guard que no s'ha vist fallar no se sap si vigila res.

### 7. Mesura-ho, no ho dedueixis

Sobretot amb les trampes del PowerShell (el desenrotllat dels arrays, les
closures, la coma que lliga més que el `+`). En aquest repàs, **raonar va donar
la resposta equivocada tres vegades**: una coma que semblava imprescindible i no
feia res, un `.GetNewClosure()` que semblava necessari i no ho era, i una funció
que semblava morta i la cridava un altre fitxer. Les tres es van resoldre
executant-ho.

**Corol·lari**: una excepció que s'escapa d'un bloc de proves **el mata sencer**
i la suite segueix dient «0 FAIL», perquè només compta el que s'arriba a
executar. Ha passat dues vegades. Els blocs llargs van dins d'un `try` que ho
reporta com a fallada.

### 8. Digues per què, no què

Els comentaris d'aquest projecte expliquen **quin defecte hi havia** i **què es
va provar i descartar**. És el que fa que no es repeteixi. Un comentari que
només tradueix el codi a paraules no serveix de res.

### 9. Un GUARD que llegeix la font ha de llegir NOMÉS CODI

Sortida de la tercera passada, i hi vaig caure **tres vegades seguides**. Els
comentaris d'aquest projecte **citen el codi defectuós** —és la regla 8— i un
guard que faci `.Contains('$e.Cancel = $true')` sobre el text cru **s'enganxa al
comentari que explica que allò ja no hi és**. Passa a vermell sense cap defecte,
i el següent que el vegi l'afluixarà.

A `06-guards.ps1` hi ha **`_SenseComentaris`**: fes-la servir sempre que el guard
miri la font. I l'altra meitat de la lliçó: **un assert de font s'ha de validar
injectant el defecte**, perquè és l'única manera de veure que la cadena que
busques existeix de debò. Un dels meus buscava `Headers = @{` quan la forma real
és `-Headers @{`, **sense `=`**: no hauria disparat mai, i ho va destapar la
injecció, no llegir-lo.

### 10. Una prova de comportament no sempre pot veure el defecte

I llavors el guard va a la **font**, no s'abandona la comprovació. Dos casos
mesurats, tots dos de la mateixa família: **la suite corre en pwsh 7 a Linux i
el programa en Windows PowerShell 5.1**.

| | pwsh 7 (Linux, les proves) | PowerShell 5.1 (el PC) |
|---|---|---|
| `$env:X = $null` | **esborra** la variable | la deixa **buida** |
| `[System.Drawing.Color]` | resol (`System.Drawing.Primitives`) | **peta** si no s'ha carregat |

Per això `Exit-RutaHeadless` té el cas del `$null` explícit i el vigila un guard
de **font**: la prova de comportament passa igual sense ell, aquí.

### 11. Un tipus dins d'una funció es resol en COMPILAR-NE EL COS

I per tant **el guard de plataforma va al CRIDADOR**:

```powershell
if (-not $Script:HeadlessTest) { Initialize-BrandColors }   # bé
function Initialize-BrandColors { if ($Script:HeadlessTest) { return }; ... }   # NO
```

L'excepció del carregador de tipus salta **abans de la primera línia del cos**, o
sigui que ni l'`if` ni un `try/catch` a dins hi arriben. Ja ho explicava
`_BuildCaixetiImageBase64` (`PdfSignar.ps1`) i s'hi va tornar a caure amb la
paleta.

### 12. Dot-source DINS d'una funció no defineix res a fora

**Mesurat.** `. fitxer.ps1` dins d'una funció carrega el fitxer a l'àmbit de la
**funció**, i les definicions desapareixen en tornar (`Get-Command` ja no les
troba). Per això `Enter-RutaHeadless`/`Exit-RutaHeadless` (`rutes/EinaBase.ps1`)
comparteixen **el desa/restaura** però el `. Ruta.ps1` i el `try/finally` es
queden al cos de cada eina. Si algun dia vols "una funció que carregui mòduls",
no es pot: el que es pot compartir és el que l'envolta.

## On és cada cosa (mapa de mòduls)
`Motor.ps1` havia arribat a **3.316 línies i 70 funcions**, amb la configuració,
l'Excel, el Drive, la selecció, els camps, les conclusions, el document, el mode
mòbil i el menú tot barrejat. Es va partir. **El mapa complet i actualitzat és a
la capçalera de `suport/Motor.ps1`** — mira'l allà abans de tocar res; aquí només
el resum:

| Fitxer | Què hi ha |
|---|---|
| `Motor.ps1` | rutes, config, càrrega de mòduls, `%LOCALAPPDATA%`, instància única, Word, accés al catàleg |
| `Wizard.ps1` | `Main` + assistent de "Requeriment - Nou" |
| `Capcalera.ps1` · `SeleccioItems.ps1` · `Camps.ps1` · `Document.ps1` | els passos 2, 3+5, camps i composició |
| `Activitats.ps1` | Excel d'activitats: caché per ID GIA + pujada a Drive |
| `Paquet.ps1` | generar sense assistent (mòbil) |
| `Migracio.ps1` | rutes de `local/` (`Get-LocalSubdir`) + endreç de les carpetes velles |
| `CopiaInformesAuto.ps1` | la passada automàtica de *Copiar informes* (procés a part, sense interfície) |
| `BaseInformesAuto.ps1` | la passada automàtica d'*Actualitzar base* (procés a part, sense interfície) |
| `PlanolAutomatic.ps1` · `PlanolAuto.ps1` | el mode automàtic (setmanal) del *Plànol activitats*: registre i quan toca / la passada en procés a part (genera i puja `Dades/planol.html`) |
| `ModeAutomatic.ps1` | el comú dels interruptors A/M: quan toca, l'estat, el registre de diagnòstic, el procés a part, el mutex, el **registre `$Script:ModesAuto`** que recorre el menú i les **programacions** (`Register-ProgramacioAuto`, `Get-ProgramacioAuto`, `Test-ProgramacioToca`: cada N hores / dies / setmanes + dia + hora, configurables a ⚙ *Configuració → Automatismes*, `Automatismes` dels settings) |
| `SegonPla.ps1` | `Start-ScriptSegonPla` |
| `AvisAbansAuto.ps1` | l'**avís abans d'enviar** (desembre 2026): un automatisme amb avís (`Invoke-AutoConfirmat` al seu `SiToca`) no es llança fins que l'usuari confirma que la base del GIA està al dia; s'enganxa al rellotge pels ganxos `$Script:RellotgeGanxos` (`ModeAutomatic.ps1`), no amb crides des de `Safata.ps1` (cicle). Vegeu `documentacio/eines.md` |
| `Safata.ps1` | el programa **RESIDENT** (desembre 2026): la icona de la safata, el repòs amb els automatismes i què vol dir «tancar» (vegeu més avall) |
| `CatalegFavorits.ps1` | els requeriments **FAVORITS** (desembre 2026): el vermell i el clic dret a les pantalles de tria, i escriure-ho al catàleg (vegeu «Els requeriments FAVORITS») |
| `ComprovaActualitzacio.ps1` | en obrir el menú, mira a GitHub si hi ha una actualització i pregunta si es fa (vegeu «L'avís d'actualització») |

**Llançar un script d'aquest mateix `suport/` en segon pla** es fa en un sol
lloc: `Start-ScriptSegonPla` (`SegonPla.ps1`). El fan servir les **vistes en Word**
(en tancar l'editor de catàlegs) i la **còpia automàtica**; la trampa de les
cometes del `Start-Process` a PowerShell 5.1 no pot estar escrita dues vegades.
`Invoke-RevisarMobil` **no** hi entra, i és a posta: espera el resultat, li passa
arguments i de vegades ha de ser visible.

**Partir un fitxer és barat i segur**: tot va amb dot-source al **mateix àmbit**,
o sigui que moure una funció d'un fitxer a un altre no en canvia el comportament.
L'únic que compta és l'**ordre de càrrega**, i només per als mòduls que
**calculen alguna cosa en carregar-se** (`Activitats.ps1` → `$LocalActivitatsDir`,
`ActExtrDades.ps1` → rutes del registre): han d'anar **després** del bloc de rutes.
En partir, verifica que la llista de noms de funció de tot `suport/` és idèntica
abans i després.

## On va cada cosa nova

Abans d'escriure codi nou, mira si ja hi ha el lloc. Si no hi és, **fes-lo
genèric un cop** i fes-lo servir també als llocs que ja existien; un helper que
només fa servir el codi nou no simplifica res.

| Vols afegir... | Va a... |
|---|---|
| un **informe** o una família nova | un `Build-<Familia>Blocs` **pur** (torna la llista de blocs) + `Write-Informe` (`MotorInforme.ps1`). Mai `Format-*` directe: hi ha guard. Prova d'or a `tests/dades/emit-*.txt` |
| la **vista en Word** d'un catàleg | els mateixos blocs + `Write-Informe -AmbNivells` (com `Build-LlicVistaBlocs`) |
| un **format de paràgraf** nou (sagnia, espai, estil) | una constant o un `_*` de `Format.ps1`, aplicat **al rang**; mai al cursor |
| una **pantalla** | `_NewForm`, `_AddBrandHeader`, `_StyleListGrid`, `_AddSearchBox` (`UiComuns.ps1`); els botons de baix, **sempre** amb `_AddPeuBotons` (sortir a l'esquerra, avançar a la dreta; hi ha guard); que hi capiga: `_AjustaFinestraAPantalla` (tots dos a `UiFinestra.ps1`) |
| una **feina llarga** amb barra | `Show-ProgresCancel`; en segon pla, `Start-ScriptSegonPla` (`SegonPla.ps1`) |
| **obrir un fitxer o una carpeta** per a l'usuari | `Open-PerUsuari` (`SegonPla.ps1`), mai `Invoke-Item` / `Start-Process <fitxer>`; un informe acabat de generar, `Show-InformeAlUsuari` (`Motor.ps1`); esperar un procés amb la sortida, `Wait-ProcesCapturat` (hi ha guard dels tres; vegeu «El programa no pot deixar penjades les finestres dels altres») |
| **tancar el Word o l'Excel** que ha obert el programa | `Close-WordApp` / `Close-AppOffice` (`OfficeProces.ps1`): mai un `.Quit()` a pèl (hi ha guard; vegeu «El programa no pot deixar penjades les finestres dels altres») |
| **llegir una columna** de l'Excel d'activitats | **pel NOM de la capçalera, mai pel número**: `Get-ColumnesActivitat` / `Get-ColumnesContacte` / `_ColumnaAmbTermes` (`Excel.ps1`), sense cap número «de respatller». L'exportació del 02/12/2026 va afegir tres columnes a la 66 i a la 94, on es llegia l'Activitat principal, hi va quedar «Sector». Guard a `06-guards.ps1` |
| **trobar l'Excel** d'activitats o d'establiments | `Find-LatestBaseExcelIn` (`Excel.ps1`, la carreguen els dos processos): `ExportacioActivitats_AAAAMMDD.xls` / `ExportacioEstabliments_AAAAMMDD.xls` (octubre 2026) i els antics `AAAA-MM-DD ACTIVITATS.xls`; la data d'un `Source`/`Font`, `_ExcelBaseDataDeText`; els missatges, `_ExcelBaseNomText`. Mai un regex de nom a mà |
| llegir o desar **JSON** | `Read-JsonFile` / `Write-JsonFile` (atòmic, sense BOM) i `ConvertTo-Mapa` per passar-lo a hashtable (`Json.ps1`). **Una base que no es pot perdre** (`informes-db.json`, `contactes-db.json`): `Read-JsonFileStrict` (llança si hi és i no es pot llegir: mai una base nova en silenci) i `Backup-JsonFile` abans de desar (les 5 últimes `.bak`) |
| una **carpeta** dins de `local/` | una clau nova a `Get-LocalSubdir` (`Migracio.ps1`), no un `Join-Path` a mà |
| una **preferència** d'aquest PC | `Load-AppSettings` / `Save-AppSettings` (`Settings.ps1`) |
| un **automatisme** nou (interruptor A/M) | `Register-ProgramacioAuto` (surt sol a *Configuració → Automatismes*) + una entrada a `$Script:ModesAuto` + `Interruptor = $true` a la rajola; quan toca, **només** `Test-ProgramacioToca` (mai una hora escrita a mà); el llançament del `SiToca`, dins d'`Invoke-AutoConfirmat` (hi ha guard) |
| una **dada d'una llicència** que s'ha de recordar | la fitxa de `LlicenciaDb.ps1` (`ConvertTo-LlicenciaRecord` / `Restore-LlicenciaState`) |
| un **catàleg** o un text editable | el format estàndard de `CatalegJson.ps1` a `ESTRUCTURALS/`; les conclusions, a `0 CONCLUSIONS.json` |
| una **funció pura** nova | proves a l'àrea que toca de `tests/proves/` (i una àrea nova, a la llista de `run-tests.ps1`) |

**Els límits que vigila la suite:** cap fitxer de `suport/` passa de **1.200
línies** (quatre excepcions amb sostre propi a `06-guards.ps1`) i cap nom de
funció es defineix a **dos fitxers**. Si un fitxer toca el límit, parteix-lo per
responsabilitats (com `LlicenciaDades` / `Blocs` / `Pantalles`); **no apugis el
límit**. El mapa i les propostes pendents són a
`suport/documentacio/arquitectura.md`.

## EXECUTA LES PROVES. De debò, executa-les
La suite passa sencera **en un Linux sense Word ni Excel**:

```
apt-get install -y powershell   # o el tar.gz de github.com/PowerShell/PowerShell
GENINFORME_TEST=1 pwsh -NoProfile -File suport/tests/run-tests-all.ps1
```

**`run-tests-all.ps1`, no `run-tests.ps1`**: hi ha SET suites (`run-tests`,
`-actextr`, `-golden`, `-ruta`, `-precintades`, `-coordenades`, `-planol`) i `run-tests.ps1`
n'és només una. Executar-la sola deixa fora els fitxers d'or —que són la xarxa
de seguretat del motor de composició— i el planificador de rutes.

**Els mapes (Coordenades i Plànol activitats) tenen suites a part, al
navegador** (Node + Playwright, amb el Leaflet de veritat servit des de
`node_modules`; el comú és a `comu.mjs`):

```
cd suport/tests/navegador && npm install && node prova-mapa-coordenades.mjs && node prova-planol.mjs && node prova-mobil.mjs
```

`prova-mobil.mjs` (octubre 2026) prova la web del mòbil (`docs/`): la pantalla
d'inici, el plànol llegit del Drive i el «Fer informe». Serveix `docs/` amb un
servidor local i canvia `drive.js` per un doble (el de debò demana el compte de
Google).

**I una cosa que cal saber de `docs/app.js`, perquè no se sàpiga per sorpresa:**
diu que «replica EXACTAMENT» la lògica del PC, i la xarxa que ho vigila **no és
la mateixa** que la de `correu.js`:

| | com es comprova |
|---|---|
| `docs/correu.js` (275 l.) | **paritat de debò**: la mateixa selecció de REQ1 pels dos motors i es compara **caràcter a caràcter** (`04-correu.ps1`) |
| `docs/app.js` (1.167 l.) | **guards TEXTUALS** (`$appJs.Contains('…')`, `06-guards.ps1`): comproven que una línia **hi és**, no que els dos motors **diguin el mateix** |

O sigui que **el fitxer gros té la xarxa fluixa**, i és el que decideix què va
dins del paquet que el PC converteix en `.docx`. Els guards textuals hi són
perquè van néixer d'uns defectes concrets i cadascun en vigila un; el que falta
és la comparació creuada. Si algun dia hi toques de debò, el camí és el de
`correu.js`: passar la mateixa entrada pels dos i comparar la sortida.
Mentrestant, `docs/` **ja té sostre de mida** (1.200 línies, amb `app.js` com a
excepció a 1.250) perquè no creixi sense que ningú se'n miri.

No són dins de `run-tests-all.ps1` perquè al PC de la feina no hi ha Node. Si
toques `rutes/CoordenadesMapa.html` o `rutes/PlanolMapa.html`, executa-les: la
de PowerShell només pot mirar que l'HTML porti el que toca, no que el mapa
funcioni.

Val la pena insistir-hi perquè durant molt de temps **no es van executar mai**
(en aquell contenidor no hi havia `pwsh` i es validava tot amb rèpliques en
Python). El dia que es van poder executar van sortir **quatre errors reals de
seguida**, tres d'ells amb les proves ja escrites i afirmant el que tocava:

1. L'eina *Seguiment* petava a la primera pestanya (el `@()` de
   `_FindCampInfoPairs`, vegeu la seva secció).
2. La crida de prova a `Parse-ActExtrTemplate` passava **dos** arguments: la
   signatura havia canviat en treure el lector de `.docx` i ningú no ho havia
   vist. El `throw` **matava la resta de la suite**, o sigui que tot el que hi
   havia després no s'executava.
3. Dins d'un literal `@(...)` la **coma lliga més fort que el `+`**: a les dades
   de prova, `'DEN' + [char]0x00DA + 'NCIA?'` sense parèntesis es convertia en
   TRES elements i desalineava la fila sencera. **Parentetitza sempre** les
   concatenacions dins d'un array.
4. Les amplades de columna anaven desplaçades una posició (vegeu *Seguiment* a `documentacio/eines.md`).

Coses a tenir en compte perquè la suite pugui córrer fora de Windows:
- **`Join-Path` resol la UNITAT**: fora de Windows, `Join-Path 'C:\x' 'y'` peta
  amb *"A drive with the name 'C' does not exist"*. El codi de producció el pot
  fer servir (només corre a Windows), però **les proves de rutes han de fer
  servir una arrel vàlida a la plataforma on corren** (`$tstClone`, `$tstSep`…).
  `[System.IO.Path]` tampoc no serveix per a rutes de Windows en un Linux: allà
  la `\` no és separador.
- **System.Drawing (GDI+) no hi és fora de Windows**, i l'excepció del
  carregador de tipus **s'escapa del `try/catch`** perquè salta en *compilar* el
  cos de la funció, abans de la primera línia. Per això el guard de plataforma va
  al **cridador** (`_AutoFirmaVisibleExtraParams`) i no dins de
  `_BuildCaixetiImageBase64`.

## La carpeta `local/`: què és del repositori i què no
- **`ESTRUCTURALS/` = FONTS**: els 5 `.json` + `0 CAPCALERA.docx` (l'única
  plantilla de Word de veritat, que no es pot regenerar). Res més.
- **`local/` = tot el que és d'aquest ordinador**, i el `.gitignore` l'exclou
  **sencera** (`local/*` + `!local/README.txt`). Hi van: informes generats,
  mapes de ruta, l'Excel local, `informes-db.json`, el registre de la signatura
  i les **vistes en Word** dels catàlegs (derivades, es regeneren soles).
- Això és **seguretat, no estètica**: abans un fitxer local nou a l'arrel es
  pujava per defecte i calia recordar-se d'afegir una regla; el
  `pdf-signar-log.txt`, que porta noms i adreces de titulars, ja s'hi va escapar
  un cop **en un repositori públic**. Ara no pot passar.
- Els noms de les subcarpetes viuen **NOMÉS** a `Migracio.ps1`
  (`$Script:LocalSubdirs` + `Get-LocalSubdir`). `rutes/Ruta.ps1` s'executa en un
  procés propi i abans repetia `'BASE DE DADES ACTIVITATS'` pel seu compte: era
  **l'única duplicació real del projecte**; ara demana la ruta al mateix lloc.
- **NO** es mou `%LOCALAPPDATA%\InformesCornella\` (settings, caché, còpies dels
  catàlegs, credencials del Drive, `running.pid`): és estat d'usuari de Windows,
  ha de sobreviure a tornar a clonar, i les credencials del Drive no han de
  viure dins d'una carpeta que es pugui comprimir i enviar.
- `Invoke-MigracioLocal` (idempotent, no llança mai) la criden `Motor.ps1` en
  arrencar i `Actualitzar.bat` al pas 4a, després del `pull`.

## Trampa: el que surt d'un CMDLET ve embolcallat en un `PSObject`
`Join-Path` és un **cmdlet**, i el seu resultat arriba dins d'un `PSObject`.
Normalment no es nota (PowerShell el desembolcalla sol), **però NO quan el valor
s'ha de passar a una crida COM per referència**:

```
$doc.SaveAs([ref]$out, [ref]16)
→ no se puede convertir el valor "...\REQ1.docx" de tipo "psobject" al tipo "Object"
```

Va passar exactament això en canviar `_VistaWordPathFor` de
`[System.IO.Path]::ChangeExtension(...)` (mètode .NET → `String` net) a
`Join-Path` (cmdlet → `PSObject`): **cap vista es va poder desar**. Solució:
`return [string](Join-Path …)` a `Get-LocalDir`/`Get-LocalSubdir`/
`_VistaWordPathFor` **i** `[string]$out = …` al punt d'ús.

No es pot detectar amb una prova pura (`-is [string]`, `.GetType()` i
`.psobject.BaseObject` diuen `String` en tots dos casos), o sigui que la regla
és: **si un valor ha d'anar a un `[ref]` d'una crida COM, força'n el tipus**.

## Dues trampes del PowerShell que han costat una volta (setembre 2026)
- **`$B` i `$b` són la MATEIXA variable.** Els noms de variable no distingeixen
  majúscules: un `$B = $fmt.Blocs` dins d'un bucle que feia servir `$b` per al
  bloc actual el trepitjava, i petava amb un error que no tenia res a veure.
  Al JavaScript (`docs/correu.js`) sí que són dues.
- **L'apòstrof tipogràfic (’, U+2019) tanca una cadena entre cometes simples.**
  `'Doc. aportada amb Núm. d’anotació'` no parseja. Al codi, `[char]0x2019`
  (com fa `$Script:OrigenPlantilles`); en una cadena simple, doblat (`’’`).
- I `R` és un àlies d'`Invoke-History`: una funció d'ajuda que es digui `R` no
  es crida mai.
- **Dins d'un `{ … }.GetNewClosure()`, `$Script:X` NO és la variable de
  l'script** (octubre 2026, mesurat): llegir-la torna buit i escriure-hi es perd.
  El Cancel·lar de Coordenades no va funcionar mai per això. Si una closure ha de
  compartir estat amb un botó, **un hashtable capturat** (vegeu `New-EinaProgres`
  a `rutes/EinesUi.ps1` i la secció de `rutes-i-mapes.md`). Per llegir, **el
  valor capturat en una variable local** abans de crear la closure; per tocar
  l'estat d'un mòdul, **una funció** (dins d'una funció `$Script:` sí que és el
  bo: `Reset-NormativaCaches`, `_RevInformeXlsxBytes`). Un guard d'AST
  (`06-guards.ps1`) no deixa cap `$Script:` dins de cap closure. N'hi havia
  cinc més, tots muts: «Restaura els valors per defecte» de Configuració buidava
  les caselles (i Desar fixava totes les rutes com a pròpies del PC), el
  «Continuar» del diàleg d'activitats sense situar de Ruta tornava sempre
  `cancel`, l'informe de Revisió sortia sense capçalera i sense reiniciar la
  memòria de la normativa, i l'enllaç a l'índex de Normativa no anava.

## Res de llegir `.docx` per treure'n contingut
El lector de `.docx` (`Parse-Cataleg`, les branques `.docx` de `Read-Conclusions`
i `Parse-ActExtrTemplate`, `Read-ConclusionsXml`, `Test-StyleMatch`) es va
esborrar. **No el tornis a posar "per si de cas"**: els `.docx` d'ESTRUCTURALS ja
no són catàlegs, són **vistes generades en format d'informe**. Un respatller que
els llegís no fallaria — generaria un informe **silenciosament equivocat**. Si el
`.json` no hi és, val més petar amb un missatge clar.

## Arquitectura: motor, punt d'entrada i UiComuns
- **`suport/Motor.ps1`** = la base. NOMÉS defineix (funcions, rutes,
  configuració); carregar-lo no obre res ni genera res. Abans es deia
  `GenerarInforme.ps1` i era alhora motor i programa.
- **`suport/GenerarInforme.ps1`** = el punt d'entrada (~45 línies): té el
  `param(-DesDePaquet)`, carrega `Motor.ps1` i crida `Main` (o
  `Invoke-GenerateFromPaquet`). És el que llancen el `.bat`/`.vbs`.
- **Reutilitzar el motor com a biblioteca**: `$MotorSenseGui = $true` i
  dot-source de `Motor.ps1`. Ho fan `mobil/Vigilant.ps1` i
  `mobil/ExportaDades.ps1`. **Ja no cal `$env:GENINFORME_TEST = '1'`** per
  evitar que s'executi el programa: aquesta bandera ara només vol dir "no
  carreguis WinForms" i la fan servir les proves.
- **`suport/UiComuns.ps1`** = helpers de WinForms compartits; **es carrega el
  primer** de tots els mòduls i no coneix res del motor. Hi viuen `_NewForm`,
  `_AddBrandHeader`, `_AddStepBar` (els `_Style*Button` i el peu de botons
  `_AddPeuBotons` són a `UiFinestra.ps1`, que també carrega el procés de rutes),
  **`_MakeMultiFilter`** (abans al punt d'entrada) i **`_AddConfigRow`** (abans
  a `Configuracio.ps1`). Regla: si un helper d'interfície el fan servir dues
  pantalles, va aquí — mai a la pantalla que el va estrenar.
- `_MakeMultiFilter().GetSelected` retorna **sempre** un `[string[]]` (el `,`
  del `return ,([string[]]$s)` és deliberat). Consumeix-lo com
  `$sel = & $mf.GetSelected`, **sense `@()`** al voltant: `@()` l'embolcallaria
  en un array d'un element i trencaria el "cap opció marcada = passa tot".
- **Una funció que torna una llista BUIDA no torna res**: `$x = f` deixa `$x` a
  `$null`, i després `@($x)` val **`@($null)` — un element**. L'`@()` va a la
  **crida** (`$x = @(f)`), no on es fa servir. Va passar a `Select-Items`: sense
  cap punt marcat, la MNS deia «amb les següents observacions» amb un «1.» buit
  i la conclusió de requeriment (octubre 2026).
- **I al revés: una funció que ja torna la llista AMB COMA (`return ,@($l)`) no
  es crida dins d'un `@()`**: `@(F)` la torna a embolcallar i queda una llista
  d'**un** element que les conté totes. Al Plànol activitats,
  `@(Read-EstablimentsExcel …)` feia que **totes** les activitats sortissin
  «sense establiment» (octubre 2026). Guard d'AST a `06-guards.ps1` (validat
  tornant-hi a posar l'`@()`).
- **Helpers de graella** (`UiComuns.ps1`): `_StyleListGrid` (carcassa),
  `_AddSearchBox`, `_EnableHeaderSort` + `_SetSortGlyph` (ordre programàtic amb
  fletxa). Els fan servir *Editar base d'informes* i *Controls periòdics*.
  L'estat d'ordre s'ha de dir **`$state.SortColIdx` / `$state.SortAsc`** (és el
  que espera `_EnableHeaderSort`). Deliberadament **NO** hi ha un "constructor
  de graelles" únic: les columnes, el filtratge i l'ordenació de les dues
  pantalles són massa diferents (una agrupa sempre per activitat, l'altra
  ordena per data real i té casella de selecció) i el genèric sortiria més
  complicat que les dues pantalles juntes.
- **`_StyleListGrid` fa `Dock='Fill'` — i això és un CONTRACTE, no un detall**:
  està pensada per a graelles que viuen **dins d'un panell** (Editar base,
  Controls periòdics). Si la graella conviu amb botons posats a mà **al mateix
  formulari**, el `Dock` la fa ocupar TOTA la finestra i **tapa els botons**:
  la pantalla sembla morta (cap botó visible ni clicable). Va passar de debò a
  la tria de documentació de Llicència — «no em deixa posar següent ni enrere
  ni res». Solució: desfer el `Dock` i fixar `Location/Size/Anchor` **després**
  de l'estil (abans, l'estil ho trepitja). Hi ha prova de font que ho vigila.
- **Compte amb les col·lisions de noms**: tot el codi cau al mateix àmbit
  global (dot-source), i **el darrer fitxer carregat guanya, en silenci**.
  Abans d'afegir una funció nova, `grep` del nom. Ja va passar: es va crear un
  `_TextMatches` a `UiComuns.ps1` sense veure que ja n'hi havia un a
  `Motor.ps1` (el del cercador del TreeView de catàlegs) — el de `Motor.ps1`
  el tapava i les proves ho van destapar. El filtre de text de les graelles
  reutilitza el de `Motor.ps1`; se li passa el text de cerca **ja net**
  (`.Trim().ToLower()`), que és el seu contracte.

## El codi que estava CLONAT (i què va destapar desclonar-lo)

Ve de l'auditoria d'arquitectura. La lliçó general: **cada còpia s'havia anat
separant de les altres, i les diferències no eren variants volgudes sinó
defectes**. Desclonar no era estètica — era la manera de trobar-los.

### `suport/Excel.ps1` — un sol lector de la fulla «Estès»

**SET** funcions feien la mateixa seqüència (obrir l'Excel per COM, buscar
«Estès», llegir `UsedRange.Value2`, treure'n files/columnes/capçalera, tancar) i
només es diferenciaven en **què** en treien: `Activitats.ps1`, `Informes.ps1`,
`ControlsPeriodics.ps1`, `SeguimentGia.ps1`, `rutes/Ruta.ps1`,
`rutes/Precintades.ps1`, `rutes/Coordenades.ps1`.

Tres defectes que hi havia amagats, tots trobats **comparant les còpies**:

1. **UN EXCEL.EXE ORFE.** Les tres còpies de `rutes/` feien `$wb.Close($false)`
   i `$excel.Quit()` al `finally` **sense `try`**. Si el `Close` peta —i un
   llibre obert des d'una unitat de xarxa ho pot fer— el `Quit` no s'executa
   mai: queda un Excel corrent, invisible, amb el fitxer agafat. Les de
   `suport/` sí que els embolicaven. Ara **cada pas del tancament va dins del
   seu `try`**.
2. **CAP GUARDA DEL `$null`** a les mateixes tres. `New-Object -ComObject` pot
   tornar `$null` sense llançar, i llavors peta 40 línies més avall amb un
   «mètode sobre NULL».
3. El missatge de «no trobo la fulla» **només deia els noms de les pestanyes a
   UNA de les set**. Ara sempre.

- **`Read-FullaEstesa … -Desa`** obre el llibre per **escriure** i el desa només
  si el cos acaba bé (l'«Excel per importar» de Coordenades, sobre una còpia).
  Si mai has d'escriure a un Excel, és aquí: no obris una altra instància.
- **`Read-FullaEstesa $fitxer { param($x) … }`**: el cos arriba com a
  **scriptblock** i **sense `.GetNewClosure()`** — mateix patró i mateix motiu
  que `Write-InformeDocx`. El context porta `Data`, `Rows`, `Cols`, `Headers`,
  `Sheet` i `Noms`.
- **Què NO decideix**: un Excel buit no és un error (el cos es crida igual amb 0
  files i cada eina en torna el que li toca), i si l'Excel no arrenca **llança**
  — els dos cridadors que volen un `@{ Ok=$false; Error }` s'ho emboliquen amb
  un `catch`, que és una línia.
- **NOMÉS DEFINEIX FUNCIONS**, i és el que permet carregar-lo des dels **dos
  processos** (`rutes/Ruta.ps1` corre a part i no pot carregar `UiComuns.ps1`).
  Mateix patró que `Json.ps1` i `UiFinestra.ps1`.
- **`SeguimentGia` es queda amb la seva instància**, i està raonat al codi: no
  només llegeix, també **copia la fulla a un llibre NOU** amb la mateixa
  instància i l'exporta a PDF, o sigui que necessita l'Excel obert més enllà del
  cos. Comparteix `_TrobaFullaEstesa`.

**LA REGLA DE CONSUM, i està MESURADA.** El cridador **assigna primer** i després
torna amb coma:

```powershell
function Read-XFromExcel($f) {
    $out = Read-FullaEstesa $f { param($x) …; return ,@($registres) }
    return ,@($out)
}
```

**Mai `return (Read-FullaEstesa …)` directe**: allà hi ha DOS `return` seguits,
el pipeline desenrotlla una capa a cada un, i una llista d'**UN SOL** registre
arriba al cridador com l'objecte **pelat** (sortia un `PSCustomObject` on toca un
`Object[]`). Amb l'assignació pel mig no passa, perquè assignar no desenrotlla.
Dins de `Read-FullaEstesa` **no hi ha cap coma** al `return $resultat`, i també
està comprovat: amb aquesta forma d'ús, posar-n'hi una no canvia res, i una coma
que sembla que fa falta i no en fa només despista.

**Un sol normalitzador**: `_NormalizeText` (45 usos) i `_RutaNormalize` (6) feien
el mateix; l'única diferència real era `ToLower()` contra `ToLowerInvariant()`.
Ara és **`_NormalitzaText` amb `ToLowerInvariant`**: un normalitzador que serveix
per **comparar** no pot dependre de l'idioma del Windows.

### El Word s'obre en UN sol lloc

`New-WordApp` (`Motor.ps1`) ja feia tres coses que calen sempre: la guarda del
`$null` amb un missatge útil, `Visible`/`DisplayAlerts`, i sobretot
**`AutomationSecurity = 1`**, que és el que impedeix que el Word obri en **Vista
protegida** els fitxers d'una unitat de xarxa — i els informes són a
`I:\Activitats_Ordenances\…`, que és exactament el cas per al qual aquella línia
hi és. **Quatre** llocs se la saltaven amb un `New-Object` a pèl i cada un hi
perdia coses; el pitjor, `EnviarCorreu.ps1`, **no tenia cap guarda del `$null`**
i el «mètode sobre NULL» arribava tal qual al quadre «Error llegint l'informe»
que veu l'usuari. Ara tots quatre van amb `New-WordApp -Opcional` i **cada un es
queda el seu missatge**, que és l'únic que difereix de debò.

**I per LLEGIR un fitxer amb el Word, `Open-WordCopiaLocal` / `Close-WordCopiaLocal`
(`Motor.ps1`)**: copia el fitxer al `%TEMP%` i obre la còpia. Un Word que llegeix
de la unitat de xarxa hi escriu els seus `~WRS{…}.tmp` i, a la primera
interrupció, ensenya «lectura doble» / «perdió datos» / «no puede abrir
~WRS…», que el `DisplayAlerts` no treu i que deixen el procés esperant un clic
(va passar a «Actualitzar base», amb els `.doc` i després amb els PDF
escanejats). Hi ha guard als dos lectors (validat injectant l'obertura directa).

### El correu: `_CosAHtml` i `_OmpleVariables`

`_RecCosHtml` (Recordatoris) i `_ControlsCpEmailHtml` (Controls periòdics) eren
**idèntiques línia a línia**, el mateix estil inline inclòs; i hi havia **tres**
bucles iguals per substituir les variables `{X}`. Ara l'HTML el fa `_CosAHtml` i
el bucle `_OmpleVariables`; **el mapa de variables el segueix posant cada eina**,
que és l'única cosa que difereix. Hi ha guard perquè l'estil inline no es torni a
copiar.

El defecte dels **dos URLs a la mateixa línia** que això va destapar està explicat
a la secció de *Recordatoris periòdics* de `documentacio/eines.md`.

### `Show-EditorAssumpteCos` — les tres pantalles d'«assumpte + cos»

`Invoke-EmailTextos`, `Invoke-ControlsCpEmailTextos` i `Invoke-RecordatorisTextos`
eren tres pantalles gairebé iguals **amb les mateixes coordenades**, ~100 línies
cadascuna. Ara la pantalla és una, a `UiComuns.ps1`, i **el que difereix de debò
es queda a la crida**: què vol dir **desar** i què vol dir **restaurar**, totes
dues com a scriptblock.

- **Els blocs `-Desa`/`-Restaurar` NO porten `.GetNewClosure()`, i és a posta.**
  Es defineixen a cada eina i s'executen des d'un handler de la pantalla; està
  **mesurat** que així segueixen veient els locals de qui els va escriure. Importa
  perquè el `-Desa` dels textos del mòbil llegeix `$textos['bcc']` i, si li
  arribés buit, **desar s'enduria la llista de CCO en silenci**. Hi ha prova,
  validada substituint el bloc per un de `[scriptblock]::Create` (que no té scope
  de definició) i comprovant que el valor hi arriba **buit**.
- **Els salts de línia, en un sol lloc**: el `TextBox` multilínia de WinForms
  només ensenya els salts com a CRLF i els cossos es desen amb LF. Abans cada
  pantalla ho havia de recordar i **la de Recordatoris no ho feia**.
- Desviacions unificades (totes de la de Recordatoris): l'ajuda anava **sota** el
  quadre gran, la lletra era **Consolas**, i no normalitzava els salts.
- En desar, la de Recordatoris **torna a llegir l'estat** abans d'escriure-hi: la
  finestra ha estat oberta i l'enviament automàtic hi escriu l'historial.

### Les finestres de progrés: per què NO s'han fos

Semblava que n'hi havia **quatre** iguals (barra indeterminada). De prop, només
**dues** ho són:

| On | |
|---|---|
| `Informes.ps1` (Actualitzar base) | hi encaixa |
| `ControlsPeriodics.ps1` | hi encaixa, però amb una altra mida (420×130 contra 560×170) |
| `Informes.ps1` (Copiar informes) | porta **Cancel·lar** i la seva lògica |
| `rutes/Coordenades.ps1` | porta **Cancel·lar** *i* corre al **procés a part**, que no pot carregar `UiComuns.ps1` |

Fondre dues còpies de ~15 línies que ni tan sols tenen la mateixa geometria és el
mateix cas que el constructor de graelles (vegeu més amunt): el genèric sortiria
més complicat que les dues juntes. **Decidit que no**, i queda escrit perquè
ningú no ho refaci a cegues.

### Els guards que ho mantenen

Tots **validats injectant el defecte** i comprovant que passen a vermell:

1. Cap fitxer fora d'`Excel.ps1` (i `SeguimentGia`, raonat) obre l'Excel per COM.
2. Cap fitxer fora de `Motor.ps1` obre el Word per COM, i `New-WordApp` conserva
   l'`AutomationSecurity` i el `-Opcional`.
3. L'estil inline del cos del correu viu en un sol lloc.
4. Les tres eines de text passen per `Show-EditorAssumpteCos`, que està definida
   una sola vegada.
5. `Read-FullaEstesa` **tanca el llibre i surt de l'Excel encara que el cos
   llanci** — la prova va amb un **doble de COM** (`pscustomobject` +
   `Add-Member`, el patró de la prova de `Write-InformeDocx`), que és l'única
   manera de provar-ho en un Linux sense Excel.

**Una cosa que va sortir escrivint aquelles proves i val per a tota la suite:**
en injectar el defecte de l'orfe, l'excepció **s'escapava i matava el bloc
sencer**… i la suite seguia dient «0 FAIL», perquè només compta el que s'ha
arribat a comprovar. Per això aquell bloc va dins d'un `try` que ho reporta com a
fallada. És la mateixa lliçó del `throw` que va matar mitja suite.

## On viu cada cosa: dos fitxers que estaven al lloc equivocat

Del mateix repàs d'arquitectura. Aquí no hi havia còpies —hi havia codi
**compartit vivint dins d'un dels seus clients**, que és el que fa que un
projecte sembli més embolicat del que és.

### El motor de composició depenia del seu client

`Write-InformeDocx` (`MotorInforme.ps1`) és el motor genèric, i `Document.ps1`
és el composador de REQ1: un dels seus clients. Però el motor cridava **cinc
funcions que vivien al client** — `_ResolveOutputDir`, `_GetUniqueOutputPath`,
`_OpenOutputDocument`, `Select-CapcaleraBlock`, `Apply-HeaderReplacements` — i
**cap no és de REQ1**: `_ResolveOutputDir` la fan servir sis fitxers més. Eren
allà només perquè és on es van estrenar. Ara són a `MotorInforme.ps1` amb els
seus helpers privats (`_CapMarcador`, `_BuildOrigenText`…); si aquells s'hi
haguessin quedat, el motor hi seguiria depenent per un altre camí.
`_GetOutputFileName` sí que s'ha quedat a `Document.ps1`: només el fa servir
`Build-Document`.

### `Seguiment.ps1` tenia tres coses que no hi pintaven

Eren 2.002 línies amb l'informe de seguiment, les primitives d'OOXML i **el menú
principal del programa sencer**. Ara:

| Fitxer | Què hi ha |
|---|---|
| **`Docx.ps1`** | Llegir i editar un `.docx` **sense Word** (ZIP + WordprocessingML) |
| **`Menu.ps1`** | `Select-Mode` (Pas 1) i el segell d'última execució de les eines |
| `Seguiment.ps1` | Només l'informe de seguiment |

- **Que el menú estava mal posat ho deia la pròpia suite**: **quatre dels sis**
  guards que llegien `Seguiment.ps1` eren guards del **menú** (el títol acotat
  pel xip, el `$result.Choice` amb closure, el botó de la carpeta i l'ordre dels
  informes). Ara apunten a `Menu.ps1`, i s'ha comprovat que hi segueixen
  vermellejant quan s'hi injecta el defecte.
- **`Docx.ps1` hi porta només el que sap d'OOXML i no sap res del seguiment.**
  S'hi han quedat les que porten «Seguiment» a dins encara que toquin XML, i en
  particular **`_ApplyBodyFontXml` i `_MakeBodyRunXml`, que criden
  `_SeguimentFontName`** — escriuen amb la lletra d'aquell informe, no són
  genèriques—, i `_CollectParaRecordsXml`, que decideix `IsBulletChild`,
  vocabulari del model de seguiment i de ningú més.
- `Informes.ps1` ja feia servir tres d'aquelles primitives: una eina depenia
  d'una altra eina per una cosa que no és de cap de les dues.

**Moure funcions entre fitxers és neutre** —tot va amb dot-source al mateix
àmbit— i les dues comprovacions que ho demostren, totes dues fetes: la **llista
de noms de funció de tot `suport/` idèntica** abans i després (783), i els **19
fitxers d'or idèntics**.

**Segona vegada que passa el mateix, i val la pena tenir-ho present**: en
repuntar els guards, un d'ells va petar (`Substring` amb `-1`) i **va matar la
resta de la suite**, que va acabar dient «0 proves, 0 fallades» en lloc de
fallar. El resum només compta el que s'ha arribat a executar.

## El clone viu en una unitat de XARXA: manteniment del git desactivat
- El clone de l'usuari està a `\\servidor\Activitats_Ordenances\...`. Allà, el
  **`geometric-repack`** que el git llança sol després d'un `fetch`/`push` **falla**:
  no pot reanomenar el `.idx` (SMB el té bloquejat) i escup
  `Permission denied` + `error: task 'geometric-repack' failed`.
- El pitjor no és el soroll: git **PREGUNTA** `Should I try again? (y/n)` i això pot
  deixar `Actualitzar.bat` **ATURAT esperant una tecla** (al registre de l'usuari
  s'hi veu fins i tot un `Sorry, I did not understand your answer`).
- Per això `Actualitzar.bat` (a dalt de tot) i `Instalar.bat` (subrutina
  `:NO_MAINTENANCE`) desactiven el manteniment **en aquest clone**:
  `git config maintenance.auto false` + `git config gc.auto 0`, i s'hi posa
  `GIT_ASK_YESNO=false` per si de cas. El repositori és petit: no perdem res.

## Desplegament de l'usuari
- L'usuari executa el programa des d'un **clone de git local** al seu PC.
- Per actualitzar fa doble clic a **`Actualitzar.bat`** (fa `git pull` de
  `main`); per executar el programa fa doble clic a **`GenerarInforme.bat`**.
- Per instal·lar en una **màquina nova** hi ha **`suport/Instalar.bat`**:
  instal·la Git (winget o descàrrega directa), clona el repo a `main` (o
  converteix un ZIP extret en clone), i deixa el programa operatiu. La URL
  pública del repo està fixada al `.bat`: `https://github.com/xexifm/informes-cornella`.
- La branca **estable i de desplegament és `main`**. El clone de l'usuari
  segueix `main`, i `main` és la branca per defecte del repositori.

## CRÍTIC: els catàlegs de l'usuari no es poden perdre mai
- **Què va passar (bug real, no ho repeteixis):** `Actualitzar.bat` detectava
  canvis a **qualsevol** fitxer d'`ESTRUCTURALS` però només feia
  `git add "ESTRUCTURALS/*.docx"`. Els **`.json` dels catàlegs** (els que escriu
  l'editor "Editar catàlegs") no es committejaven mai, quedaven bruts, i el
  `git stash push -u` del pas següent se'ls enduia. El `pull` restaurava la versió
  del repositori i **la feina de l'usuari desapareixia del programa** (quedava al
  stash, però ningú no la treia mai d'allà). A sobre, el mòbil SÍ que rebia els
  canvis (les dades es regeneren abans del stash), o sigui que PC i mòbil quedaven
  incoherents.
- **Regla:** els catàlegs editats a l'ordinador de l'usuari **SÓN L'AUTORITAT**.
  Es committegen, es pugen a `main` i **prevalen** sobre el que baixi del repositori.
- **Segona part del mateix bug, mesos després:** `0 CAPCALERA.docx` **està al
  repositori i és una plantilla de veritat**, però quan es va passar tot a JSON
  el `git add` es va deixar en `"ESTRUCTURALS/*.json"`. Resultat: l'usuari
  canvia la mida de l'escut de la capçalera i **el canvi no es committeja mai**
  → el `git pull --rebase` es nega a començar (*"You have unstaged changes"*) →
  es va al camí d'error → el `git reset --hard origin/main` **se l'endú**. Només
  se salvava per la còpia de seguretat del pas 2, i a l'execució següent tornava
  a passar exactament igual. Ara hi ha **`git add -u -- ESTRUCTURALS`** als dos
  commits (estadia el que ja té seguiment) i **no** un `add ESTRUCTURALS/*.docx`
  a pèl, que en un clone antic pujaria les vistes en Word encara sense migrar.
  Lliçó: quan es treu un tipus de fitxer d'un flux, s'ha de mirar si **algun
  d'aquells fitxers seguia sent una font**.
- **UN BINARI NO ES POT FUSIONAR, i «l'usuari mana» hi vol dir una altra cosa**
  (incident real, agost 2026). L'usuari tenia `0 CAPCALERA.docx` retocat i el
  repositori hi acabava d'afegir el bloc `[[CAP:LLIC]]`. El `rebase` va petar
  (*"Cannot merge binary files"*), es va anar al camí d'error i, tot seguit, el
  **Restore va tornar a posar-hi la còpia de l'usuari a sobre**: el bloc va
  desaparèixer i la versió sense el bloc **es va pujar a `main`**. La regla és
  bona per als `.json` (text, i com a molt es torna a escriure un text), però en
  un binari vol dir **llençar el fitxer sencer de l'altra banda**, i és allà on
  hi ha les peces que el programa necessita.
  - `_CatalegEsBinari` + `_CatalegHiHaColisio` (pures): si un fitxer binari ha
    canviat a les **dues** bandes, el Restore **no el toca**. Es queda la del
    repositori (el programa la necessita sencera), la de l'usuari es queda a la
    còpia de seguretat i s'avisa amb la ruta. Com que el fitxer no es modifica,
    el clone queda **net** i per tant no es puja res: ningú decideix en silenci.
  - La comparació es fa **pel sha del blob** (`git rev-parse <base>:<ruta>`
    contra `git hash-object`), no llegint binaris amb PowerShell. El **commit de
    base** l'apunta el Backup a `base.txt` (corre abans del commit i del pull,
    o sigui que `HEAD` encara és d'on venia el fitxer de l'usuari).
  - **Sense sha de base no es decideix en contra de l'usuari**: es torna a
    aplicar la seva còpia, que és el comportament de sempre.
  - `Actualitzar.bat` recull el **codi de sortida 2** i torna a dir-ho **al
    final**: enmig de l'actualització l'avís queda amunt i no es veu.
- **La prova que havia de protegir la capçalera anava amb `-like`** i per tant no
  provava res: en un patró de `-like`, `[[CAP:LLIC]` és una **classe de
  caràcters**, o sigui que `*[[CAP:LLIC]]*` dona per bo qualsevol text amb un
  dels caràcters `[ C A P : L I` seguit d'un `]`. Amb aquest `.docx` encertava de
  casualitat (no hi ha cap `]`). Ara va amb `.Contains()` i **sobre el text
  descodificat dels paràgrafs** — al XML cru el marcador surt escapat
  (`&lt;&lt;CLASSIFICACIO&gt;&gt;`) i buscar-hi `<<CLASSIFICACIO>>` no trobaria
  mai res. Hi ha també una prova que no hi hagi cap **etiqueta sense marcador**
  (una línia acabada en `:` sense cap `<<...>>` al darrere només pot sortir
  BUIDA a l'informe: és el que passava amb `Classificació:` al bloc genèric,
  que sortia en blanc a tots els REQ1 i TERMINI).
- **Res destructiu sense desar-ho abans**: el camí d'error del pull feia
  `rebase --abort` (que escopia *"fatal: no rebase in progress"* quan el pull ni
  havia arrencat) i tot seguit `reset --hard`. Ara l'abort només es fa si hi ha
  un rebase de debò a mitges (`.git\rebase-merge` / `rebase-apply`) i **abans del
  reset sempre es fa un `git stash push -u`**.
- El «hi ha alguna cosa bruta?» del pas 3 es mira amb **`git status --porcelain`**
  i no amb `git diff`: el `diff` **no veu els fitxers sense seguiment**, i que la
  detecció d'allà i la del `pull` no miressin el mateix és com s'arribava a un
  pull que peta havent dit que tot estava net.
- **Com està resolt** (`suport/SincronitzaCatalegs.ps1` + `Actualitzar.bat`):
  1. **Còpia de seguretat SEMPRE i abans de tocar res de git** (`-Fase Backup`) de
     tot el que l'usuari pot editar (`ESTRUCTURALS` + `docs/dades`) a
     `%LOCALAPPDATA%\InformesCornella\backups\<data-hora>\` amb `manifest.txt`.
  2. `git add "ESTRUCTURALS/*.docx" "ESTRUCTURALS/*.json" "docs/dades/*.json"` +
     commit (així **no** queda res brut i el stash no se'n pot endur res).
  3. Després del `pull`, **`-Fase Restore`** torna a aplicar els fitxers de la
     còpia → la versió de l'usuari **preval** — i es committeja i puja.
  4. Si el `rebase` troba un **conflicte**: `rebase --abort` + `reset --hard
     origin/main` i es tornen a aplicar els catàlegs de la còpia (mai es deixa
     l'usuari amb un rebase a mitges).
  5. Si tot i així quedés res brut a `ESTRUCTURALS`, s'avisa **ben visible** amb la
     ruta de la còpia (mai un stash silenciós).
- **`Recuperar-catalegs.bat`** (arrel) → `-Fase Recuperar`: busca als stashes antics
  els catàlegs que es van perdre amb la versió anterior i els **extreu** a
  `%LOCALAPPDATA%\InformesCornella\recuperats\` (no fa `pop`: no toca res del clone).
- `.gitignore` té `ESTRUCTURALS/*.bak` (còpies que fa l'editor en desar).
- Funcions pures amb tests: `_CatalegEsProtegible`, `_ParseGitStatusPaths` (compte:
  git **enquota** els noms amb espais, i retorna **array pla**), `_CatalegsBackupName`.

## IMPORTANT: tota la feina ha de convergir a `main`
Cada sessió de Claude Code (web) treballa en una branca pròpia `claude/...`.
Si la feina es queda només en aquesta branca, **l'usuari no la rebrà mai**
amb el seu `git pull` de `main`, i semblarà que "no ha canviat res".

Per tant, **al final de cada sessió**:
1. Assegura't que tot està commitejat a la branca de la sessió.
2. Fusiona la feina a `main` i fes push de `main`:
   ```
   git fetch origin
   git rebase origin/main
   git push origin HEAD:main
   ```
   (o, si la branca de sessió ja conté `main`, n'hi ha prou amb
   `git push origin <branca-de-la-sessio>:main`).
3. Confirma a l'usuari que ja pot actualitzar amb `Actualitzar.bat`.

**L'usuari ho ha autoritzat de manera permanent** (novembre 2026: «push a
main. Fes-ho sempre, no cal que em preguntis»): en acabar cada tanda de feina,
amb les proves en verd, fes el push a `main` sense preguntar-ho. El model de
desplegament de l'usuari depèn que la feina arribi a `main`.

## Els NOMS dels fitxers que fa el programa (novembre 2026)

Acordat amb l'usuari: **`AAAA-MM-DD_[Tipus_]ReqN_GIA n`**, la data sempre al
principi i amb guió baix, perquè el seguiment en faci el `ReqN+1` i tot es
llegeixi igual a la carpeta. Els requeriments normals no porten tipus.

| Informe | Nom | On es decideix |
|---|---|---|
| Requeriment, Controls periòdics (lot) | `_Req1_GIA n` | `_GetOutputFileName` (`Document.ps1`) |
| Seguiment | `ReqN` → `ReqN+1`, i el que va darrere (el titular dels noms antics, un `_2`) es torna `_GIA n` amb el GIA del **document**; sense «Req» al nom: `[Tipus_]Req2_GIA n` | `_SeguimentOutputName`, `_FamiliaSeguiment` (`SeguimentRegles.ps1`) |
| Termini | `_Termini_GIA n` | `_GetOutputFileName` |
| MNS / Transmissió | `_MNS_Req1` / `_MNS_Fav`, `_Trans_Req1` / `_Trans_Fav` (amb / sense observacions) | `_MnsNomFitxer` |
| Llicència | `_Llic_Req1`, `_Llic_FavPre`, `_Llic_FavPost` | `_LlicNomFitxer` |
| Activitat extraordinària | `_ActExtr_Req1_GIA n_Activitat` (Req2… segons l'historial), `_ActExtr_Fav_…`, `_ActExtr_NoExtr_…` | `_GetActExtrOutputFileName` |
| Seguiment GIA, Excel Errors | `_SeguimentGIA.xlsx`, `_ExcelErrors[_Llistat].xlsx` | `_SgNomFitxer`, `_ExNomFitxerLlistat` |

- **Del nom, el programa només en llegeix dues coses**: el GIA (`GIA[\s_-]*n`,
  `_GiaDelNomFitxer`) i «act extr» (`_TipusInforme`). La resta (de quin
  informe es tracta, l'estat) surt del **contingut**. Un canvi de nom que no
  toqui aquestes dues coses no trenca la base d'informes ni el correu.
- **El «Req» del seguiment només compta si no el segueix cap lletra**: abans el
  «REQ» de «REQUERIMENT» d'un nom antic donava «Req2UERIMENT».
- Els fitxers que ja hi havia **no es reanomenen** (l'usuari: «va bé així»).

## La marca `[LLISTA]` del catàleg: una llista buida per omplir a mà
Un paràgraf del cos que sigui NOMÉS `[LLISTA]` (`$Script:MarcaLlista`,
`_EsMarcaLlista`, MotorInforme.ps1) surt de `_BlocsDeLinia` com a bloc
`@{ T='llista'; Text=''; Pics=$true }` → `Format-ListItem -Pics`
(`ApplyBulletDefault`): un paràgraf de llista de Word BUIT, com el de la MNS,
perquè l'inspector hi escrigui a mà. **Amb pics i no numerada**: el Seguiment
llegeix com a requeriment qualsevol llista DECIMAL de nivell 0
(`_ClassifyParagraph`, `_CollectParaRecordsXml`). Als correus (PC i
`docs/correu.js`, prova creuada) surt com un `pic` sense text. Primer ús: REQ1 >
Extracció de fums > **Potència cuina** (octubre 2026). Tests: `05-composicio`
(«La marca [LLISTA]») i `08-correu-format`.
L'aire de 12 pt damunt la llista (`PrimerSubpuntSpaceBeforePt`) es posa com a
**espai DESPRÉS del paràgraf d'abans**, no com a espai abans de la llista: en
prémer Enter el Word copia el format del paràgraf i cada element en tindria.

## Els requeriments FAVORITS (`CatalegFavorits.ps1`)

L'usuari (desembre 2026): poder marcar un requeriment —o una secció sencera—
com a favorit perquè **surti en vermell** a les pantalles de tria i veure a
simple vista els que més demana. (Primer es deien «importants»; l'usuari va
demanar dir-ne **favorits**.) **Si la marca és d'una secció, només el títol**
surt en vermell, no els punts de dins.

- **On es desa: al node del catàleg** (`"favorit": true` a `REQ1.json`), mai
  als settings del PC. Viatja amb l'`Actualitzar.bat` als altres ordinadors i
  va enganxada al requeriment (si se'l reanomena, la marca el segueix). **No va
  dins d'`ajuda`**: aquells camps estan vigilats i la fitxa és una altra cosa.
  A cap informe no hi arriba: el motor no la llegeix.
- **La clau vella `"important"` encara es llegeix** (`_NodeEsFavorit`, a
  `CatalegJson.ps1`): un catàleg marcat abans del canvi de nom no perd res, i
  l'editor (o la propera marca) la reescriu com a `"favorit"`. Prova.
- **On es marca**: **clic dret** sobre qualsevol línia de l'arbre
  (`Add-MenuFavorit`; les seccions no tenen ⓘ i per això cal) i la casella
  **«Favorit»** de la finestra de la ⓘ (`Show-Ajuda -favorit`,
  `Get-OpcioFavorit`). Hi és a **les dues** pantalles de tria de REQ: el Pas 3
  (`Select-Items`, que fan servir l'assistent, MNS/Transmissió i el pas Projecte
  de Llicència) i la documentació de Llicència (`Select-LlicDocumentacio`). Guard.
- **Com s'escriu**: el lector (`Read-CatalegJson`) apunta a cada element
  `Cami` (els índex de `fills` des de l'arrel) i `Fitxer`; `Set-CatalegFavorit`
  carrega el model de l'editor, **comprova que el títol del node encara és el
  mateix** (si el catàleg ha canviat, no marca res) i escriu amb
  **`_Ed_JsonDeModel`**, el mateix serialitzador de l'editor: el fitxer queda
  com si s'hagués desat des d'allà i el diff d'una marca és una línia. Guard:
  ningú més serialitza el catàleg pel seu compte.
- **L'editor l'ha de CONSERVAR** (`_Ed_NodesFromJson` / `_Ed_NodesToJson`, i
  només s'escriu si és certa). Si no, desar el catàleg esborraria totes les
  marques en silenci; la prova d'anada i tornada ho vigila (validada traient-ho).
- Els punts de Llicència que venen de REQ1 porten l'element a **`Req1El`**, als
  **tres** llocs que munten un punt (guard que els compta).
- **Al mòbil també surten en vermell.** Abans no hi arribaven perquè
  `ExportaDades.ps1` **tria els camps un a un** (Kind/Short/BodyLines/Children)
  i la marca no hi era, i `docs/app.js` tampoc pintava res. Ara `_AmbFavorit`
  afegeix `Favorit: true` a la secció, al punt i al sub-punt, i l'app hi posa la
  classe `favorit` (`estil.css`, el mateix vermell). Arriba als mòbils quan
  `Actualitzar.bat` regenera `docs/dades`. Guards (els comptadors) i
  `prova-mobil.mjs` (validada traient el CSS).

## L'avís d'actualització en obrir el programa (`ComprovaActualitzacio.ps1`)

L'usuari (desembre 2026): «cada vegada que s'obre el programa (si s'obre en
segon pla, en obrir la pantalla) que indiqui que hi ha una actualització i em
doni l'opció d'actualitzar directament».

- **Quan**: Main fa `Request-ComprovacioActualitzacio` en arrencar i cada cop
  que surt de la safata (`Wait-SafataRepos`); el menú (`Add-AvisActualitzacio`,
  al `Shown`) fa la comprovació si s'ha demanat. **No** a cada tornada al menú
  després d'una eina: seria soroll. Guards (validats traient cada crida).
- **Sense aturar res**: el `git fetch origin main` va a GitHub des de la unitat
  de xarxa i pot trigar; es llança com a **procés a part sense finestra**
  (`ProcessStartInfo`, `CreateNoWindow`) i un `Timer` del menú el consulta cada
  segon. Quan acaba, `git log HEAD..origin/main` (local) dona els títols dels
  canvis nous. Si el menú es tanca abans, la pregunta surt el proper cop.
- **El fetch no pot preguntar res**: porta `-c maintenance.auto=false -c gc.auto=0`
  i `GIT_TERMINAL_PROMPT=0` / `GIT_ASK_YESNO=false` (el `geometric-repack` de la
  unitat de xarxa, vegeu més amunt). **Sense xarxa o sense git: silenci.**
- **Sí** → `Invoke-ActualitzarPrograma -SenseConfirmar`: el mateix
  `Actualitzar.bat` de sempre, sense la segona pregunta. **No** → no es torna a
  dir fins que el programa s'obri de nou.
- Proves (`02-eines`): els arguments, el text, i un **git de debò** (un remot
  nu i dos clons): al dia no diu res, amb 2 commits nous els troba, el resultat
  es dona un sol cop, i sense remot calla.

## La FITXA D'AJUDA d'un requeriment: l'interruptor va al costat segur

Cada node d'un catàleg pot portar una clau `ajuda` amb set camps (`norma`,
`enllac`, `criteri`, `vigencia`, `aplica`, `competencia`, `revisat`). Es veu al **Pas 3** (icona ⓘ) i
a la **vista en Word**, en gris. **A l'informe del titular no hi pot sortir
mai**: la fitxa porta el criteri intern —"competència: Indústria; l'Ajuntament
només ho constata"— i en un document municipal seria explicar-li per què no es
pot exigir el que se li acaba de demanar.

**El disseny que ho garanteix, i que no s'ha de girar:** `Build-CatalegBlocs`
té `-AmbAjuda`, **per defecte FALS**, i només el posa `VistaWord.ps1`. És a dir:
**l'informe no ha de treure res, és la vista qui ho ha d'afegir**. Fet a
l'inrevés —emetre-ho sempre i que l'informe ho filtri— un oblit deixaria la
fitxa DINS de l'informe; així, un oblit la deixa fora, que és el costat barat de
l'error. Hi ha un guard que comprova que `-AmbAjuda` només es crida a
`VistaWord.ps1` i un altre que cap `cataleg-*.json` de `docs/dades` (el mòbil)
no en porti.

Tres detalls que ja van costar una volta:

- **`Format-AjudaLinies` (CatalegJson.ps1) és l'ÚNIC lloc** que decideix com es
  llegeix una fitxa. La pantalla i la vista en Word la criden totes dues: si
  cadascuna es fes les seves etiquetes, tornaríem a tenir una vista que diu una
  cosa i un document que en diu una altra (vegeu `_VistaCataleg`).
- **Una fitxa buida val com si no n'hi hagués.** `Read-AjudaNode` torna `$null`
  si els cinc camps són en blanc, i `_Ed_AjudaToJson` no l'escriu. Si no, la ⓘ
  sortiria als 254 punts i no voldria dir res.
- **El clic de la ⓘ es detecta amb `HitTest`**, no comparant coordenades. Un
  `TreeNode.Bounds` **només cobreix el text**: la imatge en queda fora i el clic
  no encertaria mai. `TreeViewHitTestLocations` distingeix `StateImage` (la
  casella), `Image` (la ⓘ) i `Label` (el text), i per això clicar la ⓘ tampoc no
  marca ni desmarca el requeriment. El **cursor de mà** surt del mateix
  `HitTest` al `MouseMove`, i es toca `.Cursor` **només quan canvia**: el
  `MouseMove` salta desenes de cops per segon i assignar-lo sempre fa
  parpellejar el punter. El `MouseLeave` el torna a `Default`, perquè sortint de
  l'arbre per sobre de la icona ja no arriba cap `MouseMove` més.

**L'`enllac` és l'únic camp que NO és una línia de text** (és a
`$Script:AjudaCampsNoText`): a la vista el pinta `Format-Url`, com qualsevol
altre enllaç del catàleg, i al Pas 3 és un botó. Si sortís també com a text, el
mateix URL es veuria dues vegades seguides. Els permalinks es construeixen amb
l'esquema **ELI**, que publiquen tant el BOE (`/eli/es/{tipus}/{any}/{mes}/{dia}/{num}/con`)
com el Portal Jurídic (`/eli/es-ct/{tipus}/{any}/{mes}/{dia}/{num}`); 34 de les
254 fitxes no en tenen, perquè una ordenança municipal, les OME o una norma UNE
no tenen text consolidat en línia, i el guard ho admet sempre que el camp sigui
buit o comenci per `https://`.

**El Pas 3 NO té tooltip de node** (`ShowNodeToolTips`/`ToolTipText`) i hi ha un
guard que ho vigila: amb 254 punts, el globus saltava mentre baixaves la llista
i tapava els del costat. El text es llegeix al panell de la dreta i el criteri, a
la fitxa. L'arbre de **Llicència sí que en conserva** —és un sol informe— i el
guard també ho comprova, perquè si allò canviés el primer guard seria mentida.

### I SI CANVIES COM ES VEU UNA VISTA, PUJA `$Script:VistaWordVersio`

Ja ho diu el comentari de `VistaWord.ps1`, i **així i tot es va oblidar** en
afegir la fitxa d'ajuda: les vistes només es regeneren quan el JSON és més nou
que el `.docx`, o sigui que el `REQ1.docx` de l'usuari no es refeia mai i el
gris no apareixia. Pujar la versió força una regeneració de totes, un sol cop.
El guard de `06-guards.ps1` ara exigeix `>= 9`; si tornes a canviar el format,
puja-la i actualitza el guard.

I una que va sortir d'aquí: **`_Reset-Char` no restablia el COLOR**. Mentre cap
`Format-*` no en posava cap, no podia fer mal; amb el gris de la fitxa, el Word
se l'encomana al paràgraf següent i la vista sencera es tornava grisa a partir
de la primera fitxa. Ara el restableix a `wdColorAutomatic`, que és el que tots
els `Format-*` ja donaven per fet.

**En canviar una norma** cal tocar el text del punt *i* la seva fitxa, i posar
la data nova a `revisat`. El guard de `06-guards.ps1` comprova que cap fitxa no
es quedi sense `norma` ni `criteri`, que `revisat` sigui `AAAA-MM` i que cap
camp estigui mal escrit —un `competència` amb accent es llegiria com a buit
sense dir-ho ningú.

## Llicència, MNS i Transmissió → un document a part

Tot això (l'assistent, `LLIC.json`, la base de dades de llicències, els tres
informes que resulta que són el mateix, i MNS/Transmissió) és a
**`suport/documentacio/llicencia.md`**.

## La capçalera i les conclusions, editables des del programa
Els fan servir **tots** els informes, no pengen de cap rajola del menú i no hi
havia manera d'arribar-hi. Ara hi ha **dos enllaços al costat de «Què vols
fer?»** de la pantalla principal (acció `editcataleg` amb `Doc` = `0 CAPCALERA`
/ `0 CONCLUSIONS`) i l'editor **diu a quin tipus d'informe s'aplica** cada
secció (`_Ed_AplicaText`, reaprofitant el camp de només lectura que a ACT_EXTR
mostra la `[[KEY]]`).

**`0 CAPCALERA.docx` NO es converteix a JSON**: és l'única plantilla de Word de
veritat (escut, la taula del requadre de la «Nota:», les parades de tabulació,
els marges) i no es pot regenerar. El que es fa és **separar les dues coses**:

```
el .docx mana en el FORMAT   (escut, taula, lletra, tabulacions)
el .json mana en el TEXT     (etiquetes, valors fixos, la nota)
```

- **`suport/CapcaleraJson.ps1`**: `_CapBlocsDelXml` (docx → blocs i línies) i
  `_CapAplicaAlXml` (JSON → docx), totes dues **pures i provades sobre el fitxer
  real**. `Sync-CapcaleraJson` regenera el JSON en obrir l'editor —així no pot
  quedar desincronitzat— i `Apply-CapcaleraJson` el torna a escriure en desar,
  amb **còpia de seguretat** al costat.
- **Tot són edicions de TEXT sobre `word/document.xml`**, mai un serialitzador
  d'XML (això ja va corrompre el fitxer un cop i va deixar el programa
  inservible; vegeu la secció de Llicència). El ZIP es reescriu amb
  `ZipArchiveMode::Update`, que només toca aquella entrada.
- **Com es llegeix una línia** (`_CapLiniaDeRuns`): l'etiqueta són els runs en
  **negreta abans del tabulador**, i el valor, els de després. Sense tabulador,
  l'etiqueta és la negreta del principi. En escriure, **tot el text va al PRIMER
  run del grup i els altres es queden buits**: així el `<w:rPr>` (lletra,
  negreta, mida) no es toca mai.
- **Les línies es localitzen per POSICIÓ** (la clau `pN` del JSON), no pel
  contingut: la capçalera té una estructura fixa i el que s'edita és el que hi
  diu, no on va. Per això l'editor **no deixa afegir ni treure línies**
  (`_Ed_CanAddChild` → `$false` per a `capcalera`).
- **Comprovat sobre el `.docx` real**: aplicar el JSON sense canvis no en mou ni
  un byte; canviar una etiqueta només toca aquella línia; i el document segueix
  amb els seus **19 espais de noms**, el `mc:Ignorable` i **cap prefix `ns0:`**
  inventat.
- **`_VistaEsProtegit` ja protegia `0 CAPCALERA*`**, i és el que impedeix que el
  generador de vistes en Word sobreescrigui la plantilla a partir del JSON nou.

### Els enllaços del menú: dues trampes en una
Els enllaços **Capçalera** / **Conclusions** del costat de «Què vols fer?» van
sortir malament de primera:

1. **Un `LinkLabel` té UNA sola lletra per a tot el text**, i amb la Segoe UI del
   programa el llapis `✏️` sortia com un **quadrat**. Als xips de les rajoles sí
   que n'hi ha perquè allà es dibuixa a part, amb `Segoe UI Emoji`
   (`TextRenderer.DrawText`). Als enllaços: **sense emoji**.
   **I passava a TOT el programa** (setembre 2026: «Obre la norma», «Recuperar
   dades», els ✓/⚠ de Configuració, la ⓘ de l'editor…). Ara hi ha
   **`_PosaIcona`** (`UiFinestra.ps1`): dibuixa el símbol amb `Segoe UI Emoji`
   en una imatge i la posa al costat del text (a `_AddPeuBotons`, la clau
   `Icona`). Les fletxes ← → ↑ ↓ sí que hi són a la Segoe UI. **Guard** a
   `06-guards.ps1`: cap símbol al text d'un control sense passar per aquí
   (validat tornant a posar la cadena d'enllaç a «Obre la norma»). Dins d'una
   frase (una etiqueta, un tooltip, un MessageBox) no hi ha manera de posar-hi
   la imatge: allà **es diu amb paraules**.
2. **Un scriptblock SENSE `.GetNewClosure()` no veu els LOCALS de la funció que
   el crea**, només l'àmbit de l'script. El bloc es va posar **abans** de
   declarar `$result` i sense closure: `$result.Choice = …` queia sobre `$null`,
   el menú es tancava i **el programa sortia sense fer res** («es tanca el
   programa i no passa res més»). Ara va **després** de `$result` i **amb**
   closure, com tots els altres handlers de `Select-Mode`.
   - Prova que ho vigila: **cada `$result.Choice =` de `Menu.ps1` ha
     d'anar després de la declaració i dins d'un bloc amb `.GetNewClosure()`**.
     Validada injectant el cas.
   - Ull amb la variant contrària: un scriptblock **sense** closure sí que
     resol bé quan la variable és de l'àmbit de l'**script** (`$propagate` de
     `SeleccioItems.ps1`). El que no veu són els **locals d'una funció**.

### Ancorar el programa a la barra de tasques (`suport/AccesDirecte.ps1`)
**Windows no deixa ancorar un `.bat`** (ni un `.vbs`): només accessos directes
que apuntin a un **executable**. Per això el `.lnk` apunta a
`wscript.exe "<clone>\suport\GenerarInforme.vbs"` — que és exactament el que ja
fa `GenerarInforme.bat` — amb `IconLocation` = `suport\cornella.ico`. Es deixa a
l'**escriptori** i al **menú Inici** (des d'allà se cerca i s'ancora).

- **No s'ancora sol i no s'ha d'intentar**: des del Windows 10, el verb *Pin to
  taskbar* ja no és invocable per codi. Els trucs que corren escriuen al
  registre (`Taskband`) i reinicien l'explorer: són fràgils i poden carregar-se
  la barra de tasques de l'usuari. Es deixa el `.lnk` fet i un clic dret.
- **LA DRECERA HA DE PORTAR L'`AppUserModelID`, i el mateix que el procés.** Sense
  això, per a Windows la icona ancorada i la finestra del programa són **dues
  aplicacions diferents**: l'ancorada surt **sense icona** i en obrir-la apareix
  un **segon botó** a la barra de tasques en lloc d'il·luminar-se el que ja hi
  havia. Va passar exactament així.
  - El procés ja se'l posava (`SetCurrentProcessExplicitAppUserModelID`, a
    `UiComuns.ps1`); el que faltava era **posar-l'hi a la drecera**.
  - `WScript.Shell` **no sap** escriure aquesta propietat: cal
    `IShellLink` → `IPersistFile.Load` → QI `IPropertyStore` →
    `SetValue(PKEY_AppUserModel_ID, …)` → `Commit` → `Save`. Les interfícies es
    declaren amb `Add-Type` i es compilen en viu (mateix patró que
    `_PickFolderModern`), en **C# 5** (PowerShell 5.1 no en compila de més nou).
  - `PROPVARIANT` per a una cadena: `vt = 31` (VT_LPWSTR) i el punter **al byte
    8** (2 del tipus + 6 de reservats), tant a 32 com a 64 bits; s'allibera amb
    `PropVariantClear`. Comprovat amb `Marshal.SizeOf`: `PROPERTYKEY` = 20.
  - **L'identificador està escrit en UN SOL LLOC** (`AccesDirecte.ps1`) i
    `UiComuns.ps1` el llegeix d'allà — per això `UiComuns.ps1` carrega
    `AccesDirecte.ps1` si no hi és. Hi ha prova que compta el literal a tot
    `suport/` i falla si n'apareix un segon (validada injectant-lo).
  - **`IconLocation` amb l'índex** (`…\cornella.ico,0`): sense ell hi ha Windows
    que es queden amb la icona genèrica.
  - **Si ja estava ancorat, s'ha de desancorar i tornar a ancorar**: Windows es
    queda la còpia del dia que es va ancorar. Ho diu el `.bat` i el `LLEGEIX-ME`.
- **…I DESPRÉS ES VA PERDRE LA ICONA.** L'AppUserModelID va arreglar l'agrupació
  i va destapar la segona meitat: **`New-Object System.Drawing.Icon($path)` dóna
  una icona BUIDA amb aquest `.ico`**, perquè el de l'Ajuntament porta **les set
  mides comprimides en PNG** i el GDI+ no les sap descomprimir — és exactament la
  mateixa trampa que ja feia sortir l'escut buit al caixetí de la signatura.
  Abans no es notava perquè la barra de tasques agrupava el programa sota el
  PowerShell i hi sortia **la icona d'ell**; en donar-li identificador propi va
  passar a fer servir la de la finestra, que era buida.
  - **`_IcoTriaFrame` ha passat de `PdfSignar.ps1` a `UiComuns.ps1`**: ara la fan
    servir dos mòduls, i allà és on van els helpers compartits. `PdfSignar` la
    segueix cridant igual.
  - **`_IconaDeIco`** (nova, a `UiComuns.ps1`): llegeix la taula del `.ico`,
    agafa el PNG de la mida demanada i en fa una icona de veritat amb
    `Bitmap.GetHicon()` + `Icon.FromHandle`. Com que `FromHandle` **no** es fa
    seva la nansa, se'n fa un `Clone()` gestionat i es crida `DestroyIcon`.
    Respatller a `Icon(path, Size)` si algun dia el `.ico` porta imatges DIB.
  - **L'escut de la drecera es copia al disc LOCAL**
    (`%LOCALAPPDATA%\InformesCornella\cornella.ico`) i l'`IconLocation` hi apunta:
    **el clone de l'usuari viu en una unitat de xarxa** i l'explorador no és de
    fiar carregant icones d'allà per a un element ancorat. Si la còpia falla, es
    fa servir la del clone.
- `Crear-acces-directe.bat` (arrel) i el pas 4 d'`Instalar.bat` el criden.
- **Obrir el programa en iniciar el Windows** (⚙ Configuració → *Informes
  programa*, desembre 2026): la mateixa drecera a la carpeta d'inici
  (`Set-IniciAmbWindows`, que crida `New-AccesDirecteInformes` amb aquell sol
  destí). L'estat és la drecera, no els settings; **«en segon pla»** és
  l'argument `-SegonPla` de la drecera (`Get-IniciAmbWindowsMode`), que el
  `.vbs` passa al PowerShell i `Main` arrenca directament a la safata.

### El programa és RESIDENT: tancar = safata (`suport/Safata.ps1`)
L'usuari (desembre 2026): «Vull que el programa sempre estigui actiu en segon
pla encara que el tanqui (que es pugui tancar des del menú d'icones ocult)». Els
automatismes els passa el rellotge del programa: amb el programa tancat no
corria cap.
- **Tancar el menú o la X de qualsevol pas** deixa el programa a la safata
  (`Wait-SafataRepos`: cap finestra, `DoEvents` + el rellotge cada minut).
  Un clic a la icona, o tornar-lo a obrir (la segona instància fa `Set` d'un
  esdeveniment amb nom, `Send-SafataObrir`), torna al menú. **Sortir** només
  des de la icona (clic dret), i pregunta.
- **Cap `exit` dins d'una funció del programa** (guard d'AST; només el de `Main`
  abans d'arrencar): la X fa **`Stop-FluxTancat`**, una excepció marcada que
  `Main` converteix en repòs. **Els `catch` dels fluxos l'han de deixar passar**
  (`Test-FluxTancat`) sense ensenyar «Error» — hi ha guard per a l'assistent,
  Seguiment i Llicència. Si n'escrius un de nou que envolti un diàleg, igual.
- **Un error que arriba a `Main` ja no tanca el programa**: es diu i es torna al
  menú. Qui ja l'ha ensenyat ho marca amb `Set-ErrorMostrat`; un flux que
  s'atura després d'avisar (no troba l'Excel, no hi ha Word) fa
  **`Stop-FluxAvisat`**: torna al menú sense dir res més.
- **`[Environment]::Exit` només a `Exit-ProgramaResident`**, que abans treu la
  icona (si no, es queda a la safata fins que hi passes el ratolí) i el
  `running.pid`. Guard.
- **Per què `DoEvents` i no `Application.Run` ni una finestra amagada**:
  `Application.Run` desmunta el context del fil en acabar (la `NotifyIcon` no
  és de fiar que el sobrevisqui), i una finestra «invisible» amb `ShowDialog`
  segueix sent visible per a `FocusProcessWindow`, que la triaria en lloc del
  menú.
- El rellotge (`Invoke-RellotgeAutomatismes`) és **un sol** per al menú i per
  a la safata.
- **Un `.bat` amb una ordre de PowerShell llarga és un niu d'errors**, i per això
  la feina és al `.ps1` (`Invoke-CrearAccesDirecte`). Concretament: **dins de
  cometes dobles el `cmd` NO interpreta el `|`, però sí que deixa passar el `^`
  literal** — o sigui que un `^|` escrit «per si de cas» arriba tal qual al
  PowerShell i peta. Hi ha prova de font que no hi hagi cap `^` dins de cometes
  al `.bat`, i que sigui ASCII pur.
- `Get-AccesDirecteObjectiu` / `Get-AccesDirecteDestins` són **pures** i es
  proven a Linux (destí, arguments entre cometes, icona, barra final del clone).

### El botó 📁 del menú: la carpeta dels informes
A l'esquerra de ⚙, obre la carpeta on es desen els informes. La ruta surt de
**`_ResolveOutputDir`** —la mateixa que fa servir la generació, o sigui la de
**Configuració** amb el seu respatller local—: **cap ruta escrita al codi**, i
hi ha prova que ho vigila (validada injectant una ruta `I:\…`). **No tanca el
menú**: obrir una carpeta no és triar cap opció. L'emoji de carpeta és
**astral** (U+1F4C1) i va amb `ConvertFromUtf32`, mai amb `[char]`.

### `continue` dins d'un `switch` NO continua el `foreach` de fora
Només surt del `switch`; l'execució segueix a la línia de sota, dins de la
mateixa volta del bucle. Va passar al desat de la base de llicències: les
entrades de la documentació del projecte (que no pertanyen a cap bloc de punts)
queien al codi dels blocs i petaven. Solució: `if` + `continue`, no `switch`.
Hi ha una prova que ho deixa escrit **i comprovat** contra el propi PowerShell.

### `break` dins d'un `ForEach-Object` NO és local: se'n va CAP AMUNT
Atura el pipeline i, si dins de la funció no hi ha cap bucle, **trenca el bucle
de qui l'ha cridada**. A *Copiar informes*, la cerca cancel·lable feia
`... | ForEach-Object { ... break }` dins d'`Invoke-CopiarInformes`: cancel·lar
durant la cerca es carregava el **`while ($true)` de `Main`** i **tancava el
programa sencer** —sense error, sense res—. La solució és donar-li un bucle per
trencar allà mateix:

```powershell
do {
    Get-ChildItem ... | ForEach-Object { ...; if (cancel) { $stop = $true; break } }
} while ($false)
```

Hi ha **dues** proves: una que ho comprova contra el propi PowerShell (amb bucle
i sense) i un guard de font que exigeix el `do { } while ($false)` al voltant del
pipeline de `_CopiaInformesCerca`. Compte perquè és **contagiós**: qualsevol
`break` que posis dins d'un `ForEach-Object` té aquest comportament.

## Que una finestra hi CAPIGA sempre (`suport/UiFinestra.ps1`)

En una pantalla més baixa —el PC de casa, o el Windows amb l'escalat al 125%—
diverses pantalles d'aquest programa surten **més altes que l'àrea de treball**,
i els botons de baix queden fora i no s'hi pot arribar. Els casos: l'editor de
catàlegs (`MinimumSize` 836×**700**), la base de llicències i el pas de
documentació (client 1080×660), les actes extraordinàries (1160×**680**).

Es resol en dos temps, i **calen tots dos**:

1. **`AutoScroll = $true` a totes les finestres.** Si s'encongeixen i algun
   control queda per sota, surt la barra vertical. Es deixa que WinForms calculi
   sol la zona a recórrer (`AutoScrollMinSize` a zero): així una graella
   `Dock='Fill'` **segueix encongint-se** com sempre en lloc d'estrenar una barra
   que no calia.
2. **Només quan la finestra no hi cap**: es retalla a l'àrea de treball i,
   **abans**, se li baixa el `MinimumSize` —sense això el Windows es nega a
   encongir-la i el pas 1 no serveix de res—. En aquest cas sí que s'hi fixa
   `AutoScrollMinSize` = **l'alçada de disseny**, que és l'única manera de
   garantir que s'arriba a tot, també al que està ancorat a baix (que si no puja
   i es comprimeix). L'amplada es deixa a 0: els controls ancorats a la dreta ja
   s'estrenyen sols i posar-hi l'amplada trauria una barra horitzontal inútil.
   La finestra també es **corre** perquè quedi sencera dins de l'àrea: una
   centrada que sobresurt per baix també sobresurt per dalt, i llavors ni la
   barra de títol es pot agafar.

- La decisió és **pura** (`_MidaFinestraDinsPantalla`) i es prova a Linux;
  `_AjustaFinestraAPantalla` només l'aplica. Va al **`Shown`**, no abans: fins
  llavors el `ClientSize` encara pot canviar.
- **Per què un fitxer a part i no `UiComuns.ps1`**: el planificador de rutes
  (`rutes/Ruta.ps1`, i `Coordenades.ps1` que el carrega) corre en un **procés
  propi** i no pot carregar `UiComuns.ps1`, que **sí que executa coses en
  carregar-se** (AppUserModelID, icona). `UiFinestra.ps1` només defineix
  funcions, i per això el poden compartir els dos processos sense arrossegar-ne
  els efectes.
- Les pantalles del programa hi entren totes per `_NewForm`; les cinc finestres
  que es fan a mà (dues a `Ruta.ps1`, una a `Coordenades.ps1`, la de progrés a
  `rutes/EinesUi.ps1` i una a `EnviarCorreu.ps1`) criden
  `_AjustaFinestraAPantalla` des del seu `Shown`.
  **Hi ha una prova de FONT que compta els `New-Object …Forms.Form` de cada
  fitxer i exigeix el mateix nombre de crides**, validada injectant una finestra
  òrfena i comprovant que passa a vermell.
- L'ordre al `Shown` importa: **primer `_AvisaSolapaments`, després l'ajust**.
  Al revés, encongir la finestra faria que controls ancorats a baix es trepitgin
  i sortirien avisos de solapament que no són cap defecte.

## El programa no pot deixar penjades les finestres dels altres

L'usuari (octubre 2026): «no em deixa fer servir finestres fora de l'aplicació:
la carpeta de Windows; quan ha generat l'informe no em deixa anar a la finestra
de Word de l'informe (he de tancar el programa)». Tres coses que ho feien, i
totes tres tenen guard a `06-guards.ps1` (validat injectant-les):

1. **L'usuari treballava al Word d'AUTOMATITZACIÓ del programa.** En acabar,
   es feia `$word.Visible = $true` i s'hi obria l'informe: un Word lligat al
   programa, sense avisos (`DisplayAlerts = 0`: tancar sense desar no
   preguntava) i amb les macros permeses. Ara `Show-InformeAlUsuari` tanca el
   Word del programa i obre el document al Word de l'usuari. I l'assistent de
   requeriments ja no arrenca el Word al pas 3 (els catàlegs són JSON): un Word
   amagat vivint mentre l'usuari tria només fa nosa.
2. **Obrir un document des d'aquest procés** (`Invoke-Item`,
   `Start-Process <fitxer>`) fa la conversa DDE amb el Word des del fil de les
   finestres, i just després el programa obre un diàleg o es posa a treballar.
   `Open-PerUsuari` ho fa des d'un procés a part (`rundll32 … ShellExec_RunDLL`;
   les carpetes, `explorer.exe`).
3. **Esperar bloquejant el fil de les finestres**: `ReadToEnd()` de la sortida
   d'un procés (l'AutoFirma, 5-35 s) no atén cap missatge, i qui n'envia un a
   les finestres del programa (l'explorador, el Word) s'hi queda esperant.
   `Wait-ProcesCapturat` llegeix en segon pla i espera amb `WaitForExit(ms)`,
   que en un fil STA sí que atén els missatges enviats.
4. **Un Word o un Excel MIG TANCAT** (novembre 2026: «segueix passant… no em
   deixa fer res a la carpeta fins que no tanqui el programa»). El programa
   feia `.Quit()` i alliberava NOMÉS l'aplicació; cada document, full, rang o
   selecció que havia tocat el PowerShell és una referència COM més, i amb
   referències vives l'`EXCEL.EXE` (documentat) i el `WINWORD.EXE` es queden
   amagats i mig morts **fins que surt el procés del programa**. L'explorador,
   en obrir un document, parla per DDE amb totes les finestres (SendMessage
   sense límit de temps) i es queda esperant la que no contesta; i el Word que
   ha d'obrir l'informe pot anar a parar a la instància mig morta. L'Excel es
   llegeix a cada Pas 2: per això passava «quan s'ha generat un informe o
   similar». Ara **tot** es tanca per `Close-AppOffice` (`OfficeProces.ps1`):
   el PID abans de tancar (Excel: `Hwnd`; Word: un `Caption` únic que hi posa
   `New-WordApp` i `FindWindow('OpusApp')`), `Quit`, `FinalReleaseComObject`,
   el recollidor dues vegades i **esperar que el procés surti** (20 s com a
   màxim, atenent missatges). `Show-InformeAlUsuari` obre l'informe DESPRÉS.
   Cada tancament s'apunta a `%LOCALAPPDATA%\InformesCornella\office-log.txt`
   («NO HA SORTIT» = aquest és el procés que penja). Guard: cap `.Quit()` fora
   d'`OfficeProces.ps1` (validat injectant-ne un a `PdfSignar.ps1`), i proves
   amb processos de debò (un que surt, un que no).
5. **Una finestra del programa PENJADA de l'explorador** (novembre 2026, amb un
   vídeo de l'usuari: clica la carpeta, s'activa un instant però queda DARRERE
   del menú, i el menú torna a ser l'actiu en menys d'un quart de segon). És el
   comportament d'una finestra amb **propietari** d'un altre procés: el Windows
   la manté per sobre del propietari i els dos fils comparteixen l'entrada.
   `ShowDialog()` i `MessageBox.Show()` sense propietari agafen la finestra
   activa (`GetActiveWindow`), que amb l'entrada enganxada pot ser la de
   l'explorador, i la cadena s'autoalimenta. **`_DesenganxaPropietariAlie`**
   (`UiFinestra.ps1`), el primer que fa `_AjustaFinestraAPantalla` (el lloc per
   on passen TOTES les finestres en obrir-se, també les de rutes): si el
   propietari és d'un altre procés, `GWL_HWNDPARENT = 0` (i si l'havia deixat
   desactivat, `EnableWindow`), i ho apunta a
   `%LOCALAPPDATA%\InformesCornella\finestres-log.txt` amb el procés, la classe
   i el títol de qui penjava. **No s'ha pogut veure d'on ve el primer enganxament**
   (no hi ha Windows a les proves): el registre és per saber-ho. Guard validat
   traient-ne la crida.

6. **El CORRECTOR del Word del programa** (desembre 2026, generant la vista de
   REQ1 a `Actualitzar.bat`): «Hay demasiados errores ortográficos o
   gramaticales en Documento3…» és un diàleg **modal** que el `DisplayAlerts`
   no treu. Amb ell obert el Word rebutja totes les crides
   (`RPC_E_CALL_REJECTED`: la vista no es va desar) i tampoc no es deixa tancar
   («hay un cuadro de diálogo abierto»). **`Set-CorrectorDocument`** (`Motor.ps1`)
   amaga els errors **del document** abans d'escriure-hi (vista i
   `Write-InformeDocx`); l'informe els torna a ensenyar abans de desar-se.
   **Mai** `Options.CheckSpellingAsYouType`: és una preferència de l'usuari que
   el Word recorda per a tots els seus documents. Guard a `06-guards.ps1`
   (validat traient-ne la crida).

## Controls que es trepitgen: la tolerància
`_TrobaSolapaments` avisava de pantalles que es veuen perfectament (una etiqueta
que passa **un píxel** per sota d'un radio, el títol i el subtítol de la banda
granat) i l'avís es va tornar soroll que ningú llegia — l'usuari: *«Calen tots
aquests avisos de Pantalla mal col·locada??»*. Ara ha de trepitjar com a mínim
**8 px en les DUES direccions** (`$Script:SolapMinPx`) **i** cobrir el **15%**
del control més petit (`$Script:SolapMinPct`). Amb això calla en els casos reals
que no molesten i segueix cridant quan un botó tapa una etiqueta de debò —que és
com es va trobar el defecte de `Select-LlicFase`, on els botons anaven a una `Y`
clavada al codi i ara surten del **peu real** de l'última etiqueta.

## Pas 2 — origen de l'informe (capçalera genèrica REQ1)
- Al **Pas 2** (capçalera genèrica; les actes extraordinàries es queden igual)
  hi ha una tria **Origen de l'informe**: *Documentació aportada* o *Visita
  d'inspecció* (radios; per defecte "doc"). Segons la tria es mostren uns camps
  o uns altres i canvia la línia **"Objecte:"** de la capçalera:
  - **doc** → camps `NUM_ANOTACIO` + `DATA_ANOTACIO`; Objecte: `Doc. aportada
    amb Núm. d'anotació <NUM_ANOTACIO> del <DATA_ANOTACIO>`.
  - **insp** → camp `DATA_INSPECCIO`; Objecte: `Visita inspecció <DATA_INSPECCIO>`.
    I el **motiu** (`MOTIU_VISITA`: `queixa` / `pla` / `queixa+pla`, obligatori):
    `Visita inspecció 22/10/2026 - Queixa + Pla de verificació 2026` (l'any, el
    de la visita). Inf → GIA Comprovar (abans Excel Comprovar) en depèn; vegeu `documentacio/eines.md`.
- La línia "Objecte:" de `ESTRUCTURALS/0 CAPCALERA.docx` (bloc REQ1) és ara un
  únic placeholder **`<<ORIGEN>>`**, que `Apply-HeaderReplacements` substitueix
  pel text muntat per **`_BuildOrigenText`** (funció PURA, testejada) segons
  `ORIGEN_TIPUS` del `$header`. `<<DATES>>` (actes extraordinàries) NO es toca:
  és un flux diferent.
- **App mòbil (`docs/`)**: el Pas 2 també ofereix la tria d'origen (bloc "Origen
  de l'informe" a `index.html` + `muntarOrigen`/`renderCampsOrigen` a `app.js`),
  però al mòbil el valor **per defecte és `insp` (Visita d'inspecció)**. El
  paquet inclou `ORIGEN_TIPUS` i `DATA_INSPECCIO` (a `HEADER_KEYS`). Al PC, si un
  paquet ANTIC no porta `ORIGEN_TIPUS`, es manté el fallback 'doc'.
- **Reportatge fotogràfic (`suport/Fotos.ps1`)**: amb `ORIGEN_TIPUS='insp'`
  (`_EsVisitaInspeccio`) el Wizard té un **Pas 5 «Fotos»** (`Select-FotosInforme`,
  s'obre sol el diàleg a `$InformesDir` i després a l'última carpeta usada) i
  genera al Pas 6; sense visita d'inspecció el Pas 5 se salta i la barra de passos
  no el mostra (`$Script:PassosAmbFotos`). Al Pas 6 `Convert-FotosInforme` gira
  segons l'EXIF i redueix a 1600 px (JPEG 85) en una carpeta temporal que
  s'esborra després de desar. `Build-Document -fotos` afegeix la frase
  `_ConclusionsAmbFotos` darrere les conclusions i els blocs `_FotosBlocs`
  (`saltpagina`, `conclusiocap` REPORTATGE FOTOGRÀFIC, una `fotos` per fila).
  Disposició (`_FotosFiles`, pura): dues verticals SEGUIDES de costat a 6 cm,
  les horitzontals i una vertical sola en fila pròpia (12 / 6 cm), sense
  reordenar. `Format-Fotos` (Format.ps1) les centra amb tabulacions i posa
  «Foto n» a sota. El títol porta `DespresDeSalt` (`Format-ConclusionHeader
  -DespresDeSalt`): el salt de pàgina ja deixa el cursor en un paràgraf nou i
  buit, i fer-ne un altre deixava una línia en blanc damunt del títol. Sense
  fotos l'informe queda idèntic a abans. Tests:
  `proves/14-fotos.ps1` (amb un Word simulat; el COM real s'ha de provar al PC).

## El MOTOR DE COMPOSICIÓ (`suport/MotorInforme.ps1`)
Ve de la petició de l'usuari: **«el programa el més senzill, estandarditzat i
modulable possible; no vull duplicitats»** — canviar la lletra en un lloc i que
afecti a tot, canviar un requeriment de REQ1 i que canviï a tot arreu, els salts
de pàgina, les conclusions.

**El repartiment és aquest, i val per a tot el programa:**

```
Format.ps1        COM es veu un paràgraf   (lletra, sagnies, espaiats)
MotorInforme.ps1  COM es munta un document (l'ordre, l'aire, els nivells)
els Build-*Blocs  QUÈ s'escriu             (purs: es proven sense Word)
```

### El que hi havia duplicat (i on ha anat a parar)
| Duplicitat | Còpies | On viu ara |
|---|---|---|
| Obrir/desar el `.docx` (~20 l.) | 4 (`Build-Document`, `Build-ActExtrDocument`, `Build-LlicenciaDocument`, `Build-MnsDocument`) | `Write-InformeDocx` |
| Escriure una línia (text + enllaços) | 3 (`$emitLine`, `_LlicEmetLinia`, `_VLine`) | `_BlocsDeLinia` (blocs `cos` + `enllac`) |
| Escriure un punt (número + cos + fills + URLs) | 2 (`_WriteCatalegBody`, `_VistaCataleg`) | `Build-CatalegBlocs` + `Write-Informe` |
| `if ($cfg.SpacerAfterX) { Format-Spacer }` | **34** | `Format-Aire $sel '<clau>'` |
| Salt de pàgina i `OutlineLevel` a pèl | 2 fitxers | `Format-SaltPagina` / `Format-Nivell` |
| Valors i conversions de format | `Seguiment.ps1` en tenia còpia | llegeix `$ReportFormatConfig` + `_CmToTwips`/`_PtToTwips` |

### `Write-InformeDocx`
Nom únic → còpia a `%TEMP%` (si no, el Word obre el fitxer en *Vista protegida*
quan el destí és una unitat de xarxa) → bloc de capçalera → `<<PLACEHOLDERS>>` →
**el cos, que arriba com a scriptblock** → desar, tancar i moure al destí.
- **El scriptblock del cos NO porta `.GetNewClosure()`**, i és a posta: ha de
  veure els locals del `Build-*` **en temps d'execució**, i la closure en
  copiaria els valors del moment de crear-lo (vegeu la secció de les closures).
- **Si el cos peta, el document es tanca** abans de rellançar l'error. Abans
  només ho feia ACT_EXTR; les altres tres deixaven el Word amb un document
  obert i el `%TEMP%` brut.

### Format.ps1 unificat: `_NouParagraf` + `_EscriuRang`, i el format AL RANG
Repàs de setembre 2026, sense canviar cap document (els 19 fitxers d'or idèntics):
- **Tots els `Format-*` comencen amb `_NouParagraf`** (paràgraf nou, sagnia i
  després format de caràcter net): era el mateix pròleg copiat a catorze
  funcions. Des de l'octubre de 2026 **també `Format-Bullet`** (hi posa la seva
  sagnia francesa i el seu espai al damunt): fent-se el seu pròleg, no treia la
  numeració d'una llista anterior.
- **Cap `Format-*` deixa decidir el Word.** `Format-ListItem` (l'única llista de
  Word de debò, la de la MNS) deixava l'estil, la sagnia i la lletra que posa
  `ApplyNumberDefault`, i d'aquí va sortir la MNS d'octubre de 2026 amb un
  paràgraf en Calibri. Ara hi torna a posar el que diu la configuració. **La
  prova de contracte** (`05-composicio`, «MNS i Transmissió SEGUEIXEN
  Format.ps1») escriu informes sencers amb les `Format-*` de debò contra un Word
  simulat que **canvia d'estil com el real** (paràgraf nou = hereta l'anterior;
  posar/treure llista = canvi d'estil i cursor a la lletra de l'estil) i mira
  cada caràcter i cada paràgraf contra `$ReportFormatConfig`. Un informe nou s'hi
  ha d'afegir.
- **Tot s'escriu amb `_EscriuRang`, que retorna el rang escrit**, i la negreta,
  el subratllat, la mida o el color es posen **al rang, mai al cursor**. Activar
  el format al cursor, escriure i desactivar-lo és la trampa que feia sortir
  ítems sencers en negreta; `Format-Item` ja s'havia arreglat, però el títol de
  bloc, el de CONCLUSIONS, la mida dels enllaços i `Type-RichText` (**negreta**
  i //cursiva// del catàleg) encara ho feien així. **Important**: dins d'un
  paràgraf, primer s'escriu tot i després es formata; si s'escrivís darrere d'un
  tros ja formatat, el Word podria encomanar-ne el format al text nou.
- **Guard amb el Word SIMULAT** (`06-guards.ps1`): es carreguen les funcions de
  debò de `Format.ps1` (no els dobles) contra un `Selection` fals en C# que
  apunta cada canvi de format i **a qui** (cursor o rang). Validat tornant a posar
  la negreta al cursor al títol CONCLUSIONS. La prova antiga de `Type-RichText`
  mirava l'estat del cursor en escriure; ara mira el format **final** de cada tros.
- **Les sagnies que han de coincidir, escrites un cop** (`$Script:FmtSagniaPicCm`,
  `$Script:FmtSagniaFillCm`): les claus es mantenen (Seguiment i les proves en
  toquen alguna a part), el que es comparteix és el valor per defecte.
- `ItemSpaceAfterPt` → **`PrimerSubpuntSpaceBeforePt`**: s'aplica com a espai
  ABANS del primer sub-punt; el nom deia el contrari.

### «Ho poso al seu coneixement» SEMPRE separat de la frase d'abans
Petició de l'usuari (setembre 2026): quedava enganxat a la conclusió. Cada
informe hi arriba per un camí diferent (conclusions de REQ1/TERMINI/MNS,
`Write-Tancament` de Llicència, els dos cossos d'ACT_EXTR) i en uns ja hi havia
un paràgraf buit al davant. Per això no es posa un espai a cegues:
`Format-SeparaAnterior` (`Format.ps1`) mira el paràgraf on és i **només** en posa
un si no és buit, i `_EsFraseTancament` (pura) reconeix la frase. Guard a
`06-guards.ps1` sobre els fitxers d'or de **tots** els informes (validat traient
la separació d'un).

**Sense cap conclusió marcada, ni títol CONCLUSIONS ni l'aire del bloc**
(octubre 2026, l'usuari amb dos informes del GIA 361: «si no marco cap
conclusió… no posis el títol CONCLUSIONS i els espais corresponents»). Ho
decideix `_BlocsConclusions` (`Document.ps1`, REQ1/TERMINI/MNS/Transmissió) i el
mateix `_AppendConclusionParagraphsXml` del Seguiment: les frases de sempre
(«Ho poso al seu coneixement…») surten igual, darrere del darrer punt. Els
fitxers d'or de TERMINI i de Transmissió sense punts van perdre `AIRE|conclusions`
(i TERMINI el `CONCLCAP`), i res més.

**…i al novembre de 2026 va tornar a sortir** (GIA 1545), perquè la regla era
bona però **la llista no hi arribava buida**: `Select-Conclusions` tornava
`Data=(,$llista)`. El valor d'una propietat no passa pel pipeline, o sigui que
la coma **només hi afegia una capa**: sense cap conclusió marcada arribava un
element (una llista buida), que comptava com a conclusió → títol i paràgraf
buit; i amb dues, sortien **enganxades** en un sol paràgraf. Ho afectava tot el
que passa per l'assistent i el Seguiment; el mòbil (`Build-ConclusionsFromTitles`)
no. Guard de font + prova de comportament a `06-guards.ps1` (validat tornant-hi
a posar la coma). La lliçó de sempre: **mesurat** amb les funcions de debò, no
deduït.

### `Format-Aire` i les banderes
La clau és el **nom del bloc que s'acaba d'escriure** (`seccio`, `subseccio`,
`item`, `intro`, `introparagraf`, `conclusions`) i `$Script:AireFlagPerClau` la
tradueix a la bandera. **Una clau desconeguda no posa aire i no peta**: un nom
mal escrit no pot afegir una línia en blanc a un informe en silenci.
- **`Test-FormatAire` és pura** i es prova sense Word.
- **`aire` ≠ `espai`**: `aire` depèn d'una bandera; `espai` és una línia en
  blanc **sempre** (el cos fix de TERMINI, l'ANNEX 1).
- A les **vistes** (`-AmbNivells`), l'`aire` torna el nivell d'esquema a cos
  **només si s'ha escrit**: amb l'interruptor apagat el cursor és encara al
  títol, i abans li posava nivell de cos i el treia del panell de navegació.
- **Totes** les vistes són blocs: `Build-CatalegBlocs`, `Build-LlicVistaBlocs`,
  `Build-ActExtrVistaBlocs`, `Build-MnsVistaBlocs` i
  `Build-ConclusionsVistaBlocs` (pures) + `Write-Informe -AmbNivells`. Els
  onze embolcalls `_V*` es van esborrar (setembre 2026); el fitxer d'or de la
  vista de MNS/Transmissió només hi va guanyar les línies `AIRE|`.

### El vocabulari de blocs (`Write-Informe`)
`seccio`, `subseccio`, `etiqueta`, `item`, `cos`, `pic`, `nota`, `enllac`,
`pla`, `continua`, `llista`, `conclusio`, `conclusiocap`, `aire`, `espai`,
`saltpagina`, `fotos` (una fila del reportatge fotogràfic, `Format-Fotos`) i
**`unitat`**.

**`unitat` és la peça que ho fa funcionar.** És el contenidor d'un punt sencer:
- en obrir-se marca que **el pròxim `pic` és el primer sub-punt** → `-First`
  (12 pt en lloc de 6);
- en tancar-se hi posa l'aire d'ítem **només si ha escrit alguna cosa**, de
  manera que l'espai va després de l'ítem **complet** (amb els seus fills i
  enllaços). Això és el que abans feia el `$itemWritten` a mà a cada família.

**`-AmbNivells`** és l'**única** cosa que diferencia una vista d'un informe:
posa l'`OutlineLevel` a cada paràgraf. Els paràgrafs **buits també el tornen a
cos**: el Word l'hereta, i un espaiador després d'un títol es quedaria a nivell
1 i sortiria com una entrada buida al panell de navegació.

**`-SenseCamps`**: a la vista els `[CAMP:]`/`[OPCIO:]` es veuen **tal qual**. És
una vista del **catàleg**, no l'informe d'una activitat. (Primer intent:
passar-hi un diccionari buit. Els deixava **en blanc** i la vista perdia
justament el que hi vas a mirar; ho va enxampar un fitxer d'or.)

**Un tipus de bloc desconegut PETA.** Val més això que generar un document al
qual li falta un tros sense que ho digui ningú.

### Les proves de font que ho mantenen
Quatre guards, tots **validats injectant el cas** i comprovant que passen a
vermell:
1. Cap fitxer fora de `MotorInforme.ps1` crida `_OpenOutputDocument`.
2. Cap fitxer fora de `Format.ps1` llegeix les banderes `Spacer*`.
3. **Cap fitxer fora de `Format.ps1` toca el Word per format**
   (`ParagraphFormat.`, `.OutlineLevel`, `InsertBreak(`). És la invariant que
   fa que «canviar-ho en un lloc» sigui veritat.
4. Cap alineat escrit a pèl a `Format.ps1` (l'únic literal que hi pot quedar és
   el centrat del títol CONCLUSIONS).

### ELS FITXERS D'OR (`suport/tests/dades/emit-*.txt`)
**La xarxa de seguretat per tocar el motor.** Cada fitxer és la seqüència
sencera de crides `Format-*` d'una família, una per línia, tal com les
enregistra `FormatDoubles.ps1`. Es llegeixen com el document:

```
BODY|En relació a la sol·licitud de Modificació NO Substancial …
AIRE|item
LLISTA|
CONCLCAP|CONCLUSIONS
```

- **Per què**: aquest projecte té l'historial de defectes que **no fallen sinó
  que empitjoren en silenci** — un espai que desapareix, un sub-punt que passa
  de 12 a 6 pt, un enllaç que canvia de lloc. Cap prova puntual els veu tots;
  una comparació línia a línia de tot el document, sí.
- **19 escenaris FIXOS** (els N primers ítems de cada secció; cap dada que
  depengui de la data ni de la màquina): REQ1, TERMINI, ACT_EXTR req i fav, les
  7 vistes, els 3 informes de Llicència, la provisional amb ANNEX 1, i
  MNS/Transmissió amb punts de REQ1 i sense.
- Quan una comparació falla diu **la primera línia que difereix**, amb
  l'esperat i l'obtingut: la resta acostuma a ser el mateix desplaçat una
  posició, i abocar-ho tot amagaria la línia que importa.
- **Per refer-los després d'un canvi VOLGUT:**
  ```
  GENINFORME_GOLDEN=1 pwsh -NoProfile -File suport/tests/run-tests-golden.ps1
  ```
  **…i després mira't el `git diff`: és tota la gràcia.** Si el diff no és
  exactament el que esperaves, el canvi no era el que et pensaves. Va passar
  dues vegades el mateix dia (els `[CAMP:]` que es buidaven, i un paràgraf
  duplicat a la vista de TERMINI que hi era des de sempre).

### LLICÈNCIA JA ES MUNTA AMB BLOCS (setembre 2026)
`Build-LlicenciaBlocs` (pura) → `Write-Informe`, com REQ1. Les peces:
`_LlicBlocsDePunt` (un punt: item, sub-punts, «(Quan: …)», comentari i l'ordre
dels enllaços), **`_LlicBlocsPunts`** (seccions, subseccions i textos fixos; el
com s'escriu cada punt li arriba com a scriptblock) i `_LlicBlocsAnnex1`. La
vista de `LLIC.json` (`Build-LlicVistaBlocs`, `VistaWord.ps1`) fa servir la
**mateixa** `_LlicBlocsPunts`: la regla de seccions ja no és a tres llocs.
- Els 4 fitxers d'or de Llicència, **idèntics**. El de la vista canvia en dues
  coses i només aquestes (comprovat per programa): surten les línies `AIRE|`
  —abans la vista posava l'aire per `_VAire`, que els dobles no enregistren; el
  document és el mateix— i s'arregla un defecte que hi havia: el comentari
  s'etiquetava («[No es disposa] ») **abans** de separar-ne l'enllaç, i una
  línia que era només un enllaç sortia com a «[No es disposa] [[URL]]» escrit.
- Blocs nous al motor: **`titolbloc`** (Format-BlockTitle) i **`separa`**
  (Format-SeparaAnterior). Les conclusions i el tancament (`_BlocsConclusio`,
  `_BlocsTancament`, `Document.ps1`) també són blocs: la regla de la separació
  de «Ho poso al seu coneixement» és a **un** lloc per a REQ1, TERMINI, MNS,
  Transmissió i Llicència.
- Guards: `Llicencia.ps1` sense cap `Format-*` directe, i la variable de l'intro
  de secció només dins de `_LlicBlocsPunts` (validats injectant el defecte).

### TOTS els informes passen pel motor (setembre 2026)
Llicència (`Build-LlicenciaBlocs`), MNS/Transmissió (`Build-MnsBlocs`) i ACT_EXTR
(`Build-ActExtrBlocs`) ja són blocs purs com REQ1: **cap família crida les
`Format-*` directament** i hi ha guard que ho vigila (validat injectant-ne una).
Es va fer una família per commit i amb els fitxers d'or idèntics a cada pas.
- **ACT_EXTR decideix ell el primer sub-punt**: allà obre unitat QUALSEVOL text
  que no sigui sub-punt, i els seus pics de 1r nivell no porten mai la separació
  gran. El bloc `pic` accepta per això un `First` ja decidit; si no el porta,
  el decideix el motor, com a la resta d'informes.
- `_WriteActExtrBody` / `_WriteActExtrBodyFav` es queden com a embolcalls
  (les proves hi entren per aquí).
- Les **vistes** d'ACT_EXTR, MNS i conclusions encara escriuen amb els
  embolcalls `_V*` (`VistaWord.ps1`). No és duplicació de cap regla d'informe:
  cada una ensenya un catàleg a la seva manera. Si mai s'hi ha de tocar, el camí
  és el de la vista de LLIC (`Build-LlicVistaBlocs` + `Write-Informe -AmbNivells`).

## ESTRUCTURALS en JSON — FORMAT ESTÀNDARD ÚNIC, editable des del programa
- **Objectiu (petició de l'usuari):** deixar de dependre del Word "rudimentari";
  format estructurat, editable des del programa, amb nivells, negreta/cursiva i
  afegir/treure requeriments. L'usuari va demanar **un únic format estàndard,
  replicable entre tots els ESTRUCTURALS** (mateixos nivells, formats i opcions),
  amb **fills imbricats**.
- **Format estàndard únic** (`suport/CatalegJson.ps1` ho documenta):
  ```
  { "tipus","familia","intro":[<paràgraf>],
    "nodes":[ {"tipus","titol","clau"?,"cos":[<paràgraf>],"fills":[<node>]} ] }
  <paràgraf> = { "runs":[ {"t","b","i"} ], "url": bool }
  ```
  Un **run** és un fragment de text amb negreta (`b`) i/o cursiva (`i`); un
  paràgraf pot ser `"url": true` (enllaç). Els **fills són imbricats de veritat**
  dins cada node (una subsecció conté els seus ítems, un ítem els seus subítems…);
  el **nivell = fondària d'imbricació**, no un camp. El `tipus` de cada node fa
  servir el **MATEIX vocabulari a tots els catàlegs** (petició de l'usuari: "mateixos
  noms a tot") i, amb la `familia`, dona la semàntica. El lector torna a mapar el
  `tipus` al `Kind`/`Style` intern d'abans → **generació byte-idèntica**. Vocabulari:
  - `seccio` — contenidor de 1r nivell (secció de catàleg; grup de conclusions amb
    `titol`=tipus d'informe; secció visual d'ACT_EXTR).
  - `subseccio` — sub-contenidor de catàleg que agrupa els seus ítems (fills).
  - `item` — unitat de contingut (deficiència / conclusió / bloc d'ACT_EXTR).
  - `subitem` — sub-ítem amb pic (fill d'un ítem; a ACT_EXTR = bloc `::CHILD::`).
  - `text` — text/introducció (a ACT_EXTR = bloc `::TEXT::`).
  - `sempre` — (conclusions) frase que s'inclou sempre (`::SEMPRE::`).
  - `nota`/`etiqueta`/`capcalera`/`paragraf` — (ACT_EXTR) estils
    `::NOTE::`/`::LABEL::`/`::HEADER::`/`::CONC::` de l'informe favorable.
  - `intro` (camp de dalt): cos fix (TERMINI no té nodes) o capçalera (conclusions).
  Per família: `cataleg` (REQ1, TERMINI) fa servir seccio→(item|subseccio|text),
  subseccio→item, item→subitem; `conclusions` (0 CONCLUSIONS) fa servir
  seccio→item i seccio `sempre` a l'arrel; `actextr` (ACT_EXTR_REQ/FAV) fa servir
  seccio→(item|subitem|text|nota|etiqueta|capcalera|paragraf).
  - **`clau`**: només a ACT_EXTR. És la `[[KEY]]` funcional (Decret 112) del bloc,
    ara un **atribut a part** (abans vivia DINS el títol junt amb `::CHILD::`). El
    lector reconstrueix la capçalera `"[[clau]] ::TOKEN:: titol"` que espera
    `Build-ActExtrBlocks` (que només fa servir clau + token i **ignora l'etiqueta**),
    de manera que els blocs surten idèntics. Les claus funcionals NO es toquen mai
    (`INCENDIS`, `PAU_CAT/LOCAL`, `VIGILANTS`, `RC`, `MEMORIA_A..G`, `REQ_INTRO`,
    `FAV_*`…). L'editor la mostra en un camp **bloquejat** (mai s'edita des d'aquí).
- **ELS `.docx` JA NO SERVEIXEN PER GENERAR: la font de veritat és el `.json`.**
  `Get-Catalegs` llista **`*.json`** d'ESTRUCTURALS (abans `*.docx`), i
  `$ConclusionsPath`, les plantilles d'ACT_EXTR (`ActExtr.ps1`), el catàleg de
  *Controls periòdics* i `Invoke-GenerateFromPaquet` apunten tots al `.json`.
  **Per què:** l'usuari va apartar els `.docx` (ja no calien) i van
  **desaparèixer del menú** "Requeriment - Nou" i "Ampliació de termini", perquè
  el menú es construïa llistant `*.docx`. `Read-ConclusionsXml` (Seguiment, que
  llegia el `.docx` com a ZIP) també delega ara al JSON.
- **`0 CAPCALERA` es queda en Word**: és una carta amb escut/taula/format real
  (la generació COPIA el .docx i hi substitueix `<<PLACEHOLDERS>>`), no un
  llistat reconstruïble des d'un model de runs. És **l'únic `.docx` que és una
  plantilla de veritat** i **no es pot regenerar**: `Actualitzar.bat` el recupera
  del repositori (`git checkout --`) si falta, en lloc de commitejar-ne l'esborrat.
- **VISTES en Word dels catàlegs** (`suport/VistaWord.ps1` + `suport/GeneraVistes.ps1`):
  la resta de `.docx` d'ESTRUCTURALS són ara **vistes generades des dels JSON**
  per poder consultar tot el contingut (tots els requeriments, totes les
  conclusions…) sense obrir el programa. **El format és EXACTAMENT el de l'informe**:
  criden les mateixes `Format-*` de `Format.ps1` que fa servir `Build-Document`
  (secció en MAJÚSCULES, subsecció subratllada, ítems numerats amb el número en
  negreta, fills amb pic, URLs com a hipervincle, mateixos espaiats). A sobre,
  cada títol rep un **nivell d'esquema** (`OutlineLevel` 1/2/3) perquè surti al
  **panell de navegació** de Word: l'OutlineLevel NO canvia com es veu el
  paràgraf, només el fa navegable. Compte: Word **hereta** el nivell al paràgraf
  següent, per això el cos el torna sempre a 10 (`wdOutlineLevelBodyText`). Es regeneren **en desar des de
  l'editor de catàlegs** (`_Ed_SaveDoc`) i des de **`Actualitzar.bat`** (al pas
  **4b, DESPRÉS del `pull`**: si es fessin abans, es generarien amb la versió
  ANTIGA del programa i un canvi de format no hi arribaria mai — caldria executar
  `Actualitzar.bat` dues vegades), i sobreescriuen el `.docx` del mateix nom (mai
  `0 CAPCALERA.docx`). Quan canvia `$Script:VistaWordVersio` es regeneren **totes**
  una vegada (la versió es desa a `%LOCALAPPDATA%`, no al repositori).
  **Només si el JSON és més nou que la vista** (`_VistaCalRegenerar`): si es
  regeneressin sempre, cada `Actualitzar.bat` faria un commit d'un `.docx` "nou"
  (Word hi posa dates internes) i el repositori s'ompliria de canvis inútils.
  Funcions pures amb tests: `_VistaWordPathFor`, `_VistaEsProtegit`,
  `_VistaActExtrTitol`, `_VistaCalRegenerar`.
- **Lectura** (`suport/CatalegJson.ps1`, headless/testejable): `Read-CatalegJson`,
  `Read-ConclusionsJson` i `Read-ActExtrRecordsJson` tornen EXACTAMENT el mateix
  model en memòria que `Parse-Cataleg` / `Read-Conclusions` / `Build-ActExtrBlocks`.
  El cos s'**aplana** a la mateixa cadena amb marques (`_RunsToMarkup`:
  `**negreta**`, `//cursiva//`, `[[URL]] …`) que ja entenen `Type-RichText`/
  `_SplitTextAndUrls` → **la generació des de JSON és idèntica a la del .docx**.
  `Get-ParsedCataleg`, `Read-Conclusions` i `Parse-ActExtrTemplate` llegeixen
  **NOMÉS el `.json`**. El respatller al `.docx` que hi havia aquí **es va
  esborrar** —vegeu «Res de llegir `.docx` per treure'n contingut», més amunt—:
  els `.docx` d'ESTRUCTURALS ja no són fonts sinó **vistes generades**, o sigui
  que el respatller no hauria fallat, hauria generat un informe silenciosament
  equivocat. Si el `.json` no hi és, peta amb un missatge clar.
- **Conversió inicial**: els 5 JSON es van generar a partir dels `.docx` amb un
  convertidor (Python, a scratchpad) que replica `Parse-Cataleg`/
  `Read-Conclusions`/`Build-ActExtrBlocks` i **comprova byte a byte** que (a)
  `flatten(runs)` reprodueix cada línia original i (b) el model del lector NOU és
  idèntic al del lector VELL (ja validat). Tests a `run-tests.ps1` (`_RunsToMarkup`,
  `_JsonParaToBodyLine`, lectura dels JSON reals amb fills imbricats i records
  ACT_EXTR). Nota: `Type-RichText` tracta `**`/`//` com a spans NO solapats (un
  run és negreta O cursiva, mai totes dues alhora).
- **Editor visual "Editar catàlegs"** (`suport/EditorCatalegs.ps1`, WinForms):
  una sola finestra edita QUALSEVOL ESTRUCTURAL en JSON (desplegable amb tots els
  `*.json`). Arbre de nodes amb **fills imbricats de veritat** (les subseccions i
  els subítems pengen del seu pare) + entrada especial per a la introducció/
  capçalera; a la dreta s'edita títol, **Tipus** (vocabulari unificat; el combo
  s'omple amb `_Ed_TipusOptions $familia $parentTipus` i és **SEMPRE canviable**
  quan hi ha >1 opció) i **cos amb negreta/cursiva reals** (RichTextBox ↔ runs) amb
  botons per inserir `[CAMP:]`/`[OPCIO:]` i enllaços. A ACT_EXTR es mostra a més un
  camp **Clau** (`ReadOnly`) amb la `[[KEY]]` funcional, que no s'edita mai. El tag
  de cada TreeNode duu `ParentNode` (per calcular els tipus vàlids). Es poden
  afegir/eliminar/moure nodes. En desar s'escriu el JSON (sense BOM; `clau` només
  quan té valor) amb **validació** (re-llegeix amb el lector) i **còpia `.bak`** de
  seguretat; l'editor només ESCRIU, la generació no en depèn.
  - **Punt d'entrada**: a la finestra principal (`Menu.ps1`, `Select-Mode`),
    el **xip del document** (REQ1/TERMINI/ACT_EXTR) dels botons de tipus d'informe
    porta un emoji d'editar ✏️; clicar-lo (hit-test del rectangle `DocChipRect`
    via `MouseClick`) obre l'editor centrat en aquell document. Dispatch:
    `'editcataleg' → Show-CatalegEditor -focusDoc <Doc>` (ACT_EXTR → ACT_EXTR_REQ).
  - **Funcions pures testejables** (headless): `_Ed_JsonToModel`/`_Ed_ModelToJson`
    (model editable ↔ JSON; node `@{tipus;titol;clau;cos;fills}`), `_Ed_SegmentsToRuns`
    (fragments RTB → runs, forçant la invariant de no-solapament), `_Ed_CosToRich`/
    `_Ed_RichToCos`, `_Ed_TipusOptions`/`_Ed_DefaultTipus`/`_Ed_CanAddChild`/
    `_Ed_ChildTipus` (vocabulari unificat segons família i tipus del pare). Tests a
    `run-tests.ps1` comproven que model→JSON→lector és **idèntic** a llegir l'original
    (sense pèrdues) per als 5 fitxers. La finestra (WinForms) només es prova a Windows.
  - **Notes d'implementació WinForms** (per no repetir errors): les funcions que
    retornen col·leccions fan servir `return ,$coll` (el `,` evita que el pipeline
    desenrotlli l'ArrayList i trenqui `.Add`); els handlers capturen només `$state`
    amb `.GetNewClosure()`; la reentrada arbre↔editor es controla amb `$state.Busy`;
    el `FormClosing` (no el botó Enrere) fa la pregunta de desar (evita doble prompt).

## Configuració per ordinador (portabilitat)
- El programa és **portable**: cap ordinador nou hauria de necessitar tocar
  codi ni `config.ps1`. Hi ha tres capes de prioritat creixent: valor
  hardcodejat al codi → `suport/config.ps1` (compartit via git, valor per
  defecte comú) → `%LOCALAPPDATA%\InformesCornella\settings.json` (NOMÉS
  aquest PC, mai versionat).
- `suport/Settings.ps1`: `Load-AppSettings`/`Save-AppSettings` (mateix idioma
  que `Save-LastReport`/`Load-LastReport`) + funcions pures testejables
  `_ResolveEffectiveValue` (override si no buit, sino per defecte) i
  `_BuildSettingsOverrides` (què es desa: només els camps que l'usuari ha
  deixat diferents del valor per defecte, mai buits).
- `suport/Configuracio.ps1`: pantalla **⚙ Configuració** del menú principal.
  6 camps (Informes, Excel d'activitats, sortida d'informes, sortida de
  rutes, Drive mòbil, i **carpeta de còpia dels informes** `CopiaInformesDir`,
  que fa servir l'eina *Copiar informes*) amb explorador de carpetes i indicador ✓/⚠ en viu
  (`Test-Path`, no bloqueja desar). Secció "Manteniment": branca + últim
  commit i el botó **🔄 Actualitzar el programa**, que llança el mateix
  `Actualitzar.bat` (`Start-Process`, finestra visible) i tanca l'app —
  `Actualitzar.bat` NO s'ha tocat, segueix funcionant igual en doble clic.
- **Important:** `GenerarInforme.ps1` i `suport/rutes/Ruta.ps1` són processos
  independents (cadascun amb el seu propi `config.ps1`); cada un dot-sourceja
  `Settings.ps1` i aplica l'override pel seu compte, DESPRÉS de carregar el
  seu `config.ps1` i ABANS de derivar-ne res més (p.ex. les subcarpetes de
  Drive a partir de `$DriveBaseDir`).

## Rutes, coordenades i el plànol públic → un document a part

L'eina «Coordenades» (Excel contra façana, el Cadastre) i el plànol públic
d'activitats precintades són a **`suport/documentacio/rutes-i-mapes.md`**.

## Els requeriments d'INCENDIS de REQ1 (agost 2026)

**El RSCIEI que citàvem estava DEROGAT.** El RD 2267/2004 el va substituir el
**Real Decreto 164/2025, de 4 de marzo** (BOE 10/04/2025, en vigor el 10/05/2025),
que a més **modifica el RIPCI (RD 513/2017) i el CTE DB SI**. Si algun dia
tornen a sortir dubtes d'incendis, el punt de partida és aquest, no el del 2004.

- **L'error que es requeria de debò**: les pressions de les BIE deien «45 mm
  entre 5,4 i 8,4 bar; 25 mm entre 3,5 i 6,5 bar» — valors del **RD 1942/1993**,
  derogat. El vigent lliga el mínim al cabal i a la K (25 mm K=42 → 4 bar;
  45 mm K=85 → 3,5 bar) amb un **únic màxim de 9 bar**.
- **Novetats estructurals del RD 164/2025** que toquen el que informem: els
  nivells de risc intrínsec se subdivideixen en **8 subnivells** (abans 3); la
  **configuració tipus E desapareix**; l'article 4 obliga les zones subsidiàries
  de més de **250 m²** (100 m² d'aparcament) a ser sector independent sota el
  CTE; i el CTE guanya l'**ús Almacén**, que compleix amb la taula 1.1 del DB SI 1
  **més** els annexos I-IV del RSCIEI (els trasters de lloguer hi entren sempre).
- **Quan aplica el RSCIEI, la inspecció del RIPCI ja va inclosa dins la del
  RSCIEI** (ho diu la Guia Tècnica a l'article 13): no s'han de requerir totes
  dues.

### El lector de PDF del Drive TALLA el text
`mcp__Google_Drive__read_file_content` retorna com a molt ~293.000 caràcters:
del RSCIEI en donava fins a la pàgina **80 de 107**, i les **seccions 4 i 5 de
l'Annex II** (intervenció dels bombers i resistència estructural) i **tot
l'Annex III** quedaven fora. Amb el text truncat vaig arribar a escriure al pla
que un requisit «no es podia confirmar».

**La via bona**: `mcp__Google_Drive__download_file_content` retorna el fitxer en
base64 i, com que passa del límit, **el harness el desa a un fitxer** en lloc de
posar-lo al context. D'allà es descodifica i s'extreu amb `pypdf`:

```
json.load(<fitxer del tool-result>)['content'] -> base64.b64decode -> .pdf -> pypdf
```

`drive.google.com`, `boe.es` i `codigotecnico.org` els **bloqueja el proxy**
d'aquest entorn (403 al CONNECT): no es poden baixar amb `curl`.

### EDITAR ELS `.json` D'ESTRUCTURALS SENSE EMBRUTAR EL `git diff`
Els catàlegs els desa l'editor amb el **`ConvertTo-Json -Depth 40` del Windows
PowerShell 5.1**, que té un format propi: sagnat **alineat a la columna del
valor**, **dos espais** després dels dos punts, i `'`, `>` i `&` escapats com a
`\u0027`, `\u003e` i `\u0026`. Reescriure el fitxer amb el `json` de Python el
canvia **sencer** i el diff deixa de servir per revisar res.

`scratchpad/psjson.py` (de la sessió, no del repositori) imita aquell format, i
**es valida amb l'anada i tornada sobre el fitxer real**: llegir `REQ1.json` i
tornar-lo a serialitzar ha de donar **els mateixos bytes**. Si algun dia s'ha de
tornar a fer una edició massiva d'un catàleg, aquest és el camí — i la
comprovació d'anada i tornada, la condició per fiar-se'n.

**Convenció de format del catàleg, respectada:** el text **citat en castellà**
va en **cursiva**; el text de connexió en català, pla.

### La prova dels textos fixos no pot exigir-los a TOTES les famílies
La prova «els textos fixos de REQ1 a totes les famílies» descobreix **sola** cada
subsecció amb text fix. En afegir `Incendis :: RSCIEI` va passar a vermell… i no
hi havia cap defecte: **Llicència només expandeix les subseccions que li diu
`LLIC.json`**, i aquella no n'és una. Ara a cada família s'hi comproven **només
els grups que aquella família porta de debò** (`$grupsLlicTF`). Validat injectant
el defecte original —que l'intro no s'emeti— i comprovant que torna a donar
6 FAIL a les tres fases de Llicència.

## Un TEXT FIX pot ser de la SECCIÓ, no només de la subsecció

Ve d'una petició senzilla —moure l'intro de l'article 4 de dins de
`Legalitzacions` a la secció `Instal·lacions`, perquè ara parla també de les
inspeccions— i va destapar que **el text hauria desaparegut de tots els
informes**.

- La regla d'abans era: «una subsecció nova invalida l'intro pendent»
  (`Build-CatalegBlocs`). Serveix perquè l'intro de la subsecció A no surti sobre
  els ítems de la B. Però un intro posat a la **secció** queda abans del primer
  marcador de subsecció, i els seus ítems pengen de les subseccions: el primer
  `SUB` se l'enduia i **no sortia mai**.
- Ara es distingeixen els dos casos: **abans de la primera subsecció = de la
  secció** (sobreviu als canvis de subsecció, surt UN sol cop i **abans** del
  títol de la subsecció); **dins d'una subsecció = d'aquella subsecció** (mor amb
  ella, com sempre).
- **La mateixa regla és a TRES llocs** i s'han de tocar els tres:
  `Build-CatalegBlocs` (`MotorInforme.ps1`), `_LlicItemsAmbUbicacio` +
  `_LlicEscriuPunts` (`Llicencia.ps1`) i `_VistaLlicencia` (`VistaWord.ps1`).
  A Llicència l'intro viatja dins del punt (`Intro`), o sigui que cal el camp
  **`IntroDeSeccio`** —i copiar-lo als **tres** llocs que munten el registre del
  punt, que és on em vaig deixar dos i el text sortia **tres vegades**, una per
  subsecció.
- **Ho va enxampar el fitxer d'or i res més.** La suite no baixava; simplement el
  paràgraf no hi era. És el defecte típic d'aquest projecte: no falla, empitjora
  en silenci.

