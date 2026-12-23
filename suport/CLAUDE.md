# Notes per a Claude (mantenir entre sessions)

## LLEGEIX AIXO PRIMER: hi ha documents a part

Aquest fitxer s'havia fet de **2.750 linies** i ja no es podia llegir sencer, que
es justament el que el feia inutil. Al desembre de 2026 havia tornat a les
**1.849** i es va tornar a partir: **si una secció només val per a uns quants
fitxers, va al seu document de `documentacio/`, no aquí.** Les tres histories mes llargues -i son
llargues perque cada una recull diverses rondes de diagnostic amb l'usuari, amb
hipotesis ja descartades- viuen ara a part:

| Abans de tocar... | Llegeix |
|---|---|
| `suport/PdfSignar.ps1`, `PdfCaixeti.ps1`, `PdfAutoFirma.ps1`, `PdfCms.ps1` (Word a PDF, AutoFirma, la validesa de la signatura) | **`suport/documentacio/signatura-pdf.md`** |
| `suport/Llicencia*.ps1` (Dades, Blocs, Pantalles i l'assistent), `LlicenciaDb.ps1`, `ModTrans.ps1`, `ESTRUCTURALS/LLIC.json` | **`suport/documentacio/llicencia.md`** |
| `suport/rutes/` (rutes, coordenades, el Plànol activitats, el planol public de precintades) | **`suport/documentacio/rutes-i-mapes.md`** |
| Posar el mobil en marxa (Drive, EmailJS, GitHub Pages) | **`suport/documentacio/DESPLEGAMENT-MOBIL.md`** |
| Provar el programa al PC despres d'una tanda de canvis | **`suport/documentacio/provar-al-pc.md`** (porta un prompt per enganxar) |
| `Seguiment.ps1`, `SeguimentGia.ps1`, `EnviarCorreu.ps1`, `CorreuVia.ps1` (EmailJS / Outlook), `CorreuMobilCua.ps1` / `MobilCua.ps1` / `MobilAutomatic.ps1` (Revisar mòbil, els correus del mòbil), `Informes.ps1`, `InformesClassificacio.ps1`, `InformesEscaneig.ps1` (base d'informes), `ControlsPeriodics.ps1` (+ `ControlsPeriodicsAutomatic.ps1`), `ExcelErrors*.ps1`, `PlaVerificacio*.ps1`, `EditorCatalegs.ps1`, `Recordatoris.ps1`, `Contactes*.ps1` i `PdfText.ps1` (el repàs de contactes), `GiaBaixada*.ps1` i `DevTools.ps1` (baixar la base del GIA sola, l'Edge sense finestra) | **`suport/documentacio/eines.md`** |
| El mapa de mòduls, qui depèn de qui i les simplificacions pendents | **`suport/documentacio/arquitectura.md`** |
| `MotorInforme.ps1`, `Format.ps1`, `Document.ps1`, `CatalegJson.ps1`, `CapcaleraJson.ps1`, `VistaWord.ps1`, `EditorCatalegs.ps1`, `CatalegFavorits.ps1`, els JSON d'`ESTRUCTURALS/` (el motor de composició, els **fitxers d'or**, la fitxa d'ajuda, els favorits, editar un catàleg sense embrutar el diff) | **`suport/documentacio/motor-i-catalegs.md`** |
| `Menu.ps1`, `Safata.ps1`, `AccesDirecte.ps1`, `UiComuns.ps1`, `UiFinestra.ps1`, `OfficeProces.ps1`, `Configuracio.ps1`, `Settings.ps1` (el programa resident, les finestres que no hi caben o que pengen les dels altres) | **`suport/documentacio/programa-i-finestres.md`** |
| `Actualitzar.bat`, `Instalar.bat`, `SincronitzaCatalegs.ps1`, `ComprovaActualitzacio.ps1` (que els catàlegs de l'usuari no es perdin mai) | **`suport/documentacio/actualitzar-i-catalegs.md`** |
| `MemoriaCau.ps1`, `Get-LlibreExcel` / `Read-FullaEstesa` (`Excel.ps1`), qualsevol resultat desat (`Get-ExcelErrorsResultat`, `Get-CxResultat`, `Get-ControlsPeriodicsResultat`, `Get-PvResultat`, la base d'activitats per ID GIA): que les eines no tornin a obrir l'Excel ni a calcular el que no ha canviat | **`suport/documentacio/memoria-cau.md`** |
| Revisar i simplificar l'arquitectura (quan el programa hagi crescut) | **`suport/documentacio/revisio-arquitectura.md`** (prompt per enganxar) |
| Fer una auditoria del programa (buscar defectes, no simplificar) | **`suport/documentacio/auditoria.md`** (prompt per enganxar) |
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
| `.Count` d'un `[pscustomobject]` solt | 1 | res: `if ($x.Count -gt 0)` és fals. Per això `$x = @(if (...) { ... })`, amb l'`@()` per FORA (guard a `06-guards.ps1`) |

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
| `Publicacio.ps1` · `PublicacioAuto.ps1` | **publicar al mòbil i a la web sense `Actualitzar.bat`** (desembre 2026): el mapa públic de precintades i les dades dels catàlegs (`docs/dades`), commit NOMÉS dels `.json` i push; si el push no va, el commit es desfà (`reset --soft`). La llancen la baixada del GIA ('tot'), l'editor de catàlegs i els textos del correu ('cataleg'). Vegeu `documentacio/actualitzar-i-catalegs.md` |
| `MobilCua.ps1` | Què s'ha fet de cada fitxer del mòbil (`mobil-cua.json`: fets i intents), la **reserva** al Drive perquè dos PC no facin el mateix i la passada d'un paquet (`Invoke-MobilPaquet`: 3 intents). També l'estat de «Revisar mòbil» (`Get-MobilEstat`). |
| `CorreuMobilCua.ps1` · `MobilAutomatic.ps1` · `MobilAuto.ps1` | **«Revisar mòbil»** (desembre 2026): tot el que arriba del mòbil, els informes i els **correus** (el mòbil els deixa a la carpeta Entrada del Drive, `correu_*.json`, i el PC els envia amb la Private key d'EmailJS); interruptor A/M, en A cada 5 minuts. Vegeu `documentacio/eines.md` |
| `DevTools.ps1` · `GiaBaixada*.ps1` | **Baixar base GIA** (desembre 2026): un Edge sense finestra governat pel protocol DevTools (clicar pel text, baixar fitxers) i el camí del GIA; la contrasenya xifrada amb DPAPI; els automatismes que llegeixen la base s'hi esperen (`$Script:AutoAbansDeLlancar`). Vegeu `documentacio/eines.md` |
| `SalutDades.ps1` · `SalutExcel.ps1` · `Salut.ps1` · `SalutAuto.ps1` | el **correu al departament de Salut** (desembre 2026): la fulla Salut i les altes, canvis de titular i baixes des de l'últim correu / l'Excel, amb el format copiat de la base / el correu, la finestra i l'A/M / la passada automàtica. Vegeu `documentacio/eines.md` |
| `Esborranys.ps1` | els informes **a mitges**: Enrere al menú, la X o un error no perden la feina (vegeu «ENRERE NO PERD RES» a `documentacio/programa-i-finestres.md`) |
| `Safata.ps1` | el programa **RESIDENT** (desembre 2026): la icona de la safata, el repòs amb els automatismes i què vol dir «tancar» (vegeu `documentacio/programa-i-finestres.md`) |
| `CatalegFavorits.ps1` | les marques dels requeriments (desembre 2026): **FAVORIT** (vermell), **NO USAT** (gris) i **PER DEFECTE**; el clic dret a les pantalles de tria, i escriure-ho al catàleg (vegeu `documentacio/motor-i-catalegs.md`) |
| `ComprovaActualitzacio.ps1` | en obrir el menú, mira a GitHub si hi ha una actualització i pregunta si es fa (vegeu `documentacio/actualitzar-i-catalegs.md`) |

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
| **obrir un fitxer o una carpeta** per a l'usuari | `Open-PerUsuari` (`SegonPla.ps1`), mai `Invoke-Item` / `Start-Process <fitxer>`; un informe acabat de generar, `Show-InformeAlUsuari` (`Motor.ps1`); esperar un procés amb la sortida, `Wait-ProcesCapturat` (hi ha guard dels tres; vegeu «El programa no pot deixar penjades les finestres dels altres» a `documentacio/programa-i-finestres.md`) |
| **tancar el Word o l'Excel** que ha obert el programa | `Close-WordApp` / `Close-AppOffice` (`OfficeProces.ps1`): mai un `.Quit()` a pèl (hi ha guard; vegeu «El programa no pot deixar penjades les finestres dels altres» a `documentacio/programa-i-finestres.md`) |
| **llegir una columna** de l'Excel d'activitats | **pel NOM de la capçalera, mai pel número**: `Get-ColumnesActivitat` / `Get-ColumnesContacte` / `Get-ColumnaEstes` / `_ColumnaPelNom` (`Excel.ps1`), sense cap número «de respatller» ni «la segona que es digui així»; les imprescindibles, amb `Assert-ColumnesExcel` (si no hi és, ho diu). Prova-ho amb `Test-ColumnesBarrejades` (`tests/columnes-barrejades.ps1`). L'exportació del 02/12/2026 va afegir tres columnes a la 66 i a la 94, on es llegia l'Activitat principal, hi va quedar «Sector». Guard a `06-guards.ps1` |
| **les dades d'una activitat per ID GIA** (capçalera, correu, contactes) | `Get-ActivitatsCacheSessio` dins del programa, o `Get-ActivitatsCacheFitxer $fitxer` (`Activitats.ps1`): llegeix el resultat desat a la memòria cau (`MemoriaCau.ps1`) si és del mateix Excel, i si no el calcula i el desa. **Mai `Initialize-ActivitatsCache` directe** (hi ha guard): obrir l'Excel era el que feia lenta la pestanya de l'ID GIA (desembre 2026) |
| **llegir l'Excel** d'activitats o d'establiments | `Read-FullaEstesa` (`Excel.ps1`), sempre: llegeix la **còpia** de l'Excel (`Get-LlibreExcel`) i només l'obre si el fitxer ha canviat. Una altra fulla del mateix llibre, `Get-FullaLlibre $x.Llibre 'nom'`; `$x.Sheet` només hi és amb `-Desa` (guard). Vegeu `documentacio/memoria-cau.md` |
| **un resultat que costa de calcular** (una eina que tarda a obrir-se) | `Get-EmpremtaFonts` de les seves fonts (+ `Get-EmpremtaCodi` si depèn de les regles) i `Read-ResultatDesat` / `Save-ResultatDesat` (`MemoriaCau.ps1`), en **una** funció que és l'únic camí (com `Get-ExcelErrorsResultat`); el que tria l'usuari, després. **Si porta dates**, `ConvertTo-` / `ConvertFrom-TaulaDesada` (com `Get-ControlsPeriodicsResultat`): el JSON les torna en text. Mai un altre format ni una altra carpeta |
| **trobar l'Excel** d'activitats o d'establiments | `Find-LatestBaseExcel` (la més nova de la xarxa i de la local: la baixada automàtica del GIA va a la local) i `Find-LatestBaseExcelIn` (`Excel.ps1`, la carreguen els dos processos): `ExportacioActivitats_AAAAMMDD.xls` / `ExportacioEstabliments_AAAAMMDD.xls` (octubre 2026) i els antics `AAAA-MM-DD ACTIVITATS.xls`; la data d'un `Source`/`Font`, `_ExcelBaseDataDeText`; els missatges, `_ExcelBaseNomText`. Mai un regex de nom a mà |
| llegir o desar **JSON** | `Read-JsonFile` / `Write-JsonFile` (atòmic, sense BOM) i `ConvertTo-Mapa` per passar-lo a hashtable (`Json.ps1`). **Una base que no es pot perdre** (`informes-db.json`, `contactes-db.json`): `Read-JsonFileStrict` (llança si hi és i no es pot llegir: mai una base nova en silenci) i `Backup-JsonFile` abans de desar (les 5 últimes `.bak`). Els altres: si `Read-JsonFile` no ha pogut llegir un fitxer, `Write-JsonFile` després **no hi escriu** (llança), i si era malmès en guarda una còpia `.malmes-…` |
| una **carpeta** dins de `local/` | una clau nova a `Get-LocalSubdir` (`Migracio.ps1`), no un `Join-Path` a mà |
| **una web sense API** (entrar, clicar, baixar) | `DevTools.ps1`: `Start-NavegadorDevTools`, `Invoke-ClicTextDevTools` (pel text que es veu), `Stop-NavegadorDevTools` al `finally`. Proves amb una web de mentida i el Chromium de Playwright (com `18-gia-baixada.ps1`) |
| **pujar al GitHub** des del programa (sense `Actualitzar.bat`) | `Invoke-PublicacioGit` (`Publicacio.ps1`): només `.json` d'`ESTRUCTURALS`/`docs/dades`, mai un binari, mai deixar un commit sense pujar. **El repositori és públic**: el que es puja passa per `PublicacioFiltre.ps1` (llista tancada de noms i cap dada personal, adreça ni clau), també des d'`Actualitzar.bat` (`ComprovaPublicacio.ps1`); un fitxer nou a `docs/dades` s'hi ha d'afegir. Esperar un script en un procés sense interfície: `Invoke-ScriptAmagat` (`SegonPla.ps1`) |
| **una contrasenya**, una clau o un token | `Protect-TextUsuari` / `Unprotect-TextUsuari` (`Xifrat.ps1`, DPAPI d'aquest usuari del Windows, amb un propòsit per secret) a `%LOCALAPPDATA%\InformesCornella\`, com la del GIA, la Private key d'EmailJS i les credencials del Drive; mai al repositori, a `local\` (és a la unitat de xarxa), al registre ni en un camp que l'ensenyi. Les proves canvien les dues funcions per una xifra de mentida (`20-secrets.ps1`) |
| **una petició web** | sense `-UseDefaultCredentials` (dona les credencials del Windows a la web de destí; hi ha guard): el proxy de l'Ajuntament les rep per `DefaultWebProxy.Credentials` (`_NormativaPreparaXarxa`) |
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

**`docs/app.js` diu que «replica EXACTAMENT» la lògica del PC, i des del
desembre de 2026 es comprova de debò**, com `correu.js`:

| | com es comprova |
|---|---|
| `docs/correu.js` | la mateixa selecció de REQ1 pels dos motors i es compara **caràcter a caràcter** (`08-correu-format.ps1`) |
| `docs/app.js` | **prova creuada** (`08-correu-format.ps1`, «El MOBIL munta la SELECCIO i els CAMPS com el PC»): REQ1 sencer pels dos costats, i es compara la selecció que surt d'unes claus, els camps de **cada** punt (nom, tipus, opcions, per defecte) i el text un cop omplerts. Validada injectant tres defectes. A més, els guards textuals de `06-guards.ps1` |

Perquè Node el pugui carregar, `app.js` exporta aquestes funcions pures al final
(`module.exports`, només si hi ha `module`: al navegador no fa res). Si n'afegeixes
una que el PC també té, afegeix-la a l'export i a la prova. `docs/` té sostre de
mida (1.200 línies, amb `app.js` com a excepció a 1.250).

**Els fitxers d'or** (`tests/dades/emit-*.txt`) són la xarxa del motor de
composició. Després d'un canvi **volgut** es refan amb
`GENINFORME_GOLDEN=1 pwsh -NoProfile -File suport/tests/run-tests-golden.ps1`
**i es mira el `git diff`**: si no és exactament el que esperaves, el canvi no
era el que et pensaves (vegeu `documentacio/motor-i-catalegs.md`).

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

## Dues trampes de control de flux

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

Els catàlegs (`ESTRUCTURALS/*.json`) i `0 CAPCALERA.docx` editats al PC de
l'usuari **són l'autoritat**: `Actualitzar.bat` en fa còpia **abans de tocar
res de git**, els committeja, i després del `pull` els torna a aplicar. Un
**binari** canviat a les dues bandes no es fusiona: es queda el del repositori i
el de l'usuari, a la còpia, amb avís. **Res destructiu sense desar-ho abans.**
Ja s'han perdut catàlegs dues vegades per aquí: abans de tocar
`Actualitzar.bat` o `SincronitzaCatalegs.ps1`, llegeix
**`documentacio/actualitzar-i-catalegs.md`** sencer.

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

## Llicència, MNS i Transmissió → un document a part

Tot això (l'assistent, `LLIC.json`, la base de dades de llicències, els tres
informes que resulta que són el mateix, i MNS/Transmissió) és a
**`suport/documentacio/llicencia.md`**.

## Rutes, coordenades i el plànol públic → un document a part

L'eina «Coordenades» (Excel contra façana, el Cadastre) i el plànol públic
d'activitats precintades són a **`suport/documentacio/rutes-i-mapes.md`**.
