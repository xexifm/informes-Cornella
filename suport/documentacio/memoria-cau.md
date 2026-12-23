# La memòria cau: que les eines no tornin a llegir ni a calcular el que no ha canviat

Desembre de 2026. Primer va ser un estudi i després la feina; aquí hi ha totes dues coses.

L'usuari:
- «hi ha moltes eines del programa (per exemple Excel Errors) que cada vegada que s'obren tarden molt en carregar, això s'hauria de solucionar d'alguna manera i que es carregui cada vegada que hi ha algun canvi en alguna font de dades de la que depèn l'eina»;
- (la seva idea) «potser l'Excel d'activitats s'hauria de convertir a json cada vegada que es carrega […] les eines ja tindrien el json llegit i els resultats fets (deures fets)»;
- «fes-ho de manera òptima perquè hi hagi les menys transformacions de dades possibles i es pugui reaprofitar per tot el programa sense duplicitats».

## 1. L'estudi: què llegia cada eina en obrir-se

| Eina | Fonts | Què costava |
|---|---|---|
| Pestanya de l'ID GIA (informes, Act. extr., Llicència), correus, recordatoris, repàs de contactes, Actualitzar base | Excel d'activitats | obrir l'Excel + un bucle de 4.000 files (ja tenia memòria cau des del desembre de 2026: `activitats-cache.json`) |
| **Excel Errors** (finestra, els tres llistats del correu, l'automàtic) | Excel (Estès + Recreatives), base de contactes, el programa (les regles) | obrir l'Excel + recórrer les 4.000 files cel·la a cel·la + llegir la base de contactes |
| **Inf → GIA Comprovar** | base d'informes (`informes-db.json`), Excel | llegir un JSON gran (lent al PowerShell 5.1) + obrir l'Excel |
| Controls periòdics, Pla de verificació | Excel (+ base d'informes el Pla) | obrir l'Excel |
| Plànol activitats, Ruta, Precintades, Coordenades (procés de rutes) | Excel d'activitats i d'establiments | obrir l'Excel (un o dos) |
| Seguiment GIA | Excel | obre l'Excel **i ha de fer-ho**: copia la fulla amb el format i l'exporta a PDF |

**Totes llegien l'Excel pel mateix lloc** (`Read-FullaEstesa`, `Excel.ps1`), i cada una l'obria per COM. És el
que costa més: arrencar l'Excel, obrir un `.xls` de 4.000 files per 130 columnes des de la xarxa i portar-ne
les cel·les. Són uns quants segons cada vegada, i ho feien totes.

**Mesurat aquí** (pwsh 7, Linux; al PowerShell 5.1 del PC tot és més lent, però en la mateixa proporció):

| | temps |
|---|---|
| desar una còpia de 4.200 × 135 cel·les (binari comprimit, C#) | 0,2 s (1,8 MB) |
| llegir-la | **0,16 s** |
| compilar el C# (un cop per procés) | 0,3 s |
| el bucle de `Initialize-ActivitatsCache` sobre 4.200 files | 0,8 s |
| llegir el resultat desat de les activitats (JSON d'1 MB) i refer-lo | 0,07 s |

D'aquí surten les dues decisions:
- **La còpia de l'Excel, no en JSON.** Un JSON de mig milió de cel·les es llegeix molt a poc a poc al PowerShell 5.1, igual que un bucle de PowerShell per cel·la. El C# ho fa en dècimes.
- **Els resultats que costen de calcular també es desen.** La còpia de l'Excel s'estalvia l'Excel, però no el bucle (0,8 s aquí, el doble al PC) ni la lectura d'altres fonts.

## 2. Com és: dues peces, per a tot el programa

**`MemoriaCau.ps1`** (només defineix; la carreguen el programa i el procés de rutes, abans d'`Excel.ps1`):
- `Get-EmpremtaFonts @(fonts)` és la ruta, la mida i la data de cada fitxer. Si és la mateixa, el que es va calcular amb aquelles fonts encara val.
- `Get-EmpremtaCodi` és un resum dels `.ps1` del programa. Un resultat calculat amb les regles d'abans no val després d'un `Actualitzar.bat`.
- `Read-ResultatDesat` i `Save-ResultatDesat` desen i llegeixen `{ v, clau, dades }` a `%LOCALAPPDATA%\InformesCornella\memoria-cau\`.
  - **No va a `local\`** (és a la unitat de xarxa) **ni al repositori**: porta noms, adreces i contactes.

**La còpia de l'Excel** (`Excel.ps1`, `Get-LlibreExcel`):
- `Read-FullaEstesa` ja no obre l'Excel per llegir: demana el llibre a `Get-LlibreExcel`.
- Si la còpia és del mateix fitxer, la llegeix. Si no, obre l'Excel **un cop**, en llegeix **totes les fulles** i desa la còpia.
- **Cap transformació**: les matrius són exactament les de `UsedRange.Value2`, amb els seus tipus (text, double, bool, error, buit), 1-based. Els cossos de totes les eines reben el mateix context de sempre i no s'ha tocat cap cos.
- Una altra fulla del mateix llibre: `Get-FullaLlibre $x.Llibre 'nom'` (així ho fa `Get-AforamentsLlibre` amb Recreatives). `$x.Sheet` (la fulla per COM) **només existeix amb `-Desa`**; hi ha guard.
- Hi ha un fitxer per tipus d'Excel (`llibre-exportacioactivitats.bin`, `llibre-exportacioestabliments.bin`): l'Excel d'un dia nou trepitja el del dia d'abans.
- Obrir i tancar l'Excel continua en **un sol lloc** (`_AmbLlibreExcel`).

**Els resultats desats** (els «deures fets»), cada un amb les seves fonts:

| Nom | Qui el calcula (l'únic camí; hi ha guard) | Fonts de l'empremta |
|---|---|---|
| `activitats` | `Get-ActivitatsCacheFitxer` (`Activitats.ps1`) | l'Excel |
| `excel-errors` | `Get-ExcelErrorsResultat` (`ExcelErrors.ps1`) | l'Excel, la base de contactes, el programa |
| `inf-gia-comprovar` | `Get-CxResultat` (`ComprovarExcel.ps1`) | la base d'informes, l'Excel, el programa |
| `controls-periodics` | `Get-ControlsPeriodicsResultat` (`ControlsPeriodics.ps1`; la finestra i l'automàtic) | l'Excel, el programa |
| `pla-verificacio` | `Get-PvResultat` (`PlaVerificacio.ps1`) | l'Excel, la base d'informes, el programa |

**Les dues últimes porten DATES** (l'ordre, el vermell i els indicadors en depenen) i el JSON no en té: una
`DateTime` hi entra en text i en tornaria en text (al 5.1, en `\/Date(...)\/` i en UTC), i un enter torna `Int64`
al pwsh 7 i `Int32` al 5.1. Per això passen per **la taula desada** (`ConvertTo-TaulaDesada` /
`ConvertFrom-TaulaDesada`, `MemoriaCau.ps1`), la mateixa per a totes dues:
- les claus un sol cop, **el tipus de cada clau** i una fila (array) per objecte; la data, amb `ToBinary()`;
- torna exactament el que va entrar: hashtables o `PSCustomObject` amb les propietats en el mateix ordre, i cada valor amb el seu tipus;
- si hi ha un valor que no sap tornar igual (un tipus que no és text, bool, nombre o data, o una clau que barreja tipus), **no es desa** i es torna a calcular: millor lent que diferent.
- Mesurat (pwsh 7, 1.500 files × 23 claus): llegir-la 0,08 s. Amb un `New-Object datetime` per data eren 0,6 s: cap funció ni `New-Object` per cel·la.

El Pla desa també els informes per GIA (una fila per informe, amb el GIA; `_PvInformesATaula` / `_PvInformesDeTaula`).
Els programes signats i les previstes (`Read-PvDades`, `Read-PvPrevistes`) **no** hi entren: són petits i els canvia l'usuari.

El que tria l'usuari **no** entra al resultat: es fa després, sobre el resultat. Així, canviar la tria no
obliga a tornar a calcular res. Són els tipus marcats, les tretes dels llistats i els descartats.

**Qui ho deixa fet abans que ningú ho obri:**
- la **baixada diària del GIA** (`ExportaDades -Activitats`, en un procés a part): la còpia de l'Excel, les activitats, l'Excel Errors, l'Inf → GIA Comprovar, Controls periòdics i el Pla;
- l'**Actualitzar base automàtic** (`BaseInformesAuto.ps1`): l'Inf → GIA Comprovar i el Pla (la base d'informes nova els canvia) i l'Excel Errors (la mateixa passada refà la base de contactes).

**Si alguna cosa falla** (no es pot compilar el C#, la còpia està malmesa, no hi ha `%LOCALAPPDATA%`), tot va
com abans: s'obre l'Excel i es calcula. Ho comproven les proves (`22-memoria-cau.ps1`).

**Quan s'ha de tornar a calcular igualment** (la primera obertura després d'un `Actualitzar.bat`, o d'un
*Actualitzar base* a mà), l'Excel Errors triga menys des del desembre de 2026. Amb 1.470 activitats (pwsh 7),
les comprovacions han passat d'uns 6-10 s a 2-4 s. El que més costava era comparar el domini de cada correu amb els
comuns (`_CtDominiSemblant` ara se'n recorda) i dos blocs cridats una seixantena de vegades per fila.

## 3. El que queda (per si encara n'hi ha alguna de lenta)

S'ha de **mesurar al PC** abans de fer-ho (regla 7 de `CLAUDE.md`):
1. **Seguiment GIA** continua obrint l'Excel, i és a posta: copia la fulla amb el format i en fa el PDF. Es podria llegir de la còpia i fer l'`.xlsx` sense Excel (com l'exportació de l'Excel Errors), i deixar l'Excel només per al PDF. Seria una feina mitjana.
2. ~~Controls periòdics i Pla de verificació~~: fet (desembre 2026, l'usuari: «Fes Controls i Pla»).
3. **La base d'informes** (`informes-db.json`) es llegeix sencera a *Editar base*. Al PowerShell 5.1, un JSON gran és lent. Si es nota, la solució és la mateixa: un resultat desat amb la seva empremta, no un altre format.
