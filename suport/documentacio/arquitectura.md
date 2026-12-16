# Arquitectura: el mapa, el que s'ha simplificat i el que queda proposat

> Resultat d'executar `revisio-arquitectura.md` (setembre 2026). Les xifres són
> mesurades amb eines (AST de PowerShell sobre tot `suport/`, sense `tests/`), no
> deduïdes. Quan el programa torni a créixer, torna a executar aquell prompt i
> actualitza aquest document.

## 1. El mapa

**El detall fitxer per fitxer és a la capçalera de `suport/Motor.ps1`**, que és
qui els carrega. Aquí, les capes i qui depèn de qui:

```
                 Menu.ps1 · Wizard.ps1 · Seguiment.ps1          (entrades)
                                   │
   ┌──────────────┬────────────────┼──────────────────┬───────────────────┐
   │ REQ1 i cia.  │ Llicencia*.ps1 │ ActExtr*.ps1     │ eines del menú     │
   │ Capcalera    │ Dades · Blocs  │ Dades · Blocs    │ PdfSignar · PdfUnio│
   │ SeleccioItems│ Pantalles ·    │ Pantalles ·      │ Informes · Copia-  │
   │ Document     │ l'assistent    │ l'orquestrador   │ Informes · Recorda-│
   │ ModTrans   │ LlicenciaDb    │                  │ toris · Controls...│
   └──────┬───────┴───────┬────────┴────────┬─────────┴─────────┬─────────┘
          │  Build-*Blocs (PURES) ──► Write-Informe (MotorInforme.ps1)      │
          │                              │                                  │
          ▼                              ▼                                  ▼
   Camps.ps1 · CatalegJson.ps1      Format.ps1 (COM es veu)       UiComuns.ps1 (finestres)
          │                                                         UiFinestra.ps1
          ▼
   Json.ps1 · MemoriaCau.ps1 · Excel.ps1 · Docx.ps1 · Settings.ps1 · Migracio.ps1   (base: només depenen l'un de l'altre, en aquest ordre)
```

**Els que més fan servir els altres** (fitxers que en criden alguna funció):
`Json.ps1` 28 · `Motor.ps1` 20 · `UiComuns.ps1` 19 · `MotorInforme.ps1` 13 ·
`Camps.ps1` 12 · `Excel.ps1` 12 · `Migracio.ps1` 11 · `Activitats.ps1` 10 ·
`CatalegJson.ps1` 9.

**Dependències**: 233 arestes entre fitxers i **cap cicle** (hi ha guard).
`Format.ps1`, `Json.ps1`, `UiFinestra.ps1` i `Docx.ps1` no depenen de cap altre
fitxer; `Excel.ps1` només de `MemoriaCau.ps1` (la còpia de l'Excel, desembre
2026), i aquest només de `Json.ps1`; `MotorInforme.ps1` només de `Camps`, `CatalegJson`, `Format`
i `Migracio` (tots de més avall). Cap mòdul genèric no crida cap client seu.

## 2. Què s'ha fet (un commit cadascun, tot amb la suite en verd i els 19 fitxers d'or)

| Canvi | Per què | Com es va demostrar |
|---|---|---|
| `Llicencia.ps1` (2.558 l.) → `LlicenciaDades` / `Blocs` / `Pantalles` / `Llicencia` | feia quatre coses | llista de funcions idèntica, or idèntic |
| `Informes.ps1` (1.820 l.) → + `CopiaInformes.ps1` i `ComprovarExcel.ps1` | tres eines en un fitxer | ídem |
| `Informes.ps1` → + `InformesClassificacio.ps1` (octubre 2026): conclusió, tipus i estat de l'activitat, purs; hi baixen `_PropInf` i `_NormalitzaExpedient` | amb els formats antics passava de 1.200 línies; i `_PropInf` a `Informes.ps1` feia un cicle | llista de funcions = foto + les noves − les dues esborrades; guard de cicles; or idèntic |
| `EnviarCorreu.ps1` → + `CorreuVia.ps1` (octubre 2026): les claus d'EmailJS, `Send-EmailJs` i la tria EmailJS / Outlook; l'Outlook s'obre només a `New-OutlookApp` | amb la tria, `EnviarCorreu` i la via haurien depès l'un de l'altre | guard de cicles; llista de funcions = foto + les noves; guard de l'Outlook validat injectant-lo |
| `CorreuEines.ps1` + `CorreuEinesPantalla.ps1` + `CorreuCcoTria.ps1` + `CorreuMobil.ps1` (octubre 2026): els correus de cada eina (via, destinataris, CCO sempre / a triar, text, prova; el correu del mobil), a `correus.json` de `%LOCALAPPDATA%` | cada eina hi registra la seva prova; si les cridés ell, tornaria a haver-hi un cicle | guard de cicles; es carrega abans de les eines |
| `Contactes*.ps1` + `PdfText.ps1` (octubre 2026): el repàs de contactes d'«Actualitzar base» — `Extraccio` i `Regles` purs, `Db` (la base, les correccions, l'ús als correus) i `Pantalla` | un fitxer per cosa; `Get-FitxersPrimerNivell` baixa a `Informes.ps1` perquè el repàs (que el crida `InformesEscaneig`) no depengui del seu client, i el botó d'«Editar base» s'apunta a `$Script:EditarBaseBotonsExtra` | guard de cicles (va donar vermell abans de moure-la); proves amb dades inventades a `11-contactes.ps1`, `12-contactes-correccions.ps1` i `13-contactes-2a-ronda.ps1` (el repàs llegeix tot l'arbre de cada carpeta amb `Get-FitxersContactes`; la base d'informes, només el primer nivell) |
| `RecordatorisPantalla.ps1` (octubre 2026): la finestra de Recordatoris | `Recordatoris.ps1` passava de 1.200 línies | el guard del botó «Automàtic…» la mira allà |
| `ActExtr.ps1` (1.390 l.) → `ActExtrDades` / `Blocs` / `Pantalles` / `ActExtr` | ídem que Llicència | ídem |
| Codi mort fora: `Write-Linia`, `Write-Tancament`, `_WriteActExtrBodyFav`, `_LastRunText` | només els cridaven les proves | AST de tot `suport/` + `.bat` + `.vbs`; llista = foto − 4 |
| Un sol convertidor JSON → hashtable: `ConvertTo-Mapa` (`Json.ps1`) | n'hi havia quatre còpies | proves noves; or idèntic |
| Vistes d'ACT_EXTR, MNS/Transmissió i conclusions en blocs + `Write-Informe -AmbNivells` | quinze embolcalls `_V*` repetien el motor | or idèntic tret de 10 línies `AIRE|` a la vista de MNS (comprovat per programa) |
| Defecte del motor: l'`aire` apagat treia el títol del panell de navegació de la vista | trobat en migrar les vistes | prova que el reprodueix sense l'arranjament |
| `_LlicLletra` a `LlicenciaDades` | era l'únic cicle entre fitxers | guard de cicles, validat tornant-la al lloc vell |
| `CLAUDE.md` 2.058 → ~1.420 línies; les històries de les eines a `documentacio/eines.md` | ningú no el llegia sencer | — |

**Guards nous** (a `tests/proves/06-guards.ps1`, cadascun validat injectant el
defecte): cap fitxer de `suport/` passa de **1.200 línies** (excepcions amb
sostre propi: `PdfSignar` 1.600, `EditorCatalegs` 1.450; `rutes/Coordenades`
en va sortir a l'octubre de 2026 en treure el mapa a `CoordenadesMapa.html`); cap nom de funció definit a **dos fitxers**; cap **cicle** entre
fitxers; `VistaWord.ps1` no crida cap `Format-*` directe.

## 3. Propostes pendents, per benefici / risc

Totes toquen codi que **només corre a Windows** (WinForms, Word, AutoFirma): cap
prova de Linux no les pot validar i canvien, encara que sigui poc, el que es veu.
Per això no s'han fet sense la teva confirmació.

### 3.1 Peu de botons comú — **fet** (a petició de l'usuari)
- `_AddPeuBotons` (`UiFinestra.ps1`, perquè també el fa servir el procés de
  rutes; els `_Style*Button` hi van anar amb ell). **Convenció**: sortir o tornar
  a l'esquerra, avançar a la dreta, l'acció principal al capdavall de la dreta i
  en granat; 32 d'alt, 15 de marge, 10 entre botons, amplada segons el text.
- 36 peus (totes les finestres i diàlegs amb botons de sortir/avançar): 626
  línies fora, 305 dins. Els de la dreta es
  recol·loquen a cada canvi de mida (un panell amb `Dock` o una pestanya encara
  no tenen l'amplada bona quan s'hi posen).
- Canvis que es veuen: els botons que no tenien estil (Seguiment, ACT_EXTR,
  rutes) ara el tenen (al procés de rutes no hi ha el granat i es queden amb
  l'aspecte del sistema); «Enrere» porta sempre la fletxa; «Seguent» ja porta
  la ü; a Enviar correu, «No enviar» i «Enviar» van cadascun a una punta.
- Proves: la col·locació (`_PeuPosicions`, `_PeuAmple`) és pura i es prova a
  Linux; guard: cap botó de peu fet a mà fora d'`UiFinestra.ps1`. La resta, al
  PC (i `_AvisaSolapaments` avisa sol si un botó en trepitja un altre).

### 3.2 Partir `PdfSignar.ps1` (1.521 l.) — **fet** (desembre 2026, amb el vist-i-plau de l'usuari)
Ara són `PdfCaixeti.ps1` (382 l.), `PdfAutoFirma.ps1` (343 l.) i `PdfSignar.ps1`
(696 l.); el sostre propi de `PdfSignar` s'ha tret del guard. Funcions i fitxers
d'or idèntics. El text original de la proposta:

Word → PDF, AutoFirma (amb els reintents) i el registre són tres coses. Seria un
tall mecànic com els altres, però la regla és preguntar abans de tocar la
signatura, i les sis rondes de diagnòstic de `signatura-pdf.md` aconsellen fer-ho
en un moment tranquil i provar-ho al PC.

### 3.3 Joc de proves compartit del format de catàleg PC ↔ mòbil (benefici mitjà, risc baix) — **fet** (desembre 2026)
Fet d'una altra manera que la proposada: en lloc d'un fitxer d'entrades i sortides, el catàleg REQ1 sencer passa pels dos motors amb Node (`08-correu-format.ps1`). El text original:
El format (`[CAMP:]`, `[OPCIO:]`, `**`, `//`, `[[URL]]`) està escrit dues vegades:
`Camps.ps1`/`CatalegJson.ps1` (PowerShell) i `docs/app.js` (1.201 l.). No es pot
fer una sola implementació, però sí un `docs/dades/proves-format.json` amb
entrades i sortides esperades que llegeixin la suite de PowerShell i una prova de
`node` per a `app.js`. Cal decidir si la suite pot dependre de `node`; toca
`docs/`, que és el que publica el mòbil.

### 3.4 Màquina de passos dels assistents (benefici baix ara) — **no, de moment**
Tres assistents (`Wizard.ps1`, `Llicencia.ps1`, `Seguiment.ps1`) fan
`while` + `switch ($step)` amb Enrere/Endavant. Els passos s'assemblen, però
cadascun fa coses entre pas i pas (carregar la base, saltar-ne si és MNS…) que un
genèric hauria d'aprendre amb paràmetres. **Si surt un quart assistent**, llavors
sí: `Invoke-Passos` amb una llista de scriptblocks que tornen `fwd`/`back`/`exit`.

### 3.5 Partir `EditorCatalegs.ps1` (1.371 l.) — **no**
És una sola finestra: els controls es fan referència entre ells per closures
(el patró `$fn` hashtable). Partir-lo escamparia l'estat d'una finestra per tres
fitxers. Té sostre propi al guard perquè no creixi.

## 4. Què NO s'ha de fer, i per què

- **No unificar les pantalles de llista + detall** (`Select-LlicDocumentacio`,
  `Show-LlicenciaDb`, `Select-Items`). S'assemblen de lluny: una és un arbre amb
  camps inline, una altra una graella amb filtres i l'altra una llista amb Id
  Firmadoc. El genèric necessitaria vuit paràmetres per cobrir tres casos, i
  això és pitjor que les tres còpies.
- **No apujar el límit de 1.200 línies** quan un fitxer hi arribi: parteix-lo.
- **No fer una sola implementació del format de catàleg** entre PC i mòbil: són
  dos llenguatges i dues plataformes. El que es comparteix són les proves (3.3).
- **No tornar a escriure `Format-*` des d'una família o una vista**: tot passa
  per `Build-*Blocs` + `Write-Informe` (guards).

## 5. Xifres

| | Abans (b07ff1c) | Després |
|---|---|---|
| Fitxers `.ps1` (sense proves) | 56 | 64 |
| Línies `.ps1` (sense proves) | 30.120 | ~30.180 (les capçaleres dels fitxers nous) |
| Fitxer més gran | `Llicencia.ps1` 2.558 | `PdfSignar.ps1` 1.521 |
| Fitxers de més de 1.200 línies | 6 | 3 (excepcions amb sostre) |
| Funcions | 786 | 769 |
| Cicles entre fitxers | 1 | 0 |
| Proves | 2.544 | 2.558 |
| `CLAUDE.md` | 2.058 línies | ~1.420 |

## 6. Auditoria de desembre 2026 (b03bdad)

Petició de l'usuari: «fes una auditoria del programa, de cara a optimitzar el
codi, errors que puguis trobar, possibles millores». Mesurat amb l'AST de
PowerShell i amb **PSScriptAnalyzer 1.24** (regles de correcció, sense les
d'estil; i les de compatibilitat contra el perfil de **Windows PowerShell 5.1**).

### 6.1 Xifres (contra la taula de la secció 5)

| | Setembre 2026 | Desembre 2026 |
|---|---|---|
| Fitxers `.ps1` (sense proves) | 64 | 121 |
| Línies `.ps1` (sense proves) | ~30.180 | ~50.700 |
| Línies de proves | — | ~15.600 (5.360 comprovacions) |
| Fitxers a menys de 30 línies del límit de 1.200 | — | 7: `SeguimentGia` 1.199, `Ruta` 1.180, `PdfUnio` 1.177, `InformesEscaneig` 1.148, `UiComuns` 1.140, `Seguiment` 1.122, `Menu` 1.106 |
| Funcions de més de 300 línies | — | 8 (`Select-Mode` 837, `Show-LlicenciaDb` 518, `Select-LlicDocumentacio` 485, `Invoke-LlicenciaWizard` 436, `Invoke-ConfiguracioScreen` 391, `Get-ContactesActivitat` 388, `Invoke-InformesDbEdit` 375, `Select-Items` 318) |
| `CLAUDE.md` | ~1.420 | 1.849 |

### 6.2 Defectes trobats

- **`Apply-CapcaleraJson` reescrivia `0 CAPCALERA.docx` encara que la còpia de
  seguretat fallés** (`catch { }` buit). És l'única plantilla que no es pot
  refer. **Arreglat**: sense còpia no s'escriu, i l'editor ja ensenya el
  `Motiu`. Prova a `05-composicio` (validada tornant a posar el `catch` buit: 4
  FAIL).
- **`_CopiaAutoLogPath`** (`CopiaInformes.ps1`) no la cridava ningú. **Esborrada.**
- Res més de correcció: cap `-like` amb `[`, cap `continue` dins de `switch`,
  l'únic `break` dins d'un `ForEach-Object` és el que ja té el
  `do { } while ($false)`; PSScriptAnalyzer no hi troba cap error de
  compatibilitat amb la 5.1 (només marca els tipus que el programa carrega ell
  mateix amb `Add-Type`: Forms, Drawing, Pkcs).

### 6.3 Coses revisades que estan bé (no les tornis a mirar)

- **302 `catch { }` buits.** Mirats els que envolten escriptures de dades: són
  netejes, registres de diagnòstic o alliberaments COM. Els que desen estat
  (`informes-db.json`, `contactes-db.json`) ja passen per `Read-JsonFileStrict`
  + `Backup-JsonFile`. L'únic que deixa perdre alguna cosa és la llista
  d'esborranys pendents del correu (`CorreuVia.ps1`, `Add-CorreuEsborranysPendents`):
  si no es pot desar, només es perd l'avís, no el correu.
- **TLS 1.2** posat a tots els mòduls de xarxa; `Invoke-WebRequest` sempre amb
  `-UseBasicParsing`; els fitxers compartits, amb mutex.
- **Duplicació**: amb finestres de 8 línies normalitzades, pràcticament cap. Les
  finestres de progrés de `PdfSignar` i `CopiaInformes` s'assemblen a
  `Show-ProgresCancel` però **ja està escrit per què no es fonen** (comentari a
  `UiComuns.ps1`, regla 2 de `CLAUDE.md`).
- **Funcions que només criden les proves** (`_CopiaAutoVenciment`,
  `Set-CorreuVia`, `Save-DriveJson`, `_FotoGiraEixos`, `_EsDePrimerNivell`,
  `Test-ProgramacioValida`, `Get-PdfDescripcio`, `Test-GeoCacheEntryValida`,
  `Get-PitjorEstatPlanol`, `_SgResumDeText`): són peces pures que les proves
  fan servir per fixar un comportament. No s'han esborrat; si un dia en
  sobra alguna, abans cal treure'n la prova i mirar què vigilava.

### 6.4 Propostes, per benefici / risc (cap feta sense confirmació)

1. **Partir els 7 fitxers que toquen el límit** — *l'usuari: no, de moment* (benefici mitjà, risc baix: el
   moviment de funcions és neutre i té les dues comprovacions de la regla 3).
   Si no, el pròxim canvi a qualsevol d'ells obligarà a partir-lo enmig d'una
   altra feina.
2. **Fet** (desembre 2026): **`+=` sobre arrays dins de bucles a les eines de dades grans** (95 llocs;
   els que recorren totes les activitats: `rutes/PlanolDades.ps1`,
   `rutes/Coordenades.ps1`, `rutes/Ruta.ps1`, `mobil/ExportaDades.ps1`). A la
   PowerShell 7.5 de les proves és ràpid; a la **5.1 del PC** és quadràtic.
   Mesurat a la 7.5: 8.000 elements, 706 ms contra 22 ms amb una `List`. A la
   5.1 no s'ha pogut mesurar. Benefici: el Plànol i les Coordenades més ràpids;
   risc baix si es fa amb la regla de la coma (`return ,@($l)`).
3. **Fet** (desembre 2026, 1.849 → 584 línies): **Tornar a aprimar `CLAUDE.md`** (1.849 línies; ja es va partir un cop per
   aquest motiu): moure les seccions de la capçalera, la safata, els favorits i
   l'avís d'actualització als documents de `documentacio/`.
4. **Restringir els orígens d'EmailJS** al tauler d'EmailJS (`docs/config.js`
   és públic per disseny: la clau pública, el servei i la plantilla hi són a la
   vista de tothom, i qualsevol web podria gastar la quota d'enviaments). No és
   codi: és una opció de seguretat del compte d'EmailJS.
5. **`Select-Mode` (837 línies)**: no partir-lo per partir. Només si s'hi ha de
   tocar alguna cosa gran, separar-ne el pintat de les rajoles i el rellotge.
6. **Fetes** (desembre 2026): les propostes 3.2 (PdfSignar) i 3.3 (proves creuades PC ↔ mòbil de
   `docs/app.js`).

## 7. Història: el codi clonat i els fitxers mal posats (setembre 2026)

Tret de `suport/CLAUDE.md` al desembre de 2026. Les regles que en van sortir
són a `CLAUDE.md` (regles 1-4); aquí hi ha els casos.

### El codi que estava CLONAT (i què va destapar desclonar-lo)

Ve de l'auditoria d'arquitectura. La lliçó general: **cada còpia s'havia anat
separant de les altres, i les diferències no eren variants volgudes sinó
defectes**. Desclonar no era estètica — era la manera de trobar-los.

#### `suport/Excel.ps1` — un sol lector de la fulla «Estès»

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

#### El Word s'obre en UN sol lloc

`New-WordApp` (`Motor.ps1`) ja feia tres coses que calen sempre: la guarda del
`$null` amb un missatge útil, `Visible`/`DisplayAlerts`, i sobretot
**`AutomationSecurity = 1`**, que és el que impedeix que el Word obri en **Vista
protegida** els fitxers d'una unitat de xarxa — i els informes són a
a la unitat de xarxa (`I:\…`), que és exactament el cas per al qual aquella línia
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

#### El correu: `_CosAHtml` i `_OmpleVariables`

`_RecCosHtml` (Recordatoris) i `_ControlsCpEmailHtml` (Controls periòdics) eren
**idèntiques línia a línia**, el mateix estil inline inclòs; i hi havia **tres**
bucles iguals per substituir les variables `{X}`. Ara l'HTML el fa `_CosAHtml` i
el bucle `_OmpleVariables`; **el mapa de variables el segueix posant cada eina**,
que és l'única cosa que difereix. Hi ha guard perquè l'estil inline no es torni a
copiar.

El defecte dels **dos URLs a la mateixa línia** que això va destapar està explicat
a la secció de *Recordatoris periòdics* de `documentacio/eines.md`.

#### `Show-EditorAssumpteCos` — les tres pantalles d'«assumpte + cos»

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

#### Les finestres de progrés: per què NO s'han fos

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

#### Els guards que ho mantenen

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

### On viu cada cosa: dos fitxers que estaven al lloc equivocat

Del mateix repàs d'arquitectura. Aquí no hi havia còpies —hi havia codi
**compartit vivint dins d'un dels seus clients**, que és el que fa que un
projecte sembli més embolicat del que és.

#### El motor de composició depenia del seu client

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

#### `Seguiment.ps1` tenia tres coses que no hi pintaven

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
