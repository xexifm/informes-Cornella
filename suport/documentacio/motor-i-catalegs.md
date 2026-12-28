# El motor de composició i els catàlegs

Tret de `suport/CLAUDE.md` (desembre 2026), que s'havia tornat a fer massa llarg.
Llegeix-lo abans de tocar `MotorInforme.ps1`, `Format.ps1`, `Document.ps1`,
`CatalegJson.ps1`, `CapcaleraJson.ps1`, `VistaWord.ps1`, `EditorCatalegs.ps1`,
`CatalegFavorits.ps1` o qualsevol JSON d'`ESTRUCTURALS/`.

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

## Les llistes d'opcions: `[OPCIO: nom | | @L20]` (`suport/epigrafs.json`, desembre 2026)

Els tres punts de *Classificació* de REQ1 (L20/2009, L18/2020 i D112/2010) trien
l'epígraf en un desplegable. Les opcions no són al catàleg sinó a
**`suport/epigrafs.json`** (`L20`: annexos II i III; `L18`: annex; `D112`: annex
I), i el catàleg només hi porta la referència `@L20`.

- **Per què a part:** la L20/2009 en té més de 200. Dins del text, l'editor de
  catàlegs i la vista en Word n'ensenyaven pàgines senceres.
- **S'expandeixen només a `Get-ParsedCataleg`** (`Expand-LlistesOpcions`): els
  informes, el Pas 3 i l'exportació al mòbil, que rep el desplegable ja fet.
  L'editor i la vista fan servir `Read-CatalegJson` i veuen `@L20`.
- Una llista que no hi és **llança**: si no, `@L20` sortiria escrit a l'informe.
- **El primer valor és buit a posta**: un epígraf triat per defecte seria una
  classificació equivocada que no es veu.
- **No s'omple amb l'epígraf de l'Excel del GIA, i és a posta** (l'usuari,
  desembre 2026): el requeriment es fa justament quan l'activitat està mal
  classificada, o sigui que proposaria l'epígraf equivocat.
- Text literal de la llei; el que s'ha retallat porta «…». Els «[No vigent]» no
  hi són. **Si la llei canvia, es toca aquest fitxer** i es torna a exportar el
  catàleg del mòbil (hi ha prova que no hi quedi cap `@`).
- Els noms dels camps són nous (`Classificació L20`, `Classificació L18`): els
  d'abans eren de text lliure, i un valor recuperat que no és a la llista no es
  veuria al desplegable però sortiria a l'informe.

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
  `Cami` (els índex de `fills` des de l'arrel) i `Fitxer`; `Set-CatalegMarca`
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

### Les altres dues marques: NO USAT (gris) i PER DEFECTE (desembre 2026)

Van exactament pel mateix camí que el favorit (clic dret, node del catàleg,
`Set-ElementMarca`, l'editor les conserva). La taula de marques és
`$Script:CatalegMarques`: afegir-ne una és una línia allà, el text del menú i els
llocs on es llegeix (`CatalegJson.ps1`) i es conserva (`EditorCatalegs.ps1`).

- **`"nousat"`**, en gris clar. L'usuari: «hi ha requeriments que no poso mai
  […] vull poder marcar en un gris claret aquells que no uso mai». Només és color:
  el punt es pot marcar igual. És **contrària** a favorit: posar-ne una treu
  l'altra. **El gris d'una secció s'estén a tot el que hi ha a dins** (el vermell
  no), menys als favorits. Ho decideix `_ColorMarca`, pura, i per això es
  repinta l'arbre sencer (`_PintaArbre`) i no només el node.
- **`"perdefecte"`**: el punt surt ja marcat a la documentació (ABANS i
  DESPRÉS) de Llicència. L'opció només és al menú d'aquelles pantalles (vegeu `llicencia.md`).
- Els punts **propis** de `LLIC.json` també es marquen (`_LlicElementPropi`), al
  seu fitxer. I `_LlicSeccionsSenseSubseccions` copia la secció **sencera**: quan
  només en copiava el títol i els punts, al pas Projecte les seccions perdien el
  camí i no es pintaven ni es podien marcar.
- Al mòbil el gris hi arriba com a `NoUsat`, amb l'herència ja resolta.

**EL FILTRE PER MARQUES** (desembre 2026): tres caselles, *Favorits / Normals / No
habituals*, a tot arreu on es trien requeriments (`Add-FiltreMarques`: Pas 3,
documentació de Llicència i la base de llicències amb «Mostra TOTS»; al mòbil,
`docs/marques.js`). Un sol filtre recordat per a totes les pantalles del PC
(`filtre-requeriments.json`, LOCALAPPDATA) i un altre per al mòbil
(`localStorage`). Les regles són a `_PassaFiltreMarques` i a `_ArbreVisible`,
pures, i **repetides a `passaMarca` (`docs/marques.js`)**: si en canvies una, canvia
l'altra.
- **El que està marcat es veu sempre**: cap punt de l'informe pot quedar amagat.
- El que hi ha dins d'una secció, subsecció o punt **favorit** entra amb els
  favorits (menys els grisos), encara que es pinti en negre.
- Els sub-punts segueixen el seu punt, menys els grisos. Cap casella = totes.
- Marcar una secció, un punt o «Marcar-ho tot» **no marca el que està amagat**.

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
  inservible; vegeu `llicencia.md`). El ZIP es reescriu amb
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
  copiaria els valors del moment de crear-lo (vegeu les trampes de les closures a `CLAUDE.md`).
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
  esborrar** —vegeu «Res de llegir `.docx` per treure'n contingut», a `CLAUDE.md`—:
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
