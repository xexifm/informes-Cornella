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
   Json.ps1 · Excel.ps1 · Docx.ps1 · Settings.ps1 · Migracio.ps1   (base: no depenen de ningú)
```

**Els que més fan servir els altres** (fitxers que en criden alguna funció):
`Json.ps1` 28 · `Motor.ps1` 20 · `UiComuns.ps1` 19 · `MotorInforme.ps1` 13 ·
`Camps.ps1` 12 · `Excel.ps1` 12 · `Migracio.ps1` 11 · `Activitats.ps1` 10 ·
`CatalegJson.ps1` 9.

**Dependències**: 233 arestes entre fitxers i **cap cicle** (hi ha guard).
`Format.ps1`, `Json.ps1`, `Excel.ps1`, `UiFinestra.ps1` i `Docx.ps1` no depenen
de cap altre fitxer; `MotorInforme.ps1` només de `Camps`, `CatalegJson`, `Format`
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

### 3.2 Partir `PdfSignar.ps1` (1.521 l.) — **proposat, toca la signatura**
Word → PDF, AutoFirma (amb els reintents) i el registre són tres coses. Seria un
tall mecànic com els altres, però la regla és preguntar abans de tocar la
signatura, i les sis rondes de diagnòstic de `signatura-pdf.md` aconsellen fer-ho
en un moment tranquil i provar-ho al PC.

### 3.3 Joc de proves compartit del format de catàleg PC ↔ mòbil (benefici mitjà, risc baix) — **proposat**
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

1. **Partir els 7 fitxers que toquen el límit** (benefici mitjà, risc baix: el
   moviment de funcions és neutre i té les dues comprovacions de la regla 3).
   Si no, el pròxim canvi a qualsevol d'ells obligarà a partir-lo enmig d'una
   altra feina.
2. **`+=` sobre arrays dins de bucles a les eines de dades grans** (95 llocs;
   els que recorren totes les activitats: `rutes/PlanolDades.ps1`,
   `rutes/Coordenades.ps1`, `rutes/Ruta.ps1`, `mobil/ExportaDades.ps1`). A la
   PowerShell 7.5 de les proves és ràpid; a la **5.1 del PC** és quadràtic.
   Mesurat a la 7.5: 8.000 elements, 706 ms contra 22 ms amb una `List`. A la
   5.1 no s'ha pogut mesurar. Benefici: el Plànol i les Coordenades més ràpids;
   risc baix si es fa amb la regla de la coma (`return ,@($l)`).
3. **Tornar a aprimar `CLAUDE.md`** (1.849 línies; ja es va partir un cop per
   aquest motiu): moure les seccions de la capçalera, la safata, els favorits i
   l'avís d'actualització als documents de `documentacio/`.
4. **Restringir els orígens d'EmailJS** al tauler d'EmailJS (`docs/config.js`
   és públic per disseny: la clau pública, el servei i la plantilla hi són a la
   vista de tothom, i qualsevol web podria gastar la quota d'enviaments). No és
   codi: és una opció de seguretat del compte d'EmailJS.
5. **`Select-Mode` (837 línies)**: no partir-lo per partir. Només si s'hi ha de
   tocar alguna cosa gran, separar-ne el pintat de les rajoles i el rellotge.
6. Les propostes 3.2 (PdfSignar) i 3.3 (proves creuades PC ↔ mòbil de
   `docs/app.js`) segueixen pendents i igual de vàlides.
