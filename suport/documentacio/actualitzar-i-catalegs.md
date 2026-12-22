# Actualitzar.bat, els catàlegs de l'usuari i l'avís d'actualització

Tret de `suport/CLAUDE.md` (desembre 2026). Llegeix-lo abans de tocar
`Actualitzar.bat`, `Instalar.bat`, `SincronitzaCatalegs.ps1` o
`ComprovaActualitzacio.ps1`. **La regla curta és a `CLAUDE.md`; aquí hi ha el
perquè, i cada punt ve d'un incident real.**

## El clone viu en una unitat de XARXA: manteniment del git desactivat
- El clone de l'usuari està a una unitat de xarxa (`\\servidor\...`). Allà, el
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

## Publicar sense actualitzar (`Publicacio.ps1`, desembre 2026)
L'usuari: «imagina't que el programa ja és perfecte i no s'ha de tornar a
actualitzar mai més: hi ha alguna cosa del procés d'actualització que el deixi
desactualitzat?». N'hi havia dues, i ara les fa el programa sol:
- el **mapa públic de precintades** (`docs/dades/precintades.json`) i la pujada
  de les **activitats al Drive**: després de cada baixada bona del GIA
  (`GiaBaixada.ps1` → `Start-Publicacio 'tot'`);
- les **dades del mòbil que surten dels catàlegs** i `email-textos.json`: en
  tancar l'editor de catàlegs, en desar els textos del correu del mòbil i també
  cada dia amb la baixada del GIA (`'cataleg'`).

`Actualitzar.bat` ja no fa els passos 6 (activitats al Drive) i 7 (mapa). El pas
de les dades del mòbil (4c) s'hi queda: l'actualització pot portar catàlegs o un
exportador nous.

**Com toca el git, i per què així** (`Invoke-PublicacioGit`):
- Només a `main`, sense rebase/merge a mitges ni `index.lock`, i només si a
  l'índex no hi ha res més que el que es publica.
- **Només `.json` de dalt de tot d'`ESTRUCTURALS` i `docs/dades`**
  (`_PubEsPublicable`). Mai `0 CAPCALERA.docx`: un binari canviat a les dues
  bandes ho ha de decidir `Actualitzar.bat`, amb la còpia i l'avís (vegeu més
  amunt). Tampoc `git commit -- <rutes>`: amb rutes, el commit agafa TOTS els
  fitxers seguits d'aquelles carpetes, la capçalera inclosa.
- **Si el push no va, el commit es DESFÀ** (`reset --soft HEAD~1`, només si
  `HEAD` encara és el nostre). Un commit sense pujar era perillós: el Backup
  d'`Actualitzar.bat` només mirava el `git status`, o sigui que no el copiava, i
  si el rebase petava el `reset --hard origin/main` se l'enduia. Ara el Backup
  també copia el que va en **commits sense pujar** (`merge-base` amb
  `origin/main`, `_CatalegsUnio`), cosa que també protegeix els commits que el
  mateix `Actualitzar.bat` no ha pogut pujar («Es queden en local fins la
  propera»).
- El `git status` es llegeix **sense retallar les línies**: la primera columna
  pot ser un espai (` M ruta`) i la ruta comença sempre a la quarta. Amb un
  `Trim()` la ruta perdia la primera lletra i no es publicava res (ho van
  destapar les proves).
- Mai pregunta res (`GIT_TERMINAL_PROMPT=0`, `GCM_INTERACTIVE=never`) i cada
  ordre té temps màxim (`_PubGit`).
- Proves amb un git de debò i un «GitHub» de mentida (un repositori nu) a
  `tests/proves/19-publicacio.ps1`: només hi van els `.json`, el push que no va
  deixa el clone com estava, una altra branca o codi a l'índex no es toquen.

## QUÈ es pot pujar sol: el repositori és PÚBLIC (`PublicacioFiltre.ps1`, desembre 2026)
Del repàs de seguretat amb l'usuari. Abans es pujava **qualsevol** `.json`
d'`ESTRUCTURALS` i de `docs/dades` sense mirar-ne el contingut; la llista de
còpia oculta del mòbil, amb quatre correus de la feina, va arribar així a
l'historial. Ara, abans de pujar res:
- **Nom:** una llista tancada (`Test-PubNomPermes`). Un fitxer nou a
  `docs/dades` no puja fins que s'afegeix a `$Script:PubDadesPermesos`, a posta.
- **Contingut:** cap correu (fora d'`exemple`/`example`), telèfon ni DNI/NIE
  (`Get-PubDadesPersonals`), i `docs/dades/activitats.json` només si és la DEMO.
- Ho fan servir **els dos camins**: `Invoke-PublicacioGit` (no fa cap commit i
  ho apunta al registre) i `Actualitzar.bat`, que abans del push del pas 5
  crida `suport\ComprovaPublicacio.ps1` (mira els commits locals tal com són al
  commit) i, si diu que no, **no puja res** i els commits es queden en local.
- Hi ha una prova que tots els fitxers que ja hi ha al repositori passen: si
  no, la publicació quedaria aturada el primer dia.

### Tota la informació sensible (desembre 2026)

L'usuari: *«el filtre de publicació hauria de detectar tota la informació
sensible»*. `PublicacioFiltre.ps1` té dues menes de regles:

- **Segures** (`Get-PubDadesPersonals`): correus, telèfons, DNI/NIE, CIF, comptes,
  targetes, Seguretat Social, matrícules, referències cadastrals i claus o
  contrasenyes. No passen mai.
- **Per indicis** (`Get-PubIndicis`): noms de persona, titulars, representants i
  tècnics (es comparen amb la còpia de l'Excel d'aquest PC, `Get-PubConeguts`,
  sense obrir-lo), adreces amb número, ID GIA i camps plens que es diuen
  «titular», «nif»... **El que ja és públic a `origin/main` no torna a aturar.**

Es mira el text tal com es llegeix (`_PubTextPla`): un telèfon partit en dos
trossos de format també es veu. La plantilla `.docx` també es mira. Límits: un nom
poc corrent que no surti al GIA, i les imatges. `precintades.json` porta l'ID,
l'activitat i l'adreça a posta, i cap camp més.

## L'historial reescrit (`suport\historial.txt`, desembre 2026)
Per treure dades personals de l'historial públic, el GitHub pot passar a tenir
un historial **nou** (els mateixos fitxers, uns altres commits). Un
`pull --rebase` damunt d'això tornaria a apilar tot l'historial vell —amb les
dades que es volien treure— i el pas 5 el tornaria a pujar. Per això
`suport\historial.txt` porta un número que **només** canvia quan es reescriu
l'historial: si el del GitHub (`git show origin/main:…`) no és el del clone, el
pas 4 no fa el pull sinó `stash` + `reset --hard origin/main`, i els catàlegs
de l'usuari es tornen a aplicar al pas 4b com sempre. **Si mai reescrius
l'historial, apuja el número al mateix temps**, i abans assegura't que
l'usuari ha passat l'`Actualitzar.bat` que ja ho sap fer i que no li queda
res per pujar (el Backup no troba els commits sense pujar si no hi ha
`merge-base`).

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
