# Posada en marxa del mòbil

Guia per deixar operatiu el flux **preparar informe des del mòbil**. Segueix
els blocs en ordre. Un cop fet, no hauràs de tornar-hi: tot s'actualitza sol.

> **Privadesa.** Les dades d'activitats (noms i adreces) **no** es pugen mai al
> GitHub públic: viuen només a la teva carpeta privada de Google Drive. El
> GitHub públic només conté plantilles (textos de deficiències/conclusions),
> que no tenen dades personals.

---

## Què s'ha afegit (resum tècnic)

| Peça | On | Què fa |
|---|---|---|
| Mode `-DesDePaquet` | `suport/GenerarInforme.ps1` | Genera el `.docx` des d'un paquet JSON, sense l'assistent. |
| `ExportaDades.ps1` | `suport/mobil/` | Exporta plantilles → `docs/dades/*.json` (web) i activitats → Drive privat. |
| `Vigilant.ps1` (botó "📥 Revisar entrades del mòbil") | `suport/mobil/` | Mira **un sol cop** la carpeta Entrada de Drive i genera els informes pendents del mòbil. |
| Web del mòbil | `docs/` | Formulari responsive (GitHub Pages): selecció + correu de requeriments + paquet a Drive. |
| `Actualitzar.bat` | arrel | Ara també regenera i puja les dades del mòbil quan canvies plantilles. |
| Auto-export d'activitats | `GenerarInforme.ps1` (Pas 2) | Cada cop que generes al PC, refresca `activitats.json` a Drive. |

---

## A · Activar GitHub Pages (allotjament gratuït del web)

1. Al GitHub, repositori `informes-cornella` → **Settings → Pages**.
2. **Source: Deploy from a branch**. **Branch: `main`**, carpeta **`/docs`**. Desa.
3. Al cap d'un parell de minuts tindràs una URL tipus
   `https://xexifm.github.io/informes-Cornella/`. Aquesta és l'adreça que
   obriràs al mòbil (afegeix-la a la pantalla d'inici).

> De moment mostrarà un error de "dades": és normal fins que facis el bloc D
> (la primera exportació puja els `docs/dades/*.json`).

---

## B · Google Drive

### B.1 Carpetes a Drive
Crea al teu Drive una carpeta `Informes-Cornella` amb tres subcarpetes:
```
Informes-Cornella/
├── Entrada/      (els paquets que arriben del mòbil)
├── Processats/   (paquets ja generats)
└── Dades/        (activitats.json — privat)
```
De cada carpeta, obre-la al navegador i copia l'**ID** de la URL
(`.../folders/`**`AQUEST_TROS`**). Necessitaràs el d'**Entrada** i el de **Dades**.

### B.2 Com accedeix el PC a Drive — dues variants

**Variant 1 — amb Google Drive d'escriptori** (la més senzilla):
Instal·la **Google Drive per a escriptori** al PC i inicia sessió, de manera
que la carpeta `Informes-Cornella` aparegui com una carpeta local. Si la ruta
**no** és `%USERPROFILE%\Google Drive\Informes-Cornella`, posa-la al camp
**"Carpeta del Drive d'escriptori (per al mòbil)"** de la pantalla
**⚙ Configuració** del programa (recomanat: només afecta aquest PC — vegeu
`LLEGEIX-ME.md`, capítol 5), o bé a `suport/config.ps1` (compartit):
```powershell
$DriveBaseDir = 'G:\El meu Drive\Informes-Cornella'
```

**Variant 2 — SENSE Drive d'escriptori (per API)**, si no el pots instal·lar:
el PC parla amb Drive per HTTPS. Necessites també l'**ID de la carpeta
Processats** (a més d'Entrada i Dades) i fer la configuració del **bloc G**.
Comprova abans que la xarxa deixa sortir cap a Google amb el test del bloc G.

---

## C · Client OAuth de Google (perquè el mòbil llegeixi/escrigui a Drive)

1. Ves a **Google Cloud Console** → crea un projecte (o reutilitza'n un).
2. **API i serveis → Biblioteca**: activa **Google Drive API**.
3. **Pantalla de consentiment OAuth**: tipus **Extern**, afegeix el teu correu
   com a **usuari de prova** (n'hi ha prou per a ús personal).
4. **Credencials → Crea credencials → ID de client OAuth → Aplicació web**:
   - **Orígens de JavaScript autoritzats**: la URL de Pages **sense barra final**,
     p. ex. `https://xexifm.github.io`.
   - Crea i copia el **Client ID** (acaba en `.apps.googleusercontent.com`).
5. Edita **`docs/config.js`** i omple:
   ```js
   GOOGLE_CLIENT_ID:           "....apps.googleusercontent.com",
   DRIVE_ENTRADA_FOLDER_ID:    "<ID carpeta Entrada>",
   DRIVE_PROCESSATS_FOLDER_ID: "<ID carpeta Processats>",
   DRIVE_DADES_FOLDER_ID:      "<ID carpeta Dades>",
   EMAIL_DESTINATARI:          "elteu@destinatari.cat"   // opcional
   ```

   > **Els tres IDs de carpeta només s'escriuen AQUÍ.** El PC els llegeix
   > d'aquest mateix fitxer. Abans calia posar-los també a `suport/config.ps1`
   > (pas G.3) i era fàcil que les dues còpies no coincidissin.
   > `DRIVE_PROCESSATS_FOLDER_ID` només el fa servir el PC, però viu aquí perquè
   > els tres siguin al mateix lloc.
6. Puja el canvi de `config.js` (és codi, no plantilla): fes-ho via una sessió
   de Claude o un PR, o amb git si en saps. (`Actualitzar.bat` no puja codi.)

> `config.js` **no conté dades personals**, només identificadors; es pot pujar
> al repo públic sense problema.

---

## D · Primera exportació i revisar el mòbil (al PC)

1. **Exporta-ho tot un cop** (genera les dades del web i puja les d'activitats a Drive):
   ```
   powershell -ExecutionPolicy Bypass -File suport\mobil\ExportaDades.ps1
   ```
   - Crea `docs/dades/*.json`. **Puja'ls** (via `Actualitzar.bat` editant
     qualsevol plantilla, o per PR) perquè GitHub Pages els serveixi.
   - Crea `Dades/activitats.json` a Drive.
2. Quan tornis al PC, obre `GenerarInforme.bat` i clica **📥 Revisar entrades
   del mòbil**. Fa una **comprovació d'un sol cop**: mira `Entrada/`, genera els
   `.docx` dels paquets pendents a `Informes generats/`, els mou a `Processats/`
   i t'avisa amb un resum. (Ja no hi ha cap vigilant obert en segon pla.)

A partir d'aquí, **cada cop que generes un informe al PC** s'actualitza sol
`activitats.json` a Drive, i **cada cop que canvies una plantilla i fas
`Actualitzar.bat`** s'actualitza sol el web del mòbil. No has de fer res més.

---

## El plànol al mòbil (octubre 2026)

La web s'obre amb una **pantalla d'inici**: *1 Consultar plànol* (`planol.html`)
o *2 Generar informe* (el formulari de sempre).

**Tornar a l'inici** (octubre 2026): a *Generar informe* hi ha la mateixa
fletxa ← que al plànol (`tornarInici`, `app.js`). Deixa l'informe en curs
(`reinici`) i, si ja s'hi ha posat alguna cosa, pregunta abans. L'enrere del
telèfon fa el mateix: `generar()` posa una entrada a l'historial i el
`popstate` hi torna; si es diu que no, l'entrada es torna a posar.

- **D'on surt el plànol**: quan generes el *Plànol activitats* al PC, en acabar
  es llança en segon pla `suport/mobil/PujaPlanol.ps1`, que en puja el MATEIX
  HTML a la carpeta **Dades** del Drive com a `planol.html` (per l'API o a la
  carpeta de Google Drive d'escriptori: `Save-ADadesDrive`, la mateixa tria que
  `activitats.json`). El resultat queda a
  `local\planol-activitats\pujada-mobil.log`.
- **Per què l'HTML i no unes dades a part**: és la mateixa eina al PC i al mòbil
  (filtres, colors, fitxes); una segona versió del plànol per al mòbil seria una
  segona còpia que divergiria. El plànol té el lateral plegable a la pantalla
  d'un telèfon (botó «Filtres»).
- **Privadesa**: el plànol porta requeriments i noms d'activitats. Va **només**
  al Drive privat, mai a `docs/` (web pública). `planol.html` del mòbil el llegeix
  amb el compte de Google de l'usuari i el mostra en un marc (un `blob:`, que té
  el mateix origen que la web: el fons triat es recorda).
- **Fer informe**: a la fitxa de cada activitat (només quan el plànol és dins de
  l'app) envia un missatge a la pàgina de fora, que obre `index.html?gia=…`: el
  formulari va al **Pas 2** amb l'ID ja cercat; l'usuari revisa i prem
  *Següent*. El missatge només s'accepta del propi marc.

## Ús diari

**Al mòbil** (obre la URL de Pages):
1. Tria catàleg (si n'hi ha més d'un) → ID GIA → **Cercar** (auto-emplena des de Drive).
2. Marca deficiències → tria conclusions → omple camps.
3. Pas final:
   - **Enviar requeriments per correu** → s'obre el correu amb el text ja escrit.
   - **Preparar informe al PC** → puja el paquet a Drive.

**Al PC**: quan hi arribis, obre `GenerarInforme.bat` i clica **📥 Revisar
entrades del mòbil**; genera els `.docx` pendents en segons i els tens a
`Informes generats/`.

---

## E · Enviar els requeriments amb un sol clic (EmailJS, des del PC)

**Des del desembre de 2026 el mòbil no envia: el correu l'envia el PC.** Les
claus d'EmailJS havien d'anar a `docs/config.js`, que és **públic**, i amb
elles qualsevol podia enviar correus com l'Ajuntament. Ara:

- el botó **Enviar requeriments per correu** del mòbil deixa el correu a la
  carpeta **Entrada** del Drive (`correu_GIA<id>_<data>.json`, `docs/email.js`),
  que ja està protegida pel compte de Google;
- el programa del PC l'envia amb la **Private key** i el mou a **Processats**
  quan passa **«Revisar mòbil»**: clicant la rajola o, amb el seu interruptor
  en **A** (el de per defecte), sol cada 5 minuts **mentre el programa és
  obert** (`suport/MobilAutomatic.ps1`, `suport/CorreuMobilCua.ps1`,
  registre a `%LOCALAPPDATA%\InformesCornella\correu-mobil-log.txt`). Si falta
  la clau o EmailJS el refusa, el correu **es queda a la cua** i el programa ho
  diu una vegada;
- sense Drive configurat al mòbil, el botó obre l'app de correu (mailto).

Per configurar EmailJS:

1. Crea un compte a **https://www.emailjs.com**.
2. **Email Services → Add Service**: connecta el teu correu (p. ex. Gmail).
   Aquesta serà **l'adreça des de la qual s'envia**.
3. **Email Templates → Create Template** amb aquestes variables al cos:
   - Camp **To**: `{{to_email}}`
   - Camp **Subject**: `{{subject}}`
   - Cos del missatge: `{{{message}}}` ← **amb TRES claus** (el correu s'envia
     en **HTML**, amb subseccions subratllades, negretes, etc.). Si poses només
     `{{message}}` (dues claus), es veuran les etiquetes HTML com a text.
4. A **Account → API Keys** copia la **Public Key**, i anota el **Service ID**
   i el **Template ID**. Van a **`docs/config.js`** (`EMAILJS_PUBLIC_KEY`,
   `EMAILJS_SERVICE_ID`, `EMAILJS_TEMPLATE_ID`): les llegeix el PC, el mòbil ja
   no les fa servir.
5. A **Account → Security → API Settings** tria **«Server-side»** («Private
   Key is required for all requests») i **Save Changes**. És el que fa que les
   claus públiques de `config.js` ja no serveixin de res soles. Les altres dues:
   - **Client-side** (la de per defecte) bloqueja el PC, que envia des de
     PowerShell: surt **«(403) Prohibido»**;
   - **Hybrid** deixa enviar des de qualsevol navegador **només amb la Public
     Key** (la de `config.js`, que és pública): el forat continua obert.
   El requadre **Domains** es pot deixar buit (el PC no envia des de cap web).
   (Fins al 2026 eren dues caselles: «Allow EmailJS API for non-browser
   applications» i «Use Private Key».)
6. La **Private key** (Account → General → Private Key) la demana el mateix
   programa el primer cop que envies (o que arriba un correu del mòbil), i la
   desa **xifrada amb el teu usuari del Windows** a
   `%LOCALAPPDATA%\InformesCornella\emailjs-clau.json` (fins al desembre de
   2026 anava en clar a `local\emailjs.json`, a la unitat de xarxa: si encara
   hi és, el programa la xifra i l'esborra sol). Si mai s'ha pogut llegir,
   **canvia-la** (Account → General → Regenerate) i posa la nova a **⚙
   Configuració → Configuració correu electrònic → Private key d'EmailJS…**
   (o des de l'avís que surt quan un correu del mòbil no ha pogut sortir).

L'assumpte del correu surt sempre com **`GIA <id> Requeriments`**.

## F · Logo i colors de l'Ajuntament

- **Logo:** posa el fitxer del logo a **`docs/img/logo.png`** (o `.svg` canviant
  el `src` a `index.html`). Si no n'hi ha, simplement no es mostra.
- **Colors:** són variables CSS a dalt de **`docs/estil.css`** (`--brand`,
  `--brand-dark`...). Ara hi ha un verd corporatiu **aproximat**; passa'm els
  codis hex exactes (o el logo) i els deixo idèntics als de cornella.cat.

## Qui pot accedir al web?

El web és a **GitHub Pages**, o sigui **públic**: qualsevol que tingui l'enllaç
el pot obrir. Però:
- **No conté dades personals** (només plantilles).
- **Cercar** (dades d'activitats) necessita el **teu** compte de Google: un
  estrany no hi té accés.
- **Preparar informe al PC** puja a **el teu** Drive: un estrany no hi pot
  escriure.

És a dir, el formulari és visible, però les dades i el teu PC queden protegits.
Si vols, et puc afegir un **PIN senzill** d'entrada (dissuasiu, no una seguretat
forta) o moure-ho a un allotjament amb contrasenya.

## G · PC sense Google Drive d'escriptori (accés per API)

Si no pots instal·lar Drive d'escriptori, el PC accedeix a Drive per API.

**G.1 — Comprova que la xarxa deixa sortir cap a Google.** A PowerShell:
```powershell
$urls="https://www.googleapis.com/discovery/v1/apis","https://oauth2.googleapis.com/tokeninfo","https://www.googleapis.com/drive/v3/about"
foreach($u in $urls){try{$r=Invoke-WebRequest $u -UseBasicParsing -TimeoutSec 15;"ACCESSIBLE $($r.StatusCode)  $u"}catch{$x=$_.Exception.Response;if($x){"ACCESSIBLE $([int]$x.StatusCode)  $u"}else{"BLOQUEJAT  $u"}}}
```
Si surten **ACCESSIBLE**, endavant. Si surt **BLOQUEJAT**, usa un PC amb Drive d'escriptori.

**G.2 — Crea un segon client OAuth, de tipus *Aplicació d'escriptori*** (mateix
projecte de Google Cloud que el del mòbil): **Credencials → Crea credencials →
ID de client OAuth → Aplicació d'escriptori**. Apunta el **Client ID** i el
**Client Secret**.

**G.3 — Els IDs de les tres carpetes ja els has posat** al pas **C.5**, a
`docs/config.js`. El PC els llegeix d'allà, així que **no s'han de tornar a
escriure enlloc**. (Abans anaven també a `suport/config.ps1` i calia mantenir
les dues còpies iguals a mà.)

**G.4 — Autoritza el PC una sola vegada:**
```
powershell -ExecutionPolicy Bypass -File suport\mobil\Authorize-Drive.ps1
```
Enganxa el Client ID i el Secret, autoritza al navegador amb el teu compte i
ja està. Les credencials queden a `%LOCALAPPDATA%\InformesCornella\` (mai al repo).

A partir d'aquí, `ExportaDades.ps1` puja `activitats.json` a Drive per API i el
botó **📥 Revisar entrades del mòbil** recull els paquets de Drive per API quan
el cliques. No cal carpeta sincronitzada.

## Mode sense Drive (fallback)

Si encara no has fet el bloc C, el web funciona igual però:
- La capçalera s'omple **a mà** (el PC l'acabarà d'omplir des de l'Excel en generar).
- En comptes de pujar el paquet, el botó **Baixar paquet** te'l descarrega;
  deixa'l tu a la carpeta `Entrada/` de Drive i, al PC, clica **📥 Revisar
  entrades del mòbil** per generar-lo.

---

## Resolució de problemes

- **El web diu "Error carregant les dades"**: encara no has pujat
  `docs/dades/*.json` (bloc D, pas 1) o Pages no està actiu (bloc A).
- **"No s'ha trobat activitats.json a Drive"**: genera un informe al PC un cop
  (o executa `ExportaDades.ps1 -Activitats`) perquè es creï a `Dades/`.
- **Google demana permisos cada vegada**: normal en apps en "mode de prova";
  per a ús personal és suficient.
- **No es genera res en revisar el mòbil**: comprova que la ruta `$DriveBaseDir`
  és correcta i que Drive d'escriptori està sincronitzant; després torna a
  clicar **📥 Revisar entrades del mòbil**.
- **Un paquet falla**: la revisió el mou a `Processats/` amb sufix `.error`;
  obre'l i revisa'l, o torna a preparar-lo des del mòbil.

---

## Nota de verificació

Les parts que depenen de **Word/Excel** (mode paquet, exportació) i de **Google
Drive** (web) no s'han pogut executar en l'entorn on s'ha programat (Linux sense
Office). La **lògica pura** (reconstrucció de selecció, camps, claus) sí que té
proves automàtiques a `suport/tests/run-tests.ps1`. Convé fer una primera prova
real al PC: prepara un informe senzill al mòbil i comprova que el `.docx`
generat pel vigilant és correcte.
