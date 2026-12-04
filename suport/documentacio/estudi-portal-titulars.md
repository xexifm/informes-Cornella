# Estudi: portal web per als titulars (resposta als requeriments punt per punt)

> Desembre 2026. Estudi previ, encara **sense cap línia de codi**.
>
> **Abast acordat amb l'usuari**: és un canal **informal entre l'inspector i el
> titular/tècnic**, el mateix que ja es fa avui per correu («em pots enviar
> això?» → t'ho envien → ho poso a l'expedient i tanco el requeriment). **No
> s'integra amb la seu electrònica, l'e-TRAM ni cap registre.** L'objectiu és
> només facilitar la feina de l'inspector.

---

## 1. El problema, tal com és avui

```
Inspector                 Titular / tècnic                 Inspector
─────────                 ────────────────                 ─────────
Requeriment (informe  ──► respon per correu o e-TRAM  ──►  busca els fitxers, els obre
o correu) amb punts       amb un munt de fitxers           un per un, endevina a quin
numerats                  sense dir a quin punt van        punt va cada cosa, els desa a
                                                           l'expedient → Seguiment
```

On es perd el temps:

1. **Relacionar cada fitxer amb el punt que respon.**
2. **Saber qui ha respost** i qui encara no; els correus es perden a la bústia.
3. **Les rondes**: si falten punts, tornar a demanar i tornar a buscar.
4. **Desar a l'expedient** fitxer per fitxer, posant-hi nom.

## 2. La idea

| Qui | Què hi fa |
|---|---|
| **Titular / tècnic** | Rep un **enllaç per correu**. Hi veu **la llista de deficiències** (el mateix text de l'informe) i **a cada punt hi penja els fitxers** que el resolen, amb un comentari si vol. Pot fer-ho en diverses vegades. Quan acaba, **Enviar**. |
| **Tu: revisar** | Cada punt amb els seus fitxers al costat. **Correcte / No correcte + motiu.** Amb això el programa fa **l'informe de seguiment** sol. |
| **Tu: tornar a demanar** | Els punts *No correcte* tornen al titular **amb el teu motiu**; els correctes queden tancats. Ell només torna a respondre el que falta. |
| **Tu: arxivar** | Un botó **descarrega tots els fitxers a la carpeta de l'expedient**, ben anomenats (`P05 - certificat elèctric.pdf`), i **els esborra del portal**. |
| **Tu: quadre de control** | Qui té requeriments **sense resposta**, qui ha **respost i espera revisió**, a qui se li ha **vençut el termini**, qui ho té **tot correcte**. |

## 3. Com es faria (proposta)

### La idea clau: tot passa pel teu Google Drive, que el programa ja fa servir

El programa **ja parla amb el teu Drive** (pel mòbil: `DriveApi.ps1`,
carpetes `Entrada` / `Dades`) i ja té una web a GitHub Pages (`docs/`). Es
reaprofita tot:

```
 PC (el teu programa)              Google Drive (el teu)                 Titular
 ────────────────────              ─────────────────────                 ───────
 «Publicar al portal»  ──────►  Portal/GIA 1234 - Req1/
                                   requeriment.json  (punts, termini,
                                                      codi d'accés)
                                                    ◄──────  web del portal  ◄── enllaç
                                   P01/  P02/ … P07/  ◄────  (puja fitxers)       per correu
                                   resposta.json  (estat de cada punt,
                                                   comentaris, quan ha enviat)
 «Portal titulars»     ◄──────
  quadre, revisar, seguiment,
  descarregar a l'expedient, esborrar
```

**La peça nova** és un petit **Google Apps Script** publicat com a aplicació
web amb el teu compte: és el que rep els fitxers del titular i els desa a la
carpeta del punt **dins del teu Drive**, sense que el titular necessiti cap
compte de Google ni veure res més que el seu requeriment.

- **Cost: 0 €.** No cal cap servidor ni cap compte nou.
- **El titular no veu mai el teu Drive**: només la pàgina del seu requeriment.
- **Quan algú envia la resposta, et pot arribar un correu** (l'Apps Script ho fa
  sol des del teu compte de Google, sense gastar els 200 d'EmailJS).

### L'accés del titular

- **Un enllaç per requeriment**, amb un codi llarg i aleatori
  (`…/portal/?r=K7f2…`). Qui tingui l'enllaç hi entra; és el mateix nivell de
  seguretat que un correu amb adjunts, i més que un WeTransfer.
- El mateix enllaç es pot enviar al **titular, al representant i al tècnic** (els
  correus ja són a la base de contactes).
- **Caduca** quan tanques el requeriment.
- Opcional: un **codi de 6 xifres per correu** en entrar, si vols més seguretat.

### La pàgina del titular

- Capçalera: GIA, adreça, data, **termini i dies que queden**.
- **Una targeta per punt**: el text de la deficiència, la zona per **arrossegar
  fitxers** (o fer-ne una foto amb el mòbil), un comentari i l'estat:
  *Pendent* · *Aportat* · ✅ *Correcte* · ❌ *No correcte: <el teu motiu>*.
- **Desar i continuar un altre dia**; **Enviar** quan ho té tot (o el que pugui).
- Ha de funcionar **bé al mòbil**: molts tècnics fan fotos de certificats.

### El teu costat: al programa, no al web

Una rajola nova **«Portal titulars»** al menú:

1. **Publicar**. Des d'un requeriment ja emès (els punts es llegeixen com ja fa
   el *Seguiment*) **o** triant punts del catàleg REQ1 / escrivint-los a mà (per
   als que avui demanes per correu sense informe). Tries a qui va, el termini,
   i el programa envia el correu amb l'enllaç (Outlook o EmailJS, amb text
   editable com els altres correus).
2. **Quadre de control**: una fila per requeriment, amb filtres *Sense
   resposta* · *Per revisar* · *Termini vençut* · *Tancats*, i els dies.
3. **Revisar**: els punts a l'esquerra, els fitxers de cada punt a la dreta
   (doble clic l'obre), *Correcte / No correcte + motiu*.
4. **Accions**:
   - *Tornar a demanar els pendents* → correu al titular; el portal ja ensenya
     els motius.
   - *Generar seguiment* → l'informe de seguiment amb els punts resolts i no
     resolts (el que ja fa l'eina *Seguiment*, però sense haver de marcar res).
   - *Desar a l'expedient* → baixa tots els fitxers a la carpeta del GIA, en
     una subcarpeta (`2026-12-04 Resposta Req1/P05 - certificat.pdf`).
   - *Tancar* → esborra del Drive (només si ja s'ha desat a l'expedient).
5. **Recordatoris**: els que ja envia el programa als que tenen un requeriment
   obert poden portar l'enllaç del portal.

## 4. Fases

| Fase | Què | Per què primer |
|---|---|---|
| **1** | Apps Script + pàgina del titular + *Publicar* i *Revisar* al programa + *Desar a l'expedient* | És el cor: ja et treu la feina de buscar i relacionar fitxers |
| **2** | Quadre de control, *Tornar a demanar* (rondes), *Generar seguiment* automàtic | Quan ja hi hagi requeriments de debò al portal |
| **3** | Recordatoris amb enllaç, codi per correu, avisos de termini, estadístiques | Millores |

**Mentrestant, un truc de cost zero**: al text del requeriment, demanar que
anomenin els fitxers amb el número del punt (`P1_…`, `P2_…`).

## 5. Límits i coses a tenir en compte

| Tema | Detall |
|---|---|
| **Mida dels fitxers** | L'Apps Script rep bé fitxers de fins a **unes desenes de MB**. Per a plànols o projectes molt grossos caldria pujar-los a trossos (es pot fer, però és més feina) o posar un límit i que, si en tenen un de més gran, enviïn un enllaç al comentari. |
| **Espai al Drive** | El compte gratuït té 15 GB compartits amb el Gmail. Com que els fitxers s'esborren en arxivar, només hi ha el que està en curs. |
| **Tipus de fitxer** | PDF, imatges i, si cal, DWG/ZIP. Res d'executables. |
| **Dades personals** | Els fitxers dels titulars estarien **al teu Drive**, encara que sigui de manera temporal (com ara són a la teva bústia de correu). Si l'Ajuntament té un **Google Workspace** o un **Microsoft 365 corporatiu**, val més fer servir aquell (el disseny és el mateix). Esborrar en arxivar també ajuda. |
| **El repositori és públic** | La web del portal (només codi, sense dades) es pot servir des de GitHub Pages com la del mòbil; **cap dada de cap titular hi pot anar mai**. Els requeriments i els fitxers viuen només al Drive. |
| **Si el titular respon igualment per correu** | Res no es trenca: hi ha d'haver un botó per **afegir tu un fitxer a un punt** des del PC, i així tot queda al mateix lloc. |

## 6. Preguntes obertes

1. **Mida típica dels fitxers**: sobretot fan certificats i fotos (pocs MB), o
   també projectes i plànols de 50 MB o més?
2. **El Drive**: el compte de Google que fas servir per al mòbil és personal o
   de l'Ajuntament? Teniu Google Workspace o Microsoft 365 corporatiu?
3. **D'on surten els punts**: sempre d'un informe de requeriment ja emès, o
   també de requeriments que avui fas directament per correu (sense informe)?
4. **A qui va l'enllaç**: titular, representant i tècnic alhora, o tries cada
   vegada?
5. **Comentaris**: n'hi ha prou amb un comentari del titular per punt, o voleu
   poder fer conversa (pregunta–resposta) dins de cada punt?
6. **La carpeta de l'expedient**: quina estructura té (per GIA a `I:`?) i com
   vols que es diguin la subcarpeta i els fitxers que s'hi desen?
7. **Seguretat d'accés**: n'hi ha prou amb l'enllaç, o vols també el codi per
   correu?
8. **Aspecte**: amb l'escut i els colors de l'Ajuntament (com la web del mòbil)
   o neutre?
