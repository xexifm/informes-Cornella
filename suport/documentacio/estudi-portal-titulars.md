# Estudi: portal web per als titulars (resposta als requeriments punt per punt)

> Desembre 2026. Estudi previ, encara **sense cap línia de codi**. Recull la
> idea, com encaixa amb el programa actual, les opcions, els riscos i les
> preguntes que s'han de respondre abans de decidir.

---

## 1. El problema, tal com és avui

```
Inspector        Administratives        Titular / tècnic           Inspector
─────────        ───────────────        ────────────────           ─────────
Fa l'informe ──► el notifiquen    ──►   respon per e-TRAM     ──►  busca els fitxers a la
(REQ1, punts                            (instància genèrica +      carpeta de l'expedient,
 numerats)                              un munt de PDF sense       els obre un per un i
                                        dir a quin punt van)       endevina a quin punt va
                                                                   cada cosa → Seguiment
```

On es perd el temps:

1. **Relacionar cada fitxer amb el punt que respon.** El titular envia
   «documentacio.pdf», «certificat.pdf», «annex 3.pdf» i ets tu qui ha de
   deduir que l'annex 3 és el punt 5.
2. **Saber si ja ha respost.** La resposta entra per registre i arriba a la
   carpeta quan arriba; no hi ha cap lloc que digui «el GIA 1234 ha respost i
   espera revisió».
3. **Les rondes.** Si falten punts, nou requeriment, nova resposta, i a tornar
   a començar la cerca.
4. **Qui té requeriments pendents.** El programa ja ho sap en part (estat de la
   *base d'informes*: *Requeriment*, *Precinte / Cessament*…), però no sap si el
   titular ha contestat ni què falta.

## 2. La idea

Un portal web on:

| Qui | Què hi fa |
|---|---|
| **Titular / tècnic** | Entra amb un enllaç que rep per correu, veu **la llista de deficiències del seu requeriment** (el mateix text de l'informe) i, **a cada punt**, hi penja els fitxers que el resolen (i, si cal, un comentari). Quan acaba, prem *Enviar resposta* i rep un justificant. |
| **Tu (inspector)** | Veus **cada punt amb els seus fitxers al costat**, els obres sense descarregar res, i marques *Correcte* / *No correcte* amb un motiu. Amb això el programa et **fa sol l'informe de seguiment** (que ja sap marcar punts resolts i no resolts). |
| **Tu (quadre de control)** | Llista de **qui té requeriments pendents, qui ha respost i espera revisió, a qui se li ha vençut el termini, qui ho té tot correcte**. |
| **Arxiu** | Quan un requeriment queda revisat, **es descarreguen els fitxers a la carpeta de l'expedient** ben anomenats (`P05_certificat.pdf`) i s'**esborren del portal** al cap d'uns dies. |

El que fa que sigui viable és que **el programa ja té tota l'estructura**:

- Els **punts numerats** del requeriment surten del catàleg REQ1 (JSON) i el
  *Seguiment* ja els sap llegir dels informes emesos (també els A1, A2… dels
  antics).
- El **mòbil** ja envia «paquets» JSON que el PC converteix en `.docx`: el camí
  invers (del PC cap a un web) és de la mateixa família.
- Les **dades de contacte** (correu del titular, del representant, del tècnic)
  ja les té la base de contactes, i els **correus** ja surten per EmailJS o per
  l'Outlook.
- L'**estat de cada activitat** ja el calcula la base d'informes, i els
  **Recordatoris** ja escriuen als que tenen un requeriment obert: el
  recordatori podria portar l'enllaç al portal.

---

## 3. ⚠ El que s'ha d'aclarir abans de res: la validesa legal

Això és el que pot fer canviar tot el disseny, i **no és tècnic**:

1. **La resposta a un requeriment és una presentació de documents a
   l'Administració**, i ha d'entrar per un **registre** (Llei 39/2015, art. 16).
   Les persones jurídiques i els professionals col·legiats (els tècnics) **estan
   obligats a fer-ho electrònicament** (art. 14.2), i ara ho fan per l'e-TRAM /
   la seu electrònica. **Un web fet per nosaltres no és un registre**: un fitxer
   penjat al portal no interromp el termini ni consta com a presentat, si no
   és que l'Ajuntament el reconeix com a tal.
2. **Protecció de dades** (RGPD i LOPDGDD). Els fitxers porten noms, DNI,
   signatures, plànols d'establiments. L'Ajuntament n'és el responsable: cal que
   el **Delegat de Protecció de Dades** ho vegi, que consti al registre
   d'activitats de tractament i, si s'allotja a fora, un **contracte
   d'encarregat del tractament** amb el proveïdor (art. 28 RGPD), servidors a la
   UE. **El Drive personal (el que fa servir avui el mòbil) no serveix per
   guardar documents de tercers.**
3. **Esquema Nacional de Seguretat** (RD 311/2022): tot sistema d'informació
   d'una administració hi està sotmès. Informàtica ho haurà de validar.
4. **Arxiu** (Llei 10/2001 d'arxius i gestió documental): esborrar del portal
   està bé **només si la còpia bona ja és a l'expedient**. El portal no pot ser
   l'únic lloc on hi hagi la documentació.

**Conclusió**: hi ha tres maneres de plantejar-ho, i la tria és de
l'Ajuntament (secretaria, informàtica, DPD), no nostra:

| Plantejament | Com funciona | Pros | Contres |
|---|---|---|---|
| **A. Portal = canal de treball** | El titular penja punt per punt al portal; el portal li fa un **justificant PDF** amb la llista de fitxers per punt i la seva empremta (hash SHA-256). **Aquest justificant el presenta per l'e-TRAM** (o el portal li recorda de fer-ho). L'entrada formal és el registre de sempre. | No toca el circuit oficial. Tu treballes al portal, amb tot ordenat. | El titular fa un pas més. Cal que secretaria hi estigui d'acord. |
| **B. Portal integrat a la seu** | El portal és un tràmit més de la seu electrònica / gestor d'expedients de l'Ajuntament, o informàtica en desenvolupa un. | És oficial de debò: un sol pas per al titular. | Depèn d'informàtica i dels seus terminis i proveïdors. |
| **C. Sense portal (Fase 0)** | Tot es fa **al teu programa**: el titular segueix responent per l'e-TRAM i el programa t'ajuda a **assignar cada fitxer a un punt** i revisar-ho (vegeu §4). | **Zero risc legal**, es pot fer ja, no depèn de ningú. | El titular no veu res de nou; la feina d'assignar fitxers a punts continua sent teva (però molt més ràpida). |

**Abans de muntar res, mira si la vostra seu electrònica o el gestor
d'expedients ja té «aportació de documentació a un expedient» o «requeriments
en línia».** Molts gestors d'expedients ho porten i no s'aprofita.

---

## 4. Proposta per fases

### Fase 0 — Al programa, sense portal (es pot fer ja)

Ataca directament la part pitjor (*buscar i comprovar*) sense tocar el circuit
oficial:

1. **Pantalla «Revisar resposta»** (nova eina, al costat de *Seguiment*):
   - Tries l'informe de requeriment (o l'ID GIA) i surten **els punts**, com ja
     els llegeix el *Seguiment*.
   - Surten **els fitxers nous de la carpeta de l'expedient** des de la data del
     requeriment (el programa ja recorre aquestes carpetes per als contactes i
     ja sap llegir les instàncies de l'e-TRAM).
   - **Arrossegues cada fitxer al punt** que respon (o es proposa sol si el nom
     porta el número, vegeu el punt 3). Vista prèvia del PDF al costat.
   - A cada punt: **Correcte / No correcte + motiu**.
   - En acabar, **genera l'informe de seguiment** amb aquestes marques i els
     motius, i **reanomena o copia els fitxers** a una subcarpeta ordenada
     (`Resposta Req1/P05 - certificat instal·lació elèctrica.pdf`), si ho vols.
2. **Quadre «Requeriments oberts»**: una llista amb cada requeriment obert, la
   data, el termini, **si hi ha fitxers nous a la carpeta després del
   requeriment** (= probablement ha respost) i si està revisat. Amb filtres:
   *pendent de resposta*, *ha respost / per revisar*, *termini vençut*.
3. **Al text del requeriment**, demanar que els fitxers es diguin pel punt:
   «*Anomeneu cada fitxer amb el número del punt que respon: P1_…, P2_…*». Cost
   zero i ajuda molt a l'assignació automàtica (encara que només ho faci la
   meitat de la gent).

### Fase 1 — Portal pilot (si secretaria / informàtica ho veuen bé)

Amb el **plantejament A** de la taula, en pilot amb uns quants requeriments.

**Per al titular** (pensat per al mòbil i per al PC):

- Accés amb **enllaç únic per requeriment** enviat per correu + **codi de 6
  xifres** al correu en entrar (sense contrasenyes ni registre). L'enllaç
  caduca quan el requeriment es tanca.
- Capçalera: GIA, adreça, data del requeriment, **termini i dies que queden**.
- **Una targeta per punt**: el text de la deficiència (el mateix de l'informe),
  la zona per **arrossegar fitxers**, un comentari opcional i l'estat.
- Pot penjar **en diverses vegades** (desa i continua un altre dia) i, quan ho
  té, **Enviar resposta** → justificant PDF.
- A la ronda següent, veu **quins punts estan correctes** (tancats) i **quins
  no, i per què**: només ha de tornar a respondre aquests.
- Pot entrar-hi el **tècnic o la gestoria**: el mateix enllaç es pot enviar a
  diverses adreces (les que ja tenim a la base de contactes).

**Per a tu**:

- Quadre de control (el de la Fase 0, però amb dades reals de lliurament).
- **Revisió punt per punt** amb el visor al costat, *Correcte / No correcte +
  motiu*, i el seguiment generat sol.
- **Descarregar a l'expedient** amb els noms bons i, al cap de N dies,
  esborrat automàtic del portal.
- **Avís per correu** quan algú envia una resposta.

**Com es crea un requeriment al portal**: en generar l'informe al programa
(o des del *Seguiment*), un botó **«Publicar al portal»** envia GIA, adreça,
termini i la llista de punts. No cal tornar a escriure res.

### Fase 2 — Si funciona

- Integració amb la seu electrònica (plantejament B), perquè la resposta al
  portal sigui la presentació oficial.
- Que en facin servir altres inspectors / tècnics del departament.
- Estadístiques: temps mitjà de resposta, punts que més es tornen a requerir
  (per millorar-ne el text al catàleg).

---

## 5. Esquema tècnic (Fase 1)

### Les dades

```
Expedient       GIA, adreça, titular, contactes
 └─ Requeriment ronda (Req1, Req2…), data, termini, estat, enllaç d'accés
     └─ Punt     número, text, estat (pendent · aportat · correcte · no correcte), motiu
         └─ Fitxer  nom, mida, data, qui l'ha penjat, hash SHA-256
Registre d'accions (qui ha fet què i quan): imprescindible per a una administració
```

### Els estats d'un requeriment

```
Publicat ─► Resposta parcial ─► Resposta enviada ─► En revisió ─┬─► Tot correcte ─► Arxivat (fitxers esborrats)
    │                                                           └─► Punts pendents ─► nova ronda (Req2)
    └─► Termini vençut (avís a tu; recordatori al titular)
```

### On es podria allotjar

| Opció | Com | Cost aprox. | Valoració |
|---|---|---|---|
| **1. Infraestructura de l'Ajuntament** (servidor propi, o el núvol que ja tingui contractat) | Informàtica allotja una app petita | El de l'Ajuntament | **La bona** si informàtica s'hi apunta: resol RGPD, ENS i contractes d'un cop. |
| **2. Microsoft 365 de l'Ajuntament** (si en teniu) | Una carpeta de SharePoint/OneDrive per requeriment, amb una subcarpeta per punt i l'opció **«Sol·licitar fitxers»** (el titular hi penja sense veure res més). El programa ho crea sol per l'API. | 0 € (ja pagat) | **MVP molt barat i dins de casa**. Menys bonic (no hi ha estats ni comentaris per punt al costat del titular), però el teu costat (revisar i descarregar) sí que es pot fer al programa. |
| **3. Servei al núvol propi** (p. ex. Supabase o Cloudflare, servidors a la UE) | Web estàtica (com la del mòbil) + base de dades + emmagatzematge de fitxers | De 0 a ~25-30 €/mes segons volum | Tècnicament el més còmode, però **ha de ser un compte de l'Ajuntament** amb contracte d'encarregat, no un compte teu. |

> **No es pot fer amb el GitHub públic** (el repositori és públic) **ni amb el
> Drive personal**. La web sí que es pot servir des d'on surt la del mòbil; les
> dades i els fitxers, no.

### Seguretat mínima

- Enllaços llargs i aleatoris + codi per correu; caducitat; límit d'intents.
- Només **PDF i imatges** (potser DWG/ZIP per als plànols, a decidir), mida
  màxima per fitxer, i anàlisi d'antivirus abans que tu l'obris.
- Xifrat en repòs i en trànsit; el portal no s'indexa a cercadors.
- Hash de cada fitxer al justificant: és el que prova que el que tu revises és
  el que es va presentar.
- Esborrat programat i registrat (per a l'arxiu: «es va esborrar el dia X
  després de descarregar-se a l'expedient»).

---

## 6. Riscos i com rebaixar-los

| Risc | Com es rebaixa |
|---|---|
| Que el titular cregui que penjar al portal ja és presentar (i se li venci el termini) | Plantejament A amb el missatge ben clar i el justificant per presentar per l'e-TRAM; o plantejament B |
| Que hi hagi documentació només al portal i es perdi en esborrar | Esborrar **només** després de la descàrrega a l'expedient, i amb confirmació |
| Que el titular no faci servir el portal i respongui per l'e-TRAM com sempre | La Fase 0 serveix igual per a aquests casos: el portal **no substitueix** l'eina d'escriptori, s'hi suma |
| Dependre d'una persona (tu) per mantenir un servei per a ciutadans | Pilot curt i acotat; si va bé, que informàtica l'adopti |
| Volum de fitxers (plànols de 50 MB) | Límits per fitxer i esborrat després de revisar |

---

## 7. Preguntes obertes

Les que decideixen el disseny:

1. **Ho has parlat amb secretaria / informàtica / el DPD?** Sense el seu vistiplau,
   només és viable la Fase 0.
2. **Què té ja l'Ajuntament?** Quin gestor d'expedients, si la seu permet
   aportar documentació a un expedient, si hi ha Microsoft 365 o Google
   Workspace corporatiu, si informàtica pot allotjar una app.
3. **Com es notifiquen avui els requeriments?** (e-NOTUM, correu postal, les
   administratives…) i **per on responen** (e-TRAM, instància genèrica…).
4. **Volum**: quants requeriments al mes, quants punts de mitjana, quina mida
   tenen els fitxers (sobretot plànols i projectes).
5. **On han d'acabar els fitxers?** La carpeta de l'expedient a `I:` (quina
   estructura de subcarpetes?) i/o el GIA.
6. **Qui hi ha d'entrar?** Només el titular, o també el tècnic i la gestoria
   (cadascun amb el seu accés o tots amb el mateix)?
7. **Els titulars han de poder escriure-us** (dubtes per punt), o només penjar
   fitxers?
8. **Només tu, o tot el departament?** Si hi ha més inspectors, cal un accés
   per persona i que cadascú vegi els seus.
9. **Pressupost**: ha de ser gratuït, o es pot pagar una petita quota mensual
   (via l'Ajuntament)?
10. **Vols començar per la Fase 0?** És la que dona resultat abans i no depèn
    de ningú.
