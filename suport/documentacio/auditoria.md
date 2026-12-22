# Prompt: auditoria del programa

> Per enganxar tal qual en una sessió nova de Claude Code (web) sobre aquest
> repositori. Es pot tornar a fer servir: les xifres són del 22/12/2026 (commit
> `50a1110`) i la sessió les ha de tornar a mesurar. Per simplificar
> l'arquitectura hi ha un altre prompt (`revisio-arquitectura.md`); aquest busca
> **defectes**.

---

Fes una auditoria del programa d'informes d'activitats de l'Ajuntament de
Cornellà: PowerShell 5.1 + WinForms + Word/Excel per COM, amb una web mòbil a
`docs/` (GitHub Pages). Respon-me sempre en català.

**Què en vull**: saber què pot fallar de debò, ordenat per gravetat i amb la
prova de cada cosa, per decidir què s'arregla. El que més mal em faria, per
aquest ordre:

1. que un informe o un correu surti amb **dades equivocades** (una altra
   activitat, un text legal que no toca, un requeriment que falta) o arribi a qui
   no toca;
2. que es **publiquin dades personals** o un secret: el repositori és **públic**;
3. que es **perdi feina** en silenci: catàlegs, base d'informes, correccions a mà;
4. que un **automatisme** deixi de funcionar, o faci una cosa dues vegades, sense
   que ningú se n'adoni;
5. que el programa sigui lent o es pengi.

**No arreglis res en aquesta passada**: només l'informe. Les correccions les
triaré jo després. Tampoc no enviïs cap correu, no publiquis res, no cridis
EmailJS, el Drive ni el GIA de debò, i no toquis els catàlegs.

## 1. Punt de partida

1. Llegeix `suport/CLAUDE.md` sencer i, de `suport/documentacio/arquitectura.md`,
   les seccions 3, 4 i 6: hi ha l'auditoria anterior (desembre 2026), les coses
   revisades que estan bé i el que vaig dir que no. **No ho tornis a proposar**
   si no tens una dada nova. Abans d'auditar un mòdul, llegeix també el seu
   document (la taula del principi de `CLAUDE.md` diu quin); d'`eines.md`, que
   és molt llarg, només la secció que toqui.
2. Si no hi ha `pwsh`, baixa'n el `tar.gz` de GitHub fora del repositori.
   Executa les set suites (`suport/tests/run-tests-all.ps1`) i les tres proves
   del navegador (`suport/tests/navegador`). Referència: 5.714 comprovacions,
   0 fallades, uns 3 minuts i mig; les del navegador no es van mesurar. Si alguna
   cosa surt en vermell, és la primera troballa: apunta-la i segueix.
3. Mira `git log` per saber què ha canviat des de l'última auditoria. El clone pot
   ser parcial i l'historial es va refer el 16/12/2026, o sigui que els commits
   que citen els documents poden no existir: guia't per les dates i els missatges.

## 2. On mirar

Comença pel codi **posterior a l'auditoria anterior** (14/12/2026), que no ha
revisat ningú, i continua pels camins que toquen les cinc prioritats. Les
preguntes són punts de partida, no una llista tancada.

**A. Correus** (`CorreuMobilCua`, `Mobil*`, `EnviarCorreu`, `CorreuVia`,
`EmailQuota`, `Recordatoris*`, `ControlsPeriodics*`, `docs/email.js`)
- Si es talla la xarxa o es tanca el programa entre enviar i apuntar que s'ha
  enviat, es torna a enviar? I si hi ha dos PC amb el programa obert?
- Un paquet malmès, a mitges o manipulat a la carpeta Entrada del Drive: què fa?
  Pot decidir ell sol el destinatari o el contingut d'un correu oficial?
- Pot barrejar-se el titular d'una activitat amb l'adreça d'una altra?

**B. Secrets i publicació** (`Xifrat`, `Publicacio*`, `ComprovaPublicacio`,
`GiaBaixada*`, `DevTools`, `DriveApi`, `docs/`)
- Intenta fer passar una dada personal pel filtre: camps nous, noms dins d'un
  text lliure, adreces, formats estranys de DNI o telèfon. Fes-ho amb dades
  inventades i cridant la funció, sense publicar.
- Hi ha cap camí que publiqui sense passar pel filtre? I cap secret que acabi en
  un registre, en un missatge d'error, en un argument de procés o en un temporal?
- Busca dades personals i secrets al que ja és públic: fitxers versionats (també
  dins dels `.docx`, `.xlsx`, PDF i imatges, i les metadades) i l'historial
  disponible.
- A la web: text que entra a `innerHTML` sense escapar, permisos del Drive més
  amplis del necessari, què queda desat al telèfon.

**C. Dades que caduquen** (`MemoriaCau`, `Excel`, `Activitats`)
- Per a cada resultat desat, l'empremta inclou **totes** les fonts de què depèn
  (Excel, catàlegs, configuració, codi, data d'avui)? El defecte que busques és un
  resultat vell que es dona per bo.
- Què passa amb una memòria cau a mig escriure, o amb dos processos alhora?

**D. No perdre feina** (`Actualitzar.bat`, `SincronitzaCatalegs`, `Publicacio`,
`CopiaInformes*`, `Informes*`, `ContactesDb`, `Json`)
- Simula-ho en clones temporals: canvis a les dues bandes, conflicte, push
  rebutjat, tall a mig fer, i `Actualitzar.bat` mentre el programa publica. La
  lògica del `.bat` que no puguis executar al Linux, reprodueix-ne les ordres de
  git i digues que és una reproducció.
- La xarxa que falla a mitges (una carpeta que no es llista, un fitxer bloquejat):
  s'atura o ho pren per «no hi ha res»?

**E. Que l'informe digui el que toca** (`MotorInforme`, `Document`, `Camps`,
`Llicencia*`, `ActExtr*`, `ModTrans`, `Seguiment*`, `ESTRUCTURALS/*.json`)
- Combinacions de catàleg que cap prova no cobreix: camps sense omplir que surten
  al document, `[CAMP:]` o `[OPCIO:]` mal escrits, punts amagats, notes al peu
  desquadrades, claus o Id Firmadoc repetits.
- Incoherències **dins** dels catàlegs i amb `normativa.json`. Els textos legals
  són meus: assenyala'ls i no en proposis cap redacció com si fos segura.

**F. Automatismes i procés resident** (`ModeAutomatic`, `*Auto`, `*Automatic`,
`Safata`, `SegonPla`, `AvisAbansAuto`, `OfficeProces`)
- Canvi d'hora, PC suspès, mitjanit, canvi d'any, dues instàncies, un procés que
  mor amb el mutex agafat. Si un automatisme falla cada dia, on ho veuria jo?

**G. Diferències entre el PowerShell 5.1 del PC i el 7 de les proves**
- Passa PSScriptAnalyzer (correcció i compatibilitat amb la 5.1; el `.nupkg` és a
  les *releases* de GitHub, la PowerShell Gallery pot estar bloquejada) i busca el
  que no veu: codificació per defecte, `ConvertTo-Json`, dates i decimals segons la
  cultura (el PC és en català o castellà), rutes llargues o amb claudàtors.

**H. Rendiment**: només on ho puguis mesurar i amb dades de la mida real (milers
d'activitats), no suposicions.

**I. Les proves mateixes**: guards que no poden fallar, blocs que s'acaben abans
d'hora sense que es noti, i quins dels camins de dalt no tenen cap prova.

## 3. Com es demostra una troballa

- **Executa-ho.** Reprodueix el defecte amb un cas mínim i dades inventades, en
  una carpeta temporal fora del repositori. Aquí raonar sobre el PowerShell ja ha
  donat la resposta equivocada diverses vegades.
- Abans de donar-la per bona, **intenta refutar-la**: mira qui crida la funció, si
  ja hi ha un guard, i si un comentari o un document explica que és a posta.
- Marca cada troballa com a **reproduïda**, **llegida al codi** (i per què no s'ha
  pogut executar) o **per comprovar al PC** (WinForms, Word, Excel, AutoFirma,
  DPAPI), amb els passos exactes que he de fer.
- No omplis: res d'estil, de noms ni de «es podria refactoritzar». Si una àrea està
  bé, digues-ho en una línia amb el que has comprovat. Si no has arribat a mirar
  alguna cosa, digues-ho també.
- Si trobes un secret o una dada personal publicats, digues-me **on són i de quin
  tipus**, sense copiar-ne el valor enlloc, i avisa'm de seguida: no esperis al
  final.

## 4. Què em lliures

**L'informe és a la conversa, no al repositori**: en un repositori públic, una
llista de defectes de seguretat per arreglar és una guia per aprofitar-los.

1. **Un resum curt** en llenguatge planer: com està el programa i les tres coses
   que arreglaries primer.
2. **La taula de troballes**, per gravetat (crítica, alta, mitjana, baixa): què
   passa, en quina situació real em passaria a mi, `fitxer:línia`, com s'ha
   demostrat i si l'arranjament és petit, mitjà o gran.
3. **El detall** de les crítiques i altes: la reproducció, la causa, l'arranjament
   proposat, què podria trencar i quina prova ho vigilaria.
4. **Millores** que valguin la pena, a part dels defectes: cinc com a molt.
5. **Què s'ha revisat i està bé**, **què no s'ha mirat** i la llista del que he de
   comprovar al PC.

Acaba preguntant-me quines troballes vull que arreglis. Quan t'ho digui: un commit
per defecte, amb una prova que s'hagi vist fallar abans de l'arranjament, seguint
`CLAUDE.md`. Llavors sí, afegeix a `arquitectura.md` una secció amb el que s'ha
arreglat, el que està bé i el que he descartat, perquè la pròxima auditoria no ho
repeteixi. El que quedi pendent de seguretat, no l'hi escriguis.
