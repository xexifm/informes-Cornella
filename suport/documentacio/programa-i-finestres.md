# El programa i les seves finestres

Tret de `suport/CLAUDE.md` (desembre 2026). Llegeix-lo abans de tocar
`Menu.ps1`, `Safata.ps1`, `AccesDirecte.ps1`, `UiComuns.ps1`, `UiFinestra.ps1`,
`OfficeProces.ps1`, `SegonPla.ps1`, `Configuracio.ps1` o `Settings.ps1`.

## Els enllaços del menú: dues trampes en una
Els enllaços **Capçalera** / **Conclusions** del costat de «Què vols fer?» van
sortir malament de primera:

1. **Un `LinkLabel` té UNA sola lletra per a tot el text**, i amb la Segoe UI del
   programa el llapis `✏️` sortia com un **quadrat**. Als xips de les rajoles sí
   que n'hi ha perquè allà es dibuixa a part, amb `Segoe UI Emoji`
   (`TextRenderer.DrawText`). Als enllaços: **sense emoji**.
   **I passava a TOT el programa** (setembre 2026: «Obre la norma», «Recuperar
   dades», els ✓/⚠ de Configuració, la ⓘ de l'editor…). Ara hi ha
   **`_PosaIcona`** (`UiFinestra.ps1`): dibuixa el símbol amb `Segoe UI Emoji`
   en una imatge i la posa al costat del text (a `_AddPeuBotons`, la clau
   `Icona`). Les fletxes ← → ↑ ↓ sí que hi són a la Segoe UI. **Guard** a
   `06-guards.ps1`: cap símbol al text d'un control sense passar per aquí
   (validat tornant a posar la cadena d'enllaç a «Obre la norma»). Dins d'una
   frase (una etiqueta, un tooltip, un MessageBox) no hi ha manera de posar-hi
   la imatge: allà **es diu amb paraules**.
2. **Un scriptblock SENSE `.GetNewClosure()` no veu els LOCALS de la funció que
   el crea**, només l'àmbit de l'script. El bloc es va posar **abans** de
   declarar `$result` i sense closure: `$result.Choice = …` queia sobre `$null`,
   el menú es tancava i **el programa sortia sense fer res** («es tanca el
   programa i no passa res més»). Ara va **després** de `$result` i **amb**
   closure, com tots els altres handlers de `Select-Mode`.
   - Prova que ho vigila: **cada `$result.Choice =` de `Menu.ps1` ha
     d'anar després de la declaració i dins d'un bloc amb `.GetNewClosure()`**.
     Validada injectant el cas.
   - Ull amb la variant contrària: un scriptblock **sense** closure sí que
     resol bé quan la variable és de l'àmbit de l'**script** (`$propagate` de
     `SeleccioItems.ps1`). El que no veu són els **locals d'una funció**.

## Ancorar el programa a la barra de tasques (`suport/AccesDirecte.ps1`)
**Windows no deixa ancorar un `.bat`** (ni un `.vbs`): només accessos directes
que apuntin a un **executable**. Per això el `.lnk` apunta a
`wscript.exe "<clone>\suport\GenerarInforme.vbs"` — que és exactament el que ja
fa `GenerarInforme.bat` — amb `IconLocation` = `suport\cornella.ico`. Es deixa a
l'**escriptori** i al **menú Inici** (des d'allà se cerca i s'ancora).

- **No s'ancora sol i no s'ha d'intentar**: des del Windows 10, el verb *Pin to
  taskbar* ja no és invocable per codi. Els trucs que corren escriuen al
  registre (`Taskband`) i reinicien l'explorer: són fràgils i poden carregar-se
  la barra de tasques de l'usuari. Es deixa el `.lnk` fet i un clic dret.
- **LA DRECERA HA DE PORTAR L'`AppUserModelID`, i el mateix que el procés.** Sense
  això, per a Windows la icona ancorada i la finestra del programa són **dues
  aplicacions diferents**: l'ancorada surt **sense icona** i en obrir-la apareix
  un **segon botó** a la barra de tasques en lloc d'il·luminar-se el que ja hi
  havia. Va passar exactament així.
  - El procés ja se'l posava (`SetCurrentProcessExplicitAppUserModelID`, a
    `UiComuns.ps1`); el que faltava era **posar-l'hi a la drecera**.
  - `WScript.Shell` **no sap** escriure aquesta propietat: cal
    `IShellLink` → `IPersistFile.Load` → QI `IPropertyStore` →
    `SetValue(PKEY_AppUserModel_ID, …)` → `Commit` → `Save`. Les interfícies es
    declaren amb `Add-Type` i es compilen en viu (mateix patró que
    `_PickFolderModern`), en **C# 5** (PowerShell 5.1 no en compila de més nou).
  - `PROPVARIANT` per a una cadena: `vt = 31` (VT_LPWSTR) i el punter **al byte
    8** (2 del tipus + 6 de reservats), tant a 32 com a 64 bits; s'allibera amb
    `PropVariantClear`. Comprovat amb `Marshal.SizeOf`: `PROPERTYKEY` = 20.
  - **L'identificador està escrit en UN SOL LLOC** (`AccesDirecte.ps1`) i
    `UiComuns.ps1` el llegeix d'allà — per això `UiComuns.ps1` carrega
    `AccesDirecte.ps1` si no hi és. Hi ha prova que compta el literal a tot
    `suport/` i falla si n'apareix un segon (validada injectant-lo).
  - **`IconLocation` amb l'índex** (`…\cornella.ico,0`): sense ell hi ha Windows
    que es queden amb la icona genèrica.
  - **Si ja estava ancorat, s'ha de desancorar i tornar a ancorar**: Windows es
    queda la còpia del dia que es va ancorar. Ho diu el `.bat` i el `LLEGEIX-ME`.
- **…I DESPRÉS ES VA PERDRE LA ICONA.** L'AppUserModelID va arreglar l'agrupació
  i va destapar la segona meitat: **`New-Object System.Drawing.Icon($path)` dóna
  una icona BUIDA amb aquest `.ico`**, perquè el de l'Ajuntament porta **les set
  mides comprimides en PNG** i el GDI+ no les sap descomprimir — és exactament la
  mateixa trampa que ja feia sortir l'escut buit al caixetí de la signatura.
  Abans no es notava perquè la barra de tasques agrupava el programa sota el
  PowerShell i hi sortia **la icona d'ell**; en donar-li identificador propi va
  passar a fer servir la de la finestra, que era buida.
  - **`_IcoTriaFrame` ha passat de `PdfSignar.ps1` a `UiComuns.ps1`**: ara la fan
    servir dos mòduls, i allà és on van els helpers compartits. `PdfSignar` la
    segueix cridant igual.
  - **`_IconaDeIco`** (nova, a `UiComuns.ps1`): llegeix la taula del `.ico`,
    agafa el PNG de la mida demanada i en fa una icona de veritat amb
    `Bitmap.GetHicon()` + `Icon.FromHandle`. Com que `FromHandle` **no** es fa
    seva la nansa, se'n fa un `Clone()` gestionat i es crida `DestroyIcon`.
    Respatller a `Icon(path, Size)` si algun dia el `.ico` porta imatges DIB.
  - **L'escut de la drecera es copia al disc LOCAL**
    (`%LOCALAPPDATA%\InformesCornella\cornella.ico`) i l'`IconLocation` hi apunta:
    **el clone de l'usuari viu en una unitat de xarxa** i l'explorador no és de
    fiar carregant icones d'allà per a un element ancorat. Si la còpia falla, es
    fa servir la del clone.
- `Crear-acces-directe.bat` (arrel) i el pas 4 d'`Instalar.bat` el criden.
- **Obrir el programa en iniciar el Windows** (⚙ Configuració → *Informes
  programa*, desembre 2026): la mateixa drecera a la carpeta d'inici
  (`Set-IniciAmbWindows`, que crida `New-AccesDirecteInformes` amb aquell sol
  destí). L'estat és la drecera, no els settings; **«en segon pla»** és
  l'argument `-SegonPla` de la drecera (`Get-IniciAmbWindowsMode`), que el
  `.vbs` passa al PowerShell i `Main` arrenca directament a la safata.

## El programa és RESIDENT: tancar = safata (`suport/Safata.ps1`)
L'usuari (desembre 2026): «Vull que el programa sempre estigui actiu en segon
pla encara que el tanqui (que es pugui tancar des del menú d'icones ocult)». Els
automatismes els passa el rellotge del programa: amb el programa tancat no
corria cap.
- **Tancar el menú o la X de qualsevol pas** deixa el programa a la safata
  (`Wait-SafataRepos`: cap finestra, `DoEvents` + el rellotge cada minut).
  Un clic a la icona, o tornar-lo a obrir (la segona instància fa `Set` d'un
  esdeveniment amb nom, `Send-SafataObrir`), torna al menú. **Sortir** només
  des de la icona (clic dret), i pregunta.
- **Cap `exit` dins d'una funció del programa** (guard d'AST; només el de `Main`
  abans d'arrencar): la X fa **`Stop-FluxTancat`**, una excepció marcada que
  `Main` converteix en repòs. **Els `catch` dels fluxos l'han de deixar passar**
  (`Test-FluxTancat`) sense ensenyar «Error» — hi ha guard per a l'assistent,
  Seguiment i Llicència. Si n'escrius un de nou que envolti un diàleg, igual.
- **Un error que arriba a `Main` ja no tanca el programa**: es diu i es torna al
  menú. Qui ja l'ha ensenyat ho marca amb `Set-ErrorMostrat`; un flux que
  s'atura després d'avisar (no troba l'Excel, no hi ha Word) fa
  **`Stop-FluxAvisat`**: torna al menú sense dir res més.
- **`[Environment]::Exit` només a `Exit-ProgramaResident`**, que abans treu la
  icona (si no, es queda a la safata fins que hi passes el ratolí) i el
  `running.pid`. Guard.
- **Per què `DoEvents` i no `Application.Run` ni una finestra amagada**:
  `Application.Run` desmunta el context del fil en acabar (la `NotifyIcon` no
  és de fiar que el sobrevisqui), i una finestra «invisible» amb `ShowDialog`
  segueix sent visible per a `FocusProcessWindow`, que la triaria en lloc del
  menú.
- El rellotge (`Invoke-RellotgeAutomatismes`) és **un sol** per al menú i per
  a la safata.
- **Un `.bat` amb una ordre de PowerShell llarga és un niu d'errors**, i per això
  la feina és al `.ps1` (`Invoke-CrearAccesDirecte`). Concretament: **dins de
  cometes dobles el `cmd` NO interpreta el `|`, però sí que deixa passar el `^`
  literal** — o sigui que un `^|` escrit «per si de cas» arriba tal qual al
  PowerShell i peta. Hi ha prova de font que no hi hagi cap `^` dins de cometes
  al `.bat`, i que sigui ASCII pur.
- `Get-AccesDirecteObjectiu` / `Get-AccesDirecteDestins` són **pures** i es
  proven a Linux (destí, arguments entre cometes, icona, barra final del clone).

## El botó 📁 del menú: la carpeta dels informes
A l'esquerra de ⚙, obre la carpeta on es desen els informes. La ruta surt de
**`_ResolveOutputDir`** —la mateixa que fa servir la generació, o sigui la de
**Configuració** amb el seu respatller local—: **cap ruta escrita al codi**, i
hi ha prova que ho vigila (validada injectant una ruta `I:\…`). **No tanca el
menú**: obrir una carpeta no és triar cap opció. L'emoji de carpeta és
**astral** (U+1F4C1) i va amb `ConvertFromUtf32`, mai amb `[char]`.

## Que una finestra hi CAPIGA sempre (`suport/UiFinestra.ps1`)

En una pantalla més baixa —el PC de casa, o el Windows amb l'escalat al 125%—
diverses pantalles d'aquest programa surten **més altes que l'àrea de treball**,
i els botons de baix queden fora i no s'hi pot arribar. Els casos: l'editor de
catàlegs (`MinimumSize` 836×**700**), la base de llicències i el pas de
documentació (client 1080×660), les actes extraordinàries (1160×**680**).

Es resol en dos temps, i **calen tots dos**:

1. **`AutoScroll = $true` a totes les finestres.** Si s'encongeixen i algun
   control queda per sota, surt la barra vertical. Es deixa que WinForms calculi
   sol la zona a recórrer (`AutoScrollMinSize` a zero): així una graella
   `Dock='Fill'` **segueix encongint-se** com sempre en lloc d'estrenar una barra
   que no calia.
2. **Només quan la finestra no hi cap**: es retalla a l'àrea de treball i,
   **abans**, se li baixa el `MinimumSize` —sense això el Windows es nega a
   encongir-la i el pas 1 no serveix de res—. En aquest cas sí que s'hi fixa
   `AutoScrollMinSize` = **l'alçada de disseny**, que és l'única manera de
   garantir que s'arriba a tot, també al que està ancorat a baix (que si no puja
   i es comprimeix). L'amplada es deixa a 0: els controls ancorats a la dreta ja
   s'estrenyen sols i posar-hi l'amplada trauria una barra horitzontal inútil.
   La finestra també es **corre** perquè quedi sencera dins de l'àrea: una
   centrada que sobresurt per baix també sobresurt per dalt, i llavors ni la
   barra de títol es pot agafar.

- La decisió és **pura** (`_MidaFinestraDinsPantalla`) i es prova a Linux;
  `_AjustaFinestraAPantalla` només l'aplica. Va al **`Shown`**, no abans: fins
  llavors el `ClientSize` encara pot canviar.
- **Per què un fitxer a part i no `UiComuns.ps1`**: el planificador de rutes
  (`rutes/Ruta.ps1`, i `Coordenades.ps1` que el carrega) corre en un **procés
  propi** i no pot carregar `UiComuns.ps1`, que **sí que executa coses en
  carregar-se** (AppUserModelID, icona). `UiFinestra.ps1` només defineix
  funcions, i per això el poden compartir els dos processos sense arrossegar-ne
  els efectes.
- Les pantalles del programa hi entren totes per `_NewForm`; les cinc finestres
  que es fan a mà (dues a `Ruta.ps1`, una a `Coordenades.ps1`, la de progrés a
  `rutes/EinesUi.ps1` i una a `EnviarCorreu.ps1`) criden
  `_AjustaFinestraAPantalla` des del seu `Shown`.
  **Hi ha una prova de FONT que compta els `New-Object …Forms.Form` de cada
  fitxer i exigeix el mateix nombre de crides**, validada injectant una finestra
  òrfena i comprovant que passa a vermell.
- L'ordre al `Shown` importa: **primer `_AvisaSolapaments`, després l'ajust**.
  Al revés, encongir la finestra faria que controls ancorats a baix es trepitgin
  i sortirien avisos de solapament que no són cap defecte.

## El programa no pot deixar penjades les finestres dels altres

L'usuari (octubre 2026): «no em deixa fer servir finestres fora de l'aplicació:
la carpeta de Windows; quan ha generat l'informe no em deixa anar a la finestra
de Word de l'informe (he de tancar el programa)». Tres coses que ho feien, i
totes tres tenen guard a `06-guards.ps1` (validat injectant-les):

1. **L'usuari treballava al Word d'AUTOMATITZACIÓ del programa.** En acabar,
   es feia `$word.Visible = $true` i s'hi obria l'informe: un Word lligat al
   programa, sense avisos (`DisplayAlerts = 0`: tancar sense desar no
   preguntava) i amb les macros permeses. Ara `Show-InformeAlUsuari` tanca el
   Word del programa i obre el document al Word de l'usuari. I l'assistent de
   requeriments ja no arrenca el Word al pas 3 (els catàlegs són JSON): un Word
   amagat vivint mentre l'usuari tria només fa nosa.
2. **Obrir un document des d'aquest procés** (`Invoke-Item`,
   `Start-Process <fitxer>`) fa la conversa DDE amb el Word des del fil de les
   finestres, i just després el programa obre un diàleg o es posa a treballar.
   `Open-PerUsuari` ho fa des d'un procés a part (`rundll32 … ShellExec_RunDLL`;
   les carpetes, `explorer.exe`).
3. **Esperar bloquejant el fil de les finestres**: `ReadToEnd()` de la sortida
   d'un procés (l'AutoFirma, 5-35 s) no atén cap missatge, i qui n'envia un a
   les finestres del programa (l'explorador, el Word) s'hi queda esperant.
   `Wait-ProcesCapturat` llegeix en segon pla i espera amb `WaitForExit(ms)`,
   que en un fil STA sí que atén els missatges enviats.
4. **Un Word o un Excel MIG TANCAT** (novembre 2026: «segueix passant… no em
   deixa fer res a la carpeta fins que no tanqui el programa»). El programa
   feia `.Quit()` i alliberava NOMÉS l'aplicació; cada document, full, rang o
   selecció que havia tocat el PowerShell és una referència COM més, i amb
   referències vives l'`EXCEL.EXE` (documentat) i el `WINWORD.EXE` es queden
   amagats i mig morts **fins que surt el procés del programa**. L'explorador,
   en obrir un document, parla per DDE amb totes les finestres (SendMessage
   sense límit de temps) i es queda esperant la que no contesta; i el Word que
   ha d'obrir l'informe pot anar a parar a la instància mig morta. L'Excel es
   llegeix a cada Pas 2: per això passava «quan s'ha generat un informe o
   similar». Ara **tot** es tanca per `Close-AppOffice` (`OfficeProces.ps1`):
   el PID abans de tancar (Excel: `Hwnd`; Word: un `Caption` únic que hi posa
   `New-WordApp` i `FindWindow('OpusApp')`), `Quit`, `FinalReleaseComObject`,
   el recollidor dues vegades i **esperar que el procés surti** (20 s com a
   màxim, atenent missatges). `Show-InformeAlUsuari` obre l'informe DESPRÉS.
   Cada tancament s'apunta a `%LOCALAPPDATA%\InformesCornella\office-log.txt`
   («NO HA SORTIT» = aquest és el procés que penja). Guard: cap `.Quit()` fora
   d'`OfficeProces.ps1` (validat injectant-ne un a `PdfSignar.ps1`), i proves
   amb processos de debò (un que surt, un que no).
5. **Una finestra del programa PENJADA de l'explorador** (novembre 2026, amb un
   vídeo de l'usuari: clica la carpeta, s'activa un instant però queda DARRERE
   del menú, i el menú torna a ser l'actiu en menys d'un quart de segon). És el
   comportament d'una finestra amb **propietari** d'un altre procés: el Windows
   la manté per sobre del propietari i els dos fils comparteixen l'entrada.
   `ShowDialog()` i `MessageBox.Show()` sense propietari agafen la finestra
   activa (`GetActiveWindow`), que amb l'entrada enganxada pot ser la de
   l'explorador, i la cadena s'autoalimenta. **`_DesenganxaPropietariAlie`**
   (`UiFinestra.ps1`), el primer que fa `_AjustaFinestraAPantalla` (el lloc per
   on passen TOTES les finestres en obrir-se, també les de rutes): si el
   propietari és d'un altre procés, `GWL_HWNDPARENT = 0` (i si l'havia deixat
   desactivat, `EnableWindow`), i ho apunta a
   `%LOCALAPPDATA%\InformesCornella\finestres-log.txt` amb el procés, la classe
   i el títol de qui penjava. **No s'ha pogut veure d'on ve el primer enganxament**
   (no hi ha Windows a les proves): el registre és per saber-ho. Guard validat
   traient-ne la crida.

   **Dues pantalles** (desembre 2026: «em salta un avís a l'altra o la següent
   secció em canvia de pantalla»). `CenterScreen` centra on hi ha el **ratolí**, i
   un `MessageBox` sense finestra activa surt a la principal. `_SegueixPantalla`
   (`UiFinestra.ps1`; la crida `_NewForm` i cada finestra feta a mà, amb guard)
   recorda la pantalla de l'última finestra i hi posa la següent al `Load`; els
   avisos i diàlegs d'arxiu els hi porta un ganxo `WH_CBT` d'aquell fil. Es desa a
   `%LOCALAPPDATA%\InformesCornella\pantalla.txt`. El Word i l'Excel s'obren on
   ells volen.

6. **El CORRECTOR del Word del programa** (desembre 2026, generant la vista de
   REQ1 a `Actualitzar.bat`): «Hay demasiados errores ortográficos o
   gramaticales en Documento3…» és un diàleg **modal** que el `DisplayAlerts`
   no treu. Amb ell obert el Word rebutja totes les crides
   (`RPC_E_CALL_REJECTED`: la vista no es va desar) i tampoc no es deixa tancar
   («hay un cuadro de diálogo abierto»). **`Set-CorrectorDocument`** (`Motor.ps1`)
   amaga els errors **del document** abans d'escriure-hi (vista i
   `Write-InformeDocx`); l'informe els torna a ensenyar abans de desar-se.
   **Mai** `Options.CheckSpellingAsYouType`: és una preferència de l'usuari que
   el Word recorda per a tots els seus documents. Guard a `06-guards.ps1`
   (validat traient-ne la crida).

## Controls que es trepitgen: la tolerància
`_TrobaSolapaments` avisava de pantalles que es veuen perfectament (una etiqueta
que passa **un píxel** per sota d'un radio, el títol i el subtítol de la banda
granat) i l'avís es va tornar soroll que ningú llegia — l'usuari: *«Calen tots
aquests avisos de Pantalla mal col·locada??»*. Ara ha de trepitjar com a mínim
**8 px en les DUES direccions** (`$Script:SolapMinPx`) **i** cobrir el **15%**
del control més petit (`$Script:SolapMinPct`). Amb això calla en els casos reals
que no molesten i segueix cridant quan un botó tapa una etiqueta de debò —que és
com es va trobar el defecte de `Select-LlicFase`, on els botons anaven a una `Y`
clavada al codi i ara surten del **peu real** de l'última etiqueta.

## Configuració per ordinador (portabilitat)
- El programa és **portable**: cap ordinador nou hauria de necessitar tocar
  codi ni `config.ps1`. Hi ha tres capes de prioritat creixent: valor
  hardcodejat al codi → `suport/config.ps1` (compartit via git, valor per
  defecte comú) → `%LOCALAPPDATA%\InformesCornella\settings.json` (NOMÉS
  aquest PC, mai versionat).
- `suport/Settings.ps1`: `Load-AppSettings`/`Save-AppSettings` (mateix idioma
  que `Save-LastReport`/`Load-LastReport`) + funcions pures testejables
  `_ResolveEffectiveValue` (override si no buit, sino per defecte) i
  `_BuildSettingsOverrides` (què es desa: només els camps que l'usuari ha
  deixat diferents del valor per defecte, mai buits).
- `suport/Configuracio.ps1`: pantalla **⚙ Configuració** del menú principal.
  6 camps (Informes, Excel d'activitats, sortida d'informes, sortida de
  rutes, Drive mòbil, i **carpeta de còpia dels informes** `CopiaInformesDir`,
  que fa servir l'eina *Copiar informes*) amb explorador de carpetes i indicador ✓/⚠ en viu
  (`Test-Path`, no bloqueja desar). Secció "Manteniment": branca + últim
  commit i el botó **🔄 Actualitzar el programa**, que llança el mateix
  `Actualitzar.bat` (`Start-Process`, finestra visible) i tanca l'app —
  `Actualitzar.bat` NO s'ha tocat, segueix funcionant igual en doble clic.
- **Important:** `GenerarInforme.ps1` i `suport/rutes/Ruta.ps1` són processos
  independents (cadascun amb el seu propi `config.ps1`); cada un dot-sourceja
  `Settings.ps1` i aplica l'override pel seu compte, DESPRÉS de carregar el
  seu `config.ps1` i ABANS de derivar-ne res més (p.ex. les subcarpetes de
  Drive a partir de `$DriveBaseDir`).

## ENRERE NO PERD RES (desembre 2026)

L'usuari va marcar un requeriment i no li va sortir a l'informe: havia tornat
Enrere pel camí. «Enrere no ha de fer perdre res, només anar a la pantalla
anterior.» La regla, per a **qualsevol** pantalla amb Enrere:

- **La pantalla torna el que té, amb qualsevol botó** (`Nav='back'; Data=…`), i a
  Llicència també amb la X: es recull a `FormClosing`. Guard a `06-guards.ps1`.
- **L'assistent ho recorda ABANS de mirar `Nav`.**
- **Enrere al primer pas (al menú), la X i un error en generar** deixen l'informe
  **a mitges** (`Esborranys.ps1`): en tornar al mateix assistent es pregunta si
  es vol continuar. Es pregunta perquè, si es recuperés sol, l'informe d'una
  altra activitat sortiria amb els punts de la primera. Només en memòria, mentre
  el programa és obert.
- **Canviar l'ID GIA** a mig camí pregunta si es conserva la feina (corregir un ID)
  o es comença de nou (una altra activitat).
- Les activitats extraordinàries i el seguiment, igual. L'editor de textos de
  correu pregunta si es volen desar els canvis.

**Per què cap auditoria no ho havia vist**: les finestres no s'obren a Linux i les
proves començaven amb la tria ja feta. `25-navegacio.ps1` fa córrer els
assistents de debò amb pantalles de mentida: fins a l'última, Enrere fins al
menú, tornar-hi, i el document ha de ser **el mateix**. **Un pas nou d'un
assistent s'ha d'afegir a aquella prova.**
