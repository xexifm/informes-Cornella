@echo off
REM Actualitza el generador d'informes Cornella.
REM - Si tens canvis locals als CATALEGS (ESTRUCTURALS\*.json), els puja a GitHub.
REM - Si tens canvis a codi (.ps1, .bat) els guarda al stash com a copia de
REM   seguretat i continua. No es perden mai.
REM - Sempre acaba a 'main' amb l'ultim commit i mostra resultat.
REM - En acabar, torna a obrir el programa (actualitzat).
REM
REM Doble clic per executar.

setlocal EnableDelayedExpansion
title Actualitzar generador d'informes Cornella
cd /d "%~dp0"

REM --- Manteniment automatic del git: DESACTIVAT ---
REM El clone viu en una unitat de XARXA (\\servidor\...). Alli, el
REM "geometric-repack" que el git llanca sol despres d'un fetch/push no pot
REM reanomenar el fitxer .idx (SMB el te bloquejat) i deixa un rastre d'errors:
REM   Rename from '...tmp-XXXX-pack-....idx' to '....idx' failed.
REM   Should I try again? (y/n)      <- I A SOBRE HO PREGUNTA
REM   fatal: renaming pack ... Permission denied / error: task 'geometric-repack' failed
REM Aquesta pregunta es el pitjor: pot deixar l'actualitzacio ATURADA esperant
REM una tecla. Ho desactivem al clone (nomes afecta aquest repositori) i, per si
REM de cas, li diem al git que no pregunti mai aquestes coses.
REM No perdem res: el repositori es petit i el manteniment no cal.
set "GIT_ASK_YESNO=false"
git config maintenance.auto false >nul 2>&1
git config gc.auto 0 >nul 2>&1

REM --- Tancar el programa si esta obert i ESPERAR que es tanqui del tot ---
REM El programa desa el PID del seu proces viu a running.pid. IMPORTANT: quan
REM s'obre des del boto "Actualitzar" del programa, aquest .bat s'executa com a
REM proces FILL del programa, per aixo el taskkill va SENSE /T: amb /T ens
REM matariem a nosaltres mateixos (a tota la branca de processos) i
REM l'actualitzacio no arribava a executar-se (el programa es tancava pero no
REM s'actualitzava res). Despres esperem que el proces desaparegui del tot per no
REM trobar fitxers bloquejats en fer git.
set "PIDFILE=%LOCALAPPDATA%\InformesCornella\running.pid"
set "GENPID="
if exist "%PIDFILE%" set /p GENPID=<"%PIDFILE%"
if defined GENPID call :TancaGenerador "%GENPID%"
if exist "%PIDFILE%" del "%PIDFILE%" >nul 2>&1

echo === Estat ABANS ===
git branch --show-current
git log -1 --format="%%h  %%s"
echo.

REM --- 0. Detectar fitxers de bloqueig de Word/Excel ---
dir /b "ESTRUCTURALS\~$*" >nul 2>&1
if not errorlevel 1 (
    echo.
    echo  Hi ha plantilles obertes al Word ESTRUCTURALS\~$*  .
    echo    Tanca el Word i torna a executar Actualitzar.bat.
    echo.
    goto :ERROR
)

REM --- 1. Fetch ---
echo Connectant a GitHub...
git fetch origin
if errorlevel 1 (
    echo.
    echo ERROR: no s'ha pogut connectar a GitHub. Comprova la xarxa.
    goto :ERROR
)

REM --- 2. Hi ha canvis als CATALEGS d'ESTRUCTURALS ? Els pugem ---
REM    (codi ps1/bat NO el pujem mai des d'aqui: el toca Claude o tu via PR)
REM ESTRUCTURALS conte els CATALEGS .json (els que escriu
REM l'editor "Editar catalegs"). ATENCIO: abans aqui nomes es feia
REM 'git add ESTRUCTURALS/*.docx'; els .json quedaven bruts, se'ls enduia el
REM 'git stash' del pas 3 i la feina de l'usuari DESAPAREIXIA del programa. Ara
REM s'afegeixen TAMBE els .json i, a mes, es fa una COPIA DE SEGURETAT abans de
REM tocar res de git (i es torna a aplicar despres del pull: la versio de
REM l'usuari PREVAL). Evitem 'findstr' amb ancora "$": el git treu linies
REM acabades en LF i el findstr de Windows falla amb l'ancora de final de linia.
set "PLANTILLES_CANVIADES=0"
for /f "delims=" %%f in ('git status --porcelain -- ESTRUCTURALS') do set "PLANTILLES_CANVIADES=1"

REM COPIA DE SEGURETAT de TOT el que l'usuari pot editar des del programa
REM (ESTRUCTURALS + docs\dades). Es fa SEMPRE i ABANS de tocar res de git, aixi
REM passi el que passi (stash, conflicte, rebase) la feina queda desada en disc.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0suport\SincronitzaCatalegs.ps1" -Fase Backup

REM '0 CAPCALERA.docx' es l'UNIC .docx que segueix sent una plantilla de veritat
REM (la carta amb l'escut i la taula) i NO es pot regenerar. Si l'usuari l'ha
REM mogut o esborrat, el recuperem del repositori en lloc de commitejar-ne
REM l'esborrat, que el perdriem per sempre.
if not exist "ESTRUCTURALS\0 CAPCALERA.docx" (
    echo Recuperant la plantilla '0 CAPCALERA.docx' del repositori...
    git checkout -- "ESTRUCTURALS/0 CAPCALERA.docx"
)

REM Aquest bloc nomes serveix per COMMITEJAR la feina local de l'usuari ABANS
REM del stash (si no, el stash se l'enduria). La regeneracio AUTORITATIVA de
REM docs\dades es fa DESPRES del pull, al pas 4c: la d'aqui es fa amb el cataleg
REM d'abans d'actualitzar i pot quedar-se curta.
if "%PLANTILLES_CANVIADES%"=="1" (
    echo Detectats canvis locals als catalegs d'ESTRUCTURALS.
    echo Regenerant les dades del mobil ^(docs\dades^) des dels catalegs...
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0suport\mobil\ExportaDades.ps1" -Plantilles
    if errorlevel 1 (
        echo  Avis: no s'han pogut regenerar les dades del mobil ^(Word obert o no instal·lat?^). Continuo igualment.
    )
    echo Pujant catalegs i dades del mobil a GitHub...
    REM Els .json (n'hi pot haver de NOUS, encara sense seguiment) i, amb el
    REM 'add -u', qualsevol fitxer JA SEGUIT d'ESTRUCTURALS que s'hagi modificat.
    REM El '-u' hi es per '0 CAPCALERA.docx': es una plantilla de veritat i esta
    REM al repositori, pero nomes s'hi afegien els *.json, o sigui que si l'usuari
    REM la retocava (per exemple canviant la mida de l'escut) el canvi NO es
    REM commitejava mai. Llavors el 'pull --rebase' de mes avall es negava a
    REM comencar ("You have unstaged changes"), s'anava al cami d'error i el
    REM 'reset --hard' se l'enduia: nomes es salvava per la copia de seguretat, i
    REM a la seguent execucio tornava a passar exactament igual.
    REM No es fa 'add ESTRUCTURALS/*.docx' a piu: aixi, si en un clone antic hi
    REM queden vistes en Word encara per migrar a 'local\', no es pugen.
    git add "ESTRUCTURALS/*.json" "docs/dades/*.json"
    git add -u -- ESTRUCTURALS
    git -c user.name="Generador d'informes" -c user.email="generador@local" commit -q -m "Catalegs i dades del mobil actualitzats des de Actualitzar.bat" >nul 2>&1
    if errorlevel 1 (
        echo  No hi havia res a commitejar o el commit ha fallat. Continuo.
    )
)

REM --- 2b. Canvis als textos del correu del mobil (editats des de l'app)? ---
REM    docs\dades\email-textos.json es tracked; si l'usuari l'ha editat des de
REM    l'eina "Textos del correu", el commitegem AQUI (abans del stash; si no,
REM    aniria a parar al stash i no es publicaria).
set "TEXTOS_CANVIATS=0"
for /f "delims=" %%f in ('git status --porcelain -- docs/dades/email-textos.json') do set "TEXTOS_CANVIATS=1"
if "%TEXTOS_CANVIATS%"=="1" (
    echo Detectats canvis als textos del correu del mobil.
    git add "docs/dades/email-textos.json"
    git -c user.name="Generador d'informes" -c user.email="generador@local" commit -q -m "Textos del correu del mobil actualitzats des de l'app" >nul 2>&1
    if errorlevel 1 (
        echo  No hi havia res a commitejar o el commit ha fallat. Continuo.
    )
)

REM Hi havia canvis en alguna cosa PROTEGIDA (catalegs o textos del correu)? Si
REM es aixi, despres del pull els tornarem a aplicar des de la copia (pas 4b).
set "PROTEGITS_CANVIATS=0"
if "%PLANTILLES_CANVIADES%"=="1" set "PROTEGITS_CANVIATS=1"
if "%TEXTOS_CANVIATS%"=="1" set "PROTEGITS_CANVIATS=1"

REM --- 3. Si queden ALTRES canvis (codi), els guardem al stash ---
REM    Abans, pero, comprovem que NO quedi res brut a ESTRUCTURALS: si en
REM    quedes, el stash se l'enduria i l'usuari el perdria de vista (aixo es
REM    exactament el que passava abans). Si passa, avisem ben clar; la copia de
REM    seguretat del pas 2 ja el te desat igualment.
set "CATALEGS_BRUTS=0"
for /f "delims=" %%f in ('git status --porcelain -- ESTRUCTURALS') do set "CATALEGS_BRUTS=1"
if "%CATALEGS_BRUTS%"=="1" (
    echo.
    echo  ATENCIO: encara hi ha canvis a ESTRUCTURALS que no s'han pogut commitejar.
    echo    Tens una copia de seguretat a:
    echo      %LOCALAPPDATA%\InformesCornella\backups
    echo    Es tornaran a aplicar despres d'actualitzar.
    echo.
)

REM Es mira amb 'status --porcelain' i no amb 'git diff': el diff NO veu els
REM fitxers sense seguiment, i n'hi ha prou amb un d'aquests per fer que el
REM 'pull --rebase' es negui a comencar. Que la deteccio d'aqui i la del pull no
REM mirin el mateix es com s'arriba a un pull que peta havent dit que tot era net.
set "STASHED=0"
for /f "delims=" %%f in ('git status --porcelain') do set "STASHED=1"

if "%STASHED%"=="1" (
    echo Hi ha canvis locals que no s'han commitejat. Els guardo al stash com a copia de seguretat...
    git stash push -u -m "Auto-stash per Actualitzar.bat"
    if errorlevel 1 (
        echo ERROR: no s'ha pogut fer stash. Avorto.
        goto :ERROR
    )
)

REM --- 4. Anar a main i actualitzar ---
REM    Silenciat: quan ja hi som escriu "Already on 'main'" i, si hi ha commits
REM    locals pendents de pujar, un "Your branch and 'origin/main' have
REM    diverged" que no es cap problema (el rebase de sota ho arregla) pero fa
REM    patir. Si falla de veritat, l'errorlevel ho detecta igual.
git checkout main >nul 2>&1
if errorlevel 1 (
    echo.
    echo ERROR: no s'ha pogut canviar a la branca 'main'.
    git status
    goto :ERROR
)

REM HISTORIAL REESCRIT (desembre 2026, repas de seguretat). Per treure dades
REM personals de l'historial public, el GitHub pot tenir un historial NOU amb
REM els mateixos fitxers pero uns altres commits. Un 'pull --rebase' damunt
REM d'aixo tornaria a apilar TOT l'historial vell (amb les dades que es volien
REM treure) i el pas 5 el tornaria a pujar. suport\historial.txt porta un
REM numero que nomes canvia quan es reescriu: si el del GitHub no es el
REM d'aquest clone, no es barreja res, es desa el que hi hagi i es posa al
REM dia de cop. Els catalegs de l'usuari es tornen a aplicar igual que sempre
REM al pas 4b (si n'hi havia de canviats).
set "HIST_LOCAL="
set "HIST_REMOT="
for /f "delims=" %%h in ('git show HEAD:suport/historial.txt 2^>nul') do set "HIST_LOCAL=%%h"
for /f "delims=" %%h in ('git show origin/main:suport/historial.txt 2^>nul') do set "HIST_REMOT=%%h"
set "REESCRIT=0"
if not "!HIST_REMOT!"=="" if not "!HIST_REMOT!"=="!HIST_LOCAL!" set "REESCRIT=1"
if "!REESCRIT!"=="1" (
    echo.
    echo  El GitHub ha renovat el seu historial. Em poso al dia sense barrejar-lo
    echo  amb el vell ^(els teus catalegs es tornen a aplicar igual^).
    git stash push -u -m "Actualitzar.bat: abans de l'historial nou" >nul 2>&1
    git reset --hard origin/main
    REM Aqui NO es posa PROTEGITS_CANVIATS=1 com al reset de sota: amb la historia
    REM reescrita no se sap quins commits locals son de debo sense pujar, i es
    REM tornarien a posar versions velles de catalegs que ja eren al GitHub.
    echo  Si hi trobes a faltar algun cataleg, la copia es a:
    echo    %LOCALAPPDATA%\InformesCornella\backups
) else (
    REM SEMPRE rebase, mai "--ff-only" primer.
    REM
    REM Abans es provava 'git pull --ff-only' i, si fallava, es feia el rebase. El
    REM problema es que al pas 2 aquest mateix .bat ACABA DE FER UN COMMIT local
    REM dels catalegs, o sigui que, si el repositori remot tambe ha avancat, el
    REM fast-forward es IMPOSSIBLE PER DEFINICIO. No era cap error, pero cada
    REM actualitzacio escopia un "fatal: Not possible to fast-forward, aborting."
    REM amb quatre pantalles de "hint:" que feien patir sense motiu.
    REM
    REM Un rebase quan NO hi ha res local es exactament un fast-forward, aixi que
    REM fer sempre rebase no perd res i el missatge espantos desapareix.
    echo Integrant els canvis del GitHub...
    git pull --rebase origin main
    if errorlevel 1 (
        echo.
        echo  El pull no ha pogut acabar. Els TEUS catalegs manen:
        echo    em poso al dia i els torno a aplicar.
        REM Nomes s'avorta el rebase si N'HI HA UN a mitges. Si el pull s'ha negat a
        REM comencar (per exemple per canvis sense estadiar), no n'hi ha cap i el
        REM 'git rebase --abort' nomes escopia un "fatal: no rebase in progress"
        REM que feia patir sense motiu.
        if exist ".git\rebase-merge" git rebase --abort
        if exist ".git\rebase-apply" git rebase --abort
        REM I ABANS del reset, desar el que hi hagi. El 'reset --hard' esborra els
        REM canvis no commitejats i aqui hi arribava, per exemple, la capcalera que
        REM l'usuari acabava de retocar: es salvava de miracle, per la copia de
        REM seguretat del pas 2. Amb el stash queda desada tambe al propi git.
        git stash push -u -m "Actualitzar.bat: abans de posar-me al dia" >nul 2>&1
        git reset --hard origin/main
        REM Els catalegs committejats aqui i SENSE PUJAR tambe se'ls ha endut el
        REM reset: la copia del pas 2 els porta, i s'han de tornar a aplicar
        REM encara que avui no s'hagi editat res.
        set "PROTEGITS_CANVIATS=1"
    )
)

REM --- 4a. Endrecar la carpeta 'local' ---
REM    Si vens d'una versio antiga, les carpetes locals encara son a l'arrel
REM    del clone ('Informes generats', 'BASE DE DADES ACTIVITATS'...) i les
REM    vistes en Word encara son a ESTRUCTURALS. Aixo ho mou tot a 'local\'.
REM    Va DESPRES del pull (abans no existiria ni el Migracio.ps1) i es
REM    idempotent: si ja esta fet, no fa res.
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command ". '%~dp0suport\Migracio.ps1'; [void](Invoke-MigracioLocal)"

REM --- 4b. Tornar a aplicar els catalegs de l'usuari (PREVALEN) ---
REM    Despres del pull, els catalegs que hagin baixat es substitueixen pels que
REM    tenia l'usuari (copia del pas 2). Aixi la seva feina mai no es perd, ni
REM    quan el repositori ha tocat el mateix fitxer. Si el resultat difereix del
REM    que hi ha al repositori, es committeja i es puja.
REM    EXCEPCIO: '0 CAPCALERA.docx'. Es un ZIP, no es pot fusionar, i si l'han
REM    tocat les DUES bandes "la teva versio preval" vol dir llencar la de
REM    l'altra. Va passar: el bloc [[CAP:LLIC]] hi acabava d'entrar, la copia de
REM    l'usuari se'l va endur i la versio sense el bloc es va PUJAR a main. Ara,
REM    en aquest cas, no es toca res (es queda la del repositori, que el
REM    programa necessita sencera), la de l'usuari es queda a la copia de
REM    seguretat, el clone queda NET (o sigui que no es puja res) i el codi de
REM    sortida 2 fa que ho tornem a dir al final.
set "COLISIO_CATALEGS=0"
if "%PROTEGITS_CANVIATS%"=="1" (
    echo.
    echo Tornant a aplicar els teus catalegs ^(la teva versio preval^)...
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0suport\SincronitzaCatalegs.ps1" -Fase Restore
    if errorlevel 2 set "COLISIO_CATALEGS=1"
)

REM Les VISTES en Word dels catalegs es regeneren des dels JSON i van a
REM local\vistes-catalegs\ (son derivades: no es pugen, nomes serveixen per
REM llegir un cataleg sencer sense obrir el programa).
REM IMPORTANT: aixo va DESPRES del pull, no abans. Si es feia abans, es generaven
REM amb la versio ANTIGA del programa i un canvi de format de les vistes no
REM arribava mai (calia executar Actualitzar.bat dos cops).
echo.
echo Actualitzant les vistes en Word dels catalegs...
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0suport\GeneraVistes.ps1"

REM --- 4c. Regenerar les dades del mobil (docs\dades) des dels catalegs ---
REM
REM PER QUE AQUI I PER QUE SEMPRE. Abans aixo NOMES es feia al pas 2, i nomes
REM si 'git status' veia canvis locals sense commitejar a ESTRUCTURALS. O sigui
REM que quan el cataleg canviava en un commit que arribava pel PULL -que es com
REM hi entren els canvis fets des d'un altre PC o des del repositori- la
REM regeneracio NO s'executava MAI i docs\dades es quedava enrere en silenci.
REM Va passar de debo: cataleg-REQ1.json es va quedar 6 commits i 5 dies enrere,
REM sense la seccio de VMP i citant normativa d'incendis DEROGADA, mentre el PC
REM generava be perque llegeix ESTRUCTURALS directament.
REM
REM Es el mateix motiu que ja fa que les vistes en Word vagin despres del pull
REM (vegeu el comentari de just aqui sobre) i no s'hi havia aplicat.
REM
REM Es fa SEMPRE i sense cap comprovacio de frescor: es JSON -> JSON i triga un
REM instant (a diferencia de les vistes, que obren el Word). Si no ha canviat
REM res, els fitxers surten identics i el 'git commit' de just aqui sota no
REM troba res a pujar. Aixi no hi ha cap condicio que es pugui tornar a quedar
REM curta.
echo.
echo Regenerant les dades del mobil ^(docs\dades^) des dels catalegs...
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0suport\mobil\ExportaDades.ps1" -Plantilles
if errorlevel 1 (
    echo  Avis: no s'han pogut regenerar les dades del mobil. Continuo.
)

REM Pugem el que hagi quedat: els catalegs de l'usuari i les dades del mobil
REM (les vistes ja no, que ara son locals i no es pugen).
git add "ESTRUCTURALS/*.json" "docs/dades/*.json"
git add -u -- ESTRUCTURALS
git -c user.name="Generador d'informes" -c user.email="generador@local" commit -q -m "Catalegs actualitzats des de Actualitzar.bat" >nul 2>&1
if errorlevel 1 (
    echo  Els catalegs ja estaven al dia ^(res a commitejar^).
)

REM --- 5. Pujar a GitHub si el 'main' local va per davant de l'origin ---
REM    (commits fets per aquest .bat: plantilles, textos del correu, o algun de
REM    pendent d'una execucio anterior que no es va poder pujar).
set "PENDENTS=1"
for /f %%c in ('git rev-list --count origin/main..HEAD') do set "PENDENTS=%%c"
REM    ABANS, que el que es puja es pugui fer public (desembre 2026, repas de
REM    seguretat): cap fitxer fora de la llista, cap correu, telefon ni DNI
REM    (suport\ComprovaPublicacio.ps1, les mateixes regles que la publicacio del
REM    programa). Si no, no es puja res i els commits es queden en local.
set "PUBLICABLE=1"
if not "%PENDENTS%"=="0" (
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0suport\ComprovaPublicacio.ps1"
    if errorlevel 1 set "PUBLICABLE=0"
)
if not "%PENDENTS%"=="0" if "%PUBLICABLE%"=="1" (
    echo Pujant els canvis locals a GitHub...
    git push origin main
    if errorlevel 1 (
        echo  No s'han pogut pujar els canvis. Es queden en local fins la propera.
    )
)

REM --- 6. (Ja no) les activitats al Drive i el mapa de precintades ---
REM    Fins al desembre de 2026 es feien aqui. Ara no depenen d'actualitzar el
REM    programa: les activitats es pugen al Drive i el mapa public de
REM    precintades es refa i es puja despres de cada baixada del GIA
REM    (GiaBaixada.ps1 + Publicacio.ps1), i les dades dels catalegs per al
REM    mobil, tambe en tancar l'editor de catalegs. Treure-ho d'aqui fa que
REM    actualitzar sigui mes rapid.

echo.
echo === Estat DESPRES ===
git branch --show-current
git log -1 --format="%%h  %%s"

if "%STASHED%"=="1" (
    echo.
    echo NOTA: hi havia canvis locals a fitxers de codi: estan al stash.
    echo   Per recuperar:    git stash pop
    echo   Per veure:        git stash list
    echo   Per descartar:    git stash drop
)

REM Es repeteix aqui al final perque enmig de l'actualitzacio l'avis queda amunt
REM i no es veu. Sense aixo, l'usuari es queda amb un retoc seu sense aplicar
REM sense saber-ho.
if "%COLISIO_CATALEGS%"=="1" (
    echo.
    echo  ============================================================
    echo   ATENCIO: una plantilla ha canviat a les DUES bandes.
    echo.
    echo   S'ha quedat la versio del repositori, perque el programa la
    echo   necessita sencera. El teu retoc NO s'ha perdut: es a
    echo     %LOCALAPPDATA%\InformesCornella\backups
    echo   ^(la carpeta amb la data d'avui^).
    echo.
    echo   No s'ha pujat res a GitHub. Passa-li aquesta copia a en
    echo   Claude i ajuntara les dues coses.
    echo  ============================================================
)

echo.
echo Fet.
echo.
echo Prem qualsevol tecla per tancar aquesta finestra i obrir el programa actualitzat...
pause >nul
call :ReobrePrograma
exit

REM ==========================================================================
REM  Sortida amb ERROR: no s'ha actualitzat. Tornem a obrir el programa (amb la
REM  versio actual, sense canvis) perque l'usuari no es quedi sense el programa.
REM ==========================================================================
:ERROR
echo.
echo Prem qualsevol tecla per tancar aquesta finestra i tornar a obrir el programa...
pause >nul
call :ReobrePrograma
exit /b 1

REM ==========================================================================
REM  Subrutines
REM ==========================================================================

REM Tanca el generador (PID a %1) SENSE /T i espera fins a ~20s que desaparegui.
:TancaGenerador
set "_p=%~1"
tasklist /FI "PID eq %_p%" /FI "IMAGENAME eq powershell.exe" 2>nul | find "%_p%" >nul
if errorlevel 1 goto :eof
echo Tancant el generador que esta obert ^(PID %_p%^)...
taskkill /PID %_p% /F >nul 2>&1
set /a _n=0
:tg_wait
tasklist /FI "PID eq %_p%" /FI "IMAGENAME eq powershell.exe" 2>nul | find "%_p%" >nul
if errorlevel 1 goto :eof
set /a _n+=1
if %_n% geq 20 goto :eof
ping -n 2 127.0.0.1 >nul
goto :tg_wait

REM Torna a obrir el programa (via el .vbs, sense finestra de consola).
:ReobrePrograma
start "" wscript.exe "%~dp0suport\GenerarInforme.vbs"
goto :eof
