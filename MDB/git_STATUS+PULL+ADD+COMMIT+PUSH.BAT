@echo off
setlocal
REM ====================================================================
REM  NOME FILE : git_STATUS+PULL+ADD+COMMIT+PUSH.BAT
REM  REPOSITORY: la cartella di questo bat (Msys_TB12_FILES\MDB)
REM  SCOPO     : status, pull (solo fast-forward) PRIMA del commit,
REM              add di tutto, commit, push, status finale.
REM              Ogni passo viene scritto nel LOG.
REM  LOG       : git_LOG.txt nella stessa cartella (in coda ad ogni
REM              esecuzione). E' escluso da git tramite .git\info\exclude
REM              (regola locale, non va su GitHub).
REM  ERRORI    : al primo errore il bat si ferma, scrive ERRORE nel log
REM              e apre il log nel Blocco note. Nessun push dopo un errore.
REM ====================================================================

cd /d "%~dp0"
set "LOG=%~dp0git_LOG.txt"
set "TMPOUT=%TEMP%\git_bat_output_TB12.tmp"

git rev-parse --is-inside-work-tree >nul 2>&1
if errorlevel 1 (
    echo *** ERRORE: %CD% non e' un repository git
    pause
    exit /b 1
)

REM regola locale: il log resta solo sul PC
if not exist ".git\info\" mkdir ".git\info"
findstr /x /c:"git_LOG.txt" ".git\info\exclude" >nul 2>&1
if errorlevel 1 >> ".git\info\exclude" echo git_LOG.txt

REM data nel formato AAAA_MM_GG_Hhh_Mmm_Sss (WMIC non esiste piu')
set "today="
for /f "delims=" %%i in ('powershell -NoProfile -Command "Get-Date -Format yyyy_MM_dd_\HHH_\Mmm_\Sss"') do set "today=%%i"
if not defined today set "today=SENZA_DATA"

call :scrivi ""
call :scrivi "################################################################"
call :scrivi "### INIZIO  %date%  %time:~0,8%"
call :scrivi "### PC: %COMPUTERNAME%   UTENTE: %USERNAME%"
call :scrivi "### REPOSITORY: %CD%"
call :scrivi "################################################################"

call :esegui "1) STATUS" git status -s || goto :errore
call :esegui "2) PULL da GitHub PRIMA del commit (solo fast-forward)" git pull --ff-only || goto :errore
call :esegui "3) ADD di tutte le modifiche" git add -A || goto :errore

git diff --cached --quiet
if errorlevel 1 goto :fai_commit
call :scrivi ""
call :scrivi "=== 4) COMMIT"
call :scrivi "    Nessuna modifica da salvare: commit non necessario."
call :scrivi "    ESITO: OK"
goto :fai_push

:fai_commit
call :esegui "4) COMMIT" git commit -m "%today%_aggiornamento_MSYS" || goto :errore

:fai_push
call :esegui "5) PUSH su GitHub" git push || goto :errore
call :esegui "6) STATO FINALE" git status -sb || goto :errore

call :scrivi ""
call :scrivi "################################################################"
call :scrivi "### ESITO FINALE: TUTTO OK"
call :scrivi "### FINE  %date%  %time:~0,8%"
call :scrivi "################################################################"
echo.
echo Log salvato in: %LOG%
pause
exit /b 0

:errore
call :scrivi ""
call :scrivi "################################################################"
call :scrivi "### ESITO FINALE: *** ERRORE *** operazione interrotta"
call :scrivi "### Vedere sopra il comando con ESITO: ERRORE"
call :scrivi "### FINE  %date%  %time:~0,8%"
call :scrivi "################################################################"
echo.
echo Log salvato in: %LOG%  (si apre ora nel Blocco note)
start "" notepad "%LOG%"
pause
exit /b 1

REM ------------------------------------------------------------
REM  :esegui "TITOLO" comando...  -> esegue, mostra, scrive nel log, esito
REM ------------------------------------------------------------
:esegui
set "TITOLO=%~1"
shift
set "CMD="
:esegui_args
if "%~1"=="" goto :esegui_run
set "CMD=%CMD% %1"
shift
goto :esegui_args
:esegui_run
call :scrivi ""
call :scrivi "=== %TITOLO%   [%time:~0,8%]"
call :scrivi "    COMANDO:%CMD%"
%CMD% > "%TMPOUT%" 2>&1
set "RC=%errorlevel%"
type "%TMPOUT%"
type "%TMPOUT%" >> "%LOG%"
del "%TMPOUT%" >nul 2>&1
if "%RC%"=="0" call :scrivi "    ESITO: OK"
if not "%RC%"=="0" call :scrivi "    ESITO: ERRORE - codice %RC%"
exit /b %RC%

REM ------------------------------------------------------------
REM  :scrivi "testo"  -> scrive a video e nel log
REM ------------------------------------------------------------
:scrivi
if "%~1"=="" goto :scrivi_vuoto
echo(%~1
>> "%LOG%" echo(%~1
exit /b 0
:scrivi_vuoto
echo.
>> "%LOG%" echo.
exit /b 0
