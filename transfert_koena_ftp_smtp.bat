@echo off
setlocal enabledelayedexpansion

:: === Configuration ===
set "SOURCE=E:\KOENA\KOENA TRANSFERT"
set "BASE=E:\KOENA_script_copy"
set "WINSCP=C:\Program Files (x86)\WinSCP\WinSCP.com"
set "LOG_TRANSFERT=%BASE%\rapport_transfert_KOENA.log"
set "TXT_SCRIPT=%BASE%\winscp_upload_script.txt"

echo === DEMARRAGE TRANSFERT %DATE% %TIME% === > "%LOG_TRANSFERT%"

:: === Creation du script WinSCP ===
(
echo option batch on
echo option confirm off
echo open ftp://qhlwxyh-SI_Ops:ieVYZYOeG5KeWTpXzrcZ@ftp.cluster100.hosting.ovh.net:21/
echo lcd "%SOURCE%"
echo put *
echo exit
) > "%TXT_SCRIPT%"

:: === Execution ===
"%WINSCP%" /script="%TXT_SCRIPT%" /log="%BASE%\winscp_upload.log" >> "%LOG_TRANSFERT%" 2>&1
set TRANSFERT_EXIT=%errorlevel%

if exist "%TXT_SCRIPT%" del "%TXT_SCRIPT%"

if %TRANSFERT_EXIT% equ 0 (
    echo Succes du transfert. Nettoyage local... >> "%LOG_TRANSFERT%"
    del /Q "%SOURCE%\*"
    exit /b 0
) else (
    echo ERREUR : Le transfert a echoue. >> "%LOG_TRANSFERT%"
    exit /b 1
)