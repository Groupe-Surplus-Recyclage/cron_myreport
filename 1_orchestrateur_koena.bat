@echo off
setlocal

set "BASE=E:\KOENA_script_copy"
set "LOG_FINAL=%BASE%\orchestrateur_koena_global.log"

echo ==== DEBUT GLOBAL %DATE% %TIME% ==== > "%LOG_FINAL%"

:: --- ETAPE 1 : ARCHIVAGE DU FTP ---
:: On execute les commandes WinSCP directement ici pour plus de controle
echo 1/2 Archivage des fichiers Excel sur le FTP... >> "%LOG_FINAL%"
for /f %%i in ('powershell -Command "(Get-Date).AddDays(-1).ToString('yyyy-MM-dd')"') do set "YEST=%%i"

(
echo option batch continue
echo option confirm off
echo open ftp://qhlwxyh-SI_Ops:ieVYZYOeG5KeWTpXzrcZ@ftp.cluster100.hosting.ovh.net/
echo cd /
echo mkdir archive
echo mkdir archive/%YEST%
echo mv *.xlsx archive/%YEST%/
echo mv *.csv archive/%YEST%/
echo exit
) > "%BASE%\arch_cmd.txt"

"C:\Program Files (x86)\WinSCP\WinSCP.com" /script="%BASE%\arch_cmd.txt" >> "%LOG_FINAL%" 2>&1

:: --- ETAPE 2 : TRANSFERT LOCAL VERS FTP ---
echo 2/2 Envoi des nouveaux fichiers... >> "%LOG_FINAL%"
call "%BASE%\transfert_koena_ftp_smtp.bat"
if %errorlevel% neq 0 (
    set "STATUT=ERREUR"
) else (
    set "STATUT=SUCCES"
)

:: --- ENVOI DU MAIL ---
powershell -ExecutionPolicy Bypass -File "%BASE%\send_mail.ps1" ^
 -Subject "KOENA - %STATUT% GLOBAL" ^
 -Body "Resultat de l'operation : %STATUT%. Voir log joint." ^
 -Attachment "%LOG_FINAL%"

if exist "%BASE%\arch_cmd.txt" del "%BASE%\arch_cmd.txt"
echo ==== FIN GLOBALE %DATE% %TIME% ==== >> "%LOG_FINAL%"
endlocal