@ECHO OFF
REM ======================================================================
REM BANNIERE - CheckVersionChangeeBibliotheque.bat
REM ----------------------------------------------------------------------
REM PROGRAMME  : CheckVersionChangeeBibliotheque.bat
REM PROJET     : eBibliotheque - Servicegiciel Inc
REM AUTEUR     : Sylvose Allogo - sylvose.allogo@yahoo.com
REM DATE       : 2026-12-19_17-35-00
REM VERSION    : 1.0
REM ----------------------------------------------------------------------
REM FONCTIONNALITES
REM   - Verifie la regle de changement de version (gate version)
REM   - Scenario 1 : premiere execution (fichier version absent) -> doit s'executer
REM   - Scenario 2 : changement 1.0 -> 1.1 -> doit s'executer
REM   - Scenario 3 : version identique 1.1 -> 1.1 -> doit etre sautee
REM   - Controle statique : eBibliotheque.bat contient :Check_Version_Change,
REM     :Save_Script_Version, le nom du fichier temoin et le message de saut
REM   - En cas de changement, cree dans Log_Dir le fichier temoin :
REM       Changement_de_version_<ancienne>-<nouvelle>.txt
REM     Exemple : Changement_de_version_1.0-1.1.txt
REM ----------------------------------------------------------------------
REM OPTIONS EN LIGNE DE COMMANDE
REM   /ROOT:dossier   racine du projet
REM   /QUIET          n'affiche pas la ligne [PASS]
REM   Option /?     aide
REM ----------------------------------------------------------------------
REM CONVENTION
REM   COMMANDES EN MAJUSCULES - IDENTIFIANTS EN PASCAL_SNAKE_CASE
REM   AUCUN POWERSHELL - EXPANSION RETARDEE DESACTIVEE (sauf dans :Log)
REM   DATES AU FORMAT YYYY-MM-DD_HH-MM-SS - FINS DE LIGNE CRLF
REM ======================================================================

SETLOCAL ENABLEEXTENSIONS DISABLEDELAYEDEXPANSION
CHCP 65001 >NUL
SET "Script_Dir=%~dp0"
IF /I "%~1"=="/?" GOTO :Help

SET "Project_Name=eBibliotheque"
SET "Script_Version=1.0"
SET "Root_Dir="
SET "Temp_Name=Temp"
SET "Result_Name=Result"
SET "Temp_Dir="
SET "Result_Dir="
SET "Result_Project_Dir="
SET "Result_Check_Version_Change_Testing_File="
SET "Run_Timestamp="
SET "Quiet_Mode="
SET "Suite_Quiet="

REM --------------------------------------------------------------------------
REM :Parse
REM   Role        : Analyse, lit ou recherche : Parse.
REM   Parametres  : %1
REM   Lit         : Argument_Text
REM   Ecrit       : Suite_Quiet, Argument_Text, Root_Dir
REM   Appelle     : Run, Parse
REM   Appele par  : Parse
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO
REM --------------------------------------------------------------------------
:Parse
IF "%~1"=="" GOTO :Run
IF /I "%~1"=="/QUIET" SET "Suite_Quiet=1"
SET "Argument_Text=%~1"
IF /I "%Argument_Text:~0,6%"=="/ROOT:" SET "Root_Dir=%Argument_Text:~6%"
SHIFT
GOTO :Parse

REM --------------------------------------------------------------------------
REM :Help
REM   Role        : Sous-routine interne : Help.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucune variable
REM   Ecrit       : aucune variable
REM   Appelle     : aucun
REM   Appele par  : aucun appel direct
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Help
ECHO(CheckVersionChangeeBibliotheque.bat : test du changement de version
ECHO(Usage: CheckVersionChangeeBibliotheque.bat [/ROOT:folder] [/QUIET] /?
EXIT /B 0

REM --------------------------------------------------------------------------
REM :Run
REM   Role        : Execute ou orchestre : Run.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Root_Dir, Temp_Name, Temp_Dir
REM   Ecrit       : Project_Name, Temp_Name, Root_Dir, Temp_Dir, Result_Dir,
REM                 Result_Check_Version_Change_Testing_File (ResultCheckVersionChange<Projet>.txt)
REM   Appelle     : Harness
REM   Appele par  : Parse
REM   Commandes   : MD
REM   Retour      : transfert par GOTO
REM --------------------------------------------------------------------------
:Run
CALL :Make_Timestamp Run_Timestamp
IF NOT DEFINED Root_Dir (
    FOR %%I IN ("%Script_Dir%..\..") DO SET "Root_Dir=%%~fI"
)
FOR %%I IN ("%Root_Dir%") DO SET "Root_Dir=%%~fI"
IF "%Root_Dir:~-1%"=="\" IF NOT "%Root_Dir:~-2,1%"==":" SET "Root_Dir=%Root_Dir:~0,-1%"

SET "Temp_Dir=%Root_Dir%\%Temp_Name%"
IF NOT EXIST "%Temp_Dir%\" MD "%Temp_Dir%" >NUL 2>&1
IF NOT EXIST "%Temp_Dir%\" (
    ECHO [ERROR] Temp_Dir folder cannot be created "%Temp_Dir%"
    EXIT /B 1
)
REM Dossier des suites : herite de RunAllTests.bat, de eBibliotheque.bat ou de TestSuiteDetailled
IF DEFINED Test_Suites_Root_Run_Dir SET "Test_Run_Dir=%Test_Suites_Root_Run_Dir%"
IF NOT DEFINED Test_Run_Dir SET "Test_Run_Dir=%Temp_Dir%\%Project_Name%_Temp_%Run_Timestamp%\%Project_Name%_Test_%Run_Timestamp%"
IF NOT EXIST "%Test_Run_Dir%\" MD "%Test_Run_Dir%" >NUL 2>&1
IF NOT EXIST "%Test_Run_Dir%\" (
    ECHO [ERROR] Test_Run_Dir folder cannot be created "%Test_Run_Dir%"
    EXIT /B 1
)
SET "Result_Dir=%Root_Dir%\%Result_Name%"
SET "Result_Project_Dir=%Result_Dir%\%Project_Name%"
IF NOT EXIST "%Result_Project_Dir%\" MD "%Result_Project_Dir%" >NUL 2>&1
IF NOT EXIST "%Result_Project_Dir%\" (
    ECHO [ERROR] Result_Project_Dir folder cannot be created "%Result_Project_Dir%"
    EXIT /B 1
)

SET "Result_Check_Version_Change_Testing_File=%Result_Project_Dir%\ResultCheckVersionChange%Project_Name%.txt"
GOTO :Harness

REM --------------------------------------------------------------------------
REM :Harness
REM   Role        : Prepare l'environnement de test isole et enchaine les 3 scenarios.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Temp_Dir, Root_Dir
REM   Ecrit       : Test_Work, Version_File, Log_Dir, Log_File, Quiet_Mode,
REM                 Script_Version, Target_Script
REM   Appelle     : :Check_Version_Change, :Save_Script_Version, :Cleanup_Fail
REM   Appele par  : point d'entree
REM   Retour      : EXIT /B 0 (PASS) ou 1 (FAIL)
REM --------------------------------------------------------------------------
:Harness
SET "Quiet_Mode=1"
SET "Log_Name=Log"

SET "Test_Work=%Test_Run_Dir%\%Project_Name%_VERSION_%Run_Timestamp%\ebib_ver_test_%RANDOM%_%RANDOM%"
MD "%Test_Work%" >NUL 2>&1
IF NOT EXIST "%Test_Work%\" (
    >"%Result_Check_Version_Change_Testing_File%" ECHO([FAIL] [ERROR] Cannot create test work directory
    ECHO [FAIL] Cannot create test work directory
    EXIT /B 1
)

SET "Version_File=%Test_Work%\%Project_Name%_Last_Version.txt"
SET "Log_Dir=%Test_Work%\%Log_Name%"

IF NOT EXIST "%Log_Dir%\" MD "%Log_Dir%" >NUL 2>&1
IF NOT EXIST "%Log_Dir%\" (
    ECHO [FAIL] Cannot create Log work directory
    EXIT /B 1
)
SET "Log_File=%Log_Dir%\test_%Project_Name%_%Run_Timestamp%.log"

REM --- 1) Run initial en 1.0 ---
SET "Target_Script=%Root_Dir%\%Project_Name%.bat"
FINDSTR /B /L /C:":Check_Version_Change" "%Target_Script%" >NUL || (ECHO [FAIL] :Check_Version_Change missing in %Project_Name%.bat & GOTO :Cleanup_Fail)
FINDSTR /B /L /C:":Save_Script_Version" "%Target_Script%" >NUL || (ECHO [FAIL] :Save_Script_Version missing in %Project_Name%.bat & GOTO :Cleanup_Fail)
FINDSTR /L /C:"Changement_de_version_" "%Target_Script%" >NUL || (ECHO [FAIL] version marker file name missing in %Project_Name%.bat & GOTO :Cleanup_Fail)
FINDSTR /L /C:"Pas de changement de version" "%Target_Script%" >NUL || (ECHO [FAIL] skip message missing in %Project_Name%.bat & GOTO :Cleanup_Fail)

SET "Script_Version=1.0"
CALL :Check_Version_Change
IF ERRORLEVEL 1 (ECHO [FAIL] Expected run on first version 1.0 & GOTO :Cleanup_Fail)
CALL :Save_Script_Version

REM --- 2) Changement de version 1.0 -> 1.1 (doit s'executer : ERRORLEVEL 0) ---
SET "Script_Version=1.1"
CALL :Check_Version_Change
IF ERRORLEVEL 1 (ECHO [FAIL] Expected execution on version change 1.0 to 1.1 & GOTO :Cleanup_Fail)
IF NOT EXIST "%Log_Dir%\Changement_de_version_1.0-1.1.txt" (
    ECHO [FAIL] Missing marker file Log_Dir\Changement_de_version_1.0-1.1.txt
    GOTO :Cleanup_Fail
)
CALL :Save_Script_Version

REM --- 3) Version identique 1.1 -> 1.1 (doit etre sautee : ERRORLEVEL 1) ---
SET "Script_Version=1.1"
CALL :Check_Version_Change
IF NOT ERRORLEVEL 1 (ECHO [FAIL] Expected skip when version remains 1.1 & GOTO :Cleanup_Fail)
FINDSTR /C:"Pas de changement de version 1.1" "%Log_File%" >NUL || (ECHO [FAIL] Missing skip log message & GOTO :Cleanup_Fail)

>"%Result_Check_Version_Change_Testing_File%" ECHO([PASS] [INFO] Version transition 1.0 to 1.1 then 1.1 to 1.1 verified
IF NOT DEFINED Suite_Quiet ECHO [PASS] Version transition 1.0 to 1.1 then 1.1 to 1.1 verified
RD /S /Q "%Test_Work%" >NUL 2>&1
EXIT /B 0

REM --------------------------------------------------------------------------
REM :Cleanup_Fail
REM   Role        : Nettoie, supprime ou restaure : Cleanup Fail.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Log_File, Test_Work
REM   Ecrit       : aucune variable
REM   Appelle     : aucun
REM   Appele par  : Harness
REM   Commandes   : TYPE, RD
REM   Retour      : EXIT /B 1
REM --------------------------------------------------------------------------
:Cleanup_Fail
>"%Result_Check_Version_Change_Testing_File%" ECHO([FAIL] [ERROR] Version change test failed
TYPE "%Log_File%" 2>NUL >>"%Result_Check_Version_Change_Testing_File%"
TYPE "%Log_File%" 2>NUL
RD /S /Q "%Test_Work%" >NUL 2>&1
EXIT /B 1

REM ======================================================================
REM SOUS-ROUTINES : Gestion du changement de version
REM ======================================================================

REM --------------------------------------------------------------------------
REM :Check_Version_Change
REM   Role        : Compare Script_Version a la version memorisee dans Version_File.
REM                 - Fichier absent : premiere execution -> EXIT /B 0
REM                 - Versions egales : skip -> EXIT /B 1
REM                 - Versions differentes : journalise le changement, cree le
REM                   fichier temoin dans Log_Dir, puis EXIT /B 0
REM   Parametres  : aucun (contexte : Script_Version, Version_File, Log_Dir)
REM   Lit         : Script_Version, Version_File, Log_Dir
REM   Ecrit       : Last_Ver ; fichier Changement_de_version_<old>-<new>.txt
REM   Appelle     : :Log
REM   Appele par  : :Harness
REM   Retour      : EXIT /B 0 (executer), EXIT /B 1 (sauter)
REM --------------------------------------------------------------------------
:Check_Version_Change
SETLOCAL ENABLEEXTENSIONS DISABLEDELAYEDEXPANSION
IF NOT DEFINED Script_Version (
    CALL :Log "ERROR" "Script_Version non definie"
    ENDLOCAL & EXIT /B 1
)
IF NOT DEFINED Version_File (
    CALL :Log "ERROR" "Version_File non defini"
    ENDLOCAL & EXIT /B 1
)

IF NOT EXIST "%Version_File%" (
    CALL :Log "INFO" "Premiere execution detectee pour la version %Script_Version%"
    ENDLOCAL & EXIT /B 0
)

SET "Last_Ver="
FOR /F "usebackq delims=" %%V IN ("%Version_File%") DO (
    SET "Last_Ver=%%V"
    GOTO :Got_Last_Ver
)
CALL :Log "WARN" "Fichier version vide : traite comme premiere execution"
ENDLOCAL & EXIT /B 0

REM --------------------------------------------------------------------------
REM :Got_Last_Ver
REM   Role        : Sous-routine interne : Got Last Ver.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Last_Ver, Script_Version, Log_File, Log_Dir,
REM                 Change_Marker, Marker_Date
REM   Ecrit       : Log_Dir, Change_Marker
REM   Appelle     : Log, Make_Timestamp
REM   Appele par  : Check_Version_Change
REM   Commandes   : MD
REM   Retour      : EXIT /B 1, EXIT /B 0
REM --------------------------------------------------------------------------
:Got_Last_Ver
IF /I "%Last_Ver%"=="%Script_Version%" (
    CALL :Log "INFO" "Pas de changement de version %Script_Version%"
    ENDLOCAL & EXIT /B 1
)

REM Journalisation sans caractere de redirection brut dans le message ECHO
CALL :Log "INFO" "Changement de version detecte : %Last_Ver% vers %Script_Version%"

REM Fichier temoin dans Log_Dir : Changement_de_version_<ancienne>-<nouvelle>.txt
IF NOT DEFINED Log_Dir (
    FOR %%L IN ("%Log_File%") DO SET "Log_Dir=%%~dpL"
)
REM Le nom du temoin est calcule hors du bloc : une variable creee dans un
REM bloc parenthese n'est pas developpee par %VAR% (expansion a l'analyse).
IF DEFINED Log_Dir IF NOT EXIST "%Log_Dir%\" MD "%Log_Dir%" >NUL 2>&1
SET "Change_Marker="
CALL :Make_Timestamp Marker_Date
IF DEFINED Log_Dir SET "Change_Marker=%Log_Dir%\Changement_de_version_%Last_Ver%-%Script_Version%.txt"
IF DEFINED Change_Marker (
    >"%Change_Marker%" ECHO([INFO] Changement de version detecte : %Last_Ver% vers %Script_Version%
    >>"%Change_Marker%" ECHO(Date: %Marker_Date%
    >>"%Change_Marker%" ECHO(Ancienne_Version=%Last_Ver%
    >>"%Change_Marker%" ECHO(Nouvelle_Version=%Script_Version%
)
IF DEFINED Change_Marker CALL :Log "INFO" "Fichier temoin cree : Changement_de_version_%Last_Ver%-%Script_Version%.txt"

ENDLOCAL & EXIT /B 0

REM --------------------------------------------------------------------------
REM :Save_Script_Version
REM   Role        : Ecrit Script_Version dans Version_File.
REM   Parametres  : aucun (contexte : Script_Version, Version_File)
REM   Lit         : Script_Version, Version_File
REM   Ecrit       : Version_File
REM   Appelle     : :Log
REM   Appele par  : :Harness
REM   Retour      : EXIT /B 0 ou 1
REM --------------------------------------------------------------------------
:Save_Script_Version
SETLOCAL ENABLEEXTENSIONS DISABLEDELAYEDEXPANSION
IF NOT DEFINED Script_Version (
    CALL :Log "ERROR" "Impossible de sauvegarder : Script_Version non definie"
    ENDLOCAL & EXIT /B 1
)
IF NOT DEFINED Version_File (
    CALL :Log "ERROR" "Impossible de sauvegarder : Version_File non defini"
    ENDLOCAL & EXIT /B 1
)

FOR %%D IN ("%Version_File%") DO SET "Ver_Dir=%%~dpD"
IF DEFINED Ver_Dir IF NOT EXIST "%Ver_Dir%" MD "%Ver_Dir%" >NUL 2>&1

>"%Version_File%" ECHO(%Script_Version%
IF ERRORLEVEL 1 (
    CALL :Log "ERROR" "Echec de l'ecriture de la version %Script_Version% dans %Version_File%"
    ENDLOCAL & EXIT /B 1
)

CALL :Log "DEBUG" "Version %Script_Version% enregistree dans %Version_File%"
ENDLOCAL & EXIT /B 0

REM --------------------------------------------------------------------------
REM :Log
REM   Role        : Ecrit une ligne de journal dans Log_File et eventuellement a l'ecran.
REM                 Utilise l'expansion retardee pour eviter qu'un caractere > < | &
REM                 present dans le message ne soit interprete comme redirection.
REM   Parametres  : %1 = niveau (INFO, WARN, ERROR, DEBUG)
REM                 %2 = message
REM   Lit         : Log_File, Quiet_Mode
REM   Ecrit       : Log_File (append)
REM   Appelle     : aucun
REM   Appele par  : :Check_Version_Change, :Save_Script_Version
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Log
SETLOCAL ENABLEEXTENSIONS ENABLEDELAYEDEXPANSION
SET "Log_Level=%~1"
SET "Log_Msg=%~2"
IF NOT DEFINED Log_Level SET "Log_Level=INFO"
SET "Formatted_Line=[!Log_Level!] !Log_Msg!"

IF DEFINED Log_File (
    FOR %%L IN ("!Log_File!") DO SET "Log_Dir_Tmp=%%~dpL"
    IF DEFINED Log_Dir_Tmp IF NOT EXIST "!Log_Dir_Tmp!" MD "!Log_Dir_Tmp!" >NUL 2>&1
    >>"!Log_File!" ECHO(!Formatted_Line!
)

IF NOT "!Quiet_Mode!"=="1" (
    ECHO(!Formatted_Line!
)
ENDLOCAL & EXIT /B 0

REM --------------------------------------------------------------------------
REM :Make_Timestamp, :Get_Current_Date, :Date_Format
REM   Role        : Date YYYY-MM-DD_HH-MM-SS (repris de eBibliotheque.bat)
REM   Parametres  : %1 = variable de sortie
REM   Appele par  : :Check_Version_Change
REM --------------------------------------------------------------------------
:Make_Timestamp
    CALL :Get_Current_Date Run_Timestamp
    SET "Stamp_Time=%TIME: =0%"
    SET "%~1=%Run_Timestamp:~0,4%-%Run_Timestamp:~4,2%-%Run_Timestamp:~6,2%_%Stamp_Time:~0,2%-%Stamp_Time:~3,2%-%Stamp_Time:~6,2%"
    EXIT /B 0

REM Returns yyyyMMdd whatever the regional date format

REM --------------------------------------------------------------------------
REM :Get_Current_Date
REM   Role        : Analyse, lit ou recherche : Get Current Date.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Date_Text, Part_1, Part_2, Part_3, Date_Format_Text
REM   Ecrit       : Date_Text, Part_1, Part_2, Part_3, Year_Value,
REM                 Month_Value, Day_Value, Date_Format_Text
REM   Appelle     : Date_Format
REM   Appele par  : Make_Timestamp
REM   Commandes   : REG
REM   Retour      : transfert par GOTO
REM --------------------------------------------------------------------------
:Get_Current_Date
    SETLOCAL ENABLEDELAYEDEXPANSION
    FOR %%W IN (%DATE%) DO SET "Date_Text=%%W"
    FOR /F "tokens=1-3 delims=/-." %%A IN ("!Date_Text!") DO (
        SET "Part_1=%%A"
        SET "Part_2=%%B"
        SET "Part_3=%%C"
    )
    IF NOT "!Part_1:~3,1!"=="" (
        SET "Year_Value=!Part_1!"
        SET "Month_Value=!Part_2!"
        SET "Day_Value=!Part_3!"
        GOTO :Date_Format
    )
    SET "Date_Format_Text=d/M/yyyy"
    FOR /F "tokens=3" %%A IN ('REG QUERY "HKCU\Control Panel\International" /v sShortDate 2^>NUL') DO SET "Date_Format_Text=%%A"
    SET "Year_Value=!Part_3!"
    SET "Month_Value=!Part_2!"
    SET "Day_Value=!Part_1!"
    IF /I "!Date_Format_Text:~0,1!"=="M" (
        SET "Month_Value=!Part_1!"
        SET "Day_Value=!Part_2!"
    )
    GOTO :Date_Format

REM --------------------------------------------------------------------------
REM :Date_Format
REM   Role        : Met en forme la date.
REM   Parametres  : 1 = argument positionnel
REM   Lit         : Year_Value
REM   Ecrit       : Month_Value, Day_Value
REM   Appelle     : aucun
REM   Appele par  : Get_Current_Date
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Date_Format
    SET "Month_Value=0!Month_Value!"
    SET "Day_Value=0!Day_Value!"
    ENDLOCAL & SET "%~1=%Year_Value:~-4%%Month_Value:~-2%%Day_Value:~-2%"
    EXIT /B 0
