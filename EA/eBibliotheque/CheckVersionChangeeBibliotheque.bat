@ECHO OFF
REM ============================================================================
REM BANNIERE   : CheckVersionChangeeBibliotheque.bat
REM PROJET     : eBibliotheque - Servicegiciel Inc
REM AUTEUR     : Sylvose Allogo - sylvose.allogo@yahoo.com
REM DATE       : 2026-12-19_23-00-00
REM VERSION    : 1.0
REM ----------------------------------------------------------------------------
REM FONCTIONNALITES
REM   Test de la regle de changement de version (gate des etapes 16 a 19) :
REM     - Controle statique : eBibliotheque.bat contient :Check_Version_Change,
REM       :Save_Script_Version, le nom du fichier temoin Changement_de_version_
REM       et le message de saut "Pas de changement de version"
REM     - Scenario 1 : premiere execution (fichier version absent) : doit
REM       s'executer (code 0), puis la version 1.0 est memorisee
REM     - Scenario 2 : changement 1.0 -> 1.1 : doit s'executer (code 0) et creer
REM       dans Log_Dir le fichier temoin Changement_de_version_1.0-1.1.txt
REM     - Scenario 3 : version identique 1.1 -> 1.1 : doit etre sautee (code 1)
REM       et journaliser "Pas de changement de version 1.1"
REM   Les valeurs 1.1 sont des donnees de test : elles ne sont pas la version
REM   du programme (1.0).
REM   Travaille dans un dossier isole Test_Run_Dir\eBibliotheque_VERSION_<horodate>
REM   (herite de eBibliotheque.bat ou RunAllTests.bat, sinon cree sous Temp),
REM   supprime a la fin ; le rapport est ecrit dans
REM   Result\eBibliotheque\ResultCheckVersionChangeeBibliotheque.txt.
REM ----------------------------------------------------------------------------
REM OPTIONS EN LIGNE DE COMMANDE
REM   /ROOT:dossier   Racine du projet (defaut : deux niveaux au-dessus)
REM   /QUIET          N'affiche pas la ligne [PASS] a l'ecran
REM   Aide : /?       Affiche l'aide resumee et quitte avec le code 0
REM ----------------------------------------------------------------------------
REM CODES DE SORTIE
REM   0 : les 3 scenarios passent    1 : au moins un echec ou dossier impossible
REM ----------------------------------------------------------------------------
REM JOURNAUX
REM   Verdicts : [PASS] [INFO] ... ou [FAIL] [ERROR] ... ; journal du test :
REM   [INFO] [WARN] [ERROR] [DEBUG] dans Log\test_<Projet>_<horodate>.log
REM ----------------------------------------------------------------------------
REM CONVENTION
REM   COMMANDES EN MAJUSCULES - IDENTIFIANTS EN Pascal_Snake_Case
REM   AUCUN POWERSHELL - EXPANSION RETARDEE OFF (sauf dans :Log)
REM   DATES AU FORMAT YYYY-MM-DD_HH-MI-SS - FINS DE LIGNE : CRLF
REM ============================================================================
SETLOCAL ENABLEEXTENSIONS DISABLEDELAYEDEXPANSION
CHCP 65001 >NUL
SET "Script_Dir=%~dp0"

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
REM :Parse_Arguments
REM   Role        : Analyse les options /ROOT:dossier, /QUIET et /? (depilees par
REM                 SHIFT). /? affiche l'aide et quitte ; toute autre valeur est
REM                 ignoree. En fin d'arguments, lance :Run_Tests.
REM   Parametres  : %1 = argument courant
REM   Lit         : aucune variable
REM   Ecrit       : Suite_Quiet, Argument_Text, Root_Dir
REM   Appelle     : Parse_Arguments
REM   Appele par  : En-tete du script, Parse_Arguments
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO
REM --------------------------------------------------------------------------
:Parse_Arguments
    IF "%~1"=="" GOTO :Run_Tests
    IF /I "%~1"=="/?" GOTO :Show_Help
    IF /I "%~1"=="/QUIET" SET "Suite_Quiet=1"
    SET "Argument_Text=%~1"
    IF /I "%Argument_Text:~0,6%"=="/ROOT:" SET "Root_Dir=%Argument_Text:~6%"
    SHIFT
    GOTO :Parse_Arguments

REM --------------------------------------------------------------------------
REM :Show_Help
REM   Role        : Affiche l'aide resumee (nom, usage, options) et quitte.
REM   Parametres  : aucun
REM   Lit         : aucune variable
REM   Ecrit       : aucune variable
REM   Appelle     : aucun
REM   Appele par  : Parse_Arguments
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Show_Help
    ECHO(CheckVersionChange%Project_Name%.bat v%Script_Version% : test du changement de version
    ECHO(Usage: CheckVersionChange%Project_Name%.bat [/ROOT:folder] [/QUIET] /?
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Run_Tests
REM   Role        : Resout Root_Dir (defaut : deux niveaux au-dessus du script),
REM                 cree Temp, Test_Run_Dir (herite de Test_Suites_Root_Run_Dir
REM                 ou cree sous Temp) et Result\eBibliotheque, definit le fichier
REM                 de rapport puis enchaine sur :Run_Scenarios.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Script_Dir, Root_Dir, Temp_Name, Result_Name, Project_Name,
REM                 Test_Suites_Root_Run_Dir, Test_Run_Dir
REM   Ecrit       : Run_Timestamp, Root_Dir, Temp_Dir, Test_Run_Dir, Result_Dir,
REM                 Result_Project_Dir, Result_Check_Version_Change_Testing_File
REM   Appelle     : Make_Timestamp, Run_Scenarios
REM   Appele par  : Parse_Arguments
REM   Commandes   : MD
REM   Retour      : transfert par GOTO ; EXIT /B 1 si un dossier est impossible
REM --------------------------------------------------------------------------
:Run_Tests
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
    REM Dossier des suites : herite de RunAllTests.bat (Test_Suites_Root_Run_Dir) ou de
    REM eBibliotheque.bat / TestSuiteDetailled (Test_Run_Dir), sinon cree sous Temp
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
    GOTO :Run_Scenarios

REM --------------------------------------------------------------------------
REM :Run_Scenarios
REM   Role        : Prepare l'environnement de test isole (Test_Work, Version_File,
REM                 Log_Dir, Log_File), verifie statiquement la presence des
REM                 elements de gate de version dans eBibliotheque.bat, puis
REM                 enchaine les 3 scenarios : premiere execution, changement
REM                 1.0 -> 1.1, version identique 1.1 -> 1.1. Ecrit le verdict
REM                 dans le fichier de rapport et supprime Test_Work.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Test_Run_Dir, Project_Name, Run_Timestamp, Root_Dir,
REM                 Suite_Quiet, Result_Check_Version_Change_Testing_File
REM   Ecrit       : Quiet_Mode, Log_Name, Test_Work, Version_File, Log_Dir,
REM                 Log_File, Target_Script, Script_Version
REM   Appelle     : Check_Version_Change, Save_Script_Version, Finish_Fail
REM   Appele par  : Run_Tests
REM   Commandes   : MD, FINDSTR, RD
REM   Retour      : EXIT /B 0 (PASS) ou 1 (FAIL)
REM --------------------------------------------------------------------------
:Run_Scenarios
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

    SET "Target_Script=%Root_Dir%\%Project_Name%.bat"
    FINDSTR /B /L /C:":Check_Version_Change" "%Target_Script%" >NUL || (ECHO [FAIL] :Check_Version_Change missing in %Project_Name%.bat & GOTO :Finish_Fail)
    FINDSTR /B /L /C:":Save_Script_Version" "%Target_Script%" >NUL || (ECHO [FAIL] :Save_Script_Version missing in %Project_Name%.bat & GOTO :Finish_Fail)
    FINDSTR /L /C:"Changement_de_version_" "%Target_Script%" >NUL || (ECHO [FAIL] version marker file name missing in %Project_Name%.bat & GOTO :Finish_Fail)
    FINDSTR /L /C:"Pas de changement de version" "%Target_Script%" >NUL || (ECHO [FAIL] skip message missing in %Project_Name%.bat & GOTO :Finish_Fail)

    REM --- 1) Premiere execution : fichier version absent (doit s'executer : ERRORLEVEL 0) ---
    SET "Script_Version=1.0"
    CALL :Check_Version_Change
    IF ERRORLEVEL 1 (ECHO [FAIL] Expected run on first version 1.0 & GOTO :Finish_Fail)
    CALL :Save_Script_Version

    REM --- 2) Changement de version 1.0 -> 1.1 (doit s'executer : ERRORLEVEL 0) ---
    SET "Script_Version=1.1"
    CALL :Check_Version_Change
    IF ERRORLEVEL 1 (ECHO [FAIL] Expected execution on version change 1.0 to 1.1 & GOTO :Finish_Fail)
    IF NOT EXIST "%Log_Dir%\Changement_de_version_1.0-1.1.txt" (
        ECHO [FAIL] Missing marker file Log_Dir\Changement_de_version_1.0-1.1.txt
        GOTO :Finish_Fail
    )
    CALL :Save_Script_Version

    REM --- 3) Version identique 1.1 -> 1.1 (doit etre sautee : ERRORLEVEL 1) ---
    SET "Script_Version=1.1"
    CALL :Check_Version_Change
    IF NOT ERRORLEVEL 1 (ECHO [FAIL] Expected skip when version remains 1.1 & GOTO :Finish_Fail)
    FINDSTR /C:"Pas de changement de version 1.1" "%Log_File%" >NUL || (ECHO [FAIL] Missing skip log message & GOTO :Finish_Fail)

    >"%Result_Check_Version_Change_Testing_File%" ECHO([PASS] [INFO] Version transition 1.0 to 1.1 then 1.1 to 1.1 verified
    IF NOT DEFINED Suite_Quiet ECHO [PASS] Version transition 1.0 to 1.1 then 1.1 to 1.1 verified
    RD /S /Q "%Test_Work%" >NUL 2>&1
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Finish_Fail
REM   Role        : Termine le test en echec : ecrit [FAIL] [ERROR] dans le
REM                 rapport, y recopie le journal du test, l'affiche a l'ecran,
REM                 supprime Test_Work et quitte avec le code 1.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Result_Check_Version_Change_Testing_File, Log_File, Test_Work
REM   Ecrit       : aucune variable (rapport, ecran)
REM   Appelle     : aucun
REM   Appele par  : Run_Scenarios
REM   Commandes   : TYPE, RD
REM   Retour      : EXIT /B 1
REM --------------------------------------------------------------------------
:Finish_Fail
    >"%Result_Check_Version_Change_Testing_File%" ECHO([FAIL] [ERROR] Version change test failed
    TYPE "%Log_File%" 2>NUL >>"%Result_Check_Version_Change_Testing_File%"
    TYPE "%Log_File%" 2>NUL
    RD /S /Q "%Test_Work%" >NUL 2>&1
    EXIT /B 1

REM ============================================================================
REM SOUS-ROUTINES : gestion du changement de version (meme contrat que dans
REM eBibliotheque.bat)
REM ============================================================================

REM --------------------------------------------------------------------------
REM :Check_Version_Change
REM   Role        : Compare Script_Version a la version memorisee dans Version_File.
REM                 - Variable Script_Version ou Version_File non definie : erreur
REM                   journalisee, EXIT /B 1
REM                 - Fichier absent : premiere execution, EXIT /B 0
REM                 - Fichier vide : traite comme premiere execution, EXIT /B 0
REM                 - Versions egales : saut journalise, EXIT /B 1
REM                 - Versions differentes : journalise le changement, cree le
REM                   fichier temoin dans Log_Dir, puis EXIT /B 0
REM   Parametres  : aucun (contexte : Script_Version, Version_File, Log_Dir)
REM   Lit         : Script_Version, Version_File, Log_Dir
REM   Ecrit       : Last_Ver (local) ; fichier Changement_de_version_<old>-<new>.txt
REM   Appelle     : Log, Compare_Versions
REM   Appele par  : Run_Scenarios
REM   Commandes   : FOR /F
REM   Retour      : ENDLOCAL & EXIT /B 0 (executer) ou 1 (sauter)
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
        GOTO :Compare_Versions
    )
    CALL :Log "WARN" "Fichier version vide : traite comme premiere execution"
    ENDLOCAL & EXIT /B 0

REM --------------------------------------------------------------------------
REM :Compare_Versions
REM   Role        : Suite de :Check_Version_Change (atteinte par GOTO depuis la
REM                 boucle FOR /F) : si Last_Ver egale Script_Version, journalise
REM                 "Pas de changement de version" et saute (EXIT /B 1) ; sinon
REM                 journalise le changement, cree Log_Dir si besoin, ecrit le
REM                 fichier temoin Changement_de_version_<old>-<new>.txt (date,
REM                 ancienne et nouvelle version) et autorise l'execution.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Last_Ver, Script_Version, Log_File, Log_Dir
REM   Ecrit       : Log_Dir, Change_Marker, Marker_Date
REM   Appelle     : Log, Make_Timestamp
REM   Appele par  : Check_Version_Change
REM   Commandes   : MD
REM   Retour      : ENDLOCAL & EXIT /B 1 (saut) ou 0 (execution)
REM --------------------------------------------------------------------------
:Compare_Versions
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
REM   Role        : Ecrit Script_Version dans Version_File (cree le dossier parent
REM                 si besoin) pour que le prochain controle detecte un eventuel
REM                 changement. Journalise le succes (DEBUG) ou l'echec (ERROR).
REM   Parametres  : aucun (contexte : Script_Version, Version_File)
REM   Lit         : Script_Version, Version_File
REM   Ecrit       : Version_File, Ver_Dir (local)
REM   Appelle     : Log
REM   Appele par  : Run_Scenarios
REM   Commandes   : MD
REM   Retour      : ENDLOCAL & EXIT /B 0 (succes) ou 1 (echec)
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
REM   Role        : Ecrit une ligne de journal "[NIVEAU] message" dans Log_File
REM                 (cree le dossier si besoin) et, sauf si Quiet_Mode vaut 1, a
REM                 l'ecran. Utilise l'expansion retardee pour qu'un caractere
REM                 > < | & present dans le message ne soit pas interprete.
REM   Parametres  : %1 = niveau (INFO, WARN, ERROR, DEBUG ; defaut INFO)
REM                 %2 = message
REM   Lit         : Log_File, Quiet_Mode
REM   Ecrit       : Log_File (ajout)
REM   Appelle     : aucun
REM   Appele par  : Check_Version_Change, Compare_Versions, Save_Script_Version
REM   Commandes   : MD
REM   Retour      : ENDLOCAL & EXIT /B 0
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
REM :Make_Timestamp
REM   Role        : Retourne dans la variable parametre 1 la date AAAA-MM-JJ_HH-MI-SS
REM                 (date via :Get_Current_Date, heure via %TIME% avec espaces
REM                 remplaces par 0).
REM   Parametres  : 1 = nom de la variable de sortie
REM   Lit         : Run_Timestamp
REM   Ecrit       : Run_Timestamp, Stamp_Time, variable parametre 1
REM   Appelle     : Get_Current_Date
REM   Appele par  : Run_Tests, Compare_Versions
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Make_Timestamp
    CALL :Get_Current_Date Run_Timestamp
    SET "Stamp_Time=%TIME: =0%"
    SET "%~1=%Run_Timestamp:~0,4%-%Run_Timestamp:~4,2%-%Run_Timestamp:~6,2%_%Stamp_Time:~0,2%-%Stamp_Time:~3,2%-%Stamp_Time:~6,2%"
    EXIT /B 0

REM Returns yyyyMMdd whatever the regional date format
REM --------------------------------------------------------------------------
REM :Get_Current_Date
REM   Role        : Retourne dans parametre 1 la date AAAAMMJJ, quel que soit le
REM                 format regional (jour/mois/annee, mois/jour/annee ou
REM                 annee-mois-jour, avec repli sur sShortDate du registre).
REM   Parametres  : 1 = nom de la variable de sortie
REM   Lit         : DATE
REM   Ecrit       : Date_Text, Part_1, Part_2, Part_3, Year_Value, Month_Value,
REM                 Day_Value, Date_Format_Text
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
REM   Role        : Complete le mois et le jour sur deux chiffres, ferme le
REM                 SETLOCAL de :Get_Current_Date et retourne AAAAMMJJ dans la
REM                 variable parametre 1.
REM   Parametres  : 1 = nom de la variable de sortie
REM   Lit         : Year_Value, Month_Value, Day_Value
REM   Ecrit       : Month_Value, Day_Value, variable parametre 1
REM   Appelle     : aucun
REM   Appele par  : Get_Current_Date
REM   Commandes   : internes uniquement
REM   Retour      : ENDLOCAL & EXIT /B 0
REM --------------------------------------------------------------------------
:Date_Format
    SET "Month_Value=0!Month_Value!"
    SET "Day_Value=0!Day_Value!"
    ENDLOCAL & SET "%~1=%Year_Value:~-4%%Month_Value:~-2%%Day_Value:~-2%"
    EXIT /B 0
