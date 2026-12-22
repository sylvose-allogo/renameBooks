@ECHO OFF
REM ============================================================================
REM BANNIERE   : UnitTestingeBibliotheque.bat
REM PROJET     : eBibliotheque - Servicegiciel Inc
REM AUTEUR     : Sylvose Allogo - sylvose.allogo@yahoo.com
REM DATE       : 2026-12-19_23-00-00
REM VERSION    : 1.0
REM ----------------------------------------------------------------------------
REM FONCTIONNALITES
REM   Tests unitaires CLI de eBibliotheque.bat :
REM     - Existence du script principal
REM     - Aide (/?) avec code 0 et presence de USAGE
REM     - Rejet d'une option inconnue avec diagnostic clair
REM     - Existence des scripts VBScript EA (Create_Repo / Create_Doc)
REM   Cree (ou reutilise) le dossier eBibliotheque_UNIT_<horodate> sous Test_Run_Dir
REM   (herite de eBibliotheque.bat ou RunAllTests.bat, sinon cree sous Temp) ;
REM   le rapport est ecrit dans Result\eBibliotheque.
REM ----------------------------------------------------------------------------
REM OPTIONS EN LIGNE DE COMMANDE
REM   /ROOT:dossier   Racine du projet (defaut : deux niveaux au-dessus)
REM   /QUIET          Supprime l'affichage console
REM   Aide : /?       Affiche l'aide resumee
REM ----------------------------------------------------------------------------
REM CODES DE SORTIE
REM   0 : tous les tests passent    1 : au moins un echec
REM ----------------------------------------------------------------------------
REM JOURNAUX
REM   Verdicts : [PASS] [INFO] ... ou [FAIL] [ERROR] ...
REM ----------------------------------------------------------------------------
REM CONVENTION
REM   COMMANDES EN MAJUSCULES - IDENTIFIANTS EN Pascal_Snake_Case
REM   AUCUN POWERSHELL - EXPANSION RETARDEE OFF - FINS DE LIGNE : CRLF
REM ============================================================================
SETLOCAL ENABLEEXTENSIONS DISABLEDELAYEDEXPANSION
CHCP 65001 >NUL
SET "Script_Dir=%~dp0"

SET "Project_Name=eBibliotheque"
SET "Target_Script="
SET "Script_Version=1.0"
SET "Root_Dir="
SET "EA_Dir="
SET "Temp_Dir="
SET "Result_Dir="
SET "EA_Name=EA"
SET "Temp_Name=Temp"
SET "Result_Name=Result"
SET "_Temp_=_Temp_"
SET "_Test_=_Test_"
SET "Result_Unit_Testing_File="
SET "Default_Prefix="
SET "Temp_Prefix="
SET "Test_Prefix="
SET "Run_Timestamp="
SET "Quiet_Mode="

REM --------------------------------------------------------------------------
REM :Parse_Arguments
REM   Role        : Analyse les options /ROOT, /QUIET et /?.
REM   Parametres  : %1 = argument courant (depile via SHIFT)
REM   Lit         : aucune variable
REM   Ecrit       : Quiet_Mode, Argument_Text, Root_Dir
REM   Appelle     : Show_Help, Parse_Arguments, Run_Tests
REM   Appele par  : En-tete du script, Parse_Arguments
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO
REM --------------------------------------------------------------------------
:Parse_Arguments
    IF "%~1"=="" GOTO :Run_Tests
    IF /I "%~1"=="/?" GOTO :Show_Help
    IF /I "%~1"=="/QUIET" SET "Quiet_Mode=1"
    SET "Argument_Text=%~1"
    IF /I "%Argument_Text:~0,6%"=="/ROOT:" SET "Root_Dir=%Argument_Text:~6%"
    SHIFT
    GOTO :Parse_Arguments

REM --------------------------------------------------------------------------
REM :Show_Help
REM   Role        : Affiche l'aide resumee de UnitTestingeBibliotheque.bat.
REM   Parametres  : aucun
REM   Lit         : Script_Version
REM   Ecrit       : aucune variable
REM   Appelle     : aucun
REM   Appele par  : Parse_Arguments
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Show_Help
    ECHO(UnitTesting%Project_Name%.bat v%Script_Version% : tests unitaires CLI
    ECHO(Usage: UnitTesting%Project_Name%.bat [/ROOT:folder] [/QUIET] /?
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Run_Tests
REM   Role        : Execute les assertions unitaires sur eBibliotheque.bat et
REM                 ecrit ResultUnitTestingeBibliotheque.txt.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Root_Dir, COMSPEC, TEMP
REM   Ecrit       : Root_Dir, Target_Script, Pass_Count, Fail_Count,
REM                 Result_Dir, Result_Unit_Testing_File
REM   Appelle     : Check_File, Record_Pass, Record_Fail, Finish_Tests,
REM                 Create_Suite_Run_Dir, Make_Timestamp
REM   Appele par  : Parse_Arguments
REM   Commandes   : MD, CMD (COMSPEC), FINDSTR, DEL
REM   Retour      : transfert par GOTO
REM --------------------------------------------------------------------------
:Run_Tests
    CALL :Make_Timestamp Run_Timestamp
    SET "Default_Prefix=%Project_Name%"
    SET "Temp_Prefix=%Default_Prefix%%_Temp_%"
    SET "Test_Prefix=%Default_Prefix%%_Test_%"
    SET "Pass_Count=0"
    SET "Fail_Count=0"

    IF NOT DEFINED Root_Dir (
        FOR %%I IN ("%Script_Dir%..\..") DO SET "Root_Dir=%%~fI"
    )
    FOR %%I IN ("%Root_Dir%") DO SET "Root_Dir=%%~fI"
    IF "%Root_Dir:~-1%"=="\" IF NOT "%Root_Dir:~-2,1%"==":" SET "Root_Dir=%Root_Dir:~0,-1%"
    SET "Target_Script=%Root_Dir%\%Project_Name%.bat"

    SET "Temp_Dir=%Root_Dir%\%Temp_Name%"
    IF NOT EXIST "%Temp_Dir%\" MD "%Temp_Dir%" >NUL 2>&1
    IF NOT EXIST "%Temp_Dir%\" (
        ECHO [ERROR] Temp_Dir folder cannot be created "%Temp_Dir%"
        EXIT /B 1
    )
    REM Dossier des suites : herite de RunAllTests.bat (Test_Suites_Root_Run_Dir) ou de
    REM eBibliotheque.bat / TestSuiteDetailled (Test_Run_Dir), sinon cree sous Temp
    IF DEFINED Test_Suites_Root_Run_Dir SET "Test_Run_Dir=%Test_Suites_Root_Run_Dir%"
    IF NOT DEFINED Test_Run_Dir SET "Test_Run_Dir=%Temp_Dir%\%Temp_Prefix%%Run_Timestamp%\%Test_Prefix%%Run_Timestamp%"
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
    SET "EA_Dir=%Root_Dir%\%EA_Name%"
    SET "EA_Project_Dir=%EA_Dir%\%Project_Name%"
    IF NOT EXIST "%EA_Project_Dir%\" (
        ECHO [ERROR] EA_Project_Dir folder does not exist "%EA_Project_Dir%"
        EXIT /B 1
    )

    SET "Result_Unit_Testing_File=%Result_Project_Dir%\ResultUnitTesting%Project_Name%.txt"
    >"%Result_Unit_Testing_File%" ECHO(Tests for %Project_Name%

    CALL :Create_Suite_Run_Dir UNIT
    CALL :Check_File "%Target_Script%" "main script exists"

    "%COMSPEC%" /D /C ""%Target_Script%" /?" >"%Unit_Testing_Run_Dir%\Help_Output.txt" 2>&1
    IF %ERRORLEVEL%==0 (CALL :Record_Pass "help exits with 0") ELSE (CALL :Record_Fail "help exits with 0")
    FINDSTR /I /C:"USAGE" "%Unit_Testing_Run_Dir%\Help_Output.txt" >NUL
    IF %ERRORLEVEL%==0 (CALL :Record_Pass "help contains USAGE") ELSE (CALL :Record_Fail "help contains USAGE")

    "%COMSPEC%" /D /C ""%Target_Script%" /OPTION_INCONNUE" >"%Unit_Testing_Run_Dir%\Unknown_Option_Output.txt" 2>&1
    IF NOT %ERRORLEVEL%==0 (CALL :Record_Pass "unknown option rejected") ELSE (CALL :Record_Fail "unknown option rejected")
    FINDSTR /I /C:"Unknown argument" "%Unit_Testing_Run_Dir%\Unknown_Option_Output.txt" >NUL
    IF %ERRORLEVEL%==0 (CALL :Record_Pass "unknown option diagnostic is clear") ELSE (CALL :Record_Fail "unknown option diagnostic is clear")

    CALL :Check_File "%EA_Project_Dir%\Create_Repo_%Project_Name%.vbs" "EA repository script exists"
    CALL :Check_File "%EA_Project_Dir%\Create_Doc_%Project_Name%.vbs" "EA document script exists"
    GOTO :Finish_Tests

REM --------------------------------------------------------------------------
REM :Check_File
REM   Role        : Verifie l'existence du fichier %1 et enregistre le verdict.
REM   Parametres  : %1 = chemin du fichier, %2 = libelle de l'assertion
REM   Lit         : aucun
REM   Ecrit       : aucun
REM   Appelle     : Record_Pass, Record_Fail
REM   Appele par  : Run_Tests
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Check_File
    IF EXIST "%~1" (CALL :Record_Pass "%~2") ELSE (CALL :Record_Fail "%~2")
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Record_Pass
REM   Role        : Incremente Pass_Count et ecrit [PASS] [INFO].
REM   Parametres  : %1 = libelle de l'assertion reussie
REM   Lit         : Pass_Count, Result_Unit_Testing_File, Quiet_Mode
REM   Ecrit       : Pass_Count
REM   Appelle     : aucun
REM   Appele par  : Run_Tests, Check_File
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Record_Pass
    SET /A "Pass_Count+=1"
    >>"%Result_Unit_Testing_File%" ECHO([PASS] [INFO] %~1
    IF NOT DEFINED Quiet_Mode ECHO([PASS] [INFO] %~1
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Record_Fail
REM   Role        : Incremente Fail_Count et ecrit [FAIL] [ERROR].
REM   Parametres  : %1 = libelle de l'assertion echouee
REM   Lit         : Fail_Count, Result_Unit_Testing_File, Quiet_Mode
REM   Ecrit       : Fail_Count
REM   Appelle     : aucun
REM   Appele par  : Run_Tests, Check_File
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Record_Fail
    SET /A "Fail_Count+=1"
    >>"%Result_Unit_Testing_File%" ECHO([FAIL] [ERROR] %~1
    IF NOT DEFINED Quiet_Mode ECHO([FAIL] [ERROR] %~1
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Finish_Tests
REM   Role        : Ecrit le bilan final et quitte avec 0 (succes) ou 1 (echec).
REM   Parametres  : aucun
REM   Lit         : Result_Unit_Testing_File, Pass_Count, Fail_Count, Quiet_Mode
REM   Ecrit       : aucune variable
REM   Appelle     : aucun
REM   Appele par  : Run_Tests
REM   Commandes   : internes uniquement
REM   Retour      : ENDLOCAL & EXIT /B 0 ou 1
REM --------------------------------------------------------------------------
:Finish_Tests
    >>"%Result_Unit_Testing_File%" ECHO(Passed: %Pass_Count% Failed: %Fail_Count%
    IF NOT DEFINED Quiet_Mode ECHO(Checks passed: %Pass_Count% failed: %Fail_Count%
    IF "%Fail_Count%"=="0" (ENDLOCAL & EXIT /B 0) ELSE (ENDLOCAL & EXIT /B 1)

REM --------------------------------------------------------------------------
REM :Create_Suite_Run_Dir
REM   Role        : Cree le dossier horodate de la suite sous Test_Run_Dir
REM                 (eBibliotheque_<Type>_<horodate>, sans suffixe numerique).
REM                 Si Unit_Testing_Run_Dir est deja herite de eBibliotheque.bat
REM                 et existe, il est reutilise. Si la creation echoue, la
REM                 variable retombe sur TEMP : la suite ecrit tout de meme ses sorties.
REM   Parametres  : 1 = type de suite en majuscules
REM   Lit         : Test_Run_Dir, Project_Name, Run_Timestamp, TEMP
REM   Ecrit       : Unit_Testing_Run_Dir
REM   Appelle     : aucun
REM   Appele par  : Run_Tests
REM   Commandes   : MD
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Create_Suite_Run_Dir
    IF DEFINED Unit_Testing_Run_Dir IF EXIST "%Unit_Testing_Run_Dir%\" EXIT /B 0
    SET "Unit_Testing_Run_Dir=%Test_Run_Dir%\%Project_Name%_%~1_%Run_Timestamp%"
    MD "%Unit_Testing_Run_Dir%" >NUL 2>&1
    IF EXIST "%Unit_Testing_Run_Dir%\" EXIT /B 0
    ECHO [WARN] Cannot create "%Unit_Testing_Run_Dir%" : fallback on TEMP
    SET "Unit_Testing_Run_Dir=%TEMP%"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Make_Timestamp
REM   Role        : Retourne dans la variable parametre 1 la date AAAA-MM-JJ_HH-MI-SS.
REM   Parametres  : 1
REM   Lit         : Run_Timestamp
REM   Ecrit       : Stamp_Time
REM   Appelle     : Get_Current_Date
REM   Appele par  : Run_Tests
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
REM   Role        : Retourne dans parametre 1 la date AAAAMMJJ.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucune variable
REM   Ecrit       : Date_Text, Part_1, Part_2, Part_3, Year_Value, Month_Value,
REM                 Day_Value, Date_Format_Text
REM   Appelle     : Date_Format
REM   Appele par  : Make_Timestamp
REM   Commandes   : internes uniquement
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
REM   Parametres  : 1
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
