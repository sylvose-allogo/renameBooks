@ECHO OFF
REM ============================================================================
REM BANNIERE   : TestSuiteDetailledeBibliotheque.bat
REM PROJET     : eBibliotheque - Servicegiciel Inc
REM AUTEUR     : Sylvose Allogo - sylvose.allogo@yahoo.com
REM DATE       : 2026-12-19_23-00-00
REM VERSION    : 1.0
REM ----------------------------------------------------------------------------
REM FONCTIONNALITES
REM   Orchestre l'ensemble des suites de tests du projet eBibliotheque :
REM     1. UnitTestingeBibliotheque.bat
REM     2. IntegrationTestingeBibliotheque.bat
REM     3. RegressionTestingeBibliotheque.bat
REM     4. UsabilityTestingeBibliotheque.bat
REM     5. CheckVersionChangeeBibliotheque.bat
REM     6. IntegrityTestingeBibliotheque.bat
REM   Cree (ou reutilise) le dossier eBibliotheque_SUITE_<horodate> sous Test_Run_Dir
REM   (herite de eBibliotheque.bat ou RunAllTests.bat, sinon cree sous Temp) ;
REM   le rapport est ecrit dans Result\eBibliotheque.
REM   ecrit Result\eBibliotheque\ResultTestSuiteDetailledeBibliotheque.txt.
REM ----------------------------------------------------------------------------
REM OPTIONS EN LIGNE DE COMMANDE
REM   /ROOT:dossier   Racine du projet (defaut : deux niveaux au-dessus)
REM   /QUIET          Transmis aux suites pour reduire la sortie console
REM   Aide : /?       Affiche l'aide resumee
REM ----------------------------------------------------------------------------
REM CODES DE SORTIE
REM   0 : toutes les suites passent    1 : au moins un echec ou suite absente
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
SET "Script_Version=1.0"
SET "Root_Dir="
SET "Temp_Dir="
SET "Result_Project_Dir="
SET "Result_Test_Suite_File="
SET "Temp_Name=Temp"
SET "Result_Name=Result"
SET "Default_Prefix="
SET "Temp_Prefix="
SET "Run_Timestamp="
SET "Quiet_Arg="
SET "Quiet_Mode="
SET "Exit_Code=0"
SET "_Temp_=_Temp_"
SET "_Test_=_Test_"
SET "Suites_Dir="

REM --------------------------------------------------------------------------
REM :Parse_Arguments
REM   Role        : Analyse les arguments /ROOT, /QUIET et /?.
REM   Parametres  : %1 = argument courant (depile via SHIFT)
REM   Lit         : aucune variable
REM   Ecrit       : Quiet_Mode, Argument_Text, Root_Dir
REM   Appelle     : Show_Help, Parse_Arguments, Run_Suites
REM   Appele par  : En-tete du script, Parse_Arguments
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO
REM --------------------------------------------------------------------------
:Parse_Arguments
    IF "%~1"=="" GOTO :Run_Suites
    IF /I "%~1"=="/?" GOTO :Show_Help
    IF /I "%~1"=="/QUIET" SET "Quiet_Mode=1"
    SET "Argument_Text=%~1"
    IF /I "%Argument_Text:~0,6%"=="/ROOT:" SET "Root_Dir=%Argument_Text:~6%"
    SHIFT
    GOTO :Parse_Arguments

REM --------------------------------------------------------------------------
REM :Show_Help
REM   Role        : Affiche l'aide resumee de Test_SuiteDetailledeBibliotheque.bat
REM   Parametres  : aucun
REM   Lit         : Script_Version
REM   Ecrit       : aucune variable
REM   Appelle     : aucun
REM   Appele par  : Parse_Arguments
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Show_Help
    ECHO(TestSuiteDetailled%Project_Name%.bat v%Script_Version% : suite detaillee %Project_Name%
    ECHO(Usage: TestSuiteDetailled%Project_Name%.bat [/ROOT:folder] [/QUIET] /?
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Run_Suites
REM   Role        : Resout Root_Dir et execute chaque script de test dans un
REM                 processus CMD enfant isole.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Root_Dir, Quiet_Mode, COMSPEC
REM   Ecrit       : Root_Dir, Test_Dir, Test_Project_Dir, Test_Dir, Quiet_Arg, Exit_Code, Result_Dir,
REM                 Result_Test_Suite_File (Result\eBibliotheque\
REM                 ResultTest_SuiteDetailledeBibliotheque.txt : verdict de chaque
REM                 suite puis verdict global), Test_Suite_Testing_Run_Dir, Suite_Summary
REM                 (copie du rapport dans le dossier SUITE)
REM   Appelle     : Create_Suite_Run_Dir, Make_Timestamp
REM   Appele par  : Parse_Arguments
REM   Commandes   : MD, CMD (COMSPEC), COPY
REM   Retour      : ENDLOCAL & EXIT /B Exit_Code
REM --------------------------------------------------------------------------
:Run_Suites
    CALL :Make_Timestamp Run_Timestamp
    SET "Default_Prefix=%Project_Name%"
    SET "Temp_Prefix=%Default_Prefix%%_Temp_%"
    SET "Test_Prefix=%Default_Prefix%%_Test_%"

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
    FOR %%D IN ("%Script_Dir%.") DO SET "Suites_Dir=%%~fD"
    IF DEFINED Quiet_Mode SET "Quiet_Arg=/QUIET"

    SET "Result_Test_Suite_File=%Result_Project_Dir%\ResultTestSuiteDetailled%Project_Name%.txt"
    >"%Result_Test_Suite_File%" ECHO(Tests for %Project_Name%

    CALL :Create_Suite_Run_Dir SUITE
    SET "Suite_Summary=%Test_Suite_Testing_Run_Dir%\Suites_Summary.txt"

    FOR %%S IN (
        UnitTesting%Project_Name%.bat
        IntegrationTesting%Project_Name%.bat
        RegressionTesting%Project_Name%.bat
        UsabilityTesting%Project_Name%.bat
        CheckVersionChange%Project_Name%.bat
        IntegrityTesting%Project_Name%.bat
    ) DO (
        IF EXIST "%Suites_Dir%\%%~S" (
            ECHO(
            ECHO ---- %%~S ----
            "%COMSPEC%" /D /C ""%Suites_Dir%\%%~S" "/ROOT:%Root_Dir%" %Quiet_Arg%"
            IF ERRORLEVEL 1 (
                SET "Exit_Code=1"
                >>"%Result_Test_Suite_File%" ECHO [FAIL] [ERROR] %%~S
            ) ELSE (
                >>"%Result_Test_Suite_File%" ECHO [PASS] [INFO] %%~S
            )
        ) ELSE (
            ECHO [FAIL] [ERROR] Missing suite: %%~S in "%Suites_Dir%"
            >>"%Result_Test_Suite_File%" ECHO [FAIL] [ERROR] Missing suite: %%~S in "%Suites_Dir%"
            SET "Exit_Code=1"
        )
    )

    IF "%Exit_Code%"=="0" (
        ECHO(
        ECHO [PASS] [INFO] Detailed test suite passed
        >>"%Result_Test_Suite_File%" ECHO [PASS] [INFO] Detailed test suite passed
    ) ELSE (
        ECHO(
        ECHO [FAIL] [ERROR] Detailed test suite has failures
        >>"%Result_Test_Suite_File%" ECHO [FAIL] [ERROR] Detailed test suite has failures
    )

    COPY /Y "%Result_Test_Suite_File%" "%Suite_Summary%" >NUL 2>&1
    ENDLOCAL & EXIT /B %Exit_Code%

REM --------------------------------------------------------------------------
REM :Create_Suite_Run_Dir
REM   Role        : Cree le dossier horodate de la suite sous Test_Run_Dir
REM                 (eBibliotheque_<Type>_<horodate>, sans suffixe numerique).
REM                 Si Test_Suite_Testing_Run_Dir est deja herite de eBibliotheque.bat
REM                 et existe, il est reutilise. Si la creation echoue, la
REM                 variable retombe sur TEMP : la suite ecrit tout de meme ses sorties.
REM   Parametres  : 1 = type de suite en majuscules
REM   Lit         : Test_Run_Dir, Project_Name, Run_Timestamp, TEMP
REM   Ecrit       : Test_Suite_Testing_Run_Dir
REM   Appelle     : aucun
REM   Appele par  : Run_Suites
REM   Commandes   : MD
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Create_Suite_Run_Dir
    IF DEFINED Test_Suite_Testing_Run_Dir IF EXIST "%Test_Suite_Testing_Run_Dir%\" EXIT /B 0
    SET "Test_Suite_Testing_Run_Dir=%Test_Run_Dir%\%Project_Name%_%~1_%Run_Timestamp%"
    MD "%Test_Suite_Testing_Run_Dir%" >NUL 2>&1
    IF EXIST "%Test_Suite_Testing_Run_Dir%\" EXIT /B 0
    ECHO [WARN] Cannot create "%Test_Suite_Testing_Run_Dir%" : fallback on TEMP
    SET "Test_Suite_Testing_Run_Dir=%TEMP%"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Make_Timestamp
REM   Role        : Retourne dans la variable parametre 1 la date AAAA-MM-JJ_HH-MI-SS.
REM   Parametres  : 1
REM   Lit         : Current_Date
REM   Ecrit       : Stamp_Time
REM   Appelle     : Get_Current_Date
REM   Appele par  : Run_Suites
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Make_Timestamp
    CALL :Get_Current_Date Current_Date
    SET "Stamp_Time=%TIME: =0%"
    SET "%~1=%Current_Date:~0,4%-%Current_Date:~4,2%-%Current_Date:~6,2%_%Stamp_Time:~0,2%-%Stamp_Time:~3,2%-%Stamp_Time:~6,2%"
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
