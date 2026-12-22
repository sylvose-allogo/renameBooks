@ECHO OFF
REM ============================================================================
REM BANNIERE   : RunAllTests.bat
REM PROJET     : eBibliotheque - Servicegiciel Inc
REM AUTEUR     : Sylvose Allogo - sylvose.allogo@yahoo.com
REM DATE       : 2026-12-19_23-00-00
REM VERSION    : 1.0
REM ----------------------------------------------------------------------------
REM FONCTIONNALITES
REM   Lance la suite de tests (Test Suite) de chaque projet declare dans
REM   Project_List puis execute un smoke test de l'aide (/?) de chaque
REM   programme principal dans un processus CMD isole :
REM     - eBibliotheque       -> Test\eBibliotheque\TestSuiteDetailledeBibliotheque.bat
REM     - BookMetadataRenamer -> Test\BookMetadataRenamer\TestBookMetadataRenamer.bat
REM                              (a ajouter dans Project_List lorsque pret)
REM   Cree un dossier temporaire horodate unique par projet et par lancement :
REM     Temp\<Project_Name>_Temp_<horodatage>\<Project_Name>_Test_<horodatage>
REM   transmis aux suites via Test_Suites_Root_Run_Dir.
REM ----------------------------------------------------------------------------
REM OPTIONS EN LIGNE DE COMMANDE
REM   Aide : /? (affiche l'aide resumee et quitte avec le code 0)
REM ----------------------------------------------------------------------------
REM CODES DE SORTIE
REM   0 : tout passe    1 : au moins un echec    2 : option invalide
REM ----------------------------------------------------------------------------
REM JOURNAUX
REM   Severites : [INFO] [WARN] [ERROR] [DEBUG] ; verdicts : [PASS] / [FAIL]
REM ----------------------------------------------------------------------------
REM CONVENTION
REM   COMMANDES EN MAJUSCULES - IDENTIFIANTS EN Pascal_Snake_Case
REM   AUCUN POWERSHELL - EXPANSION RETARDEE OFF - FINS DE LIGNE : CRLF
REM ============================================================================
SETLOCAL ENABLEEXTENSIONS DISABLEDELAYEDEXPANSION
CHCP 65001 >NUL

SET "Project_Name=RunAllTests"
SET "Project_List=eBibliotheque"
SET "Script_Version=1.0"
SET "Root_Dir=%~dp0."
SET "Temp_Name=Temp"
SET "Test_Name=Test"
SET "Run_Timestamp="
SET "Exit_Code=0"
SET "Result_Count=0"
SET "_Temp_=_Temp_"
SET "_Test_=_Test_"
GOTO :Initialize

REM --------------------------------------------------------------------------
REM :Show_Help
REM   Role        : Affiche l'aide de Run_All_Tests (option /?).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucune variable
REM   Ecrit       : aucune variable
REM   Appelle     : aucun
REM   Appele par  : Initialize
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Show_Help
    ECHO(RunAllTests.bat v%Script_Version% - Test Suite de chaque projet + smoke test de l'aide
    ECHO(
    ECHO(USAGE
    ECHO(  RunAllTests.bat [/?]
    ECHO(
    ECHO(CODES DE SORTIE
    ECHO(  0 tout passe    1 au moins un echec    2 option invalide
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Initialize
REM   Role        : Initialise les variables et determine Root_Dir (dossier de ce
REM                 script). Project_List : projets dont la suite est lancee, separes
REM                 par des espaces. Pour ajouter BookMetadataRenamer :
REM                 Project_List=eBibliotheque BookMetadataRenamer
REM   Parametres  : 1 = argument positionnel
REM   Lit         : aucune variable
REM   Ecrit       : Temp_Name, Test_Name, _Temp_, Result_Count, Project_List,
REM                 Exit_Code, Root_Dir
REM   Appelle     : Show_Help, Run_Project, Show_Results
REM   Appele par  : aucun appel direct
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 2
REM --------------------------------------------------------------------------
:Initialize
    IF "%~1"=="/?" GOTO :Show_Help
    IF NOT "%~1"=="" (
        ECHO [ERROR] Unknown argument "%~1"
        EXIT /B 2
    )
    FOR %%I IN ("%Root_Dir%") DO SET "Root_Dir=%%~fI"
    IF "%Root_Dir:~-1%"=="\" IF NOT "%Root_Dir:~-2,1%"==":" SET "Root_Dir=%Root_Dir:~0,-1%"

    ECHO ============================================================================
    ECHO  Run_All_Tests - Test Suite de chaque projet + smoke test de l'aide
    ECHO  Root_Dir=%Root_Dir%
    ECHO  Projets=%Project_List%
    ECHO  Version %Script_Version%
    ECHO ============================================================================

    IF NOT EXIST "%Root_Dir%\%Temp_Name%\" MD "%Root_Dir%\%Temp_Name%" >NUL 2>&1
    FOR %%P IN (%Project_List%) DO CALL :Run_Project %%P
    GOTO :Show_Results

REM --------------------------------------------------------------------------
REM :Run_Project
REM   Role        : Lance la Test Suite du projet parametre 1 puis son smoke test /?.
REM                 1) Programme attendu : Root_Dir\<Projet>.bat (sinon echec du
REM                 projet). 2) Suite attendue :
REM                 Root_Dir\Test\<Projet>\Test<Projet>.bat. 3) Cree
REM                 Test_Suites_Root_Run_Dir horodate (un seul dossier pour toutes les
REM                 suites du projet) ; la suite Test lance ensuite Unit, Integration,
REM                 Regression, Usability, CheckVersionChange et Integrity dans ce
REM                 meme dossier. 4) Chaque lancement
REM                 a lieu dans un CMD enfant : le bilan final s'affiche meme si un
REM                 script se termine par EXIT.
REM   Parametres  : 1 = nom du projet (sans extension)
REM   Lit         : Root_Dir, Test_Name, Temp_Name, _Temp_, Run_Timestamp
REM   Ecrit       : Project_Name, Suite_Code, Help_Code, Suite_File,
REM                 Test_Suites_Root_Run_Dir
REM   Appelle     : Record_Result, Smoke_Test, Make_Timestamp
REM   Appele par  : Initialize
REM   Commandes   : MD
REM   Retour      : enchaine sur Smoke_Test
REM --------------------------------------------------------------------------
:Run_Project
    SET "Project_Name=%~1"
    SET "Suite_Code=1"
    SET "Help_Code=1"
REM Prefixe du nom de la suite : Test, sauf pour eBibliotheque
    SET "Suite_Prefix=%Test_Name%"
    IF /I "%Project_Name%"=="eBibliotheque" SET "Suite_Prefix=TestSuiteDetailled"
    SET "Suite_File=%Root_Dir%\%Test_Name%\%Project_Name%\%Suite_Prefix%%Project_Name%.bat"

    ECHO.
    ECHO -------------------- Projet %Project_Name% --------------------
    IF NOT EXIST "%Root_Dir%\%Project_Name%.bat" (
        ECHO [FAIL] %Project_Name%.bat missing in "%Root_Dir%"
        GOTO :Record_Result
    )
    IF NOT EXIST "%Suite_File%" (
        ECHO [FAIL] %Suite_Prefix%%Project_Name%.bat not found in "%Root_Dir%\%Test_Name%\%Project_Name%"
        GOTO :Smoke_Test
    )
    CALL :Make_Timestamp Run_Timestamp
    SET "Test_Suites_Root_Run_Dir=%Root_Dir%\%Temp_Name%\%Project_Name%%_Temp_%%Run_Timestamp%\%Project_Name%%_Test_%%Run_Timestamp%"
    MD "%Test_Suites_Root_Run_Dir%" >NUL 2>&1
    ECHO -------------------- Test Suite : %Suite_Prefix%%Project_Name%.bat --------------------
    "%ComSpec%" /D /C ""%Suite_File%" "/ROOT:%Root_Dir%""
    SET "Suite_Code=%ERRORLEVEL%"
    SET "Test_Suites_Root_Run_Dir="
    GOTO :Smoke_Test

REM --------------------------------------------------------------------------
REM :Smoke_Test
REM   Role        : Lance l'aide (/?) du programme du projet et memorise son code.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Project_Name, Root_Dir
REM   Ecrit       : Help_Code
REM   Appelle     : aucun
REM   Appele par  : Run_Project
REM   Commandes   : internes uniquement
REM   Retour      : enchaine sur Record_Result
REM --------------------------------------------------------------------------
:Smoke_Test
    ECHO.
    ECHO -------------------- Smoke : %Project_Name% /? --------------------
    "%ComSpec%" /D /C ""%Root_Dir%\%Project_Name%.bat" /?"
    SET "Help_Code=%ERRORLEVEL%"

REM --------------------------------------------------------------------------
REM :Record_Result
REM   Role        : Ajoute une ligne de bilan pour le projet courant et met a jour
REM                 Exit_Code (1 si la suite ou le smoke test de l'aide a echoue).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Project_Name, Suite_Code, Help_Code
REM   Ecrit       : Result_Count, Exit_Code
REM   Appelle     : aucun
REM   Appele par  : Run_Project
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Record_Result
    SET /A "Result_Count+=1"
    SET "Result_Line_%Result_Count%=%Project_Name% : Suite=%Suite_Code%  Help=%Help_Code%"
    IF NOT "%Suite_Code%"=="0" SET "Exit_Code=1"
    IF NOT "%Help_Code%"=="0" SET "Exit_Code=1"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Show_Results
REM   Role        : Affiche le bilan global et quitte avec Exit_Code (0 = tout passe).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Result_Count, Exit_Code
REM   Ecrit       : aucune variable
REM   Appelle     : Show_Result_Line
REM   Appele par  : Initialize
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B Exit_Code
REM --------------------------------------------------------------------------
:Show_Results
    ECHO.
    ECHO ============================================================================
    ECHO RESULTS
    FOR /L %%N IN (1,1,%Result_Count%) DO CALL :Show_Result_Line %%N
    ECHO ============================================================================
    IF "%Exit_Code%"=="0" (ECHO ALL PASSED) ELSE (ECHO AT LEAST ONE FAILURE)
    ENDLOCAL & EXIT /B %Exit_Code%

REM --------------------------------------------------------------------------
REM :Show_Result_Line
REM   Role        : Affiche la ligne de bilan numero parametre 1.
REM   Parametres  : 1 = numero de ligne
REM   Lit         : Result_Line_
REM   Ecrit       : Line_Text
REM   Appelle     : aucun
REM   Appele par  : Show_Results
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Show_Result_Line
    CALL SET "Line_Text=%%Result_Line_%~1%%"
    ECHO   %Line_Text%
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Make_Timestamp
REM   Role        : Retourne dans la variable parametre 1 la date AAAA-MM-JJ_HH-MI-SS.
REM   Parametres  : 1
REM   Lit         : Current_Date
REM   Ecrit       : Stamp_Time
REM   Appelle     : Get_Current_Date
REM   Appele par  : Run_Project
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
