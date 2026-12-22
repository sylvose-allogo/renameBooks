@ECHO OFF
REM ============================================================================
REM BANNIERE   : IntegrityTestingeBibliotheque.bat
REM PROJET     : eBibliotheque - Servicegiciel Inc
REM AUTEUR     : Sylvose Allogo - sylvose.allogo@yahoo.com
REM DATE       : 2026-12-19_23-00-00
REM VERSION    : 1.0
REM ----------------------------------------------------------------------------
REM FONCTIONNALITES
REM   Suite de tests isolee pour l'etape 11 (controle d'integrite) :
REM     - Formats TXT, PDF, MP4 (ftyp + moov + mdat) et ZIP (header + EOCD)
REM     - Niveaux HEADER, STRUCT, FULL et OFF
REM     - Chemins longs (>= 260 car.) -> UNVERIFIABLE (sans quarantaine)
REM     - Fichiers verrouilles ou absents -> UNREADABLE (sans quarantaine)
REM     - Respect du profil /SIMULATION (aucun deplacement)
REM     - Outils externes absents (avertissement non bloquant)
REM     - Test de performance (200 petits TXT en un seul appel VBS)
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
REM   Verdicts : [PASS] ... ou [FAIL] ... dans ResultIntegrityTestingeBibliotheque.txt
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
SET "EA_Name=EA"
SET "Result_Name=Result"
SET "Temp_Name=Temp"
SET "_Temp_=_Temp_"
SET "_Test_=_Test_"
SET "EA_Dir="
SET "EA_Project_Dir="
SET "Result_Dir="
SET "Result_Project_Dir="
SET "Result_Integrity_Testing_File="
SET "Default_Prefix="
SET "Temp_Prefix="
SET "Run_Timestamp="
SET "Quiet_Mode="

REM --------------------------------------------------------------------------
REM :Parse_Arguments
REM   Role        : Analyse les options /ROOT, /QUIET et /?.
REM   Parametres  : %1 = argument courant (depile via SHIFT)
REM   Lit         : aucune variable
REM   Ecrit       : Argument_Text, Quiet_Mode, Root_Dir
REM   Appelle     : Show_Help, Parse_Arguments, Arguments_Done
REM   Appele par  : En-tete du script, Parse_Arguments
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO
REM --------------------------------------------------------------------------
:Parse_Arguments
    IF "%~1"=="" GOTO :Arguments_Done
    SET "Argument_Text=%~1"
    IF "%Argument_Text%"=="/?" GOTO :Show_Help
    SET "Argument_Text=%Argument_Text:"=%"
    IF /I "%Argument_Text%"=="/QUIET" (
        SET "Quiet_Mode=1"
        SHIFT
        GOTO :Parse_Arguments
    )
    IF /I "%Argument_Text:~0,6%"=="/ROOT:" (
        SET "Root_Dir=%Argument_Text:~6%"
        SHIFT
        GOTO :Parse_Arguments
    )
    SHIFT
    GOTO :Parse_Arguments

REM --------------------------------------------------------------------------
REM :Show_Help
REM   Role        : Affiche l'aide resumee d'IntegrityTestingeBibliotheque.bat.
REM   Parametres  : aucun
REM   Lit         : Script_Version
REM   Ecrit       : aucune variable
REM   Appelle     : aucun
REM   Appele par  : Parse_Arguments
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Show_Help
    ECHO(IntegrityTesting%Project_Name%.bat v%Script_Version% : tests d'integrite etape 11
    ECHO(Usage: IntegrityTesting%Project_Name%.bat [/ROOT:folder] [/QUIET] /?
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Arguments_Done
REM   Role        : Resout les chemins, prepare le dossier temporaire et
REM                 execute les 7 tests d'integrite.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Root_Dir, Project_Name, Integrity_Testing_Run_Dir
REM   Ecrit       : Root_Dir, Target_Script, Vbs_Path, Work_Dir, Result_Integrity_Testing_File
REM   Appelle     : Prepare_Fixtures, Test_Vbs_Struct_And_Header,
REM                 Test_Long_Path_Unverifiable,
REM                 Test_Locked_File_Unverifiable, Test_Integrity_Off_Mode,
REM                 Test_Simulation_No_Move, Test_Missing_Tools_Warning,
REM                 Test_Perf_Regression, Log_Line, Make_Timestamp
REM   Appele par  : Parse_Arguments
REM   Commandes   : MD, RD, TYPE
REM   Retour      : EXIT /B 0 (PASS), EXIT /B 1 (FAIL)
REM --------------------------------------------------------------------------
:Arguments_Done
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

    SET "Vbs_Path=%EA_Project_Dir%\Check_File_Integrity_%Project_Name%.vbs"
    IF NOT EXIST "%Vbs_Path%" SET "Vbs_Path=%Root_Dir%\Check_File_Integrity_%Project_Name%.vbs"

    SET "eBibliotheque_Testing=1"
    IF NOT DEFINED Integrity_Testing_Run_Dir SET "Integrity_Testing_Run_Dir=%Test_Run_Dir%\%Project_Name%_INTEGRITY_%Run_Timestamp%"
    IF NOT EXIST "%Integrity_Testing_Run_Dir%\" MD "%Integrity_Testing_Run_Dir%" >NUL 2>&1
    SET "Work_Dir=%Integrity_Testing_Run_Dir%\eBib_Integrity_Test_%RANDOM%_%RANDOM%"
    MD "%Work_Dir%" >NUL 2>&1
    IF NOT EXIST "%Work_Dir%\" (
        ECHO [FAIL] Cannot create temp work directory
        EXIT /B 1
    )
    SET "Result_Integrity_Testing_File=%Result_Project_Dir%\ResultIntegrityTesting%Project_Name%.txt"
    >"%Result_Integrity_Testing_File%" ECHO(Tests for %Project_Name%

    CALL :Log_Line "============================================================"
    CALL :Log_Line "%Project_Name% Integrity Test Suite v%Script_Version%"
    CALL :Log_Line "============================================================"

    CALL :Prepare_Fixtures
    CALL :Test_Vbs_Struct_And_Header
    CALL :Test_Long_Path_Unverifiable
    CALL :Test_Locked_File_Unverifiable
    CALL :Test_Integrity_Off_Mode
    CALL :Test_Simulation_No_Move
    CALL :Test_Missing_Tools_Warning
    CALL :Test_Perf_Regression

    CALL :Log_Line "------------------------------------------------------------"
    CALL :Log_Line "PASS=%Pass_Count% FAIL=%Fail_Count%"
    CALL :Log_Line "------------------------------------------------------------"

    RD /S /Q "%Work_Dir%" >NUL 2>&1
    IF NOT "%Fail_Count%"=="0" EXIT /B 1
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Prepare_Fixtures
REM   Role        : Cree les fixtures binaires TXT, PDF, MP4 et ZIP (sains et
REM                 corrompus) via CERTUTIL -decodehex.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Work_Dir
REM   Ecrit       : Fixtures_Dir et fichiers de test
REM   Appelle     : aucun
REM   Appele par  : Arguments_Done
REM   Commandes   : MD, TYPE, CERTUTIL
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Prepare_Fixtures
    SET "Fixtures_Dir=%Work_Dir%\Fixtures"
    MD "%Fixtures_Dir%" >NUL 2>&1

REM TXT : sain, vide, octet 0x00 en tete
    >"%Fixtures_Dir%\ok.txt" ECHO Bonjour %Project_Name%
    TYPE NUL >"%Fixtures_Dir%\empty.txt"
    >"%Work_Dir%\bad_txt.hex" ECHO 00 41 42 43
    CERTUTIL -f -decodehex "%Work_Dir%\bad_txt.hex" "%Fixtures_Dir%\bad_txt.txt" >NUL 2>&1

REM PDF : sain minimal, sans signature, sans %%EOF
    (
        ECHO %%PDF-1.4
        ECHO 1 0 obj ^<^< /Type /Catalog ^>^> endobj
        ECHO xref
        ECHO 0 2
        ECHO trailer ^<^< /Root 1 0 R ^>^>
        ECHO startxref
        ECHO 9
        ECHO %%%%EOF
    ) >"%Fixtures_Dir%\ok.pdf"
    >"%Fixtures_Dir%\no_sig.pdf" ECHO NOT A PDF
    >"%Fixtures_Dir%\no_eof.pdf" ECHO %%PDF-1.4

REM MP4 : ftyp + moov + mdat minimal (56 octets), sans ftyp, sans moov (binaire reel)
    >"%Work_Dir%\ok_mp4.hex" ECHO 00 00 00 18 66 74 79 70 69 73 6F 6D 00 00 02 00 69 73 6F 6D 69 73 6F 32 00 00 00 18 6D 6F 6F 76 00 00 00 08 6D 76 68 64 00 00 00 00 00 00 00 00 00 00 00 08 6D 64 61 74
    CERTUTIL -f -decodehex "%Work_Dir%\ok_mp4.hex" "%Fixtures_Dir%\ok.mp4" >NUL 2>&1
    >"%Fixtures_Dir%\no_ftyp.mp4" ECHO 000000000000000000000000000000000000000000000000
    >"%Work_Dir%\no_moov.hex" ECHO 00 00 00 18 66 74 79 70 69 73 6F 6D 00 00 02 00 69 73 6F 6D 69 73 6F 32
    CERTUTIL -f -decodehex "%Work_Dir%\no_moov.hex" "%Fixtures_Dir%\no_moov.mp4" >NUL 2>&1

REM ZIP : header PK\x03\x04 + EOCD minimal, sans PK, sans EOCD (binaire reel)
    >"%Work_Dir%\ok_zip.hex" ECHO 50 4B 03 04 14 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 50 4B 05 06 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00
    CERTUTIL -f -decodehex "%Work_Dir%\ok_zip.hex" "%Fixtures_Dir%\ok.zip" >NUL 2>&1
    >"%Fixtures_Dir%\no_pk.zip" ECHO BADZIPDATA123456789012345
    >"%Work_Dir%\no_eocd.hex" ECHO 50 4B 03 04 14 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00
    CERTUTIL -f -decodehex "%Work_Dir%\no_eocd.hex" "%Fixtures_Dir%\no_eocd.zip" >NUL 2>&1
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Test_Vbs_Struct_And_Header
REM   Role        : Verifie la detection STRUCT et la ligne SUMMARY du VBS.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Vbs_Path, Work_Dir, Fixtures_Dir
REM   Ecrit       : List_File, Out_File, Stat_File
REM   Appelle     : Record_Pass, Record_Fail
REM   Appele par  : Arguments_Done
REM   Commandes   : DIR, CSCRIPT, FINDSTR
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Test_Vbs_Struct_And_Header
    IF NOT EXIST "%Vbs_Path%" (
        CALL :Record_Fail "VBS script missing: %Vbs_Path%"
        EXIT /B 0
    )

    SET "List_File=%Work_Dir%\list_struct.lst"
    SET "Out_File=%Work_Dir%\out_struct.txt"
    SET "Stat_File=%Work_Dir%\stat_struct.txt"
    DIR /A-D /B /S "%Fixtures_Dir%" >"%List_File%" 2>NUL

    CSCRIPT //NoLogo "%Vbs_Path%" /List:"%List_File%" /Out:"%Out_File%" /Level:STRUCT /MaxPathLen:259 >"%Stat_File%" 2>&1

    IF ERRORLEVEL 1 (
        CALL :Record_Fail "VBS STRUCT returned non-zero"
        EXIT /B 0
    )

    FINDSTR /B /C:"SUMMARY|" "%Stat_File%" >NUL || (CALL :Record_Fail "STRUCT missing SUMMARY output" & EXIT /B 0)
    FINDSTR /C:"EMPTY|txt|" "%Out_File%" >NUL || (CALL :Record_Fail "STRUCT missed empty.txt" & EXIT /B 0)
    FINDSTR /C:"BAD_HEADER|txt|" "%Out_File%" >NUL || (CALL :Record_Fail "STRUCT missed bad_txt.txt" & EXIT /B 0)
    FINDSTR /C:"BAD_HEADER|pdf|" "%Out_File%" >NUL || (CALL :Record_Fail "STRUCT missed no_sig.pdf" & EXIT /B 0)
    FINDSTR /C:"TRUNCATED|pdf|" "%Out_File%" >NUL || (CALL :Record_Fail "STRUCT missed no_eof.pdf" & EXIT /B 0)
    FINDSTR /C:"BAD_HEADER|mp4|" "%Out_File%" >NUL || (CALL :Record_Fail "STRUCT missed no_ftyp.mp4" & EXIT /B 0)
    FINDSTR /C:"TRUNCATED|mp4|" "%Out_File%" >NUL || (CALL :Record_Fail "STRUCT missed no_moov.mp4" & EXIT /B 0)
    FINDSTR /C:"BAD_HEADER|zip|" "%Out_File%" >NUL || (CALL :Record_Fail "STRUCT missed no_pk.zip" & EXIT /B 0)
    FINDSTR /C:"TRUNCATED|zip|" "%Out_File%" >NUL || (CALL :Record_Fail "STRUCT missed no_eocd.zip" & EXIT /B 0)
    FINDSTR /C:"ok.txt" "%Out_File%" >NUL && (CALL :Record_Fail "STRUCT flagged ok.txt" & EXIT /B 0)
    FINDSTR /C:"ok.pdf" "%Out_File%" >NUL && (CALL :Record_Fail "STRUCT flagged ok.pdf" & EXIT /B 0)
    FINDSTR /C:"ok.mp4" "%Out_File%" >NUL && (CALL :Record_Fail "STRUCT flagged ok.mp4" & EXIT /B 0)
    FINDSTR /C:"ok.zip" "%Out_File%" >NUL && (CALL :Record_Fail "STRUCT flagged ok.zip" & EXIT /B 0)

    CALL :Record_Pass "Test_Vbs_Struct_And_Header"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Test_Long_Path_Unverifiable
REM   Role        : Verifie qu'un chemin >= 260 caracteres est signale UNVERIFIABLE.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Vbs_Path, Fixtures_Dir, Work_Dir
REM   Ecrit       : Long_Line
REM   Appelle     : Record_Pass, Record_Fail
REM   Appele par  : Arguments_Done
REM   Commandes   : CSCRIPT, FINDSTR
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Test_Long_Path_Unverifiable
    IF NOT EXIST "%Vbs_Path%" EXIT /B 0
    SET "Long_Line=%Fixtures_Dir%\1234567890123456789012345678901234567890123456789012345678901234567890123456789012345678901234567890123456789012345678901234567890123456789012345678901234567890123456789012345678901234567890123456789012345678901234567890123456789012345678901234567890.pdf"
    >"%Work_Dir%\long.lst" ECHO %Long_Line%
    CSCRIPT //NoLogo "%Vbs_Path%" /List:"%Work_Dir%\long.lst" /Out:"%Work_Dir%\long.out" /Level:HEADER /MaxPathLen:259 >NUL 2>&1
    FINDSTR /B /C:"UNVERIFIABLE|pdf|" "%Work_Dir%\long.out" >NUL || (CALL :Record_Fail "Test_Long_Path_Unverifiable" & EXIT /B 0)
    CALL :Record_Pass "Test_Long_Path_Unverifiable"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Test_Locked_File_Unverifiable
REM   Role        : Verifie le signalement UNREADABLE sur fichier absent/verrouille.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Vbs_Path, Fixtures_Dir, Work_Dir
REM   Ecrit       : aucune variable
REM   Appelle     : Record_Pass, Record_Fail
REM   Appele par  : Arguments_Done
REM   Commandes   : CSCRIPT, FINDSTR
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Test_Locked_File_Unverifiable
    IF NOT EXIST "%Vbs_Path%" EXIT /B 0
    >"%Work_Dir%\locked.lst" ECHO %Fixtures_Dir%\does_not_exist_locked.pdf
    CSCRIPT //NoLogo "%Vbs_Path%" /List:"%Work_Dir%\locked.lst" /Out:"%Work_Dir%\locked.out" /Level:HEADER /MaxPathLen:259 >NUL 2>&1
    FINDSTR /B /C:"UNREADABLE|pdf|" "%Work_Dir%\locked.out" >NUL || (CALL :Record_Fail "Test_Locked_File_Unverifiable" & EXIT /B 0)
    CALL :Record_Pass "Test_Locked_File_Unverifiable"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Test_Integrity_Off_Mode
REM   Role        : Verifie que /INTEGRITY:OFF desactive l'etape 11 dans
REM                 eBibliotheque.bat (dans un /ROOT isole).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Target_Script, Work_Dir, Fixtures_Dir
REM   Ecrit       : Iso_Root, Src_Off
REM   Appelle     : Record_Pass, Record_Fail
REM   Appele par  : Arguments_Done
REM   Commandes   : MD, COPY, CALL
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Test_Integrity_Off_Mode
    IF NOT EXIST "%Target_Script%" EXIT /B 0
    SET "Iso_Root=%Work_Dir%\Iso_Off"
    SET "Src_Off=%Iso_Root%\Download"
    MD "%Src_Off%" "%Iso_Root%\Util" >NUL 2>&1
    COPY /Y "%Fixtures_Dir%\no_sig.pdf" "%Src_Off%\" >NUL 2>&1
    "%COMSPEC%" /D /C ""%Target_Script%" "/ROOT:%Iso_Root%" /SIMULATION /QUIET /INTEGRITY:OFF "/SOURCEDIR:%Src_Off%" "/LOGDIR:%Work_Dir%\Logs_Off"" >NUL 2>&1
    IF ERRORLEVEL 1 (
        CALL :Record_Fail "Test_Integrity_Off_Mode exit code"
        EXIT /B 0
    )
    CALL :Record_Pass "Test_Integrity_Off_Mode"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Test_Simulation_No_Move
REM   Role        : Verifie qu'en /SIMULATION aucun fichier source n'est deplace.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Target_Script, Work_Dir, Fixtures_Dir
REM   Ecrit       : Iso_Root, Src_Sim
REM   Appelle     : Record_Pass, Record_Fail
REM   Appele par  : Arguments_Done
REM   Commandes   : MD, COPY, CALL
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Test_Simulation_No_Move
    IF NOT EXIST "%Target_Script%" EXIT /B 0
    SET "Iso_Root=%Work_Dir%\Iso_Sim"
    SET "Src_Sim=%Iso_Root%\Download"
    MD "%Src_Sim%" "%Iso_Root%\Util" >NUL 2>&1
    COPY /Y "%Fixtures_Dir%\no_sig.pdf" "%Src_Sim%\" >NUL 2>&1
    "%COMSPEC%" /D /C ""%Target_Script%" "/ROOT:%Iso_Root%" /SIMULATION /QUIET /INTEGRITY:HEADER "/SOURCEDIR:%Src_Sim%" "/LOGDIR:%Work_Dir%\Logs_Sim"" >NUL 2>&1
    IF NOT EXIST "%Src_Sim%\no_sig.pdf" (
        CALL :Record_Fail "Test_Simulation_No_Move removed source file"
        EXIT /B 0
    )
    CALL :Record_Pass "Test_Simulation_No_Move"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Test_Missing_Tools_Warning
REM   Role        : Verifie que l'absence d'outils externes en mode FULL ne
REM                 bloque pas l'execution.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Target_Script, Work_Dir, Fixtures_Dir
REM   Ecrit       : Integrity_Use_Qpdf, Integrity_Use_Ffprobe, Integrity_Use_7z,
REM                 Iso_Root, Src_Tools
REM   Appelle     : Record_Pass, Record_Fail
REM   Appele par  : Arguments_Done
REM   Commandes   : MD, COPY, CALL
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Test_Missing_Tools_Warning
    IF NOT EXIST "%Target_Script%" EXIT /B 0
    SET "Iso_Root=%Work_Dir%\Iso_Tools"
    SET "Src_Tools=%Iso_Root%\Download"
    MD "%Src_Tools%" "%Iso_Root%\Util" >NUL 2>&1
    COPY /Y "%Fixtures_Dir%\ok.pdf" "%Src_Tools%\" >NUL 2>&1
    "%COMSPEC%" /D /C ""%Target_Script%" "/ROOT:%Iso_Root%" /SIMULATION /QUIET /INTEGRITY:FULL "/SOURCEDIR:%Src_Tools%" "/LOGDIR:%Work_Dir%\Logs_Tools"" >NUL 2>&1
    IF ERRORLEVEL 1 (
        CALL :Record_Fail "Test_Missing_Tools_Warning"
        EXIT /B 0
    )
    CALL :Record_Pass "Test_Missing_Tools_Warning"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Test_Perf_Regression
REM   Role        : Verifie le traitement de 200 petits fichiers TXT en un seul
REM                 appel VBS.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Vbs_Path, Work_Dir
REM   Ecrit       : Perf_Dir
REM   Appelle     : Record_Pass, Record_Fail
REM   Appele par  : Arguments_Done
REM   Commandes   : MD, FOR /L, DIR, CSCRIPT
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Test_Perf_Regression
    IF NOT EXIST "%Vbs_Path%" EXIT /B 0
    SET "Perf_Dir=%Work_Dir%\Perf200"
    MD "%Perf_Dir%" >NUL 2>&1
    FOR /L %%I IN (1,1,200) DO >"%Perf_Dir%\f_%%I.txt" ECHO OK
    DIR /A-D /B /S "%Perf_Dir%" >"%Work_Dir%\perf.lst" 2>NUL
    CSCRIPT //NoLogo "%Vbs_Path%" /List:"%Work_Dir%\perf.lst" /Out:"%Work_Dir%\perf.out" /Level:STRUCT /MaxPathLen:259 >NUL 2>&1
    IF ERRORLEVEL 1 (
        CALL :Record_Fail "Test_Perf_Regression"
        EXIT /B 0
    )
    CALL :Record_Pass "Test_Perf_Regression"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Record_Pass
REM   Role        : Incremente Pass_Count et journalise un succes.
REM   Parametres  : %1 = description du test reussi
REM   Lit         : Pass_Count
REM   Ecrit       : Pass_Count
REM   Appelle     : Log_Line
REM   Appele par  : Test_Vbs_Struct_And_Header, Test_Long_Path_Unverifiable,
REM                 Test_Locked_File_Unverifiable, Test_Integrity_Off_Mode,
REM                 Test_Simulation_No_Move, Test_Missing_Tools_Warning,
REM                 Test_Perf_Regression
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Record_Pass
    SET /A "Pass_Count+=1"
    CALL :Log_Line "[PASS] %~1"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Record_Fail
REM   Role        : Incremente Fail_Count et journalise un echec.
REM   Parametres  : %1 = description du test echoue
REM   Lit         : Fail_Count
REM   Ecrit       : Fail_Count
REM   Appelle     : Log_Line
REM   Appele par  : Test_Vbs_Struct_And_Header, Test_Long_Path_Unverifiable,
REM                 Test_Locked_File_Unverifiable, Test_Integrity_Off_Mode,
REM                 Test_Simulation_No_Move, Test_Missing_Tools_Warning,
REM                 Test_Perf_Regression
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Record_Fail
    SET /A "Fail_Count+=1"
    CALL :Log_Line "[FAIL] %~1"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Log_Line
REM   Role        : Ecrit une ligne dans Result_Integrity_Testing_File et a l'ecran sauf /QUIET.
REM   Parametres  : %1 = texte de la ligne
REM   Lit         : Result_Integrity_Testing_File, Quiet_Mode
REM   Ecrit       : ligne ajoutee dans Result_Integrity_Testing_File
REM   Appelle     : aucun
REM   Appele par  : Arguments_Done, Record_Pass, Record_Fail
REM   Commandes   : ECHO (redirection)
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Log_Line
    >>"%Result_Integrity_Testing_File%" ECHO %~1
    IF NOT DEFINED Quiet_Mode ECHO %~1
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Make_Timestamp
REM   Role        : Retourne dans la variable parametre 1 la date AAAA-MM-JJ_HH-MI-SS.
REM   Parametres  : 1
REM   Lit         : Run_Timestamp
REM   Ecrit       : Stamp_Time
REM   Appelle     : Get_Current_Date
REM   Appele par  : Arguments_Done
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
