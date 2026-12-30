@ECHO OFF
SETLOCAL DISABLEDELAYEDEXPANSION

REM ============================================================
REM SCRIPT  : Split_Zip.bat
REM OBJET   : Diviser un ZIP en volumes de 1 Gio
REM SYSTEME : Windows 11
REM OUTIL   : 7-Zip
REM LANGAGE : CMD/BATCH uniquement
REM ============================================================

REM ------------------------------------------------------------
REM 1. Initialisation
REM ------------------------------------------------------------

SET "Zip_Source="
SET "Output_Dir="
SET "Archive_Name="
SET "Archive_Path="
SET "First_Volume="

SET "Volume_Size=1073741824"
SET "Volume_Count=0"
SET "Validation_Error=0"
SET "Return_Code=0"

SET "Seven_Zip="
SET "Seven_Zip_Version="
SET "Seven_Zip_Min_Version=24.00"

REM ------------------------------------------------------------
REM 2. Verification des parametres
REM ------------------------------------------------------------

IF "%~1"=="" (
    ECHO [ERREUR] Fichier ZIP non specifie.
    ECHO.
    ECHO Utilisation :
    ECHO %~nx0 "Fichier.zip" "Dossier_Destination"
    EXIT /B 1
)

SET "Zip_Source=%~f1"
SET "Output_Dir=%~2"

IF NOT EXIST "%Zip_Source%" (
    ECHO [ERREUR] Fichier introuvable :
    ECHO "%Zip_Source%"
    EXIT /B 2
)

IF EXIST "%Zip_Source%\" (
    ECHO [ERREUR] La source doit etre un fichier.
    EXIT /B 2
)

IF /I NOT "%~x1"==".zip" (
    ECHO [ERREUR] Le fichier source doit etre un ZIP.
    EXIT /B 2
)

REM ------------------------------------------------------------
REM 3. Localisation de 7-Zip
REM ------------------------------------------------------------

ECHO.
ECHO ============================================================
ECHO VERIFICATION DE 7-ZIP
ECHO ============================================================
ECHO.

SET "Seven_Zip=D:\Data\7-Zip\7z.exe"

IF NOT EXIST "%Seven_Zip%" (
    SET "Seven_Zip=%ProgramFiles%\7-Zip\7z.exe"
)

IF NOT EXIST "%Seven_Zip%" (
    ECHO [ERREUR] 7z.exe introuvable.
    EXIT /B 3
)

REM ------------------------------------------------------------
REM 4. Verification de la version de 7-Zip
REM ------------------------------------------------------------

CALL :Check_Seven_Zip_Version

IF ERRORLEVEL 1 (
    ECHO.
    ECHO [ERREUR] Verification de 7-Zip echouee.
    EXIT /B 3
)

REM ------------------------------------------------------------
REM 5. Preparation du dossier de destination
REM ------------------------------------------------------------

IF NOT DEFINED Output_Dir (
    SET "Output_Dir=%~dp1Split_Zip"
)

IF NOT EXIST "%Output_Dir%\" (
    MKDIR "%Output_Dir%"
    IF ERRORLEVEL 1 (
        ECHO [ERREUR] Creation du dossier impossible.
        EXIT /B 4
    )
)

FOR %%D IN ("%Output_Dir%") DO SET "Output_Dir=%%~fD"

SET "Archive_Name=%~nx1.7z"
SET "Archive_Path=%Output_Dir%\%Archive_Name%"
SET "First_Volume=%Archive_Path%.001"

REM ------------------------------------------------------------
REM 6. Protection contre les ecrasements
REM ------------------------------------------------------------

IF EXIST "%Archive_Path%" (
    ECHO [ERREUR] Archive deja existante.
    EXIT /B 5
)

IF EXIST "%Archive_Path%.???" (
    ECHO [ERREUR] Des volumes existent deja.
    EXIT /B 5
)

REM ------------------------------------------------------------
REM 7. Creation des volumes
REM ------------------------------------------------------------

ECHO.
ECHO ============================================================
ECHO CREATION DES VOLUMES DE 1 GIO
ECHO ============================================================
ECHO.
ECHO Source      : "%Zip_Source%"
ECHO Destination : "%Output_Dir%"
ECHO Taille      : %Volume_Size% octets
ECHO Unite       : 1 Gio
ECHO Compression : Aucune
ECHO Version 7Z  : %Seven_Zip_Version%
ECHO.

PUSHD "%~dp1"

IF ERRORLEVEL 1 (
    ECHO [ERREUR] Acces au dossier source impossible.
    EXIT /B 6
)

"%Seven_Zip%" a ^
    -t7z ^
    -mx=0 ^
    -v%Volume_Size%b ^
    "%Archive_Path%" ^
    "%~nx1"

SET "Return_Code=%ERRORLEVEL%"

POPD

IF NOT "%Return_Code%"=="0" (
    ECHO.
    ECHO [ERREUR] Creation des volumes echouee.
    EXIT /B %Return_Code%
)

REM ------------------------------------------------------------
REM 8. Verification du premier volume
REM ------------------------------------------------------------

IF NOT EXIST "%First_Volume%" (
    ECHO [ERREUR] Premier volume introuvable.
    EXIT /B 7
)

REM ------------------------------------------------------------
REM 9. Comptage des volumes
REM ------------------------------------------------------------

FOR %%F IN ("%Archive_Path%.???") DO (
    IF EXIST "%%~fF" (
        SET /A Volume_Count+=1 >NUL
    )
)

IF %Volume_Count% EQU 0 (
    ECHO [ERREUR] Aucun volume genere.
    EXIT /B 8
)

IF %Volume_Count% GTR 999 (
    ECHO [ERREUR] Nombre de volumes non pris en charge.
    EXIT /B 9
)

REM ------------------------------------------------------------
REM 10. Verification des tailles exactes
REM ------------------------------------------------------------

ECHO.
ECHO ============================================================
ECHO VERIFICATION DES TAILLES EXACTES
ECHO ============================================================
ECHO.
ECHO Taille attendue : %Volume_Size% octets
ECHO Nombre de volumes : %Volume_Count%
ECHO.

FOR /L %%I IN (1,1,%Volume_Count%) DO (
    CALL :Verify_Volume %%I
)

IF "%Validation_Error%"=="1" (
    ECHO.
    ECHO [ERREUR] Verification des tailles echouee.
    EXIT /B 10
)

REM ------------------------------------------------------------
REM 11. Verification de l'integrite
REM ------------------------------------------------------------

ECHO.
ECHO ============================================================
ECHO VERIFICATION DE L'INTEGRITE
ECHO ============================================================
ECHO.

"%Seven_Zip%" t "%First_Volume%"

IF ERRORLEVEL 1 (
    ECHO [ERREUR] Archive invalide ou corrompue.
    EXIT /B 11
)

REM ------------------------------------------------------------
REM 12. Resultat final
REM ------------------------------------------------------------

ECHO.
ECHO ============================================================
ECHO OPERATION TERMINEE AVEC SUCCES
ECHO ============================================================
ECHO.
ECHO Nombre de volumes : %Volume_Count%
ECHO Taille par volume : %Volume_Size% octets
ECHO Unite             : 1 Gio
ECHO Version 7-Zip     : %Seven_Zip_Version%
ECHO Verification      : OK
ECHO Integrite         : OK
ECHO Destination       : "%Output_Dir%"
ECHO.

ENDLOCAL & EXIT /B 0


REM ============================================================
REM SOUS-ROUTINE : Check_Seven_Zip_Version
REM OBJET       : Verifier la version minimale de 7-Zip
REM RETOUR      : 0 = OK
REM               1 = Executable absent
REM               2 = Execution impossible
REM               3 = Version indetectable
REM               4 = Version non conforme
REM ============================================================

:Check_Seven_Zip_Version
SETLOCAL DISABLEDELAYEDEXPANSION

SET "Local_Version="
SET "Local_Major="
SET "Local_Minor="
SET "Min_Major="
SET "Min_Minor="

REM ------------------------------------------------------------
REM Verification de l'executable
REM ------------------------------------------------------------

IF NOT EXIST "%Seven_Zip%" (
    ECHO [ERREUR] Executable introuvable.
    ENDLOCAL & EXIT /B 1
)

REM ------------------------------------------------------------
REM Verification du fonctionnement
REM ------------------------------------------------------------

"%Seven_Zip%" i >NUL 2>&1

IF ERRORLEVEL 1 (
    ECHO [ERREUR] Impossible d'executer 7z.exe.
    ENDLOCAL & EXIT /B 2
)

REM ------------------------------------------------------------
REM Extraction du numero de version
REM ------------------------------------------------------------

FOR /F "TOKENS=1,2,3" %%A IN ('
    CALL "%Seven_Zip%" i 2^>NUL
') DO (
    IF /I "%%A"=="7-Zip" (
        IF NOT DEFINED Local_Version (
            IF "%%B"=="[64]" (
                SET "Local_Version=%%C"
            ) ELSE (
                SET "Local_Version=%%B"
            )
        )
    )
)

IF NOT DEFINED Local_Version (
    ECHO [ERREUR] Version de 7-Zip indetectable.
    ENDLOCAL & EXIT /B 3
)

REM ------------------------------------------------------------
REM Extraction des versions majeure et mineure
REM ------------------------------------------------------------

FOR /F "TOKENS=1,2 DELIMS=." %%A IN ("%Local_Version%") DO (
    SET "Local_Major=%%A"
    SET "Local_Minor=%%B"
)

FOR /F "TOKENS=1,2 DELIMS=." %%A IN ("%Seven_Zip_Min_Version%") DO (
    SET "Min_Major=%%A"
    SET "Min_Minor=%%B"
)

IF NOT DEFINED Local_Major (
    ECHO [ERREUR] Version majeure indetectable.
    ENDLOCAL & EXIT /B 3
)

IF NOT DEFINED Local_Minor (
    ECHO [ERREUR] Version mineure indetectable.
    ENDLOCAL & EXIT /B 3
)

REM ------------------------------------------------------------
REM Verification du format numerique
REM ------------------------------------------------------------

ECHO(%Local_Major%| FINDSTR /R /X "[0-9][0-9]*" >NUL
IF ERRORLEVEL 1 (
    ECHO [ERREUR] Version majeure invalide.
    ENDLOCAL & EXIT /B 3
)

ECHO(%Local_Minor%| FINDSTR /R /X "[0-9][0-9]*" >NUL
IF ERRORLEVEL 1 (
    ECHO [ERREUR] Version mineure invalide.
    ENDLOCAL & EXIT /B 3
)

REM ------------------------------------------------------------
REM Comparaison des versions
REM ------------------------------------------------------------

ECHO [INFO] Version detectee : %Local_Version%
ECHO [INFO] Version minimale : %Seven_Zip_Min_Version%

IF %Local_Major% LSS %Min_Major% (
    ECHO [ERREUR] Version de 7-Zip trop ancienne.
    ENDLOCAL & EXIT /B 4
)

IF %Local_Major% EQU %Min_Major% (
    IF %Local_Minor% LSS %Min_Minor% (
        ECHO [ERREUR] Version de 7-Zip trop ancienne.
        ENDLOCAL & EXIT /B 4
    )
)

REM ------------------------------------------------------------
REM Validation
REM ------------------------------------------------------------

ECHO [OK] Version de 7-Zip conforme.
ECHO [OK] Executable : "%Seven_Zip%"

ENDLOCAL & SET "Seven_Zip_Version=%Local_Version%" & EXIT /B 0


REM ============================================================
REM SOUS-ROUTINE : Verify_Volume
REM OBJET       : Verifier la taille exacte d'un volume
REM PARAMETRE   : Numero du volume
REM ============================================================

:Verify_Volume
SETLOCAL DISABLEDELAYEDEXPANSION

SET "Volume_Index=00%~1"
SET "Volume_Index=%Volume_Index:~-3%"
SET "Volume_File=%Archive_Path%.%Volume_Index%"

REM ------------------------------------------------------------
REM Verification de l'existence
REM ------------------------------------------------------------

IF NOT EXIST "%Volume_File%" (
    ECHO [ERREUR] Volume manquant : %Volume_Index%
    ENDLOCAL & SET "Validation_Error=1" & EXIT /B 1
)

REM ------------------------------------------------------------
REM Lecture de la taille reelle
REM ------------------------------------------------------------

FOR %%F IN ("%Volume_File%") DO (
    SET "Actual_Size=%%~zF"
)

REM ------------------------------------------------------------
REM Verification des volumes intermediaires
REM ------------------------------------------------------------

IF NOT "%~1"=="%Volume_Count%" (

    IF NOT "%Actual_Size%"=="%Volume_Size%" (
        ECHO [ERREUR] Volume %Volume_Index%
        ECHO          Taille actuelle : %Actual_Size%
        ECHO          Taille attendue : %Volume_Size%
        ENDLOCAL & SET "Validation_Error=1" & EXIT /B 2
    )

    ECHO [OK] Volume %Volume_Index% : %Actual_Size% octets

    ENDLOCAL & EXIT /B 0
)

REM ------------------------------------------------------------
REM Verification du dernier volume
REM ------------------------------------------------------------

IF "%Actual_Size%"=="0" (
    ECHO [ERREUR] Dernier volume vide.
    ENDLOCAL & SET "Validation_Error=1" & EXIT /B 3
)

REM ------------------------------------------------------------
REM Controle de la taille maximale : 1 Gio
REM ------------------------------------------------------------

IF NOT "%Actual_Size:~10,1%"=="" (
    ECHO [ERREUR] Dernier volume trop volumineux.
    ENDLOCAL & SET "Validation_Error=1" & EXIT /B 4
)

REM ------------------------------------------------------------
REM Comparaison lexicographique pour les tailles
REM de 10 chiffres, sans debordement 32 bits
REM ------------------------------------------------------------

IF NOT "%Actual_Size:~9,1%"=="" (

    IF "X%Actual_Size%" GTR "X%Volume_Size%" (
        ECHO [ERREUR] Dernier volume trop volumineux.
        ECHO          Taille actuelle : %Actual_Size%
        ECHO          Taille maximale : %Volume_Size%
        ENDLOCAL & SET "Validation_Error=1" & EXIT /B 5
    )
)

ECHO [OK] Dernier volume %Volume_Index% : %Actual_Size% octets

ENDLOCAL & EXIT /B 0