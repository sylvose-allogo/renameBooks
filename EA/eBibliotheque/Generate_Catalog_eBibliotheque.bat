@ECHO OFF
REM ============================================================================
REM BANNIERE   : Generate_Catalog_eBibliotheque.bat
REM PROJET     : eBibliotheque - Servicegiciel Inc
REM AUTEUR     : Sylvose Allogo - sylvose.allogo@yahoo.com
REM DATE       : 2026-12-19_23-00-00
REM VERSION    : 1.0
REM ----------------------------------------------------------------------------
REM FONCTIONNALITES
REM   Extraction automatique du catalogue Markdown des sous-routines a partir
REM   des blocs REM :Label de eBibliotheque.bat (moteur CSCRIPT :
REM   Generate_Catalog_eBibliotheque.vbs). Produit :
REM     - Tableau des 20 etapes (Step_01 ... Step_20)
REM     - Catalogue complet (Role, Parametres, Ecrit, Appelle, Appele par)
REM     - Sortie UTF-8 synchronisable avec ReadMe.md
REM ----------------------------------------------------------------------------
REM OPTIONS EN LIGNE DE COMMANDE
REM   /ROOT:dossier   Racine du projet (defaut : deux niveaux au-dessus)
REM   /OUT:fichier    Fichier Markdown cible
REM                   (defaut : Root_Dir\EA\eBibliotheque\outputs\eBibliotheque_Catalog.md)
REM   /MODEL:fichier  Modele EA (informatif)
REM   Aide : /?       Affiche l'aide resumee
REM ----------------------------------------------------------------------------
REM CODES DE SORTIE
REM   0 : succes    1 : parametre invalide ou fichier absent    2 : erreur VBS
REM ----------------------------------------------------------------------------
REM JOURNAUX
REM   Severites : [INFO] [WARN] [ERROR] [DEBUG]
REM ----------------------------------------------------------------------------
REM CONVENTION
REM   COMMANDES EN MAJUSCULES - IDENTIFIANTS EN Pascal_Snake_Case
REM   AUCUN POWERSHELL - EXPANSION RETARDEE OFF - FINS DE LIGNE : CRLF
REM ============================================================================
SETLOCAL ENABLEEXTENSIONS DISABLEDELAYEDEXPANSION
CHCP 65001 >NUL

GOTO :Initialize
REM --------------------------------------------------------------------------
REM :Show_Help
REM   Role        : Affiche l'aide et les options en ligne de commande.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucune variable
REM   Ecrit       : aucune variable
REM   Appelle     : aucun
REM   Appele par  : Parse_Arguments
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Show_Help
    ECHO(===============================================================================
    ECHO(  Generate_Catalog_eBibliotheque.bat  v1.0
    ECHO(  Extraction automatique du catalogue des sous-routines (REM : blocs)
    ECHO(  Servicegiciel Inc  -  Sylvose Allogo  -  2026-12-19_23-00-00
    ECHO(===============================================================================
    ECHO(
    ECHO(USAGE
    ECHO(  Generate_Catalog_eBibliotheque.bat [/ROOT:dossier] [/OUT:fichier] [/MODEL:fichier]
    ECHO(
    ECHO(OPTIONS
    ECHO(  /ROOT:dossier   Dossier racine contenant eBibliotheque.bat
    ECHO(  /OUT:fichier    Chemin du fichier Markdown a generer
    ECHO(  /MODEL:fichier  Modele EA (transmis par l'etape 17, informatif)
    ECHO(  /?              Affiche cette aide
    ECHO(
    ECHO(SORTIE
    ECHO(  Fichier Markdown contenant :
    ECHO(    - Tableau des 20 etapes (Step_01 ... Step_20)
    ECHO(    - Catalogue complet de toutes les sous-routines trouvees
    ECHO(    - Champs : Label, Role, Parametres, Ecrit, Appelle, Appele par, Algorithme
    ECHO(
    ECHO(CODES DE SORTIE
    ECHO(  0 succes    1 parametre invalide ou fichier absent    2 extraction impossible
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Initialize
REM   Role        : Initialise les constantes et memorise le dossier du script avant
REM                 tout SHIFT.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucune variable
REM   Ecrit       : Project_Name, Script_Version, Script_Dir, Root_Dir, Catalog_File,
REM                 Model_File
REM   Appelle     : aucun
REM   Appele par  : aucun appel direct
REM   Commandes   : internes uniquement
REM   Retour      : enchaine sur Parse_Arguments
REM --------------------------------------------------------------------------
:Initialize
    SET "Project_Name=eBibliotheque"
    SET "Script_Version=1.0"
    SET "Script_Dir=%~dp0"
    SET "Root_Dir="
    SET "Catalog_File="
    SET "Model_File="

REM --------------------------------------------------------------------------
REM :Parse_Arguments
REM   Role        : Lit les options /ROOT, /OUT, /MODEL et /?.
REM   Parametres  : 1 = argument positionnel
REM   Lit         : aucune variable
REM   Ecrit       : Argument_Text, Root_Dir, Catalog_File, Model_File
REM   Appelle     : Arguments_Done, Show_Help, Parse_Arguments
REM   Appele par  : Parse_Arguments
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0, 1
REM --------------------------------------------------------------------------
:Parse_Arguments
    IF "%~1"=="" GOTO :Arguments_Done
    SET "Argument_Text=%~1"
    SET "Argument_Text=%Argument_Text:"=%"
    IF "%Argument_Text%"=="/?" (
        CALL :Show_Help
        EXIT /B 0
    )
    IF /I "%Argument_Text:~0,6%"=="/ROOT:" (
        SET "Root_Dir=%Argument_Text:~6%"
        SHIFT
        GOTO :Parse_Arguments
    )
    IF /I "%Argument_Text:~0,5%"=="/OUT:" (
        SET "Catalog_File=%Argument_Text:~5%"
        SHIFT
        GOTO :Parse_Arguments
    )
    IF /I "%Argument_Text:~0,7%"=="/MODEL:" (
        SET "Model_File=%Argument_Text:~7%"
        SHIFT
        GOTO :Parse_Arguments
    )
    ECHO [ERROR] Option inconnue : %Argument_Text%
    EXIT /B 1

REM --------------------------------------------------------------------------
REM :Arguments_Done
REM   Role        : Complete les chemins, verifie les fichiers et lance le moteur VBS.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Project_Name, Script_Version, Script_Dir, Root_Dir, Catalog_File
REM   Ecrit       : Root_Dir, Project_Bat, Catalog_File, Catalog_Engine, Cscript_Exe
REM   Appelle     : aucun
REM   Appele par  : Parse_Arguments
REM   Commandes   : CSCRIPT
REM   Retour      : EXIT /B 0, 1, 2
REM --------------------------------------------------------------------------
:Arguments_Done
    SET "EA_Name=EA"
    SET "Outputs_Name=outputs"

    IF NOT DEFINED Root_Dir FOR %%I IN ("%Script_Dir%..\..") DO SET "Root_Dir=%%~fI"
    IF "%Root_Dir:~-1%"=="\" IF NOT "%Root_Dir:~-2,1%"==":" SET "Root_Dir=%Root_Dir:~0,-1%"
    SET "Project_Bat=%Root_Dir%\%Project_Name%.bat"
    IF NOT DEFINED Catalog_File SET "Catalog_File=%Root_Dir%\%EA_Name%\%Project_Name%\%Outputs_Name%\%Project_Name%_Catalog.md"
    SET "Catalog_Engine=%Script_Dir%Generate_Catalog_%Project_Name%.vbs"
    SET "Cscript_Exe=%SystemRoot%\System32\cscript.exe"

    IF NOT EXIST "%Project_Bat%" (
        ECHO [ERROR] Fichier source introuvable : "%Project_Bat%"
        EXIT /B 1
    )
    IF NOT EXIST "%Catalog_Engine%" (
        ECHO [ERROR] Moteur introuvable : "%Catalog_Engine%"
        EXIT /B 1
    )
    "%Cscript_Exe%" //NoLogo "%Catalog_Engine%" /Source:"%Project_Bat%" /Out:"%Catalog_File%" /Version:"%Script_Version%"
    EXIT /B %ERRORLEVEL%
