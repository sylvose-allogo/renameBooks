@ECHO OFF
REM ============================================================================
REM BANNIERE   : eBibliotheque.bat
REM PROJET     : eBibliotheque - Servicegiciel Inc
REM AUTEUR     : Sylvose Allogo - sylvose.allogo@yahoo.com
REM DATE       : 2026-12-19_23-00-00
REM VERSION    : 1.0
REM ----------------------------------------------------------------------------
REM DESCRIPTION
REM   Assainit, normalise, deduplique et controle un dossier de livres
REM   numeriques (Source_Dir), puis classe les fichiers retenus dans la
REM   bibliotheque (Library_Dir) en reproduisant l'arborescence. Tout ce qui est
REM   rejete est deplace en quarantaine (jamais supprime, sauf fichiers vides et
REM   doublons de renommage). CMD / Batch pur, sans PowerShell.
REM ----------------------------------------------------------------------------
REM FONCTIONNALITES (pipeline sequentiel de 20 etapes)
REM   01 Quarantaine des dossiers inaccessibles ou verrouilles (PUSHD echoue)
REM   02 Suppression des fichiers de 0 octet puis des dossiers vides
REM   03 Quarantaine des extensions interdites (Ext_Banned_To_Delete) :
REM      .vtt .srt .rst .lnk .azw3 .url .epub .mobi .lst .num .pat .tmp
REM   04 Quarantaine des dossiers listes dans Util\FoldersUnWanted.txt
REM   05 Quarantaine des fichiers listes dans Util\FilesUnWanted.txt et
REM      Util\BannedDocuments.txt (jokers * ?, prefixe LOG: = audit seul)
REM   06 Renommage des fichiers : caracteres de Util\SpecialCharacters.txt
REM      remplaces par un espace, espaces regroupes, extension repetee dans le
REM      nom retiree, extensions autorisees : .txt .mp4 .pdf .zip (les autres
REM      vont en quarantaine), verrous Office ~$ en quarantaine, collision :
REM      meme contenu = quarantaine, contenu different = suffixe _N
REM   07 Renommage des dossiers (memes regles, comparaison d'arborescences)
REM   08 Second passage de suppression des dossiers vides
REM   09 Quarantaine des dossiers en double (meme arborescence, memes octets)
REM   10 Quarantaine des fichiers en double (taille puis FC /B)
REM   11 Controle d'integrite TXT, MP4, PDF, ZIP (voir /INTEGRITY) :
REM      N1 = Check_File_Integrity_eBibliotheque.vbs en un seul processus
REM      CSCRIPT, repli natif CMD si le VBS est absent ou en echec ;
REM      N2 (mode FULL) = lecture binaire COPY /B + QPDF, FFPROBE, 7-Zip en
REM      parallele. Fichier illisible ou chemin >= 260 car. : conserve [WARN].
REM   12 Liste des fichiers dont le chemin depasse /MAXPATHLEN
REM   13 Liste (et quarantaine selon /LONGPATHACTION) des dossiers a chemin long
REM   14 Inventaire des fichiers dont le nom contient un underscore (_)
REM   15 Inventaire des dossiers dont le nom contient un underscore (_)
REM   16 Generation et execution des suites Unit, Integration, Regression,
REM      Usability et TestSuiteDetailled<Projet>.bat (version-gated, /REAL)
REM   17 Referentiel Enterprise Architect (.eap), documentation (.docx, PNG,
REM      CSV) et catalogue UML via Create_Repo_*.vbs, Create_Doc_*.vbs et
REM      Generate_Catalog_*.bat (version-gated, /REAL, Run_Step_17=0 = off)
REM   18 Deplacement des fichiers retenus vers la bibliotheque et publication
REM      du depot EA, de la documentation, des tests et des resultats
REM      (version-gated, /REAL)
REM   19 Tableaux de bord HTML : index, indicateurs KPI, une page par etape
REM      (version-gated, /REAL)
REM   20 Suppression finale des dossiers vides apres deplacement
REM   Les etapes 16 a 19 ne s'executent que si Script_Version differe de la
REM   version memorisee dans Log\<Projet>_Last_Version.txt (memorisee seulement
REM   en /REAL quand les etapes 16 a 19 ont reussi). Une etape en echec
REM   n'arrete pas le pipeline.
REM ----------------------------------------------------------------------------
REM USAGE : eBibliotheque.bat [MODE] [OPTIONS]
REM   Syntaxe : /option:valeur (guillemets si espaces) ; --purge-* sans valeur.
REM   MODES (un seul a la fois, sinon code 1) :
REM     /REAL        (defaut) applique toutes les operations
REM     /SIMULATION  journalise "[NOT APPLIED ...]" sans rien modifier
REM                  (controle d'integrite HEADER par defaut)
REM     /AUDIT       comme /SIMULATION, pour revue des regles
REM     /TEST        delegue a Test\<Projet>\TestSuiteDetailled<Projet>.bat
REM   AFFICHAGE :
REM     /QUIET       aucune sortie console (le journal reste ecrit)
REM     /REVIEW      /REAL : ouvre dashboard-timestamp.html et liste 10 fichiers
REM     /CP:page     page de codes (defaut 65001 ; le VBS N1 exige 65001)
REM     Option /?    affiche l'aide et quitte (code 0)
REM   DOSSIERS (defaut = sous /ROOT) :
REM     /ROOT        racine du projet (defaut : dossier du script)
REM     /SOURCEDIR   dossier a traiter, jamais une racine de lecteur (Download)
REM     /LIBRARYDIR  bibliotheque finale (Bibliotheque)
REM     /UTILDIR     listes de regles (Util)
REM     /EADIR       dossier Enterprise Architect (EA)
REM     /PROJECTEADIR  dossier EA du projet (EA\<Projet>)
REM     /OUTPUTSDIR  sorties EA (<PROJECTEADIR>\outputs)
REM     /TEMPDIR  /LOGDIR  /DASHBOARDDIR  /QUARANTINEDIR  /TESTDIR
REM     /GENERATEDIR  /RESULTDIR  (Temp, Log, Dashboard, Quarantine, Test,
REM                  Generate, Result)
REM   PREFIXES des dossiers et journaux d'une execution (defaut <Projet>_Xxx_) :
REM     /LIBRARYPREFIX  /LOGPREFIX  /TEMPPREFIX  /DASHBOARDPREFIX
REM     /QUARANTINEPREFIX  /GENERATEPREFIX  /RESULTPREFIX
REM     (non vide, sans \ / :)
REM   RETENTION (jours, entier >= 0, defaut 90) :
REM     /LOGRETENTION  /TEMPRETENTION  /QUARANTINERETENTION  /LIBRARYRETENTION
REM     /PURGEMMDD:MMJJ  debut de la fenetre de purge annuelle (defaut 0101)
REM     /PURGEEND:MMJJ   fin de la fenetre (defaut : debut + 30 j, max 31)
REM     La bibliotheque n'est jamais purgee automatiquement.
REM   PURGE FORCEE (efface les executions precedentes, quel que soit l'age) :
REM     --purge-log  --purge-temp  --purge-quarantine
REM     --purge-library   ATTENTION : efface les livres deja classes
REM   CHEMINS LONGS (etapes 12 et 13) :
REM     /MAXPATHLEN:n   seuil, 100 a 32000 (defaut 255)
REM     /LONGPATHACTION:QUARANTINE ou REPORT (defaut QUARANTINE, /REAL)
REM   INTEGRITE (etape 11) :
REM     /INTEGRITY:STRUCT  en-tete + structure debut/fin (defaut hors simulation)
REM     /INTEGRITY:HEADER  signature d'en-tete seule (defaut en /SIMULATION)
REM     /INTEGRITY:FULL    STRUCT + lecture binaire + outils externes
REM     /INTEGRITY:OFF     etape ignoree
REM ----------------------------------------------------------------------------
REM VARIABLES D'ENVIRONNEMENT (valeur lue si definie avant le lancement)
REM   Chaque dossier et prefixe ci-dessus ; Default_Prefix (defaut : Projet)
REM   Integrite : Integrity_Exts (txt mp4 pdf zip)
REM     Integrity_Use_Qpdf, Integrity_Use_Ffprobe, Integrity_Use_7z (0=off 1=on)
REM     Integrity_Max_Load_Mb (700, 1..2047) taille maxi chargee par le VBS
REM     Integrity_Max_Tool_Mb (500, max 2047) taille maxi pour les outils
REM     Integrity_Max_Read_Mb (50, max 2047) taille maxi lecture COPY /B
REM     Integrity_Slow_Seconds (60) seuil d'alerte [PERF]
REM     Integrity_Max_Workers (1..4, defaut NUMBER_OF_PROCESSORS)
REM     Integrity_Max_Wait_Ticks (600, 1 tick = 1 s) attente des workers
REM     Integrity_Dry_Run (0=reel, 1=simule la quarantaine de l'etape 11)
REM   Documentation EA : Pkg_Functional (Exigences_Et_Metier),
REM     Pkg_Technical (Architecture) - nom ou GUID de paquet
REM   Tests : Run_Tests_In_Step_16 (1=execute les suites, 0=generation seule),
REM     Run_Step_17 (0=desactive l'etape 17), eBibliotheque_Testing (interne)
REM ----------------------------------------------------------------------------
REM FICHIERS DE REGLES (dossier Util) ET SCRIPTS ASSOCIES
REM   FilesUnWanted.txt  FoldersUnWanted.txt  BannedDocuments.txt
REM   SpecialCharacters.txt  ExcludedFolders.txt (dossiers ignores par tous
REM   les traitements)  # = commentaire  LOG: = audit sans quarantaine
REM   EA\<Projet> : Check_File_Integrity_<Projet>.vbs,
REM   Create_Repo_<Projet>.vbs, Create_Doc_<Projet>.vbs,
REM   Generate_Catalog_<Projet>.bat, <Projet>Metadata.ini
REM ----------------------------------------------------------------------------
REM CODES DE SORTIE
REM   0 succes   1 parametre ou dossier invalide   2 journal impossible
REM   3 dossier d'execution impossible   4 erreurs journalisees
REM ----------------------------------------------------------------------------
REM JOURNAUX (dossier Log, un fichier par execution)
REM   Format : YYYY-MM-DD_HH-MM-SS [Profil] [Step NN : Titre] [SEVERITE] msg
REM   Severites : [INFO] [WARN] [ERROR] [DEBUG]
REM   WARN et ERROR ajoutent CAT (CONFIG, PERF, EXCEPTION, DATA, GENERAL),
REM   GRAVITY (CRITICAL, MAJOR, MINOR), ROOT_CAUSE et IMPACT.
REM ----------------------------------------------------------------------------
REM CONVENTION
REM   COMMANDES EN MAJUSCULES - IDENTIFIANTS EN Pascal_Snake_Case
REM   AUCUN CHEMIN CODE EN DUR - AUCUN POWERSHELL - EXPANSION RETARDEE OFF
REM   (activee localement dans les routines qui en ont besoin)
REM   DATES : YYYY-MM-DD_HH-MM-SS - FINS DE LIGNE : CRLF
REM   Chaque routine est precedee d'un en-tete (Role, Parametres, Lit, Ecrit,
REM   Appelle, Appele par, Commandes, Retour) ; aucune routine inutilisee.
REM ----------------------------------------------------------------------------
REM HISTORIQUE
REM   1.0 2026-12-18 : version initiale (pipeline de 20 etapes, suites de tests,
REM       documentation EA, tableaux de bord HTML).
REM ============================================================================
CHCP 65001 >NUL
SETLOCAL ENABLEEXTENSIONS DISABLEDELAYEDEXPANSION

GOTO :Initialize


REM ############################################################################
REM #  HELP BANNER
REM ############################################################################

REM --------------------------------------------------------------------------
REM :Show_Help
REM   Role        : Affiche l'aide resumee en console (option /?).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : aucun
REM   Appelle     : aucun
REM   Appele par  : Parse_Arguments, Help_Exit
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Show_Help
    ECHO(===============================================================================
    ECHO(  e B i b l i o t h e q u e   v%Script_Version% / CMD / Batch, sans PowerShell
    ECHO(  Servicegiciel Inc  -  Sylvose Allogo  -  2026-12-19_23-00-00
    ECHO(===============================================================================
    ECHO(
    ECHO(USAGE
    ECHO(  eBibliotheque.bat [mode] [options]      (options : /nom:valeur)
    ECHO(
    ECHO(MODES (un seul a la fois)
    ECHO(  /REAL (defaut)  /SIMULATION  /AUDIT  /TEST
    ECHO(
    ECHO(AFFICHAGE
    ECHO(  /QUIET  /REVIEW  /CP:page  /?
    ECHO(
    ECHO(DOSSIERS (/option:dossier ; guillemets si espaces)
    ECHO(  /ROOT  /SOURCEDIR  /LIBRARYDIR  /UTILDIR  /EADIR  /PROJECTEADIR
    ECHO(  /OUTPUTSDIR  /TEMPDIR  /LOGDIR  /DASHBOARDDIR  /QUARANTINEDIR
    ECHO(  /TESTDIR  /GENERATEDIR  /RESULTDIR
    ECHO(
    ECHO(PREFIXES (/option:texte)
    ECHO(  /LIBRARYPREFIX  /LOGPREFIX  /TEMPPREFIX  /DASHBOARDPREFIX
    ECHO(  /QUARANTINEPREFIX  /GENERATEPREFIX  /RESULTPREFIX
    ECHO(
    ECHO(RETENTION (jours, defaut 90)
    ECHO(  /LOGRETENTION  /TEMPRETENTION  /QUARANTINERETENTION  /LIBRARYRETENTION
    ECHO(  /PURGEMMDD:MMJJ  /PURGEEND:MMJJ   fenetre de purge annuelle
    ECHO(
    ECHO(PURGE FORCEE (efface les executions precedentes, quel que soit leur age)
    ECHO(  --purge-log  --purge-temp  --purge-quarantine
    ECHO(  --purge-library           ATTENTION : efface les livres deja classes
    ECHO(
    ECHO(CHEMINS LONGS (etapes 12 et 13)
    ECHO(  /MAXPATHLEN:n                      seuil, 100 a 32000 (defaut : 255)
    ECHO(  /LONGPATHACTION:QUARANTINE ou REPORT   dossiers, mode /REAL (defaut : QUARANTINE)
    ECHO(
    ECHO(INTEGRITE (etape 11 ; defaut : HEADER en /SIMULATION, STRUCT sinon)
    ECHO(  /INTEGRITY:STRUCT ou HEADER ou FULL ou OFF
    ECHO(  Variables : Integrity_Use_Qpdf / _Ffprobe / _7z (0=desactive, 1=actif)
    ECHO(    Integrity_Max_Load_Mb (700), Integrity_Max_Tool_Mb (500),
    ECHO(    Integrity_Max_Read_Mb (50)  - maximum 2047 Mo chacune
    ECHO(    Integrity_Slow_Seconds (60), Integrity_Max_Workers (1 a 4),
    ECHO(    Integrity_Max_Wait_Ticks (600), Integrity_Dry_Run (0 ou 1)
    ECHO(
    ECHO(DOCUMENTATION EA ET TESTS (variables d'environnement)
    ECHO(  Pkg_Functional (defaut : Exigences_Et_Metier), Pkg_Technical (Architecture)
    ECHO(  Run_Step_17=0 desactive l'etape 17 ; Run_Tests_In_Step_16=0 : generation seule
    ECHO(
    ECHO(PIPELINE (20 etapes, dans l'ordre d'execution)
    ECHO(  01  Quarantaine des dossiers inaccessibles ou verrouilles (PUSHD echoue)
    ECHO(  02  Suppression des fichiers de 0 octet puis des dossiers vides
    ECHO(  03  Quarantaine des extensions interdites (Ext_Banned_To_Delete)
    ECHO(  04  Quarantaine des dossiers listes dans Util\FoldersUnWanted.txt
    ECHO(  05  Quarantaine des fichiers listes dans FilesUnWanted.txt et BannedDocuments.txt
    ECHO(  06  Renommage des fichiers (SpecialCharacters.txt, extensions, collisions)
    ECHO(  07  Renommage des dossiers (memes regles, comparaison d'arborescences)
    ECHO(  08  Second passage de suppression des dossiers vides
    ECHO(  09  Quarantaine des dossiers en double (meme arborescence, memes octets)
    ECHO(  10  Quarantaine des fichiers en double (taille puis FC /B)
    ECHO(  11  Controle d'integrite TXT, MP4, PDF, ZIP (voir /INTEGRITY)
    ECHO(  12  Liste des fichiers dont le chemin depasse /MAXPATHLEN
    ECHO(  13  Liste (et quarantaine selon /LONGPATHACTION) des dossiers a chemin long
    ECHO(  14  Inventaire des fichiers dont le nom contient un underscore (_)
    ECHO(  15  Inventaire des dossiers dont le nom contient un underscore (_)
    ECHO(  16  Generation et execution des suites Unit, Integration, Regression, Usability, TestSuiteDetailled
    ECHO(  17  Referentiel Enterprise Architect (.eap), documentation (.docx, PNG, CSV) et catalogue UML
    ECHO(  18  Deplacement des fichiers retenus vers la bibliotheque et publication du depot EA
    ECHO(  19  Tableaux de bord HTML : index, indicateurs KPI, une page par etape
    ECHO(  20  Suppression finale des dossiers vides apres deplacement
    ECHO(  Etapes 16 a 19 : uniquement si Script_Version change (voir ReadMe.md)
    ECHO(
    ECHO(CODES DE SORTIE
    ECHO(  0 succes        1 parametre ou dossier invalide     2 journal impossible
    ECHO(  3 dossier d'execution impossible                    4 erreurs journalisees
    ECHO(
    ECHO(Documentation detaillee (pipeline, variables, configuration) : ReadMe.md
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Initialize
REM   Role        : Point d'entree du script (GOTO depuis l'en-tete).
REM                 Initialise les constantes, chemins, compteurs, noms
REM                 d'etapes et passe la main a :Parse_Arguments.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : Project_Name, Root_Dir, Script_Path, Profile,
REM                 Integrity_Mode, Script_Version, Test_Suite_Name,
REM                 Test_Suite_Report_Name, Max_Cmd_Path_Len,
REM                 Long_Path_Action, Ext_Banned_To_Delete,
REM                 Ext_Allowed_To_Retain, Default_Code_Page,
REM                 Default_Purge_Mmdd, Default_Retention_Days, Source_Dir,
REM                 Library_Dir, Util_Dir, EA_Dir, Project_EA_Dir,
REM                 Outputs_Dir, Log_Dir, Temp_Dir,
REM                 Dashboard_Dir, Quarantine_Dir, Test_Dir, Test_Project_Dir,
REM                 Generate_Dir, Result_Dir, Result_Project_Dir,
REM                 Dashboard_Project_Dir, Outputs_DOC_EA_Dir,
REM                 Generate_Project_Dir, Quarantine_Run_Dir, Work_Run_Dir,
REM                 Library_Run_Dir, File_System_Run_Dir, Repo_Run_Dir,
REM                 Doc_Run_Dir, Generate_Run_Dir,
REM                 Result_Run_Dir, Dashboard_Run_Dir, Profile_Given,
REM                 Quiet_Mode, Review_Mode, Code_Page, Log_File, Purge_Mmdd,
REM                 Purge_End_Mmdd, Purge_Library_Force, Purge_Log_Force,
REM                 Purge_Temp_Force, Purge_Quarantine_Force, Step_Tag,
REM                 Short_Scratch_Dir, Max_Scratch_Path_Len, Gate_Failed,
REM                 Error_Count_Dir, Error_Count_File, Quarantine_Count_Dir,
REM                 Quarantine_Count_File, Deleted_Count_Dir,
REM                 Deleted_Count_File, Renamed_Count, Moved_Count,
REM                 Library_Name, Source_Name, Util_Name, EA_Name,
REM                 Outputs_Name, Outputs_DOC_EA_Name, Log_Name, Temp_Name,
REM                 Dashboard_Name, Quarantine_Name, Test_Name, Generate_Name,
REM                 Result_Name, Total_Steps, _Bibliotheque_, _Temp_, _Log_,
REM                 _Test_, _Dashboard_, _Quarantine_, _Documentation_,
REM                 _File_System_, _Repository_, _GENERATE_, _Result_,
REM                 Default_Prefix, Library_Prefix, Log_Prefix, Temp_Prefix,
REM                 File_System_Prefix, Dashboard_Prefix, Quarantine_Prefix,
REM                 Repo_Prefix, Doc_Prefix, Temp_Prefix, Generate_Prefix,
REM                 Result_Prefix, Library_Retention_Days, Log_Retention_Days,
REM                 Temp_Retention_Days, Quarantine_Retention_Days,
REM                 Step_Name_01, Step_Name_02, Step_Name_03, Step_Name_04,
REM                 Step_Name_05, Step_Name_06, Step_Name_07, Step_Name_08,
REM                 Step_Name_09, Step_Name_10, Step_Name_11, Step_Name_12,
REM                 Step_Name_13, Step_Name_14, Step_Name_15, Step_Name_16,
REM                 Step_Name_17, Step_Name_18, Step_Name_19, Step_Name_20,
REM                 Step_Label_01, Step_Label_02, Step_Label_03,
REM                 Step_Label_04, Step_Label_05, Step_Label_06,
REM                 Step_Label_07, Step_Label_08, Step_Label_09,
REM                 Step_Label_10, Step_Label_11, Step_Label_12,
REM                 Step_Label_13, Step_Label_14, Step_Label_15,
REM                 Step_Label_16, Step_Label_17, Step_Label_18,
REM                 Step_Label_19, Step_Label_20
REM   Appelle     : aucun
REM   Appele par  : aucun appel direct
REM   Commandes   : MOVE
REM   Retour      : enchaine sur Parse_Arguments
REM --------------------------------------------------------------------------
:Initialize
    REM Constants
    SET "Project_Name=eBibliotheque"
    SET "Root_Dir=%~dp0."
    SET "Script_Path=%~f0"
    SET "Profile=Real"
    SET "Integrity_Mode="
    SET "Script_Version=1.0"

    REM Noms de la suite de test : le nom du projet est ajoute a la suite
    SET "Test_Suite_Name=TestSuiteDetailled"
    SET "Test_Suite_Report_Name=%Test_Suite_Name%"
    SET "Max_Cmd_Path_Len=255"
    SET "Long_Path_Action=QUARANTINE"
    SET "Ext_Banned_To_Delete=.vtt .srt .rst .lnk .azw3 .url .epub .mobi .lst .num .pat .tmp"
    SET "Ext_Allowed_To_Retain=.txt .mp4 .pdf .zip"
    SET "Default_Code_Page=65001"
    SET "Default_Purge_Mmdd=0101"
    SET "Default_Retention_Days=90"

    REM Paramètres directories
    SET "Source_Dir="
    SET "Library_Dir="
    SET "Util_Dir="
    SET "EA_Dir="
    SET "Project_EA_Dir="
    SET "Outputs_Dir="
    SET "Log_Dir="
    SET "Temp_Dir="
    SET "Dashboard_Dir="
    SET "Quarantine_Dir="
    SET "Test_Dir="
    SET "Test_Project_Dir="
    SET "Generate_Dir="
    SET "Result_Dir="
    SET "Result_Project_Dir="
    SET "Dashboard_Project_Dir="
    SET "Outputs_DOC_EA_Dir="
    SET "Generate_Project_Dir="
    SET "Quarantine_Run_Dir="
    SET "Work_Run_Dir="
    SET "Library_Run_Dir="
    SET "File_System_Run_Dir="
    SET "Repo_Run_Dir="
    SET "Doc_Run_Dir="
    SET "Generate_Run_Dir="
    SET "Result_Run_Dir="
    SET "Dashboard_Run_Dir="
    SET "Profile_Given="
    SET "Quiet_Mode="
    SET "Review_Mode="
    SET "Code_Page=%Default_Code_Page%"

    REM Run state
    SET "Log_File="
    SET "Purge_Mmdd=%Default_Purge_Mmdd%"
    SET "Purge_End_Mmdd="
    SET "Purge_Library_Force="
    SET "Purge_Log_Force="
    SET "Purge_Temp_Force="
    SET "Purge_Quarantine_Force="
    SET "Step_Tag="
    SET "Short_Scratch_Dir="
    SET "Max_Scratch_Path_Len=180"
    SET "Gate_Failed="
    SET "Error_Count_Dir=0"
    SET "Error_Count_File=0"
    SET "Quarantine_Count_Dir=0"
    SET "Quarantine_Count_File=0"
    SET "Deleted_Count_Dir=0"
    SET "Deleted_Count_File=0"
    SET "Renamed_Count=0"
    SET "Moved_Count=0"

    REM Paramètres ajustables
    SET "Library_Name=Bibliotheque"
    SET "Source_Name=Download"
    SET "Util_Name=Util"
    SET "EA_Name=EA"
    SET "Outputs_Name=outputs"
    SET "Outputs_DOC_EA_Name=Documentation_EA_%Project_Name%"
    SET "Log_Name=Log"
    SET "Temp_Name=Temp"
    SET "Dashboard_Name=Dashboard"
    SET "Quarantine_Name=Quarantine"
    SET "Test_Name=Test"
    SET "Generate_Name=Generate"
    SET "Result_Name=Result"
    SET "Total_Steps=20"

    SET "_Bibliotheque_=_Bibliotheque_"
    SET "_Temp_=_Temp_"
    SET "_Log_=_Log_"
    SET "_Test_=_Test_"
    SET "_Dashboard_=_Dashboard_"
    SET "_Quarantine_=_Quarantine_"
    SET "_Documentation_=_Documentation_"
    SET "_File_System_=_File_System_"
    SET "_Repository_=_Repository_"
    SET "_GENERATE_=_GENERATE_"
    SET "_UNIT_=_UNIT_"
    SET "_INTEGRATION_=_INTEGRATION_"
    SET "_REGRESSION_=_REGRESSION_"
    SET "_USABILITY_=_USABILITY_"
    SET "_INTEGRITY_=_INTEGRITY_"
    SET "_SUITE_=_SUITE_"
    SET "_Result_=_Result_"

    REM Variables that the environment may preset
    IF NOT DEFINED Default_Prefix             SET "Default_Prefix=%Project_Name%"
    IF NOT DEFINED Library_Prefix             SET "Library_Prefix=%Default_Prefix%%_Bibliotheque_%"
    IF NOT DEFINED Log_Prefix                 SET "Log_Prefix=%Default_Prefix%%_Log_%"
    IF NOT DEFINED Temp_Prefix                SET "Temp_Prefix=%Default_Prefix%%_Temp_%"
    IF NOT DEFINED Test_Prefix                SET "Test_Prefix=%Default_Prefix%%_Test_%"
    IF NOT DEFINED File_System_Prefix         SET "File_System_Prefix=%Default_Prefix%%_File_System_%"
    IF NOT DEFINED Dashboard_Prefix           SET "Dashboard_Prefix=%Default_Prefix%%_Dashboard_%"
    IF NOT DEFINED Quarantine_Prefix          SET "Quarantine_Prefix=%Default_Prefix%%_Quarantine_%"
    IF NOT DEFINED Repo_Prefix                SET "Repo_Prefix=%Default_Prefix%%_Repository_%"
    IF NOT DEFINED Doc_Prefix                 SET "Doc_Prefix=%Default_Prefix%%_Documentation_%"
    IF NOT DEFINED Result_Prefix              SET "Result_Prefix=%Default_Prefix%%_Result_%"

    IF NOT DEFINED Generate_Testing_Prefix    SET "Generate_Testing_Prefix=%Default_Prefix%%_GENERATE_%"
    IF NOT DEFINED Unit_Testing_Prefix        SET "Unit_Testing_Prefix=%Default_Prefix%%_UNIT_%"
    IF NOT DEFINED Integration_Testing_Prefix SET "Integration_Testing_Prefix=%Default_Prefix%%_INTEGRATION_%"
    IF NOT DEFINED Regression_Testing_Prefix  SET "Regression_Testing_Prefix=%Default_Prefix%%_REGRESSION_%"
    IF NOT DEFINED Usability_Testing_Prefix   SET "Usability_Testing_Prefix=%Default_Prefix%%_USABILITY_%"
    IF NOT DEFINED Integrity_Testing_Prefix   SET "Integrity_Testing_Prefix=%Default_Prefix%%_INTEGRITY_%"
    IF NOT DEFINED Test_Suite_Testing_Prefix  SET "Test_Suite_Testing_Prefix=%Default_Prefix%%_SUITE_%"

    IF NOT DEFINED Library_Retention_Days     SET "Library_Retention_Days=%Default_Retention_Days%"
    IF NOT DEFINED Log_Retention_Days         SET "Log_Retention_Days=%Default_Retention_Days%"
    IF NOT DEFINED Temp_Retention_Days        SET "Temp_Retention_Days=%Default_Retention_Days%"
    IF NOT DEFINED Quarantine_Retention_Days  SET "Quarantine_Retention_Days=%Default_Retention_Days%"

    REM Noms d'étapes (utilises par :Start_Step et les dashboards)
    SET "Step_Name_01=01-Discard inaccessible folders"
    SET "Step_Name_02=02-Clean empty files and folders"
    SET "Step_Name_03=03-Discard banned extensions"
    SET "Step_Name_04=04-Discard unwanted folders"
    SET "Step_Name_05=05-Discard unwanted files"
    SET "Step_Name_06=06-Rename files"
    SET "Step_Name_07=07-Rename folders"
    SET "Step_Name_08=08-Clean empty folders"
    SET "Step_Name_09=09-Discard duplicate folders"
    SET "Step_Name_10=10-Discard duplicate files"
    SET "Step_Name_11=11-Check file integrity"
    SET "Step_Name_12=12-List long file paths"
    SET "Step_Name_13=13-List long folder paths"
    SET "Step_Name_14=14-List all files with underscore"
    SET "Step_Name_15=15-List all folders with underscore"
    SET "Step_Name_16=16-Generation And Updating External Test Files"
    SET "Step_Name_17=17-Generate documentation with Enterprise Architect"
    SET "Step_Name_18=18-Move retained files to the library"
    SET "Step_Name_19=19-Generate and update all dashboards"
    SET "Step_Name_20=20-Clean remaining empty folders"

    REM Labels HTML des pages d'étapes (utilises par :Generate_Step_Page)
    SET "Step_Label_01=Step_01_Discard_Inaccessible_Folders"
    SET "Step_Label_02=Step_02_Clean_Empty_Items"
    SET "Step_Label_03=Step_03_Discard_Banned_Extensions"
    SET "Step_Label_04=Step_04_Discard_Unwanted_Folders"
    SET "Step_Label_05=Step_05_Discard_Unwanted_Files"
    SET "Step_Label_06=Step_06_Rename_Files"
    SET "Step_Label_07=Step_07_Rename_Folders"
    SET "Step_Label_08=Step_08_Clean_Empty_Folders"
    SET "Step_Label_09=Step_09_Discard_Duplicate_Folders"
    SET "Step_Label_10=Step_10_Discard_Duplicate_Files"
    SET "Step_Label_11=Step_11_Check_File_Integrity"
    SET "Step_Label_12=Step_12_List_Long_File_Paths"
    SET "Step_Label_13=Step_13_List_Long_Folder_Paths"
    SET "Step_Label_14=Step_14_List_Files_With_Underscore"
    SET "Step_Label_15=Step_15_List_Folders_With_Underscore"
    SET "Step_Label_16=Step_16_Generation_And_Updating_External_Test_Files"
    SET "Step_Label_17=Step_17_Generate_Documentation_With_Enterprise_Architect"
    SET "Step_Label_18=Step_18_Copy_Retained_Items"
    SET "Step_Label_19=Step_19_Generate_And_Update_All_Dashboards"
    SET "Step_Label_20=Step_20_Clean_Remaining_Empty_Folders"

REM ########################################################################
REM #  COMMAND-LINE PARSING
REM ########################################################################
REM --------------------------------------------------------------------------
REM :Parse_Arguments
REM   Role        : Lit la ligne de commande, une option a la fois.
REM   Parametres  : 1 = argument courant de la ligne de commande (decale par
REM                 SHIFT)
REM   Lit         : aucun
REM   Ecrit       : Argument_Text, New_Profile, Quiet_Mode, Integrity_Mode,
REM                 Review_Mode, Purge_Library_Force, Purge_Log_Force,
REM                 Purge_Temp_Force, Purge_Quarantine_Force, Root_Dir,
REM                 Source_Dir, Library_Dir, Util_Dir, Log_Dir, Temp_Dir,
REM                 Dashboard_Dir, Quarantine_Dir, EA_Dir, Project_EA_Dir,
REM                 Outputs_Dir, Test_Dir, Generate_Dir, Result_Dir,
REM                 Library_Prefix, Log_Prefix, Temp_Prefix, Dashboard_Prefix,
REM                 Quarantine_Prefix, Generate_Prefix,
REM                 Result_Prefix, Purge_Mmdd, Purge_End_Mmdd,
REM                 Library_Retention_Days, Log_Retention_Days,
REM                 Temp_Retention_Days, Quarantine_Retention_Days,
REM                 Long_Path_Action, Max_Cmd_Path_Len, Code_Page
REM   Appelle     : Show_Help, Arguments_Done, Help_Exit, Set_Profile,
REM                 Next_Argument
REM   Appele par  : Next_Argument
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 1; transfert par GOTO Arguments_Done, Help_Exit,
REM                 Set_Profile, Next_Argument
REM --------------------------------------------------------------------------
:Parse_Arguments

    IF "%~1"=="" GOTO :Arguments_Done
    SET "Argument_Text=%~1"
    SET "Argument_Text=%Argument_Text:"=%"
    IF "%Argument_Text%"=="/?" GOTO :Help_Exit
    IF /I "%Argument_Text%"=="/REAL" (SET "New_Profile=Real" & GOTO :Set_Profile)
    IF /I "%Argument_Text%"=="/SIMULATION" (SET "New_Profile=Simulation" & GOTO :Set_Profile)
    IF /I "%Argument_Text%"=="/TEST" (SET "New_Profile=Test" & GOTO :Set_Profile)
    IF /I "%Argument_Text%"=="/AUDIT" (SET "New_Profile=Audit" & GOTO :Set_Profile)
    IF /I "%Argument_Text%"=="/QUIET" (SET "Quiet_Mode=1" & GOTO :Next_Argument)
    IF /I "%Argument_Text%"=="/INTEGRITY:STRUCT" (SET "Integrity_Mode=STRUCT" & GOTO :Next_Argument)
    IF /I "%Argument_Text%"=="/INTEGRITY:HEADER" (SET "Integrity_Mode=HEADER" & GOTO :Next_Argument)
    IF /I "%Argument_Text%"=="/INTEGRITY:FULL" (SET "Integrity_Mode=FULL" & GOTO :Next_Argument)
    IF /I "%Argument_Text%"=="/INTEGRITY:OFF" (SET "Integrity_Mode=OFF" & GOTO :Next_Argument)
    IF /I "%Argument_Text%"=="/REVIEW" (SET "Review_Mode=1" & GOTO :Next_Argument)
    IF /I "%Argument_Text%"=="--purge-library" (SET "Purge_Library_Force=1" & GOTO :Next_Argument)
    IF /I "%Argument_Text%"=="--purge-log" (SET "Purge_Log_Force=1" & GOTO :Next_Argument)
    IF /I "%Argument_Text%"=="--purge-temp" (SET "Purge_Temp_Force=1" & GOTO :Next_Argument)
    IF /I "%Argument_Text%"=="--purge-quarantine" (SET "Purge_Quarantine_Force=1" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,6%"=="/ROOT:" (SET "Root_Dir=%Argument_Text:~6%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,11%"=="/SOURCEDIR:" (SET "Source_Dir=%Argument_Text:~11%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,12%"=="/LIBRARYDIR:" (SET "Library_Dir=%Argument_Text:~12%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,9%"=="/UTILDIR:" (SET "Util_Dir=%Argument_Text:~9%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,8%"=="/LOGDIR:" (SET "Log_Dir=%Argument_Text:~8%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,9%"=="/TEMPDIR:" (SET "Temp_Dir=%Argument_Text:~9%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,14%"=="/DASHBOARDDIR:" (SET "Dashboard_Dir=%Argument_Text:~14%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,15%"=="/QUARANTINEDIR:" (SET "Quarantine_Dir=%Argument_Text:~15%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,7%"=="/EADIR:" (SET "EA_Dir=%Argument_Text:~7%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,14%"=="/PROJECTEADIR:" (SET "Project_EA_Dir=%Argument_Text:~14%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,12%"=="/OUTPUTSDIR:" (SET "Outputs_Dir=%Argument_Text:~12%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,9%"=="/TESTDIR:" (SET "Test_Dir=%Argument_Text:~9%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,13%"=="/GENERATEDIR:" (SET "Generate_Dir=%Argument_Text:~13%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,11%"=="/RESULTDIR:" (SET "Result_Dir=%Argument_Text:~11%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,15%"=="/LIBRARYPREFIX:" (SET "Library_Prefix=%Argument_Text:~15%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,11%"=="/LOGPREFIX:" (SET "Log_Prefix=%Argument_Text:~11%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,12%"=="/TEMPPREFIX:" (SET "Temp_Prefix=%Argument_Text:~12%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,17%"=="/DASHBOARDPREFIX:" (SET "Dashboard_Prefix=%Argument_Text:~17%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,18%"=="/QUARANTINEPREFIX:" (SET "Quarantine_Prefix=%Argument_Text:~18%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,16%"=="/GENERATEPREFIX:" (SET "Generate_Testing_Prefix=%Argument_Text:~16%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,14%"=="/RESULTPREFIX:" (SET "Result_Prefix=%Argument_Text:~14%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,11%"=="/PURGEMMDD:" (SET "Purge_Mmdd=%Argument_Text:~11%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,10%"=="/PURGEEND:" (SET "Purge_End_Mmdd=%Argument_Text:~10%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,18%"=="/LIBRARYRETENTION:" (SET "Library_Retention_Days=%Argument_Text:~18%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,14%"=="/LOGRETENTION:" (SET "Log_Retention_Days=%Argument_Text:~14%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,15%"=="/TEMPRETENTION:" (SET "Temp_Retention_Days=%Argument_Text:~15%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,21%"=="/QUARANTINERETENTION:" (SET "Quarantine_Retention_Days=%Argument_Text:~21%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,16%"=="/LONGPATHACTION:" (SET "Long_Path_Action=%Argument_Text:~16%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,12%"=="/MAXPATHLEN:" (SET "Max_Cmd_Path_Len=%Argument_Text:~12%" & GOTO :Next_Argument)
    IF /I "%Argument_Text:~0,4%"=="/CP:" (SET "Code_Page=%Argument_Text:~4%" & GOTO :Next_Argument)
    ECHO [ERROR] Unknown argument "%Argument_Text%"
    CALL :Show_Help
    EXIT /B 1

REM --------------------------------------------------------------------------
REM :Set_Profile
REM   Role        : Applique le mode demande et refuse deux modes differents.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : New_Profile
REM   Ecrit       : Profile, Profile_Given
REM   Appelle     : Profile_Conflict, Next_Argument
REM   Appele par  : Parse_Arguments
REM   Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
REM                 /TEST (rien n'est modifie hors mode Real)
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO Profile_Conflict, Next_Argument
REM --------------------------------------------------------------------------
:Set_Profile
    IF DEFINED Profile_Given IF NOT "%New_Profile%"=="%Profile%" GOTO :Profile_Conflict
    SET "Profile=%New_Profile%"
    SET "Profile_Given=1"
    GOTO :Next_Argument

REM --------------------------------------------------------------------------
REM :Profile_Conflict
REM   Role        : Signale des modes incompatibles (code 1).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : aucun
REM   Appelle     : aucun
REM   Appele par  : Set_Profile
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 1
REM --------------------------------------------------------------------------
:Profile_Conflict
    ECHO [ERROR] /REAL, /SIMULATION, /TEST and /AUDIT are mutually exclusive
    EXIT /B 1

REM --------------------------------------------------------------------------
REM :Next_Argument
REM   Role        : Passe a l'argument suivant.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : aucun
REM   Appelle     : Parse_Arguments
REM   Appele par  : Parse_Arguments, Set_Profile
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO Parse_Arguments
REM --------------------------------------------------------------------------
:Next_Argument
    SHIFT
    GOTO :Parse_Arguments

REM --------------------------------------------------------------------------
REM :Help_Exit
REM   Role        : Affiche l'aide puis quitte avec le code 0.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : aucun
REM   Appelle     : Show_Help
REM   Appele par  : Parse_Arguments
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Help_Exit
    CALL :Show_Help
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Arguments_Done
REM   Role        : Complete les chemins par défaut et valide prefixes,
REM                 retentions et dates.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Code_Page, Root_Dir, Library_Name, Source_Name, Util_Name,
REM                 EA_Name, Project_Name, Outputs_Name, Outputs_DOC_EA_Name,
REM                 Log_Name, Temp_Name, Dashboard_Name, Quarantine_Name,
REM                 Test_Name, Generate_Name, Result_Name, Purge_End_Mmdd
REM   Ecrit       : Library_Dir, Source_Dir, Util_Dir, EA_Dir, Project_EA_Dir,
REM                 Outputs_Dir, Outputs_DOC_EA_Dir, Log_Dir, Temp_Dir,
REM                 Dashboard_Dir, Dashboard_Project_Dir, Quarantine_Dir,
REM                 Test_Dir, Test_Project_Dir, Generate_Dir,
REM                 Generate_Project_Dir, Result_Dir, Result_Project_Dir,
REM                 Files_Unwanted_File, Folders_Unwanted_File,
REM                 Special_Characters_File, Excluded_Folders_File,
REM                 Banned_Documents_File, Version_File
REM   Appelle     : Normalize_Dir_Path, Validate_Prefix,
REM                 Validate_Retention_Days, Validate_Long_Path_Options,
REM                 Validate_Mmdd
REM   Appele par  : Parse_Arguments
REM   Commandes   : CHCP, MOVE
REM   Retour      : EXIT /B 1; enchaine sur Main
REM --------------------------------------------------------------------------
:Arguments_Done
    CHCP %Code_Page% >NUL 2>&1
    CALL :Normalize_Dir_Path Root_Dir

    REM Valeurs par défaut; les autres surchargeables par variable d'environnement)
    IF NOT DEFINED Library_Dir                          SET "Library_Dir=%Root_Dir%\%Library_Name%"
    IF NOT DEFINED Source_Dir                           SET "Source_Dir=%Root_Dir%\%Source_Name%"
    IF NOT DEFINED Util_Dir                             SET "Util_Dir=%Root_Dir%\%Util_Name%"
    IF NOT DEFINED EA_Dir                               SET "EA_Dir=%Root_Dir%\%EA_Name%"
    IF NOT DEFINED Project_EA_Dir                       SET "Project_EA_Dir=%EA_Dir%\%Project_Name%"
    IF NOT DEFINED Outputs_Dir                          SET "Outputs_Dir=%Project_EA_Dir%\%Outputs_Name%"
    IF NOT DEFINED Outputs_DOC_EA_Dir                   SET "Outputs_DOC_EA_Dir=%Outputs_Dir%\%Outputs_DOC_EA_Name%"
    IF NOT DEFINED Log_Dir                              SET "Log_Dir=%Root_Dir%\%Log_Name%"
    IF NOT DEFINED Temp_Dir                             SET "Temp_Dir=%Root_Dir%\%Temp_Name%"
    IF NOT DEFINED Dashboard_Dir                        SET "Dashboard_Dir=%Root_Dir%\%Dashboard_Name%"
    IF NOT DEFINED Dashboard_Project_Dir                SET "Dashboard_Project_Dir=%Dashboard_Dir%\%Project_Name%"
    IF NOT DEFINED Quarantine_Dir                       SET "Quarantine_Dir=%Root_Dir%\%Quarantine_Name%"
    IF NOT DEFINED Test_Dir                             SET "Test_Dir=%Root_Dir%\%Test_Name%"
    IF NOT DEFINED Test_Project_Dir                     SET "Test_Project_Dir=%Test_Dir%\%Project_Name%"
    IF NOT DEFINED Generate_Dir                         SET "Generate_Dir=%Root_Dir%\%Generate_Name%"
    IF NOT DEFINED Generate_Project_Dir                 SET "Generate_Project_Dir=%Generate_Dir%\%Project_Name%"
    IF NOT DEFINED Result_Dir                           SET "Result_Dir=%Root_Dir%\%Result_Name%"
    IF NOT DEFINED Result_Project_Dir                   SET "Result_Project_Dir=%Result_Dir%\%Project_Name%"

    FOR %%V IN (Library_Dir Source_Dir Util_Dir EA_Dir Project_EA_Dir Outputs_Dir Outputs_DOC_EA_Dir Log_Dir Temp_Dir Dashboard_Dir Dashboard_Project_Dir Quarantine_Dir Test_Dir Test_Project_Dir Generate_Dir Generate_Project_Dir Result_Dir Result_Project_Dir) DO CALL :Normalize_Dir_Path %%V

    SET "Files_Unwanted_File=%Util_Dir%\FilesUnWanted.txt"
    SET "Folders_Unwanted_File=%Util_Dir%\FoldersUnWanted.txt"
    SET "Special_Characters_File=%Util_Dir%\SpecialCharacters.txt"
    SET "Excluded_Folders_File=%Util_Dir%\ExcludedFolders.txt"
    SET "Banned_Documents_File=%Util_Dir%\BannedDocuments.txt"
    SET "Version_File=%Log_Dir%\%Project_Name%_Last_Version.txt"
    REM Reprise de l'ancien nom du fichier de version (defaut corrige le 2026-12-16)
    IF NOT EXIST "%Version_File%" IF EXIST "%Log_Dir%\%Project_Name%_Last_Version%%Run_Timestamp%.txt" MOVE /Y "%Log_Dir%\%Project_Name%_Last_Version%%Run_Timestamp%.txt" "%Version_File%" >NUL 2>&1

    FOR %%V IN (Library_Prefix Log_Prefix Temp_Prefix Dashboard_Prefix Quarantine_Prefix Temp_Prefix Generate_Testing_Prefix Result_Prefix) DO (
        CALL :Validate_Prefix %%V || EXIT /B 1
    )
    FOR %%V IN (Library_Retention_Days Log_Retention_Days Temp_Retention_Days Quarantine_Retention_Days) DO (
        CALL :Validate_Retention_Days %%V || EXIT /B 1
    )
    CALL :Validate_Long_Path_Options || EXIT /B 1
    CALL :Validate_Mmdd Purge_Mmdd || EXIT /B 1
    IF DEFINED Purge_End_Mmdd CALL :Validate_Mmdd Purge_End_Mmdd || EXIT /B 1

REM ########################################################################
REM #  MAIN PROGRAM ENTRYPOINT
REM ########################################################################
REM --------------------------------------------------------------------------
REM :Main
REM   Role        : Orchestration : en mode Test delegue a la suite
REM                 TestSuiteDetailled<Projet>.bat puis quitte ; sinon
REM                 enchaine sur Check_Source.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Profile, Quiet_Mode, Test_Project_Dir,
REM                 Test_Suite_Name, Project_Name, Root_Dir
REM   Ecrit       : Test_Quiet_Arg
REM   Appelle     : Check_Source
REM   Appele par  : aucun appel direct
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 1, %ERRORLEVEL%; transfert par GOTO Check_Source
REM --------------------------------------------------------------------------
:Main
    IF /I NOT "%Profile%"=="Test" GOTO :Check_Source
    SET "Test_Quiet_Arg="
    IF DEFINED Quiet_Mode SET "Test_Quiet_Arg=/QUIET"
    IF NOT EXIST "%Test_Project_Dir%\%Test_Suite_Name%%Project_Name%.bat" (
        ECHO [ERROR] Test suite not found "%Test_Project_Dir%\%Test_Suite_Name%%Project_Name%.bat"
        EXIT /B 1
    )
    CALL "%Test_Project_Dir%\%Test_Suite_Name%%Project_Name%.bat" "/ROOT:%Root_Dir%" %Test_Quiet_Arg%
    EXIT /B %ERRORLEVEL%

REM --------------------------------------------------------------------------
REM :Check_Source
REM   Role        : Prepare l'execution, lance le pipeline et calcule le code
REM                 de sortie.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Source_Dir, Profile, Project_Name, Script_Version,
REM                 Library_Run_Dir, Work_Run_Dir, File_System_Run_Dir,
REM                 Repo_Run_Dir, Doc_Run_Dir, Dashboard_Run_Dir,
REM                 Quarantine_Run_Dir, Generate_Run_Dir,
REM                 Result_Run_Dir, Review_Mode, Error_Count_Dir,
REM                 Error_Count_File, Short_Scratch_Dir
REM   Ecrit       : Log_Msg, Exit_Code
REM   Appelle     : Ensure_Directories, Make_Timestamp, Setup_Logger,
REM                 Prepare_Run_Directories, Prepare_Exclusions,
REM                 String_Length, Log, Log_Blank, Run_Purge_Policies,
REM                 Run_All_Steps, Save_Script_Version, Review_Files,
REM                 Show_Summary
REM   Appele par  : Main
REM   Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
REM                 /TEST (rien n'est modifie hors mode Real)
REM   Commandes   : RD
REM   Retour      : EXIT /B 1, 2, 3, %Exit_Code%
REM --------------------------------------------------------------------------
:Check_Source
    IF "%Source_Dir:~-2%"==":\" (
        ECHO [ERROR] The source directory cannot be a drive root
        EXIT /B 1
    )
    CALL :Ensure_Directories
    IF ERRORLEVEL 1 EXIT /B 1
    CALL :Make_Timestamp Run_Timestamp
    CALL :Setup_Logger
    IF ERRORLEVEL 1 EXIT /B 2
    CALL :Prepare_Run_Directories

    IF ERRORLEVEL 1 EXIT /B 3
    CALL :Prepare_Exclusions
    CALL :String_Length Source_Dir Source_Len

    SET "Log_Msg=[PROFILE] %Profile% - %Project_Name% %Script_Version%"
    CALL :Log
    CALL :Log_Blank

    SET "Log_Msg=[INFO Source] %Source_Dir%"
    CALL :Log
    SET "Log_Msg=[INFO Library run folder] %Library_Run_Dir%"
    CALL :Log
    SET "Log_Msg=[INFO Work run folder] %Work_Run_Dir%"
    CALL :Log
    SET "Log_Msg=[INFO File System run folder] %File_System_Run_Dir%"
    CALL :Log
    SET "Log_Msg=[INFO Repository run folder] %Repo_Run_Dir%"
    CALL :Log
    SET "Log_Msg=[INFO Documentation run folder] %Doc_Run_Dir%"
    CALL :Log
    SET "Log_Msg=[INFO Dashboard run folder] %Dashboard_Run_Dir%"
    CALL :Log
    SET "Log_Msg=[INFO Quarantine run folder] %Quarantine_Run_Dir%"
    CALL :Log
    SET "Log_Msg=[INFO Generate run folder] %Generate_Run_Dir%"
    CALL :Log
    SET "Log_Msg=[INFO Result run folder] %Result_Run_Dir%"
    CALL :Log
    CALL :Log_Blank

    CALL :Run_Purge_Policies
    CALL :Run_All_Steps
    CALL :Save_Script_Version
    IF DEFINED Review_Mode CALL :Review_Files

    SET "Exit_Code=0"
    IF NOT "%Error_Count_Dir%"=="0"  SET "Exit_Code=4"
    IF NOT "%Error_Count_File%"=="0" SET "Exit_Code=4"
    CALL :Show_Summary
    IF DEFINED Short_Scratch_Dir RD /S /Q "%Short_Scratch_Dir%" >NUL 2>&1
    REM Hors mode reel, le dossier de travail temporaire est retire
    IF NOT "%Profile%"=="Real" RD /S /Q "%Work_Run_Dir%" >NUL 2>&1
    EXIT /B %Exit_Code%

REM ########################################################################
REM #  PIPELINE DU PROGRAMME (DISPATCHER), DANS L'ORDRE D'EXECUTION
REM #  (memes libelles que la section FONCTIONNALITES de la banniere et que
REM #  la section PIPELINE de :Show_Help)
REM #
REM #  01  Quarantaine des dossiers inaccessibles ou verrouilles (PUSHD echoue)
REM #  02  Suppression des fichiers de 0 octet puis des dossiers vides
REM #  03  Quarantaine des extensions interdites (Ext_Banned_To_Delete) :
REM #      .vtt .srt .rst .lnk .azw3 .url .epub .mobi .lst .num .pat .tmp
REM #  04  Quarantaine des dossiers listes dans Util\FoldersUnWanted.txt
REM #  05  Quarantaine des fichiers listes dans Util\FilesUnWanted.txt et
REM #      Util\BannedDocuments.txt (jokers * ?, prefixe LOG: = audit seul)
REM #  06  Renommage des fichiers : caracteres de Util\SpecialCharacters.txt
REM #      remplaces par un espace, espaces regroupes, extension repetee dans le
REM #      nom retiree, extensions autorisees : .txt .mp4 .pdf .zip (les autres
REM #      vont en quarantaine), verrous Office ~$ en quarantaine, collision :
REM #      meme contenu = quarantaine, contenu different = suffixe _N
REM #  07  Renommage des dossiers (memes regles, comparaison d'arborescences)
REM #  08  Second passage de suppression des dossiers vides
REM #  09  Quarantaine des dossiers en double (meme arborescence, memes octets)
REM #  10  Quarantaine des fichiers en double (taille puis FC /B)
REM #  11  Controle d'integrite TXT, MP4, PDF, ZIP (voir /INTEGRITY) :
REM #      N1 = Check_File_Integrity_eBibliotheque.vbs en un seul processus
REM #      CSCRIPT, repli natif CMD si le VBS est absent ou en echec ;
REM #      N2 (mode FULL) = lecture binaire COPY /B + QPDF, FFPROBE, 7-Zip en
REM #      parallele. Fichier illisible ou chemin >= 260 car. : conserve [WARN].
REM #  12  Liste des fichiers dont le chemin depasse /MAXPATHLEN
REM #  13  Liste (et quarantaine selon /LONGPATHACTION) des dossiers a chemin long
REM #  14  Inventaire des fichiers dont le nom contient un underscore (_)
REM #  15  Inventaire des dossiers dont le nom contient un underscore (_)
REM #  16  Generation et execution des suites Unit, Integration, Regression,
REM #      Usability et TestSuiteDetailled<Projet>.bat (version-gated, /REAL)
REM #  17  Referentiel Enterprise Architect (.eap), documentation (.docx, PNG,
REM #      CSV) et catalogue UML via Create_Repo_*.vbs, Create_Doc_*.vbs et
REM #      Generate_Catalog_*.bat (version-gated, /REAL, Run_Step_17=0 = off)
REM #  18  Deplacement des fichiers retenus vers la bibliotheque et publication
REM #      du depot EA, de la documentation, des tests et des resultats
REM #      (version-gated, /REAL)
REM #  19  Tableaux de bord HTML : index, indicateurs KPI, une page par etape
REM #      (version-gated, /REAL)
REM #  20  Suppression finale des dossiers vides apres deplacement
REM #
REM --------------------------------------------------------------------------
REM :Run_All_Steps
REM   Role        : Enchaine les 20 étapes par CALL (pas de GOTO). Chaque
REM                 étape appelle :Start_Step (tag de log + reset ERRORLEVEL).
REM                 Une étape qui echoue ne stoppe pas le pipeline : les
REM                 suivantes s'executent. Les étapes 16-19 peuvent etre
REM                 sautees si Script_Version n'a pas change.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : aucun
REM   Appelle     : Step_01_Discard_Inaccessible_Folders,
REM                 Step_02_Clean_Empty_Items,
REM                 Step_03_Discard_Banned_Extensions,
REM                 Step_04_Discard_Unwanted_Folders,
REM                 Step_05_Discard_Unwanted_Files, Step_06_Rename_Files,
REM                 Step_07_Rename_Folders, Step_08_Clean_Empty_Folders,
REM                 Step_09_Discard_Duplicate_Folders,
REM                 Step_10_Discard_Duplicate_Files,
REM                 Step_11_Check_File_Integrity,
REM                 Step_12_List_Long_File_Paths,
REM                 Step_13_List_Long_Folder_Paths,
REM                 Step_14_List_Files_With_Underscore,
REM                 Step_15_List_Folders_With_Underscore,
REM                 Step_16_Generation_And_Updating_External_Test_Files,
REM                 Step_17_Generate_Documentation_With_Enterprise_Architect,
REM                 Step_18_Copy_Retained_Items,
REM                 Step_19_Generate_And_Update_All_Dashboards,
REM                 Step_20_Clean_Remaining_Empty_Folders
REM   Appele par  : Check_Source
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Run_All_Steps
    CALL :Step_01_Discard_Inaccessible_Folders
    CALL :Step_02_Clean_Empty_Items
    CALL :Step_03_Discard_Banned_Extensions
    CALL :Step_04_Discard_Unwanted_Folders
    CALL :Step_05_Discard_Unwanted_Files
    CALL :Step_06_Rename_Files
    CALL :Step_07_Rename_Folders
    CALL :Step_08_Clean_Empty_Folders
    CALL :Step_09_Discard_Duplicate_Folders
    CALL :Step_10_Discard_Duplicate_Files
    CALL :Step_11_Check_File_Integrity
    CALL :Step_12_List_Long_File_Paths
    CALL :Step_13_List_Long_Folder_Paths
    CALL :Step_14_List_Files_With_Underscore
    CALL :Step_15_List_Folders_With_Underscore
    CALL :Step_16_Generation_And_Updating_External_Test_Files
    CALL :Step_17_Generate_Documentation_With_Enterprise_Architect
    CALL :Step_18_Copy_Retained_Items
    CALL :Step_19_Generate_And_Update_All_Dashboards
    CALL :Step_20_Clean_Remaining_Empty_Folders
    EXIT /B 0

REM Logs the skip message when unchanged. Always allows first run (missing Version_File).
REM --------------------------------------------------------------------------
REM :Check_Version_Change
REM   Role        : Controle le gate de version pour les étapes 16, 17, 18 et
REM                 19. Compare Script_Version a la version
REM                 memorisee dans Version_File ; la version n'est memorisee
REM                 qu'en mode Real apres un run dont les etapes 16 a 19 ont
REM                 reussi (Save_Script_Version). EXIT /B 0 = executer l'étape
REM                 (premiere run ou version differente) EXIT /B 1 = sauter
REM                 l'étape (meme version deja enregistree dans Version_File)
REM                 Message de skip journalise avec le numero d'étape courant
REM                 (Step_Num)
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Version_File, Script_Version, Step_Num, Log_Dir
REM   Ecrit       : Last_Version, Log_Msg, Marker_Date, Change_Marker
REM                 (fichier Log_Dir\Changement_de_version_<ancienne>-<nouvelle>.txt
REM                 cree quand la version change)
REM   Appelle     : Log, Make_Timestamp
REM   Appele par  : Step_16_Generation_And_Updating_External_Test_Files,
REM                 Step_17_Generate_Documentation_With_Enterprise_Architect,
REM                 Step_18_Copy_Retained_Items,
REM                 Step_19_Generate_And_Update_All_Dashboards
REM   Commandes   : MD
REM   Retour      : EXIT /B 0, 1
REM --------------------------------------------------------------------------
:Check_Version_Change
    SET "Last_Version="
    IF EXIST "%Version_File%" (
        SET /P Last_Version=<"%Version_File%"
    )
    IF NOT DEFINED Last_Version (
        SET "Log_Msg=[INFO First run or no version file] will execute version-gated steps"
        CALL :Log
        EXIT /B 0
    )
    IF /I "%Last_Version%"=="%Script_Version%" (
        SET "Log_Msg=[INFO Pas de changement de version %Script_Version% donc pas d'exécution de l'étape %Step_Num%]"
        CALL :Log
        EXIT /B 1
    )
    SET "Log_Msg=[INFO Version changed] %Last_Version% -> %Script_Version% - executing step %Step_Num%"
    CALL :Log
    IF NOT EXIST "%Log_Dir%\" MD "%Log_Dir%" >NUL 2>&1
    CALL :Make_Timestamp Marker_Date
    SET "Change_Marker=%Log_Dir%\Changement_de_version_%Last_Version%-%Script_Version%.txt"
    >"%Change_Marker%" ECHO([INFO] Changement de version detecte : %Last_Version% vers %Script_Version%
    >>"%Change_Marker%" ECHO(Date: %Marker_Date%
    >>"%Change_Marker%" ECHO(Ancienne_Version=%Last_Version%
    >>"%Change_Marker%" ECHO(Nouvelle_Version=%Script_Version%
    SET "Log_Msg=[INFO Marker file created] Changement_de_version_%Last_Version%-%Script_Version%.txt"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Save_Script_Version
REM   Role        : Ecrit Script_Version dans Version_File (Log_Dir). Appele
REM                 une fois apres :Run_All_Steps pour figer la version du run
REM                 reussi.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Profile, Gate_Failed, Outputs_Dir, Version_File,
REM                 Script_Version
REM   Ecrit       : Log_Msg
REM   Appelle     : Log
REM   Appele par  : Check_Source
REM   Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
REM                 /TEST (rien n'est modifie hors mode Real)
REM   Commandes   : MD
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Save_Script_Version
    REM Version memorisee seulement en mode Real et si les étapes 16 a 19 ont reussi
    IF NOT "%Profile%"=="Real" EXIT /B 0
    IF DEFINED Gate_Failed (
        SET "Log_Msg=[INFO Version not saved] steps 16-19 will run again - failed: %Gate_Failed%"
        CALL :Log
        EXIT /B 0
    )
    IF NOT EXIST "%Outputs_Dir%\" MD "%Outputs_Dir%" >NUL 2>&1
    > "%Version_File%" ECHO %Script_Version%
    SET "Log_Msg=[INFO Version saved] %Script_Version% -> %Version_File%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_01_Discard_Inaccessible_Folders
REM   Role        : Parcourt recursivement tous les dossiers sous Source_Dir
REM                 et met en quarantaine (Op_Quarantine) ceux qui sont
REM                 inaccessibles, verrouilles ou dont l'acces est refuse
REM                 (PUSHD echoue).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Step_Name_01
REM   Ecrit       : Item_Reason
REM   Appelle     : Start_Step, For_Each_Folder, Log_Blank,
REM                 Check_Folder_Access
REM   Appele par  : Run_All_Steps
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_01_Discard_Inaccessible_Folders
    CALL :Start_Step "%Step_Name_01%"
    SET "Item_Reason=UNABLE TO ACCESS THE FOLDER"
    CALL :For_Each_Folder Check_Folder_Access
    CALL :Log_Blank
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Check_Folder_Access
REM   Role        : Teste l'acces au dossier Item_Path.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path
REM   Ecrit       : aucun
REM   Appelle     : Folder_Inaccessible
REM   Appele par  : Step_01_Discard_Inaccessible_Folders, For_Each_Folder
REM   Commandes   : PUSHD, POPD
REM   Retour      : EXIT /B 0; transfert par GOTO Folder_Inaccessible
REM --------------------------------------------------------------------------
:Check_Folder_Access
    PUSHD "%Item_Path%" >NUL 2>&1
    IF ERRORLEVEL 1 GOTO :Folder_Inaccessible
    POPD
    EXIT /B 0
REM --------------------------------------------------------------------------
REM :Folder_Inaccessible
REM   Role        : Met en quarantaine le dossier inaccessible.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : Item_Reason
REM   Appelle     : Op_Quarantine
REM   Appele par  : Check_Folder_Access
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO Op_Quarantine
REM --------------------------------------------------------------------------
:Folder_Inaccessible
    SET "Item_Reason=INACCESSIBLE OR LOCKED FOLDER"
    GOTO :Op_Quarantine

REM --------------------------------------------------------------------------
REM :Step_02_Clean_Empty_Items
REM   Role        : Supprime d'abord tous les fichiers de taille nulle (0
REM                 octet), puis tous les dossiers vides (y compris ceux
REM                 devenus vides apres la suppression des fichiers).
REM   Detail      : ReadMe.md, section "Etape 02"
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Step_Name_02
REM   Ecrit       : Item_Reason
REM   Appelle     : Start_Step, For_Each_File, For_Each_Folder, Log_Blank,
REM                 Delete_If_Empty_File, Delete_If_Empty_Folder
REM   Appele par  : Run_All_Steps
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_02_Clean_Empty_Items
    CALL :Start_Step "%Step_Name_02%"
    SET "Item_Reason=REMOVE-EMPTY-ITEMS"
    CALL :For_Each_File Delete_If_Empty_File
    SET "Item_Reason=DELETE-EMPTY-ITEMS"
    CALL :For_Each_Folder Delete_If_Empty_Folder
    CALL :Log_Blank
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Delete_If_Empty_File
REM   Role        : Supprime Item_Path si sa taille est nulle.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path
REM   Ecrit       : Item_Reason
REM   Appelle     : Op_Delete
REM   Appele par  : Step_02_Clean_Empty_Items, For_Each_File
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0; transfert par GOTO Op_Delete
REM --------------------------------------------------------------------------
:Delete_If_Empty_File
    FOR %%G IN ("%Item_Path%") DO IF NOT "%%~zG"=="0" EXIT /B 0
    SET "Item_Reason=EMPTY FILE"
    GOTO :Op_Delete

REM --------------------------------------------------------------------------
REM :Delete_If_Empty_Folder
REM   Role        : Supprime Item_Path s'il ne contient rien.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path
REM   Ecrit       : aucun
REM   Appelle     : Op_Delete_Empty_Folder
REM   Appele par  : Step_02_Clean_Empty_Items, Step_08_Clean_Empty_Folders,
REM                 Step_20_Clean_Remaining_Empty_Folders, For_Each_Folder
REM   Commandes   : DIR, FINDSTR
REM   Retour      : EXIT /B 0; transfert par GOTO Op_Delete_Empty_Folder
REM --------------------------------------------------------------------------
:Delete_If_Empty_Folder
    DIR /A /B "%Item_Path%" 2>NUL | FINDSTR "^" >NUL && EXIT /B 0
    GOTO :Op_Delete_Empty_Folder

REM --------------------------------------------------------------------------
REM :Step_03_Discard_Banned_Extensions
REM   Role        : Identifie et met en quarantaine tous les fichiers dont
REM                 l'extension figure dans Ext_Banned_To_Delete (.vtt .srt
REM                 .rst .lnk .azw3 .url .epub .mobi .lst .num .pat .tmp).
REM   Detail      : ReadMe.md, section "Etape 03"
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Step_Name_03
REM   Ecrit       : Item_Reason
REM   Appelle     : Start_Step, For_Each_File, Log_Blank,
REM                 Check_Banned_Extension
REM   Appele par  : Run_All_Steps
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_03_Discard_Banned_Extensions
    CALL :Start_Step "%Step_Name_03%"
    SET "Item_Reason=REJECT-PROHIBITED-FILE-EXTENSIONS REMOVE-FILES-WITH-PROHIBITED-EXTENSIONS"
    CALL :For_Each_File Check_Banned_Extension
    CALL :Log_Blank
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Check_Banned_Extension
REM   Role        : Met le fichier en quarantaine si son extension est
REM                 interdite.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Ext_Banned_To_Delete
REM   Ecrit       : Item_Ext, Is_Banned, Item_Reason
REM   Appelle     : Op_Quarantine
REM   Appele par  : Step_03_Discard_Banned_Extensions, For_Each_File
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0; transfert par GOTO Op_Quarantine
REM --------------------------------------------------------------------------
:Check_Banned_Extension
    FOR %%G IN ("%Item_Path%") DO SET "Item_Ext=%%~xG"
    SET "Is_Banned="
    FOR %%E IN (%Ext_Banned_To_Delete%) DO IF /I "%Item_Ext%"=="%%E" SET "Is_Banned=1"
    IF NOT DEFINED Is_Banned EXIT /B 0
    SET "Item_Reason=BANNED EXTENSION"
    GOTO :Op_Quarantine

REM --------------------------------------------------------------------------
REM :Step_04_Discard_Unwanted_Folders
REM   Role        : Lit Util\FoldersUnWanted.txt et met en quarantaine tout
REM                 dossier dont le nom correspond a une entree (exacte ou
REM                 avec jokers * ?).
REM   Detail      : ReadMe.md, section "Etape 04"
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Step_Name_04, Folders_Unwanted_File
REM   Ecrit       : Item_Reason, Token_File, Unwanted_Kind
REM   Appelle     : Start_Step, Check_Token_File, Run_Unwanted_List, Log_Blank
REM   Appele par  : Run_All_Steps
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_04_Discard_Unwanted_Folders
    CALL :Start_Step "%Step_Name_04%"
    SET "Item_Reason=SKIP_FOLDERS IGNORE_FOLDERS FILTER_FOLDERS REMOVE_FOLDERS"
    SET "Token_File=%Folders_Unwanted_File%"
    CALL :Check_Token_File || EXIT /B 0
    SET "Unwanted_Kind=D"
    CALL :Run_Unwanted_List
    CALL :Log_Blank
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_05_Discard_Unwanted_Files
REM   Role        : Combine FilesUnWanted.txt et BannedDocuments.txt et met en
REM                 quarantaine les fichiers correspondants (ou les journalise
REM                 en audit selon les regles LOG:).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Step_Name_05, File_System_Run_Dir, Files_Unwanted_File,
REM                 Banned_Documents_File
REM   Ecrit       : Item_Reason, Token_File, Log_Msg, Ban_Line, Unwanted_Kind
REM   Appelle     : Start_Step, Log, Append_Banned_Line, Check_Token_File,
REM                 Run_Unwanted_List, Log_Blank
REM   Appele par  : Run_All_Steps
REM   Commandes   : TYPE
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_05_Discard_Unwanted_Files
    CALL :Start_Step "%Step_Name_05%"
    SET "Item_Reason=FILTER-EXCLUDE-DELETE-UNWANTED-FILES"
    REM Merge FilesUnWanted.txt and BannedDocuments.txt into one token list
    SET "Token_File=%File_System_Run_Dir%\Files_And_Banned.lst"
    TYPE NUL >"%Token_File%" 2>NUL
    IF EXIST "%Files_Unwanted_File%" TYPE "%Files_Unwanted_File%" >>"%Token_File%" 2>NUL
    >>"%Token_File%" ECHO.
    IF EXIST "%Banned_Documents_File%" (
        SET "Log_Msg=[INFO BannedDocuments.txt loaded] %Banned_Documents_File%"
        CALL :Log
        FOR /F "usebackq eol=# delims=" %%L IN ("%Banned_Documents_File%") DO (
            SET "Ban_Line=%%L"
            CALL :Append_Banned_Line
        )
    )
    CALL :Check_Token_File || EXIT /B 0
    SET "Unwanted_Kind=F"
    CALL :Run_Unwanted_List
    CALL :Log_Blank
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Run_Unwanted_List
REM   Role        : Traite FilesUnWanted / FoldersUnWanted / BannedDocuments.
REM                 Unwanted_Kind=F : fichiers ; D : dossiers Token_File : une
REM                 entree par ligne ; * ou ? = joker ; prefixe LOG: = audit
REM                 seul Utilise un index nom/chemin pour les motifs exacts
REM                 (rapide) et DIR pour les jokers
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Unwanted_Kind, File_System_Run_Dir, Token_File
REM   Ecrit       : Unwanted_Line
REM   Appelle     : Build_File_List, Build_Folder_List, Build_Name_Index,
REM                 Unwanted_Plain, Unwanted_Wild
REM   Appele par  : Step_04_Discard_Unwanted_Folders,
REM                 Step_05_Discard_Unwanted_Files
REM   Commandes   : FINDSTR
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Run_Unwanted_List
    IF "%Unwanted_Kind%"=="F" (
        CALL :Build_File_List "%File_System_Run_Dir%\Index_Paths.lst"
    ) ELSE (
        CALL :Build_Folder_List "%File_System_Run_Dir%\Index_Paths.lst"
    )
    CALL :Build_Name_Index
    FINDSTR /R /C:"[*?]" "%Token_File%" >"%File_System_Run_Dir%\Tok_Wild.lst" 2>NUL
    FINDSTR /V /R /C:"[*?]" "%Token_File%" >"%File_System_Run_Dir%\Tok_Plain.lst" 2>NUL
    FOR /F "usebackq eol=# delims=" %%P IN ("%File_System_Run_Dir%\Tok_Plain.lst") DO (
        SET "Unwanted_Line=%%P"
        CALL :Unwanted_Plain
    )
    FOR /F "usebackq eol=# delims=" %%P IN ("%File_System_Run_Dir%\Tok_Wild.lst") DO (
        SET "Unwanted_Line=%%P"
        CALL :Unwanted_Wild
    )
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Append_Banned_Line
REM   Role        : Add Ban_Line to Token_File if it is a usable name pattern.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : File_System_Run_Dir, Token_File
REM   Ecrit       : Ban_Line
REM   Appelle     : aucun
REM   Appele par  : Step_05_Discard_Unwanted_Files
REM   Commandes   : FINDSTR
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Append_Banned_Line
    IF NOT DEFINED Ban_Line EXIT /B 0
    SET "Ban_Line=%Ban_Line:"=%"
    IF "%Ban_Line%"=="" EXIT /B 0
    REM Skip pure extension tokens like .txt .mp4 that would match almost everything
    SETLOCAL ENABLEDELAYEDEXPANSION
    >"!File_System_Run_Dir!\Ban_Line.tmp" ECHO(!Ban_Line!
    ENDLOCAL
    FINDSTR /R /C:"^\.[A-Za-z0-9][A-Za-z0-9]*$" "%File_System_Run_Dir%\Ban_Line.tmp" >NUL && EXIT /B 0
    IF "%Ban_Line%"=="~" EXIT /B 0
    IF "%Ban_Line%"=="(1)" EXIT /B 0
    >>"%Token_File%" ECHO(%Ban_Line%
    EXIT /B 0

REM Index_Names.lst and Index_Paths.num have the same line numbers
REM --------------------------------------------------------------------------
REM :Build_Name_Index
REM   Role        : Ecrit Index_Names.lst, aligne ligne a ligne sur
REM                 Index_Paths.lst.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : File_System_Run_Dir
REM   Ecrit       : Item_Path
REM   Appelle     : Append_Name_Index
REM   Appele par  : Run_Unwanted_List
REM   Commandes   : FINDSTR, TYPE
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Build_Name_Index
    FINDSTR /N "^" "%File_System_Run_Dir%\Index_Paths.lst" > "%File_System_Run_Dir%\Index_Paths.num" 2>NUL

    TYPE NUL >"%File_System_Run_Dir%\Index_Names.lst"
    FOR /F "usebackq delims=" %%F IN ("%File_System_Run_Dir%\Index_Paths.lst") DO (
        SET "Item_Path=%%F"
        CALL :Append_Name_Index
    )
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Append_Name_Index
REM   Role        : Ajoute a Index_Names.lst le nom de Item_Path : sans
REM                 extension pour un fichier (Unwanted_Kind=F), complet pour
REM                 un dossier.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Unwanted_Kind, File_System_Run_Dir
REM   Ecrit       : Index_Name
REM   Appelle     : aucun
REM   Appele par  : Build_Name_Index
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Append_Name_Index
    FOR %%G IN ("%Item_Path%") DO (
        IF "%Unwanted_Kind%"=="F" SET "Index_Name=%%~nG"
        IF NOT "%Unwanted_Kind%"=="F" SET "Index_Name=%%~nxG"
    )
    SETLOCAL ENABLEDELAYEDEXPANSION
    >>"!File_System_Run_Dir!\Index_Names.lst" ECHO(!Index_Name!
    ENDLOCAL
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Split_Log_Prefix
REM   Role        : Separe le prefixe LOG: du motif.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Unwanted_Line
REM   Ecrit       : Unwanted_Mode, Unwanted_Pattern
REM   Appelle     : aucun
REM   Appele par  : Unwanted_Plain, Unwanted_Wild
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Split_Log_Prefix
    SET "Unwanted_Mode=Q"
    SET "Unwanted_Pattern=%Unwanted_Line%"
    IF /I NOT "%Unwanted_Line:~0,4%"=="LOG:" EXIT /B 0
    SET "Unwanted_Mode=A"
    SET "Unwanted_Pattern=%Unwanted_Line:~4%"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Unwanted_Plain
REM   Role        : Recherche une entree sans joker dans l'index des noms.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Unwanted_Pattern, Unwanted_Kind, File_System_Run_Dir
REM   Ecrit       : Find_Opt
REM   Appelle     : Split_Log_Prefix, Unwanted_Hit
REM   Appele par  : Run_Unwanted_List
REM   Commandes   : FINDSTR
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Unwanted_Plain
    CALL :Split_Log_Prefix
    IF "%Unwanted_Pattern%"=="" EXIT /B 0
    IF "%Unwanted_Kind%"=="F" (SET "Find_Opt=/N /I /L") ELSE (SET "Find_Opt=/N /I /X /L")
    FINDSTR %Find_Opt% /C:"%Unwanted_Pattern%" "%File_System_Run_Dir%\Index_Names.lst" >"%File_System_Run_Dir%\Hits.lst" 2>NUL
    FOR /F "usebackq tokens=1 delims=:" %%H IN ("%File_System_Run_Dir%\Hits.lst") DO CALL :Unwanted_Hit %%H
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Unwanted_Hit
REM   Role        : Retrouve le chemin correspondant au numero de ligne
REM                 parametre 1.
REM   Parametres  : 1 = numero de ligne trouve dans Index_Names.lst
REM   Lit         : File_System_Run_Dir
REM   Ecrit       : Item_Path
REM   Appelle     : Unwanted_Act
REM   Appele par  : Unwanted_Plain
REM   Commandes   : FINDSTR
REM   Retour      : EXIT /B 0; transfert par GOTO Unwanted_Act
REM --------------------------------------------------------------------------
:Unwanted_Hit
    SET "Item_Path="
    FOR /F "usebackq tokens=1,* delims=:" %%A IN (`FINDSTR /B /L /C:"%~1:" "%File_System_Run_Dir%\Index_Paths.num"`) DO SET "Item_Path=%%B"
    IF NOT DEFINED Item_Path EXIT /B 0
    GOTO :Unwanted_Act

REM --------------------------------------------------------------------------
REM :Unwanted_Wild
REM   Role        : Recherche une entree avec joker.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Unwanted_Pattern, Unwanted_Kind, Source_Dir,
REM                 File_System_Run_Dir
REM   Ecrit       : Dir_Opt, Item_Path
REM   Appelle     : Split_Log_Prefix, Filter_Excluded, Unwanted_Act
REM   Appele par  : Run_Unwanted_List
REM   Commandes   : DIR
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Unwanted_Wild
    CALL :Split_Log_Prefix
    IF "%Unwanted_Pattern%"=="" EXIT /B 0
    IF "%Unwanted_Kind%"=="F" (SET "Dir_Opt=/A-D") ELSE (SET "Dir_Opt=/AD")
    DIR %Dir_Opt% /B /S "%Source_Dir%\%Unwanted_Pattern%" >"%File_System_Run_Dir%\Wild.lst" 2>NUL
    CALL :Filter_Excluded "%File_System_Run_Dir%\Wild.lst"
    FOR /F "usebackq delims=" %%F IN ("%File_System_Run_Dir%\Wild.lst") DO (
        SET "Item_Path=%%F"
        CALL :Unwanted_Act
    )
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Unwanted_Act
REM   Role        : Signale ou met en quarantaine l'element trouve.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Unwanted_Mode, Unwanted_Kind
REM   Ecrit       : Item_Reason
REM   Appelle     : Unwanted_Audit, Op_Quarantine
REM   Appele par  : Unwanted_Hit, Unwanted_Wild
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0; transfert par GOTO Unwanted_Audit,
REM                 Op_Quarantine
REM --------------------------------------------------------------------------
:Unwanted_Act
    IF NOT EXIST "%Item_Path%" EXIT /B 0
    IF "%Unwanted_Mode%"=="A" GOTO :Unwanted_Audit
    SET "Item_Reason=UNWANTED FILE"
    IF "%Unwanted_Kind%"=="D" SET "Item_Reason=UNWANTED FOLDER"
    GOTO :Op_Quarantine

REM --------------------------------------------------------------------------
REM :Unwanted_Audit
REM   Role        : Journalise sans deplacer (prefixe LOG:).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Unwanted_Pattern, Item_Path
REM   Ecrit       : Log_Msg
REM   Appelle     : Log
REM   Appele par  : Unwanted_Act
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Unwanted_Audit
    SET "Log_Msg=[AUDIT UNWANTED: %Unwanted_Pattern%] %Item_Path%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_06_Rename_Files
REM   Role        : Normalise les noms de fichiers : suppression des
REM                 caracteres de SpecialCharacters.txt, collapse des espaces,
REM                 suppression du prefixe ~ (verrou Office), resolution des
REM                 collisions (meme contenu = quarantaine, nom libre =
REM                 renommage).
REM   Detail      : ReadMe.md, section "Etape 06"
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Step_Name_06, Special_Characters_File
REM   Ecrit       : Item_Reason, Token_File
REM   Appelle     : Start_Step, Check_Token_File, Prepare_Special_Tokens,
REM                 For_Each_File, Log_Blank, Rename_One_File,
REM                 Normalize_Extension
REM   Appele par  : Run_All_Steps
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_06_Rename_Files
    CALL :Start_Step "%Step_Name_06%"
    SET "Item_Reason=FILE-RENAMING RENAME-ITEMS RENAME-BOOKS"
    SET "Token_File=%Special_Characters_File%"
    CALL :Check_Token_File || EXIT /B 0
    CALL :Prepare_Special_Tokens
    CALL :For_Each_File Rename_One_File
    CALL :For_Each_File Normalize_Extension
    CALL :Log_Blank
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Rename_One_File
REM   Role        : Traite le renommage d'un fichier.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Is_Duplicate
REM   Ecrit       : Target_Dir, Item_Name, Clean_Value, Old_Name, Ext_Name,
REM                 Item_Reason
REM   Appelle     : Find_Identical_Sibling_File, Rename_File_Clean,
REM                 Rename_File_Lock, Op_Quarantine
REM   Appele par  : Step_06_Rename_Files, For_Each_File
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO Rename_File_Clean, Rename_File_Lock,
REM                 Op_Quarantine
REM --------------------------------------------------------------------------
:Rename_One_File
    FOR %%G IN ("%Item_Path%") DO (
        SET "Target_Dir=%%~dpG"
        SET "Item_Name=%%~nxG"
        SET "Clean_Value=%%~nG"
        SET "Old_Name=%%~nG"
        SET "Ext_Name=%%~xG"
    )
    SET "Target_Dir=%Target_Dir:~0,-1%"
    IF NOT "%Item_Name:~0,1%"=="~" GOTO :Rename_File_Clean
    IF "%Item_Name:~0,2%"=="~$" GOTO :Rename_File_Lock
    CALL :Find_Identical_Sibling_File
    IF NOT DEFINED Is_Duplicate GOTO :Rename_File_Clean
    SET "Item_Reason=DUPLICATE FILE"
    GOTO :Op_Quarantine

REM --------------------------------------------------------------------------
REM :Rename_File_Lock
REM   Role        : Met en quarantaine un verrou Office (~$).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : Item_Reason
REM   Appelle     : Op_Quarantine
REM   Appele par  : Rename_One_File
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO Op_Quarantine
REM --------------------------------------------------------------------------
:Rename_File_Lock
    SET "Item_Reason=OFFICE LOCK FILE"
    GOTO :Op_Quarantine

REM --------------------------------------------------------------------------
REM :Rename_File_Clean
REM   Role        : Nettoie le nom et renomme sans ecraser.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Clean_Value, Old_Name, Same_Content, Profile, Item_Path,
REM                 Final_Name
REM   Ecrit       : Base_Name, Renamed_Count, Log_Msg
REM   Appelle     : Clean_Name, Resolve_Collision, Log, Rename_File_Duplicate,
REM                 Rename_File_Simulated, Rename_File_Failed
REM   Appele par  : Rename_One_File
REM   Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
REM                 /TEST (rien n'est modifie hors mode Real)
REM   Commandes   : REN
REM   Retour      : EXIT /B 0; transfert par GOTO Rename_File_Duplicate,
REM                 Rename_File_Simulated, Rename_File_Failed
REM --------------------------------------------------------------------------
:Rename_File_Clean
    CALL :Clean_Name
    IF NOT DEFINED Clean_Value EXIT /B 0
    IF /I "%Clean_Value%"=="%Old_Name%" EXIT /B 0
    SET "Base_Name=%Clean_Value%"
    CALL :Resolve_Collision
    IF DEFINED Same_Content GOTO :Rename_File_Duplicate
    IF NOT "%Profile%"=="Real" GOTO :Rename_File_Simulated
    REN "%Item_Path%" "%Final_Name%" >NUL 2>&1
    IF ERRORLEVEL 1 GOTO :Rename_File_Failed
    SET /A "Renamed_Count+=1"
    SET "Log_Msg=[RENAMED FILE] %Item_Path% -> %Final_Name%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Rename_File_Duplicate
REM   Role        : Met en quarantaine un fichier identique a la cible.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : Item_Reason
REM   Appelle     : Op_Quarantine
REM   Appele par  : Rename_File_Clean
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO Op_Quarantine
REM --------------------------------------------------------------------------
:Rename_File_Duplicate
    SET "Item_Reason=DUPLICATE FILE"
    GOTO :Op_Quarantine

REM --------------------------------------------------------------------------
REM :Rename_File_Simulated
REM   Role        : Journalise le renommage non applique.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Final_Name
REM   Ecrit       : Log_Msg
REM   Appelle     : Log
REM   Appele par  : Rename_File_Clean
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Rename_File_Simulated
    SET "Log_Msg=[NOT APPLIED RENAME FILE] %Item_Path% -> %Final_Name%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Rename_File_Failed
REM   Role        : Met en quarantaine un fichier impossible a renommer.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : Item_Reason
REM   Appelle     : Op_Quarantine
REM   Appele par  : Rename_File_Clean, Normalize_Extension_Rename
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO Op_Quarantine
REM --------------------------------------------------------------------------
:Rename_File_Failed
    SET "Item_Reason=RENAME FAILED"
    GOTO :Op_Quarantine

REM Is_Duplicate=1 when another file of Target_Dir has the same bytes as Item_Path
REM --------------------------------------------------------------------------
REM :Find_Identical_Sibling_File
REM   Role        : Is_Duplicate=1 si un voisin a les memes octets.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Target_Dir
REM   Ecrit       : Is_Duplicate, Item_Size
REM   Appelle     : Compare_Sibling_File
REM   Appele par  : Rename_One_File
REM   Commandes   : DIR
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Find_Identical_Sibling_File
    SET "Is_Duplicate="
    FOR %%G IN ("%Item_Path%") DO SET "Item_Size=%%~zG"
    FOR /F "usebackq delims=" %%S IN (`DIR /A-D /B "%Target_Dir%" 2^>NUL`) DO CALL :Compare_Sibling_File "%Target_Dir%\%%S"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Compare_Sibling_File
REM   Role        : Compare un voisin (parametre 1) avec Item_Path.
REM   Parametres  : 1 = chemin complet du fichier voisin a comparer
REM   Lit         : Item_Path, Item_Size
REM   Ecrit       : Is_Duplicate
REM   Appelle     : aucun
REM   Appele par  : Find_Identical_Sibling_File
REM   Commandes   : FC
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Compare_Sibling_File
    IF DEFINED Is_Duplicate EXIT /B 0
    IF /I "%~1"=="%Item_Path%" EXIT /B 0
    IF NOT "%~z1"=="%Item_Size%" EXIT /B 0
    FC /B "%Item_Path%" "%~1" >NUL 2>&1 && SET "Is_Duplicate=1"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Normalize_Extension
REM   Role        : Refuse les extensions non permises et retire l'extension
REM                 repetee dans le nom.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Ext_Allowed_To_Retain, Clean_Value, Token_Text,
REM                 Target_Dir
REM   Ecrit       : Target_Dir, Old_Name, Item_Ext, Is_Allowed, Token_Text,
REM                 Clean_Value, New_Name, Target_File, Source_File,
REM                 Item_Reason
REM   Appelle     : Strip_Token, Normalize_Extension_Rejected,
REM                 Normalize_Extension_No_Name, Normalize_Extension_Rename,
REM                 Normalize_Extension_Blocked,
REM                 Normalize_Extension_Collision, Op_Delete
REM   Appele par  : Step_06_Rename_Files, For_Each_File
REM   Commandes   : FC
REM   Retour      : EXIT /B 0; transfert par GOTO
REM                 Normalize_Extension_Rejected, Normalize_Extension_No_Name,
REM                 Normalize_Extension_Rename, Normalize_Extension_Blocked,
REM                 Normalize_Extension_Collision, Op_Delete
REM --------------------------------------------------------------------------
:Normalize_Extension
    FOR %%G IN ("%Item_Path%") DO (
        SET "Target_Dir=%%~dpG"
        SET "Old_Name=%%~nG"
        SET "Item_Ext=%%~xG"
    )
    SET "Is_Allowed="
    FOR %%E IN (%Ext_Allowed_To_Retain%) DO IF /I "%Item_Ext%"=="%%E" SET "Is_Allowed=1"
    IF NOT DEFINED Is_Allowed GOTO :Normalize_Extension_Rejected
    IF NOT DEFINED Old_Name EXIT /B 0
    SET "Token_Text=%Item_Ext%"
    SET "Clean_Value=%Old_Name%"
    CALL :Strip_Token
    IF NOT DEFINED Clean_Value GOTO :Normalize_Extension_No_Name
    IF "%Clean_Value%"=="%Old_Name%" EXIT /B 0
    SET "New_Name=%Clean_Value%%Token_Text%"
    SET "Target_File=%Item_Path%"
    SET "Source_File=%Target_Dir%%Clean_Value%%Token_Text%"
    IF NOT EXIST "%Source_File%" GOTO :Normalize_Extension_Rename
    IF EXIST "%Source_File%\" GOTO :Normalize_Extension_Blocked
    FC /B "%Target_File%" "%Source_File%" >NUL 2>&1
    REM 0 = identical, 1 = different, 2 = comparison impossible
    IF ERRORLEVEL 2 GOTO :Normalize_Extension_Blocked
    IF ERRORLEVEL 1 GOTO :Normalize_Extension_Collision
    SET "Item_Reason=DUPLICATE FILE"
    GOTO :Op_Delete

REM --------------------------------------------------------------------------
REM :Normalize_Extension_Collision
REM   Role        : Meme nom, contenu different : quarantaine du fichier en
REM                 place.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Source_File, Target_File, Profile
REM   Ecrit       : Item_Path, Item_Reason
REM   Appelle     : Op_Quarantine
REM   Appele par  : Normalize_Extension
REM   Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
REM                 /TEST (rien n'est modifie hors mode Real)
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0; enchaine sur Normalize_Extension_Rename
REM --------------------------------------------------------------------------
:Normalize_Extension_Collision
    SET "Item_Path=%Source_File%"
    SET "Item_Reason=SAME NAME, DIFFERENT CONTENT"
    CALL :Op_Quarantine
    SET "Item_Path=%Target_File%"
    REM Source_File still there : the quarantine failed, Target_File keeps its name
    IF "%Profile%"=="Real" IF EXIST "%Source_File%" EXIT /B 0

REM --------------------------------------------------------------------------
REM :Normalize_Extension_Rename
REM   Role        : Applique le nom sans extension repetee.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Profile, Item_Path, New_Name
REM   Ecrit       : Renamed_Count, Log_Msg
REM   Appelle     : Log, Normalize_Extension_Simulated, Rename_File_Failed
REM   Appele par  : Normalize_Extension
REM   Commandes   : REN
REM   Retour      : EXIT /B 0; transfert par GOTO
REM                 Normalize_Extension_Simulated, Rename_File_Failed
REM --------------------------------------------------------------------------
:Normalize_Extension_Rename
    IF NOT "%Profile%"=="Real" GOTO :Normalize_Extension_Simulated
    REN "%Item_Path%" "%New_Name%" >NUL 2>&1
    IF ERRORLEVEL 1 GOTO :Rename_File_Failed
    SET /A "Renamed_Count+=1"
    SET "Log_Msg=[RENAMED FILE] %Item_Path% -> %New_Name%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Normalize_Extension_Simulated
REM   Role        : Journalise le renommage non applique.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, New_Name
REM   Ecrit       : Log_Msg
REM   Appelle     : Log
REM   Appele par  : Normalize_Extension_Rename
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Normalize_Extension_Simulated
    SET "Log_Msg=[NOT APPLIED RENAME FILE] %Item_Path% -> %New_Name%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Normalize_Extension_Rejected
REM   Role        : Met en quarantaine une extension non permise.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : Item_Reason
REM   Appelle     : Op_Quarantine
REM   Appele par  : Normalize_Extension
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO Op_Quarantine
REM --------------------------------------------------------------------------
:Normalize_Extension_Rejected
    SET "Item_Reason=EXTENSION NOT ALLOWED"
    GOTO :Op_Quarantine

REM --------------------------------------------------------------------------
REM :Normalize_Extension_No_Name
REM   Role        : Conserve un nom fait uniquement de l'extension.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path
REM   Ecrit       : Log_Msg
REM   Appelle     : Log
REM   Appele par  : Normalize_Extension
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Normalize_Extension_No_Name
    SET "Log_Msg=[INFO Name made only of the extension, file kept as is] %Item_Path%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Normalize_Extension_Blocked
REM   Role        : Journalise une collision impossible a comparer.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : Item_Reason, Item_Is_Dir
REM   Appelle     : Op_Failed
REM   Appele par  : Normalize_Extension
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO Op_Failed
REM --------------------------------------------------------------------------
:Normalize_Extension_Blocked
    SET "Item_Reason=NAME COLLISION NOT COMPARABLE"
    SET "Item_Is_Dir="
    GOTO :Op_Failed

REM Removes Token_Text (not case sensitive) from Clean_Value, then tidies the spaces.
REM Clean_Value is left unchanged when it does not contain Token_Text.
REM --------------------------------------------------------------------------
REM :Strip_Token
REM   Role        : Retire Token_Text de Clean_Value puis regroupe les
REM                 espaces.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Token_Text, Clean_Value
REM   Ecrit       : Work_Name
REM   Appelle     : Collapse_Spaces
REM   Appele par  : Normalize_Extension
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0; transfert par GOTO Collapse_Spaces
REM --------------------------------------------------------------------------
:Strip_Token
    SETLOCAL ENABLEDELAYEDEXPANSION
    SET "Work_Name=!Clean_Value:%Token_Text%=!"
    IF "!Work_Name!"=="!Clean_Value!" (ENDLOCAL & EXIT /B 0)
    GOTO :Collapse_Spaces

REM --------------------------------------------------------------------------
REM :Step_07_Rename_Folders
REM   Role        : Applique les memes regles de nettoyage de noms que Step_06
REM                 aux dossiers (SpecialCharacters, espaces, collisions).
REM   Detail      : ReadMe.md, section "Etape 07"
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Step_Name_07, Special_Characters_File
REM   Ecrit       : Item_Reason, Token_File
REM   Appelle     : Start_Step, Check_Token_File, Prepare_Special_Tokens,
REM                 For_Each_Folder, Log_Blank, Rename_One_Folder
REM   Appele par  : Run_All_Steps
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_07_Rename_Folders
    CALL :Start_Step "%Step_Name_07%"
    SET "Item_Reason=FOLDER-RENAMING-RENAME-DIRECTORIES-DIRECTORY-RENAMING"
    SET "Token_File=%Special_Characters_File%"
    CALL :Check_Token_File || EXIT /B 0
    CALL :Prepare_Special_Tokens
    CALL :For_Each_Folder Rename_One_Folder
    CALL :Log_Blank
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Rename_One_Folder
REM   Role        : Traite le renommage d'un dossier.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path
REM   Ecrit       : Target_Dir, Item_Name, Is_Duplicate, Dir_A, Dir_B,
REM                 Item_Reason
REM   Appelle     : Compare_Folders, Rename_Folder_Clean, Op_Quarantine
REM   Appele par  : Step_07_Rename_Folders, For_Each_Folder
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO Rename_Folder_Clean, Op_Quarantine
REM --------------------------------------------------------------------------
:Rename_One_Folder
    FOR %%G IN ("%Item_Path%") DO (
        SET "Target_Dir=%%~dpG"
        SET "Item_Name=%%~nxG"
    )
    SET "Target_Dir=%Target_Dir:~0,-1%"
    IF NOT "%Item_Name:~0,1%"=="~" GOTO :Rename_Folder_Clean
    SET "Is_Duplicate="
    SET "Dir_A=%Item_Path%"
    FOR /D %%S IN ("%Target_Dir%\*") DO (
        SET "Dir_B=%%~fS"
        IF NOT DEFINED Is_Duplicate CALL :Compare_Folders
    )
    IF NOT DEFINED Is_Duplicate GOTO :Rename_Folder_Clean
    SET "Item_Reason=DUPLICATE FOLDER"
    GOTO :Op_Quarantine

REM --------------------------------------------------------------------------
REM :Rename_Folder_Clean
REM   Role        : Nettoie le nom du dossier et renomme sans ecraser.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Name, Same_Content, Profile, Item_Path, Final_Name
REM   Ecrit       : Clean_Value, Base_Name, Ext_Name, Compare_Dirs,
REM                 Renamed_Count, Log_Msg
REM   Appelle     : Clean_Name, Resolve_Collision, Log,
REM                 Rename_Folder_Duplicate, Rename_Folder_Simulated,
REM                 Rename_Folder_Failed
REM   Appele par  : Rename_One_Folder
REM   Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
REM                 /TEST (rien n'est modifie hors mode Real)
REM   Commandes   : REN
REM   Retour      : EXIT /B 0; transfert par GOTO Rename_Folder_Duplicate,
REM                 Rename_Folder_Simulated, Rename_Folder_Failed
REM --------------------------------------------------------------------------
:Rename_Folder_Clean
    SET "Clean_Value=%Item_Name%"
    CALL :Clean_Name
    IF NOT DEFINED Clean_Value EXIT /B 0
    IF /I "%Clean_Value%"=="%Item_Name%" EXIT /B 0
    SET "Base_Name=%Clean_Value%"
    SET "Ext_Name="
    SET "Compare_Dirs=1"
    CALL :Resolve_Collision
    SET "Compare_Dirs="
    IF DEFINED Same_Content GOTO :Rename_Folder_Duplicate
    IF NOT "%Profile%"=="Real" GOTO :Rename_Folder_Simulated
    REN "%Item_Path%" "%Final_Name%" >NUL 2>&1
    IF ERRORLEVEL 1 GOTO :Rename_Folder_Failed
    SET /A "Renamed_Count+=1"
    SET "Log_Msg=[RENAMED FOLDER] %Item_Path% -> %Final_Name%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Rename_Folder_Duplicate
REM   Role        : Met en quarantaine un dossier identique a la cible.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : Item_Reason
REM   Appelle     : Op_Quarantine
REM   Appele par  : Rename_Folder_Clean
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO Op_Quarantine
REM --------------------------------------------------------------------------
:Rename_Folder_Duplicate
    SET "Item_Reason=DUPLICATE FOLDER"
    GOTO :Op_Quarantine

REM --------------------------------------------------------------------------
REM :Rename_Folder_Simulated
REM   Role        : Journalise le renommage non applique.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Final_Name
REM   Ecrit       : Log_Msg
REM   Appelle     : Log
REM   Appele par  : Rename_Folder_Clean
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Rename_Folder_Simulated
    SET "Log_Msg=[NOT APPLIED RENAME FOLDER] %Item_Path% -> %Final_Name%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Rename_Folder_Failed
REM   Role        : Met en quarantaine un dossier impossible a renommer.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : Item_Reason
REM   Appelle     : Op_Quarantine
REM   Appele par  : Rename_Folder_Clean
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO Op_Quarantine
REM --------------------------------------------------------------------------
:Rename_Folder_Failed
    SET "Item_Reason=RENAME FAILED"
    GOTO :Op_Quarantine

REM --------------------------------------------------------------------------
REM :Step_08_Clean_Empty_Folders
REM   Role        : Second passage de suppression des dossiers vides apres les
REM                 renommages et quarantaines des etapes 06-07.
REM   Detail      : ReadMe.md, section "Etape 08"
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Step_Name_08
REM   Ecrit       : Item_Reason
REM   Appelle     : Start_Step, For_Each_Folder, Log_Blank,
REM                 Delete_If_Empty_Folder
REM   Appele par  : Run_All_Steps
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_08_Clean_Empty_Folders
    CALL :Start_Step "%Step_Name_08%"
    SET "Item_Reason=DELETE-EMPTY-FOLDERS CLEAN-EMPTY-FOLDERS PURGE-EMPTY-FOLDERS"
    CALL :For_Each_Folder Delete_If_Empty_Folder
    CALL :Log_Blank
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_09_Discard_Duplicate_Folders
REM   Role        : Detecte les dossiers dont la signature (structure + noms +
REM                 tailles des fichiers enfants) est identique et met les
REM                 doublons en quarantaine.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Step_Name_09, File_System_Run_Dir
REM   Ecrit       : Item_Reason, Signature_Files, Signature_Dirs, Item_Path
REM   Appelle     : Start_Step, For_Each_Folder, Check_Duplicate_Folder,
REM                 Log_Blank, Add_Folder_Signature
REM   Appele par  : Run_All_Steps
REM   Commandes   : DEL, SORT
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_09_Discard_Duplicate_Folders
    CALL :Start_Step "%Step_Name_09%"
    SET "Item_Reason=DETECT-EXCLUDE-DELETE-DUPLICATE-FOLDERS"
    IF EXIST "%File_System_Run_Dir%\Folder_Sigs.lst" DEL /F /Q "%File_System_Run_Dir%\Folder_Sigs.lst"
    IF EXIST "%File_System_Run_Dir%\Folder_Kept.lst" DEL /F /Q "%File_System_Run_Dir%\Folder_Kept.lst"
    CALL :For_Each_Folder Add_Folder_Signature
    IF NOT EXIST "%File_System_Run_Dir%\Folder_Sigs.lst" EXIT /B 0
    SORT "%File_System_Run_Dir%\Folder_Sigs.lst" /O "%File_System_Run_Dir%\Folder_Sigs.srt"
    FOR /F "usebackq tokens=1,2,3,4,* delims=|" %%A IN ("%File_System_Run_Dir%\Folder_Sigs.srt") DO (
        SET "Signature_Files=%%C"
        SET "Signature_Dirs=%%D"
        SET "Item_Path=%%E"
        CALL :Check_Duplicate_Folder
    )
    CALL :Log_Blank
    EXIT /B 0

REM Line format: depth/tilde flag/file count/folder count/path (folders without any file are skipped)
REM --------------------------------------------------------------------------
REM :Add_Folder_Signature
REM   Role        : Ajoute profondeur, tilde et compteurs du dossier a la
REM                 liste.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Depth_Val, File_System_Run_Dir
REM   Ecrit       : Count_Files, Count_Dirs, Depth_Pad, Tilde_Flag, Item_Name
REM   Appelle     : Path_Depth
REM   Appele par  : Step_09_Discard_Duplicate_Folders, For_Each_Folder
REM   Commandes   : DIR, FIND
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Add_Folder_Signature
    SET "Count_Files=0"
    SET "Count_Dirs=0"
    FOR /F %%C IN ('DIR /A-D /B /S "%Item_Path%" 2^>NUL ^| FIND /C /V ""') DO SET "Count_Files=%%C"
    IF "%Count_Files%"=="0" EXIT /B 0
    FOR /F %%C IN ('DIR /AD /B /S "%Item_Path%" 2^>NUL ^| FIND /C /V ""') DO SET "Count_Dirs=%%C"
    CALL :Path_Depth Item_Path Depth_Val
    SET "Depth_Pad=000%Depth_Val%"
    SET "Count_Files=0000000%Count_Files%"
    SET "Count_Dirs=0000000%Count_Dirs%"
    SET "Tilde_Flag=0"
    FOR %%G IN ("%Item_Path%") DO SET "Item_Name=%%~nxG"
    IF "%Item_Name:~0,1%"=="~" SET "Tilde_Flag=1"
    SETLOCAL ENABLEDELAYEDEXPANSION
    >>"!File_System_Run_Dir!\Folder_Sigs.lst" ECHO(!Depth_Pad:~-3!^|!Tilde_Flag!^|!Count_Files:~-7!^|!Count_Dirs:~-7!^|!Item_Path!
    ENDLOCAL
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Path_Depth
REM   Role        : Retourne dans parametre 2 la profondeur du chemin nomme
REM                 parametre 1.
REM   Parametres  : 1 = nom de la variable contenant le chemin; 2 = nom de
REM                 la variable recevant la profondeur
REM   Lit         : aucun
REM   Ecrit       : Depth_Work, Depth_Diff
REM   Appelle     : String_Length
REM   Appele par  : Add_Folder_Signature
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Path_Depth
    SETLOCAL ENABLEDELAYEDEXPANSION
    SET "Depth_Work=!%~1!"
    CALL :String_Length Depth_Work Depth_Before
    SET "Depth_Work=!Depth_Work:\=!"
    CALL :String_Length Depth_Work Depth_After
    SET /A "Depth_Diff=Depth_Before-Depth_After"
    ENDLOCAL & SET "%~2=%Depth_Diff%"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Check_Duplicate_Folder
REM   Role        : Compare le dossier aux dossiers deja conserves.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Signature_Files, Signature_Dirs,
REM                 File_System_Run_Dir
REM   Ecrit       : Is_Duplicate, Kept_Path
REM   Appelle     : Compare_With_Kept, Discard_Duplicate_Folder
REM   Appele par  : Step_09_Discard_Duplicate_Folders
REM   Commandes   : FINDSTR
REM   Retour      : EXIT /B 0; transfert par GOTO Discard_Duplicate_Folder
REM --------------------------------------------------------------------------
:Check_Duplicate_Folder
    IF NOT EXIST "%Item_Path%\" EXIT /B 0
    SET "Is_Duplicate="
    FOR /F "usebackq tokens=1,2,* delims=|" %%K IN (`FINDSTR /B /L /C:"%Signature_Files%|%Signature_Dirs%|" "%File_System_Run_Dir%\Folder_Kept.lst" 2^>NUL`) DO (
        SET "Kept_Path=%%M"
        CALL :Compare_With_Kept
    )
    IF DEFINED Is_Duplicate GOTO :Discard_Duplicate_Folder
    SETLOCAL ENABLEDELAYEDEXPANSION
    >>"!File_System_Run_Dir!\Folder_Kept.lst" ECHO(!Signature_Files!^|!Signature_Dirs!^|!Item_Path!
    ENDLOCAL
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Discard_Duplicate_Folder
REM   Role        : Met le dossier en double en quarantaine.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : Item_Reason
REM   Appelle     : Op_Quarantine
REM   Appele par  : Check_Duplicate_Folder
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO Op_Quarantine
REM --------------------------------------------------------------------------
:Discard_Duplicate_Folder
    SET "Item_Reason=DUPLICATE FOLDER"
    GOTO :Op_Quarantine

REM --------------------------------------------------------------------------
REM :Compare_With_Kept
REM   Role        : Compare Item_Path avec un dossier conserve.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Is_Duplicate, Kept_Path, Item_Path, Is_Nested
REM   Ecrit       : Dir_A, Dir_B
REM   Appelle     : Is_Nested, Compare_Folders
REM   Appele par  : Check_Duplicate_Folder
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0; transfert par GOTO Compare_Folders
REM --------------------------------------------------------------------------
:Compare_With_Kept
    IF DEFINED Is_Duplicate EXIT /B 0
    IF /I "%Kept_Path%"=="%Item_Path%" EXIT /B 0
    CALL :Is_Nested
    IF DEFINED Is_Nested EXIT /B 0
    SET "Dir_A=%Kept_Path%"
    SET "Dir_B=%Item_Path%"
    GOTO :Compare_Folders

REM Is_Nested=1 when one folder is inside the other (never compared together)
REM --------------------------------------------------------------------------
REM :Is_Nested
REM   Role        : Is_Nested=1 si un dossier contient l'autre.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Kept_Path
REM   Ecrit       : Is_Nested, Nested_A, Nested_B
REM   Appelle     : aucun
REM   Appele par  : Compare_With_Kept
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Is_Nested
    SET "Is_Nested="
    SET "Nested_A=%Item_Path%\"
    SET "Nested_B=%Kept_Path%\"
    SETLOCAL ENABLEDELAYEDEXPANSION
    IF NOT "!Nested_A!"=="!Nested_A:%Nested_B%=!" (ENDLOCAL & SET "Is_Nested=1" & EXIT /B 0)
    IF NOT "!Nested_B!"=="!Nested_B:%Nested_A%=!" (ENDLOCAL & SET "Is_Nested=1" & EXIT /B 0)
    ENDLOCAL
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_10_Discard_Duplicate_Files
REM   Role        : Detecte les fichiers de meme taille puis compare leur
REM                 contenu (lecture binaire).
REM   Detail      : ReadMe.md, section "Etape 10"
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Step_Name_10, File_System_Run_Dir
REM   Ecrit       : Item_Reason, Previous_Size, Item_Size, Item_Path
REM   Appelle     : Start_Step, For_Each_File, Check_Duplicate_File,
REM                 Log_Blank, Add_Size_Entry
REM   Appele par  : Run_All_Steps
REM   Commandes   : DEL, SORT
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_10_Discard_Duplicate_Files
    CALL :Start_Step "%Step_Name_10%"
    SET "Item_Reason=DETECT-EXCLUDE-DELETE-DUPLICATE-FILES"
    IF EXIST "%File_System_Run_Dir%\Sizes.lst" DEL /F /Q "%File_System_Run_Dir%\Sizes.lst"
    IF EXIST "%File_System_Run_Dir%\Group.lst" DEL /F /Q "%File_System_Run_Dir%\Group.lst"
    CALL :For_Each_File Add_Size_Entry
    IF NOT EXIST "%File_System_Run_Dir%\Sizes.lst" EXIT /B 0
    SORT "%File_System_Run_Dir%\Sizes.lst" /O "%File_System_Run_Dir%\Sizes.srt"
    SET "Previous_Size="
    FOR /F "usebackq tokens=1,2,* delims=|" %%A IN ("%File_System_Run_Dir%\Sizes.srt") DO (
        SET "Item_Size=%%A"
        SET "Item_Path=%%C"
        CALL :Check_Duplicate_File
    )
    CALL :Log_Blank
    EXIT /B 0

REM Line format: size/tilde flag/path (the size is only a pre-filter for FC /B)
REM --------------------------------------------------------------------------
REM :Add_Size_Entry
REM   Role        : Ajoute taille, tilde et chemin du fichier a la liste.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, File_System_Run_Dir
REM   Ecrit       : Item_Size, Item_Name, Tilde_Flag
REM   Appelle     : aucun
REM   Appele par  : Step_10_Discard_Duplicate_Files, For_Each_File
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Add_Size_Entry
    FOR %%G IN ("%Item_Path%") DO (
        SET "Item_Size=000000000000000%%~zG"
        SET "Item_Name=%%~nxG"
    )
    SET "Item_Size=%Item_Size:~-15%"
    IF "%Item_Size%"=="000000000000000" EXIT /B 0
    SET "Tilde_Flag=0"
    IF "%Item_Name:~0,1%"=="~" SET "Tilde_Flag=1"
    SETLOCAL ENABLEDELAYEDEXPANSION
    >>"!File_System_Run_Dir!\Sizes.lst" ECHO(!Item_Size!^|!Tilde_Flag!^|!Item_Path!
    ENDLOCAL
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Check_Duplicate_File
REM   Role        : Compare le fichier aux fichiers de meme taille.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Size, File_System_Run_Dir, Item_Path
REM   Ecrit       : Previous_Size, Is_Duplicate
REM   Appelle     : Discard_Duplicate_File
REM   Appele par  : Step_10_Discard_Duplicate_Files
REM   Commandes   : DEL, FC
REM   Retour      : EXIT /B 0; transfert par GOTO Discard_Duplicate_File
REM --------------------------------------------------------------------------
:Check_Duplicate_File
    IF NOT "%Item_Size%"=="%Previous_Size%" IF EXIST "%File_System_Run_Dir%\Group.lst" DEL /F /Q "%File_System_Run_Dir%\Group.lst"
    SET "Previous_Size=%Item_Size%"
    SET "Is_Duplicate="
    IF EXIST "%File_System_Run_Dir%\Group.lst" FOR /F "usebackq delims=" %%K IN ("%File_System_Run_Dir%\Group.lst") DO (
        IF NOT DEFINED Is_Duplicate FC /B "%%K" "%Item_Path%" >NUL 2>&1 && SET "Is_Duplicate=1"
    )
    IF DEFINED Is_Duplicate GOTO :Discard_Duplicate_File
    SETLOCAL ENABLEDELAYEDEXPANSION
    >>"!File_System_Run_Dir!\Group.lst" ECHO(!Item_Path!
    ENDLOCAL
    EXIT /B 0
REM --------------------------------------------------------------------------
REM :Discard_Duplicate_File
REM   Role        : Met le fichier en double en quarantaine.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : Item_Reason
REM   Appelle     : Op_Quarantine
REM   Appele par  : Check_Duplicate_File
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO Op_Quarantine
REM --------------------------------------------------------------------------
:Discard_Duplicate_File
    SET "Item_Reason=DUPLICATE FILE"
    GOTO :Op_Quarantine

REM ############################################################################
REM #  STEP 11 : CHECK FILE INTEGRITY (N0 / N1 VBS / N2 FULL PARALLELE)
REM #  Compatible eBibliotheque.bat v1.0 - CMD / Batch pur, sans PowerShell
REM #  Workers fiabilises, timeout + nettoyage, comparaisons >2 Go securisees,
REM #  rapport CSV/log et alignement N1/N2.
REM ############################################################################

REM --------------------------------------------------------------------------
REM :Step_11_Check_File_Integrity
REM   Role        : Orchestre le controle d'integrite en 3 phases : N1
REM                 (CSCRIPT unique HEADER/STRUCT), repli natif CMD si absent
REM                 ou en echec, puis N2 (lecture binaire COPY /B + outils
REM                 externes en parallele en mode FULL).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Step_Name_11, Integrity_Mode, File_System_Run_Dir,
REM                 Project_EA_Dir, Project_Name, Root_Dir, Code_Page
REM   Ecrit       : Item_Reason, Log_Msg, Integrity_Files_List, Has_Qpdf,
REM                 Has_Ffprobe, Seven_Zip_Exe, Vbs_Integrity_Script,
REM                 Integrity_Out, Integrity_Skip_List, N1_Use_Vbs
REM   Appelle     : Start_Step, Set_Integrity_Defaults, Log, Log_Blank,
REM                 Init_Integrity_Counters, Init_Integrity_Report,
REM                 Ensure_Integrity_Probe, Build_File_List,
REM                 Find_Integrity_Tools, Warn_Missing_Tools,
REM                 Log_Integrity_Config, Run_N1_Vbs_Check,
REM                 Run_N1_Native_Fallback, Run_N2_Deep_Checks,
REM                 Cleanup_Integrity_Temp, Log_Integrity_Summary
REM   Appele par  : Run_All_Steps
REM   Commandes   : TYPE, TITLE
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_11_Check_File_Integrity
    CALL :Start_Step "%Step_Name_11%"
    SET "Item_Reason=VERIFY-CHECK-VALIDATE-FILE-INTEGRITY"
    CALL :Set_Integrity_Defaults

    IF /I "%Integrity_Mode%"=="OFF" (
        SET "Log_Msg=[WARN] Integrity check disabled by /INTEGRITY:OFF"
        CALL :Log
        CALL :Log_Blank
        EXIT /B 0
    )

    CALL :Init_Integrity_Counters
    CALL :Init_Integrity_Report
    CALL :Ensure_Integrity_Probe
    IF ERRORLEVEL 1 (
        CALL :Log_Blank
        EXIT /B 0
    )

    REM Reconstruction systematique de la liste (Files.lst de l'etape 10 est perime:
    REM les doublons ont ete deplaces en quarantaine depuis)
    SET "Integrity_Files_List=%File_System_Run_Dir%\Files.lst"
    IF EXIST "%Integrity_Files_List%" DEL /F /Q "%Integrity_Files_List%" >NUL 2>&1
    CALL :Build_File_List "%Integrity_Files_List%"

    REM Detection des outils externes uniquement en mode FULL
    IF /I "%Integrity_Mode%"=="FULL" (
        CALL :Find_Integrity_Tools
        CALL :Warn_Missing_Tools
    ) ELSE (
        SET "Has_Qpdf="
        SET "Has_Ffprobe="
        SET "Seven_Zip_Exe="
    )

    CALL :Log_Integrity_Config

    REM Phase N1 : Controle rapide via VBScript unique (ou repli CMD natif)
    SET "Vbs_Integrity_Script=%Project_EA_Dir%\Check_File_Integrity_%Project_Name%.vbs"
    IF NOT EXIST "%Vbs_Integrity_Script%" SET "Vbs_Integrity_Script=%Root_Dir%\Check_File_Integrity_%Project_Name%.vbs"
    SET "Integrity_Out=%File_System_Run_Dir%\Integrity.out"
    SET "Integrity_Skip_List=%File_System_Run_Dir%\Integrity_Skipped_N1.lst"
    TYPE NUL >"%Integrity_Skip_List%" 2>NUL

    REM Le VBS lit Files.lst en UTF-8 : il n'est utilise que si la page de codes est 65001
    SET "N1_Use_Vbs="
    IF EXIST "%Vbs_Integrity_Script%" IF "%Code_Page%"=="65001" SET "N1_Use_Vbs=1"
    IF DEFINED N1_Use_Vbs (
        CALL :Run_N1_Vbs_Check
        IF ERRORLEVEL 1 (
            SET "Log_Msg=[WARN] VBS integrity script failed, fallback to native CMD"
            CALL :Log
            CALL :Run_N1_Native_Fallback
        )
    ) ELSE (
        SET "Log_Msg=[INFO] VBS integrity script not found or code page is not 65001, using native CMD check"
        CALL :Log
        CALL :Run_N1_Native_Fallback
    )

    REM Phase N2 : Controle profond (lecture binaire COPY /B + outils en parallele)
    IF /I "%Integrity_Mode%"=="FULL" (
        CALL :Run_N2_Deep_Checks
    )

    CALL :Cleanup_Integrity_Temp
    TITLE %Project_Name%
    CALL :Log_Integrity_Summary
    CALL :Log_Blank
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Set_Integrity_Defaults
REM   Role        : Definit les parametres par defaut de l'etape 11, la liste
REM                 d'extensions unique et les limites 32 bits avec
REM                 comparateur lexicographique sur 15 chiffres (>2 Go).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Profile
REM   Ecrit       : Integrity_Mode, Integrity_Exts, Integrity_Use_Qpdf,
REM                 Integrity_Use_Ffprobe, Integrity_Use_7z,
REM                 Integrity_Max_Tool_Mb, Integrity_Max_Read_Mb,
REM                 Integrity_Slow_Seconds, Integrity_Max_Wait_Ticks,
REM                 Integrity_Max_Load_Mb, Integrity_Dry_Run,
REM                 Integrity_Max_Workers, Integrity_Max_Bytes,
REM                 Integrity_Max_Read_Bytes, Integrity_Max_Bytes_Pad,
REM                 Integrity_Max_Read_Bytes_Pad
REM   Appelle     : aucun
REM   Appele par  : Step_11_Check_File_Integrity
REM   Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
REM                 /TEST (rien n'est modifie hors mode Real)
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Set_Integrity_Defaults
    IF NOT DEFINED Integrity_Mode (
        IF /I "%Profile%"=="Simulation" (
            SET "Integrity_Mode=HEADER"
        ) ELSE (
            SET "Integrity_Mode=STRUCT"
        )
    )
    IF NOT DEFINED Integrity_Exts         SET "Integrity_Exts=txt mp4 pdf zip"
    IF NOT DEFINED Integrity_Use_Qpdf     SET "Integrity_Use_Qpdf=1"
    IF NOT DEFINED Integrity_Use_Ffprobe  SET "Integrity_Use_Ffprobe=1"
    IF NOT DEFINED Integrity_Use_7z       SET "Integrity_Use_7z=1"
    IF NOT DEFINED Integrity_Max_Tool_Mb  SET "Integrity_Max_Tool_Mb=500"
    IF NOT DEFINED Integrity_Max_Read_Mb  SET "Integrity_Max_Read_Mb=50"
    IF NOT DEFINED Integrity_Slow_Seconds SET "Integrity_Slow_Seconds=60"
    IF NOT DEFINED Integrity_Max_Wait_Ticks SET "Integrity_Max_Wait_Ticks=600"
    IF NOT DEFINED Integrity_Max_Load_Mb  SET "Integrity_Max_Load_Mb=700"
    IF %Integrity_Max_Load_Mb% GTR 2047 SET "Integrity_Max_Load_Mb=2047"
    IF %Integrity_Max_Load_Mb% LSS 1 SET "Integrity_Max_Load_Mb=1"
    IF NOT DEFINED Integrity_Dry_Run      SET "Integrity_Dry_Run=0"

    REM Sans bloc parenthese afin d'eviter l'expansion prematuree de %Integrity_Max_Workers%
    IF NOT DEFINED Integrity_Max_Workers SET "Integrity_Max_Workers=%NUMBER_OF_PROCESSORS%"
    IF NOT DEFINED Integrity_Max_Workers SET "Integrity_Max_Workers=2"
    IF %Integrity_Max_Workers% GTR 4 SET "Integrity_Max_Workers=4"
    IF %Integrity_Max_Workers% LSS 1 SET "Integrity_Max_Workers=1"

    REM CMD SET /A travaille sur 32 bits signes (max 2047 Mo)
    IF %Integrity_Max_Tool_Mb% GTR 2047 SET "Integrity_Max_Tool_Mb=2047"
    IF %Integrity_Max_Read_Mb% GTR 2047 SET "Integrity_Max_Read_Mb=2047"
    SET /A "Integrity_Max_Bytes=Integrity_Max_Tool_Mb*1048576"
    SET /A "Integrity_Max_Read_Bytes=Integrity_Max_Read_Mb*1048576"

    REM Format padde sur 15 chiffres pour comparaison lexicographique sure (>2 Go)
    SET "Integrity_Max_Bytes_Pad=000000000000000%Integrity_Max_Bytes%"
    SET "Integrity_Max_Bytes_Pad=%Integrity_Max_Bytes_Pad:~-15%"
    SET "Integrity_Max_Read_Bytes_Pad=000000000000000%Integrity_Max_Read_Bytes%"
    SET "Integrity_Max_Read_Bytes_Pad=%Integrity_Max_Read_Bytes_Pad:~-15%"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Warn_Missing_Tools
REM   Role        : Signale les outils externes actifs mais absents en mode
REM                 FULL sans bloquer l'execution.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Integrity_Use_Qpdf, Has_Qpdf, Integrity_Report_Csv,
REM                 Integrity_Use_Ffprobe, Has_Ffprobe, Integrity_Use_7z,
REM                 Seven_Zip_Exe
REM   Ecrit       : Log_Msg
REM   Appelle     : Log, Write_Integrity_Report
REM   Appele par  : Step_11_Check_File_Integrity
REM   Commandes   : QPDF, FFPROBE, 7Z
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Warn_Missing_Tools
    IF NOT "%Integrity_Use_Qpdf%"=="0" IF NOT DEFINED Has_Qpdf (
        SET "Log_Msg=[WARN] QPDF not found; PDF deep check will be skipped/unverified"
        CALL :Log
        IF DEFINED Integrity_Report_Csv (
            CALL :Write_Integrity_Report "TOOL_MISSING" "pdf" "qpdf not found" ""
        )
    )
    IF NOT "%Integrity_Use_Ffprobe%"=="0" IF NOT DEFINED Has_Ffprobe (
        SET "Log_Msg=[WARN] FFPROBE not found; MP4 deep check will be skipped/unverified"
        CALL :Log
        IF DEFINED Integrity_Report_Csv (
            CALL :Write_Integrity_Report "TOOL_MISSING" "mp4" "ffprobe not found" ""
        )
    )
    IF NOT "%Integrity_Use_7z%"=="0" IF NOT DEFINED Seven_Zip_Exe (
        SET "Log_Msg=[WARN] 7-Zip not found; ZIP deep check will be skipped/unverified"
        CALL :Log
        IF DEFINED Integrity_Report_Csv (
            CALL :Write_Integrity_Report "TOOL_MISSING" "zip" "7z not found" ""
        )
    )
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Init_Integrity_Counters
REM   Role        : Remet a zero les compteurs de l'etape 11 et demarre le
REM                 chronometre global.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Integrity_Exts
REM   Ecrit       : Integrity_Tool_Skipped, Integrity_Open_Only,
REM                 Integrity_Index, Integrity_Unverified, N1_Checked,
REM                 N1_Head_Only
REM   Appelle     : Read_Centiseconds
REM   Appele par  : Step_11_Check_File_Integrity
REM   Commandes   : QPDF, FFPROBE, 7Z
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Init_Integrity_Counters
    FOR %%T IN (%Integrity_Exts%) DO SET "Integrity_%%T_Checked=0"
    FOR %%T IN (Qpdf Ffprobe 7z) DO SET "Integrity_%%T_Cs=0"
    FOR %%E IN (Txt Mp4 Pdf Zip Other) DO SET "Bad_%%E=0"
    SET "Integrity_Tool_Skipped=0"
    SET "Integrity_Open_Only=0"
    SET "Integrity_Index=0"
    SET "Integrity_Unverified=0"
    SET "N1_Checked=0"
    SET "N1_Head_Only=0"
    CALL :Read_Centiseconds Integrity_Start_Cs
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Init_Integrity_Report
REM   Role        : Cree et initialise le rapport CSV detaille de l'etape 11
REM                 (QUARANTINED / UNVERIFIED / SKIPPED_SIZE / TOOL_MISSING).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : File_System_Run_Dir
REM   Ecrit       : Integrity_Report_Csv
REM   Appelle     : aucun
REM   Appele par  : Step_11_Check_File_Integrity
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Init_Integrity_Report
    SET "Integrity_Report_Csv=%File_System_Run_Dir%\Integrity_Report.csv"
    >"%Integrity_Report_Csv%" ECHO STATUS,TYPE,REASON,PATH
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Write_Integrity_Report
REM   Role        : Ajoute une ligne echappee au rapport CSV de l'etape 11.
REM   Parametres  : 1 = STATUS; 2 = TYPE; 3 = REASON; 4 = PATH
REM   Lit         : Integrity_Report_Csv
REM   Ecrit       : Report_Status, Report_Type, Report_Reason, Report_Path
REM   Appelle     : aucun
REM   Appele par  : Warn_Missing_Tools, Dispatch_Quarantine,
REM                 Check_Full_Binary_Read, Enqueue_Tool_File,
REM                 Report_Unverified
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Write_Integrity_Report
    SETLOCAL ENABLEDELAYEDEXPANSION
    SET "Report_Status=%~1"
    SET "Report_Type=%~2"
    SET "Report_Reason=%~3"
    SET "Report_Path=%~4"
    SET "Report_Reason=!Report_Reason:,=;!"
    SET "Report_Path=!Report_Path:"='!"
    >>"!Integrity_Report_Csv!" ECHO !Report_Status!,!Report_Type!,"!Report_Reason!","!Report_Path!"
    ENDLOCAL
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Ensure_Integrity_Probe
REM   Role        : Garantit la presence de Probe.bin pour la lecture
REM                 d'en-tete binaire via FC /B.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : File_System_Run_Dir
REM   Ecrit       : Log_Msg, Error_Count_File
REM   Appelle     : Log
REM   Appele par  : Step_11_Check_File_Integrity
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0, 1
REM --------------------------------------------------------------------------
:Ensure_Integrity_Probe
    IF NOT EXIST "%File_System_Run_Dir%\Probe.bin" (
        >"%File_System_Run_Dir%\Probe.bin" ECHO AAAAAAAAAAAAAAAA
    )
    IF EXIST "%File_System_Run_Dir%\Probe.bin" EXIT /B 0
    SET "Log_Msg=[ERROR Probe.bin missing, integrity check skipped] %File_System_Run_Dir%"
    CALL :Log
    SET /A "Error_Count_File+=1"
    EXIT /B 1

REM --------------------------------------------------------------------------
REM :Log_Integrity_Config
REM   Role        : Journalise le mode actif, les seuils memoire/workers et
REM                 les outils externes detectes.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Integrity_Mode, Integrity_Max_Tool_Mb,
REM                 Integrity_Max_Workers, Integrity_Dry_Run, Has_Qpdf,
REM                 Has_Ffprobe, Seven_Zip_Exe, Integrity_Max_Read_Mb,
REM                 Integrity_Max_Wait_Ticks
REM   Ecrit       : Log_Msg, Tool_List
REM   Appelle     : Log
REM   Appele par  : Step_11_Check_File_Integrity
REM   Commandes   : QPDF, FFPROBE, 7Z
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Log_Integrity_Config
    SET "Log_Msg=[INFO] Integrity mode: %Integrity_Mode%, tool size limit: %Integrity_Max_Tool_Mb% MB, workers: %Integrity_Max_Workers%, dry-run: %Integrity_Dry_Run%"
    CALL :Log
    SET "Tool_List="
    IF DEFINED Has_Qpdf    SET "Tool_List=%Tool_List% QPDF"
    IF DEFINED Has_Ffprobe SET "Tool_List=%Tool_List% FFPROBE"
    IF DEFINED Seven_Zip_Exe   SET "Tool_List=%Tool_List% 7Z"
    IF NOT DEFINED Tool_List SET "Tool_List= none"
    SET "Log_Msg=[INFO] Full read limit: %Integrity_Max_Read_Mb% MB, max wait ticks: %Integrity_Max_Wait_Ticks%, external tools found:%Tool_List%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Log_Integrity_Summary
REM   Role        : Journalise les compteurs [PERF] et la duree totale de
REM                 l'etape 11.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Integrity_Open_Only, Integrity_Unverified,
REM                 Integrity_Txt_Checked, Integrity_Pdf_Checked,
REM                 Integrity_Mp4_Checked, Integrity_Zip_Checked,
REM                 Integrity_Tool_Skipped, Integrity_Qpdf_Cs,
REM                 Integrity_Ffprobe_Cs, Integrity_7z_Cs, N1_Checked,
REM                 N1_Head_Only, Integrity_Mode, Integrity_Report_Csv
REM   Ecrit       : Log_Msg, Integrity_Elapsed_Cs, Integrity_Elapsed_S
REM   Appelle     : Log, Read_Centiseconds
REM   Appele par  : Step_11_Check_File_Integrity
REM   Commandes   : QPDF, FFPROBE, 7Z
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Log_Integrity_Summary
    SET "Log_Msg=[INFO] [PERF] Opened without full read: %Integrity_Open_Only%"
    CALL :Log
    SET "Log_Msg=[INFO] Not verified and kept: %Integrity_Unverified%"
    CALL :Log
    SET "Log_Msg=[INFO] [PERF] Checked TXT=%Integrity_Txt_Checked% PDF=%Integrity_Pdf_Checked% MP4=%Integrity_Mp4_Checked% ZIP=%Integrity_Zip_Checked% skipped_by_size=%Integrity_Tool_Skipped%"
    CALL :Log
    SET "Log_Msg=[INFO] [PERF] Tool time in centiseconds: QPDF=%Integrity_Qpdf_Cs% FFPROBE=%Integrity_Ffprobe_Cs% 7Z=%Integrity_7z_Cs%"
    CALL :Log
    SET "Log_Msg=[INFO] [PERF] N1 VBS: checked=%N1_Checked% head_only_above_load_limit=%N1_Head_Only%"
    CALL :Log
    CALL :Read_Centiseconds Integrity_End_Cs
    SET /A "Integrity_Elapsed_Cs=Integrity_End_Cs-Integrity_Start_Cs"
    IF %Integrity_Elapsed_Cs% LSS 0 SET /A "Integrity_Elapsed_Cs+=8640000"
    SET /A "Integrity_Elapsed_S=Integrity_Elapsed_Cs/100"
    SET "Log_Msg=[INFO] [PERF] Step 11 duration: %Integrity_Elapsed_S% s (mode %Integrity_Mode%)"
    CALL :Log
    SET "Log_Msg=[INFO] Integrity CSV report: %Integrity_Report_Csv%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Resolve_Item_Type
REM   Role        : Determine Item_Type a partir de Item_Ext selon
REM                 Integrity_Exts.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Integrity_Exts, Item_Ext
REM   Ecrit       : Item_Type
REM   Appelle     : aucun
REM   Appele par  : Check_One_File_Native, Add_To_Deep_List,
REM                 Check_Full_Binary_Read
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Resolve_Item_Type
    SET "Item_Type="
    FOR %%E IN (%Integrity_Exts%) DO (
        IF /I "%Item_Ext%"==".%%E" SET "Item_Type=%%E"
    )
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Mark_Skip_List
REM   Role        : Ajoute Item_Path dans Integrity_Skip_List sans doublon.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Integrity_Skip_List
REM   Ecrit       : aucun
REM   Appelle     : aucun
REM   Appele par  : Dispatch_Quarantine, Handle_N1_Anomaly,
REM                 Check_One_File_Native, Add_To_Deep_List
REM   Commandes   : FINDSTR
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Mark_Skip_List
    IF NOT DEFINED Item_Path EXIT /B 0
    FINDSTR /I /X /L /C:"%Item_Path%" "%Integrity_Skip_List%" >NUL 2>&1 && EXIT /B 0
    SETLOCAL ENABLEDELAYEDEXPANSION
    >>"!Integrity_Skip_List!" ECHO(!Item_Path!
    ENDLOCAL
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Compare_Size_Pad
REM   Role        : Compare une taille d'octets (>2 Go possible) a un seuil
REM                 padde sur 15 chiffres sans depassement 32 bits.
REM   Parametres  : 1 = taille brute en octets; 2 = seuil padde sur 15
REM                 chiffres
REM   Lit         : aucun
REM   Ecrit       : Size_Exceeds, Raw_Size, Pad_Size, Limit_Size
REM   Appelle     : aucun
REM   Appele par  : Check_Full_Binary_Read, Enqueue_Tool_File
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Compare_Size_Pad
    SET "Size_Exceeds="
    SET "Raw_Size=%~1"
    IF NOT DEFINED Raw_Size EXIT /B 0
    SET "Pad_Size=000000000000000%Raw_Size%"
    SET "Pad_Size=%Pad_Size:~-15%"
    SET "Limit_Size=%~2"
    IF "%Pad_Size%" GTR "%Limit_Size%" SET "Size_Exceeds=1"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Dispatch_Quarantine
REM   Role        : Point unique de mise en quarantaine pour l'etape 11 :
REM                 trace dans le CSV, respecte Integrity_Dry_Run et nettoie
REM                 les variables d'etat residuelles.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Integrity_Dry_Run, Item_Type, Item_Path
REM   Ecrit       : Log_Msg, Item_Reason, Unverified_Reason
REM   Appelle     : Mark_Skip_List, Write_Integrity_Report, Log, Op_Quarantine
REM   Appele par  : Handle_N1_Anomaly, Check_One_File_Native,
REM                 Check_Full_Binary_Read, Handle_Tool_Result
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Dispatch_Quarantine
    CALL :Mark_Skip_List
    IF "%Integrity_Dry_Run%"=="1" (
        CALL :Write_Integrity_Report "WOULD_QUARANTINE" "%Item_Type%" "%Item_Reason%" "%Item_Path%"
        SET "Log_Msg=[DRY-RUN] Would quarantine (%Item_Reason%): %Item_Path%"
        CALL :Log
        SET "Item_Reason="
        SET "Unverified_Reason="
        EXIT /B 0
    )
    CALL :Write_Integrity_Report "QUARANTINED" "%Item_Type%" "%Item_Reason%" "%Item_Path%"
    CALL :Op_Quarantine
    SET "Item_Reason="
    SET "Unverified_Reason="
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Run_N1_Vbs_Check
REM   Role        : Execute Check_File_Integrity_eBibliotheque.vbs (phase N1)
REM                 sur Files.lst en un seul processus CSCRIPT et traite les
REM                 lignes d'anomalies retournees (STATUT|TYPE|TAILLE|CHEMIN).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Integrity_Mode, Integrity_Out, File_System_Run_Dir,
REM                 Vbs_Integrity_Script, Integrity_Files_List,
REM                 Integrity_Max_Load_Mb
REM   Ecrit       : N1_Level, Cscript_Exe, Integrity_Stat, Vbs_Exit_Code,
REM                 N1_Status, Item_Type, Item_Size, Item_Path
REM   Appelle     : Handle_N1_Anomaly
REM   Appele par  : Step_11_Check_File_Integrity
REM   Commandes   : CSCRIPT, DEL
REM   Retour      : EXIT /B 1, 0
REM --------------------------------------------------------------------------
:Run_N1_Vbs_Check
    SET "N1_Level=STRUCT"
    IF /I "%Integrity_Mode%"=="HEADER" SET "N1_Level=HEADER"

    REM Selection cscript 64 bits d'abord (ADODB.Stream charge le fichier en memoire)
    SET "Cscript_Exe=%SystemRoot%\Sysnative\cscript.exe"
    IF NOT EXIST "%Cscript_Exe%" SET "Cscript_Exe=%SystemRoot%\System32\cscript.exe"
    IF NOT EXIST "%Cscript_Exe%" SET "Cscript_Exe=%SystemRoot%\SysWOW64\cscript.exe"
    IF NOT EXIST "%Cscript_Exe%" EXIT /B 1

    IF EXIST "%Integrity_Out%" DEL /F /Q "%Integrity_Out%" >NUL 2>&1
    SET "Integrity_Stat=%File_System_Run_Dir%\Integrity.stat"
    "%Cscript_Exe%" //NoLogo "%Vbs_Integrity_Script%" ^
        /List:"%Integrity_Files_List%" ^
        /Out:"%Integrity_Out%" ^
        /Level:%N1_Level% ^
        /MaxPathLen:259 ^
        /MaxLoadMb:%Integrity_Max_Load_Mb% ^
        /Charset:utf-8 >"%Integrity_Stat%" 2>&1
    SET "Vbs_Exit_Code=%ERRORLEVEL%"
    IF NOT "%Vbs_Exit_Code%"=="0" EXIT /B 1

    REM Ligne SUMMARY|level=..|checked=..|skipped=..|head_only=..|bad=..|not_verified=..
    IF EXIST "%Integrity_Stat%" FOR /F "usebackq tokens=1-7 delims=|" %%A IN ("%Integrity_Stat%") DO (
        IF /I "%%A"=="SUMMARY" (
            SET "N1_%%C"
            SET "N1_%%E"
        )
    )

    IF NOT EXIST "%Integrity_Out%" EXIT /B 0
    FOR /F "usebackq tokens=1,2,3,* delims=|" %%A IN ("%Integrity_Out%") DO (
        SET "N1_Status=%%A"
        SET "Item_Type=%%B"
        SET "Item_Size=%%C"
        SET "Item_Path=%%D"
        CALL :Handle_N1_Anomaly
    )
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Handle_N1_Anomaly
REM   Role        : Applique la regle de decision sur une anomalie N1
REM                 (UNREADABLE/UNVERIFIABLE conserves en WARN ; sinon
REM                 quarantaine).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, N1_Status, Item_Type
REM   Ecrit       : Unverified_Reason, Item_Reason
REM   Appelle     : Mark_Skip_List, Report_Unverified, Dispatch_Quarantine
REM   Appele par  : Run_N1_Vbs_Check
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0; transfert par GOTO Report_Unverified,
REM                 Dispatch_Quarantine
REM --------------------------------------------------------------------------
:Handle_N1_Anomaly
    IF NOT DEFINED Item_Path EXIT /B 0
    CALL :Mark_Skip_List

    IF /I "%N1_Status%"=="UNREADABLE" (
        SET "Unverified_Reason=cannot open, locked or access denied"
        GOTO :Report_Unverified
    )
    IF /I "%N1_Status%"=="UNVERIFIABLE" (
        SET "Unverified_Reason=path of 260 characters or more"
        GOTO :Report_Unverified
    )
    SET /A "Bad_%Item_Type%+=1"
    SET "Item_Reason=CORRUPT OR UNREADABLE FILE"
    IF /I "%N1_Status%"=="TRUNCATED" SET "Item_Reason=TRUNCATED OR INCOMPLETE FILE"
    IF /I "%N1_Status%"=="EMPTY"     SET "Item_Reason=EMPTY FILE"
    GOTO :Dispatch_Quarantine

REM --------------------------------------------------------------------------
REM :Run_N1_Native_Fallback
REM   Role        : Repli natif CMD si Check_File_Integrity_eBibliotheque.vbs
REM                 est absent ou en echec (ouverture + signature d'en-tete).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Integrity_Files_List
REM   Ecrit       : Item_Path
REM   Appelle     : Check_One_File_Native
REM   Appele par  : Step_11_Check_File_Integrity
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Run_N1_Native_Fallback
    FOR /F "usebackq delims=" %%F IN ("%Integrity_Files_List%") DO (
        SET "Item_Path=%%F"
        CALL :Check_One_File_Native
    )
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Check_One_File_Native
REM   Role        : Controle natif CMD d'un fichier (ouverture + signature
REM                 magique, sans lecture TYPE lente).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Project_Name, Item_Path
REM   Ecrit       : Integrity_Index, Header_Bad, Open_Failed, Item_Reason,
REM                 Unverified_Reason, Item_Type, Item_Ext, Item_Size,
REM                 Size_Pad
REM   Appelle     : Mark_Skip_List, Resolve_Item_Type, Check_Txt_File,
REM                 Read_Header, Report_Unverified, Dispatch_Quarantine,
REM                 Check_Pdf_Header_Only, Check_Mp4_Header_Only,
REM                 Check_Zip_Header_Only
REM   Appele par  : Run_N1_Native_Fallback
REM   Commandes   : TITLE
REM   Retour      : EXIT /B 0; transfert par GOTO Report_Unverified,
REM                 Dispatch_Quarantine
REM --------------------------------------------------------------------------
:Check_One_File_Native
    SET /A "Integrity_Index+=1"
    TITLE %Project_Name% - Step 11 (N1 native) - file %Integrity_Index%
    SET "Header_Bad="
    SET "Open_Failed="
    SET "Item_Reason="
    SET "Unverified_Reason="

    REM Verification MAX_PATH avant acces fichier
    IF NOT "%Item_Path:~259,1%"=="" (
        CALL :Mark_Skip_List
        SET "Item_Type=other"
        SET "Unverified_Reason=path of 260 characters or more"
        GOTO :Report_Unverified
    )

    FOR %%G IN ("%Item_Path%") DO (
        SET "Item_Ext=%%~xG"
        SET "Item_Size=%%~zG"
    )
    CALL :Resolve_Item_Type
    IF NOT DEFINED Item_Type EXIT /B 0

    REM Taille sur 15 chiffres : comparaison lexicographique sure au-dela de 2 Go
    SET "Size_Pad=000000000000000%Item_Size%"
    SET "Size_Pad=%Size_Pad:~-15%"

    (CALL;) 2>NUL <"%Item_Path%" || SET "Open_Failed=1"
    IF DEFINED Open_Failed (
        CALL :Mark_Skip_List
        SET "Unverified_Reason=cannot open, locked or access denied"
        GOTO :Report_Unverified
    )
    IF NOT DEFINED Item_Size SET "Header_Bad=1"
    IF NOT DEFINED Header_Bad (
        SET /A "Integrity_%Item_Type%_Checked+=1"
        IF /I "%Item_Type%"=="txt" (
            CALL :Check_Txt_File
        ) ELSE (
            CALL :Read_Header
            CALL :Check_%Item_Type%_Header_Only
        )
    )
    IF NOT DEFINED Header_Bad EXIT /B 0

    SET /A "Bad_%Item_Type%+=1"
    SET "Item_Reason=CORRUPT OR UNREADABLE FILE"
    GOTO :Dispatch_Quarantine

REM --------------------------------------------------------------------------
REM :Check_Pdf_Header_Only
REM   Role        : Verification de la signature magique %PDF- et de la taille
REM                 minimale (8 octets) en mode natif N1.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Hex_0, Hex_1, Hex_2, Hex_3, Hex_4, Size_Pad
REM   Ecrit       : Header_Bad
REM   Appelle     : aucun
REM   Appele par  : Check_One_File_Native
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Check_Pdf_Header_Only
    IF /I NOT "%Hex_0%%Hex_1%%Hex_2%%Hex_3%%Hex_4%"=="255044462D" SET "Header_Bad=1"
    IF "%Size_Pad%" LSS "000000000000008" SET "Header_Bad=1"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Check_Mp4_Header_Only
REM   Role        : Verification de la signature magique ftyp et de la taille
REM                 minimale (24 octets) en mode natif N1.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Hex_4, Hex_5, Hex_6, Hex_7, Size_Pad
REM   Ecrit       : Header_Bad
REM   Appelle     : aucun
REM   Appele par  : Check_One_File_Native
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Check_Mp4_Header_Only
    IF /I NOT "%Hex_4%%Hex_5%%Hex_6%%Hex_7%"=="66747970" SET "Header_Bad=1"
    IF "%Size_Pad%" LSS "000000000000024" SET "Header_Bad=1"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Check_Zip_Header_Only
REM   Role        : Verification de la signature magique PK\x03\x04 et de la
REM                 taille minimale (22 octets) en mode natif N1.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Hex_0, Hex_1, Hex_2, Hex_3, Size_Pad
REM   Ecrit       : Header_Bad
REM   Appelle     : aucun
REM   Appele par  : Check_One_File_Native
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Check_Zip_Header_Only
    IF /I NOT "%Hex_0%%Hex_1%%Hex_2%%Hex_3%"=="504B0304" SET "Header_Bad=1"
    IF "%Size_Pad%" LSS "000000000000022" SET "Header_Bad=1"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Run_N2_Deep_Checks
REM   Role        : Phase N2 (mode FULL uniquement) : lecture binaire COPY /B
REM                 triee par taille puis execution parallele des outils
REM                 externes (QPDF, FFPROBE, 7z).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : File_System_Run_Dir, Integrity_Files_List, Has_Qpdf,
REM                 Has_Ffprobe, Seven_Zip_Exe
REM   Ecrit       : Deep_List, Deep_Sized, Deep_Sorted, Item_Path, Item_Size
REM   Appelle     : Add_To_Deep_List, Check_Full_Binary_Read,
REM                 Run_External_Tools_Parallel
REM   Appele par  : Step_11_Check_File_Integrity
REM   Commandes   : SORT, TYPE
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Run_N2_Deep_Checks
    SET "Deep_List=%File_System_Run_Dir%\Integrity_Deep.lst"
    SET "Deep_Sized=%File_System_Run_Dir%\Integrity_Deep_Sized.lst"
    SET "Deep_Sorted=%File_System_Run_Dir%\Integrity_Deep_Sorted.srt"
    TYPE NUL >"%Deep_List%" 2>NUL
    TYPE NUL >"%Deep_Sized%" 2>NUL

    REM Filtrer les fichiers deja ecartes en N1 et preparer le tri par taille
    FOR /F "usebackq delims=" %%F IN ("%Integrity_Files_List%") DO (
        SET "Item_Path=%%F"
        CALL :Add_To_Deep_List
    )

    SORT /R "%Deep_Sized%" /O "%Deep_Sorted%" >NUL 2>&1
    FOR /F "usebackq tokens=1,* delims=|" %%A IN ("%Deep_Sorted%") DO (
        SET "Item_Size=%%A"
        SET "Item_Path=%%B"
        CALL :Check_Full_Binary_Read
    )

    REM Si aucun outil externe present, la phase N2 est terminee
    IF NOT DEFINED Has_Qpdf IF NOT DEFINED Has_Ffprobe IF NOT DEFINED Seven_Zip_Exe EXIT /B 0
    CALL :Run_External_Tools_Parallel
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Add_To_Deep_List
REM   Role        : Ajoute Item_Path a Deep_Sized s'il est reconnu, <260 car.
REM                 et non ecarte en N1.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Integrity_Skip_List, Deep_Sized
REM   Ecrit       : Item_Type, Unverified_Reason, Item_Ext, Item_Size
REM   Appelle     : Mark_Skip_List, Resolve_Item_Type, Report_Unverified
REM   Appele par  : Run_N2_Deep_Checks
REM   Commandes   : FINDSTR
REM   Retour      : EXIT /B 0; transfert par GOTO Report_Unverified
REM --------------------------------------------------------------------------
:Add_To_Deep_List
    REM Les fichiers deja signales par N1 (dont les chemins trop longs) sont ecartes en premier
    IF NOT "%Item_Path:~259,1%"=="" (
        CALL :Mark_Skip_List
        SET "Item_Type=other"
        SET "Unverified_Reason=path of 260 characters or more"
        GOTO :Report_Unverified
    )
    IF NOT EXIST "%Item_Path%" EXIT /B 0
    FINDSTR /I /X /L /C:"%Item_Path%" "%Integrity_Skip_List%" >NUL 2>&1 && EXIT /B 0
    FOR %%G IN ("%Item_Path%") DO (
        SET "Item_Ext=%%~xG"
        SET "Item_Size=000000000000000%%~zG"
    )
    CALL :Resolve_Item_Type
    IF NOT DEFINED Item_Type EXIT /B 0
    SET "Item_Size=%Item_Size:~-15%"
    SETLOCAL ENABLEDELAYEDEXPANSION
    >>"!Deep_Sized!" ECHO(!Item_Size!^|!Item_Path!
    ENDLOCAL
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Check_Full_Binary_Read
REM   Role        : Lecture binaire complete par COPY /B vers NUL (evite
REM                 l'arret sur Ctrl-Z 0x1A de la commande TYPE).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Integrity_Max_Read_Bytes_Pad, Size_Exceeds
REM   Ecrit       : Item_Type, Unverified_Reason, Item_Ext, Item_Size,
REM                 Integrity_Open_Only, Item_Reason
REM   Appelle     : Resolve_Item_Type, Compare_Size_Pad,
REM                 Write_Integrity_Report, Report_Unverified,
REM                 Dispatch_Quarantine
REM   Appele par  : Run_N2_Deep_Checks
REM   Commandes   : COPY
REM   Retour      : EXIT /B 0; transfert par GOTO Report_Unverified,
REM                 Dispatch_Quarantine
REM --------------------------------------------------------------------------
:Check_Full_Binary_Read
    IF NOT "%Item_Path:~259,1%"=="" (
        SET "Item_Type=other"
        SET "Unverified_Reason=path of 260 characters or more"
        GOTO :Report_Unverified
    )
    FOR %%G IN ("%Item_Path%") DO (
        SET "Item_Ext=%%~xG"
        SET "Item_Size=%%~zG"
    )
    CALL :Resolve_Item_Type
    IF NOT DEFINED Item_Type EXIT /B 0

    CALL :Compare_Size_Pad "%Item_Size%" "%Integrity_Max_Read_Bytes_Pad%"
    IF DEFINED Size_Exceeds (
        SET /A "Integrity_Open_Only+=1"
        CALL :Write_Integrity_Report "SKIPPED_SIZE" "%Item_Type%" "above full read limit" "%Item_Path%"
        EXIT /B 0
    )

    COPY /B "%Item_Path%" NUL >NUL 2>&1
    IF NOT ERRORLEVEL 1 EXIT /B 0

    SET /A "Bad_%Item_Type%+=1"
    SET "Item_Reason=CORRUPT OR UNREADABLE FILE"
    GOTO :Dispatch_Quarantine

REM --------------------------------------------------------------------------
REM :Run_External_Tools_Parallel
REM   Role        : Repartit les fichiers admissibles en N tranches, lance N
REM                 workers CMD en parallele, attend leur fin et fusionne les
REM                 anomalies.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : File_System_Run_Dir, Deep_Sorted, Integrity_Max_Workers
REM   Ecrit       : Tool_Queue, Item_Path, Worker_Idx, Tool_Status, Item_Type,
REM                 Tool_Reason
REM   Appelle     : Enqueue_Tool_File, Append_To_Slice,
REM                 Write_Tool_Worker_Script, Wait_For_Tool_Workers,
REM                 Handle_Tool_Result
REM   Appele par  : Run_N2_Deep_Checks
REM   Commandes   : DEL, START, TYPE
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Run_External_Tools_Parallel
    SET "Tool_Queue=%File_System_Run_Dir%\Integrity_Tools_Queue.lst"
    TYPE NUL >"%Tool_Queue%" 2>NUL

    FOR /F "usebackq tokens=1,* delims=|" %%A IN ("%Deep_Sorted%") DO (
        SET "Item_Path=%%B"
        CALL :Enqueue_Tool_File
    )

    FOR /L %%K IN (1,1,%Integrity_Max_Workers%) DO (
        TYPE NUL >"%File_System_Run_Dir%\Slice_%%K.lst" 2>NUL
        IF EXIST "%File_System_Run_Dir%\Done_%%K.flag" DEL /F /Q "%File_System_Run_Dir%\Done_%%K.flag" >NUL 2>&1
        IF EXIST "%File_System_Run_Dir%\Tool_Bad_%%K.lst" DEL /F /Q "%File_System_Run_Dir%\Tool_Bad_%%K.lst" >NUL 2>&1
    )

    SET "Worker_Idx=0"
    FOR /F "usebackq delims=" %%F IN ("%Tool_Queue%") DO (
        SET /A "Worker_Idx=(Worker_Idx %% Integrity_Max_Workers)+1"
        SET "Item_Path=%%F"
        CALL :Append_To_Slice
    )

    CALL :Write_Tool_Worker_Script
    FOR /L %%K IN (1,1,%Integrity_Max_Workers%) DO (
        START "" /B "%ComSpec%" /D /C ""%File_System_Run_Dir%\Integrity_Worker.bat" "%File_System_Run_Dir%\Slice_%%K.lst" "%File_System_Run_Dir%\Tool_Bad_%%K.lst" "%File_System_Run_Dir%\Done_%%K.flag""
    )

    CALL :Wait_For_Tool_Workers

    FOR /L %%K IN (1,1,%Integrity_Max_Workers%) DO (
        IF EXIST "%File_System_Run_Dir%\Tool_Bad_%%K.lst" (
            FOR /F "usebackq tokens=1,2,3,* delims=|" %%S IN ("%File_System_Run_Dir%\Tool_Bad_%%K.lst") DO (
                SET "Tool_Status=%%S"
                SET "Item_Type=%%T"
                SET "Tool_Reason=%%U"
                SET "Item_Path=%%V"
                CALL :Handle_Tool_Result
            )
        )
    )
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Enqueue_Tool_File
REM   Role        : Ajoute Item_Path a la file Tool_Queue s'il correspond a un
REM                 outil externe actif et respecte la limite de taille.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Integrity_Skip_List, Integrity_Use_Qpdf,
REM                 Has_Qpdf, Integrity_Use_Ffprobe, Has_Ffprobe,
REM                 Integrity_Use_7z, Seven_Zip_Exe, Integrity_Max_Bytes_Pad,
REM                 Size_Exceeds, Tool_Queue
REM   Ecrit       : Item_Ext, Item_Size, Need_Tool, Integrity_Tool_Skipped,
REM                 Log_Msg
REM   Appelle     : Compare_Size_Pad, Write_Integrity_Report, Log
REM   Appele par  : Run_External_Tools_Parallel
REM   Commandes   : FINDSTR
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Enqueue_Tool_File
    IF NOT EXIST "%Item_Path%" EXIT /B 0
    FINDSTR /I /X /L /C:"%Item_Path%" "%Integrity_Skip_List%" >NUL 2>&1 && EXIT /B 0
    FOR %%G IN ("%Item_Path%") DO (
        SET "Item_Ext=%%~xG"
        SET "Item_Size=%%~zG"
    )
    SET "Need_Tool="
    IF /I "%Item_Ext%"==".pdf" IF DEFINED Has_Qpdf    IF NOT "%Integrity_Use_Qpdf%"=="0"    SET "Need_Tool=1"
    IF /I "%Item_Ext%"==".mp4" IF DEFINED Has_Ffprobe IF NOT "%Integrity_Use_Ffprobe%"=="0" SET "Need_Tool=1"
    IF /I "%Item_Ext%"==".zip" IF DEFINED Seven_Zip_Exe   IF NOT "%Integrity_Use_7z%"=="0"      SET "Need_Tool=1"
    IF NOT DEFINED Need_Tool EXIT /B 0

    CALL :Compare_Size_Pad "%Item_Size%" "%Integrity_Max_Bytes_Pad%"
    IF DEFINED Size_Exceeds (
        SET /A "Integrity_Tool_Skipped+=1"
        CALL :Write_Integrity_Report "SKIPPED_SIZE" "%Item_Ext:~1%" "above tool size limit" "%Item_Path%"
        SET "Log_Msg=[WARN] [PERF] Tool check skipped, file above size limit: %Item_Path%"
        CALL :Log
        EXIT /B 0
    )
    SETLOCAL ENABLEDELAYEDEXPANSION
    >>"!Tool_Queue!" ECHO(!Item_Path!
    ENDLOCAL
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Append_To_Slice
REM   Role        : Ajoute Item_Path dans la tranche Slice_<Worker_Idx>.lst.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : File_System_Run_Dir, Worker_Idx, Item_Path
REM   Ecrit       : aucun
REM   Appelle     : aucun
REM   Appele par  : Run_External_Tools_Parallel
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Append_To_Slice
    SETLOCAL ENABLEDELAYEDEXPANSION
    >>"!File_System_Run_Dir!\Slice_!Worker_Idx!.lst" ECHO(!Item_Path!
    ENDLOCAL
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Wait_For_Tool_Workers
REM   Role        : Initialise le compteur de ticks d'attente et boucle
REM                 jusqu'a completion des workers ou depassement de
REM                 Integrity_Max_Wait_Ticks.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : Wait_Ticks
REM   Appelle     : aucun
REM   Appele par  : Run_External_Tools_Parallel
REM   Commandes   : internes uniquement
REM   Retour      : enchaine sur Wait_Loop
REM --------------------------------------------------------------------------
:Wait_For_Tool_Workers
    SET "Wait_Ticks=0"

REM --------------------------------------------------------------------------
REM :Wait_Loop
REM   Role        : Verifie periodiquement la presence de Done_K.flag pour
REM                 tous les workers actifs avec timeout borne.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Integrity_Max_Workers, File_System_Run_Dir,
REM                 Integrity_Max_Wait_Ticks
REM   Ecrit       : All_Done, Wait_Ticks, Log_Msg
REM   Appelle     : Wait_Loop, Log
REM   Appele par  : Wait_Loop
REM   Commandes   : PING
REM   Retour      : EXIT /B 0; transfert par GOTO Wait_Loop
REM --------------------------------------------------------------------------
:Wait_Loop
    SET "All_Done=1"
    FOR /L %%K IN (1,1,%Integrity_Max_Workers%) DO (
        IF NOT EXIST "%File_System_Run_Dir%\Done_%%K.flag" SET "All_Done="
    )
    IF DEFINED All_Done EXIT /B 0
    SET /A "Wait_Ticks+=1"
    IF %Wait_Ticks% GEQ %Integrity_Max_Wait_Ticks% (
        SET "Log_Msg=[WARN] Tool workers timeout after %Wait_Ticks% ticks; incomplete slices marked UNVERIFIED"
        CALL :Log
        FOR /L %%K IN (1,1,%Integrity_Max_Workers%) DO (
            IF NOT EXIST "%File_System_Run_Dir%\Done_%%K.flag" (
                SET "Log_Msg=[WARN] Worker %%K did not finish in time (Slice_%%K.lst)"
                CALL :Log
            )
        )
        EXIT /B 0
    )
    PING -n 2 127.0.0.1 >NUL 2>&1
    GOTO :Wait_Loop

REM --------------------------------------------------------------------------
REM :Handle_Tool_Result
REM   Role        : Traite une ligne retournee par un worker externe
REM                 (ERR|type|reason|path ou UNVERIFIED|type|reason|path).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Integrity_Skip_List, Tool_Status, Tool_Reason,
REM                 Item_Type
REM   Ecrit       : Unverified_Reason, Item_Reason
REM   Appelle     : Report_Unverified, Dispatch_Quarantine
REM   Appele par  : Run_External_Tools_Parallel
REM   Commandes   : FINDSTR
REM   Retour      : EXIT /B 0; transfert par GOTO Report_Unverified,
REM                 Dispatch_Quarantine
REM --------------------------------------------------------------------------
:Handle_Tool_Result
    IF NOT DEFINED Item_Path EXIT /B 0
    FINDSTR /I /X /L /C:"%Item_Path%" "%Integrity_Skip_List%" >NUL 2>&1 && EXIT /B 0
    IF NOT "%Item_Path:~259,1%"=="" (
        SET "Unverified_Reason=path of 260 characters or more"
        GOTO :Report_Unverified
    )
    IF /I "%Tool_Status%"=="UNVERIFIED" (
        SET "Unverified_Reason=%Tool_Reason%"
        GOTO :Report_Unverified
    )
    IF /I "%Tool_Status%"=="ERR" (
        SET /A "Bad_%Item_Type%+=1"
        SET "Item_Reason=CORRUPT FILE CONFIRMED BY TOOL (%Tool_Reason%)"
        GOTO :Dispatch_Quarantine
    )
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Write_Tool_Worker_Script
REM   Role        : Genere Integrity_Worker.bat qui execute QPDF, FFPROBE ou
REM                 7z avec detection securisee des archives et suppression de
REM                 TMP_OUT. Format de sortie : STATUS|TYPE|REASON|PATH.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : File_System_Run_Dir, Seven_Zip_Exe
REM   Ecrit       : Worker_Bat, SLICE, OUT, DONE, TMP_OUT, SZ_EXE, D, F, EXT,
REM                 TC
REM   Appelle     : aucun
REM   Appele par  : Run_External_Tools_Parallel
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Write_Tool_Worker_Script
    SET "Worker_Bat=%File_System_Run_Dir%\Integrity_Worker.bat"
    REM Le worker utilise l'expansion retardee : le separateur | et les noms avec &, ( ou ) restent du texte
    (
        ECHO @ECHO OFF
        ECHO SETLOCAL ENABLEEXTENSIONS ENABLEDELAYEDEXPANSION
        ECHO SET "SLICE=%%~1"
        ECHO SET "OUT=%%~2"
        ECHO SET "DONE=%%~3"
        ECHO SET "TMP_OUT=%%~2.tmp"
        ECHO SET "SZ_EXE=%Seven_Zip_Exe%"
        ECHO SET "D=|"
        ECHO FOR /F "usebackq delims=" %%%%F IN ^("%%SLICE%%"^) DO CALL :Check_Item "%%%%F"
        ECHO IF EXIST "%%TMP_OUT%%" DEL /F /Q "%%TMP_OUT%%" ^>NUL 2^>^&1
        ECHO ^>"%%DONE%%" ECHO OK
        ECHO EXIT /B 0
        ECHO :Check_Item
        ECHO SET "F=%%~1"
        ECHO SET "EXT=%%~x1"
        ECHO IF /I "%%EXT%%"==".pdf" GOTO :Do_Pdf
        ECHO IF /I "%%EXT%%"==".mp4" GOTO :Do_Mp4
        ECHO IF /I "%%EXT%%"==".zip" GOTO :Do_Zip
        ECHO EXIT /B 0
        ECHO :Do_Pdf
        ECHO QPDF --check "!F!" ^>"%%TMP_OUT%%" 2^>^&1
        ECHO SET "TC=!ERRORLEVEL!"
        ECHO IF !TC! LSS 2 EXIT /B 0
        ECHO FINDSTR /I /C:"password" /C:"Permission denied" "%%TMP_OUT%%" ^>NUL 2^>^&1
        ECHO IF NOT ERRORLEVEL 1 GOTO :Pdf_Unverified
        ECHO FINDSTR /I /C:"file is damaged" /C:"reconstruct" "%%TMP_OUT%%" ^>NUL 2^>^&1
        ECHO IF NOT ERRORLEVEL 1 GOTO :Pdf_Damaged
        ECHO IF !TC! EQU 2 ^>^>"%%OUT%%" ECHO ERR!D!pdf!D!qpdf exit !TC!!D!!F!
        ECHO EXIT /B 0
        ECHO :Pdf_Unverified
        ECHO ^>^>"%%OUT%%" ECHO UNVERIFIED!D!pdf!D!password or access denied!D!!F!
        ECHO EXIT /B 0
        ECHO :Pdf_Damaged
        ECHO ^>^>"%%OUT%%" ECHO ERR!D!pdf!D!qpdf damaged!D!!F!
        ECHO EXIT /B 0
        ECHO :Do_Mp4
        ECHO FFPROBE -v error -show_entries stream=codec_type "!F!" ^<NUL ^>"%%TMP_OUT%%" 2^>^&1
        ECHO SET "TC=!ERRORLEVEL!"
        ECHO FINDSTR /I /C:"Permission denied" /C:"I/O error" "%%TMP_OUT%%" ^>NUL 2^>^&1
        ECHO IF NOT ERRORLEVEL 1 GOTO :Mp4_Unverified
        ECHO IF !TC! GEQ 1 GOTO :Mp4_Failed
        ECHO FINDSTR /I /C:"partial file" /C:"truncated" "%%TMP_OUT%%" ^>NUL 2^>^&1
        ECHO IF NOT ERRORLEVEL 1 GOTO :Mp4_Truncated
        ECHO FINDSTR /C:"codec_type=video" /C:"codec_type=audio" "%%TMP_OUT%%" ^>NUL 2^>^&1
        ECHO IF ERRORLEVEL 1 ^>^>"%%OUT%%" ECHO ERR!D!mp4!D!no video or audio stream!D!!F!
        ECHO EXIT /B 0
        ECHO :Mp4_Unverified
        ECHO ^>^>"%%OUT%%" ECHO UNVERIFIED!D!mp4!D!access or io error!D!!F!
        ECHO EXIT /B 0
        ECHO :Mp4_Failed
        ECHO ^>^>"%%OUT%%" ECHO ERR!D!mp4!D!ffprobe exit !TC!!D!!F!
        ECHO EXIT /B 0
        ECHO :Mp4_Truncated
        ECHO ^>^>"%%OUT%%" ECHO ERR!D!mp4!D!truncated or partial!D!!F!
        ECHO EXIT /B 0
        ECHO :Do_Zip
        ECHO IF NOT DEFINED SZ_EXE GOTO :Zip_No_Exe
        ECHO "!SZ_EXE!" l -slt -ba -p- "!F!" ^<NUL ^>"%%TMP_OUT%%" 2^>^&1
        ECHO FINDSTR /R /C:"^Path = [A-Za-z]:" /C:"^Path = [\\/]" /C:"^Path = \.\.[\\/]" /C:"^Path = .*[\\/]\.\.[\\/]" "%%TMP_OUT%%" ^>NUL 2^>^&1
        ECHO IF NOT ERRORLEVEL 1 GOTO :Zip_Unsafe
        ECHO "!SZ_EXE!" t -y -p- "!F!" ^<NUL ^>"%%TMP_OUT%%" 2^>^&1
        ECHO SET "TC=!ERRORLEVEL!"
        ECHO IF !TC! EQU 0 EXIT /B 0
        ECHO IF !TC! GEQ 7 EXIT /B 0
        ECHO FINDSTR /I /C:"Wrong password" /C:"Access is denied" /C:"another process" "%%TMP_OUT%%" ^>NUL 2^>^&1
        ECHO IF NOT ERRORLEVEL 1 GOTO :Zip_Unverified
        ECHO ^>^>"%%OUT%%" ECHO ERR!D!zip!D!7z exit !TC!!D!!F!
        ECHO EXIT /B 0
        ECHO :Zip_No_Exe
        ECHO ^>^>"%%OUT%%" ECHO UNVERIFIED!D!zip!D!7z path missing!D!!F!
        ECHO EXIT /B 0
        ECHO :Zip_Unsafe
        ECHO ^>^>"%%OUT%%" ECHO ERR!D!zip!D!unsafe archive path!D!!F!
        ECHO EXIT /B 0
        ECHO :Zip_Unverified
        ECHO ^>^>"%%OUT%%" ECHO UNVERIFIED!D!zip!D!password or locked!D!!F!
        ECHO EXIT /B 0
    ) >"%Worker_Bat%"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Cleanup_Integrity_Temp
REM   Role        : Supprime les fichiers temporaires de parallelisation en
REM                 fin d'etape 11.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Integrity_Max_Workers, File_System_Run_Dir
REM   Ecrit       : aucun
REM   Appelle     : aucun
REM   Appele par  : Step_11_Check_File_Integrity
REM   Commandes   : DEL
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Cleanup_Integrity_Temp
    FOR /L %%K IN (1,1,%Integrity_Max_Workers%) DO (
        IF EXIST "%File_System_Run_Dir%\Slice_%%K.lst" DEL /F /Q "%File_System_Run_Dir%\Slice_%%K.lst" >NUL 2>&1
        IF EXIST "%File_System_Run_Dir%\Done_%%K.flag" DEL /F /Q "%File_System_Run_Dir%\Done_%%K.flag" >NUL 2>&1
        IF EXIST "%File_System_Run_Dir%\Tool_Bad_%%K.lst" DEL /F /Q "%File_System_Run_Dir%\Tool_Bad_%%K.lst" >NUL 2>&1
        IF EXIST "%File_System_Run_Dir%\Tool_Bad_%%K.lst.tmp" DEL /F /Q "%File_System_Run_Dir%\Tool_Bad_%%K.lst.tmp" >NUL 2>&1
    )
    IF EXIST "%File_System_Run_Dir%\Integrity_Worker.bat" DEL /F /Q "%File_System_Run_Dir%\Integrity_Worker.bat" >NUL 2>&1
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Report_Unverified
REM   Role        : Signale un fichier non verifiable (conserve en place),
REM                 l'ajoute au CSV et nettoie les variables d'etat
REM                 residuelles.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Type, Item_Path
REM   Ecrit       : Integrity_Unverified, Log_Msg, Unverified_Reason,
REM                 Item_Reason
REM   Appelle     : Write_Integrity_Report, Log
REM   Appele par  : Handle_N1_Anomaly, Check_One_File_Native,
REM                 Add_To_Deep_List, Check_Full_Binary_Read,
REM                 Handle_Tool_Result
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Report_Unverified
    SET /A "Integrity_Unverified+=1"
    CALL :Write_Integrity_Report "UNVERIFIED" "%Item_Type%" "%Unverified_Reason%" "%Item_Path%"
    SET "Log_Msg=[WARN] Not verified, file kept (%Unverified_Reason%): %Item_Path%"
    CALL :Log
    SET "Unverified_Reason="
    SET "Item_Reason="
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_12_List_Long_File_Paths
REM   Role        : Identifie et journalise tous les fichiers dont le chemin
REM                 complet depasse Max_Cmd_Path_Len (255 caracteres par
REM                 defaut).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Step_Name_12
REM   Ecrit       : Item_Reason, Item_Label, Long_Path_Count, Log_Msg
REM   Appelle     : Start_Step, For_Each_File, Log, Log_Blank,
REM                 Report_Long_Path
REM   Appele par  : Run_All_Steps
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_12_List_Long_File_Paths
    CALL :Start_Step "%Step_Name_12%"
    SET "Item_Reason=LISTS-FILE-PATHS-WHOSE-TOTAL-LENGTH-EXCEEDS-A-CONFIGURABLE-CHARACTER-LIMIT"
    SET "Item_Label=FILE"
    SET "Long_Path_Count=0"
    CALL :For_Each_File Report_Long_Path
    SET "Log_Msg=[INFO Long file paths found] %Long_Path_Count%"
    CALL :Log
    CALL :Log_Blank
    EXIT /B 0

REM Shared by steps 12 and 13
REM --------------------------------------------------------------------------
REM :Report_Long_Path
REM   Role        : Journalise un chemin depassant Max_Cmd_Path_Len.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Max_Cmd_Path_Len, Item_Path, Item_Label, Path_Len
REM   Ecrit       : Item_Name, Long_Path_Count, Log_Msg
REM   Appelle     : String_Length, Log
REM   Appele par  : Step_12_List_Long_File_Paths, Handle_Long_Folder,
REM                 For_Each_File
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Report_Long_Path
    SETLOCAL ENABLEDELAYEDEXPANSION
    IF "!Item_Path:~%Max_Cmd_Path_Len%,1!"=="" (ENDLOCAL & EXIT /B 0)
    ENDLOCAL
    CALL :String_Length Item_Path Path_Len
    FOR %%G IN ("%Item_Path%") DO SET "Item_Name=%%~nxG"
    SET /A "Long_Path_Count+=1"
    SET "Log_Msg=[%Item_Label%, absolute path of %Path_Len% characters] Name: %Item_Name% | Length: %Path_Len% | Path: %Item_Path%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_13_List_Long_Folder_Paths
REM   Role        : Identifie et journalise tous les dossiers dont le chemin
REM                 complet depasse Max_Cmd_Path_Len (255 par defaut) et les
REM                 met en quarantaine selon Long_Path_Action.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Step_Name_13
REM   Ecrit       : Item_Reason, Item_Label, Long_Path_Count,
REM                 Long_Moved_Index, Log_Msg
REM   Appelle     : Start_Step, For_Each_Folder, Log, Log_Blank,
REM                 Handle_Long_Folder
REM   Appele par  : Run_All_Steps
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_13_List_Long_Folder_Paths
    CALL :Start_Step "%Step_Name_13%"
    SET "Item_Reason=LISTS-FOLDER-PATHS-WHOSE-TOTAL-LENGTH-EXCEEDS-A-CONFIGURABLE-CHARACTER-LIMIT"
    SET "Item_Label=FOLDER"
    SET "Long_Path_Count=0"
    SET "Long_Moved_Index=0"
    CALL :For_Each_Folder Handle_Long_Folder
    SET "Log_Msg=[INFO Long folder paths found] %Long_Path_Count%"
    CALL :Log
    CALL :Log_Blank
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Handle_Long_Folder
REM   Role        : Journalise un dossier a chemin long puis, si
REM                 Long_Path_Action vaut QUARANTINE, traite le dossier le
REM                 plus haut qui depasse le seuil.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Long_Path_Count, Long_Path_Action, Max_Cmd_Path_Len,
REM                 Profile, Item_Path
REM   Ecrit       : Long_Before, Parent_Len, Log_Msg
REM   Appelle     : Report_Long_Path, String_Length, Log,
REM                 Quarantine_Long_Folder
REM   Appele par  : Step_13_List_Long_Folder_Paths, For_Each_Folder
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0; transfert par GOTO Quarantine_Long_Folder
REM --------------------------------------------------------------------------
:Handle_Long_Folder
    SET "Long_Before=%Long_Path_Count%"
    CALL :Report_Long_Path
    IF "%Long_Path_Count%"=="%Long_Before%" EXIT /B 0
    IF /I NOT "%Long_Path_Action%"=="QUARANTINE" EXIT /B 0
    REM Un parent deja trop long sera deplace avec tout son contenu
    CALL :String_Length Item_Name Name_Len
    SET /A "Parent_Len=Path_Len-Name_Len-1"
    IF %Parent_Len% GTR %Max_Cmd_Path_Len% EXIT /B 0
    IF "%Profile%"=="Real" GOTO :Quarantine_Long_Folder
    SET "Log_Msg=[NOT APPLIED QUARANTINE: LONG FOLDER PATH] %Item_Path%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Quarantine_Long_Folder
REM   Role        : Deplace un dossier a chemin long vers un nom court dans
REM                 Quarantine_Run_Dir\_Long_Paths (ROBOCOPY gere les chemins
REM                 longs).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Name, Quarantine_Run_Dir, Item_Path
REM   Ecrit       : Long_Moved_Index, Short_Name, Long_Target,
REM                 Quarantine_Count_Dir, Log_Msg
REM   Appelle     : Log, Quarantine_Long_Failed
REM   Appele par  : Handle_Long_Folder
REM   Commandes   : MOVE, ROBOCOPY
REM   Retour      : EXIT /B 0; transfert par GOTO Quarantine_Long_Failed
REM --------------------------------------------------------------------------
:Quarantine_Long_Folder
    SET /A "Long_Moved_Index+=1"
    SET "Short_Name=%Item_Name:~0,40%"
    SET "Long_Target=%Quarantine_Run_Dir%\_Long_Paths\%Long_Moved_Index%_%Short_Name%"
    ROBOCOPY "%Item_Path%" "%Long_Target%" /E /MOVE /R:1 /W:1 /NFL /NDL /NJH /NJS /NP >NUL 2>&1
    IF ERRORLEVEL 8 GOTO :Quarantine_Long_Failed
    SET /A "Quarantine_Count_Dir+=1"
    SET "Log_Msg=[QUARANTINED: LONG FOLDER PATH] %Item_Path% -> %Long_Target%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Quarantine_Long_Failed
REM   Role        : Compte et journalise l'echec du deplacement d'un dossier
REM                 long.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Path_Len
REM   Ecrit       : Error_Count_Dir, Log_Msg
REM   Appelle     : Log
REM   Appele par  : Quarantine_Long_Folder
REM   Commandes   : ROBOCOPY
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Quarantine_Long_Failed
    SET /A "Error_Count_Dir+=1"
    SET "Log_Msg=[ERROR Long folder not quarantined] %Item_Path% ; cause=ROBOCOPY ; impact=path of %Path_Len% characters remains ; level=medium"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_14_List_Files_With_Underscore
REM   Role        : Liste tous les fichiers dont le nom contient au moins un
REM                 caractere underscore (_).
REM   Detail      : ReadMe.md, section "Etape 14"
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Step_Name_14
REM   Ecrit       : Item_Label, Total_Label, Underscore_Total
REM   Appelle     : Start_Step, For_Each_File, Log_Underscore_Total,
REM                 Log_Blank, Report_Underscore
REM   Appele par  : Run_All_Steps
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_14_List_Files_With_Underscore
    CALL :Start_Step "%Step_Name_14%"
    SET "Item_Label=LIST-ALL-FILES-CONTAINING-UNDERSCORES"
    SET "Total_Label=files"
    SET "Underscore_Total=0"
    CALL :For_Each_File Report_Underscore
    CALL :Log_Underscore_Total
    CALL :Log_Blank
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Report_Underscore
REM   Role        : Journalise un nom contenant _.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Underscore_Count, Item_Label
REM   Ecrit       : Item_Name, Underscore_Total, Log_Msg
REM   Appelle     : Count_Underscores, Log
REM   Appele par  : Step_14_List_Files_With_Underscore,
REM                 Step_15_List_Folders_With_Underscore, For_Each_File,
REM                 For_Each_Folder
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Report_Underscore
    FOR %%G IN ("%Item_Path%") DO SET "Item_Name=%%~nxG"
    CALL :Count_Underscores
    IF "%Underscore_Count%"=="0" EXIT /B 0
    SET /A "Underscore_Total+=1"
    SET "Log_Msg=[%Item_Label%] Name: %Item_Name% | Underscore count: %Underscore_Count% | Path: %Item_Path%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Count_Underscores
REM   Role        : Compte les _ de Item_Name.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Name
REM   Ecrit       : Count_Work, Len_Diff, Underscore_Count
REM   Appelle     : String_Length
REM   Appele par  : Report_Underscore
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Count_Underscores
    SETLOCAL ENABLEDELAYEDEXPANSION
    SET "Count_Work=!Item_Name!"
    CALL :String_Length Count_Work Len_Before
    SET "Count_Work=!Count_Work:_=!"
    CALL :String_Length Count_Work Len_After
    SET /A "Len_Diff=Len_Before-Len_After"
    ENDLOCAL & SET "Underscore_Count=%Len_Diff%"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Log_Underscore_Total
REM   Role        : Journalise le total.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Total_Label, Underscore_Total
REM   Ecrit       : Log_Msg
REM   Appelle     : Log
REM   Appele par  : Step_14_List_Files_With_Underscore,
REM                 Step_15_List_Folders_With_Underscore
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Log_Underscore_Total
    SET "Log_Msg=[Total %Total_Label% whose name contains at least one underscore] %Underscore_Total%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_15_List_Folders_With_Underscore
REM   Role        : Liste tous les dossiers dont le nom contient au moins un
REM                 caractere underscore (_).
REM   Detail      : ReadMe.md, section "Etape 15"
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Step_Name_15
REM   Ecrit       : Item_Reason, Item_Label, Total_Label, Underscore_Total
REM   Appelle     : Start_Step, For_Each_Folder, Log_Underscore_Total,
REM                 Log_Blank, Report_Underscore
REM   Appele par  : Run_All_Steps
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_15_List_Folders_With_Underscore
    CALL :Start_Step "%Step_Name_15%"
    SET "Item_Reason=LIST-ALL-FOLDERS-CONTAINING-UNDERSCORES"
    SET "Item_Label=UNDERSCORE FOLDER"
    SET "Total_Label=folders"
    SET "Underscore_Total=0"
    CALL :For_Each_Folder Report_Underscore
    CALL :Log_Underscore_Total
    CALL :Log_Blank
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_16_Generation_And_Updating_External_Test_Files
REM   Role        : Gate de version : si Script_Version a change (ou fichier
REM                 version absent), regenere les 4 suites de tests externes
REM                 (Unit, Integration, Regression, Usability) a partir des
REM                 modeles et de eBibliothequeMetadata.ini, puis les execute
REM                 et produit un rapport consolide.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Step_Name_16, Profile, Generate_Run_Dir,
REM                 eBibliotheque_Testing
REM   Ecrit       : Item_Reason, Log_Msg, Expected_Test_Script_Version,
REM                 Run_Tests_In_Step_16, Files_Created, Files_Failed,
REM                 Files_Total, Tests_Failed, Unit_Test_Status,
REM                 Integration_Test_Status, Regression_Test_Status,
REM                 Usability_Test_Status, Integrity_Test_Status,
REM                 Version_Test_Status, Suite_Test_Status, Suite_Console,
REM                 Gate_Failed
REM   Appelle     : Start_Step, Check_Version_Change, Log_Blank, Log,
REM                 Step_16_Init, Step_16_Create_All_Test_Suites,
REM                 Step_16_Run_All_Test_Suites, Step_16_Write_Summary_Log,
REM                 Step_16_Report
REM   Appele par  : Run_All_Steps
REM   Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
REM                 /TEST (rien n'est modifie hors mode Real)
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0, %ERRORLEVEL%
REM --------------------------------------------------------------------------
:Step_16_Generation_And_Updating_External_Test_Files
    CALL :Start_Step "%Step_Name_16%"
    SET "Item_Reason=UNIT-INTEGRATION-REGRESSION-USABILITY TESTING"
    CALL :Check_Version_Change
    IF ERRORLEVEL 1 (
        CALL :Log_Blank
        EXIT /B 0
    )

    IF /I NOT "%Profile%"=="Real" (
        SET "Log_Msg=[NOT APPLIED GENERATE: test suites] Profile=%Profile% - %Generate_Run_Dir%"
        CALL :Log
        CALL :Log_Blank
        EXIT /B 0
    )

    SET "Expected_Test_Script_Version=1"
    REM Mettre Run_Tests_In_Step_16=1 pour executer les suites durant l'etape, 0 pour generation seule
    IF NOT DEFINED Run_Tests_In_Step_16 SET "Run_Tests_In_Step_16=1"

    SET "Files_Created=0"
    SET "Files_Failed=0"
    SET "Files_Total=0"
    SET "Tests_Failed=0"
    SET "Suites_Total=7"
    SET "Suites_Run=0"
    SET "Suites_Passed=0"
    SET "Suites_Failed=0"

    SET "Unit_Test_Status=NOT_RUN"
    SET "Integration_Test_Status=NOT_RUN"
    SET "Regression_Test_Status=NOT_RUN"
    SET "Usability_Test_Status=NOT_RUN"
    SET "Integrity_Test_Status=NOT_RUN"
    SET "Version_Test_Status=NOT_RUN"
    SET "Suite_Test_Status=NOT_RUN"
    SET "Suite_Console="

    CALL :Step_16_Init
    IF ERRORLEVEL 1 (
        SET "Gate_Failed=%Gate_Failed% 16"
        EXIT /B 1
    )

    REM Un echec de generation n'interrompt pas l'étape : le rapport est toujours produit
    CALL :Step_16_Create_All_Test_Suites

    REM eBibliotheque_Testing : interdit la recursion quand une suite relance ce programme
    IF DEFINED eBibliotheque_Testing (
        SET "Log_Msg=[INFO Nested run] test suites are not launched again"
        CALL :Log
    ) ELSE IF NOT "%Run_Tests_In_Step_16%"=="1" (
        SET "Log_Msg=[INFO Test suites disabled] Run_Tests_In_Step_16=%Run_Tests_In_Step_16%"
        CALL :Log
    ) ELSE (
        CALL :Step_16_Run_All_Test_Suites
    )

    CALL :Step_16_Write_Summary_Log
    IF ERRORLEVEL 1 (
        SET "Gate_Failed=%Gate_Failed% 16"
    )

    CALL :Step_16_Report
    IF ERRORLEVEL 1 (
        SET "Gate_Failed=%Gate_Failed% 16"
    )
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_16_Init
REM   Role        : Prepare les noms de fichiers de test et de resultat.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Generate_Run_Dir, Unit_Testing, Project_Name,
REM                 Integration_Testing,
REM                 Regression_Testing,
REM                 Usability_Testing, Log_Dir,
REM                 Log_Prefix, Run_Timestamp
REM   Ecrit       : Unit_Testing, Integration_Testing, Regression_Testing,
REM                 Usability_Testing, Unit_Testing_File,
REM                 Integration_Testing_File, Regression_Testing_File,
REM                 Usability_Testing_File, Summary_Result_Test_File
REM   Appelle     : aucun
REM   Appele par  : Step_16_Generation_And_Updating_External_Test_Files
REM   Commandes   : MD
REM   Retour      : EXIT /B 1699, 0
REM --------------------------------------------------------------------------
:Step_16_Init
    SET "Unit_Testing=UnitTesting"
    SET "Integration_Testing=IntegrationTesting"
    SET "Regression_Testing=RegressionTesting"
    SET "Usability_Testing=UsabilityTesting"

    IF NOT EXIST "%Generate_Run_Dir%\" (
        MD "%Generate_Run_Dir%" >NUL 2>&1
        IF ERRORLEVEL 1 (
            ECHO [ERROR Cannot create or access folder %Generate_Run_Dir%]
            EXIT /B 1699
        )
    )

    SET "Unit_Testing_File=%Generate_Run_Dir%\%Unit_Testing%%Project_Name%.bat"
    SET "Integration_Testing_File=%Generate_Run_Dir%\%Integration_Testing%%Project_Name%.bat"
    SET "Regression_Testing_File=%Generate_Run_Dir%\%Regression_Testing%%Project_Name%.bat"
    SET "Usability_Testing_File=%Generate_Run_Dir%\%Usability_Testing%%Project_Name%.bat"

    SET "Summary_Result_Test_File=%Log_Dir%\Summary_Result_Test_File_%Log_Prefix%%Run_Timestamp%.log"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_16_Create_All_Test_Suites
REM   Role        : Genere les quatre suites.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Unit_Testing_File, Integration_Testing_File,
REM                 Regression_Testing_File, Usability_Testing_File
REM   Ecrit       : aucun
REM   Appelle     : Step_16_Generate_Test_File
REM   Appele par  : Step_16_Generation_And_Updating_External_Test_Files
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_16_Create_All_Test_Suites
    CALL :Step_16_Generate_Test_File "%Unit_Testing_File%" Unit
    CALL :Step_16_Generate_Test_File "%Integration_Testing_File%" Integration
    CALL :Step_16_Generate_Test_File "%Regression_Testing_File%" Regression
    CALL :Step_16_Generate_Test_File "%Usability_Testing_File%" Usability
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_16_Generate_Test_File
REM   Role        : Genere la suite parametre 1 de type parametre 2.
REM   Parametres  : 1 = chemin du fichier de suite a creer; 2 = type (Unit,
REM                 Integration, Regression, Usability)
REM   Lit         : EA_Dir, Project_Name, Expected_Test_Script_Version
REM   Ecrit       : Metadata_File, Files_Created, Log_Msg
REM   Appelle     : Log, Step_16_Metadata_Missing, Step_16_Generation_Failed,
REM                 Step_16_Generate_Unit_Testing,
REM                 Step_16_Generate_Integration_Testing,
REM                 Step_16_Generate_Regression_Testing,
REM                 Step_16_Generate_Usability_Testing
REM   Appele par  : Step_16_Create_All_Test_Suites
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0, 1; transfert par GOTO Step_16_Metadata_Missing,
REM                 Step_16_Generation_Failed
REM --------------------------------------------------------------------------
:Step_16_Generate_Test_File
    SET "Metadata_File=%EA_Dir%\%Project_Name%Metadata.ini"
    IF NOT EXIST "%Metadata_File%" SET "Metadata_File=%EA_Dir%\%Project_Name%\%Project_Name%Metadata.ini"
    IF NOT EXIST "%Metadata_File%" GOTO :Step_16_Metadata_Missing
    >"%~1" ECHO @ECHO OFF
    >>"%~1" ECHO SETLOCAL ENABLEEXTENSIONS DISABLEDELAYEDEXPANSION
    >>"%~1" ECHO REM TEST_SCRIPT_VERSION=%Expected_Test_Script_Version%
    >>"%~1" ECHO REM GENERATED_BY=%Project_Name%
    >>"%~1" ECHO REM TEST_TYPE=%~2
    >>"%~1" ECHO REM TEST CASES

    CALL :Step_16_Generate_%~2_Testing "%~1"
    IF ERRORLEVEL 1 (
        CALL :Step_16_Generation_Failed
        EXIT /B 1
    )
    >>"%~1" ECHO ECHO [PASS %~2 Testing]
    >>"%~1" ECHO EXIT /B 0
    >>"%~1" ECHO :Failed
    >>"%~1" ECHO EXIT /B 1
    IF NOT EXIST "%~1" GOTO :Step_16_Generation_Failed
    SET /A "Files_Created+=1"
    SET "Log_Msg=[INFO Test generated] %~2"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_16_Metadata_Missing
REM   Role        : Signale l'absence du fichier de metadonnees.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Project_Name, EA_Dir
REM   Ecrit       : Log_Msg
REM   Appelle     : Log
REM   Appele par  : Step_16_Generate_Test_File
REM   Commandes   : internes uniquement
REM   Retour      : enchaine sur Step_16_Generation_Failed
REM --------------------------------------------------------------------------
:Step_16_Metadata_Missing
    SET "Log_Msg=[ERROR %Project_Name%Metadata.ini not found in] %EA_Dir%"
    CALL :Log

REM --------------------------------------------------------------------------
REM :Step_16_Generation_Failed
REM   Role        : Compte un echec de generation.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : Files_Failed
REM   Appelle     : aucun
REM   Appele par  : Step_16_Generate_Test_File
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 1
REM --------------------------------------------------------------------------
:Step_16_Generation_Failed
    SET /A "Files_Failed+=1"
    EXIT /B 1

REM Unit : the step 16 label exists in the program
REM --------------------------------------------------------------------------
REM :Step_16_Generate_Unit_Testing
REM   Role        : Ecrit le cas de test unitaire.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Script_Path
REM   Ecrit       : aucun
REM   Appelle     : aucun
REM   Appele par  : aucun appel direct
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_16_Generate_Unit_Testing
    >>"%~1" ECHO FINDSTR /B /I /L /C:":Step_16_Generation_And_Updating_External_Test_Files" "%Script_Path%" ^>NUL
    >>"%~1" ECHO IF ERRORLEVEL 1 GOTO :Failed
    EXIT /B 0

REM Integration : every Dependency_N of the metadata file exists
REM --------------------------------------------------------------------------
REM :Step_16_Generate_Integration_Testing
REM   Role        : Ecrit les cas de test des dependances.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Metadata_File, Root_Dir, Test_Project_Dir
REM   Ecrit       : Dependency_List
REM   Appelle     : aucun
REM   Appele par  : aucun appel direct
REM   Commandes   : FINDSTR
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_16_Generate_Integration_Testing
    SET "Dependency_List="
    FOR /F "tokens=1,* delims==" %%A IN ('FINDSTR /R /I /C:"^Dependency_[0-9][0-9]*=" "%Metadata_File%"') DO CALL SET "Dependency_List=%%Dependency_List%% %%B"
    FOR %%D IN (%Dependency_List%) DO >>"%~1" ECHO IF NOT EXIST "%Root_Dir%\%%D" IF NOT EXIST "%Test_Project_Dir%\%%D" GOTO :Failed
    EXIT /B 0

REM Regression : two calls of the help give the same output
REM --------------------------------------------------------------------------
REM :Step_16_Generate_Regression_Testing
REM   Role        : Ecrit le cas de test de stabilite de l'aide.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Script_Path
REM   Ecrit       : File_System_Run_Dir
REM   Appelle     : aucun
REM   Appele par  : aucun appel direct
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_16_Generate_Regression_Testing
    >>"%~1" ECHO CALL "%Script_Path%" "/?" ^>"%%File_System_Run_Dir%%\Expected_Results.txt"
    >>"%~1" ECHO IF ERRORLEVEL 1 GOTO :Failed
    >>"%~1" ECHO CALL "%Script_Path%" "/?" ^>"%%File_System_Run_Dir%%\Actual_Results.txt"
    >>"%~1" ECHO IF ERRORLEVEL 1 GOTO :Failed
    >>"%~1" ECHO FC /B "%%File_System_Run_Dir%%\Expected_Results.txt" "%%File_System_Run_Dir%%\Actual_Results.txt" ^>NUL
    >>"%~1" ECHO IF ERRORLEVEL 1 GOTO :Failed
    EXIT /B 0

REM Usability : the help is available and documents the usage
REM --------------------------------------------------------------------------
REM :Step_16_Generate_Usability_Testing
REM   Role        : Ecrit le cas de test d'utilisabilite.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Script_Path
REM   Ecrit       : aucun
REM   Appelle     : aucun
REM   Appele par  : aucun appel direct
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_16_Generate_Usability_Testing
    >>"%~1" ECHO CALL "%Script_Path%" "/?" ^| FINDSTR /B /L /C:"USAGE" ^>NUL
    >>"%~1" ECHO IF ERRORLEVEL 1 GOTO :Failed
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_16_Run_All_Test_Suites
REM   Role        : Lance uniquement la suite
REM                 TestSuiteDetailled<Project_Name>.bat, qui execute
REM                 elle-meme les six suites Unit, Integration, Regression,
REM                 Usability, CheckVersionChange et Integrity (aucun
REM                 doublon). Positionne
REM                 eBibliotheque_Testing=1 (pas de recursion de l'étape 16)
REM                 , les remet a vide ensuite, puis
REM                 releve le statut des six suites dans leurs fichiers de
REM                 resultat (Step_16_Read_Suite_Status).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Result_Project_Dir, Project_Name,
REM                 Test_Project_Dir, Test_Suite_Name, Project_Name
REM   Ecrit       : eBibliotheque_Testing,
REM                 Tests_Failed (nombre de suites en echec, au moins 1 si la
REM                 suite Test echoue)
REM   Appelle     : Step_16_Run_Test, Step_16_Read_Suite_Status, Log_Blank
REM   Appele par  : Step_16_Generation_And_Updating_External_Test_Files
REM   Commandes   : DEL
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_16_Run_All_Test_Suites
    SET "eBibliotheque_Testing=1"
    FOR %%T IN (Unit Integration Regression Usability Integrity) DO DEL /F /Q "%Result_Project_Dir%\Result%%TTesting%Project_Name%.txt" >NUL 2>&1
    DEL /F /Q "%Result_Project_Dir%\ResultCheckVersionChange%Project_Name%.txt" >NUL 2>&1
    CALL :Step_16_Run_Test "%Test_Project_Dir%\%Test_Suite_Name%%Project_Name%.bat" "Suite"
    SET "eBibliotheque_Testing="

    CALL :Step_16_Read_Suite_Status Unit
    CALL :Step_16_Read_Suite_Status Integration
    CALL :Step_16_Read_Suite_Status Regression
    CALL :Step_16_Read_Suite_Status Usability
    CALL :Step_16_Read_Suite_Status Integrity
    CALL :Step_16_Read_Suite_Status CheckVersionChange

    REM Suite Test en echec sans aucune sous-suite identifiee en echec : au moins 1
    IF /I "%Suite_Test_Status%"=="FAIL" IF "%Tests_Failed%"=="0" SET /A Tests_Failed+=1
    CALL :Log_Blank
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_16_Read_Suite_Status
REM   Role        : Releve le statut d'une des six suites lancees par la
REM                 suite Test. Lit
REM                 Result_Project_Dir\Result<Type>Testing<Project_Name>.txt
REM                 (ResultCheckVersionChange<Project_Name>.txt pour le type
REM                 CheckVersionChange) :
REM                 absent = NOT_RUN ; contient une ligne [FAIL] = FAIL ;
REM                 sinon PASS. Ne relance aucune suite. Chaque suite en echec
REM                 (FAIL) incremente Tests_Failed de 1, de sorte que le
REM                 compteur donne le nombre de suites en echec.
REM   Parametres  : 1 = type (Unit, Integration, Regression, Usability,
REM                 Integrity ou CheckVersionChange)
REM   Lit         : Result_Project_Dir, Project_Name
REM   Ecrit       : Result_Test_Suites_File, Suite_Result_Stem, Tests_Failed
REM   Appelle     : Step_16_Set_Test_Status
REM   Appele par  : Step_16_Run_All_Test_Suites
REM   Commandes   : FINDSTR
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_16_Read_Suite_Status
    SET "Suite_Result_Stem=Result%~1Testing"
    IF /I "%~1"=="CheckVersionChange" SET "Suite_Result_Stem=Result%~1"
    SET "Result_Test_Suites_File=%Result_Project_Dir%\%Suite_Result_Stem%%Project_Name%.txt"

    IF NOT EXIST "%Result_Test_Suites_File%" (
        CALL :Step_16_Set_Test_Status "%~1" "NOT_RUN"
        SET /A Tests_Failed+=1
        EXIT /B 0
    )
    FINDSTR /B /L /C:"[FAIL]" "%Result_Test_Suites_File%" >NUL 2>&1
    IF ERRORLEVEL 1 (
        CALL :Step_16_Set_Test_Status "%~1" "PASS"
    ) ELSE (
        CALL :Step_16_Set_Test_Status "%~1" "FAIL"
        SET /A Tests_Failed+=1
    )
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_16_Run_Test
REM   Role        : Execute la suite parametre 1 dans un CMD enfant et retient
REM                 son statut (PASS, FAIL ou MISSING) sous le type parametre
REM                 2. 1) Si la suite n'existe pas dans Test_Project_Dir
REM                 (premiere execution), elle est prise dans Generate_Run_Dir ;
REM                 sinon statut MISSING. 2) Le dossier de travail horodate de
REM                 la suite (Project_Name_TYPE_horodate) est cree par la
REM                 suite elle-meme (=Test_Run_Dir). 3) Un code retour non nul donne FAIL ; seule
REM                 l'absence de la suite (MISSING) incremente Tests_Failed ici,
REM                 les echecs sont comptes suite par suite par
REM                 Step_16_Read_Suite_Status.
REM   Parametres  : 1 = chemin de la suite a executer; 2 = type (Unit,
REM                 Integration, Regression, Usability ou Suite)
REM   Lit         : Generate_Run_Dir, Result_Run_Dir,
REM                 Test_Suite_Report_Name, Project_Name, Root_Dir
REM   Ecrit       : Test_File, Test_Type, Tests_Failed, Log_Msg, Result_File,
REM                 Test_Exit_Code, Suite_Console
REM   Appelle     : Step_16_Set_Test_Status, Log
REM   Appele par  : Step_16_Run_All_Test_Suites
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_16_Run_Test
    SET "Test_File=%~1"
    REM Premiere execution : la suite generee n'est copiee dans Generate_Project_Dir qu'a l'étape 18
    IF NOT EXIST "%~1" IF EXIST "%Generate_Run_Dir%\%~nx1" SET "Test_File=%Generate_Run_Dir%\%~nx1"
    SET "Test_Type=%~2"
    IF NOT EXIST "%Test_File%" (
        CALL :Step_16_Set_Test_Status "%Test_Type%" "MISSING"
        SET /A Tests_Failed+=1
        SET "Log_Msg=[ERROR Test suite not found] %Test_File%"
        CALL :Log
        EXIT /B 0
    )
    SET "Result_File=%Result_Run_Dir%\Result%Test_Suite_Report_Name%%Project_Name%.txt"
    SET "Log_Msg=[INFO Running test suite] %~nx1 - suites folder: %Test_Run_Dir%"
    CALL :Log
    "%ComSpec%" /D /C ""%Test_File%" "/ROOT:%Root_Dir%"" >"%Result_File%" 2>&1
    SET "Test_Exit_Code=%ERRORLEVEL%"
    SET "Suite_Console=%Result_File%"
    IF NOT "%Test_Exit_Code%"=="0" (
        CALL :Step_16_Set_Test_Status "%Test_Type%" "FAIL"
        SET "Log_Msg=[ERROR Test suite failed] exit code %Test_Exit_Code%, console copied in the test report"
        CALL :Log
    ) ELSE (
        CALL :Step_16_Set_Test_Status "%Test_Type%" "PASS"
    )
    SET "Log_Msg=[INFO Test suite finished] %~nx1 - console: %Result_File%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_16_Set_Test_Status
REM   Role        : Memorise le statut parametre 2 du type parametre 1.
REM   Parametres  : 1 = type de suite; 2 = statut (PASS, FAIL, MISSING,
REM                 NOT_RUN)
REM   Lit         : aucun
REM   Ecrit       : Unit_Test_Status, Integration_Test_Status,
REM                 Regression_Test_Status, Usability_Test_Status,
REM                 Integrity_Test_Status, Version_Test_Status,
REM                 Suite_Test_Status
REM   Appelle     : aucun
REM   Appele par  : Step_16_Read_Suite_Status, Step_16_Run_Test
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_16_Set_Test_Status
    IF /I "%~1"=="Unit" SET "Unit_Test_Status=%~2"
    IF /I "%~1"=="Integration" SET "Integration_Test_Status=%~2"
    IF /I "%~1"=="Regression" SET "Regression_Test_Status=%~2"
    IF /I "%~1"=="Usability" SET "Usability_Test_Status=%~2"
    IF /I "%~1"=="Integrity" SET "Integrity_Test_Status=%~2"
    IF /I "%~1"=="CheckVersionChange" SET "Version_Test_Status=%~2"
    IF /I "%~1"=="Suite" SET "Suite_Test_Status=%~2"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_16_Count_Suites
REM   Role        : Calcule les compteurs de suites a partir des sept statuts
REM                 (Unit, Integration, Regression, Usability, Integrity,
REM                 CheckVersionChange, Test_Suite). Suites_Run = suites dont
REM                 le statut n'est pas NOT_RUN ; Suites_Passed = statut PASS ;
REM                 Suites_Failed = Suites_Run - Suites_Passed (FAIL ou
REM                 MISSING). Files_* ne compte que les fichiers generes.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Unit_Test_Status, Integration_Test_Status,
REM                 Regression_Test_Status, Usability_Test_Status,
REM                 Integrity_Test_Status, Version_Test_Status,
REM                 Suite_Test_Status
REM   Ecrit       : Suites_Total, Suites_Run, Suites_Passed, Suites_Failed
REM   Appelle     : aucun
REM   Appele par  : Step_16_Write_Summary_Log
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_16_Count_Suites
    SET "Suites_Total=7"
    SET "Suites_Run=0"
    SET "Suites_Passed=0"
    FOR %%S IN (%Unit_Test_Status% %Integration_Test_Status% %Regression_Test_Status% %Usability_Test_Status% %Integrity_Test_Status% %Version_Test_Status% %Suite_Test_Status%) DO (
        IF /I NOT "%%S"=="NOT_RUN" SET /A "Suites_Run+=1"
        IF /I "%%S"=="PASS" SET /A "Suites_Passed+=1"
    )
    SET /A "Suites_Failed=Suites_Run-Suites_Passed"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_16_Write_Summary_Log
REM   Role        : Ecrit le rapport des tests.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Project_Name, Unit_Test_Status, Integration_Test_Status,
REM                 Regression_Test_Status, Usability_Test_Status,
REM                 Integrity_Test_Status, Version_Test_Status,
REM                 Suite_Test_Status, Files_Created, Files_Failed,
REM                 Tests_Failed, Summary_Result_Test_File, Suite_Console,
REM                 Quiet_Mode
REM   Ecrit       : Log_Msg
REM   Appelle     : Step_16_Count_Suites, Log
REM   Appele par  : Step_16_Generation_And_Updating_External_Test_Files
REM   Commandes   : TYPE
REM   Retour      : EXIT /B 1, 0
REM --------------------------------------------------------------------------
:Step_16_Write_Summary_Log
    CALL :Step_16_Count_Suites
    (
        ECHO ============================================================
        ECHO %Project_Name% Test Summary
        ECHO ============================================================
        ECHO Unit_Testing ............. %Unit_Test_Status%
        ECHO Integration_Testing ...... %Integration_Test_Status%
        ECHO Regression_Testing ....... %Regression_Test_Status%
        ECHO Usability_Testing ........ %Usability_Test_Status%
        ECHO Integrity_Testing ........ %Integrity_Test_Status%
        ECHO CheckVersionChange ....... %Version_Test_Status%
        ECHO Test_Suite ............... %Suite_Test_Status%
        ECHO.
        ECHO Files_Created ............ %Files_Created%
        ECHO Files_Failed ............. %Files_Failed%
        ECHO Tests_Failed ............. %Tests_Failed%
        ECHO.
        ECHO Suites_Total ............. %Suites_Total%
        ECHO Suites_Run ............... %Suites_Run%
        ECHO Suites_Passed ............ %Suites_Passed%
        ECHO Suites_Failed ............ %Suites_Failed%
        ECHO.
    )> "%Summary_Result_Test_File%"
    IF NOT EXIST "%Summary_Result_Test_File%" EXIT /B 1
    REM Suite en echec : sa console est jointe au rapport pour donner la cause
    IF DEFINED Suite_Console IF NOT "%Suite_Test_Status%"=="PASS" (
        TYPE "%Suite_Console%" >>"%Summary_Result_Test_File%" 2>NUL
    )
    IF NOT DEFINED Quiet_Mode TYPE "%Summary_Result_Test_File%"
    SET "Log_Msg=[INFO Test report] %Summary_Result_Test_File%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_16_Report
REM   Role        : Journalise les compteurs de l'étape 16.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Files_Created, Files_Failed, Tests_Failed, Suites_Total,
REM                 Suites_Run, Suites_Passed, Suites_Failed
REM   Ecrit       : Files_Total, Log_Msg
REM   Appelle     : Log, Log_Blank
REM   Appele par  : Step_16_Generation_And_Updating_External_Test_Files
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 1699, 0
REM --------------------------------------------------------------------------
:Step_16_Report
    SET /A "Files_Total=Files_Created+Files_Failed"
    SET "Log_Msg=[SUMMARY][STEP_16]"
    CALL :Log
    SET "Log_Msg=Files_Total=%Files_Total%"
    CALL :Log
    SET "Log_Msg=Files_Created=%Files_Created%"
    CALL :Log
    SET "Log_Msg=Files_Failed=%Files_Failed%"
    CALL :Log
    SET "Log_Msg=Tests_Failed=%Tests_Failed%"
    CALL :Log
    SET "Log_Msg=Suites_Total=%Suites_Total%"
    CALL :Log
    SET "Log_Msg=Suites_Run=%Suites_Run%"
    CALL :Log
    SET "Log_Msg=Suites_Passed=%Suites_Passed%"
    CALL :Log
    SET "Log_Msg=Suites_Failed=%Suites_Failed%"
    CALL :Log
    IF %Files_Failed% GTR 0 EXIT /B 1699
    IF %Tests_Failed% GTR 0 EXIT /B 1699
    CALL :Log_Blank
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_17_Generate_Documentation_With_Enterprise_Architect
REM   Role        : Gate de version (mode Real uniquement) : invoque via
REM                 CSCRIPT les scripts Create_Repo_eBibliotheque.vbs (modele
REM                 .eap UML/ArchiMate) et Create_Doc_eBibliotheque.vbs
REM                 (documentation Word fonctionnelle et technique).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Step_Name_17, Profile, Doc_Run_Dir, Run_Step_17,
REM                 Project_EA_Dir, Project_Name, Repo_Run_Dir, Log_Dir,
REM                 Run_Timestamp, File_System_Run_Dir
REM   Ecrit       : Item_Reason, Log_Msg, Tpl_Functional, Tpl_Technical,
REM                 Pkg_Functional, Pkg_Technical, Gate_Failed, Cscript_Exe,
REM                 Create_Repository_Script, Create_Document_Script,
REM                 Model_File, Journal_File, Creation_Flag, Error_File
REM   Appelle     : Start_Step, Check_Version_Change, Log_Blank, Log,
REM                 Step_17_Failure, Create_Repository,
REM                 Add_Word_Trusted_Location, Export_Model, Generate_Catalog
REM   Appele par  : Run_All_Steps
REM   Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
REM                 /TEST (rien n'est modifie hors mode Real)
REM   Commandes   : CSCRIPT
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_17_Generate_Documentation_With_Enterprise_Architect
    CALL :Start_Step "%Step_Name_17%"
    CALL :Check_Version_Change
    IF ERRORLEVEL 1 (
        CALL :Log_Blank
        EXIT /B 0
    )
    SET "Item_Reason=GENERATE-ALL-DOCUMENTATION"

    REM Documentation uniquement en mode Real
    IF /I NOT "%Profile%"=="Real" (
        SET "Log_Msg=[NOT APPLIED GENERATE: documentation] Profile=%Profile% - %Doc_Run_Dir%"
        CALL :Log
        CALL :Log_Blank
        EXIT /B 0
    )

    SET "Tpl_Functional=Requirements Report - Details"
    SET "Tpl_Technical=Requirements Report - Details"
    IF NOT DEFINED Pkg_Functional SET "Pkg_Functional=Exigences_Et_Metier"
    IF NOT DEFINED Pkg_Technical SET "Pkg_Technical=Architecture"

    REM Run_Step_17=0 (utilise par les suites de test) : ni Enterprise Architect ni CSCRIPT
    IF "%Run_Step_17%"=="0" (
        SET "Log_Msg=[WARN] Documentation disabled by Run_Step_17=0"
        CALL :Log
        SET "Gate_Failed=%Gate_Failed% 17"
        CALL :Log_Blank
        EXIT /B 0
    )

    REM cscript 32-bit de preference (EA est souvent 32-bit)
    SET "Cscript_Exe=%SystemRoot%\SysWOW64\cscript.exe"
    IF NOT EXIST "%Cscript_Exe%" SET "Cscript_Exe=%SystemRoot%\System32\cscript.exe"
    IF NOT EXIST "%Cscript_Exe%" (
        SET "Log_Msg=[ERROR cscript.exe not found]"
        CALL :Step_17_Failure
        CALL :Log_Blank
        EXIT /B 0
    )

    REM Chemins des scripts VBS
    SET "Create_Repository_Script=%Project_EA_Dir%\Create_Repo_%Project_Name%.vbs"
    SET "Create_Document_Script=%Project_EA_Dir%\Create_Doc_%Project_Name%.vbs"

    REM Modele attendu (une seule affectation claire)
    REM Create the EA model first in the repository run folder, then copy to Outputs_Dir (step 18)
    SET "Model_File=%Repo_Run_Dir%\%Project_Name%.eap"

    REM Journaux et drapeaux
    REM Chemin journal partage avec Create_Repo / Create_Doc (VBS)
    SET "Journal_File=%Log_Dir%\Journal_Repo_And_Doc_%Project_Name%_%Run_Timestamp%.log"
    SET "Creation_Flag=%File_System_Run_Dir%\Creation.flag"
    SET "Error_File=%File_System_Run_Dir%\Cscript_Errors.txt"

    REM Verification du script de documentation (obligatoire)
    IF NOT EXIST "%Create_Document_Script%" (
        SET "Log_Msg=[ERROR VBS script not found] %Create_Document_Script%"
        CALL :Step_17_Failure
        CALL :Log_Blank
        EXIT /B 0
    )

    REM 1) Creer le depot s'il n'existe pas encore
    IF NOT EXIST "%Model_File%" CALL :Create_Repository

    REM 2) Verifier que le modele est bien present, puis generer la doc
    IF NOT EXIST "%Model_File%" (
        SET "Log_Msg=[ERROR Model still missing after creation attempt] %Model_File%"
        CALL :Step_17_Failure
        CALL :Log_Blank
        EXIT /B 0
    )

    CALL :Add_Word_Trusted_Location "%Doc_Run_Dir%"
    CALL :Export_Model

    CALL :Generate_Catalog
    CALL :Log_Blank
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Generate_Catalog
REM   Role        : Genere le catalogue Markdown des sous-routines dans
REM                 Doc_Run_Dir, journalise la sortie du generateur et
REM                 controle code, existence, taille.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Project_EA_Dir, Project_Name, Doc_Run_Dir, Log_Dir,
REM                 Run_Timestamp
REM   Ecrit       : Catalog_Script, Catalog_Out, Catalog_Log, Log_Msg
REM   Appelle     : Log, Generate_Catalog_Run
REM   Appele par  : Step_17_Generate_Documentation_With_Enterprise_Architect
REM   Commandes   : MD
REM   Retour      : EXIT /B 0; transfert par GOTO Generate_Catalog_Run
REM --------------------------------------------------------------------------
:Generate_Catalog
    SET "Catalog_Script=%Project_EA_Dir%\Generate_Catalog_%Project_Name%.bat"
    SET "Catalog_Out=%Doc_Run_Dir%\Catalog_%Project_Name%.md"
    SET "Catalog_Log=%Log_Dir%\Catalog_%Project_Name%_Output_%Run_Timestamp%.log"
    IF EXIST "%Catalog_Script%" GOTO :Generate_Catalog_Run
    SET "Log_Msg=[WARN Catalog script not found] %Catalog_Script%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Generate_Catalog_Run
REM   Role        : Execute le generateur et valide le fichier produit.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Doc_Run_Dir, Catalog_Out, Catalog_Script, Root_Dir,
REM                 Model_File, Catalog_Log
REM   Ecrit       : Log_Msg, Return_Code, Catalog_Size
REM   Appelle     : Log, Step_17_Failure
REM   Appele par  : Generate_Catalog
REM   Commandes   : DEL, MD
REM   Retour      : EXIT /B 0; transfert par GOTO Step_17_Failure
REM --------------------------------------------------------------------------
:Generate_Catalog_Run
    IF NOT EXIST "%Doc_Run_Dir%" MD "%Doc_Run_Dir%" >NUL 2>&1
    IF EXIST "%Catalog_Out%" DEL /F /Q "%Catalog_Out%" >NUL 2>&1
    SET "Log_Msg=[INFO Generating UML diagram catalog] %Catalog_Out%"
    CALL :Log
    CALL "%Catalog_Script%" "/ROOT:%Root_Dir%" "/OUT:%Catalog_Out%" "/MODEL:%Model_File%" >"%Catalog_Log%" 2>&1
    SET "Return_Code=%ERRORLEVEL%"
    FOR /F "usebackq delims=" %%L IN ("%Catalog_Log%") DO (
        SET "Log_Msg=[INFO Catalog output] %%L"
        CALL :Log
    )
    SET "Catalog_Size=0"
    IF EXIST "%Catalog_Out%" FOR %%S IN ("%Catalog_Out%") DO SET "Catalog_Size=%%~zS"
    SET "Log_Msg=[ERROR Catalog generation failed] code=%Return_Code% size=%Catalog_Size% ; cause=see Catalog output lines ; impact=UML catalog missing ; level=high"
    IF NOT "%Return_Code%"=="0" GOTO :Step_17_Failure
    IF "%Catalog_Size%"=="0" GOTO :Step_17_Failure
    SET "Log_Msg=[INFO UML diagram catalog generated successfully] %Catalog_Out%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_17_Failure
REM   Role        : Journalise Log_Msg, compte une erreur et bloque la
REM                 memorisation de la version.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : Error_Count_File, Gate_Failed
REM   Appelle     : Log
REM   Appele par  : Step_17_Generate_Documentation_With_Enterprise_Architect,
REM                 Generate_Catalog_Run
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_17_Failure
    CALL :Log
    SET /A "Error_Count_File+=1"
    SET "Gate_Failed=%Gate_Failed% 17"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Create_Repository
REM   Role        : Cree le depot EA avec Create_Repo_*.vbs.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Create_Repository_Script, Project_Name, Creation_Flag,
REM                 Cscript_Exe, Model_File, Error_File
REM   Ecrit       : Log_Msg, Return_Code
REM   Appelle     : Log, Report_Errors, Relay_Journal_To_Log
REM   Appele par  : Step_17_Generate_Documentation_With_Enterprise_Architect
REM   Commandes   : DEL, CSCRIPT
REM   Retour      : EXIT /B 1, 0
REM --------------------------------------------------------------------------
:Create_Repository
    IF NOT EXIST "%Create_Repository_Script%" (
        SET "Log_Msg=[ERROR VBS script not found] %Create_Repository_Script%"
        CALL :Log
        EXIT /B 1
    )
    SET "Log_Msg=[INFO Creating repository] %Project_Name%.eap"
    CALL :Log
    IF EXIST "%Creation_Flag%" DEL /F /Q "%Creation_Flag%" >NUL 2>&1
    REM Journal_File / Profile / Run_Timestamp / Log_Dir herites par cscript
    "%Cscript_Exe%" //NoLogo "%Create_Repository_Script%" /Model:"%Model_File%" >NUL 2>"%Error_File%"
    SET "Return_Code=%ERRORLEVEL%"
    CALL :Report_Errors
    IF NOT EXIST "%Creation_Flag%" (
        SET "Log_Msg=[ERROR Repo creation failed, code %Return_Code%] %Model_File%"
        CALL :Log
        CALL :Relay_Journal_To_Log
        EXIT /B 1
    )
    SET "Log_Msg=[INFO Repository created successfully] %Project_Name%.eap"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Export_Model
REM   Role        : Lance Create_Doc et interprete son code retour.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Doc_Run_Dir, Model_File, Cscript_Exe,
REM                 Create_Document_Script, Tpl_Functional, Tpl_Technical,
REM                 Pkg_Functional, Pkg_Technical, Error_File, Journal_File
REM   Ecrit       : Log_Msg, Return_Code, Gate_Failed, Error_Count_File
REM   Appelle     : Log, Report_Errors, Relay_Journal_To_Log, Log_Blank
REM   Appele par  : Step_17_Generate_Documentation_With_Enterprise_Architect
REM   Commandes   : DEL, CSCRIPT
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Export_Model
    IF EXIST "%Doc_Run_Dir%\_SUCCESS.flag" DEL /F /Q "%Doc_Run_Dir%\_SUCCESS.flag" >NUL 2>&1
    SET "Log_Msg=[INFO Generating documentation] Model=%Model_File% -> Doc_Run_Dir=%Doc_Run_Dir%"
    CALL :Log

    "%Cscript_Exe%" //NoLogo "%Create_Document_Script%" ^
        /Model:"%Model_File%" ^
        /Doc_Run_Dir:"%Doc_Run_Dir%" ^
        /Tpl_Functional:"%Tpl_Functional%" ^
        /Tpl_Technical:"%Tpl_Technical%" ^
        /Pkg_Functional:"%Pkg_Functional%" ^
        /Pkg_Technical:"%Pkg_Technical%" ^
        >NUL 2>"%Error_File%"

    SET "Return_Code=%ERRORLEVEL%"
    CALL :Report_Errors

    REM Succes declare par cscript mais flag absent = echec inattendu
    IF "%Return_Code%"=="0" IF NOT EXIST "%Doc_Run_Dir%\_SUCCESS.flag" SET "Return_Code=99"

    IF "%Return_Code%"=="0" (
        SET "Log_Msg=[INFO Documentation generated] %Doc_Run_Dir%"
    ) ELSE IF "%Return_Code%"=="10" (
        SET "Log_Msg=[WARN Documentation generated with warnings] %Doc_Run_Dir%"
    ) ELSE (
        SET "Log_Msg=[ERROR Documentation failed, code %Return_Code%, see %Journal_File%]"
        SET "Gate_Failed=%Gate_Failed% 17"
        SET /A "Error_Count_File+=1"
    )
    CALL :Log
    CALL :Relay_Journal_To_Log
    CALL :Log_Blank
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Relay_Journal_To_Log
REM   Role        : Relaye chaque ligne de Journal_File vers la trace commune
REM                 en conservant le format etape 17 : timestamp [Profile]
REM                 [Step 17] [SEVERITY] message (pas de re-prefixage via
REM                 :Log).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Journal_File, Log_File, Quiet_Mode
REM   Ecrit       : aucun
REM   Appelle     : aucun
REM   Appele par  : Create_Repository, Export_Model
REM   Commandes   : FOR /F
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Relay_Journal_To_Log
    REM Relaye les lignes VBS telles quelles (format etape 17 deja complet :
    REM timestamp [Profile] [Step 17] [SEVERITY] message). Pas de re-prefixage.
    REM Le journal est ecrit par les VBS en UTF-8 sans BOM et relu sous CHCP 65001 :
    REM lecture directe par FOR /F (pas de TYPE) et sans expansion retardee, pour
    REM conserver les accents et les caracteres speciaux du message.
    IF NOT EXIST "%Journal_File%" EXIT /B 0
    IF DEFINED Log_File (
        FOR /F "usebackq delims=" %%L IN ("%Journal_File%") DO >>"%Log_File%" ECHO(%%L
    )
    IF NOT DEFINED Quiet_Mode (
        FOR /F "usebackq delims=" %%L IN ("%Journal_File%") DO ECHO(%%L
    )
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Report_Errors
REM   Role        : Recopie les erreurs de CSCRIPT dans la trace commune.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Error_File, Quiet_Mode
REM   Ecrit       : aucun
REM   Appelle     : aucun
REM   Appele par  : Create_Repository, Export_Model
REM   Ecrit       : Oem_Code_Page
REM   Commandes   : REG, CHCP, DEL, TYPE
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Report_Errors
    IF NOT EXIST "%Error_File%" EXIT /B 0
    REM CSCRIPT ecrit ses erreurs (stderr) dans la page de codes OEM, pas en UTF-8 :
    REM la console passe temporairement en OEM pour afficher les accents correctement.
    IF NOT DEFINED Quiet_Mode (
        SET "Oem_Code_Page=850"
        FOR /F "tokens=3" %%C IN ('REG QUERY "HKLM\SYSTEM\CurrentControlSet\Control\Nls\CodePage" /v OEMCP 2^>NUL') DO SET "Oem_Code_Page=%%C"
        CHCP %Oem_Code_Page% >NUL 2>&1
        TYPE "%Error_File%"
        CHCP 65001 >NUL 2>&1
    )
    DEL /F /Q "%Error_File%" >NUL 2>&1
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Step_18_Copy_Retained_Items
REM   Role        : Gate de version (mode Real) : deplace les fichiers retenus
REM                 vers Library_Run_Dir en reproduisant l'arborescence, puis
REM                 publie depot EA, documentation, tests generes et resultats
REM                 dans leurs dossiers de sortie.
REM   Detail      : ReadMe.md, section "Etape 18"
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Step_Name_18, Profile, Outputs_DOC_EA_Dir,
REM                 Generate_Project_Dir, Repo_Run_Dir, Outputs_Dir,
REM                 Doc_Run_Dir, Generate_Run_Dir, Result_Run_Dir,
REM                 Result_Project_Dir
REM   Ecrit       : Item_Reason
REM   Appelle     : Start_Step, Log_Blank, Check_Version_Change,
REM                 Backup_ReadMe, For_Each_File, Copy_Repo_Files,
REM                 Copy_Doc_Folders, Copy_Generate_Files, Copy_Result_Files,
REM                 Move_Library_Files
REM   Appele par  : Run_All_Steps
REM   Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
REM                 /TEST (rien n'est modifie hors mode Real)
REM   Commandes   : MD, MOVE
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_18_Copy_Retained_Items
    CALL :Start_Step "%Step_Name_18%"
    SET "Item_Reason=MOVE-RETAINED-FILES AND FOLDERS"
    IF NOT "%Profile%"=="Real" (
        CALL :Log_Blank
        EXIT /B 0
    )
    CALL :Check_Version_Change

    IF ERRORLEVEL 1 (
        CALL :Log_Blank
        EXIT /B 0
    )

    IF NOT EXIST "%Outputs_DOC_EA_Dir%\" MD "%Outputs_DOC_EA_Dir%" >NUL 2>&1
    IF NOT EXIST "%Generate_Project_Dir%\" MD "%Generate_Project_Dir%" >NUL 2>&1

    CALL :Backup_ReadMe
    CALL :For_Each_File Move_Library_Files
    CALL :Copy_Repo_Files "%Repo_Run_Dir%" "%Outputs_Dir%"
    CALL :Copy_Doc_Folders "%Doc_Run_Dir%" "%Outputs_DOC_EA_Dir%"
    CALL :Copy_Generate_Files "%Generate_Run_Dir%" "%Generate_Project_Dir%"
    CALL :Copy_Result_Files "%Result_Run_Dir%" "%Result_Project_Dir%"
    CALL :Log_Blank
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Backup_ReadMe
REM   Role        : Copie ReadMe.md dans le dossier du depot de l'execution
REM                 (Repo_Run_Dir).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Root_Dir, Repo_Run_Dir
REM   Ecrit       : Readme_File, Readme_Backup, Log_Msg
REM   Appelle     : Log
REM   Appele par  : Step_18_Copy_Retained_Items
REM   Commandes   : COPY, MD
REM   Retour      : EXIT /B 1, 0
REM --------------------------------------------------------------------------
:Backup_ReadMe
    SET "Readme_File=%Root_Dir%\ReadMe.md"
    IF EXIST "%Readme_File%" (
        SET "Readme_Backup=%Repo_Run_Dir%\ReadMe.md"
        COPY /Y "%Readme_File%" "%Readme_Backup%" >NUL
        IF ERRORLEVEL 1 (
            SET "Log_Msg=[ERROR Unable to create backup of ReadMe.md: "%Readme_Backup%]"
            CALL :Log
            EXIT /B 1
        )
        SET "Log_Msg=[INFO Backup created: "%Readme_Backup%]"
        CALL :Log
    ) ELSE (
        SET "Log_Msg=[WARNING ReadMe.md not found: "%Readme_File%]"
        CALL :Log
    )
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Move_Library_Files
REM   Role        : Deplace un fichier vers la bibliotheque sans ecraser.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Profile, Target_Dir, Same_Content, Item_Path, Final_Name
REM   Ecrit       : Moved_Count, Log_Msg
REM   Appelle     : Set_Target_Dir, Resolve_Collision, Log,
REM                 Move_Library_File_Duplicate, Move_Library_File_Simulated,
REM                 Move_Library_File_Failed
REM   Appele par  : Step_18_Copy_Retained_Items, For_Each_File
REM   Commandes   : ATTRIB, MD, MOVE
REM   Retour      : EXIT /B 0; transfert par GOTO Move_Library_File_Duplicate,
REM                 Move_Library_File_Simulated, Move_Library_File_Failed
REM --------------------------------------------------------------------------
:Move_Library_Files
    CALL :Set_Target_Dir Library_Run_Dir
    IF "%Profile%"=="Real" IF NOT EXIST "%Target_Dir%\" MD "%Target_Dir%" >NUL 2>&1
    CALL :Resolve_Collision
    IF DEFINED Same_Content GOTO :Move_Library_File_Duplicate
    IF NOT "%Profile%"=="Real" GOTO :Move_Library_File_Simulated
    ATTRIB -H -S "%Item_Path%" >NUL 2>&1
    MOVE /Y "%Item_Path%" "%Target_Dir%\%Final_Name%" >NUL 2>&1
    IF ERRORLEVEL 1 GOTO :Move_Library_File_Failed
    SET /A "Moved_Count+=1"
    SET "Log_Msg=[MOVED TO LIBRARY] %Item_Path% -> %Final_Name%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Move_Library_File_Duplicate
REM   Role        : Met en quarantaine un doublon de la bibliotheque.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : Item_Reason
REM   Appelle     : Op_Quarantine
REM   Appele par  : Move_Library_Files
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO Op_Quarantine
REM --------------------------------------------------------------------------
:Move_Library_File_Duplicate
    SET "Item_Reason=DUPLICATE FILE"
    GOTO :Op_Quarantine

REM --------------------------------------------------------------------------
REM :Move_Library_File_Simulated
REM   Role        : Journalise le deplacement non applique.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Final_Name
REM   Ecrit       : Log_Msg
REM   Appelle     : Log
REM   Appele par  : Move_Library_Files
REM   Commandes   : MOVE
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Move_Library_File_Simulated
    SET "Log_Msg=[NOT APPLIED MOVE TO LIBRARY] %Item_Path% -> %Final_Name%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Move_Library_File_Failed
REM   Role        : Journalise l'echec du deplacement.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path
REM   Ecrit       : Error_Count_File, Log_Msg
REM   Appelle     : Log
REM   Appele par  : Move_Library_Files
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Move_Library_File_Failed
    SET /A "Error_Count_File+=1"
    SET "Log_Msg=[ERROR Failed moving file] %Item_Path%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Copy_Repo_Files
REM   Role        : Copie un depot EA absent des sorties.
REM   Parametres  : 1 = dossier source (Repo_Run_Dir); 2 = dossier cible
REM                 (Outputs_Dir)
REM   Lit         : aucun
REM   Ecrit       : aucun
REM   Appelle     : Copy_File
REM   Appele par  : Step_18_Copy_Retained_Items
REM   Commandes   : MD
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Copy_Repo_Files
    REM Never overwrite an existing repo of the project
    IF NOT EXIST "%~2\" MD "%~2" >NUL 2>&1
    FOR %%F IN ("%~1\*.eap") DO CALL :Copy_File "%%~fF" "%~2"
    FOR %%F IN ("%~1\*.md") DO CALL :Copy_File "%%~fF" "%~2"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Copy_Doc_Folders
REM   Role        : Copy Word docs and related files from Doc_Run_Dir to
REM                 target folder.
REM   Parametres  : 1 = dossier source (Doc_Run_Dir); 2 = dossier cible
REM                 (Outputs_DOC_EA_Dir)
REM   Lit         : aucun
REM   Ecrit       : aucun
REM   Appelle     : Copy_File
REM   Appele par  : Step_18_Copy_Retained_Items
REM   Commandes   : MD, XCOPY
REM   Retour      : EXIT /B 1, 0
REM --------------------------------------------------------------------------
:Copy_Doc_Folders
    IF NOT EXIST "%~2\" MD "%~2" >NUL 2>&1
    IF NOT EXIST "%~2\" EXIT /B 1
    FOR %%F IN ("%~1\*.docx") DO CALL :Copy_File "%%~fF" "%~2"
    FOR %%F IN ("%~1\*.csv") DO CALL :Copy_File "%%~fF" "%~2"
    FOR %%F IN ("%~1\*.md") DO CALL :Copy_File "%%~fF" "%~2"
    FOR %%F IN ("%~1\*.png") DO CALL :Copy_File "%%~fF" "%~2"
    IF EXIST "%~1\Diagrammes\" XCOPY /E /I /Y "%~1\Diagrammes" "%~2\Diagrammes\" >NUL 2>&1
    IF EXIST "%~1\Parties_EA\" XCOPY /E /I /Y "%~1\Parties_EA" "%~2\Parties_EA\" >NUL 2>&1
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Copy_File
REM   Role        : Copie un document vers le dossier cible et journalise le
REM                 resultat.
REM   Parametres  : 1 = fichier a copier; 2 = dossier cible
REM   Lit         : aucun
REM   Ecrit       : Log_Msg
REM   Appelle     : Log, Copy_Failed
REM   Appele par  : Copy_Repo_Files, Copy_Doc_Folders
REM   Commandes   : COPY
REM   Retour      : EXIT /B 0; transfert par GOTO Copy_Failed
REM --------------------------------------------------------------------------
:Copy_File
    COPY /Y "%~1" "%~2\" >NUL 2>&1
    IF ERRORLEVEL 1 GOTO :Copy_Failed
    SET "Log_Msg=[INFO Documentation copied] %~nx1 -> %~2"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Copy_Failed
REM   Role        : Compte et journalise un echec de copie.
REM   Parametres  : 1 = fichier dont la copie a echoue
REM   Lit         : aucun
REM   Ecrit       : Error_Count_File, Log_Msg
REM   Appelle     : Log
REM   Appele par  : Copy_File
REM   Commandes   : COPY
REM   Retour      : EXIT /B 1
REM --------------------------------------------------------------------------
:Copy_Failed
    SET /A "Error_Count_File+=1"
    SET "Log_Msg=[ERROR Documentation copy failed] %~1"
    CALL :Log
    EXIT /B 1

REM --------------------------------------------------------------------------
REM :Copy_Generate_Files
REM   Role        : Copie les tests generes du projet.
REM   Parametres  : 1 = dossier source (Generate_Run_Dir); 2 = dossier cible
REM                 (Generate_Project_Dir)
REM   Lit         : aucun
REM   Ecrit       : aucun
REM   Appelle     : Copy_One_File
REM   Appele par  : Step_18_Copy_Retained_Items
REM   Commandes   : MD
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Copy_Generate_Files
    IF NOT EXIST "%~2\" MD "%~2" >NUL 2>&1
    FOR %%F IN ("%~1\*.bat") DO IF NOT EXIST "%~2\%%~nxF" CALL :Copy_One_File "%%~fF" "%~2"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Copy_Result_Files
REM   Role        : Copie les resultats de tests absents du projet.
REM   Parametres  : 1 = dossier source (Result_Run_Dir); 2 = dossier cible
REM                 (Result_Project_Dir)
REM   Lit         : aucun
REM   Ecrit       : aucun
REM   Appelle     : Copy_One_File
REM   Appele par  : Step_18_Copy_Retained_Items
REM   Commandes   : MD
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Copy_Result_Files
    IF NOT EXIST "%~2\" MD "%~2" >NUL 2>&1
    FOR %%F IN ("%~1\*.txt") DO IF NOT EXIST "%~2\%%~nxF" CALL :Copy_One_File "%%~fF" "%~2"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Copy_One_File
REM   Role        : Copie le fichier parametre 1 vers le dossier parametre 2
REM                 et journalise le resultat.
REM   Parametres  : 1 = fichier a copier; 2 = dossier cible
REM   Lit         : aucun
REM   Ecrit       : Log_Msg
REM   Appelle     : Log, Copy_One_File_Failed
REM   Appele par  : Copy_Generate_Files, Copy_Result_Files
REM   Commandes   : COPY
REM   Retour      : EXIT /B 0; transfert par GOTO Copy_One_File_Failed
REM --------------------------------------------------------------------------
:Copy_One_File
    COPY /Y "%~1" "%~2\" >NUL 2>&1
    IF ERRORLEVEL 1 GOTO :Copy_One_File_Failed
    SET "Log_Msg=[INFO COPIED] %~nx1 -> %~2"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Copy_One_File_Failed
REM   Role        : Compte et journalise l'echec de copie d'un fichier.
REM   Parametres  : 1 = fichier dont la copie a echoue
REM   Lit         : aucun
REM   Ecrit       : Error_Count_File, Log_Msg
REM   Appelle     : Log
REM   Appele par  : Copy_One_File
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 1
REM --------------------------------------------------------------------------
:Copy_One_File_Failed
    SET /A "Error_Count_File+=1"
    SET "Log_Msg=[ERROR Failed moving file] %~1"
    CALL :Log
    EXIT /B 1

REM --------------------------------------------------------------------------
REM :Step_19_Generate_And_Update_All_Dashboards
REM   Role        : Gate de version (mode Real) : genere les pages HTML de
REM                 tableau de bord (index, KPI, timestamp, une page par
REM                 etape) a partir des compteurs et du journal, puis les
REM                 publie dans Dashboard_Run_Dir et Dashboard_Project_Dir.
REM   Detail      : ReadMe.md, section "Etape 19"
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Step_Name_19, Profile, Dashboard_Project_Dir,
REM                 Dashboard_Run_Dir
REM   Ecrit       : Item_Reason, Log_Msg, Error_Count_File, Gate_Failed
REM   Appelle     : Start_Step, Check_Version_Change, Log_Blank, Log,
REM                 Generate_Kpi_Dashboard, Generate_All_Steps_Dashboards,
REM                 Copy_Dashboard_Files
REM   Appele par  : Run_All_Steps
REM   Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
REM                 /TEST (rien n'est modifie hors mode Real)
REM   Commandes   : DEL
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_19_Generate_And_Update_All_Dashboards
    CALL :Start_Step "%Step_Name_19%"
    CALL :Check_Version_Change
    IF ERRORLEVEL 1 (
        CALL :Log_Blank
        EXIT /B 0
    )
    SET "Item_Reason=GENERATE-ALL-DASHBOARDS"
    IF NOT "%Profile%"=="Real" (
        SET "Log_Msg=[NOT APPLIED GENERATE: dashboards] %Dashboard_Project_Dir%"
        CALL :Log
        CALL :Log_Blank
        EXIT /B 0
    )
    SET "Log_Msg=[INFO Generating KPI dashboard] %Dashboard_Run_Dir%"
    CALL :Log
    CALL :Generate_Kpi_Dashboard
    IF ERRORLEVEL 1 (
        SET /A "Error_Count_File+=1"
        SET "Gate_Failed=%Gate_Failed% 19"
        SET "Log_Msg=[ERROR KPI dashboard generation failed] %Dashboard_Run_Dir%"
        CALL :Log
    ) ELSE (
        SET "Log_Msg=[INFO KPI dashboard generated] %Dashboard_Run_Dir%"
        CALL :Log
    )
    SET "Log_Msg=[INFO Generating step dashboard pages] %Dashboard_Run_Dir%"
    CALL :Log
    CALL :Generate_All_Steps_Dashboards
    IF ERRORLEVEL 1 (
        SET /A "Error_Count_File+=1"
        SET "Gate_Failed=%Gate_Failed% 19"
        SET "Log_Msg=[ERROR Step dashboards generation failed] %Dashboard_Run_Dir%"
        CALL :Log
    ) ELSE (
        SET "Log_Msg=[INFO Step dashboards generated] %Dashboard_Run_Dir%"
        CALL :Log
    )
    CALL :Copy_Dashboard_Files "%Dashboard_Run_Dir%" "%Dashboard_Project_Dir%"
    REM Les anciennes pages dashboard_date_heure.html sont remplacees par dashboard-timestamp.html
    IF EXIST "%Dashboard_Project_Dir%\dashboard-timestamp.html" DEL /Q "%Dashboard_Project_Dir%\dashboard_????-??-??_??-??-??.html" >NUL 2>&1
    SET "Log_Msg=[INFO Dashboards published] %Dashboard_Project_Dir%"
    CALL :Log
    CALL :Log_Blank
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Generate_Kpi_Dashboard
REM   Role        : Compte fichiers/dossiers bibliotheque + causes (log).
REM                 Ecrit dashboard-KPI.html puis copie vers
REM                 dashboard-timestamp.html
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Profile, Bad_, Library_Run_Dir, Dashboard_Run_Dir,
REM                 Project_Name, Quarantine_Count_File, Quarantine_Count_Dir,
REM                 Deleted_Count_File, Deleted_Count_Dir, Error_Count_File,
REM                 Error_Count_Dir, Renamed_Count, Moved_Count,
REM                 Cause_Duplicate, Cause_Banned, Cause_Unwanted_File,
REM                 Cause_Unwanted_Folder, Cause_Empty, Cause_Corrupt
REM   Ecrit       : Total_Files, Total_Folders, Saved_Source_Dir, Source_Dir,
REM                 Saved_Exclusions, Exclusions_Active, Dashboard_Kpi_File,
REM                 Log_Msg
REM   Appelle     : For_Each_File, Count_In_Log, Ensure_Dashboard_Dir,
REM                 Generate_Timestamp_Dashboard, Log, Count_Library_File
REM   Appele par  : Step_19_Generate_And_Update_All_Dashboards
REM   Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
REM                 /TEST (rien n'est modifie hors mode Real)
REM   Commandes   : DIR
REM   Retour      : EXIT /B 0, 1
REM --------------------------------------------------------------------------
:Generate_Kpi_Dashboard
    IF NOT "%Profile%"=="Real" EXIT /B 0
    SET "Total_Files=0"
    SET "Total_Folders=0"
    FOR %%E IN (Txt Mp4 Pdf Zip Other) DO (
        SET "Total_%%E=0"
        IF NOT DEFINED Bad_%%E SET "Bad_%%E=0"
    )
    SET "Saved_Source_Dir=%Source_Dir%"
    SET "Source_Dir=%Library_Run_Dir%"
    SET "Saved_Exclusions=%Exclusions_Active%"
    SET "Exclusions_Active="
    CALL :For_Each_File Count_Library_File
    SET "Exclusions_Active=%Saved_Exclusions%"
    FOR /F "delims=" %%D IN ('DIR /AD /B /S "%Library_Run_Dir%" 2^>NUL') DO SET /A "Total_Folders+=1"
    SET "Source_Dir=%Saved_Source_Dir%"

    CALL :Count_In_Log ": DUPLICATE" Cause_Duplicate
    CALL :Count_In_Log ": BANNED EXTENSION]" Cause_Banned
    CALL :Count_In_Log ": UNWANTED FILE]" Cause_Unwanted_File
    CALL :Count_In_Log ": UNWANTED FOLDER]" Cause_Unwanted_Folder
    CALL :Count_In_Log "EMPTY F" Cause_Empty
    CALL :Count_In_Log ": CORRUPT" Cause_Corrupt

    CALL :Ensure_Dashboard_Dir || EXIT /B 1

    REM --- dashboard-KPI.html : global indicators (no run timestamp in title) ---
    SET "Dashboard_Kpi_File=%Dashboard_Run_Dir%\dashboard-KPI.html"
    SETLOCAL ENABLEDELAYEDEXPANSION
    >"!Dashboard_Kpi_File!" (
        ECHO ^<!DOCTYPE html^>
        ECHO ^<html lang="en"^>^<head^>^<meta charset="UTF-8"^>^<title^>%Project_Name% - Library indicators KPI^</title^>
        ECHO ^<style^>body{font-family:Segoe UI,Arial,sans-serif;margin:24px}table{border-collapse:collapse;margin-bottom:20px}th,td{padding:8px 16px;border:1px solid #ddd;text-align:left}^</style^>^</head^>^<body^>
        ECHO ^<h1^>%Project_Name% - Library indicators KPI^</h1^>
        ECHO ^<p^>^<a href="index.html"^>Back to dashboard index^</a^>^</p^>
        ECHO ^<p^>Library : ^<code^>!Library_Run_Dir!^</code^>^</p^>
        ECHO ^<h2^>Summary^</h2^>^<table^>
        ECHO ^<tr^>^<th^>Action^</th^>^<th^>Files^</th^>^<th^>Folders^</th^>^</tr^>
        ECHO ^<tr^>^<td^>Quarantined^</td^>^<td^>!Quarantine_Count_File!^</td^>^<td^>!Quarantine_Count_Dir!^</td^>^</tr^>
        ECHO ^<tr^>^<td^>Deleted^</td^>^<td^>!Deleted_Count_File!^</td^>^<td^>!Deleted_Count_Dir!^</td^>^</tr^>
        ECHO ^<tr^>^<td^>Errors^</td^>^<td^>!Error_Count_File!^</td^>^<td^>!Error_Count_Dir!^</td^>^</tr^>
        ECHO ^</table^>^<p^>Renamed : !Renamed_Count! - Moved : !Moved_Count!^</p^>
        ECHO ^<h2^>Causes^</h2^>^<table^>
        ECHO ^<tr^>^<td^>Duplicates^</td^>^<td^>!Cause_Duplicate!^</td^>^</tr^>
        ECHO ^<tr^>^<td^>Banned extensions^</td^>^<td^>!Cause_Banned!^</td^>^</tr^>
        ECHO ^<tr^>^<td^>Unwanted files^</td^>^<td^>!Cause_Unwanted_File!^</td^>^</tr^>
        ECHO ^<tr^>^<td^>Unwanted folders^</td^>^<td^>!Cause_Unwanted_Folder!^</td^>^</tr^>
        ECHO ^<tr^>^<td^>Empty items^</td^>^<td^>!Cause_Empty!^</td^>^</tr^>
        ECHO ^<tr^>^<td^>Corrupt or unreadable^</td^>^<td^>!Cause_Corrupt!^</td^>^</tr^>
        ECHO ^</table^>^<h2^>Library by format^</h2^>
        ECHO ^<p^>Folders : !Total_Folders! - Files : !Total_Files!^</p^>^<table^>
        ECHO ^<tr^>^<th^>Format^</th^>^<th^>Files^</th^>^<th^>Corrupt^</th^>^</tr^>
        FOR %%E IN (Txt Mp4 Pdf Zip Other) DO ECHO ^<tr^>^<td^>%%E^</td^>^<td^>!Total_%%E!^</td^>^<td^>!Bad_%%E!^</td^>^</tr^>
        ECHO ^</table^>^</body^>^</html^>
    )
    ENDLOCAL

    CALL :Generate_Timestamp_Dashboard || EXIT /B 1
    SET "Log_Msg=[INFO Library indicators generated] dashboard-KPI.html and dashboard-timestamp.html"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Generate_Timestamp_Dashboard
REM   Role        : Indicateurs de l'execution : un fichier par ligne (dossier
REM                 et taille).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Dashboard_Run_Dir, Project_Name, Run_Timestamp,
REM                 Library_Run_Dir
REM   Ecrit       : Timestamp_File, Library_Run_Len, Saved_Source_Dir,
REM                 Source_Dir, Saved_Exclusions, Exclusions_Active
REM   Appelle     : Write_Html_Head, String_Length, For_Each_File,
REM                 Write_Html_Foot, Append_Timestamp_Row
REM   Appele par  : Generate_Kpi_Dashboard
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 1, 0
REM --------------------------------------------------------------------------
:Generate_Timestamp_Dashboard
    SET "Timestamp_File=%Dashboard_Run_Dir%\dashboard-timestamp.html"
    CALL :Write_Html_Head "%Timestamp_File%" "%Project_Name% - Library indicators (%Run_Timestamp%)"
    >>"%Timestamp_File%" ECHO(^<div class="container"^>^<div class="banner"^>^<h1^>Library indicators (%Run_Timestamp%)^</h1^>^</div^>
    >>"%Timestamp_File%" ECHO(^<p^>^<a href="index.html"^>Back to dashboard index^</a^>^</p^>
    >>"%Timestamp_File%" ECHO(^<table^>^<tr^>^<th^>File filed during this run^</th^>^<th^>Size in bytes^</th^>^</tr^>
    CALL :String_Length Library_Run_Dir Library_Run_Len
    SET /A "Library_Run_Len+=1"
    SET "Saved_Source_Dir=%Source_Dir%"
    SET "Source_Dir=%Library_Run_Dir%"
    SET "Saved_Exclusions=%Exclusions_Active%"
    SET "Exclusions_Active="
    CALL :For_Each_File Append_Timestamp_Row
    SET "Exclusions_Active=%Saved_Exclusions%"
    SET "Source_Dir=%Saved_Source_Dir%"
    >>"%Timestamp_File%" ECHO(^</table^>^</div^>
    CALL :Write_Html_Foot "%Timestamp_File%"
    IF NOT EXIST "%Timestamp_File%" EXIT /B 1
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Append_Timestamp_Row
REM   Role        : Ajoute la ligne du fichier Item_Path (chemin relatif et
REM                 taille).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Timestamp_File, Row_Html
REM   Ecrit       : Row_Size, Row_Path
REM   Appelle     : Html_Encode
REM   Appele par  : Generate_Timestamp_Dashboard, For_Each_File
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Append_Timestamp_Row
    SET "Row_Size=0"
    FOR %%G IN ("%Item_Path%") DO SET "Row_Size=%%~zG"
    CALL SET "Row_Path=%%Item_Path:~%Library_Run_Len%%%"
    CALL :Html_Encode "%Row_Path%" Row_Html
    SETLOCAL ENABLEDELAYEDEXPANSION
    >>"!Timestamp_File!" ECHO(^<tr^>^<td^>!Row_Html!^</td^>^<td^>!Row_Size!^</td^>^</tr^>
    ENDLOCAL
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Generate_All_Steps_Dashboards
REM   Role        : Genere l'index et une page par etape.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Total_Steps
REM   Ecrit       : aucun
REM   Appelle     : Ensure_Dashboard_Dir, Generate_Dashboard_Index,
REM                 Generate_Step_Page
REM   Appele par  : Step_19_Generate_And_Update_All_Dashboards
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 1, 0
REM --------------------------------------------------------------------------
:Generate_All_Steps_Dashboards
    CALL :Ensure_Dashboard_Dir || EXIT /B 1
    CALL :Generate_Dashboard_Index || EXIT /B 1
    IF NOT DEFINED Total_Steps EXIT /B 1
    IF %Total_Steps% LEQ 0 EXIT /B 1
    FOR /L %%I IN (1,1,%Total_Steps%) DO CALL :Generate_Step_Page %%I || EXIT /B 1
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Ensure_Dashboard_Dir
REM   Role        : Verifie le dossier des tableaux de bord.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Dashboard_Run_Dir
REM   Ecrit       : Log_Msg
REM   Appelle     : Log
REM   Appele par  : Generate_Kpi_Dashboard, Generate_All_Steps_Dashboards
REM   Commandes   : MD
REM   Retour      : EXIT /B 0, 1
REM --------------------------------------------------------------------------
:Ensure_Dashboard_Dir
    IF EXIST "%Dashboard_Run_Dir%\" EXIT /B 0
    MD "%Dashboard_Run_Dir%" >NUL 2>&1
    IF EXIST "%Dashboard_Run_Dir%\" EXIT /B 0
    SET "Log_Msg=[ERROR Unable to create dashboard directory] %Dashboard_Run_Dir%"
    CALL :Log
    EXIT /B 1

REM %~1 = HTML file to create, %~2 = page title. The body is left open.
REM --------------------------------------------------------------------------
REM :Write_Html_Head
REM   Role        : Ecrit l'en-tete HTML de parametre 1 avec le titre
REM                 parametre 2.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : aucun
REM   Appelle     : aucun
REM   Appele par  : Generate_Timestamp_Dashboard, Generate_Dashboard_Index,
REM                 Generate_Step_Page
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Write_Html_Head
    >"%~1" ECHO(^<!DOCTYPE html^>
    >>"%~1" ECHO(^<html lang="en"^>^<head^>^<meta charset="utf-8"^>
    >>"%~1" ECHO(^<meta name="viewport" content="width=device-width,initial-scale=1.0"^>
    >>"%~1" ECHO(^<title^>%~2^</title^>
    >>"%~1" ECHO(^<style^>
    >>"%~1" ECHO(*{box-sizing:border-box}
    >>"%~1" ECHO(body{margin:0;padding:20px;font-family:Segoe UI,Arial,sans-serif;background:#f5f6fa}
    >>"%~1" ECHO(.container{max-width:1400px;margin:auto}
    >>"%~1" ECHO(.banner{background:#003366;color:white;padding:20px;border-radius:8px;margin-bottom:20px}
    >>"%~1" ECHO(table{width:100%%;border-collapse:collapse;background:white;margin-bottom:20px}
    >>"%~1" ECHO(th{background:#003366;color:white}
    >>"%~1" ECHO(th,td{border:1px solid #cccccc;padding:10px;text-align:left;word-break:break-word}
    >>"%~1" ECHO(.steps{display:grid;grid-template-columns:repeat(auto-fit,minmax(280px,1fr));gap:12px}
    >>"%~1" ECHO(.card{background:white;border:1px solid #cccccc;border-radius:6px;padding:15px}
    >>"%~1" ECHO(a{color:#0066cc;text-decoration:none}
    >>"%~1" ECHO(a:hover{text-decoration:underline}
    >>"%~1" ECHO(^</style^>^</head^>^<body^>
    EXIT /B 0

REM %~1 = HTML file to close
REM --------------------------------------------------------------------------
REM :Write_Html_Foot
REM   Role        : Ferme la page HTML parametre 1.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : aucun
REM   Appelle     : aucun
REM   Appele par  : Generate_Timestamp_Dashboard, Generate_Dashboard_Index,
REM                 Generate_Step_Page
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Write_Html_Foot
    >>"%~1" ECHO(^</body^>^</html^>
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Generate_Dashboard_Index
REM   Role        : Genere index.html.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Dashboard_Run_Dir, Log_File, Project_Name, Run_Timestamp,
REM                 Profile, Log_File_Html, Total_Steps
REM   Ecrit       : Index_File
REM   Appelle     : Html_Encode, Write_Html_Head, Append_Dir_Row,
REM                 Append_Step_Card, Write_Html_Foot
REM   Appele par  : Generate_All_Steps_Dashboards
REM   Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
REM                 /TEST (rien n'est modifie hors mode Real)
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 1, 0
REM --------------------------------------------------------------------------
:Generate_Dashboard_Index
    SET "Index_File=%Dashboard_Run_Dir%\index.html"
    CALL :Html_Encode "%Log_File%" Log_File_Html
    CALL :Write_Html_Head "%Index_File%" "%Project_Name% Dashboard"
    >>"%Index_File%" ECHO(^<div class="container"^>^<div class="banner"^>^<h1^>%Project_Name% Dashboard^</h1^>^<p^>Execution timestamp : %Run_Timestamp%^</p^>^</div^>
    >>"%Index_File%" ECHO(^<h2^>Directories^</h2^>^<table^>^<tr^>^<th^>Directory^</th^>^<th^>Path^</th^>^</tr^>
    FOR %%V IN (Library_Dir Source_Dir Util_Dir EA_Dir Outputs_Dir Log_Dir Temp_Dir Quarantine_Dir Test_Dir Generate_Dir Dashboard_Project_Dir) DO (
        CALL :Append_Dir_Row "%Index_File%" %%V
    )
    >>"%Index_File%" ECHO(^</table^>^<h2^>Run information^</h2^>^<table^>^<tr^>^<th^>Item^</th^>^<th^>Value^</th^>^</tr^>
    >>"%Index_File%" ECHO(^<tr^>^<td^>Profile^</td^>^<td^>%Profile%^</td^>^</tr^>
    >>"%Index_File%" ECHO(^<tr^>^<td^>Timestamp^</td^>^<td^>%Run_Timestamp%^</td^>^</tr^>
    >>"%Index_File%" ECHO(^<tr^>^<td^>Log file^</td^>^<td^>%Log_File_Html%^</td^>^</tr^>
    >>"%Index_File%" ECHO(^</table^>^<h2^>Execution steps^</h2^>^<div class="steps"^>
    FOR /L %%N IN (1,1,%Total_Steps%) DO (
        CALL :Append_Step_Card "%Index_File%" %%N
    )
    >>"%Index_File%" ECHO(^<div class="card"^>^<a href="dashboard-KPI.html"^>Library indicators KPI^</a^>^</div^>^<div class="card"^>^<a href="dashboard-timestamp.html"^>Library indicators (%Run_Timestamp%)^</a^>^</div^>^</div^>^</div^>
    CALL :Write_Html_Foot "%Index_File%"
    IF NOT EXIST "%Index_File%" EXIT /B 1
    EXIT /B 0

REM %~1 = HTML file, %~2 = name of a directory variable
REM --------------------------------------------------------------------------
REM :Append_Dir_Row
REM   Role        : Ajoute la ligne d'un dossier a la page.
REM   Parametres  : 1 = page HTML a completer; 2 = nom de la variable de
REM                 dossier
REM   Lit         : Row_Html
REM   Ecrit       : Row_Path
REM   Appelle     : Html_Encode
REM   Appele par  : Generate_Dashboard_Index
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Append_Dir_Row
    CALL SET "Row_Path=%%%~2%%"
    CALL :Html_Encode "%Row_Path%" Row_Html
    >>"%~1" ECHO(^<tr^>^<td^>%~2^</td^>^<td^>%Row_Html%^</td^>^</tr^>
    EXIT /B 0

REM %~1 = HTML file, %~2 = step number
REM --------------------------------------------------------------------------
REM :Append_Step_Card
REM   Role        : Ajoute la carte de l'étape parametre 2.
REM   Parametres  : 1 = page HTML a completer; 2 = numero d'etape
REM   Lit         : aucun
REM   Ecrit       : Card_Id, Card_Name, Card_Label
REM   Appelle     : aucun
REM   Appele par  : Generate_Dashboard_Index
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Append_Step_Card
    SET "Card_Id=0%~2"
    SET "Card_Id=%Card_Id:~-2%"
    CALL SET "Card_Name=%%Step_Name_%Card_Id%%%"
    CALL SET "Card_Label=%%Step_Label_%Card_Id%%%"
    IF NOT DEFINED Card_Label SET "Card_Label=Step_%Card_Id%"
    >>"%~1" ECHO(^<div class="card"^>^<a href="%Card_Label%.html"^>Step %Card_Id% - %Card_Name%^</a^>^</div^>
    EXIT /B 0

REM %~1 = step number
REM --------------------------------------------------------------------------
REM :Generate_Step_Page
REM   Role        : Genere la page de l'étape parametre 1.
REM   Parametres  : 1 = numero d'etape
REM   Lit         : Dashboard_Run_Dir, Project_Name, Profile, Run_Timestamp
REM   Ecrit       : Page_Id, Page_Name, Page_Label, Page_File, Page_Entries
REM   Appelle     : Write_Html_Head, Write_Html_Foot
REM   Appele par  : Generate_All_Steps_Dashboards
REM   Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
REM                 /TEST (rien n'est modifie hors mode Real)
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 1, 0
REM --------------------------------------------------------------------------
:Generate_Step_Page
    SET "Page_Id=0%~1"
    SET "Page_Id=%Page_Id:~-2%"
    CALL SET "Page_Name=%%Step_Name_%Page_Id%%%"
    CALL SET "Page_Label=%%Step_Label_%Page_Id%%%"
    IF NOT DEFINED Page_Label SET "Page_Label=Step_%Page_Id%"
    SET "Page_File=%Dashboard_Run_Dir%\%Page_Label%.html"
    REM Count_In_Log scans the full log once per step page - skip for speed
    SET "Page_Entries=n/a"

    CALL :Write_Html_Head "%Page_File%" "%Project_Name% - Step %Page_Id% - %Page_Name%"
    >>"%Page_File%" ECHO(^<div class="banner"^>^<h1^>%Project_Name% - Step %Page_Id% - %Page_Name%^</h1^>^</div^>
    >>"%Page_File%" ECHO(^<div class="container"^>^<p^>^<a href="index.html"^>Back to dashboard^</a^>^</p^>
    >>"%Page_File%" ECHO(^<table^>^<tr^>^<th^>Item^</th^>^<th^>Value^</th^>^</tr^>
    >>"%Page_File%" ECHO(^<tr^>^<td^>Step number^</td^>^<td^>%Page_Id%^</td^>^</tr^>
    >>"%Page_File%" ECHO(^<tr^>^<td^>Step name^</td^>^<td^>%Page_Name%^</td^>^</tr^>
    >>"%Page_File%" ECHO(^<tr^>^<td^>Profile^</td^>^<td^>%Profile%^</td^>^</tr^>
    >>"%Page_File%" ECHO(^<tr^>^<td^>Run timestamp^</td^>^<td^>%Run_Timestamp%^</td^>^</tr^>
    >>"%Page_File%" ECHO(^<tr^>^<td^>Log entries^</td^>^<td^>%Page_Entries%^</td^>^</tr^>
    >>"%Page_File%" ECHO(^</table^>^</div^>
    CALL :Write_Html_Foot "%Page_File%"
    IF NOT EXIST "%Page_File%" EXIT /B 1
    EXIT /B 0

REM ============================================================================
REM Html_Encode
REM Encodes a text for HTML display and keeps it safe for the ECHO lines above.
REM Input  : %~1 = text to encode, %~2 = name of the variable that receives it
REM Ampersand, less-than and greater-than become HTML entities; the ampersand of
REM an entity is written with a caret so that it survives the ECHO lines.
REM ============================================================================
REM --------------------------------------------------------------------------
REM :Html_Encode
REM   Role        : Encode parametre 1 pour HTML dans la variable parametre 2.
REM   Parametres  : 1 = texte a encoder; 2 = nom de la variable recevant le
REM                 texte encode
REM   Lit         : aucun
REM   Ecrit       : Input_Text
REM   Appelle     : aucun
REM   Appele par  : Append_Timestamp_Row, Generate_Dashboard_Index,
REM                 Append_Dir_Row
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Html_Encode
    SETLOCAL DISABLEDELAYEDEXPANSION
    SET "Input_Text=%~1"
    SET "Input_Text=%Input_Text:^=^^%"
    SET "Input_Text=%Input_Text:&=^&amp;%"
    SET "Input_Text=%Input_Text:<=^&lt;%"
    SET "Input_Text=%Input_Text:>=^&gt;%"
    SET "Input_Text=%Input_Text:"=^&quot;%"
    ENDLOCAL & SET "%~2=%Input_Text%"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Copy_Dashboard_Files
REM   Role        : Publie les pages HTML de parametre 1 vers parametre 2.
REM   Parametres  : 1 = dossier source des pages HTML; 2 = dossier de
REM                 publication
REM   Lit         : aucun
REM   Ecrit       : aucun
REM   Appelle     : Copy_One_Html_File
REM   Appele par  : Step_19_Generate_And_Update_All_Dashboards
REM   Commandes   : DIR, MD
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Copy_Dashboard_Files
    IF NOT EXIST "%~2\" MD "%~2" >NUL 2>&1
    FOR /F "DELIMS=" %%F IN ('DIR /B /A-D "%~1\*.html" 2^>NUL') DO (
        CALL :Copy_One_Html_File "%~1\%%F" "%~2"
    )
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Copy_One_Html_File
REM   Role        : Copie une page HTML.
REM   Parametres  : 1 = page HTML a copier; 2 = dossier cible
REM   Lit         : aucun
REM   Ecrit       : Log_Msg
REM   Appelle     : Log, Copy_One_Html_Failed
REM   Appele par  : Copy_Dashboard_Files
REM   Commandes   : COPY
REM   Retour      : EXIT /B 0; transfert par GOTO Copy_One_Html_Failed
REM --------------------------------------------------------------------------
:Copy_One_Html_File
    COPY /Y "%~1" "%~2\" >NUL 2>&1
    IF ERRORLEVEL 1 GOTO :Copy_One_Html_Failed
    SET "Log_Msg=[INFO COPIED] %~nx1 -> %~2"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Copy_One_Html_Failed
REM   Role        : Journalise l'echec de copie d'une page.
REM   Parametres  : 1 = page dont la copie a echoue
REM   Lit         : aucun
REM   Ecrit       : Error_Count_File, Log_Msg
REM   Appelle     : Log
REM   Appele par  : Copy_One_Html_File
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 1
REM --------------------------------------------------------------------------
:Copy_One_Html_Failed
    SET /A "Error_Count_File+=1"
    SET "Log_Msg=[ERROR Failed copying file] %~1"
    CALL :Log
    EXIT /B 1

REM --------------------------------------------------------------------------
REM :Step_20_Clean_Remaining_Empty_Folders
REM   Role        : Dernier nettoyage : supprime tous les dossiers devenus
REM                 vides apres les deplacements de l'etape 18.
REM   Detail      : ReadMe.md, section "Etape 20"
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Step_Name_20
REM   Ecrit       : Item_Reason
REM   Appelle     : Delete_If_Empty_Folder, Start_Step, For_Each_Folder
REM   Appele par  : Run_All_Steps
REM   Commandes   : MOVE
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Step_20_Clean_Remaining_Empty_Folders
    CALL :Start_Step "%Step_Name_20%"
    SET "Item_Reason=POST-MOVE EMPTY FOLDER"
    CALL :For_Each_Folder Delete_If_Empty_Folder
    EXIT /B 0


REM ########################################################################
REM #  ITERATION, LOGGING, EXCLUSIONS AND NAME HELPERS
REM ########################################################################
REM Input example : "20-Clean remaining empty folders"
REM Log prefix    : [Step 20 : Clean remaining empty folders]
REM --------------------------------------------------------------------------
REM :Start_Step
REM   Role        : Initialise le contexte d'une etape. Parametre parametre 1
REM                 = Step_Name_NN (format "NN-Titre descriptif") Produit
REM                 Step_Num, Step_Title, Step_Tag = "Step NN : Titre" Reset
REM                 ERRORLEVEL (VER >NUL) puis journalise [START]
REM   Parametres  : 1 = Step_Name_NN au format NN-Titre
REM   Lit         : Total_Steps
REM   Ecrit       : Step_Name, Step_Num, Step_Title, Step_Tag, Log_Msg
REM   Appelle     : Log
REM   Appele par  : Step_01_Discard_Inaccessible_Folders,
REM                 Step_02_Clean_Empty_Items,
REM                 Step_03_Discard_Banned_Extensions,
REM                 Step_04_Discard_Unwanted_Folders,
REM                 Step_05_Discard_Unwanted_Files, Step_06_Rename_Files,
REM                 Step_07_Rename_Folders, Step_08_Clean_Empty_Folders,
REM                 Step_09_Discard_Duplicate_Folders,
REM                 Step_10_Discard_Duplicate_Files,
REM                 Step_11_Check_File_Integrity,
REM                 Step_12_List_Long_File_Paths,
REM                 Step_13_List_Long_Folder_Paths,
REM                 Step_14_List_Files_With_Underscore,
REM                 Step_15_List_Folders_With_Underscore,
REM                 Step_16_Generation_And_Updating_External_Test_Files,
REM                 Step_17_Generate_Documentation_With_Enterprise_Architect,
REM                 Step_18_Copy_Retained_Items,
REM                 Step_19_Generate_And_Update_All_Dashboards,
REM                 Step_20_Clean_Remaining_Empty_Folders
REM   Commandes   : START, VER
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Start_Step
    SET "Step_Num="
    SET "Step_Title="
    FOR /F "tokens=1* delims=-" %%N IN ("%~1") DO (
        SET "Step_Num=%%N"
        SET "Step_Title=%%O"
    )
    IF NOT DEFINED Step_Num SET "Step_Num=%~1"
    IF NOT DEFINED Step_Title SET "Step_Title=%~1"
    SET "Step_Tag=Step %Step_Num% : %Step_Title%"
    VER >NUL
    SET "Log_Msg=[START] %Step_Tag% : [%Step_Num%/%Total_Steps%]"
    CALL :Log
    EXIT /B 0

REM Lists are written to the file given as argument; folders come deepest first.
REM Items inside the folders of ExcludedFolders.txt are removed from the lists,
REM so every step ignores them.
REM Construit une liste a plat sous Source_Dir, puis retire les chemins exclus
REM (ExcludedFolders.txt). Les étapes mutantes (suppression, quarantine) doivent
REM rappeler For_Each_* pour obtenir une liste a jour.
REM --------------------------------------------------------------------------
REM :Build_File_List
REM   Role        : Ecrit dans parametre 1 la liste des fichiers non exclus.
REM   Parametres  : 1 = fichier liste a ecrire
REM   Lit         : Source_Dir
REM   Ecrit       : aucun
REM   Appelle     : Filter_Excluded_Files
REM   Appele par  : Run_Unwanted_List, Step_11_Check_File_Integrity,
REM                 For_Each_File
REM   Commandes   : DIR
REM   Retour      : transfert par GOTO Filter_Excluded_Files
REM --------------------------------------------------------------------------
:Build_File_List
    DIR /A-D /B /S "%Source_Dir%" >"%~1" 2>NUL
    GOTO :Filter_Excluded_Files

REM --------------------------------------------------------------------------
REM :Build_Folder_List
REM   Role        : Ecrit dans parametre 1 la liste des dossiers non exclus,
REM                 les plus profonds d'abord.
REM   Parametres  : 1 = fichier liste a ecrire
REM   Lit         : Source_Dir
REM   Ecrit       : aucun
REM   Appelle     : Filter_Excluded
REM   Appele par  : Run_Unwanted_List, For_Each_Folder
REM   Commandes   : DIR, SORT
REM   Retour      : transfert par GOTO Filter_Excluded
REM --------------------------------------------------------------------------
:Build_Folder_List
    DIR /AD /B /S "%Source_Dir%" 2>NUL | SORT /R >"%~1"
    GOTO :Filter_Excluded

REM --------------------------------------------------------------------------
REM :For_Each_File
REM   Role        : Parcourt tous les fichiers de Source_Dir. parametre 1 =
REM                 nom du label a appeler (ex: Check_Banned_Extension)
REM                 Item_Path est positionne avant chaque CALL :parametre 1
REM   Parametres  : 1 = nom de la routine appelee pour chaque fichier
REM   Lit         : File_System_Run_Dir
REM   Ecrit       : Item_Path
REM   Appelle     : Delete_If_Empty_File, Check_Banned_Extension,
REM                 Rename_One_File, Normalize_Extension, Add_Size_Entry,
REM                 Report_Long_Path, Report_Underscore, Move_Library_Files,
REM                 Append_Timestamp_Row, Build_File_List, Count_Library_File,
REM                 Review_One_File
REM   Appele par  : Step_02_Clean_Empty_Items,
REM                 Step_03_Discard_Banned_Extensions, Step_06_Rename_Files,
REM                 Step_10_Discard_Duplicate_Files,
REM                 Step_12_List_Long_File_Paths,
REM                 Step_14_List_Files_With_Underscore,
REM                 Step_18_Copy_Retained_Items, Generate_Kpi_Dashboard,
REM                 Generate_Timestamp_Dashboard, Review_Files
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:For_Each_File
    CALL :Build_File_List "%File_System_Run_Dir%\Files.lst"
    FOR /F "usebackq delims=" %%F IN ("%File_System_Run_Dir%\Files.lst") DO (
        SET "Item_Path=%%F"
        CALL :%~1
    )
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :For_Each_Folder
REM   Role        : Parcourt les dossiers (les plus profonds d'abord via SORT
REM                 /R). Utile pour supprimer les dossiers vides du bas vers
REM                 le haut.
REM   Parametres  : 1 = nom de la routine appelee pour chaque dossier
REM   Lit         : File_System_Run_Dir
REM   Ecrit       : Item_Path
REM   Appelle     : Check_Folder_Access, Delete_If_Empty_Folder,
REM                 Rename_One_Folder, Add_Folder_Signature,
REM                 Handle_Long_Folder, Report_Underscore, Build_Folder_List
REM   Appele par  : Step_01_Discard_Inaccessible_Folders,
REM                 Step_02_Clean_Empty_Items, Step_07_Rename_Folders,
REM                 Step_08_Clean_Empty_Folders,
REM                 Step_09_Discard_Duplicate_Folders,
REM                 Step_13_List_Long_Folder_Paths,
REM                 Step_15_List_Folders_With_Underscore,
REM                 Step_20_Clean_Remaining_Empty_Folders
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:For_Each_Folder
    CALL :Build_Folder_List "%File_System_Run_Dir%\Folders.lst"
    FOR /F "usebackq delims=" %%D IN ("%File_System_Run_Dir%\Folders.lst") DO (
        SET "Item_Path=%%D"
        CALL :%~1
    )
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Format_Step_17_Log
REM   Role        : Met en forme les lignes de journal de l'etape 17 comme les
REM                 VBS : [SEVERITE Libelle] detail ; la ligne [START] reste
REM                 inchangee.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Log_Category, Log_Gravity, Log_Analysis, Log_Tags,
REM                 Log_Severity
REM   Ecrit       : Log_Tail, Log_Head, Log_Body
REM   Appelle     : aucun
REM   Appele par  : Log
REM   Commandes   : START
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Format_Step_17_Log
    IF DEFINED Log_Tags SET "Log_Tail= | CAT: !Log_Category! | GRAVITY: !Log_Gravity!!Log_Analysis!"
    IF "!Log_Body:~0,7!"=="[START]" (
        SET "Log_Head="
        EXIT /B 0
    )
    IF NOT "!Log_Body:~0,1!"=="[" (
        SET "Log_Head=[!Log_Severity!] "
        EXIT /B 0
    )
    SET "Log_Head=[!Log_Severity! "
    SET "Log_Body=!Log_Body:~1!"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Classify_Log
REM   Role        : Pour les severites WARN et ERROR, enrichit la ligne de
REM                 journal avec CAT (CONFIG, PERF, EXCEPTION, DATA, GENERAL),
REM                 GRAVITY (CRITICAL, MAJOR, MINOR), ROOT_CAUSE et IMPACT.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Log_Severity, Log_Body
REM   Ecrit       : Log_Tags, Log_Analysis, Log_Category, Log_Gravity,
REM                 Log_Cause, Log_Impact
REM   Appelle     : aucun
REM   Appele par  : Log
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Classify_Log
    SET "Log_Tags="
    SET "Log_Analysis="
    IF "!Log_Severity!"=="INFO" EXIT /B 0
    IF "!Log_Severity!"=="DEBUG" EXIT /B 0
    SET "Log_Category=GENERAL"
    SET "Log_Gravity=MINOR"
    IF "!Log_Severity!"=="ERROR" SET "Log_Gravity=CRITICAL"
    SET "Log_Cause=voir le message"
    SET "Log_Impact=element a verifier"
    IF NOT "!Log_Body:QUARANTINE=!"=="!Log_Body!" (
        SET "Log_Category=DATA"
        SET "Log_Gravity=MAJOR"
        SET "Log_Cause=regle de rejet appliquee a l element"
        SET "Log_Impact=element absent de la bibliotheque"
    )
    IF NOT "!Log_Body:failed=!"=="!Log_Body!" (
        SET "Log_Category=EXCEPTION"
        SET "Log_Cause=operation fichier ou script refusee (droits, verrou, chemin)"
        SET "Log_Impact=traitement incomplet pour cet element"
    )
    FOR %%K IN ("not found" "missing" "Unable to create" "disabled" "Retention" "Exclusion") DO IF NOT "!Log_Body:%%~K=!"=="!Log_Body!" (
        SET "Log_Category=CONFIG"
        SET "Log_Cause=configuration ou fichier requis absent ou incoherent"
        SET "Log_Impact=etape ignoree ou partielle"
    )
    IF NOT "!Log_Body:[PERF]=!"=="!Log_Body!" (
        SET "Log_Category=PERF"
        SET "Log_Gravity=MINOR"
        SET "Log_Cause=fichier volumineux ou outil externe lent"
        SET "Log_Impact=duree du traitement ou controle partiel"
    )
    SET "Log_Tags=[CAT:!Log_Category!] [GRAVITY:!Log_Gravity!] "
    SET "Log_Analysis= | ROOT_CAUSE: !Log_Cause! | IMPACT: !Log_Impact!"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Log
REM   Role        : Journalisation centrale. Prefixe : [Profile] [Step_Tag]
REM                 [INFO|WARN|ERROR|DEBUG] puis contenu de Log_Msg Ecrit dans
REM                 Log_File si defini ; echo console sauf si Quiet_Mode Pas
REM                 de SETLOCAL : plus rapide lorsque des milliers de lignes
REM                 sont loguees
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Profile, Step_Tag, Log_Msg, Log_Tags, Log_Analysis,
REM                 Step_Num, Log_File, Log_Timestamp, Quiet_Mode
REM   Ecrit       : Log_Line_Prefix, Log_Severity, Log_Body, Log_Head,
REM                 Log_Tail
REM   Appelle     : Make_Timestamp, Classify_Log, Format_Step_17_Log
REM   Appele par  : Check_Source, Check_Version_Change, Save_Script_Version,
REM                 Step_05_Discard_Unwanted_Files, Unwanted_Audit,
REM                 Rename_File_Clean, Rename_File_Simulated,
REM                 Normalize_Extension_Rename, Normalize_Extension_Simulated,
REM                 Normalize_Extension_No_Name, Rename_Folder_Clean,
REM                 Rename_Folder_Simulated, Step_11_Check_File_Integrity,
REM                 Warn_Missing_Tools, Ensure_Integrity_Probe,
REM                 Log_Integrity_Config, Log_Integrity_Summary,
REM                 Dispatch_Quarantine, Enqueue_Tool_File, Wait_Loop,
REM                 Report_Unverified, Step_12_List_Long_File_Paths,
REM                 Report_Long_Path, Step_13_List_Long_Folder_Paths,
REM                 Handle_Long_Folder, Quarantine_Long_Folder,
REM                 Quarantine_Long_Failed, Report_Underscore,
REM                 Log_Underscore_Total,
REM                 Step_16_Generation_And_Updating_External_Test_Files,
REM                 Step_16_Generate_Test_File, Step_16_Metadata_Missing,
REM                 Step_16_Run_Test, Step_16_Write_Summary_Log,
REM                 Step_16_Report,
REM                 Step_17_Generate_Documentation_With_Enterprise_Architect,
REM                 Generate_Catalog, Generate_Catalog_Run, Step_17_Failure,
REM                 Create_Repository, Export_Model, Backup_ReadMe,
REM                 Move_Library_Files, Move_Library_File_Simulated,
REM                 Move_Library_File_Failed, Copy_File, Copy_Failed,
REM                 Copy_One_File, Copy_One_File_Failed,
REM                 Step_19_Generate_And_Update_All_Dashboards,
REM                 Generate_Kpi_Dashboard, Ensure_Dashboard_Dir,
REM                 Copy_One_Html_File, Copy_One_Html_Failed, Start_Step,
REM                 Exclusion_Skipped, Check_Token_File, Op_Quarantine,
REM                 Op_Delete, Op_Delete_Empty_Folder, Op_Deleted, Op_Failed,
REM                 Review_One_File, Show_Summary
REM   Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
REM                 /TEST (rien n'est modifie hors mode Real)
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Log
    REM Format unifie : timestamp [Profile] [Step NN : Titre] [SEVERITY] message
    SET "Log_Line_Prefix=[%Profile%] "
    IF DEFINED Step_Tag SET "Log_Line_Prefix=%Log_Line_Prefix%[%Step_Tag%] "
    CALL :Make_Timestamp Log_Timestamp
    REM Expansion retardee : les caracteres > < & | ) du message restent du texte
    SETLOCAL ENABLEDELAYEDEXPANSION
    REM Severite unique en tete : [INFO], [WARN], [ERROR] ou [DEBUG]
    SET "Log_Severity=INFO"
    SET "Log_Body=!Log_Msg!"
    IF "!Log_Body:~0,13!"=="[QUARANTINED:" SET "Log_Severity=WARN"
    IF "!Log_Body:~0,9!"=="[FOLDER, " SET "Log_Severity=WARN"
    IF "!Log_Body:~0,7!"=="[FILE, " SET "Log_Severity=WARN"
    IF "!Log_Body:~0,9!"=="[WARNING " (SET "Log_Severity=WARN" & SET "Log_Body=[!Log_Body:~9!")
    IF "!Log_Body:~0,7!"=="[INFO] " SET "Log_Body=!Log_Body:~7!"
    IF "!Log_Body:~0,7!"=="[WARN] " (SET "Log_Severity=WARN" & SET "Log_Body=!Log_Body:~7!")
    IF "!Log_Body:~0,8!"=="[ERROR] " (SET "Log_Severity=ERROR" & SET "Log_Body=!Log_Body:~8!")
    IF "!Log_Body:~0,8!"=="[DEBUG] " (SET "Log_Severity=DEBUG" & SET "Log_Body=!Log_Body:~8!")
    IF "!Log_Body:~0,6!"=="[INFO " SET "Log_Body=[!Log_Body:~6!"
    IF "!Log_Body:~0,6!"=="[WARN " (SET "Log_Severity=WARN" & SET "Log_Body=[!Log_Body:~6!")
    IF "!Log_Body:~0,7!"=="[ERROR " (SET "Log_Severity=ERROR" & SET "Log_Body=[!Log_Body:~7!")
    CALL :Classify_Log
    SET "Log_Head=[!Log_Severity!] !Log_Tags!"
    SET "Log_Tail=!Log_Analysis!"
    IF "!Step_Num!"=="17" CALL :Format_Step_17_Log
    IF DEFINED Log_File >>"!Log_File!" ECHO(!Log_Timestamp! !Log_Line_Prefix!!Log_Head!!Log_Body!!Log_Tail!
    IF NOT DEFINED Quiet_Mode ECHO(!Log_Timestamp! !Log_Line_Prefix!!Log_Head!!Log_Body!!Log_Tail!
    ENDLOCAL
    EXIT /B 0


REM --------------------------------------------------------------------------
REM :Log_Blank
REM   Role        : Ecrit une ligne vide.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Log_File, Quiet_Mode
REM   Ecrit       : aucun
REM   Appelle     : aucun
REM   Appele par  : Check_Source, Step_01_Discard_Inaccessible_Folders,
REM                 Step_02_Clean_Empty_Items,
REM                 Step_03_Discard_Banned_Extensions,
REM                 Step_04_Discard_Unwanted_Folders,
REM                 Step_05_Discard_Unwanted_Files, Step_06_Rename_Files,
REM                 Step_07_Rename_Folders, Step_08_Clean_Empty_Folders,
REM                 Step_09_Discard_Duplicate_Folders,
REM                 Step_10_Discard_Duplicate_Files,
REM                 Step_11_Check_File_Integrity,
REM                 Step_12_List_Long_File_Paths,
REM                 Step_13_List_Long_Folder_Paths,
REM                 Step_14_List_Files_With_Underscore,
REM                 Step_15_List_Folders_With_Underscore,
REM                 Step_16_Generation_And_Updating_External_Test_Files,
REM                 Step_16_Run_All_Test_Suites, Step_16_Report,
REM                 Step_17_Generate_Documentation_With_Enterprise_Architect,
REM                 Export_Model, Step_18_Copy_Retained_Items,
REM                 Step_19_Generate_And_Update_All_Dashboards, Show_Summary
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Log_Blank
    IF DEFINED Log_File ECHO.>>"%Log_File%"
    IF NOT DEFINED Quiet_Mode ECHO.
    EXIT /B 0

REM Builds Excl.pat (folders: inside or the folder itself) and Excl_Mid.pat (files:
REM inside only) from ExcludedFolders.txt. An entry already part of the source
REM path is ignored, otherwise the whole source would be excluded.
REM --------------------------------------------------------------------------
REM :Prepare_Exclusions
REM   Role        : Prepare Excl.pat et Excl_Mid.pat depuis
REM                 ExcludedFolders.txt. Les entrees deja comprises dans
REM                 Source_Dir sont ignorees (sinon tout serait exclu).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : File_System_Run_Dir, Excluded_Folders_File, Source_Dir
REM   Ecrit       : Exclusions_Active, Excluded_Name
REM   Appelle     : Add_Exclusion
REM   Appele par  : Check_Source
REM   Commandes   : DEL
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Prepare_Exclusions
    SET "Exclusions_Active="
    IF EXIST "%File_System_Run_Dir%\Excl.pat" DEL /F /Q "%File_System_Run_Dir%\Excl.pat"
    IF EXIST "%File_System_Run_Dir%\Excl_Mid.pat" DEL /F /Q "%File_System_Run_Dir%\Excl_Mid.pat"
    IF NOT EXIST "%Excluded_Folders_File%" EXIT /B 0
    SETLOCAL ENABLEDELAYEDEXPANSION
    >"!File_System_Run_Dir!\Excl_Src.tmp" ECHO(!Source_Dir!\
    ENDLOCAL
    FOR /F "usebackq eol=# tokens=*" %%E IN ("%Excluded_Folders_File%") DO (
        SET "Excluded_Name=%%E"
        CALL :Add_Exclusion
    )
    IF EXIST "%File_System_Run_Dir%\Excl.pat" SET "Exclusions_Active=1"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Add_Exclusion
REM   Role        : Ajoute le motif d'un dossier exclu.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Excluded_Name, File_System_Run_Dir
REM   Ecrit       : Excluded_Escaped
REM   Appelle     : Exclusion_Skipped
REM   Appele par  : Prepare_Exclusions
REM   Commandes   : FIND
REM   Retour      : EXIT /B 0; transfert par GOTO Exclusion_Skipped
REM --------------------------------------------------------------------------
:Add_Exclusion
    FIND /I "\%Excluded_Name%\" "%File_System_Run_Dir%\Excl_Src.tmp" >NUL 2>&1
    IF NOT ERRORLEVEL 1 GOTO :Exclusion_Skipped
    SET "Excluded_Escaped=%Excluded_Name:.=\.%"
    SET "Excluded_Escaped=%Excluded_Escaped:[=\[%"
    SET "Excluded_Escaped=%Excluded_Escaped:]=\]%"
    SET "Excluded_Escaped=%Excluded_Escaped:$=\$%"
    >>"%File_System_Run_Dir%\Excl_Mid.pat" ECHO(\\%Excluded_Escaped%\\
    >>"%File_System_Run_Dir%\Excl.pat" ECHO(\\%Excluded_Escaped%\\
    >>"%File_System_Run_Dir%\Excl.pat" ECHO(\\%Excluded_Escaped%$
    EXIT /B 0
REM --------------------------------------------------------------------------
REM :Exclusion_Skipped
REM   Role        : Ignore une exclusion presente dans le chemin source.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Excluded_Name
REM   Ecrit       : Log_Msg
REM   Appelle     : Log
REM   Appele par  : Add_Exclusion
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Exclusion_Skipped
    SET "Log_Msg=[INFO Exclusion ignored, it is part of the source path] %Excluded_Name%"
    CALL :Log
    EXIT /B 0

REM Removes from the list %~1 the paths matching the exclusion patterns
REM --------------------------------------------------------------------------
REM :Filter_Excluded
REM   Role        : Retire de la liste parametre 1 les dossiers exclus.
REM   Parametres  : 1 = liste de dossiers a filtrer
REM   Lit         : Exclusions_Active, File_System_Run_Dir
REM   Ecrit       : aucun
REM   Appelle     : aucun
REM   Appele par  : Unwanted_Wild, Build_Folder_List
REM   Commandes   : FINDSTR, MOVE
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Filter_Excluded
    IF NOT DEFINED Exclusions_Active EXIT /B 0
    FINDSTR /I /R /V /G:"%File_System_Run_Dir%\Excl.pat" "%~1" >"%~1.flt" 2>NUL
    MOVE /Y "%~1.flt" "%~1" >NUL 2>&1
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Filter_Excluded_Files
REM   Role        : Retire de la liste parametre 1 le contenu des dossiers
REM                 exclus.
REM   Parametres  : 1 = liste de fichiers a filtrer
REM   Lit         : Exclusions_Active, File_System_Run_Dir
REM   Ecrit       : aucun
REM   Appelle     : aucun
REM   Appele par  : Build_File_List
REM   Commandes   : FINDSTR, MOVE
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Filter_Excluded_Files
    IF NOT DEFINED Exclusions_Active EXIT /B 0
    FINDSTR /I /R /V /G:"%File_System_Run_Dir%\Excl_Mid.pat" "%~1" >"%~1.flt" 2>NUL
    MOVE /Y "%~1.flt" "%~1" >NUL 2>&1
    EXIT /B 0

REM Token_File must hold at least one line that is not blank and not a # comment
REM (a line holding only # is a token, as in SpecialCharacters.txt).
REM Logs an error and returns 1 otherwise; the caller skips its step.
REM The Error_Count counters are not touched.
REM --------------------------------------------------------------------------
REM :Check_Token_File
REM   Role        : Verifie que Token_File contient au moins une entree.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Token_File
REM   Ecrit       : Token_Ready, Log_Msg
REM   Appelle     : Log
REM   Appele par  : Step_04_Discard_Unwanted_Folders,
REM                 Step_05_Discard_Unwanted_Files, Step_06_Rename_Files,
REM                 Step_07_Rename_Folders
REM   Commandes   : FINDSTR
REM   Retour      : EXIT /B 0, 1
REM --------------------------------------------------------------------------
:Check_Token_File
    SET "Token_Ready="
    IF EXIST "%Token_File%" FOR /F "usebackq delims=" %%L IN (`FINDSTR /V /R /C:"^[ ]*$" /C:"^#." "%Token_File%" 2^>NUL`) DO SET "Token_Ready=1"
    IF DEFINED Token_Ready EXIT /B 0
    SET "Log_Msg=[ERROR Token file missing or empty, step skipped] %Token_File%"
    CALL :Log
    EXIT /B 1

REM Prepares the character list shared by the file and folder renames:
REM   Special_Work.lst : tokens that need the plain substitution
REM   Split_Delims     : ~ and ! cannot go through a substitution, they are
REM                      removed by splitting the name (see Split_Chars)
REM * and " cannot be part of a Windows name, they are left out.
REM --------------------------------------------------------------------------
REM :Prepare_Special_Tokens
REM   Role        : Prepare les caracteres a remplacer et les separateurs ~ et
REM                 !.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Special_Characters_File, Split_Tilde, Split_Bang,
REM                 File_System_Run_Dir
REM   Ecrit       : Split_Delims, Split_Tilde, Split_Bang
REM   Appelle     : aucun
REM   Appele par  : Step_06_Rename_Files, Step_07_Rename_Folders
REM   Commandes   : FINDSTR
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Prepare_Special_Tokens
    SET "Split_Delims="
    REM FOR /F accepte les fins de ligne LF et CRLF (FINDSTR /X echoue sur un fichier LF)
    SET "Split_Tilde="
    SET "Split_Bang="
    FOR /F "usebackq eol=| delims=" %%L IN ("%Special_Characters_File%") DO IF "%%L"=="~" SET "Split_Tilde=~"
    FOR /F "usebackq eol=| delims=" %%L IN ("%Special_Characters_File%") DO IF "%%L"=="!" SET "Split_Bang=!"
    SET "Split_Delims=%Split_Tilde%%Split_Bang%"
    FINDSTR /V /R /C:"^#." /C:"^$" "%Special_Characters_File%" >"%File_System_Run_Dir%\Special_Raw.lst" 2>NUL
    >"%File_System_Run_Dir%\Special_Skip.txt" ECHO(*
    >>"%File_System_Run_Dir%\Special_Skip.txt" ECHO(^"
    >>"%File_System_Run_Dir%\Special_Skip.txt" ECHO(~
    >>"%File_System_Run_Dir%\Special_Skip.txt" ECHO(!
    FINDSTR /V /L /G:"%File_System_Run_Dir%\Special_Skip.txt" "%File_System_Run_Dir%\Special_Raw.lst" >"%File_System_Run_Dir%\Special_Work.lst" 2>NUL
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Split_Chars
REM   Role        : Remplace par un espace les separateurs ~ et ! de
REM                 Clean_Value.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Split_Delims
REM   Ecrit       : aucun
REM   Appelle     : aucun
REM   Appele par  : Clean_Name
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0; enchaine sur Split_Loop
REM --------------------------------------------------------------------------
:Split_Chars
    IF NOT DEFINED Split_Delims EXIT /B 0

REM --------------------------------------------------------------------------
REM :Split_Loop
REM   Role        : Boucle de remplacement de Split_Chars.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Split_Delims, Part_Left, Part_Right
REM   Ecrit       : Part_Left, Part_Right, Clean_Value
REM   Appelle     : Split_Loop
REM   Appele par  : Split_Loop
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0; transfert par GOTO Split_Loop
REM --------------------------------------------------------------------------
:Split_Loop
    SET "Part_Left="
    SET "Part_Right="
    FOR /F "eol=| tokens=1,* delims=%Split_Delims%" %%A IN ("%Clean_Value%") DO (
        SET "Part_Left=%%A"
        SET "Part_Right=%%B"
    )
    IF "%Part_Left%%Part_Right%"=="%Clean_Value%" EXIT /B 0
    SET "Clean_Value=%Part_Left% %Part_Right%"
    GOTO :Split_Loop
    EXIT /B 0

REM Clean_Value in, Clean_Value out (files: name without extension, folders: full name)
REM --------------------------------------------------------------------------
REM :Clean_Name
REM   Role        : Nettoie Clean_Value (caracteres speciaux et espaces).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Clean_Value, File_System_Run_Dir
REM   Ecrit       : Work_Name
REM   Appelle     : Split_Chars, Collapse_Spaces
REM   Appele par  : Rename_File_Clean, Rename_Folder_Clean
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO Collapse_Spaces
REM --------------------------------------------------------------------------
:Clean_Name
    CALL :Split_Chars
    SETLOCAL ENABLEDELAYEDEXPANSION
    SET "Work_Name=!Clean_Value!"
    IF EXIST "!File_System_Run_Dir!\Special_Work.lst" FOR /F "usebackq eol=\ delims=" %%C IN ("!File_System_Run_Dir!\Special_Work.lst") DO (
        IF DEFINED Work_Name SET "Work_Name=!Work_Name:%%C= !"
    )
    GOTO :Collapse_Spaces

REM Reached by GOTO only: ends the SETLOCAL of the two cleaners above
REM --------------------------------------------------------------------------
REM :Collapse_Spaces
REM   Role        : Reduit les espaces repetes et ceux des extremites.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : Work_Name
REM   Appelle     : Collapse_Spaces, Collapse_Done
REM   Appele par  : Strip_Token, Clean_Name, Collapse_Spaces
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO Collapse_Done, Collapse_Spaces;
REM                 enchaine sur Collapse_Done
REM --------------------------------------------------------------------------
:Collapse_Spaces
    IF NOT DEFINED Work_Name GOTO :Collapse_Done
    IF NOT "!Work_Name!"=="!Work_Name:  = !" (
        SET "Work_Name=!Work_Name:  = !"
        GOTO :Collapse_Spaces
    )
    IF "!Work_Name:~0,1!"==" " (
        SET "Work_Name=!Work_Name:~1!"
        GOTO :Collapse_Spaces
    )
    IF "!Work_Name:~-1!"==" " (
        SET "Work_Name=!Work_Name:~0,-1!"
        GOTO :Collapse_Spaces
    )

REM --------------------------------------------------------------------------
REM :Collapse_Done
REM   Role        : Retourne le nom nettoye dans Clean_Value.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Work_Name
REM   Ecrit       : Clean_Value
REM   Appelle     : aucun
REM   Appele par  : Collapse_Spaces
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Collapse_Done
    FOR /F delims^=^ eol^= %%V IN ("x!Work_Name!") DO (
        ENDLOCAL
        SET "Clean_Value=%%V"
    )
    SET "Clean_Value=%Clean_Value:~1%"
    EXIT /B 0

REM Sets Final_Name. Same name + same extension already in Target_Dir:
REM   - identical content to Final_Name unchanged and Same_Content=1
REM                          (callers quarantine the source, nothing is renamed)
REM   - different content to Final_Name gets a _N suffix
REM Files are compared with FC /B. Folders are compared (same files, same
REM sub-folder tree, FC /B on each file) only when Compare_Dirs is defined;
REM otherwise a folder collision always gets a suffix.
REM --------------------------------------------------------------------------
REM :Resolve_Collision
REM   Role        : Calcule Final_Name sans ecraser ; Same_Content=1 si
REM                 identique.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Base_Name, Ext_Name, Item_Path
REM   Ecrit       : Final_Name, Collision_Index, Same_Content,
REM                 Collision_Is_Dir
REM   Appelle     : aucun
REM   Appele par  : Rename_File_Clean, Rename_Folder_Clean,
REM                 Move_Library_Files, Op_Quarantine
REM   Commandes   : internes uniquement
REM   Retour      : enchaine sur Resolve_Collision_Loop
REM --------------------------------------------------------------------------
:Resolve_Collision
    SET "Final_Name=%Base_Name%%Ext_Name%"
    SET "Collision_Index=0"
    SET "Same_Content="
    SET "Collision_Is_Dir="
    IF EXIST "%Item_Path%\" SET "Collision_Is_Dir=1"

REM --------------------------------------------------------------------------
REM :Resolve_Collision_Loop
REM   Role        : Teste le nom candidat.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Target_Dir, Final_Name, Collision_Is_Dir, Item_Path
REM   Ecrit       : Same_Content
REM   Appelle     : Resolve_Collision_Dir, Resolve_Collision_Next
REM   Appele par  : Resolve_Collision_Next
REM   Commandes   : FC
REM   Retour      : EXIT /B 0; transfert par GOTO Resolve_Collision_Dir,
REM                 Resolve_Collision_Next
REM --------------------------------------------------------------------------
:Resolve_Collision_Loop
    IF NOT EXIST "%Target_Dir%\%Final_Name%" EXIT /B 0
    IF DEFINED Collision_Is_Dir GOTO :Resolve_Collision_Dir
    IF EXIST "%Target_Dir%\%Final_Name%\" GOTO :Resolve_Collision_Next
    FC /B "%Item_Path%" "%Target_Dir%\%Final_Name%" >NUL 2>&1
    IF ERRORLEVEL 1 GOTO :Resolve_Collision_Next
    SET "Same_Content=1"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Resolve_Collision_Dir
REM   Role        : Compare deux dossiers de meme nom.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Compare_Dirs, Target_Dir, Final_Name, Item_Path
REM   Ecrit       : Is_Duplicate, Dir_A, Dir_B, Same_Content
REM   Appelle     : Compare_Folders, Resolve_Collision_Next
REM   Appele par  : Resolve_Collision_Loop
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0; transfert par GOTO Resolve_Collision_Next
REM --------------------------------------------------------------------------
:Resolve_Collision_Dir
    IF NOT DEFINED Compare_Dirs GOTO :Resolve_Collision_Next
    IF NOT EXIST "%Target_Dir%\%Final_Name%\" GOTO :Resolve_Collision_Next
    SET "Is_Duplicate="
    SET "Dir_A=%Item_Path%"
    SET "Dir_B=%Target_Dir%\%Final_Name%"
    CALL :Compare_Folders
    IF NOT DEFINED Is_Duplicate GOTO :Resolve_Collision_Next
    SET "Same_Content=1"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Resolve_Collision_Next
REM   Role        : Essaie le suffixe _N suivant.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Base_Name, Collision_Index, Ext_Name
REM   Ecrit       : Collision_Index, Final_Name
REM   Appelle     : Resolve_Collision_Loop
REM   Appele par  : Resolve_Collision_Loop, Resolve_Collision_Dir
REM   Commandes   : internes uniquement
REM   Retour      : transfert par GOTO Resolve_Collision_Loop
REM --------------------------------------------------------------------------
:Resolve_Collision_Next
    SET /A "Collision_Index+=1"
    SET "Final_Name=%Base_Name%_%Collision_Index%%Ext_Name%"
    GOTO :Resolve_Collision_Loop

REM --------------------------------------------------------------------------
REM :String_Length
REM   Role        : Retourne dans parametre 2 la longueur de la variable
REM                 parametre 1.
REM   Parametres  : 1 = nom de la variable a mesurer; 2 = nom de la variable
REM                 recevant la longueur
REM   Lit         : aucun
REM   Ecrit       : Len_Text, Len_Total
REM   Appelle     : aucun
REM   Appele par  : Check_Source, Path_Depth, Report_Long_Path,
REM                 Handle_Long_Folder, Count_Underscores,
REM                 Generate_Timestamp_Dashboard, Compare_Folders,
REM                 Select_Scratch_Dir
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:String_Length
    SETLOCAL ENABLEDELAYEDEXPANSION
    SET "Len_Text=!%~1!#"
    SET "Len_Total=0"
    FOR %%N IN (16384 8192 4096 2048 1024 512 256 128 64 32 16 8 4 2 1) DO (
        IF NOT "!Len_Text:~%%N,1!"=="" (
            SET /A "Len_Total+=%%N"
            SET "Len_Text=!Len_Text:~%%N!"
        )
    )
    ENDLOCAL & SET "%~2=%Len_Total%"
    EXIT /B 0

REM Sets Is_Duplicate=1 when Dir_A and Dir_B hold the same sub-folder tree and,
REM in every folder, the same files by content (FC /B), one file for one
REM file, file names ignored. Folders without any file are never duplicates.
REM --------------------------------------------------------------------------
REM :Compare_Folders
REM   Role        : Is_Duplicate=1 si Dir_A et Dir_B ont la meme arborescence
REM                 et les memes contenus.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Dir_A, Dir_B, File_System_Run_Dir
REM   Ecrit       : Has_Difference, Count_A, Count_B, Skip_A, Skip_B,
REM                 Is_Duplicate
REM   Appelle     : String_Length, Write_Relative, Compare_Rel_Dir
REM   Appele par  : Rename_One_Folder, Compare_With_Kept,
REM                 Resolve_Collision_Dir
REM   Commandes   : DIR, FC, FIND, SORT
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Compare_Folders
    IF /I "%Dir_A%"=="%Dir_B%" EXIT /B 0
    IF NOT EXIST "%Dir_A%\" EXIT /B 0
    IF NOT EXIST "%Dir_B%\" EXIT /B 0
    SET "Has_Difference="
    SET "Count_A=0"
    SET "Count_B=0"
    FOR /F %%C IN ('DIR /A-D /B /S "%Dir_A%" 2^>NUL ^| FIND /C /V ""') DO SET "Count_A=%%C"
    FOR /F %%C IN ('DIR /A-D /B /S "%Dir_B%" 2^>NUL ^| FIND /C /V ""') DO SET "Count_B=%%C"
    IF "%Count_A%"=="0" EXIT /B 0
    IF NOT "%Count_A%"=="%Count_B%" EXIT /B 0
    DIR /AD /B /S "%Dir_A%" >"%File_System_Run_Dir%\Sub_A.lst" 2>NUL
    DIR /AD /B /S "%Dir_B%" >"%File_System_Run_Dir%\Sub_B.lst" 2>NUL
    CALL :String_Length Dir_A Skip_A
    CALL :String_Length Dir_B Skip_B
    SET /A "Skip_A+=1"
    SET /A "Skip_B+=1"
    CALL :Write_Relative "%File_System_Run_Dir%\Sub_A.lst" "%File_System_Run_Dir%\Rel_A.lst" %Skip_A%
    CALL :Write_Relative "%File_System_Run_Dir%\Sub_B.lst" "%File_System_Run_Dir%\Rel_B.lst" %Skip_B%
    SORT "%File_System_Run_Dir%\Rel_A.lst" /O "%File_System_Run_Dir%\Rel_A.srt"
    SORT "%File_System_Run_Dir%\Rel_B.lst" /O "%File_System_Run_Dir%\Rel_B.srt"
    FC /C "%File_System_Run_Dir%\Rel_A.srt" "%File_System_Run_Dir%\Rel_B.srt" >NUL 2>&1
    IF ERRORLEVEL 1 EXIT /B 0
    CALL :Compare_Rel_Dir ""
    FOR /F "usebackq delims=" %%R IN ("%File_System_Run_Dir%\Rel_A.srt") DO CALL :Compare_Rel_Dir "%%R"
    IF NOT DEFINED Has_Difference SET "Is_Duplicate=1"
    EXIT /B 0

REM Writes the lines of %~1 without their first %~3 characters to %~2
REM --------------------------------------------------------------------------
REM :Write_Relative
REM   Role        : Ecrit dans parametre 2 les chemins de parametre 1 sans
REM                 leurs parametre 3 premiers caracteres.
REM   Parametres  : 1 = liste source; 2 = liste cible; 3 = nombre de
REM                 caracteres a retirer
REM   Lit         : aucun
REM   Ecrit       : Rel_Line
REM   Appelle     : aucun
REM   Appele par  : Compare_Folders
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Write_Relative
    SETLOCAL ENABLEDELAYEDEXPANSION
    >"%~2" (
        FOR /F "usebackq delims=" %%F IN ("%~1") DO (
            SET "Rel_Line=%%F"
            ECHO(!Rel_Line:~%~3!
        )
    )
    ENDLOCAL
    EXIT /B 0

REM Compares the files of Dir_A\%~1 and Dir_B\%~1 by content, names ignored
REM --------------------------------------------------------------------------
REM :Compare_Rel_Dir
REM   Role        : Compare les fichiers du sous-dossier parametre 1.
REM   Parametres  : 1 = sous-dossier relatif (vide = racine)
REM   Lit         : Dir_A, Dir_B, File_System_Run_Dir
REM   Ecrit       : Compare_Path_A, Compare_Path_B, Count_List_A,
REM                 Count_List_B, Has_Difference, Last_Size
REM   Appelle     : List_Dir_Files, Size_Group_Step
REM   Appele par  : Compare_Folders
REM   Commandes   : FIND, SORT
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Compare_Rel_Dir
    IF DEFINED Has_Difference EXIT /B 0
    SET "Compare_Path_A=%Dir_A%"
    SET "Compare_Path_B=%Dir_B%"
    IF NOT "%~1"=="" SET "Compare_Path_A=%Dir_A%\%~1"
    IF NOT "%~1"=="" SET "Compare_Path_B=%Dir_B%\%~1"
    CALL :List_Dir_Files "%Compare_Path_A%" "%File_System_Run_Dir%\FA.lst"
    CALL :List_Dir_Files "%Compare_Path_B%" "%File_System_Run_Dir%\FB.lst"
    SORT "%File_System_Run_Dir%\FA.lst" /O "%File_System_Run_Dir%\FA.srt"
    SORT "%File_System_Run_Dir%\FB.lst" /O "%File_System_Run_Dir%\FB.srt"
    SET "Count_List_A=0"
    SET "Count_List_B=0"
    FOR /F %%C IN ('FIND /C /V "" ^< "%File_System_Run_Dir%\FA.srt"') DO SET "Count_List_A=%%C"
    FOR /F %%C IN ('FIND /C /V "" ^< "%File_System_Run_Dir%\FB.srt"') DO SET "Count_List_B=%%C"
    IF NOT "%Count_List_A%"=="%Count_List_B%" SET "Has_Difference=1" & EXIT /B 0
    IF "%Count_List_A%"=="0" EXIT /B 0
    SET "Last_Size="
    FOR /F "usebackq tokens=1 delims=|" %%Z IN ("%File_System_Run_Dir%\FA.srt") DO CALL :Size_Group_Step "%%Z"
    EXIT /B 0

REM Line format: size (15 digits)/file name
REM --------------------------------------------------------------------------
REM :List_Dir_Files
REM   Role        : Ecrit dans parametre 2 taille et nom des fichiers de
REM                 parametre 1.
REM   Parametres  : 1 = dossier a lister; 2 = fichier liste a ecrire
REM   Lit         : aucun
REM   Ecrit       : Size_Pad
REM   Appelle     : aucun
REM   Appele par  : Compare_Rel_Dir
REM   Commandes   : DIR
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:List_Dir_Files
    SETLOCAL ENABLEDELAYEDEXPANSION
    >"%~2" (
        FOR /F "usebackq delims=" %%N IN (`DIR /A-D /B "%~1" 2^>NUL`) DO (
            FOR %%S IN ("%~1\%%N") DO (
                SET "Size_Pad=000000000000000%%~zS"
                ECHO(!Size_Pad:~-15!^|%%N
            )
        )
    )
    ENDLOCAL
    EXIT /B 0

REM The files of one size are matched one for one: each file of A needs an
REM unused file of B with the same bytes
REM --------------------------------------------------------------------------
REM :Size_Group_Step
REM   Role        : Apparie les fichiers d'une meme taille.
REM   Parametres  : 1 = taille (15 chiffres) du groupe a apparier
REM   Lit         : Has_Difference, File_System_Run_Dir
REM   Ecrit       : Last_Size, Group_Size, Pool_Count
REM   Appelle     : Add_Pool, Match_One
REM   Appele par  : Compare_Rel_Dir
REM   Commandes   : FINDSTR
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Size_Group_Step
    IF DEFINED Has_Difference EXIT /B 0
    IF "%~1"=="%Last_Size%" EXIT /B 0
    SET "Last_Size=%~1"
    SET "Group_Size=%~1"
    SET "Pool_Count=0"
    FOR /F "usebackq tokens=1,* delims=|" %%P IN (`FINDSTR /B /L /C:"%Group_Size%|" "%File_System_Run_Dir%\FB.srt"`) DO CALL :Add_Pool "%%Q"
    FOR /F "usebackq tokens=1,* delims=|" %%P IN (`FINDSTR /B /L /C:"%Group_Size%|" "%File_System_Run_Dir%\FA.srt"`) DO CALL :Match_One "%%Q"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Add_Pool
REM   Role        : Ajoute un candidat du dossier B.
REM   Parametres  : 1 = nom de fichier candidat du dossier B
REM   Lit         : aucun
REM   Ecrit       : Pool_Count
REM   Appelle     : aucun
REM   Appele par  : Size_Group_Step
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Add_Pool
    SET /A "Pool_Count+=1"
    SET "Pool_%Pool_Count%=%~1"
    SET "Pool_Used_%Pool_Count%="
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Match_One
REM   Role        : Cherche un equivalent du fichier parametre 1.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Has_Difference
REM   Ecrit       : Matched, Pool_Index
REM   Appelle     : aucun
REM   Appele par  : Size_Group_Step
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0; enchaine sur Match_Loop
REM --------------------------------------------------------------------------
:Match_One
    IF DEFINED Has_Difference EXIT /B 0
    SET "Matched="
    SET "Pool_Index=0"

REM --------------------------------------------------------------------------
REM :Match_Loop
REM   Role        : Compare le fichier aux candidats libres.
REM   Parametres  : 1 = nom du fichier du dossier A a apparier
REM   Lit         : Pool_Count, Pool_Used_<Pool_Index>, Compare_Path_A, Compare_Path_B
REM   Ecrit       : Pool_Index, Candidate_Name, Matched
REM   Appelle     : Match_Loop, Match_Done
REM   Appele par  : Match_Loop
REM   Commandes   : FC
REM   Retour      : transfert par GOTO Match_Done, Match_Loop; enchaine sur
REM                 Match_Done
REM --------------------------------------------------------------------------
:Match_Loop
    SET /A "Pool_Index+=1"
    IF %Pool_Index% GTR %Pool_Count% GOTO :Match_Done
    IF DEFINED Pool_Used_%Pool_Index% GOTO :Match_Loop
    CALL SET "Candidate_Name=%%Pool_%Pool_Index%%%"
    FC /B "%Compare_Path_A%\%~1" "%Compare_Path_B%\%Candidate_Name%" >NUL 2>&1
    IF ERRORLEVEL 1 GOTO :Match_Loop
    SET "Pool_Used_%Pool_Index%=1"
    SET "Matched=1"

REM --------------------------------------------------------------------------
REM :Match_Done
REM   Role        : Marque la difference si aucun equivalent.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Matched
REM   Ecrit       : Has_Difference
REM   Appelle     : aucun
REM   Appele par  : Match_Loop
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Match_Done
    IF NOT DEFINED Matched SET "Has_Difference=1"
    EXIT /B 0

REM ########################################################################
REM #  OPERATIONS (input: Item_Path, Item_Reason)
REM ########################################################################
REM --------------------------------------------------------------------------
REM :Op_Quarantine
REM   Role        : Deplace Item_Path en quarantaine (motif : Item_Reason).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Profile, Item_Reason, Target_Dir, Final_Name
REM   Ecrit       : Log_Msg, Item_Is_Dir, Quarantine_Count_Dir,
REM                 Quarantine_Count_File
REM   Appelle     : Log, Set_Target_Dir, Resolve_Collision, Op_Failed
REM   Appele par  : Folder_Inaccessible, Check_Banned_Extension, Unwanted_Act,
REM                 Rename_One_File, Rename_File_Lock, Rename_File_Duplicate,
REM                 Rename_File_Failed, Normalize_Extension_Collision,
REM                 Normalize_Extension_Rejected, Rename_One_Folder,
REM                 Rename_Folder_Duplicate, Rename_Folder_Failed,
REM                 Discard_Duplicate_Folder, Discard_Duplicate_File,
REM                 Dispatch_Quarantine, Move_Library_File_Duplicate
REM   Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
REM                 /TEST (rien n'est modifie hors mode Real)
REM   Commandes   : ATTRIB, MD, MOVE
REM   Retour      : EXIT /B 0; transfert par GOTO Op_Failed
REM --------------------------------------------------------------------------
:Op_Quarantine
    IF NOT EXIST "%Item_Path%" EXIT /B 0
    IF NOT "%Profile%"=="Real" (
        SET "Log_Msg=[NOT APPLIED QUARANTINE: %Item_Reason%] %Item_Path%"
        CALL :Log
        EXIT /B 0
    )
    SET "Item_Is_Dir="
    IF EXIST "%Item_Path%\" SET "Item_Is_Dir=1"
    CALL :Set_Target_Dir Quarantine_Run_Dir
    IF NOT EXIST "%Target_Dir%\" MD "%Target_Dir%" >NUL 2>&1
    CALL :Resolve_Collision
    ATTRIB -H -S "%Item_Path%" >NUL 2>&1
    MOVE /Y "%Item_Path%" "%Target_Dir%\%Final_Name%" >NUL 2>&1
    IF ERRORLEVEL 1 GOTO :Op_Failed
    IF DEFINED Item_Is_Dir (SET /A "Quarantine_Count_Dir+=1") ELSE (SET /A "Quarantine_Count_File+=1")
    SET "Log_Msg=[QUARANTINED: %Item_Reason%] %Item_Path%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Op_Delete
REM   Role        : Supprime Item_Path (motif : Item_Reason).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Profile, Item_Reason
REM   Ecrit       : Log_Msg, Item_Is_Dir
REM   Appelle     : Log, Op_Failed, Op_Deleted
REM   Appele par  : Delete_If_Empty_File, Normalize_Extension, Purge_One_Item
REM   Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
REM                 /TEST (rien n'est modifie hors mode Real)
REM   Commandes   : DEL, RD
REM   Retour      : EXIT /B 0; transfert par GOTO Op_Failed, Op_Deleted
REM --------------------------------------------------------------------------
:Op_Delete
    IF NOT EXIST "%Item_Path%" EXIT /B 0
    IF NOT "%Profile%"=="Real" (
        SET "Log_Msg=[NOT APPLIED DELETE: %Item_Reason%] %Item_Path%"
        CALL :Log
        EXIT /B 0
    )
    SET "Item_Is_Dir="
    IF EXIST "%Item_Path%\" SET "Item_Is_Dir=1"
    IF DEFINED Item_Is_Dir (
        RD /S /Q "%Item_Path%" >NUL 2>&1
    ) ELSE (
        DEL /F /Q /A "%Item_Path%" >NUL 2>&1
    )
    IF EXIST "%Item_Path%" GOTO :Op_Failed
    GOTO :Op_Deleted

REM %~1 = name of the run folder variable. Target_Dir mirrors the position of
REM Item_Path below Source_Dir (no drive letter, no source path).
REM --------------------------------------------------------------------------
REM :Set_Target_Dir
REM   Role        : Calcule Target_Dir en reproduisant l'arborescence source.
REM   Parametres  : 1 = nom de la variable du dossier d'execution
REM                 (Library_Run_Dir ou Quarantine_Run_Dir)
REM   Lit         : Item_Path
REM   Ecrit       : Item_Parent, Base_Name, Ext_Name, Rel_Parent, Target_Dir
REM   Appelle     : aucun
REM   Appele par  : Move_Library_Files, Op_Quarantine
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Set_Target_Dir
    FOR %%G IN ("%Item_Path%") DO (
        SET "Item_Parent=%%~dpG"
        SET "Base_Name=%%~nG"
        SET "Ext_Name=%%~xG"
    )
    CALL SET "Rel_Parent=%%Item_Parent:~%Source_Len%%%"
    CALL SET "Target_Dir=%%%~1%%%%Rel_Parent:~0,-1%%"
    EXIT /B 0

REM RD without /S only removes a folder that is really empty
REM --------------------------------------------------------------------------
REM :Op_Delete_Empty_Folder
REM   Role        : Supprime un dossier reellement vide.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Profile, Item_Reason, Item_Path
REM   Ecrit       : Log_Msg, Item_Is_Dir
REM   Appelle     : Log, Op_Failed
REM   Appele par  : Delete_If_Empty_Folder
REM   Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
REM                 /TEST (rien n'est modifie hors mode Real)
REM   Commandes   : RD
REM   Retour      : EXIT /B 0; transfert par GOTO Op_Failed; enchaine sur
REM                 Op_Deleted
REM --------------------------------------------------------------------------
:Op_Delete_Empty_Folder
    IF NOT "%Profile%"=="Real" (
        SET "Log_Msg=[NOT APPLIED DELETE: %Item_Reason%] %Item_Path%"
        CALL :Log
        EXIT /B 0
    )
    SET "Item_Is_Dir=1"
    RD "%Item_Path%" >NUL 2>&1
    IF EXIST "%Item_Path%\" GOTO :Op_Failed

REM --------------------------------------------------------------------------
REM :Op_Deleted
REM   Role        : Compte et journalise la suppression.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Is_Dir, Item_Reason, Item_Path
REM   Ecrit       : Deleted_Count_Dir, Deleted_Count_File, Log_Msg
REM   Appelle     : Log
REM   Appele par  : Op_Delete
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Op_Deleted
    IF DEFINED Item_Is_Dir (SET /A "Deleted_Count_Dir+=1") ELSE (SET /A "Deleted_Count_File+=1")
    SET "Log_Msg=[DELETED: %Item_Reason%] %Item_Path%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Op_Failed
REM   Role        : Compte et journalise l'echec d'une operation.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Is_Dir, Item_Reason, Item_Path
REM   Ecrit       : Error_Count_Dir, Error_Count_File, Log_Msg
REM   Appelle     : Log
REM   Appele par  : Normalize_Extension_Blocked, Op_Quarantine, Op_Delete,
REM                 Op_Delete_Empty_Folder
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Op_Failed
    IF DEFINED Item_Is_Dir (SET /A "Error_Count_Dir+=1") ELSE (SET /A "Error_Count_File+=1")
    SET "Log_Msg=[ERROR Operation failed: %Item_Reason%] %Item_Path%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Find_Integrity_Tools
REM   Role        : Recherche QPDF, FFPROBE et 7-Zip une seule fois par
REM                 execution en mode FULL.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Integrity_Mode
REM   Ecrit       : Has_Qpdf, Has_Ffprobe, Seven_Zip_Exe
REM   Appelle     : aucun
REM   Appele par  : Step_11_Check_File_Integrity
REM   Commandes   : QPDF, FFPROBE, WHERE, 7Z
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Find_Integrity_Tools
    SET "Has_Qpdf="
    SET "Has_Ffprobe="
    SET "Seven_Zip_Exe="
    IF NOT "%Integrity_Mode%"=="FULL" EXIT /B 0
    WHERE QPDF >NUL 2>&1 && SET "Has_Qpdf=1"
    WHERE FFPROBE >NUL 2>&1 && SET "Has_Ffprobe=1"
    WHERE 7z >NUL 2>&1 && SET "Seven_Zip_Exe=7z"
    IF NOT DEFINED Seven_Zip_Exe IF EXIST "%ProgramFiles%\7-Zip\7z.exe" SET "Seven_Zip_Exe=%ProgramFiles%\7-Zip\7z.exe"
    IF NOT DEFINED Seven_Zip_Exe IF EXIST "%ProgramFiles(x86)%\7-Zip\7z.exe" SET "Seven_Zip_Exe=%ProgramFiles(x86)%\7-Zip\7z.exe"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Read_Centiseconds
REM   Role        : Convertit l'heure courante %TIME% en centiemes de seconde
REM                 depuis minuit et la stocke dans la variable %1.
REM   Parametres  : 1 = nom de la variable recevant les centiemes de seconde
REM   Lit         : aucun
REM   Ecrit       : Time_Text
REM   Appelle     : aucun
REM   Appele par  : Init_Integrity_Counters, Log_Integrity_Summary
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Read_Centiseconds
    SET "Time_Text=%TIME: =0%"
    SET /A "%~1=(1%Time_Text:~0,2%-100)*360000+(1%Time_Text:~3,2%-100)*6000+(1%Time_Text:~6,2%-100)*100+(1%Time_Text:~9,2%-100)"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Read_Header
REM   Role        : Lit les 8 premiers octets.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, File_System_Run_Dir
REM   Ecrit       : aucun
REM   Appelle     : aucun
REM   Appele par  : Check_One_File_Native, Check_Txt_File
REM   Commandes   : FC
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Read_Header
    FOR /L %%I IN (0,1,7) DO SET "Hex_%%I=41"
    FOR /F "tokens=1,2 delims=: " %%A IN ('FC /B "%Item_Path%" "%File_System_Run_Dir%\Probe.bin" 2^>NUL') DO (
        FOR /L %%I IN (0,1,7) DO IF "%%A"=="0000000%%I" SET "Hex_%%I=%%B"
    )
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Check_Txt_File
REM   Role        : Controle un fichier texte.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Size, Hex_0, Hex_1
REM   Ecrit       : Header_Bad, Bad_Bytes, Bad_Found
REM   Appelle     : Read_Header
REM   Appele par  : Check_One_File_Native
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Check_Txt_File
    IF "%Item_Size%"=="0" SET "Header_Bad=1" & EXIT /B 0
    REM Controle leger : 8 premiers octets seulement (BOM UTF-16, sinon octets de controle)
    CALL :Read_Header
    IF /I "%Hex_0%%Hex_1%"=="FFFE" EXIT /B 0
    IF /I "%Hex_0%%Hex_1%"=="FEFF" EXIT /B 0
    SET "Bad_Bytes= 00 01 02 03 04 05 06 07 08 0B 0C 0E 0F 10 11 12 13 14 15 16 17 18 19 1A 1B 1C 1D 1E 1F 7F "
    SET "Bad_Found="
    SETLOCAL ENABLEDELAYEDEXPANSION
    FOR %%I IN (0 1 2 3 4 5 6 7) DO FOR %%B IN (!Hex_%%I!) DO IF NOT "!Bad_Bytes: %%B =!"=="!Bad_Bytes!" SET "Bad_Found=1"
    ENDLOCAL & IF "%Bad_Found%"=="1" SET "Header_Bad=1"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Count_Library_File
REM   Role        : Compte un fichier par format.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path
REM   Ecrit       : Item_Ext, Format_Name, Total_Files
REM   Appelle     : aucun
REM   Appele par  : Generate_Kpi_Dashboard, For_Each_File
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Count_Library_File
    FOR %%G IN ("%Item_Path%") DO SET "Item_Ext=%%~xG"
    SET "Format_Name=Other"
    FOR %%E IN (Txt Mp4 Pdf Zip) DO IF /I "%Item_Ext%"==".%%E" SET "Format_Name=%%E"
    SET /A "Total_%Format_Name%+=1"
    SET /A "Total_Files+=1"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Count_In_Log
REM   Role        : Compte dans Log_File les lignes contenant parametre 1 ;
REM                 resultat dans parametre 2. Utilise FIND /C. Coultux sur de
REM                 tres gros journaux (evite en generation HTML etape).
REM   Parametres  : 1 = texte a compter dans le journal; 2 = nom de la
REM                 variable recevant le total
REM   Lit         : Log_File
REM   Ecrit       : aucun
REM   Appelle     : aucun
REM   Appele par  : Generate_Kpi_Dashboard
REM   Commandes   : FIND
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Count_In_Log
    SET "%~2=0"
    FOR /F %%C IN ('FIND /C "%~1" ^< "%Log_File%"') DO SET "%~2=%%C"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Review_Files
REM   Role        : Ouvre le tableau de bord et liste 10 fichiers retenus.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Profile, Quiet_Mode, Dashboard_Project_Dir,
REM                 Library_Run_Dir
REM   Ecrit       : Review_Count, Saved_Source_Dir, Source_Dir,
REM                 Saved_Exclusions, Exclusions_Active
REM   Appelle     : For_Each_File, Review_One_File
REM   Appele par  : Check_Source
REM   Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
REM                 /TEST (rien n'est modifie hors mode Real)
REM   Commandes   : START
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Review_Files
    IF NOT "%Profile%"=="Real" EXIT /B 0
    IF DEFINED Quiet_Mode EXIT /B 0
    IF EXIST "%Dashboard_Project_Dir%\dashboard-timestamp.html" START "" "%Dashboard_Project_Dir%\dashboard-timestamp.html"
    SET "Review_Count=0"
    SET "Saved_Source_Dir=%Source_Dir%"
    SET "Source_Dir=%Library_Run_Dir%"
    SET "Saved_Exclusions=%Exclusions_Active%"
    SET "Exclusions_Active="
    CALL :For_Each_File Review_One_File
    SET "Exclusions_Active=%Saved_Exclusions%"
    SET "Source_Dir=%Saved_Source_Dir%"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Review_One_File
REM   Role        : Journalise un fichier retenu.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path
REM   Ecrit       : Review_Count, Log_Msg
REM   Appelle     : Log
REM   Appele par  : For_Each_File, Review_Files
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Review_One_File
    IF %Review_Count% GEQ 10 EXIT /B 0
    SET /A "Review_Count+=1"
    SET "Log_Msg=[REVIEW %Review_Count%] %Item_Path%"
    CALL :Log
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Show_Summary
REM   Role        : Affiche le bilan du traitement.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Project_Name, Script_Version, Quarantine_Count_File,
REM                 Quarantine_Count_Dir, Deleted_Count_File,
REM                 Deleted_Count_Dir, Error_Count_File, Error_Count_Dir,
REM                 Renamed_Count, Moved_Count
REM   Ecrit       : Step_Tag, Log_Msg
REM   Appelle     : Log, Log_Blank
REM   Appele par  : Check_Source
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Show_Summary
    CALL :Log_Blank
    SET "Step_Tag="
    SET "Log_Msg= ====================== PROJECT SUMMARY (%Project_Name% v%Script_Version%) ======================="
    CALL :Log
    SET "Log_Msg=Quarantined files / folders : %Quarantine_Count_File% / %Quarantine_Count_Dir%"
    CALL :Log
    SET "Log_Msg=Deleted files / folders     : %Deleted_Count_File% / %Deleted_Count_Dir%"
    CALL :Log
    SET "Log_Msg=Errors files / folders      : %Error_Count_File% / %Error_Count_Dir%"
    CALL :Log
    SET "Log_Msg=Renamed items               : %Renamed_Count%"
    CALL :Log
    SET "Log_Msg=Moved to library            : %Moved_Count%"
    CALL :Log
    CALL :Log_Blank
    EXIT /B 0

REM ########################################################################
REM #  PARAMETERS, DIRECTORIES, LOG
REM ########################################################################
REM --------------------------------------------------------------------------
REM :Normalize_Dir_Path
REM   Role        : Convertit la variable parametre 1 en chemin absolu sans
REM                 barre finale.
REM   Parametres  : 1 = nom de la variable contenant le dossier
REM   Lit         : aucun
REM   Ecrit       : Norm_Path
REM   Appelle     : aucun
REM   Appele par  : Arguments_Done
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Normalize_Dir_Path
    CALL SET "Norm_Path=%%%~1%%"
    FOR %%P IN ("%Norm_Path%") DO SET "Norm_Path=%%~fP"
    IF "%Norm_Path:~-1%"=="\" IF NOT "%Norm_Path:~-2,1%"==":" SET "Norm_Path=%Norm_Path:~0,-1%"
    SET "%~1=%Norm_Path%"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Validate_Prefix
REM   Role        : Refuse un prefixe vide ou contenant un separateur.
REM   Parametres  : 1 = nom de la variable contenant le prefixe
REM   Lit         : aucun
REM   Ecrit       : Check_Value
REM   Appelle     : Prefix_Invalid
REM   Appele par  : Arguments_Done
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0; transfert par GOTO Prefix_Invalid
REM --------------------------------------------------------------------------
:Validate_Prefix
    CALL SET "Check_Value=%%%~1%%"
    IF NOT DEFINED Check_Value GOTO :Prefix_Invalid
    IF NOT "%Check_Value:\=%"=="%Check_Value%" GOTO :Prefix_Invalid
    IF NOT "%Check_Value:/=%"=="%Check_Value%" GOTO :Prefix_Invalid
    IF NOT "%Check_Value::=%"=="%Check_Value%" GOTO :Prefix_Invalid
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Prefix_Invalid
REM   Role        : Signale un prefixe invalide.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : aucun
REM   Appelle     : aucun
REM   Appele par  : Validate_Prefix
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 1
REM --------------------------------------------------------------------------
:Prefix_Invalid
    ECHO [ERROR %~1 is empty or contains a path separator]
    EXIT /B 1

REM --------------------------------------------------------------------------
REM :Validate_Long_Path_Options
REM   Role        : Refuse une action inconnue ou un seuil hors de 100 a
REM                 32000.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Long_Path_Action, Max_Cmd_Path_Len
REM   Ecrit       : aucun
REM   Appelle     : Long_Path_Invalid
REM   Appele par  : Arguments_Done
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0; transfert par GOTO Long_Path_Invalid
REM --------------------------------------------------------------------------
:Validate_Long_Path_Options
    IF /I NOT "%Long_Path_Action%"=="QUARANTINE" IF /I NOT "%Long_Path_Action%"=="REPORT" GOTO :Long_Path_Invalid
    IF NOT DEFINED Max_Cmd_Path_Len GOTO :Long_Path_Invalid
    FOR /F "delims=0123456789" %%X IN ("%Max_Cmd_Path_Len%") DO GOTO :Long_Path_Invalid
    IF %Max_Cmd_Path_Len% LSS 100 GOTO :Long_Path_Invalid
    IF %Max_Cmd_Path_Len% GTR 32000 GOTO :Long_Path_Invalid
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Long_Path_Invalid
REM   Role        : Signale une option de chemin long invalide.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Long_Path_Action, Max_Cmd_Path_Len
REM   Ecrit       : aucun
REM   Appelle     : aucun
REM   Appele par  : Validate_Long_Path_Options
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 1
REM --------------------------------------------------------------------------
:Long_Path_Invalid
    ECHO [ERROR] Invalid long path option action="%Long_Path_Action%" length="%Max_Cmd_Path_Len%"
    EXIT /B 1

REM --------------------------------------------------------------------------
REM :Validate_Retention_Days
REM   Role        : Exige un entier positif ou nul.
REM   Parametres  : 1 = nom de la variable contenant la retention
REM   Lit         : aucun
REM   Ecrit       : Check_Value
REM   Appelle     : Retention_Invalid
REM   Appele par  : Arguments_Done
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0; transfert par GOTO Retention_Invalid
REM --------------------------------------------------------------------------
:Validate_Retention_Days
    CALL SET "Check_Value=%%%~1%%"
    IF NOT DEFINED Check_Value GOTO :Retention_Invalid
    FOR /F "delims=0123456789" %%C IN ("%Check_Value%") DO GOTO :Retention_Invalid
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Retention_Invalid
REM   Role        : Signale une retention invalide.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : aucun
REM   Appelle     : aucun
REM   Appele par  : Validate_Retention_Days
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 1
REM --------------------------------------------------------------------------
:Retention_Invalid
    ECHO [ERROR %~1 must be a non-negative integer]
    EXIT /B 1

REM --------------------------------------------------------------------------
REM :Validate_Mmdd
REM   Role        : Exige une date au format MMJJ.
REM   Parametres  : 1 = nom de la variable contenant la date MMJJ
REM   Lit         : aucun
REM   Ecrit       : Check_Value, Check_Month, Check_Day
REM   Appelle     : Mmdd_Invalid
REM   Appele par  : Arguments_Done
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0; transfert par GOTO Mmdd_Invalid
REM --------------------------------------------------------------------------
:Validate_Mmdd
    CALL SET "Check_Value=%%%~1%%"
    IF NOT DEFINED Check_Value GOTO :Mmdd_Invalid
    FOR /F "delims=0123456789" %%C IN ("%Check_Value%") DO GOTO :Mmdd_Invalid
    IF "%Check_Value:~3,1%"=="" GOTO :Mmdd_Invalid
    IF NOT "%Check_Value:~4,1%"=="" GOTO :Mmdd_Invalid
    SET /A "Check_Month=100%Check_Value:~0,2% %% 100"
    SET /A "Check_Day=100%Check_Value:~2,2% %% 100"
    IF %Check_Month% LSS 1 GOTO :Mmdd_Invalid
    IF %Check_Month% GTR 12 GOTO :Mmdd_Invalid
    IF %Check_Day% LSS 1 GOTO :Mmdd_Invalid
    IF %Check_Day% GTR 31 GOTO :Mmdd_Invalid
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Mmdd_Invalid
REM   Role        : Signale une date invalide.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : aucun
REM   Appelle     : aucun
REM   Appele par  : Validate_Mmdd
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 1
REM --------------------------------------------------------------------------
:Mmdd_Invalid
    ECHO [ERROR %~1 must be a date in MMDD format]
    EXIT /B 1

REM --------------------------------------------------------------------------
REM :Ensure_Directories
REM   Role        : Verifie la source et cree les autres dossiers.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Source_Dir, Library_Dir, Util_Dir, EA_Dir, Outputs_Dir,
REM                 Project_EA_Dir, Log_Dir, Temp_Dir, Quarantine_Dir,
REM                 Dashboard_Dir, Dashboard_Project_Dir, Test_Dir,
REM                 Test_Project_Dir, Generate_Dir, Result_Dir,
REM                 Result_Project_Dir
REM   Ecrit       : aucun
REM   Appelle     : aucun
REM   Appele par  : Check_Source
REM   Commandes   : MD
REM   Retour      : EXIT /B 1, 0
REM --------------------------------------------------------------------------
:Ensure_Directories
    IF NOT EXIST "%Source_Dir%\" (
        ECHO [ERROR] Source folder does not exist "%Source_Dir%"
        EXIT /B 1
    )
    FOR %%P IN ("%Library_Dir%" "%Util_Dir%" "%EA_Dir%" "%Outputs_Dir%" "%Project_EA_Dir%" "%Log_Dir%" "%Temp_Dir%" "%Quarantine_Dir%" "%Dashboard_Dir%" "%Dashboard_Project_Dir%" "%Test_Dir%" "%Test_Project_Dir%" "%Generate_Dir%" "%Result_Dir%" "%Result_Project_Dir%") DO (
        IF NOT EXIST "%%~P\" MD "%%~P" >NUL 2>&1
        IF NOT EXIST "%%~P\" (
            ECHO [ERROR] Cannot create or access folder "%%~P"
            EXIT /B 1
        )
    )
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Setup_Logger
REM   Role        : Cree le fichier journal.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Log_Dir, Log_Prefix, Run_Timestamp
REM   Ecrit       : Log_File
REM   Appelle     : aucun
REM   Appele par  : Check_Source
REM   Commandes   : TYPE
REM   Retour      : EXIT /B 0, 2
REM --------------------------------------------------------------------------
:Setup_Logger
    SET "Log_File=%Log_Dir%\%Log_Prefix%%Run_Timestamp%.log"
    TYPE NUL >"%Log_File%" 2>NUL
    IF EXIST "%Log_File%" EXIT /B 0
    ECHO [ERROR] Could not create log file "%Log_File%"
    EXIT /B 2

REM --------------------------------------------------------------------------
REM :Select_Scratch_Dir
REM   Role        : Evite la limite Windows de 260 caracteres : FC, CERTUTIL
REM                 et FINDSTR echouent au-dela et les fichiers sains
REM                 paraissaient corrompus. Si File_System_Run_Dir depasse
REM                 Max_Scratch_Path_Len, un dossier court sous File_System_Run_Dir le
REM                 remplace (supprime en fin d'execution).
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Scratch_Path_Len, Max_Scratch_Path_Len
REM   Ecrit       : Short_Scratch_Dir, File_System_Run_Dir
REM   Appelle     : String_Length
REM   Appele par  : Prepare_Run_Directories
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Select_Scratch_Dir
    CALL :String_Length File_System_Run_Dir Scratch_Path_Len
    IF %Scratch_Path_Len% LEQ %Max_Scratch_Path_Len% EXIT /B 0
    SET "Short_Scratch_Dir=%File_System_Run_Dir%\eBib_%RANDOM%_%RANDOM%"
    SET "File_System_Run_Dir=%Short_Scratch_Dir%"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Prepare_Run_Directories
REM   Role        : Calcule et cree les dossiers horodates de l'execution.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : _Temp_, _Test_, _GENERATE_, Library_Dir,
REM                 Run_Timestamp, Library_Prefix, Temp_Dir,
REM                 Temp_Prefix, File_System_Prefix,
REM                 Repo_Prefix, Doc_Prefix,
REM                 Temp_Prefix, Generate_Prefix,
REM                 Result_Prefix, Quarantine_Dir,
REM                 Quarantine_Prefix,
REM                 Dashboard_Prefix, Profile
REM   Ecrit       : Library_Run_Dir, Work_Run_Dir, File_System_Run_Dir,
REM                 Repo_Run_Dir, Doc_Run_Dir, Generate_Run_Dir,
REM                 Result_Run_Dir, Quarantine_Run_Dir, Dashboard_Run_Dir
REM   Appelle     : Select_Scratch_Dir
REM   Appele par  : Check_Source
REM   Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
REM                 /TEST (rien n'est modifie hors mode Real)
REM   Commandes   : MD
REM   Retour      : EXIT /B 1608, 3, 0
REM --------------------------------------------------------------------------
:Prepare_Run_Directories
    IF "%_Temp_%"=="" EXIT /B 1608
    IF "%_Test_%"=="" EXIT /B 1608

    SET "Library_Run_Dir=%Library_Dir%\%Library_Prefix%%Run_Timestamp%"
    SET "Quarantine_Run_Dir=%Quarantine_Dir%\%Quarantine_Prefix%%Run_Timestamp%"

    SET "Work_Run_Dir=%Temp_Dir%\%Temp_Prefix%%Run_Timestamp%"
    SET "File_System_Run_Dir=%Work_Run_Dir%\%File_System_Prefix%%Run_Timestamp%"
    SET "Repo_Run_Dir=%Work_Run_Dir%\%Repo_Prefix%%Run_Timestamp%"
    SET "Doc_Run_Dir=%Work_Run_Dir%\%Doc_Prefix%%Run_Timestamp%"
    SET "Result_Run_Dir=%Work_Run_Dir%\%Result_Prefix%%Run_Timestamp%"
    SET "Dashboard_Run_Dir=%Work_Run_Dir%\%Dashboard_Prefix%%Run_Timestamp%"

    SET "Test_Run_Dir=%Work_Run_Dir%\%Test_Prefix%%Run_Timestamp%"
    SET "Generate_Run_Dir=%Test_Run_Dir%\%Generate_Testing_Prefix%%Run_Timestamp%"
    SET "Unit_Testing_Run_Dir=%Test_Run_Dir%\%Unit_Testing_Prefix%%Run_Timestamp%"
    SET "Integration_Testing_Run_Dir=%Test_Run_Dir%\%Integration_Testing_Prefix%%Run_Timestamp%"
    SET "Regression_Testing_Run_Dir=%Test_Run_Dir%\%Regression_Testing_Prefix%%Run_Timestamp%"
    SET "Usability_Testing_Run_Dir=%Test_Run_Dir%\%Usability_Testing_Prefix%%Run_Timestamp%"
    SET "Integrity_Testing_Run_Dir=%Test_Run_Dir%\%Integrity_Testing_Prefix%%Run_Timestamp%"
    SET "Test_Suite_Testing_Run_Dir=%Test_Run_Dir%\%Test_Suite_Testing_Prefix%%Run_Timestamp%"

    REM Le dossier de travail est requis dans tous les modes (listes temporaires)
    CALL :Select_Scratch_Dir

    REM Bibliotheque et quarantaine: uniquement en mode Real
    IF "%Profile%"=="Real" (
        MD "%Library_Run_Dir%" >NUL 2>&1
        IF NOT EXIST "%Library_Run_Dir%\" EXIT /B 3
        MD "%Quarantine_Run_Dir%" >NUL 2>&1
        IF NOT EXIST "%Quarantine_Run_Dir%\" EXIT /B 3
    )

    MD "%Work_Run_Dir%" >NUL 2>&1
    IF NOT EXIST "%Work_Run_Dir%\" EXIT /B 3
    MD "%File_System_Run_Dir%" >NUL 2>&1
    IF NOT EXIST "%File_System_Run_Dir%\" EXIT /B 3
    >"%File_System_Run_Dir%\Probe.bin" ECHO AAAAAAAAAAAAAAAA
    IF NOT EXIST "%File_System_Run_Dir%\Probe.bin" EXIT /B 3
    MD "%Repo_Run_Dir%" >NUL 2>&1
    IF NOT EXIST "%Repo_Run_Dir%\" EXIT /B 3
    MD "%Doc_Run_Dir%" >NUL 2>&1
    IF NOT EXIST "%Doc_Run_Dir%\" EXIT /B 3
    MD "%Result_Run_Dir%" >NUL 2>&1
    IF NOT EXIST "%Result_Run_Dir%\" EXIT /B 3
    MD "%Dashboard_Run_Dir%" >NUL 2>&1
    IF NOT EXIST "%Dashboard_Run_Dir%\" EXIT /B 3

    MD "%Test_Run_Dir%" >NUL 2>&1
    IF NOT EXIST "%Test_Run_Dir%\" EXIT /B 3
    MD "%Generate_Run_Dir%" >NUL 2>&1
    IF NOT EXIST "%Generate_Run_Dir%\" EXIT /B 3
    MD "%Unit_Testing_Run_Dir%" >NUL 2>&1
    IF NOT EXIST "%Unit_Testing_Run_Dir%\" EXIT /B 3
    MD "%Integration_Testing_Run_Dir%" >NUL 2>&1
    IF NOT EXIST "%Integration_Testing_Run_Dir%\" EXIT /B 3
    MD "%Regression_Testing_Run_Dir%" >NUL 2>&1
    IF NOT EXIST "%Regression_Testing_Run_Dir%\" EXIT /B 3
    MD "%Usability_Testing_Run_Dir%" >NUL 2>&1
    IF NOT EXIST "%Usability_Testing_Run_Dir%\" EXIT /B 3
    MD "%Test_Suite_Testing_Run_Dir%" >NUL 2>&1
    IF NOT EXIST "%Test_Suite_Testing_Run_Dir%\" EXIT /B 3
    MD "%Integrity_Testing_Run_Dir%" >NUL 2>&1
    IF NOT EXIST "%Integrity_Testing_Run_Dir%\" EXIT /B 3

    EXIT /B 0

REM ########################################################################
REM #  PURGE POLICIES AND DATE
REM ########################################################################
REM --------------------------------------------------------------------------
REM :Run_Purge_Policies
REM   Role        : Applique les purges par retention ou forcees.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : aucun
REM   Ecrit       : aucun
REM   Appelle     : Get_Current_Date, Compute_Purge_Window, Purge_Dirs,
REM                 Purge_Logs
REM   Appele par  : Check_Source
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Run_Purge_Policies
    CALL :Get_Current_Date Today_Date
    CALL :Compute_Purge_Window
    CALL :Purge_Dirs Library_Dir Library_Prefix Library_Retention_Days Purge_Library_Force
    CALL :Purge_Dirs Temp_Dir Temp_Prefix Temp_Retention_Days Purge_Temp_Force
    CALL :Purge_Dirs Quarantine_Dir Quarantine_Prefix Quarantine_Retention_Days Purge_Quarantine_Force
    CALL :Purge_Logs
    EXIT /B 0

REM Without /PURGEEND the window runs 30 days, capped at day 31 of the month
REM --------------------------------------------------------------------------
REM :Compute_Purge_Window
REM   Role        : Calcule la fenetre de purge.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Today_Date, Purge_End_Mmdd, Purge_Mmdd
REM   Ecrit       : Window_Reached, Current_Mmdd, Window_End, End_Day
REM   Appelle     : Test_Purge_Window
REM   Appele par  : Run_Purge_Policies
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0; transfert par GOTO Test_Purge_Window
REM --------------------------------------------------------------------------
:Compute_Purge_Window
    SET "Window_Reached="
    SET "Current_Mmdd=%Today_Date:~4,4%"
    SET "Window_End=%Purge_End_Mmdd%"
    IF DEFINED Window_End GOTO :Test_Purge_Window
    SET /A "End_Day=100%Purge_Mmdd:~2,2% %% 100 + 30"
    IF %End_Day% GTR 31 SET "End_Day=31"
    SET "End_Day=0%End_Day%"
    SET "Window_End=%Purge_Mmdd:~0,2%%End_Day:~-2%"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Test_Purge_Window
REM   Role        : Indique si la date du jour est dans la fenetre.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Current_Mmdd, Purge_Mmdd, Window_End
REM   Ecrit       : Window_Reached
REM   Appelle     : aucun
REM   Appele par  : Compute_Purge_Window
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Test_Purge_Window
    IF "%Current_Mmdd%" GEQ "%Purge_Mmdd%" IF "%Current_Mmdd%" LEQ "%Window_End%" SET "Window_Reached=1"
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Purge_Dirs
REM   Role        : Purge les dossiers d'execution anciens.
REM   Parametres  : 1 = variable du dossier racine; 2 = variable du prefixe;
REM                 3 = variable de la retention (jours); 4 = variable du
REM                 drapeau de purge forcee
REM   Lit         : Window_Reached
REM   Ecrit       : Purge_Root, Purge_Prefix, Purge_Days, Item_Reason,
REM                 Item_Path
REM   Appelle     : Purge_One_Item, Purge_Dirs_Forced
REM   Appele par  : Run_Purge_Policies
REM   Commandes   : FORFILES
REM   Retour      : EXIT /B 0; transfert par GOTO Purge_Dirs_Forced
REM --------------------------------------------------------------------------
:Purge_Dirs
    CALL SET "Purge_Root=%%%~1%%"
    CALL SET "Purge_Prefix=%%%~2%%"
    CALL SET "Purge_Days=%%%~3%%"
    IF DEFINED %~4 GOTO :Purge_Dirs_Forced
    REM Library folders hold the books: no automatic purge
    IF "%~1"=="Library_Dir" EXIT /B 0
    IF NOT DEFINED Window_Reached EXIT /B 0
    SET "Item_Reason=RETENTION"
    FOR /F "delims=" %%D IN ('FORFILES /P "%Purge_Root%" /M "%Purge_Prefix%*" /D -%Purge_Days% /C "CMD /C IF @isdir==TRUE ECHO @file" 2^>NUL') DO (
        SET "Item_Path=%Purge_Root%\%%~nxD"
        CALL :Purge_One_Item
    )
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Purge_Dirs_Forced
REM   Role        : Purge tous les dossiers d'execution.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Purge_Root, Purge_Prefix
REM   Ecrit       : Item_Reason, Item_Path
REM   Appelle     : Purge_One_Item
REM   Appele par  : Purge_Dirs
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Purge_Dirs_Forced
    SET "Item_Reason=FORCED PURGE"
    FOR /D %%D IN ("%Purge_Root%\%Purge_Prefix%*") DO (
        SET "Item_Path=%%~fD"
        CALL :Purge_One_Item
    )
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Purge_Logs
REM   Role        : Purge les journaux anciens.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Purge_Log_Force, Window_Reached, Log_Dir, Log_Prefix,
REM                 Log_Retention_Days
REM   Ecrit       : Item_Reason, Item_Path
REM   Appelle     : Purge_One_Item, Purge_Logs_Forced
REM   Appele par  : Run_Purge_Policies
REM   Commandes   : FORFILES
REM   Retour      : EXIT /B 0; transfert par GOTO Purge_Logs_Forced
REM --------------------------------------------------------------------------
:Purge_Logs
    IF DEFINED Purge_Log_Force GOTO :Purge_Logs_Forced
    IF NOT DEFINED Window_Reached EXIT /B 0
    SET "Item_Reason=RETENTION"
    FOR /F "delims=" %%F IN ('FORFILES /P "%Log_Dir%" /M "%Log_Prefix%*.log" /D -%Log_Retention_Days% /C "CMD /C ECHO @file" 2^>NUL') DO (
        SET "Item_Path=%Log_Dir%\%%~nxF"
        CALL :Purge_One_Item
    )
    EXIT /B 0

REM --------------------------------------------------------------------------
REM :Purge_Logs_Forced
REM   Role        : Purge tous les journaux.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Log_Dir, Log_Prefix
REM   Ecrit       : Item_Reason, Item_Path
REM   Appelle     : Purge_One_Item
REM   Appele par  : Purge_Logs
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Purge_Logs_Forced
    SET "Item_Reason=FORCED PURGE"
    FOR %%F IN ("%Log_Dir%\%Log_Prefix%*.log") DO (
        SET "Item_Path=%%~fF"
        CALL :Purge_One_Item
    )
    EXIT /B 0

REM Never purge anything that belongs to the current run
REM --------------------------------------------------------------------------
REM :Purge_One_Item
REM   Role        : Supprime un element hors execution courante.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Item_Path, Library_Run_Dir, Work_Run_Dir, Log_File,
REM                 Quarantine_Run_Dir
REM   Ecrit       : aucun
REM   Appelle     : Op_Delete
REM   Appele par  : Purge_Dirs, Purge_Dirs_Forced, Purge_Logs,
REM                 Purge_Logs_Forced
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0; transfert par GOTO Op_Delete
REM --------------------------------------------------------------------------
:Purge_One_Item
    IF /I "%Item_Path%"=="%Library_Run_Dir%" EXIT /B 0
    IF /I "%Item_Path%"=="%Work_Run_Dir%" EXIT /B 0
    IF /I "%Item_Path%"=="%Log_File%" EXIT /B 0
    IF /I "%Item_Path%"=="%Quarantine_Run_Dir%" EXIT /B 0
    GOTO :Op_Delete

REM --------------------------------------------------------------------------
REM :Make_Timestamp
REM   Role        : Produit YYYY-MM-DD_HH-MM-SS dans la variable nommee
REM                 parametre 1 (date via Get_Current_Date, heure via %TIME%).
REM   Parametres  : 1 = nom de la variable recevant YYYY-MM-DD_HH-MM-SS
REM   Lit         : Stamp_Date
REM   Ecrit       : Stamp_Date, Stamp_Time, variable nommee par le parametre 1
REM   Appelle     : Get_Current_Date
REM   Appele par  : Check_Source, Check_Version_Change, Log
REM   Commandes   : internes uniquement
REM   Retour      : EXIT /B 0
REM --------------------------------------------------------------------------
:Make_Timestamp
    CALL :Get_Current_Date Stamp_Date
    SET "Stamp_Time=%TIME: =0%"
    SET "%~1=%Stamp_Date:~0,4%-%Stamp_Date:~4,2%-%Stamp_Date:~6,2%_%Stamp_Time:~0,2%-%Stamp_Time:~3,2%-%Stamp_Time:~6,2%"
    EXIT /B 0

REM Returns yyyyMMdd whatever the regional date format
REM --------------------------------------------------------------------------
REM :Get_Current_Date
REM   Role        : Retourne dans parametre 1 la date AAAAMMJJ.
REM   Parametres  : 1 = nom de la variable recevant AAAAMMJJ
REM   Lit         : aucun
REM   Ecrit       : Date_Text, Part_1, Part_2, Part_3, Year_Value,
REM                 Month_Value, Day_Value, Date_Format_Text
REM   Appelle     : Date_Format
REM   Appele par  : Run_Purge_Policies, Make_Timestamp
REM   Commandes   : REG
REM   Retour      : transfert par GOTO Date_Format; enchaine sur Date_Format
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

REM --------------------------------------------------------------------------
REM :Date_Format
REM   Role        : Met en forme la date.
REM   Parametres  : 1 = nom de la variable recevant AAAAMMJJ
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

REM ============================================================================
REM --------------------------------------------------------------------------
REM :Add_Word_Trusted_Location
REM   Role        : Prepare Word pour la documentation sans fenetre :
REM                 desactive l'avertissement des champs
REM                 INCLUDETEXT/INCLUDEPICTURE et declare le dossier parametre
REM                 1 comme emplacement de confiance (sous-dossiers inclus)
REM                 sans ecraser les emplacements existants.
REM   Parametres  : 1 = dossier a approuver (Doc_Run_Dir)
REM   Lit         : aucun
REM   Ecrit       : Trusted_Path, Office_Version, Word_Security_Key,
REM                 Word_Trust_Key, Already_Trusted, Location_Index
REM   Appelle     : Find_Free_Word_Location
REM   Appele par  : Step_17_Generate_Documentation_With_Enterprise_Architect
REM   Commandes   : FINDSTR, REG
REM   Retour      : EXIT /B 1, 0; transfert par GOTO Find_Free_Word_Location
REM --------------------------------------------------------------------------
:Add_Word_Trusted_Location
    SETLOCAL
    SET "Trusted_Path=%~f1"
    SET "Office_Version=16.0"
    SET "Word_Security_Key=HKCU\Software\Microsoft\Office\%Office_Version%\Word\Security"
    SET "Word_Trust_Key=%Word_Security_Key%\Trusted Locations"

    REM 1) Supprimer la popup Oui/Non sur les champs INCLUDETEXT / INCLUDEPICTURE
    REG ADD "%Word_Security_Key%" /V DisableWarningOnIncludeFieldsUpdate /T REG_DWORD /D 1 /F >NUL 2>&1

    REM Dossier inexistant : on a au moins desactive l'avertissement
    IF NOT EXIST "%Trusted_Path%\" (
        ENDLOCAL
        EXIT /B 1
    )

    REM 2) Emplacement de confiance deja present ?
    SET "Already_Trusted="
    FOR /F "tokens=2,*" %%A IN ('REG QUERY "%Word_Trust_Key%" /S /V Path 2^>NUL ^| FINDSTR /I /C:"%Trusted_Path%"') DO SET "Already_Trusted=1"
    IF DEFINED Already_Trusted (
        ENDLOCAL
        EXIT /B 0
    )

    REM 3) Trouver un emplacement libre LocationN et l'enregistrer
    SET "Location_Index=0"
    GOTO :Find_Free_Word_Location

REM --------------------------------------------------------------------------
REM :Find_Free_Word_Location
REM   Role        : Cherche le premier emplacement LocationN libre dans le
REM                 registre Word, y enregistre Trusted_Path (sous-dossiers
REM                 autorises) et ferme le SETLOCAL de
REM                 Add_Word_Trusted_Location.
REM   Parametres  : aucun (contexte par variables globales)
REM   Lit         : Word_Trust_Key, Trusted_Path
REM   Ecrit       : Location_Index
REM   Appelle     : Find_Free_Word_Location
REM   Appele par  : Add_Word_Trusted_Location, Find_Free_Word_Location
REM   Commandes   : REG
REM   Retour      : EXIT /B 0; transfert par GOTO Find_Free_Word_Location
REM --------------------------------------------------------------------------
:Find_Free_Word_Location
    REG QUERY "%Word_Trust_Key%\Location%Location_Index%" >NUL 2>&1
    IF NOT ERRORLEVEL 1 (
        SET /A "Location_Index+=1"
        GOTO :Find_Free_Word_Location
    )

    REG ADD "%Word_Trust_Key%\Location%Location_Index%" /V Path /T REG_SZ /D "%Trusted_Path%\" /F >NUL 2>&1
    REG ADD "%Word_Trust_Key%\Location%Location_Index%" /V AllowSubFolders /T REG_DWORD /D 1 /F >NUL 2>&1
    REG ADD "%Word_Trust_Key%\Location%Location_Index%" /V Description /T REG_SZ /D "eBibliotheque Generated Documents" /F >NUL 2>&1

    ENDLOCAL
    EXIT /B 0
