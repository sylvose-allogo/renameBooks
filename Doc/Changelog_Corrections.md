# Changelog_Corrections.md — eBibliotheque / RenameBooks

> Bannière (2026-12-19_23-00-00) : version `1.0` harmonisée sur l'ensemble des fichiers `.bat`, `.vbs`, `.ini`, `.md` et `.txt`. Bannière détaillée (fonctionnalités et options) ci-dessous. Préfixes obligatoires : `[INFO]`, `[WARN]`, `[ERROR]`, `[DEBUG]`. Fins de ligne `CRLF`.

**Projet** : eBibliotheque / BookMetadataRenamer (Servicegiciel Inc)  
**Auteur** : Sylvose Allogo — sylvose.allogo@yahoo.com  
**Version** : 1.0  
**Date** : 2026-12-19_23-00-00  

## Bannière du programme

> Source de vérité : l'en-tête de `eBibliotheque.bat` v1.0 (fonctionnalités, options en ligne de commande, variables d'environnement, codes de sortie, journaux).

```text
============================================================================
BANNIERE   : Changelog_Corrections.md
PROJET     : eBibliotheque - Servicegiciel Inc
AUTEUR     : Sylvose Allogo - sylvose.allogo@yahoo.com
DATE       : 2026-12-19_23-00-00
VERSION    : 1.0
----------------------------------------------------------------------------
DESCRIPTION
  Assainit, normalise, deduplique et controle un dossier de livres
  numeriques (Source_Dir), puis classe les fichiers retenus dans la
  bibliotheque (Library_Dir) en reproduisant l'arborescence. Tout ce qui est
  rejete est deplace en quarantaine (jamais supprime, sauf fichiers vides et
  doublons de renommage). CMD / Batch pur, sans PowerShell.
----------------------------------------------------------------------------
FONCTIONNALITES (pipeline sequentiel de 20 etapes)
  01 Quarantaine des dossiers inaccessibles ou verrouilles (PUSHD echoue)
  02 Suppression des fichiers de 0 octet puis des dossiers vides
  03 Quarantaine des extensions interdites (Ext_Banned_To_Delete) :
     .vtt .srt .rst .lnk .azw3 .url .epub .mobi .lst .num .pat .tmp
  04 Quarantaine des dossiers listes dans Util\FoldersUnWanted.txt
  05 Quarantaine des fichiers listes dans Util\FilesUnWanted.txt et
     Util\BannedDocuments.txt (jokers * ?, prefixe LOG: = audit seul)
  06 Renommage des fichiers : caracteres de Util\SpecialCharacters.txt
     remplaces par un espace, espaces regroupes, extension repetee dans le
     nom retiree, extensions autorisees : .txt .mp4 .pdf .zip (les autres
     vont en quarantaine), verrous Office ~$ en quarantaine, collision :
     meme contenu = quarantaine, contenu different = suffixe _N
  07 Renommage des dossiers (memes regles, comparaison d'arborescences)
  08 Second passage de suppression des dossiers vides
  09 Quarantaine des dossiers en double (meme arborescence, memes octets)
  10 Quarantaine des fichiers en double (taille puis FC /B)
  11 Controle d'integrite TXT, MP4, PDF, ZIP (voir /INTEGRITY) :
     N1 = Check_File_Integrity_eBibliotheque.vbs en un seul processus
     CSCRIPT, repli natif CMD si le VBS est absent ou en echec ;
     N2 (mode FULL) = lecture binaire COPY /B + QPDF, FFPROBE, 7-Zip en
     parallele. Fichier illisible ou chemin >= 260 car. : conserve [WARN].
  12 Liste des fichiers dont le chemin depasse /MAXPATHLEN
  13 Liste (et quarantaine selon /LONGPATHACTION) des dossiers a chemin long
  14 Inventaire des fichiers dont le nom contient un underscore (_)
  15 Inventaire des dossiers dont le nom contient un underscore (_)
  16 Generation et execution des suites Unit, Integration, Regression,
     Usability et TestSuiteDetailled<Projet>.bat (version-gated, /REAL)
  17 Referentiel Enterprise Architect (.eap), documentation (.docx, PNG,
     CSV) et catalogue UML via Create_Repo_*.vbs, Create_Doc_*.vbs et
     Generate_Catalog_*.bat (version-gated, /REAL, Run_Step_17=0 = off)
  18 Deplacement des fichiers retenus vers la bibliotheque et publication
     du depot EA, de la documentation, des tests et des resultats
     (version-gated, /REAL)
  19 Tableaux de bord HTML : index, indicateurs KPI, une page par etape
     (version-gated, /REAL)
  20 Suppression finale des dossiers vides apres deplacement
  Les etapes 16 a 19 ne s'executent que si Script_Version differe de la
  version memorisee dans Log\<Projet>_Last_Version.txt (memorisee seulement
  en /REAL quand les etapes 16 a 19 ont reussi). Une etape en echec
  n'arrete pas le pipeline.
----------------------------------------------------------------------------
USAGE : eBibliotheque.bat [MODE] [OPTIONS]
  Syntaxe : /option:valeur (guillemets si espaces) ; --purge-* sans valeur.
  MODES (un seul a la fois, sinon code 1) :
    /REAL        (defaut) applique toutes les operations
    /SIMULATION  journalise "[NOT APPLIED ...]" sans rien modifier
                 (controle d'integrite HEADER par defaut)
    /AUDIT       comme /SIMULATION, pour revue des regles
    /TEST        delegue a Test\<Projet>\TestSuiteDetailled<Projet>.bat
  AFFICHAGE :
    /QUIET       aucune sortie console (le journal reste ecrit)
    /REVIEW      /REAL : ouvre dashboard-timestamp.html et liste 10 fichiers
    /CP:page     page de codes (defaut 65001 ; le VBS N1 exige 65001)
    Option /?    affiche l'aide et quitte (code 0)
  DOSSIERS (defaut = sous /ROOT) :
    /ROOT        racine du projet (defaut : dossier du script)
    /SOURCEDIR   dossier a traiter, jamais une racine de lecteur (Download)
    /LIBRARYDIR  bibliotheque finale (Bibliotheque)
    /UTILDIR     listes de regles (Util)
    /EADIR       dossier Enterprise Architect (EA)
    /PROJECTEADIR  dossier EA du projet (EA\<Projet>)
    /OUTPUTSDIR  sorties EA (<PROJECTEADIR>\outputs)
    /TEMPDIR  /LOGDIR  /DASHBOARDDIR  /QUARANTINEDIR  /TESTDIR
    /GENERATEDIR  /RESULTDIR  (Temp, Log, Dashboard, Quarantine, Test,
                 Generate, Result)
  PREFIXES des dossiers et journaux d'une execution (defaut <Projet>_Xxx_) :
    /LIBRARYPREFIX  /LOGPREFIX  /TEMPPREFIX  /DASHBOARDPREFIX
    /QUARANTINEPREFIX  /GENERATEPREFIX  /RESULTPREFIX
    (non vide, sans \ / :)
  RETENTION (jours, entier >= 0, defaut 90) :
    /LOGRETENTION  /TEMPRETENTION  /QUARANTINERETENTION  /LIBRARYRETENTION
    /PURGEMMDD:MMJJ  debut de la fenetre de purge annuelle (defaut 0101)
    /PURGEEND:MMJJ   fin de la fenetre (defaut : debut + 30 j, max 31)
    La bibliotheque n'est jamais purgee automatiquement.
  PURGE FORCEE (efface les executions precedentes, quel que soit l'age) :
    --purge-log  --purge-temp  --purge-quarantine
    --purge-library   ATTENTION : efface les livres deja classes
  CHEMINS LONGS (etapes 12 et 13) :
    /MAXPATHLEN:n   seuil, 100 a 32000 (defaut 255)
    /LONGPATHACTION:QUARANTINE ou REPORT (defaut QUARANTINE, /REAL)
  INTEGRITE (etape 11) :
    /INTEGRITY:STRUCT  en-tete + structure debut/fin (defaut hors simulation)
    /INTEGRITY:HEADER  signature d'en-tete seule (defaut en /SIMULATION)
    /INTEGRITY:FULL    STRUCT + lecture binaire + outils externes
    /INTEGRITY:OFF     etape ignoree
----------------------------------------------------------------------------
VARIABLES D'ENVIRONNEMENT (valeur lue si definie avant le lancement)
  Chaque dossier et prefixe ci-dessus ; Default_Prefix (defaut : Projet)
  Integrite : Integrity_Exts (txt mp4 pdf zip)
    Integrity_Use_Qpdf, Integrity_Use_Ffprobe, Integrity_Use_7z (0=off 1=on)
    Integrity_Max_Load_Mb (700, 1..2047) taille maxi chargee par le VBS
    Integrity_Max_Tool_Mb (500, max 2047) taille maxi pour les outils
    Integrity_Max_Read_Mb (50, max 2047) taille maxi lecture COPY /B
    Integrity_Slow_Seconds (60) seuil d'alerte [PERF]
    Integrity_Max_Workers (1..4, defaut NUMBER_OF_PROCESSORS)
    Integrity_Max_Wait_Ticks (600, 1 tick = 1 s) attente des workers
    Integrity_Dry_Run (0=reel, 1=simule la quarantaine de l'etape 11)
  Documentation EA : Pkg_Functional (Exigences_Et_Metier),
    Pkg_Technical (Architecture) - nom ou GUID de paquet
  Tests : Run_Tests_In_Step_16 (1=execute les suites, 0=generation seule),
    Run_Step_17 (0=desactive l'etape 17), eBibliotheque_Testing (interne)
----------------------------------------------------------------------------
FICHIERS DE REGLES (dossier Util) ET SCRIPTS ASSOCIES
  FilesUnWanted.txt  FoldersUnWanted.txt  BannedDocuments.txt
  SpecialCharacters.txt  ExcludedFolders.txt (dossiers ignores par tous
  les traitements)  # = commentaire  LOG: = audit sans quarantaine
  EA\<Projet> : Check_File_Integrity_<Projet>.vbs,
  Create_Repo_<Projet>.vbs, Create_Doc_<Projet>.vbs,
  Generate_Catalog_<Projet>.bat, <Projet>Metadata.ini
----------------------------------------------------------------------------
CODES DE SORTIE
  0 succes   1 parametre ou dossier invalide   2 journal impossible
  3 dossier d'execution impossible   4 erreurs journalisees
----------------------------------------------------------------------------
JOURNAUX (dossier Log, un fichier par execution)
  Format : YYYY-MM-DD_HH-MM-SS [Profil] [Step NN : Titre] [SEVERITE] msg
  Severites : [INFO] [WARN] [ERROR] [DEBUG]
  WARN et ERROR ajoutent CAT (CONFIG, PERF, EXCEPTION, DATA, GENERAL),
  GRAVITY (CRITICAL, MAJOR, MINOR), ROOT_CAUSE et IMPACT.
----------------------------------------------------------------------------
CONVENTION
  COMMANDES EN MAJUSCULES - IDENTIFIANTS EN Pascal_Snake_Case
  AUCUN CHEMIN CODE EN DUR - AUCUN POWERSHELL - EXPANSION RETARDEE OFF
  (activee localement dans les routines qui en ont besoin)
  DATES : YYYY-MM-DD_HH-MM-SS - FINS DE LIGNE : CRLF
  Chaque routine est precedee d'un en-tete (Role, Parametres, Lit, Ecrit,
  Appelle, Appele par, Commandes, Retour) ; aucune routine inutilisee.
----------------------------------------------------------------------------
HISTORIQUE
  1.0 2026-12-18 : version initiale (pipeline de 20 etapes, suites de tests,
      documentation EA, tableaux de bord HTML).
============================================================================
===============================================================================
PROGRAMMES ASSOCIES ET LEURS OPTIONS (appeles par eBibliotheque.bat)
  EA\eBibliotheque\Check_File_Integrity_eBibliotheque.vbs   (etape 11, phase N1)
    CSCRIPT //NoLogo <vbs> /List:<Files.lst> /Out:<Integrity.out>
                           /Level:STRUCT|HEADER /MaxPathLen:259
                           /MaxLoadMb:<1..2047> /Charset:utf-8
    Entree  : liste de chemins UTF-8 (un par ligne). Sortie /Out : une ligne
              par fichier non sain  STATUT|TYPE|TAILLE|CHEMIN  avec STATUT =
              TRUNCATED, EMPTY, UNREADABLE, UNVERIFIABLE ou autre (corrompu).
    Console : ligne SUMMARY|level=..|checked=..|skipped=..|head_only=..|bad=..
              |not_verified=..  ; code retour 0 = termine, autre = repli CMD.
  EA\eBibliotheque\Create_Repo_eBibliotheque.vbs   (etape 17)
    CSCRIPT //NoLogo <vbs> /Model:<eBibliotheque.eap>
  EA\eBibliotheque\Create_Doc_eBibliotheque.vbs    (etape 17)
    CSCRIPT //NoLogo <vbs> /Model:<.eap> /Doc_Run_Dir:<dossier>
                           /Tpl_Functional:<modele> /Tpl_Technical:<modele>
                           /Pkg_Functional:<paquet> /Pkg_Technical:<paquet>
  EA\eBibliotheque\Generate_Catalog_eBibliotheque.bat   (etape 17, final)
    Generate_Catalog_eBibliotheque.bat /ROOT:<racine> /OUT:<catalogue.md>
                                       /MODEL:<.eap>
  Test\eBibliotheque\TestSuiteDetailledeBibliotheque.bat et les suites
    UnitTesting / IntegrationTesting / RegressionTesting / UsabilityTesting /
    IntegrityTesting / CheckVersionChange (etape 16) : appelees avec
    /ROOT:<Root_Dir> ; les autres options se lisent avec /? de chaque suite.
```

## Demandes (2026-12-18)
1. Suppression de `Summary_Generate_Repo_And_Doc_*.log` et de tous les paramètres liés (`Summary_Log`)
2. Format unifié du journal principal `eBibliotheque_Log` :
   `YYYY-MM-DD_HH-MM-SS [Profile] [Step NN : Titre] [SEVERITY] message`
3. Correction des tests FAIL (chemins horodatés + assertions d'aide + étape 11)
4. Harmonisation version `1.0`, bannières détaillées, dispatchers, indentation 4 espaces, nommage `Pascal_Snake_Case` et documentation complète de toutes les sous-routines (Batch & VBScript)

## Fichiers harmonisés (Version 1.0)
| Fichier | Emplacement cible |
|---------|-------------------|
| `eBibliotheque.bat` | racine |
| `BookMetadataRenamer.bat` | racine |
| `Run_All_Tests.bat` | racine |
| `Conventions.md` | racine |
| `Analyse_Etape_11.md` | racine |
| `ReadMe.md` | racine |
| `Changelog_Corrections.md` | racine |
| `Check_File_Integrity_eBibliotheque.vbs` | `EA/eBibliotheque/` |
| `Create_Doc_eBibliotheque.vbs` | `EA/eBibliotheque/` |
| `Create_Repo_eBibliotheque.vbs` | `EA/eBibliotheque/` |
| `Generate_Catalog_eBibliotheque.bat` / `.vbs` | `EA/eBibliotheque/` |
| `eBibliothequeMetadata.ini` | `EA/eBibliotheque/` |
| `BookMetadataRenamer.ini` | `EA/BookMetadataRenamer/` |
| `BookMetadataRenamerArchitecture.vbs` | `EA/BookMetadataRenamer/` |
| `Generate_BookMetadataRenamer_Documentation.bat` / `.vbs` | `EA/BookMetadataRenamer/` |
| `Generate_BookMetadataRenamer_Repository.vbs` | `EA/BookMetadataRenamer/` |
| `UnitTestingeBibliotheque.bat` | `Test/eBibliotheque/` |
| `IntegrationTestingeBibliotheque.bat` | `Test/eBibliotheque/` |
| `RegressionTestingeBibliotheque.bat` | `Test/eBibliotheque/` |
| `UsabilityTestingeBibliotheque.bat` | `Test/eBibliotheque/` |
| `CheckVersionChangeeBibliotheque.bat` | `Test/eBibliotheque/` |
| `IntegrityTestingeBibliotheque.bat` | `Test/eBibliotheque/` |
| `TestSuiteDetailledeBibliotheque.bat` | `Test/eBibliotheque/` |

## Détails techniques (2026-12-18)
- `eBibliotheque.bat` : correction du bug de syntaxe `IF NOT DEFINED Integrity_Max_Workers (...)` (`4 était inattendu.`), suppression de `EXIT /B` parasite dans `:Wait_For_Tool_Workers` (absent du fichier fourni le 2026-12-19 : réappliqué, voir ci-dessous), correction sélection `cscript.exe` 64 bits (`Sysnative`/`System32`), comparaison numérique paddée dans `:Check_*_Header_Only`, suppression des labels dupliqués `:Set_Integrity_Defaults` et `:Op_Failed`, indentation 4 espaces et documentation complète de toutes les sous-routines de l'étape 11.
- `Check_File_Integrity_eBibliotheque.vbs` : refactoring complet `Pascal_Snake_Case`, support `/Charset:utf-8`, `/MaxLoadMb`, émission `SUMMARY|...` sur stdout, indentation et doc blocks normalisés.
- `BookMetadataRenamer.bat` : version `1.0`, correction des chemins par défaut (`EA_Dir`, `Result_Dir`, `Outputs_Dir`, séparateurs `\`, `Default_Prefix`, `Default_Retention_Days`), documentation complète des 140 labels.
- `Generate_BookMetadataRenamer_Documentation.bat` : correction du bug `REM /?` et `CALL :Main /?` qui déclenchait l'aide Windows `CALL`, documentation complète des 64 labels.
- `IntegrityTestingeBibliotheque.bat` : initialisation de `Project_Name`, correction de `Root_Dir` (`..\..`), fixtures binaires `ok.mp4` (`moov`+`mdat`), `no_moov.mp4` et `no_eocd.zip` générées via `CERTUTIL -decodehex`, isolation `/ROOT` des tests de simulation, ajout à `TestSuiteDetailledeBibliotheque.bat`.
- `Conventions.md` : version `1.0`, correction du tableau des identifiants, conversion CRLF.
- `Summary_Log` retiré du BAT et des VBS (plus d'écriture dans `Summary_Generate_Repo_And_Doc_*.log`).
- `:Log` appelle `:Make_Timestamp` pour préfixer chaque ligne.

---

## Mise à jour 2026-12-19_23-00-00 — alignement des documents sur `eBibliotheque.bat`

### Demandes
1. Mettre à jour `Analyse_Etape_11.md`, `ReadMe.md`, `Changelog_Corrections.md` et `Conventions.md` par rapport à `eBibliotheque.bat`.
2. Bannière très détaillée de toutes les fonctionnalités et options en ligne de commande dans chaque document.
3. Correction de l'étape 6 : le `~` initial de `~titititititititititi.txt` n'était pas supprimé.

### Corrections du programme
| Routine | Problème | Correction |
|---------|----------|------------|
| `:Split_Chars` | `EXIT /B` isolé après `IF NOT DEFINED Split_Delims EXIT /B 0` : `:Split_Loop` n'était jamais exécuté, donc `~` et `!` n'étaient jamais retirés (journal `eBibliotheque_Log_2026-12-19_14-12-02` : `~titititititititititi.txt.txt -> ~titititititititititi.txt`) | Ligne supprimée : l'exécution enchaîne sur `:Split_Loop`. Vaut aussi pour l'étape 7 (dossiers) |
| `:Wait_For_Tool_Workers` | `EXIT /B` isolé avant `:Wait_Loop` : l'attente des workers de l'étape 11 (mode FULL) n'avait pas lieu | Ligne supprimée |

Ces deux changements ne sont pas testés sous Windows. Résultat attendu à l'étape 6 : `~titititititititititi.txt` devient `titititititititititi.txt`.

### Documents mis à jour
| Fichier | Changements |
|---------|-------------|
| `ReadMe.md` | Bannière FR/EN ; section 4.2 complète ; étapes 03, 05, 06, 11, 16, 17 ; sections 7.2, 7.5, 7.6 ; section 10 (CAT, GRAVITY, CSV) ; section 11 (suites Integrity, CheckVersionChange, suite maître `TestSuiteDetailled`) ; annexes B, C, D régénérées depuis les en-têtes du script (243 sous-routines) ; `HH-MI-SS` remplacé par `HH-MM-SS` |
| `Conventions.md` | Bannière ; format de journal ; codes de sortie du BAT ; options CLI, variables d'environnement, programmes associés ; règles `Util\` ; suites de tests |
| `Analyse_Etape_11.md` | Bannière ; état de mise en œuvre ; architecture et algorithme implémentés ; mesures du journal 2026-12-19_14-12-02 ; points d'attention |
| `Changelog_Corrections.md` | Cette section ; noms de fichiers harmonisés (`TestSuiteDetailledeBibliotheque.bat`, `Run_All_Tests.bat`) |

### Points restant à confirmer (non vérifiables sans les fichiers concernés)
- Annexes B et C du ReadMe pour `Run_All_Tests.bat`, les suites de tests et les VBS : conservées telles quelles (les fichiers ne sont pas joints).
- Options de `Run_All_Tests.bat`, du lanceur `TestSuiteDetailledeBibliotheque.bat` et des suites : à relire avec `/?`.
- `Initialize` et `Parse_Arguments` documentent encore `Generate_Prefix` alors que le code utilise `Generate_Testing_Prefix` (`/GENERATEPREFIX:` fixe cette dernière) ; la validation des préfixes (`:Arguments_Done`) cite `Temp_Prefix` deux fois et ne cite pas `Test_Prefix`.
