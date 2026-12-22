# eBibliotheque — Documentation Technique / Technical Documentation

**Organisation / Organization** : Servicegiciel Inc.  
**Auteur / Author** : Sylvose Allogo (`sylvose.allogo@yahoo.com`)  
**Version** : `1.0`  
**Date de référence / Reference Date** : 2026-12-19_23-00-00  
**Classification** : Outil interne d'automatisation et de gouvernance documentaire / Internal Document Governance & Automation Pipeline

---

## Bannière du programme / Program banner

> Source de vérité : l'en-tête de `eBibliotheque.bat` v1.0 (fonctionnalités, options en ligne de commande, variables, codes de sortie, journaux). / Source of truth: the header of `eBibliotheque.bat` v1.0.

### Français

```text
============================================================================
BANNIERE   : eBibliotheque.bat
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

### English

```text
===============================================================================
 BANNER     : eBibliotheque.bat
 PROJECT    : eBibliotheque - Servicegiciel Inc
 AUTHOR     : Sylvose Allogo - sylvose.allogo@yahoo.com
 DATE       : 2026-12-19_23-00-00            VERSION : 1.0
-------------------------------------------------------------------------------
DESCRIPTION
  Sanitizes, normalizes, de-duplicates and checks a folder of e-books
  (Source_Dir), then files the retained items into the library (Library_Dir),
  mirroring the folder tree. Everything rejected is moved to quarantine (never
  deleted, except empty files and rename duplicates). Pure CMD / Batch, no
  PowerShell.
-------------------------------------------------------------------------------
FEATURES (sequential 20-step pipeline)
  01 Quarantine of inaccessible or locked folders (PUSHD fails)
  02 Deletion of 0-byte files, then of empty folders
  03 Quarantine of banned extensions (Ext_Banned_To_Delete):
     .vtt .srt .rst .lnk .azw3 .url .epub .mobi .lst .num .pat .tmp
  04 Quarantine of folders listed in Util\FoldersUnWanted.txt
  05 Quarantine of files listed in Util\FilesUnWanted.txt and
     Util\BannedDocuments.txt (wildcards * ?, LOG: prefix = audit only)
  06 File renaming: characters of Util\SpecialCharacters.txt replaced by a
     space (~ and ! by splitting the name, so a leading ~ is removed), spaces
     collapsed, repeated extension removed, allowed extensions .txt .mp4 .pdf
     .zip (others quarantined), Office ~$ locks quarantined, collision: same
     content = quarantine, different content = _N suffix
  07 Folder renaming (same rules, folder-tree comparison)
  08 Second pass deleting empty folders
  09 Quarantine of duplicate folders (same tree, same bytes)
  10 Quarantine of duplicate files (size, then FC /B)
  11 Integrity check of TXT, MP4, PDF, ZIP (see /INTEGRITY): N1 = one single
     CSCRIPT process (Check_File_Integrity_eBibliotheque.vbs), native CMD
     fallback; N2 (FULL mode) = COPY /B binary read + QPDF, FFPROBE, 7-Zip in
     parallel. Unreadable file or path >= 260 chars: kept with [WARN].
  12 List of files whose path exceeds /MAXPATHLEN
  13 List (and quarantine per /LONGPATHACTION) of long-path folders
  14 Inventory of file names containing an underscore (_)
  15 Inventory of folder names containing an underscore (_)
  16 Generation and run of the Unit, Integration, Regression, Usability and
     TestSuiteDetailled<Project>.bat suites (version-gated, /REAL)
  17 Enterprise Architect repository (.eap), documentation (.docx, PNG, CSV)
     and UML catalog (version-gated, /REAL, Run_Step_17=0 = off)
  18 Move of retained files to the library and publication of the EA
     repository, documentation, tests and results (version-gated, /REAL)
  19 HTML dashboards: index, KPI, one page per step (version-gated, /REAL)
  20 Final deletion of empty folders after the move
  Steps 16 to 19 run only if Script_Version differs from the version stored
  in Log\<Project>_Last_Version.txt (stored only in /REAL when steps 16-19
  succeeded). A failing step never stops the pipeline.
-------------------------------------------------------------------------------
USAGE : eBibliotheque.bat [MODE] [OPTIONS]
  Syntax: /option:value (quotes if spaces); --purge-* take no value.
  MODES (one at a time, otherwise code 1):
    /REAL        (default) applies every operation
    /SIMULATION  logs "[NOT APPLIED ...]" and changes nothing
                 (HEADER integrity check by default)
    /AUDIT       like /SIMULATION, to review the rules
    /TEST        delegates to Test\<Project>\TestSuiteDetailled<Project>.bat
  DISPLAY:
    /QUIET       no console output (the log is still written)
    /REVIEW      /REAL: opens dashboard-timestamp.html and lists 10 files
    /CP:page     code page (default 65001; the N1 VBS requires 65001)
    /?           prints the help and exits (code 0)
  FOLDERS (default = under /ROOT):
    /ROOT /SOURCEDIR /LIBRARYDIR /UTILDIR /EADIR /PROJECTEADIR /OUTPUTSDIR
    /TEMPDIR /LOGDIR /DASHBOARDDIR /QUARANTINEDIR /TESTDIR /GENERATEDIR
    /RESULTDIR  (SOURCEDIR is never a drive root)
  PREFIXES (default <Project>_Xxx_; non-empty, no \ / :):
    /LIBRARYPREFIX /LOGPREFIX /TEMPPREFIX /DASHBOARDPREFIX /QUARANTINEPREFIX
    /GENERATEPREFIX /RESULTPREFIX
  RETENTION (days, integer >= 0, default 90):
    /LOGRETENTION /TEMPRETENTION /QUARANTINERETENTION /LIBRARYRETENTION
    /PURGEMMDD:MMDD start of the yearly purge window (default 0101)
    /PURGEEND:MMDD  end of the window (default: start + 30 days, max 31)
    The library is never purged automatically.
  FORCED PURGE (erases previous runs whatever their age):
    --purge-log --purge-temp --purge-quarantine
    --purge-library   WARNING: erases the books already filed
  LONG PATHS (steps 12 and 13):
    /MAXPATHLEN:n  threshold, 100 to 32000 (default 255)
    /LONGPATHACTION:QUARANTINE or REPORT (default QUARANTINE, /REAL)
  INTEGRITY (step 11):
    /INTEGRITY:STRUCT  header + start/end structure (default outside simulation)
    /INTEGRITY:HEADER  header signature only (default in /SIMULATION)
    /INTEGRITY:FULL    STRUCT + binary read + external tools
    /INTEGRITY:OFF     step skipped
-------------------------------------------------------------------------------
ENVIRONMENT VARIABLES (read if set before launch)
  Every folder and prefix above; Default_Prefix (default: project name)
  Integrity: Integrity_Exts (txt mp4 pdf zip)
    Integrity_Use_Qpdf, Integrity_Use_Ffprobe, Integrity_Use_7z (0=off 1=on)
    Integrity_Max_Load_Mb (700, 1..2047) max size loaded by the VBS
    Integrity_Max_Tool_Mb (500, max 2047) max size for the external tools
    Integrity_Max_Read_Mb (50, max 2047) max size for the COPY /B read
    Integrity_Slow_Seconds (60) [PERF] alert threshold
    Integrity_Max_Workers (1..4, default NUMBER_OF_PROCESSORS)
    Integrity_Max_Wait_Ticks (600, 1 tick = 1 s) wait for the workers
    Integrity_Dry_Run (0=real, 1=simulates the step 11 quarantine)
  EA documentation: Pkg_Functional (Exigences_Et_Metier),
    Pkg_Technical (Architecture) - package name or GUID
  Tests: Run_Tests_In_Step_16 (1=run the suites, 0=generation only),
    Run_Step_17 (0=disables step 17), eBibliotheque_Testing (internal)
-------------------------------------------------------------------------------
RULE FILES (Util folder) AND ASSOCIATED SCRIPTS
  FilesUnWanted.txt  FoldersUnWanted.txt  BannedDocuments.txt
  SpecialCharacters.txt  ExcludedFolders.txt (folders ignored by every
  processing)  # = comment  LOG: = audit without quarantine
-------------------------------------------------------------------------------
EXIT CODES
  0 success   1 invalid parameter or folder   2 log impossible
  3 run folder impossible   4 errors logged
-------------------------------------------------------------------------------
LOGS (Log folder, one file per run)
  Format: YYYY-MM-DD_HH-MM-SS [Profile] [Step NN : Title] [SEVERITY] msg
  Severities: [INFO] [WARN] [ERROR] [DEBUG]
  WARN and ERROR add CAT (CONFIG, PERF, EXCEPTION, DATA, GENERAL),
  GRAVITY (CRITICAL, MAJOR, MINOR), ROOT_CAUSE and IMPACT.
-------------------------------------------------------------------------------
CONVENTION
  COMMANDS IN UPPER CASE - IDENTIFIERS IN Pascal_Snake_Case
  NO HARD-CODED PATH - NO POWERSHELL - DELAYED EXPANSION OFF (enabled locally)
  DATES: YYYY-MM-DD_HH-MM-SS - LINE ENDINGS: CRLF
===============================================================================
ASSOCIATED PROGRAMS AND THEIR OPTIONS (called by eBibliotheque.bat)
  EA\eBibliotheque\Check_File_Integrity_eBibliotheque.vbs   (step 11, phase N1)
    CSCRIPT //NoLogo <vbs> /List:<Files.lst> /Out:<Integrity.out>
                           /Level:STRUCT|HEADER /MaxPathLen:259
                           /MaxLoadMb:<1..2047> /Charset:utf-8
    Input   : UTF-8 path list (one per line). /Out : one line per unhealthy
              file  STATUS|TYPE|SIZE|PATH  with STATUS = TRUNCATED, EMPTY,
              UNREADABLE, UNVERIFIABLE or other (corrupt).
    Console : SUMMARY|level=..|checked=..|skipped=..|head_only=..|bad=..
              |not_verified=..  line; exit code 0 = done, other = CMD fallback.
  EA\eBibliotheque\Create_Repo_eBibliotheque.vbs   (step 17)
    CSCRIPT //NoLogo <vbs> /Model:<eBibliotheque.eap>
  EA\eBibliotheque\Create_Doc_eBibliotheque.vbs    (step 17)
    CSCRIPT //NoLogo <vbs> /Model:<.eap> /Doc_Run_Dir:<folder>
                           /Tpl_Functional:<template> /Tpl_Technical:<template>
                           /Pkg_Functional:<package> /Pkg_Technical:<package>
  EA\eBibliotheque\Generate_Catalog_eBibliotheque.bat   (step 17, last)
    Generate_Catalog_eBibliotheque.bat /ROOT:<root> /OUT:<catalog.md>
                                       /MODEL:<.eap>
  Test\eBibliotheque\TestSuiteDetailledeBibliotheque.bat and the suites
    UnitTesting / IntegrationTesting / RegressionTesting / UsabilityTesting /
    IntegrityTesting / CheckVersionChange (step 16): called with
    /ROOT:<Root_Dir>; other options are listed by /? of each suite.
```

---

# 🇫🇷 VERSION FRANÇAISE

## Table des matières (Français)

1. [Présentation générale et objectifs du projet](#1-présentation-générale-et-objectifs-du-projet)
2. [Contexte génie logiciel et architecture du système](#2-contexte-génie-logiciel-et-architecture-du-système)
3. [Environnement, prérequis et pile technologique](#3-environnement-prérequis-et-pile-technologique)
4. [Installation, déploiement et guide d'utilisation (CLI)](#4-installation-déploiement-et-guide-dutilisation-cli)
5. [Description détaillée du pipeline (20 étapes)](#5-description-détaillée-du-pipeline-20-étapes)
6. [Inventaire exhaustif des artefacts du dépôt](#6-inventaire-exhaustif-des-artefacts-du-dépôt)
7. [Dictionnaire des constantes et variables globales](#7-dictionnaire-des-constantes-et-variables-globales)
8. [Catalogue détaillé des sous-routines (Batch & VBScript)](#8-catalogue-détaillé-des-sous-routines-batch--vbscript)
9. [Algorithmes critiques et mécanismes internes](#9-algorithmes-critiques-et-mécanismes-internes)
10. [Observabilité, journalisation et codes de retour](#10-observabilité-journalisation-et-codes-de-retour)
11. [Stratégie d'assurance qualité et suites de tests](#11-stratégie-dassurance-qualité-et-suites-de-tests)
12. [Gouvernance, sécurité et politique de maintenance](#12-gouvernance-sécurité-et-politique-de-maintenance)
13. [Journal des modifications (Changelog)](#13-journal-des-modifications-changelog)
- [Annexe D — Documentation détaillée de `eBibliotheque.bat`](#annexe-d)

---

## 1. Présentation générale et objectifs du projet

### 1.1 Définition et périmètre

**eBibliotheque** est un pipeline automatisé d'ingestion, d'assainissement, de normalisation, de déduplication et d'archivage d'actifs numériques (documents PDF, fichiers texte, vidéos MP4, archives ZIP, etc.). Conçu pour opérer dans des environnements Windows stricts sans dépendance à PowerShell, il combine la robustesse de l'interpréteur de commandes natif (`cmd.exe`) avec l'automatisation COM via **VBScript** pour piloter **Sparx Enterprise Architect (EA)** et **Microsoft Word**.

### 1.2 Objectifs métier et techniques

| Domaine | Objectif | Valeur ajoutée |
| :--- | :--- | :--- |
| **Assainissement** | Élimination des fichiers/dossiers vides et isolation des répertoires verrouillés. | Réduction du bruit dans le système de fichiers et prévention des blocages I/O. |
| **Sécurité & Hygiène** | Mise en quarantaine des extensions interdites et des éléments indésirables. | Protection contre les fichiers parasites, raccourcis malveillants et formats non supportés. |
| **Intégrité** | Vérification structurelle des fichiers (TXT, MP4, PDF, ZIP). | Garantie que seuls des médias exploitables et non corrompus intègrent le fonds. |
| **Normalisation** | Assainissement des noms (caractères spéciaux, préfixe `~`, gestion des collisions). | Compatibilité multi-systèmes et prévention des erreurs d'encodage ou de chemin. |
| **Déduplication** | Détection et isolation des répertoires et fichiers dupliqués par contenu. | Optimisation de l'espace de stockage et unicité des ressources. |
| **Gouvernance & UML** | Génération automatisée d'un référentiel `.eap` et d'un dossier d'architecture Word/CSV/PNG. | Traçabilité complète des exigences, composants et métriques de qualité. |
| **Assurance Qualité** | Génération et exécution dynamique de suites de tests externes. | Validation continue de la non-régression et de l'intégrité du script. |
| **Pilotage (BI)** | Génération de tableaux de bord HTML statiques (KPI globaux et rapports par étape). | Visibilité immédiate pour les opérateurs et les décideurs sans serveur web requis. |

### 1.3 Périmètre d'exclusion (Non-objectifs)

* **Aucune dépendance PowerShell** : L'ensemble de l'orchestration repose sur MS-DOS Batch et Windows Script Host (`cscript.exe`).
* **Aucune interface graphique (GUI) interactive** : Hors fenêtres COM transitoires d'Office/EA et consultation des rapports HTML générés.
* **Protection contre les suppressions accidentelles** : Aucune mutation destructive du système de fichiers n'est opérée en dehors du profil d'exécution explicite `/REAL`.

---

## 2. Contexte génie logiciel et architecture du système

### 2.1 Choix architecturaux et normes de codage

| Aspect | Spécification technique |
| :--- | :--- |
| **Paradigme** | Architecture orientée pipeline séquentiel (Batch Processing) pilotée par étiquettes (`CALL :Label`). |
| **Langages & Formats** | Windows Batch (`.bat`), VBScript (`.vbs`), Configuration INI (`.ini`), Texte plat (`.txt`), HTML5/CSS3. |
| **Convention de nommage** | `Pascal_Snake_Case` strict pour l'ensemble des labels, variables et constantes (ex. `Work_Run_Dir`). |
| **Syntaxe Batch** | Mots-clés et commandes natives MS-DOS systématiquement en **MAJUSCULES** (`SET`, `CALL`, `IF`, `FOR`). |
| **Encodage** | UTF-8 (`CHCP 65001`) appliqué dès l'initialisation pour supporter les caractères accentués. |
| **Gestion de la pile** | Utilisation exclusive de `CALL :Routine` pour les appels inter-routines afin de préserver la pile d'exécution. |
| **Tolérance aux pannes** | Isolation des étapes : une erreur non fatale est journalisée et comptabilisée sans interrompre le pipeline global. |

### 2.2 Architecture logique et flux de données

```text
+-----------------------------------------------------------------------------------+
|                                eBibliotheque.bat                                  |
+-----------------------------------------------------------------------------------+
| 1. :Initialize         -> Définition constantes, chemins relatifs, parse CLI      |
| 2. :Main               -> Vérification source, création arborescence temporelle   |
| 3. :Setup_Logger       -> Initialisation du journal horodaté (UTF-8)              |
| 4. :Run_All_Steps      -> Orchestration séquentielle des 20 étapes                |
|    ├── [Étapes 01-15]  -> Nettoyage, Quarantaine, Renommage, Déduplication, Audit |
|    ├── [Gate Version]  -> Vérification eBibliotheque_Last_Version.txt             |
|    │   ├── [Étape 16]  -> Génération & exécution des suites de tests externes     |
|    │   ├── [Étape 17]  -> Automation COM : Create_Repo (.eap) & Create_Doc (.docx)|
|    │   ├── [Étape 18]  -> Publication vers Bibliothèque, Outputs EA, Tests, Result |
|    │   └── [Étape 19]  -> Génération des tableaux de bord HTML (KPI & Steps)      |
|    └── [Étape 20]      -> Purge finale des répertoires devenus vides              |
| 5. :Save_Script_Version & :Show_Summary -> Clôture, persistance version, bilan KPI  |
+-----------------------------------------------------------------------------------+
```

### 2.3 Topologie des répertoires d'exécution (Runtime)

Tous les chemins sont résolus dynamiquement à partir de `Root_Dir` (aucun chemin absolu codé en dur) :

| Variable | Chemin relatif type | Rôle fonctionnel |
| :--- | :--- | :--- |
| `Source_Dir` | `%Root_Dir%\Download` | Zone d'atterrissage (Landing Zone) contenant les fichiers bruts à traiter. |
| `Library_Run_Dir` | `%Root_Dir%\Bibliotheque\<Timestamp>` | Référentiel cible accueillant les actifs validés et normalisés. |
| `Work_Run_Dir` | `%Root_Dir%\Temp\eBibliotheque_Temp_<Timestamp>` | Espace de travail isolé (sandbox) subdivisé en sous-dossiers techniques. |
| `File_System_Run_Dir` | `%Work_Run_Dir%\File_System` | Stockage des listes intermédiaires d'indexation (`DIR`, tokens, hashes). |
| `Repo_Run_Dir` | `%Work_Run_Dir%\Repository` | Répertoire de génération temporaire du modèle Sparx EA (`.eap`). |
| `Doc_Run_Dir` | `%Work_Run_Dir%\Documentation` | Répertoire de génération des livrables Word, CSV, RTF et diagrammes PNG. |
| `Dashboard_Run_Dir` | `%Work_Run_Dir%\Dashboard` | Zone de construction des pages HTML avant publication. |
| `Test_Run_Dir` | `%Work_Run_Dir%\Test` | Répertoire accueillant les scripts de tests générés dynamiquement. |
| `Result_Run_Dir` | `%Work_Run_Dir%\Result` | Journaux d'exécution et rapports bruts des suites de tests. |
| `Quarantine_Run_Dir` | `%Root_Dir%\Quarantine\<Timestamp>` | Zone de rétention isolée pour les éléments rejetés (traçabilité et restauration). |
| `Log_Dir` | `%Root_Dir%\Log` | Référentiel centralisé des journaux d'exécution (`eBibliotheque_Log_*.log`). |
| `Util_Dir` | `%Root_Dir%\Util` | Référentiel des règles métier externes (listes blanches/noires, caractères). |

---

## 3. Environnement, prérequis et pile technologique

### 3.1 Matrice des prérequis matériels et logiciels

| Composant | Version / Spécification | Criticité | Justification technique |
| :--- | :--- | :--- | :--- |
| **Système d'exploitation** | Windows 10 / 11 ou Windows Server 2016+ | **Obligatoire** | Exécution native de `cmd.exe` avec extensions de commandes activées (`SETLOCAL EnableExtensions EnableDelayedExpansion`). |
| **Moteur de script WSH** | `cscript.exe` (32-bit `SysWOW64` recommandé) | **Obligatoire (Étape 17)** | L'API COM de Sparx EA étant historiquement 32-bit, l'hôte `SysWOW64\cscript.exe` prévient les erreurs `ActiveX component can't create object`. |
| **Sparx Enterprise Architect** | Version 13.5 à 16+ (Licence valide) | **Obligatoire (Étape 17)** | Exposition de l'objet COM `EA.Repository` pour la création de modèles et l'exportation de diagrammes/RTF. |
| **Microsoft Word** | Office 2016 / 2019 / 365 (Desktop) | **Obligatoire (Étape 17)** | Exposition de l'objet COM `Word.Application` pour l'assemblage du dossier technique `.docx`. |
| **Droits système** | Lecture/Écriture/Suppression sur `Root_Dir` | **Obligatoire** | Création des répertoires horodatés, déplacement de fichiers et modification de la base de registre utilisateur (Trusted Locations Word). |

### 3.2 Utilitaires système natifs exploités

* `DIR` : Énumération récursive haute performance des arborescences.
* `FINDSTR` : Filtrage par expressions régulières et recherche de motifs dans les listes d'indexation.
* `SORT` : Tri lexicographique inversé (`/R`) permettant le traitement bottom-up des dossiers.
* `FC` / `CERTUTIL` : Comparaison binaire et calcul d'empreintes cryptographiques (MD5/SHA256) pour la déduplication.
* `CHCP` : Basculement de la page de codes console vers UTF-8 (`65001`).

---

## 4. Installation, déploiement et guide d'utilisation (CLI)

### 4.1 Installation

1. Cloner ou déployer l'arborescence complète du projet dans un répertoire racine dédié (ex. `D:\Data\workspace\RenameBooks`).
2. Vérifier la présence et l'intégrité des fichiers de configuration dans `%Root_Dir%\Util\`.
3. S'assurer que Sparx EA et Microsoft Word ont été lancés au moins une fois sous le compte utilisateur exécutant le script (initialisation des clés COM HKCU).

### 4.2 Syntaxe en ligne de commande (CLI)

```bat
eBibliotheque.bat [MODE] [OPTIONS]
```

Syntaxe `/option:valeur` (guillemets si la valeur contient des espaces) ; les options de purge forcée (`--purge-*`) n'ont pas de valeur. Les options sont insensibles à la casse. Une option inconnue affiche l'aide et quitte avec le code `1`. Deux modes différents sur la même ligne provoquent aussi le code `1`.

#### Modes (un seul à la fois)

| Argument | Description | Comportement |
| :--- | :--- | :--- |
| `/REAL` | Production (défaut) | Exécute tout le pipeline avec modifications réelles du système de fichiers. |
| `/SIMULATION` | Simulation | Journalise `[NOT APPLIED ...]` sans rien modifier ; contrôle d'intégrité `HEADER` par défaut. |
| `/AUDIT` | Revue des règles | Comme `/SIMULATION`, pour examiner les règles appliquées. |
| `/TEST` | Assurance qualité | Délègue à `Test\<Projet>\TestSuiteDetailled<Projet>.bat`. |

#### Affichage et divers

| Argument | Description | Comportement |
| :--- | :--- | :--- |
| `/?` | Aide résumée | Affiche l'aide (détail : Annexe D) et quitte avec le code `0`. |
| `/QUIET` | Mode silencieux | Aucune sortie console ; le journal reste écrit. |
| `/REVIEW` | Revue après exécution | En `/REAL`, ouvre `dashboard-timestamp.html` et liste 10 fichiers. |
| `/CP:<page>` | Page de codes | Défaut `65001` ; le VBS de l'étape 11 (N1) exige `65001`, sinon repli CMD natif. |

#### Dossiers (défaut : sous `/ROOT`)

| Argument | Dossier par défaut | Rôle |
| :--- | :--- | :--- |
| `/ROOT:<chemin>` | dossier du script | Racine du projet. |
| `/SOURCEDIR:<chemin>` | `Download` | Dossier à traiter (jamais une racine de lecteur). |
| `/LIBRARYDIR:<chemin>` | `Bibliotheque` | Bibliothèque finale. |
| `/UTILDIR:<chemin>` | `Util` | Listes de règles. |
| `/EADIR:<chemin>` / `/PROJECTEADIR:<chemin>` | `EA` / `EA\<Projet>` | Dossier Enterprise Architect et dossier EA du projet. |
| `/OUTPUTSDIR:<chemin>` | `<PROJECTEADIR>\outputs` | Sorties EA. |
| `/TEMPDIR` `/LOGDIR` `/DASHBOARDDIR` `/QUARANTINEDIR` | `Temp` `Log` `Dashboard` `Quarantine` | Travail, journaux, tableaux de bord, quarantaine. |
| `/TESTDIR` `/GENERATEDIR` `/RESULTDIR` | `Test` `Generate` `Result` | Suites de tests, tests générés, résultats. |

#### Préfixes (défaut `<Projet>_Xxx_`, non vide, sans `\` `/` `:`)

`/LIBRARYPREFIX` · `/LOGPREFIX` · `/TEMPPREFIX` · `/DASHBOARDPREFIX` · `/QUARANTINEPREFIX` · `/GENERATEPREFIX` · `/RESULTPREFIX`

#### Rétention et purge

| Argument | Description | Comportement |
| :--- | :--- | :--- |
| `/LOGRETENTION` `/TEMPRETENTION` `/QUARANTINERETENTION` `/LIBRARYRETENTION` | Jours (entier >= 0, défaut 90) | Âge au-delà duquel les exécutions précédentes sont purgées. La bibliothèque n'est jamais purgée automatiquement. |
| `/PURGEMMDD:MMJJ` | Début de la fenêtre de purge annuelle (défaut `0101`) | Les purges automatiques n'ont lieu que dans la fenêtre. |
| `/PURGEEND:MMJJ` | Fin de la fenêtre (défaut : début + 30 jours, maximum 31) | |
| `--purge-log` `--purge-temp` `--purge-quarantine` | Purge forcée | Efface les exécutions précédentes quel que soit leur âge. |
| `--purge-library` | Purge forcée de la bibliothèque | **ATTENTION : efface les livres déjà classés.** |

#### Chemins longs (étapes 12 et 13)

| Argument | Description | Comportement |
| :--- | :--- | :--- |
| `/MAXPATHLEN:<n>` | Seuil, 100 à 32000 (défaut 255) | Valeur invalide : code `1`. |
| `/LONGPATHACTION:QUARANTINE\|REPORT` | Action de l'étape 13 (défaut `QUARANTINE`) | En `/REAL`, déplace le dossier le plus haut dépassant le seuil vers la quarantaine. |

#### Intégrité (étape 11)

| Argument | Contrôles | Défaut |
| :--- | :--- | :--- |
| `/INTEGRITY:STRUCT` | En-tête + structure début/fin de fichier (phase N1) | Hors simulation |
| `/INTEGRITY:HEADER` | Signature d'en-tête seule | En `/SIMULATION` |
| `/INTEGRITY:FULL` | STRUCT + lecture binaire `COPY /B` + QPDF, FFPROBE, 7-Zip en parallèle (phase N2) | — |
| `/INTEGRITY:OFF` | Étape ignorée (WARN) | — |

Détail de l'étape 11 : `Analyse_Etape_11.md`. Variables d'environnement : section 7.5.

#### Exemples d'exécution

```bat
REM Exécution standard en production
eBibliotheque.bat /REAL

REM Simulation avec contrôle d'intégrité complet et silence console
eBibliotheque.bat /SIMULATION /INTEGRITY:FULL /QUIET

REM Racine et source explicites, seuil de chemin long à 200
eBibliotheque.bat /REAL /ROOT:D:\Data\workspace\RenameBooks /SOURCEDIR:"D:\Data\Mes livres" /MAXPATHLEN:200

REM Purge annuelle du 15 janvier au 15 février, rétention des journaux 30 jours
eBibliotheque.bat /PURGEMMDD:0115 /PURGEEND:0215 /LOGRETENTION:30

REM Lancement isolé de la batterie de tests
eBibliotheque.bat /TEST
```

#### Codes de sortie

`0` succès · `1` paramètre ou dossier invalide · `2` journal impossible · `3` dossier d'exécution impossible · `4` erreurs journalisées (section 10).

---

## 5. Description détaillée du pipeline (20 étapes)

Le pipeline est orchestré séquentiellement par `:Run_All_Steps`. Chaque étape initialise son contexte via `:Start_Step`.

| # | Identifiant de l'étape | Règles métier et opérations techniques |
| :--- | :--- | :--- |
| **01** | `Discard inaccessible folders` | Tente d'accéder à chaque sous-répertoire de `Source_Dir`. Tout dossier verrouillé, corrompu ou soumis à des ACL restrictives est isolé ou exclu pour éviter le blocage des étapes suivantes. |
| **02** | `Clean empty files and folders` | Supprime les fichiers de taille nulle (`0 octet`) ainsi que les répertoires vides en parcourant l'arborescence de bas en haut (bottom-up). |
| **03** | `Discard banned extensions` | Place en quarantaine tout fichier dont l'extension appartient à `Ext_Banned_To_Delete` (`.vtt`, `.srt`, `.rst`, `.lnk`, `.azw3`, `.url`, `.epub`, `.mobi`, `.lst`, `.num`, `.pat`, `.tmp`).
| **04** | `Discard unwanted folders` | Compare les noms de dossiers aux motifs définis dans `Util\FoldersUnWanted.txt`. Les correspondances sont déplacées en quarantaine (ou journalisées si préfixées par `LOG:`). |
| **05** | `Discard unwanted files` | Fusionne `Util\FilesUnWanted.txt` et `Util\BannedDocuments.txt` pour filtrer et mettre en quarantaine les fichiers indésirables : motifs exacts, jokers `*` `?`, préfixe `LOG:` = audit sans quarantaine.
| **06** | `Rename files` | Retire du nom (sans extension) les caractères de `Util\SpecialCharacters.txt`, remplacés par un espace ; `~` et `!` sont traités par découpage du nom (`:Split_Chars`), ce qui retire le `~` initial ; regroupe les espaces ; retire l'extension répétée (`x.pdf.pdf` → `x.pdf`) ; extensions autorisées `.txt .mp4 .pdf .zip` (les autres : quarantaine `EXTENSION NOT ALLOWED`) ; verrous Office `~$` : quarantaine ; collision : même contenu = quarantaine (`DUPLICATE FILE`), contenu différent = suffixe `_N`. Un fichier `~xxx` ayant un voisin identique du même dossier est mis en quarantaine.
| **07** | `Rename folders` | Applique les mêmes règles de normalisation syntaxique et de résolution de collisions aux noms de répertoires. |
| **08** | `Clean empty folders` | Passe de nettoyage secondaire éliminant les répertoires devenus vides suite aux opérations de quarantaine des étapes 03 à 05. |
| **09** | `Discard duplicate folders` | Identifie les répertoires ayant une structure et un contenu identiques, conserve l'occurrence canonique et place les doublons en quarantaine. |
| **10** | `Discard duplicate files` | Détecte les fichiers strictement identiques (comparaison de taille et d'empreinte/contenu) et isole les doublons en quarantaine. |
| **11** | `Check file integrity` | Contrôle d'intégrité des `.txt`, `.mp4`, `.pdf`, `.zip` selon `/INTEGRITY` : **N1** (STRUCT ou HEADER) par un seul processus CSCRIPT (`Check_File_Integrity_eBibliotheque.vbs`, repli CMD natif si le VBS est absent, en échec ou si la page de codes n'est pas 65001) ; **N2** (FULL) = lecture binaire `COPY /B` des fichiers ≤ `Integrity_Max_Read_Mb` puis QPDF, FFPROBE, 7-Zip en parallèle (`Integrity_Max_Workers`). Fichier tronqué, vide ou corrompu : quarantaine ; fichier illisible ou chemin ≥ 260 caractères : conservé avec `[WARN]`. Rapport `Integrity_Report.csv` et compteurs `[PERF]`. Détail : `Analyse_Etape_11.md`.
| **12** | `List long file paths` | Audite les chemins complets de fichiers dépassant `Max_Cmd_Path_Len` (`255` caractères) afin de prévenir les erreurs d'API Win32. |
| **13** | `List long folder paths` | Liste les dossiers dépassant `Max_Cmd_Path_Len`. Selon `/LONGPATHACTION`, met en quarantaine (ROBOCOPY, nom court) le dossier le plus haut dépassant le seuil ; rien n'est déplacé hors `/REAL`. |
| **14** | `List files with underscore` | Génère un inventaire analytique des fichiers contenant le caractère `_` à des fins de contrôle qualité. |
| **15** | `List folders with underscore` | Génère un inventaire analytique des dossiers contenant le caractère `_`. |
| **16** | `External test files` | *(Soumis au Gate Version ; exécuté seulement en `/REAL`)* Génère les suites Unit, Integration, Regression, Usability puis exécute `TestSuiteDetailled<Projet>.bat` ; lit l'état de Unit, Integration, Regression, Usability, Integrity et CheckVersionChange dans `Result\<Projet>\` ; écrit `Log\Summary_Result_Test_File_<Log_Prefix><Run_Timestamp>.log`. `Run_Tests_In_Step_16=0` : génération seule ; les suites ne sont pas relancées en exécution imbriquée (`eBibliotheque_Testing`).
| **17** | `EA documentation` | *(Soumis au Gate Version ; exécuté seulement en `/REAL`)* Pilote Sparx EA et Microsoft Word via VBScript (`Create_Repo_`, `Create_Doc_`) pour générer le référentiel `.eap`, les matrices CSV, les diagrammes PNG et le rapport `.docx`, puis le catalogue UML par `Generate_Catalog_<Projet>.bat`. `Run_Step_17=0` désactive l'étape ; paquets `Pkg_Functional` / `Pkg_Technical`.
| **18** | `Copy retained items` | *(Soumis au Gate Version ; exécuté seulement en `/REAL`)* Transfère les actifs validés vers `Library_Run_Dir` et publie les livrables EA, tests et résultats vers leurs dossiers permanents. |
| **19** | `Dashboards` | *(Soumis au Gate Version ; exécuté seulement en `/REAL`)* Génère les tableaux de bord HTML (`dashboard-KPI.html`, `dashboard-timestamp.html`, `index.html` et `Step_01..20.html`). |
| **20** | `Clean remaining empty folders` | Purge finale de l'arborescence source après le transfert des actifs retenus vers la bibliothèque cible. |

---

## 6. Inventaire exhaustif des artefacts du dépôt

| Chemin relatif | Type | Rôle et responsabilités |
| :--- | :--- | :--- |
| `eBibliotheque.bat` | Script Batch | Moteur principal d'orchestration du pipeline en 20 étapes. |
| `Run_All_Tests.bat` | Script Batch | Lanceur autonome permettant d'exécuter l'ensemble des suites de tests du projet. |
| `EA/eBibliotheque/Create_Repo_eBibliotheque.vbs` | Script VBS | Génère par programmation un modèle UML/SysML Sparx EA complet (Packages, Éléments, Connecteurs, Diagrammes). |
| `EA/eBibliotheque/Create_Doc_eBibliotheque.vbs` | Script VBS | Extrait les métadonnées du modèle `.eap`, génère les matrices de traçabilité CSV, exporte les diagrammes PNG/RTF et assemble le document Word `.docx`. |
| `EA/eBibliotheque/eBibliothequeMetadata.ini` | Fichier INI | Définit les paramètres de génération EA, la structure des chapitres Word et les dépendances vérifiées par les tests d'intégration. |
| `Util/BannedDocuments.txt` | Configuration | Liste des titres ou motifs de documents bannis (utilisée à l'étape 05). |
| `Util/FilesUnWanted.txt` | Configuration | Motifs de fichiers système ou parasites à isoler (ex. `Thumbs.db`, `desktop.ini`). |
| `Util/FoldersUnWanted.txt` | Configuration | Motifs de répertoires indésirables (ex. `__MACOSX`, `.git`, `node_modules`). |
| `Util/ExcludedFolders.txt` | Configuration | Liste des répertoires système ou protégés à ignorer lors de l'indexation globale. |
| `Util/SpecialCharacters.txt` | Configuration | Table de correspondance et liste des caractères spéciaux à supprimer ou remplacer lors du renommage (étapes 06–07). |
| `ReadMe.md` | Documentation | Présent document de référence technique bilingue. |

---

## 7. Dictionnaire des constantes et variables globales

### 7.1 Constantes de configuration (`eBibliotheque.bat`)

| Constante | Valeur par défaut | Type | Description |
| :--- | :--- | :--- | :--- |
| `Project_Name` | `eBibliotheque` | Chaîne | Nom canonique du projet utilisé pour le préfixage de tous les artefacts. |
| `Script_Version` | `1.0` | Version | Version fonctionnelle courante contrôlant le mécanisme de cache (Gate Version étapes 16-19). |
| `Total_Steps` | `20` | Entier | Nombre total d'étapes du pipeline (utilisé pour le formatage `[NN/20]`). |
| `Default_Code_Page` | `65001` | Entier | Code page UTF-8 appliqué à la console et aux redirections de fichiers. |
| `Max_Cmd_Path_Len` | `255` | Entier | Seuil d'alerte pour la longueur des chemins Win32/CMD (étapes 12-13). |
| `Ext_Banned_To_Delete` | `.vtt .srt .rst .lnk .azw3 .url .epub .mobi .lst .num .pat .tmp` | Liste | Extensions systématiquement mises en quarantaine à l'étape 03. |
| `Ext_Allowed_To_Retain` | `.txt .mp4 .pdf .zip` | Liste | Extensions soumises au contrôle d'intégrité approfondi à l'étape 11 et retenues pour la bibliothèque. |
| `Default_Retention_Days` | `90` | Entier | Durée de rétention recommandée pour les journaux, Temp, Quarantine et Library. |
| `Default_Purge_Mmdd` | `0101` | Chaîne MMJJ | Date de début de fenêtre de purge annuelle par défaut. |
| `Default_Prefix` | `eBibliotheque` | Chaîne | Préfixe de base pour tous les dossiers et fichiers horodatés. |

### 7.2 Préfixes et noms de dossiers (dérivés de Root_Dir)

| Variable | Valeur type | Description |
| :--- | :--- | :--- |
| `Library_Prefix` | `eBibliotheque_Bibliotheque_` | Préfixe des dossiers de bibliothèque horodatés. |
| `Log_Prefix` | `eBibliotheque_Log_` | Préfixe des fichiers journaux. |
| `Temp_Prefix` | `eBibliotheque_Temp_` | Préfixe des dossiers temporaires de run. |
| `Dashboard_Prefix` | `eBibliotheque_Dashboard_` | Préfixe des dossiers de tableaux de bord. |
| `Quarantine_Prefix` | `eBibliotheque_Quarantine_` | Préfixe des dossiers de quarantaine. |
| `Repo_Prefix` | `eBibliotheque_Repository_` | Préfixe des dépôts EA générés. |
| `Doc_Prefix` | `eBibliotheque_Documentation_` | Préfixe des documentations Word générées. |
| `Test_Prefix` | `eBibliotheque_Test_` | Préfixe des dossiers de résultats de tests. |
| `Result_Prefix` | `eBibliotheque_Result_` | Préfixe des dossiers de résultats consolidés. |
| `Generate_Testing_Prefix` / `Unit_Testing_Prefix` / `Integration_Testing_Prefix` / `Regression_Testing_Prefix` / `Usability_Testing_Prefix` / `Integrity_Testing_Prefix` / `Test_Suite_Testing_Prefix` | `eBibliotheque_GENERATE_` … `eBibliotheque_SUITE_` | Préfixes des dossiers horodatés des suites de tests (section 7.6). |
| `Library_Name` / `Source_Name` / `Util_Name` / `EA_Name` / `Log_Name` / `Temp_Name` / `Dashboard_Name` / `Quarantine_Name` / `Test_Name` / `Result_Name` | `Bibliotheque` / `Download` / `Util` / `EA` / `Log` / `Temp` / `Dashboard` / `Quarantine` / `Test` / `Result` | Noms logiques des dossiers de premier niveau. |

### 7.3 Variables d'état, compteurs KPI et contexte d'exécution

| Variable | Portée | Description |
| :--- | :--- | :--- |
| `Root_Dir` | Globale | Chemin absolu du dossier contenant eBibliotheque.bat (aucun chemin codé en dur). |
| `Source_Dir` | Globale | Zone d'atterrissage des fichiers bruts (défaut : Root_Dir\Download). |
| `Library_Dir` / `Library_Run_Dir` | Globale / Run | Référentiel cible et dossier horodaté de publication des actifs retenus. |
| `Util_Dir` | Globale | Emplacement des fichiers de configuration (FoldersUnWanted.txt, etc.). |
| `EA_Dir` / `Project_EA_Dir` / `Outputs_Dir` | Globale | Emplacement des scripts EA et du dossier outputs. |
| `Log_Dir` / `Log_File` | Globale | Dossier et fichier journal horodaté du run. |
| `Temp_Dir` / `Work_Run_Dir` / `File_System_Run_Dir` | Globale / Run | Zones de travail temporaires et index de fichiers/dossiers. |
| `Dashboard_Dir` / `Dashboard_Run_Dir` | Globale / Run | Tableaux de bord HTML générés. |
| `Quarantine_Dir` / `Quarantine_Run_Dir` | Globale / Run | Zone d'isolement des éléments rejetés. |
| `Test_Dir` / `Result_Dir` / `Test_Run_Dir` / `Result_Run_Dir` | Globale / Run | Suites de tests et résultats consolidés. |
| `Repo_Run_Dir` / `Doc_Run_Dir` / `Generate_Run_Dir` | Run | Dépot EA, documentation Word et artefacts de génération. |
| `Run_Timestamp` | Globale | Horodatage unique du run au format `YYYY-MM-DD_HH-MM-SS`. |
| `Profile` | Globale | Mode d'exécution actif (`Real`, `Simulation`, `Test`, `Audit`). |
| `Quiet_Mode` / `Review_Mode` | Globale | Flags CLI pour sortie silencieuse ou revue post-traitement. |
| `Step_Tag` | Étape | Préfixe formaté injecté dans chaque ligne de log. |
| `Item_Path` / `Item_Reason` / `Item_Ext` | Boucle | Chemin, motif et extension de l'élément en cours de traitement. |
| `Quarantine_Count_Dir` / `Quarantine_Count_File` | KPI | Compteurs des dossiers et fichiers mis en quarantaine. |
| `Deleted_Count_Dir` / `Deleted_Count_File` | KPI | Compteurs des éléments vides supprimés. |
| `Renamed_Count` / `Moved_Count` | KPI | Nombre de renommages et de déplacements vers la bibliothèque. |
| `Error_Count_Dir` / `Error_Count_File` | KPI | Anomalies techniques (code de sortie 4 si > 0). |
| `Gate_Failed` | Gate | Indicateur d'échec du gate de version (étapes 16-19). |
| `Version_File` | Gate | Chemin vers `eBibliotheque_Last_Version.txt`. |
| `Step_Name_01` … `Step_Name_20` | Globale | Titres courts des 20 étapes (utilisés par Start_Step et dashboards). |
| `Library_Retention_Days` / `Log_Retention_Days` / `Temp_Retention_Days` / `Quarantine_Retention_Days` | Globale | Durées de rétention configurables (défaut 90 jours). |

### 7.4 Fichiers de configuration Util\*.txt

| Fichier | Format | Rôle |
| :--- | :--- | :--- |
| `FoldersUnWanted.txt` | Une entrée par ligne (noms ou motifs `*` `?`) ; préfixe `LOG:` = audit seul | Liste des dossiers à mettre en quarantaine (étape 04). |
| `FilesUnWanted.txt` | Idem | Liste des fichiers à mettre en quarantaine (étape 05). |
| `BannedDocuments.txt` | Idem | Motifs de documents interdits (étape 05). |
| `SpecialCharacters.txt` | Un caractère (ou séquence) par ligne | Caractères à supprimer ou remplacer lors du nettoyage des noms (étapes 06-07). |
| `ExcludedFolders.txt` | Une entrée par ligne | Dossiers exclus du parcours (Build_File_List / Build_Folder_List). |
| `Generate_Catalog_eBibliotheque.bat` | Script utilitaire | Extraction automatique du catalogue des sous-routines à partir des blocs `REM :` de `eBibliotheque.bat`. Produit un Markdown synchronisable avec les sections 7 et 8 du ReadMe. |
| `Generate_Catalog_eBibliotheque.vbs` | Moteur VBScript | Extrait les blocs `REM :` et écrit le catalogue Markdown UTF-8. Options : `/Source:`, `/Out:`, `/Version:`. Codes 0, 1, 2. |

---

### 7.5 Variables d'intégrité (étape 11)

Lues dans l'environnement si elles sont définies avant le lancement (valeurs par défaut posées par `:Set_Integrity_Defaults`).

| Variable | Défaut | Rôle |
| :--- | :--- | :--- |
| `Integrity_Mode` | `STRUCT` (`HEADER` en simulation) | Fixé par `/INTEGRITY:` ; `OFF` ignore l'étape. |
| `Integrity_Exts` | `txt mp4 pdf zip` | Extensions contrôlées. |
| `Integrity_Use_Qpdf` / `_Ffprobe` / `_7z` | `1` | `0` désactive l'outil correspondant. |
| `Integrity_Max_Load_Mb` | `700` (1 à 2047) | Taille maximale chargée en mémoire par le VBS ; au-delà, en-tête seul. |
| `Integrity_Max_Tool_Mb` | `500` (max 2047) | Taille maximale pour les outils externes (au-delà : `[WARN] [PERF]`). |
| `Integrity_Max_Read_Mb` | `50` (max 2047) | Taille maximale de la lecture binaire `COPY /B`. |
| `Integrity_Slow_Seconds` | `60` | Seuil d'alerte `[PERF]` de lenteur par outil. |
| `Integrity_Max_Workers` | `NUMBER_OF_PROCESSORS` (1 à 4) | Nombre de workers parallèles de la phase N2. |
| `Integrity_Max_Wait_Ticks` | `600` (1 tick = 1 s) | Attente maximale des workers. |
| `Integrity_Dry_Run` | `0` | `1` simule la quarantaine de l'étape 11 (`WOULD_QUARANTINE` dans le CSV). |

Le plafond de 2047 Mo vient de l'arithmétique 32 bits de `SET /A` ; les comparaisons de taille utilisent un format paddé sur 15 chiffres (`:Compare_Size_Pad`).

### 7.6 Autres variables d'environnement lues au lancement

| Variable | Défaut | Rôle |
| :--- | :--- | :--- |
| `Default_Prefix` | nom du projet | Base de tous les préfixes. |
| `Library_Prefix`, `Log_Prefix`, `Temp_Prefix`, `Test_Prefix`, `File_System_Prefix`, `Dashboard_Prefix`, `Quarantine_Prefix`, `Repo_Prefix`, `Doc_Prefix`, `Result_Prefix` | `<Projet>_Xxx_` | Préfixes préréglables avant le lancement. |
| `Generate_Testing_Prefix`, `Unit_Testing_Prefix`, `Integration_Testing_Prefix`, `Regression_Testing_Prefix`, `Usability_Testing_Prefix`, `Integrity_Testing_Prefix`, `Test_Suite_Testing_Prefix` | `<Projet>_GENERATE_`, `_UNIT_`, `_INTEGRATION_`, `_REGRESSION_`, `_USABILITY_`, `_INTEGRITY_`, `_SUITE_` | Préfixes des dossiers horodatés des suites de tests (`/GENERATEPREFIX:` fixe le premier). |
| `Library_Retention_Days`, `Log_Retention_Days`, `Temp_Retention_Days`, `Quarantine_Retention_Days` | `90` | Fixés aussi par `/…RETENTION:`. |
| `Pkg_Functional` / `Pkg_Technical` | `Exigences_Et_Metier` / `Architecture` | Nom ou GUID des paquets EA pour l'étape 17. |
| `Run_Tests_In_Step_16` | `1` | `0` : génération des tests sans exécution. |
| `Run_Step_17` | (non défini) | `0` désactive l'étape 17 (WARN, étape comptée en échec du gate). |
| `eBibliotheque_Testing` | (interne) | Positionné pendant l'exécution des suites pour interdire la récursion. |

## 8. Catalogue détaillé des sous-routines (Batch & VBScript)

### 8.1 Sous-routines Batch — Orchestration et cycle de vie

| Sous-routine | Rôle résumé | Appelée par | Appelle |
| :--- | :--- | :--- | :--- |
| `:Show_Help` | Affiche l'aide résumée (détail : Annexe D). | Parse_Arguments, Help_Exit | — |
| `:Initialize` | Point d'entrée : constantes, chemins, Step_Name_XX, parse CLI. | (GOTO) | Parse_Arguments |
| `:Parse_Arguments` | Analyse une option CLI à la fois. | Initialize, Next_Argument | Set_Profile, Help_Exit, Arguments_Done |
| `:Set_Profile` | Applique le mode (/REAL, /SIMULATION, /TEST, /AUDIT). | Parse_Arguments | Profile_Conflict |
| `:Main` | Orchestration principale après validation des arguments. | Arguments_Done | Check_Source |
| `:Check_Source` | Prépare run, logger, dossiers, lance le pipeline. | Main | Ensure_Directories, Make_Timestamp, Setup_Logger, Prepare_Run_Directories, Run_All_Steps |
| `:Run_All_Steps` | Enchaîne CALL :Step_01 … :Step_20 (pas de GOTO). | Check_Source | Step_01 … Step_20, Check_Version_Change, Save_Script_Version |
| `:Start_Step` | Journalise le début d'une étape [NN/20]. | Chaque Step_XX | Log |
| `:Show_Summary` | Affiche le bilan KPI final. | Check_Source | Log |
| `:Make_Timestamp` | Produit `YYYY-MM-DD_HH-MM-SS`. | Check_Source, tests | Get_Current_Date |
| `:Get_Current_Date` / `:Date_Format` | Retourne AAAAMMJJ indépendamment du format régional. | Make_Timestamp, Run_Purge_Policies | — |

### 8.2 Catalogue exhaustif des 20 étapes du pipeline

| Étape | Sous-routine | Description détaillée | Entrées principales | Sorties / KPI |
| :--- | :--- | :--- | :--- | :--- |
| 01 | `:Step_01_Discard_Inaccessible_Folders` | Parcourt récursivement Source_Dir ; met en quarantaine tout dossier inaccessible ou verrouillé (PUSHD échoue). | Source_Dir, Item_Path | Quarantine_Count_Dir, Item_Reason |
| 02 | `:Step_02_Clean_Empty_Items` | Supprime les fichiers de taille 0 puis les dossiers vides. | Source_Dir | Deleted_Count_File, Deleted_Count_Dir |
| 03 | `:Step_03_Discard_Banned_Extensions` | Quarantaine des extensions listées dans Ext_Banned_To_Delete. | Ext_Banned_To_Delete | Quarantine_Count_File |
| 04 | `:Step_04_Discard_Unwanted_Folders` | Quarantaine des dossiers listés dans FoldersUnWanted.txt (exact / jokers / LOG:). | Util\FoldersUnWanted.txt | Quarantine_Count_Dir |
| 05 | `:Step_05_Discard_Unwanted_Files` | Quarantaine des fichiers listés dans FilesUnWanted.txt + BannedDocuments.txt. | Util\FilesUnWanted.txt, BannedDocuments.txt | Quarantine_Count_File |
| 06 | `:Step_06_Rename_Files` | Nettoyage noms (SpecialCharacters, espaces, ~), résolution collisions, normalisation extensions. | SpecialCharacters.txt | Renamed_Count |
| 07 | `:Step_07_Rename_Folders` | Même logique de nettoyage appliquée aux dossiers (profondeur décroissante). | SpecialCharacters.txt | Renamed_Count |
| 08 | `:Step_08_Clean_Empty_Folders` | Second passage de suppression des dossiers devenus vides après renommages. | — | Deleted_Count_Dir |
| 09 | `:Step_09_Discard_Duplicate_Folders` | Détection de doublons de structure (signature récursive) ; conservation du premier. | — | Quarantine_Count_Dir |
| 10 | `:Step_10_Discard_Duplicate_Files` | Détection de doublons de contenu (regroupement par taille + comparaison binaire). | — | Quarantine_Count_File |
| 11 | `:Step_11_Check_File_Integrity` | Contrôle signature + outil externe (TXT/PDF/MP4/ZIP) ; quarantaine si corrompu. | Ext_Allowed_To_Retain | Error_Count_File |
| 12 | `:Step_12_List_Long_File_Paths` | Journalise les fichiers dont le chemin > 255 caractères (alerte seulement). | Max_Cmd_Path_Len | Log_Msg |
| 13 | `:Step_13_List_Long_Folder_Paths` | Journalise les dossiers dont le chemin > 255 caractères. | Max_Cmd_Path_Len | Log_Msg |
| 14 | `:Step_14_List_Files_With_Underscore` | Liste les fichiers contenant `_` (indicateur de qualité de nommage). | — | Log_Msg |
| 15 | `:Step_15_List_Folders_With_Underscore` | Liste les dossiers contenant `_`. | — | Log_Msg |
| 16 | `:Step_16_Generation_And_Updating_External_Test_Files` | Gate version : régénère + exécute Unit/Integration/Regression/Usability + rapport. | eBibliothequeMetadata.ini, Version_File | Summary_Result_Test_File_*.log, statuts suites |
| 17 | `:Step_17_Generate_Documentation_With_Enterprise_Architect` | Gate version (Real) : CSCRIPT Create_Repo + Create_Doc (modèle .eap + Word). En fin d'étape : catalogue contrôlé (code, existence, taille) ; un échec compte une erreur et bloque la mémorisation de la version. | Create_Repo_*.vbs, Create_Doc_*.vbs, Generate_Catalog_eBibliotheque.bat | Model_File, Journal_File, Doc_Outputs_Dir, Catalogue Markdown |
| 18 | `:Step_18_Copy_Retained_Items` | Gate version : déplace fichiers retenus vers Library_Run_Dir + copie livrables EA/Doc/Test. | — | Moved_Count, Library_Run_Dir |
| 19 | `:Step_19_Generate_And_Update_All_Dashboards` | Gate version (Real) : génère index.html, KPI, timestamp, pages par étape. | compteurs KPI, Log_File | Dashboard_Run_Dir (HTML) |
| 20 | `:Step_20_Clean_Remaining_Empty_Folders` | Dernier nettoyage des dossiers vides après déplacements. | — | Deleted_Count_Dir |

### 8.3 Sous-routines Batch — Opérations atomiques et utilitaires

| Sous-routine | Rôle |
| :--- | :--- |
| `:For_Each_File` / `:For_Each_Folder` | Itérateurs génériques sur les index construits par Build_*_List. |
| `:Op_Quarantine` | Déplace atomiquement vers Quarantine_Run_Dir en préservant l'arborescence relative. |
| `:Op_Delete` / `:Op_Delete_Empty_Folder` | Suppression définitive (profil Real uniquement). |
| `:Clean_Name` / `:Collapse_Spaces` / `:Resolve_Collision` | Pipeline de normalisation de noms et gestion des collisions. |
| `:Check_Integrity` / `:Read_Header` / `:Check_Txt_File` / `:Check_Pdf_File` / `:Check_Mp4_File` / `:Check_Zip_File` | Contrôles d'intégrité par type de fichier. |
| `:Run_Unwanted_List` / `:Build_Name_Index` / `:Unwanted_Plain` / `:Unwanted_Wild` | Moteur de matching des listes UnWanted (exact + jokers). |
| `:Check_Version_Change` / `:Save_Script_Version` | Gate de version pour les étapes 16-19. |
| `:Ensure_Directories` / `:Prepare_Run_Directories` / `:Setup_Logger` | Création de l'arborescence de run et du journal. |
| `:Run_Purge_Policies` / `:Purge_Dirs` / `:Purge_Logs` | Application des politiques de rétention. |
| `:Generate_Kpi_Dashboard` / `:Generate_Timestamp_Dashboard` / `:Generate_Dashboard_Index` | Génération des pages HTML de tableaux de bord. |
| `:Add_Word_Trusted_Location` / `:Find_Free_Word_Location` | Configuration registre pour Word (étape 17). |

### 8.3 bis Nouvelles sous-routines Batch
| Sous-routine | Rôle |
|:--|:--|
| `:Handle_Long_Folder` | Journalise et traite un dossier à chemin long |
| `:Quarantine_Long_Folder` | Déplace le dossier vers `_Long_Paths` |
| `:Quarantine_Long_Failed` | Compte un échec de déplacement |
| `:Validate_Long_Path_Options` | Valide les options de chemin long |
| `:Long_Path_Invalid` | Signale une option invalide |
| `:Generate_Catalog` | Contrôle la présence du générateur de catalogue |
| `:Generate_Catalog_Run` | Exécute et valide le catalogue |
| `:Step_17_Failure` | Compte une erreur de l'étape 17 |

### 8.4 Sous-routines VBScript — Génération du modèle (`Create_Repo_eBibliotheque.vbs`)

Le script crée un petit dépôt Enterprise Architect (packages, éléments UML/ArchiMate, connecteurs de traçabilité, diagrammes) sans jamais écraser un fichier `.eap` existant. Options CLI : `/Model:"chemin.eap"`, `/Debug`. Codes de retour alignés avec le Batch.

### 8.5 Sous-routines VBScript — Génération documentaire (`Create_Doc_eBibliotheque.vbs`)

Le script pilote Microsoft Word via COM pour produire la documentation fonctionnelle et technique à partir de modèles. Utilise les emplacements de confiance configurés par `:Add_Word_Trusted_Location`.

---

### 8.6 Modèle UML/ArchiMate généré par `Create_Repo_eBibliotheque.vbs`
Deux paquetages, 11 éléments, 9 connecteurs (8 de traçabilité), 3 diagrammes : `Cas_Utilisation`, `Classes`, `Vue_ArchiMate`.

```mermaid
flowchart LR
  Client -- Association --- UC[Passer_Commande]
  UC -- Realisation --> E1[EX-001 Saisir une commande]
  P[Traiter_Commande] -- Realisation --> E1
  T1[Test_Saisie_Commande] -- verify --> E1
  S[Service_Commandes] -- Serving --> P
  N[Serveur_Applicatif] -- Serving --> S
  C[Commande] -- trace --> S
  A[Service_Archivage] -- Realisation --> E2[EX-002 Archiver les commandes]
  T2[Test_Archivage_Commandes] -- verify --> E2
```

L'association acteur / cas d'utilisation n'est pas un lien de traçabilité : elle est journalisée en INFO. Tout autre lien non reconnu et toute exigence non couverte sont signalés en WARN avec leur identifiant.

Paquetages des rapports : variables `Pkg_Functional` (défaut `Exigences_Et_Metier`) et `Pkg_Technical` (défaut `Architecture`), nom ou GUID. `Create_Doc` refuse de démarrer (code 20) si un paquetage manque, sauf `/Allow_Full_Model`. Pour un modèle qui n'a pas ces paquetages, définir les variables avant le lancement.

## 9. Algorithmes et mécanismes internes

### 9.1 Parcours ascendant des dossiers (étapes 02, 08, 20)
1. Énumérer les dossiers avec `DIR /AD /B /S`.
2. Exclure ceux de `Util\ExcludedFolders.txt`.
3. Trier en ordre inverse (`SORT /R`) pour traiter les enfants avant les parents.

### 9.2 Filtrage des éléments indésirables (étapes 04 et 05)
Les règles de `FilesUnWanted.txt` et `BannedDocuments.txt` sont fusionnées, puis séparées en noms simples et en motifs (`*`, `?`). Le préfixe `LOG:` signale l'élément sans le déplacer.

### 9.3 Contrôle de version (étapes 16 à 19)
```text
SI Version_File absent OU contenu différent de Script_Version ALORS
    exécuter les étapes 16, 17, 18 et 19
    SI Profile = Real ET aucune étape en échec ALORS mémoriser Script_Version
SINON
    journaliser « Pas de changement de version » pour chaque étape ignorée
```
Attention : l'étape 18 est ignorée elle aussi ; les fichiers retenus restent alors dans le dossier source.

### 9.4 Dossier de travail court
Au-delà de `Max_Scratch_Path_Len` (180 caractères), `File_System_Run_Dir` est remplacé par un dossier sous `%TEMP%` (`:Select_Scratch_Dir`), supprimé en fin d'exécution.

### 9.5 Journalisation sûre
`:Log` utilise l'expansion retardée pour écrire sans erreur les noms contenant `& | < > ( )`.

### 9.6 Bilan de l'étape 07 (renommage des dossiers)
Analyse statique, sans mesure à l'exécution.

| Coût | Cause | Optimisation proposée |
|:--|:--|:--|
| `CALL :Label` répétés | CMD relit le script pour trouver chaque étiquette ; le fichier est volumineux | Déplacer le traitement dans un script dédié de petite taille |
| Tous les dossiers passent par `:Clean_Name` | Aucun préfiltrage | Présélectionner les noms à corriger avant tout `CALL` |
| Dossiers préfixés `~` | Comparaison avec chaque dossier voisin, avec `DIR` et `FIND` | Calculer la signature (nombre, tailles) une fois par dossier |
| Liste complète avec `DIR /S` puis `SORT /R` | Nécessaire pour traiter les enfants avant les parents | À conserver |

Refactorisation : une routine commune à l'étape 06 et à l'étape 07 pour la préparation du nom. Pour un gain important, réécrire l'étape en VBScript (un seul processus). Mesurer avant et après sur la même copie de données avec `/SIMULATION`.

## 10. Observabilité, journaux et codes de sortie

Journal : `Log\eBibliotheque_Log_YYYY-MM-DD_HH-MM-SS.log`. Format : `[Profil] [Step NN : Titre] [SEVERITE] message`. Les lignes relayées de l'étape 17 suivent le même format (voir 10.1). Chaque ligne est précédée de l'horodatage `YYYY-MM-DD_HH-MM-SS`.

| Code | Signification | Action recommandée |
|:--|:--|:--|
| 0 | Succès | Aucune |
| 1 | Paramètre ou dossier invalide | Consulter `eBibliotheque.bat /?` |
| 2 | Journal impossible | Vérifier les droits sur `Log` |
| 3 | Dossier d'exécution impossible | Vérifier l'espace disque et les droits |
| 4 | Erreurs journalisées | Lire le journal |

### 10.1 Format harmonisé de l'étape 17
```text
[Profil] [Step 17 : Generate documentation with Enterprise Architect] [NIVEAU] [Libellé] détail
```
`NIVEAU` vaut INFO, WARN, ERROR ou DEBUG. L'horodatage de chaque message VBScript est conservé dans `Export_Journal_Repo_And_Doc_*.log`. La sortie console de CSCRIPT est masquée ; le détail est affiché après la fin de CSCRIPT par `:Relay_Journal_To_Log`.

### 10.2 Sévérité, filtrage et champs d'anomalie
Chaque ligne du journal principal suit `[Profil] [Step NN : Titre] [INFO|WARN|ERROR|DEBUG] message` (le titre d'étape est absent hors étape). Les journaux EA suivent `horodatage [SEVERITE] [Libellé] détail`.

| Recherche | Commande |
|:--|:--|
| Erreurs | `FINDSTR /C:"[ERROR]" Log\*.log` |
| Avertissements | `FINDSTR /C:"[WARN]" Log\*.log` |
| Cause, impact, gravité | `FINDSTR /C:"cause=" /C:"impact=" /C:"level=" Log\*.log` |

Les champs `cause=`, `impact=` et `level=` sont présents sur les anomalies de couverture, de traçabilité, de catalogue et de dossier long. Les exceptions VBScript portent le texte `error <numéro>`, les incohérences de configuration le texte `Configuration :`. Seule la durée de l'étape 11 est mesurée (`[PERF]`).

### 10.3 Champs d'anomalie et rapport CSV de l'étape 11

Chaque ligne `[WARN]` ou `[ERROR]` du journal principal est enrichie par `:Classify_Log` : `[CAT:<catégorie>] [GRAVITY:<gravité>]` en tête, puis ` | ROOT_CAUSE: … | IMPACT: …` en fin de ligne.

| Champ | Valeurs |
| :--- | :--- |
| `CAT` | `CONFIG`, `PERF`, `EXCEPTION`, `DATA`, `GENERAL` |
| `GRAVITY` | `CRITICAL` (ERROR), `MAJOR` (quarantaine), `MINOR` |

Exemple réel : `[WARN] [CAT:DATA] [GRAVITY:MAJOR] [QUARANTINED: DUPLICATE FILE] <chemin> | ROOT_CAUSE: regle de rejet appliquee a l element | IMPACT: element absent de la bibliotheque`.

L'étape 11 écrit en plus `Integrity_Report.csv` (colonnes `STATUS,TYPE,REASON,PATH` ; statuts `QUARANTINED`, `WOULD_QUARANTINE`, `UNVERIFIED`, `SKIPPED_SIZE`, `TOOL_MISSING`) et journalise sa durée : `[INFO] [PERF] Step 11 duration: <n> s (mode <mode>)`.

## 11. Stratégie d'assurance qualité et suites de tests

### 11.1 Cartographie des scripts de test

| Fichier | Rôle | Emplacement |
| :--- | :--- | :--- |
| `Run_All_Tests.bat` | Orchestrateur global (suite complète de chaque projet + smoke test `/?`) | Racine du projet |
| `TestSuiteDetaillede<Projet>.bat` → `TestSuiteDetailledeBibliotheque.bat` | Suite maître : lancée par l'étape 16 et par `/TEST` | `Test\eBibliotheque\` |
| `UnitTestingeBibliotheque.bat` | Tests unitaires CLI (options, codes de sortie, validation des paramètres) | `Test\eBibliotheque\` |
| `IntegrationTestingeBibliotheque.bat` | Tests d'intégration (pipeline isolé, dépendances, Real/Simulation) | `Test\eBibliotheque\` |
| `RegressionTestingeBibliotheque.bat` | Non-régression (aide stable, absence de PowerShell, labels critiques) | `Test\eBibliotheque\` |
| `UsabilityTestingeBibliotheque.bat` | Utilisabilité (aide, chemins avec espaces, préfixes personnalisés) | `Test\eBibliotheque\` |
| `IntegrityTestingeBibliotheque.bat` | Intégrité (étape 11) : fixtures TXT/PDF/MP4/ZIP sains et corrompus, simulation | `Test\eBibliotheque\` |
| `CheckVersionChangeeBibliotheque.bat` | Gate de version (étapes 16 à 19) | `Test\eBibliotheque\` |

**Cible testée :** `Root_Dir\eBibliotheque.bat`. **Convention :** Batch pur, aucun PowerShell, horodatage `YYYY-MM-DD_HH-MM-SS`.

### 11.2 Chaîne d'exécution

```text
Run_All_Tests.bat
    ├── pour chaque projet de Project_List (aujourd'hui : eBibliotheque)
    │       ├── Test\eBibliotheque\TestSuiteDetailledeBibliotheque.bat
    │       │       ├── Unit, Integration, Regression, Usability
    │       │       └── Integrity, CheckVersionChange
    │       └── smoke : eBibliotheque.bat /?
    └── bilan console

Depuis eBibliotheque.bat (étape 16, gate de version, /REAL) :
    génère Unit/Integration/Regression/Usability dans Generate_Run_Dir
    → exécute TestSuiteDetaillede<Projet>.bat /ROOT:<Root_Dir>
      (variable eBibliotheque_Testing=1 : pas de récursion)
    → lit Result\<Projet>\Result*.txt (premier [FAIL] = suite en échec)
    → écrit Log\Summary_Result_Test_File_<Log_Prefix><Run_Timestamp>.log
```

### 11.3 Fichiers de résultats et localisation

| Fichier généré | Produit par | Contenu |
| :--- | :--- | :--- |
| `ResultTestSuiteDetailledeBibliotheque.txt` | Suite maître | Synthèse de la suite complète (console copiée dans le rapport de l'étape 16) |
| `ResultUnitTestingeBibliotheque.txt`, `ResultIntegrationTestingeBibliotheque.txt`, `ResultRegressionTestingeBibliotheque.txt`, `ResultUsabilityTestingeBibliotheque.txt`, `ResultIntegrityTestingeBibliotheque.txt` | Suites correspondantes | Lignes `[PASS]` / `[FAIL]` |
| `ResultCheckVersionChangeeBibliotheque.txt` | Suite gate de version | Lignes `[PASS]` / `[FAIL]` |
| `Summary_Result_Test_File_<Log_Prefix><Run_Timestamp>.log` | Étape 16 | Rapport consolidé (dossier `Log\`) |

Les dossiers des suites sont horodatés sans suffixe numérique (`<Projet>_UNIT_<horodate>`, `_INTEGRATION_`, `_REGRESSION_`, `_USABILITY_`, `_INTEGRITY_`, `_SUITE_`, `_GENERATE_`) et destinés au diagnostic.

### 11.4 Contenu fonctionnel des suites

| Suite | Contrôles principaux |
| :--- | :--- |
| **Unit** | Aide `/?` ; options inconnues ; conflits de profils ; `/ROOT` invalide ; source manquante ; rétentions, préfixes, dates de purge invalides ; casse des options |
| **Integration** | Arborescence isolée ; fichiers conservés / bannis / indésirables / doublons ; `/SIMULATION` puis `/REAL` |
| **Regression** | Stabilité de l'aide ; absence de `powershell` / `pwsh` ; présence des labels et constantes critiques |
| **Usability** | Sections d'aide ; message d'erreur + usage ; chemins avec espaces ; `/QUIET` ; dossiers et préfixes personnalisés |
| **Integrity** | Fixtures binaires (`ok.mp4` avec `moov`+`mdat`, `no_moov.mp4`, `no_eocd.zip`) ; modes STRUCT, HEADER, FULL, OFF ; isolation `/ROOT` des simulations |
| **CheckVersionChange** | Gate de version des étapes 16 à 19 (message `Pas de changement de version X donc pas d'exécution de l'étape N`) |

### 11.5 Options CLI et codes de sortie

Les suites sont appelées par l'étape 16 avec `/ROOT:<Root_Dir>`. Les autres options (`/QUIET`, `/?`, …) sont décrites par `/?` de chaque suite (non vérifiées ici : les suites ne sont pas jointes à cette mise à jour). Codes de sortie : `0` = succès ; différent de `0` = au moins un échec (l'étape 16 journalise alors `[ERROR Test suite failed]`).

### 11.6 Arborescence synthétique

```text
Root_Dir\
├── eBibliotheque.bat
├── Run_All_Tests.bat
├── Test\eBibliotheque\   (suites ci-dessus)
├── Result\eBibliotheque\ (Result*.txt)
├── Log\Summary_Result_Test_File_*.log
├── Generate\…            (tests générés, étape 16 ; copiés en Test\eBibliotheque\generated à l'étape 18)
└── Temp\eBibliotheque_Temp_<horodate>\…   (workspaces isolés + *.out)
```

---

## 12. Gouvernance, sécurité et maintenance

- Les éléments rejetés sont déplacés en quarantaine. Exception : les fichiers et dossiers **vides** sont supprimés définitivement (étape 02) ; lancer `/SIMULATION` avant tout premier traitement.
- Toute modification fonctionnelle incrémente `Script_Version` et met à jour ce document.
- Les commandes restent en majuscules, les identifiants en Pascal_Snake_Case, sans PowerShell.

### 12.1 Alignement avec les normes et limites
| Référence | Sujet | Sections |
|:--|:--|:--|
| ISO/IEC/IEEE 29148 | Exigences et périmètre | 1 |
| ISO/IEC/IEEE 42010 | Description d'architecture | 2, 14 |
| ISO/IEC/IEEE 26514 | Information destinée aux utilisateurs | 4, 10 |
| ISO/IEC/IEEE 29119 | Tests logiciels | 11 |

Il s'agit d'une correspondance indicative, non d'une certification. Les suites de tests doivent être exécutées sous Windows pour valider cette révision.

## 13. Journal des modifications

| Date | Version | Description |
|:--|:--|:--|
| 2026-12-19 | `1.0` | Mise à jour par rapport à `eBibliotheque.bat` : bannière détaillée (fonctionnalités, options CLI, variables, codes de sortie, journaux) ; section 4.2 complète (modes, dossiers, préfixes, rétention, purge, chemins longs, `/INTEGRITY`) ; étapes 03, 05, 06, 11, 16, 17 ; sections 7.5 et 7.6 ; section 10.3 (CAT, GRAVITY, CSV) ; section 11 (suites Integrity et CheckVersionChange, suite maître `TestSuiteDetailled`) ; annexes B, C, D régénérées depuis les en-têtes du script ; correction du `~` initial non retiré à l'étape 06 (`:Split_Chars`) et de l'attente des workers de l'étape 11 (`:Wait_For_Tool_Workers`). |
| 2026-12-16 | `1.0` | Catalogue réécrit en VBScript et contrôlé ; paquetages EA explicites ; exigence EX-002 couverte ; dossiers longs en quarantaine ; sévérité sur chaque ligne ; options `/MAXPATHLEN:` et `/LONGPATHACTION:` ; INI harmonisé. Non testé sous Windows. |
| 2026-12-16 | `1.0` | Harmonisation et corrections : journaux de l'étape 17 ; en-têtes des sous-routines ; `Run_All_Tests.bat` (variables non initialisées, option `/?`) ; `Generate_Catalog_eBibliotheque.bat` (option `/MODEL`, racine par défaut) ; nom du fichier de version. |
| 2026-12-14 | 1.0 | Référence : pipeline de 20 étapes, contrôle de version des étapes 16 à 19, 5 suites de tests. |
| 2026-12-15 | 1.0 | Profil Simulation pour les étapes 16 à 18 ; dossier de travail court ; copie des tests dans `Test\eBibliotheque\generated` ; état des suites lu dans `Result` ; correction de `dashboard-KPI.html` et `dashboard-timestamp.html` ; relais du journal de l'étape 17 ; option `/TEMPPREFIX:` ; catalogue des diagrammes UML. |

---

# 🇬🇧 ENGLISH VERSION

## Table of Contents (English)

1. [Project Overview and Business Objectives](#1-project-overview-and-business-objectives)
2. [Software Engineering Context and System Architecture](#2-software-engineering-context-and-system-architecture)
3. [Environment, Prerequisites, and Technology Stack](#3-environment-prerequisites-and-technology-stack)
4. [Installation, Deployment, and Command-Line Guide (CLI)](#4-installation-deployment-and-command-line-guide-cli)
5. [Detailed 20-Step Pipeline Specification](#5-detailed-20-step-pipeline-specification)
6. [Comprehensive Repository Artifact Inventory](#6-comprehensive-repository-artifact-inventory)
7. [Global Constants and Variables Dictionary](#7-global-constants-and-variables-dictionary)
8. [Detailed Subroutine Catalog (Batch & VBScript)](#8-detailed-subroutine-catalog-batch--vbscript)
9. [Core Algorithms and Internal Mechanisms](#9-core-algorithms-and-internal-mechanisms)
10. [Observability, Logging, and Exit Codes](#10-observability-logging-and-exit-codes)
11. [Quality Assurance Strategy and Test Suites](#11-quality-assurance-strategy-and-test-suites)
12. [Governance, Security, and Maintenance Policy](#12-governance-security-and-maintenance-policy)
13. [Changelog](#13-changelog)
- [Appendix D — Detailed documentation of `eBibliotheque.bat` (French)](#annexe-d)

---

## 1. Project Overview and Business Objectives

### 1.1 Definition and Scope

**eBibliotheque** is an automated ingestion, sanitization, normalization, deduplication, and archival pipeline for digital library assets (PDF documents, plain text files, MP4 videos, ZIP archives, etc.). Engineered to operate in strict Windows environments without PowerShell dependencies, it combines the reliability of the native command interpreter (`cmd.exe`) with COM automation via **VBScript** to drive **Sparx Enterprise Architect (EA)** and **Microsoft Word**.

### 1.2 Business and Technical Objectives

| Domain | Objective | Added Value |
| :--- | :--- | :--- |
| **Sanitization** | Remove empty files/folders and isolate locked directories. | Reduces file-system noise and prevents I/O deadlocks. |
| **Security & Hygiene** | Quarantine banned extensions and unwanted files/folders. | Protects against junk files, malicious shortcuts, and unsupported formats. |
| **Integrity** | Perform structural integrity checks on files (TXT, MP4, PDF, ZIP). | Ensures only valid, uncorrupted media enter the target repository. |
| **Normalization** | Sanitize filenames (special characters, `~` prefixes, collision resolution). | Guarantees cross-platform compatibility and prevents path/encoding errors. |
| **Deduplication** | Detect and isolate duplicate folders and files by content. | Optimizes storage utilization and enforces resource uniqueness. |
| **Governance & UML** | Automatically generate an `.eap` repository and Word/CSV/PNG architecture deliverables. | Provides end-to-end traceability across requirements, components, and quality metrics. |
| **Quality Assurance** | Dynamically generate and execute external test suites. | Ensures continuous regression protection and script integrity. |
| **BI & Monitoring** | Generate static HTML dashboards (global KPIs and per-step reports). | Delivers immediate visibility for operators and stakeholders with zero web-server overhead. |

### 1.3 Out of Scope (Non-Goals)

* **Zero PowerShell Dependency**: All orchestration relies strictly on MS-DOS Batch and Windows Script Host (`cscript.exe`).
* **No Interactive GUI**: Aside from transient COM automation windows (Office/EA) and viewing generated static HTML reports.
* **Protection Against Accidental Deletion**: No destructive file-system mutations occur outside the explicit `/REAL` execution profile.

---

## 2. Software Engineering Context and System Architecture

### 2.1 Architectural Decisions and Coding Standards

| Aspect | Technical Specification |
| :--- | :--- |
| **Paradigm** | Sequential pipeline architecture (Batch Processing) orchestrated via label calls (`CALL :Label`). |
| **Languages & Formats** | Windows Batch (`.bat`), VBScript (`.vbs`), INI Configuration (`.ini`), Plain Text (`.txt`), HTML5/CSS3. |
| **Naming Convention** | Strict `Pascal_Snake_Case` for all labels, variables, and constants (e.g., `Work_Run_Dir`). |
| **Batch Syntax** | Native MS-DOS keywords and commands consistently written in **UPPERCASE** (`SET`, `CALL`, `IF`, `FOR`). |
| **Encoding** | UTF-8 (`CHCP 65001`) enforced at initialization to support accented and international characters. |
| **Call Stack Safety** | Exclusive use of `CALL :Routine` for cross-routine invocations to preserve the return stack. |
| **Fault Tolerance** | Step-level isolation: non-fatal errors are logged and counted without halting the overall pipeline. |

### 2.2 Logical Architecture and Data Flow

```text
+-----------------------------------------------------------------------------------+
|                                eBibliotheque.bat                                  |
+-----------------------------------------------------------------------------------+
| 1. :Initialize         -> Define constants, relative paths, parse CLI arguments   |
| 2. :Main               -> Validate source, create timestamped runtime directories |
| 3. :Setup_Logger       -> Initialize timestamped UTF-8 log file                   |
| 4. :Run_All_Steps      -> Sequential orchestration of all 20 steps                |
|    ├── [Steps 01-15]   -> Cleanup, Quarantine, Renaming, Deduplication, Auditing  |
|    ├── [Version Gate]  -> Check eBibliotheque_Last_Version.txt                    |
|    │   ├── [Step 16]   -> Generate & run external test suites                     |
|    │   ├── [Step 17]   -> COM Automation: Create_Repo (.eap) & Create_Doc (.docx) |
|    │   ├── [Step 18]   -> Publish to Library, EA Outputs, Tests, and Results      |
|    │   └── [Step 19]   -> Generate HTML dashboards (KPI & individual step pages)  |
|    └── [Step 20]       -> Final cleanup of remaining empty directories            |
| 5. :Save_Script_Version & :Show_Summary -> Close run, persist version, KPI summary|
+-----------------------------------------------------------------------------------+
```

### 2.3 Runtime Directory Topology

All paths are dynamically resolved relative to `Root_Dir` (no hardcoded absolute paths):

| Variable | Typical Relative Path | Functional Role |
| :--- | :--- | :--- |
| `Source_Dir` | `%Root_Dir%\Download` | Landing zone containing raw input files to be processed. |
| `Library_Run_Dir` | `%Root_Dir%\Bibliotheque\<Timestamp>` | Target repository receiving validated and normalized assets. |
| `Work_Run_Dir` | `%Root_Dir%\Temp\eBibliotheque_Temp_<Timestamp>` | Isolated sandbox workspace subdivided into technical staging folders. |
| `File_System_Run_Dir` | `%Work_Run_Dir%\File_System` | Stores intermediate file/folder indexing lists (`DIR`, tokens, hashes). |
| `Repo_Run_Dir` | `%Work_Run_Dir%\Repository` | Temporary staging directory for the generated Sparx EA model (`.eap`). |
| `Doc_Run_Dir` | `%Work_Run_Dir%\Documentation` | Staging directory for Word, CSV, RTF, and PNG diagram deliverables. |
| `Dashboard_Run_Dir` | `%Work_Run_Dir%\Dashboard` | Staging area for building HTML dashboard pages prior to publication. |
| `Test_Run_Dir` | `%Work_Run_Dir%\Test` | Directory housing dynamically generated external test scripts. |
| `Result_Run_Dir` | `%Work_Run_Dir%\Result` | Execution logs and raw output reports from test suites. |
| `Quarantine_Run_Dir` | `%Root_Dir%\Quarantine\<Timestamp>` | Isolated retention zone for rejected items (ensuring auditability and recovery). |
| `Log_Dir` | `%Root_Dir%\Log` | Centralized repository for run execution logs (`eBibliotheque_Log_*.log`). |
| `Util_Dir` | `%Root_Dir%\Util` | External business rules repository (allow/block lists, character mappings). |

---

## 3. Environment, Prerequisites, and Technology Stack

### 3.1 Hardware and Software Prerequisites Matrix

| Component | Version / Specification | Criticality | Technical Justification |
| :--- | :--- | :--- | :--- |
| **Operating System** | Windows 10 / 11 or Windows Server 2016+ | **Mandatory** | Native execution of `cmd.exe` with command extensions (`SETLOCAL EnableExtensions EnableDelayedExpansion`). |
| **WSH Script Engine** | `cscript.exe` (32-bit `SysWOW64` recommended) | **Mandatory (Step 17)** | Because Sparx EA's COM API is historically 32-bit, using `SysWOW64\cscript.exe` prevents `ActiveX component can't create object` errors. |
| **Sparx Enterprise Architect** | Version 13.5 to 16+ (Valid license) | **Mandatory (Step 17)** | Exposes the `EA.Repository` COM object for model generation and diagram/RTF export. |
| **Microsoft Word** | Office 2016 / 2019 / 365 (Desktop) | **Mandatory (Step 17)** | Exposes the `Word.Application` COM object for assembling the `.docx` technical report. |
| **System Permissions** | Read/Write/Delete on `Root_Dir` | **Mandatory** | Creating timestamped folders, moving files, and updating HKCU registry keys (Word Trusted Locations). |

### 3.2 Native System Utilities Leveraged

* `DIR`: High-performance recursive directory tree enumeration.
* `FINDSTR`: Regular expression filtering and pattern matching across index lists.
* `SORT`: Reverse lexicographical sorting (`/R`) enabling safe bottom-up directory processing.
* `FC` / `CERTUTIL`: Binary file comparison and cryptographic hashing (MD5/SHA256) for deduplication.
* `CHCP`: Switches the console code page to UTF-8 (`65001`).

---

## 4. Installation, Deployment, and Command-Line Guide (CLI)

### 4.1 Installation

1. Clone or deploy the complete project directory structure into a dedicated root folder (e.g., `D:\Data\workspace\RenameBooks`).
2. Verify the presence and integrity of all configuration files inside `%Root_Dir%\Util\`.
3. Ensure Sparx EA and Microsoft Word have been launched at least once under the executing user account (to initialize HKCU COM registration keys).

### 4.2 Command-Line Syntax (CLI)

```bat
eBibliotheque.bat [MODE] [OPTIONS]
```

Syntax `/option:value` (quotes when the value contains spaces); forced-purge options (`--purge-*`) take no value. Options are case-insensitive. An unknown option prints the help and exits with code `1`. Two different modes on the same line also give code `1`.

#### Modes (one at a time)

| Argument | Description | Behavior |
| :--- | :--- | :--- |
| `/REAL` | Production (default) | Runs the whole pipeline with actual file-system changes. |
| `/SIMULATION` | Simulation | Logs `[NOT APPLIED ...]` and changes nothing; `HEADER` integrity check by default. |
| `/AUDIT` | Rule review | Like `/SIMULATION`, to review the rules applied. |
| `/TEST` | Quality assurance | Delegates to `Test\<Project>\TestSuiteDetailled<Project>.bat`. |

#### Display and miscellaneous

| Argument | Description | Behavior |
| :--- | :--- | :--- |
| `/?` | Summary help | Prints the help (details: Appendix D) and exits with code `0`. |
| `/QUIET` | Silent mode | No console output; the log is still written. |
| `/REVIEW` | Post-run review | In `/REAL`, opens `dashboard-timestamp.html` and lists 10 files. |
| `/CP:<page>` | Code page | Default `65001`; the step 11 VBS (N1) requires `65001`, otherwise native CMD fallback. |

#### Folders (default: under `/ROOT`)

| Argument | Default folder | Role |
| :--- | :--- | :--- |
| `/ROOT:<path>` | script folder | Project root. |
| `/SOURCEDIR:<path>` | `Download` | Folder to process (never a drive root). |
| `/LIBRARYDIR:<path>` | `Bibliotheque` | Final library. |
| `/UTILDIR:<path>` | `Util` | Rule lists. |
| `/EADIR:<path>` / `/PROJECTEADIR:<path>` | `EA` / `EA\<Project>` | Enterprise Architect folder and project EA folder. |
| `/OUTPUTSDIR:<path>` | `<PROJECTEADIR>\outputs` | EA outputs. |
| `/TEMPDIR` `/LOGDIR` `/DASHBOARDDIR` `/QUARANTINEDIR` | `Temp` `Log` `Dashboard` `Quarantine` | Work, logs, dashboards, quarantine. |
| `/TESTDIR` `/GENERATEDIR` `/RESULTDIR` | `Test` `Generate` `Result` | Test suites, generated tests, results. |

#### Prefixes (default `<Project>_Xxx_`, non-empty, no `\` `/` `:`)

`/LIBRARYPREFIX` · `/LOGPREFIX` · `/TEMPPREFIX` · `/DASHBOARDPREFIX` · `/QUARANTINEPREFIX` · `/GENERATEPREFIX` · `/RESULTPREFIX`

#### Retention and purge

| Argument | Description | Behavior |
| :--- | :--- | :--- |
| `/LOGRETENTION` `/TEMPRETENTION` `/QUARANTINERETENTION` `/LIBRARYRETENTION` | Days (integer >= 0, default 90) | Age beyond which previous runs are purged. The library is never purged automatically. |
| `/PURGEMMDD:MMDD` | Start of the yearly purge window (default `0101`) | Automatic purges only happen inside the window. |
| `/PURGEEND:MMDD` | End of the window (default: start + 30 days, maximum 31) | |
| `--purge-log` `--purge-temp` `--purge-quarantine` | Forced purge | Erases previous runs whatever their age. |
| `--purge-library` | Forced library purge | **WARNING: erases the books already filed.** |

#### Long paths (steps 12 and 13)

| Argument | Description | Behavior |
| :--- | :--- | :--- |
| `/MAXPATHLEN:<n>` | Threshold, 100 to 32000 (default 255) | Invalid value: code `1`. |
| `/LONGPATHACTION:QUARANTINE\|REPORT` | Step 13 action (default `QUARANTINE`) | In `/REAL`, moves the topmost folder over the threshold to quarantine. |

#### Integrity (step 11)

| Argument | Checks | Default |
| :--- | :--- | :--- |
| `/INTEGRITY:STRUCT` | Header + start/end file structure (phase N1) | Outside simulation |
| `/INTEGRITY:HEADER` | Header signature only | In `/SIMULATION` |
| `/INTEGRITY:FULL` | STRUCT + `COPY /B` binary read + QPDF, FFPROBE, 7-Zip in parallel (phase N2) | — |
| `/INTEGRITY:OFF` | Step skipped (WARN) | — |

Step 11 details: `Analyse_Etape_11.md`. Environment variables: section 7.5.

#### Execution Examples

```bat
REM Standard production run
eBibliotheque.bat /REAL

REM Simulation with full integrity check and silent console
eBibliotheque.bat /SIMULATION /INTEGRITY:FULL /QUIET

REM Explicit root and source, long-path threshold at 200
eBibliotheque.bat /REAL /ROOT:D:\Data\workspace\RenameBooks /SOURCEDIR:"D:\Data\My books" /MAXPATHLEN:200

REM Yearly purge from 15 January to 15 February, 30-day log retention
eBibliotheque.bat /PURGEMMDD:0115 /PURGEEND:0215 /LOGRETENTION:30

REM Isolated test suite run
eBibliotheque.bat /TEST
```

#### Exit codes

`0` success · `1` invalid parameter or folder · `2` log impossible · `3` run folder impossible · `4` errors logged (section 10).

---

## 5. Detailed 20-Step Pipeline Specification

The pipeline is sequentially orchestrated by `:Run_All_Steps`. Each step initializes its execution context via `:Start_Step`.

| # | Step Identifier | Business Rules and Technical Operations |
| :--- | :--- | :--- |
| **01** | `Discard inaccessible folders` | Probes each subdirectory under `Source_Dir`. Any locked, corrupted, or ACL-restricted folder is isolated or excluded to prevent downstream failures. |
| **02** | `Clean empty files and folders` | Deletes zero-byte files (`0 bytes`) and empty directories using a bottom-up directory traversal. |
| **03** | `Discard banned extensions` | Quarantines any file whose extension matches `Ext_Banned_To_Delete` (`.vtt`, `.srt`, `.rst`, `.lnk`, `.azw3`, `.url`, `.epub`, `.mobi`, `.lst`, `.num`, `.pat`, `.tmp`).
| **04** | `Discard unwanted folders` | Matches folder names against patterns in `Util\FoldersUnWanted.txt`. Matches are moved to quarantine (or logged only if prefixed with `LOG:`). |
| **05** | `Discard unwanted files` | Merges `Util\FilesUnWanted.txt` and `Util\BannedDocuments.txt` to filter and quarantine unwanted files: exact patterns, wildcards `*` `?`, `LOG:` prefix = audit without quarantine.
| **06** | `Rename files` | Removes the characters of `Util\SpecialCharacters.txt` from the name (without extension), replaced by a space; `~` and `!` are handled by splitting the name (`:Split_Chars`), which removes a leading `~`; collapses spaces; removes a repeated extension (`x.pdf.pdf` → `x.pdf`); allowed extensions `.txt .mp4 .pdf .zip` (others: quarantine `EXTENSION NOT ALLOWED`); Office `~$` locks: quarantine; collision: same content = quarantine (`DUPLICATE FILE`), different content = `_N` suffix. A `~xxx` file with an identical neighbor in the same folder is quarantined.
| **07** | `Rename folders` | Applies identical syntactic normalization and collision-resolution rules to directory names. |
| **08** | `Clean empty folders` | Secondary cleanup pass removing directories left empty after quarantine actions in Steps 03–05. |
| **09** | `Discard duplicate folders` | Identifies directories with identical structure and contents, retains the canonical instance, and moves duplicates to quarantine. |
| **10** | `Discard duplicate files` | Detects strictly identical files (size and hash/binary comparison) and isolates duplicates in quarantine. |
| **11** | `Check file integrity` | Integrity check of `.txt`, `.mp4`, `.pdf`, `.zip` according to `/INTEGRITY`: **N1** (STRUCT or HEADER) by one single CSCRIPT process (`Check_File_Integrity_eBibliotheque.vbs`, native CMD fallback if the VBS is missing, fails, or the code page is not 65001); **N2** (FULL) = `COPY /B` binary read of files ≤ `Integrity_Max_Read_Mb`, then QPDF, FFPROBE, 7-Zip in parallel (`Integrity_Max_Workers`). Truncated, empty or corrupt file: quarantine; unreadable file or path ≥ 260 characters: kept with `[WARN]`. `Integrity_Report.csv` report and `[PERF]` counters. Details: `Analyse_Etape_11.md`.
| **12** | `List long file paths` | Audits full file paths exceeding `Max_Cmd_Path_Len` (`255` characters) to prevent Win32 API path-length errors. |
| **13** | `List long folder paths` | Lists folders over `Max_Cmd_Path_Len`. Depending on `/LONGPATHACTION`, quarantines (ROBOCOPY, short name) the topmost folder over the threshold; nothing moves outside `/REAL`. |
| **14** | `List files with underscore` | Produces an analytical inventory of filenames containing `_` for naming quality auditing. |
| **15** | `List folders with underscore` | Produces an analytical inventory of folder names containing `_`. |
| **16** | `External test files` | *(Subject to Version Gate; runs only with `/REAL`)* Generates the Unit, Integration, Regression, Usability suites, then runs `TestSuiteDetailled<Project>.bat`; reads the status of Unit, Integration, Regression, Usability, Integrity and CheckVersionChange in `Result\<Project>\`; writes `Log\Summary_Result_Test_File_<Log_Prefix><Run_Timestamp>.log`. `Run_Tests_In_Step_16=0`: generation only; suites are not relaunched in a nested run (`eBibliotheque_Testing`).
| **17** | `EA documentation` | *(Subject to Version Gate; runs only with `/REAL`)* Drives Sparx EA and Microsoft Word through VBScript (`Create_Repo_`, `Create_Doc_`) to generate the `.eap` repository, CSV matrices, PNG diagrams and the `.docx` report, then the UML catalog through `Generate_Catalog_<Project>.bat`. `Run_Step_17=0` disables the step; packages `Pkg_Functional` / `Pkg_Technical`.
| **18** | `Copy retained items` | *(Subject to Version Gate; runs only with `/REAL`)* Transfers validated assets to `Library_Run_Dir` and publishes EA deliverables, tests, and results to permanent output directories. |
| **19** | `Dashboards` | *(Subject to Version Gate; runs only with `/REAL`)* Generates HTML dashboards (`dashboard-KPI.html`, `dashboard-timestamp.html`, `index.html`, and `Step_01..20.html`). |
| **20** | `Clean remaining empty folders` | Final cleanup pass across the source tree after retained assets have been transferred to the target library. |

---

## 6. Comprehensive Repository Artifact Inventory

| Relative Path | Type | Role and Responsibilities |
| :--- | :--- | :--- |
| `eBibliotheque.bat` | Batch Script | Main 20-step pipeline orchestration engine. |
| `Run_All_Tests.bat` | Batch Script | Standalone test runner executing all project test suites. |
| `EA/eBibliotheque/Create_Repo_eBibliotheque.vbs` | VBS Script | Programmatically generates a complete Sparx EA UML/SysML model (Packages, Elements, Connectors, Diagrams). |
| `EA/eBibliotheque/Create_Doc_eBibliotheque.vbs` | VBS Script | Extracts metadata from `.eap`, generates CSV traceability matrices, exports PNG/RTF diagrams, and assembles the `.docx` Word report. |
| `EA/eBibliotheque/eBibliothequeMetadata.ini` | INI File | Defines EA generation parameters, Word chapter layout, and external dependencies verified by integration tests. |
| `Util/BannedDocuments.txt` | Configuration | List of banned document titles or patterns (used in Step 05). |
| `Util/FilesUnWanted.txt` | Configuration | System or junk file patterns to isolate (e.g., `Thumbs.db`, `desktop.ini`). |
| `Util/FoldersUnWanted.txt` | Configuration | Unwanted folder patterns (e.g., `__MACOSX`, `.git`, `node_modules`). |
| `Util/ExcludedFolders.txt` | Configuration | System or protected folders to skip during global directory indexing. |
| `Util/SpecialCharacters.txt` | Configuration | Mapping table and list of special characters to strip or replace during renaming (Steps 06–07). |
| `ReadMe.md` | Documentation | This bilingual technical reference document. |

---

## 7. Global Constants and Variables Dictionary

### 7.1 Configuration Constants (`eBibliotheque.bat`)

| Constant | Default Value | Type | Description |
| :--- | :--- | :--- | :--- |
| `Project_Name` | `eBibliotheque` | String | Canonical project name used for prefixing all artefacts. |
| `Script_Version` | `1.0` | Version | Current functional version controlling the Version Gate (steps 16-19). |
| `Total_Steps` | `20` | Integer | Total number of pipeline steps (used for `[NN/20]` formatting). |
| `Default_Code_Page` | `65001` | Integer | UTF-8 code page applied to the console and file redirections. |
| `Max_Cmd_Path_Len` | `255` | Integer | Warning threshold for Win32/CMD path length (steps 12-13). |
| `Ext_Banned_To_Delete` | `.vtt .srt .rst .lnk .azw3 .url .epub .mobi .lst .num .pat .tmp` | List | Extensions systematically quarantined at step 03. |
| `Ext_Allowed_To_Retain` | `.txt .mp4 .pdf .zip` | List | Extensions subject to deep integrity checks at step 11 and retained for the library. |
| `Default_Retention_Days` | `90` | Integer | Recommended retention period for logs, Temp, Quarantine and Library. |
| `Default_Purge_Mmdd` | `0101` | MMJJ string | Default start date of the annual purge window. |
| `Default_Prefix` | `eBibliotheque` | String | Base prefix for all timestamped folders and files. |

### 7.2 Prefixes and Folder Names (derived from Root_Dir)

| Variable | Typical Value | Description |
| :--- | :--- | :--- |
| `Library_Prefix` | `eBibliotheque_Bibliotheque_` | Prefix for timestamped library folders. |
| `Log_Prefix` | `eBibliotheque_Log_` | Prefix for log files. |
| `Temp_Prefix` | `eBibliotheque_Temp_` | Prefix for temporary run folders. |
| `Dashboard_Prefix` | `eBibliotheque_Dashboard_` | Prefix for dashboard folders. |
| `Quarantine_Prefix` | `eBibliotheque_Quarantine_` | Prefix for quarantine folders. |
| `Repo_Prefix` | `eBibliotheque_Repository_` | Prefix for generated EA repositories. |
| `Doc_Prefix` | `eBibliotheque_Documentation_` | Prefix for generated Word documentation. |
| `Test_Prefix` | `eBibliotheque_Test_` | Prefix for test result folders. |
| `Result_Prefix` | `eBibliotheque_Result_` | Prefix for consolidated result folders. |
| `Generate_Testing_Prefix` / `Unit_Testing_Prefix` / `Integration_Testing_Prefix` / `Regression_Testing_Prefix` / `Usability_Testing_Prefix` / `Integrity_Testing_Prefix` / `Test_Suite_Testing_Prefix` | `eBibliotheque_GENERATE_` … `eBibliotheque_SUITE_` | Prefixes of the time-stamped test-suite folders (section 7.6). |
| `Library_Name` / `Source_Name` / `Util_Name` / `EA_Name` / `Log_Name` / `Temp_Name` / `Dashboard_Name` / `Quarantine_Name` / `Test_Name` / `Result_Name` | `Bibliotheque` / `Download` / `Util` / `EA` / `Log` / `Temp` / `Dashboard` / `Quarantine` / `Test` / `Result` | Logical names of top-level folders. |

### 7.3 State Variables, KPI Counters and Execution Context

| Variable | Scope | Description |
| :--- | :--- | :--- |
| `Root_Dir` | Global | Absolute path of the folder containing eBibliotheque.bat (no hard-coded paths). |
| `Source_Dir` | Global | Landing zone for raw files (default: Root_Dir\Download). |
| `Library_Dir` / `Library_Run_Dir` | Global / Run | Target repository and timestamped publication folder for retained assets. |
| `Util_Dir` | Global | Location of configuration files (FoldersUnWanted.txt, etc.). |
| `EA_Dir` / `Project_EA_Dir` / `Outputs_Dir` | Global | Location of EA scripts and the outputs folder. |
| `Log_Dir` / `Log_File` | Global | Log folder and timestamped log file of the current run. |
| `Temp_Dir` / `Work_Run_Dir` / `File_System_Run_Dir` | Global / Run | Temporary work areas and file/folder indexes. |
| `Dashboard_Dir` / `Dashboard_Run_Dir` | Global / Run | Generated HTML dashboards. |
| `Quarantine_Dir` / `Quarantine_Run_Dir` | Global / Run | Isolation area for rejected items. |
| `Test_Dir` / `Result_Dir` / `Test_Run_Dir` / `Result_Run_Dir` | Global / Run | Test suites and consolidated results. |
| `Repo_Run_Dir` / `Doc_Run_Dir` / `Generate_Run_Dir` | Run | EA repository, Word documentation and generation artefacts. |
| `Run_Timestamp` | Global | Unique run timestamp in `YYYY-MM-DD_HH-MM-SS` format. |
| `Profile` | Global | Active execution mode (`Real`, `Simulation`, `Test`, `Audit`). |
| `Quiet_Mode` / `Review_Mode` | Global | CLI flags for silent output or post-processing review. |
| `Step_Tag` | Step | Formatted prefix injected into every log line. |
| `Item_Path` / `Item_Reason` / `Item_Ext` | Loop | Path, reason and extension of the item currently being processed. |
| `Quarantine_Count_Dir` / `Quarantine_Count_File` | KPI | Counters of quarantined folders and files. |
| `Deleted_Count_Dir` / `Deleted_Count_File` | KPI | Counters of deleted empty items. |
| `Renamed_Count` / `Moved_Count` | KPI | Number of renames and moves to the library. |
| `Error_Count_Dir` / `Error_Count_File` | KPI | Technical anomalies (exit code 4 if > 0). |
| `Gate_Failed` | Gate | Version-gate failure indicator (steps 16-19). |
| `Version_File` | Gate | Path to `eBibliotheque_Last_Version.txt`. |
| `Step_Name_01` … `Step_Name_20` | Global | Short titles of the 20 steps (used by Start_Step and dashboards). |
| `Library_Retention_Days` / `Log_Retention_Days` / `Temp_Retention_Days` / `Quarantine_Retention_Days` | Global | Configurable retention periods (default 90 days). |

### 7.4 Util\*.txt Configuration Files

| File | Format | Role |
| :--- | :--- | :--- |
| `FoldersUnWanted.txt` | One entry per line (names or `*` `?` patterns); `LOG:` prefix = audit only | List of folders to quarantine (step 04). |
| `FilesUnWanted.txt` | Same | List of files to quarantine (step 05). |
| `BannedDocuments.txt` | Same | Forbidden document patterns (step 05). |
| `SpecialCharacters.txt` | One character (or sequence) per line | Characters to remove or replace during name cleaning (steps 06-07). |
| `ExcludedFolders.txt` | One entry per line | Folders excluded from traversal (Build_File_List / Build_Folder_List). |
| `Generate_Catalog_eBibliotheque.bat` | Utility script | Automatic extraction of the subroutine catalog from `REM :` blocks in `eBibliotheque.bat`. Produces Markdown synchronisable with ReadMe sections 7 and 8. |
| `Generate_Catalog_eBibliotheque.vbs` | VBScript engine | Extracts `REM :` blocks and writes the UTF-8 Markdown catalog. Options: `/Source:`, `/Out:`, `/Version:`. Exit codes 0, 1, 2. |

---

### 7.5 Integrity variables (step 11)

Read from the environment when defined before launch (defaults set by `:Set_Integrity_Defaults`).

| Variable | Default | Role |
| :--- | :--- | :--- |
| `Integrity_Mode` | `STRUCT` (`HEADER` in simulation) | Set by `/INTEGRITY:`; `OFF` skips the step. |
| `Integrity_Exts` | `txt mp4 pdf zip` | Checked extensions. |
| `Integrity_Use_Qpdf` / `_Ffprobe` / `_7z` | `1` | `0` disables the matching tool. |
| `Integrity_Max_Load_Mb` | `700` (1 to 2047) | Maximum size loaded in memory by the VBS; above it, header only. |
| `Integrity_Max_Tool_Mb` | `500` (max 2047) | Maximum size for external tools (above: `[WARN] [PERF]`). |
| `Integrity_Max_Read_Mb` | `50` (max 2047) | Maximum size of the `COPY /B` binary read. |
| `Integrity_Slow_Seconds` | `60` | `[PERF]` slowness alert threshold per tool. |
| `Integrity_Max_Workers` | `NUMBER_OF_PROCESSORS` (1 to 4) | Number of parallel workers in phase N2. |
| `Integrity_Max_Wait_Ticks` | `600` (1 tick = 1 s) | Maximum wait for the workers. |
| `Integrity_Dry_Run` | `0` | `1` simulates the step 11 quarantine (`WOULD_QUARANTINE` in the CSV). |

The 2047 MB cap comes from the 32-bit arithmetic of `SET /A`; size comparisons use a 15-digit padded format (`:Compare_Size_Pad`).

### 7.6 Other environment variables read at launch

| Variable | Default | Role |
| :--- | :--- | :--- |
| `Default_Prefix` | project name | Base of every prefix. |
| `Library_Prefix`, `Log_Prefix`, `Temp_Prefix`, `Test_Prefix`, `File_System_Prefix`, `Dashboard_Prefix`, `Quarantine_Prefix`, `Repo_Prefix`, `Doc_Prefix`, `Result_Prefix` | `<Project>_Xxx_` | Prefixes that can be preset before launch. |
| `Generate_Testing_Prefix`, `Unit_Testing_Prefix`, `Integration_Testing_Prefix`, `Regression_Testing_Prefix`, `Usability_Testing_Prefix`, `Integrity_Testing_Prefix`, `Test_Suite_Testing_Prefix` | `<Project>_GENERATE_`, `_UNIT_`, `_INTEGRATION_`, `_REGRESSION_`, `_USABILITY_`, `_INTEGRITY_`, `_SUITE_` | Prefixes of the time-stamped test-suite folders (`/GENERATEPREFIX:` sets the first). |
| `Library_Retention_Days`, `Log_Retention_Days`, `Temp_Retention_Days`, `Quarantine_Retention_Days` | `90` | Also set by `/…RETENTION:`. |
| `Pkg_Functional` / `Pkg_Technical` | `Exigences_Et_Metier` / `Architecture` | EA package name or GUID for step 17. |
| `Run_Tests_In_Step_16` | `1` | `0`: generate the tests without running them. |
| `Run_Step_17` | (undefined) | `0` disables step 17 (WARN, step counted as a gate failure). |
| `eBibliotheque_Testing` | (internal) | Set while the suites run to forbid recursion. |

## 8. Detailed Subroutine Catalog (Batch & VBScript)

### 8.1 Batch Subroutines — Orchestration and Lifecycle

| Subroutine | Summary Role | Called by | Calls |
| :--- | :--- | :--- | :--- |
| `:Show_Help` | Displays the summary help (details: Appendix D). | Parse_Arguments, Help_Exit | — |
| `:Initialize` | Entry point: constants, paths, Step_Name_XX, CLI parse. | (GOTO) | Parse_Arguments |
| `:Parse_Arguments` | Parses one CLI option at a time. | Initialize, Next_Argument | Set_Profile, Help_Exit, Arguments_Done |
| `:Set_Profile` | Applies the mode (/REAL, /SIMULATION, /TEST, /AUDIT). | Parse_Arguments | Profile_Conflict |
| `:Main` | Main orchestration after argument validation. | Arguments_Done | Check_Source |
| `:Check_Source` | Prepares run, logger, directories, launches the pipeline. | Main | Ensure_Directories, Make_Timestamp, Setup_Logger, Prepare_Run_Directories, Run_All_Steps |
| `:Run_All_Steps` | Sequentially CALL :Step_01 … :Step_20 (no GOTO). | Check_Source | Step_01 … Step_20, Check_Version_Change, Save_Script_Version |
| `:Start_Step` | Logs the start of a step [NN/20]. | Each Step_XX | Log |
| `:Show_Summary` | Displays the final KPI summary. | Check_Source | Log |
| `:Make_Timestamp` | Produces `YYYY-MM-DD_HH-MM-SS`. | Check_Source, tests | Get_Current_Date |
| `:Get_Current_Date` / `:Date_Format` | Returns AAAAMMJJ independent of regional format. | Make_Timestamp, Run_Purge_Policies | — |

### 8.2 Exhaustive Catalog of the 20 Pipeline Steps

| Step | Subroutine | Detailed Description | Main Inputs | Outputs / KPIs |
| :--- | :--- | :--- | :--- | :--- |
| 01 | `:Step_01_Discard_Inaccessible_Folders` | Recursively walks Source_Dir; quarantines any inaccessible or locked folder (PUSHD fails). | Source_Dir, Item_Path | Quarantine_Count_Dir, Item_Reason |
| 02 | `:Step_02_Clean_Empty_Items` | Deletes zero-byte files then empty folders. | Source_Dir | Deleted_Count_File, Deleted_Count_Dir |
| 03 | `:Step_03_Discard_Banned_Extensions` | Quarantines extensions listed in Ext_Banned_To_Delete. | Ext_Banned_To_Delete | Quarantine_Count_File |
| 04 | `:Step_04_Discard_Unwanted_Folders` | Quarantines folders listed in FoldersUnWanted.txt (exact / wildcards / LOG:). | Util\FoldersUnWanted.txt | Quarantine_Count_Dir |
| 05 | `:Step_05_Discard_Unwanted_Files` | Quarantines files listed in FilesUnWanted.txt + BannedDocuments.txt. | Util\FilesUnWanted.txt, BannedDocuments.txt | Quarantine_Count_File |
| 06 | `:Step_06_Rename_Files` | Name cleaning (SpecialCharacters, spaces, ~), collision resolution, extension normalisation. | SpecialCharacters.txt | Renamed_Count |
| 07 | `:Step_07_Rename_Folders` | Same cleaning logic applied to folders (depth-descending). | SpecialCharacters.txt | Renamed_Count |
| 08 | `:Step_08_Clean_Empty_Folders` | Second pass deleting folders that became empty after renames. | — | Deleted_Count_Dir |
| 09 | `:Step_09_Discard_Duplicate_Folders` | Structure-duplicate detection (recursive signature); keeps the first occurrence. | — | Quarantine_Count_Dir |
| 10 | `:Step_10_Discard_Duplicate_Files` | Content-duplicate detection (size grouping + binary comparison). | — | Quarantine_Count_File |
| 11 | `:Step_11_Check_File_Integrity` | Signature + external tool checks (TXT/PDF/MP4/ZIP); quarantine if corrupt. | Ext_Allowed_To_Retain | Error_Count_File |
| 12 | `:Step_12_List_Long_File_Paths` | Logs files whose path exceeds 255 characters (alert only). | Max_Cmd_Path_Len | Log_Msg |
| 13 | `:Step_13_List_Long_Folder_Paths` | Logs folders whose path exceeds 255 characters. | Max_Cmd_Path_Len | Log_Msg |
| 14 | `:Step_14_List_Files_With_Underscore` | Lists files containing `_` (naming-quality indicator). | — | Log_Msg |
| 15 | `:Step_15_List_Folders_With_Underscore` | Lists folders containing `_`. | — | Log_Msg |
| 16 | `:Step_16_Generation_And_Updating_External_Test_Files` | Version gate: regenerates + runs Unit/Integration/Regression/Usability + report. | eBibliothequeMetadata.ini, Version_File | Summary_Result_Test_File_*.log, suite statuses |
| 17 | `:Step_17_Generate_Documentation_With_Enterprise_Architect` | Version gate (Real): CSCRIPT Create_Repo + Create_Doc (.eap model + Word). At end of step: validated catalog (exit code, existence, size); a failure counts an error and prevents saving the version. | Create_Repo_*.vbs, Create_Doc_*.vbs, Generate_Catalog_eBibliotheque.bat | Model_File, Journal_File, Doc_Outputs_Dir, Markdown catalog |
| 18 | `:Step_18_Copy_Retained_Items` | Version gate: moves retained files to Library_Run_Dir + copies EA/Doc/Test deliverables. | — | Moved_Count, Library_Run_Dir |
| 19 | `:Step_19_Generate_And_Update_All_Dashboards` | Version gate (Real): generates index.html, KPI, timestamp, per-step pages. | KPI counters, Log_File | Dashboard_Run_Dir (HTML) |
| 20 | `:Step_20_Clean_Remaining_Empty_Folders` | Final cleanup of folders left empty after moves. | — | Deleted_Count_Dir |

### 8.3 Batch Subroutines — Atomic Operations and Utilities

| Subroutine | Role |
| :--- | :--- |
| `:For_Each_File` / `:For_Each_Folder` | Generic iterators over indexes built by Build_*_List. |
| `:Op_Quarantine` | Atomically moves to Quarantine_Run_Dir while preserving relative hierarchy. |
| `:Op_Delete` / `:Op_Delete_Empty_Folder` | Permanent deletion (Real profile only). |
| `:Clean_Name` / `:Collapse_Spaces` / `:Resolve_Collision` | Name-normalisation pipeline and collision handling. |
| `:Check_Integrity` / `:Read_Header` / `:Check_Txt_File` / `:Check_Pdf_File` / `:Check_Mp4_File` / `:Check_Zip_File` | Per-type integrity checks. |
| `:Run_Unwanted_List` / `:Build_Name_Index` / `:Unwanted_Plain` / `:Unwanted_Wild` | UnWanted-list matching engine (exact + wildcards). |
| `:Check_Version_Change` / `:Save_Script_Version` | Version gate for steps 16-19. |
| `:Ensure_Directories` / `:Prepare_Run_Directories` / `:Setup_Logger` | Creation of the run directory tree and the log file. |
| `:Run_Purge_Policies` / `:Purge_Dirs` / `:Purge_Logs` | Application of retention policies. |
| `:Generate_Kpi_Dashboard` / `:Generate_Timestamp_Dashboard` / `:Generate_Dashboard_Index` | Generation of HTML dashboard pages. |
| `:Add_Word_Trusted_Location` / `:Find_Free_Word_Location` | Registry configuration for Word (step 17). |

### 8.3 bis New Batch subroutines
| Subroutine | Role |
|:--|:--|
| `:Handle_Long_Folder` | Logs and handles a long folder path |
| `:Quarantine_Long_Folder` | Moves the folder to `_Long_Paths` |
| `:Quarantine_Long_Failed` | Counts a failed move |
| `:Validate_Long_Path_Options` | Validates long-path options |
| `:Long_Path_Invalid` | Reports an invalid option |
| `:Generate_Catalog` | Checks the catalog generator exists |
| `:Generate_Catalog_Run` | Runs and validates the catalog |
| `:Step_17_Failure` | Counts a step 17 error |

### 8.4 VBScript Subroutines — Model Generation (`Create_Repo_eBibliotheque.vbs`)

The script creates a small Enterprise Architect repository (packages, UML/ArchiMate elements, traceability connectors, diagrams) and never overwrites an existing `.eap` file. CLI options: `/Model:"path.eap"`, `/Debug`. Return codes are aligned with the Batch layer.

### 8.5 VBScript Subroutines — Documentation Generation (`Create_Doc_eBibliotheque.vbs`)

The script drives Microsoft Word via COM to produce functional and technical documentation from templates. It relies on the trusted locations configured by `:Add_Word_Trusted_Location`.

---

### 8.6 UML/ArchiMate model generated by `Create_Repo_eBibliotheque.vbs`
Two packages, 11 elements, 9 connectors (8 traceability), 3 diagrams: `Cas_Utilisation`, `Classes`, `Vue_ArchiMate`. See the diagram in the French section 8.6.

The actor / use case association is not a traceability link and is logged as INFO. Any other unrecognized link and any uncovered requirement is reported as WARN with its identifier.

Report packages: `Pkg_Functional` (default `Exigences_Et_Metier`) and `Pkg_Technical` (default `Architecture`), name or GUID. `Create_Doc` refuses to start (code 20) when a package is missing, unless `/Allow_Full_Model` is given. For a model without these packages, set the variables before running.

## 9. Core Algorithms and Internal Mechanisms

### 9.1 Bottom-Up Directory Traversal

To ensure reliable deletion of empty directory trees (Steps 02, 08, 20) without triggering parent-child locking errors:

1. Recursively enumerate directories via `DIR /S /B /A:D`.
2. Filter out exclusions defined in `Util\ExcludedFolders.txt`.
3. Apply reverse lexicographical sorting via `SORT /R`, placing deepest subdirectories ahead of their parent folders.

### 9.2 Hybrid Unwanted Item Filtering (Steps 04–05)

1. Dynamically merge rules from `Util\FilesUnWanted.txt` and `Util\BannedDocuments.txt` into a temporary token list (`Token_File`).
2. Separate **exact** matches (resolved rapidly via direct name-to-path lookup) from **wildcard** patterns (`*`, `?`) resolved via `DIR /S /B`.
3. Interpret the `LOG:` directive: rules prefixed with `LOG:` record an audit entry in the log without moving the item to quarantine.

### 9.3 Idempotency Mechanism and Version Gate (Steps 16–19)

Because external testing (Step 16), EA/Word generation (Step 17), publishing (Step 18), and dashboard rendering (Step 19) are CPU- and COM-intensive, they are gated by version tracking:

```text
IF NOT EXIST "%Version_File%" OR Contents("%Version_File%") != "%Script_Version%" THEN
    Execute Steps 16, 17, 18, 19
    IF Profile == "Real" AND Errors == 0 THEN
        Write "%Script_Version%" to "%Version_File%"
    END IF
ELSE
    Log "[SKIP] Version unchanged" and jump directly to Step 20
END IF
```

#### Sequence diagram — Step 16 (Generation & execution of external test suites)

```text
:Run_All_Steps
      |
      v
:Step_16_Generation_And_Updating_External_Test_Files
      |
      +--> :Start_Step
      |
      +--> :Check_Version_Change ----(version unchanged)----> [SKIP to Step 20]
      |              |
      |         (version changed or Version_File missing)
      v
:Step_16_Init
      |
      +--> create Test_Run_Dir / Result_Run_Dir
      |
      v
:Step_16_Create_All_Test_Suites
      |
      +--> :Step_16_Generate_Test_File
      |         |
      |         +--> :Step_16_Generate_Unit_Testing
      |         +--> :Step_16_Generate_Integration_Testing
      |         +--> :Step_16_Generate_Regression_Testing
      |         +--> :Step_16_Generate_Usability_Testing
      |         |
      |         +--(metadata missing)--> :Step_16_Metadata_Missing
      |         +--(write failed)------> :Step_16_Generation_Failed
      |
      v
:Step_16_Run_All_Test_Suites
      |
      +--> :Step_16_Run_Test (Unit)
      +--> :Step_16_Run_Test (Integration)
      +--> :Step_16_Run_Test (Regression)
      +--> :Step_16_Run_Test (Usability)
      |         |
      |         +--> :Step_16_Read_Suite_Status
      |         +--> :Step_16_Set_Test_Status
      |
      v
:Step_16_Write_Summary_Log  -->  Summary_Result_Test_File_*.log
      |
      v
:Step_16_Report  -->  journalise les compteurs
```

#### Sequence diagram — Step 17 (EA repository + Word documentation)

```text
:Step_17_Generate_Documentation_With_Enterprise_Architect
      |
      +--> :Start_Step
      |
      +--> :Check_Version_Change ----(skip)----> [next step]
      |              |
      |         (Real profile + version changed)
      v
:Add_Word_Trusted_Location  (optional, registry)
      |
      v
:Create_Repository
      |
      +--> CSCRIPT Create_Repo_eBibliotheque.vbs
      |         --> produces Model_File (.eap)
      |         --> writes Journal_File
      |
      v
:Export_Model / documentation generation
      |
      +--> CSCRIPT Create_Doc_eBibliotheque.vbs
      |         --> produces functional + technical .docx
      |         --> optional CSV / PNG matrices
      |
      v
:Relay_Journal_To_Log  --> relay VBS journal to :Log (common format)
      |
      v
:Report_Errors  --> update Error_Count_* / Gate_Failed if needed
      |
      v
CALL EA\eBibliotheque\Generate_Catalog_eBibliotheque.bat /ROOT:%Root_Dir% /OUT:%Doc_Run_Dir%\Subroutine_Catalog_%Run_Timestamp%.md
      |         --> produces Doc_Run_Dir\Subroutine_Catalog_YYYY-MM-DD_HH-MM-SS.md
      |         --> non-blocking (WARN only on failure)
      |
      v
EXIT /B 0  (end of Step 17)
```

#### Sequence diagram — Step 18 (Copy retained items to library & publish deliverables)

```text
:Step_18_Copy_Retained_Items
      |
      +--> :Start_Step
      |
      +--> :Check_Version_Change ----(skip)----> [next step]
      |              |
      |         (version changed)
      v
:For_Each_File  (retained files only)
      |
      +--> :Move_Library_Files
      |         --> Library_Run_Dir  (preserve relative tree)
      |         --> Moved_Count++
      |
      v
:Copy_Repo_File     --> copy .eap to Outputs / Repo publication area
:Copy_Doc_Folder    --> copy generated Word / CSV / PNG
:Move_Test_Files    --> copy test results to Result_Run_Dir
      |
      v
Log summary of moved / copied artefacts
```

#### Sequence diagram — Step 19 (HTML dashboards)

```text
:Step_19_Generate_And_Update_All_Dashboards
      |
      +--> :Start_Step
      |
      +--> :Check_Version_Change ----(skip)----> [Step 20]
      |              |
      |         (Real profile + version changed)
      v
:Generate_Kpi_Dashboard
      |         --> dashboard-KPI.html  (counters, quarantines, errors…)
      |
      v
:Generate_All_Steps_Dashboards
      |         --> Step_01.html … Step_20.html
      |
      v
:Generate_Timestamp_Dashboard
      |         --> dashboard-timestamp.html  (files filed during this run)
      |
      v
:Generate_Dashboard_Index
      |         --> index.html  (entry point + links)
      |
      v
:Copy_Dashboard_Files  --> publish to Dashboard_Project_Dir
```

### 9.4 Batch Log Stream Sanitization

To prevent filenames containing shell metacharacters (`&`, `|`, `<`, `>`, `(`, `)`) from causing `ECHO` syntax errors, `:Log` relies on delayed variable expansion (`!Log_Msg!`) and encapsulated output redirection.

---

### 9.5 Step 07 review (folder renaming)
Static analysis, no runtime measurements.

| Cost | Cause | Proposed optimization |
|:--|:--|:--|
| Repeated `CALL :Label` | CMD rereads the script to find each label; the file is large | Move the work to a small dedicated script |
| Every folder goes through `:Clean_Name` | No prefilter | Select names needing a change before any `CALL` |
| `~` prefixed folders | Compared with each sibling using `DIR` and `FIND` | Compute each folder signature once |
| Full `DIR /S` then `SORT /R` | Needed to process children first | Keep |

Refactoring: share name preparation between steps 06 and 07. For a large gain, rewrite the step in VBScript (single process). Measure before and after on the same data copy with `/SIMULATION`.

## 10. Observability, Logging, and Exit Codes

### 10.1 Standardized Log Format

Every run creates a dedicated log file: `Log\eBibliotheque_Log_YYYY-MM-DD_HH-MM-SS.log`.  
Sample log entry:

```text
[Real] [Step 03 : Discard banned extensions] [WARN] [QUARANTINED: BANNED EXTENSION] C:\...\notes.srt
```

### 10.2 Exit Code Reference Table

| Code | Meaning | Recommended Corrective Action |
| :--- | :--- | :--- |
| `0` | **Complete Success** | No action required. |
| `1` | **Invalid CLI Parameter** | Verify syntax using `eBibliotheque.bat /?`. |
| `2` | **Log Initialization Failure** | Check write permissions on the `Log\` directory. |
| `3` | **Runtime Directory Creation Failure** | Verify free disk space and permissions on `Root_Dir` and `Temp\`. |
| `4` | **Completed with Non-Fatal Errors** | Inspect `Log\eBibliotheque_Log_*.log` to identify locked files or COM automation warnings. |

---

### 10.3 Harmonized Step 17 format
```text
[Profile] [Step 17 : Generate documentation with Enterprise Architect] [LEVEL] [Label] detail
```
`LEVEL` is INFO, WARN, ERROR or DEBUG. VBScript timestamps remain in `Export_Journal_Repo_And_Doc_*.log`. CSCRIPT console output is hidden; details are relayed by `:Relay_Journal_To_Log` once CSCRIPT ends.

### 10.4 Severity, filtering and anomaly fields
Every main log line follows `[Profile] [Step NN : Title] [INFO|WARN|ERROR|DEBUG] message` (no step title outside a step). EA journals follow `timestamp [SEVERITY] [Label] detail`.

| Search | Command |
|:--|:--|
| Errors | `FINDSTR /C:"[ERROR]" Log\*.log` |
| Warnings | `FINDSTR /C:"[WARN]" Log\*.log` |
| Cause, impact, severity | `FINDSTR /C:"cause=" /C:"impact=" /C:"level=" Log\*.log` |

`cause=`, `impact=` and `level=` are present on coverage, traceability, catalog and long-folder anomalies. VBScript exceptions carry `error <number>`, configuration inconsistencies carry `Configuration :`. Only the duration of step 11 is measured (`[PERF]`).

### 10.5 Anomaly fields and step 11 CSV report

Every `[WARN]` or `[ERROR]` line of the main log is enriched by `:Classify_Log`: `[CAT:<category>] [GRAVITY:<gravity>]` at the head, then ` | ROOT_CAUSE: … | IMPACT: …` at the end of the line.

| Field | Values |
| :--- | :--- |
| `CAT` | `CONFIG`, `PERF`, `EXCEPTION`, `DATA`, `GENERAL` |
| `GRAVITY` | `CRITICAL` (ERROR), `MAJOR` (quarantine), `MINOR` |

Actual example: `[WARN] [CAT:DATA] [GRAVITY:MAJOR] [QUARANTINED: DUPLICATE FILE] <path> | ROOT_CAUSE: regle de rejet appliquee a l element | IMPACT: element absent de la bibliotheque`.

Step 11 also writes `Integrity_Report.csv` (columns `STATUS,TYPE,REASON,PATH`; statuses `QUARANTINED`, `WOULD_QUARANTINE`, `UNVERIFIED`, `SKIPPED_SIZE`, `TOOL_MISSING`) and logs its duration: `[INFO] [PERF] Step 11 duration: <n> s (mode <mode>)`.

## 11. Quality Assurance Strategy and Test Suites

### 11.1 Test script map

| File | Role | Location |
| :--- | :--- | :--- |
| `Run_All_Tests.bat` | Global runner (full suite of each project + `/?` smoke test) | Project root |
| `TestSuiteDetailledeBibliotheque.bat` | Master suite: started by step 16 and by `/TEST` | `Test\eBibliotheque\` |
| `UnitTestingeBibliotheque.bat` | CLI unit tests (options, exit codes, parameter validation) | `Test\eBibliotheque\` |
| `IntegrationTestingeBibliotheque.bat` | Integration tests (isolated pipeline, dependencies, Real/Simulation) | `Test\eBibliotheque\` |
| `RegressionTestingeBibliotheque.bat` | Non-regression (stable help, no PowerShell, critical labels) | `Test\eBibliotheque\` |
| `UsabilityTestingeBibliotheque.bat` | Usability (help, paths with spaces, custom prefixes) | `Test\eBibliotheque\` |
| `IntegrityTestingeBibliotheque.bat` | Integrity (step 11): healthy and corrupt TXT/PDF/MP4/ZIP fixtures, simulation | `Test\eBibliotheque\` |
| `CheckVersionChangeeBibliotheque.bat` | Version gate (steps 16 to 19) | `Test\eBibliotheque\` |

**Target under test:** `Root_Dir\eBibliotheque.bat`. **Convention:** pure Batch, no PowerShell, timestamp `YYYY-MM-DD_HH-MM-SS`.

### 11.2 Execution chain

```text
Run_All_Tests.bat
    ├── for each project of Project_List (today: eBibliotheque)
    │       ├── Test\eBibliotheque\TestSuiteDetailledeBibliotheque.bat
    │       │       ├── Unit, Integration, Regression, Usability
    │       │       └── Integrity, CheckVersionChange
    │       └── smoke: eBibliotheque.bat /?
    └── console summary

From eBibliotheque.bat (step 16, version gate, /REAL):
    generates Unit/Integration/Regression/Usability in Generate_Run_Dir
    → runs TestSuiteDetaillede<Project>.bat /ROOT:<Root_Dir>
      (variable eBibliotheque_Testing=1: no recursion)
    → reads Result\<Project>\Result*.txt (first [FAIL] = failing suite)
    → writes Log\Summary_Result_Test_File_<Log_Prefix><Run_Timestamp>.log
```

### 11.3 Result files and locations

| Generated file | Produced by | Content |
| :--- | :--- | :--- |
| `ResultTestSuiteDetailledeBibliotheque.txt` | Master suite | Full suite summary (console copied into the step 16 report) |
| `ResultUnitTestingeBibliotheque.txt`, `ResultIntegrationTestingeBibliotheque.txt`, `ResultRegressionTestingeBibliotheque.txt`, `ResultUsabilityTestingeBibliotheque.txt`, `ResultIntegrityTestingeBibliotheque.txt` | Matching suites | `[PASS]` / `[FAIL]` lines |
| `ResultCheckVersionChangeeBibliotheque.txt` | Version gate suite | `[PASS]` / `[FAIL]` lines |
| `Summary_Result_Test_File_<Log_Prefix><Run_Timestamp>.log` | Step 16 | Consolidated report (`Log\` folder) |

Suite folders are time-stamped without numeric suffix (`<Project>_UNIT_<timestamp>`, `_INTEGRATION_`, `_REGRESSION_`, `_USABILITY_`, `_INTEGRITY_`, `_SUITE_`, `_GENERATE_`) and meant for diagnosis.

### 11.4 Functional coverage per suite

| Suite | Main checks |
| :--- | :--- |
| **Unit** | `/?` help; unknown options; profile conflicts; invalid `/ROOT`; missing source; invalid retentions, prefixes, purge dates; option case |
| **Integration** | Isolated tree; kept / banned / unwanted / duplicate files; `/SIMULATION` then `/REAL` |
| **Regression** | Stable help; no `powershell` / `pwsh`; critical labels and constants present |
| **Usability** | Help sections; error message + usage; paths with spaces; `/QUIET`; custom folders and prefixes |
| **Integrity** | Binary fixtures (`ok.mp4` with `moov`+`mdat`, `no_moov.mp4`, `no_eocd.zip`); STRUCT, HEADER, FULL, OFF modes; `/ROOT` isolation of simulations |
| **CheckVersionChange** | Version gate of steps 16 to 19 (message `Pas de changement de version X donc pas d'exécution de l'étape N`) |

### 11.5 CLI options and exit codes

Suites are called by step 16 with `/ROOT:<Root_Dir>`. Other options (`/QUIET`, `/?`, …) are listed by `/?` of each suite (not verified here: the suites are not attached to this update). Exit codes: `0` = success; non-zero = at least one failure (step 16 then logs `[ERROR Test suite failed]`).

### 11.6 Synthetic tree

```text
Root_Dir\
├── eBibliotheque.bat
├── Run_All_Tests.bat
├── Test\eBibliotheque\   (suites above)
├── Result\eBibliotheque\ (Result*.txt)
├── Log\Summary_Result_Test_File_*.log
├── Generate\…            (generated tests, step 16; copied to Test\eBibliotheque\generated in step 18)
└── Temp\eBibliotheque_Temp_<timestamp>\…   (isolated workspaces + *.out)
```

---

## 12. Governance, Security, and Maintenance Policy

### 12.1 Built-In Security Safeguards

* **Non-Destructive Asset Isolation**: Rejected business files are moved to `Quarantine\<Timestamp>` rather than permanently deleted, guaranteeing full reversibility.
* **COM Process Isolation**: Clean termination of script-spawned `WINWORD.EXE` and `EA.exe` instances upon interruption or error.

### 12.2 Mandatory Repository Maintenance Rules

Any source code modification **must** be accompanied by an update to this `ReadMe.md` within the same commit:

1. **Version Increment**: Any functional change requires incrementing `Script_Version` in `eBibliotheque.bat` and in this document header (automatically resetting the Step 16–19 Version Gate).
2. **Inventory Synchronization**: Any added, renamed, or removed file, variable, constant, or subroutine must be updated in Sections 6, 7, and 8.
3. **Traceability**: Every significant delivery must be recorded in Section 13 (Changelog).

---

### 12.3 Standards alignment and limitations
ISO/IEC/IEEE 29148 (scope, section 1), 42010 (architecture, sections 2 and 14), 26514 (user information, sections 4 and 10), 29119 (testing, section 11). This mapping is indicative, not a certification. The test suites must be run on Windows to validate this revision.

## 13. Changelog

| Date | Version | Author / Context | Detailed Description of Changes |
| :--- | :--- | :--- | :--- |
| 2026-12-19 | `1.0` | Alignment with `eBibliotheque.bat` | Detailed banner (features, CLI options, variables, exit codes, logs); complete section 4.2 (modes, folders, prefixes, retention, purge, long paths, `/INTEGRITY`); steps 03, 05, 06, 11, 16, 17; sections 7.5 and 7.6; section 10.5 (CAT, GRAVITY, CSV); section 11 (Integrity and CheckVersionChange suites, `TestSuiteDetailled` master suite); appendices B, C, D regenerated from the script headers; fix of the leading `~` not removed in step 06 (`:Split_Chars`) and of the worker wait in step 11 (`:Wait_For_Tool_Workers`). |
| 2026-12-16 | `1.0` | Anomaly fixes | Catalog rewritten in VBScript and validated; explicit EA packages; requirement EX-002 covered; long folders quarantined; severity on every line; `/MAXPATHLEN:` and `/LONGPATHACTION:` options; harmonized INI. Not tested on Windows. |
| 2026-12-16 | `1.0` | Documentation move | Shortened `eBibliotheque.bat` headers and `/?` help; detailed documentation moved to Appendix D; section 4.2 options aligned with the script. |
| 2026-12-16 | `1.0` | Harmonization and fixes | Step 17 logs; subroutine headers; `Run_All_Tests.bat` (uninitialized variables, `/?` option); `Generate_Catalog_eBibliotheque.bat` (`/MODEL` option, default root); version file name. |
| 2026-12-14 | `1.0` | Sylvose Allogo — Baseline & Fixes | Documented baseline: 20-step pipeline; Steps 16–19 version gate; fixed `CALL REM` / `GOTO REM` lines; hardened log output against `> < & |`; enabled all 5 test suites; separated `dashboard-timestamp.html` and `dashboard-KPI.html`; full bilingual FR/EN documentation. |
| 2026-12-15 | `1.0` | Quality & Harmonization Update | Harmonized banners and dates to YYYY-MM-DD_HH-MM-SS format; orthography corrections (défaut, étape, paramètres); aligned test suite names (UnitTestingeBibliotheque.bat etc.); full enrichment of the 20 step descriptions (Role/Parameters/Writes/Calls/Algorithm) and generation of exhaustive variable & subroutine catalogues in the ReadMe; verified absence of PowerShell; progressive completion of IEEE/ISO documentation. |
| 2026-12-15 | `1.0` | Catalog generator & sequence diagrams | Added `EA\eBibliotheque\Generate_Catalog_eBibliotheque.bat` (automatic REM-block extraction to Markdown); added detailed textual sequence diagrams for Steps 16–19 (test generation, EA/Word, library copy, dashboards) in section 9.3. |
| 2026-12-15 | `1.0` | Step 17 integration | `Generate_Catalog_eBibliotheque.bat` is now called at the end of `:Step_17_Generate_Documentation_With_Enterprise_Architect` (just before EXIT /B 0). Non-blocking; logs INFO/WARN. Sequence diagram and catalog tables updated. |
| 2026-12-15 | `1.0` | Catalog output path | Catalog output forced to `Doc_Run_Dir\Subroutine_Catalog_%Run_Timestamp%.md` when invoked from Step 17 (`/OUT:` parameter). |
| 2026-12-15 | `1.0` | Test documentation | Expanded section 11 (FR + EN) with full test map, execution chain, result file locations, suite coverage, CLI options, exit codes, and directory tree. |
| 2026-12-15 | `1.0` | Test and Step 17 fixes | Simulation profile for Steps 16–18; short scratch folder; generated tests copied to `Test\eBibliotheque\generated`; suite status read from `Result`; KPI and timestamp dashboards fixed; Step 17 journal relay; `/TEMPPREFIX:` option; UML diagram catalog. |

---

## 14. Modèles UML du traitement / Processing UML models

Ces schémas décrivent le pipeline. Ils ne reproduisent pas les diagrammes créés par `Create_Repo_eBibliotheque.vbs`, catalogués par `Generate_Catalog_eBibliotheque.bat`.
These diagrams describe the pipeline, not the ones created by `Create_Repo_eBibliotheque.vbs`.

```mermaid
flowchart TD
  A[Initialize / Parse_Arguments] --> B[Steps 01-11 : clean, rename, verify]
  B --> C[Steps 12-15 : reports]
  C --> D{Version changed?}
  D -- yes --> E[16 Tests] --> F[17 EA documentation] --> G[18 Library] --> H[19 Dashboards]
  D -- no --> I[20 Clean empty folders]
  H --> I
```

```mermaid
sequenceDiagram
  participant B as eBibliotheque.bat
  participant C as cscript (VBS)
  participant EA as Enterprise Architect
  B->>C: Create_Repo (/Model)
  C->>EA: create model
  B->>C: Create_Doc (/Model, /Doc_Run_Dir)
  C->>EA: export reports and diagrams
  C-->>B: return code, journal
  B->>C: Generate_Catalog (/MODEL, /OUT)
```

## 15. Glossaire et références / Glossary and references

| Terme / Term | Définition / Definition |
|:--|:--|
| Profil / Profile | Real, Simulation, Audit, Test |
| Quarantaine / Quarantine | Dossier des éléments rejetés / Folder for rejected items |
| Gate | Exécution conditionnée au changement de version / Run only on version change |

Ce document s'inspire d'IEEE 1016 (conception), IEEE 829 / ISO/IEC/IEEE 29119 (tests) et ISO/IEC/IEEE 26514 (documentation utilisateur), sans revendication de conformité certifiée.
This document is inspired by those standards; no certified compliance is claimed.

## Annexe A / Appendix A — Constantes et variables initiales / Constants and initial variables

| Nom / Name | Valeur initiale / Initial value |
|:--|:--|
| `Project_Name` | `eBibliotheque` |
| `Root_Dir` | `%~dp0.` |
| `Script_Path` | `%~f0` |
| `Profile` | `Real` |
| `Script_Version` | `1.0` |
| `Max_Cmd_Path_Len` | `255` |
| `Ext_Banned_To_Delete` | `.vtt .srt .rst .lnk .azw3 .url .epub .mobi .lst .num .pat .tmp` |
| `Ext_Allowed_To_Retain` | `.txt .mp4 .pdf .zip` |
| `Default_Code_Page` | `65001` |
| `Default_Purge_Mmdd` | `0101` |
| `Default_Retention_Days` | `90` |
| `Source_Dir` | ` ` |
| `Library_Dir` | ` ` |
| `Util_Dir` | ` ` |
| `EA_Dir` | ` ` |
| `Project_EA_Dir` | ` ` |
| `Outputs_Dir` | ` ` |
| `Log_Dir` | ` ` |
| `Temp_Dir` | ` ` |
| `Dashboard_Dir` | ` ` |
| `Quarantine_Dir` | ` ` |
| `Test_Dir` | ` ` |
| `Result_Dir` | ` ` |
| `Test_Project_Dir` | ` ` |
| `Result_Project_Dir` | ` ` |
| `Dashboard_Project_Dir` | ` ` |
| `Library_Run_Dir` | ` ` |
| `File_System_Run_Dir` | ` ` |
| `Repo_Run_Dir` | ` ` |
| `Doc_Run_Dir` | ` ` |
| `Test_Run_Dir` | ` ` |
| `Generate_Run_Dir` | ` ` |
| `Result_Run_Dir` | ` ` |
| `Dashboard_Run_Dir` | ` ` |
| `Profile_Given` | ` ` |
| `Quiet_Mode` | ` ` |
| `Review_Mode` | ` ` |
| `Code_Page` | `%Default_Code_Page%` |
| `Log_File` | ` ` |
| `Purge_Mmdd` | `%Default_Purge_Mmdd%` |
| `Purge_End_Mmdd` | ` ` |
| `Purge_Library_Force` | ` ` |
| `Purge_Log_Force` | ` ` |
| `Purge_Temp_Force` | ` ` |
| `Purge_Quarantine_Force` | ` ` |
| `Step_Tag` | ` ` |
| `Short_Scratch_Dir` | ` ` |
| `Max_Scratch_Path_Len` | `180` |
| `Gate_Failed` | ` ` |
| `Error_Count_Dir` | `0` |
| `Error_Count_File` | `0` |
| `Quarantine_Count_Dir` | `0` |
| `Quarantine_Count_File` | `0` |
| `Deleted_Count_Dir` | `0` |
| `Deleted_Count_File` | `0` |
| `Renamed_Count` | `0` |
| `Moved_Count` | `0` |
| `Library_Name` | `Bibliotheque` |
| `Source_Name` | `Download` |
| `Util_Name` | `Util` |
| `EA_Name` | `EA` |
| `Outputs_Name` | `outputs` |
| `Log_Name` | `Log` |
| `Temp_Name` | `Temp` |
| `Dashboard_Name` | `Dashboard` |
| `Quarantine_Name` | `Quarantine` |
| `Test_Name` | `Test` |
| `_Temp_` | `_Temp_` |
| `_Test_` | `_Test_` |
| `_Generate_` | `_GENERATE_` |
| `Result_Name` | `Result` |
| `Total_Steps` | `20` |
| `Default_Prefix` | `%Project_Name%` |
| `Library_Prefix` | `%Default_Prefix%_Bibliotheque_` |
| `Log_Prefix` | `%Default_Prefix%_Log_` |
| `Temp_Prefix` | `%Default_Prefix%_Temp_` |
| `File_System_Prefix` | `%Default_Prefix%_File_System_` |
| `Dashboard_Prefix` | `%Default_Prefix%_Dashboard_` |
| `Quarantine_Prefix` | `%Default_Prefix%_Quarantine_` |
| `Repo_Prefix` | `%Default_Prefix%_Repository_` |
| `Doc_Prefix` | `%Default_Prefix%_Documentation_` |
| `Test_Prefix` | `%Default_Prefix%_Test_` |
| `Result_Prefix` | `%Default_Prefix%_Result_` |
| `Library_Retention_Days` | `%Default_Retention_Days%` |
| `Log_Retention_Days` | `%Default_Retention_Days%` |
| `Temp_Retention_Days` | `%Default_Retention_Days%` |
| `Quarantine_Retention_Days` | `%Default_Retention_Days%` |
| `Step_Name_01` | `01-Discard inaccessible folders` |
| `Step_Name_02` | `02-Clean empty files and folders` |
| `Step_Name_03` | `03-Discard banned extensions` |
| `Step_Name_04` | `04-Discard unwanted folders` |
| `Step_Name_05` | `05-Discard unwanted files` |
| `Step_Name_06` | `06-Rename files` |
| `Step_Name_07` | `07-Rename folders` |
| `Step_Name_08` | `08-Clean empty folders` |
| `Step_Name_09` | `09-Discard duplicate folders` |
| `Step_Name_10` | `10-Discard duplicate files` |
| `Step_Name_11` | `11-Check file integrity` |
| `Step_Name_12` | `12-List long file paths` |
| `Step_Name_13` | `13-List long folder paths` |
| `Step_Name_14` | `14-List all files with underscore` |
| `Step_Name_15` | `15-List all folders with underscore` |
| `Step_Name_16` | `16-Generation And Updating External Test Files` |
| `Step_Name_17` | `17-Generate documentation with Enterprise Architect` |
| `Step_Name_18` | `18-Copy retained files to the library` |
| `Step_Name_19` | `19-Generate and update all dashboards` |
| `Step_Name_20` | `20-Clean remaining empty folders` |
| `Step_Label_01` | `Step_01_Discard_Inaccessible_Folders` |
| `Step_Label_02` | `Step_02_Clean_Empty_Items` |
| `Step_Label_03` | `Step_03_Discard_Banned_Extensions` |
| `Step_Label_04` | `Step_04_Discard_Unwanted_Folders` |
| `Step_Label_05` | `Step_05_Discard_Unwanted_Files` |
| `Step_Label_06` | `Step_06_Rename_Files` |
| `Step_Label_07` | `Step_07_Rename_Folders` |
| `Step_Label_08` | `Step_08_Clean_Empty_Folders` |
| `Step_Label_09` | `Step_09_Discard_Duplicate_Folders` |
| `Step_Label_10` | `Step_10_Discard_Duplicate_Files` |
| `Step_Label_11` | `Step_11_Check_File_Integrity` |
| `Step_Label_12` | `Step_12_List_Long_File_Paths` |
| `Step_Label_13` | `Step_13_List_Long_Folder_Paths` |
| `Step_Label_14` | `Step_14_List_Files_With_Underscore` |
| `Step_Label_15` | `Step_15_List_Folders_With_Underscore` |
| `Step_Label_16` | `Step_16_Generation_And_Updating_External_Test_Files` |
| `Step_Label_17` | `Step_17_Generate_Documentation_With_Enterprise_Architect` |
| `Step_Label_18` | `Step_18_Copy_Retained_Items` |
| `Step_Label_19` | `Step_19_Generate_And_Update_All_Dashboards` |
| `Step_Label_20` | `Step_20_Clean_Remaining_Empty_Folders` |

## Annexe B — Catalogue des sous-routines (français)

### `eBibliotheque.bat`

| Sous-routine | Rôle | Appelle |
|:--|:--|:--|
| `Show_Help` | Affiche l'aide resumee en console (option /?). | — |
| `Initialize` | Point d'entree du script (GOTO depuis l'en-tete). Initialise les constantes, chemins, compteurs, noms d'etapes et passe la main a :Parse_Arguments. | — |
| `Parse_Arguments` | Lit la ligne de commande, une option a la fois. | Show_Help, Arguments_Done, Help_Exit, Set_Profile, Next_Argument |
| `Set_Profile` | Applique le mode demande et refuse deux modes differents. | Profile_Conflict, Next_Argument |
| `Profile_Conflict` | Signale des modes incompatibles (code 1). | — |
| `Next_Argument` | Passe a l'argument suivant. | Parse_Arguments |
| `Help_Exit` | Affiche l'aide puis quitte avec le code 0. | Show_Help |
| `Arguments_Done` | Complete les chemins par défaut et valide prefixes, retentions et dates. | Normalize_Dir_Path, Validate_Prefix, Validate_Retention_Days, Validate_Long_Path_Options, Validate_Mmdd |
| `Main` | Orchestration : en mode Test delegue a la suite TestSuiteDetailled<Projet>.bat puis quitte ; sinon enchaine sur Check_Source. | Check_Source |
| `Check_Source` | Prepare l'execution, lance le pipeline et calcule le code de sortie. | Ensure_Directories, Make_Timestamp, Setup_Logger, Prepare_Run_Directories, Prepare_Exclusions, String_Length, Log, Log_Blank, Run_Purge_Policies, Run_All_Steps, Save_Script_Version, Review_Files, Show_Summary |
| `Run_All_Steps` | Enchaine les 20 étapes par CALL (pas de GOTO). Chaque étape appelle :Start_Step (tag de log + reset ERRORLEVEL). Une étape qui echoue ne stoppe pas le pipeline : les suivantes s'executent. Les étapes 16-19 peuvent etre sautees si Script_Version n'a pas change. | Step_01_Discard_Inaccessible_Folders, Step_02_Clean_Empty_Items, Step_03_Discard_Banned_Extensions, Step_04_Discard_Unwanted_Folders, Step_05_Discard_Unwanted_Files, Step_06_Rename_Files, Step_07_Rename_Folders, Step_08_Clean_Empty_Folders, Step_09_Discard_Duplicate_Folders, Step_10_Discard_Duplicate_Files, Step_11_Check_File_Integrity, Step_12_List_Long_File_Paths, Step_13_List_Long_Folder_Paths, Step_14_List_Files_With_Underscore, Step_15_List_Folders_With_Underscore, Step_16_Generation_And_Updating_External_Test_Files, Step_17_Generate_Documentation_With_Enterprise_Architect, Step_18_Copy_Retained_Items, Step_19_Generate_And_Update_All_Dashboards, Step_20_Clean_Remaining_Empty_Folders |
| `Check_Version_Change` | Controle le gate de version pour les étapes 16, 17, 18 et 19. Compare Script_Version a la version memorisee dans Version_File ; la version n'est memorisee qu'en mode Real apres un run dont les etapes 16 a 19 ont reussi (Save_Script_Version). EXIT /B 0 = executer l'étape (premiere run ou version differente) EXIT /B 1 = sauter l'étape (meme version deja enregistree dans Version_File) Message de skip journalise avec le numero d'étape courant (Step_Num) | Log, Make_Timestamp |
| `Save_Script_Version` | Ecrit Script_Version dans Version_File (Log_Dir). Appele une fois apres :Run_All_Steps pour figer la version du run reussi. | Log |
| `Step_01_Discard_Inaccessible_Folders` | Parcourt recursivement tous les dossiers sous Source_Dir et met en quarantaine (Op_Quarantine) ceux qui sont inaccessibles, verrouilles ou dont l'acces est refuse (PUSHD echoue). | Start_Step, For_Each_Folder, Log_Blank, Check_Folder_Access |
| `Check_Folder_Access` | Teste l'acces au dossier Item_Path. | Folder_Inaccessible |
| `Folder_Inaccessible` | Met en quarantaine le dossier inaccessible. | Op_Quarantine |
| `Step_02_Clean_Empty_Items` | Supprime d'abord tous les fichiers de taille nulle (0 octet), puis tous les dossiers vides (y compris ceux devenus vides apres la suppression des fichiers). | Start_Step, For_Each_File, For_Each_Folder, Log_Blank, Delete_If_Empty_File, Delete_If_Empty_Folder |
| `Delete_If_Empty_File` | Supprime Item_Path si sa taille est nulle. | Op_Delete |
| `Delete_If_Empty_Folder` | Supprime Item_Path s'il ne contient rien. | Op_Delete_Empty_Folder |
| `Step_03_Discard_Banned_Extensions` | Identifie et met en quarantaine tous les fichiers dont l'extension figure dans Ext_Banned_To_Delete (.vtt .srt .rst .lnk .azw3 .url .epub .mobi .lst .num .pat .tmp). | Start_Step, For_Each_File, Log_Blank, Check_Banned_Extension |
| `Check_Banned_Extension` | Met le fichier en quarantaine si son extension est interdite. | Op_Quarantine |
| `Step_04_Discard_Unwanted_Folders` | Lit Util\FoldersUnWanted.txt et met en quarantaine tout dossier dont le nom correspond a une entree (exacte ou avec jokers * ?). | Start_Step, Check_Token_File, Run_Unwanted_List, Log_Blank |
| `Step_05_Discard_Unwanted_Files` | Combine FilesUnWanted.txt et BannedDocuments.txt et met en quarantaine les fichiers correspondants (ou les journalise en audit selon les regles LOG:). | Start_Step, Log, Append_Banned_Line, Check_Token_File, Run_Unwanted_List, Log_Blank |
| `Run_Unwanted_List` | Traite FilesUnWanted / FoldersUnWanted / BannedDocuments. Unwanted_Kind=F : fichiers ; D : dossiers Token_File : une entree par ligne ; * ou ? = joker ; prefixe LOG: = audit seul Utilise un index nom/chemin pour les motifs exacts (rapide) et DIR pour les jokers | Build_File_List, Build_Folder_List, Build_Name_Index, Unwanted_Plain, Unwanted_Wild |
| `Append_Banned_Line` | Add Ban_Line to Token_File if it is a usable name pattern. | — |
| `Build_Name_Index` | Ecrit Index_Names.lst, aligne ligne a ligne sur Index_Paths.lst. | Append_Name_Index |
| `Append_Name_Index` | Ajoute a Index_Names.lst le nom de Item_Path : sans extension pour un fichier (Unwanted_Kind=F), complet pour un dossier. | — |
| `Split_Log_Prefix` | Separe le prefixe LOG: du motif. | — |
| `Unwanted_Plain` | Recherche une entree sans joker dans l'index des noms. | Split_Log_Prefix, Unwanted_Hit |
| `Unwanted_Hit` | Retrouve le chemin correspondant au numero de ligne parametre 1. | Unwanted_Act |
| `Unwanted_Wild` | Recherche une entree avec joker. | Split_Log_Prefix, Filter_Excluded, Unwanted_Act |
| `Unwanted_Act` | Signale ou met en quarantaine l'element trouve. | Unwanted_Audit, Op_Quarantine |
| `Unwanted_Audit` | Journalise sans deplacer (prefixe LOG:). | Log |
| `Step_06_Rename_Files` | Normalise les noms de fichiers : suppression des caracteres de SpecialCharacters.txt, collapse des espaces, suppression du prefixe ~ (verrou Office), resolution des collisions (meme contenu = quarantaine, nom libre = renommage). | Start_Step, Check_Token_File, Prepare_Special_Tokens, For_Each_File, Log_Blank, Rename_One_File, Normalize_Extension |
| `Rename_One_File` | Traite le renommage d'un fichier. | Find_Identical_Sibling_File, Rename_File_Clean, Rename_File_Lock, Op_Quarantine |
| `Rename_File_Lock` | Met en quarantaine un verrou Office (~$). | Op_Quarantine |
| `Rename_File_Clean` | Nettoie le nom et renomme sans ecraser. | Clean_Name, Resolve_Collision, Log, Rename_File_Duplicate, Rename_File_Simulated, Rename_File_Failed |
| `Rename_File_Duplicate` | Met en quarantaine un fichier identique a la cible. | Op_Quarantine |
| `Rename_File_Simulated` | Journalise le renommage non applique. | Log |
| `Rename_File_Failed` | Met en quarantaine un fichier impossible a renommer. | Op_Quarantine |
| `Find_Identical_Sibling_File` | Is_Duplicate=1 si un voisin a les memes octets. | Compare_Sibling_File |
| `Compare_Sibling_File` | Compare un voisin (parametre 1) avec Item_Path. | — |
| `Normalize_Extension` | Refuse les extensions non permises et retire l'extension repetee dans le nom. | Strip_Token, Normalize_Extension_Rejected, Normalize_Extension_No_Name, Normalize_Extension_Rename, Normalize_Extension_Blocked, Normalize_Extension_Collision, Op_Delete |
| `Normalize_Extension_Collision` | Meme nom, contenu different : quarantaine du fichier en place. | Op_Quarantine |
| `Normalize_Extension_Rename` | Applique le nom sans extension repetee. | Log, Normalize_Extension_Simulated, Rename_File_Failed |
| `Normalize_Extension_Simulated` | Journalise le renommage non applique. | Log |
| `Normalize_Extension_Rejected` | Met en quarantaine une extension non permise. | Op_Quarantine |
| `Normalize_Extension_No_Name` | Conserve un nom fait uniquement de l'extension. | Log |
| `Normalize_Extension_Blocked` | Journalise une collision impossible a comparer. | Op_Failed |
| `Strip_Token` | Retire Token_Text de Clean_Value puis regroupe les espaces. | Collapse_Spaces |
| `Step_07_Rename_Folders` | Applique les memes regles de nettoyage de noms que Step_06 aux dossiers (SpecialCharacters, espaces, collisions). | Start_Step, Check_Token_File, Prepare_Special_Tokens, For_Each_Folder, Log_Blank, Rename_One_Folder |
| `Rename_One_Folder` | Traite le renommage d'un dossier. | Compare_Folders, Rename_Folder_Clean, Op_Quarantine |
| `Rename_Folder_Clean` | Nettoie le nom du dossier et renomme sans ecraser. | Clean_Name, Resolve_Collision, Log, Rename_Folder_Duplicate, Rename_Folder_Simulated, Rename_Folder_Failed |
| `Rename_Folder_Duplicate` | Met en quarantaine un dossier identique a la cible. | Op_Quarantine |
| `Rename_Folder_Simulated` | Journalise le renommage non applique. | Log |
| `Rename_Folder_Failed` | Met en quarantaine un dossier impossible a renommer. | Op_Quarantine |
| `Step_08_Clean_Empty_Folders` | Second passage de suppression des dossiers vides apres les renommages et quarantaines des etapes 06-07. | Start_Step, For_Each_Folder, Log_Blank, Delete_If_Empty_Folder |
| `Step_09_Discard_Duplicate_Folders` | Detecte les dossiers dont la signature (structure + noms + tailles des fichiers enfants) est identique et met les doublons en quarantaine. | Start_Step, For_Each_Folder, Check_Duplicate_Folder, Log_Blank, Add_Folder_Signature |
| `Add_Folder_Signature` | Ajoute profondeur, tilde et compteurs du dossier a la liste. | Path_Depth |
| `Path_Depth` | Retourne dans parametre 2 la profondeur du chemin nomme parametre 1. | String_Length |
| `Check_Duplicate_Folder` | Compare le dossier aux dossiers deja conserves. | Compare_With_Kept, Discard_Duplicate_Folder |
| `Discard_Duplicate_Folder` | Met le dossier en double en quarantaine. | Op_Quarantine |
| `Compare_With_Kept` | Compare Item_Path avec un dossier conserve. | Is_Nested, Compare_Folders |
| `Is_Nested` | Is_Nested=1 si un dossier contient l'autre. | — |
| `Step_10_Discard_Duplicate_Files` | Detecte les fichiers de meme taille puis compare leur contenu (lecture binaire). | Start_Step, For_Each_File, Check_Duplicate_File, Log_Blank, Add_Size_Entry |
| `Add_Size_Entry` | Ajoute taille, tilde et chemin du fichier a la liste. | — |
| `Check_Duplicate_File` | Compare le fichier aux fichiers de meme taille. | Discard_Duplicate_File |
| `Discard_Duplicate_File` | Met le fichier en double en quarantaine. | Op_Quarantine |
| `Step_11_Check_File_Integrity` | Orchestre le controle d'integrite en 3 phases : N1 (CSCRIPT unique HEADER/STRUCT), repli natif CMD si absent ou en echec, puis N2 (lecture binaire COPY /B + outils externes en parallele en mode FULL). | Start_Step, Set_Integrity_Defaults, Log, Log_Blank, Init_Integrity_Counters, Init_Integrity_Report, Ensure_Integrity_Probe, Build_File_List, Find_Integrity_Tools, Warn_Missing_Tools, Log_Integrity_Config, Run_N1_Vbs_Check, Run_N1_Native_Fallback, Run_N2_Deep_Checks, Cleanup_Integrity_Temp, Log_Integrity_Summary |
| `Set_Integrity_Defaults` | Definit les parametres par defaut de l'etape 11, la liste d'extensions unique et les limites 32 bits avec comparateur lexicographique sur 15 chiffres (>2 Go). | — |
| `Warn_Missing_Tools` | Signale les outils externes actifs mais absents en mode FULL sans bloquer l'execution. | Log, Write_Integrity_Report |
| `Init_Integrity_Counters` | Remet a zero les compteurs de l'etape 11 et demarre le chronometre global. | Read_Centiseconds |
| `Init_Integrity_Report` | Cree et initialise le rapport CSV detaille de l'etape 11 (QUARANTINED / UNVERIFIED / SKIPPED_SIZE / TOOL_MISSING). | — |
| `Write_Integrity_Report` | Ajoute une ligne echappee au rapport CSV de l'etape 11. | — |
| `Ensure_Integrity_Probe` | Garantit la presence de Probe.bin pour la lecture d'en-tete binaire via FC /B. | Log |
| `Log_Integrity_Config` | Journalise le mode actif, les seuils memoire/workers et les outils externes detectes. | Log |
| `Log_Integrity_Summary` | Journalise les compteurs [PERF] et la duree totale de l'etape 11. | Log, Read_Centiseconds |
| `Resolve_Item_Type` | Determine Item_Type a partir de Item_Ext selon Integrity_Exts. | — |
| `Mark_Skip_List` | Ajoute Item_Path dans Integrity_Skip_List sans doublon. | — |
| `Compare_Size_Pad` | Compare une taille d'octets (>2 Go possible) a un seuil padde sur 15 chiffres sans depassement 32 bits. | — |
| `Dispatch_Quarantine` | Point unique de mise en quarantaine pour l'etape 11 : trace dans le CSV, respecte Integrity_Dry_Run et nettoie les variables d'etat residuelles. | Mark_Skip_List, Write_Integrity_Report, Log, Op_Quarantine |
| `Run_N1_Vbs_Check` | Execute Check_File_Integrity_eBibliotheque.vbs (phase N1) sur Files.lst en un seul processus CSCRIPT et traite les lignes d'anomalies retournees (STATUT\|TYPE\|TAILLE\|CHEMIN). | Handle_N1_Anomaly |
| `Handle_N1_Anomaly` | Applique la regle de decision sur une anomalie N1 (UNREADABLE/UNVERIFIABLE conserves en WARN ; sinon quarantaine). | Mark_Skip_List, Report_Unverified, Dispatch_Quarantine |
| `Run_N1_Native_Fallback` | Repli natif CMD si Check_File_Integrity_eBibliotheque.vbs est absent ou en echec (ouverture + signature d'en-tete). | Check_One_File_Native |
| `Check_One_File_Native` | Controle natif CMD d'un fichier (ouverture + signature magique, sans lecture TYPE lente). | Mark_Skip_List, Resolve_Item_Type, Check_Txt_File, Read_Header, Report_Unverified, Dispatch_Quarantine, Check_Pdf_Header_Only, Check_Mp4_Header_Only, Check_Zip_Header_Only |
| `Check_Pdf_Header_Only` | Verification de la signature magique %PDF- et de la taille minimale (8 octets) en mode natif N1. | — |
| `Check_Mp4_Header_Only` | Verification de la signature magique ftyp et de la taille minimale (24 octets) en mode natif N1. | — |
| `Check_Zip_Header_Only` | Verification de la signature magique PK\x03\x04 et de la taille minimale (22 octets) en mode natif N1. | — |
| `Run_N2_Deep_Checks` | Phase N2 (mode FULL uniquement) : lecture binaire COPY /B triee par taille puis execution parallele des outils externes (QPDF, FFPROBE, 7z). | Add_To_Deep_List, Check_Full_Binary_Read, Run_External_Tools_Parallel |
| `Add_To_Deep_List` | Ajoute Item_Path a Deep_Sized s'il est reconnu, <260 car. et non ecarte en N1. | Mark_Skip_List, Resolve_Item_Type, Report_Unverified |
| `Check_Full_Binary_Read` | Lecture binaire complete par COPY /B vers NUL (evite l'arret sur Ctrl-Z 0x1A de la commande TYPE). | Resolve_Item_Type, Compare_Size_Pad, Write_Integrity_Report, Report_Unverified, Dispatch_Quarantine |
| `Run_External_Tools_Parallel` | Repartit les fichiers admissibles en N tranches, lance N workers CMD en parallele, attend leur fin et fusionne les anomalies. | Enqueue_Tool_File, Append_To_Slice, Write_Tool_Worker_Script, Wait_For_Tool_Workers, Handle_Tool_Result |
| `Enqueue_Tool_File` | Ajoute Item_Path a la file Tool_Queue s'il correspond a un outil externe actif et respecte la limite de taille. | Compare_Size_Pad, Write_Integrity_Report, Log |
| `Append_To_Slice` | Ajoute Item_Path dans la tranche Slice_<Worker_Idx>.lst. | — |
| `Wait_For_Tool_Workers` | Initialise le compteur de ticks d'attente et boucle jusqu'a completion des workers ou depassement de Integrity_Max_Wait_Ticks. | — |
| `Wait_Loop` | Verifie periodiquement la presence de Done_K.flag pour tous les workers actifs avec timeout borne. | Wait_Loop, Log |
| `Handle_Tool_Result` | Traite une ligne retournee par un worker externe (ERR\|type\|reason\|path ou UNVERIFIED\|type\|reason\|path). | Report_Unverified, Dispatch_Quarantine |
| `Write_Tool_Worker_Script` | Genere Integrity_Worker.bat qui execute QPDF, FFPROBE ou 7z avec detection securisee des archives et suppression de TMP_OUT. Format de sortie : STATUS\|TYPE\|REASON\|PATH. | — |
| `Cleanup_Integrity_Temp` | Supprime les fichiers temporaires de parallelisation en fin d'etape 11. | — |
| `Report_Unverified` | Signale un fichier non verifiable (conserve en place), l'ajoute au CSV et nettoie les variables d'etat residuelles. | Write_Integrity_Report, Log |
| `Step_12_List_Long_File_Paths` | Identifie et journalise tous les fichiers dont le chemin complet depasse Max_Cmd_Path_Len (255 caracteres par defaut). | Start_Step, For_Each_File, Log, Log_Blank, Report_Long_Path |
| `Report_Long_Path` | Journalise un chemin depassant Max_Cmd_Path_Len. | String_Length, Log |
| `Step_13_List_Long_Folder_Paths` | Identifie et journalise tous les dossiers dont le chemin complet depasse Max_Cmd_Path_Len (255 par defaut) et les met en quarantaine selon Long_Path_Action. | Start_Step, For_Each_Folder, Log, Log_Blank, Handle_Long_Folder |
| `Handle_Long_Folder` | Journalise un dossier a chemin long puis, si Long_Path_Action vaut QUARANTINE, traite le dossier le plus haut qui depasse le seuil. | Report_Long_Path, String_Length, Log, Quarantine_Long_Folder |
| `Quarantine_Long_Folder` | Deplace un dossier a chemin long vers un nom court dans Quarantine_Run_Dir\_Long_Paths (ROBOCOPY gere les chemins longs). | Log, Quarantine_Long_Failed |
| `Quarantine_Long_Failed` | Compte et journalise l'echec du deplacement d'un dossier long. | Log |
| `Step_14_List_Files_With_Underscore` | Liste tous les fichiers dont le nom contient au moins un caractere underscore (_). | Start_Step, For_Each_File, Log_Underscore_Total, Log_Blank, Report_Underscore |
| `Report_Underscore` | Journalise un nom contenant _. | Count_Underscores, Log |
| `Count_Underscores` | Compte les _ de Item_Name. | String_Length |
| `Log_Underscore_Total` | Journalise le total. | Log |
| `Step_15_List_Folders_With_Underscore` | Liste tous les dossiers dont le nom contient au moins un caractere underscore (_). | Start_Step, For_Each_Folder, Log_Underscore_Total, Log_Blank, Report_Underscore |
| `Step_16_Generation_And_Updating_External_Test_Files` | Gate de version : si Script_Version a change (ou fichier version absent), regenere les 4 suites de tests externes (Unit, Integration, Regression, Usability) a partir des modeles et de eBibliothequeMetadata.ini, puis les execute et produit un rapport consolide. | Start_Step, Check_Version_Change, Log_Blank, Log, Step_16_Init, Step_16_Create_All_Test_Suites, Step_16_Run_All_Test_Suites, Step_16_Write_Summary_Log, Step_16_Report |
| `Step_16_Init` | Prepare les noms de fichiers de test et de resultat. | — |
| `Step_16_Create_All_Test_Suites` | Genere les quatre suites. | Step_16_Generate_Test_File |
| `Step_16_Generate_Test_File` | Genere la suite parametre 1 de type parametre 2. | Log, Step_16_Metadata_Missing, Step_16_Generation_Failed, Step_16_Generate_Unit_Testing, Step_16_Generate_Integration_Testing, Step_16_Generate_Regression_Testing, Step_16_Generate_Usability_Testing |
| `Step_16_Metadata_Missing` | Signale l'absence du fichier de metadonnees. | Log |
| `Step_16_Generation_Failed` | Compte un echec de generation. | — |
| `Step_16_Generate_Unit_Testing` | Ecrit le cas de test unitaire. | — |
| `Step_16_Generate_Integration_Testing` | Ecrit les cas de test des dependances. | — |
| `Step_16_Generate_Regression_Testing` | Ecrit le cas de test de stabilite de l'aide. | — |
| `Step_16_Generate_Usability_Testing` | Ecrit le cas de test d'utilisabilite. | — |
| `Step_16_Run_All_Test_Suites` | Lance uniquement la suite TestSuiteDetailled<Project_Name>.bat, qui execute elle-meme les six suites Unit, Integration, Regression, Usability, CheckVersionChange et Integrity (aucun doublon). Positionne eBibliotheque_Testing=1 (pas de recursion de l'étape 16) , les remet a vide ensuite, puis releve le statut des six suites dans leurs fichiers de resultat (Step_16_Read_Suite_Status). | Step_16_Run_Test, Step_16_Read_Suite_Status, Log_Blank |
| `Step_16_Read_Suite_Status` | Releve le statut d'une des six suites lancees par la suite Test. Lit Result_Project_Dir\Result<Type>Testing<Project_Name>.txt (ResultCheckVersionChange<Project_Name>.txt pour le type CheckVersionChange) : absent = NOT_RUN ; contient une ligne [FAIL] = FAIL ; sinon PASS. Ne relance aucune suite. Chaque suite en echec (FAIL) incremente Tests_Failed de 1, de sorte que le compteur donne le nombre de suites en echec. | Step_16_Set_Test_Status |
| `Step_16_Run_Test` | Execute la suite parametre 1 dans un CMD enfant et retient son statut (PASS, FAIL ou MISSING) sous le type parametre 2. 1) Si la suite n'existe pas dans Test_Project_Dir (premiere execution), elle est prise dans Generate_Run_Dir ; sinon statut MISSING. 2) Le dossier de travail horodate de la suite (Project_Name_TYPE_horodate) est cree par la suite elle-meme (=Test_Run_Dir). 3) Un code retour non nul donne FAIL ; seule l'absence de la suite (MISSING) incremente Tests_Failed ici, les echecs sont comptes suite par suite par Step_16_Read_Suite_Status. | Step_16_Set_Test_Status, Log |
| `Step_16_Set_Test_Status` | Memorise le statut parametre 2 du type parametre 1. | — |
| `Step_16_Count_Suites` | Calcule les compteurs de suites a partir des sept statuts (Unit, Integration, Regression, Usability, Integrity, CheckVersionChange, Test_Suite). Suites_Run = suites dont le statut n'est pas NOT_RUN ; Suites_Passed = statut PASS ; Suites_Failed = Suites_Run - Suites_Passed (FAIL ou MISSING). Files_* ne compte que les fichiers generes. | — |
| `Step_16_Write_Summary_Log` | Ecrit le rapport des tests. | Step_16_Count_Suites, Log |
| `Step_16_Report` | Journalise les compteurs de l'étape 16. | Log, Log_Blank |
| `Step_17_Generate_Documentation_With_Enterprise_Architect` | Gate de version (mode Real uniquement) : invoque via CSCRIPT les scripts Create_Repo_eBibliotheque.vbs (modele .eap UML/ArchiMate) et Create_Doc_eBibliotheque.vbs (documentation Word fonctionnelle et technique). | Start_Step, Check_Version_Change, Log_Blank, Log, Step_17_Failure, Create_Repository, Add_Word_Trusted_Location, Export_Model, Generate_Catalog |
| `Generate_Catalog` | Genere le catalogue Markdown des sous-routines dans Doc_Run_Dir, journalise la sortie du generateur et controle code, existence, taille. | Log, Generate_Catalog_Run |
| `Generate_Catalog_Run` | Execute le generateur et valide le fichier produit. | Log, Step_17_Failure |
| `Step_17_Failure` | Journalise Log_Msg, compte une erreur et bloque la memorisation de la version. | Log |
| `Create_Repository` | Cree le depot EA avec Create_Repo_*.vbs. | Log, Report_Errors, Relay_Journal_To_Log |
| `Export_Model` | Lance Create_Doc et interprete son code retour. | Log, Report_Errors, Relay_Journal_To_Log, Log_Blank |
| `Relay_Journal_To_Log` | Relaye chaque ligne de Journal_File vers la trace commune en conservant le format etape 17 : timestamp [Profile] [Step 17] [SEVERITY] message (pas de re-prefixage via :Log). | — |
| `Report_Errors` | Recopie les erreurs de CSCRIPT dans la trace commune. | — |
| `Step_18_Copy_Retained_Items` | Gate de version (mode Real) : deplace les fichiers retenus vers Library_Run_Dir en reproduisant l'arborescence, puis publie depot EA, documentation, tests generes et resultats dans leurs dossiers de sortie. | Start_Step, Log_Blank, Check_Version_Change, Backup_ReadMe, For_Each_File, Copy_Repo_Files, Copy_Doc_Folders, Copy_Generate_Files, Copy_Result_Files, Move_Library_Files |
| `Backup_ReadMe` | Copie ReadMe.md dans le dossier du depot de l'execution (Repo_Run_Dir). | Log |
| `Move_Library_Files` | Deplace un fichier vers la bibliotheque sans ecraser. | Set_Target_Dir, Resolve_Collision, Log, Move_Library_File_Duplicate, Move_Library_File_Simulated, Move_Library_File_Failed |
| `Move_Library_File_Duplicate` | Met en quarantaine un doublon de la bibliotheque. | Op_Quarantine |
| `Move_Library_File_Simulated` | Journalise le deplacement non applique. | Log |
| `Move_Library_File_Failed` | Journalise l'echec du deplacement. | Log |
| `Copy_Repo_Files` | Copie un depot EA absent des sorties. | Copy_File |
| `Copy_Doc_Folders` | Copy Word docs and related files from Doc_Run_Dir to target folder. | Copy_File |
| `Copy_File` | Copie un document vers le dossier cible et journalise le resultat. | Log, Copy_Failed |
| `Copy_Failed` | Compte et journalise un echec de copie. | Log |
| `Copy_Generate_Files` | Copie les tests generes du projet. | Copy_One_File |
| `Copy_Result_Files` | Copie les resultats de tests absents du projet. | Copy_One_File |
| `Copy_One_File` | Copie le fichier parametre 1 vers le dossier parametre 2 et journalise le resultat. | Log, Copy_One_File_Failed |
| `Copy_One_File_Failed` | Compte et journalise l'echec de copie d'un fichier. | Log |
| `Step_19_Generate_And_Update_All_Dashboards` | Gate de version (mode Real) : genere les pages HTML de tableau de bord (index, KPI, timestamp, une page par etape) a partir des compteurs et du journal, puis les publie dans Dashboard_Run_Dir et Dashboard_Project_Dir. | Start_Step, Check_Version_Change, Log_Blank, Log, Generate_Kpi_Dashboard, Generate_All_Steps_Dashboards, Copy_Dashboard_Files |
| `Generate_Kpi_Dashboard` | Compte fichiers/dossiers bibliotheque + causes (log). Ecrit dashboard-KPI.html puis copie vers dashboard-timestamp.html | For_Each_File, Count_In_Log, Ensure_Dashboard_Dir, Generate_Timestamp_Dashboard, Log, Count_Library_File |
| `Generate_Timestamp_Dashboard` | Indicateurs de l'execution : un fichier par ligne (dossier et taille). | Write_Html_Head, String_Length, For_Each_File, Write_Html_Foot, Append_Timestamp_Row |
| `Append_Timestamp_Row` | Ajoute la ligne du fichier Item_Path (chemin relatif et taille). | Html_Encode |
| `Generate_All_Steps_Dashboards` | Genere l'index et une page par etape. | Ensure_Dashboard_Dir, Generate_Dashboard_Index, Generate_Step_Page |
| `Ensure_Dashboard_Dir` | Verifie le dossier des tableaux de bord. | Log |
| `Write_Html_Head` | Ecrit l'en-tete HTML de parametre 1 avec le titre parametre 2. | — |
| `Write_Html_Foot` | Ferme la page HTML parametre 1. | — |
| `Generate_Dashboard_Index` | Genere index.html. | Html_Encode, Write_Html_Head, Append_Dir_Row, Append_Step_Card, Write_Html_Foot |
| `Append_Dir_Row` | Ajoute la ligne d'un dossier a la page. | Html_Encode |
| `Append_Step_Card` | Ajoute la carte de l'étape parametre 2. | — |
| `Generate_Step_Page` | Genere la page de l'étape parametre 1. | Write_Html_Head, Write_Html_Foot |
| `Html_Encode` | Encode parametre 1 pour HTML dans la variable parametre 2. | — |
| `Copy_Dashboard_Files` | Publie les pages HTML de parametre 1 vers parametre 2. | Copy_One_Html_File |
| `Copy_One_Html_File` | Copie une page HTML. | Log, Copy_One_Html_Failed |
| `Copy_One_Html_Failed` | Journalise l'echec de copie d'une page. | Log |
| `Step_20_Clean_Remaining_Empty_Folders` | Dernier nettoyage : supprime tous les dossiers devenus vides apres les deplacements de l'etape 18. | Delete_If_Empty_Folder, Start_Step, For_Each_Folder |
| `Start_Step` | Initialise le contexte d'une etape. Parametre parametre 1 = Step_Name_NN (format "NN-Titre descriptif") Produit Step_Num, Step_Title, Step_Tag = "Step NN : Titre" Reset ERRORLEVEL (VER >NUL) puis journalise [START] | Log |
| `Build_File_List` | Ecrit dans parametre 1 la liste des fichiers non exclus. | Filter_Excluded_Files |
| `Build_Folder_List` | Ecrit dans parametre 1 la liste des dossiers non exclus, les plus profonds d'abord. | Filter_Excluded |
| `For_Each_File` | Parcourt tous les fichiers de Source_Dir. parametre 1 = nom du label a appeler (ex: Check_Banned_Extension) Item_Path est positionne avant chaque CALL :parametre 1 | Delete_If_Empty_File, Check_Banned_Extension, Rename_One_File, Normalize_Extension, Add_Size_Entry, Report_Long_Path, Report_Underscore, Move_Library_Files, Append_Timestamp_Row, Build_File_List, Count_Library_File, Review_One_File |
| `For_Each_Folder` | Parcourt les dossiers (les plus profonds d'abord via SORT /R). Utile pour supprimer les dossiers vides du bas vers le haut. | Check_Folder_Access, Delete_If_Empty_Folder, Rename_One_Folder, Add_Folder_Signature, Handle_Long_Folder, Report_Underscore, Build_Folder_List |
| `Format_Step_17_Log` | Met en forme les lignes de journal de l'etape 17 comme les VBS : [SEVERITE Libelle] detail ; la ligne [START] reste inchangee. | — |
| `Classify_Log` | Pour les severites WARN et ERROR, enrichit la ligne de journal avec CAT (CONFIG, PERF, EXCEPTION, DATA, GENERAL), GRAVITY (CRITICAL, MAJOR, MINOR), ROOT_CAUSE et IMPACT. | — |
| `Log` | Journalisation centrale. Prefixe : [Profile] [Step_Tag] [INFO\|WARN\|ERROR\|DEBUG] puis contenu de Log_Msg Ecrit dans Log_File si defini ; echo console sauf si Quiet_Mode Pas de SETLOCAL : plus rapide lorsque des milliers de lignes sont loguees | Make_Timestamp, Classify_Log, Format_Step_17_Log |
| `Log_Blank` | Ecrit une ligne vide. | — |
| `Prepare_Exclusions` | Prepare Excl.pat et Excl_Mid.pat depuis ExcludedFolders.txt. Les entrees deja comprises dans Source_Dir sont ignorees (sinon tout serait exclu). | Add_Exclusion |
| `Add_Exclusion` | Ajoute le motif d'un dossier exclu. | Exclusion_Skipped |
| `Exclusion_Skipped` | Ignore une exclusion presente dans le chemin source. | Log |
| `Filter_Excluded` | Retire de la liste parametre 1 les dossiers exclus. | — |
| `Filter_Excluded_Files` | Retire de la liste parametre 1 le contenu des dossiers exclus. | — |
| `Check_Token_File` | Verifie que Token_File contient au moins une entree. | Log |
| `Prepare_Special_Tokens` | Prepare les caracteres a remplacer et les separateurs ~ et !. | — |
| `Split_Chars` | Remplace par un espace les separateurs ~ et ! de Clean_Value. | — |
| `Split_Loop` | Boucle de remplacement de Split_Chars. | Split_Loop |
| `Clean_Name` | Nettoie Clean_Value (caracteres speciaux et espaces). | Split_Chars, Collapse_Spaces |
| `Collapse_Spaces` | Reduit les espaces repetes et ceux des extremites. | Collapse_Spaces, Collapse_Done |
| `Collapse_Done` | Retourne le nom nettoye dans Clean_Value. | — |
| `Resolve_Collision` | Calcule Final_Name sans ecraser ; Same_Content=1 si identique. | — |
| `Resolve_Collision_Loop` | Teste le nom candidat. | Resolve_Collision_Dir, Resolve_Collision_Next |
| `Resolve_Collision_Dir` | Compare deux dossiers de meme nom. | Compare_Folders, Resolve_Collision_Next |
| `Resolve_Collision_Next` | Essaie le suffixe _N suivant. | Resolve_Collision_Loop |
| `String_Length` | Retourne dans parametre 2 la longueur de la variable parametre 1. | — |
| `Compare_Folders` | Is_Duplicate=1 si Dir_A et Dir_B ont la meme arborescence et les memes contenus. | String_Length, Write_Relative, Compare_Rel_Dir |
| `Write_Relative` | Ecrit dans parametre 2 les chemins de parametre 1 sans leurs parametre 3 premiers caracteres. | — |
| `Compare_Rel_Dir` | Compare les fichiers du sous-dossier parametre 1. | List_Dir_Files, Size_Group_Step |
| `List_Dir_Files` | Ecrit dans parametre 2 taille et nom des fichiers de parametre 1. | — |
| `Size_Group_Step` | Apparie les fichiers d'une meme taille. | Add_Pool, Match_One |
| `Add_Pool` | Ajoute un candidat du dossier B. | — |
| `Match_One` | Cherche un equivalent du fichier parametre 1. | — |
| `Match_Loop` | Compare le fichier aux candidats libres. | Match_Loop, Match_Done |
| `Match_Done` | Marque la difference si aucun equivalent. | — |
| `Op_Quarantine` | Deplace Item_Path en quarantaine (motif : Item_Reason). | Log, Set_Target_Dir, Resolve_Collision, Op_Failed |
| `Op_Delete` | Supprime Item_Path (motif : Item_Reason). | Log, Op_Failed, Op_Deleted |
| `Set_Target_Dir` | Calcule Target_Dir en reproduisant l'arborescence source. | — |
| `Op_Delete_Empty_Folder` | Supprime un dossier reellement vide. | Log, Op_Failed |
| `Op_Deleted` | Compte et journalise la suppression. | Log |
| `Op_Failed` | Compte et journalise l'echec d'une operation. | Log |
| `Find_Integrity_Tools` | Recherche QPDF, FFPROBE et 7-Zip une seule fois par execution en mode FULL. | — |
| `Read_Centiseconds` | Convertit l'heure courante %TIME% en centiemes de seconde depuis minuit et la stocke dans la variable %1. | — |
| `Read_Header` | Lit les 8 premiers octets. | — |
| `Check_Txt_File` | Controle un fichier texte. | Read_Header |
| `Count_Library_File` | Compte un fichier par format. | — |
| `Count_In_Log` | Compte dans Log_File les lignes contenant parametre 1 ; resultat dans parametre 2. Utilise FIND /C. Coultux sur de tres gros journaux (evite en generation HTML etape). | — |
| `Review_Files` | Ouvre le tableau de bord et liste 10 fichiers retenus. | For_Each_File, Review_One_File |
| `Review_One_File` | Journalise un fichier retenu. | Log |
| `Show_Summary` | Affiche le bilan du traitement. | Log, Log_Blank |
| `Normalize_Dir_Path` | Convertit la variable parametre 1 en chemin absolu sans barre finale. | — |
| `Validate_Prefix` | Refuse un prefixe vide ou contenant un separateur. | Prefix_Invalid |
| `Prefix_Invalid` | Signale un prefixe invalide. | — |
| `Validate_Long_Path_Options` | Refuse une action inconnue ou un seuil hors de 100 a 32000. | Long_Path_Invalid |
| `Long_Path_Invalid` | Signale une option de chemin long invalide. | — |
| `Validate_Retention_Days` | Exige un entier positif ou nul. | Retention_Invalid |
| `Retention_Invalid` | Signale une retention invalide. | — |
| `Validate_Mmdd` | Exige une date au format MMJJ. | Mmdd_Invalid |
| `Mmdd_Invalid` | Signale une date invalide. | — |
| `Ensure_Directories` | Verifie la source et cree les autres dossiers. | — |
| `Setup_Logger` | Cree le fichier journal. | — |
| `Select_Scratch_Dir` | Evite la limite Windows de 260 caracteres : FC, CERTUTIL et FINDSTR echouent au-dela et les fichiers sains paraissaient corrompus. Si File_System_Run_Dir depasse Max_Scratch_Path_Len, un dossier court sous File_System_Run_Dir le remplace (supprime en fin d'execution). | String_Length |
| `Prepare_Run_Directories` | Calcule et cree les dossiers horodates de l'execution. | Select_Scratch_Dir |
| `Run_Purge_Policies` | Applique les purges par retention ou forcees. | Get_Current_Date, Compute_Purge_Window, Purge_Dirs, Purge_Logs |
| `Compute_Purge_Window` | Calcule la fenetre de purge. | Test_Purge_Window |
| `Test_Purge_Window` | Indique si la date du jour est dans la fenetre. | — |
| `Purge_Dirs` | Purge les dossiers d'execution anciens. | Purge_One_Item, Purge_Dirs_Forced |
| `Purge_Dirs_Forced` | Purge tous les dossiers d'execution. | Purge_One_Item |
| `Purge_Logs` | Purge les journaux anciens. | Purge_One_Item, Purge_Logs_Forced |
| `Purge_Logs_Forced` | Purge tous les journaux. | Purge_One_Item |
| `Purge_One_Item` | Supprime un element hors execution courante. | Op_Delete |
| `Make_Timestamp` | Produit YYYY-MM-DD_HH-MM-SS dans la variable nommee parametre 1 (date via Get_Current_Date, heure via %TIME%). | Get_Current_Date |
| `Get_Current_Date` | Retourne dans parametre 1 la date AAAAMMJJ. | Date_Format |
| `Date_Format` | Met en forme la date. | — |
| `Add_Word_Trusted_Location` | Prepare Word pour la documentation sans fenetre : desactive l'avertissement des champs INCLUDETEXT/INCLUDEPICTURE et declare le dossier parametre 1 comme emplacement de confiance (sous-dossiers inclus) sans ecraser les emplacements existants. | Find_Free_Word_Location |
| `Find_Free_Word_Location` | Cherche le premier emplacement LocationN libre dans le registre Word, y enregistre Trusted_Path (sous-dossiers autorises) et ferme le SETLOCAL de Add_Word_Trusted_Location. | Find_Free_Word_Location |

### `Run_All_Tests.bat`

| Sous-routine | Rôle | Appelle |
|:--|:--|:--|
| `Show_Help` | Affiche l'aide de Run_All_Tests (option /?). | — |
| `Initialize` | Initialise les variables et determine Root_Dir (dossier de ce script). Project_List : projets dont la suite est lancee, separes par des espaces. Pour ajouter BookMetadataRenamer : Project_List=eBibliotheque BookMetadataRenamer | Show_Help, Run_Project, Show_Results |
| `Run_Project` | Lance la Test Suite du projet parametre 1 puis son smoke test /?. 1) Programme attendu : Root_Dir\<Projet>.bat (sinon echec du projet). 2) Suite attendue : Root_Dir\Test\<Projet>\Test<Projet>.bat. 3) Cree Test_Suites_Root_Run_Dir horodate (un seul dossier pour toutes les suites du projet) ; la suite Test lance ensuite Unit, Integration, Regression et Usability dans ce meme dossier. 4) Chaque lancement a lieu dans un CMD enfant : le bilan final s'affiche meme si un script se termine par EXIT. | Record_Result, Smoke_Test, Make_Timestamp |
| `Smoke_Test` | Lance l'aide (/?) du programme du projet et memorise son code. | — |
| `Record_Result` | Ajoute une ligne de bilan pour le projet courant et met a jour Exit_Code (1 si la suite ou le smoke test de l'aide a echoue). | — |
| `Show_Results` | Affiche le bilan global et quitte avec Exit_Code (0 = tout passe). | Show_Result_Line |
| `Show_Result_Line` | Affiche la ligne de bilan numero parametre 1. | — |
| `Make_Timestamp` | Retourne dans la variable parametre 1 la date AAAA-MM-JJ_HH-MM-SS. | Get_Current_Date |
| `Get_Current_Date` | Retourne dans parametre 1 la date AAAAMMJJ. | Date_Format |
| `Date_Format` | Met en forme la date. | — |

### `EA/eBibliotheque/Generate_Catalog_eBibliotheque.bat`

| Sous-routine | Rôle | Appelle |
|:--|:--|:--|
| `Show_Help` | Sous-routine Show Help. | — |
| `Initialize` | Sous-routine Initialize. | Make_Timestamp |
| `Parse_Arguments` | Sous-routine Parse Arguments. | Arguments_Done, Show_Help, Parse_Arguments |
| `Arguments_Done` | Sous-routine Arguments Done. | Extract_Catalog |
| `Make_Timestamp` | Produit YYYY-MM-DD_HH-MM-SS dans la variable nommee parametre 1. | — |
| `Extract_Catalog` | Parcourt eBibliotheque.bat, extrait les blocs REM :Label et genere un fichier Markdown structure (etapes 01-20 + catalogue complet). | Extract_One_Step |
| `Extract_One_Step` | Ajoute une ligne de tableau pour Step_XX si le bloc existe. | Step_Role_Search |
| `Step_Role_Search` | Sous-routine Step Role Search. | — |

### `Test/eBibliotheque/IntegrationTestingeBibliotheque.bat`

| Sous-routine | Rôle | Appelle |
|:--|:--|:--|
| `Show_Help` | Affiche l'aide de la suite. | — |
| `Initialize` | Initialise les variables de la suite. | — |
| `Parse_Arguments` | Lit la ligne de commande. | Arguments_Done, Help_Exit, Next_Argument |
| `Next_Argument` | Passe a l'argument suivant. | Parse_Arguments |
| `Help_Exit` | Affiche l'aide et quitte avec le code 0. | Show_Help |
| `Arguments_Done` | Resout les dossiers et prepare le dossier de travail. | Make_Timestamp, Run_Tests |
| `Run_Tests` | Execute les scenarios de la suite. | Make_File, Run_Target, Verify_Exit_Code, Verify_Exists, Verify_Folder_Empty, Verify_Not_Found, Verify_Contains, Verify_Found, Finish_Tests |
| `Run_Target` | Execute eBibliotheque.bat et capture la sortie dans parametre 1. | — |
| `Write_Result` | Ajoute une ligne au fichier de resultats. | — |
| `Log_Pass` | Compte et journalise un succes. | Write_Result |
| `Log_Fail` | Compte et journalise un echec. | Write_Result |
| `Verify_Exit_Code` | Verifie le code retour attendu parametre 1. | Log_Pass, Log_Fail |
| `Verify_Contains` | Verifie que parametre 1 contient parametre 2. | Log_Fail, Log_Pass |
| `Verify_Exists` | Verifie que parametre 1 existe. | Log_Pass, Log_Fail |
| `Verify_Found` | Verifie qu au moins un element correspond. | Log_Fail, Log_Pass |
| `Verify_Not_Found` | Verifie qu aucun element ne correspond. | Log_Pass, Log_Fail |
| `Verify_Folder_Empty` | Verifie que le dossier est vide. | Log_Pass, Log_Fail |
| `Make_File` | Cree le fichier parametre 1 avec le contenu parametre 2. | — |
| `Finish_Tests` | Ecrit le bilan et retourne le code de la suite. | Write_Result |
| `Make_Timestamp` | Retourne dans la variable parametre 1 la date AAAA-MM-JJ_HH-MM-SS. | Get_Current_Date |
| `Get_Current_Date` | Retourne dans parametre 1 la date AAAAMMJJ. | Date_Format |
| `Date_Format` | Met en forme la date. | — |

### `Test/eBibliotheque/RegressionTestingeBibliotheque.bat`

| Sous-routine | Rôle | Appelle |
|:--|:--|:--|
| `Show_Help` | Affiche l'aide de la suite. | — |
| `Initialize` | Initialise les variables de la suite. | — |
| `Parse_Arguments` | Lit la ligne de commande. | Arguments_Done, Help_Exit, Next_Argument |
| `Next_Argument` | Passe a l'argument suivant. | Parse_Arguments |
| `Help_Exit` | Affiche l'aide et quitte avec le code 0. | Show_Help |
| `Arguments_Done` | Resout les dossiers et prepare le dossier de travail. | Make_Timestamp, Run_Tests |
| `Run_Tests` | Execute les scenarios de la suite. | Make_File, Run_Target, Log_Pass, Log_Fail, Verify_Folder_Empty, Verify_Found, Verify_No_Match, Finish_Tests |
| `Run_Target` | Execute eBibliotheque.bat et capture la sortie dans parametre 1. | — |
| `Write_Result` | Ajoute une ligne au fichier de resultats. | — |
| `Log_Pass` | Compte et journalise un succes. | Write_Result |
| `Log_Fail` | Compte et journalise un echec. | Write_Result |
| `Verify_Found` | Verifie qu au moins un element correspond. | Log_Fail, Log_Pass |
| `Verify_Folder_Empty` | Verifie que le dossier est vide. | Log_Pass, Log_Fail |
| `Verify_No_Match` | Verifie l absence du motif. | Log_Pass, Log_Fail |
| `Make_File` | Cree le fichier parametre 1 avec le contenu parametre 2. | — |
| `Finish_Tests` | Ecrit le bilan et retourne le code de la suite. | Write_Result |
| `Make_Timestamp` | Retourne dans la variable parametre 1 la date AAAA-MM-JJ_HH-MM-SS. | Get_Current_Date |
| `Get_Current_Date` | Retourne dans parametre 1 la date AAAAMMJJ. | Date_Format |
| `Date_Format` | Met en forme la date. | — |

### `Test/eBibliotheque/TesteBibliotheque.bat`

| Sous-routine | Rôle | Appelle |
|:--|:--|:--|
| `Show_Help` | Affiche l'aide de la suite. | — |
| `Initialize` | Initialise les variables de la suite. | — |
| `Parse_Arguments` | Lit la ligne de commande. | Arguments_Done, Help_Exit, Next_Argument |
| `Next_Argument` | Passe a l'argument suivant. | Parse_Arguments |
| `Help_Exit` | Affiche l'aide et quitte avec le code 0. | Show_Help |
| `Arguments_Done` | Resout les dossiers et prepare le dossier de travail. | Make_Timestamp |
| `Main` | Point d'entree de la suite. | Say, Run_One_Test, Show_Summary |
| `Run_One_Test` | Execute une suite et releve ses compteurs. | Say_Loud, Record_Test |
| `Record_Test` | Enregistre le statut d'une suite. | Say_Loud |
| `Show_Summary` | Affiche le bilan global. | Say, Show_Result_Line |
| `Show_Result_Line` | Affiche la ligne de resultat d une suite. | Say |
| `Say` | Affiche un message sauf en mode /QUIET. | — |
| `Say_Loud` | Affiche un message important. | — |
| `Make_Timestamp` | Retourne dans la variable parametre 1 la date AAAA-MM-JJ_HH-MM-SS. | Get_Current_Date |
| `Get_Current_Date` | Retourne dans parametre 1 la date AAAAMMJJ. | Date_Format |
| `Date_Format` | Met en forme la date. | — |

### `Test/eBibliotheque/UnitTestingeBibliotheque.bat`

| Sous-routine | Rôle | Appelle |
|:--|:--|:--|
| `Show_Help` | Affiche l'aide de la suite. | — |
| `Initialize` | Initialise les variables de la suite. | — |
| `Parse_Arguments` | Lit la ligne de commande. | Arguments_Done, Help_Exit, Next_Argument |
| `Next_Argument` | Passe a l'argument suivant. | Parse_Arguments |
| `Help_Exit` | Affiche l'aide et quitte avec le code 0. | Show_Help |
| `Arguments_Done` | Resout les dossiers et prepare le dossier de travail. | Make_Timestamp, Run_Tests |
| `Run_Tests` | Execute les scenarios de la suite. | Make_Root, Run_Target, Verify_Exit_Code, Verify_Contains, Verify_Exists, Finish_Tests |
| `Run_Target` | Execute eBibliotheque.bat et capture la sortie dans parametre 1. | — |
| `Write_Result` | Ajoute une ligne au fichier de resultats. | — |
| `Log_Pass` | Compte et journalise un succes. | Write_Result |
| `Log_Fail` | Compte et journalise un echec. | Write_Result |
| `Verify_Exit_Code` | Verifie le code retour attendu parametre 1. | Log_Pass, Log_Fail |
| `Verify_Contains` | Verifie que parametre 1 contient parametre 2. | Log_Fail, Log_Pass |
| `Verify_Exists` | Verifie que parametre 1 existe. | Log_Pass, Log_Fail |
| `Make_Root` | Cree une racine de projet isolee. | — |
| `Finish_Tests` | Ecrit le bilan et retourne le code de la suite. | Write_Result |
| `Make_Timestamp` | Retourne dans la variable parametre 1 la date AAAA-MM-JJ_HH-MM-SS. | Get_Current_Date |
| `Get_Current_Date` | Retourne dans parametre 1 la date AAAAMMJJ. | Date_Format |
| `Date_Format` | Met en forme la date. | — |

### `Test/eBibliotheque/UsabilityTestingeBibliotheque.bat`

| Sous-routine | Rôle | Appelle |
|:--|:--|:--|
| `Show_Help` | Affiche l'aide de la suite. | — |
| `Initialize` | Initialise les variables de la suite. | — |
| `Parse_Arguments` | Lit la ligne de commande. | Arguments_Done, Help_Exit, Next_Argument |
| `Next_Argument` | Passe a l'argument suivant. | Parse_Arguments |
| `Help_Exit` | Affiche l'aide et quitte avec le code 0. | Show_Help |
| `Arguments_Done` | Resout les dossiers et prepare le dossier de travail. | Make_Timestamp, Run_Tests |
| `Run_Tests` | Execute les scenarios de la suite. | Make_File, Run_Target, Verify_Exit_Code, Verify_Contains, Verify_Exists, Verify_Output_Empty, Verify_Found, Verify_Not_Found, Finish_Tests |
| `Run_Target` | Execute eBibliotheque.bat et capture la sortie dans parametre 1. | — |
| `Write_Result` | Ajoute une ligne au fichier de resultats. | — |
| `Log_Pass` | Compte et journalise un succes. | Write_Result |
| `Log_Fail` | Compte et journalise un echec. | Write_Result |
| `Verify_Exit_Code` | Verifie le code retour attendu parametre 1. | Log_Pass, Log_Fail |
| `Verify_Contains` | Verifie que parametre 1 contient parametre 2. | Log_Fail, Log_Pass |
| `Verify_Exists` | Verifie que parametre 1 existe. | Log_Pass, Log_Fail |
| `Verify_Found` | Verifie qu au moins un element correspond. | Log_Fail, Log_Pass |
| `Verify_Not_Found` | Verifie qu aucun element ne correspond. | Log_Pass, Log_Fail |
| `Verify_Output_Empty` | Verifie qu aucune sortie n est produite. | Log_Pass, Log_Fail |
| `Make_File` | Cree le fichier parametre 1 avec le contenu parametre 2. | — |
| `Finish_Tests` | Ecrit le bilan et retourne le code de la suite. | Write_Result |
| `Make_Timestamp` | Retourne dans la variable parametre 1 la date AAAA-MM-JJ_HH-MM-SS. | Get_Current_Date |
| `Get_Current_Date` | Retourne dans parametre 1 la date AAAAMMJJ. | Date_Format |
| `Date_Format` | Met en forme la date. | — |

### `EA/eBibliotheque/Create_Repo_eBibliotheque.vbs`

| Sous-routine | Rôle | Appelle |
|:--|:--|:--|
| `Run_Main` | Enchaine les etapes et associe a chacune son code retour. | Fill_Model, Get_Env, Write_Journal |
| `Fill_Model` | Cree les packages, elements, liens et diagrammes de test. | Create_Package, Create_Element, Create_Link, Create_Diagram |
| `Create_Package` | Cree un sous-package. | — |
| `Create_Element` | Cree un element avec son stereotype et une note. | — |
| `Create_Link` | Cree un connecteur, puis applique son stereotype apres la premiere sauvegarde. | — |
| `Create_Diagram` | Cree un diagramme et y place les elements cote a cote. | — |
| `Get_Env` | Retourne la valeur d'une variable d'environnement, ou une chaine vide si absente. | — |
| `Resolve_Journal_File` | Chemin du journal : variable Journal_File, sinon Log_Dir\Export_Journal_Repo_And_Doc_<prefixe><horodatage>.log. | Get_Env, Format_Date_Time |
| `Create_Folder` | Cree un dossier et ses parents manquants. | — |
| `Write_Journal` | Affiche un message horodate et l'ajoute au journal et a la trace. WARN compte un avertissement ; DEBUG exige /Debug. | Append_Line, Format_Date_Time |
| `Append_Line` | Ajoute une ligne a un fichier (Unicode ou ANSI) puis le ferme. Une erreur d'ecriture n'arrete pas le traitement. | Create_Folder |
| `Format_Date_Time` | Date et heure courantes au format AAAA-MM-JJ_HH-MM-SS. | Format_Two_Digits |
| `Format_Two_Digits` | Complete un nombre a deux chiffres avec un zero. | — |

### `EA/eBibliotheque/Create_Doc_eBibliotheque.vbs`

| Sous-routine | Rôle | Appelle |
|:--|:--|:--|
| `Run_Main` | Enchaine les etapes et associe a chacune son code retour. | Check_Step, Finish_Run, Initialize_Tables, Read_Parameters, Prepare_Output, Open_Model, Extract_Model, Resolve_Connectors, Build_Coverage, Write_All_Csv, Generate_Ea_Reports, Build_Word_Document |
| `Check_Step` | Arrete le traitement avec le code de l'etape si une erreur est survenue. | Finish_Run, Write_Journal |
| `Abort_Run` | Journalise une erreur et termine avec le code demande. | Finish_Run, Write_Journal |
| `Finish_Run` | Ferme Word et EA, supprime la copie de travail, ecrit le temoin de succes et quitte. | Write_Journal |
| `Initialize_Tables` | Cree les tables de donnees et les index en memoire. | New_Table |
| `Get_Option` | Valeur d'une option /Nom:valeur de la ligne de commande, ou chaine vide. | — |
| `Read_Parameters` | Lit les options, applique les variables de l'orchestrateur et valide les fichiers. | Abort_Run, Get_Option, Get_Env |
| `Prepare_Output` | Cree les dossiers de sortie et retire l'ancien temoin de succes. | Create_Folder, Write_Journal |
| `Open_Model` | Ouvre avec EA une copie du depot ; l'original n'est jamais modifie. | Abort_Run, Write_Journal |
| `Extract_Model` | Parcourt tous les packages et controle que des donnees et des PNG ont ete produits. | Abort_Run, Process_Package_Safely, Write_Journal |
| `Process_Package_Safely` | Traite un package ; une erreur est signalee sans arreter le reste. | Walk_Package, Write_Journal |
| `Walk_Package` | Enregistre un package puis traite ses diagrammes, elements et sous-packages. | Process_Package_Safely, Process_Element, Process_Diagram, Add_Row, Write_Journal |
| `Process_Element` | Extrait un element UML ou ArchiMate : attributs, operations, connecteurs, contenu. | Get_Link_Stereotype, Get_Level, Process_Diagram, Add_Row |
| `Get_Link_Stereotype` | Stereotype d'un connecteur, avec repli sur StereotypeEx puis FQStereotype. | — |
| `Get_Level` | Classe un element : Exigence, Test, Fonctionnel, Application, Technique ou Autre. | — |
| `Get_Diagram_Category` | Classe un diagramme : UML, ArchiMate ou Autre. | — |
| `Process_Diagram` | Exporte un diagramme en PNG et l'enregistre. | Get_Diagram_Category, Get_Safe_File_Name, Add_Row, Write_Journal |
| `Get_Safe_File_Name` | Remplace les caracteres interdits dans un nom de fichier (60 caracteres au plus). | — |
| `Load_Element` | Ajoute a l'index un element non encore parcouru ; False s'il n'existe pas. | Get_Level |
| `Is_Trace_Link` | Vrai si le lien compte pour la tracabilite. La source realise, verifie ou sert la cible. | — |
| `Resolve_Connectors` | Construit la table des connecteurs, les liens de tracabilite et l'index amont. | Load_Element, Is_Trace_Link, Add_Row, Write_Journal |
| `Build_Coverage` | Parcours en largeur, protege contre les cycles, qui calcule la couverture de chaque exigence. | Add_Row, Write_Journal |
| `New_Table` | Cree une table en memoire ; la ligne 0 contient l'en-tete. | — |
| `To_Single_Line` | Retire retours a la ligne et tabulations d'une valeur. | — |
| `Add_Row` | Ajoute une ligne nettoyee a une table. | To_Single_Line |
| `Write_Csv` | Ecrit une table en CSV UTF-8, separateur point-virgule, formules neutralisees. | — |
| `Write_All_Csv` | Ecrit les huit fichiers CSV. | Write_Csv, Write_Journal |
| `Generate_Ea_Reports` | Genere les rapports fonctionnel et technique a partir des templates EA. | Generate_Family |
| `Generate_Family` | Genere les parties d'une famille : package indique, sinon toutes les vues. | Abort_Run, Generate_Part, Write_Journal |
| `Generate_Part` | Genere un rapport RTF pour un package. | Write_Journal |
| `Get_Document_End` | Retourne la position d'insertion a la fin du document Word. | — |
| `Add_Paragraph` | Ajoute un paragraphe avec un style Word. | Get_Document_End |
| `Add_Break` | Ajoute un saut de page ou de section. | Get_Document_End |
| `Set_Last_Section_Orientation` | Change l'orientation de la derniere section. | — |
| `Insert_Parts` | Insere dans Word les rapports generes par EA. | Get_Document_End, Write_Journal |
| `Insert_Table` | Insere une table de donnees sous forme de tableau Word. | Get_Document_End, Add_Paragraph |
| `Insert_Pictures` | Insere les diagrammes PNG ajustes a la page. | Get_Document_End, Add_Paragraph |
| `Build_Word_Document` | Assemble le document final : sommaire, specifications, matrices et diagrammes. | Abort_Run, Get_Document_End, Add_Paragraph, Add_Break, Set_Last_Section_Orientation, Insert_Parts, Insert_Table, Insert_Pictures, Write_Journal, Format_Date_Time |
| `Get_Env` | Retourne la valeur d'une variable d'environnement, ou une chaine vide si absente. | — |
| `Resolve_Journal_File` | Chemin du journal : variable Journal_File, sinon Log_Dir\Export_Journal_Repo_And_Doc_<prefixe><horodatage>.log. | Get_Env, Format_Date_Time |
| `Create_Folder` | Cree un dossier et ses parents manquants. | — |
| `Write_Journal` | Affiche un message horodate et l'ajoute au journal et a la trace. WARN compte un avertissement ; DEBUG exige /Debug. | Append_Line, Format_Date_Time |
| `Append_Line` | Ajoute une ligne a un fichier (Unicode ou ANSI) puis le ferme. Une erreur d'ecriture n'arrete pas le traitement. | Create_Folder |
| `Format_Date_Time` | Date et heure courantes au format AAAA-MM-JJ_HH-MM-SS. | Format_Two_Digits |
| `Format_Two_Digits` | Complete un nombre a deux chiffres avec un zero. | — |

## Appendix C — Subroutine catalog (English)

### `eBibliotheque.bat`

| Subroutine | Calls | Called by |
|:--|:--|:--|
| `Show_Help` | — | Parse_Arguments, Help_Exit |
| `Initialize` | — | — |
| `Parse_Arguments` | Show_Help, Arguments_Done, Help_Exit, Set_Profile, Next_Argument | Next_Argument |
| `Set_Profile` | Profile_Conflict, Next_Argument | Parse_Arguments |
| `Profile_Conflict` | — | Set_Profile |
| `Next_Argument` | Parse_Arguments | Parse_Arguments, Set_Profile |
| `Help_Exit` | Show_Help | Parse_Arguments |
| `Arguments_Done` | Normalize_Dir_Path, Validate_Prefix, Validate_Retention_Days, Validate_Long_Path_Options, Validate_Mmdd | Parse_Arguments |
| `Main` | Check_Source | — |
| `Check_Source` | Ensure_Directories, Make_Timestamp, Setup_Logger, Prepare_Run_Directories, Prepare_Exclusions, String_Length, Log, Log_Blank, Run_Purge_Policies, Run_All_Steps, Save_Script_Version, Review_Files, Show_Summary | Main |
| `Run_All_Steps` | Step_01_Discard_Inaccessible_Folders, Step_02_Clean_Empty_Items, Step_03_Discard_Banned_Extensions, Step_04_Discard_Unwanted_Folders, Step_05_Discard_Unwanted_Files, Step_06_Rename_Files, Step_07_Rename_Folders, Step_08_Clean_Empty_Folders, Step_09_Discard_Duplicate_Folders, Step_10_Discard_Duplicate_Files, Step_11_Check_File_Integrity, Step_12_List_Long_File_Paths, Step_13_List_Long_Folder_Paths, Step_14_List_Files_With_Underscore, Step_15_List_Folders_With_Underscore, Step_16_Generation_And_Updating_External_Test_Files, Step_17_Generate_Documentation_With_Enterprise_Architect, Step_18_Copy_Retained_Items, Step_19_Generate_And_Update_All_Dashboards, Step_20_Clean_Remaining_Empty_Folders | Check_Source |
| `Check_Version_Change` | Log, Make_Timestamp | Step_16_Generation_And_Updating_External_Test_Files, Step_17_Generate_Documentation_With_Enterprise_Architect, Step_18_Copy_Retained_Items, Step_19_Generate_And_Update_All_Dashboards |
| `Save_Script_Version` | Log | Check_Source |
| `Step_01_Discard_Inaccessible_Folders` | Start_Step, For_Each_Folder, Log_Blank, Check_Folder_Access | Run_All_Steps |
| `Check_Folder_Access` | Folder_Inaccessible | Step_01_Discard_Inaccessible_Folders, For_Each_Folder |
| `Folder_Inaccessible` | Op_Quarantine | Check_Folder_Access |
| `Step_02_Clean_Empty_Items` | Start_Step, For_Each_File, For_Each_Folder, Log_Blank, Delete_If_Empty_File, Delete_If_Empty_Folder | Run_All_Steps |
| `Delete_If_Empty_File` | Op_Delete | Step_02_Clean_Empty_Items, For_Each_File |
| `Delete_If_Empty_Folder` | Op_Delete_Empty_Folder | Step_02_Clean_Empty_Items, Step_08_Clean_Empty_Folders, Step_20_Clean_Remaining_Empty_Folders, For_Each_Folder |
| `Step_03_Discard_Banned_Extensions` | Start_Step, For_Each_File, Log_Blank, Check_Banned_Extension | Run_All_Steps |
| `Check_Banned_Extension` | Op_Quarantine | Step_03_Discard_Banned_Extensions, For_Each_File |
| `Step_04_Discard_Unwanted_Folders` | Start_Step, Check_Token_File, Run_Unwanted_List, Log_Blank | Run_All_Steps |
| `Step_05_Discard_Unwanted_Files` | Start_Step, Log, Append_Banned_Line, Check_Token_File, Run_Unwanted_List, Log_Blank | Run_All_Steps |
| `Run_Unwanted_List` | Build_File_List, Build_Folder_List, Build_Name_Index, Unwanted_Plain, Unwanted_Wild | Step_04_Discard_Unwanted_Folders, Step_05_Discard_Unwanted_Files |
| `Append_Banned_Line` | — | Step_05_Discard_Unwanted_Files |
| `Build_Name_Index` | Append_Name_Index | Run_Unwanted_List |
| `Append_Name_Index` | — | Build_Name_Index |
| `Split_Log_Prefix` | — | Unwanted_Plain, Unwanted_Wild |
| `Unwanted_Plain` | Split_Log_Prefix, Unwanted_Hit | Run_Unwanted_List |
| `Unwanted_Hit` | Unwanted_Act | Unwanted_Plain |
| `Unwanted_Wild` | Split_Log_Prefix, Filter_Excluded, Unwanted_Act | Run_Unwanted_List |
| `Unwanted_Act` | Unwanted_Audit, Op_Quarantine | Unwanted_Hit, Unwanted_Wild |
| `Unwanted_Audit` | Log | Unwanted_Act |
| `Step_06_Rename_Files` | Start_Step, Check_Token_File, Prepare_Special_Tokens, For_Each_File, Log_Blank, Rename_One_File, Normalize_Extension | Run_All_Steps |
| `Rename_One_File` | Find_Identical_Sibling_File, Rename_File_Clean, Rename_File_Lock, Op_Quarantine | Step_06_Rename_Files, For_Each_File |
| `Rename_File_Lock` | Op_Quarantine | Rename_One_File |
| `Rename_File_Clean` | Clean_Name, Resolve_Collision, Log, Rename_File_Duplicate, Rename_File_Simulated, Rename_File_Failed | Rename_One_File |
| `Rename_File_Duplicate` | Op_Quarantine | Rename_File_Clean |
| `Rename_File_Simulated` | Log | Rename_File_Clean |
| `Rename_File_Failed` | Op_Quarantine | Rename_File_Clean, Normalize_Extension_Rename |
| `Find_Identical_Sibling_File` | Compare_Sibling_File | Rename_One_File |
| `Compare_Sibling_File` | — | Find_Identical_Sibling_File |
| `Normalize_Extension` | Strip_Token, Normalize_Extension_Rejected, Normalize_Extension_No_Name, Normalize_Extension_Rename, Normalize_Extension_Blocked, Normalize_Extension_Collision, Op_Delete | Step_06_Rename_Files, For_Each_File |
| `Normalize_Extension_Collision` | Op_Quarantine | Normalize_Extension |
| `Normalize_Extension_Rename` | Log, Normalize_Extension_Simulated, Rename_File_Failed | Normalize_Extension |
| `Normalize_Extension_Simulated` | Log | Normalize_Extension_Rename |
| `Normalize_Extension_Rejected` | Op_Quarantine | Normalize_Extension |
| `Normalize_Extension_No_Name` | Log | Normalize_Extension |
| `Normalize_Extension_Blocked` | Op_Failed | Normalize_Extension |
| `Strip_Token` | Collapse_Spaces | Normalize_Extension |
| `Step_07_Rename_Folders` | Start_Step, Check_Token_File, Prepare_Special_Tokens, For_Each_Folder, Log_Blank, Rename_One_Folder | Run_All_Steps |
| `Rename_One_Folder` | Compare_Folders, Rename_Folder_Clean, Op_Quarantine | Step_07_Rename_Folders, For_Each_Folder |
| `Rename_Folder_Clean` | Clean_Name, Resolve_Collision, Log, Rename_Folder_Duplicate, Rename_Folder_Simulated, Rename_Folder_Failed | Rename_One_Folder |
| `Rename_Folder_Duplicate` | Op_Quarantine | Rename_Folder_Clean |
| `Rename_Folder_Simulated` | Log | Rename_Folder_Clean |
| `Rename_Folder_Failed` | Op_Quarantine | Rename_Folder_Clean |
| `Step_08_Clean_Empty_Folders` | Start_Step, For_Each_Folder, Log_Blank, Delete_If_Empty_Folder | Run_All_Steps |
| `Step_09_Discard_Duplicate_Folders` | Start_Step, For_Each_Folder, Check_Duplicate_Folder, Log_Blank, Add_Folder_Signature | Run_All_Steps |
| `Add_Folder_Signature` | Path_Depth | Step_09_Discard_Duplicate_Folders, For_Each_Folder |
| `Path_Depth` | String_Length | Add_Folder_Signature |
| `Check_Duplicate_Folder` | Compare_With_Kept, Discard_Duplicate_Folder | Step_09_Discard_Duplicate_Folders |
| `Discard_Duplicate_Folder` | Op_Quarantine | Check_Duplicate_Folder |
| `Compare_With_Kept` | Is_Nested, Compare_Folders | Check_Duplicate_Folder |
| `Is_Nested` | — | Compare_With_Kept |
| `Step_10_Discard_Duplicate_Files` | Start_Step, For_Each_File, Check_Duplicate_File, Log_Blank, Add_Size_Entry | Run_All_Steps |
| `Add_Size_Entry` | — | Step_10_Discard_Duplicate_Files, For_Each_File |
| `Check_Duplicate_File` | Discard_Duplicate_File | Step_10_Discard_Duplicate_Files |
| `Discard_Duplicate_File` | Op_Quarantine | Check_Duplicate_File |
| `Step_11_Check_File_Integrity` | Start_Step, Set_Integrity_Defaults, Log, Log_Blank, Init_Integrity_Counters, Init_Integrity_Report, Ensure_Integrity_Probe, Build_File_List, Find_Integrity_Tools, Warn_Missing_Tools, Log_Integrity_Config, Run_N1_Vbs_Check, Run_N1_Native_Fallback, Run_N2_Deep_Checks, Cleanup_Integrity_Temp, Log_Integrity_Summary | Run_All_Steps |
| `Set_Integrity_Defaults` | — | Step_11_Check_File_Integrity |
| `Warn_Missing_Tools` | Log, Write_Integrity_Report | Step_11_Check_File_Integrity |
| `Init_Integrity_Counters` | Read_Centiseconds | Step_11_Check_File_Integrity |
| `Init_Integrity_Report` | — | Step_11_Check_File_Integrity |
| `Write_Integrity_Report` | — | Warn_Missing_Tools, Dispatch_Quarantine, Check_Full_Binary_Read, Enqueue_Tool_File, Report_Unverified |
| `Ensure_Integrity_Probe` | Log | Step_11_Check_File_Integrity |
| `Log_Integrity_Config` | Log | Step_11_Check_File_Integrity |
| `Log_Integrity_Summary` | Log, Read_Centiseconds | Step_11_Check_File_Integrity |
| `Resolve_Item_Type` | — | Check_One_File_Native, Add_To_Deep_List, Check_Full_Binary_Read |
| `Mark_Skip_List` | — | Dispatch_Quarantine, Handle_N1_Anomaly, Check_One_File_Native, Add_To_Deep_List |
| `Compare_Size_Pad` | — | Check_Full_Binary_Read, Enqueue_Tool_File |
| `Dispatch_Quarantine` | Mark_Skip_List, Write_Integrity_Report, Log, Op_Quarantine | Handle_N1_Anomaly, Check_One_File_Native, Check_Full_Binary_Read, Handle_Tool_Result |
| `Run_N1_Vbs_Check` | Handle_N1_Anomaly | Step_11_Check_File_Integrity |
| `Handle_N1_Anomaly` | Mark_Skip_List, Report_Unverified, Dispatch_Quarantine | Run_N1_Vbs_Check |
| `Run_N1_Native_Fallback` | Check_One_File_Native | Step_11_Check_File_Integrity |
| `Check_One_File_Native` | Mark_Skip_List, Resolve_Item_Type, Check_Txt_File, Read_Header, Report_Unverified, Dispatch_Quarantine, Check_Pdf_Header_Only, Check_Mp4_Header_Only, Check_Zip_Header_Only | Run_N1_Native_Fallback |
| `Check_Pdf_Header_Only` | — | Check_One_File_Native |
| `Check_Mp4_Header_Only` | — | Check_One_File_Native |
| `Check_Zip_Header_Only` | — | Check_One_File_Native |
| `Run_N2_Deep_Checks` | Add_To_Deep_List, Check_Full_Binary_Read, Run_External_Tools_Parallel | Step_11_Check_File_Integrity |
| `Add_To_Deep_List` | Mark_Skip_List, Resolve_Item_Type, Report_Unverified | Run_N2_Deep_Checks |
| `Check_Full_Binary_Read` | Resolve_Item_Type, Compare_Size_Pad, Write_Integrity_Report, Report_Unverified, Dispatch_Quarantine | Run_N2_Deep_Checks |
| `Run_External_Tools_Parallel` | Enqueue_Tool_File, Append_To_Slice, Write_Tool_Worker_Script, Wait_For_Tool_Workers, Handle_Tool_Result | Run_N2_Deep_Checks |
| `Enqueue_Tool_File` | Compare_Size_Pad, Write_Integrity_Report, Log | Run_External_Tools_Parallel |
| `Append_To_Slice` | — | Run_External_Tools_Parallel |
| `Wait_For_Tool_Workers` | — | Run_External_Tools_Parallel |
| `Wait_Loop` | Wait_Loop, Log | Wait_Loop |
| `Handle_Tool_Result` | Report_Unverified, Dispatch_Quarantine | Run_External_Tools_Parallel |
| `Write_Tool_Worker_Script` | — | Run_External_Tools_Parallel |
| `Cleanup_Integrity_Temp` | — | Step_11_Check_File_Integrity |
| `Report_Unverified` | Write_Integrity_Report, Log | Handle_N1_Anomaly, Check_One_File_Native, Add_To_Deep_List, Check_Full_Binary_Read, Handle_Tool_Result |
| `Step_12_List_Long_File_Paths` | Start_Step, For_Each_File, Log, Log_Blank, Report_Long_Path | Run_All_Steps |
| `Report_Long_Path` | String_Length, Log | Step_12_List_Long_File_Paths, Handle_Long_Folder, For_Each_File |
| `Step_13_List_Long_Folder_Paths` | Start_Step, For_Each_Folder, Log, Log_Blank, Handle_Long_Folder | Run_All_Steps |
| `Handle_Long_Folder` | Report_Long_Path, String_Length, Log, Quarantine_Long_Folder | Step_13_List_Long_Folder_Paths, For_Each_Folder |
| `Quarantine_Long_Folder` | Log, Quarantine_Long_Failed | Handle_Long_Folder |
| `Quarantine_Long_Failed` | Log | Quarantine_Long_Folder |
| `Step_14_List_Files_With_Underscore` | Start_Step, For_Each_File, Log_Underscore_Total, Log_Blank, Report_Underscore | Run_All_Steps |
| `Report_Underscore` | Count_Underscores, Log | Step_14_List_Files_With_Underscore, Step_15_List_Folders_With_Underscore, For_Each_File, For_Each_Folder |
| `Count_Underscores` | String_Length | Report_Underscore |
| `Log_Underscore_Total` | Log | Step_14_List_Files_With_Underscore, Step_15_List_Folders_With_Underscore |
| `Step_15_List_Folders_With_Underscore` | Start_Step, For_Each_Folder, Log_Underscore_Total, Log_Blank, Report_Underscore | Run_All_Steps |
| `Step_16_Generation_And_Updating_External_Test_Files` | Start_Step, Check_Version_Change, Log_Blank, Log, Step_16_Init, Step_16_Create_All_Test_Suites, Step_16_Run_All_Test_Suites, Step_16_Write_Summary_Log, Step_16_Report | Run_All_Steps |
| `Step_16_Init` | — | Step_16_Generation_And_Updating_External_Test_Files |
| `Step_16_Create_All_Test_Suites` | Step_16_Generate_Test_File | Step_16_Generation_And_Updating_External_Test_Files |
| `Step_16_Generate_Test_File` | Log, Step_16_Metadata_Missing, Step_16_Generation_Failed, Step_16_Generate_Unit_Testing, Step_16_Generate_Integration_Testing, Step_16_Generate_Regression_Testing, Step_16_Generate_Usability_Testing | Step_16_Create_All_Test_Suites |
| `Step_16_Metadata_Missing` | Log | Step_16_Generate_Test_File |
| `Step_16_Generation_Failed` | — | Step_16_Generate_Test_File |
| `Step_16_Generate_Unit_Testing` | — | — |
| `Step_16_Generate_Integration_Testing` | — | — |
| `Step_16_Generate_Regression_Testing` | — | — |
| `Step_16_Generate_Usability_Testing` | — | — |
| `Step_16_Run_All_Test_Suites` | Step_16_Run_Test, Step_16_Read_Suite_Status, Log_Blank | Step_16_Generation_And_Updating_External_Test_Files |
| `Step_16_Read_Suite_Status` | Step_16_Set_Test_Status | Step_16_Run_All_Test_Suites |
| `Step_16_Run_Test` | Step_16_Set_Test_Status, Log | Step_16_Run_All_Test_Suites |
| `Step_16_Set_Test_Status` | — | Step_16_Read_Suite_Status, Step_16_Run_Test |
| `Step_16_Count_Suites` | — | Step_16_Write_Summary_Log |
| `Step_16_Write_Summary_Log` | Step_16_Count_Suites, Log | Step_16_Generation_And_Updating_External_Test_Files |
| `Step_16_Report` | Log, Log_Blank | Step_16_Generation_And_Updating_External_Test_Files |
| `Step_17_Generate_Documentation_With_Enterprise_Architect` | Start_Step, Check_Version_Change, Log_Blank, Log, Step_17_Failure, Create_Repository, Add_Word_Trusted_Location, Export_Model, Generate_Catalog | Run_All_Steps |
| `Generate_Catalog` | Log, Generate_Catalog_Run | Step_17_Generate_Documentation_With_Enterprise_Architect |
| `Generate_Catalog_Run` | Log, Step_17_Failure | Generate_Catalog |
| `Step_17_Failure` | Log | Step_17_Generate_Documentation_With_Enterprise_Architect, Generate_Catalog_Run |
| `Create_Repository` | Log, Report_Errors, Relay_Journal_To_Log | Step_17_Generate_Documentation_With_Enterprise_Architect |
| `Export_Model` | Log, Report_Errors, Relay_Journal_To_Log, Log_Blank | Step_17_Generate_Documentation_With_Enterprise_Architect |
| `Relay_Journal_To_Log` | — | Create_Repository, Export_Model |
| `Report_Errors` | — | Create_Repository, Export_Model |
| `Step_18_Copy_Retained_Items` | Start_Step, Log_Blank, Check_Version_Change, Backup_ReadMe, For_Each_File, Copy_Repo_Files, Copy_Doc_Folders, Copy_Generate_Files, Copy_Result_Files, Move_Library_Files | Run_All_Steps |
| `Backup_ReadMe` | Log | Step_18_Copy_Retained_Items |
| `Move_Library_Files` | Set_Target_Dir, Resolve_Collision, Log, Move_Library_File_Duplicate, Move_Library_File_Simulated, Move_Library_File_Failed | Step_18_Copy_Retained_Items, For_Each_File |
| `Move_Library_File_Duplicate` | Op_Quarantine | Move_Library_Files |
| `Move_Library_File_Simulated` | Log | Move_Library_Files |
| `Move_Library_File_Failed` | Log | Move_Library_Files |
| `Copy_Repo_Files` | Copy_File | Step_18_Copy_Retained_Items |
| `Copy_Doc_Folders` | Copy_File | Step_18_Copy_Retained_Items |
| `Copy_File` | Log, Copy_Failed | Copy_Repo_Files, Copy_Doc_Folders |
| `Copy_Failed` | Log | Copy_File |
| `Copy_Generate_Files` | Copy_One_File | Step_18_Copy_Retained_Items |
| `Copy_Result_Files` | Copy_One_File | Step_18_Copy_Retained_Items |
| `Copy_One_File` | Log, Copy_One_File_Failed | Copy_Generate_Files, Copy_Result_Files |
| `Copy_One_File_Failed` | Log | Copy_One_File |
| `Step_19_Generate_And_Update_All_Dashboards` | Start_Step, Check_Version_Change, Log_Blank, Log, Generate_Kpi_Dashboard, Generate_All_Steps_Dashboards, Copy_Dashboard_Files | Run_All_Steps |
| `Generate_Kpi_Dashboard` | For_Each_File, Count_In_Log, Ensure_Dashboard_Dir, Generate_Timestamp_Dashboard, Log, Count_Library_File | Step_19_Generate_And_Update_All_Dashboards |
| `Generate_Timestamp_Dashboard` | Write_Html_Head, String_Length, For_Each_File, Write_Html_Foot, Append_Timestamp_Row | Generate_Kpi_Dashboard |
| `Append_Timestamp_Row` | Html_Encode | Generate_Timestamp_Dashboard, For_Each_File |
| `Generate_All_Steps_Dashboards` | Ensure_Dashboard_Dir, Generate_Dashboard_Index, Generate_Step_Page | Step_19_Generate_And_Update_All_Dashboards |
| `Ensure_Dashboard_Dir` | Log | Generate_Kpi_Dashboard, Generate_All_Steps_Dashboards |
| `Write_Html_Head` | — | Generate_Timestamp_Dashboard, Generate_Dashboard_Index, Generate_Step_Page |
| `Write_Html_Foot` | — | Generate_Timestamp_Dashboard, Generate_Dashboard_Index, Generate_Step_Page |
| `Generate_Dashboard_Index` | Html_Encode, Write_Html_Head, Append_Dir_Row, Append_Step_Card, Write_Html_Foot | Generate_All_Steps_Dashboards |
| `Append_Dir_Row` | Html_Encode | Generate_Dashboard_Index |
| `Append_Step_Card` | — | Generate_Dashboard_Index |
| `Generate_Step_Page` | Write_Html_Head, Write_Html_Foot | Generate_All_Steps_Dashboards |
| `Html_Encode` | — | Append_Timestamp_Row, Generate_Dashboard_Index, Append_Dir_Row |
| `Copy_Dashboard_Files` | Copy_One_Html_File | Step_19_Generate_And_Update_All_Dashboards |
| `Copy_One_Html_File` | Log, Copy_One_Html_Failed | Copy_Dashboard_Files |
| `Copy_One_Html_Failed` | Log | Copy_One_Html_File |
| `Step_20_Clean_Remaining_Empty_Folders` | Delete_If_Empty_Folder, Start_Step, For_Each_Folder | Run_All_Steps |
| `Start_Step` | Log | Step_01_Discard_Inaccessible_Folders, Step_02_Clean_Empty_Items, Step_03_Discard_Banned_Extensions, Step_04_Discard_Unwanted_Folders, Step_05_Discard_Unwanted_Files, Step_06_Rename_Files, Step_07_Rename_Folders, Step_08_Clean_Empty_Folders, Step_09_Discard_Duplicate_Folders, Step_10_Discard_Duplicate_Files, Step_11_Check_File_Integrity, Step_12_List_Long_File_Paths, Step_13_List_Long_Folder_Paths, Step_14_List_Files_With_Underscore, Step_15_List_Folders_With_Underscore, Step_16_Generation_And_Updating_External_Test_Files, Step_17_Generate_Documentation_With_Enterprise_Architect, Step_18_Copy_Retained_Items, Step_19_Generate_And_Update_All_Dashboards, Step_20_Clean_Remaining_Empty_Folders |
| `Build_File_List` | Filter_Excluded_Files | Run_Unwanted_List, Step_11_Check_File_Integrity, For_Each_File |
| `Build_Folder_List` | Filter_Excluded | Run_Unwanted_List, For_Each_Folder |
| `For_Each_File` | Delete_If_Empty_File, Check_Banned_Extension, Rename_One_File, Normalize_Extension, Add_Size_Entry, Report_Long_Path, Report_Underscore, Move_Library_Files, Append_Timestamp_Row, Build_File_List, Count_Library_File, Review_One_File | Step_02_Clean_Empty_Items, Step_03_Discard_Banned_Extensions, Step_06_Rename_Files, Step_10_Discard_Duplicate_Files, Step_12_List_Long_File_Paths, Step_14_List_Files_With_Underscore, Step_18_Copy_Retained_Items, Generate_Kpi_Dashboard, Generate_Timestamp_Dashboard, Review_Files |
| `For_Each_Folder` | Check_Folder_Access, Delete_If_Empty_Folder, Rename_One_Folder, Add_Folder_Signature, Handle_Long_Folder, Report_Underscore, Build_Folder_List | Step_01_Discard_Inaccessible_Folders, Step_02_Clean_Empty_Items, Step_07_Rename_Folders, Step_08_Clean_Empty_Folders, Step_09_Discard_Duplicate_Folders, Step_13_List_Long_Folder_Paths, Step_15_List_Folders_With_Underscore, Step_20_Clean_Remaining_Empty_Folders |
| `Format_Step_17_Log` | — | Log |
| `Classify_Log` | — | Log |
| `Log` | Make_Timestamp, Classify_Log, Format_Step_17_Log | Check_Source, Check_Version_Change, Save_Script_Version, Step_05_Discard_Unwanted_Files, Unwanted_Audit, Rename_File_Clean, Rename_File_Simulated, Normalize_Extension_Rename, Normalize_Extension_Simulated, Normalize_Extension_No_Name, Rename_Folder_Clean, Rename_Folder_Simulated, Step_11_Check_File_Integrity, Warn_Missing_Tools, Ensure_Integrity_Probe, Log_Integrity_Config, Log_Integrity_Summary, Dispatch_Quarantine, Enqueue_Tool_File, Wait_Loop, Report_Unverified, Step_12_List_Long_File_Paths, Report_Long_Path, Step_13_List_Long_Folder_Paths, Handle_Long_Folder, Quarantine_Long_Folder, Quarantine_Long_Failed, Report_Underscore, Log_Underscore_Total, Step_16_Generation_And_Updating_External_Test_Files, Step_16_Generate_Test_File, Step_16_Metadata_Missing, Step_16_Run_Test, Step_16_Write_Summary_Log, Step_16_Report, Step_17_Generate_Documentation_With_Enterprise_Architect, Generate_Catalog, Generate_Catalog_Run, Step_17_Failure, Create_Repository, Export_Model, Backup_ReadMe, Move_Library_Files, Move_Library_File_Simulated, Move_Library_File_Failed, Copy_File, Copy_Failed, Copy_One_File, Copy_One_File_Failed, Step_19_Generate_And_Update_All_Dashboards, Generate_Kpi_Dashboard, Ensure_Dashboard_Dir, Copy_One_Html_File, Copy_One_Html_Failed, Start_Step, Exclusion_Skipped, Check_Token_File, Op_Quarantine, Op_Delete, Op_Delete_Empty_Folder, Op_Deleted, Op_Failed, Review_One_File, Show_Summary |
| `Log_Blank` | — | Check_Source, Step_01_Discard_Inaccessible_Folders, Step_02_Clean_Empty_Items, Step_03_Discard_Banned_Extensions, Step_04_Discard_Unwanted_Folders, Step_05_Discard_Unwanted_Files, Step_06_Rename_Files, Step_07_Rename_Folders, Step_08_Clean_Empty_Folders, Step_09_Discard_Duplicate_Folders, Step_10_Discard_Duplicate_Files, Step_11_Check_File_Integrity, Step_12_List_Long_File_Paths, Step_13_List_Long_Folder_Paths, Step_14_List_Files_With_Underscore, Step_15_List_Folders_With_Underscore, Step_16_Generation_And_Updating_External_Test_Files, Step_16_Run_All_Test_Suites, Step_16_Report, Step_17_Generate_Documentation_With_Enterprise_Architect, Export_Model, Step_18_Copy_Retained_Items, Step_19_Generate_And_Update_All_Dashboards, Show_Summary |
| `Prepare_Exclusions` | Add_Exclusion | Check_Source |
| `Add_Exclusion` | Exclusion_Skipped | Prepare_Exclusions |
| `Exclusion_Skipped` | Log | Add_Exclusion |
| `Filter_Excluded` | — | Unwanted_Wild, Build_Folder_List |
| `Filter_Excluded_Files` | — | Build_File_List |
| `Check_Token_File` | Log | Step_04_Discard_Unwanted_Folders, Step_05_Discard_Unwanted_Files, Step_06_Rename_Files, Step_07_Rename_Folders |
| `Prepare_Special_Tokens` | — | Step_06_Rename_Files, Step_07_Rename_Folders |
| `Split_Chars` | — | Clean_Name |
| `Split_Loop` | Split_Loop | Split_Loop |
| `Clean_Name` | Split_Chars, Collapse_Spaces | Rename_File_Clean, Rename_Folder_Clean |
| `Collapse_Spaces` | Collapse_Spaces, Collapse_Done | Strip_Token, Clean_Name, Collapse_Spaces |
| `Collapse_Done` | — | Collapse_Spaces |
| `Resolve_Collision` | — | Rename_File_Clean, Rename_Folder_Clean, Move_Library_Files, Op_Quarantine |
| `Resolve_Collision_Loop` | Resolve_Collision_Dir, Resolve_Collision_Next | Resolve_Collision_Next |
| `Resolve_Collision_Dir` | Compare_Folders, Resolve_Collision_Next | Resolve_Collision_Loop |
| `Resolve_Collision_Next` | Resolve_Collision_Loop | Resolve_Collision_Loop, Resolve_Collision_Dir |
| `String_Length` | — | Check_Source, Path_Depth, Report_Long_Path, Handle_Long_Folder, Count_Underscores, Generate_Timestamp_Dashboard, Compare_Folders, Select_Scratch_Dir |
| `Compare_Folders` | String_Length, Write_Relative, Compare_Rel_Dir | Rename_One_Folder, Compare_With_Kept, Resolve_Collision_Dir |
| `Write_Relative` | — | Compare_Folders |
| `Compare_Rel_Dir` | List_Dir_Files, Size_Group_Step | Compare_Folders |
| `List_Dir_Files` | — | Compare_Rel_Dir |
| `Size_Group_Step` | Add_Pool, Match_One | Compare_Rel_Dir |
| `Add_Pool` | — | Size_Group_Step |
| `Match_One` | — | Size_Group_Step |
| `Match_Loop` | Match_Loop, Match_Done | Match_Loop |
| `Match_Done` | — | Match_Loop |
| `Op_Quarantine` | Log, Set_Target_Dir, Resolve_Collision, Op_Failed | Folder_Inaccessible, Check_Banned_Extension, Unwanted_Act, Rename_One_File, Rename_File_Lock, Rename_File_Duplicate, Rename_File_Failed, Normalize_Extension_Collision, Normalize_Extension_Rejected, Rename_One_Folder, Rename_Folder_Duplicate, Rename_Folder_Failed, Discard_Duplicate_Folder, Discard_Duplicate_File, Dispatch_Quarantine, Move_Library_File_Duplicate |
| `Op_Delete` | Log, Op_Failed, Op_Deleted | Delete_If_Empty_File, Normalize_Extension, Purge_One_Item |
| `Set_Target_Dir` | — | Move_Library_Files, Op_Quarantine |
| `Op_Delete_Empty_Folder` | Log, Op_Failed | Delete_If_Empty_Folder |
| `Op_Deleted` | Log | Op_Delete |
| `Op_Failed` | Log | Normalize_Extension_Blocked, Op_Quarantine, Op_Delete, Op_Delete_Empty_Folder |
| `Find_Integrity_Tools` | — | Step_11_Check_File_Integrity |
| `Read_Centiseconds` | — | Init_Integrity_Counters, Log_Integrity_Summary |
| `Read_Header` | — | Check_One_File_Native, Check_Txt_File |
| `Check_Txt_File` | Read_Header | Check_One_File_Native |
| `Count_Library_File` | — | Generate_Kpi_Dashboard, For_Each_File |
| `Count_In_Log` | — | Generate_Kpi_Dashboard |
| `Review_Files` | For_Each_File, Review_One_File | Check_Source |
| `Review_One_File` | Log | For_Each_File, Review_Files |
| `Show_Summary` | Log, Log_Blank | Check_Source |
| `Normalize_Dir_Path` | — | Arguments_Done |
| `Validate_Prefix` | Prefix_Invalid | Arguments_Done |
| `Prefix_Invalid` | — | Validate_Prefix |
| `Validate_Long_Path_Options` | Long_Path_Invalid | Arguments_Done |
| `Long_Path_Invalid` | — | Validate_Long_Path_Options |
| `Validate_Retention_Days` | Retention_Invalid | Arguments_Done |
| `Retention_Invalid` | — | Validate_Retention_Days |
| `Validate_Mmdd` | Mmdd_Invalid | Arguments_Done |
| `Mmdd_Invalid` | — | Validate_Mmdd |
| `Ensure_Directories` | — | Check_Source |
| `Setup_Logger` | — | Check_Source |
| `Select_Scratch_Dir` | String_Length | Prepare_Run_Directories |
| `Prepare_Run_Directories` | Select_Scratch_Dir | Check_Source |
| `Run_Purge_Policies` | Get_Current_Date, Compute_Purge_Window, Purge_Dirs, Purge_Logs | Check_Source |
| `Compute_Purge_Window` | Test_Purge_Window | Run_Purge_Policies |
| `Test_Purge_Window` | — | Compute_Purge_Window |
| `Purge_Dirs` | Purge_One_Item, Purge_Dirs_Forced | Run_Purge_Policies |
| `Purge_Dirs_Forced` | Purge_One_Item | Purge_Dirs |
| `Purge_Logs` | Purge_One_Item, Purge_Logs_Forced | Run_Purge_Policies |
| `Purge_Logs_Forced` | Purge_One_Item | Purge_Logs |
| `Purge_One_Item` | Op_Delete | Purge_Dirs, Purge_Dirs_Forced, Purge_Logs, Purge_Logs_Forced |
| `Make_Timestamp` | Get_Current_Date | Check_Source, Check_Version_Change, Log |
| `Get_Current_Date` | Date_Format | Run_Purge_Policies, Make_Timestamp |
| `Date_Format` | — | Get_Current_Date |
| `Add_Word_Trusted_Location` | Find_Free_Word_Location | Step_17_Generate_Documentation_With_Enterprise_Architect |
| `Find_Free_Word_Location` | Find_Free_Word_Location | Add_Word_Trusted_Location, Find_Free_Word_Location |

### `Run_All_Tests.bat`

| Subroutine | Calls | Called by |
|:--|:--|:--|
| `Show_Help` | — | Initialize |
| `Initialize` | Show_Help, Run_Project, Show_Results | — |
| `Run_Project` | Record_Result, Smoke_Test, Make_Timestamp | Initialize |
| `Smoke_Test` | — | Run_Project |
| `Record_Result` | — | Run_Project, Smoke_Test |
| `Show_Results` | Show_Result_Line | Initialize |
| `Show_Result_Line` | — | Show_Results |
| `Make_Timestamp` | Get_Current_Date | Run_Project |
| `Get_Current_Date` | Date_Format | Make_Timestamp |
| `Date_Format` | — | Get_Current_Date |

### `EA/eBibliotheque/Generate_Catalog_eBibliotheque.bat`

| Subroutine | Calls | Called by |
|:--|:--|:--|
| `Show_Help` | — | Parse_Arguments |
| `Initialize` | Make_Timestamp | — |
| `Parse_Arguments` | Arguments_Done, Show_Help, Parse_Arguments | Initialize, Parse_Arguments |
| `Arguments_Done` | Extract_Catalog | Parse_Arguments |
| `Make_Timestamp` | — | Initialize |
| `Extract_Catalog` | Extract_One_Step | Arguments_Done |
| `Extract_One_Step` | Step_Role_Search | Extract_Catalog |
| `Step_Role_Search` | — | Extract_One_Step |

### `Test/eBibliotheque/IntegrationTestingeBibliotheque.bat`

| Subroutine | Calls | Called by |
|:--|:--|:--|
| `Show_Help` | — | Help_Exit |
| `Initialize` | — | — |
| `Parse_Arguments` | Arguments_Done, Help_Exit, Next_Argument | Initialize, Next_Argument |
| `Next_Argument` | Parse_Arguments | Parse_Arguments |
| `Help_Exit` | Show_Help | Parse_Arguments |
| `Arguments_Done` | Make_Timestamp, Run_Tests | Parse_Arguments |
| `Run_Tests` | Make_File, Run_Target, Verify_Exit_Code, Verify_Exists, Verify_Folder_Empty, Verify_Not_Found, Verify_Contains, Verify_Found, Finish_Tests | Arguments_Done |
| `Run_Target` | — | Run_Tests |
| `Write_Result` | — | Log_Pass, Log_Fail, Finish_Tests |
| `Log_Pass` | Write_Result | Verify_Exit_Code, Verify_Contains, Verify_Exists, Verify_Found, Verify_Not_Found, Verify_Folder_Empty |
| `Log_Fail` | Write_Result | Verify_Exit_Code, Verify_Contains, Verify_Exists, Verify_Found, Verify_Not_Found, Verify_Folder_Empty |
| `Verify_Exit_Code` | Log_Pass, Log_Fail | Run_Tests |
| `Verify_Contains` | Log_Fail, Log_Pass | Run_Tests |
| `Verify_Exists` | Log_Pass, Log_Fail | Run_Tests |
| `Verify_Found` | Log_Fail, Log_Pass | Run_Tests |
| `Verify_Not_Found` | Log_Pass, Log_Fail | Run_Tests |
| `Verify_Folder_Empty` | Log_Pass, Log_Fail | Run_Tests |
| `Make_File` | — | Run_Tests |
| `Finish_Tests` | Write_Result | Run_Tests |
| `Make_Timestamp` | Get_Current_Date | Arguments_Done |
| `Get_Current_Date` | Date_Format | Make_Timestamp |
| `Date_Format` | — | Get_Current_Date |

### `Test/eBibliotheque/RegressionTestingeBibliotheque.bat`

| Subroutine | Calls | Called by |
|:--|:--|:--|
| `Show_Help` | — | Help_Exit |
| `Initialize` | — | — |
| `Parse_Arguments` | Arguments_Done, Help_Exit, Next_Argument | Initialize, Next_Argument |
| `Next_Argument` | Parse_Arguments | Parse_Arguments |
| `Help_Exit` | Show_Help | Parse_Arguments |
| `Arguments_Done` | Make_Timestamp, Run_Tests | Parse_Arguments |
| `Run_Tests` | Make_File, Run_Target, Log_Pass, Log_Fail, Verify_Folder_Empty, Verify_Found, Verify_No_Match, Finish_Tests | Arguments_Done |
| `Run_Target` | — | Run_Tests |
| `Write_Result` | — | Log_Pass, Log_Fail, Finish_Tests |
| `Log_Pass` | Write_Result | Run_Tests, Verify_Found, Verify_Folder_Empty, Verify_No_Match |
| `Log_Fail` | Write_Result | Run_Tests, Verify_Found, Verify_Folder_Empty, Verify_No_Match |
| `Verify_Found` | Log_Fail, Log_Pass | Run_Tests |
| `Verify_Folder_Empty` | Log_Pass, Log_Fail | Run_Tests |
| `Verify_No_Match` | Log_Pass, Log_Fail | Run_Tests |
| `Make_File` | — | Run_Tests |
| `Finish_Tests` | Write_Result | Run_Tests |
| `Make_Timestamp` | Get_Current_Date | Arguments_Done |
| `Get_Current_Date` | Date_Format | Make_Timestamp |
| `Date_Format` | — | Get_Current_Date |

### `Test/eBibliotheque/TesteBibliotheque.bat`

| Subroutine | Calls | Called by |
|:--|:--|:--|
| `Show_Help` | — | Help_Exit |
| `Initialize` | — | — |
| `Parse_Arguments` | Arguments_Done, Help_Exit, Next_Argument | Initialize, Next_Argument |
| `Next_Argument` | Parse_Arguments | Parse_Arguments |
| `Help_Exit` | Show_Help | Parse_Arguments |
| `Arguments_Done` | Make_Timestamp | Parse_Arguments |
| `Main` | Say, Run_One_Test, Show_Summary | Arguments_Done |
| `Run_One_Test` | Say_Loud, Record_Test | Main |
| `Record_Test` | Say_Loud | Run_One_Test |
| `Show_Summary` | Say, Show_Result_Line | Main |
| `Show_Result_Line` | Say | Show_Summary |
| `Say` | — | Main, Show_Summary, Show_Result_Line |
| `Say_Loud` | — | Run_One_Test, Record_Test |
| `Make_Timestamp` | Get_Current_Date | Arguments_Done |
| `Get_Current_Date` | Date_Format | Make_Timestamp |
| `Date_Format` | — | Get_Current_Date |

### `Test/eBibliotheque/UnitTestingeBibliotheque.bat`

| Subroutine | Calls | Called by |
|:--|:--|:--|
| `Show_Help` | — | Help_Exit |
| `Initialize` | — | — |
| `Parse_Arguments` | Arguments_Done, Help_Exit, Next_Argument | Initialize, Next_Argument |
| `Next_Argument` | Parse_Arguments | Parse_Arguments |
| `Help_Exit` | Show_Help | Parse_Arguments |
| `Arguments_Done` | Make_Timestamp, Run_Tests | Parse_Arguments |
| `Run_Tests` | Make_Root, Run_Target, Verify_Exit_Code, Verify_Contains, Verify_Exists, Finish_Tests | Arguments_Done |
| `Run_Target` | — | Run_Tests |
| `Write_Result` | — | Log_Pass, Log_Fail, Finish_Tests |
| `Log_Pass` | Write_Result | Verify_Exit_Code, Verify_Contains, Verify_Exists |
| `Log_Fail` | Write_Result | Verify_Exit_Code, Verify_Contains, Verify_Exists |
| `Verify_Exit_Code` | Log_Pass, Log_Fail | Run_Tests |
| `Verify_Contains` | Log_Fail, Log_Pass | Run_Tests |
| `Verify_Exists` | Log_Pass, Log_Fail | Run_Tests |
| `Make_Root` | — | Run_Tests |
| `Finish_Tests` | Write_Result | Run_Tests |
| `Make_Timestamp` | Get_Current_Date | Arguments_Done |
| `Get_Current_Date` | Date_Format | Make_Timestamp |
| `Date_Format` | — | Get_Current_Date |

### `Test/eBibliotheque/UsabilityTestingeBibliotheque.bat`

| Subroutine | Calls | Called by |
|:--|:--|:--|
| `Show_Help` | — | Help_Exit |
| `Initialize` | — | — |
| `Parse_Arguments` | Arguments_Done, Help_Exit, Next_Argument | Initialize, Next_Argument |
| `Next_Argument` | Parse_Arguments | Parse_Arguments |
| `Help_Exit` | Show_Help | Parse_Arguments |
| `Arguments_Done` | Make_Timestamp, Run_Tests | Parse_Arguments |
| `Run_Tests` | Make_File, Run_Target, Verify_Exit_Code, Verify_Contains, Verify_Exists, Verify_Output_Empty, Verify_Found, Verify_Not_Found, Finish_Tests | Arguments_Done |
| `Run_Target` | — | Run_Tests |
| `Write_Result` | — | Log_Pass, Log_Fail, Finish_Tests |
| `Log_Pass` | Write_Result | Verify_Exit_Code, Verify_Contains, Verify_Exists, Verify_Found, Verify_Not_Found, Verify_Output_Empty |
| `Log_Fail` | Write_Result | Verify_Exit_Code, Verify_Contains, Verify_Exists, Verify_Found, Verify_Not_Found, Verify_Output_Empty |
| `Verify_Exit_Code` | Log_Pass, Log_Fail | Run_Tests |
| `Verify_Contains` | Log_Fail, Log_Pass | Run_Tests |
| `Verify_Exists` | Log_Pass, Log_Fail | Run_Tests |
| `Verify_Found` | Log_Fail, Log_Pass | Run_Tests |
| `Verify_Not_Found` | Log_Pass, Log_Fail | Run_Tests |
| `Verify_Output_Empty` | Log_Pass, Log_Fail | Run_Tests |
| `Make_File` | — | Run_Tests |
| `Finish_Tests` | Write_Result | Run_Tests |
| `Make_Timestamp` | Get_Current_Date | Arguments_Done |
| `Get_Current_Date` | Date_Format | Make_Timestamp |
| `Date_Format` | — | Get_Current_Date |

### `EA/eBibliotheque/Create_Repo_eBibliotheque.vbs`

| Subroutine | Calls | Called by |
|:--|:--|:--|
| `Run_Main` | Fill_Model, Get_Env, Write_Journal | Programme principal |
| `Fill_Model` | Create_Package, Create_Element, Create_Link, Create_Diagram | Run_Main |
| `Create_Package` | — | Fill_Model |
| `Create_Element` | — | Fill_Model |
| `Create_Link` | — | Fill_Model |
| `Create_Diagram` | — | Fill_Model |
| `Get_Env` | — | Run_Main, Resolve_Journal_File, Programme principal |
| `Resolve_Journal_File` | Get_Env, Format_Date_Time | Programme principal |
| `Create_Folder` | — | Append_Line |
| `Write_Journal` | Append_Line, Format_Date_Time | Run_Main |
| `Append_Line` | Create_Folder | Write_Journal |
| `Format_Date_Time` | Format_Two_Digits | Resolve_Journal_File, Write_Journal |
| `Format_Two_Digits` | — | Format_Date_Time |

### `EA/eBibliotheque/Create_Doc_eBibliotheque.vbs`

| Subroutine | Calls | Called by |
|:--|:--|:--|
| `Run_Main` | Check_Step, Finish_Run, Initialize_Tables, Read_Parameters, Prepare_Output, Open_Model, Extract_Model, Resolve_Connectors, Build_Coverage, Write_All_Csv, Generate_Ea_Reports, Build_Word_Document | Programme principal |
| `Check_Step` | Finish_Run, Write_Journal | Run_Main |
| `Abort_Run` | Finish_Run, Write_Journal | Read_Parameters, Open_Model, Extract_Model, Generate_Family, Build_Word_Document |
| `Finish_Run` | Write_Journal | Run_Main, Check_Step, Abort_Run |
| `Initialize_Tables` | New_Table | Run_Main |
| `Get_Option` | — | Read_Parameters |
| `Read_Parameters` | Abort_Run, Get_Option, Get_Env | Run_Main |
| `Prepare_Output` | Create_Folder, Write_Journal | Run_Main |
| `Open_Model` | Abort_Run, Write_Journal | Run_Main |
| `Extract_Model` | Abort_Run, Process_Package_Safely, Write_Journal | Run_Main |
| `Process_Package_Safely` | Walk_Package, Write_Journal | Extract_Model, Walk_Package |
| `Walk_Package` | Process_Package_Safely, Process_Element, Process_Diagram, Add_Row, Write_Journal | Process_Package_Safely |
| `Process_Element` | Get_Link_Stereotype, Get_Level, Process_Diagram, Add_Row | Walk_Package |
| `Get_Link_Stereotype` | — | Process_Element |
| `Get_Level` | — | Process_Element, Load_Element |
| `Get_Diagram_Category` | — | Process_Diagram |
| `Process_Diagram` | Get_Diagram_Category, Get_Safe_File_Name, Add_Row, Write_Journal | Walk_Package, Process_Element |
| `Get_Safe_File_Name` | — | Process_Diagram |
| `Load_Element` | Get_Level | Resolve_Connectors |
| `Is_Trace_Link` | — | Resolve_Connectors |
| `Resolve_Connectors` | Load_Element, Is_Trace_Link, Add_Row, Write_Journal | Run_Main |
| `Build_Coverage` | Add_Row, Write_Journal | Run_Main |
| `New_Table` | — | Initialize_Tables |
| `To_Single_Line` | — | Add_Row |
| `Add_Row` | To_Single_Line | Walk_Package, Process_Element, Process_Diagram, Resolve_Connectors, Build_Coverage |
| `Write_Csv` | — | Write_All_Csv |
| `Write_All_Csv` | Write_Csv, Write_Journal | Run_Main |
| `Generate_Ea_Reports` | Generate_Family | Run_Main |
| `Generate_Family` | Abort_Run, Generate_Part, Write_Journal | Generate_Ea_Reports |
| `Generate_Part` | Write_Journal | Generate_Family |
| `Get_Document_End` | — | Add_Paragraph, Add_Break, Insert_Parts, Insert_Table, Insert_Pictures, Build_Word_Document |
| `Add_Paragraph` | Get_Document_End | Insert_Table, Insert_Pictures, Build_Word_Document |
| `Add_Break` | Get_Document_End | Build_Word_Document |
| `Set_Last_Section_Orientation` | — | Build_Word_Document |
| `Insert_Parts` | Get_Document_End, Write_Journal | Build_Word_Document |
| `Insert_Table` | Get_Document_End, Add_Paragraph | Build_Word_Document |
| `Insert_Pictures` | Get_Document_End, Add_Paragraph | Build_Word_Document |
| `Build_Word_Document` | Abort_Run, Get_Document_End, Add_Paragraph, Add_Break, Set_Last_Section_Orientation, Insert_Parts, Insert_Table, Insert_Pictures, Write_Journal, Format_Date_Time | Run_Main |
| `Get_Env` | — | Read_Parameters, Resolve_Journal_File, Programme principal |
| `Resolve_Journal_File` | Get_Env, Format_Date_Time | Programme principal |
| `Create_Folder` | — | Prepare_Output, Append_Line |
| `Write_Journal` | Append_Line, Format_Date_Time | Check_Step, Abort_Run, Finish_Run, Prepare_Output, Open_Model, Extract_Model, Process_Package_Safely, Walk_Package, Process_Diagram, Resolve_Connectors, Build_Coverage, Write_All_Csv, Generate_Family, Generate_Part, Insert_Parts, Build_Word_Document |
| `Append_Line` | Create_Folder | Write_Journal |
| `Format_Date_Time` | Format_Two_Digits | Build_Word_Document, Resolve_Journal_File, Write_Journal |
| `Format_Two_Digits` | — | Format_Date_Time |

---

<a id="annexe-d"></a>

## Annexe D / Appendix D — Documentation détaillée de `eBibliotheque.bat`

Contenu auparavant placé dans le script. Les titres ci-dessous correspondent aux renvois « ReadMe.md, section … » du code.  
*Content formerly held in the script, kept in French; headings match the references found in the code.*

### Aide detaillee

Texte exact affiché par `eBibliotheque.bat /?` (version 1.0) :

```text
===============================================================================
  e B i b l i o t h e q u e   v1.0 / CMD / Batch, sans PowerShell
  Servicegiciel Inc  -  Sylvose Allogo  -  2026-12-19_23-00-00
===============================================================================

USAGE
  eBibliotheque.bat [mode] [options]      (options : /nom:valeur)

MODES (un seul a la fois)
  /REAL (defaut)  /SIMULATION  /AUDIT  /TEST

AFFICHAGE
  /QUIET  /REVIEW  /CP:page  /?

DOSSIERS (/option:dossier ; guillemets si espaces)
  /ROOT  /SOURCEDIR  /LIBRARYDIR  /UTILDIR  /EADIR  /PROJECTEADIR
  /OUTPUTSDIR  /TEMPDIR  /LOGDIR  /DASHBOARDDIR  /QUARANTINEDIR
  /TESTDIR  /GENERATEDIR  /RESULTDIR

PREFIXES (/option:texte)
  /LIBRARYPREFIX  /LOGPREFIX  /TEMPPREFIX  /DASHBOARDPREFIX
  /QUARANTINEPREFIX  /GENERATEPREFIX  /RESULTPREFIX

RETENTION (jours, defaut 90)
  /LOGRETENTION  /TEMPRETENTION  /QUARANTINERETENTION  /LIBRARYRETENTION
  /PURGEMMDD:MMJJ  /PURGEEND:MMJJ   fenetre de purge annuelle

PURGE FORCEE (efface les executions precedentes, quel que soit leur age)
  --purge-log  --purge-temp  --purge-quarantine
  --purge-library           ATTENTION : efface les livres deja classes

CHEMINS LONGS (etapes 12 et 13)
  /MAXPATHLEN:n                      seuil, 100 a 32000 (defaut : 255)
  /LONGPATHACTION:QUARANTINE ou REPORT   dossiers, mode /REAL (defaut : QUARANTINE)

INTEGRITE (etape 11 ; defaut : HEADER en /SIMULATION, STRUCT sinon)
  /INTEGRITY:STRUCT ou HEADER ou FULL ou OFF
  Variables : Integrity_Use_Qpdf / _Ffprobe / _7z (0=desactive, 1=actif)
    Integrity_Max_Load_Mb (700), Integrity_Max_Tool_Mb (500),
    Integrity_Max_Read_Mb (50)  - maximum 2047 Mo chacune
    Integrity_Slow_Seconds (60), Integrity_Max_Workers (1 a 4),
    Integrity_Max_Wait_Ticks (600), Integrity_Dry_Run (0 ou 1)

DOCUMENTATION EA ET TESTS (variables d'environnement)
  Pkg_Functional (defaut : Exigences_Et_Metier), Pkg_Technical (Architecture)
  Run_Step_17=0 desactive l'etape 17 ; Run_Tests_In_Step_16=0 : generation seule

PIPELINE (20 etapes, dans l'ordre d'execution)
  01  Quarantaine des dossiers inaccessibles ou verrouilles (PUSHD echoue)
  02  Suppression des fichiers de 0 octet puis des dossiers vides
  03  Quarantaine des extensions interdites (Ext_Banned_To_Delete)
  04  Quarantaine des dossiers listes dans Util\FoldersUnWanted.txt
  05  Quarantaine des fichiers listes dans FilesUnWanted.txt et BannedDocuments.txt
  06  Renommage des fichiers (SpecialCharacters.txt, extensions, collisions)
  07  Renommage des dossiers (memes regles, comparaison d'arborescences)
  08  Second passage de suppression des dossiers vides
  09  Quarantaine des dossiers en double (meme arborescence, memes octets)
  10  Quarantaine des fichiers en double (taille puis FC /B)
  11  Controle d'integrite TXT, MP4, PDF, ZIP (voir /INTEGRITY)
  12  Liste des fichiers dont le chemin depasse /MAXPATHLEN
  13  Liste (et quarantaine selon /LONGPATHACTION) des dossiers a chemin long
  14  Inventaire des fichiers dont le nom contient un underscore (_)
  15  Inventaire des dossiers dont le nom contient un underscore (_)
  16  Generation et execution des suites Unit, Integration, Regression, Usability, TestSuiteDetailled
  17  Referentiel Enterprise Architect (.eap), documentation (.docx, PNG, CSV) et catalogue UML
  18  Deplacement des fichiers retenus vers la bibliotheque et publication du depot EA
  19  Tableaux de bord HTML : index, indicateurs KPI, une page par etape
  20  Suppression finale des dossiers vides apres deplacement
  Etapes 16 a 19 : uniquement si Script_Version change (voir ReadMe.md)

CODES DE SORTIE
  0 succes        1 parametre ou dossier invalide     2 journal impossible
  3 dossier d'execution impossible                    4 erreurs journalisees

Documentation detaillee (pipeline, variables, configuration) : ReadMe.md
```

### Initialisation

`:Initialize`

```text
--------------------------------------------------------------------------
:Initialize
  Role        : Point d'entree du script (GOTO depuis l'en-tete).
                Initialise les constantes, chemins, compteurs, noms
                d'etapes et passe la main a :Parse_Arguments.
  Parametres  : aucun (contexte par variables globales)
  Lit         : aucun
  Ecrit       : Project_Name, Root_Dir, Script_Path, Profile,
                Integrity_Mode, Script_Version, Test_Suite_Name,
                Test_Suite_Report_Name, Max_Cmd_Path_Len,
                Long_Path_Action, Ext_Banned_To_Delete,
                Ext_Allowed_To_Retain, Default_Code_Page,
                Default_Purge_Mmdd, Default_Retention_Days, Source_Dir,
                Library_Dir, Util_Dir, EA_Dir, Project_EA_Dir,
                Outputs_Dir, Log_Dir, Temp_Dir,
                Dashboard_Dir, Quarantine_Dir, Test_Dir, Test_Project_Dir,
                Generate_Dir, Result_Dir, Result_Project_Dir,
                Dashboard_Project_Dir, Outputs_DOC_EA_Dir,
                Generate_Project_Dir, Quarantine_Run_Dir, Work_Run_Dir,
                Library_Run_Dir, File_System_Run_Dir, Repo_Run_Dir,
                Doc_Run_Dir, Generate_Run_Dir,
                Result_Run_Dir, Dashboard_Run_Dir, Profile_Given,
                Quiet_Mode, Review_Mode, Code_Page, Log_File, Purge_Mmdd,
                Purge_End_Mmdd, Purge_Library_Force, Purge_Log_Force,
                Purge_Temp_Force, Purge_Quarantine_Force, Step_Tag,
                Short_Scratch_Dir, Max_Scratch_Path_Len, Gate_Failed,
                Error_Count_Dir, Error_Count_File, Quarantine_Count_Dir,
                Quarantine_Count_File, Deleted_Count_Dir,
                Deleted_Count_File, Renamed_Count, Moved_Count,
                Library_Name, Source_Name, Util_Name, EA_Name,
                Outputs_Name, Outputs_DOC_EA_Name, Log_Name, Temp_Name,
                Dashboard_Name, Quarantine_Name, Test_Name, Generate_Name,
                Result_Name, Total_Steps, _Bibliotheque_, _Temp_, _Log_,
                _Test_, _Dashboard_, _Quarantine_, _Documentation_,
                _File_System_, _Repository_, _GENERATE_, _Result_,
                Default_Prefix, Library_Prefix, Log_Prefix, Temp_Prefix,
                File_System_Prefix, Dashboard_Prefix, Quarantine_Prefix,
                Repo_Prefix, Doc_Prefix, Temp_Prefix, Generate_Prefix,
                Result_Prefix, Library_Retention_Days, Log_Retention_Days,
                Temp_Retention_Days, Quarantine_Retention_Days,
                Step_Name_01, Step_Name_02, Step_Name_03, Step_Name_04,
                Step_Name_05, Step_Name_06, Step_Name_07, Step_Name_08,
                Step_Name_09, Step_Name_10, Step_Name_11, Step_Name_12,
                Step_Name_13, Step_Name_14, Step_Name_15, Step_Name_16,
                Step_Name_17, Step_Name_18, Step_Name_19, Step_Name_20,
                Step_Label_01, Step_Label_02, Step_Label_03,
                Step_Label_04, Step_Label_05, Step_Label_06,
                Step_Label_07, Step_Label_08, Step_Label_09,
                Step_Label_10, Step_Label_11, Step_Label_12,
                Step_Label_13, Step_Label_14, Step_Label_15,
                Step_Label_16, Step_Label_17, Step_Label_18,
                Step_Label_19, Step_Label_20
  Appelle     : aucun
  Appele par  : aucun appel direct
  Commandes   : MOVE
  Retour      : enchaine sur Parse_Arguments
--------------------------------------------------------------------------
:Initialize
```

### Etape 01

`:Step_01_Discard_Inaccessible_Folders`

```text
--------------------------------------------------------------------------
:Step_01_Discard_Inaccessible_Folders
  Role        : Parcourt recursivement tous les dossiers sous Source_Dir
                et met en quarantaine (Op_Quarantine) ceux qui sont
                inaccessibles, verrouilles ou dont l'acces est refuse
                (PUSHD echoue).
  Parametres  : aucun (contexte par variables globales)
  Lit         : Step_Name_01
  Ecrit       : Item_Reason
  Appelle     : Start_Step, For_Each_Folder, Log_Blank,
                Check_Folder_Access
  Appele par  : Run_All_Steps
  Commandes   : internes uniquement
  Retour      : EXIT /B 0
--------------------------------------------------------------------------
:Step_01_Discard_Inaccessible_Folders
```

### Etape 02

`:Step_02_Clean_Empty_Items`

```text
--------------------------------------------------------------------------
:Step_02_Clean_Empty_Items
  Role        : Supprime d'abord tous les fichiers de taille nulle (0
                octet), puis tous les dossiers vides (y compris ceux
                devenus vides apres la suppression des fichiers).
  Detail      : ReadMe.md, section "Etape 02"
  Parametres  : aucun (contexte par variables globales)
  Lit         : Step_Name_02
  Ecrit       : Item_Reason
  Appelle     : Start_Step, For_Each_File, For_Each_Folder, Log_Blank,
                Delete_If_Empty_File, Delete_If_Empty_Folder
  Appele par  : Run_All_Steps
  Commandes   : internes uniquement
  Retour      : EXIT /B 0
--------------------------------------------------------------------------
:Step_02_Clean_Empty_Items
```

### Etape 03

`:Step_03_Discard_Banned_Extensions`

```text
--------------------------------------------------------------------------
:Step_03_Discard_Banned_Extensions
  Role        : Identifie et met en quarantaine tous les fichiers dont
                l'extension figure dans Ext_Banned_To_Delete (.vtt .srt
                .rst .lnk .azw3 .url .epub .mobi .lst .num .pat .tmp).
  Detail      : ReadMe.md, section "Etape 03"
  Parametres  : aucun (contexte par variables globales)
  Lit         : Step_Name_03
  Ecrit       : Item_Reason
  Appelle     : Start_Step, For_Each_File, Log_Blank,
                Check_Banned_Extension
  Appele par  : Run_All_Steps
  Commandes   : internes uniquement
  Retour      : EXIT /B 0
--------------------------------------------------------------------------
:Step_03_Discard_Banned_Extensions
```

### Etape 04

`:Step_04_Discard_Unwanted_Folders`

```text
--------------------------------------------------------------------------
:Step_04_Discard_Unwanted_Folders
  Role        : Lit Util\FoldersUnWanted.txt et met en quarantaine tout
                dossier dont le nom correspond a une entree (exacte ou
                avec jokers * ?).
  Detail      : ReadMe.md, section "Etape 04"
  Parametres  : aucun (contexte par variables globales)
  Lit         : Step_Name_04, Folders_Unwanted_File
  Ecrit       : Item_Reason, Token_File, Unwanted_Kind
  Appelle     : Start_Step, Check_Token_File, Run_Unwanted_List, Log_Blank
  Appele par  : Run_All_Steps
  Commandes   : internes uniquement
  Retour      : EXIT /B 0
--------------------------------------------------------------------------
:Step_04_Discard_Unwanted_Folders
```

### Etape 05

`:Step_05_Discard_Unwanted_Files`

```text
--------------------------------------------------------------------------
:Step_05_Discard_Unwanted_Files
  Role        : Combine FilesUnWanted.txt et BannedDocuments.txt et met en
                quarantaine les fichiers correspondants (ou les journalise
                en audit selon les regles LOG:).
  Parametres  : aucun (contexte par variables globales)
  Lit         : Step_Name_05, File_System_Run_Dir, Files_Unwanted_File,
                Banned_Documents_File
  Ecrit       : Item_Reason, Token_File, Log_Msg, Ban_Line, Unwanted_Kind
  Appelle     : Start_Step, Log, Append_Banned_Line, Check_Token_File,
                Run_Unwanted_List, Log_Blank
  Appele par  : Run_All_Steps
  Commandes   : TYPE
  Retour      : EXIT /B 0
--------------------------------------------------------------------------
:Step_05_Discard_Unwanted_Files
```

### Etape 06

`:Step_06_Rename_Files`

```text
--------------------------------------------------------------------------
:Step_06_Rename_Files
  Role        : Normalise les noms de fichiers : suppression des
                caracteres de SpecialCharacters.txt, collapse des espaces,
                suppression du prefixe ~ (verrou Office), resolution des
                collisions (meme contenu = quarantaine, nom libre =
                renommage).
  Detail      : ReadMe.md, section "Etape 06"
  Parametres  : aucun (contexte par variables globales)
  Lit         : Step_Name_06, Special_Characters_File
  Ecrit       : Item_Reason, Token_File
  Appelle     : Start_Step, Check_Token_File, Prepare_Special_Tokens,
                For_Each_File, Log_Blank, Rename_One_File,
                Normalize_Extension
  Appele par  : Run_All_Steps
  Commandes   : internes uniquement
  Retour      : EXIT /B 0
--------------------------------------------------------------------------
:Step_06_Rename_Files
```

### Etape 07

`:Step_07_Rename_Folders`

```text
--------------------------------------------------------------------------
:Step_07_Rename_Folders
  Role        : Applique les memes regles de nettoyage de noms que Step_06
                aux dossiers (SpecialCharacters, espaces, collisions).
  Detail      : ReadMe.md, section "Etape 07"
  Parametres  : aucun (contexte par variables globales)
  Lit         : Step_Name_07, Special_Characters_File
  Ecrit       : Item_Reason, Token_File
  Appelle     : Start_Step, Check_Token_File, Prepare_Special_Tokens,
                For_Each_Folder, Log_Blank, Rename_One_Folder
  Appele par  : Run_All_Steps
  Commandes   : internes uniquement
  Retour      : EXIT /B 0
--------------------------------------------------------------------------
:Step_07_Rename_Folders
```

### Etape 08

`:Step_08_Clean_Empty_Folders`

```text
--------------------------------------------------------------------------
:Step_08_Clean_Empty_Folders
  Role        : Second passage de suppression des dossiers vides apres les
                renommages et quarantaines des etapes 06-07.
  Detail      : ReadMe.md, section "Etape 08"
  Parametres  : aucun (contexte par variables globales)
  Lit         : Step_Name_08
  Ecrit       : Item_Reason
  Appelle     : Start_Step, For_Each_Folder, Log_Blank,
                Delete_If_Empty_Folder
  Appele par  : Run_All_Steps
  Commandes   : internes uniquement
  Retour      : EXIT /B 0
--------------------------------------------------------------------------
:Step_08_Clean_Empty_Folders
```

### Etape 09

`:Step_09_Discard_Duplicate_Folders`

```text
--------------------------------------------------------------------------
:Step_09_Discard_Duplicate_Folders
  Role        : Detecte les dossiers dont la signature (structure + noms +
                tailles des fichiers enfants) est identique et met les
                doublons en quarantaine.
  Parametres  : aucun (contexte par variables globales)
  Lit         : Step_Name_09, File_System_Run_Dir
  Ecrit       : Item_Reason, Signature_Files, Signature_Dirs, Item_Path
  Appelle     : Start_Step, For_Each_Folder, Check_Duplicate_Folder,
                Log_Blank, Add_Folder_Signature
  Appele par  : Run_All_Steps
  Commandes   : DEL, SORT
  Retour      : EXIT /B 0
--------------------------------------------------------------------------
:Step_09_Discard_Duplicate_Folders
```

### Etape 10

`:Step_10_Discard_Duplicate_Files`

```text
--------------------------------------------------------------------------
:Step_10_Discard_Duplicate_Files
  Role        : Detecte les fichiers de meme taille puis compare leur
                contenu (lecture binaire).
  Detail      : ReadMe.md, section "Etape 10"
  Parametres  : aucun (contexte par variables globales)
  Lit         : Step_Name_10, File_System_Run_Dir
  Ecrit       : Item_Reason, Previous_Size, Item_Size, Item_Path
  Appelle     : Start_Step, For_Each_File, Check_Duplicate_File,
                Log_Blank, Add_Size_Entry
  Appele par  : Run_All_Steps
  Commandes   : DEL, SORT
  Retour      : EXIT /B 0
--------------------------------------------------------------------------
:Step_10_Discard_Duplicate_Files
```

### Etape 11

`:Step_11_Check_File_Integrity`

```text
--------------------------------------------------------------------------
:Step_11_Check_File_Integrity
  Role        : Orchestre le controle d'integrite en 3 phases : N1
                (CSCRIPT unique HEADER/STRUCT), repli natif CMD si absent
                ou en echec, puis N2 (lecture binaire COPY /B + outils
                externes en parallele en mode FULL).
  Parametres  : aucun (contexte par variables globales)
  Lit         : Step_Name_11, Integrity_Mode, File_System_Run_Dir,
                Project_EA_Dir, Project_Name, Root_Dir, Code_Page
  Ecrit       : Item_Reason, Log_Msg, Integrity_Files_List, Has_Qpdf,
                Has_Ffprobe, Seven_Zip_Exe, Vbs_Integrity_Script,
                Integrity_Out, Integrity_Skip_List, N1_Use_Vbs
  Appelle     : Start_Step, Set_Integrity_Defaults, Log, Log_Blank,
                Init_Integrity_Counters, Init_Integrity_Report,
                Ensure_Integrity_Probe, Build_File_List,
                Find_Integrity_Tools, Warn_Missing_Tools,
                Log_Integrity_Config, Run_N1_Vbs_Check,
                Run_N1_Native_Fallback, Run_N2_Deep_Checks,
                Cleanup_Integrity_Temp, Log_Integrity_Summary
  Appele par  : Run_All_Steps
  Commandes   : TYPE, TITLE
  Retour      : EXIT /B 0
--------------------------------------------------------------------------
:Step_11_Check_File_Integrity
```

### Etape 12

`:Step_12_List_Long_File_Paths`

```text
--------------------------------------------------------------------------
:Step_12_List_Long_File_Paths
  Role        : Identifie et journalise tous les fichiers dont le chemin
                complet depasse Max_Cmd_Path_Len (255 caracteres par
                defaut).
  Parametres  : aucun (contexte par variables globales)
  Lit         : Step_Name_12
  Ecrit       : Item_Reason, Item_Label, Long_Path_Count, Log_Msg
  Appelle     : Start_Step, For_Each_File, Log, Log_Blank,
                Report_Long_Path
  Appele par  : Run_All_Steps
  Commandes   : internes uniquement
  Retour      : EXIT /B 0
--------------------------------------------------------------------------
:Step_12_List_Long_File_Paths
```

### Etape 13

`:Step_13_List_Long_Folder_Paths`

```text
--------------------------------------------------------------------------
:Step_13_List_Long_Folder_Paths
  Role        : Identifie et journalise tous les dossiers dont le chemin
                complet depasse Max_Cmd_Path_Len (255 par defaut) et les
                met en quarantaine selon Long_Path_Action.
  Parametres  : aucun (contexte par variables globales)
  Lit         : Step_Name_13
  Ecrit       : Item_Reason, Item_Label, Long_Path_Count,
                Long_Moved_Index, Log_Msg
  Appelle     : Start_Step, For_Each_Folder, Log, Log_Blank,
                Handle_Long_Folder
  Appele par  : Run_All_Steps
  Commandes   : internes uniquement
  Retour      : EXIT /B 0
--------------------------------------------------------------------------
:Step_13_List_Long_Folder_Paths
```

### Etape 14

`:Step_14_List_Files_With_Underscore`

```text
--------------------------------------------------------------------------
:Step_14_List_Files_With_Underscore
  Role        : Liste tous les fichiers dont le nom contient au moins un
                caractere underscore (_).
  Detail      : ReadMe.md, section "Etape 14"
  Parametres  : aucun (contexte par variables globales)
  Lit         : Step_Name_14
  Ecrit       : Item_Label, Total_Label, Underscore_Total
  Appelle     : Start_Step, For_Each_File, Log_Underscore_Total,
                Log_Blank, Report_Underscore
  Appele par  : Run_All_Steps
  Commandes   : internes uniquement
  Retour      : EXIT /B 0
--------------------------------------------------------------------------
:Step_14_List_Files_With_Underscore
```

### Etape 15

`:Step_15_List_Folders_With_Underscore`

```text
--------------------------------------------------------------------------
:Step_15_List_Folders_With_Underscore
  Role        : Liste tous les dossiers dont le nom contient au moins un
                caractere underscore (_).
  Detail      : ReadMe.md, section "Etape 15"
  Parametres  : aucun (contexte par variables globales)
  Lit         : Step_Name_15
  Ecrit       : Item_Reason, Item_Label, Total_Label, Underscore_Total
  Appelle     : Start_Step, For_Each_Folder, Log_Underscore_Total,
                Log_Blank, Report_Underscore
  Appele par  : Run_All_Steps
  Commandes   : internes uniquement
  Retour      : EXIT /B 0
--------------------------------------------------------------------------
:Step_15_List_Folders_With_Underscore
```

### Etape 16

`:Step_16_Generation_And_Updating_External_Test_Files`

```text
--------------------------------------------------------------------------
:Step_16_Generation_And_Updating_External_Test_Files
  Role        : Gate de version : si Script_Version a change (ou fichier
                version absent), regenere les 4 suites de tests externes
                (Unit, Integration, Regression, Usability) a partir des
                modeles et de eBibliothequeMetadata.ini, puis les execute
                et produit un rapport consolide.
  Parametres  : aucun (contexte par variables globales)
  Lit         : Step_Name_16, Profile, Generate_Run_Dir,
                eBibliotheque_Testing
  Ecrit       : Item_Reason, Log_Msg, Expected_Test_Script_Version,
                Run_Tests_In_Step_16, Files_Created, Files_Failed,
                Files_Total, Tests_Failed, Unit_Test_Status,
                Integration_Test_Status, Regression_Test_Status,
                Usability_Test_Status, Integrity_Test_Status,
                Version_Test_Status, Suite_Test_Status, Suite_Console,
                Gate_Failed
  Appelle     : Start_Step, Check_Version_Change, Log_Blank, Log,
                Step_16_Init, Step_16_Create_All_Test_Suites,
                Step_16_Run_All_Test_Suites, Step_16_Write_Summary_Log,
                Step_16_Report
  Appele par  : Run_All_Steps
  Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
                /TEST (rien n'est modifie hors mode Real)
  Commandes   : internes uniquement
  Retour      : EXIT /B 0, %ERRORLEVEL%
--------------------------------------------------------------------------
:Step_16_Generation_And_Updating_External_Test_Files
```

### Etape 17

`:Step_17_Generate_Documentation_With_Enterprise_Architect`

```text
--------------------------------------------------------------------------
:Step_17_Generate_Documentation_With_Enterprise_Architect
  Role        : Gate de version (mode Real uniquement) : invoque via
                CSCRIPT les scripts Create_Repo_eBibliotheque.vbs (modele
                .eap UML/ArchiMate) et Create_Doc_eBibliotheque.vbs
                (documentation Word fonctionnelle et technique).
  Parametres  : aucun (contexte par variables globales)
  Lit         : Step_Name_17, Profile, Doc_Run_Dir, Run_Step_17,
                Project_EA_Dir, Project_Name, Repo_Run_Dir, Log_Dir,
                Run_Timestamp, File_System_Run_Dir
  Ecrit       : Item_Reason, Log_Msg, Tpl_Functional, Tpl_Technical,
                Pkg_Functional, Pkg_Technical, Gate_Failed, Cscript_Exe,
                Create_Repository_Script, Create_Document_Script,
                Model_File, Journal_File, Creation_Flag, Error_File
  Appelle     : Start_Step, Check_Version_Change, Log_Blank, Log,
                Step_17_Failure, Create_Repository,
                Add_Word_Trusted_Location, Export_Model, Generate_Catalog
  Appele par  : Run_All_Steps
  Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
                /TEST (rien n'est modifie hors mode Real)
  Commandes   : CSCRIPT
  Retour      : EXIT /B 0
--------------------------------------------------------------------------
:Step_17_Generate_Documentation_With_Enterprise_Architect
```

### Etape 18

`:Step_18_Copy_Retained_Items`

```text
--------------------------------------------------------------------------
:Step_18_Copy_Retained_Items
  Role        : Gate de version (mode Real) : deplace les fichiers retenus
                vers Library_Run_Dir en reproduisant l'arborescence, puis
                publie depot EA, documentation, tests generes et resultats
                dans leurs dossiers de sortie.
  Detail      : ReadMe.md, section "Etape 18"
  Parametres  : aucun (contexte par variables globales)
  Lit         : Step_Name_18, Profile, Outputs_DOC_EA_Dir,
                Generate_Project_Dir, Repo_Run_Dir, Outputs_Dir,
                Doc_Run_Dir, Generate_Run_Dir, Result_Run_Dir,
                Result_Project_Dir
  Ecrit       : Item_Reason
  Appelle     : Start_Step, Log_Blank, Check_Version_Change,
                Backup_ReadMe, For_Each_File, Copy_Repo_Files,
                Copy_Doc_Folders, Copy_Generate_Files, Copy_Result_Files,
                Move_Library_Files
  Appele par  : Run_All_Steps
  Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
                /TEST (rien n'est modifie hors mode Real)
  Commandes   : MD, MOVE
  Retour      : EXIT /B 0
--------------------------------------------------------------------------
:Step_18_Copy_Retained_Items
```

### Etape 19

`:Step_19_Generate_And_Update_All_Dashboards`

```text
--------------------------------------------------------------------------
:Step_19_Generate_And_Update_All_Dashboards
  Role        : Gate de version (mode Real) : genere les pages HTML de
                tableau de bord (index, KPI, timestamp, une page par
                etape) a partir des compteurs et du journal, puis les
                publie dans Dashboard_Run_Dir et Dashboard_Project_Dir.
  Detail      : ReadMe.md, section "Etape 19"
  Parametres  : aucun (contexte par variables globales)
  Lit         : Step_Name_19, Profile, Dashboard_Project_Dir,
                Dashboard_Run_Dir
  Ecrit       : Item_Reason, Log_Msg, Error_Count_File, Gate_Failed
  Appelle     : Start_Step, Check_Version_Change, Log_Blank, Log,
                Generate_Kpi_Dashboard, Generate_All_Steps_Dashboards,
                Copy_Dashboard_Files
  Appele par  : Run_All_Steps
  Profil      : comportement different selon /REAL, /SIMULATION, /AUDIT ou
                /TEST (rien n'est modifie hors mode Real)
  Commandes   : DEL
  Retour      : EXIT /B 0
--------------------------------------------------------------------------
:Step_19_Generate_And_Update_All_Dashboards
```

### Etape 20

`:Step_20_Clean_Remaining_Empty_Folders`

```text
--------------------------------------------------------------------------
:Step_20_Clean_Remaining_Empty_Folders
  Role        : Dernier nettoyage : supprime tous les dossiers devenus
                vides apres les deplacements de l'etape 18.
  Detail      : ReadMe.md, section "Etape 20"
  Parametres  : aucun (contexte par variables globales)
  Lit         : Step_Name_20
  Ecrit       : Item_Reason
  Appelle     : Delete_If_Empty_Folder, Start_Step, For_Each_Folder
  Appele par  : Run_All_Steps
  Commandes   : MOVE
  Retour      : EXIT /B 0
--------------------------------------------------------------------------
:Step_20_Clean_Remaining_Empty_Folders
```
