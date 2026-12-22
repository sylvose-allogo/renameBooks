# CONVENTIONS.md — eBibliotheque / RenameBooks

> Bannière (2026-12-19_23-00-00) : bannière détaillée des fonctionnalités et options de `eBibliotheque.bat` ci-dessous ; format des journaux en section 2 ; options en ligne de commande en section 5. Préfixes obligatoires : `[INFO]`, `[WARN]`, `[ERROR]`, `[DEBUG]`. Fins de ligne `CRLF` pour tous les fichiers projet (`.bat`, `.vbs`, `.ini`, `.md`, `.txt`).

**Projet** : eBibliotheque / BookMetadataRenamer (Servicegiciel Inc)  
**Auteur** : Sylvose Allogo — sylvose.allogo@yahoo.com  
**Version du document** : 1.0  
**Date** : 2026-12-19_23-00-00  
**Statut** : Référence normative pour les changements de nommage, bannières, dispatchers et journalisation

## Bannière du programme

> Source de vérité : l'en-tête de `eBibliotheque.bat` v1.0 (fonctionnalités, options en ligne de commande, variables d'environnement, codes de sortie, journaux).

```text
============================================================================
BANNIERE   : Conventions.md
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

Ce fichier versionne les conventions de nommage, de journalisation et de structure
appliquées au code Batch (`.bat`), VBScript (`.vbs`), fichiers de configuration
(`Util\*.txt`, `*.ini`) et à la documentation.

Toute modification future de convention doit être ajoutée ici avec une entrée
datée dans le journal des changements (fin de document).

---

## 0. Format de date unique (obligatoire)

Tous les horodatages (bannières, journaux, noms de dossiers, fichiers de résultats, tests) utilisent exclusivement :

```text
YYYY-MM-DD_HH-MM-SS
```

Exemples conformes : `2026-12-18_12-00-00`, `2026-12-17_16-48-53`.

Interdits : formats avec `/`, `:` dans la partie heure pour les noms de fichiers, ou `HH-MI-SS` (MI n'est pas utilisé ; MM = minutes).

---

## 1. Identifiants (Batch et VBS)

| Élément | Convention | Exemple |
|---------|------------|---------|
| Commandes Batch | MAJUSCULES | `SETLOCAL`, `CALL`, `IF`, `FOR` |
| Labels de sous-routines | Pascal_Snake_Case | `:Step_17_Generate_Documentation_With_Enterprise_Architect` |
| Variables | Pascal_Snake_Case | `Doc_Run_Dir`, `Return_Code`, `Log_Msg` |
| Constantes VBS | Pascal_Snake_Case | `Rc_Success`, `Wd_Format_Docx` |
| Fichiers de projet | PascalCase ou nom métier stable | `eBibliotheque.bat`, `Create_Doc_eBibliotheque.vbs` |
| Dossiers techniques | Pascal_Snake ou nom métier | `Log\`, `Test\eBibliotheque\`, `EA\eBibliotheque\` |

Règles :

- Pas de camelCase ni de snake_case pure pour les identifiants publics.
- Préfixe de type uniquement si nécessaire à la clarté (`Rc_` pour codes retour).
- Les noms d’étapes suivent le motif `Step_NN_Description_In_English_Or_French_Stable`.

---

## 2. Journalisation — format de référence

### 2.1 Format général (dispatcher Batch `:Log`)

```text
YYYY-MM-DD_HH-MM-SS [Profile] [Step NN : Title] [SEVERITY] message
```

L'horodatage est produit par `:Make_Timestamp` ; le titre d'étape est absent hors étape.

Exemple :

```text
2026-12-19_14-16-34 [Real] [Step 06 : Rename files] [INFO] [RENAMED FILE] old -> new
```

Sévérités reconnues par `:Log` :

- `[INFO]` — progression, succès, statistiques
- `[WARN]` — anomalie non bloquante (aussi déduite de `[QUARANTINED:`, `[FOLDER, `, `[FILE, `)
- `[ERROR]` — échec bloquant ou partiel critique
- `[DEBUG]` — détail (si activé)

Le corps du message peut aussi commencer par `[INFO]`, `[WARN]`, `[ERROR]`,
`[DEBUG]` ; le logger extrait alors la sévérité et la normalise en tête.

Les lignes `[WARN]` et `[ERROR]` sont enrichies par `:Classify_Log` :
`[CAT:<CONFIG|PERF|EXCEPTION|DATA|GENERAL>] [GRAVITY:<CRITICAL|MAJOR|MINOR>]` en tête, puis
` | ROOT_CAUSE: … | IMPACT: …` en fin de ligne. Une ligne contenant `[PERF]` relève de `CAT:PERF`.

### 2.2 Format spécifique étape 17 (Create_Repo / Create_Doc VBS)

**Format imposé** (timestamp + profil + étape + sévérité + message) :

```text
YYYY-MM-DD_HH-MM-SS [Profile] [Step 17] [SEVERITY] Label : Detail
```

Exemples :

```text
2026-12-16_00-23-14 [Real] [Step 17] [INFO] Model opened
2026-12-16_00-23-24 [Real] [Step 17] [WARN] Non-traceability link : id=… ; type=Association ; …
2026-12-16_00-23-24 [Real] [Step 17] [INFO] Coverage : 1/2 requirements
2026-12-16_00-23-37 [Real] [Step 17] [INFO] End of run : return code=0 ; warnings=0
```

Règles de classification étape 17 :

| Situation | Sévérité |
|-----------|----------|
| Démarrage / arrêt, modèle ouvert, compteurs, CSV écrits, rapport généré, insertion Word | `[INFO]` |
| Association acteur ↔ cas d’utilisation (attendue, hors traçabilité formelle) | `[INFO]` |
| Lien hors traçabilité, exigence non couverte, couverture partielle, package incomplet, PNG/rapport sans résultat | `[WARN]` |
| Fichier manquant, EA/Word indisponible, échec création modèle, exception non gérée | `[ERROR]` |
| Détail interne de parcours | `[DEBUG]` (uniquement si `/Debug`) |

### 2.3 Relais journal VBS → log principal

`:Relay_Journal_To_Log` recopie **telles quelles** les lignes du journal VBS
(format déjà complet avec horodatage). Aucun re-préfixage via `:Log`.

Fichier journal partagé (exemple) :

```text
%Log_Dir%\Journal_Repo_And_Doc_%Project_Name%_%Run_Timestamp%.log
```

---

## 3. Codes de retour (Batch et VBS)

### 3.1 `eBibliotheque.bat`

| Code | Signification |
|------|---------------|
| 0 | Succès |
| 1 | Paramètre ou dossier invalide (option inconnue, deux modes différents, valeur hors plage) |
| 2 | Journal impossible |
| 3 | Dossier d'exécution impossible |
| 4 | Erreurs journalisées |

### 3.2 Scripts VBS d'Enterprise Architect

| Code | Constante (VBS) | Signification |
|------|-----------------|---------------|
| 0 | `Rc_Success` | Succès |
| 10 | `Rc_Partial_Success` | Succès avec avertissements |
| 20 | `Rc_Invalid_Parameter` | Paramètre invalide |
| 21 | `Rc_Model_Not_Found` | Modèle introuvable |
| 22 | `Rc_Output_Dir` | Dossier de sortie |
| 23 | `Rc_Model_Creation` | Création modèle |
| 30 | `Rc_Ea_Unavailable` | Enterprise Architect indisponible |
| 31 | `Rc_Model_Open` | Ouverture modèle |
| 40 | `Rc_Extraction` | Extraction |
| 50 | `Rc_Png_Export` | Export PNG |
| 60 | `Rc_Matrix` | Matrice |
| 70 | `Rc_Ea_Report` | Rapport EA |
| 80 | `Rc_Word_Unavailable` | Word indisponible |
| 81 | `Rc_Word_Assembly` | Assemblage Word |
| 99 | `Rc_Unexpected` | Erreur inattendue |

Les suites de tests doivent s’aligner sur ces codes lorsqu’elles assertent un
`ERRORLEVEL`.

---

## 4. Structure des sous-routines (commentaire standard)

Chaque label Batch documenté suit le bloc :

```text
REM --------------------------------------------------------------------------
REM :Nom_Du_Label
REM   Role        : …
REM   Parametres  : …
REM   Lit         : …
REM   Ecrit       : …
REM   Appelle     : …
REM   Appele par  : …
REM   Commandes   : …
REM   Retour      : …
REM --------------------------------------------------------------------------
```

En VBS, équivalent en commentaires :

```text
' Type / Parametres / Retour / Globales / Appelle / Appele par
```

---

## 5. Ligne de commande (CLI)

- Syntaxe `/option:valeur` (guillemets si espaces) ; options insensibles à la casse ; valeur après `:` sans espace : `/ROOT:D:\Data\workspace`
- Options de purge forcée sans valeur : `--purge-log`, `--purge-temp`, `--purge-quarantine`, `--purge-library`
- Aide via `/?` (code 0) ; une option inconnue affiche l'aide et quitte avec le code 1
- Un seul mode à la fois (`/REAL`, `/SIMULATION`, `/AUDIT`, `/TEST`), sinon code 1

Options de `eBibliotheque.bat` :

| Groupe | Options |
|--------|---------|
| Modes | `/REAL` (défaut), `/SIMULATION`, `/AUDIT`, `/TEST` |
| Affichage | `/QUIET`, `/REVIEW`, `/CP:<page>` (défaut 65001), `/?` |
| Dossiers | `/ROOT`, `/SOURCEDIR`, `/LIBRARYDIR`, `/UTILDIR`, `/EADIR`, `/PROJECTEADIR`, `/OUTPUTSDIR`, `/TEMPDIR`, `/LOGDIR`, `/DASHBOARDDIR`, `/QUARANTINEDIR`, `/TESTDIR`, `/GENERATEDIR`, `/RESULTDIR` |
| Préfixes | `/LIBRARYPREFIX`, `/LOGPREFIX`, `/TEMPPREFIX`, `/DASHBOARDPREFIX`, `/QUARANTINEPREFIX`, `/GENERATEPREFIX`, `/RESULTPREFIX` |
| Rétention (jours, défaut 90) | `/LOGRETENTION`, `/TEMPRETENTION`, `/QUARANTINERETENTION`, `/LIBRARYRETENTION` |
| Fenêtre de purge annuelle | `/PURGEMMDD:MMJJ` (défaut 0101), `/PURGEEND:MMJJ` (défaut début + 30 jours) |
| Purge forcée | `--purge-log`, `--purge-temp`, `--purge-quarantine`, `--purge-library` |
| Chemins longs | `/MAXPATHLEN:n` (100 à 32000, défaut 255), `/LONGPATHACTION:QUARANTINE\|REPORT` |
| Intégrité (étape 11) | `/INTEGRITY:STRUCT\|HEADER\|FULL\|OFF` |

### 5.1 Variables d'environnement lues au lancement

| Famille | Variables |
|---------|-----------|
| Préfixes | `Default_Prefix`, `Library_Prefix`, `Log_Prefix`, `Temp_Prefix`, `Test_Prefix`, `File_System_Prefix`, `Dashboard_Prefix`, `Quarantine_Prefix`, `Repo_Prefix`, `Doc_Prefix`, `Result_Prefix`, `Generate_Testing_Prefix`, `Unit_Testing_Prefix`, `Integration_Testing_Prefix`, `Regression_Testing_Prefix`, `Usability_Testing_Prefix`, `Integrity_Testing_Prefix`, `Test_Suite_Testing_Prefix` |
| Rétention | `Library_Retention_Days`, `Log_Retention_Days`, `Temp_Retention_Days`, `Quarantine_Retention_Days` |
| Intégrité | `Integrity_Exts`, `Integrity_Use_Qpdf`, `Integrity_Use_Ffprobe`, `Integrity_Use_7z`, `Integrity_Max_Load_Mb`, `Integrity_Max_Tool_Mb`, `Integrity_Max_Read_Mb`, `Integrity_Slow_Seconds`, `Integrity_Max_Workers`, `Integrity_Max_Wait_Ticks`, `Integrity_Dry_Run` |
| Documentation EA | `Pkg_Functional`, `Pkg_Technical` |
| Tests | `Run_Tests_In_Step_16`, `Run_Step_17`, `eBibliotheque_Testing` (interne) |

### 5.2 Options des programmes associés

| Programme | Options |
|-----------|---------|
| `Check_File_Integrity_eBibliotheque.vbs` | `/List:`, `/Out:`, `/Level:STRUCT\|HEADER`, `/MaxPathLen:`, `/MaxLoadMb:`, `/Charset:utf-8` |
| `Create_Repo_eBibliotheque.vbs` | `/Model:` |
| `Create_Doc_eBibliotheque.vbs` | `/Model:`, `/Doc_Run_Dir:`, `/Tpl_Functional:`, `/Tpl_Technical:`, `/Pkg_Functional:`, `/Pkg_Technical:` |
| `Generate_Catalog_eBibliotheque.bat` | `/ROOT:`, `/OUT:`, `/MODEL:` |
| Suites de tests | `/ROOT:` (passé par l'étape 16) ; autres options : `/?` de chaque suite |

---

## 6. Fichiers Util\

| Fichier | Rôle |
|---------|------|
| `BannedDocuments.txt` | Extensions / motifs de documents bannis |
| `ExcludedFolders.txt` | Dossiers exclus du parcours |
| `FilesUnWanted.txt` | Fichiers indésirables |
| `FoldersUnWanted.txt` | Dossiers indésirables |
| `SpecialCharacters.txt` | Caractères spéciaux à traiter au renommage |

Une entrée par ligne. `#` en début de ligne = commentaire (une ligne contenant seulement `#` est un jeton dans
`SpecialCharacters.txt`) ; lignes vides ignorées ; jokers `*` et `?` ; préfixe `LOG:` = audit sans quarantaine
(`FilesUnWanted.txt`, `FoldersUnWanted.txt`, `BannedDocuments.txt`). Dans `SpecialCharacters.txt`, `~` et `!`
sont traités par découpage du nom (un `~` initial est donc retiré) ; `*` et `"` sont ignorés (interdits dans un nom Windows).

---

## 7. Suites de tests

| Suite | Script type | Objectif |
|-------|-------------|---------|
| Unit | `UnitTesting*.bat` | Sous-routines isolées, CLI |
| Integration | `IntegrationTesting*.bat` | Enchaînement pipeline |
| Regression | `RegressionTesting*.bat` | Non-régression |
| Usability | `UsabilityTesting*.bat` | Aide, options, chemins |
| Integrity | `IntegrityTesting*.bat` | Étape 11 (fixtures TXT, PDF, MP4, ZIP, modes STRUCT/HEADER/FULL/OFF) |
| CheckVersionChange | `CheckVersionChange*.bat` | Gate de version des étapes 16 à 19 |
| Test Suite | `TestSuiteDetailled<Projet>.bat` / `Run_All_Tests.bat` | Agrégation |

Les suites portent le nom du projet en suffixe (`UnitTestingeBibliotheque.bat`). Résultat attendu d'une assertion :

- `[PASS] description`
- `[FAIL] description`

Fichiers de résultats : `Result<Suite><Projet>.txt` dans `Result\<Projet>\` ; l'étape 16 lit le premier `[FAIL]` de chacun.
`Run_All_Tests.bat` : code 0 = tout passe, 1 = au moins un échec, 2 = option invalide.

---

## 8. Journal des changements de convention

| Date | Version | Changement |
|------|---------|------------|
| 2026-12-19 | 1.0 | Alignement sur `eBibliotheque.bat` : bannière détaillée ; format de journal avec horodatage, `CAT`, `GRAVITY`, `ROOT_CAUSE`, `IMPACT` ; codes de sortie du BAT ; options CLI complètes, variables d'environnement et options des programmes associés ; règles des fichiers `Util\` ; suites Integrity et CheckVersionChange. |
| 2026-12-16 | 1.0 | Création du fichier. Format de log étape 17 figé : `timestamp [Profile] [Step 17] [SEVERITY] message`. Relais journal VBS sans re-préfixage. Harmonisation `Journal_File` / `Log_Prefix` entre BAT et VBS. |

---

*Fin de CONVENTIONS.md*
