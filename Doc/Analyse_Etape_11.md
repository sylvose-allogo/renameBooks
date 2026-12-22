# Analyse de `Step_11_Check_File_Integrity` — architecture, algorithme, performance

**Projet** : eBibliotheque (Servicegiciel Inc)  
**Auteur** : Sylvose Allogo — sylvose.allogo@yahoo.com  
**Version du document** : 1.0  
**Date** : 2026-12-19_23-00-00  
**Source analysée** : `eBibliotheque.bat` v1.0 (étape 11 et routines `Integrity` / `N1` / `N2`), journal de référence `eBibliotheque_Log_2026-12-17_20-50-18.log` (avant) et journal `eBibliotheque_Log_2026-12-19_14-12-02.log` (après)

> Statut (2026-12-19_23-00-00) : **la solution proposée est implémentée** dans `eBibliotheque.bat` v1.0 (phase N1 par `Check_File_Integrity_eBibliotheque.vbs`, repli CMD natif, phase N2 avec lecture `COPY /B` et workers parallèles, rapport CSV). Les sections 2 et 3 décrivent désormais l'architecture implémentée ; l'ancienne architecture est conservée en section 11. Les sections 4 à 9 restent la base de la décision.

## Bannière du programme

> Source de vérité : l'en-tête de `eBibliotheque.bat` v1.0 (fonctionnalités, options en ligne de commande, variables d'environnement, codes de sortie, journaux).

```text
============================================================================
BANNIERE   : Analyse_Etape_11.md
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

---

## 0. État de mise en œuvre

| Proposition (section 6) | État dans `eBibliotheque.bat` |
|-------------------------|-------------------------------|
| N0 pré-filtre | Implémenté : extension (`Integrity_Exts`), liste `Files.lst` reconstruite, taille, chemin ≥ 260 caractères → `[WARN]` non vérifié |
| N1 structurel, un seul CSCRIPT | Implémenté : `:Run_N1_Vbs_Check` ; options VBS `/List /Out /Level /MaxPathLen:259 /MaxLoadMb /Charset:utf-8` ; sélection de `cscript.exe` 64 bits (`Sysnative`, `System32`, `SysWOW64`) |
| `/INTEGRITY:STRUCT` | Implémenté et **défaut hors simulation** (HEADER reste le défaut en `/SIMULATION`) |
| Repli sans VBS | Implémenté : `:Run_N1_Native_Fallback` (ouverture + signature magique, pas de lecture `TYPE`) ; déclenché si le VBS est absent, en échec, ou si la page de codes n'est pas 65001 |
| N2 profond | Implémenté (mode FULL) : `:Run_N2_Deep_Checks` ; lecture `COPY /B` triée par taille décroissante ; QPDF, FFPROBE, 7-Zip en parallèle (`:Run_External_Tools_Parallel`) |
| Statuts du VBS | `TRUNCATED`, `EMPTY`, `UNREADABLE`, `UNVERIFIABLE`, autre = corrompu (la proposition citait `BAD_HEADER` : l'implémentation traite tout statut non listé comme corrompu) |
| Rapport détaillé | Ajouté : `Integrity_Report.csv` (`QUARANTINED`, `WOULD_QUARANTINE`, `UNVERIFIED`, `SKIPPED_SIZE`, `TOOL_MISSING`) |
| Simulation de la quarantaine | Ajouté : `Integrity_Dry_Run=1` (`[DRY-RUN] Would quarantine`) |
| Cache `Integrity_Cache.lst` | Non implémenté |
| Tests de l'étape 11 | `IntegrityTestingeBibliotheque.bat` existe (fixtures TXT, PDF, MP4, ZIP) ; voir le Changelog |

---

## 1. Résumé

| Constat | Valeur |
|---------|--------|
| Durée de l'étape 11 (journal 2026-12-17_20-50-18) | **167 s** sur 863 s de pipeline, soit **19 %** : c'est l'étape la plus longue |
| Fichiers contrôlés | 190 (167 MP4, 13 PDF, 9 TXT, 1 ZIP) |
| Volume des fichiers | 7,95 Go (MP4 : 7,88 Go, soit 99 %) |
| Volume réellement lu en entier | 145 fichiers, 2,66 Go (fichiers ≤ 50 Mo) |
| Volume jamais lu en entier | 45 fichiers, 5,29 Go (fichiers > 50 Mo, les plus exposés à une troncature) |
| Outils externes (QPDF, FFPROBE, 7-Zip) | aucun trouvé : temps d'outils = 0, donc **tout le temps est du contrôle natif** |
| Débit apparent de la lecture complète | environ **16 à 25 Mo/s** selon le coût fixe par fichier |

**Cause principale** : la lecture complète par `TYPE "%Item_Path%" >NUL` (mode FULL). Elle représente l'essentiel des 167 s et, paradoxalement, elle ne lit pas les gros fichiers (> 50 Mo), qui sont ceux où une troncature de téléchargement est la plus probable.

**Proposition** (section 6) : remplacer la lecture complète par un **contrôle structurel** (début et fin de fichier : atomes MP4, trailer PDF, fin de répertoire central ZIP) exécuté par **un seul processus CSCRIPT pour toute la liste**, et réserver la lecture complète et les outils externes à un niveau « profond » optionnel, exécuté en parallèle. Estimation : de 167 s à **moins de 10 s** pour le niveau structurel, avec une meilleure détection des fichiers tronqués.

---

## 2. Architecture implémentée

### 2.1 Position dans le pipeline

`Run_All_Steps` appelle `:Step_11_Check_File_Integrity` entre l'étape 10 (doublons) et l'étape 12 (chemins longs). À ce stade les étapes 1 à 10 ont déjà retiré les fichiers vides, d'extension interdite, indésirables et en doublon. L'étape 11 ne déplace que les fichiers corrompus, tronqués ou vides (quarantaine, sauf en profil non Real ou avec `Integrity_Dry_Run=1`).

### 2.2 Graphe d'appels

```text
Step_11_Check_File_Integrity
├─ Start_Step ; Set_Integrity_Defaults          (mode, limites, outils, workers)
├─ [OFF] WARN « Integrity check disabled » et fin
├─ Init_Integrity_Counters (chrono Read_Centiseconds) ; Init_Integrity_Report (Integrity_Report.csv)
├─ Ensure_Integrity_Probe                        (Probe.bin, lecture d'en-tête du repli)
├─ Build_File_List                               (Files.lst reconstruit : celui de l'étape 10 est périmé)
├─ [FULL] Find_Integrity_Tools ; Warn_Missing_Tools
├─ Log_Integrity_Config
├─ Phase N1
│  ├─ Run_N1_Vbs_Check → Handle_N1_Anomaly → Report_Unverified | Dispatch_Quarantine
│  └─ si VBS absent, en échec ou page de codes ≠ 65001 :
│     Run_N1_Native_Fallback → Check_One_File_Native → Check_{Pdf,Mp4,Zip}_Header_Only | Check_Txt_File
├─ [FULL] Phase N2 : Run_N2_Deep_Checks
│  ├─ Add_To_Deep_List → Integrity_Deep_Sized.lst, tri SORT /R (plus gros d'abord)
│  ├─ Check_Full_Binary_Read                     (COPY /B ≤ Integrity_Max_Read_Mb)
│  └─ Run_External_Tools_Parallel                (Enqueue_Tool_File, Append_To_Slice, Write_Tool_Worker_Script,
│                                                 Wait_For_Tool_Workers → Wait_Loop, Handle_Tool_Result)
├─ Cleanup_Integrity_Temp
└─ Log_Integrity_Summary                         ([PERF] compteurs, durée, chemin du CSV)
```

Toute mise en quarantaine passe par `:Dispatch_Quarantine` (trace CSV, `Integrity_Dry_Run`, `Op_Quarantine`). Un fichier non vérifiable reste en place (`:Report_Unverified`, `[WARN]`).

### 2.3 Modes et variables

| Mode (`/INTEGRITY:`) | Défaut | Contrôles |
|----------------------|--------|-----------|
| `OFF` | — | aucun (`[WARN]`) |
| `HEADER` | profil Simulation | N1 niveau HEADER : ouverture + signature d'en-tête |
| `STRUCT` | autres profils | N1 niveau STRUCT : en-tête + structure début/fin (voir 6.3) |
| `FULL` | — | STRUCT + N2 : `COPY /B` ≤ `Integrity_Max_Read_Mb` + outils externes ≤ `Integrity_Max_Tool_Mb` |

| Variable | Défaut | Rôle |
|----------|--------|------|
| `Integrity_Exts` | `txt mp4 pdf zip` | extensions contrôlées |
| `Integrity_Use_Qpdf`, `Integrity_Use_Ffprobe`, `Integrity_Use_7z` | 1 | 0 désactive l'outil |
| `Integrity_Max_Load_Mb` | 700 (1 à 2047) | taille maximale chargée par le VBS (au-delà : en-tête seul, compteur `head_only`) |
| `Integrity_Max_Tool_Mb` | 500 (max 2047) | au-delà : outil ignoré, `[WARN] [PERF]` |
| `Integrity_Max_Read_Mb` | 50 (max 2047) | au-delà : ouverture seulement (`SKIPPED_SIZE`) |
| `Integrity_Slow_Seconds` | 60 | seuil du WARN de lenteur par outil |
| `Integrity_Max_Workers` | `NUMBER_OF_PROCESSORS`, 1 à 4 | workers parallèles de la phase N2 |
| `Integrity_Max_Wait_Ticks` | 600 (1 tick = 1 s) | attente maximale des workers |
| `Integrity_Dry_Run` | 0 | 1 : `[DRY-RUN] Would quarantine`, rien n'est déplacé |
| `Has_Qpdf`, `Has_Ffprobe`, `Seven_Zip_Exe` | détectés | présence des outils (mode FULL) |

Le plafond de 2047 Mo vient de l'arithmétique 32 bits de `SET /A` ; les comparaisons de taille utilisent une valeur paddée sur 15 chiffres (`:Compare_Size_Pad`), sûre au-delà de 2 Go.

### 2.4 Options en ligne de commande concernées

`/INTEGRITY:STRUCT|HEADER|FULL|OFF`, `/CP:<page>` (65001 requis pour le VBS), `/SIMULATION`, `/AUDIT`, `/REAL`, `/QUIET`. Variables : voir 2.3. Programme associé : `Check_File_Integrity_eBibliotheque.vbs /List /Out /Level /MaxPathLen /MaxLoadMb /Charset`.

---

## 3. Algorithme implémenté

```text
Phase N1 (VBS) pour chaque chemin de Files.lst :
  extension non reconnue ................................. ignoré
  chemin ≥ 260 caractères ................................ UNVERIFIABLE
  ouverture impossible (verrou, droits) .................. UNREADABLE
  taille 0 ............................................... EMPTY
  contrôle de structure selon le type (voir 6.3) ......... TRUNCATED ou autre statut = corrompu
  sortie : STATUT|TYPE|TAILLE|CHEMIN ; console : SUMMARY|level=..|checked=..|skipped=..|head_only=..|bad=..|not_verified=..

Handle_N1_Anomaly :
  UNREADABLE, UNVERIFIABLE → Report_Unverified (fichier conservé, WARN, ligne CSV UNVERIFIED)
  TRUNCATED  → motif « TRUNCATED OR INCOMPLETE FILE » ; EMPTY → « EMPTY FILE » ;
  autre      → motif « CORRUPT OR UNREADABLE FILE » ;
  puis Bad_<type>++ et Dispatch_Quarantine

Repli natif (VBS absent, en échec ou page de codes ≠ 65001) :
  chemin ≥ 260 → non vérifié ; ouverture « < fichier » ; Read_Header (8 octets via FC /B contre Probe.bin) ;
  PDF %PDF- et taille ≥ 8 ; MP4 ftyp (octets 4 à 7) et taille ≥ 24 ; ZIP PK\3\4 et taille ≥ 22 ; TXT : Check_Txt_File

Phase N2 (FULL) :
  Check_Full_Binary_Read : COPY /B → NUL (pas d'arrêt sur Ctrl-Z) ; taille > limite → SKIPPED_SIZE ; échec → quarantaine
  Run_External_Tools_Parallel : fichiers admissibles répartis en tranches, un worker CMD par tranche,
  fichiers témoins Done_k.flag, fusion des anomalies ; timeout Integrity_Max_Wait_Ticks
```

Points de conception : un fichier non vérifiable **reste en place** (WARN) ; un outil absent ne bloque jamais le pipeline ; les compteurs `[PERF]` sont journalisés en fin d'étape.

Correction du 2026-12-19 : un `EXIT /B` isolé placé avant `:Wait_Loop` dans `:Wait_For_Tool_Workers` empêchait l'attente des workers (phase N2). Il a été supprimé.

---

## 4. Mesures réelles (journal du 2026-12-17_20-50-18)

Sources : `eBibliotheque_Log_…log` (horodatages), `Sizes.lst` (tailles) et `Files.lst` (190 fichiers), rapprochés par nom de fichier.

### 4.1 Durée par étape

| Étape | Durée | | Étape | Durée |
|-------|-------|-|-------|-------|
| 02 Fichiers/dossiers vides | 25 s | | 12 Chemins longs (fichiers) | 6 s |
| 03 Extensions interdites | 53 s | | 14 Fichiers avec « _ » | 15 s |
| 05 Fichiers indésirables | 51 s | | 16 Tests externes | 39 s |
| 06 Renommage fichiers | 115 s | | 17 Documentation EA | 44 s |
| 07 Renommage dossiers | 55 s | | 18 Copie vers la bibliothèque | 38 s |
| 09 Dossiers en doublon | 123 s | | 19 Tableaux de bord | 20 s |
| 10 Fichiers en doublon | 25 s | | 20 Dossiers vides restants | 12 s |
| **11 Intégrité** | **167 s** | | **Total (1ʳᵉ à dernière étape)** | **863 s** |

### 4.2 Volume et débit

| Type | Fichiers | Volume | Taille moyenne |
|------|----------|--------|----------------|
| MP4 | 167 | 7,88 Go | 48,3 Mo |
| PDF | 13 | 0,07 Go | 5,4 Mo |
| TXT | 9 | ≈ 0 | ≈ 0 |
| ZIP | 1 | ≈ 0 | 4,0 Mo |

- Lus en entier (≤ 50 Mo) : 145 fichiers, 2,66 Go.
- Non lus en entier (> 50 Mo) : 45 fichiers, 5,29 Go, maximum 553 Mo.
- Modèle : `T ≈ 190 × c + 2,66 Go / v`, avec `c` = coût fixe par fichier et `v` = débit de `TYPE`. Pour `c` entre 0,1 s et 0,3 s, on obtient `v` entre 18 et 25 Mo/s. Dans tous les cas, **plus de 60 % du temps (probablement plus de 85 %) est de la lecture par `TYPE`**.
- Limite de la mesure : le débit d'un disque externe ou réseau peut lui-même être bas. Le benchmark de la section 9 sépare « `TYPE` lent » de « disque lent ».

---

## 4bis. Mesures après mise en œuvre (journal 2026-12-19_14-12-02)

| Constat | Valeur |
|---------|--------|
| Mode, outils, workers | `STRUCT`, aucun outil externe trouvé, 4 workers (inutilisés hors FULL) |
| Début / fin de l'étape 11 | 14:22:46 / 14:23:58 |
| Durée de l'étape 11 | **72 s** (contre 167 s le 2026-12-17), soit 7,5 % des 962 s du pipeline (14:12:02 à 14:28:04) |
| Fichiers contrôlés par le VBS | 190 (`checked=190`, `head_only_above_load_limit=0`) |
| Fichiers non vérifiés conservés | 0 |
| Fichiers mis en quarantaine | **58, tous des MP4**, motif `TRUNCATED OR INCOMPLETE FILE` |
| Première quarantaine | 14:23:25 : environ 39 s de contrôle VBS, puis environ 32 s pour déplacer les 58 fichiers (environ 0,5 s par fichier) |

**Points d'attention**

1. 58 MP4 sur 167 déclarés tronqués : c'est une proportion élevée. La règle N1 (`moov` présent et somme des atomes égale à la taille du fichier) peut produire des faux positifs sur des MP4 valides (atomes `free` ou `wide` finaux, `mdat` suivi de `moov`, padding). Avant de se fier à ce résultat, contrôler un échantillon avec FFPROBE (`/INTEGRITY:FULL` après installation de FFPROBE) ou en lisant les fichiers dans un lecteur vidéo ; si des fichiers sains sont signalés, ajuster la règle dans `Check_File_Integrity_eBibliotheque.vbs`.
2. La quarantaine déplace des fichiers volumineux : la lancer d'abord avec `/SIMULATION` ou `Integrity_Dry_Run=1` (lignes `WOULD_QUARANTINE` dans `Integrity_Report.csv`) permet de vérifier la liste sans rien déplacer.
3. Le temps restant est dominé par le VBS (39 s pour 190 fichiers) et par les déplacements, plus par la lecture : la cause principale identifiée en section 1 (`TYPE` complet) a disparu.

---

## 5. Goulots d'étranglement

| # | Goulot | Nature | Impact estimé |
|---|--------|--------|---------------|
| G1 | **Lecture complète par `TYPE >NUL`** : traitement en mode texte, débit apparent 16 à 25 Mo/s | I/O + CPU | **dominant** |
| G2 | **Politique inversée** : les fichiers > 50 Mo (5,29 Go, 67 % du volume) ne sont pas lus, les petits le sont | couverture | risque : troncatures non vues |
| G3 | **`TYPE` peut s'arrêter au premier octet 0x1A (Ctrl-Z)** sur un fichier binaire (hypothèse H2) : la « lecture complète » d'un PDF, MP4 ou ZIP serait alors partielle sans le dire | exactitude | faux sentiment de sécurité |
| G4 | **Un processus `cmd.exe` + un `FC.exe` par fichier** (`FOR /F … FC /B`) pour lire 8 octets | processus | 190 × (30 à 100 ms) |
| G5 | **`CMD /D /C EXIT %Tool_Code%`** après chaque outil, uniquement pour rétablir `ERRORLEVEL` | processus | 1 `cmd.exe` de trop par appel d'outil |
| G6 | **Outils lancés séquentiellement**, un fichier à la fois (QPDF, FFPROBE, 7z sont CPU/I/O et supportent le parallélisme) | séquentiel | linéaire en nombre de fichiers |
| G7 | **7-Zip lancé deux fois** par ZIP (`l -slt`, puis `t`) plus un `FINDSTR /R` sur la sortie de liste | processus | 3 lancements par ZIP |
| G8 | `CALL :label` sur des routines situées vers la ligne 4900 d'un fichier de 5750 lignes : la recherche de label est linéaire dans un fichier batch (hypothèse H3) | analyse | faible à moyen, à mesurer |
| G9 | `For_Each_File` reconstruit `Files.lst` (DIR /S + filtre d'exclusion) à chaque étape, alors que l'étape 11 ne modifie presque rien | redondance | quelques secondes sur de gros arbres |
| G10 | `SETLOCAL ENABLEDELAYEDEXPANSION` par fichier TXT (copie de l'environnement) | mineur | négligeable ici (9 TXT) |

Hypothèses à valider : **H1** `TYPE` est le goulot (très probable d'après la section 4) ; **H2** arrêt de `TYPE` à Ctrl-Z ; **H3** coût de la recherche de label. Le protocole de la section 9 les confirme ou les infirme en quelques minutes.

---

## 6. Solution proposée (implémentée, voir section 0)

### 6.1 Principe : trois niveaux, du moins coûteux au plus coûteux

| Niveau | Contenu | Coût par fichier | Quand |
|--------|---------|------------------|-------|
| **N0 — Pré-filtre** | taille ≠ 0, extension reconnue, taille déjà connue de `Sizes.lst` | négligeable | toujours |
| **N1 — Structurel** | lecture de l'**en-tête et de la fin** du fichier (≤ 70 Ko) : cohérence de structure | quelques ms | nouveau défaut en Real |
| **N2 — Profond** | lecture complète en binaire et/ou outils QPDF, FFPROBE, 7z, **en parallèle** | proportionnel à la taille | `/INTEGRITY:FULL` |

Les valeurs existantes sont conservées : `OFF`, `HEADER` (≈ N0 + 8 octets), `FULL` (N1 + N2). Un seul nouveau mot est ajouté : `/INTEGRITY:STRUCT` (N0 + N1), proposé comme défaut hors Simulation une fois validé.

### 6.2 Un seul processus pour toute la liste (CSCRIPT)

Aujourd'hui, chaque fichier coûte au minimum un `cmd.exe` et un `FC.exe`. La proposition est un script VBScript unique, `Check_File_Integrity_eBibliotheque.vbs` (le projet utilise déjà CSCRIPT pour l'étape 17 ; la convention « aucun PowerShell » est respectée), qui lit `Files.lst` et écrit un fichier de résultats. Le batch ne relit ensuite que les **anomalies**.

Contrat d'interface proposé :

```text
CSCRIPT //NoLogo Check_File_Integrity_eBibliotheque.vbs
        /List:"%File_System_Run_Dir%\Files.lst"
        /Out:"%File_System_Run_Dir%\Integrity.out"
        /Level:STRUCT|HEADER            /MaxPathLen:259
Sortie  : une ligne par fichier NON sain : STATUT|TYPE|TAILLE|CHEMIN
STATUT  : BAD_HEADER | TRUNCATED | EMPTY | UNREADABLE | UNVERIFIABLE
Retour  : 0 terminé, 1 paramètre invalide, 2 liste ou sortie inaccessible
```

Le batch garde sa logique actuelle de décision : `UNREADABLE` et `UNVERIFIABLE` → `Report_Unverified` (fichier conservé, WARN) ; `BAD_HEADER`, `TRUNCATED`, `EMPTY` → `Bad_<type>++` puis `Op_Quarantine`. Les journaux `[INFO]`, `[WARN]`, `[ERROR]`, `[PERF]` et les compteurs restent identiques.

### 6.3 Contrôles structurels (N1) — algorithme

Lecture par `ADODB.Stream` (type binaire, positionnement `Position`) : aucune lecture complète.

```text
TXT : taille = 0 → EMPTY ; 8 premiers octets : BOM FFFE/FEFF accepté,
      sinon octet de contrôle interdit → BAD_HEADER.
PDF : début = "%PDF-"  sinon BAD_HEADER
      1 024 derniers octets contiennent "%%EOF" ET "startxref"  sinon TRUNCATED.
MP4 : parcourir les atomes de premier niveau par sauts :
        lire taille (4 octets) + type (4 octets) à la position courante
        taille = 1 → taille étendue sur 8 octets ; taille = 0 → jusqu'à la fin
        position += taille
      premier atome = "ftyp"  sinon BAD_HEADER
      "moov" présent ET la somme des atomes = taille du fichier  sinon TRUNCATED
      (un MP4 coupé pendant le téléchargement échoue sur l'une des deux conditions ;
       le parcours coûte quelques lectures de 8 octets, même pour 553 Mo)
ZIP : début = PK\3\4  sinon BAD_HEADER
      chercher PK\5\6 (fin de répertoire central) dans les 65 557 derniers octets
      décalage du répertoire central + sa taille ≤ taille du fichier  sinon TRUNCATED.
      (détection des chemins dangereux « Zip Slip » possible ici sans 7-Zip)
Toute erreur d'ouverture (verrou, droits)        → UNREADABLE
Chemin ≥ 260 caractères (limite de FSO/ADODB)    → UNVERIFIABLE  (même sémantique qu'aujourd'hui)
```

Pourquoi c'est meilleur qu'un `TYPE` complet pour le cas le plus fréquent : une **troncature** se voit à la fin du fichier, pas dans son contenu lisible. `TYPE` ne la détecte pas (le fichier se lit sans erreur jusqu'à sa fin tronquée) ; le test de structure la détecte pour tous les fichiers, y compris ceux de plus de 50 Mo.

Ce que N1 ne détecte pas : une altération d'octets **au milieu** du fichier (bit-rot). C'est le rôle du niveau N2.

### 6.4 Niveau profond (N2) — outils et lecture complète

- **Lecture complète** : remplacer `TYPE` par `COPY /B "%Item_Path%" NUL` (binaire, sans traitement de texte, donc sans arrêt sur Ctrl-Z) ou par une lecture par blocs dans le VBS. À confirmer par benchmark (section 9).
- **Outils en parallèle** : répartir la liste en `N` tranches (`N = min(NUMBER_OF_PROCESSORS, 4)`), lancer `N` travailleurs `START "" /B CMD /D /C worker.bat tranche_k`, attendre leurs fichiers témoins `Done_k.flag` (boucle `PING -n 2 127.0.0.1 >NUL` ou `TIMEOUT`), puis fusionner les résultats. Tout reste en CMD pur.
- **Un seul appel 7-Zip** par ZIP : `7z t -slt` fournit déjà les chemins et l'état ; supprime le second lancement et le `FINDSTR /R`.
- **Supprimer `CMD /D /C EXIT %Tool_Code%`** : remplacer `IF ERRORLEVEL n` par `IF %Tool_Code% GEQ n` (pas de processus supplémentaire, sémantique identique).
- **Ordre de priorité** : traiter d'abord les fichiers les plus gros et les plus récents (les plus exposés à la troncature).

### 6.5 Améliorations annexes

| Idée | Gain | Risque |
|------|------|--------|
| Cache `Log\Integrity_Cache.lst` (clé : chemin, taille, date) pour ne pas recontrôler un fichier inchangé déjà validé | fort sur exécutions répétées | faible |
| Réutiliser `Sizes.lst` de l'étape 10 au lieu de `FOR %%G` | mineur | faible |
| Déplacer les routines chaudes (`Check_One_File`, `Check_Integrity`) vers le haut du fichier si H3 est confirmée | à mesurer | faible |
| Réutiliser `Files.lst` quand aucune étape mutante n'a tourné depuis sa construction | quelques secondes | moyen (liste périmée) |

---

## 7. Gains estimés

Hypothèses : coût fixe par fichier `c` actuel entre 0,1 et 0,3 s ; processus CSCRIPT unique de 0,1 à 0,3 s ; I/O N1 inférieur à 15 Mo au total pour les 190 fichiers.

| Scénario | Lecture complète | Processus par fichier | Durée estimée (190 fichiers, 7,95 Go) |
|----------|------------------|-----------------------|----------------------------------------|
| **Actuel** (mesuré) | 2,66 Go par `TYPE` | 2 (cmd + FC) | **167 s** |
| **A. Correctifs CMD seuls** : `COPY /B` ou pas de lecture complète des MP4, suppression de `CMD /D /C EXIT` | 0,07 Go (hors MP4) | 2 | **25 à 65 s** |
| **B. N1 par CSCRIPT unique** (`/INTEGRITY:STRUCT`) | aucune | 0 | **2 à 10 s** |
| **C. N1 + N2 parallèle avec FFPROBE/QPDF/7z** | selon outils | travailleurs ÷ N | de l'ordre de `T_outils / N` + N1 |

Le scénario B économise environ **1,5 à 2,7 minutes** sur 14 min 23 s, soit jusqu'à 19 % du pipeline, et couvre mieux la troncature. Ces chiffres sont à remplacer par vos mesures.

---

## 8. Plan de mise en œuvre et zéro régression

> Phases 1 à 3 réalisées (défaut STRUCT en Real). Phase 4 : parallélisation N2 réalisée, cache non réalisé.

| Phase | Contenu | Validation |
|-------|---------|------------|
| 0 | Mesures (section 9) : confirmer H1, H2, H3 et le débit du disque | résultats consignés |
| 1 | Correctifs CMD à faible risque (A) | corpus de référence : mêmes fichiers en quarantaine avant et après |
| 2 | Ajout de `Check_File_Integrity_eBibliotheque.vbs` et de `/INTEGRITY:STRUCT`, **sans changer le défaut** | comparaison des anomalies HEADER/FULL actuels contre STRUCT sur le corpus |
| 3 | Défaut STRUCT en Real, FULL = N1 + N2 | tests Unit, Integration, Regression, Usability + nouveaux tests ci-dessous |
| 4 | Parallélisation N2, cache | tests de charge, journaux `[PERF]` comparés |

Garde-fous : statuts et codes de sortie inchangés (0, 1, 2, 3, 4) ; format de journal inchangé (`[INFO]`, `[WARN]`, `[ERROR]`, `CAT`, `GRAVITY`, `ROOT_CAUSE`, `IMPACT`) ; profils Simulation et Audit sans déplacement ; fichier non vérifiable toujours conservé.

---

## 9. Protocole de mesure (à exécuter sous Windows)

Remplacer `FICHIER` par un MP4 de taille moyenne (30 à 50 Mo) du dossier de test.

```bat
@ECHO OFF
SET "F=FICHIER"
ECHO --- TYPE (lecture actuelle) ---
ECHO %TIME% & TYPE "%F%" >NUL & ECHO %TIME%
ECHO --- COPY /B vers NUL (binaire) ---
ECHO %TIME% & COPY /B "%F%" NUL >NUL & ECHO %TIME%
ECHO --- lecture de 8 octets par FC /B (coût fixe par fichier) ---
ECHO %TIME% & FOR /L %%I IN (1,1,50) DO @FC /B "%F%" Probe.bin >NUL 2>&1 & ECHO %TIME%
```

Test H2 (arrêt de `TYPE` à Ctrl-Z) :

```bat
>t.hex ECHO 41 42 43 1a 44 45 46
CERTUTIL -f -decodehex t.hex t.bin >NUL
TYPE t.bin | FIND /C "D"
```

Résultat **0** : `TYPE` s'est arrêté au Ctrl-Z (H2 confirmée) ; résultat **1** : H2 infirmée.

Test H3 (coût de la recherche de label) : appeler 1 000 fois `CALL :Read_Centiseconds X` depuis le haut du fichier et 1 000 fois depuis une copie où la routine est en fin de fichier ; comparer les durées.

---

## 10. Suggestions de tests (couverture : `IntegrityTestingeBibliotheque.bat`)

Les suites Unit, Integration, Regression et Usability ne couvrent pas `/INTEGRITY`. La suite `IntegrityTestingeBibliotheque.bat` (fixtures binaires `ok.mp4`, `no_moov.mp4`, `no_eocd.zip` créées par `CERTUTIL -decodehex`) l'exerce ; le tableau ci-dessous liste les cas à y vérifier ou à y ajouter.

| Cas | Fichier fabriqué | Résultat attendu |
|-----|------------------|------------------|
| TXT sain / vide / octet 0x00 en tête | 3 fichiers | sain / quarantaine / quarantaine |
| PDF sain (`%PDF-` … `%%EOF`) / sans signature / sans `%%EOF` | 3 fichiers | sain / quarantaine / quarantaine (STRUCT) |
| MP4 sain (ftyp + moov) / sans ftyp / moov absent ou coupé | 3 fichiers | sain / quarantaine / quarantaine (STRUCT) |
| ZIP sain / sans PK / sans fin de répertoire central | 3 fichiers | sain / quarantaine / quarantaine (STRUCT) |
| Fichier verrouillé (ouvert par un autre processus) | 1 fichier | conservé + `[WARN] Not verified` |
| Chemin de 260 caractères ou plus | 1 fichier | conservé + `[WARN] Not verified` |
| Fichier > `Integrity_Max_Read_Mb` en FULL | 1 fichier | `Integrity_Open_Only` incrémenté |
| `/INTEGRITY:OFF` | 1 fichier corrompu | non contrôlé + `[WARN]` |
| Profil Simulation | 1 fichier corrompu | `[NOT APPLIED QUARANTINE]`, rien déplacé |
| Outil absent (QPDF, FFPROBE, 7z) | 1 PDF | un seul `[WARN]` par outil, contrôle natif poursuivi |
| Régression de performance | 200 petits fichiers | durée de l'étape 11 sous un seuil fixé |
| Test de la version du gate (`CheckVersionChangeeBibliotheque.bat`) | — | appeler la vraie routine `Check_Version_Change` de `eBibliotheque.bat` (le test actuel vérifie une **copie** locale) |

---

*Fin de Analyse_Etape_11.md*

---

## 11. Annexe — architecture avant mise en œuvre (2026-12-17)

> Historique : décrit l'étape 11 avant l'ajout du VBS N1 et de la phase N2.

### 11.2 Position dans le pipeline

`Run_All_Steps` appelle `:Step_11_Check_File_Integrity` entre l'étape 10 (doublons) et l'étape 12 (chemins longs). À ce stade les étapes 1 à 10 ont déjà retiré les fichiers vides, d'extension interdite, indésirables et en doublon. L'étape 11 ne déplace rien d'autre que les fichiers corrompus (quarantaine).

### 11.3 Graphe d'appels

```text
Step_11_Check_File_Integrity
├─ Start_Step                       (en-tête de journal)
├─ Set_Integrity_Defaults           (mode, limites, outils activés)
├─ Find_Integrity_Tools             (WHERE QPDF / FFPROBE / 7z — FULL seulement)
├─ Warn_Missing_Tools → Warn_Tool_Missing   (un WARN par outil absent)
└─ For_Each_File Check_One_File     (DIR /A-D /B /S + filtre d'exclusion, puis FOR /F)
   └─ Check_One_File                (une fois par fichier)
      ├─ Check_Integrity            (extension, taille, ouverture, TYPE, branchement par type)
      │  ├─ Read_Header             (FOR /F + FC /B contre Probe.bin : 8 premiers octets)
      │  ├─ Check_Txt_File          (taille ≠ 0, BOM UTF-16, octets de contrôle)
      │  ├─ Check_Pdf_File          (%PDF- puis QPDF --check)  ── Check_Pdf_Warnings
      │  ├─ Check_Mp4_File          (ftyp puis FFPROBE)        ── Check_Mp4_Failure
      │  └─ Check_Zip_File          (PK\3\4 puis 7z l -slt, 7z t)
      │     Outils : Allow_Tool, Start_Tool_Timer / Stop_Tool_Timer / Read_Centiseconds
      ├─ Report_Unverified          (WARN : fichier conservé, non vérifiable)
      └─ Op_Quarantine → Op_Failed  (déplacement, ou [NOT APPLIED] hors profil Real)
```

Le branchement par type est **dynamique** : `GOTO :Check_%Item_Type%_File` avec `Item_Type` ∈ {txt, mp4, pdf, zip}. Les quatre routines `Check_*_File` n'ont donc aucun appel statique (c'est pourquoi les en-têtes indiquaient « aucun appel direct » avant cette mise à jour).

### 11.4 Modes et variables

| Mode (`/INTEGRITY:`) | Défaut | Contrôles |
|----------------------|--------|-----------|
| `OFF` | — | aucun (WARN) |
| `HEADER` | profil Simulation | ouverture + 8 premiers octets |
| `FULL` | autres profils | HEADER + lecture complète ≤ `Integrity_Max_Read_Mb` + outils externes ≤ `Integrity_Max_Tool_Mb` |

| Variable | Défaut | Rôle |
|----------|--------|------|
| `Integrity_Use_Qpdf`, `Integrity_Use_Ffprobe`, `Integrity_Use_7z` | 1 | 0 désactive l'outil |
| `Integrity_Max_Tool_Mb` | 500 (max 2047) | au-delà : outil ignoré, `[WARN] [PERF]` |
| `Integrity_Max_Read_Mb` | 50 (max 2047) | au-delà : ouverture seulement |
| `Integrity_Slow_Seconds` | 60 | seuil du WARN de lenteur par outil |
| `Has_Qpdf`, `Has_Ffprobe`, `Seven_Zip` | détectés | présence des outils |

Le plafond de 2047 Mo vient de l'arithmétique 32 bits de `SET /A`.

---

### 11.1 Algorithme avant mise en œuvre, fichier par fichier

```text
POUR CHAQUE chemin de Files.lst :
  Item_Index++                                     (TITLE de la console)
  Check_Integrity :
    Item_Ext, Item_Size ← FOR %%G                  (aucun processus)
    Item_Type ← txt | mp4 | pdf | zip, sinon FIN   (autres types : non contrôlés)
    SI ouverture « < fichier » échoue → Open_Failed, FIN
    SI mode FULL ET taille ≤ Max_Read_Bytes → lecture complète : TYPE fichier >NUL
       SINON, en FULL → Integrity_Open_Only++
    SI TYPE échoue → Header_Bad
    Integrity_<type>_Checked++
    SI txt → Check_Txt_File    SINON Read_Header puis Check_<type>_File
  Check_One_File :
    SI Open_Failed                       → Report_Unverified
    SI ni Header_Bad ni Tool_Bad         → fin (fichier sain)
    SI chemin ≥ 260 caractères           → Report_Unverified (un échec ne prouve rien)
    SINON Bad_<type>++, Op_Quarantine (motif CORRUPT OR UNREADABLE FILE,
                                       ou CORRUPT FILE CONFIRMED BY TOOL)
```

Contrôles propres à chaque type :

| Type | Natif (toujours) | Outil externe (FULL, si présent, taille ≤ limite) |
|------|------------------|---------------------------------------------------|
| TXT | taille ≠ 0 ; BOM FFFE/FEFF accepté ; sinon aucun octet de contrôle parmi les 8 premiers | — |
| PDF | octets 25 50 44 46 2D (`%PDF-`), taille ≥ 8 | `QPDF --check` : code 2 = corrompu (sauf mot de passe / accès refusé), code 3 = avertissements (`file is damaged`, `reconstruct`) |
| MP4 | octets 4 à 7 = `ftyp`, taille ≥ 24 | `FFPROBE -show_entries stream=codec_type` : échec, absence de flux, `partial file`, `truncated` |
| ZIP | `PK\3\4`, taille ≥ 22 | `7z l -slt` (chemins absolus ou `..`), puis `7z t` ; codes 1 à 6 = corrompu sauf mot de passe / accès refusé / fichier utilisé ; codes ≥ 7 ignorés |

Points de conception à retenir : un fichier non vérifiable **reste en place** (WARN) au lieu d'être mis en quarantaine ; un outil absent ne bloque jamais le pipeline ; les compteurs `[PERF]` sont journalisés en fin d'étape.

---
