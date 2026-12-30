# Catalogue des étapes eBibliotheque

Version 1.0 · 29 décembre 2026 · DOC-PROC-001

## Étape 01

Règle et routine `Step_01_Discard_Inaccessible_Folders`

Parcourt recursivement tous les dossiers sous Source_Dir et met en quarantaine (Op_Quarantine) ceux qui sont inaccessibles, verrouilles ou dont l'acces est refuse (PUSHD echoue).

Source : Catalog_eBibliotheque.md.

## Étape 02

Règle et routine `Step_02_Clean_Empty_Items`

Supprime d'abord tous les fichiers de taille nulle (0 octet), puis tous les dossiers vides (y compris ceux devenus vides apres la suppression des fichiers).

Source : Catalog_eBibliotheque.md.

## Étape 03

Règle et routine `Step_03_Discard_Banned_Extensions`

Identifie et met en quarantaine tous les fichiers dont l'extension figure dans Ext_Banned_To_Delete (.vtt .srt .rst .lnk .azw3 .url .epub .mobi .lst .num .pat .tmp).

Source : Catalog_eBibliotheque.md.

## Étape 04

Règle et routine `Step_04_Discard_Unwanted_Folders`

Lit Util\FoldersUnWanted.txt et met en quarantaine tout dossier dont le nom correspond a une entree (exacte ou avec jokers * ?).

Source : Catalog_eBibliotheque.md.

## Étape 05

Règle et routine `Step_05_Discard_Unwanted_Files`

Combine FilesUnWanted.txt et BannedDocuments.txt et met en quarantaine les fichiers correspondants (ou les journalise en audit selon les regles LOG:).

Source : Catalog_eBibliotheque.md.

## Étape 06

Règle et routine `Step_06_Rename_Files`

Normalise les noms de fichiers : suppression des caracteres de SpecialCharacters.txt, collapse des espaces, suppression du prefixe ~ (verrou Office), resolution des collisions (meme contenu = quarantaine, nom libre = renommage).

Source : Catalog_eBibliotheque.md.

## Étape 07

Règle et routine `Step_07_Rename_Folders`

Applique les memes regles de nettoyage de noms que Step_06 aux dossiers (SpecialCharacters, espaces, collisions).

Source : Catalog_eBibliotheque.md.

## Étape 08

Règle et routine `Step_08_Clean_Empty_Folders`

Second passage de suppression des dossiers vides apres les renommages et quarantaines des etapes 06-07.

Source : Catalog_eBibliotheque.md.

## Étape 09

Règle et routine `Step_09_Discard_Duplicate_Folders`

Detecte les dossiers dont la signature (structure + noms + tailles des fichiers enfants) est identique et met les doublons en quarantaine.

Source : Catalog_eBibliotheque.md.

## Étape 10

Règle et routine `Step_10_Discard_Duplicate_Files`

Detecte les fichiers de meme taille puis compare leur contenu (lecture binaire).

Source : Catalog_eBibliotheque.md.

## Étape 11

Règle et routine `Step_11_Check_File_Integrity`

Orchestre le controle d'integrite en 3 phases : N1 (CSCRIPT unique HEADER/STRUCT), repli natif CMD si absent ou en echec, puis N2 (lecture binaire COPY /B + outils externes en parallele en mode FULL).

Source : Catalog_eBibliotheque.md.

## Étape 12

Règle et routine `Step_12_List_Long_File_Paths`

Identifie et journalise tous les fichiers dont le chemin complet depasse Max_Cmd_Path_Len (255 caracteres par defaut).

Source : Catalog_eBibliotheque.md.

## Étape 13

Règle et routine `Step_13_List_Long_Folder_Paths`

Identifie et journalise tous les dossiers dont le chemin complet depasse Max_Cmd_Path_Len (255 par defaut) et les met en quarantaine selon Long_Path_Action.

Source : Catalog_eBibliotheque.md.

## Étape 14

Règle et routine `Step_14_List_Files_With_Underscore`

Liste tous les fichiers dont le nom contient au moins un caractere underscore (_).

Source : Catalog_eBibliotheque.md.

## Étape 15

Règle et routine `Step_15_List_Folders_With_Underscore`

Liste tous les dossiers dont le nom contient au moins un caractere underscore (_).

Source : Catalog_eBibliotheque.md.

## Étape 16

Règle et routine `Step_16_Generation_And_Updating_External_Test_Files`

Gate de version : si Script_Version a change (ou fichier version absent), regenere les 4 suites de tests externes (Unit, Integration, Regression, Usability) a partir des modeles et de eBibliothequeMetadata.ini, puis les execute et produit un rapport consolide.

Source : Catalog_eBibliotheque.md.

## Étape 17

Règle et routine `Step_17_Generate_Documentation_With_Enterprise_Architect`

Gate de version (mode Real uniquement) : invoque via CSCRIPT les scripts Create_Repo_eBibliotheque.vbs (modele .eap UML/ArchiMate) et Create_Doc_eBibliotheque.vbs (documentation Word fonctionnelle et technique).

Source : Catalog_eBibliotheque.md.

## Étape 18

Règle et routine `Step_18_Copy_Retained_Items`

Gate de version (mode Real) : deplace les fichiers retenus vers Library_Run_Dir en reproduisant l'arborescence, puis publie depot EA, documentation, tests generes et resultats dans leurs dossiers de sortie.

Source : Catalog_eBibliotheque.md.

## Étape 19

Règle et routine `Step_19_Generate_And_Update_All_Dashboards`

Gate de version (mode Real) : genere les pages HTML de tableau de bord (index, KPI, timestamp, une page par etape) a partir des compteurs et du journal, puis les publie dans Dashboard_Run_Dir et Dashboard_Project_Dir.

Source : Catalog_eBibliotheque.md.

## Étape 20

Règle et routine `Step_20_Clean_Remaining_Empty_Folders`

Dernier nettoyage : supprime tous les dossiers devenus vides apres les deplacements de l'etape 18.

Source : Catalog_eBibliotheque.md.