' eBibliotheque 1.0 - Modeles PowerDesigner 16

' Executer dans Tools / Execute Commands / Edit/Run Script.

' Modeles conceptuels des composants Batch et des etapes du traitement.

InteractiveMode = im_Batch

ValidationMode = False

Dim fso, outDir, mdl, diag, obj, link, syms, objs, i

Set fso = CreateObject("Scripting.FileSystemObject")

outDir = "D:\Data\workspace\RenameBooks\docs\09_Modeles"

If Not fso.FolderExists(outDir) Then Err.Raise 5, , "Dossier de sortie absent"

If fso.FileExists(outDir & "\eBibliotheque_Architecture.oom") Or fso.FileExists(outDir & "\eBibliotheque_Pipeline.oom") Then Err.Raise 5, , "Un modele existe deja. Choisir un dossier vide."

Set mdl = CreateModel(PdOOM.cls_Model, "|Language=Analysis|Diagram=ClassDiagram")

mdl.Name = "eBibliotheque Architecture"

mdl.Code = "eBibliothequeArchitecture"

mdl.Comment = "DOC-ARCH-001 | Version 1.0 | Representation logique des composants Batch et des artefacts."

Set diag = mdl.ClassDiagrams.Item(0)

Set objs = CreateObject("Scripting.Dictionary")

Set syms = CreateObject("Scripting.Dictionary")

Sub AddNode(code, titre, description)

  Dim c, s

  Set c = mdl.Classes.CreateNew()

  c.SetNameAndCode titre, code

  c.Stereotype = "Composant logique"

  c.Comment = description

  Set s = diag.AttachObject(c)

  objs.Add code, c

  syms.Add code, s

End Sub

Sub AddLink(a, b, titre)

  Dim l, sym

  Set l = mdl.Dependencies.CreateNew()

  Set l.Object1 = objs.Item(a)

  Set l.Object2 = objs.Item(b)

  l.Name = titre

  Set sym = diag.AttachLinkObject(l, syms.Item(a), syms.Item(b))

End Sub

Call AddNode("Orchestrateur", "eBibliotheque.bat", "Point d entree et orchestration des 20 etapes.")

Call AddNode("Regles", "Listes de regles", "Util/FoldersUnWanted.txt, FilesUnWanted.txt, BannedDocuments.txt, SpecialCharacters.txt et ExcludedFolders.txt.")

Call AddNode("Metadata", "Metadonnees", "EA/eBibliotheque/eBibliothequeMetadata.ini : identite et parametres partages.")

Call AddNode("Integrite", "Controle de fichiers", "Etape 11 : script Check_File_Integrity_eBibliotheque.vbs et traitements Batch.")

Call AddNode("Tests", "Suites de tests", "Etape 16 : generation et execution des suites sous Test/eBibliotheque.")

Call AddNode("ModeleEA", "Modele Enterprise Architect", "Etape 17 : Create_Repo_eBibliotheque.vbs produit le depot EA existant.")

Call AddNode("Documentation", "Documentation", "Etape 17 : Create_Doc_eBibliotheque.vbs et Generate_Catalog_eBibliotheque.bat.")

Call AddNode("Publication", "Publication", "Etape 18 : classement des fichiers retenus et copie des artefacts.")

Call AddNode("Tableaux", "Tableaux de bord", "Etape 19 : pages HTML et indicateurs.")

Call AddNode("Journaux", "Journaux", "Traces des etapes et compteurs de traitement.")

Call AddLink("Orchestrateur", "Regles", "lit")

Call AddLink("Orchestrateur", "Metadata", "lit")

Call AddLink("Orchestrateur", "Integrite", "appelle")

Call AddLink("Orchestrateur", "Tests", "coordonne")

Call AddLink("Orchestrateur", "ModeleEA", "appelle")

Call AddLink("Orchestrateur", "Documentation", "appelle")

Call AddLink("Orchestrateur", "Publication", "coordonne")

Call AddLink("Orchestrateur", "Tableaux", "coordonne")

Call AddLink("Orchestrateur", "Journaux", "alimente")

mdl.Save outDir & "\eBibliotheque_Architecture.oom"

Output "Architecture enregistree"

Set mdl = CreateModel(PdOOM.cls_Model, "|Language=Analysis|Diagram=ClassDiagram")

mdl.Name = "eBibliotheque Pipeline"

mdl.Code = "eBibliothequePipeline"

mdl.Comment = "DOC-PROC-001 | Version 1.0 | Etapes ordonnees du pipeline Batch. Les liens indiquent la succession logique."

Set diag = mdl.ClassDiagrams.Item(0)

Set objs = CreateObject("Scripting.Dictionary")

Set syms = CreateObject("Scripting.Dictionary")

Call AddNode("Etape01", "Step_01_Discard_Inaccessible_Folders", "Parcourt recursivement tous les dossiers sous Source_Dir et met en quarantaine (Op_Quarantine) ceux qui sont inaccessibles, verrouilles ou dont l'acces est refuse (PUSHD echoue).")

Call AddNode("Etape02", "Step_02_Clean_Empty_Items", "Supprime d'abord tous les fichiers de taille nulle (0 octet), puis tous les dossiers vides (y compris ceux devenus vides apres la suppression des fichiers).")

Call AddNode("Etape03", "Step_03_Discard_Banned_Extensions", "Identifie et met en quarantaine tous les fichiers dont l'extension figure dans Ext_Banned_To_Delete (.vtt .srt .rst .lnk .azw3 .url .epub .mobi .lst .num .pat .tmp).")

Call AddNode("Etape04", "Step_04_Discard_Unwanted_Folders", "Lit Util\FoldersUnWanted.txt et met en quarantaine tout dossier dont le nom correspond a une entree (exacte ou avec jokers * ?).")

Call AddNode("Etape05", "Step_05_Discard_Unwanted_Files", "Combine FilesUnWanted.txt et BannedDocuments.txt et met en quarantaine les fichiers correspondants (ou les journalise en audit selon les regles LOG:).")

Call AddNode("Etape06", "Step_06_Rename_Files", "Normalise les noms de fichiers : suppression des caracteres de SpecialCharacters.txt, collapse des espaces, suppression du prefixe ~ (verrou Office), resolution des collisions (meme contenu = quarantaine, nom libre = renommage).")

Call AddNode("Etape07", "Step_07_Rename_Folders", "Applique les memes regles de nettoyage de noms que Step_06 aux dossiers (SpecialCharacters, espaces, collisions).")

Call AddNode("Etape08", "Step_08_Clean_Empty_Folders", "Second passage de suppression des dossiers vides apres les renommages et quarantaines des etapes 06-07.")

Call AddNode("Etape09", "Step_09_Discard_Duplicate_Folders", "Detecte les dossiers dont la signature (structure + noms + tailles des fichiers enfants) est identique et met les doublons en quarantaine.")

Call AddNode("Etape10", "Step_10_Discard_Duplicate_Files", "Detecte les fichiers de meme taille puis compare leur contenu (lecture binaire).")

Call AddNode("Etape11", "Step_11_Check_File_Integrity", "Orchestre le controle d'integrite en 3 phases : N1 (CSCRIPT unique HEADER/STRUCT), repli natif CMD si absent ou en echec, puis N2 (lecture binaire COPY /B + outils externes en parallele en mode FULL).")

Call AddNode("Etape12", "Step_12_List_Long_File_Paths", "Identifie et journalise tous les fichiers dont le chemin complet depasse Max_Cmd_Path_Len (255 caracteres par defaut).")

Call AddNode("Etape13", "Step_13_List_Long_Folder_Paths", "Identifie et journalise tous les dossiers dont le chemin complet depasse Max_Cmd_Path_Len (255 par defaut) et les met en quarantaine selon Long_Path_Action.")

Call AddNode("Etape14", "Step_14_List_Files_With_Underscore", "Liste tous les fichiers dont le nom contient au moins un caractere underscore (_).")

Call AddNode("Etape15", "Step_15_List_Folders_With_Underscore", "Liste tous les dossiers dont le nom contient au moins un caractere underscore (_).")

Call AddNode("Etape16", "Step_16_Generation_And_Updating_External_Test_Files", "Gate de version : si Script_Version a change (ou fichier version absent), regenere les 4 suites de tests externes (Unit, Integration, Regression, Usability) a partir des modeles et de eBibliothequeMetadata.ini, puis les execute et produit un rapport consolide.")

Call AddNode("Etape17", "Step_17_Generate_Documentation_With_Enterprise_Architect", "Gate de version (mode Real uniquement) : invoque via CSCRIPT les scripts Create_Repo_eBibliotheque.vbs (modele .eap UML/ArchiMate) et Create_Doc_eBibliotheque.vbs (documentation Word fonctionnelle et technique).")

Call AddNode("Etape18", "Step_18_Copy_Retained_Items", "Gate de version (mode Real) : deplace les fichiers retenus vers Library_Run_Dir en reproduisant l'arborescence, puis publie depot EA, documentation, tests generes et resultats dans leurs dossiers de sortie.")

Call AddNode("Etape19", "Step_19_Generate_And_Update_All_Dashboards", "Gate de version (mode Real) : genere les pages HTML de tableau de bord (index, KPI, timestamp, une page par etape) a partir des compteurs et du journal, puis les publie dans Dashboard_Run_Dir et Dashboard_Project_Dir.")

Call AddNode("Etape20", "Step_20_Clean_Remaining_Empty_Folders", "Dernier nettoyage : supprime tous les dossiers devenus vides apres les deplacements de l'etape 18.")

Call AddLink("Etape01", "Etape02", "precede")

Call AddLink("Etape02", "Etape03", "precede")

Call AddLink("Etape03", "Etape04", "precede")

Call AddLink("Etape04", "Etape05", "precede")

Call AddLink("Etape05", "Etape06", "precede")

Call AddLink("Etape06", "Etape07", "precede")

Call AddLink("Etape07", "Etape08", "precede")

Call AddLink("Etape08", "Etape09", "precede")

Call AddLink("Etape09", "Etape10", "precede")

Call AddLink("Etape10", "Etape11", "precede")

Call AddLink("Etape11", "Etape12", "precede")

Call AddLink("Etape12", "Etape13", "precede")

Call AddLink("Etape13", "Etape14", "precede")

Call AddLink("Etape14", "Etape15", "precede")

Call AddLink("Etape15", "Etape16", "precede")

Call AddLink("Etape16", "Etape17", "precede")

Call AddLink("Etape17", "Etape18", "precede")

Call AddLink("Etape18", "Etape19", "precede")

Call AddLink("Etape19", "Etape20", "precede")

mdl.Save outDir & "\eBibliotheque_Pipeline.oom"

Output "Pipeline enregistre"

