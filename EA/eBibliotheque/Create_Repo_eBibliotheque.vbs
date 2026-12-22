' ============================================================================
' BANNIERE   : Create_Repo_eBibliotheque.vbs
' PROJET     : eBibliotheque - Servicegiciel Inc
' AUTEUR     : Sylvose Allogo - sylvose.allogo@yahoo.com
' DATE       : 2026-12-19_23-00-00
' VERSION    : 1.0
' ----------------------------------------------------------------------------
' FONCTIONNALITES
'   Creation du depot Enterprise Architect (.EAP) eBibliotheque (Etape 17) :
'     - 2 packages, 11 elements UML et ArchiMate, attributs et operation
'     - 9 connecteurs (dont 8 de tracabilite), exigences couvertes, 3 diagrammes
'     - N'ecrase jamais un fichier modele existant
' ----------------------------------------------------------------------------
' OPTIONS EN LIGNE DE COMMANDE (32 bits : %SystemRoot%\SysWOW64\cscript.exe)
'   /Model:"C:\chemin\Modele.eap"  sinon Repo_Run_Dir\Project_Name.eap
'   /Debug                         messages detailles
' ----------------------------------------------------------------------------
' VARIABLES D'ENVIRONNEMENT
'   Creation_Flag, Repo_Run_Dir, Project_Name, Journal_File, Log_Dir,
'   Run_Timestamp, Log_Prefix, Profile
' ----------------------------------------------------------------------------
' JOURNAUX
'   Format : YYYY-MM-DD_HH-MM-SS [Profile] [Step 17] [SEVERITY] Label : Detail
'   Journal_File, sinon Log_Dir\Journal_Repo_And_Doc_<prefixe><horodatage>.log
' ----------------------------------------------------------------------------
' CODES DE RETOUR
'   0 : Rc_Success  10 : Rc_Partial_Success  20..99 : voir constantes Rc_*
' ----------------------------------------------------------------------------
' CONVENTION
'   IDENTIFIANTS EN Pascal_Snake_Case - OPTION EXPLICIT - FINS DE LIGNE CRLF
' ============================================================================
OPTION EXPLICIT

' ---------- Codes retour (communs aux trois fichiers) ----------
CONST Rc_Success              = 0
CONST Rc_Partial_Success      = 10
CONST Rc_Invalid_Parameter    = 20
CONST Rc_Model_Not_Found      = 21
CONST Rc_Output_Dir           = 22
CONST Rc_Model_Creation       = 23
CONST Rc_Ea_Unavailable       = 30
CONST Rc_Model_Open           = 31
CONST Rc_Extraction           = 40
CONST Rc_Png_Export           = 50
CONST Rc_Matrix               = 60
CONST Rc_Ea_Report            = 70
CONST Rc_Word_Unavailable     = 80
CONST Rc_Word_Assembly        = 81
CONST Rc_Unexpected           = 99

' ---------- Constantes EA ----------
CONST Ea_Create_From_Base     = 0

' ---------- Contexte global ----------
DIM Journal_File, Debug_Mode, Warning_Count
DIM Fso, Shell_Object, Repository, Model_File, Repo_Run_Dir, Project_Name, Creation_Flag
DIM Root_Package, Business_Package, Architecture_Package

SET Fso = CREATEOBJECT("Scripting.FileSystemObject")
SET Shell_Object = CREATEOBJECT("WScript.Shell")
Creation_Flag = Get_Env("Creation_Flag")
Debug_Mode = WSCRIPT.ARGUMENTS.NAMED.EXISTS("Debug")
Warning_Count = 0
Journal_File = Resolve_Journal_File()

CALL Run_Main

' --------------------------------------------------------------------
' Run_Main : Enchaine les etapes et associe a chacune son code retour.
'   Type        : SUB
'   Parametres  : aucun
'   Retour      : aucun
'   Globales    : Model_File, Project_Name, Repository, Repo_Run_Dir
'   Appelle     : Fill_Model, Get_Env, Write_Journal
'   Appele par  : Programme principal
' --------------------------------------------------------------------
SUB Run_Main()
    DIM Error_Number, Error_Text

    IF WSCRIPT.ARGUMENTS.NAMED.EXISTS("Model") THEN
        Model_File = Fso.GetAbsolutePathName(WSCRIPT.ARGUMENTS.NAMED.ITEM("Model"))
    ELSE
        Repo_Run_Dir = Get_Env("Repo_Run_Dir")
        IF Repo_Run_Dir = "" THEN Repo_Run_Dir = Fso.GetParentFolderName(WSCRIPT.SCRIPTFULLNAME)
        Project_Name = Get_Env("Project_Name")
        IF Project_Name = "" THEN Project_Name = "Modele"
        Model_File = Fso.BuildPath(Repo_Run_Dir, Project_Name & ".eap")
    END IF
    IF Fso.FileExists(Model_File) THEN
        Write_Journal "ERROR", "Fichier d&eacute;j&agrave; pr&eacute;sent, rien n'est modifi&eacute;", Model_File
        WSCRIPT.QUIT Rc_Model_Creation
    END IF

    ON ERROR RESUME NEXT
    SET Repository = CREATEOBJECT("EA.Repository")
    Error_Number = ERR.NUMBER
    ON ERROR GOTO 0
    IF Error_Number <> 0 THEN
        Write_Journal "ERROR", "EA.Repository indisponible", ""
        WSCRIPT.QUIT Rc_Ea_Unavailable
    END IF

    IF NOT Repository.CreateModel(Ea_Create_From_Base, Model_File, 0) THEN
        Write_Journal "ERROR", "&Eacute;chec de la cr&eacute;ation du mod&egrave;le", Repository.GetLastError()
        Repository.Exit
        WSCRIPT.QUIT Rc_Model_Creation
    END IF
    IF NOT Repository.OpenFile(Model_File) THEN
        Write_Journal "ERROR", "&Eacute;chec de l'ouverture du mod&egrave;le", Repository.GetLastError()
        Repository.Exit
        WSCRIPT.QUIT Rc_Model_Open
    END IF

    ' Toute erreur de remplissage doit quand meme fermer EA
    ON ERROR RESUME NEXT
    Fill_Model
    Error_Number = ERR.NUMBER
    Error_Text = ERR.DESCRIPTION
    ERR.CLEAR
    Repository.CloseFile
    Repository.Exit
    SET Repository = NOTHING
    ON ERROR GOTO 0
    IF Error_Number <> 0 THEN
        Write_Journal "ERROR", "&Eacute;chec du remplissage du mod&egrave;le", "erreur " & Error_Number & " - " & Error_Text
        WSCRIPT.QUIT Rc_Model_Creation
    END IF
    IF Creation_Flag <> "" THEN Fso.CreateTextFile(Creation_Flag, TRUE).Close
    Write_Journal "INFO", "Mod&egrave;le de test cr&eacute;&eacute;", Fso.GetFileName(Model_File)
    WSCRIPT.QUIT Rc_Success
END SUB

' --------------------------------------------------------------------
' Fill_Model : Cree les packages, elements, liens et diagrammes de test.
'   Type        : SUB
'   Parametres  : aucun
'   Retour      : aucun
'   Globales    : Architecture_Package, Business_Package, Root_Package
'   Appelle     : Create_Package, Create_Element, Create_Link, Create_Diagram
'   Appele par  : Run_Main
' --------------------------------------------------------------------
SUB Fill_Model()
    DIM Entry_Requirement, Archive_Requirement, Client_Actor, Order_Use_Case
    DIM Order_Process, Entry_Test, Order_Component, App_Server, Order_Class
    DIM Attr_Item, Operation_Item, Parameter_Item, Archive_Component, Archive_Test

    IF Repository.Models.Count = 0 THEN
        SET Root_Package = Repository.Models.AddNew("Modele_Test", "")
        Root_Package.Update
        Repository.Models.Refresh
    ELSE
        SET Root_Package = Repository.Models.GetAt(0)
    END IF

    SET Business_Package = Create_Package(Root_Package, "Exigences_Et_Metier")
    SET Architecture_Package = Create_Package(Root_Package, "Architecture")

    SET Entry_Requirement = Create_Element(Business_Package, "EX-001 Saisir une commande", "Requirement", "")
    SET Archive_Requirement = Create_Element(Business_Package, "EX-002 Archiver les commandes", "Requirement", "")
    SET Client_Actor = Create_Element(Business_Package, "Client", "Actor", "")
    SET Order_Use_Case = Create_Element(Business_Package, "Passer_Commande", "UseCase", "")
    SET Order_Process = Create_Element(Business_Package, "Traiter_Commande", "Activity", "ArchiMate3::ArchiMate_BusinessProcess")
    SET Entry_Test = Create_Element(Business_Package, "Test_Saisie_Commande", "Class", "testcase")

    SET Order_Component = Create_Element(Architecture_Package, "Service_Commandes", "Component", "ArchiMate3::ArchiMate_ApplicationComponent")
    SET Archive_Component = Create_Element(Architecture_Package, "Service_Archivage", "Component", "ArchiMate3::ArchiMate_ApplicationComponent")
    SET Archive_Test = Create_Element(Business_Package, "Test_Archivage_Commandes", "Class", "testcase")
    SET App_Server = Create_Element(Architecture_Package, "Serveur_Applicatif", "Node", "ArchiMate3::ArchiMate_Node")
    SET Order_Class = Create_Element(Architecture_Package, "Commande", "Class", "")

    SET Attr_Item = Order_Class.Attributes.AddNew("Numero", "String")
    Attr_Item.Update
    SET Attr_Item = Order_Class.Attributes.AddNew("Montant", "Double")
    Attr_Item.Update
    SET Operation_Item = Order_Class.Methods.AddNew("Valider", "Boolean")
    Operation_Item.Update
    SET Parameter_Item = Operation_Item.Parameters.AddNew("Date_Saisie", "Date")
    Parameter_Item.Update

    ' La source realise / verifie / sert la cible
    Create_Link Client_Actor, Order_Use_Case, "Association", ""
    Create_Link Order_Use_Case, Entry_Requirement, "Realisation", ""
    Create_Link Order_Process, Entry_Requirement, "Realisation", "ArchiMate3::ArchiMate_Realization"
    Create_Link Entry_Test, Entry_Requirement, "Dependency", "verify"
    Create_Link Archive_Component, Archive_Requirement, "Realisation", "ArchiMate3::ArchiMate_Realization"
    Create_Link Archive_Test, Archive_Requirement, "Dependency", "verify"
    Create_Link Order_Component, Order_Process, "Dependency", "ArchiMate3::ArchiMate_Serving"
    Create_Link App_Server, Order_Component, "Dependency", "ArchiMate3::ArchiMate_Serving"
    Create_Link Order_Class, Order_Component, "Dependency", "trace"

    Create_Diagram Business_Package, "Cas_Utilisation", "Use Case", ARRAY(Client_Actor, Order_Use_Case, Entry_Requirement)
    Create_Diagram Architecture_Package, "Classes", "Logical", ARRAY(Order_Class)
    Create_Diagram Architecture_Package, "Vue_ArchiMate", "ArchiMate3::Application", ARRAY(Order_Process, Order_Component, App_Server, Archive_Component)
END SUB

' --------------------------------------------------------------------
' Create_Package : Cree un sous-package.
'   Type        : FUNCTION
'   Parametres  : Parent_Package, Item_Name
'   Retour      : valeur affectee a Create_Package
'   Globales    : aucune modification
'   Appelle     : aucun
'   Appele par  : Fill_Model
' --------------------------------------------------------------------
FUNCTION Create_Package(BYVAL Parent_Package, BYVAL Item_Name)
    DIM Package_Item
    SET Package_Item = Parent_Package.Packages.AddNew(Item_Name, "")
    Package_Item.Update
    Parent_Package.Packages.Refresh
    SET Create_Package = Package_Item
END FUNCTION

' --------------------------------------------------------------------
' Create_Element : Cree un element avec son stereotype et une note.
'   Type        : FUNCTION
'   Parametres  : Package_Item, Item_Name, Element_Type, Stereotype_Name
'   Retour      : valeur affectee a Create_Element
'   Globales    : aucune modification
'   Appelle     : aucun
'   Appele par  : Fill_Model
' --------------------------------------------------------------------
FUNCTION Create_Element(BYVAL Package_Item, BYVAL Item_Name, BYVAL Element_Type, BYVAL Stereotype_Name)
    DIM Element
    SET Element = Package_Item.Elements.AddNew(Item_Name, Element_Type)
    IF Stereotype_Name <> "" THEN Element.StereotypeEx = Stereotype_Name
    Element.Notes = "Element de test : " & Item_Name
    Element.Update
    Package_Item.Elements.Refresh
    SET Create_Element = Element
END FUNCTION

' --------------------------------------------------------------------
' Create_Link : Cree un connecteur, puis applique son stereotype apres la premiere sauvegarde.
'   Type        : SUB
'   Parametres  : Source_Item, Target_Item, Link_Type, Stereotype_Name
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : aucun
'   Appele par  : Fill_Model
' --------------------------------------------------------------------
SUB Create_Link(BYVAL Source_Item, BYVAL Target_Item, BYVAL Link_Type, BYVAL Stereotype_Name)
    DIM Link_Item, Name_Parts
    SET Link_Item = Source_Item.Connectors.AddNew("", Link_Type)
    Link_Item.SupplierID = Target_Item.ElementID
    Link_Item.Update
    ' Le stereotype est applique apres la premiere sauvegarde du connecteur
    IF Stereotype_Name <> "" THEN
        Link_Item.StereotypeEx = Stereotype_Name
        Link_Item.Update
        IF Link_Item.Stereotype & "" = "" THEN
            Name_Parts = SPLIT(Stereotype_Name, "::")
            Link_Item.Stereotype = Name_Parts(UBOUND(Name_Parts))
            Link_Item.Update
        END IF
    END IF
    Source_Item.Connectors.Refresh
END SUB

' --------------------------------------------------------------------
' Create_Diagram : Cree un diagramme et y place les elements cote a cote.
'   Type        : SUB
'   Parametres  : Package_Item, Item_Name, Diagram_Type, Element_List
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : aucun
'   Appele par  : Fill_Model
' --------------------------------------------------------------------
SUB Create_Diagram(BYVAL Package_Item, BYVAL Item_Name, BYVAL Diagram_Type, BYVAL Element_List)
    DIM Diagram_Item, Diagram_Object, Element_Position, Left_Position
    SET Diagram_Item = Package_Item.Diagrams.AddNew(Item_Name, Diagram_Type)
    Diagram_Item.Update
    Package_Item.Diagrams.Refresh
    FOR Element_Position = 0 TO UBOUND(Element_List)
        Left_Position = 40 + Element_Position * 220
        SET Diagram_Object = Diagram_Item.DiagramObjects.AddNew("l=" & Left_Position & ";r=" & (Left_Position + 150) & ";t=-60;b=-140;", "")
        Diagram_Object.ElementID = Element_List(Element_Position).ElementID
        Diagram_Object.Update
    NEXT
    Diagram_Item.Update
END SUB

' =====================================================================
'  PROCEDURES COMMUNES AUX DEUX SCRIPTS
' =====================================================================

' --------------------------------------------------------------------
' Get_Env : Retourne la valeur d'une variable d'environnement, ou une chaine vide si absente.
'   Type        : FUNCTION
'   Parametres  : Variable_Name
'   Retour      : valeur affectee a Get_Env
'   Globales    : aucune modification
'   Appelle     : aucun
'   Appele par  : Run_Main, Resolve_Journal_File, Write_Journal,
'                 Programme principal
' --------------------------------------------------------------------
FUNCTION Get_Env(BYVAL Variable_Name)
    Get_Env = Shell_Object.Environment("PROCESS").Item(Variable_Name) & ""
END FUNCTION

' --------------------------------------------------------------------
' Resolve_Journal_File :
'   Chemin du journal : variable Journal_File, sinon
'   Log_Dir\Journal_Repo_And_Doc_<prefixe><horodatage>.log.
'   Type        : FUNCTION
'   Parametres  : aucun
'   Retour      : valeur affectee a Resolve_Journal_File
'   Globales    : aucune modification
'   Appelle     : Get_Env, Format_Date_Time
'   Appele par  : Programme principal
' --------------------------------------------------------------------
FUNCTION Resolve_Journal_File()
    DIM Log_Dir, Run_Timestamp
    Resolve_Journal_File = Get_Env("Journal_File")
    IF Resolve_Journal_File <> "" THEN EXIT FUNCTION
    Log_Dir = Get_Env("Log_Dir")
    IF Log_Dir = "" THEN Log_Dir = Fso.BuildPath(Fso.GetParentFolderName(WSCRIPT.SCRIPTFULLNAME), "Logs")
    Run_Timestamp = Get_Env("Run_Timestamp")
    IF Run_Timestamp = "" THEN Run_Timestamp = Format_Date_Time()
    Resolve_Journal_File = Fso.BuildPath(Log_Dir, "Journal_Repo_And_Doc_" & _
        Get_Env("Log_Prefix") & Run_Timestamp & ".log")
END FUNCTION

' --------------------------------------------------------------------
' Create_Folder : Cree un dossier et ses parents manquants.
'   Type        : SUB
'   Parametres  : Folder_Path
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : aucun
'   Appele par  : Append_Line
' --------------------------------------------------------------------
SUB Create_Folder(BYVAL Folder_Path)
    IF Folder_Path = "" THEN EXIT SUB
    IF Fso.FolderExists(Folder_Path) THEN EXIT SUB
    Create_Folder Fso.GetParentFolderName(Folder_Path)
    Fso.CreateFolder Folder_Path
END SUB

' --------------------------------------------------------------------
' Analyse_Tags : categorie, gravite, cause racine et impact d'une anomalie.
' --------------------------------------------------------------------
FUNCTION Analyse_Tags(BYVAL Severity, BYVAL Label)
    DIM Category, Gravity, Cause, Impact
    Category = "EXCEPTION" : Cause = "erreur d'ex&eacute;cution EA, fichier ou droits"
    Impact = "livrable incomplet" : Gravity = "CRITICAL"
    IF Severity = "WARN" THEN Category = "MODEL" : Gravity = "MINOR" : Cause = "mod&egrave;le EA incomplet" : Impact = "documentation &agrave; v&eacute;rifier"
    IF INSTR(1, Label, Decode_Accents("tra&ccedil;abilit&eacute;"), 1) > 0 THEN Cause = "connecteur hors tra&ccedil;abilit&eacute; (Realization attendu)" : Impact = "matrice de tra&ccedil;abilit&eacute; incompl&egrave;te" : Gravity = "MAJOR"
    IF INSTR(1, Label, "couverture", 1) > 0 OR INSTR(1, Label, "exigence", 1) > 0 THEN Cause = "exigence sans lien Realization" : Impact = "couverture des exigences incompl&egrave;te" : Gravity = "MAJOR"
    IF INSTR(1, Label, "gabarit", 1) > 0 OR INSTR(1, Label, "package", 1) > 0 THEN Category = "CONFIG" : Cause = "param&eacute;trage du gabarit ou du paquetage incoh&eacute;rent"
    Analyse_Tags = Decode_Accents(" | CAT: " & Category & " | GRAVITY: " & Gravity & " | ROOT_CAUSE: " & Cause & " | IMPACT: " & Impact)
END FUNCTION

' --------------------------------------------------------------------
' Write_Journal : Affiche un message horodate et l'ajoute au journal et a la trace.
'   WARN compte un avertissement et ajoute CAT/GRAVITY/ROOT_CAUSE/IMPACT (via
'   Analyse_Tags) ; DEBUG n'est ecrit qu'avec /Debug. Message et detail passent par
'   Decode_Accents. Ecriture dans le journal et la trace par Append_Line.
'   Type        : SUB
'   Parametres  : Severity, Label, Detail
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : Get_Env, Analyse_Tags, Append_Line, Decode_Accents,
'                 Format_Date_Time
'   Appele par  : Run_Main
' --------------------------------------------------------------------
SUB Write_Journal(BYVAL Severity, BYVAL Label, BYVAL Detail)
    DIM Log_Line, Profile_Tag
    IF Severity = "DEBUG" AND NOT Debug_Mode THEN EXIT SUB
    Label = Decode_Accents(Label)
    Detail = Decode_Accents(Detail)
    IF Severity = "WARN" THEN Warning_Count = Warning_Count + 1
    Profile_Tag = Get_Env("Profile")
    IF Profile_Tag = "" THEN Profile_Tag = "Real"
    ' Format etape 17 : timestamp + profil + etape + severite + message
    Log_Line = Format_Date_Time() & " [" & Profile_Tag & "] [Step 17 : Generate documentation with Enterprise Architect] [" & Severity & " " & Label & "]"
    IF Detail <> "" THEN Log_Line = Log_Line & " " & Detail
    Log_Line = RTRIM(Log_Line)
    IF Severity = "WARN" OR Severity = "ERROR" THEN Log_Line = Log_Line & Analyse_Tags(Severity, Label)
    WSCRIPT.ECHO Log_Line
    Append_Line Journal_File, Log_Line
END SUB

' --------------------------------------------------------------------
' Append_Line :
'   Ajoute une ligne UTF-8 (sans BOM) a un fichier puis le ferme. eBibliotheque.bat
'   relit ce journal sous CHCP 65001 : l'ecriture UTF-16 ou ANSI rendait les accents
'   illisibles. Une erreur d'ecriture n'arrete pas le traitement.
'   Type        : SUB
'   Parametres  : File_Name, Log_Line
'   Retour      : aucun
'   Globales    : Fso
'   Appelle     : Create_Folder
'   Appele par  : Write_Journal
' --------------------------------------------------------------------
SUB Append_Line(BYVAL File_Name, BYVAL Log_Line)
    DIM Text_Stream, Bin_Stream
    IF File_Name = "" THEN EXIT SUB
    ON ERROR RESUME NEXT
    Create_Folder Fso.GetParentFolderName(File_Name)
    SET Text_Stream = CREATEOBJECT("ADODB.Stream")
    Text_Stream.Type = 2
    Text_Stream.Charset = "utf-8"
    Text_Stream.Open
    Text_Stream.WriteText Log_Line & vbCrLf
    Text_Stream.Position = 0
    Text_Stream.Type = 1
    Text_Stream.Position = 3
    SET Bin_Stream = CREATEOBJECT("ADODB.Stream")
    Bin_Stream.Type = 1
    Bin_Stream.Open
    IF Fso.FileExists(File_Name) THEN
        Bin_Stream.LoadFromFile File_Name
        Bin_Stream.Position = Bin_Stream.Size
    END IF
    Text_Stream.CopyTo Bin_Stream
    Bin_Stream.SaveToFile File_Name, 2
    Bin_Stream.Close
    Text_Stream.Close
END SUB

' --------------------------------------------------------------------
' Decode_Accents : Convertit les entites (&eacute; &egrave; &ecirc; &agrave; &ccedil;
'   &icirc; &Eacute; &Egrave; &Agrave; &Ccedil;) en vrais caracteres accentues.
'   Les sources VBS sont en ASCII pur : WSH lit un fichier UTF-8 sans BOM comme de
'   l'ANSI : les accents des journaux devenaient illisibles (mojibake UTF-8 lu en ANSI).
'   Type        : FUNCTION
'   Parametres  : Text_Value
'   Retour      : texte avec accents (ChrW)
'   Globales    : aucune modification
'   Appelle     : aucun
'   Appele par  : Write_Journal, Analyse_Tags, Add_Paragraph
' --------------------------------------------------------------------
FUNCTION Decode_Accents(BYVAL Text_Value)
    Decode_Accents = Text_Value
    IF INSTR(Text_Value, "&") = 0 THEN EXIT FUNCTION
    Decode_Accents = REPLACE(Decode_Accents, "&eacute;", ChrW(233))
    Decode_Accents = REPLACE(Decode_Accents, "&egrave;", ChrW(232))
    Decode_Accents = REPLACE(Decode_Accents, "&ecirc;", ChrW(234))
    Decode_Accents = REPLACE(Decode_Accents, "&agrave;", ChrW(224))
    Decode_Accents = REPLACE(Decode_Accents, "&ccedil;", ChrW(231))
    Decode_Accents = REPLACE(Decode_Accents, "&icirc;", ChrW(238))
    Decode_Accents = REPLACE(Decode_Accents, "&Eacute;", ChrW(201))
    Decode_Accents = REPLACE(Decode_Accents, "&Egrave;", ChrW(200))
    Decode_Accents = REPLACE(Decode_Accents, "&Agrave;", ChrW(192))
    Decode_Accents = REPLACE(Decode_Accents, "&Ccedil;", ChrW(199))
END FUNCTION

' --------------------------------------------------------------------
' Format_Date_Time : Date et heure courantes au format AAAA-MM-JJ_HH-MI-SS.
'   Type        : FUNCTION
'   Parametres  : aucun
'   Retour      : valeur affectee a Format_Date_Time
'   Globales    : aucune modification
'   Appelle     : Format_Two_Digits
'   Appele par  : Resolve_Journal_File, Write_Journal
' --------------------------------------------------------------------
FUNCTION Format_Date_Time()
    DIM Current_Time
    Current_Time = NOW
    Format_Date_Time = YEAR(Current_Time) & "-" & Format_Two_Digits(MONTH(Current_Time)) & "-" & _
        Format_Two_Digits(DAY(Current_Time)) & "_" & Format_Two_Digits(HOUR(Current_Time)) & "-" & _
        Format_Two_Digits(MINUTE(Current_Time)) & "-" & Format_Two_Digits(SECOND(Current_Time))
END FUNCTION

' --------------------------------------------------------------------
' Format_Two_Digits : Complete un nombre a deux chiffres avec un zero.
'   Type        : FUNCTION
'   Parametres  : Number_Value
'   Retour      : valeur affectee a Format_Two_Digits
'   Globales    : aucune modification
'   Appelle     : aucun
'   Appele par  : Format_Date_Time
' --------------------------------------------------------------------
FUNCTION Format_Two_Digits(BYVAL Number_Value)
    Format_Two_Digits = RIGHT("0" & Number_Value, 2)
END FUNCTION
