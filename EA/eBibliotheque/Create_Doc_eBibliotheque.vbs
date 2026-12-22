' ============================================================================
' BANNIERE   : Create_Doc_eBibliotheque.vbs
' PROJET     : eBibliotheque - Servicegiciel Inc
' AUTEUR     : Sylvose Allogo - sylvose.allogo@yahoo.com
' DATE       : 2026-12-19_23-00-00
' VERSION    : 1.0
' ----------------------------------------------------------------------------
' FONCTIONNALITES
'   Documentation Sparx Enterprise Architect 15.2 (.EAP/.EAPX) - Etape 17 :
'     - Parcours de tous les packages sur une copie du depot
'     - Extraction UML et ArchiMate : elements, attributs, operations, liens
'     - Export des diagrammes en PNG
'     - Matrice de tracabilite et couverture des exigences (CSV et Word)
'     - Rapports fonctionnel et technique a partir des templates EA
'     - Assemblage du document Word final (.docx)
'     - Controle : exigences non couvertes / liens hors tracabilite [WARN]
'     - Association acteur / cas d'utilisation reconnue comme attendue [INFO]
' ----------------------------------------------------------------------------
' OPTIONS EN LIGNE DE COMMANDE (32 bits : %SystemRoot%\SysWOW64\cscript.exe)
'   /Model:"C:\m\Modele.eap"      sinon Repo_Run_Dir\Project_Name.eap
'   /Doc_Run_Dir:"C:\out"         sinon Doc_Run_Dir
'   /Tpl_Functional:"template"    obligatoire
'   /Tpl_Technical:"template"     obligatoire
'   /Pkg_Functional:nom|{GUID}    obligatoire, sauf /Allow_Full_Model
'   /Pkg_Technical:nom|{GUID}     obligatoire, sauf /Allow_Full_Model
'   /Allow_Full_Model             documente toutes les vues sans paquetage
'   /Dotx:"C:\t\Charte.dotx"      facultatif
'   /Debug                        journal detaille, Word visible
' ----------------------------------------------------------------------------
' JOURNAUX
'   Format : YYYY-MM-DD_HH-MM-SS [Profile] [Step 17] [SEVERITY] Label : Detail
'   SEVERITY = INFO | WARN | ERROR | DEBUG
'   Anomalies enrichies avec CAT, GRAVITY, ROOT_CAUSE, IMPACT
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

' ---------- Constantes Word ----------
CONST Wd_Collapse_End         = 0
CONST Wd_Page_Break           = 7
CONST Wd_Section_Break        = 2
CONST Wd_Landscape            = 1
CONST Wd_Portrait             = 0
CONST Wd_Separate_By_Tabs     = 1
CONST Wd_Format_Docx          = 12
CONST Wd_Style_Normal         = -1
CONST Wd_Style_Heading_1      = -2
CONST Wd_Style_Heading_2      = -3
CONST Wd_Style_Title          = -63

' ---------- Contexte global ----------
DIM Fso, Shell_Object, Journal_File, Debug_Mode, Warning_Count
DIM Repository, Project_Interface, Word_App, Final_Doc
DIM Model_File, Model_Copy, Doc_Run_Dir, Png_Dir, Parts_Dir
DIM Tpl_Functional, Tpl_Technical, Pkg_Functional, Pkg_Technical, Dotx, Allow_Full_Model

DIM Table_Packages, Table_Diagrams, Table_Elements, Table_Attributes
DIM Table_Operations, Table_Connectors, Table_Links, Table_Coverage
DIM Element_Index       ' ElementID -> Array(Nom, Type, Stereotype, Niveau, Chemin)
DIM Connector_Index     ' ConnectorID -> Array(...)
DIM Upstream_Index      ' ID cible -> Dictionary(ID source)
DIM Picture_List        ' n -> Array(Nom, Categorie, Chemin PNG)
DIM Functional_Parts, Technical_Parts

SET Fso = CREATEOBJECT("Scripting.FileSystemObject")
SET Shell_Object = CREATEOBJECT("WScript.Shell")
SET Repository = NOTHING
SET Word_App = NOTHING
SET Final_Doc = NOTHING
Warning_Count = 0
Debug_Mode = WSCRIPT.ARGUMENTS.NAMED.EXISTS("Debug")
Journal_File = Resolve_Journal_File()

CALL Run_Main

' =====================================================================
'  ORCHESTRATION
' =====================================================================

' --------------------------------------------------------------------
' Run_Main : Enchaine les etapes et associe a chacune son code retour.
'   Type        : SUB
'   Parametres  : aucun
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : Check_Step, Finish_Run, Initialize_Tables, Read_Parameters,
'                 Prepare_Output, Open_Model, Extract_Model, Resolve_Connectors,
'                 Build_Coverage, Write_All_Csv, Generate_Ea_Reports,
'                 Build_Word_Document
'   Appele par  : Programme principal
' --------------------------------------------------------------------
SUB Run_Main()
    ON ERROR RESUME NEXT

    Initialize_Tables
    Check_Step Rc_Unexpected, "Initialisation"
    Read_Parameters
    Check_Step Rc_Invalid_Parameter, "Lecture des param&egrave;tres"
    Prepare_Output
    Check_Step Rc_Output_Dir, "Pr&eacute;paration du dossier de sortie"
    Open_Model
    Check_Step Rc_Model_Open, "Ouverture du mod&egrave;le"
    Extract_Model
    Check_Step Rc_Extraction, "Extraction du mod&egrave;le"
    Resolve_Connectors
    Check_Step Rc_Extraction, "R&eacute;solution des connecteurs"
    Build_Coverage
    Check_Step Rc_Matrix, "Matrice de tra&ccedil;abilit&eacute;"
    Write_All_Csv
    Check_Step Rc_Matrix, "&Eacute;criture des CSV"
    Generate_Ea_Reports
    Check_Step Rc_Ea_Report, "Rapports EA par gabarit"
    Build_Word_Document
    Check_Step Rc_Word_Assembly, "Assemblage du document Word"

    IF Warning_Count > 0 THEN
        Finish_Run Rc_Partial_Success
    ELSE
        Finish_Run Rc_Success
    END IF
END SUB

' --------------------------------------------------------------------
' Check_Step : Arrete le traitement avec le code de l'etape si une erreur est survenue.
'   Type        : SUB
'   Parametres  : Return_Code, Step_Label
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : Finish_Run, Write_Journal
'   Appele par  : Run_Main
' --------------------------------------------------------------------
SUB Check_Step(BYVAL Return_Code, BYVAL Step_Label)
    DIM Error_Number, Error_Text
    Error_Number = ERR.NUMBER
    Error_Text = ERR.DESCRIPTION
    IF Error_Number <> 0 THEN
        Write_Journal "ERROR", "&Eacute;chec - " & Step_Label, "erreur " & Error_Number & " - " & Error_Text
        Finish_Run Return_Code
    END IF
    Write_Journal "DEBUG", "&Eacute;tape termin&eacute;e", Step_Label
END SUB

' --------------------------------------------------------------------
' Abort_Run : Journalise une erreur et termine avec le code demande.
'   Type        : SUB
'   Parametres  : Return_Code, Message
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : Finish_Run, Write_Journal
'   Appele par  : Read_Parameters, Open_Model, Extract_Model, Generate_Family,
'                 Build_Word_Document
' --------------------------------------------------------------------
SUB Abort_Run(BYVAL Return_Code, BYVAL Message)
    Write_Journal "ERROR", "Traitement interrompu", Message
    Finish_Run Return_Code
END SUB

' --------------------------------------------------------------------
' Finish_Run : Ferme Word et EA, supprime la copie de travail, ecrit le temoin de succes et quitte.
'   Type        : SUB
'   Parametres  : Return_Code
'   Retour      : aucun
'   Globales    : Final_Doc, Project_Interface, Repository, Word_App
'   Appelle     : Write_Journal
'   Appele par  : Run_Main, Check_Step, Abort_Run
' --------------------------------------------------------------------
SUB Finish_Run(BYVAL Return_Code)
    DIM Flag_Stream
    ON ERROR RESUME NEXT
    Write_Journal "INFO", "Fermeture de Word et d'EA", ""
    IF NOT Final_Doc IS NOTHING THEN Final_Doc.Close FALSE
    IF NOT Word_App IS NOTHING THEN Word_App.Quit FALSE
    IF NOT Repository IS NOTHING THEN
        Repository.CloseFile
        Repository.Exit
    END IF
    SET Final_Doc = NOTHING
    SET Word_App = NOTHING
    SET Project_Interface = NOTHING
    SET Repository = NOTHING
    IF Model_Copy <> "" THEN
        IF Fso.FileExists(Model_Copy) THEN Fso.DeleteFile Model_Copy, TRUE
    END IF
    Write_Journal "INFO", "Fin", "Code retour=" & Return_Code & " ; avertissements=" & Warning_Count
    Write_Journal "INFO", "Arr&ecirc;t", "========================= mod&egrave;le : " & Fso.GetFileName(Model_File) & " ========================="
    IF Doc_Run_Dir <> "" AND (Return_Code = Rc_Success OR Return_Code = Rc_Partial_Success) THEN
        SET Flag_Stream = Fso.CreateTextFile(Doc_Run_Dir & "\_SUCCESS.flag", TRUE)
        Flag_Stream.WriteLine Return_Code
        Flag_Stream.Close
    END IF
    WSCRIPT.QUIT Return_Code
END SUB

' =====================================================================
'  JOURNALISATION
' =====================================================================

' Trace commune au Batch et aux deux scripts (ANSI, fermee apres chaque ligne)

' =====================================================================
'  PARAMETRES ET OUVERTURE
' =====================================================================

' --------------------------------------------------------------------
' Initialize_Tables : Cree les tables de donnees et les index en memoire.
'   Type        : SUB
'   Parametres  : aucun
'   Retour      : aucun
'   Globales    : Connector_Index, Element_Index, Functional_Parts, Picture_List,
'                 Table_Attributes, Table_Connectors, Table_Coverage,
'                 Table_Diagrams, Table_Elements, Table_Links, Table_Operations,
'                 Table_Packages, Technical_Parts, Upstream_Index
'   Appelle     : New_Table
'   Appele par  : Run_Main
' --------------------------------------------------------------------
SUB Initialize_Tables()
    SET Table_Packages = New_Table("GUID;Nom;Chemin")
    SET Table_Diagrams = New_Table("GUID;Nom;Categorie;Type;Package;PNG")
    SET Table_Elements = New_Table("GUID;Nom;Langage;Type;Stereotype;Niveau;Chemin;Notes")
    SET Table_Attributes = New_Table("Element;GUID;Nom;Type;Visibilite;Multiplicite;Defaut;Notes")
    SET Table_Operations = New_Table("Element;GUID;Nom;Retour;Visibilite;Parametres;Notes")
    SET Table_Connectors = New_Table("GUID;Type;Stereotype;Nom;Source;Cible;Card_Source;Card_Cible")
    SET Table_Links = New_Table("Source;Niveau_Source;Relation;Cible;Niveau_Cible")
    SET Table_Coverage = New_Table("Exigence;Fonctionnel;Application;Technique;Test;Statut")
    SET Element_Index = CREATEOBJECT("Scripting.Dictionary")
    SET Connector_Index = CREATEOBJECT("Scripting.Dictionary")
    SET Upstream_Index = CREATEOBJECT("Scripting.Dictionary")
    SET Picture_List = CREATEOBJECT("Scripting.Dictionary")
    SET Functional_Parts = CREATEOBJECT("Scripting.Dictionary")
    SET Technical_Parts = CREATEOBJECT("Scripting.Dictionary")
END SUB

' --------------------------------------------------------------------
' Get_Option : Valeur d'une option /Nom:valeur de la ligne de commande, ou chaine vide.
'   Type        : FUNCTION
'   Parametres  : Option_Name
'   Retour      : valeur affectee a Get_Option
'   Globales    : aucune modification
'   Appelle     : aucun
'   Appele par  : Read_Parameters
' --------------------------------------------------------------------
FUNCTION Get_Option(BYVAL Option_Name)
    Get_Option = ""
    IF WSCRIPT.ARGUMENTS.NAMED.EXISTS(Option_Name) THEN
        Get_Option = TRIM(WSCRIPT.ARGUMENTS.NAMED.ITEM(Option_Name) & "")
    END IF
END FUNCTION

' --------------------------------------------------------------------
' Read_Parameters : Lit les options, applique les variables de l'orchestrateur et valide les fichiers.
'   Type        : SUB
'   Parametres  : aucun
'   Retour      : aucun
'   Globales    : Allow_Full_Model, Doc_Run_Dir, Dotx, Model_File, Pkg_Functional,
'                 Pkg_Technical,
'                 Tpl_Functional, Tpl_Technical
'   Appelle     : Abort_Run, Get_Option, Get_Env
'   Appele par  : Run_Main
' --------------------------------------------------------------------
SUB Read_Parameters()
    Model_File = Get_Option("Model")
    Doc_Run_Dir = Get_Option("Doc_Run_Dir")
    Tpl_Functional = Get_Option("Tpl_Functional")
    Tpl_Technical = Get_Option("Tpl_Technical")
    Pkg_Functional = Get_Option("Pkg_Functional")
    Pkg_Technical = Get_Option("Pkg_Technical")
    Dotx = Get_Option("Dotx")
    Allow_Full_Model = WSCRIPT.ARGUMENTS.NAMED.EXISTS("Allow_Full_Model")

    ' Sans option, on reprend les variables de l'orchestrateur
    IF Model_File = "" AND Get_Env("Repo_Run_Dir") <> "" AND Get_Env("Project_Name") <> "" THEN
        Model_File = Fso.BuildPath(Get_Env("Repo_Run_Dir"), Get_Env("Project_Name") & ".eap")
    END IF
    IF Doc_Run_Dir = "" THEN Doc_Run_Dir = Get_Env("Doc_Run_Dir")

    IF Model_File = "" OR Doc_Run_Dir = "" OR Tpl_Functional = "" OR Tpl_Technical = "" THEN
        Abort_Run Rc_Invalid_Parameter, "Obligatoires : /Model /Doc_Run_Dir /Tpl_Functional /Tpl_Technical"
    END IF
    IF NOT Allow_Full_Model AND (Pkg_Functional = "" OR Pkg_Technical = "") THEN
        Abort_Run Rc_Invalid_Parameter, "Configuration : /Pkg_Functional et /Pkg_Technical obligatoires (ou /Allow_Full_Model)"
    END IF
    IF NOT Fso.FileExists(Model_File) THEN
        Abort_Run Rc_Model_Not_Found, "Mod&egrave;le introuvable : " & Model_File
    END IF
    Model_File = Fso.GetAbsolutePathName(Model_File)
    Doc_Run_Dir = Fso.GetAbsolutePathName(Doc_Run_Dir)
    IF Dotx <> "" THEN
        IF NOT Fso.FileExists(Dotx) THEN
            Abort_Run Rc_Invalid_Parameter, "Gabarit Word introuvable : " & Dotx
        END IF
        Dotx = Fso.GetAbsolutePathName(Dotx)
    END IF
END SUB

' --------------------------------------------------------------------
' Prepare_Output : Cree les dossiers de sortie et retire l'ancien temoin de succes.
'   Type        : SUB
'   Parametres  : aucun
'   Retour      : aucun
'   Globales    : Parts_Dir, Png_Dir
'   Appelle     : Create_Folder, Write_Journal
'   Appele par  : Run_Main
' --------------------------------------------------------------------
SUB Prepare_Output()
    Png_Dir = Doc_Run_Dir & "\Diagrammes"
    Parts_Dir = Doc_Run_Dir & "\Parties_EA"
    Create_Folder Png_Dir
    Create_Folder Parts_Dir
    IF Fso.FileExists(Doc_Run_Dir & "\_SUCCESS.flag") THEN
        Fso.DeleteFile Doc_Run_Dir & "\_SUCCESS.flag", TRUE
    END IF
    Write_Journal "INFO", "D&eacute;marrage", "========================= mod&egrave;le : " & Fso.GetFileName(Model_File) & " ========================="
END SUB

' --------------------------------------------------------------------
' Open_Model : Ouvre avec EA une copie du depot ; l'original n'est jamais modifie.
'   Type        : SUB
'   Parametres  : aucun
'   Retour      : aucun
'   Globales    : Model_Copy, Project_Interface, Repository
'   Appelle     : Abort_Run, Write_Journal
'   Appele par  : Run_Main
' --------------------------------------------------------------------
SUB Open_Model()
    DIM Is_Open, Error_Number

    ' On travaille sur une copie : l'original n'est jamais modifie
    Model_Copy = Doc_Run_Dir & "\_travail." & Fso.GetExtensionName(Model_File)
    Fso.CopyFile Model_File, Model_Copy, TRUE
    Fso.GetFile(Model_Copy).Attributes = 0

    ON ERROR RESUME NEXT
    SET Repository = CREATEOBJECT("EA.Repository")
    Error_Number = ERR.NUMBER
    ON ERROR GOTO 0
    IF Error_Number <> 0 THEN
        SET Repository = NOTHING
        Abort_Run Rc_Ea_Unavailable, "EA.Repository indisponible (utiliser SysWOW64\cscript.exe)"
    END IF

    ON ERROR RESUME NEXT
    Repository.SuppressEADialogs = TRUE
    Repository.EnableUIUpdates = FALSE
    ON ERROR GOTO 0

    Is_Open = Repository.OpenFile(Model_Copy)
    IF NOT Is_Open THEN Abort_Run Rc_Model_Open, "OpenFile a &eacute;chou&eacute; : " & Repository.GetLastError()
    SET Project_Interface = Repository.GetProjectInterface()
    Write_Journal "INFO", "Mod&egrave;le ouvert", ""
END SUB

' =====================================================================
'  EXTRACTION
' =====================================================================

' --------------------------------------------------------------------
' Extract_Model : Parcourt tous les packages et controle que des donnees et des PNG ont ete produits.
'   Type        : SUB
'   Parametres  : aucun
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : Abort_Run, Process_Package_Safely, Write_Journal
'   Appele par  : Run_Main
' --------------------------------------------------------------------
SUB Extract_Model()
    DIM Root_Package
    FOR EACH Root_Package IN Repository.Models
        Process_Package_Safely Root_Package, ""
    NEXT
    Write_Journal "INFO", "Contenu du mod&egrave;le", "Packages=" & Table_Packages.Count - 1 & _
                    " ; diagrammes=" & Table_Diagrams.Count - 1 & _
                    " ; &eacute;l&eacute;ments=" & Table_Elements.Count - 1 & _
                    " ; attributs=" & Table_Attributes.Count - 1 & _
                    " ; op&eacute;rations=" & Table_Operations.Count - 1
    IF Table_Packages.Count = 1 THEN Abort_Run Rc_Extraction, "Aucun package lu."
    IF Table_Diagrams.Count > 1 AND Picture_List.Count = 0 THEN
        Abort_Run Rc_Png_Export, "Aucun diagramme n'a pu &ecirc;tre export&eacute; en PNG."
    END IF
END SUB

' --------------------------------------------------------------------
' Process_Package_Safely : Traite un package ; une erreur est signalee sans arreter le reste.
'   Type        : SUB
'   Parametres  : Package_Item, Parent_Path
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : Walk_Package, Write_Journal
'   Appele par  : Extract_Model, Walk_Package
' --------------------------------------------------------------------
SUB Process_Package_Safely(BYVAL Package_Item, BYVAL Parent_Path)
    ON ERROR RESUME NEXT
    Walk_Package Package_Item, Parent_Path
    IF ERR.NUMBER <> 0 THEN
        Write_Journal "WARN", "Package incomplet", "sous '" & Parent_Path & "' : " & ERR.DESCRIPTION
        ERR.CLEAR
    END IF
END SUB

' --------------------------------------------------------------------
' Walk_Package : Enregistre un package puis traite ses diagrammes, elements et sous-packages.
'   Type        : SUB
'   Parametres  : Package_Item, Parent_Path
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : Process_Package_Safely, Process_Element, Process_Diagram, Add_Row,
'                 Write_Journal
'   Appele par  : Process_Package_Safely
' --------------------------------------------------------------------
SUB Walk_Package(BYVAL Package_Item, BYVAL Parent_Path)
    DIM Current_Path, Diagram_Item, Element, Child_Package
    Current_Path = Parent_Path & "/" & Package_Item.Name
    Write_Journal "DEBUG", "Package", Current_Path
    Add_Row Table_Packages, ARRAY(Package_Item.PackageGUID, Package_Item.Name, Current_Path)

    FOR EACH Diagram_Item IN Package_Item.Diagrams
        Process_Diagram Diagram_Item, Current_Path
    NEXT
    FOR EACH Element IN Package_Item.Elements
        Process_Element Element, Current_Path
    NEXT
    FOR EACH Child_Package IN Package_Item.Packages
        Process_Package_Safely Child_Package, Current_Path
    NEXT
END SUB

' --------------------------------------------------------------------
' Process_Element : Extrait un element UML ou ArchiMate : attributs, operations, connecteurs, contenu.
'   Type        : SUB
'   Parametres  : Element, Parent_Path
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : Get_Link_Stereotype, Get_Level, Process_Diagram, Add_Row
'   Appele par  : Walk_Package
' --------------------------------------------------------------------
SUB Process_Element(BYVAL Element, BYVAL Parent_Path)
    DIM Full_Stereotype, Language_Name, Level_Value, Attr_Item, Operation_Item, Parameter_Item
    DIM Parameter_List, Connector_Item, Child_Element, Diagram_Item, Element_Path

    Element_Path = Parent_Path & "/" & Element.Name
    Full_Stereotype = Element.FQStereotype & ""
    Language_Name = "UML"
    IF INSTR(1, Full_Stereotype, "ArchiMate", VBTEXTCOMPARE) > 0 THEN Language_Name = "ArchiMate"
    Level_Value = Get_Level(Element.Type, Element.Stereotype & "", Full_Stereotype)

    Element_Index(CSTR(Element.ElementID)) = ARRAY(Element.Name, Element.Type, _
        Element.Stereotype & "", Level_Value, Element_Path)
    Add_Row Table_Elements, ARRAY(Element.ElementGUID, Element.Name, Language_Name, _
        Element.Type, Element.Stereotype, Level_Value, Element_Path, Element.Notes)

    FOR EACH Attr_Item IN Element.Attributes
        Add_Row Table_Attributes, ARRAY(Element_Path, Attr_Item.AttributeGUID, _
            Attr_Item.Name, Attr_Item.Type, Attr_Item.Visibility, _
            Attr_Item.LowerBound & ".." & Attr_Item.UpperBound, Attr_Item.Default, Attr_Item.Notes)
    NEXT

    FOR EACH Operation_Item IN Element.Methods
        Parameter_List = ""
        FOR EACH Parameter_Item IN Operation_Item.Parameters
            IF Parameter_List <> "" THEN Parameter_List = Parameter_List & ", "
            Parameter_List = Parameter_List & Parameter_Item.Kind & " " & Parameter_Item.Name & ":" & Parameter_Item.Type
        NEXT
        Add_Row Table_Operations, ARRAY(Element_Path, Operation_Item.MethodGUID, _
            Operation_Item.Name, Operation_Item.ReturnType, Operation_Item.Visibility, Parameter_List, Operation_Item.Notes)
    NEXT

    ' Chaque connecteur est vu depuis ses deux extremites : dedoublonnage par ID
    FOR EACH Connector_Item IN Element.Connectors
        IF NOT Connector_Index.Exists(CSTR(Connector_Item.ConnectorID)) THEN
            Connector_Index.Add CSTR(Connector_Item.ConnectorID), ARRAY( _
                Connector_Item.ConnectorGUID, Connector_Item.Type, Get_Link_Stereotype(Connector_Item), _
                Connector_Item.Name, CSTR(Connector_Item.ClientID), CSTR(Connector_Item.SupplierID), _
                Connector_Item.ClientEnd.Cardinality, Connector_Item.SupplierEnd.Cardinality)
        END IF
    NEXT

    FOR EACH Diagram_Item IN Element.Diagrams
        Process_Diagram Diagram_Item, Element_Path
    NEXT
    FOR EACH Child_Element IN Element.Elements
        Process_Element Child_Element, Element_Path
    NEXT
END SUB

' --------------------------------------------------------------------
' Get_Link_Stereotype : Stereotype d'un connecteur, avec repli sur StereotypeEx puis FQStereotype.
'   Type        : FUNCTION
'   Parametres  : Connector_Item
'   Retour      : valeur affectee a Get_Link_Stereotype
'   Globales    : aucune modification
'   Appelle     : aucun
'   Appele par  : Process_Element
' --------------------------------------------------------------------
FUNCTION Get_Link_Stereotype(BYVAL Connector_Item)
    DIM Cell_Value
    Cell_Value = Connector_Item.Stereotype & ""
    ON ERROR RESUME NEXT
    IF Cell_Value = "" THEN Cell_Value = SPLIT(Connector_Item.StereotypeEx & ",", ",")(0)
    IF Cell_Value = "" THEN Cell_Value = Connector_Item.FQStereotype & ""
    Get_Link_Stereotype = Cell_Value
END FUNCTION

' --------------------------------------------------------------------
' Get_Level : Classe un element : Exigence, Test, Fonctionnel, Application, Technique ou Autre.
'   Type        : FUNCTION
'   Parametres  : Element_Type, Stereotype_Name, Full_Stereotype
'   Retour      : valeur affectee a Get_Level
'   Globales    : aucune modification
'   Appelle     : aucun
'   Appele par  : Process_Element, Load_Element
' --------------------------------------------------------------------
FUNCTION Get_Level(BYVAL Element_Type, BYVAL Stereotype_Name, BYVAL Full_Stereotype)
    DIM Lookup_Key
    Lookup_Key = LCASE(Full_Stereotype)
    Get_Level = "Autre"
    IF Element_Type = "Requirement" OR INSTR(Lookup_Key, "_requirement") > 0 OR INSTR(Lookup_Key, "_goal") > 0 THEN
        Get_Level = "Exigence"
    ELSEIF Element_Type = "Test" OR LCASE(Stereotype_Name) = "testcase" THEN
        Get_Level = "Test"
    ELSEIF INSTR(Lookup_Key, "_business") > 0 OR Element_Type = "UseCase" _
           OR Element_Type = "Actor" OR Element_Type = "Activity" THEN
        Get_Level = "Fonctionnel"
    ELSEIF INSTR(Lookup_Key, "_application") > 0 OR INSTR(Lookup_Key, "_dataobject") > 0 _
           OR Element_Type = "Component" THEN
        Get_Level = "Application"
    ELSEIF INSTR(Lookup_Key, "_technology") > 0 OR INSTR(Lookup_Key, "_node") > 0 OR INSTR(Lookup_Key, "_device") > 0 _
           OR INSTR(Lookup_Key, "_systemsoftware") > 0 OR INSTR(Lookup_Key, "_artifact") > 0 _
           OR Element_Type = "Class" OR Element_Type = "Interface" OR Element_Type = "Node" _
           OR Element_Type = "Device" OR Element_Type = "Artifact" THEN
        Get_Level = "Technique"
    END IF
END FUNCTION

' =====================================================================
'  DIAGRAMMES -> PNG
' =====================================================================

' --------------------------------------------------------------------
' Get_Diagram_Category : Classe un diagramme : UML, ArchiMate ou Autre.
'   Type        : FUNCTION
'   Parametres  : Diagram_Item
'   Retour      : valeur affectee a Get_Diagram_Category
'   Globales    : aucune modification
'   Appelle     : aucun
'   Appele par  : Process_Diagram
' --------------------------------------------------------------------
FUNCTION Get_Diagram_Category(BYVAL Diagram_Item)
    DIM Diagram_Signature
    Diagram_Signature = Diagram_Item.MetaType & " " & Diagram_Item.StyleEx
    IF INSTR(1, Diagram_Signature, "ArchiMate", VBTEXTCOMPARE) > 0 THEN
        Get_Diagram_Category = "ArchiMate"
        EXIT FUNCTION
    END IF
    SELECT CASE Diagram_Item.Type
        CASE "Logical", "Use Case", "Activity", "Sequence", "Component", "Deployment", _
             "Statechart", "Object", "Package", "CompositeStructure", "Collaboration", _
             "InteractionOverview", "Timing"
            Get_Diagram_Category = "UML"
        CASE ELSE
            Get_Diagram_Category = "Autre"
    END SELECT
END FUNCTION

' --------------------------------------------------------------------
' Process_Diagram : Exporte un diagramme en PNG et l'enregistre.
'   Type        : SUB
'   Parametres  : Diagram_Item, Parent_Path
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : Get_Diagram_Category, Get_Safe_File_Name, Add_Row, Write_Journal
'   Appele par  : Walk_Package, Process_Element
' --------------------------------------------------------------------
SUB Process_Diagram(BYVAL Diagram_Item, BYVAL Parent_Path)
    DIM Category, Png_File, Is_Exported, Error_Number, Error_Text

    Category = Get_Diagram_Category(Diagram_Item)
    Png_File = Png_Dir & "\D" & Diagram_Item.DiagramID & "_" & _
                  Get_Safe_File_Name(Diagram_Item.Name) & ".png"
    IF Fso.FileExists(Png_File) THEN Fso.DeleteFile Png_File, TRUE

    Is_Exported = FALSE
    ON ERROR RESUME NEXT
    Is_Exported = Project_Interface.PutDiagramImageToFile(Project_Interface.GUIDtoXML(Diagram_Item.DiagramGUID), Png_File, 1)
    Error_Number = ERR.NUMBER
    Error_Text = ERR.DESCRIPTION
    ERR.CLEAR
    Repository.CloseDiagram Diagram_Item.DiagramID
    ON ERROR GOTO 0

    IF Error_Number <> 0 OR NOT Fso.FileExists(Png_File) THEN
        Write_Journal "WARN", "&Eacute;chec de l'export PNG", Parent_Path & "/" & Diagram_Item.Name & " " & Error_Text
        Png_File = ""
    ELSE
        Picture_List.Add Picture_List.Count, _
            ARRAY(Parent_Path & "/" & Diagram_Item.Name, Category, Png_File)
        Write_Journal "DEBUG", "PNG export&eacute;", Png_File
    END IF

    Add_Row Table_Diagrams, ARRAY(Diagram_Item.DiagramGUID, Diagram_Item.Name, _
        Category, Diagram_Item.Type, Parent_Path, Png_File)
END SUB

' --------------------------------------------------------------------
' Get_Safe_File_Name : Remplace les caracteres interdits dans un nom de fichier (60 caracteres au plus).
'   Type        : FUNCTION
'   Parametres  : Source_Text
'   Retour      : valeur affectee a Get_Safe_File_Name
'   Globales    : aucune modification
'   Appelle     : aucun
'   Appele par  : Process_Diagram
' --------------------------------------------------------------------
FUNCTION Get_Safe_File_Name(BYVAL Source_Text)
    DIM Forbidden_Char, Result_Text
    Result_Text = Source_Text & ""
    FOR EACH Forbidden_Char IN ARRAY("\", "/", ":", "*", "?", """", "<", ">", "|", VBCR, VBLF, VBTAB)
        Result_Text = REPLACE(Result_Text, Forbidden_Char, "_")
    NEXT
    Get_Safe_File_Name = LEFT(Result_Text, 60)
END FUNCTION

' =====================================================================
'  CONNECTEURS ET TRACABILITE
' =====================================================================

' --------------------------------------------------------------------
' Load_Element : Ajoute a l'index un element non encore parcouru ; False s'il n'existe pas.
'   Type        : FUNCTION
'   Parametres  : Element_Id
'   Retour      : valeur affectee a Load_Element
'   Globales    : aucune modification
'   Appelle     : Get_Level
'   Appele par  : Resolve_Connectors
' --------------------------------------------------------------------
FUNCTION Load_Element(BYVAL Element_Id)
    DIM Element, Level_Value
    Load_Element = Element_Index.Exists(Element_Id)
    IF Load_Element OR Element_Id = "0" THEN EXIT FUNCTION
    SET Element = NOTHING
    ON ERROR RESUME NEXT
    SET Element = Repository.GetElementByID(CLNG(Element_Id))
    ERR.CLEAR
    ON ERROR GOTO 0
    IF Element IS NOTHING THEN EXIT FUNCTION
    Level_Value = Get_Level(Element.Type, Element.Stereotype & "", Element.FQStereotype & "")
    Element_Index(Element_Id) = ARRAY(Element.Name, Element.Type, _
        Element.Stereotype & "", Level_Value, Element.Name)
    Load_Element = TRUE
END FUNCTION

' --------------------------------------------------------------------
' Is_Trace_Link : Vrai si le lien compte pour la tracabilite. La source realise, verifie ou sert la cible.
'   Type        : FUNCTION
'   Parametres  : Link_Type, Stereotype_Name
'   Retour      : valeur affectee a Is_Trace_Link
'   Globales    : aucune modification
'   Appelle     : aucun
'   Appele par  : Resolve_Connectors
' --------------------------------------------------------------------
FUNCTION Is_Trace_Link(BYVAL Link_Type, BYVAL Stereotype_Name)
    DIM Lookup_Key, Separator_Position
    Lookup_Key = LCASE(Stereotype_Name)
    ' Retire les prefixes "Profil::" et "ArchiMate_"
    Separator_Position = INSTRREV(Lookup_Key, "::")
    IF Separator_Position > 0 THEN Lookup_Key = MID(Lookup_Key, Separator_Position + 2)
    Lookup_Key = "|" & REPLACE(Lookup_Key, "archimate_", "") & "|"
    Is_Trace_Link = FALSE
    IF Link_Type = "Realisation" OR Link_Type = "Realization" THEN Is_Trace_Link = TRUE
    IF INSTR("|trace|satisfy|verify|refine|derivereqt|realize|realization|serving|assignment|", Lookup_Key) > 0 THEN
        Is_Trace_Link = TRUE
    END IF
END FUNCTION

' --------------------------------------------------------------------
' Resolve_Connectors : Construit la table des connecteurs, les liens de tracabilite et l'index amont.
'   Type        : SUB
'   Parametres  : aucun
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : Load_Element, Is_Trace_Link, Add_Row, Write_Journal
'   Appele par  : Run_Main
' --------------------------------------------------------------------
SUB Resolve_Connectors()
    DIM Lookup_Key, Item_Info, Source_Item, Target_Item, Relation_Name
    FOR EACH Lookup_Key IN Connector_Index.Keys
        Item_Info = Connector_Index(Lookup_Key)
        IF Load_Element(Item_Info(4)) AND Load_Element(Item_Info(5)) THEN
            Source_Item = Element_Index(Item_Info(4))
            Target_Item = Element_Index(Item_Info(5))
            Add_Row Table_Connectors, ARRAY(Item_Info(0), Item_Info(1), Item_Info(2), Item_Info(3), _
                Source_Item(4), Target_Item(4), Item_Info(6), Item_Info(7))
            IF Is_Trace_Link(Item_Info(1), Item_Info(2)) THEN
                Relation_Name = Item_Info(2)
                IF Relation_Name = "" THEN Relation_Name = Item_Info(1)
                Add_Row Table_Links, ARRAY(Source_Item(4), Source_Item(3), Relation_Name, Target_Item(4), Target_Item(3))
                IF NOT Upstream_Index.Exists(Item_Info(5)) THEN
                    Upstream_Index.Add Item_Info(5), CREATEOBJECT("Scripting.Dictionary")
                END IF
                Upstream_Index(Item_Info(5)).Item(Item_Info(4)) = TRUE
            ELSEIF Item_Info(1) = "Association" AND ((Source_Item(1) = "Actor" AND Target_Item(1) = "UseCase") _
                    OR (Source_Item(1) = "UseCase" AND Target_Item(1) = "Actor")) THEN
                Write_Journal "INFO", "Association acteur", "attendue, hors tra&ccedil;abilit&eacute; ; " & _
                    Source_Item(4) & " -> " & Target_Item(4)
            ELSE
                Write_Journal "WARN", "Lien hors tra&ccedil;abilit&eacute;", "id=" & Item_Info(0) & " ; type=" & Item_Info(1) & _
                    " ; st&eacute;r&eacute;otype=" & Item_Info(2) & " ; " & Source_Item(4) & " -> " & Target_Item(4) & _
                    ""
            END IF
        ELSE
            Write_Journal "WARN", "Connecteur orphelin ignor&eacute;", Item_Info(0)
        END IF
    NEXT
    Write_Journal "INFO", "Connecteurs", "nombre=" & Table_Connectors.Count - 1 & " ; liens de tra&ccedil;abilit&eacute;=" & Table_Links.Count - 1
END SUB

' --------------------------------------------------------------------
' Build_Coverage :
'   Parcours en largeur, protege contre les cycles, qui calcule la couverture de
'   chaque exigence.
'   Type        : SUB
'   Parametres  : aucun
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : Add_Row, Write_Journal
'   Appele par  : Run_Main
' --------------------------------------------------------------------
SUB Build_Coverage()
    DIM Requirement_Id, Queue_Items, Visited_Ids, Queue_Rank, Current_Id, Source_Id, Item_Info
    DIM Totals_By_Level, Status_Label, Level_Name, Total_Count, Covered_Count

    Total_Count = 0
    Covered_Count = 0
    FOR EACH Requirement_Id IN Element_Index.Keys
        IF Element_Index(Requirement_Id)(3) = "Exigence" THEN
            SET Totals_By_Level = CREATEOBJECT("Scripting.Dictionary")
            FOR EACH Level_Name IN ARRAY("Fonctionnel", "Application", "Technique", "Test")
                Totals_By_Level(Level_Name) = ""
            NEXT
            SET Visited_Ids = CREATEOBJECT("Scripting.Dictionary")
            SET Queue_Items = CREATEOBJECT("Scripting.Dictionary")
            Visited_Ids(Requirement_Id) = TRUE
            Queue_Items.Add 0, Requirement_Id
            Queue_Rank = 0
            DO WHILE Queue_Rank < Queue_Items.Count
                Current_Id = Queue_Items(Queue_Rank)
                IF Upstream_Index.Exists(Current_Id) THEN
                    FOR EACH Source_Id IN Upstream_Index(Current_Id).Keys
                        IF NOT Visited_Ids.Exists(Source_Id) THEN
                            Visited_Ids(Source_Id) = TRUE
                            Queue_Items.Add Queue_Items.Count, Source_Id
                            Item_Info = Element_Index(Source_Id)
                            IF Totals_By_Level.Exists(Item_Info(3)) THEN
                                IF Totals_By_Level(Item_Info(3)) <> "" THEN Totals_By_Level(Item_Info(3)) = Totals_By_Level(Item_Info(3)) & ", "
                                Totals_By_Level(Item_Info(3)) = Totals_By_Level(Item_Info(3)) & Item_Info(0)
                            END IF
                        END IF
                    NEXT
                END IF
                Queue_Rank = Queue_Rank + 1
            LOOP

            Total_Count = Total_Count + 1
            IF Totals_By_Level("Application") = "" AND Totals_By_Level("Technique") = "" THEN
                Status_Label = "NON COUVERTE"
                IF Totals_By_Level("Fonctionnel") <> "" THEN Status_Label = "PARTIELLE"
            ELSE
                Status_Label = "COUVERTE"
                Covered_Count = Covered_Count + 1
                IF Totals_By_Level("Test") = "" THEN Status_Label = "COUVERTE SANS TEST"
            END IF
            IF Status_Label = "NON COUVERTE" OR Status_Label = "PARTIELLE" THEN
                Write_Journal "WARN", "Exigence non couverte", "id=" & Requirement_Id & " ; " & _
                    Element_Index(Requirement_Id)(4) & " ; statut=" & Status_Label & _
                    ""
            END IF
            Add_Row Table_Coverage, ARRAY(Element_Index(Requirement_Id)(4), _
                Totals_By_Level("Fonctionnel"), Totals_By_Level("Application"), Totals_By_Level("Technique"), Totals_By_Level("Test"), Status_Label)
        END IF
    NEXT

    IF Total_Count = 0 THEN
        Write_Journal "WARN", "Aucune exigence trouv&eacute;e", "la matrice de couverture est vide"
    ELSE
        DIM Coverage_Level
        Coverage_Level = "INFO"
        IF Covered_Count < Total_Count THEN Coverage_Level = "WARN"
        Write_Journal Coverage_Level, "Couverture", Covered_Count & "/" & Total_Count & " exigences"
    END IF
END SUB

' =====================================================================
'  TABLES ET CSV (UTF-8 avec BOM, separateur ;)
' =====================================================================

' --------------------------------------------------------------------
' New_Table : Cree une table en memoire ; la ligne 0 contient l'en-tete.
'   Type        : FUNCTION
'   Parametres  : Header_Line
'   Retour      : valeur affectee a New_Table
'   Globales    : aucune modification
'   Appelle     : aucun
'   Appele par  : Initialize_Tables
' --------------------------------------------------------------------
FUNCTION New_Table(BYVAL Header_Line)
    DIM Table
    SET Table = CREATEOBJECT("Scripting.Dictionary")
    Table.Add 0, SPLIT(Header_Line, ";")
    SET New_Table = Table
END FUNCTION

' --------------------------------------------------------------------
' To_Single_Line : Retire retours a la ligne et tabulations d'une valeur.
'   Type        : FUNCTION
'   Parametres  : Cell_Value
'   Retour      : valeur affectee a To_Single_Line
'   Globales    : aucune modification
'   Appelle     : aucun
'   Appele par  : Add_Row
' --------------------------------------------------------------------
FUNCTION To_Single_Line(BYVAL Cell_Value)
    DIM Result_Text
    Result_Text = Cell_Value & ""
    Result_Text = REPLACE(Result_Text, VBCR, " ")
    Result_Text = REPLACE(Result_Text, VBLF, " ")
    Result_Text = REPLACE(Result_Text, VBTAB, " ")
    To_Single_Line = Result_Text
END FUNCTION

' --------------------------------------------------------------------
' Add_Row : Ajoute une ligne nettoyee a une table.
'   Type        : SUB
'   Parametres  : Table, Cell_Values
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : To_Single_Line
'   Appele par  : Walk_Package, Process_Element, Process_Diagram,
'                 Resolve_Connectors, Build_Coverage
' --------------------------------------------------------------------
SUB Add_Row(BYVAL Table, BYVAL Cell_Values)
    DIM Row_Index
    FOR Row_Index = 0 TO UBOUND(Cell_Values)
        Cell_Values(Row_Index) = To_Single_Line(Cell_Values(Row_Index))
    NEXT
    Table.Add Table.Count, Cell_Values
END SUB

' --------------------------------------------------------------------
' Write_Csv : Ecrit une table en CSV UTF-8, separateur point-virgule, formules neutralisees.
'   Type        : SUB
'   Parametres  : Table, File_Name
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : aucun
'   Appele par  : Write_All_Csv
' --------------------------------------------------------------------
SUB Write_Csv(BYVAL Table, BYVAL File_Name)
    DIM Stream, Row_Index, Field_Index, Fields, Cell_Value
    SET Stream = CREATEOBJECT("ADODB.Stream")
    Stream.Type = 2
    Stream.Charset = "utf-8"
    Stream.Open
    FOR Row_Index = 0 TO Table.Count - 1
        Fields = Table(Row_Index)
        FOR Field_Index = 0 TO UBOUND(Fields)
            Cell_Value = Fields(Field_Index)
            ' Neutralise les formules Excel injectees depuis le modele
            IF Cell_Value <> "" THEN
                IF INSTR("=+-@", LEFT(Cell_Value, 1)) > 0 THEN Cell_Value = "'" & Cell_Value
            END IF
            Fields(Field_Index) = """" & REPLACE(Cell_Value, """", """""") & """"
        NEXT
        Stream.WriteText JOIN(Fields, ";"), 1
    NEXT
    Stream.SaveToFile Doc_Run_Dir & "\" & File_Name, 2
    Stream.Close
END SUB

' --------------------------------------------------------------------
' Write_All_Csv : Ecrit les huit fichiers CSV.
'   Type        : SUB
'   Parametres  : aucun
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : Write_Csv, Write_Journal
'   Appele par  : Run_Main
' --------------------------------------------------------------------
SUB Write_All_Csv()
    Write_Csv Table_Packages, "Packages.csv"
    Write_Csv Table_Diagrams, "Diagrammes.csv"
    Write_Csv Table_Elements, "Elements.csv"
    Write_Csv Table_Attributes, "Attributs.csv"
    Write_Csv Table_Operations, "Operations.csv"
    Write_Csv Table_Connectors, "Connecteurs.csv"
    Write_Csv Table_Links, "Matrice_Liens.csv"
    Write_Csv Table_Coverage, "Matrice_Tracabilite.csv"
    Write_Journal "INFO", "CSV &eacute;crits", ""
END SUB

' =====================================================================
'  RAPPORTS EA A PARTIR DES TEMPLATES
' =====================================================================

' --------------------------------------------------------------------
' Generate_Ea_Reports : Genere les rapports fonctionnel et technique a partir des templates EA.
'   Type        : SUB
'   Parametres  : aucun
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : Generate_Family
'   Appele par  : Run_Main
' --------------------------------------------------------------------
SUB Generate_Ea_Reports()
    Generate_Family "Fonctionnel", Tpl_Functional, Pkg_Functional, Functional_Parts
    Generate_Family "Technique", Tpl_Technical, Pkg_Technical, Technical_Parts
END SUB

' --------------------------------------------------------------------
' Generate_Family : Genere les parties d'une famille : package indique (nom ou GUID),
'                   sinon toutes les vues si /Allow_Full_Model.
'   Type        : SUB
'   Parametres  : Family_Name, Template_Name, Root_Guid, Report_Parts
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : Abort_Run, Find_Package, Generate_Part, Write_Journal
'   Appele par  : Generate_Ea_Reports
' --------------------------------------------------------------------
SUB Generate_Family(BYVAL Family_Name, BYVAL Template_Name, BYVAL Root_Guid, BYVAL Report_Parts)
    DIM Root_Package, View_Package, Package_Item
    IF Root_Guid <> "" THEN
        SET Package_Item = NOTHING
        IF LEFT(Root_Guid, 1) = "{" THEN
            ON ERROR RESUME NEXT
            SET Package_Item = Repository.GetPackageByGuid(Root_Guid)
            ERR.CLEAR
            ON ERROR GOTO 0
        ELSE
            SET Package_Item = Find_Package(Repository.Models, Root_Guid)
        END IF
        IF Package_Item IS NOTHING THEN Abort_Run Rc_Invalid_Parameter, "Package introuvable : " & Root_Guid
        Generate_Part Family_Name, Template_Name, Package_Item.PackageGUID, Report_Parts
    ELSE
        Write_Journal "INFO", "Toutes les vues document&eacute;es", Family_Name & " : mod&egrave;le complet autoris&eacute;"
        FOR EACH Root_Package IN Repository.Models
            FOR EACH View_Package IN Root_Package.Packages
                Generate_Part Family_Name, Template_Name, View_Package.PackageGUID, Report_Parts
            NEXT
        NEXT
    END IF
    IF Report_Parts.Count = 0 THEN
        Abort_Run Rc_Ea_Report, "Aucun document produit avec le template '" & Template_Name & "'"
    END IF
END SUB

' --------------------------------------------------------------------
' Find_Package : Recherche en profondeur le premier paquetage portant ce nom.
'   Type        : FUNCTION
'   Parametres  : Package_List, Package_Name
'   Retour      : paquetage trouve, sinon Nothing
'   Globales    : aucune modification
'   Appelle     : aucun
'   Appele par  : Generate_Family
' --------------------------------------------------------------------
FUNCTION Find_Package(BYVAL Package_List, BYVAL Package_Name)
    DIM Candidate, Found_Item
    SET Find_Package = NOTHING
    FOR EACH Candidate IN Package_List
        IF STRCOMP(Candidate.Name, Package_Name, VBTEXTCOMPARE) = 0 THEN
            SET Find_Package = Candidate
            EXIT FUNCTION
        END IF
        SET Found_Item = Find_Package(Candidate.Packages, Package_Name)
        IF NOT Found_Item IS NOTHING THEN
            SET Find_Package = Found_Item
            EXIT FUNCTION
        END IF
    NEXT
END FUNCTION

' --------------------------------------------------------------------
' Generate_Part : Genere un rapport RTF pour un package.
'   Type        : SUB
'   Parametres  : Family_Name, Template_Name, Package_Guid, Report_Parts
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : Write_Journal
'   Appele par  : Generate_Family
' --------------------------------------------------------------------
SUB Generate_Part(BYVAL Family_Name, BYVAL Template_Name, BYVAL Package_Guid, BYVAL Report_Parts)
    DIM Report_File, Error_Text
    ' RTF : la sortie DOCX de RunReport echoue avec une boite bloquante sous EA 15.2.
    ' Word insere le RTF et le document final reste en DOCX.
    Report_File = Parts_Dir & "\" & Family_Name & "_" & (Report_Parts.Count + 1) & ".rtf"
    IF Fso.FileExists(Report_File) THEN Fso.DeleteFile Report_File, TRUE
    Error_Text = ""

    ON ERROR RESUME NEXT
    Project_Interface.RunReport Project_Interface.GUIDtoXML(Package_Guid), Template_Name, Report_File
    IF NOT Fso.FileExists(Report_File) THEN
        ERR.CLEAR
        Project_Interface.RunReport Package_Guid, Template_Name, Report_File
    END IF
    IF ERR.NUMBER <> 0 THEN Error_Text = ERR.NUMBER & " " & ERR.DESCRIPTION
    ON ERROR GOTO 0

    IF Fso.FileExists(Report_File) THEN
        IF Fso.GetFile(Report_File).Size > 0 THEN
            Report_Parts.Add Report_Parts.Count, Report_File
            Write_Journal "INFO", "Rapport EA g&eacute;n&eacute;r&eacute;", Report_File
            EXIT SUB
        END IF
    END IF
    Write_Journal "WARN", "RunReport sans r&eacute;sultat", Package_Guid & " " & Error_Text
END SUB

' =====================================================================
'  ASSEMBLAGE WORD
' =====================================================================

' --------------------------------------------------------------------
' Get_Document_End : Retourne la position d'insertion a la fin du document Word.
'   Type        : FUNCTION
'   Parametres  : aucun
'   Retour      : valeur affectee a Get_Document_End
'   Globales    : aucune modification
'   Appelle     : aucun
'   Appele par  : Add_Paragraph, Add_Break, Insert_Parts, Insert_Table,
'                 Insert_Pictures, Build_Word_Document
' --------------------------------------------------------------------
FUNCTION Get_Document_End()
    DIM Word_Range
    SET Word_Range = Final_Doc.Content
    Word_Range.Collapse Wd_Collapse_End
    SET Get_Document_End = Word_Range
END FUNCTION

' --------------------------------------------------------------------
' Add_Paragraph : Ajoute un paragraphe avec un style Word.
'   Type        : SUB
'   Parametres  : Source_Text, Word_Style
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : Get_Document_End, Decode_Accents
'   Appele par  : Insert_Table, Insert_Pictures, Build_Word_Document
' --------------------------------------------------------------------
SUB Add_Paragraph(BYVAL Source_Text, BYVAL Word_Style)
    DIM Word_Range
    SET Word_Range = Get_Document_End()
    Word_Range.Text = Decode_Accents(Source_Text)
    Word_Range.Style = Word_Style
    Word_Range.InsertParagraphAfter
END SUB

' --------------------------------------------------------------------
' Add_Break : Ajoute un saut de page ou de section.
'   Type        : SUB
'   Parametres  : Break_Type
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : Get_Document_End
'   Appele par  : Build_Word_Document
' --------------------------------------------------------------------
SUB Add_Break(BYVAL Break_Type)
    DIM Word_Range
    SET Word_Range = Get_Document_End()
    Word_Range.InsertBreak Break_Type
END SUB

' --------------------------------------------------------------------
' Set_Last_Section_Orientation : Change l'orientation de la derniere section.
'   Type        : SUB
'   Parametres  : Page_Orientation
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : aucun
'   Appele par  : Build_Word_Document
' --------------------------------------------------------------------
SUB Set_Last_Section_Orientation(BYVAL Page_Orientation)
    Final_Doc.Sections(Final_Doc.Sections.Count).PageSetup.Orientation = Page_Orientation
END SUB

' --------------------------------------------------------------------
' Insert_Parts : Insere dans Word les rapports generes par EA.
'   Type        : SUB
'   Parametres  : Report_Parts
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : Get_Document_End, Write_Journal
'   Appele par  : Build_Word_Document
' --------------------------------------------------------------------
SUB Insert_Parts(BYVAL Report_Parts)
    DIM Row_Index, Word_Range
    FOR Row_Index = 0 TO Report_Parts.Count - 1
        SET Word_Range = Get_Document_End()
        Write_Journal "INFO", "Rapport ins&eacute;r&eacute; dans Word", Report_Parts(Row_Index)
        ' 3e argument False : aucune demande de confirmation de conversion
        Word_Range.InsertFile Report_Parts(Row_Index), "", FALSE
        Final_Doc.Content.InsertParagraphAfter
    NEXT
END SUB

' --------------------------------------------------------------------
' Insert_Table : Insere une table de donnees sous forme de tableau Word.
'   Type        : SUB
'   Parametres  : Table
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : Get_Document_End, Add_Paragraph
'   Appele par  : Build_Word_Document
' --------------------------------------------------------------------
SUB Insert_Table(BYVAL Table)
    DIM Text_Rows(), Row_Index, Word_Range, Word_Table, Column_Count
    IF Table.Count = 1 THEN
        Add_Paragraph "Aucune donn&eacute;e.", Wd_Style_Normal
        EXIT SUB
    END IF
    REDIM Text_Rows(Table.Count - 1)
    FOR Row_Index = 0 TO Table.Count - 1
        Text_Rows(Row_Index) = JOIN(Table(Row_Index), VBTAB)
    NEXT
    Column_Count = UBOUND(Table(0)) + 1
    SET Word_Range = Get_Document_End()
    Word_Range.Text = JOIN(Text_Rows, VBCR)
    Word_Range.Style = Wd_Style_Normal
    Word_Range.Font.Size = 8
    SET Word_Table = Word_Range.ConvertToTable(Wd_Separate_By_Tabs, Table.Count, Column_Count)
    Word_Table.Borders.Enable = TRUE
    Word_Table.Rows(1).HeadingFormat = TRUE
    Word_Table.Rows(1).Range.Font.Bold = TRUE
    Word_Table.Rows(1).Shading.BackgroundPatternColor = 14277081
    Final_Doc.Content.InsertParagraphAfter
END SUB

' --------------------------------------------------------------------
' Insert_Pictures : Insere les diagrammes PNG ajustes a la page.
'   Type        : SUB
'   Parametres  : aucun
'   Retour      : aucun
'   Globales    : aucune modification
'   Appelle     : Get_Document_End, Add_Paragraph
'   Appele par  : Build_Word_Document
' --------------------------------------------------------------------
SUB Insert_Pictures()
    DIM Row_Index, Item_Info, Word_Range, Picture, Max_Width, Max_Height, Scale_Ratio
    FOR Row_Index = 0 TO Picture_List.Count - 1
        Item_Info = Picture_List(Row_Index)
        Add_Paragraph Item_Info(1) & " - " & Item_Info(0), Wd_Style_Heading_2
        SET Word_Range = Get_Document_End()
        Word_Range.Style = Wd_Style_Normal
        SET Picture = Final_Doc.InlineShapes.AddPicture(Item_Info(2), FALSE, TRUE, Word_Range)
        WITH Final_Doc.Sections(Final_Doc.Sections.Count).PageSetup
            Max_Width = .PageWidth - .LeftMargin - .RightMargin
            Max_Height = .PageHeight - .TopMargin - .BottomMargin - 60
        END WITH
        Scale_Ratio = 1
        IF Picture.Width > Max_Width THEN Scale_Ratio = Max_Width / Picture.Width
        IF Picture.Height * Scale_Ratio > Max_Height THEN Scale_Ratio = Max_Height / Picture.Height
        Picture.LockAspectRatio = TRUE
        IF Scale_Ratio < 1 THEN Picture.Width = Picture.Width * Scale_Ratio
        Final_Doc.Content.InsertParagraphAfter
    NEXT
END SUB

' --------------------------------------------------------------------
' Build_Word_Document : Assemble le document final : sommaire, specifications, matrices et diagrammes.
'   Type        : SUB
'   Parametres  : aucun
'   Retour      : aucun
'   Globales    : Final_Doc, Word_App
'   Appelle     : Abort_Run, Get_Document_End, Add_Paragraph, Add_Break,
'                 Set_Last_Section_Orientation, Insert_Parts, Insert_Table,
'                 Insert_Pictures, Write_Journal, Format_Date_Time
'   Appele par  : Run_Main
' --------------------------------------------------------------------
SUB Build_Word_Document()
    DIM Error_Number, Final_File, Word_Range

    Write_Journal "INFO", "Word d&eacute;marr&eacute;", ""
    ON ERROR RESUME NEXT
    SET Word_App = CREATEOBJECT("Word.Application")
    Error_Number = ERR.NUMBER
    ON ERROR GOTO 0
    IF Error_Number <> 0 THEN
        SET Word_App = NOTHING
        Abort_Run Rc_Word_Unavailable, "Microsoft Word indisponible. Parties EA conserv&eacute;es."
    END IF
    Word_App.Visible = Debug_Mode   ' visible avec /DEBUG pour voir un eventuel blocage
    Word_App.DisplayAlerts = 0

    IF Dotx <> "" THEN
        SET Final_Doc = Word_App.Documents.Add(Dotx)
    ELSE
        SET Final_Doc = Word_App.Documents.Add()
    END IF

    Add_Paragraph "Dossier de sp&eacute;cifications - " & Fso.GetBaseName(Model_File), Wd_Style_Title
    Add_Paragraph "G&eacute;n&eacute;r&eacute; le " & Format_Date_Time(), Wd_Style_Normal
    Add_Break Wd_Page_Break

    SET Word_Range = Get_Document_End()
    Final_Doc.TablesOfContents.Add Word_Range, TRUE, 1, 3
    Final_Doc.Content.InsertParagraphAfter
    Add_Break Wd_Page_Break

    Add_Paragraph "Sp&eacute;cification fonctionnelle", Wd_Style_Heading_1
    Insert_Parts Functional_Parts
    Add_Break Wd_Page_Break

    Add_Paragraph "Sp&eacute;cification technique", Wd_Style_Heading_1
    Insert_Parts Technical_Parts

    Add_Break Wd_Section_Break
    Set_Last_Section_Orientation Wd_Landscape
    Add_Paragraph "Matrice de tra&ccedil;abilit&eacute;", Wd_Style_Heading_1
    Add_Paragraph "Couverture des exigences", Wd_Style_Heading_2
    Write_Journal "INFO", "Matrices Word", ""
    Insert_Table Table_Coverage
    Add_Paragraph "Liens de tra&ccedil;abilit&eacute;", Wd_Style_Heading_2
    Insert_Table Table_Links

    Add_Break Wd_Section_Break
    Set_Last_Section_Orientation Wd_Portrait
    Add_Paragraph "Annexe - Diagrammes", Wd_Style_Heading_1
    Write_Journal "INFO", "Insertion des diagrammes dans Word", ""
    Insert_Pictures

    Write_Journal "INFO", "Table des mati&egrave;res et enregistrement", ""
    Final_Doc.TablesOfContents(1).Update
    Final_File = Doc_Run_Dir & "\Dossier_" & Fso.GetBaseName(Model_File) & ".docx"
    Final_Doc.SaveAs2 Final_File, Wd_Format_Docx
    Write_Journal "INFO", "Document final", Final_File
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
'   Appele par  : Read_Parameters, Resolve_Journal_File, Write_Journal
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
'   Appele par  : Prepare_Output, Append_Line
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
'   Appele par  : Check_Step, Abort_Run, Finish_Run, Prepare_Output, Open_Model,
'                 Extract_Model, Process_Package_Safely, Walk_Package,
'                 Process_Diagram, Resolve_Connectors, Build_Coverage,
'                 Write_All_Csv, Generate_Family, Generate_Part, Insert_Parts,
'                 Build_Word_Document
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
'   Appele par  : Build_Word_Document, Resolve_Journal_File, Write_Journal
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
