' ============================================================================
' BANNIERE   : Generate_Catalog_eBibliotheque.vbs
' PROJET     : eBibliotheque - Servicegiciel Inc
' AUTEUR     : Sylvose Allogo - sylvose.allogo@yahoo.com
' DATE       : 2026-12-19_23-00-00
' VERSION    : 1.0
' ----------------------------------------------------------------------------
' FONCTIONNALITES
'   Extraction automatique du catalogue Markdown des sous-routines Batch :
'     - Lit les blocs REM :Label d'un script Batch (UTF-8), suites comprises
'     - Genere le tableau des etapes dans l'ordre du dispatcher :Run_All_Steps
'     - Catalogue complet : Role, Parametres, Ecrit, Appelle, Appele par
'     - Ecrit un fichier Markdown UTF-8
' ----------------------------------------------------------------------------
' OPTIONS EN LIGNE DE COMMANDE (CSCRIPT //NoLogo)
'   /Source:"C:\p\eBibliotheque.bat"   obligatoire : script source Batch
'   /Out:"C:\p\Catalog.md"             obligatoire : fichier Markdown cible
'   /Version:"1.0"                     facultatif  : version affichee
' ----------------------------------------------------------------------------
' CODES DE RETOUR
'   0 : succes    1 : parametre ou source invalide    2 : extraction/ecriture
' ----------------------------------------------------------------------------
' JOURNAUX
'   Severites : [INFO] [WARN] [ERROR] [DEBUG]
' ----------------------------------------------------------------------------
' CONVENTION
'   IDENTIFIANTS EN Pascal_Snake_Case - OPTION EXPLICIT - FINS DE LIGNE CRLF
' ============================================================================
OPTION EXPLICIT

CONST Rc_Success           = 0
CONST Rc_Invalid_Parameter = 1
CONST Rc_Extraction        = 2
CONST Ad_Type_Text         = 2
CONST Ad_Save_Overwrite    = 2

DIM Fso, Source_File, Catalog_File, Script_Version
DIM Entry_List      ' Label -> Dictionary(champ -> texte)
DIM Step_List       ' rang -> Label

SET Fso = CREATEOBJECT("Scripting.FileSystemObject")
SET Entry_List = CREATEOBJECT("Scripting.Dictionary")
SET Step_List = CREATEOBJECT("Scripting.Dictionary")

CALL Run_Main

' --------------------------------------------------------------------
' Run_Main : Valide les options, extrait, ecrit et fixe le code retour.
'   Type        : SUB
'   Parametres  : aucun
'   Appelle     : Get_Option, Stop_Run, Read_Source, Write_Catalog
'   Appele par  : Programme principal
' --------------------------------------------------------------------
SUB Run_Main()
    Source_File = Get_Option("Source")
    Catalog_File = Get_Option("Out")
    Script_Version = Get_Option("Version")
    IF Source_File = "" OR Catalog_File = "" THEN Stop_Run Rc_Invalid_Parameter, "Obligatoires : /Source /Out"
    IF NOT Fso.FileExists(Source_File) THEN Stop_Run Rc_Invalid_Parameter, "Source introuvable : " & Source_File

    ON ERROR RESUME NEXT
    Read_Source
    IF ERR.NUMBER <> 0 THEN Stop_Run Rc_Extraction, "Lecture : " & ERR.DESCRIPTION
    ON ERROR GOTO 0
    IF Entry_List.Count = 0 OR Step_List.Count = 0 THEN Stop_Run Rc_Extraction, "Aucun bloc ou aucune etape trouve"

    ON ERROR RESUME NEXT
    Write_Catalog
    IF ERR.NUMBER <> 0 THEN Stop_Run Rc_Extraction, "Ecriture : " & ERR.DESCRIPTION
    ON ERROR GOTO 0

    WSCRIPT.ECHO "[INFO] Catalogue genere : " & Entry_List.Count & " sous-routines, " & Step_List.Count & " etapes"
    WSCRIPT.QUIT Rc_Success
END SUB

' --------------------------------------------------------------------
' Get_Option : Valeur d'une option /Nom:valeur, ou chaine vide.
'   Type        : FUNCTION
'   Parametres  : Option_Name
'   Appelle     : aucun
'   Appele par  : Run_Main
' --------------------------------------------------------------------
FUNCTION Get_Option(BYVAL Option_Name)
    Get_Option = ""
    IF WSCRIPT.ARGUMENTS.NAMED.EXISTS(Option_Name) THEN
        Get_Option = TRIM(WSCRIPT.ARGUMENTS.NAMED.ITEM(Option_Name) & "")
    END IF
END FUNCTION

' --------------------------------------------------------------------
' Stop_Run : Affiche l'erreur et quitte avec le code demande.
'   Type        : SUB
'   Parametres  : Return_Code, Message
'   Appelle     : aucun
'   Appele par  : Run_Main
' --------------------------------------------------------------------
SUB Stop_Run(BYVAL Return_Code, BYVAL Message)
    WSCRIPT.ECHO "[ERROR] " & Message
    WSCRIPT.QUIT Return_Code
END SUB

' --------------------------------------------------------------------
' Read_Source : Remplit Entry_List et Step_List a partir du script Batch.
'   Type        : SUB
'   Parametres  : aucun
'   Appelle     : aucun
'   Appele par  : Run_Main
' --------------------------------------------------------------------
SUB Read_Source()
    DIM Stream, Lines, Line_Text, Current_Entry, Field_Name, Body_Text, Colon_Position, In_Dispatcher
    SET Stream = CREATEOBJECT("ADODB.Stream")
    Stream.Type = Ad_Type_Text
    Stream.Charset = "utf-8"
    Stream.Open
    Stream.LoadFromFile Source_File
    Lines = SPLIT(REPLACE(Stream.ReadText, VBCR, ""), VBLF)
    Stream.Close

    SET Current_Entry = NOTHING
    Field_Name = ""
    In_Dispatcher = FALSE
    FOR EACH Line_Text IN Lines
        IF Line_Text = ":Run_All_Steps" THEN In_Dispatcher = TRUE
        IF In_Dispatcher THEN
            IF LEFT(TRIM(Line_Text), 11) = "CALL :Step_" THEN Step_List.Add Step_List.Count, MID(TRIM(Line_Text), 7)
            IF LEFT(TRIM(Line_Text), 7) = "EXIT /B" THEN In_Dispatcher = FALSE
        END IF

        IF LEFT(Line_Text, 5) = "REM :" THEN
            SET Current_Entry = CREATEOBJECT("Scripting.Dictionary")
            Field_Name = ""
            SET Entry_List(TRIM(MID(Line_Text, 6))) = Current_Entry
        ELSEIF LEFT(Line_Text, 3) <> "REM" OR LEFT(Line_Text, 7) = "REM ---" THEN
            SET Current_Entry = NOTHING
        ELSEIF NOT Current_Entry IS NOTHING THEN
            Body_Text = MID(Line_Text, 4)
            Colon_Position = INSTR(Body_Text, ":")
            IF LEFT(Body_Text, 3) = "   " AND MID(Body_Text, 4, 1) <> " " AND Colon_Position > 0 THEN
                Field_Name = TRIM(LEFT(Body_Text, Colon_Position - 1))
                Current_Entry(Field_Name) = TRIM(MID(Body_Text, Colon_Position + 1))
            ELSEIF Field_Name <> "" AND TRIM(Body_Text) <> "" THEN
                Current_Entry(Field_Name) = Current_Entry(Field_Name) & " " & TRIM(Body_Text)
            END IF
        END IF
    NEXT
END SUB

' --------------------------------------------------------------------
' Get_Field : Champ d'une sous-routine, protege pour un tableau Markdown.
'   Type        : FUNCTION
'   Parametres  : Label_Name, Field_Name
'   Appelle     : aucun
'   Appele par  : Write_Catalog
' --------------------------------------------------------------------
FUNCTION Get_Field(BYVAL Label_Name, BYVAL Field_Name)
    Get_Field = "-"
    IF NOT Entry_List.Exists(Label_Name) THEN EXIT FUNCTION
    IF Entry_List(Label_Name).Exists(Field_Name) THEN
        Get_Field = REPLACE(Entry_List(Label_Name)(Field_Name), "|", "\|")
    END IF
END FUNCTION

' --------------------------------------------------------------------
' Write_Catalog : Ecrit le Markdown UTF-8.
'   Type        : SUB
'   Parametres  : aucun
'   Appelle     : Get_Field
'   Appele par  : Run_Main
' --------------------------------------------------------------------
SUB Write_Catalog()
    DIM Stream, Rank, Label_Name
    SET Stream = CREATEOBJECT("ADODB.Stream")
    Stream.Type = Ad_Type_Text
    Stream.Charset = "utf-8"
    Stream.Open
    Stream.WriteText "# Catalogue des sous-routines", 1
    Stream.WriteText "", 1
    Stream.WriteText "Source : `" & Fso.GetFileName(Source_File) & "` - version " & Script_Version & " - " & NOW, 1
    Stream.WriteText "", 1
    Stream.WriteText "## 1. Etapes du pipeline", 1
    Stream.WriteText "", 1
    Stream.WriteText "| Etape | Sous-routine | Role |", 1
    Stream.WriteText "|:--|:--|:--|", 1
    FOR Rank = 0 TO Step_List.Count - 1
        Stream.WriteText "| " & (Rank + 1) & " | `:" & Step_List(Rank) & "` | " & Get_Field(Step_List(Rank), "Role") & " |", 1
    NEXT
    Stream.WriteText "", 1
    Stream.WriteText "## 2. Catalogue complet", 1
    Stream.WriteText "", 1
    Stream.WriteText "| Label | Role | Parametres | Ecrit | Appelle | Appele par |", 1
    Stream.WriteText "|:--|:--|:--|:--|:--|:--|", 1
    FOR EACH Label_Name IN Entry_List.Keys
        Stream.WriteText "| `:" & Label_Name & "` | " & Get_Field(Label_Name, "Role") & " | " & _
            Get_Field(Label_Name, "Parametres") & " | " & Get_Field(Label_Name, "Ecrit") & " | " & _
            Get_Field(Label_Name, "Appelle") & " | " & Get_Field(Label_Name, "Appele par") & " |", 1
    NEXT
    Stream.SaveToFile Catalog_File, Ad_Save_Overwrite
    Stream.Close
END SUB
