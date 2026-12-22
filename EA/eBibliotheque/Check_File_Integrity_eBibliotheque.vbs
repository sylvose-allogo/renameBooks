' ============================================================================
' BANNIERE   : Check_File_Integrity_eBibliotheque.vbs
' PROJET     : eBibliotheque - Servicegiciel Inc
' AUTEUR     : Sylvose Allogo - sylvose.allogo@yahoo.com
' DATE       : 2026-12-19_23-00-00
' VERSION    : 1.0
' ----------------------------------------------------------------------------
' DESCRIPTION
'   Phase N1 du controle d'integrite (etape 11 de eBibliotheque.bat). Un seul
'   processus CSCRIPT lit la liste des fichiers (/List), controle chacun d'eux
'   et ecrit seulement les anomalies dans /Out. Le .bat decide ensuite :
'   quarantaine pour BAD_HEADER, TRUNCATED et EMPTY ; fichier conserve avec
'   un [WARN] pour UNREADABLE et UNVERIFIABLE.
' ----------------------------------------------------------------------------
' FONCTIONNALITES
'   Controles N0 communs (tous les types) :
'     - extension : seuls .txt .pdf .mp4 .zip sont controles, les autres
'       fichiers sont comptes dans skipped sans anomalie
'     - chemin de /MaxPathLen caracteres ou plus : UNVERIFIABLE
'     - fichier introuvable, verrouille ou acces refuse : UNREADABLE
'     - taille nulle : EMPTY
'     - mode STRUCT et fichier plus grand que /MaxLoadMb : repli sur HEADER
'       pour ce fichier (compte dans head_only)
'   Controles par type :
'     - TXT : 64 premiers octets ; BOM UTF-16 (FF FE, FE FF) accepte sans
'             autre controle, BOM UTF-8 (EF BB BF) ignore ; octets de controle
'             0x00..0x08, 0x0B, 0x0C, 0x0E..0x1F et 0x7F = BAD_HEADER
'     - PDF : signature %PDF- et taille >= 8 (HEADER) ; en STRUCT %%EOF et
'             startxref dans les 1024 derniers octets, sinon TRUNCATED
'     - MP4 : signature ftyp aux octets 4 a 7 et taille >= 24 (HEADER) ; en
'             STRUCT parcours des atomes de 1er niveau (tailles 32 bits,
'             64 bits si taille = 1, jusqu'a la fin si taille = 0), presence
'             de moov et de mdat, atomes finissant exactement a la fin du
'             fichier, sinon TRUNCATED
'     - ZIP : signature PK 03 04 et taille >= 22 (HEADER) ; en STRUCT recherche
'             de l'EOCD PK 05 06 dans les 65557 derniers octets, repertoire
'             central (offset + taille) contenu dans le fichier, support ZIP64
'             (valeurs FFFFFFFF ou enregistrement PK 06 06), sinon TRUNCATED
'   Le fichier est charge en memoire par ADODB.Stream : utiliser le CSCRIPT
'   64 bits (Sysnative) pour les gros fichiers, plafond /MaxLoadMb (2047 max).
' ----------------------------------------------------------------------------
' OPTIONS EN LIGNE DE COMMANDE (CSCRIPT //NoLogo script.vbs /Option:valeur)
'   /List:"Files.lst"     obligatoire : un chemin complet par ligne
'   /Out:"Integrity.out"  obligatoire : fichier des anomalies (ecrase)
'   /Level:STRUCT         facultatif : STRUCT (defaut) ou HEADER (en-tete seul)
'   /MaxPathLen:259       facultatif : seuil de longueur de chemin (defaut 259,
'                         entier ; le .bat transmet toujours 259 = MAX_PATH-1)
'   /MaxLoadMb:700        facultatif : taille maxi chargee en STRUCT, 1 a 2047
'                         Mo (defaut 700 ; au-dela le fichier passe en HEADER)
'   /Charset:utf-8        facultatif : encodage de /List ET de /Out. Absent :
'                         encodage ANSI du systeme. Le .bat (page de codes
'                         65001) doit toujours passer utf-8 pour que les noms
'                         accentues survivent a l'aller-retour.
' ----------------------------------------------------------------------------
' SORTIE
'   Fichier /Out : une ligne par anomalie, fins de ligne CRLF, sans BOM
'     STATUT|TYPE|TAILLE|CHEMIN
'       STATUT = BAD_HEADER | TRUNCATED | EMPTY | UNREADABLE | UNVERIFIABLE
'       TYPE   = txt | pdf | mp4 | zip      TAILLE en octets (0 si inconnue)
'   Sortie standard : une ligne de bilan, lue par le .bat
'     SUMMARY|level=..|checked=..|skipped=..|head_only=..|bad=..|not_verified=..
'     bad = BAD_HEADER + TRUNCATED + EMPTY ; not_verified = UNREADABLE +
'     UNVERIFIABLE. Les erreurs de parametres sont ecrites en [ERROR].
' ----------------------------------------------------------------------------
' CODES DE RETOUR
'   0 : termine (meme avec des anomalies)   1 : parametre invalide
'   2 : liste introuvable ou illisible, ou sortie impossible a creer
' ----------------------------------------------------------------------------
' EXEMPLE
'   cscript //NoLogo Check_File_Integrity_eBibliotheque.vbs ^
'       /List:"Files.lst" /Out:"Integrity.out" /Level:STRUCT ^
'       /MaxPathLen:259 /MaxLoadMb:700 /Charset:utf-8
' ----------------------------------------------------------------------------
' CONVENTION
'   IDENTIFIANTS EN Pascal_Snake_Case (memes noms que le .bat quand le sens
'   est le meme : File_Path, File_Size, Max_Path_Len, Log_Msg...)
'   OPTION EXPLICIT - MOTS-CLES EN MAJUSCULES - FINS DE LIGNE : CRLF
'   Chaque routine est precedee d'un en-tete : Type, Role, Parametres, Lit,
'   Ecrit, Appelle, Appele par, Retour.
' ----------------------------------------------------------------------------
' HISTORIQUE
'   1.0 2026-12-18 : version initiale ; /Out ecrit dans l'encodage de /Charset
'       (les chemins accentues etaient alteres en ANSI) ; flux ferme apres un
'       chargement en echec ; en-tetes harmonises avec le .bat.
' ============================================================================
OPTION EXPLICIT

CONST For_Reading     = 1
CONST Ad_Type_Binary  = 1
CONST Ad_Type_Text    = 2
CONST Ad_Save_Overwrite = 2
CONST Txt_Check_Bytes = 64
CONST Pdf_Tail_Bytes  = 1024
CONST Zip_Eocd_Min    = 22
CONST Zip_Max_Comment = 65535
CONST Zip_Tail_Bytes  = 65557 ' Zip_Eocd_Min + Zip_Max_Comment

DIM Fso_Obj, Out_Buffer
DIM List_Path, Out_Path, Check_Level, Max_Path_Len, Max_Load_Mb, List_Charset
DIM Max_Load_Bytes
DIM Checked_Count, Skipped_Count, Head_Only_Count, Bad_Count, Not_Verified_Count

Out_Buffer         = ""
Checked_Count      = 0
Skipped_Count      = 0
Head_Only_Count    = 0
Bad_Count          = 0
Not_Verified_Count = 0

SET Fso_Obj = CREATEOBJECT("Scripting.FileSystemObject")

IF NOT Parse_Arguments() THEN
    WSCRIPT.QUIT 1
END IF

IF NOT Fso_Obj.FileExists(List_Path) THEN
    WSCRIPT.ECHO "[ERROR] Input list not found: " & List_Path
    WSCRIPT.QUIT 2
END IF

CALL Create_Empty_Output(Out_Path)
CALL Process_List(List_Path)
CALL Save_Output(Out_Path, Out_Buffer)

SET Fso_Obj = NOTHING

WSCRIPT.ECHO "SUMMARY|level=" & Check_Level & _
             "|checked=" & CSTR(Checked_Count) & _
             "|skipped=" & CSTR(Skipped_Count) & _
             "|head_only=" & CSTR(Head_Only_Count) & _
             "|bad=" & CSTR(Bad_Count) & _
             "|not_verified=" & CSTR(Not_Verified_Count)
WSCRIPT.QUIT 0

' --------------------------------------------------------------------------
' Parse_Arguments
'   Type        : Function
'   Role        : Lit et valide les options nommees /List, /Out, /Level,
'                 /MaxPathLen, /MaxLoadMb et /Charset ; applique les valeurs
'                 par defaut (Level=STRUCT, MaxPathLen=259, MaxLoadMb=700,
'                 plafonne a 2047).
'   Parametres  : aucun (lit WSCRIPT.Arguments.Named)
'   Lit         : Named_Args
'   Ecrit       : List_Path, Out_Path, Check_Level, List_Charset,
'                 Max_Path_Len, Max_Load_Mb, Max_Load_Bytes
'   Appelle     : aucune routine interne
'   Appele par  : Programme principal
'   Retour      : TRUE si les arguments sont valides, FALSE sinon (message
'                 [ERROR], le corps quitte avec le code 1)
' --------------------------------------------------------------------------
FUNCTION Parse_Arguments()
    DIM Named_Args
    SET Named_Args = WSCRIPT.Arguments.Named

    List_Path    = TRIM(Named_Args.Item("List"))
    Out_Path     = TRIM(Named_Args.Item("Out"))
    Check_Level  = UCASE(TRIM(Named_Args.Item("Level")))
    List_Charset = TRIM(Named_Args.Item("Charset"))
    Max_Path_Len = 259
    Max_Load_Mb  = 700

    IF List_Path = "" OR Out_Path = "" THEN
        WSCRIPT.ECHO "[ERROR] Missing required arguments /List or /Out"
        Parse_Arguments = FALSE
        EXIT FUNCTION
    END IF

    IF Check_Level = "" THEN Check_Level = "STRUCT"
    IF Check_Level <> "STRUCT" AND Check_Level <> "HEADER" THEN
        WSCRIPT.ECHO "[ERROR] Invalid /Level value: " & Check_Level & " (expected STRUCT or HEADER)"
        Parse_Arguments = FALSE
        EXIT FUNCTION
    END IF

    IF Named_Args.Exists("MaxPathLen") THEN
        IF ISNUMERIC(Named_Args.Item("MaxPathLen")) THEN
            Max_Path_Len = CLNG(Named_Args.Item("MaxPathLen"))
        ELSE
            WSCRIPT.ECHO "[ERROR] Invalid /MaxPathLen value: " & Named_Args.Item("MaxPathLen")
            Parse_Arguments = FALSE
            EXIT FUNCTION
        END IF
    END IF

    IF Named_Args.Exists("MaxLoadMb") THEN
        IF ISNUMERIC(Named_Args.Item("MaxLoadMb")) THEN
            Max_Load_Mb = CLNG(Named_Args.Item("MaxLoadMb"))
            IF Max_Load_Mb < 1 THEN Max_Load_Mb = 1
            IF Max_Load_Mb > 2047 THEN Max_Load_Mb = 2047
        ELSE
            WSCRIPT.ECHO "[ERROR] Invalid /MaxLoadMb value: " & Named_Args.Item("MaxLoadMb")
            Parse_Arguments = FALSE
            EXIT FUNCTION
        END IF
    END IF

    Max_Load_Bytes  = CDBL(Max_Load_Mb) * 1048576
    Parse_Arguments = TRUE
END FUNCTION

' --------------------------------------------------------------------------
' Process_List
'   Type        : Sub
'   Role        : Lit chaque chemin non vide de /List (UTF-8 via ADODB.Stream
'                 si /Charset:utf-8, sinon ANSI via FSO) et lance Check_File.
'   Parametres  : Target_List_Path (String) : chemin du fichier liste
'   Lit         : Fso_Obj, List_Charset
'   Ecrit       : aucune variable globale
'   Appelle     : Check_File
'   Appele par  : Programme principal
'   Retour      : aucun ; quitte avec le code 2 si la liste est illisible
' --------------------------------------------------------------------------
SUB Process_List(Target_List_Path)
    DIM Text_Stream, Full_Text, Lines_Arr, Line_Idx, File_Path

    IF LCASE(List_Charset) = "utf-8" THEN
        ON ERROR RESUME NEXT
        SET Text_Stream = CREATEOBJECT("ADODB.Stream")
        Text_Stream.Type = Ad_Type_Text
        Text_Stream.Charset = "utf-8"
        Text_Stream.Open
        Text_Stream.LoadFromFile Target_List_Path
        IF Err.Number <> 0 THEN
            WSCRIPT.ECHO "[ERROR] Cannot open list file (UTF-8): " & Target_List_Path & " (" & Err.Description & ")"
            WSCRIPT.QUIT 2
        END IF
        Full_Text = Text_Stream.ReadText(-1)
        Text_Stream.Close
        SET Text_Stream = NOTHING
        ON ERROR GOTO 0

        Full_Text = REPLACE(Full_Text, vbCrLf, vbLf)
        Full_Text = REPLACE(Full_Text, vbCr, vbLf)
        Lines_Arr = SPLIT(Full_Text, vbLf)
        FOR Line_Idx = 0 TO UBOUND(Lines_Arr)
            File_Path = TRIM(Lines_Arr(Line_Idx))
            IF File_Path <> "" THEN
                CALL Check_File(File_Path)
            END IF
        NEXT
    ELSE
        ON ERROR RESUME NEXT
        SET Text_Stream = Fso_Obj.OpenTextFile(Target_List_Path, For_Reading, FALSE)
        IF Err.Number <> 0 THEN
            WSCRIPT.ECHO "[ERROR] Cannot open list file: " & Target_List_Path
            WSCRIPT.QUIT 2
        END IF
        ON ERROR GOTO 0

        DO UNTIL Text_Stream.AtEndOfStream
            File_Path = TRIM(Text_Stream.ReadLine)
            IF File_Path <> "" THEN
                CALL Check_File(File_Path)
            END IF
        LOOP
        Text_Stream.Close
        SET Text_Stream = NOTHING
    END IF
END SUB

' --------------------------------------------------------------------------
' Create_Empty_Output
'   Type        : Sub
'   Role        : Cree (ou vide) le fichier /Out avant le traitement afin de
'                 detecter immediatement une sortie impossible.
'   Parametres  : Target_Out_Path (String) : chemin du fichier /Out
'   Lit         : Fso_Obj
'   Ecrit       : fichier /Out vide
'   Appelle     : aucune routine interne
'   Appele par  : Programme principal
'   Retour      : aucun ; quitte avec le code 2 si la creation echoue
' --------------------------------------------------------------------------
SUB Create_Empty_Output(Target_Out_Path)
    DIM Empty_File
    ON ERROR RESUME NEXT
    SET Empty_File = Fso_Obj.CreateTextFile(Target_Out_Path, TRUE, FALSE)
    IF Err.Number <> 0 THEN
        WSCRIPT.ECHO "[ERROR] Cannot create output file: " & Target_Out_Path & " (" & Err.Description & ")"
        WSCRIPT.QUIT 2
    END IF
    Empty_File.Close
    ON ERROR GOTO 0
END SUB

' --------------------------------------------------------------------------
' Save_Output
'   Type        : Sub
'   Role        : Ecrit le tampon des anomalies dans /Out : en UTF-8 sans BOM
'                 (ADODB.Stream) si /Charset:utf-8, sinon en ANSI (FSO), avec
'                 fins de ligne CRLF.
'   Parametres  : Target_Out_Path (String) : chemin de /Out ; Out_Text
'                 (String) : lignes accumulees
'   Lit         : List_Charset
'   Ecrit       : fichier /Out
'   Appelle     : aucune routine interne
'   Appele par  : Programme principal
'   Retour      : aucun ; quitte avec le code 2 si l ecriture echoue
' --------------------------------------------------------------------------
SUB Save_Output(Target_Out_Path, Out_Text)
    DIM Text_Stream, Bin_Stream, Out_File
    IF Out_Text = "" THEN EXIT SUB
    ON ERROR RESUME NEXT
    IF LCASE(List_Charset) = "utf-8" THEN
        SET Text_Stream = CREATEOBJECT("ADODB.Stream")
        Text_Stream.Type = Ad_Type_Text
        Text_Stream.Charset = "utf-8"
        Text_Stream.Open
        Text_Stream.WriteText Out_Text
        Text_Stream.Position = 0
        Text_Stream.Type = Ad_Type_Binary
        Text_Stream.Position = 3
        SET Bin_Stream = CREATEOBJECT("ADODB.Stream")
        Bin_Stream.Type = Ad_Type_Binary
        Bin_Stream.Open
        Text_Stream.CopyTo Bin_Stream
        Bin_Stream.SaveToFile Target_Out_Path, Ad_Save_Overwrite
        Bin_Stream.Close
        Text_Stream.Close
    ELSE
        SET Out_File = Fso_Obj.CreateTextFile(Target_Out_Path, TRUE, FALSE)
        Out_File.Write Out_Text
        Out_File.Close
    END IF
    IF Err.Number <> 0 THEN
        WSCRIPT.ECHO "[ERROR] Cannot write output file: " & Target_Out_Path & " (" & Err.Description & ")"
        WSCRIPT.QUIT 2
    END IF
    ON ERROR GOTO 0
END SUB

' --------------------------------------------------------------------------
' Write_Anomaly
'   Type        : Sub
'   Role        : Ajoute au tampon de sortie la ligne
'                 STATUT|TYPE|TAILLE|CHEMIN et met a jour les compteurs bad /
'                 not_verified du bilan SUMMARY.
'   Parametres  : Anomaly_Status, File_Type, File_Size, File_Path
'   Lit         : Anomaly_Status
'   Ecrit       : Out_Buffer, Bad_Count, Not_Verified_Count
'   Appelle     : aucune routine interne
'   Appele par  : Check_File, Check_Txt, Check_Pdf, Check_Mp4, Check_Zip
'   Retour      : aucun
' --------------------------------------------------------------------------
SUB Write_Anomaly(Anomaly_Status, File_Type, File_Size, File_Path)
    IF Anomaly_Status = "UNREADABLE" OR Anomaly_Status = "UNVERIFIABLE" THEN
        Not_Verified_Count = Not_Verified_Count + 1
    ELSE
        Bad_Count = Bad_Count + 1
    END IF
    Out_Buffer = Out_Buffer & Anomaly_Status & "|" & File_Type & "|" & CSTR(File_Size) & "|" & File_Path & vbCrLf
END SUB

' --------------------------------------------------------------------------
' Check_File
'   Type        : Sub
'   Role        : Controles N0 communs (extension, longueur de chemin,
'                 accessibilite, taille nulle, repli HEADER des gros
'                 fichiers), charge le fichier dans un ADODB.Stream binaire et
'                 delegue au controle propre au type.
'   Parametres  : File_Path (String) : chemin complet du fichier
'   Lit         : Fso_Obj, Max_Path_Len, Max_Load_Bytes, Check_Level
'   Ecrit       : Checked_Count, Skipped_Count, Head_Only_Count
'   Appelle     : Write_Anomaly, Check_Txt, Check_Pdf, Check_Mp4, Check_Zip
'   Appele par  : Process_List
'   Retour      : aucun
' --------------------------------------------------------------------------
SUB Check_File(File_Path)
    DIM File_Ext, File_Type, Stream_Obj, File_Size, File_Obj
    DIM Effective_Level

    File_Ext = LCASE(Fso_Obj.GetExtensionName(File_Path))
    SELECT CASE File_Ext
        CASE "txt": File_Type = "txt"
        CASE "pdf": File_Type = "pdf"
        CASE "mp4": File_Type = "mp4"
        CASE "zip": File_Type = "zip"
        CASE ELSE
            Skipped_Count = Skipped_Count + 1
            EXIT SUB
    END SELECT

    IF LEN(File_Path) >= Max_Path_Len THEN
        CALL Write_Anomaly("UNVERIFIABLE", File_Type, 0, File_Path)
        EXIT SUB
    END IF

    ON ERROR RESUME NEXT
    SET File_Obj = Fso_Obj.GetFile(File_Path)
    IF Err.Number <> 0 THEN
        Err.Clear
        ON ERROR GOTO 0
        CALL Write_Anomaly("UNREADABLE", File_Type, 0, File_Path)
        EXIT SUB
    END IF
    File_Size = CDBL(File_Obj.Size)
    SET File_Obj = NOTHING
    ON ERROR GOTO 0

    IF File_Size = 0 THEN
        CALL Write_Anomaly("EMPTY", File_Type, 0, File_Path)
        EXIT SUB
    END IF

    Effective_Level = Check_Level
    IF Check_Level = "STRUCT" AND File_Size > Max_Load_Bytes THEN
        Effective_Level = "HEADER"
        Head_Only_Count = Head_Only_Count + 1
    END IF

    ON ERROR RESUME NEXT
    SET Stream_Obj = CREATEOBJECT("ADODB.Stream")
    Stream_Obj.Type = Ad_Type_Binary
    Stream_Obj.Open
    Stream_Obj.LoadFromFile File_Path
    IF Err.Number <> 0 THEN
        Err.Clear
        Stream_Obj.Close
        Err.Clear
        ON ERROR GOTO 0
        CALL Write_Anomaly("UNREADABLE", File_Type, 0, File_Path)
        SET Stream_Obj = NOTHING
        EXIT SUB
    END IF
    ON ERROR GOTO 0

    Checked_Count = Checked_Count + 1

    SELECT CASE File_Type
        CASE "txt": CALL Check_Txt(Stream_Obj, File_Size, File_Path)
        CASE "pdf": CALL Check_Pdf(Stream_Obj, File_Size, File_Path, Effective_Level)
        CASE "mp4": CALL Check_Mp4(Stream_Obj, File_Size, File_Path, Effective_Level)
        CASE "zip": CALL Check_Zip(Stream_Obj, File_Size, File_Path, Effective_Level)
    END SELECT

    Stream_Obj.Close
    SET Stream_Obj = NOTHING
END SUB

' --------------------------------------------------------------------------
' Read_Bytes_At
'   Type        : Function
'   Role        : Positionne le flux binaire a Start_Pos et lit Byte_Count
'                 octets.
'   Parametres  : Stream_Obj (ADODB.Stream), Start_Pos (Double), Byte_Count
'                 (Long)
'   Lit         : aucune variable globale
'   Ecrit       : aucune variable globale
'   Appelle     : aucune routine interne
'   Appele par  : Check_Txt, Check_Pdf, Check_Mp4, Check_Zip
'   Retour      : Variant (tableau d octets)
' --------------------------------------------------------------------------
FUNCTION Read_Bytes_At(Stream_Obj, Start_Pos, Byte_Count)
    Stream_Obj.Position = Start_Pos
    Read_Bytes_At = Stream_Obj.Read(Byte_Count)
END FUNCTION

' --------------------------------------------------------------------------
' Byte_At
'   Type        : Function
'   Role        : Retourne la valeur (0..255) de l octet d indice Index_Zero
'                 (base 0) dans Bin_Data.
'   Parametres  : Bin_Data (Variant binaire), Index_Zero (Long)
'   Lit         : aucune variable globale
'   Ecrit       : aucune variable globale
'   Appelle     : aucune routine interne
'   Appele par  : Bytes_To_Ascii, Read_UInt32_BE, Read_UInt32_LE, Check_Txt,
'                 Check_Zip
'   Retour      : Integer 0..255
' --------------------------------------------------------------------------
FUNCTION Byte_At(Bin_Data, Index_Zero)
    Byte_At = ASCB(MIDB(Bin_Data, Index_Zero + 1, 1))
END FUNCTION

' --------------------------------------------------------------------------
' Bytes_To_Ascii
'   Type        : Function
'   Role        : Convertit Byte_Count octets en chaine ASCII (octets hors
'                 0..127 remplaces par ?).
'   Parametres  : Bin_Data (Variant), Start_Zero (Long), Byte_Count (Long)
'   Lit         : aucune variable globale
'   Ecrit       : aucune variable globale
'   Appelle     : Byte_At
'   Appele par  : Check_Pdf, Check_Mp4
'   Retour      : String
' --------------------------------------------------------------------------
FUNCTION Bytes_To_Ascii(Bin_Data, Start_Zero, Byte_Count)
    DIM Byte_Idx, Result_Text, Byte_Val
    Result_Text = ""
    FOR Byte_Idx = Start_Zero TO Start_Zero + Byte_Count - 1
        Byte_Val = Byte_At(Bin_Data, Byte_Idx)
        IF Byte_Val >= 0 AND Byte_Val <= 127 THEN
            Result_Text = Result_Text & CHR(Byte_Val)
        ELSE
            Result_Text = Result_Text & "?"
        END IF
    NEXT
    Bytes_To_Ascii = Result_Text
END FUNCTION

' --------------------------------------------------------------------------
' Read_UInt32_BE
'   Type        : Function
'   Role        : Lit un entier non signe 32 bits big-endian (resultat Double,
'                 sans debordement).
'   Parametres  : Bin_Data (Variant), Offset_Zero (Long)
'   Lit         : aucune variable globale
'   Ecrit       : aucune variable globale
'   Appelle     : Byte_At
'   Appele par  : Read_UInt64_BE, Check_Mp4
'   Retour      : Double
' --------------------------------------------------------------------------
FUNCTION Read_UInt32_BE(Bin_Data, Offset_Zero)
    Read_UInt32_BE = (CDBL(Byte_At(Bin_Data, Offset_Zero)) * 16777216) + _
                     (CDBL(Byte_At(Bin_Data, Offset_Zero + 1)) * 65536) + _
                     (CDBL(Byte_At(Bin_Data, Offset_Zero + 2)) * 256) + _
                     CDBL(Byte_At(Bin_Data, Offset_Zero + 3))
END FUNCTION

' --------------------------------------------------------------------------
' Read_UInt32_LE
'   Type        : Function
'   Role        : Lit un entier non signe 32 bits little-endian (resultat
'                 Double, sans debordement).
'   Parametres  : Bin_Data (Variant), Offset_Zero (Long)
'   Lit         : aucune variable globale
'   Ecrit       : aucune variable globale
'   Appelle     : Byte_At
'   Appele par  : Check_Zip
'   Retour      : Double
' --------------------------------------------------------------------------
FUNCTION Read_UInt32_LE(Bin_Data, Offset_Zero)
    Read_UInt32_LE = CDBL(Byte_At(Bin_Data, Offset_Zero)) + _
                     (CDBL(Byte_At(Bin_Data, Offset_Zero + 1)) * 256) + _
                     (CDBL(Byte_At(Bin_Data, Offset_Zero + 2)) * 65536) + _
                     (CDBL(Byte_At(Bin_Data, Offset_Zero + 3)) * 16777216)
END FUNCTION

' --------------------------------------------------------------------------
' Read_UInt64_BE
'   Type        : Function
'   Role        : Lit un entier non signe 64 bits big-endian (resultat
'                 Double).
'   Parametres  : Bin_Data (Variant), Offset_Zero (Long)
'   Lit         : aucune variable globale
'   Ecrit       : aucune variable globale
'   Appelle     : Read_UInt32_BE
'   Appele par  : Check_Mp4
'   Retour      : Double
' --------------------------------------------------------------------------
FUNCTION Read_UInt64_BE(Bin_Data, Offset_Zero)
    Read_UInt64_BE = (Read_UInt32_BE(Bin_Data, Offset_Zero) * 4294967296) + _
                     Read_UInt32_BE(Bin_Data, Offset_Zero + 4)
END FUNCTION

' --------------------------------------------------------------------------
' Check_Txt
'   Type        : Sub
'   Role        : Controle les Txt_Check_Bytes premiers octets d un TXT : BOM
'                 UTF-16 accepte, BOM UTF-8 ignore, octets de controle
'                 binaires = BAD_HEADER.
'   Parametres  : Stream_Obj, File_Size, File_Path
'   Lit         : Txt_Check_Bytes
'   Ecrit       : aucune variable globale
'   Appelle     : Read_Bytes_At, Byte_At, Write_Anomaly
'   Appele par  : Check_File
'   Retour      : aucun
' --------------------------------------------------------------------------
SUB Check_Txt(Stream_Obj, File_Size, File_Path)
    DIM To_Read, Data_Bytes, Data_Len, Byte_Idx, Byte_Val, Start_Idx

    To_Read = Txt_Check_Bytes
    IF File_Size < To_Read THEN To_Read = File_Size
    Data_Bytes = Read_Bytes_At(Stream_Obj, 0, To_Read)
    Data_Len   = LENB(Data_Bytes)
    Start_Idx  = 0

    IF Data_Len >= 2 THEN
        IF (Byte_At(Data_Bytes, 0) = &HFF AND Byte_At(Data_Bytes, 1) = &HFE) OR _
           (Byte_At(Data_Bytes, 0) = &HFE AND Byte_At(Data_Bytes, 1) = &HFF) THEN
            EXIT SUB
        END IF
    END IF

    IF Data_Len >= 3 THEN
        IF Byte_At(Data_Bytes, 0) = &HEF AND Byte_At(Data_Bytes, 1) = &HBB AND Byte_At(Data_Bytes, 2) = &HBF THEN
            Start_Idx = 3
        END IF
    END IF

    FOR Byte_Idx = Start_Idx TO Data_Len - 1
        Byte_Val = Byte_At(Data_Bytes, Byte_Idx)
        IF (Byte_Val >= 0 AND Byte_Val <= 8) OR Byte_Val = 11 OR Byte_Val = 12 OR (Byte_Val >= 14 AND Byte_Val <= 31) OR Byte_Val = 127 THEN
            CALL Write_Anomaly("BAD_HEADER", "txt", File_Size, File_Path)
            EXIT SUB
        END IF
    NEXT
END SUB

' --------------------------------------------------------------------------
' Check_Pdf
'   Type        : Sub
'   Role        : Controle un PDF : signature %PDF- et taille >= 8 ; en STRUCT
'                 presence de %%EOF et startxref dans les Pdf_Tail_Bytes
'                 derniers octets.
'   Parametres  : Stream_Obj, File_Size, File_Path, Effective_Level (STRUCT ou
'                 HEADER)
'   Lit         : Pdf_Tail_Bytes
'   Ecrit       : aucune variable globale
'   Appelle     : Read_Bytes_At, Bytes_To_Ascii, Write_Anomaly
'   Appele par  : Check_File
'   Retour      : aucun
' --------------------------------------------------------------------------
SUB Check_Pdf(Stream_Obj, File_Size, File_Path, Effective_Level)
    DIM Header_Bytes, Tail_Size, Tail_Bytes, Tail_Text

    IF File_Size < 8 THEN
        CALL Write_Anomaly("BAD_HEADER", "pdf", File_Size, File_Path)
        EXIT SUB
    END IF

    Header_Bytes = Read_Bytes_At(Stream_Obj, 0, 5)
    IF Bytes_To_Ascii(Header_Bytes, 0, 5) <> "%PDF-" THEN
        CALL Write_Anomaly("BAD_HEADER", "pdf", File_Size, File_Path)
        EXIT SUB
    END IF

    IF Effective_Level <> "STRUCT" THEN EXIT SUB

    Tail_Size = Pdf_Tail_Bytes
    IF File_Size < Tail_Size THEN Tail_Size = File_Size
    Tail_Bytes = Read_Bytes_At(Stream_Obj, File_Size - Tail_Size, Tail_Size)
    Tail_Text  = Bytes_To_Ascii(Tail_Bytes, 0, LENB(Tail_Bytes))
    Tail_Text  = REPLACE(Tail_Text, CHR(0), " ")
    Tail_Text  = TRIM(Tail_Text)

    IF INSTR(1, Tail_Text, "%%EOF", 1) = 0 OR INSTR(1, Tail_Text, "startxref", 1) = 0 THEN
        CALL Write_Anomaly("TRUNCATED", "pdf", File_Size, File_Path)
    END IF
END SUB

' --------------------------------------------------------------------------
' Check_Mp4
'   Type        : Sub
'   Role        : Controle un MP4 : signature ftyp et taille >= 24 ; en STRUCT
'                 parcours des atomes de 1er niveau (tailles 32/64 bits),
'                 presence de moov et mdat, fin d atome = fin de fichier.
'   Parametres  : Stream_Obj, File_Size, File_Path, Effective_Level (STRUCT ou
'                 HEADER)
'   Lit         : aucune variable globale
'   Ecrit       : aucune variable globale
'   Appelle     : Read_Bytes_At, Bytes_To_Ascii, Read_UInt32_BE,
'                 Read_UInt64_BE, Write_Anomaly
'   Appele par  : Check_File
'   Retour      : aucun
' --------------------------------------------------------------------------
SUB Check_Mp4(Stream_Obj, File_Size, File_Path, Effective_Level)
    DIM Header_Bytes, Atom_Pos, Has_Moov, Has_Mdat
    DIM Atom_Header, Atom_Size, Atom_Type, Ext_Header

    IF File_Size < 24 THEN
        CALL Write_Anomaly("BAD_HEADER", "mp4", File_Size, File_Path)
        EXIT SUB
    END IF

    Header_Bytes = Read_Bytes_At(Stream_Obj, 0, 8)
    IF Bytes_To_Ascii(Header_Bytes, 4, 4) <> "ftyp" THEN
        CALL Write_Anomaly("BAD_HEADER", "mp4", File_Size, File_Path)
        EXIT SUB
    END IF

    IF Effective_Level <> "STRUCT" THEN EXIT SUB

    Atom_Pos = 0
    Has_Moov = FALSE
    Has_Mdat = FALSE

    DO WHILE (Atom_Pos + 8) <= File_Size
        Atom_Header = Read_Bytes_At(Stream_Obj, Atom_Pos, 8)
        IF LENB(Atom_Header) < 8 THEN
            CALL Write_Anomaly("TRUNCATED", "mp4", File_Size, File_Path)
            EXIT SUB
        END IF

        Atom_Size = Read_UInt32_BE(Atom_Header, 0)
        Atom_Type = Bytes_To_Ascii(Atom_Header, 4, 4)

        IF Atom_Size = 1 THEN
            IF (Atom_Pos + 16) > File_Size THEN
                CALL Write_Anomaly("TRUNCATED", "mp4", File_Size, File_Path)
                EXIT SUB
            END IF
            Ext_Header = Read_Bytes_At(Stream_Obj, Atom_Pos + 8, 8)
            Atom_Size  = Read_UInt64_BE(Ext_Header, 0)
            IF Atom_Size < 16 THEN
                CALL Write_Anomaly("TRUNCATED", "mp4", File_Size, File_Path)
                EXIT SUB
            END IF
        ELSEIF Atom_Size = 0 THEN
            Atom_Size = File_Size - Atom_Pos
        END IF

        IF Atom_Size < 8 OR (Atom_Pos + Atom_Size) > File_Size THEN
            CALL Write_Anomaly("TRUNCATED", "mp4", File_Size, File_Path)
            EXIT SUB
        END IF

        IF Atom_Type = "moov" THEN Has_Moov = TRUE
        IF Atom_Type = "mdat" THEN Has_Mdat = TRUE
        Atom_Pos = Atom_Pos + Atom_Size
    LOOP

    IF Atom_Pos <> File_Size OR NOT Has_Moov OR NOT Has_Mdat THEN
        CALL Write_Anomaly("TRUNCATED", "mp4", File_Size, File_Path)
    END IF
END SUB

' --------------------------------------------------------------------------
' Check_Zip
'   Type        : Sub
'   Role        : Controle un ZIP : signature PK 03 04 et taille >= 22 ; en
'                 STRUCT recherche de l EOCD PK 05 06, coherence du repertoire
'                 central et support ZIP64.
'   Parametres  : Stream_Obj, File_Size, File_Path, Effective_Level (STRUCT ou
'                 HEADER)
'   Lit         : Zip_Eocd_Min, Zip_Tail_Bytes
'   Ecrit       : aucune variable globale
'   Appelle     : Read_Bytes_At, Byte_At, Read_UInt32_LE, Write_Anomaly
'   Appele par  : Check_File
'   Retour      : aucun
' --------------------------------------------------------------------------
SUB Check_Zip(Stream_Obj, File_Size, File_Path, Effective_Level)
    DIM Header_Bytes, Tail_Size, Tail_Bytes, Tail_Len, Byte_Idx
    DIM Eocd_Pos, Cd_Size, Cd_Offset, Is_Zip64

    IF File_Size < Zip_Eocd_Min THEN
        CALL Write_Anomaly("BAD_HEADER", "zip", File_Size, File_Path)
        EXIT SUB
    END IF

    Header_Bytes = Read_Bytes_At(Stream_Obj, 0, 4)
    IF Byte_At(Header_Bytes, 0) <> &H50 OR Byte_At(Header_Bytes, 1) <> &H4B OR _
       Byte_At(Header_Bytes, 2) <> &H03 OR Byte_At(Header_Bytes, 3) <> &H04 THEN
        CALL Write_Anomaly("BAD_HEADER", "zip", File_Size, File_Path)
        EXIT SUB
    END IF

    IF Effective_Level <> "STRUCT" THEN EXIT SUB

    Tail_Size = Zip_Tail_Bytes
    IF File_Size < Tail_Size THEN Tail_Size = File_Size
    Tail_Bytes = Read_Bytes_At(Stream_Obj, File_Size - Tail_Size, Tail_Size)
    Tail_Len   = LENB(Tail_Bytes)

    Eocd_Pos = -1
    FOR Byte_Idx = Tail_Len - Zip_Eocd_Min TO 0 STEP -1
        IF Byte_At(Tail_Bytes, Byte_Idx) = &H50 AND Byte_At(Tail_Bytes, Byte_Idx + 1) = &H4B AND _
           Byte_At(Tail_Bytes, Byte_Idx + 2) = &H05 AND Byte_At(Tail_Bytes, Byte_Idx + 3) = &H06 THEN
            Eocd_Pos = Byte_Idx
            EXIT FOR
        END IF
    NEXT

    IF Eocd_Pos < 0 THEN
        CALL Write_Anomaly("TRUNCATED", "zip", File_Size, File_Path)
        EXIT SUB
    END IF

    Cd_Size   = Read_UInt32_LE(Tail_Bytes, Eocd_Pos + 12)
    Cd_Offset = Read_UInt32_LE(Tail_Bytes, Eocd_Pos + 16)

    Is_Zip64 = (Cd_Size = 4294967295 OR Cd_Offset = 4294967295)
    IF NOT Is_Zip64 THEN
        FOR Byte_Idx = Tail_Len - 4 TO 0 STEP -1
            IF Byte_At(Tail_Bytes, Byte_Idx) = &H50 AND Byte_At(Tail_Bytes, Byte_Idx + 1) = &H4B AND _
               Byte_At(Tail_Bytes, Byte_Idx + 2) = &H06 AND Byte_At(Tail_Bytes, Byte_Idx + 3) = &H06 THEN
                Is_Zip64 = TRUE
                EXIT FOR
            END IF
        NEXT
    END IF

    IF NOT Is_Zip64 AND (Cd_Offset + Cd_Size) > File_Size THEN
        CALL Write_Anomaly("TRUNCATED", "zip", File_Size, File_Path)
    END IF
END SUB
