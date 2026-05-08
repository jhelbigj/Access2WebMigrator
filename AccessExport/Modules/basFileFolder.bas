Attribute VB_Name = "basFileFolder"
' Module     : basFileFolder
' Description:
' Procedures : Test_TextUndCsvDateienAuflisten()
'              TextUndCsvDateienAuflisten(strPfad As String) As gtypDateiinfos()
'              IsFileLocked(ByVal strFile As String) As Boolean
'              RemoveReadOnlyAttribute(ByVal strFileName As String) As Boolean
'              SetReadOnlyAttribute(ByVal strFileName As String) As Boolean
'              MakeDirMulti(ByVal strPath As String) As Boolean
'              DoesFileExist(ByVal strFileName As String, Optional ByVal bolDirectory As Boolean) As Boolean
'              CompareFiles(ByVal strFile1 As String, ByVal strFile2 As String) As Boolean
'              GetNameFromFile(ByVal strFile As String) As String
'              GetPathFromFile(ByVal strFile As String) As String
'              GetFileOrFolder(ByVal lngDialogType As MsoFileDialogType, Optional ByVal strTitle As String, Optional ByVal strInitial As String, Optional ByVal bolAllowMultiple As Boolean, Optional ByVal strFilterDesc As String, Optional ByVal strFilterExt As String) As String
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Sub Test_TextUndCsvDateienAuflisten()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim arrErgebnis() As gtypDateiinfos
    Dim intZaehler As Integer

    arrErgebnis = TextUndCsvDateienAuflisten("C:\Users\BG\Documents\EON\SapDateienNeu\")

    For intZaehler = 0 To 20
        If arrErgebnis(intZaehler).Dateiname = "" Then
            Exit For
        End If

        Debug.Print intZaehler
        Debug.Print arrErgebnis(intZaehler).Dateiname
        Debug.Print arrErgebnis(intZaehler).Datum

    Next intZaehler

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basFileFolder.Test_TextUndCsvDateienAuflisten"
    Resume PROC_EXIT

End Sub

Public Function TextUndCsvDateienAuflisten(strPfad As String) As gtypDateiinfos()
    ' Comments:
    ' Params  : strPfad
    ' Returns : gtypDateiinfos()
    ' Modified:

    '* BG ****************************************************
    'Description: Sucht Dateien in einem vorgegebenen Verzeichnis; das FileSearch-Objekt wird ab Office 2007 nicht mehr unterstützt. Diese Funktion ist angelehnt an
    '               "Das Access-VBA Codebook" von Bernd Held, Abschnitt "1.3. Die Dateifunktionen"
    'Parameters:  strFile
    'API-Calls:
    'References:
    'Functions:
    'Classes:
    'Types:
    'Enums:
    'Constants:
    'Return:      Boolean
    '* BG ****************************************************

    On Error GoTo PROC_ERR

    Dim strAttr As String
    Dim strName As String
    Dim arrGefundeneDateien() As gtypDateiinfos
    Dim intZ As Integer

    ReDim arrGefundeneDateien(0 To 20)

    strAttr = vbNormal + vbReadOnly + vbHidden

    strName = Dir(strPfad, strAttr)

    '  On Error Resume Next
    Do While strName <> "" And intZ <= 20
        '    If strName <> "." And strName <> "..." Then
        If Right(strName, 4) = ".txt" Or Right(strName, 4) = ".csv" Then
            '      Debug.Print strName; vbTab & '        FileDateTime(strPfad & strName)
            arrGefundeneDateien(intZ).Dateiname = strName
            arrGefundeneDateien(intZ).Datum = FileDateTime(strPfad & strName)
            intZ = intZ + 1
        End If
        strName = Dir
    Loop

    TextUndCsvDateienAuflisten = arrGefundeneDateien

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basFileFolder.TextUndCsvDateienAuflisten"
    Resume PROC_EXIT

End Function

'* FF09 ****************************************************
'Description: Überprüfung, ob eine Datei für Schreibvorgänge
'             gesperrt ist
'Parameters:  strFile
'API-Calls:
'References:
'Functions:
'Classes:
'Types:
'Enums:
'Constants:
'Return:      Boolean
'* FF09 ****************************************************
Public Function IsFileLocked(ByVal strFile As String) As Boolean
    ' Comments:
    ' Params  : strFile
    ' Returns : Boolean
    ' Modified:

    Dim varFile As Variant

    varFile = FreeFile

    On Error GoTo IsFileLocked_Error

    'Versuch die Datei mit allen Optionen zu öffnen
    Open strFile For Append Access Write Lock Read Write As #varFile

    Close #varFile

    IsFileLocked = False

    Exit Function

IsFileLocked_Error:

    IsFileLocked = True

End Function

'* FF18.2 **************************************************
'Description: Ruft den Ordner-Dialog auf und gibt den
'             ausgewählten Order zurück
'Parameters:  strDialogTitle, [lngHwnd], [strRoot], [lngFlags]
'API-Calls:   SHBrowseForFolder, SHGetPathFromIDList, SHSimpleIDListFromPath (Shell32), CoTaskMemFree (OLE32)
'References:
'Functions:   GetSpecialFolder
'Classes:
'Types:       tpBrowseInfo
'Enums:       enBrowseForFolderFlags
'Constants:
'Return:      String
'* FF18.2 **************************************************
'Public Function GetFolder(ByVal strDialogTitle As String, Optional ByVal lngHWnd As Long = 0, Optional ByVal lngFlags As enBrowseForFolderFlags = 1) As String
'
'    Dim typBI As tpBrowseInfo
'    Dim lngIDL As Long
'    Dim strPath As String * 260
'    Dim lngRet As Long
'
'    With typBI
'        .hOwner = lngHWnd
'        .lpszTitle = strDialogTitle
'        .ulFlags = lngFlags
'    End With
'
'    lngIDL = SHBrowseForFolder(typBI)
'    lngRet = SHGetPathFromIDList(ByVal lngIDL, ByVal strPath)
'
'    If lngRet Then
'
'        GetFolder = Left(strPath, InStr(strPath, vbNullChar) - 1)
'
'    End If
'
'    Call CoTaskMemFree(lngIDL)
'
'End Function

'* FF11 ****************************************************
'Description: Entfernen des Schreibschutzes einer Datei
'Parameters:  strFileName
'API-Calls:
'References:
'Functions:
'Classes:
'Types:
'Enums:
'Constants:
'Return:      Boolean
'* FF11 ****************************************************
Public Function RemoveReadOnlyAttribute(ByVal strFileName As String) As Boolean
    ' Comments:
    ' Params  : strFileName
    ' Returns : Boolean
    ' Modified:

    On Error GoTo PROC_ERR

    Dim lngRet As Long

    On Local Error Resume Next

    lngRet = GetAttr(strFileName)

    If Err <> 0 Then

        'Datei nicht gefunden
        RemoveReadOnlyAttribute = False

    Else

        lngRet = (lngRet And Not vbReadOnly)
        Call SetAttr(strFileName, lngRet)
        DoEvents

        'Prüfen, ob Schreibschutz entfernt
        lngRet = GetAttr(strFileName)

        RemoveReadOnlyAttribute = Not (lngRet And vbReadOnly)

    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basFileFolder.RemoveReadOnlyAttribute"
    Resume PROC_EXIT

End Function

'* FF10 ****************************************************
'Description: Setzen des Schreibschutzes einer Datei
'Parameters:  strFileName
'API-Calls:
'References:
'Functions:
'Classes:
'Types:
'Enums:
'Constants:
'Return:      Boolean
'* FF10 ****************************************************
Public Function SetReadOnlyAttribute(ByVal strFileName As String) As Boolean
    ' Comments:
    ' Params  : strFileName
    ' Returns : Boolean
    ' Modified:

    On Error GoTo PROC_ERR

    Dim lngRet As Long

    On Local Error Resume Next

    lngRet = GetAttr(strFileName)
    lngRet = lngRet Or vbReadOnly

    Call SetAttr(strFileName, lngRet)

    SetReadOnlyAttribute = (lngRet And vbReadOnly)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basFileFolder.SetReadOnlyAttribute"
    Resume PROC_EXIT

End Function

'* FF15 ****************************************************
'Description:  Erzeugt einen Pfad beliebiger Pfadtiefe
'Parameters:   strPath
'API-Calls:
'References:
'Functions:    DoesFileExist
'Classes:
'Types:
'Enums:
'Constants:
'Return:       Boolean
'* FF15 ****************************************************
Public Function MakeDirMulti(ByVal strPath As String) As Boolean
    ' Comments:
    ' Params  : strPath
    ' Returns : Boolean
    ' Modified:

    Dim astrRrFolder() As String
    Dim strPathTemp As String
    Dim intI As Integer

    On Error GoTo MakeDirMulti_Error

    ' Falls der String mit einem Backslash
    ' endet, diesen abtrennen.
    If Right(strPath, 1) = "\" Then
        strPath = Left(strPath, Len(strPath) - 1)
    End If

    ' Den String in die Einzelverzeichnisse
    ' trennen
    astrRrFolder = Split(strPath, "\")

    ' Das Laufwerk ermitteln
    strPathTemp = astrRrFolder(0)

    For intI = 1 To UBound(astrRrFolder)

        ' "." und ".." Verzeichnisse ausschliessen
        ' Liefert nicht löschbare Verzeichnisse.
        If astrRrFolder(intI) = "." Or astrRrFolder(intI) = "." Then
            Exit Function
        End If

        strPathTemp = strPathTemp & "\" & astrRrFolder(intI)

        ' Das Verzeichnis auf Existenz prüfen und
        ' bei Bedarf anlegen.
        If DoesFileExist(strPathTemp, True) = False Then
            MkDir strPathTemp
        End If

    Next intI

    MakeDirMulti = True
    Exit Function

MakeDirMulti_Error:

End Function

'* FF16 ****************************************************
'Description:  Kopieren, verschieben, unbenennen und löschen
'              von Dateien per API
'Parameters:   lngFileOperation, strSourceFile, strDestination, lngFlags
'API-Calls:    SHFileOperation (Shell32)
'References:
'Functions:
'Classes:
'Types:        tpSHFileOperation
'Enums:        enFileOperations, enFileOperationFlags
'Constants:
'Return:       Boolean
'* FF16 ****************************************************
'Public Function FileOperationAPI(ByVal lngFileOperation As enFileOperations, ByVal strSourceFile As String, ByVal strDestination As String, ByVal lngFlags As enFileOperationFlags) As Boolean
'
'    Dim lngReturn As Long
'    Dim typFileOperation As tpSHFileOperation
'
'    On Error Resume Next
'
'    ' >>> foDelete & fofAllowUndo = Recycle File
'
'    With typFileOperation
'        .Hwnd = 0
'        .wFunc = lngFileOperation
'        .pFrom = strSourceFile & vbNullChar & vbNullChar
'        .pTo = strDestination & vbNullChar & vbNullChar
'        .fFlags = lngFlags
'    End With
'
'    ' Die gewünschte Operation durchführen
'    lngReturn = SHFileOperation(typFileOperation)
'
'    If lngReturn <> 0 Then
'        FileOperationAPI = False
'        Exit Function
'    Else
'
'        'Den Rückgabewert setzen
'        FileOperationAPI = Not typFileOperation.fAnyOperationsAborted
'
'    End If
'
'End Function

'* FF01.1 **************************************************
'Description:  Überprüfen ob eine Datei oder ein Ordner vorhanden ist
'Parameters:   strFilename, [bolDirectory]
'API-Calls:
'References:
'Functions:
'Classes:
'Types:
'Enums:
'Constants:
'Return:       Boolean
'* FF01.1 **************************************************
Public Function DoesFileExist(ByVal strFileName As String, Optional ByVal bolDirectory As Boolean) As Boolean
    ' Comments:
    ' Params  : strFileName
    '           bolDirectory
    ' Returns : Boolean
    ' Modified:

    On Error GoTo DoesFileExist_Error

    If Nz(strFileName, "") = "" Then
        Exit Function
    End If

    If bolDirectory = True Then

        ' Überprüfen ob strFilename als Verzeichnis aber
        ' nicht als Datei exisitert. Die Parameter sind
        ' immer additiv zu sehen, d.h. vbDirectory liefert
        ' Datei oder Ordner
        If Len(Dir(strFileName, vbDirectory)) <> 0 And Len(Dir(strFileName)) = 0 Then

            DoesFileExist = True

        End If

    Else

        If Len(Dir(strFileName)) <> 0 Then
            DoesFileExist = True
        End If

    End If

DoesFileExist_Error:

End Function

'* FF13 ****************************************************
'Description:  Zwei Dateien binär miteinander vergleichen
'Parameters:   strFile1, strFile2
'API-Calls:
'References:
'Functions:
'Classes:
'Types:
'Enums:
'Constants:
'Return:       Boolean
'* FF13 ****************************************************
Public Function CompareFiles(ByVal strFile1 As String, ByVal strFile2 As String) As Boolean
    ' Comments:
    ' Params  : strFile1
    '           strFile2
    ' Returns : Boolean
    ' Modified:

    Dim varFile1 As Variant
    Dim varFile2 As Variant
    Dim strBuffer1 As String
    Dim strBuffer2 As String
    Dim lngCount As Long
    Dim lngRest As Long
    Dim lngStart As Long
    Dim lngL As Long

    'Error Handler, etwas für Zugriffsfehler
    On Error GoTo CompareFilesError

    varFile1 = FreeFile
    Open strFile1 For Binary As #varFile1

    varFile2 = FreeFile
    Open strFile2 For Binary As #varFile2

    CompareFiles = True

    'Länge der Datei prüfen
    If LOF(varFile1) <> LOF(varFile2) Then
        CompareFiles = False
    Else

        'Anzahl Lesevorgänge ermitteln (in 10000 Byte-Blöcken)
        lngCount = LOF(varFile1) \ 10000

        'Rest-Bytes ermitteln
        lngRest = LOF(varFile1) Mod 10000

        'Variablen füllen
        strBuffer1 = String(10000, 0)
        strBuffer2 = String(10000, 0)
        lngStart = 1

        'Alle Blöcke lesen und vergleichen
        For lngL = 1 To lngCount
            Get #varFile1, lngStart, strBuffer1
            Get #varFile2, lngStart, strBuffer2

            If strBuffer1 <> strBuffer2 Then
                CompareFiles = False
                Exit For
            End If

            lngStart = lngStart + 10000
        Next lngL

        'Restblöcke lesen und vergleichen
        strBuffer1 = String$(lngRest, 0)
        strBuffer2 = String$(lngRest, 0)
        Get #varFile1, lngStart, strBuffer1
        Get #varFile2, lngStart, strBuffer2

        If strBuffer1 <> strBuffer2 Then
            CompareFiles = False
        End If

    End If

    Close

CompareFilesError:

End Function

'* FF04 ****************************************************
'Description:  Den Dateinamen aus einer Dateiangabe extrahieren
'Parameters:   strFile
'API-Calls:
'References:
'Functions:
'Classes:
'Types:
'Enums:
'Constants:
'Return:       String
'* FF04 ****************************************************
Public Function GetNameFromFile(ByVal strFile As String) As String
    ' Comments:
    ' Params  : strFile
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    GetNameFromFile = Mid(strFile, InStrRev(strFile, "\") + 1)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basFileFolder.GetNameFromFile"
    Resume PROC_EXIT

End Function

'* FF03 ****************************************************
'Description:  Den Ordnernamen aus einer Dateiangabe extrahieren
'Parameters:   strFile
'API-Calls:
'References:
'Functions:
'Classes:
'Types:
'Enums:
'Constants:
'Return:       String
'* FF03 ****************************************************
Public Function GetPathFromFile(ByVal strFile As String) As String
    ' Comments:
    ' Params  : strFile
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    GetPathFromFile = Left(strFile, InStrRev(strFile, "\"))

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basFileFolder.GetPathFromFile"
    Resume PROC_EXIT

End Function

''* FF18.1 **************************************************
''Description:  Ordner oder Dateien auswählen
''Parameters:   lngDialogType , [lngDialogView], [strTitle], [strInitial], [bolAllowMultiple], [strFilterDesc], [strFilterExt]
''API -Calls:
''References:   Office Object Library (MSO.DLL)
''Functions:
''Classes:
''Types:
''Enums:
''Constants:
''Return:       String
''* FF18.1 **************************************************
'Public Function GetFileOrFolder(ByVal lngDialogType As MsoFileDialogType, Optional ByVal strTitle As String, Optional ByVal strInitial As String, Optional ByVal bolAllowMultiple As Boolean, Optional ByVal strFilterDesc As String, Optional ByVal strFilterExt As String) As String
'    ' Comments:
'    ' Params  : lngDialogType
'    '           strTitle
'    '           strInitial
'    '           bolAllowMultiple
'    '           strFilterDesc
'    '           strFilterExt
'    ' Returns : String
'    ' Modified:
'
'    Dim objFD As FileDialog
'    Dim intI As Integer
'
'    On Error Resume Next
'
'    ' Unterstützt werden nur
'    ' msoFileDialogOpen, msoFileDialogFilePicker und
'    ' msoFileDialogFolderPicker
'
'    Set objFD = Application.FileDialog(lngDialogType)
'
'    ' Setzen der Dateifilter
'
'    objFD.Filters.Clear
'
'    If strFilterDesc <> "" And strFilterExt <> "" Then
'        objFD.Filters.Add strFilterDesc, strFilterExt
'    End If
'
'    ' Setzen von Multi-Select
'    objFD.AllowMultiSelect = bolAllowMultiple
'
'    ' Setzen der Caption
'    If strTitle > "" Then
'        objFD.Title = strTitle
'    End If
'
'    ' Setzen des Start-Directories
'    If strInitial > "" Then
'        objFD.InitialFileName = strInitial
'    End If
'
'    Call objFD.Show
'
'    ' Rückgabe einer Semikolon getrennten Liste
'    ' der Dateinamen
'    If objFD.SelectedItems.count > 0 Then
'
'        For intI = 1 To objFD.SelectedItems.count
'
'            GetFileOrFolder = GetFileOrFolder & Nz(CStr(objFD.SelectedItems(intI)), "") & ";"
'
'        Next intI
'
'        GetFileOrFolder = Left(GetFileOrFolder, Len(GetFileOrFolder) - 1)
'
'    End If
'
'    Set objFD = Nothing
'
'End Function

