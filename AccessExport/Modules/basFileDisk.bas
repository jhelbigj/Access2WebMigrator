Attribute VB_Name = "basFileDisk"
' Module     : basFileDisk
' Description:
' Procedures : AddLineNumbersToFile(strSource As String, strDestination As String, intLineStart As Integer, intLineIncrement As Integer)
'              AppendToTextFile(strFile As String, strText As String) As Boolean
'              AvailableDrives(ByRef astrDrives() As String) As Boolean
'              CopyDirectory(strSource As String, strDestination As String, Optional strMask As String = "*.*") As Long
'              CopyFile(strSource As String, strDestination As String) As Boolean
'              CountLinesInTextFile(strFile As String, fSkipBlankLines As Boolean) As Long
'              CreateFileFromText(strFileName As String, strText As String) As Boolean
'              DirectoriesToArray(ByVal strDirectory As String, ByVal fIncludeReadOnly As Boolean, ByVal fIncludeHidden As Boolean, ByRef astrDirectories() As String) As Integer
'              DirectoryExists(strDirectory As String) As Boolean
'              DirectoryExistsUNC(ByVal strFolder As String) As Boolean
'              DriveExists(ByVal strLetter As String) As Boolean
'              FileExists(strFileName As String) As Boolean
'              FilesInSubFoldersToArray(ByVal strDirectory As String, ByVal strMask As String, ByVal fIncludeHidden As Boolean, ByVal fIncludeSystem As Boolean, ByRef astrFiles() As String) As Integer
'              FilesToArray(ByVal strDirectory As String, ByVal strMask As String, ByVal fIncludeHidden As Boolean, ByVal fIncludeSystem As Boolean, ByRef astrFiles() As String) As Integer
'              FilesToArrayRecursive(ByVal strDirectory As String, ByVal strMask As String, ByVal lngAttributes As Long, ByRef intFiles As Integer, ByRef astrFiles() As String) As Integer
'              GetNamePart(strFile As String) As String
'              GetPathPart(strFile As String) As String
'              IsAttributeSet(strFileName As String, lngAttr As Long) As Boolean
'              KillFile(strFile As String) As Boolean
'              MakeFolder(strFolder As String) As Boolean
'              MakeSubFolders(strFolder As String) As Boolean
'              MoveFile(strFile As String, strDestination As String) As Boolean
'              ParsePath(ByVal strIn As String, ByRef strDrive As String, ByRef strPath As String, ByRef strFileName As String, ByRef strExtension As String)
'              PurgeFile(strFile As String) As Boolean
'              ReadFileBytes(ByVal strFile As String, ByVal lngBytes As Long, ByVal lngStart As Long, ByRef abytBuffer() As Byte) As Long
'              ReadFileContents(strFile As String) As Variant
'              ReadFileText(ByVal strFile As String, ByVal lngChars As Long, ByVal lngStart As Long) As String
'              ReadTextFileToArray(ByVal strFile As String, ByRef astrText() As String) As Long
'              RenameFile(strSource As String, strDestination As String) As Boolean
'              SetFileAttributes(strFileName As String, fNormal As Boolean, fReadOnly As Boolean, fHidden As Boolean, fSystem As Boolean) As Long
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

' Copyright (c) FMS, Inc.        www.fmsinc.com
' Licensed to owners of Total Visual SourceBook
'
' Module      : modFileDisk
' Description : File, directory and disk manipulation routines to copy, delete, and move files, folder and subfolders
'               Visual Basic offers many built-in commands and functions for working with files and disks.
' Source      : Total Visual SourceBook

Public Sub AddLineNumbersToFile(strSource As String, strDestination As String, intLineStart As Integer, intLineIncrement As Integer)
    ' Comments: Adds line numbers to a text file
    ' Params  : strSource         File to read
    '           strDestination    File to write to
    '           intLineStart      Value to start numbering at
    '           intLineIncrement  Value to increment line numbers by
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim lngSourceFile As Long
    Dim lngDestinationFile As Long
    Dim strOneLine As String
    Dim intCounter As Integer

    ' Start the counter at the appropriate place
    intCounter = intLineStart

    ' Open the source file
    lngSourceFile = FreeFile
    Open strSource For Input Access Read As #lngSourceFile

    ' Open the destination file
    lngDestinationFile = FreeFile
    Open strDestination For Output Access Write As #lngDestinationFile

    ' Scan the source file, adding line numbers as necessary
    Do Until EOF(lngSourceFile)
        intCounter = intCounter + intLineIncrement
        Line Input #lngSourceFile, strOneLine
        Print #lngDestinationFile, intCounter & ":", strOneLine
    Loop

    ' Close both files
    Close #lngSourceFile
    Close #lngDestinationFile

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.AddLineNumbersToFile"
    Resume PROC_EXIT
End Sub

Public Function AppendToTextFile(strFile As String, strText As String) As Boolean
    ' Comments: Appends the supplied string to the named text file
    ' Params  : strFile           Path and name of the file
    '           strText           Text to append
    ' Returns : True if successful
    ' Source  : Total Visual SourceBook

    Dim fOK As Boolean
    Dim intFile As Integer

    On Error GoTo Err_Handler

    fOK = False
    ' Get a free file handle
    intFile = FreeFile

    ' Open the file in append mode, write to it, and close it
    Open strFile For Append As #intFile
    Print #intFile, strText
    Close #intFile

    fOK = True

PROC_EXIT:
    AppendToTextFile = fOK
    Exit Function

Err_Handler:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.AppendToTextFile"
    Resume PROC_EXIT
End Function

Public Function AvailableDrives(ByRef astrDrives() As String) As Boolean
    ' Comments: Determines which drives are currently available
    ' Sets    : astrDrives()          Drive letters which are available
    ' Returns : True if successfully retrieved, False if not
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim intCounter As Integer
    Dim strLetter As String

    ' Assume failure
    AvailableDrives = False

    ReDim astrDrives(0)

    ' List which drives exist from A to Z
    For intCounter = 0 To 25
        strLetter = Chr(Asc("A") + intCounter)
        If DriveExists(strLetter) Then
            If astrDrives(UBound(astrDrives)) <> "" Then
                ReDim Preserve astrDrives(UBound(astrDrives) + 1)
            End If
            astrDrives(UBound(astrDrives)) = strLetter
        End If
    Next intCounter

    AvailableDrives = True

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.AvailableDrives"
    Resume PROC_EXIT
End Function

Public Function CopyDirectory(strSource As String, strDestination As String, Optional strMask As String = "*.*") As Long
    ' Comments: Copies all the files from one directory (folder) to another
    '           Note: does not copy files in sub-directories
    ' Params  : strSource         Source directory
    '           strDestination    Destination directory (this is created if it doesn't already exist)
    '           strMask           By default, all the files *.* are copied, but this can be set to limit the type such as *.MDB
    ' Returns : Number of files copied
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strSourceFolder As String
    Dim strDestFolder As String
    Dim intCount As Integer
    Dim strFileName As String
    Dim fOK As Boolean

    ' Number of files copied
    intCount = 0

    ' Add trailing slash if folder doesn't already have it
    strSourceFolder = strSource
    If Right$(strSourceFolder, 1) <> "\" Then
        strSourceFolder = strSourceFolder & "\"
    End If

    strDestFolder = strDestination
    If Right$(strDestFolder, 1) <> "\" Then
        strDestFolder = strDestFolder & "\"
    End If

    ' Check to see if destination folder exists.  If it doesn't, create it.
    fOK = True
    If Len(Dir(strDestFolder)) = 0 Then
        On Error Resume Next
        MkDir strDestFolder
        fOK = (Err.Number = 0)
        If Not fOK Then
            MsgBox "Folder " & strDestFolder & " could not be created so files could not be copied there."
        End If
        On Error GoTo PROC_ERR
    End If

    If fOK Then
        ' Add *.* wildcard to the folder
        strFileName = Dir(strSourceFolder & strMask)

        ' Loop through the folder entries
        Do While strFileName <> ""
            ' Call the CopyFile routine
            If CopyFile(strSourceFolder & strFileName, strDestFolder & strFileName) Then
                ' Increment the number of files copied
                intCount = intCount + 1
                ' Get the next file name
                strFileName = Dir
            Else
                ' Copy failed, so exit the loop
                Exit Do
            End If
        Loop
    End If

    ' Return the number of files copied
    CopyDirectory = intCount

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.CopyDirectory"
    Resume PROC_EXIT
End Function

Public Function CopyFile(strSource As String, strDestination As String) As Boolean
    ' Comments: Copies a file
    ' Params  : strSource         Source file
    '           strDestination    Destination file
    ' Returns : True if successful, False otherwise
    ' Source  : Total Visual SourceBook

    Const cintBufferSize As Integer = 4096

    Dim fOK As Boolean
    Dim strBuffer As String * cintBufferSize
    Dim strTempBuffer As String
    Dim intSourceFile As Integer
    Dim intDestinationFile As Integer
    Dim lngCounter As Long

    On Error GoTo Err_Handler

    fOK = False

    ' Open the input file, use readonly mode to avoid placing locks.
    intSourceFile = FreeFile
    Open strSource For Binary Access Read As #intSourceFile

    ' Open the output file
    intDestinationFile = FreeFile
    Open strDestination For Binary As #intDestinationFile

    ' Go through the file, a buffer at a time
    For lngCounter = 1 To LOF(intSourceFile) \ cintBufferSize
        Get #intSourceFile, , strBuffer
        Put #intDestinationFile, , strBuffer
    Next lngCounter

    ' Check for buffer overruns
    lngCounter = LOF(intSourceFile) Mod cintBufferSize

    ' Do the remainder
    If lngCounter > 0 Then
        Get #intSourceFile, , strBuffer
        strTempBuffer = Left$(strBuffer, lngCounter)
        Put #intDestinationFile, , strTempBuffer
    End If

    ' Close and clean up
    Close #intSourceFile
    Close #intDestinationFile

    fOK = True

PROC_EXIT:
    CopyFile = fOK
    Exit Function

Err_Handler:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.CopyFile"
    Resume PROC_EXIT
End Function

Public Function CountLinesInTextFile(strFile As String, fSkipBlankLines As Boolean) As Long
    ' Comments: Count the number of line in a text file
    ' Params  : strFile           Text file to read
    '           fSkipBlankLines   True skips lines when trimmed are zero length strings, False counts all lines
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim lngFile As Long
    Dim lngLines As Long
    Dim strOneLine As String
    Dim fAdd As Boolean

    lngLines = 0

    ' Open the text file
    lngFile = FreeFile
    Open strFile For Input Access Read As #lngFile

    ' Scan the text file line by line
    Do Until EOF(lngFile)
        Line Input #lngFile, strOneLine
        If fSkipBlankLines Then
            strOneLine = Trim$(strOneLine)
            fAdd = (strOneLine <> vbNullString)
        Else
            fAdd = True
        End If
        If fAdd Then
            lngLines = lngLines + 1
        End If
    Loop

    ' Close file
    Close #lngFile

    CountLinesInTextFile = lngLines

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.CountLinesInTextFile"
    Resume PROC_EXIT
End Function

Public Function CreateFileFromText(strFileName As String, strText As String) As Boolean
    ' Comments: Create (save) a file containing the text you provide
    ' Params  : strFileName           File name to create (including full path)
    '           strText               Text to put into the file
    ' Returns : True if successful, False if not
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim intFile As Integer

    ' Assume failure
    CreateFileFromText = False

    If KillFile(strFileName) Then
        intFile = FreeFile

        Open strFileName For Output As #intFile
        Print #intFile, strText
        Close #intFile
        CreateFileFromText = True
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.CreateFileFromText"
    Resume PROC_EXIT
End Function

Public Function DirectoriesToArray(ByVal strDirectory As String, ByVal fIncludeReadOnly As Boolean, ByVal fIncludeHidden As Boolean, ByRef astrDirectories() As String) As Integer
    ' Comments: Populates the passed array with a list of directories in the specified directory (folder)
    ' Params  : strDirectory          Directory to analyze
    '           fIncludeReadonly      True to include read-only directories
    '           fIncludeHidden        True to include hidden directories
    ' Sets    : astrDirectories()     Array of directory names (0-based)
    ' Returns : Number of directories found
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim intCounter As Integer
    Dim strDir As String
    Dim lngAttr As Long
    Dim fInclude As Boolean

    ' Get the correct attributes
    lngAttr = vbDirectory

    If fIncludeReadOnly Then
        lngAttr = lngAttr + vbReadOnly
    End If

    If fIncludeHidden Then
        lngAttr = lngAttr + vbHidden
    End If

    ' Make sure there is a trailing slash
    If Right$(strDirectory, 1) <> "\" Then
        strDirectory = strDirectory & "\"
    End If

    ' Get the first directory entry
    strDir = Dir(strDirectory, lngAttr)

    ' Loop through all entries
    Do Until strDir = ""

        If strDir = "." Or strDir = ".." Then
            ' Don't add the . and .. entries
        ElseIf IsAttributeSet(strDirectory & strDir, vbDirectory) Then
            fInclude = True
            ' Are the correct attributes set?
            If IsAttributeSet(strDirectory, vbHidden) Then
                fInclude = fIncludeHidden
            End If
            If Not fInclude Then
                If IsAttributeSet(strDirectory & strDir, vbReadOnly) Then
                    fInclude = fIncludeReadOnly
                End If
            End If

            If fInclude Then
                ' Grow the array to hold the new entry
                ReDim Preserve astrDirectories(intCounter)
                ' Add the item to the array
                astrDirectories(intCounter) = strDir
                ' Increment the array size counter
                intCounter = intCounter + 1
            End If
        End If

        ' Get the next entry in the directory node
        strDir = Dir
    Loop

    ' Return the number found
    DirectoriesToArray = intCounter

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.DirectoriesToArray"
    Resume PROC_EXIT
End Function

Public Function DirectoryExists(strDirectory As String) As Boolean
    ' Comments: Determines if a directory (folder) exists as specified by drive letter (e.g. C:\)
    ' Params  : strDirectory            Directory (folder) to check
    ' Returns : True if the folder exists, False otherwise
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    DirectoryExists = Len(Dir(strDirectory, vbDirectory)) > 0

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.DirectoryExists"
    Resume PROC_EXIT
End Function

Public Function DirectoryExistsUNC(ByVal strFolder As String) As Boolean
    ' Comments: Determines if a folder (directory) exists including references to universal naming convention (UNC) folders
    ' Params  : strFolder               Folder (directory) to check including UNC references (e.g. \\Server\Share\)
    ' Returns : True if the directory exists, False otherwise
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim objFSO As Object

    Set objFSO = CreateObject("Scripting.FileSystemObject")

    DirectoryExistsUNC = objFSO.FolderExists(strFolder)

    Set objFSO = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basFileDisk.DirectoryExistsUNC"
    Resume PROC_EXIT

End Function

Public Function DriveExists(ByVal strLetter As String) As Boolean
    ' Comments: Determines if a drive letter exists
    ' Params  : strLetter               Drive letter to check
    ' Returns : True if the drive exists, False otherwise
    ' Source  : Total Visual SourceBook

    Dim strDrive As String
    Dim strValue As String

    strDrive = strLetter & ":\"

    On Error Resume Next

    ' See if the root folder of the drive exists.  If so, the drive exists.
    strValue = Dir(strDrive, vbDirectory)

    If Err.Number = 0 Then
        DriveExists = (Len(strValue) > 0)
    Else
        DriveExists = False
    End If

    On Error GoTo 0

End Function

Public Function FileExists(strFileName As String) As Boolean
    ' Comments: Determines if a file name exists (returns TRUE if the file is a folder which exists)
    ' Params  : strFileName           File name to check
    ' Returns : True if the file exists, false otherwise
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim intLen As Integer
    Dim fReturn As Boolean

    fReturn = False

    If strFileName <> vbNullString Then
        On Error Resume Next

        intLen = Len(Dir$(strFileName))
        fReturn = ((Err.Number = 0) And intLen > 0)

        On Error GoTo PROC_ERR
    End If

    FileExists = fReturn

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.FileExists"
    Resume PROC_EXIT
End Function

Public Function FilesInSubFoldersToArray(ByVal strDirectory As String, ByVal strMask As String, ByVal fIncludeHidden As Boolean, ByVal fIncludeSystem As Boolean, ByRef astrFiles() As String) As Integer
    ' Comments: Create a list of all files with their full path in the specified directory and all its subfolders
    ' Params  : strDirectory      Directory to search
    '           strMask           By default, all the files *.* are copied, but this can be set to limit the type such as *.MDB
    '           fIncludeHidden    True to include hidden files
    '           fIncludeSystem    True to include system files
    '           fSubFolder        True to include subfolder, False to only get the specified directory.  For True, files are listed with their path.
    ' Sets    : astrFiles()       Array of file names (with full path) in the directory and subfolders (0-based)
    ' Returns : Number of files in the directory
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim lngAttributes As Long
    Dim intFiles As Integer

    ' Build up the options flag
    lngAttributes = vbNormal

    If fIncludeHidden Then
        lngAttributes = lngAttributes + vbHidden
    End If

    If fIncludeSystem Then
        lngAttributes = lngAttributes + vbSystem
    End If

    ' Make sure there is a trailing slash
    If Right$(strDirectory, 1) <> "\" Then
        strDirectory = strDirectory & "\"
    End If

    If strMask = "" Then
        strMask = "*.*"
    End If

    Call FilesToArrayRecursive(strDirectory, strMask, lngAttributes, intFiles, astrFiles())

    ' Return the count
    FilesInSubFoldersToArray = intFiles

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.FilesInSubFoldersToArray"
    Resume PROC_EXIT
End Function

Public Function FilesToArray(ByVal strDirectory As String, ByVal strMask As String, ByVal fIncludeHidden As Boolean, ByVal fIncludeSystem As Boolean, ByRef astrFiles() As String) As Integer
    ' Comments: Populates the passed array with a list of files in the specified directory
    ' Params  : strDirectory      Directory to search
    '           strMask           By default, all the files *.* are copied, but this can be set to limit the type such as *.MDB
    '           fIncludeHidden    True to include hidden files
    '           fIncludeSystem    True to include system files
    '           fSubFolder        True to include subfolder, False to only get the specified directory.  For True, files are listed with their path.
    ' Sets    : astrFiles()       Array of file names in the directory (0-based)
    ' Returns : Number of files in the directory
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim intCounter As Integer
    Dim strFile As String
    Dim lngAttributes As Long
    Dim strTmpDirectory As String

    ' Build up the options flag
    lngAttributes = vbNormal

    If fIncludeHidden Then
        lngAttributes = lngAttributes + vbHidden
    End If

    If fIncludeSystem Then
        lngAttributes = lngAttributes + vbSystem
    End If

    ' Make sure there is a trailing slash
    strTmpDirectory = strDirectory
    If Right$(strDirectory, 1) <> "\" Then
        strTmpDirectory = strDirectory & "\"
    End If

    If strMask = "" Then
        strMask = "*.*"
    End If

    ' Get the first entry
    strFile = Dir(strTmpDirectory & strMask, lngAttributes)

    ' Loop through each entry
    Do Until strFile = ""
        ' Are there entries left?
        If strFile <> "" Then
            ' Grow the array and add the item
            ReDim Preserve astrFiles(intCounter)
            astrFiles(intCounter) = strFile
            intCounter = intCounter + 1
        End If

        ' Get next file
        strFile = Dir
    Loop

    ' Return the count
    FilesToArray = intCounter

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.FilesToArray"
    Resume PROC_EXIT
End Function

Private Function FilesToArrayRecursive(ByVal strDirectory As String, ByVal strMask As String, ByVal lngAttributes As Long, ByRef intFiles As Integer, ByRef astrFiles() As String) As Integer
    ' Comments: Recursively populates the passed array with a list of files in the specified directory plus all its subfolders
    ' Params  : strDirectory      Directory to read (always has trailing slash)
    '           strMask           By default, all the files *.* are copied, but this can be set to limit the type such as *.MDB
    '           lngAttributes     Attributes that optionally includes hidden and system files
    ' Sets    : intFiles          Total number of files found so far
    '           astrFiles()       Array of file names including directory name (0-based)
    ' Returns : Number of files in the directory
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strFile As String
    Dim astrDirs() As String
    Dim intDirs As Integer
    Dim intDir As Integer

    ' Get the first entry
    strFile = Dir(strDirectory & strMask, lngAttributes)

    ' Loop through each entry
    Do Until strFile = ""
        ' Are there entries left?
        If strFile <> "" Then
            ' Grow the array and add the item
            ReDim Preserve astrFiles(intFiles)
            astrFiles(intFiles) = strDirectory & strFile
            intFiles = intFiles + 1
        End If

        ' Get next file
        strFile = Dir
    Loop

    ' Get each subfolder in the directory
    intDirs = DirectoriesToArray(strDirectory, True, True, astrDirs())

    ' Get the list of files in each of the subfolders by recursively calling this procedure
    For intDir = 0 To intDirs - 1
        intFiles = FilesToArrayRecursive(strDirectory & astrDirs(intDir) & "\", strMask, lngAttributes, intFiles, astrFiles())
    Next intDir

    ' Return the count
    FilesToArrayRecursive = intFiles

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.FilesToArrayRecursive"
    Resume PROC_EXIT
End Function

Public Function GetNamePart(strFile As String) As String
    ' Comments: Returns the name and extension of a fully qualified file name
    ' Params  : strFile           Path and name to parse
    ' Returns : File name + extension
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim intPos As Integer
    Dim strName As String

    ' Find the last slash and grab what's after it
    intPos = InStrRev(strFile, "\")

    If intPos = 0 Then
        ' There's no slash, so check to see if it's the drive without a slash (e.g. C:FileName.txt returns C:)
        If Mid$(strFile, 2, 1) = ":" Then
            intPos = 2
        End If
    End If

    If intPos > 0 Then
        strName = Mid$(strFile, intPos + 1)
    Else
        strName = strFile
    End If

    GetNamePart = strName

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.GetNamePart"
    Resume PROC_EXIT
End Function

Public Function GetPathPart(strFile As String) As String
    ' Comments: Returns the path part of a string
    ' Params  : strFile           String to parse
    ' Returns : Path part
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim intPos As Integer
    Dim strPath As String

    ' Find the last slash and grab what's before it including the trailing slash
    intPos = InStrRev(strFile, "\")

    If intPos = 0 Then
        ' There's no slash, so check to see if it's the drive without a slash (e.g. C:FileName.txt returns C:)
        If Mid$(strFile, 2, 1) = ":" Then
            intPos = 2
        End If
    End If

    If intPos > 0 Then
        strPath = Left$(strFile, intPos)
    End If

    ' Return the value
    GetPathPart = strPath

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.GetPathPart"
    Resume PROC_EXIT
End Function

Public Function IsAttributeSet(strFileName As String, lngAttr As Long) As Boolean
    ' Comments: Determines if the specified attribute is set on the specified file.
    ' Params  : strFileName       Fully qualified path and name of the file to check.
    '           lngAttr           One of vbNormal (0), vbReadOnly (1), vbHidden (2), vbSystem (4)
    ' Returns : True if the specified attribute is set, False otherwise
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    If (GetAttr(strFileName) And lngAttr) = lngAttr Then
        IsAttributeSet = True
    Else
        IsAttributeSet = False
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.IsAttributeSet"
    Resume PROC_EXIT
End Function

Public Function KillFile(strFile As String) As Boolean
    ' Comments: Deletes the named file, handling errors if the file does not exist
    ' Params  : strFile           Path and name of the file to delete
    ' Returns : True if the file no longer exists, False if it couldn't be deleted
    ' Source  : Total Visual SourceBook

    Dim fKilled As Boolean

    On Error Resume Next

    Kill strFile

    Select Case Err.Number
        Case 0, 53
            ' Error 53 File not found occurs if the file doesn't exist, which is okay since it's already gone.
            fKilled = True
        Case Else
            fKilled = False
    End Select

    KillFile = fKilled

End Function

Public Function MakeFolder(strFolder As String) As Boolean
    ' Comments: Create a folder (directory) if it doesn't already exist.
    '           The folder to create must be in a folder that already exists.
    ' Params  : strFolder            Folder to make
    ' Returns : True if the folder is created, False if it couldn't be created
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim fOK As Boolean

    fOK = False

    If Len(Dir$(strFolder, vbDirectory)) = 0 Then
        On Error Resume Next
        ' Command to make directory
        MkDir strFolder
        fOK = (Err.Number = 0)
        If Not fOK Then
            MsgBox "Folder " & strFolder & " could not be created." & vbCrLf & Err.Description
        End If
    Else
        fOK = True
    End If

    MakeFolder = fOK

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.MakeFolder"
    Resume PROC_EXIT
End Function

Public Function MakeSubFolders(strFolder As String) As Boolean
    ' Comments: Create a folder (directory) and subfolders if it doesn't already exist
    '           The basic MkDir command only creates a folder in a folder that already exists.
    ' Params  : strFolder            Folder to make (e.g. C:\Folder\SubFolder\SubSubFolder); drive must exist
    ' Returns : True if the folder is created, False if it couldn't be created
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim fOK As Boolean
    Dim intPos As Integer
    Dim strLevel As String
    Dim strRemain As String

    fOK = False

    ' Start from root and go through all the levels
    intPos = InStr(strFolder, "\")
    If intPos > 0 Then
        ' Get root level, which must already exist
        strLevel = Left$(strFolder, intPos)
        strRemain = Mid$(strFolder, intPos + 1)
        Do While (strRemain <> "")
            ' Find the next folder
            intPos = InStr(strRemain, "\")
            If intPos = 0 Then
                strLevel = strLevel & strRemain
                strRemain = ""
            Else
                strLevel = strLevel & Left$(strRemain, intPos)
                strRemain = Mid$(strRemain, intPos + 1)
            End If

            ' Create the folder
            If Len(Dir$(strLevel, vbDirectory)) = 0 Then
                On Error Resume Next
                ' Command to make directory
                MkDir strLevel
                fOK = (Err.Number = 0)
                If Not fOK Then
                    MsgBox "Folder " & strLevel & " could not be created." & vbCrLf & Err.Description
                    Exit Do
                End If
            End If
        Loop
    End If

    MakeSubFolders = fOK

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.MakeSubFolders"
    Resume PROC_EXIT
End Function

Public Function MoveFile(strFile As String, strDestination As String) As Boolean
    ' Comments: Moves the specified file to a new destination.
    '           If you use the VB Name function with the same file name for the source and destination arguments, but specify a different directory, the Name function actually moves the file. This procedure uses that behavior to move a file.  Note that the destination file must not already exist. Use the FileExists function to determine if the file referenced by strDestination already exists. If so, delete it with the KillFile function.
    ' Params  : strFile           Fully qualified path and name of the file to move
    '           strDestination    Path of the folder to move to. Note that the destination file must not already exist
    ' Returns : True if moved, False if failed
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strFileOnly As String
    Dim strFolder As String

    ' Assume failure
    MoveFile = False

    ' Get the source file name with no path
    strFileOnly = GetNamePart(strFile)

    strFolder = strDestination
    If Right$(strFolder, 1) <> "\" Then
        strFolder = strFolder & "\"
    End If

    ' Use name to move it. (Name with the same file name moves the file)
    Name strFile As strFolder & strFileOnly

    MoveFile = True

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.MoveFile"
    Resume PROC_EXIT
End Function

Public Sub ParsePath(ByVal strIn As String, ByRef strDrive As String, ByRef strPath As String, ByRef strFileName As String, ByRef strExtension As String)
    ' Comments: Parses the passed full path into its component parts
    ' Params  : strIn             Fully qualified path to parse
    ' Sets    : strDrive          Set to the drive letter
    '           strPath           Set to the path
    '           strFileName       Set to the file name (without the extension)
    '           strExtension      Set to the file's extension
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strTmp As String
    Dim intPos As Integer

    strTmp = strIn
    strDrive = ""
    strPath = ""
    strFileName = ""
    strExtension = ""

    ' Look for the colon to find the drive
    If Mid$(strTmp, 2, 1) = ":" Then
        strDrive = Left$(strTmp, 2)

        ' Keep the remaining string
        strTmp = Mid$(strTmp, 3)
    End If

    ' Get file extension
    intPos = InStrRev(strTmp, ".")
    If intPos > 0 Then
        strExtension = Mid$(strTmp, intPos + 1)
        strTmp = Left$(strTmp, intPos - 1)
    End If

    intPos = InStrRev(strTmp, "\")
    If intPos > 0 Then
        strFileName = Mid$(strTmp, intPos + 1)
        strPath = Left$(strTmp, intPos)
    Else
        strFileName = strTmp
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.ParsePath"
    Resume PROC_EXIT
End Sub

Public Function PurgeFile(strFile As String) As Boolean
    ' Comments: Replaces a file's contents with space characters for security.
    '           When you a delete a DOS file (with the Kill command, or though the operating system or the DOS DEL command), its contents are not removed from the disk. Instead, the file is marked as deleted, and the contents remain on the disk until the space is needed by other files. This can lead to a potential security problem. To solve this, you must fill the file with blank contents, and the delete it. This function accomplishes that process.
    ' Params  : strFile           Path and name of file to purge
    ' Returns : True if successful, False otherwise
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Const cintBlockSize As Integer = 2048

    Dim strPurge1 As String
    Dim strPurge2 As String
    Dim lngCount As Long
    Dim lngFile As Long
    Dim lngCounter As Long
    Dim lngPos As Long

    ' Build up a string of padding characters
    strPurge1 = String(cintBlockSize, "X")
    strPurge2 = String(cintBlockSize, " ")

    ' Get a handle and open the file
    lngFile = FreeFile
    Open strFile For Binary As lngFile

    ' Get the buffer boundary
    lngCount = (LOF(lngFile) \ cintBlockSize) + 1

    ' Walk through all characters
    For lngCounter = 1 To lngCount
        ' Go to the position
        lngPos = Seek(lngFile)
        ' Place the pad characters
        Put lngFile, , strPurge1
        Put lngFile, lngPos, strPurge2

    Next lngCounter

    ' Close the file and delete it
    Close lngFile
    Kill strFile

    PurgeFile = True

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.PurgeFile"
    Resume PROC_EXIT
End Function

Public Function ReadFileBytes(ByVal strFile As String, ByVal lngBytes As Long, ByVal lngStart As Long, ByRef abytBuffer() As Byte) As Long
    ' Comments: Retrieve the specified number of bytes from a file (can be any type of file including binary and text files)
    ' Params  : strFile             File to read from
    '           lngBytes            Number of bytes to read
    '           lngStart            Starting byte to read from (use 1 to start from the beginning)
    ' Sets    : abytBuffer()        Buffer (array) to read the bytes into
    ' Returns : Actual number of bytes read
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim intFile As Integer
    Dim lngLen As Long
    Dim lngActualRead As Long

    ' Get handle for opening the file
    intFile = FreeFile

    ' Open the file for input
    Open strFile For Binary As intFile

    ' Get the length of the file
    lngLen = LOF(intFile)

    ' Check to see if there is more data to read from the file
    If lngStart < lngLen Then
        ' Check to see if we are attempting to read past the end of the file
        If lngStart + lngBytes < lngLen Then
            lngActualRead = lngBytes
        Else
            ' If we are attempting to read more data than is left in the file, calculate how much data we should read
            lngActualRead = lngLen - (lngStart - 1)
        End If

        ' Create the buffer to hold the data
        ReDim abytBuffer(lngActualRead - 1) As Byte

        ' Read the selected portion of the file
        Get intFile, lngStart, abytBuffer
    Else
        ' If we attempted to read past the end of file, return zero bytes read
        lngActualRead = 0
    End If

    Close intFile

    ' Return the number of bytes read
    ReadFileBytes = lngActualRead

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.ReadFileBytes"
    Resume PROC_EXIT
End Function

Public Function ReadFileContents(strFile As String) As Variant
    ' Comments: Opens the named file and returns its contents as a variant
    ' Params  : strFile           Path and name of file to open
    ' Returns : Variant holding file contents or <error> if an error occurs
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim intFile As Integer
    Dim varOut As Variant

    ' Get a handle an open the file
    intFile = FreeFile

    ' Open the file
    Open strFile For Input As #intFile

    ' Get the contents of the file
    varOut = Input(LOF(intFile), #intFile)

    ' Close the file and return the contents
    Close #intFile

    ReadFileContents = varOut

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.ReadFileContents"
    Resume PROC_EXIT
End Function

Public Function ReadFileText(ByVal strFile As String, ByVal lngChars As Long, ByVal lngStart As Long) As String
    ' Comments: Read the specified number of characters from a text file
    ' Params  : strFile             File to read from
    '           lngChars            Number of characters to read
    '           lngStart            Starting character to read from (use 1 to start from the beginning)
    ' Returns : String containing the retrieved characters
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim intFile As Integer
    Dim lngLen As Long
    Dim lngActualRead As Long
    Dim strText As String

    ' Get handle for opening the file
    intFile = FreeFile

    ' Open the file for input
    Open strFile For Input As intFile

    ' Get the length of the file
    lngLen = LOF(intFile)

    ' Check to see if there is more data to read from the file
    If lngStart < lngLen Then
        ' Check to see if we are attempting to read past the end of the file
        If lngStart + lngChars < lngLen Then
            lngActualRead = lngChars
        Else
            ' If we are attempting to read more data than is left in the file, calculate how much data we should read
            lngActualRead = lngLen - (lngStart - 1)
        End If

        ' Read the selected portion of the file
        strText = Input(LOF(intFile), intFile)
        strText = Mid$(strText, lngStart, lngChars)
    Else
        ' Nothing to read
        strText = ""
    End If

    Close intFile

    ' Return the number of bytes read
    ReadFileText = strText

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.ReadFileText"
    Resume PROC_EXIT
End Function

Public Function ReadTextFileToArray(ByVal strFile As String, ByRef astrText() As String) As Long
    ' Comments: Reads a text file into an array of strings
    ' Params  : strFile             Full path to the text file to read
    ' Sets    : astrText()          Array (0 based) of text lines
    ' Returns : Total number of lines retrieved
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim intFile As Integer
    Dim lngLines As Long

    ' Get available handle to file
    intFile = FreeFile

    ' Open file for reading
    Open strFile For Input As intFile

    ReDim astrText(0)
    lngLines = 0
    Do While Not EOF(intFile)
        ReDim Preserve astrText(lngLines)
        Line Input #intFile, astrText(lngLines)
        lngLines = lngLines + 1
    Loop

    ' Close the file
    Close intFile

    ReadTextFileToArray = lngLines

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.ReadTextFileToArray"
    Resume PROC_EXIT
End Function

Public Function RenameFile(strSource As String, strDestination As String) As Boolean
    ' Comments: Rename a file or directory (folder)
    ' Params  : strSource         Source file or folder name
    '           strDestination    Destination file or folder name
    ' Returns : True if successful, False otherwise
    ' Source  : Total Visual SourceBook

    Dim fOK As Boolean

    fOK = False

    On Error Resume Next

    ' Delete new file if it exists.  Ignore error if it doesn't exist or couldn't be deleted.
    Kill strDestination
    Err.Clear

    ' Try to rename the file
    Name strSource As strDestination

    fOK = (Err.Number = 0)
    If Not fOK Then
        MsgBox "File could not be renamed to " & strDestination & vbCrLf & "Error: " & Err.Number & ". " & Err.Description
    End If

    On Error GoTo 0

    RenameFile = fOK

End Function

Public Function SetFileAttributes(strFileName As String, fNormal As Boolean, fReadOnly As Boolean, fHidden As Boolean, fSystem As Boolean) As Long
    ' Comments: Sets the specified attributes on the specified file
    ' Params  : strFileName       Fully qualified path and name of the file
    '           fNormal           True to attribute the file as Normal
    '           fReadOnly         True to attribute the file as ReadOnly
    '           fHidden           True to attribute the file as Hidden
    '           fSystem           True to attribute the file as System
    ' Returns : New attributes of the file as a long
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim lngAttr As Long

    ' Build up the attributes integer
    If fNormal Then
        lngAttr = lngAttr + vbNormal
    End If

    If fReadOnly Then
        lngAttr = lngAttr + vbReadOnly
    End If

    If fHidden Then
        lngAttr = lngAttr + vbHidden
    End If

    If fSystem Then
        lngAttr = lngAttr + vbSystem
    End If

    ' Call the VBA SetAttr command to do the actual work
    SetAttr strFileName, lngAttr

    ' Return the new attributes
    lngAttr = GetAttr(strFileName)

    SetFileAttributes = lngAttr

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modFileDisk.SetFileAttributes"
    Resume PROC_EXIT
End Function

