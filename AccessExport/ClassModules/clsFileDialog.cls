VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsFileDialog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Module     : clsFileDialog
' Description:
' Procedures : Class_Initialize()
'              Get SelectedFiles() As Collection
'              Get Flag() As Long
'              Let flags(lngFlags As genDialogFlags)
'              Get FileName() As String
'              Let FileName(ByVal strFileName As String)
'              Get FileTitle() As String
'              Let FileTitle(ByVal strFileTitle As String)
'              Get DefaultExt() As String
'              Let DefaultExt(ByVal strDefaultExt As String)
'              AddFilter(ByVal strFileType As String, ByVal strExtension As String)
'              Get DialogTitle() As String
'              Let DialogTitle(ByVal vNewValue As String)
'              Get hwnd() As Long
'              Let hwnd(ByVal vNewValue As Long)
'              Get InitDir() As String
'              Let InitDir(ByVal vNewValue As String)
'              ShowOpen() As String
'              ShowSave() As String
'              GetMultipleFiles(ByRef strDir As String, ByRef arrFiles() As String, ByRef lngFileCount As Long)
'              TrimNull(ByVal Item As String) As String
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Private Const mcOFN_ALLOWMULTISELECT = &H200
Private Const mcOFN_CREATEPROMPT = &H2000
Private Const mcOFN_ENABLEHOOK = &H20
Private Const mcOFN_ENABLETEMPLATE = &H40
Private Const mcOFN_ENABLETEMPLATEHANDLE = &H80
Private Const mcOFN_EXPLORER = &H80000
Private Const mcOFN_EXTENSIONDIFFERENT = &H400
Private Const mcOFN_FILEMUSTEXIST = &H1000
Private Const mcOFN_HIDEREADONLY = &H4
Private Const mcOFN_LONGNAMES = &H200000
Private Const mcOFN_NOCHANGEDIR = &H8
Private Const mcOFN_NODEREFERENCELINKS = &H100000
Private Const mcOFN_NOLONGNAMES = &H40000
Private Const mcOFN_NONETWORKBUTTON = &H20000
Private Const mcOFN_NOREADONLYRETURN = &H8000
Private Const mcOFN_NOTESTFILECREATE = &H10000
Private Const mcOFN_NOVALIDATE = &H100
Private Const mcOFN_OVERWRITEPROMPT = &H2
Private Const mcOFN_PATHMUSTEXIST = &H800
Private Const mcOFN_READONLY = &H1
Private Const mcOFN_SHAREAWARE = &H4000
Private Const mcOFN_SHAREFALLTHROUGH = 2
Private Const mcOFN_SHARENOWARN = 1
Private Const mcOFN_SHAREWARN = 0
Private Const mcOFN_SHOWHELP = &H10

Public Enum genDialogFlags
    dfAllowMultiselect = mcOFN_ALLOWMULTISELECT
    dfCreatePrompt = mcOFN_CREATEPROMPT
    dfEnableHook = mcOFN_ENABLEHOOK
    dfEnableTemplate = mcOFN_ENABLETEMPLATE
    dfEnableTemplateHandle = mcOFN_ENABLETEMPLATEHANDLE
    dfExplorer = mcOFN_EXPLORER
    dfExtensionDifferent = mcOFN_EXTENSIONDIFFERENT
    dfFileMustExist = mcOFN_FILEMUSTEXIST
    dfHideReadOnly = mcOFN_HIDEREADONLY
    dfLongNames = mcOFN_LONGNAMES
    dfNoChangeDir = mcOFN_NOCHANGEDIR
    dfNoDereferenceLinks = mcOFN_NODEREFERENCELINKS
    dfNoLongNames = mcOFN_NOLONGNAMES
    dfNoNetworkButton = mcOFN_NONETWORKBUTTON
    dfNoReadOnlyReturn = mcOFN_NOREADONLYRETURN
    dfNoTestFileCreate = mcOFN_NOTESTFILECREATE
    dfNoValidate = mcOFN_NOVALIDATE
    dfOverwritePrompt = mcOFN_OVERWRITEPROMPT
    dfPathMustExist = mcOFN_PATHMUSTEXIST
    dfReadOnly = mcOFN_READONLY
    dfShareAware = mcOFN_SHAREAWARE
    dfShareFallThrough = mcOFN_SHAREFALLTHROUGH
    dfShareNoWarn = mcOFN_SHARENOWARN
    dfShareWarn = mcOFN_SHAREWARN
    dfShowHelp = mcOFN_SHOWHELP
End Enum

Private Type mtypTpOpenFileName
    lngStructSize As Long
    lngHWndOwner As Long
    lngInstance As Long
    strFilter As String
    strCustomFilter As String
    lngMaxCustFilter As Long
    lngFilterIndex As Long
    strFile As String
    lngMaxFile As Long
    strFileTitle As String
    lngMaxTitle As Long
    strInitialDir As String
    strDialogTitle As String
    lngFlags As Long
    lngFileOffset As Integer
    lngFileExtension As Integer
    strDefFileExt As String
    lngCustData As Long
    lngHook As Long
    strTemplateName As String
End Type

Private mTypOFN As mtypTpOpenFileName

Private Declare PtrSafe Function GetOpenFileName Lib "comdlg32.dll" Alias "GetOpenFileNameA" (pOpenfilename As mtypTpOpenFileName) As Long

Private Declare PtrSafe Function GetSaveFileName Lib "comdlg32.dll" Alias "GetSaveFileNameA" (pOpenfilename As mtypTpOpenFileName) As Long

Private m_strFileName As String
Private m_strFileTitle As String
Private mstr_strFilter As String
Private m_strDefaultExt As String
Private m_strInitDir As String
Private m_lngFlags As Long
Private mcol_colFiles As Collection

Private Sub Class_Initialize()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    With mTypOFN
        .lngFilterIndex = 1
        .lngStructSize = Len(mTypOFN)
    End With

    Set mcol_colFiles = New Collection

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Property Get SelectedFiles() As Collection

    On Error GoTo PROC_ERR

    Set SelectedFiles = mcol_colFiles

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get Flag() As Long

    On Error GoTo PROC_ERR

    Flag = m_lngFlags

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let flags(lngFlags As genDialogFlags)

    On Error GoTo PROC_ERR

    m_lngFlags = lngFlags

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get FileName() As String

    On Error GoTo PROC_ERR

    FileName = m_strFileName

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let FileName(ByVal strFileName As String)

    On Error GoTo PROC_ERR

    m_strFileName = strFileName

    mTypOFN.strFile = strFileName & Space$(1024 - Len(strFileName)) & vbNullChar & vbNullChar

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get FileTitle() As String

    On Error GoTo PROC_ERR

    FileTitle = m_strFileTitle

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let FileTitle(ByVal strFileTitle As String)

    On Error GoTo PROC_ERR

    m_strFileTitle = strFileTitle

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get DefaultExt() As String

    On Error GoTo PROC_ERR

    DefaultExt = m_strDefaultExt

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let DefaultExt(ByVal strDefaultExt As String)

    On Error GoTo PROC_ERR

    m_strDefaultExt = strDefaultExt

    mTypOFN.strDefFileExt = strDefaultExt & vbNullChar & vbNullChar

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Sub AddFilter(ByVal strFileType As String, ByVal strExtension As String)
    ' Comments:
    ' Params  : strFileType
    '           strExtension
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strNewFilter As String

    If InStr(1, strFileType, "(*.") > 0 Then
        strNewFilter = strFileType & vbNullChar & "*." & strExtension
    Else
        strNewFilter = strFileType & " (*." & strExtension & ")" & vbNullChar & "*." & strExtension
    End If

    mstr_strFilter = mstr_strFilter & strNewFilter & vbNullChar

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Property Get DialogTitle() As String

    On Error GoTo PROC_ERR

    DialogTitle = mTypOFN.strDialogTitle

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let DialogTitle(ByVal vNewValue As String)

    On Error GoTo PROC_ERR

    mTypOFN.strDialogTitle = vNewValue

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get hwnd() As Long

    On Error GoTo PROC_ERR

    hwnd = mTypOFN.lngHWndOwner

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let hwnd(ByVal vNewValue As Long)

    On Error GoTo PROC_ERR

    mTypOFN.lngHWndOwner = vNewValue

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get InitDir() As String

    On Error GoTo PROC_ERR

    InitDir = m_strInitDir

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let InitDir(ByVal vNewValue As String)

    On Error GoTo PROC_ERR

    m_strInitDir = vNewValue

    mTypOFN.strInitialDir = vNewValue & vbNullChar & vbNullChar

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Function ShowOpen() As String
    ' Comments:
    ' Params  :
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strBuffer As String
    Dim lngRet As Long
    Dim lngFileSize As Long
    Dim astrRrFiles() As String
    Dim strDir As String
    Dim lngFileCount As Long
    Dim lngL As Long

    With mTypOFN

        .lngFlags = m_lngFlags

        If (.lngFlags And mcOFN_ALLOWMULTISELECT) = mcOFN_ALLOWMULTISELECT Then
            .lngFlags = .lngFlags Or mcOFN_EXPLORER
            lngFileSize = 8192
        Else
            lngFileSize = 1024
        End If

        .strFilter = Left(mstr_strFilter, Len(mstr_strFilter) - 1) & vbNullChar & vbNullChar

        .strFile = m_strFileName & String$(lngFileSize - Len(m_strFileName), 0)

        .lngMaxFile = lngFileSize

        .strFileTitle = m_strFileTitle & String$(lngFileSize - Len(FileTitle), 0)

        .lngMaxTitle = lngFileSize

        lngRet = GetOpenFileName(mTypOFN)

        If lngRet Then

            If (.lngFlags And mcOFN_ALLOWMULTISELECT) Then
                strBuffer = .strFile
            Else
                strBuffer = TrimNull(.strFile)
            End If

            m_strFileName = strBuffer

        End If

        If Len(strBuffer) = 0 Then
            ShowOpen = ""
        ElseIf (.lngFlags And mcOFN_ALLOWMULTISELECT) = mcOFN_ALLOWMULTISELECT Then

            GetMultipleFiles strDir, astrRrFiles(), lngFileCount

            For lngL = 0 To lngFileCount - 1
                mcol_colFiles.Add astrRrFiles(lngL)
            Next lngL

        Else
            mcol_colFiles.Add m_strFileName
            ShowOpen = m_strFileName
        End If

    End With

PROC_EXIT:
    Exit Function

PROC_ERR:
    Err.Raise Err.Number

End Function

Public Function ShowSave() As String
    ' Comments:
    ' Params  :
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strBuffer As String
    Dim lngRet As Long

    With mTypOFN

        .lngFlags = m_lngFlags

        .strFilter = Left(mstr_strFilter, Len(mstr_strFilter) - 1) & vbNullChar & vbNullChar

        .strFile = m_strFileName & String$(1024 - Len(m_strFileName), 0)

        .lngMaxFile = 1024

        .strFileTitle = m_strFileTitle & String$(1024 - Len(FileTitle), 0)

        .lngMaxTitle = 1024

        lngRet = GetSaveFileName(mTypOFN)

        If lngRet Then
            strBuffer = TrimNull(.strFile)
            ShowSave = strBuffer
        End If

    End With

PROC_EXIT:
    Exit Function

PROC_ERR:
    Err.Raise Err.Number

End Function

Private Sub GetMultipleFiles(ByRef strDir As String, ByRef arrFiles() As String, ByRef lngFileCount As Long)
    ' Comments:
    ' Params  : strDir
    '           arrFiles()
    '           lngFileCount
    ' Modified:

    On Error GoTo PROC_ERR

    Dim lngPos As Long
    Dim lngNextPos As Long
    Dim strAllFiles As String

    lngPos = InStr(m_strFileName, vbNullChar & vbNullChar)
    strAllFiles = Left$(m_strFileName, lngPos - 1)
    lngNextPos = InStr(strAllFiles, vbNullChar)

    If lngNextPos <> 0 Then
        ' multi names
        strDir = Mid$(strAllFiles, 1, lngNextPos - 1)

        Do While lngNextPos <> 0
            lngPos = lngNextPos + 1
            lngNextPos = InStr(lngPos, strAllFiles, vbNullChar)
            lngFileCount = lngFileCount + 1
            ReDim Preserve arrFiles(0 To lngFileCount - 1) As String

            If lngNextPos > 0 Then
                arrFiles(lngFileCount - 1) = Mid$(strAllFiles, lngPos, lngNextPos - lngPos)
            Else
                arrFiles(lngFileCount - 1) = Mid$(strAllFiles, lngPos)
            End If

        Loop

    Else
        ' single file
        lngFileCount = 1
        ReDim arrFiles(0)
        lngPos = InStrRev(m_strFileName, "\")

        If lngPos > 0 Then
            strDir = Left$(m_strFileName, lngPos)
            arrFiles(0) = TrimNull(Right$(m_strFileName, Len(m_strFileName) - lngPos))
        Else
            strDir = ""
            arrFiles(0) = m_strFileName
        End If

    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Private Function TrimNull(ByVal Item As String) As String
    ' Comments:
    ' Params  : Item
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    Dim intPos As Integer
    intPos = InStr(Item, Chr$(0))

    If intPos Then
        Item = Left$(Item, intPos - 1)
    End If
    TrimNull = Item

PROC_EXIT:
    Exit Function

PROC_ERR:
    Err.Raise Err.Number

End Function

