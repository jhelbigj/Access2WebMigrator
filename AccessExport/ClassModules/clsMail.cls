VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsMail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Module     : clsMail
' Description:
' Procedures : Class_Initialize()
'              Class_Terminate()
'              Get AppNameSpace() As Object
'              Get AppOutlook() As Object
'              Get Delimiter() As String
'              Let Delimiter(ByVal strDelimiter As String)
'              CloseOutlook()
'              SendMail(mI As gtypMailinfos) As Boolean
'              StartOutlook(Optional strProfile As String, Optional strPassword As String, Optional fDisplay As Boolean = False, Optional fNewSession As Boolean = True)
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Private mobj_objOutlook As Object 'Outlook.Application
Private mobj_outNameSpace As Object ' Outlook.Namespace
Private m_strDelimiter As String

Private Sub Class_Initialize()
    ' Comments: Executed when the class initializes. Sets default poperty values.

    On Error GoTo PROC_ERR

    m_strDelimiter = ";"

    Me.StartOutlook

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "clsMail.Class_Initialize"
    Resume PROC_EXIT
End Sub

Private Sub Class_Terminate()
    ' Comments: Clean up class variables opened for Outlook

    On Error Resume Next

    ' Only close it if its open
    If Not (mobj_objOutlook Is Nothing) Then
        Set mobj_outNameSpace = Nothing
        Set mobj_objOutlook = Nothing
    End If

    On Error GoTo 0
End Sub

Public Property Get AppNameSpace() As Object 'Outlook.Namespace
    ' Comments: Gets a handle to the current instance of the Outlook NameSpace
    ' Returns : Outlook NameSpace

    On Error GoTo PROC_ERR

    Set AppNameSpace = mobj_outNameSpace

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "clsMail.AppNameSpace"
    Resume PROC_EXIT
End Property

Public Property Get AppOutlook() As Object 'Outlook.Application
    ' Comments: Gets a handle to the current instance of Outlook
    ' Returns : Handle to Outlook

    On Error GoTo PROC_ERR

    Set AppOutlook = mobj_objOutlook

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "clsMail.AppOutlook"
    Resume PROC_EXIT
End Property

Public Property Get Delimiter() As String
    ' Comments: Gets the Value of the Delimiter Property
    ' Returns : Delimiter string

    On Error GoTo PROC_ERR

    Delimiter = m_strDelimiter

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "clsMail.Delimiter"
    Resume PROC_EXIT
End Property

Public Property Let Delimiter(ByVal strDelimiter As String)
    ' Comments: Sets the Value of the Delimiter Property
    ' Params  : strDelimiter      Delimiter

    On Error GoTo PROC_ERR

    m_strDelimiter = strDelimiter

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "clsMail.Delimiter"
    Resume PROC_EXIT
End Property

Public Sub CloseOutlook()
    ' Comments: Closes an instance of Outlook; don't call this if you want to leave Outlook open

    On Error GoTo PROC_ERR

    ' Only close it if its open
    If Not (mobj_objOutlook Is Nothing) Then
        ' Close Outlook
        mobj_objOutlook.Quit
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "clsMail.CloseOutlook"
    Resume PROC_EXIT
End Sub

Public Function SendMail(mI As gtypMailinfos) As Boolean
    ' Comments: Sends a message using the following properties : Recipients, CC, BCC, SubjectBody, Delimiter
    ' Params  : strRecipients       List of recipients (TO address)
    '           strCC               List of carbon copy (CC) recipients
    '           strBCC              List of blind carbon copy (BCC) recipients
    '           strSubject          Subject of email
    '           strTextBody         Text Body of email, if any
    '           strHTMLBody         HTML body of email, if any
    '           strAttachments      List of attachment files (separated with the delimiter character which defaults to ;)
    '           eOIImportance       Importance of the email (defaults to olImportanceNormal, can also be olImportanceHigh, olImportanceLow)
    '           fDisplay            True to display the Mail Dialog, False otherwise. Default value is False.
    ' Returns : True if sent, False if failed

    On Error GoTo PROC_ERR

    Dim outMailItem As Outlook.MailItem
    Dim outAttachments As Outlook.Attachments
    Dim astrTmpAttachments() As String
    Dim intCount As Integer

    ' Assume failure
    SendMail = False

    ' Create new instance of Outlook MailItem Object for you to work with.
    Set outMailItem = mobj_objOutlook.Application.CreateItem(olMailItem)

    With outMailItem
        .To = mI.Empfaenger
        .Cc = mI.Cc
        .Bcc = mI.Bcc
        .Subject = mI.Subject
        .Body = mI.Body
        If mI.HTMLBody <> "" Then
            .HTMLBody = mI.HTMLBody
            .BodyFormat = olFormatHTML
        Else
            .BodyFormat = olFormatPlain
        End If

        If mI.Absender <> "" Then
            .SentOnBehalfOfName = mI.Absender
        End If

        ' Parse Attachments and Add them to the Attachments Collection
        If mI.Attachments <> "" Then
            Set outAttachments = .Attachments

            ' Convert the attachment string into an array of values
            astrTmpAttachments = Split(mI.Attachments, m_strDelimiter)
            For intCount = 0 To UBound(astrTmpAttachments)
                outAttachments.Add astrTmpAttachments(intCount), olByValue
            Next intCount
        End If

        If mI.Display Then
            .Display
        Else
            .Send
        End If
    End With

    SendMail = True

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "clsMail.SendMail"
    Resume PROC_EXIT
End Function

Public Sub StartOutlook(Optional strProfile As String, Optional strPassword As String, Optional fDisplay As Boolean = False, Optional fNewSession As Boolean = True)
    ' Comments: Starts an instance of Outlook
    ' Params  : strProfile            Profile for outlook to use (Optional). Defaults to default profile.
    '           strPassword           Profile password (Optional)
    '           fDisplay              True to display the profile dialog (Optional)
    '           fNewSession           True to start a new session (Optional)

    On Error GoTo PROC_ERR

    ' Create a new instance of an Outlook Object, if outlook is already open, it uses that
    Set mobj_objOutlook = CreateObject("Outlook.Application") 'New Outlook.Application

    Set mobj_outNameSpace = mobj_objOutlook.GetNamespace("MAPI")
    If strProfile <> "" Then
        mobj_outNameSpace.Logon strProfile, strPassword, fDisplay, fNewSession
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "clsMail.StartOutlook"
    Resume PROC_EXIT
End Sub

