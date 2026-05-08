VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsBenutzerverwaltung"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Module     : clsBenutzerverwaltung
' Description:
' Procedures : Get IDBenutzer() As Long
'              IDBenutzerIndividuell() As Integer
'              Get Benutzer() As String
'              Let Benutzer(rData As String)
'              Get Vorname() As String
'              Let Vorname(rData As String)
'              Get Nachname() As String
'              Let Nachname(rData As String)
'              Get lesen() As Boolean
'              Let lesen(rData As Boolean)
'              Get admin() As Boolean
'              Let admin(rData As Boolean)
'              Get EnBW() As Boolean
'              Let EnBW(rData As Boolean)
'              Get NZE() As Boolean
'              Let NZE(rData As Boolean)
'              Get Reporting() As Boolean
'              Let Reporting(rData As Boolean)
'              Get SapImport() As Boolean
'              Let SapImport(rData As Boolean)
'              Get MaStR() As Boolean
'              Let MaStR(rData As Boolean)
'              Get Recordset() As ADODB.Recordset
'              Set Recordset(rData As ADODB.Recordset)
'              BenutzerLaden(strKID As String)
'              Class_Terminate()
'              NullIfEmptyString(str As String) As Variant
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Private mlngIDBenutzer As Long
Private m_strStrBenutzer As String
Private m_strStrVorname As String
Private m_strStrNachname As String
Private m_fBoolesen As Boolean
Private m_fBooadmin As Boolean
Private m_fBooEnBW As Boolean
Private m_fBooNZE As Boolean
Private m_fBooReporting As Boolean
Private m_fBooSapImport As Boolean
Private m_fBooMaStR As Boolean
Private m_fBooAV As Boolean
Private m_intExterner As Integer
Private mrstRecordset As ADODB.Recordset

Public Property Get IDBenutzer() As Long

    On Error GoTo PROC_ERR

    If mlngIDBenutzer <> 2 Then
        IDBenutzer = 1
    Else
        IDBenutzer = 2
    End If

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Function IDBenutzerIndividuell() As Integer
    ' Comments:
    ' Params  :
    ' Returns : Integer
    ' Modified:

    On Error GoTo PROC_ERR

    IDBenutzerIndividuell = mlngIDBenutzer

PROC_EXIT:
    Exit Function

PROC_ERR:
    Err.Raise Err.Number

End Function

Public Property Get Benutzer() As String

    On Error GoTo PROC_ERR

    Benutzer = m_strStrBenutzer

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let Benutzer(rData As String)

    On Error GoTo PROC_ERR

    m_strStrBenutzer = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get Vorname() As String

    On Error GoTo PROC_ERR

    Vorname = m_strStrVorname

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let Vorname(rData As String)

    On Error GoTo PROC_ERR

    m_strStrVorname = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get Nachname() As String

    On Error GoTo PROC_ERR

    Nachname = m_strStrNachname

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let Nachname(rData As String)

    On Error GoTo PROC_ERR

    m_strStrNachname = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get lesen() As Boolean

    On Error GoTo PROC_ERR

    lesen = m_fBoolesen

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let lesen(rData As Boolean)

    On Error GoTo PROC_ERR

    m_fBoolesen = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get admin() As Boolean

    On Error GoTo PROC_ERR

    admin = m_fBooadmin

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let admin(rData As Boolean)

    On Error GoTo PROC_ERR

    m_fBooadmin = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get EnBW() As Boolean

    On Error GoTo PROC_ERR

    EnBW = m_fBooEnBW

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let EnBW(rData As Boolean)

    On Error GoTo PROC_ERR

    m_fBooEnBW = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get NZE() As Boolean

    On Error GoTo PROC_ERR

    NZE = m_fBooNZE

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let NZE(rData As Boolean)

    On Error GoTo PROC_ERR

    m_fBooNZE = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get Reporting() As Boolean

    On Error GoTo PROC_ERR

    Reporting = m_fBooReporting

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let Reporting(rData As Boolean)

    On Error GoTo PROC_ERR

    m_fBooReporting = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get SapImport() As Boolean

    On Error GoTo PROC_ERR

    SapImport = m_fBooSapImport

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let SapImport(rData As Boolean)

    On Error GoTo PROC_ERR

    m_fBooSapImport = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get MaStR() As Boolean

    On Error GoTo PROC_ERR

    MaStR = m_fBooMaStR

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let MaStR(rData As Boolean)

    On Error GoTo PROC_ERR

    m_fBooMaStR = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get AV() As Boolean

    On Error GoTo PROC_ERR

    AV = m_fBooAV

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let AV(rData As Boolean)

    On Error GoTo PROC_ERR

    m_fBooAV = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get Externer() As Integer

    On Error GoTo PROC_ERR

    Externer = m_intExterner

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let Externer(rData As Integer)

    On Error GoTo PROC_ERR

    m_intExterner = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Private Property Get Recordset() As ADODB.Recordset

    On Error GoTo PROC_ERR

    Set Recordset = mrstRecordset

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Private Property Set Recordset(rData As ADODB.Recordset)

    On Error GoTo PROC_ERR

    Set mrstRecordset = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Function BenutzerLaden(strKID As String)
    ' Comments:
    ' Params  : strKID
    ' Returns :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim Rst As ADODB.Recordset

    Set mrstRecordset = RstC("EXEC dbo.gpBenutzerverwaltung_GetOne @Benutzer = '" & strKID & "'")

    If mrstRecordset.EOF Then
        Exit Function
    End If

    With Recordset
        mlngIDBenutzer = Nz(.Fields("IDBenutzer").value)
        Me.Benutzer = Nz(.Fields("Benutzer").value)
        Me.Vorname = Nz(.Fields("Vorname").value)
        Me.Nachname = Nz(.Fields("Nachname").value)
        Me.lesen = Nz(.Fields("lesen").value)
        Me.admin = Nz(.Fields("admin").value)
        Me.EnBW = Nz(.Fields("EnBW").value)
        Me.NZE = Nz(.Fields("NZE").value)
        Me.Reporting = Nz(.Fields("Reporting").value)
        Me.SapImport = Nz(.Fields("SapImport").value)
        Me.MaStR = Nz(.Fields("MaStR").value)
        Me.AV = Nz(.Fields("AV").value)
        Me.Externer = Nz(.Fields("Externer").value)
    End With

PROC_EXIT:
    Exit Function

PROC_ERR:
    Err.Raise Err.Number

End Function

Public Sub AVAendern()

    On Error GoTo PROC_ERR

    Dim strSQL As String

    Me.AV = IIf(Me.AV = False, -1, 0)
    strSQL = "EXEC dbo.gpAVAendern @AV = " & IIf(Me.AV = False, 0, 1) & ", @Benutzer = '" & cu.Benutzer & "'"
    objConn.Execute strSQL

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Private Sub Class_Terminate()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Recordset.Close
    Set Recordset = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Function NullIfEmptyString(str As String) As Variant
    ' Comments:
    ' Params  : str
    ' Returns : Variant
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strTrimmed As String
    strTrimmed = Trim(str)
    If Len(strTrimmed) = 0 Then
        NullIfEmptyString = Null
    Else
        NullIfEmptyString = strTrimmed
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    Err.Raise Err.Number

End Function

