VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ImportSapInfos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Module     : ImportSapInfos
' Description:
' Procedures : Class_Initialize()
'              Get DatumDatei() As String
'              Let DatumDatei(strDatumDatei As String)
'              Get VerzeichnisImportdateien() As String
'              Let VerzeichnisImportdateien(strVerzeichnisImportdateien As String)
'              Get VerzeichnisArchivdateien() As String
'              Let VerzeichnisArchivdateien(strVerzeichnisArchivdateien As String)
'              Get strVerzeichnisImportdateienTestsystem() As String
'              Let strVerzeichnisImportdateienTestsystem(ByVal sstrVerzeichnisImportdateienTestsystem As String)
'              Get VerzeichnisImportdateienUebergeordnet() As String
'              Let VerzeichnisImportdateienUebergeordnet(strVerzeichnisImportdateienUebergeordnet As String)
'              Get PfadDatei(sia As geSapImportart, asp As geArtSapPfad)
'              Get ErrorDescription() As String
'              Let ErrorDescription(ByVal strErrorDescription As String)
'              Get IstProduktiv() As Boolean
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Private m_strDatumDatei As String
Private mlng_lngIDBenutzer As Long
Private m_strVerzeichnisImportdateien As String
Private m_strVerzeichnisImportdateienUebergeordnet As String
Private m_strVerzeichnisArchivdateien As String
Private m_strVerzeichnisImportdateienTestsystem As String 'neu 05.12.14, da Pfade und Logik geändert werden
Private m_strErrorDescription As String
Private m_fBlnIstProduktiv As Boolean

Private Sub Class_Initialize()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    mlng_lngIDBenutzer = cu.IDBenutzer
    m_fBlnIstProduktiv = IstProduktiv

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Property Get DatumDatei() As String

    On Error GoTo PROC_ERR

    DatumDatei = m_strDatumDatei

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let DatumDatei(strDatumDatei As String)

    On Error GoTo PROC_ERR

    m_strDatumDatei = strDatumDatei

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get VerzeichnisImportdateien() As String

    On Error GoTo PROC_ERR

    VerzeichnisImportdateien = m_strVerzeichnisImportdateien

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let VerzeichnisImportdateien(strVerzeichnisImportdateien As String)

    On Error GoTo PROC_ERR

    m_strVerzeichnisImportdateien = strVerzeichnisImportdateien

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get VerzeichnisArchivdateien() As String

    On Error GoTo PROC_ERR

    VerzeichnisArchivdateien = m_strVerzeichnisArchivdateien

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let VerzeichnisArchivdateien(strVerzeichnisArchivdateien As String)

    On Error GoTo PROC_ERR

    m_strVerzeichnisArchivdateien = strVerzeichnisArchivdateien

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get strVerzeichnisImportdateienTestsystem() As String

    On Error GoTo PROC_ERR

    strVerzeichnisImportdateienTestsystem = m_strVerzeichnisImportdateienTestsystem

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let strVerzeichnisImportdateienTestsystem(ByVal sstrVerzeichnisImportdateienTestsystem As String)

    On Error GoTo PROC_ERR

    m_strVerzeichnisImportdateienTestsystem = sstrVerzeichnisImportdateienTestsystem

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get VerzeichnisImportdateienUebergeordnet() As String

    On Error GoTo PROC_ERR

    VerzeichnisImportdateienUebergeordnet = m_strVerzeichnisImportdateienUebergeordnet

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let VerzeichnisImportdateienUebergeordnet(strVerzeichnisImportdateienUebergeordnet As String)

    On Error GoTo PROC_ERR

    m_strVerzeichnisImportdateienUebergeordnet = strVerzeichnisImportdateienUebergeordnet

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get PfadDatei(sia As geSapImportart, asp As geArtSapPfad)

    On Error GoTo PROC_ERR

    Dim strPfadTmp As String

    Select Case asp
        Case Textfiles
            strPfadTmp = m_strVerzeichnisImportdateien
        Case TextfilesArchiv
            strPfadTmp = m_strVerzeichnisArchivdateien
        Case TextfilesTestsystem
            strPfadTmp = m_strVerzeichnisImportdateienTestsystem
    End Select

    Select Case sia
        Case exp_connobj
            strPfadTmp = strPfadTmp & "exp_connobj_" & m_strDatumDatei & ".csv"
        Case exp_premises
            strPfadTmp = strPfadTmp & "exp_premises_" & m_strDatumDatei & ".csv"
        Case exp_facility
            strPfadTmp = strPfadTmp & "exp_facility_" & m_strDatumDatei & ".csv"
        Case exp_tech_facility
            strPfadTmp = strPfadTmp & "exp_tech_facility_" & m_strDatumDatei & ".csv"
        Case exp_contract
            strPfadTmp = strPfadTmp & "exp_contract_" & m_strDatumDatei & ".csv"
        Case exp_partner
            strPfadTmp = strPfadTmp & "exp_partner_" & m_strDatumDatei & ".csv"
        Case exp_inverter
            strPfadTmp = strPfadTmp & "exp_inverter_" & m_strDatumDatei & ".csv"
        Case exp_module
            strPfadTmp = strPfadTmp & "exp_module_" & m_strDatumDatei & ".csv"
    End Select

    PfadDatei = strPfadTmp

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get ErrorDescription() As String

    On Error GoTo PROC_ERR

    ErrorDescription = m_strErrorDescription

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let ErrorDescription(ByVal strErrorDescription As String)

    On Error GoTo PROC_ERR

    m_strErrorDescription = strErrorDescription

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get IstProduktiv() As Boolean
    'wurde gefüllt in Class_Initialize

    On Error GoTo PROC_ERR

    IstProduktiv = m_fBlnIstProduktiv

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

