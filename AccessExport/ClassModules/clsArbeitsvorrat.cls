VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsArbeitsvorrat"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Module     : clsArbeitsvorrat
' Description:
' Procedures : Get AlleDatenZurStraﬂe() As Boolean
'              Let AlleDatenZurStraﬂe(rData As Boolean)
'              Get StraﬂeUndOrtTolerant() As Boolean
'              Let StraﬂeUndOrtTolerant(rData As Boolean)
'              Get DatensatzGeaendert() As Boolean
'              Let DatensatzGeaendert(rData As Boolean)
'              Get DatensatzTrefferlisteSelektiert() As Boolean
'              Let DatensatzTrefferlisteSelektiert(rData As Boolean)
'              Get AnzahlDatensaetze() As Long
'              Get PositionDatensatz() As Long
'              Get IDArbeitsvorrat() As Long
'              Get IDArbeitsvorratStatus() As Long
'              Let IDArbeitsvorratStatus(rData As Long)
'              Get IDArbeitsvorratStatusNeu() As Long
'              Let IDArbeitsvorratStatusNeu(rData As Long)
'              Get IDArtDatenuebernahme() As Long
'              Let IDArtDatenuebernahme(rData As Long)
'              Get Aktiv() As Byte
'              Let Aktiv(rData As Byte)
'              Get QMNUM() As String
'              Let QMNUM(rData As String)
'              Get FileDate() As Date
'              Let FileDate(rData As Date)
'              Get DatumDateiOriginal() As String
'              Let DatumDateiOriginal(rData As String)
'              Get IDAO() As Long
'              Let IDAO(rData As Long)
'              Get IDVS() As Long
'              Let IDVS(rData As Long)
'              Get IDAnl() As Long
'              Let IDAnl(rData As Long)
'              Get IDTA() As Long
'              Let IDTA(rData As Long)
'              Get IDGP() As Long
'              Let IDGP(rData As Long)
'              Get IDExp_Connobj() As Long
'              Let IDExp_Connobj(rData As Long)
'              Get IDImportAudit() As Variant
'              Let IDImportAudit(rData As Variant)
'              Set IDImportAudit(rData As Variant)
'              Get PARNR() As String
'              Let PARNR(rData As String)
'              Get STREET() As String
'              Let STREET(rData As String)
'              Get HOUSE_NUM1() As String
'              Let HOUSE_NUM1(rData As String)
'              Get POST_CODE1() As String
'              Let POST_CODE1(rData As String)
'              Get CITY1() As String
'              Let CITY1(rData As String)
'              Get AUFNR() As String
'              Let AUFNR(rData As String)
'              Get Betreiber() As String
'              Let Betreiber(rData As String)
'              Get Energieart() As String
'              Let Energieart(rData As String)
'              Get ListeFehler() As String
'              Let ListeFehler(rData As String)
'              Get DTIBS() As Date
'              Let DTIBS(rData As Date)
'              Get SummeLeistung() As String
'              Let SummeLeistung(rData As String)
'              Get SUMLeistung() As String
'              Let SUMLeistung(rData As String)
'              Get QMCOD() As String
'              Let QMCOD(rData As String)
'              Get AnzTrefferAO() As Long
'              Let AnzTrefferAO(rData As Long)
'              Get Recordset() As ADODB.Recordset
'              Set Recordset(rData As ADODB.Recordset)
'              Class_Initialize()
'              ToString() As String
'              Dump()
'              MeldungUngueltigerWertStatusBearbeitet()
'              NullIfEmptyString(str As String) As Variant
'              Load()
'              MoveNext() As Boolean
'              MovePrevious() As Boolean
'              MoveFirst()
'              MoveLast()
'              SQLAnschlussobjekt_Zu_connobj() As String
'              Gueltigkeit() As Boolean
'              ObjekteAnlegen() As Long
'              Speichern()
'              AnzahlDatensaetzeErmitteln()
'              RecordsetRequery(Optional blnMitAnzahlDatensaetzeErmitteln As Boolean = False)
'              ArbeitsvorratUpdateStatus()
'              Class_Terminate()
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Private mCmd As ADODB.Command
Private mRst As ADODB.Recordset
Private mvarBookmark As Variant

Private m_lngLngIDArbeitsvorrat As Long
Private m_lngLngIDArbeitsvorratStatus As Long
Private mlngIDArbeitsvorratStatusNeu As Long
Private m_lngLngIDArtDatenuebernahme As Long
Private m_bytBytaktiv As Byte
Private m_strStrQMNUM As String
Private m_datDtFileDate As Date
Private m_strStrDatumDateiOriginal As String
Private m_lngLngIDAO As Long
Private m_lngLngIDVS As Long
Private m_lngLngIDAnl As Long
Private m_lngLngIDTA As Long
Private m_lngLngIDGP As Long
Private m_lngLngIDExp_Connobj As Long
Private m_varVarIDImportAudit As Variant
Private m_strStrPARNR As String
Private m_strStrSTREET As String
Private m_strStrHOUSE_NUM1 As String
Private m_strStrPOST_CODE1 As String
Private m_strStrCITY1 As String
Private m_strStrAUFNR As String
Private m_strStrBetreiber As String
Private m_strStrEnergieart As String
Private m_strStrListeFehler As String
Private m_datDtDTIBS As Date
Private m_strStrSummeLeistung As String
Private m_strStrSumLeistung As String
Private m_strStrQMCOD As String
Private m_intIntAnzTrefferAO As Long
Private mrstRecordset As ADODB.Recordset
Private mfBlnLoaded As Boolean
Private m_lngLngAnzahlDatensaetze As Long
Private m_fBlnAlleDatenZurStraﬂe As Boolean
Private m_fBlnStraﬂeUndOrtTolerant As Boolean
Private mintAnzAO As Integer
Private m_fBlnDatensatzTrefferlisteSelektiert As Boolean
Private m_fBlnDatensatzGeaendert As Boolean

Public Property Get AlleDatenZurStraﬂe() As Boolean

    On Error GoTo PROC_ERR

    AlleDatenZurStraﬂe = m_fBlnAlleDatenZurStraﬂe

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let AlleDatenZurStraﬂe(rData As Boolean)

    On Error GoTo PROC_ERR

    m_fBlnAlleDatenZurStraﬂe = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get StraﬂeUndOrtTolerant() As Boolean

    On Error GoTo PROC_ERR

    StraﬂeUndOrtTolerant = m_fBlnStraﬂeUndOrtTolerant

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let StraﬂeUndOrtTolerant(rData As Boolean)

    On Error GoTo PROC_ERR

    m_fBlnStraﬂeUndOrtTolerant = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get DatensatzGeaendert() As Boolean

    On Error GoTo PROC_ERR

    DatensatzGeaendert = m_fBlnDatensatzGeaendert

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let DatensatzGeaendert(rData As Boolean)

    On Error GoTo PROC_ERR

    m_fBlnDatensatzGeaendert = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get DatensatzTrefferlisteSelektiert() As Boolean

    On Error GoTo PROC_ERR

    DatensatzTrefferlisteSelektiert = m_fBlnDatensatzTrefferlisteSelektiert

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let DatensatzTrefferlisteSelektiert(rData As Boolean)

    On Error GoTo PROC_ERR

    m_fBlnDatensatzTrefferlisteSelektiert = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get AnzahlDatensaetze() As Long

    On Error GoTo PROC_ERR

    AnzahlDatensaetze = m_lngLngAnzahlDatensaetze

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get PositionDatensatz() As Long

    On Error GoTo PROC_ERR

    PositionDatensatz = CLng(mrstRecordset.AbsolutePosition)

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get IDArbeitsvorrat() As Long

    On Error GoTo PROC_ERR

    IDArbeitsvorrat = m_lngLngIDArbeitsvorrat

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get IDArbeitsvorratStatus() As Long

    On Error GoTo PROC_ERR

    IDArbeitsvorratStatus = m_lngLngIDArbeitsvorratStatus

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let IDArbeitsvorratStatus(rData As Long)

    On Error GoTo PROC_ERR

    m_lngLngIDArbeitsvorratStatus = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get IDArbeitsvorratStatusNeu() As Long

    On Error GoTo PROC_ERR

    IDArbeitsvorratStatusNeu = IIf(mlngIDArbeitsvorratStatusNeu <> 0, mlngIDArbeitsvorratStatusNeu, m_lngLngIDArbeitsvorratStatus)

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let IDArbeitsvorratStatusNeu(rData As Long)

    On Error GoTo PROC_ERR

    mlngIDArbeitsvorratStatusNeu = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get IDArtDatenuebernahme() As Long

    On Error GoTo PROC_ERR

    IDArtDatenuebernahme = m_lngLngIDArtDatenuebernahme

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let IDArtDatenuebernahme(rData As Long)

    On Error GoTo PROC_ERR

    m_lngLngIDArtDatenuebernahme = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get Aktiv() As Byte

    On Error GoTo PROC_ERR

    Aktiv = m_bytBytaktiv

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let Aktiv(rData As Byte)

    On Error GoTo PROC_ERR

    m_bytBytaktiv = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get QMNUM() As String

    On Error GoTo PROC_ERR

    QMNUM = m_strStrQMNUM

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let QMNUM(rData As String)

    On Error GoTo PROC_ERR

    m_strStrQMNUM = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get FileDate() As Date

    On Error GoTo PROC_ERR

    FileDate = m_datDtFileDate

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let FileDate(rData As Date)

    On Error GoTo PROC_ERR

    m_datDtFileDate = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get DatumDateiOriginal() As String

    On Error GoTo PROC_ERR

    DatumDateiOriginal = m_strStrDatumDateiOriginal

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let DatumDateiOriginal(rData As String)

    On Error GoTo PROC_ERR

    m_strStrDatumDateiOriginal = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get IDAO() As Long

    On Error GoTo PROC_ERR

    IDAO = m_lngLngIDAO

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let IDAO(rData As Long)

    On Error GoTo PROC_ERR

    m_lngLngIDAO = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get IDVS() As Long

    On Error GoTo PROC_ERR

    IDVS = m_lngLngIDVS

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let IDVS(rData As Long)

    On Error GoTo PROC_ERR

    m_lngLngIDVS = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get IDAnl() As Long

    On Error GoTo PROC_ERR

    IDAnl = m_lngLngIDAnl

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let IDAnl(rData As Long)

    On Error GoTo PROC_ERR

    m_lngLngIDAnl = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get IDTA() As Long

    On Error GoTo PROC_ERR

    IDTA = m_lngLngIDTA

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let IDTA(rData As Long)

    On Error GoTo PROC_ERR

    m_lngLngIDTA = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get IDGP() As Long

    On Error GoTo PROC_ERR

    IDGP = m_lngLngIDGP

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let IDGP(rData As Long)

    On Error GoTo PROC_ERR

    m_lngLngIDGP = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get IDExp_Connobj() As Long

    On Error GoTo PROC_ERR

    IDExp_Connobj = m_lngLngIDExp_Connobj

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let IDExp_Connobj(rData As Long)

    On Error GoTo PROC_ERR

    m_lngLngIDExp_Connobj = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get IDImportAudit() As Variant

    On Error GoTo PROC_ERR

    If IsObject(m_varVarIDImportAudit) Then
        Set IDImportAudit = m_varVarIDImportAudit
    Else
        IDImportAudit = m_varVarIDImportAudit
    End If

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let IDImportAudit(rData As Variant)

    On Error GoTo PROC_ERR

    m_varVarIDImportAudit = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Set IDImportAudit(rData As Variant)

    On Error GoTo PROC_ERR

    Set m_varVarIDImportAudit = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get PARNR() As String

    On Error GoTo PROC_ERR

    PARNR = m_strStrPARNR

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let PARNR(rData As String)

    On Error GoTo PROC_ERR

    m_strStrPARNR = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get STREET() As String

    On Error GoTo PROC_ERR

    STREET = m_strStrSTREET

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let STREET(rData As String)

    On Error GoTo PROC_ERR

    m_strStrSTREET = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get HOUSE_NUM1() As String

    On Error GoTo PROC_ERR

    HOUSE_NUM1 = m_strStrHOUSE_NUM1

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let HOUSE_NUM1(rData As String)

    On Error GoTo PROC_ERR

    m_strStrHOUSE_NUM1 = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get POST_CODE1() As String

    On Error GoTo PROC_ERR

    POST_CODE1 = m_strStrPOST_CODE1

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let POST_CODE1(rData As String)

    On Error GoTo PROC_ERR

    m_strStrPOST_CODE1 = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get CITY1() As String

    On Error GoTo PROC_ERR

    CITY1 = m_strStrCITY1

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let CITY1(rData As String)

    On Error GoTo PROC_ERR

    m_strStrCITY1 = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get AUFNR() As String

    On Error GoTo PROC_ERR

    AUFNR = m_strStrAUFNR

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let AUFNR(rData As String)

    On Error GoTo PROC_ERR

    m_strStrAUFNR = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get Betreiber() As String

    On Error GoTo PROC_ERR

    Betreiber = m_strStrBetreiber

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let Betreiber(rData As String)

    On Error GoTo PROC_ERR

    m_strStrBetreiber = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get Energieart() As String

    On Error GoTo PROC_ERR

    Energieart = m_strStrEnergieart

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let Energieart(rData As String)

    On Error GoTo PROC_ERR

    m_strStrEnergieart = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get ListeFehler() As String

    On Error GoTo PROC_ERR

    ListeFehler = m_strStrListeFehler

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let ListeFehler(rData As String)

    On Error GoTo PROC_ERR

    m_strStrListeFehler = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get DTIBS() As Date

    On Error GoTo PROC_ERR

    DTIBS = m_datDtDTIBS

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let DTIBS(rData As Date)

    On Error GoTo PROC_ERR

    m_datDtDTIBS = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get SummeLeistung() As String

    On Error GoTo PROC_ERR

    SummeLeistung = m_strStrSummeLeistung

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let SummeLeistung(rData As String)

    On Error GoTo PROC_ERR

    m_strStrSummeLeistung = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get SUMLeistung() As String

    On Error GoTo PROC_ERR

    SUMLeistung = m_strStrSumLeistung

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let SUMLeistung(rData As String)

    On Error GoTo PROC_ERR

    m_strStrSumLeistung = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get QMCOD() As String

    On Error GoTo PROC_ERR

    QMCOD = m_strStrQMCOD

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let QMCOD(rData As String)

    On Error GoTo PROC_ERR

    m_strStrQMCOD = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get AnzTrefferAO() As Long

    On Error GoTo PROC_ERR

    AnzTrefferAO = m_intIntAnzTrefferAO

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let AnzTrefferAO(rData As Long)

    On Error GoTo PROC_ERR

    m_intIntAnzTrefferAO = rData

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

Private Sub Class_Initialize()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strSQL As String

    m_lngLngIDArbeitsvorratStatus = Nz(TempVars!IDArbeitsvorratStatus)
    m_lngLngIDArbeitsvorrat = Nz(TempVars!IDArbeitsvorrat)

    strSQL = "EXEC sap.gpArbeitsvorrat_Laden "
    If IDArbeitsvorrat <> 0 Then
        strSQL = strSQL & "@IDArbeitsvorrat = " & IDArbeitsvorrat
    ElseIf IDArbeitsvorratStatus <> 0 Then
        strSQL = strSQL & "@IDArbeitsvorratStatus = " & IDArbeitsvorratStatus
    End If

    Set Recordset = RstC(strSQL)

    AnzahlDatensaetzeErmitteln

    Load

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Function ToString() As String
    ' Comments:
    ' Params  :
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strToString As String

    strToString = "QMNUM: " & QMNUM & "; IDArbeitsvorrat: " & IDArbeitsvorrat & "; IDArbeitsvorratStatus: " & IDArbeitsvorratStatus & "; IDArbeitsvorratStatusNeu:" & IDArbeitsvorratStatusNeu
    strToString = strToString & "IDArtDatenuebernahme: " & IDArtDatenuebernahme & "IDAO: " & IDAO & "; IDVS: " & IDVS & "; IDAnl: " & IDAnl & "; IDTA: " & IDTA & "; IDGP: " & IDGP

    ToString = strToString

PROC_EXIT:
    Exit Function

PROC_ERR:
    Err.Raise Err.Number

End Function

Public Sub Dump()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Debug.Print "∞∞∞∞∞∞"
    Debug.Print "QMNUM: " & QMNUM & "; PositionDatensatz: " & PositionDatensatz & " von " & AnzahlDatensaetze
    Debug.Print "IDArbeitsvorrat: " & IDArbeitsvorrat & "; IDArbeitsvorratStatus: " & IDArbeitsvorratStatus & "; IDArbeitsvorratStatusNeu:" & IDArbeitsvorratStatusNeu

    Debug.Print "IDArtDatenuebernahme: " & IDArtDatenuebernahme
    Debug.Print "IDAO: " & IDAO & "; IDVS: " & IDVS & "; IDAnl: " & IDAnl & "; IDTA: " & IDTA & "; IDGP: " & IDGP
    Debug.Print "DatensatzTrefferlisteSelektiert: " & DatensatzTrefferlisteSelektiert
    '    Debug.Print
    '    Debug.Print
    '    Debug.Print
    '    Debug.Print

    Debug.Print String$(50, "^")

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Private Sub MeldungUngueltigerWertStatusBearbeitet()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    MsgBox "Dieser Wert kann bei Status 'bearbeitet' nicht ver‰ndert werden!"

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

Private Sub Load()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    If Recordset.EOF Then
        MsgBox "Kein weiterer Datensatz vorhanden.", vbInformation
        Exit Sub
    End If

    With Recordset
        DoEvents
        m_lngLngIDArbeitsvorrat = Nz(.Fields("IDArbeitsvorrat").value)
        Me.IDArbeitsvorratStatus = Nz(.Fields("IDArbeitsvorratStatus").value)
        Me.IDArbeitsvorratStatusNeu = Nz(.Fields("IDArbeitsvorratStatusNeu").value)
        Me.IDArtDatenuebernahme = Nz(.Fields("IDArtDatenuebernahme").value)
        Me.Aktiv = Nz(.Fields("aktiv").value)
        Me.QMNUM = Nz(.Fields("QMNUM").value)
        Me.FileDate = Nz(.Fields("FileDate").value)
        Me.DatumDateiOriginal = Nz(.Fields("DatumDateiOriginal").value)
        Me.IDAO = Nz(.Fields("IDAO").value)
        Me.IDVS = Nz(.Fields("IDVS").value)
        Me.IDAnl = Nz(.Fields("IDAnl").value)
        Me.IDTA = Nz(.Fields("IDTA").value)
        DoEvents
        Me.IDGP = Nz(.Fields("IDGP").value)
        Me.IDExp_Connobj = Nz(.Fields("IDExp_Connobj").value)
        Me.IDImportAudit = Nz(.Fields("IDImportAudit").value)
        Me.PARNR = Nz(.Fields("PARNR").value)
        Me.STREET = Nz(.Fields("STREET").value)
        Me.HOUSE_NUM1 = Nz(.Fields("HOUSE_NUM1").value)
        Me.POST_CODE1 = Nz(.Fields("POST_CODE1").value)
        Me.CITY1 = Nz(.Fields("CITY1").value)
        Me.AUFNR = Nz(.Fields("AUFNR").value)
        DoEvents
        Me.Betreiber = Nz(.Fields("Betreiber").value)
        Me.Energieart = Nz(.Fields("Energieart").value)
        Me.ListeFehler = Nz(.Fields("ListeFehler").value)
        Me.DTIBS = Nz(.Fields("DTIBS").value)
        Me.SummeLeistung = Nz(.Fields("SummeLeistung").value)
        Me.SUMLeistung = Nz(.Fields("SumLeistung").value)
        Me.QMCOD = Nz(.Fields("QMCOD").value)
    End With
    mfBlnLoaded = True

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Function MoveNext() As Boolean
    ' Comments:
    ' Params  :
    ' Returns : Boolean
    ' Modified:

    On Error GoTo PROC_ERR

    Speichern
    With Recordset
        .MoveNext
        If .EOF Then
            .MoveLast
            MoveNext = False
            Exit Function
        End If
    End With
    MoveNext = True
    Load

PROC_EXIT:
    Exit Function

PROC_ERR:
    Err.Raise Err.Number

End Function

Public Function MovePrevious() As Boolean
    ' Comments:
    ' Params  :
    ' Returns : Boolean
    ' Modified:

    On Error GoTo PROC_ERR

    Speichern
    With Recordset
        .MovePrevious
        If .BOF Then
            .MoveFirst
            MovePrevious = False
        End If
    End With
    MovePrevious = True
    Load

PROC_EXIT:
    Exit Function

PROC_ERR:
    Err.Raise Err.Number

End Function

Public Sub MoveFirst()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Speichern
    Recordset.MoveFirst
    Load

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Sub MoveLast()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Speichern
    Recordset.MoveLast
    Load

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Function SQLAnschlussobjekt_Zu_connobj() As String
    ' Comments:
    ' Params  :
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strSQL As String

    'benˆtigt:
    'AO
    'VS - hier h‰ngt Energieart u. GP dran
    'GP

    '1. Suche: PLZ ODER Ort, Straﬂe, Hausnummer; zus‰tzlich Treffer zu AO Nummer anzeigen!
    '2. Suche: PLZ ODER Ort, Straﬂe

    strSQL = "EXEC sap.gpAnschlussobjekt_Zu_connobj "

    With gAv
        If .IDAO <> 0 Then
            strSQL = "EXEC sap.gpAnschlussobjekt_Zu_connobj @IDAO = " & .IDAO
        Else
            strSQL = strSQL & "@AOPLZ = '" & .POST_CODE1 & "'"
            strSQL = strSQL & ", @AOStraﬂe = '" & Replace(.STREET, "'", "''") & "'"

            If AlleDatenZurStraﬂe = False And .HOUSE_NUM1 <> "" Then
                strSQL = strSQL & ", @AOHausNr = '" & .HOUSE_NUM1 & "'"
            End If

            If .CITY1 <> "" Then
                strSQL = strSQL & ", @AOOrt = '" & Replace(.CITY1, "'", "''") & "'"
            End If

            If AlleDatenZurStraﬂe = False And .PARNR <> "" Then
                strSQL = strSQL & ", @AONr = '" & .PARNR & "'"
            End If

            'hier gibt es auf SQL Server den Standardwert 0.
            If StraﬂeUndOrtTolerant <> 0 Then
                strSQL = strSQL & ", @StraﬂeUndOrtTolerant = " & 1
            End If
        End If
    End With

    SQLAnschlussobjekt_Zu_connobj = strSQL

PROC_EXIT:
    Exit Function

PROC_ERR:
    Err.Raise Err.Number

End Function

Public Function Gueltigkeit() As Boolean
    ' Comments:
    ' Params  :
    ' Returns : Boolean
    ' Modified:

    On Error GoTo PROC_ERR

    If IDArbeitsvorrat = 0 Then
        MsgBox "IDArbeitsvorrat fehlt, keine Bearbeitung mˆglich"
        Gueltigkeit = False
        Exit Function
    End If

    If IDArbeitsvorratStatus = 5 Then
        MsgBox "Diese Meldung wurde bereits bearbeitet!", vbInformation + vbOKOnly, "Abbruch:"
        Exit Function
    End If

    If IDArtDatenuebernahme = geArtDatenuebernahme.Neue_VS_Anlegen And DatensatzTrefferlisteSelektiert = False Then    'nichts in der Liste ausgew‰hlt
        MsgBox "Es ist kein Datensatz in der Trefferliste vorhanden oder ausgew‰hlt", vbInformation, "Bitte eine Zeile ausw‰hlen:"
        Gueltigkeit = False
        Exit Function
    End If

    Select Case IDArtDatenuebernahme
        Case geArtDatenuebernahme.Neues_AO_Anlegen
            If AnzTrefferAO > 1 Then
                If MsgBox("Es wurde ein Anschlussobjekt gefunden." & vbCrLf & "Sind Sie sicher, dass Sie das Anschlussobjekt neu anlegen wollen?", vbQuestion & vbYesNo, "Achtung:") = vbNo Then
                    Gueltigkeit = False
                    Exit Function
                End If
            End If
        Case geArtDatenuebernahme.Neue_VS_Anlegen
            If AnzTrefferAO > 1 Then
                If MsgBox("Es wurde eine Verbrauchsstelle gefunden." & vbCrLf & "Sind Sie sicher, dass Sie die Verbrauchsstelle neu anlegen wollen?", vbQuestion & vbYesNo, "Achtung:") = vbNo Then
                    Gueltigkeit = False
                    Exit Function
                End If
            End If
            If IDAO = 0 Then
                MsgBox "Es muss ein Anschlussobjekt ausgew‰hlt sein", vbInformation, "Aktion nicht mˆglich:"
                Gueltigkeit = False
                Exit Function
            End If
        Case geArtDatenuebernahme.Daten_Aktualisieren
            If IDAnl = 0 And IDTA = 0 Then
                MsgBox "Es muss mindestens die Anlage ID eingetragen sein", vbInformation, "Aktion nicht mˆglich:"
                Gueltigkeit = False
                Exit Function
            End If

            If IDAnl <> 0 And IDTA = 0 Then
                Set mCmd = fCmd("gpTAinPlanungExistiert")
                mCmd.Parameters("@IDAnl") = IDAnl
                Set mRst = mCmd.Execute

                Dim intAnzahlTAinPlanung As Integer
                intAnzahlTAinPlanung = Nz(mRst!AnzahlTAinPlanung, 0)
                mRst.Close
                Set mRst = Nothing
                Set mCmd = Nothing

                If intAnzahlTAinPlanung > 0 Then
                    If MsgBox("Wollen Sie eine neue Techn. Anlage anlegen?", vbYesNo + vbDefaultButton2, "Es gibt bereits " & intAnzahlTAinPlanung & " Techn. Anlage(n) mit Status 'in Planung' unter dieser Anlage") = vbNo Then
                        Gueltigkeit = False
                        Exit Function
                    End If
                End If
            End If
    End Select

    If IDGP = 0 Then
        If MsgBox("Soll der Gesch‰ftspartner neu angelegt und der Vorgang fortgesetzt werden?", vbInformation + vbYesNo + vbDefaultButton2, "Es ist kein Gesch‰ftspartner ausgew‰hlt") = vbNo Then
            Gueltigkeit = False
            Exit Function
        End If
    End If

    Gueltigkeit = True

PROC_EXIT:
    Exit Function

PROC_ERR:
    Err.Raise Err.Number

End Function

Public Function ObjekteAnlegen() As Long
    ' Comments:
    ' Params  :
    ' Returns : Long
    ' Modified:

    On Error GoTo PROC_ERR

    Dim lngReturnValue As Long

    Speichern

    Set mRst = objConn.Execute("sap.gpNeuanlageObjekte @IDArbeitsvorrat = " & IDArbeitsvorrat)
    lngReturnValue = Nz(mRst!Ergebnis)
    mRst.Close
    Set mRst = Nothing

    ObjekteAnlegen = lngReturnValue

    RecordsetRequery 'da in obiger SP IDArbeitsvorratStatusNeu auf 5 gesetzt wurde und die IDAO, IDVS etc. gesetzt sind

PROC_EXIT:
    Exit Function

PROC_ERR:
    Err.Raise Err.Number

End Function

Public Sub Speichern()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strSQL As String
    Dim lngAnzahlBetroffen As Long

    strSQL = "EXEC sap.gpArbeitsvorrat_Update "

    If IDArbeitsvorratStatus <> 5 Then

        If Nz(IDArtDatenuebernahme) <> 0 Then
            strSQL = strSQL & "@IDArtDatenuebernahme = " & IDArtDatenuebernahme & ", "
        End If

        strSQL = strSQL & "@IDAO = " & IDAO & ", "
        strSQL = strSQL & "@IDVS = " & IDVS & ", "
        strSQL = strSQL & "@IDAnl = " & IDAnl & ", "
        strSQL = strSQL & "@IDTA = " & IDTA & ", "
        strSQL = strSQL & "@IDGP = " & IDGP & ", "

    End If

    'in jedem Fall gibt es diese Parameter:
    strSQL = strSQL & "@IDArbeitsvorrat = " & IDArbeitsvorrat & ", "
    strSQL = strSQL & "@IDArbeitsvorratStatusNeu = " & IDArbeitsvorratStatusNeu

    objConn.Execute strSQL, lngAnzahlBetroffen
    RecordsetRequery

    '    Debug.Print strSQL

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Sub AnzahlDatensaetzeErmitteln()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    mvarBookmark = mrstRecordset.Bookmark
    mrstRecordset.MoveLast
    m_lngLngAnzahlDatensaetze = CLng(mrstRecordset.RecordCount)
    mrstRecordset.Bookmark = mvarBookmark

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Sub RecordsetRequery(Optional blnMitAnzahlDatensaetzeErmitteln As Boolean = False)
    ' Comments:
    ' Params  : blnMitAnzahlDatensaetzeErmitteln
    ' Modified:

    'WICHTIG, damit die ge‰nderten Daten sichtbar sind!!!!

    On Error GoTo PROC_ERR

    mvarBookmark = mrstRecordset.Bookmark
    mrstRecordset.Requery
    If blnMitAnzahlDatensaetzeErmitteln Then
        mrstRecordset.MoveLast
        m_lngLngAnzahlDatensaetze = CLng(mrstRecordset.RecordCount)
    End If
    mrstRecordset.Bookmark = mvarBookmark
    Load

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Sub ArbeitsvorratUpdateStatus()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    objConn.Execute ("sap.gpArbeitsvorrat_UpdateStatus")

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Private Sub Class_Terminate()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error Resume Next

    Recordset.Close
    Set Recordset = Nothing

    TempVars.Remove ("IDArbeitsvorrat")
    TempVars.Remove ("IDArbeitsvorratStatus")

End Sub

