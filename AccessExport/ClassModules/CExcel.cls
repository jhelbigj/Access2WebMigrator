VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CExcel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Module     : CExcel
' Description:
' Procedures : AktivesSheetUmbenennen(strNeuerName As String)
'              ZeilenSpaltenAutoFit(strBereich As String, blnZeilen As Boolean)
'              ZelleMarkieren(strZelle As String)
'              DruckbereichFestlegen(strBereich As String)
'              NullEntfernen(strNameBereich As String)
'              BenannteBereicheFuellen()
'              ArtImportBestimmen(intArtImport As Integer)
'              ExcelwerteAuslesen(ByRef rstBereiche As ADODB.Recordset)
'              BenannterBereichExistiert(strNameBereich As String)
'              DeactivateExcel()
'              ActivateExcel()
'              Get ActiveWorksheet() As String
'              Let ActiveWorksheet(ByVal strActiveWorksheetName As String)
'              Get AppExcel() As Excel.Application
'              Let BottomMargin(ByVal dblBottomMarginSetting As Double)
'              Get BottomMargin() As Double
'              Get CurWorkbook() As Excel.Workbook
'              Get DocumentProperties(ByVal ePropertyItem As gEnumExcelDocumentProperties) As String
'              Let DocumentProperties(ByVal ePropertyItem As gEnumExcelDocumentProperties, ByVal strText As String)
'              Get ExcelCaption() As String
'              Let ExcelCaption(ByVal strText As String)
'              Get ExcelWindowState() As genumWindowState
'              Let ExcelWindowState(ByVal eWindowState As genumWindowState)
'              Get LeftFooter() As String
'              Let LeftFooter(ByVal strText As String)
'              Get LeftHeader() As String
'              Let LeftHeader(ByVal strText As String)
'              Get LeftMargin() As Double
'              Let LeftMargin(ByVal dblLeftMarginSetting As Double)
'              Get PageOrientation() As genumPageOrientation
'              Let PageOrientation(ByVal ePageOrientation As genumPageOrientation)
'              Let RightFooter(ByVal strText As String)
'              Get RightFooter() As String
'              Let RightHeader(ByVal strText As String)
'              Get RightHeader() As String
'              Get RightMargin() As Double
'              Let RightMargin(ByVal dblRightMarginSetting As Double)
'              Get TopMargin() As Double
'              Let TopMargin(ByVal dblTopMarginSetting As Double)
'              Let Visible(ByVal fValue As Boolean)
'              Get Visible() As Boolean
'              Get WorkbookCaption() As String
'              Let WorkbookCaption(ByVal strText As String)
'              Get WorkbookWindowState() As genumWindowState
'              Let WorkbookWindowState(ByVal eWindowState As genumWindowState)
'              ActWinDisplayGridLines(fVisible As Boolean)
'              ActWinDisplayHeadings(fVisible As Boolean)
'              ActWinDisplayHorizontalScrollBar(fVisible As Boolean)
'              ActWinDisplayVerticalScrollBar(fVisible As Boolean)
'              ActWinDisplayWrkBkTabs(fVisible As Boolean)
'              ActWinSetWindowCaption(strCaption As String)
'              ActWinSetWindowState(eXlWindowState As XlWindowState)
'              AppDisplayFormulaBar(fVisible As Boolean)
'              AppDisplayStatusBar(fVisible As Boolean)
'              AppSetWindowCaption(strCaption As String)
'              AppSetWindowState(eXlWindowState As XlWindowState)
'              CloseExcel()
'              CloseWorkbook(fSave As Boolean)
'              CreatePivotTable(strTableName As String, strConnect As String, strQuery As String, strDestCell As String, strPivotFields As String, strOrientation As String)
'              CreateSummaryColumn(eSummaryType As genumSummaryType, strRange As String, Optional fIncludeGrandTotal As Boolean = False)
'              CreateSummaryRow(eSummaryType As genumSummaryType, strRange As String, Optional fIncludeGrandTotal As Boolean = False)
'              CreateWorkbook(strName As String)
'              CreateWorksheet(strName As String)
'              DeleteColumn_ByColumn(ByVal intColumnPosition As Integer)
'              DeleteColumn_ByRange(ByVal strRange As String)
'              DeleteRow_ByRange(ByVal strRange As String)
'              DeleteRow_ByRow(ByVal intRowPosition As Integer)
'              DeleteWorksheet(ByVal strWorksheetName As String)
'              GetCellAddress(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer, ByVal fIsRowAbsolute As Boolean, ByVal fIsColumnAbsolute As Boolean, ByVal fIsA1Style As Boolean) As String
'              GetCellFontBold_ByRange(ByVal strRange As String) As genumTripleState
'              GetCellFontBold_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer) As genumTripleState
'              GetCellFontItalic_ByRange(ByVal strRange As String) As genumTripleState
'              GetCellFontItalic_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer) As genumTripleState
'              GetCellFontName_ByRange(ByVal strRange As String) As String
'              GetCellFontName_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer) As String
'              GetCellFontSize_ByRange(ByVal strRange As String) As Double
'              GetCellFontSize_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer) As Double
'              GetCellFontUnderline_ByRange(ByVal strRange As String) As genumUnderline
'              GetCellFontUnderline_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer) As genumUnderline
'              GetCellFormula_ByRange(ByVal strCellAddress As String) As String
'              GetCellFormula_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer) As String
'              GetCellValue_ByRange(ByVal strCellAddress As String) As String
'              GetCellValue_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer) As String
'              InsertColumn_ByColumn(ByVal intColumnPosition As Integer)
'              InsertColumn_ByRange(ByVal strRange As String)
'              InsertRow_ByRange(ByVal strRange As String)
'              InsertRow_ByRow(ByVal intRowPosition As Integer)
'              InsertValue_ByRange(strRange As String, varValue As Variant)
'              InsertValue_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer, ByVal strValue As String)
'              OpenWorkbook(strFileName As String, fReadOnly As Boolean, Optional strPassword As String)
'              OpenWorkbookFromLib(strFileName As String, fReadOnly As Boolean, Optional strPassword As String)
'              PrintActiveWorksheet(intFrom As Integer, intTo As Integer, intCopies As Integer, fPreview As Boolean, fPrintToFile As Boolean, fCollate As Boolean)
'              PrintSelectedSheets(colSheets As Collection, intCopies As Integer, fPreview As Boolean, fBatch As Boolean)
'              SaveCurrentDocument()
'              SaveCurrentDocumentAs(ByVal strSaveAsFileName As String, Optional ByVal strSaveAsOpenPassword As String = "", Optional ByVal strSaveAsWritePassword As String = "")
'              SelectDynamicColumnRange(strStartCell As String)
'              SelectNamedRange(strRangeName As String)
'              SelectRange(strStartCell As String, strEndCell As String)
'              SelectRange_ByRange(ByVal strRange As String)
'              SelectRange_ByRowColumn(ByVal intStartRowPosition As Integer, ByVal intStartColumnPosition As Integer, ByVal intEndRowPosition As Integer, ByVal intEndColumnPosition As Integer)
'              SetActiveWorksheet(ByVal strName As String) As Boolean
'              SetCellFontBold_ByRange(ByVal strRange As String, ByVal fValue As Boolean)
'              SetCellFontBold_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer, ByVal fValue As Boolean)
'              SetCellFontItalic_ByRange(ByVal strRange As String, ByVal fValue As Boolean)
'              SetCellFontItalic_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer, ByVal fValue As Boolean)
'              SetCellFontName_ByRange(ByVal strRange As String, ByVal strValue As String)
'              SetCellFontName_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer, ByVal strValue As String)
'              SetCellFontSize_ByRange(ByVal strRange As String, ByVal dblValue As Double)
'              SetCellFontSize_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer, ByVal dblValue As Double)
'              SetCellFontUnderline_ByRange(ByVal strRange As String, ByVal eValue As genumUnderline)
'              SetCellFontUnderline_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer, ByVal eValue As genumUnderline)
'              SetCellFormula_ByRange(ByVal strRange As String, ByVal strValue As String)
'              SetCellFormula_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer, ByVal strValue As String)
'              SortRange(strRange As String, strkey As String, Optional fAscending As Boolean = False)
'              StartExcel(Optional fVisible As Boolean = True)
'              GetRunningExcel(Optional fVisible As Boolean = True) As Boolean
'              WorkbooksCount() As Integer
'              MappeAnBenanntemBereichIdentifizieren(strBenannterBereich As String) As String
'              ParseString(ByVal strText As String, strDelim As String) As Collection
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

' Copyright (c) FMS, Inc.        www.fmsinc.com
' Licensed to owners of Total Visual SourceBook
'
' Class       : CExcel
' Description : Working with Microsoft Excel through Automation.
'               Microsoft Excel provides and automation server component, which allows most of the functionality in Excel to be called from an external program (e.g. VB6, Access VBA, etc.).
'               This class contains methods and properties that show you how to work with Excel.
' Source      : Total Visual SourceBook

' The following enumerated type defines the document properties of the application
Public Enum gEnumExcelDocumentProperties
    xldpTitle
    xldpSubject
    xldpAuthor
    xldpManager
    xldpCompany
    xldpCategory
    xldpKeywords
    xldpComments
End Enum

' Enumerated type to identify the summary type
Public Enum genumSummaryType
    stAverage
    stCount
    stSum
End Enum

' Enumerated type to identify triple states
Public Enum genumTripleState
    tsyes = -1
    tsNo = 0
    tsMultipleStates = -2
End Enum

' Enumerated type to identify the underline variations
Public Enum genumUnderline
    ulMultipleStylesFound = 0
    ulDouble = Excel.XlUnderlineStyle.xlUnderlineStyleDouble
    ulDoubleAccounting = Excel.XlUnderlineStyle.xlUnderlineStyleDoubleAccounting
    ulNone = Excel.XlUnderlineStyle.xlUnderlineStyleNone
    ulSingle = Excel.XlUnderlineStyle.xlUnderlineStyleSingle
    ulSingleAccounting = Excel.XlUnderlineStyle.xlUnderlineStyleSingleAccounting
End Enum

' Enumerated type to identify the page orientation
Public Enum genumPageOrientation
    poLandscape = Excel.XlPageOrientation.xlLandscape
    poPortrait = Excel.XlPageOrientation.xlPortrait
End Enum

' Enumerated type to identify the window states
Public Enum genumWindowState
    wsMaximized = Excel.XlWindowState.xlMaximized
    wsMinimized = Excel.XlWindowState.xlMinimized
    wsNormal = Excel.XlWindowState.xlNormal
End Enum

Private m_objActiveSheet As Excel.Worksheet
Private m_objExcel As Excel.Application
Private m_objWorkbook As Excel.Workbook
Private m_objWorksheet As Excel.Worksheet
Private m_objWbQuery As Excel.WorkbookQuery

'BG
Public Enum genumCalculation
    calAutomatic = Excel.XlCalculation.xlCalculationAutomatic
    calManual = Excel.XlCalculation.xlCalculationManual
    calSemiautomatic = Excel.XlCalculation.xlCalculationSemiautomatic
End Enum

Private m_Calculation As genumCalculation

'Eigene Prozeduren BG

Public Sub AktivesSheetUmbenennen(strNeuerName As String)
    ' Comments:
    ' Params  : strNeuerName
    ' Modified:

    On Error GoTo PROC_ERR

    m_objExcel.ActiveSheet.Name = strNeuerName

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Sub ZeilenSpaltenAutoFit(strBereich As String, blnZeilen As Boolean)
    ' Comments:
    ' Params  : strBereich
    '           blnZeilen
    ' Modified:

    On Error GoTo PROC_ERR

    If blnZeilen Then
        m_objExcel.ActiveSheet.Rows(strBereich).AutoFit
    Else
        m_objExcel.ActiveSheet.Columns(strBereich).AutoFit
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Sub ZelleMarkieren(strZelle As String)
    ' Comments:
    ' Params  : strZelle
    ' Modified:

    On Error GoTo PROC_ERR

    m_objExcel.ActiveSheet.Range(strZelle).Activate

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Sub DruckbereichFestlegen(strBereich As String)
    ' Comments:
    ' Params  : strBereich
    ' Modified:

    On Error GoTo PROC_ERR

    m_objExcel.ActiveSheet.PageSetup.PrintArea = m_objExcel.ActiveSheet.Range(strBereich).Address

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Sub NullEntfernen(strNameBereich As String)
    ' Comments:
    ' Params  : strNameBereich
    ' Modified:

    On Error GoTo PROC_ERR

    m_objExcel.ActiveSheet.Range(strNameBereich).Value2 = Replace(m_objExcel.ActiveSheet.Range(strNameBereich).Value2, "NULL", "nv")

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Sub BenannteBereicheFuellen()
    ' Comments:
    ' Params  :
    ' Modified:

    Dim strBereich As String

    On Error GoTo BenannteBereicheFuellen_Err

    If grstBereiche Is Nothing Then
        Exit Sub
    End If

    If grstEinzelwerte Is Nothing Then
        Do While Not grstBereiche.EOF
            strBereich = grstBereiche!NameBereich
            m_objExcel.ActiveSheet.Range(strBereich).Value2 = m_objExcel.ActiveSheet.Range(strBereich + "_O").Value2
            grstBereiche.MoveNext
        Loop
    Else

        m_objExcel.ActiveSheet.Range("IDAnl").Value2 = Nz(grstEinzelwerte!IDAnl)
        m_objExcel.ActiveSheet.Range("IDVertrag").Value2 = Nz(grstEinzelwerte!IDVertrag)
        m_objExcel.ActiveSheet.Range("BnetzaAusschreibungsdatum").Value2 = Nz(grstEinzelwerte!BnetzaAusschreibungsdatum) 'Task-291

        'Neuerung 01/16: Wenn IDAuftragsart >= 3, dann auch AnlNr und MeLo eintragen
        If gEnBWMi.IDAuftragsart >= 3 Then
            m_objExcel.ActiveSheet.Range("AnlNr").Value2 = Nz(grstEinzelwerte!AnlNr)
        End If

        Do While Not grstBereiche.EOF
            strBereich = grstBereiche!NameBereich
            m_objExcel.ActiveSheet.Range(strBereich).Value2 = Nz(grstEinzelwerte.Fields(strBereich))
            
            grstBereiche.MoveNext
        Loop
        
        'zusatzwind Task-359
        m_objExcel.ActiveSheet.Range("zw_gueltigab").Value2 = Nz(grstEinzelwerte!zw_gueltigab)
        m_objExcel.ActiveSheet.Range("zw_gueltigbis").Value2 = Nz(grstEinzelwerte!zw_gueltigbis)
        m_objExcel.ActiveSheet.Range("zw_Gebotswert").Value2 = Nz(grstEinzelwerte!zw_Gebotswert)
        m_objExcel.ActiveSheet.Range("zw_Standortguete").Value2 = Nz(grstEinzelwerte!zw_Standortguete)
        m_objExcel.ActiveSheet.Range("zw_Korrekturfaktor").Value2 = Nz(grstEinzelwerte!zw_Korrekturfaktor)
        m_objExcel.ActiveSheet.Range("zw_ErmittelterAW").Value2 = Nz(grstEinzelwerte!zw_ErmittelterAW)
        
    End If

    Exit Sub
BenannteBereicheFuellen_Err:
    MsgBox Err.Number & " " & Err.Description
End Sub

Public Sub ArtImportBestimmen(intArtImport As Integer)
    ' Comments:
    ' Params  : intArtImport
    ' Modified:

    On Error GoTo PROC_ERR

    With m_objWorkbook.Worksheets(1)
        If .Range("A37").Value2 = "MeLo-ID" Then 'neu 13.05.19
            intArtImport = 4
        ElseIf .Range("A20").Value2 = "MaLo-ID" Then 'neuer Import, alter Import hatte keine MaLo-ID
            intArtImport = 5
        Else
            If .Range("H29").Value2 = "IDTA" Then 'ganz altes Excel-Sheet
                intArtImport = 3
            Else
                intArtImport = -1
            End If
        End If
    End With

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Sub ExcelwerteAuslesen(ByRef rstBereiche As ADODB.Recordset)
    ' Comments:
    ' Params  : rstBereiche
    ' Modified:

    Dim strNameBereich As String
    Dim strEintragExcel As String

    On Error GoTo ExcelwerteAuslesen_Err

    Do While Not rstBereiche.EOF
        strNameBereich = rstBereiche!NameBereich
        '        Debug.Print strNameBereich
        On Error Resume Next
        strEintragExcel = m_objExcel.ActiveSheet.Range(strNameBereich).Value2
        If Err.Number = 0 Then
            EnBWTransferWerteRueckmeldugen strNameBereich, strEintragExcel
        Else
            Debug.Print strNameBereich

            Err.Clear
        End If
        rstBereiche.MoveNext
    Loop

    Exit Sub

ExcelwerteAuslesen_Err:
    MsgBox Err.Number & " " & Err.Description
End Sub

Public Function BenannterBereichExistiert(strNameBereich As String)
    ' Comments:
    ' Params  : strNameBereich
    ' Returns :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim rngBereich As Excel.Ranges
    Dim fBlnErgebnis As Boolean

    For Each rngBereich In m_objExcel.ActiveSheet.Names
        If rngBereich.Name = strNameBereich Then
            fBlnErgebnis = True
            Exit For
            Exit Function
        End If
    Next

    BenannterBereichExistiert = fBlnErgebnis

PROC_EXIT:
    Exit Function

PROC_ERR:
    Err.Raise Err.Number

End Function

''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''

Public Sub DeactivateExcel()
    ' Comments: Excel deaktivieren, damit User nicht bei folgenden Vorgängen stören kann
    ' Params  :
    ' Source  : BG

    On Error GoTo PROC_ERR

    With m_objExcel
        .WindowState = xlMinimized
        .Interactive = False
        .ScreenUpdating = False
    End With

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.Deactivate"
    Resume PROC_EXIT
End Sub

Public Sub ActivateExcel()
    ' Comments: Excel wieder aktivieren
    ' Params  :
    ' Source  : BG

    On Error GoTo PROC_ERR

    With m_objExcel
        .WindowState = xlMaximized
        .Interactive = True
        .ScreenUpdating = True
        If m_Calculation <> calManual Then
            .Calculation = m_Calculation
        End If
    End With

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.Activate"
    Resume PROC_EXIT
End Sub

Public Property Get ActiveWorksheet() As String
    ' Comments: Gets the name of the active worksheet
    ' Returns : Worksheet name
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    ActiveWorksheet = xlActiveSheet.Name

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.ActiveWorksheet"
    Resume PROC_EXIT
End Property

Public Property Let ActiveWorksheet(ByVal strActiveWorksheetName As String)
    ' Comments: Sets the active worksheet
    ' Params  : strActiveWorksheetName    Worksheet name
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.Worksheets(strActiveWorksheetName)

    xlActiveSheet.Select

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.ActiveWorksheet"
    Resume PROC_EXIT
End Property

Public Property Get AppExcel() As Excel.Application
    ' Comments: Gets a handle to the current instance of Excel
    ' Returns : Handle to the instance of Excel
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Set AppExcel = m_objExcel

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.AppExcel"
    Resume PROC_EXIT
End Property

Public Property Let BottomMargin(ByVal dblBottomMarginSetting As Double)
    ' Comments: Sets the bottom margin of the active worksheet
    ' Params  : dblBottomMarginSetting    Bottom margin
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    xlActiveSheet.PageSetup.BottomMargin = m_objExcel.Application.InchesToPoints(dblBottomMarginSetting)

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.BottomMargin"
    Resume PROC_EXIT
End Property

Public Property Get BottomMargin() As Double
    ' Comments: Gets the bottom margin of the active worksheet
    ' Returns : Double value of the bottom margin
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    BottomMargin = (xlActiveSheet.PageSetup.BottomMargin / 72)

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.BottomMargin"
    Resume PROC_EXIT
End Property

Public Property Get CurWorkbook() As Excel.Workbook
    ' Comments: Gets a handle to the currently open workbook
    ' Returns : Handle to the workbook
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    If Not m_objWorkbook Is Nothing Then
        Set CurWorkbook = m_objWorkbook
    Else
        Set CurWorkbook = m_objExcel.ActiveWorkbook
    End If

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.CurWorkbook"
    Resume PROC_EXIT
End Property

Public Property Get DocumentProperties(ByVal ePropertyItem As gEnumExcelDocumentProperties) As String
    ' Comments: Gets the specified document property
    ' Params  : ePropertyItem     Property to retrieve as a value from the EnumExcelDocumentProperties enumerated type
    ' Returns : The specified document property
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strTxtProperty As String

    Select Case ePropertyItem
        Case gEnumExcelDocumentProperties.xldpAuthor
            strTxtProperty = "Author"
        Case gEnumExcelDocumentProperties.xldpCategory
            strTxtProperty = "Category"
        Case gEnumExcelDocumentProperties.xldpComments
            strTxtProperty = "Comments"
        Case gEnumExcelDocumentProperties.xldpCompany
            strTxtProperty = "Company"
        Case gEnumExcelDocumentProperties.xldpKeywords
            strTxtProperty = "Keywords"
        Case gEnumExcelDocumentProperties.xldpManager
            strTxtProperty = "Manager"
        Case gEnumExcelDocumentProperties.xldpSubject
            strTxtProperty = "Subject"
        Case gEnumExcelDocumentProperties.xldpTitle
            strTxtProperty = "Title"
    End Select

    DocumentProperties = m_objWorkbook.BuiltinDocumentProperties(strTxtProperty).value

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.DocumentProperties"
    Resume PROC_EXIT
End Property

Public Property Let DocumentProperties(ByVal ePropertyItem As gEnumExcelDocumentProperties, ByVal strText As String)
    ' Comments: Sets the value of the specified document property
    ' Params  : ePropertyItem   Document property to set as defined by the EnumExcelDocumentProperties enumerated type.
    '           strText         Property value to set
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strTxtProperty As String

    Select Case ePropertyItem
        Case gEnumExcelDocumentProperties.xldpAuthor
            strTxtProperty = "Author"
        Case gEnumExcelDocumentProperties.xldpCategory
            strTxtProperty = "Category"
        Case gEnumExcelDocumentProperties.xldpComments
            strTxtProperty = "Comments"
        Case gEnumExcelDocumentProperties.xldpCompany
            strTxtProperty = "Company"
        Case gEnumExcelDocumentProperties.xldpKeywords
            strTxtProperty = "Keywords"
        Case gEnumExcelDocumentProperties.xldpManager
            strTxtProperty = "Manager"
        Case gEnumExcelDocumentProperties.xldpSubject
            strTxtProperty = "Subject"
        Case gEnumExcelDocumentProperties.xldpTitle
            strTxtProperty = "Title"
    End Select

    m_objWorkbook.BuiltinDocumentProperties(strTxtProperty) = strText

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.DocumentProperties"
    Resume PROC_EXIT
End Property

Public Property Get ExcelCaption() As String
    ' Comments: Gets the caption of Excel
    ' Returns : String value of the caption
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    ExcelCaption = m_objExcel.Caption

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.ExcelCaption"
    Resume PROC_EXIT
End Property

Public Property Let ExcelCaption(ByVal strText As String)
    ' Comments: Sets the Excel caption
    ' Params  : strText         Set the Excel caption.
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    m_objExcel.Caption = strText

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.ExcelCaption"
    Resume PROC_EXIT
End Property

Public Property Get ExcelWindowState() As genumWindowState
    ' Comments: Gets the Excel window state of the active workbook
    ' Returns : Window state as a value from the enumWindowState enumerated type
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    ExcelWindowState = m_objExcel.WindowState

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.ExcelWindowState"
    Resume PROC_EXIT
End Property

Public Property Let ExcelWindowState(ByVal eWindowState As genumWindowState)
    ' Comments: Sets the Excel window state of the active workbook
    ' Params  : eWindowState      Excel window state as defined by the enumWindowState enumerated type
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    m_objExcel.WindowState = eWindowState

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.ExcelWindowState"
    Resume PROC_EXIT
End Property

Public Property Get LeftFooter() As String
    ' Comments: Gets the left footer value in the active worksheet
    ' Returns : String value of the left footer
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    LeftFooter = xlActiveSheet.PageSetup.LeftFooter

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.LeftFooter"
    Resume PROC_EXIT
End Property

Public Property Let LeftFooter(ByVal strText As String)
    ' Comments: Sets the left footer value in the active worksheet
    ' Params  : strText       Left footer value
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    xlActiveSheet.PageSetup.LeftFooter = strText

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.LeftFooter"
    Resume PROC_EXIT
End Property

Public Property Get LeftHeader() As String
    ' Comments: Gets the left header value in the active worksheet
    ' Returns : String value of the left header
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    LeftHeader = xlActiveSheet.PageSetup.LeftHeader

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.LeftHeader"
    Resume PROC_EXIT
End Property

Public Property Let LeftHeader(ByVal strText As String)
    ' Comments: Sets the left header value in the active worksheet
    ' Params  : strText     Left header value
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    xlActiveSheet.PageSetup.LeftHeader = strText

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.LeftHeader"
    Resume PROC_EXIT
End Property

Public Property Get LeftMargin() As Double
    ' Comments: Gets the left margin value in the active worksheet
    ' Returns : Left margin value
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    LeftMargin = (xlActiveSheet.PageSetup.LeftMargin / 72)

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.LeftMargin"
    Resume PROC_EXIT
End Property

Public Property Let LeftMargin(ByVal dblLeftMarginSetting As Double)
    ' Comments: Sets the left margin value in the active worksheet
    ' Params  : dblLeftMarginSetting    Left margin value
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    xlActiveSheet.PageSetup.LeftMargin = m_objExcel.Application.InchesToPoints(dblLeftMarginSetting)

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.LeftMargin"
    Resume PROC_EXIT
End Property

Public Property Get PageOrientation() As genumPageOrientation
    ' Comments: Gets the page orientation of the active worksheet
    ' Returns : Page orientation as a value from the enumPageOrientation enumerated type
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    PageOrientation = xlActiveSheet.PageSetup.Orientation

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.PageOrientation"
    Resume PROC_EXIT
End Property

Public Property Let PageOrientation(ByVal ePageOrientation As genumPageOrientation)
    ' Comments: Sets the page orientation of the active worksheet
    ' Params  : ePageOrientation    Page orientation as defined by the enumPageOrientation enumerated type
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    xlActiveSheet.PageSetup.Orientation = ePageOrientation

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.PageOrientation"
    Resume PROC_EXIT
End Property

Public Property Let RightFooter(ByVal strText As String)
    ' Comments: Sets the right footer value in the active worksheet
    ' Params  : strText       Right footer value
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    xlActiveSheet.PageSetup.RightFooter = strText

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.RightFooter"
    Resume PROC_EXIT
End Property

Public Property Get RightFooter() As String
    ' Comments: Gets the right footer value in the active worksheet
    ' Returns : String value of the right footer
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    RightFooter = xlActiveSheet.PageSetup.LeftFooter

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.RightFooter"
    Resume PROC_EXIT
End Property

Public Property Let RightHeader(ByVal strText As String)
    ' Comments: Sets the right header value in the active worksheet
    ' Params  : strText       Right header value
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    xlActiveSheet.PageSetup.RightHeader = strText

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.RightHeader"
    Resume PROC_EXIT
End Property

Public Property Get RightHeader() As String
    ' Comments: Gets the right header value in the active worksheet
    ' Returns : String value of the right header
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    RightHeader = xlActiveSheet.PageSetup.RightHeader

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.RightHeader"
    Resume PROC_EXIT
End Property

Public Property Get RightMargin() As Double
    ' Comments: Gets the right margin of the active worksheet
    ' Returns : Right margin value
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    RightMargin = (xlActiveSheet.PageSetup.RightMargin / 72)

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.RightMargin"
    Resume PROC_EXIT
End Property

Public Property Let RightMargin(ByVal dblRightMarginSetting As Double)
    ' Comments: Sets the right margin of the active worksheet
    ' Params  : dblRightMarginSetting   Right margin value
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    xlActiveSheet.PageSetup.RightMargin = m_objExcel.Application.InchesToPoints(dblRightMarginSetting)

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.RightMargin"
    Resume PROC_EXIT
End Property

Public Property Get TopMargin() As Double
    ' Comments: Gets the top margin of the active worksheet
    ' Returns : Top margin value
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    TopMargin = (xlActiveSheet.PageSetup.TopMargin / 72)

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.TopMargin"
    Resume PROC_EXIT
End Property

Public Property Let TopMargin(ByVal dblTopMarginSetting As Double)
    ' Comments: Sets the top margin of the active worksheet
    ' Params  : dblTopMarginSetting   Top margin value
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    xlActiveSheet.PageSetup.TopMargin = m_objExcel.Application.InchesToPoints(dblTopMarginSetting)

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.TopMargin"
    Resume PROC_EXIT
End Property

Public Property Let Visible(ByVal fValue As Boolean)
    ' Comments: Sets the visibility of the active worksheet
    ' Params  : fValue      True to make the active worksheet visible, False otherwise
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    m_objExcel.Visible = fValue

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.Visible"
    Resume PROC_EXIT
End Property

Public Property Get Visible() As Boolean
    ' Comments: Gets the visibility of the active worksheet
    ' Returns : True if the active worksheet is visible, False if it is not
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Visible = m_objExcel.Visible

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.Visible"
    Resume PROC_EXIT
End Property

Public Property Get WorkbookCaption() As String
    ' Comments: Gets the caption of the active workbook
    ' Returns : String value of the caption
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    WorkbookCaption = m_objExcel.ActiveWindow.Caption

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.WorkbookCaption"
    Resume PROC_EXIT
End Property

Public Property Let WorkbookCaption(ByVal strText As String)
    ' Comments: Sets the caption of the active workbook
    ' Params  : strText     Caption to assign to the active workbook
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    m_objExcel.ActiveWindow.Caption = strText

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.WorkbookCaption"
    Resume PROC_EXIT
End Property

Public Property Get WorkbookWindowState() As genumWindowState
    ' Comments: Gets the window state of the active workbook
    ' Returns : Window state as a value from the enumWindowState enumerated type
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    WorkbookWindowState = m_objExcel.ActiveWindow.WindowState

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.WorkbookWindowState"
    Resume PROC_EXIT
End Property

Public Property Let WorkbookWindowState(ByVal eWindowState As genumWindowState)
    ' Comments: Sets the window state of the active workbook
    ' Params  : eWindowState     Window state as defined by the enumWindowState enumerated type
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    m_objExcel.ActiveWindow.WindowState = eWindowState

PROC_EXIT:
    Exit Property

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.WorkbookWindowState"
    Resume PROC_EXIT
End Property

Public Sub ActWinDisplayGridLines(fVisible As Boolean)
    ' Comments: Hides or Displays Worksheet gridlines.
    ' Params  : fVisible      True to make visible
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    m_objExcel.ActiveWindow.DisplayGridlines = fVisible

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.ActWinDisplayGridLines"
    Resume PROC_EXIT
End Sub

Public Sub ActWinDisplayHeadings(fVisible As Boolean)
    ' Comments: Hides or Displays Worksheet Headings.
    ' Params  : fVisible      True to make visible
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    m_objExcel.ActiveWindow.DisplayHeadings = fVisible

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.ActWinDisplayHeadings"
    Resume PROC_EXIT
End Sub

Public Sub ActWinDisplayHorizontalScrollBar(fVisible As Boolean)
    ' Comments: Hides or Displays the Horizontal Scroll Bar.
    ' Params  : fVisible      True to make visible
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    m_objExcel.ActiveWindow.DisplayHorizontalScrollBar = fVisible

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.ActWinDisplayHorizontalScrollBar"
    Resume PROC_EXIT
End Sub

Public Sub ActWinDisplayVerticalScrollBar(fVisible As Boolean)
    ' Comments: Hides or Displays the Vertical Scroll Bar.
    ' Params  : fVisible      True to make visible
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    m_objExcel.ActiveWindow.DisplayVerticalScrollBar = fVisible

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.ActWinDisplayVerticalScrollBar"
    Resume PROC_EXIT
End Sub

Public Sub ActWinDisplayWrkBkTabs(fVisible As Boolean)
    ' Comments: Hides or Displays the Workbook Tabs.
    ' Params  : fVisible      True to make visible
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    m_objExcel.ActiveWindow.DisplayWorkbookTabs = fVisible

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.ActWinDisplayWrkBkTabs"
    Resume PROC_EXIT
End Sub

Public Sub ActWinSetWindowCaption(strCaption As String)
    ' Comments: Sets the window caption  for the Active Window.
    ' Params  : strCaption      String containing text to place in the caption.
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    m_objExcel.ActiveWindow.Caption = strCaption

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.ActWinSetWindowCaption"
    Resume PROC_EXIT
End Sub

Public Sub ActWinSetWindowState(eXlWindowState As XlWindowState)
    ' Comments: Sets the window state for the active window.
    ' Params  : eXlWindowState      Integer representing the window state
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    m_objExcel.ActiveWindow.WindowState = eXlWindowState

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.ActWinSetWindowState"
    Resume PROC_EXIT
End Sub

Public Sub AppDisplayFormulaBar(fVisible As Boolean)
    ' Comments: Hides or Displays the Formula Bar
    ' Params  : fVisible      True to make visible
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    m_objExcel.DisplayFormulaBar = fVisible

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.AppDisplayFormulaBar"
    Resume PROC_EXIT
End Sub

Public Sub AppDisplayStatusBar(fVisible As Boolean)
    ' Comments: Hides or Displays the Status Bar.
    ' Params  : fVisible      True to make visible
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    m_objExcel.DisplayStatusBar = fVisible

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.AppDisplayStatusBar"
    Resume PROC_EXIT
End Sub

Public Sub AppSetWindowCaption(strCaption As String)
    ' Comments: Sets the window caption for the application.
    ' Params  : strCaption        String containing text to place in the caption.
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    m_objExcel.Caption = strCaption

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.AppSetWindowCaption"
    Resume PROC_EXIT
End Sub

Public Sub AppSetWindowState(eXlWindowState As XlWindowState)
    ' Comments: Sets the window state for the application.
    ' Params  : eXlWindowState    Integer representing the window state
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    m_objExcel.WindowState = eXlWindowState

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.AppSetWindowState"
    Resume PROC_EXIT
End Sub

Public Sub CloseExcel()
    ' Comments: Closes Excel
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    m_objExcel.Quit

    Set m_objExcel = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.CloseExcel"
    Resume PROC_EXIT
End Sub

Public Sub CloseWorkbook(fSave As Boolean)
    ' Comments: Closes the current workbook
    ' Params  : fSave       True to save changes, False to discard changes
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    m_objWorkbook.Close SaveChanges:=fSave

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.CloseWorkbook"
    Resume PROC_EXIT
End Sub

Public Sub CreatePivotTable(strTableName As String, strConnect As String, strQuery As String, strDestCell As String, strPivotFields As String, strOrientation As String)
    ' Comments: Creates a Pivot Table from an External DataSource
    ' Params  : strTableName      Name of the Pivot Table
    '           strConnect        Connect string for external database
    '           strQuery          The sql query used to get the data.
    '           strDestCell       Destination cell for the table.
    '           strPivotFields    String of delimited fields to be used in the table.
    '           strOrientation    String of delemited Values representing the orientation to the fields in the table.
    '                             The number and order of items must match the the fields array.
    '                             Values may be Integers or Excel Type names:
    '                                xlHidden = 0
    '                                xlRowField = 1
    '                                xlColumnField = 2
    '                                xlPageField = 3
    '                                xlDataField = 4
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim oPivot As Excel.PivotTable
    Dim oRange As Excel.Range
    Dim astrQueryArray() As String
    Dim varDataSource As Variant
    Dim intI As Integer
    Dim intStartPos As Integer
    Dim colPivotFields As Collection
    Dim colOrientation As Collection

    Set m_objActiveSheet = m_objExcel.ActiveSheet

    m_objActiveSheet.Select

    Set oRange = m_objActiveSheet.Range(strDestCell)

    ' This code checks the lenght of the strQuery Parameter.
    ' Excel has a limitation of 255 characters which can be passed to an object.
    ' split into pieces and then appended to the strQueryArray.
    ' The datasource property of the pivot table object expects the first item in the array to be the Connect String, all other items are considered to be the query string
    If Len(strQuery) > 255 Then

        ReDim astrQueryArray(0)
        astrQueryArray(0) = strConnect

        intStartPos = 1
        For intI = 1 To Len(strQuery) / 255 + 1
            ReDim Preserve astrQueryArray(0 To intI)
            astrQueryArray(intI) = Mid$(strQuery, intStartPos, 255)
            intStartPos = intStartPos + 255
        Next
        varDataSource = astrQueryArray
    End If
    Set colPivotFields = ParseString(strPivotFields, ";")
    Set colOrientation = ParseString(strOrientation, ";")

    m_objActiveSheet.PivotTableWizard SourceType:=xlExternal, SourceData:=varDataSource, tableDestination:=oRange, TableName:=strTableName, BackgroundQuery:=False

    Set oPivot = m_objActiveSheet.PivotTables(strTableName)
    With oPivot
        For intI = 1 To colPivotFields.count
            .PivotFields(colPivotFields.Item(intI)).Orientation = colOrientation.Item(intI)
        Next intI
    End With

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.CreatePivotTable"
    Resume PROC_EXIT
End Sub

Public Sub CreateSummaryColumn(eSummaryType As genumSummaryType, strRange As String, Optional fIncludeGrandTotal As Boolean = False)
    ' Comments: For each column, summarize the data based on the summary type
    ' Params  : eSummaryType          Type of summarization
    '           strRange              Cell address or cell range
    '           fIncludeGrandTotal    True to compute grand total; False otherwise
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet
    Dim rngSelectedRange As Excel.Range
    Dim intSelectedRow As Integer
    Dim strSummaryType As String

    Select Case eSummaryType
        Case genumSummaryType.stAverage
            strSummaryType = "Avg"
        Case genumSummaryType.stCount
            strSummaryType = "Count"
        Case genumSummaryType.stSum
            strSummaryType = "Sum"
    End Select

    Set xlActiveSheet = m_objWorkbook.ActiveSheet
    Set rngSelectedRange = xlActiveSheet.Range(strRange)

    For intSelectedRow = 1 To rngSelectedRange.Rows.count
        SetCellFormula_ByRange rngSelectedRange.Cells(intSelectedRow, rngSelectedRange.Columns.count + 1).Address, "=" & strSummaryType & "(" & rngSelectedRange.Cells(intSelectedRow, 1).Address & ":" & rngSelectedRange.Cells(intSelectedRow, rngSelectedRange.Columns.count).Address & ")"
    Next intSelectedRow

    If fIncludeGrandTotal Then
        SetCellFormula_ByRange rngSelectedRange.Cells(intSelectedRow, rngSelectedRange.Columns.count + 1).Address, "=" & strSummaryType & "(" & rngSelectedRange.Cells(1, rngSelectedRange.Columns.count + 1).Address & ":" & rngSelectedRange.Cells(intSelectedRow - 1, rngSelectedRange.Columns.count + 1).Address & ")"
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.CreateSummaryColumn"
    Resume PROC_EXIT
End Sub

Public Sub CreateSummaryRow(eSummaryType As genumSummaryType, strRange As String, Optional fIncludeGrandTotal As Boolean = False)
    ' Comments: For each row, summarize the data based on the summary type
    ' Params  : eSummaryType          Type of summarization
    '           strRange              Cell address or cell range
    '           fIncludeGrandTotal    True to compute grand total; False otherwise
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet
    Dim rngSelectedRange As Excel.Range
    Dim intSelectedColumn As Integer
    Dim strSummaryType As String

    Select Case eSummaryType
        Case genumSummaryType.stAverage
            strSummaryType = "Avg"
        Case genumSummaryType.stCount
            strSummaryType = "Count"
        Case genumSummaryType.stSum
            strSummaryType = "Sum"
    End Select

    Set xlActiveSheet = m_objWorkbook.ActiveSheet
    Set rngSelectedRange = xlActiveSheet.Range(strRange)

    For intSelectedColumn = 1 To rngSelectedRange.Columns.count
        SetCellFormula_ByRange rngSelectedRange.Cells(rngSelectedRange.Rows.count + 1, intSelectedColumn).Address, "=" & strSummaryType & "(" & rngSelectedRange.Cells(1, intSelectedColumn).Address & ":" & rngSelectedRange.Cells(rngSelectedRange.Rows.count, intSelectedColumn).Address & ")"
    Next intSelectedColumn

    If fIncludeGrandTotal Then
        SetCellFormula_ByRange rngSelectedRange.Cells(rngSelectedRange.Rows.count + 1, intSelectedColumn).Address, "=" & strSummaryType & "(" & rngSelectedRange.Cells(rngSelectedRange.Rows.count + 1, 1).Address & ":" & rngSelectedRange.Cells(rngSelectedRange.Rows.count + 1, intSelectedColumn - 1).Address & ")"
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.CreateSummaryRow"
    Resume PROC_EXIT
End Sub

'Public Sub CreateTableFromAccess(strDatabase As String, strDataSource As String, fFieldNames As Boolean, Optional varMaxRecs As Variant)
'  ' Comments: Gets the contents of an Access table or query into the current document
'  ' Params  : strDatabse      Full path and name of the Access database you want to read from
'  '           strDataSource   Name of a table or query in the database to read records from
'  '           fFieldNames     True to put the field names in the first row, false otherwise.
'  '           varMaxRecs      Optional: set to the maximum number of records you want to retrieve. To include all records, don't specify this argument.
'  ' Source  : Total Visual SourceBook
'
'  On Error GoTo PROC_ERR
'
'  Dim dbs As adodb.Database
'  Dim rst As adodb.Recordset
'  Dim intCounter As Integer
'  Dim intFieldCount As Integer
'  Dim lngRowCount As Long
'  Dim varField As Variant
'
'  ' Open the database objects
'  Set dbs = adodb.DBEngine.OpenDatabase(strDatabase)
'  Set rst = dbs.OpenRecordset(strDataSource)
'  intFieldCount = rst.Fields.Count
'
'  ' Add the field names if specified
'  If fFieldNames Then
'    For intCounter = 1 To intFieldCount
'      m_objWorkbook.ActiveSheet.Cells(1, intCounter).Value = rst.Fields(intCounter - 1).Name
'    Next intCounter
'  End If
'
'  ' Start inserting data on the second row of the table
'  lngRowCount = 2
'
'  With rst
'    ' Loop through all records
'    Do Until .EOF
'
'      For intCounter = 1 To intFieldCount
'        ' Add each fields value
'        varField = .Fields(intCounter - 1).Value
'
'        ' Handle null field values
'        If IsNull(varField) Then
'          varField = "<null>"
'        End If
'
'        m_objWorkbook.ActiveSheet.Cells(lngRowCount, intCounter).Value = varField
'
'      Next intCounter
'
'      lngRowCount = lngRowCount + 1
'
'      ' See if we are still in range
'      If Not IsMissing(varMaxRecs) Then
'        If lngRowCount > varMaxRecs Then
'          Exit Do
'        End If
'      End If
'
'      ' Move to the next record
'      .MoveNext
'
'    Loop
'  End With
'
'  ' Cleanup
'  rst.Close
'  dbs.Close
'
'PROC_EXIT:
'  Exit Sub
'
'PROC_ERR:
'  MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.CreateTableFromAccess"
'  Resume PROC_EXIT
'End Sub

'Public Sub CreateTableFromAccessFast(strDatabase As String, strDataSource As String, fFieldNames As Boolean, Optional varMaxRecs As Variant)
'  ' Comments: Gets the contents of an Access table or query into the current document.
'  ' Params  : strDatabse      Full path and name of the Access database you want to read from
'  '           strDataSource   Name of a table or query in the database to read records from
'  '           fFieldNames     True to put the field names in the first row, false otherwise.
'  '           varMaxRecs      Optional: set to the maximum number of records you want to retrieve. To include all records, don't specify this argument.
'  ' Source  : Total Visual SourceBook
'
'  ' Notes: This proc uses the Excel CopyRecordset method to make the import of Access data almost instantaneous. Use this method if you don't need to modify the data from the recordset as it comes in.
'  '        If you do need to modify records on the fly as they come in, see the CreateTableFromAccess() procedure for a recordset-looping version of this code.
'
'  On Error GoTo PROC_ERR
'
'  Dim dbs As adodb.Database
'  Dim rst As adodb.Recordset
'  Dim intCounter As Integer
'  Dim intFieldCount As Integer
'  Dim lngRowCount As Long
'
'  ' Open the database objects
'  Set dbs = adodb.DBEngine.OpenDatabase(strDatabase)
'  Set rst = dbs.OpenRecordset(strDataSource)
'  intFieldCount = rst.Fields.Count
'
'  ' Add the field names if specified
'  If fFieldNames Then
'    For intCounter = 1 To intFieldCount
'      m_objWorkbook.ActiveSheet.Cells(1, intCounter).Value = rst.Fields(intCounter - 1).Name
'    Next intCounter
'  End If
'
'  ' Start inserting data on the second row of the table
'  lngRowCount = 2
'
'  With m_objWorkbook.ActiveSheet
'    .Cells(lngRowCount, 1).CopyFromRecordset rst
'    If Not IsMissing(varMaxRecs) Then
'      .UsedRange.Offset(lngRowCount - 1 + varMaxRecs, 0).Clear
'    End If
'  End With
'
'  ' Cleanup
'  rst.Close
'  dbs.Close
'
'PROC_EXIT:
'  Exit Sub
'
'PROC_ERR:
'  MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.CreateTableFromAccessFast"
'  Resume PROC_EXIT
'End Sub

Public Sub CreateWorkbook(Optional strName As String)
    ' Comments: Creates a new workbook and saves it
    ' Params  : strName       Name for the new workbook
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    ' First, we tell Excel not to display any alert messages.
    m_objExcel.DisplayAlerts = False

    ' Next we add the new workbook
    Set m_objWorkbook = m_objExcel.Workbooks.Add

    ' Save it with the specified file name
    If strName <> "" Then
        m_objWorkbook.SaveAs FileName:=strName
    End If
    
    ' Turn Display Alerts back on so we don't leave Excel in a state where alert messages are supressed.
    m_objExcel.DisplayAlerts = True

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.CreateWorkbook"
    Resume PROC_EXIT
End Sub

Public Sub CreateWorksheet(strName As String)
    ' Comments: Creates a new worksheet
    ' Params  : strName       Name for the new workbook
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    ' First, we tell Excel not to display any alert messages.
    m_objExcel.DisplayAlerts = False

    Set m_objWorksheet = m_objWorkbook.Worksheets.Add(type:=xlWorksheet)
    m_objWorksheet.Name = strName
    m_objWorksheet.Select
    m_objWorksheet.Move After:=m_objWorkbook.Worksheets(m_objWorkbook.Worksheets.count)

    ' Turn Display Alerts back on so we don't leave Excel in a state where alert messages are supressed.
    m_objExcel.DisplayAlerts = True

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.CreateWorksheet"
    Resume PROC_EXIT

End Sub

Public Sub DeleteColumn_ByColumn(ByVal intColumnPosition As Integer)
    ' Comments: Delete the column
    ' Params  : intColumnPosition     Column number to delete
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strCellAddress As String

    strCellAddress = GetCellAddress(1, intColumnPosition, False, False, True)

    DeleteColumn_ByRange (strCellAddress)

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.DeleteColumn_ByColumn"
    Resume PROC_EXIT
End Sub

Public Sub DeleteColumn_ByRange(ByVal strRange As String)
    ' Comments: Delete the column(s) by range
    ' Params  : strRange            Cell address or cell range of column(s) to delete
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    xlActiveSheet.Range(strRange).EntireColumn.Delete (Excel.XlDeleteShiftDirection.xlShiftToLeft)

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.DeleteColumn_ByRange"
    Resume PROC_EXIT
End Sub

Public Sub DeleteRow_ByRange(ByVal strRange As String)
    ' Comments: Delete the Row(s) by range
    ' Params  : strRange            Cell address or cell range of row(s) to delete
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    xlActiveSheet.Range(strRange).EntireRow.Delete (Excel.XlDeleteShiftDirection.xlShiftUp)

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.DeleteRow_ByRange"
    Resume PROC_EXIT
End Sub

Public Sub DeleteRow_ByRow(ByVal intRowPosition As Integer)
    ' Comments: Delete the row
    ' Params  : intRowPosition        Row number to delete
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strCellAddress As String

    strCellAddress = GetCellAddress(intRowPosition, 1, False, False, True)

    DeleteRow_ByRange strCellAddress

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.DeleteRow_ByRow"
    Resume PROC_EXIT
End Sub

Public Sub DeleteWorksheet(ByVal strWorksheetName As String)
    ' Comments: Delete the active Worksheet
    ' Params  : strWorksheetName      Name of the active Worksheet
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    m_objExcel.DisplayAlerts = False

    ActiveWorksheet = strWorksheetName

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    xlActiveSheet.Delete

    m_objExcel.DisplayAlerts = True

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.DeleteWorksheet"
    Resume PROC_EXIT
End Sub

Public Function GetCellAddress(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer, ByVal fIsRowAbsolute As Boolean, ByVal fIsColumnAbsolute As Boolean, ByVal fIsA1Style As Boolean) As String
    ' Comments: Convert the Row/Column to cell address 'A1' format
    ' Params  : intRowPosition        The number representing the row position
    '           intColumnPosition     The number representing the column position
    '           fIsRowAbsolute        True to return the row part of the reference as an absolute reference
    '           fIsColumnAbsolute     True to return the column part of the reference as an absolute reference
    '           fIsA1Style            'A1' or 'R1C1' style
    ' Returns : String value of the cell address in 'A1' format
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlReferenceStyle As Excel.xlReferenceStyle
    Dim xlActiveSheet As Excel.Worksheet
    Dim xlActiveRange As Excel.Range

    Set xlActiveSheet = m_objWorkbook.ActiveSheet
    Set xlActiveRange = xlActiveSheet.Cells(intRowPosition, intColumnPosition)

    If fIsA1Style Then
        xlReferenceStyle = Excel.xlReferenceStyle.xlA1
    Else
        xlReferenceStyle = Excel.xlReferenceStyle.xlR1C1
    End If

    GetCellAddress = xlActiveRange.Address(fIsRowAbsolute, fIsColumnAbsolute, xlReferenceStyle)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.GetCellAddress"
    Resume PROC_EXIT
End Function

Public Function GetCellFontBold_ByRange(ByVal strRange As String) As genumTripleState
    ' Comments: Get the bold font for the cell address or cell range
    ' Params  : strRange          Cell address or cell range
    ' Returns : Bold font as a value from the enumTripleState enumerated type
    ' Source  : Total Visual SourceBook

    Dim xlActiveSheet As Excel.Worksheet
    Dim fTestResults As Boolean
    Dim enumTSReturnValue As genumTripleState

    On Error Resume Next

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    fTestResults = xlActiveSheet.Range(strRange).Font.Bold

    If Err.Number = 0 Then
        If fTestResults Then
            enumTSReturnValue = tsyes
        Else
            enumTSReturnValue = tsNo
        End If
    Else
        enumTSReturnValue = tsMultipleStates
    End If

    GetCellFontBold_ByRange = enumTSReturnValue
End Function

Public Function GetCellFontBold_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer) As genumTripleState
    ' Comments: Get the bold font for the row/column.
    ' Params  : intRowPosition        The number representing the row position
    '           intColumnPosition     The number representing the column position
    ' Returns : Bold font as a value from the enumTripleState enumerated type
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strCellAddress As String

    strCellAddress = GetCellAddress(intRowPosition, intColumnPosition, False, False, True)

    GetCellFontBold_ByRowColumn = GetCellFontBold_ByRange(strCellAddress)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.GetCellFontBold_ByRowColumn"
    Resume PROC_EXIT
End Function

Public Function GetCellFontItalic_ByRange(ByVal strRange As String) As genumTripleState
    ' Comments: Get the italic font for the cell address or cell range
    ' Params  : strRange          Cell address or cell range
    ' Returns : Italic font as a value from the enumTripleState enumerated type
    ' Source  : Total Visual SourceBook

    Dim xlActiveSheet As Excel.Worksheet
    Dim fTestResults As Boolean
    Dim enumTSReturnValue As genumTripleState

    On Error Resume Next

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    fTestResults = xlActiveSheet.Range(strRange).Font.Italic

    If Err.Number = 0 Then
        If fTestResults Then
            enumTSReturnValue = tsyes
        Else
            enumTSReturnValue = tsNo
        End If
    Else
        enumTSReturnValue = tsMultipleStates
    End If

    GetCellFontItalic_ByRange = enumTSReturnValue
End Function

Public Function GetCellFontItalic_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer) As genumTripleState
    ' Comments: Get the italic font for the row/column
    ' Params  : intRowPosition        The number representing the row position
    '           intColumnPosition     The number representing the column position
    ' Returns : Italic font as a value from the enumTripleState enumerated type
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strCellAddress As String

    strCellAddress = GetCellAddress(intRowPosition, intColumnPosition, False, False, True)

    GetCellFontItalic_ByRowColumn = GetCellFontItalic_ByRange(strCellAddress)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.GetCellFontItalic_ByRowColumn"
    Resume PROC_EXIT
End Function

Public Function GetCellFontName_ByRange(ByVal strRange As String) As String
    ' Comments: Get the font name that is set for the cell address or cell range
    ' Params  : strRange          Cell address or cell range
    ' Returns : String value of the font name, or empty string if the range includes multiple fonts
    ' Source  : Total Visual SourceBook

    Dim xlActiveSheet As Excel.Worksheet
    Dim strTestResults As String
    Dim strReturnValue As String

    On Error Resume Next

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    strTestResults = xlActiveSheet.Range(strRange).Font.Name

    If Err.Number = 0 Then
        strReturnValue = strTestResults
    Else
        strReturnValue = ""
    End If

    GetCellFontName_ByRange = strReturnValue
End Function

Public Function GetCellFontName_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer) As String
    ' Comments: Get the font name that is set for the row/column position
    ' Params  : intRowPosition        The number representing the row position
    '           intColumnPosition     The number representing the column position
    ' Returns : String value of the font name, or empty string if the selection includes multiple fonts
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strCellAddress As String

    strCellAddress = GetCellAddress(intRowPosition, intColumnPosition, False, False, True)

    GetCellFontName_ByRowColumn = GetCellFontName_ByRange(strCellAddress)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.GetCellFontName_ByRowColumn"
    Resume PROC_EXIT
End Function

Public Function GetCellFontSize_ByRange(ByVal strRange As String) As Double
    ' Comments: Get the font size for the cell address or cell range
    ' Params  : strRange          Cell address or cell range
    ' Returns : Double value of the font size
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    GetCellFontSize_ByRange = xlActiveSheet.Range(strRange).Font.size

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.GetCellFontSize_ByRange"
    Resume PROC_EXIT
End Function

Public Function GetCellFontSize_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer) As Double
    ' Comments: Get the font size for the row/column position.
    ' Params  : intRowPosition        The number representing the row position
    '           intColumnPosition     The number representing the column position
    ' Returns : Double value of the font size
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strCellAddress As String

    strCellAddress = GetCellAddress(intRowPosition, intColumnPosition, False, False, True)

    GetCellFontSize_ByRowColumn = GetCellFontSize_ByRange(strCellAddress)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.GetCellFontSize_ByRowColumn"
    Resume PROC_EXIT

End Function

Public Function GetCellFontUnderline_ByRange(ByVal strRange As String) As genumUnderline
    ' Comments: Get the underline font for the cell address or cell range.
    ' Params  : strRange          Cell address or cell range
    ' Returns : Underline font as a value from the enumUnderline enumerated type
    ' Source  : Total Visual SourceBook

    Dim xlActiveSheet As Excel.Worksheet
    Dim enumTSReturnValue As genumUnderline

    On Error Resume Next

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    enumTSReturnValue = xlActiveSheet.Range(strRange).Font.UnderLine

    If Err.Number <> 0 Then
        enumTSReturnValue = ulMultipleStylesFound
    End If

    GetCellFontUnderline_ByRange = enumTSReturnValue
End Function

Public Function GetCellFontUnderline_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer) As genumUnderline
    ' Comments: Get the underline font for the row/column position.
    ' Params  : intRowPosition        The number representing the row position
    '           intColumnPosition     The number representing the column position
    ' Returns : Underline font as a value from the enumGetUnderline enumerated type
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strCellAddress As String

    strCellAddress = GetCellAddress(intRowPosition, intColumnPosition, False, False, True)

    GetCellFontUnderline_ByRowColumn = GetCellFontUnderline_ByRange(strCellAddress)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.GetCellFontUnderline_ByRowColumn"
    Resume PROC_EXIT
End Function

Public Function GetCellFormula_ByRange(ByVal strCellAddress As String) As String
    ' Comments: Get the formula for the cell address
    ' Params  : strCellAddress        Cell Address
    ' Returns : String value of the cell formula, or empty string for multiple cell range
    ' Source  : Total Visual SourceBook

    Dim xlActiveSheet As Excel.Worksheet
    Dim strCellFormula As String

    On Error Resume Next

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    ' Cannot determine formula for a range
    If xlActiveSheet.Cells.Range(strCellAddress).count = 1 Then

        If xlActiveSheet.Range(strCellAddress).HasFormula Then
            strCellFormula = xlActiveSheet.Range(strCellAddress).Formula
        End If

    End If

    GetCellFormula_ByRange = strCellFormula
End Function

Public Function GetCellFormula_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer) As String
    ' Comments: Get the formula for the row/column position
    ' Params  : intRowPosition        The number representing the row position
    '           intColumnPosition     The number representing the column position
    ' Returns : String value of the cell formula, or empty string for multiple cell range
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strCellAddress As String

    strCellAddress = GetCellAddress(intRowPosition, intColumnPosition, False, False, True)

    GetCellFormula_ByRowColumn = GetCellFormula_ByRange(strCellAddress)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.GetCellFormula_ByRowColumn"
    Resume PROC_EXIT
End Function

Public Function GetCellValue_ByRange(ByVal strCellAddress As String) As String
    ' Comments: Get the contents of the specified cell address
    ' Params  : strCellAddress        Cell address
    ' Returns : String value of the cell's contents, or an empty string for multiple cells
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    ' Only acquire the value from a single cell, not multiple cells
    If xlActiveSheet.Cells.Range(strCellAddress).count = 1 Then
        GetCellValue_ByRange = xlActiveSheet.Range(strCellAddress).value
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.GetCellValue_ByRange"
    Resume PROC_EXIT
End Function

Public Function GetCellValue_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer) As String
    ' Comments: Get the cell value for the row/column
    ' Params  : intRowPosition        The number representing the row position
    '           intColumnPosition     The number representing the column position
    ' Returns : String value of the cell's contents, or an empty string for multiple cells
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strCellAddress As String

    strCellAddress = GetCellAddress(intRowPosition, intColumnPosition, False, False, True)

    GetCellValue_ByRowColumn = GetCellValue_ByRange(strCellAddress)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.GetCellValue_ByRowColumn"
    Resume PROC_EXIT
End Function

Public Sub InsertColumn_ByColumn(ByVal intColumnPosition As Integer)
    ' Comments: Insert a column based on the column position
    ' Params  : intColumnPosition     The number representing the column position
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strCellAddress As String

    strCellAddress = GetCellAddress(1, intColumnPosition, False, False, True)

    InsertColumn_ByRange strCellAddress

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.InsertColumn_ByColumn"
    Resume PROC_EXIT
End Sub

Public Sub InsertColumn_ByRange(ByVal strRange As String)
    ' Comments: Insert a column/group of columns based on the cell address or cell range.
    ' Params  : strRange          Cell address or cell range
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    xlActiveSheet.Range(strRange).EntireColumn.Insert (Excel.XlDeleteShiftDirection.xlShiftToLeft)

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.InsertColumn_ByRange"
    Resume PROC_EXIT
End Sub

Public Sub InsertRow_ByRange(ByVal strRange As String)
    ' Comments: Insert a row/group of rows based on the cell address or cell range.
    ' Params  : strRange          Cell address or cell range
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    xlActiveSheet.Range(strRange).EntireRow.Insert (Excel.XlInsertShiftDirection.xlShiftDown)

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.InsertRow_ByRange"
    Resume PROC_EXIT
End Sub

Public Sub InsertRow_ByRow(ByVal intRowPosition As Integer)
    ' Comments: Insert a row based on the row position
    ' Params  : intRowPosition        The number representing the row position
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strCellAddress As String

    strCellAddress = GetCellAddress(intRowPosition, 1, False, False, True)

    InsertRow_ByRange strCellAddress

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.InsertRow_ByRow"
    Resume PROC_EXIT
End Sub

Public Sub InsertValue_ByRange(strRange As String, varValue As Variant)
    ' Comments: Inserts values into cells
    ' Params  : strRange        String defining the range to insert into
    '           varValue        Value to insert
    ' Source  : Total Visual SourceBook
    '
    On Error GoTo PROC_ERR

    m_objWorkbook.ActiveSheet.Range(strRange).value = varValue

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.InsertValue_ByRange"
    Resume PROC_EXIT

End Sub

Public Sub InsertValue_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer, ByVal strValue As String)
    ' Comments: Set the contents of the specified cell address
    ' Params  : intRowPosition        The number representing the row position
    '           intColumnPosition     The number representing the column position
    '           strValue              Value to set
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strCellAddress As String

    strCellAddress = GetCellAddress(intRowPosition, intColumnPosition, False, False, True)

    InsertValue_ByRange strCellAddress, strValue

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.InsertValue_ByRowColumn"
    Resume PROC_EXIT
End Sub

Public Sub OpenWorkbook(strFileName As String, fReadOnly As Boolean, Optional strPassword As String)
    ' Comments: Opens the named file and associates it with the class
    ' Params  : strFileName     Full path and name of the file to open
    '           fReadOnly       True to open readonly
    '           strPassword     Optional: specify the password if the workbook file is password protected.
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    If Not IsMissing(strPassword) Then
        Set m_objWorkbook = m_objExcel.Workbooks.Open(strFileName, , fReadOnly, , strPassword)
    Else
        Set m_objWorkbook = m_objExcel.Workbooks.Open(strFileName, , fReadOnly)
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.OpenWorkbook"
    Resume PROC_EXIT
End Sub

Public Sub OpenWorkbookFromLib(strFileName As String, fReadOnly As Boolean, Optional strPassword As String)
    ' Comments: Opens the named file and associates it with the class. This version looks in the Excel library folder.
    ' Params  : strFileName     Name of the file to open
    '           fReadOnly       True to open readonly
    '           strPassword     Optional: specify the password if the workbook file is password protected.
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strLibPath As String

    strLibPath = m_objExcel.LibraryPath & m_objExcel.PathSeparator & strFileName

    If Not IsMissing(strPassword) Then
        Set m_objWorkbook = m_objExcel.Workbooks.Open(strLibPath, , fReadOnly, , strPassword)
    Else
        Set m_objWorkbook = m_objExcel.Workbooks.Open(strLibPath, , fReadOnly)
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.OpenWorkbookFromLib"
    Resume PROC_EXIT
End Sub

Public Sub PrintActiveWorksheet(intFrom As Integer, intTo As Integer, intCopies As Integer, fPreview As Boolean, fPrintToFile As Boolean, fCollate As Boolean)
    ' Comments: Prints the active workbook
    ' Params  : intFrom       Starting page number
    '           intTo         Ending page number
    '           intCopies     Number of copies
    '           fPreview      True for print preview
    '           fPrintToFile  True to print to a file. Excel will prompt for the filename when this is set to True
    '           fCollate      True to collate copies
    ' Returns : Nothing
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    m_objWorkbook.PrintOut intFrom, intTo, intCopies, fPreview, , fPrintToFile, fCollate

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.PrintActiveWorksheet"
    Resume PROC_EXIT
End Sub

Public Sub PrintSelectedSheets(colSheets As Collection, intCopies As Integer, fPreview As Boolean, fBatch As Boolean)
    ' Comments: Prints the specified sheets
    ' Params  : colSheets       Collection of sheets to print
    '             intCopies     Number of copies to print
    '             fPreview      True to display print preview, False otherwise
    '             fBatch        True to print the entire job as a batch with one set of headers and footers,
    '                           False to print each sheet seperately with its own headers and footers.
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim intCounter As Integer
    Dim astrSheets() As String

    ' Determine if we are going to batch or single print
    If fBatch Then
        ' Print entire job as a batch

        ' First we'll grow the array to the same size as the collection.
        ReDim astrSheets(1 To colSheets.count)

        ' Next we'll copy the contents of the collection to the array
        For intCounter = 1 To colSheets.count
            astrSheets(intCounter) = colSheets.Item(intCounter)
        Next intCounter

        ' Finally, pass the array of sheets to the PrintOut method
        CurWorkbook.Sheets(astrSheets()).PrintOut Copies:=intCopies, Preview:=fPreview

    Else

        ' Print each sheet seperately
        For intCounter = 1 To colSheets.count
            On Error GoTo 0
            CurWorkbook.Sheets(colSheets.Item(intCounter)).Select

            m_objExcel.ActiveWindow.SelectedSheets.PrintOut Copies:=intCopies, Preview:=fPreview
        Next

    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.PrintSelectedSheets"
    Resume PROC_EXIT
End Sub

Public Sub SaveCurrentDocument()
    ' Comments: Save the current document.
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    m_objWorkbook.Save

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.SaveCurrentDocument"
    Resume PROC_EXIT
End Sub

Public Sub SaveCurrentDocumentAs(ByVal strSaveAsFileName As String, Optional ByVal strSaveAsOpenPassword As String = "", Optional ByVal strSaveAsWritePassword As String = "")
    ' Comments: Save the current document with a new name
    ' Params  : SaveAsFileName        Path and file name to save document as
    '           SaveAsOpenPassword    Password needed to open document
    '           SaveAsWritePassword   Password to write-enable document
    ' Source  : Total Visual SourceBook

    On Error Resume Next

    m_objExcel.DisplayAlerts = False

    m_objWorkbook.SaveAs FileName:=strSaveAsFileName, Password:=strSaveAsOpenPassword, WriteResPassword:=strSaveAsWritePassword

    m_objExcel.DisplayAlerts = True
End Sub

Public Sub SelectDynamicColumnRange(strStartCell As String)
    ' Comments: Selects a columnrange with a variable length.
    ' Params  : strStartCell    Cell to start from
    ' Source  : Total Visual SourceBook
    '
    On Error GoTo PROC_ERR

    Set m_objActiveSheet = m_objExcel.ActiveSheet

    m_objActiveSheet.Range(Range(strStartCell), Range(strStartCell).End(xlDown)).Select

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.SelectDynamicColumnRange"
    Resume PROC_EXIT

End Sub

Public Sub SelectNamedRange(strRangeName As String)
    ' Comments: Selects a named Range
    ' Params  : strRangeName    Range to start from
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Set m_objActiveSheet = m_objExcel.ActiveSheet

    m_objActiveSheet.Range(strRangeName).Select

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.SelectNamedRange"
    Resume PROC_EXIT
End Sub

Public Sub SelectRange(strStartCell As String, strEndCell As String)
    ' Comments: Selects a columnrange with a variable length.
    ' Params  : strStartCell    Cell to start from
    '           strEndCell      End cell
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Set m_objActiveSheet = m_objExcel.ActiveSheet

    m_objActiveSheet.Range(Range(strStartCell), Range(strEndCell)).Select

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.SelectRange"
    Resume PROC_EXIT
End Sub

Public Sub SelectRange_ByRange(ByVal strRange As String)
    ' Comments: Select cells based on cell address or cell range
    ' Params  : strRange          Cell address or cell range
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    xlActiveSheet.Range(strRange).Select

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.SelectRange_ByRange"
    Resume PROC_EXIT
End Sub

Public Sub SelectRange_ByRowColumn(ByVal intStartRowPosition As Integer, ByVal intStartColumnPosition As Integer, ByVal intEndRowPosition As Integer, ByVal intEndColumnPosition As Integer)
    ' Comments: Select a cell based on row/column position.
    ' Params  : intStartRowPosition       Starting row position value
    '           intStartColumnPosition    Starting column position value
    '           intEndRowPosition         Ending row position value
    '           intEndColumnPosition      Ending column position value
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strStartingCellAddress As String
    Dim strEndingCellAddress As String

    strStartingCellAddress = GetCellAddress(intStartRowPosition, intStartColumnPosition, False, False, True)
    strEndingCellAddress = GetCellAddress(intEndRowPosition, intEndColumnPosition, False, False, True)

    SelectRange_ByRange strStartingCellAddress & ":" & strEndingCellAddress

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.SelectRange_ByRowColumn"
    Resume PROC_EXIT
End Sub

Public Function SetActiveWorksheet(ByVal strName As String) As Boolean
    ' Comments: Sets a worksheet as active
    ' Params  : strName         Name of the worksheet to activate.
    ' Returns : True if successful.
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    m_objWorkbook.Worksheets(strName).Activate

    SetActiveWorksheet = True

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.SetActiveWorksheet"
    Resume PROC_EXIT
End Function

Public Sub SetCellFontBold_ByRange(ByVal strRange As String, ByVal fValue As Boolean)
    ' Comments: Set the bold font for the cell address or cell range
    ' Params  : strRange      Cell address or cell range
    '           fValue        Value to set
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    xlActiveSheet.Range(strRange).Font.Bold = fValue

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.SetCellFontBold_ByRange"
    Resume PROC_EXIT
End Sub

Public Sub SetCellFontBold_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer, ByVal fValue As Boolean)
    ' Comments: Set the bold font for the row/column position
    ' Params  : intRowPosition        The number representing the row position
    '           intColumnPosition     The number representing the column position
    '           fValue                Value to set
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strCellAddress As String

    strCellAddress = GetCellAddress(intRowPosition, intColumnPosition, False, False, True)

    SetCellFontBold_ByRange strCellAddress, fValue

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.SetCellFontBold_ByRowColumn"
    Resume PROC_EXIT
End Sub

Public Sub SetCellFontItalic_ByRange(ByVal strRange As String, ByVal fValue As Boolean)
    ' Comments: Set the italic font for the cell address or cell range
    ' Params  : strRange      Cell address or cell range
    '           fValue        Value to set
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    xlActiveSheet.Range(strRange).Font.Italic = fValue

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.SetCellFontItalic_ByRange"
    Resume PROC_EXIT
End Sub

Public Sub SetCellFontItalic_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer, ByVal fValue As Boolean)
    ' Comments: Set the italic font for the row/column position
    ' Params  : intRowPosition        The number representing the row position
    '           intColumnPosition     The number representing the column position
    '           fValue                Value to set
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strCellAddress As String

    strCellAddress = GetCellAddress(intRowPosition, intColumnPosition, False, False, True)

    SetCellFontItalic_ByRange strCellAddress, fValue

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.SetCellFontItalic_ByRowColumn"
    Resume PROC_EXIT
End Sub

Public Sub SetCellFontName_ByRange(ByVal strRange As String, ByVal strValue As String)
    ' Comments: Set the font name for the cell address or cell range
    ' Params  : strRange      Cell address or cell range
    '           strValue      Value to set
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    xlActiveSheet.Range(strRange).Font.Name = strValue

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.SetCellFontName_ByRange"
    Resume PROC_EXIT
End Sub

Public Sub SetCellFontName_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer, ByVal strValue As String)
    ' Comments: Set the font name for the row/column position
    ' Params  : intRowPosition        The number representing the row position
    '           intColumnPosition     The number representing the column position
    '           strValue              Value to set
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strCellAddress As String

    strCellAddress = GetCellAddress(intRowPosition, intColumnPosition, False, False, True)

    SetCellFontName_ByRange strCellAddress, strValue

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.SetCellFontName_ByRowColumn"
    Resume PROC_EXIT
End Sub

Public Sub SetCellFontSize_ByRange(ByVal strRange As String, ByVal dblValue As Double)
    ' Comments: Set the font size for the cell address or cell range
    ' Params  : strRange      Cell address or cell range
    '           dblValue      Value to set
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    xlActiveSheet.Range(strRange).Font.size = dblValue

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.SetCellFontSize_ByRange"
    Resume PROC_EXIT
End Sub

Public Sub SetCellFontSize_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer, ByVal dblValue As Double)
    ' Comments: Set the font size for the row/column position
    ' Params  : intRowPosition        The number representing the row position
    '           intColumnPosition     The number representing the column position
    '           dblValue              Value to set
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strCellAddress As String

    strCellAddress = GetCellAddress(intRowPosition, intColumnPosition, False, False, True)

    SetCellFontSize_ByRange strCellAddress, dblValue

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.SetCellFontSize_ByRowColumn"
    Resume PROC_EXIT
End Sub

Public Sub SetCellFontUnderline_ByRange(ByVal strRange As String, ByVal eValue As genumUnderline)
    ' Comments: Set the underline font for the cell address or cell range
    ' Params  : strRange      Cell address or cell range
    '           eValue        Value to set
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    xlActiveSheet.Range(strRange).Font.UnderLine = eValue

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.SetCellFontUnderline_ByRange"
    Resume PROC_EXIT
End Sub

Public Sub SetCellFontUnderline_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer, ByVal eValue As genumUnderline)
    ' Comments: Set the underline font for the row/column position
    ' Params  : intRowPosition        The number representing the row position
    '           intColumnPosition     The number representing the column position
    '           eValue                Value to set
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strCellAddress As String

    strCellAddress = GetCellAddress(intRowPosition, intColumnPosition, False, False, True)

    SetCellFontUnderline_ByRange strCellAddress, eValue

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.SetCellFontUnderline_ByRowColumn"
    Resume PROC_EXIT
End Sub

Public Sub SetCellFormula_ByRange(ByVal strRange As String, ByVal strValue As String)
    ' Comments: Set the cell formula in the active worksheet
    ' Params  : strRange      Cell address or cell range
    '           strValue      Value to set
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim xlActiveSheet As Excel.Worksheet

    Set xlActiveSheet = m_objWorkbook.ActiveSheet

    xlActiveSheet.Range(strRange).Formula = strValue

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.SetCellFormula_ByRange"
    Resume PROC_EXIT
End Sub

Public Sub SetCellFormula_ByRowColumn(ByVal intRowPosition As Integer, ByVal intColumnPosition As Integer, ByVal strValue As String)
    ' Comments: Set the cell formula in the active worksheet
    ' Params  : intRowPosition        The number representing the row position
    '           intColumnPosition     The number representing the column position
    '           strValue              Value to set
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strCellAddress As String

    strCellAddress = GetCellAddress(intRowPosition, intColumnPosition, False, False, True)
    SetCellFormula_ByRange strCellAddress, strValue

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.SetCellFormula_ByRowColumn"
    Resume PROC_EXIT
End Sub

Public Sub SortRange(strRange As String, strkey As String, Optional fAscending As Boolean = False)
    ' Comments: Sorts the specified range
    ' Params  : strRange        Range to sort
    '           strKey          Range to use as the key for sorting
    '           fAscending      True for ascending, False for descending
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim intLngSort As Integer

    If fAscending Then
        intLngSort = xlAscending
    Else
        intLngSort = xlDescending
    End If

    m_objWorkbook.ActiveSheet.Range(strRange).Sort Key1:=ActiveSheet.Range(strkey), order1:=intLngSort

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.SortRange"
    Resume PROC_EXIT
End Sub

Public Sub StartExcel(Optional fVisible As Boolean = True)
    ' Comments: Starts an instance of Excel
    ' Params  : fVisible        True to make Excel visible
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Set m_objExcel = New Excel.Application
    m_objExcel.Visible = fVisible

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.StartExcel"
    Resume PROC_EXIT
End Sub

Public Function GetRunningExcel(Optional fVisible As Boolean = True) As Boolean
    ' Comments:
    ' Params  : fVisible
    ' Returns : Boolean
    ' Modified:

    ' BG, Variation von Sub StartExcel
    ' Comments: Starts an instance of Excel
    ' Params  : fVisible        True to make Excel visible
    ' Source  : Total Visual SourceBook

    Dim fBlnTmpRueckgabe As Boolean

    On Error GoTo PROC_ERR

    If IsOfficeAppRunning("Excel") = False Then
        fBlnTmpRueckgabe = False
    Else
        Set m_objExcel = GetOfficeApp("Excel")
        m_objExcel.Visible = fVisible
        fBlnTmpRueckgabe = True
    End If

    GetRunningExcel = fBlnTmpRueckgabe

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.GetRunningExcel"
    Resume PROC_EXIT
End Function

Public Function WorkbooksCount() As Integer
    ' Comments:
    ' Params  :
    ' Returns : Integer
    ' Modified:

    On Error GoTo PROC_ERR

    WorkbooksCount = m_objExcel.Workbooks.count

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.WorkbooksCount"
    Resume PROC_EXIT
End Function

Public Function MappeAnBenanntemBereichIdentifizieren(strBenannterBereich As String) As String
    ' Comments:
    ' Params  : strBenannterBereich
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    Dim objName As Name

    Dim intZaehler As Integer

    For intZaehler = 1 To m_objExcel.Workbooks.count
        '        Debug.Print m_objExcel.Workbooks(intZaehler).Name

        'Funktioniert zuverlässig; For Each nicht!
        If m_objExcel.Workbooks(intZaehler).Names.count > 0 Then
            For Each objName In m_objExcel.Workbooks(intZaehler).Names
                If objName.Name = strBenannterBereich Then
                    Set m_objWorkbook = m_objExcel.Workbooks(intZaehler)
                    MappeAnBenanntemBereichIdentifizieren = m_objWorkbook.Name
                    Exit For
                End If
            Next
        End If

    Next intZaehler

PROC_EXIT:
    Exit Function

PROC_ERR:
    Err.Raise Err.Number

End Function

Private Function ParseString(ByVal strText As String, strDelim As String) As Collection
    ' Comments: Parses a String into pieces using the specified Delimiter
    ' Params  : strText         String to be parsed
    '           strDelim        Delimiter character to use
    ' Returns : A Collection
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strTemp As String
    Dim lngNum As Long
    Dim colTemp As Collection

    Set colTemp = New Collection

    Do
        lngNum = InStr(1, strText, strDelim)
        If lngNum = 0 Then
            strTemp = strText
        Else
            strTemp = Mid$(strText, 1, lngNum - 1)
        End If

        colTemp.Add strTemp

        strText = Mid$(strText, lngNum + 1)

    Loop While lngNum <> 0

    Set ParseString = colTemp

    Set colTemp = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "CExcel.ParseString"
    Resume PROC_EXIT
End Function
























