Attribute VB_Name = "mdlAddIn"
' Module     : mdlAddIn
' Description:
' Procedures : Meldungsfenster()
'              Meldungsfenster_Sub()
'              Rueckgabewert() As String
'              WertUebergeben(strWert As String)
'              HinUndZurueck(strHin As String)
'              Datentypen(var1 As Variant, var2 As Variant, obj As Object)
'              RecordsetHolen() As DAO.Recordset
'              EinfachesFormularOeffnen()
'              FormularMitOpenArgsOeffnen(strOpenArgs As String)
'              FormularMitRueckgabewert() As String
'              SetWert(Name As String, wert As Variant)
'              GetWert(Name As String) As Variant
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Public Function Meldungsfenster()
    ' Comments:
    ' Params  :
    ' Returns :
    ' Modified:

    On Error GoTo PROC_ERR

    MsgBox "Einfaches Meldungsfenster", vbOKOnly, "Add-In"

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlAddIn.Meldungsfenster"
    Resume PROC_EXIT

End Function

Public Sub Meldungsfenster_Sub()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    MsgBox "Einfaches Meldungsfenster aus einer Sub", vbOKOnly, "Add-In"

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlAddIn.Meldungsfenster_Sub"
    Resume PROC_EXIT

End Sub

Public Function Rueckgabewert() As String
    ' Comments:
    ' Params  :
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    Rueckgabewert = "Wert von Add-In"

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlAddIn.Rueckgabewert"
    Resume PROC_EXIT

End Function

Public Function WertUebergeben(strWert As String)
    ' Comments:
    ' Params  : strWert
    ' Returns :
    ' Modified:

    On Error GoTo PROC_ERR

    MsgBox "An Add-In übergebener Wert: " & strWert, vbOKOnly, "Add-In"

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlAddIn.WertUebergeben"
    Resume PROC_EXIT

End Function

Public Function HinUndZurueck(strHin As String)
    ' Comments:
    ' Params  : strHin
    ' Returns :
    ' Modified:

    On Error GoTo PROC_ERR

    MsgBox "Empfangen wurde: " & strHin, vbOKOnly, "Add-In"
    strHin = "Zurueck"

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlAddIn.HinUndZurueck"
    Resume PROC_EXIT

End Function

Public Function Datentypen(var1 As Variant, var2 As Variant, obj As Object)
    ' Comments:
    ' Params  : var1
    '           var2
    '           obj
    ' Returns :
    ' Modified:

    On Error GoTo PROC_ERR

    Debug.Print TypeName(var1)
    Debug.Print TypeName(var2)
    Debug.Print TypeName(obj)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlAddIn.Datentypen"
    Resume PROC_EXIT

End Function

Public Function RecordsetHolen() As DAO.Recordset
    ' Comments:
    ' Params  :
    ' Returns : DAO.Recordset
    ' Modified:

    On Error GoTo PROC_ERR

    Dim dbsDb As DAO.Database
    Dim Rst As DAO.Recordset
    Set dbsDb = CodeDb
    Set Rst = dbsDb.OpenRecordset("tblOptionen", dbOpenDynaset)
    Set RecordsetHolen = Rst

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlAddIn.RecordsetHolen"
    Resume PROC_EXIT

End Function

Public Function EinfachesFormularOeffnen()
    ' Comments:
    ' Params  :
    ' Returns :
    ' Modified:

    On Error GoTo PROC_ERR

    DoCmd.OpenForm "frmEinfach", WindowMode:=acDialog

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlAddIn.EinfachesFormularOeffnen"
    Resume PROC_EXIT

End Function

Public Function FormularMitOpenArgsOeffnen(strOpenArgs As String)
    ' Comments:
    ' Params  : strOpenArgs
    ' Returns :
    ' Modified:

    On Error GoTo PROC_ERR

    DoCmd.OpenForm "frmOeffnungsargument", WindowMode:=acDialog, OpenArgs:=strOpenArgs

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlAddIn.FormularMitOpenArgsOeffnen"
    Resume PROC_EXIT

End Function

Public Function FormularMitRueckgabewert() As String
    ' Comments:
    ' Params  :
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    DoCmd.OpenForm "frmRueckgabewert", WindowMode:=acDialog
    FormularMitRueckgabewert = Forms!frmRueckgabewert!txtRueckgabewert
    DoCmd.Close acForm, "frmRueckgabewert"

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlAddIn.FormularMitRueckgabewert"
    Resume PROC_EXIT

End Function

Public Sub SetWert(Name As String, wert As Variant)
    ' Comments:
    ' Params  : Name
    '           wert
    ' Modified:

    On Error GoTo PROC_ERR

    TempVars.Add Name, wert

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlAddIn.SetWert"
    Resume PROC_EXIT

End Sub

Public Function GetWert(Name As String) As Variant
    ' Comments:
    ' Params  : Name
    ' Returns : Variant
    ' Modified:

    On Error GoTo PROC_ERR

    GetWert = TempVars.Item(Name)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlAddIn.GetWert"
    Resume PROC_EXIT

End Function

