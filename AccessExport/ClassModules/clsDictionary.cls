VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsDictionary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Module     : clsDictionary
' Description:
' Procedures : Add(strkey As String, Item As Variant)
'              AllValues() As Variant
'              AllKeys() As Variant
'              Clear()
'              RemoveAll()
'              CompareMode(cp As Scripting.CompareMethod)
'              count() As Long
'              Dump()
'              Exists(strkey As String) As Boolean
'              Save(strkey As String, varValue As Variant)
'              Item(strkey As String) As Object
'              ItemsFromTable(strTable As String, strKeyField As String, strValueField As String)
'              Remove(strkey As String)
'              RemoveAt(Index As Long)
'              Value(strkey As String) As Variant
'              ValueAt(Index As Long) As Variant
'              Class_Initialize()
'              Class_Terminate()
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Public dct As Scripting.Dictionary
'erfordert Verweis auf Microsoft Scripting Runtime

Public Sub Add(strkey As String, Item As Variant)
    ' Comments:
    ' Params  : strkey
    '           Item
    ' Modified:

    On Error GoTo PROC_ERR

    If strkey <> "" Then
        dct.Add strkey, Item
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Function AllValues() As Variant
    ' Comments:
    ' Params  :
    ' Returns : Variant
    ' Modified:

    On Error GoTo PROC_ERR

    AllValues = dct.Items

PROC_EXIT:
    Exit Function

PROC_ERR:
    Err.Raise Err.Number

End Function

Public Function AllKeys() As Variant
    ' Comments:
    ' Params  :
    ' Returns : Variant
    ' Modified:

    On Error GoTo PROC_ERR

    AllKeys = dct.Keys

PROC_EXIT:
    Exit Function

PROC_ERR:
    Err.Raise Err.Number

End Function

Public Sub Clear()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    dct.RemoveAll

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Sub RemoveAll()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    dct.RemoveAll

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Sub CompareMode(cp As Scripting.CompareMethod)
    ' Comments:
    ' Params  : cp
    ' Modified:

    On Error GoTo PROC_ERR

    dct.CompareMode = cp

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Function count() As Long
    ' Comments:
    ' Params  :
    ' Returns : Long
    ' Modified:

    On Error GoTo PROC_ERR

    count = dct.count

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

    Dim varStrkey As Variant

    Debug.Print "Dump:"
    Debug.Print "°°°°°°"
    For Each varStrkey In dct.Keys
        Debug.Print "Key: " & varStrkey & ", Value: " & dct.Item(varStrkey)
    Next
    Debug.Print String$(50, "^")

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Function Exists(strkey As String) As Boolean
    ' Comments:
    ' Params  : strkey
    ' Returns : Boolean
    ' Modified:

    On Error GoTo PROC_ERR

    Exists = (dct.Exists(strkey))

PROC_EXIT:
    Exit Function

PROC_ERR:
    Err.Raise Err.Number

End Function

'eigene Funktion BG
Public Sub Save(strkey As String, varValue As Variant)
    ' Comments:
    ' Params  : strkey
    '           varValue
    ' Modified:

    On Error GoTo PROC_ERR

    If Me.Exists(strkey) Then
        Me.Remove strkey
    End If
    Me.Add strkey, varValue

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

'eigene Funktion BG
Public Function Item(strkey As String) As Object
    ' Comments:
    ' Params  : strkey
    ' Returns : Object
    ' Modified:

    On Error GoTo PROC_ERR

    Set Item = dct.Item(strkey)

PROC_EXIT:
    Exit Function

PROC_ERR:
    Err.Raise Err.Number

End Function

Public Sub ItemsFromTable(strTable As String, strKeyField As String, strValueField As String)

    On Error GoTo PROC_ERR
    ' Comments:
    ' Params  : strTable
    '           strKeyField
    '           strValueField
    ' Modified:

    On Error GoTo PROC_ERR

    Dim Rst As ADODB.Recordset

    Set Rst = RstC("SELECT * FROM " & strTable)
    While Not Rst.EOF
        Me.Add CStr(Nz(Rst(strKeyField))), CStr(Nz(Rst(strValueField)))
        Rst.MoveNext
    Wend
    Rst.Close
    Set Rst = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Sub Remove(strkey As String)
    ' Comments:
    ' Params  : strkey
    ' Modified:

    On Error GoTo PROC_ERR

    dct.Remove strkey

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Sub RemoveAt(Index As Long)
    ' Comments:
    ' Params  : Index
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strkey As String

    strkey = dct.Items()(Index)
    dct.Remove strkey

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Function value(strkey As String) As Variant
    ' Comments:
    ' Params  : strkey
    ' Returns : Variant
    ' Modified:

    On Error GoTo PROC_ERR

    value = dct.Item(strkey)

PROC_EXIT:
    Exit Function

PROC_ERR:
    Err.Raise Err.Number

End Function

Public Function ValueAt(Index As Long) As Variant
    ' Comments:
    ' Params  : Index
    ' Returns : Variant
    ' Modified:

    On Error GoTo PROC_ERR

    ValueAt = dct.Items()(Index)

PROC_EXIT:
    Exit Function

PROC_ERR:
    Err.Raise Err.Number

End Function

Private Sub Class_Initialize()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Set dct = New Scripting.Dictionary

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

    dct.RemoveAll
    Set dct = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

