Attribute VB_Name = "ExportAccessDB"
Option Compare Database
Option Explicit

Public Sub ExportAllAccessObjectsAsText()
    Dim basePath As String
    basePath = CurrentProject.Path & "\AccessExport\"

    EnsureFolder basePath

    ExportCollection CurrentProject.AllForms, acForm, basePath & "Forms\"
    ExportCollection CurrentProject.AllReports, acReport, basePath & "Reports\"
    ExportCollection CurrentProject.AllMacros, acMacro, basePath & "Macros\"
    ExportCollection CurrentProject.AllModules, acModule, basePath & "Modules\"
    ExportQueries basePath & "Queries\"
    ExportTables basePath & "Tables\"

    MsgBox "Export abgeschlossen: " & basePath, vbInformation
End Sub

Private Sub ExportCollection(ByVal objects As Object, ByVal objectType As AcObjectType, ByVal folderPath As String)
    Dim obj As AccessObject
    Dim filePath As String

    EnsureFolder folderPath

    For Each obj In objects
        filePath = folderPath & SafeFileName(obj.Name) & ".txt"
        Application.SaveAsText objectType, obj.Name, filePath
    Next obj
End Sub
Private Sub ExportQueries(ByVal folderPath As String)
    Dim db As DAO.Database
    Dim qdf As DAO.QueryDef
    Dim filePath As String
    Dim fileNo As Integer

    EnsureFolder folderPath
    Set db = CurrentDb

    For Each qdf In db.QueryDefs
        If Left$(qdf.Name, 1) <> "~" Then
            filePath = folderPath & SafeFileName(qdf.Name) & ".sql"

            fileNo = FreeFile
            Open filePath For Output As #fileNo
            Print #fileNo, qdf.sql
            Close #fileNo
        End If
    Next qdf
End Sub

Private Function FieldTypeName(ByVal fieldType As Integer) As String
    Select Case fieldType
        Case dbBoolean: FieldTypeName = "Boolean"
        Case dbByte: FieldTypeName = "Byte"
        Case dbInteger: FieldTypeName = "Integer"
        Case dbLong: FieldTypeName = "Long"
        Case dbCurrency: FieldTypeName = "Currency"
        Case dbSingle: FieldTypeName = "Single"
        Case dbDouble: FieldTypeName = "Double"
        Case dbDate: FieldTypeName = "DateTime"
        Case dbText: FieldTypeName = "Text"
        Case dbLongBinary: FieldTypeName = "LongBinary"
        Case dbMemo: FieldTypeName = "Memo"
        Case dbGUID: FieldTypeName = "GUID"
        Case dbBigInt: FieldTypeName = "BigInt"
        Case dbAttachment: FieldTypeName = "Attachment"
        Case dbComplexByte: FieldTypeName = "ComplexByte"
        Case dbComplexInteger: FieldTypeName = "ComplexInteger"
        Case dbComplexLong: FieldTypeName = "ComplexLong"
        Case dbComplexSingle: FieldTypeName = "ComplexSingle"
        Case dbComplexDouble: FieldTypeName = "ComplexDouble"
        Case dbComplexGUID: FieldTypeName = "ComplexGUID"
        Case dbComplexText: FieldTypeName = "ComplexText"
        Case Else: FieldTypeName = "Unknown(" & fieldType & ")"
    End Select
End Function

Private Function GetAllowZeroLength(ByVal fld As DAO.Field) As String
    On Error GoTo NotAvailable
    GetAllowZeroLength = CStr(fld.AllowZeroLength)
    Exit Function

NotAvailable:
    GetAllowZeroLength = "n/a"
End Function

Private Sub ExportIndexesSafe(ByVal fileNo As Integer, ByVal tdf As DAO.TableDef)
    Dim idx As DAO.Index

    On Error GoTo IndexError

    For Each idx In tdf.Indexes
        Print #fileNo, idx.Name & _
            " | Primary=" & idx.Primary & _
            " | Unique=" & idx.Unique
    Next idx

    Exit Sub

IndexError:
    Print #fileNo, "Indexes konnten nicht gelesen werden: " & Err.Number & " - " & Err.Description
    Err.Clear
End Sub

Private Sub ExportTables(ByVal folderPath As String)
    Dim db As DAO.Database
    Dim tdf As DAO.TableDef
    Dim fld As DAO.Field
    Dim idx As DAO.Index
    Dim rel As DAO.Relation
    Dim filePath As String
    Dim fileNo As Integer

    EnsureFolder folderPath
    Set db = CurrentDb

    For Each tdf In db.TableDefs
        If Not IsSystemOrTempTable(tdf) Then
            filePath = folderPath & SafeFileName(tdf.Name) & ".txt"

            fileNo = FreeFile
            Open filePath For Output As #fileNo

            Print #fileNo, "TABLE: " & tdf.Name
            Print #fileNo, String(80, "-")
            Print #fileNo, ""

            Print #fileNo, "[FIELDS]"
            For Each fld In tdf.Fields
                Print #fileNo, fld.Name & _
                    " | Type=" & FieldTypeName(fld.type) & _
                    " | Size=" & fld.size & _
                    " | Required=" & fld.Required & _
                    " | AllowZeroLength=" & GetAllowZeroLength(fld)
            Next fld

            Print #fileNo, ""
            Print #fileNo, "[INDEXES]"
            ExportIndexesSafe fileNo, tdf

            Print #fileNo, ""
            Print #fileNo, "[RELATIONS]"
            For Each rel In db.Relations
                If rel.Table = tdf.Name Or rel.ForeignTable = tdf.Name Then
                    Print #fileNo, rel.Name & _
                        " | " & rel.Table & " -> " & rel.ForeignTable
                End If
            Next rel

            Close #fileNo
        End If
    Next tdf
End Sub

Private Function IsSystemOrTempTable(ByVal tdf As DAO.TableDef) As Boolean
    IsSystemOrTempTable = _
        Left$(tdf.Name, 4) = "MSys" Or _
        Left$(tdf.Name, 1) = "~" Or _
        (tdf.Attributes And dbSystemObject) <> 0
End Function

Private Sub EnsureFolder(ByVal folderPath As String)
    If Len(Dir(folderPath, vbDirectory)) = 0 Then
        MkDirRecursive folderPath
    End If
End Sub

Private Sub MkDirRecursive(ByVal folderPath As String)
    Dim parts() As String
    Dim currentPath As String
    Dim i As Long

    parts = Split(folderPath, "\")
    currentPath = parts(0) & "\"

    For i = 1 To UBound(parts)
        If Len(parts(i)) > 0 Then
            currentPath = currentPath & parts(i) & "\"
            If Len(Dir(currentPath, vbDirectory)) = 0 Then
                MkDir currentPath
            End If
        End If
    Next i
End Sub

Private Function SafeFileName(ByVal value As String) As String
    Dim invalidChars As Variant
    Dim ch As Variant

    invalidChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")

    SafeFileName = value

    For Each ch In invalidChars
        SafeFileName = Replace(SafeFileName, CStr(ch), "_")
    Next ch
End Function

