Attribute VB_Name = "basNicolAlbrecht"
' Module     : basNicolAlbrecht
' Description:
' Procedures : Filme_ADO()
'              Filme_Find_ADO()
'              Filme_Seek_ADO()
'              Filme_Filter_ADO()
'              Preiserhöhung_ADO(dblProzent As Double)
'              NeuerFilm_ADO()
'              FilmLöschen_ADO(strFilmtitel As String)
'              PreiserhöhungUm15Prozent_ADO()
'              PreiserhöhungMitAbfrage_ADO()
'              AbfrageAusführen_ADO()
'              ParameterabfrageMitADOX_ADO()
'              Parameterabfrage_ADO()
'              ParameterAbfrageDirekt_ADO()
'              AlleTabellen_ADO()
'              AlleTabellenMitADOX_ADO()
'              TableExists_ADO(ByVal strTableName As String) As Boolean
'              TabellenFelderMitADOX_ADO()
'              ViewsFelderMitADOX_ADO()
'              FeldTyp(fld As ADOX.Column) As String
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

'Teil D Nicol Albrecht neues Buch

Sub Filme_ADO()

    On Error GoTo PROC_ERR

    Dim Rst As New ADODB.Recordset

    Rst.Open "SELECT Filmtitel " & "FROM tblFilme " & "WHERE Filmtitel LIKE 'A%'" & "ORDER BY Filmtitel", ActiveConnection:=objConn

    Do Until Rst.EOF
        Debug.Print Rst!Filmtitel
        Rst.MoveNext
    Loop
    Rst.Close
    Set Rst = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basNicolAlbrecht.Filme_ADO"
    Resume PROC_EXIT

End Sub

Sub Filme_Find_ADO()

    On Error GoTo PROC_ERR

    Dim Rst As New ADODB.Recordset

    Rst.Open "SELECT Filmtitel " & "FROM tblFilme " & "ORDER BY Filmtitel", ActiveConnection:=objConn, CursorType:=adOpenStatic

    ' den ersten Datensatz nach der Bedingung suchen
    Rst.Find "Filmtitel LIKE 'A%'"
    ' Schleife ausführen, solange noch Datensätze gefunden werden
    Do Until Rst.EOF
        Debug.Print Rst!Filmtitel
        ' Weitersuchen
        Rst.Find "Filmtitel LIKE 'A%'", SkipRecords:=1
    Loop
    Rst.Close
    Set Rst = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basNicolAlbrecht.Filme_Find_ADO"
    Resume PROC_EXIT

End Sub

Sub Filme_Seek_ADO()

    On Error GoTo PROC_ERR

    Dim Rst As New ADODB.Recordset

    Rst.Index = "Filmtitel"
    Rst.Open "tblFilme", ActiveConnection:=objConn, CursorType:=adOpenKeyset, Options:=adCmdTableDirect

    Rst.Seek Array("A"), adSeekAfter

    If Not Rst.EOF Then
        Do
            Debug.Print Rst!Filmtitel
            Rst.MoveNext
        Loop Until Rst!Filmtitel >= "B"
    End If
    Rst.Close
    Set Rst = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basNicolAlbrecht.Filme_Seek_ADO"
    Resume PROC_EXIT

End Sub

Sub Filme_Filter_ADO()

    On Error GoTo PROC_ERR

    Dim Rst As New ADODB.Recordset
    Dim rstFilter As New ADODB.Recordset

    Rst.Open "SELECT Filmtitel " & "FROM tblFilme " & "ORDER BY Filmtitel", ActiveConnection:=objConn, CursorType:=adOpenStatic

    ' Filterbedingung setzen
    Rst.Filter = "Filmtitel LIKE 'A%'"

    ' Neues Recordset auf Basis des alten erstellen
    Set rstFilter = Rst

    ' Neues Recordset durchlaufen
    Do Until rstFilter.EOF
        Debug.Print rstFilter!Filmtitel
        rstFilter.MoveNext
    Loop
    rstFilter.Close
    Set rstFilter = Nothing
    Set Rst = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basNicolAlbrecht.Filme_Filter_ADO"
    Resume PROC_EXIT

End Sub

Sub Preiserhöhung_ADO(dblProzent As Double)

    On Error GoTo PROC_ERR

    Dim Rst As New ADODB.Recordset

    Rst.Open "tblArtikel", ActiveConnection:=objConn, CursorType:=adOpenKeyset, LockType:=adLockOptimistic

    ' Ist das Recordset bearbeitbar?
    If Rst.Supports(adUpdate) Then
        ' Alle Datensätze durchlaufen
        Do Until Rst.EOF
            ' Preis hochsetzen
            Rst!Verkaufspreis = Rst!Verkaufspreis '* (1 + dblProzent)
            ' Datensatzänderungen speichern
            Rst.Update
            ' Zum nächsten Datensatz gehen
            Rst.MoveNext
        Loop
    End If
    Rst.Close
    Set Rst = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basNicolAlbrecht.Preiserhöhung_ADO"
    Resume PROC_EXIT

End Sub

Sub NeuerFilm_ADO()

    On Error GoTo PROC_ERR

    Dim Rst As New ADODB.Recordset

    Rst.Open "tblFilme", ActiveConnection:=objConn, CursorType:=adOpenKeyset, LockType:=adLockOptimistic

    With Rst
        If .Supports(adUpdate) Then
            ' Neuen Datensatz anlegen
            .AddNew
            ' mit Daten füllen
            !Filmtitel = "Frauen lügen nicht"
            !Länge = 90
            ' Datum in englischer Schreibweise
            !Bundesstartdatum = #4/30/1998#
            ' Neuen Datensatz speichern
            .Update
        End If
    End With
    Rst.Close
    Set Rst = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basNicolAlbrecht.NeuerFilm_ADO"
    Resume PROC_EXIT

End Sub

Sub FilmLöschen_ADO(strFilmtitel As String)

    On Error GoTo PROC_ERR

    Const conSQL = "SELECT * FROM tblFilme"

    Dim Rst As New ADODB.Recordset
    Dim strSQL As String

    ' Wenn kein Filmtitel angegeben
    If strFilmtitel = "" Then
        ' Routine verlassen
        Exit Sub
    End If

    ' Zusammenstellen der Abfrage
    strSQL = conSQL & " WHERE Filmtitel ='" & strFilmtitel & "'"
    ' Öffnen des Recordsets
    Rst.Open strSQL, ActiveConnection:=objConn, CursorType:=adOpenKeyset, LockType:=adLockOptimistic

    With Rst
        ' Recordset bearbeitbar?
        If .Supports(adUpdate) Then
            Do Until .EOF
                ' Datensatz löschen
                .Delete
                ' zum nächsten Datensatz gehen
                .MoveNext
            Loop
        Else
            MsgBox "Recordset nicht bearbeitbar!"
        End If
    End With
    Rst.Close
    Set Rst = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basNicolAlbrecht.FilmLöschen_ADO"
    Resume PROC_EXIT

End Sub

Sub PreiserhöhungUm15Prozent_ADO()

    On Error GoTo PROC_ERR

    Dim cnnConn As ADODB.Connection
    Dim lngRecordsAffected As Long

    Set cnnConn = objConn
    ' Preiserhöhung durchführen
    cnnConn.Execute "UPDATE tblArtikel SET Verkaufspreis = [Verkaufspreis]*1.15", lngRecordsAffected
    Debug.Print lngRecordsAffected & " Artikel geändert."

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basNicolAlbrecht.PreiserhöhungUm15Prozent_ADO"
    Resume PROC_EXIT

End Sub

Sub PreiserhöhungMitAbfrage_ADO()

    On Error GoTo PROC_ERR

    Dim cnnConn As ADODB.Connection
    Dim lngRecordsAffected As Long

    Set cnnConn = objConn

    ' Die Aktualisierungsabfrage "qupdArtikelPreiserhöhung"
    ' erhöht die Preise um 15%
    cnnConn.Execute "qupdArtikelPreiserhöhung", lngRecordsAffected
    Debug.Print lngRecordsAffected & " Artikel geändert."

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basNicolAlbrecht.PreiserhöhungMitAbfrage_ADO"
    Resume PROC_EXIT

End Sub

Sub AbfrageAusführen_ADO()

    On Error GoTo PROC_ERR

    Dim cnnConn As ADODB.Connection
    Dim cat As New ADOX.Catalog
    Dim Rst As New ADODB.Recordset
    Dim cmd As ADODB.Command
    Dim fld As ADODB.Field
    Dim strQry As String

    Set cnnConn = objConn
    cat.ActiveConnection = cnnConn

    strQry = InputBox("Name der Abfrage")
    ' Öffnen der vorhandenen Abfrage
    ' falls die Abfrage nicht vorhanden ist, bricht
    ' die Prozedur mit einer Fehlermeldung ab
    Set cmd = cat.Views(strQry).Command

    ' Öffnen des Recordsets
    Set Rst = cmd.Execute
    ' Für alle Datensätze
    Do Until Rst.EOF
        ' Alle Felder hintereinander ausgeben,
        ' getrennt durch Schrägstrich
        For Each fld In Rst.Fields
            Debug.Print fld; "/";
        Next
        ' Neue Zeile im Testfenster beginnen
        Debug.Print
        Rst.MoveNext
    Loop
    Rst.Close
    Set Rst = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basNicolAlbrecht.AbfrageAusführen_ADO"
    Resume PROC_EXIT

End Sub

Sub ParameterabfrageMitADOX_ADO()

    On Error GoTo PROC_ERR

    Dim cat As New ADOX.Catalog

    Dim Rst As New ADODB.Recordset
    Dim cnnConn As ADODB.Connection
    Dim fld As ADODB.Field
    Dim cmd As ADODB.Command
    Dim prmPar As ADODB.Parameter

    ' Aktuelle Datenbank benutzen
    Set cnnConn = objConn

    ' Abfrage öffnen
    Set cat.ActiveConnection = cnnConn
    Set cmd = cat.Procedures("qryFilmeStartdatum").Command

    ' Parameter setzen
    For Each prmPar In cmd.Parameters
        prmPar.value = InputBox("Geben Sie den Wert für " & "den Parameter " & prmPar.Name & " an:")
    Next
    'cmd.Parameters("[Start nach dem:]") = #1/1/1999#

    ' Öffnen des Recordsets
    Rst.Open cmd, , adOpenForwardOnly, adLockReadOnly, adCmdStoredProc

    ' Datensätze im Testfenster ausgeben
    Do Until Rst.EOF
        ' Die Inhalte der Felder ausgeben,
        ' durch Schrägstrich getrennt
        For Each fld In Rst.Fields
            Debug.Print fld.value; "/";
        Next
        ' Neue Zeile erzeugen
        Debug.Print
        Rst.MoveNext
    Loop
    Rst.Close

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basNicolAlbrecht.ParameterabfrageMitADOX_ADO"
    Resume PROC_EXIT

End Sub

Sub Parameterabfrage_ADO()

    On Error GoTo PROC_ERR

    Dim cmd As New ADODB.Command
    Dim Rst As ADODB.Recordset
    Dim cnnConn As ADODB.Connection
    Dim fld As ADODB.Field
    Dim lngRecordsAffected As Long

    ' Aktuelle Datenbank benutzen
    Set cnnConn = objConn

    ' Verbindung zuweisen
    Set cmd.ActiveConnection = cnnConn

    ' Name der gespeicherten Abfrage
    cmd.CommandText = "qryFilmeStartdatum"

    ' Es ist eine Access-Abfrage
    cmd.Properties("Jet OLEDB:Stored Query") = True

    ' Öffnen des Recordsets
    Set Rst = cmd.Execute(RecordsAffected:=lngRecordsAffected, Parameters:=#1/1/1999#, Options:=adCmdStoredProc)

    ' Datensätze im Testfenster ausgeben
    Do Until Rst.EOF
        ' Die Inhalte der Felder ausgeben,
        ' durch Schrägstrich getrennt
        For Each fld In Rst.Fields
            Debug.Print fld.value; "/";
        Next
        ' Neue Zeile erzeugen
        Debug.Print
        Rst.MoveNext
    Loop
    Rst.Close
    Set cmd = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basNicolAlbrecht.Parameterabfrage_ADO"
    Resume PROC_EXIT

End Sub

Sub ParameterAbfrageDirekt_ADO()

    On Error GoTo PROC_ERR

    Dim cmd As New ADODB.Command
    Dim Rst As ADODB.Recordset
    Dim fld As ADODB.Field

    Set cmd.ActiveConnection = objConn

    cmd.CommandText = "select * from tblFilme where filmtitel like [Welche Filme?]"
    cmd.Parameters("[Welche Filme?]") = "A%"

    ' Recordset erzeugen
    Set Rst = cmd.Execute
    ' Datensätze im Testfenster ausgeben
    Do Until Rst.EOF
        ' Die Inhalte der Felder ausgeben,
        ' durch Schrägstrich getrennt
        For Each fld In Rst.Fields
            Debug.Print fld.Name; "="; fld.value; "/";
        Next
        ' Neue Zeile erzeugen
        Debug.Print
        Rst.MoveNext
    Loop
    Rst.Close
    Set cmd = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basNicolAlbrecht.ParameterAbfrageDirekt_ADO"
    Resume PROC_EXIT

End Sub

Sub AlleTabellen_ADO()

    On Error GoTo PROC_ERR

    Dim cnnConn As ADODB.Connection
    Dim Rst As New ADODB.Recordset

    Set cnnConn = objConn
    Set Rst = cnnConn.OpenSchema(adSchemaTables)

    ' Für alle Tabellen
    Do Until Rst.EOF
        Debug.Print "Tabellenname: " & Rst!TABLE_NAME & " (Typ: " & Rst!TABLE_TYPE & ")"
        Rst.MoveNext
    Loop
    Rst.Close
    Set Rst = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basNicolAlbrecht.AlleTabellen_ADO"
    Resume PROC_EXIT

End Sub

Sub AlleTabellenMitADOX_ADO()

    On Error GoTo PROC_ERR

    Dim cnnConn As ADODB.Connection
    Dim cat As New ADOX.Catalog
    Dim tbl As ADOX.Table
    Dim prp As ADOX.Property

    Set cnnConn = objConn
    Set cat.ActiveConnection = cnnConn

    For Each tbl In cat.Tables
        If tbl.type = "VIEW" Then
            Debug.Print tbl.Name; " (Typ: "; tbl.type; ") ";
            Debug.Print "vom "; tbl.DateCreated; "/"; tbl.DateModified
            'For Each prp In tbl.Properties
            '    Debug.Print Spc(10); prp.Name; " = "; prp.Value
            'Next
        End If
    Next
    Set cat = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basNicolAlbrecht.AlleTabellenMitADOX_ADO"
    Resume PROC_EXIT

End Sub

Function TableExists_ADO(ByVal strTableName As String) As Boolean

    On Error GoTo PROC_ERR

    Dim cnnConn As ADODB.Connection
    Dim cat As New ADOX.Catalog
    Dim tbl As ADOX.Table

    Set cnnConn = objConn
    Set cat.ActiveConnection = cnnConn

    For Each tbl In cat.Tables
        If tbl.Name = strTableName Then
            TableExists_ADO = True
            Set cat = Nothing
            Exit Function
        End If
    Next
    TableExists_ADO = False
    Set cat = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basNicolAlbrecht.TableExists_ADO"
    Resume PROC_EXIT

End Function

Sub TabellenFelderMitADOX_ADO()

    On Error GoTo PROC_ERR

    Dim cat As New ADOX.Catalog
    Dim cnnConn As ADODB.Connection
    Dim col As ADOX.Column
    Dim tbl As ADOX.Table

    Set cnnConn = objConn
    Set cat.ActiveConnection = cnnConn
    ' Für alle Tabellen
    For Each tbl In cat.Tables
        Debug.Print "Tabellenfelder für : "; tbl.Name
        For Each col In tbl.Columns
            Debug.Print " --- "; col.Name; " ("; FeldTyp(col); ")"
        Next
    Next
    Set cat = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basNicolAlbrecht.TabellenFelderMitADOX_ADO"
    Resume PROC_EXIT

End Sub

Sub ViewsFelderMitADOX_ADO()

    On Error GoTo PROC_ERR

    Dim cat As New ADOX.Catalog
    Dim cnnConn As ADODB.Connection
    Dim col As ADOX.Column
    Dim vw As ADOX.View

    Set cnnConn = objConn
    Set cat.ActiveConnection = cnnConn
    ' Für alle Tabellen
    For Each vw In cat.Views
        Debug.Print "Viewfelder für : "; vw.Name
        Debug.Print vw.DateCreated
    Next
    Set cat = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basNicolAlbrecht.ViewsFelderMitADOX_ADO"
    Resume PROC_EXIT

End Sub

Function FeldTyp(fld As ADOX.Column) As String

    On Error GoTo PROC_ERR

    Select Case fld.type
        Case adBoolean:
            FeldTyp = "Boolean"
        Case adUnsignedTinyInt:
            FeldTyp = "Byte"
        Case adSmallInt:
            FeldTyp = "Integer"
        Case adInteger:
            FeldTyp = "Long Integer"
        Case adCurrency:
            FeldTyp = "Währung (Currency)"
        Case adSingle:
            FeldTyp = "Single"
        Case adDouble:
            FeldTyp = "Double"
        Case adDecimal:
            FeldTyp = "Dezimal"
        Case adDate:
            FeldTyp = "Datum (Date)"
        Case adWChar, adVarWChar:
            FeldTyp = "Text"
        Case adLongVarBinary:
            FeldTyp = "Binärdaten (Bitmap, OLE-Objekt)"
        Case adLongVarWChar:
            FeldTyp = "Memo"
        Case adGUID:
            FeldTyp = "GUID"
        Case adBinary:
            FeldTyp = "Binärdaten"
        Case Else
            FeldTyp = "Unbekannt"
    End Select

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basNicolAlbrecht.FeldTyp"
    Resume PROC_EXIT

End Function

