Attribute VB_Name = "Reporting"
' Module     : Reporting
' Description:
' Procedures : AnzeigeZaehlenInterneQS()
'              ErmittlungZahlenInterneQS() As gtypZahlenInterneQS
'              DvBestand(strStichtag As String)
'              DvBestandKopier(strStichtag As String)
'              MonatlichesReporting(i As gtypInfosMonatlichesReporting)
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Public Sub AnzeigeZaehlenInterneQS()
    ' Comments:
    ' Params  :
    ' Modified:

    Dim zahlen As gtypZahlenInterneQS
    Dim frmMenueQsIntern As Form

    On Error GoTo AnzeigeZaehlenInterneQS_Err

    '    If FormIsLoaded("Form_Menü_QS intern") = False Then Exit Sub

    Set frmMenueQsIntern = [Form_Menü_QS intern]

    zahlen = ErmittlungZahlenInterneQS

    With frmMenueQsIntern
        !AnzOhneAnlagenschluessel = zahlen.AnzOhneAnlagenschluessel
        !AnzOhne_iB_Datum = zahlen.AnzOhne_iB_Datum
        !AnzOhneLeistung = zahlen.AnzOhneLeistung
        !AnzOhneSpgEbene = zahlen.AnzOhneSpgEbene
        !AnzOhneVkat = zahlen.AnzOhneVkat
        !AnzOhne_vNnE = zahlen.AnzOhne_vNnE
    End With

    Set frmMenueQsIntern = Nothing

    Exit Sub

AnzeigeZaehlenInterneQS_Err:
    If Not frmMenueQsIntern Is Nothing Then
        Set frmMenueQsIntern = Nothing
    End If
End Sub

Public Function ErmittlungZahlenInterneQS() As gtypZahlenInterneQS
    ' Comments:
    ' Params  :
    ' Returns : gtypZahlenInterneQS
    ' Modified:

    On Error GoTo PROC_ERR

    Dim zahlen As gtypZahlenInterneQS

    Dim Rst As ADODB.Recordset
    Set Rst = RstC("gpAnzahlDatensaetzeQSEinspeiserIntern")

    If Not Rst.EOF Then

        zahlen.AnzOhne_iB_Datum = Nz(Rst!AnzOhne_iB_Datum)
        zahlen.AnzOhne_vNnE = Nz(Rst!AnzOhne_vNnE)
        zahlen.AnzOhneAnlagenschluessel = Nz(Rst!AnzOhneAnlagenschluessel)
        zahlen.AnzOhneLeistung = Nz(Rst!AnzOhneLeistung)
        zahlen.AnzOhneSpgEbene = Nz(Rst!AnzOhneSpgEbene)
        zahlen.AnzOhneVkat = Nz(Rst!AnzOhneVkat)

    End If

    Rst.Close
    Set Rst = Nothing

    ErmittlungZahlenInterneQS = zahlen

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "Reporting.ErmittlungZahlenInterneQS"
    Resume PROC_EXIT

End Function

Public Sub DvBestand(strStichtag As String)
    ' Comments:
    ' Params  : strStichtag
    ' Modified:

    On Error GoTo DvBestand_Err

    If IsDate(strStichtag) = False Then
        Exit Sub
    End If

    'Für diese Auswertung werden aktuelle Daten aus der Marktpartner-DB benötigt
    'Änderung 15.03.2013: Keine Marktpartner-Daten mehr nötig, Laden dauert sehr lange; Logik soll aber erhalten bleiben.
    '    MarktpartnerTabellenLaden blnInJedemFallLaden:=False

    Dim Rst As ADODB.Recordset
    Set Rst = RstC("gpDvBestandStichtag '" & ISODATUM(strStichtag) & "'")
    '    Set Rst = RstC("EXEC dbo.gpDvBestandStichtag '" & ISODATUM(strStichtag) & "'")

    ExportRSToExcel Rst, True

    Rst.Close
    Set Rst = Nothing

    Exit Sub

DvBestand_Err:

    If Not Rst Is Nothing Then
        Rst.Close
        Set Rst = Nothing
    End If

    MsgBox Err.Number & " " & Err.Description

End Sub

Public Sub DvBestandKopier(strStichtag As String)
    ' Comments:
    ' Params  : strStichtag
    ' Modified:

    On Error GoTo DvBestandKopier_Err

    If IsDate(strStichtag) = False Then
        Exit Sub
    End If

    Dim Rst As ADODB.Recordset
    Set Rst = RstC("gpDvBestandStichtagKopier '" & ISODATUM(strStichtag) & "'")

    ExportRSToExcel Rst, True

    Rst.Close
    Set Rst = Nothing

    Exit Sub

DvBestandKopier_Err:

    If Not Rst Is Nothing Then
        Rst.Close
        Set Rst = Nothing
    End If

    MsgBox Err.Number & " " & Err.Description

End Sub

Public Sub MonatlichesReporting(i As gtypInfosMonatlichesReporting)
    ' Comments:
    ' Params  : i
    ' Modified:

    Dim strAufrufSP As String

    On Error GoTo MonatlichesReporting_Err

    If i.DatAb = "" Or i.DatBis = "" Then
        MsgBox "Bitte beide Datumsangaben machen", vbInformation, "Auswertung nicht möglich:"
        Exit Sub
    End If

    strAufrufSP = i.NameStoredProc & " @DatAb = '" & ISODATUM(i.DatAb) & "', @DatBis = '" & ISODATUM(i.DatBis) & "'"

    Dim Rst As ADODB.Recordset
    Set Rst = RstC(strAufrufSP)

    ExportRSToExcel Rst, True

    Rst.Close
    Set Rst = Nothing

    Exit Sub

MonatlichesReporting_Err:
    MsgBox Err.Number & " " & Err.Description
End Sub

