Attribute VB_Name = "basBerechnungen"
' Module     : basBerechnungen
' Description:
' Procedures : DVPflichtErmitteln(WerteDV As gtypDVPflicht, lngIDAnl As Long, Optional dblLeistung As Double, Optional dblskWp As Double)
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Public Sub DVPflichtErmitteln(WerteDV As gtypDVPflicht, lngIDAnl As Long, Optional dblLeistung As Double, Optional dblskWp As Double)
    ' Comments:
    ' Params  : WerteDV
    '           lngIDAnl
    '           dblLeistung
    '           dblskWp
    ' Modified:

    'ermittelt, ob gem‰ﬂ allgemeiner Regeln die Anlage DV-Pflicht hat

    On Error GoTo PROC_ERR

    Dim cmd As ADODB.Command
    Dim Rst As ADODB.Recordset

    Set cmd = fCmd("gpDVPflicht")
    With cmd.Parameters
        .Item("@IDAnl") = lngIDAnl
        If dblLeistung <> 0 Then
            .Item("@Leistung") = dblLeistung
        End If
        If dblskWp <> 0 Then
            .Item("@skWp") = dblskWp
        End If
    End With

    Set Rst = cmd.Execute
    WerteDV.DVPflichtNeu = Nz(Rst!DVPflicht, 0)
    Rst.Close
    Set Rst = Nothing

    Select Case WerteDV.DVPflichtNeu
        Case 0
            WerteDV.DVPflichtTextNeu = "nein"
        Case 1
            WerteDV.DVPflichtTextNeu = "ja"
    End Select

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basBerechnungen.DVPflichtErmitteln"
    Resume PROC_EXIT

End Sub

