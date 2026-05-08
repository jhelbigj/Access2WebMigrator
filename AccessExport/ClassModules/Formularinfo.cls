VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Formularinfo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Module     : Formularinfo
' Description:
' Procedures : Get IDName() As String
'              Let IDName(rData As String)
'              Get IDWert() As Long
'              Let IDWert(rData As Long)
'              Get AusFormular() As String
'              Let AusFormular(rData As String)
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Private m_strStrIDName As String
Private m_lngLngIDWert As Long
Private m_strStrAusFormular As String

Public Property Get IDName() As String

    On Error GoTo PROC_ERR

    IDName = m_strStrIDName

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let IDName(rData As String)

    On Error GoTo PROC_ERR

    m_strStrIDName = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Get IDWert() As Long

    On Error GoTo PROC_ERR

    IDWert = m_lngLngIDWert

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Public Property Let IDWert(rData As Long)

    On Error GoTo PROC_ERR

    m_lngLngIDWert = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Property Get AusFormular() As String

    On Error GoTo PROC_ERR

    AusFormular = m_strStrAusFormular

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

Property Let AusFormular(rData As String)

    On Error GoTo PROC_ERR

    m_strStrAusFormular = rData

PROC_EXIT:
    Exit Property

PROC_ERR:
    Err.Raise Err.Number

End Property

