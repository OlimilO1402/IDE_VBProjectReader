VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsDataSource"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' ZUERLEDIGEN: Lokales ADO-Recordset-Objekt deklarieren. Z.B.:
'Private WithEvents rs As ADODB.Recordset

Private Sub Class_GetDataMember(DataMember As String, Data As Object)
    ' ZUERLEDIGEN:  Entsprechendes Recordset zurückgeben basierend auf DataMember. Z.B.:
    
    'Select Case DataMember
    'Case ""             ' Standard
    '    Set Data = Nothing
    'Case Else           ' Standard
    '    Set Data = rs
    'End Select
End Sub

