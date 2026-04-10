VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "KeyValue"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'für Klasse-Header, für Controls in Forms, für Project-Datei vbp
Private m_Name  As String
Public Value As String

Friend Sub New_(aName As String, aValue As String)
    m_Name = aName
    Value = aValue
End Sub

'Public Sub Parse(ByVal sLine As String)
'    'sollte eigentlich außerhalb in einem Parser geschehen?
'    sLine = Trim(sLine)
'    Dim qpos As Long: qpos = InStr(1, sLine, c_Equ)
'    If qpos > 0 Then
'        New_ Trim$(Left(sLine, qpos - 1)), Trim$(Mid(sLine, qpos + 1, Len(sLine) - qpos))
'    End If
'End Sub

Public Property Get Name()
    Name = m_Name
End Property
