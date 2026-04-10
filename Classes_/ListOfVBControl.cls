VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ListOfVBControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Speichert VBControls
Private m_Arr() As VBControl
Private m_Count As Long

Private Sub Class_Initialize()
    ReDim m_Arr(0)
End Sub

Friend Sub NewC(other As ListOfVBControl)
    other.CloneTo m_Arr, m_Count
End Sub

Public Sub CloneTo(Arr_out() As ICodeElement, n_out As Long)
    Arr_out = m_Arr: n_out = m_Count
End Sub

Public Sub Add(Value As VBControl)
    Dim u As Long: u = UBound(m_Arr)
    If u < m_Count Then ReDim Preserve m_Arr(0 To (u + 1) * 2 - 1)
    Set m_Arr(m_Count) = Value
    m_Count = m_Count + 1
End Sub

Public Sub Clear()
    Class_Initialize
    m_Count = 0
End Sub

Public Property Get Count() As Long
    Count = m_Count
End Property

Public Property Get Item(ByVal Index As Long) As ICodeElement
    'If m_Count - 1 < Index Then Err.Raise 9
    If m_Count - 1 < Index Then MsgBox "Index: " & Index & " out of bounds: " & m_Count - 1: Exit Property
    Set Item = m_Arr(Index)
End Property

Public Property Set Item(ByVal Index As Long, Value As ICodeElement)
    'If m_Count - 1 < Index Then Err.Raise 9
    If m_Count - 1 < Index Then MsgBox "Index: " & Index & " out of bounds: " & m_Count - 1: Exit Property
    Set m_Arr(Index) = Value
End Property


