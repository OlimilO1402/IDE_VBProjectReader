VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VBProjectTree"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'so hier eine Liste mit Strings
Public Name  As String
Private m_Arr() As VBProjectTree
Private m_Count As Long
Private m_Leafs As ListOfString 'enthält nur die Namen in chronologischer Reihenfolge

'Blatt = leaf
'Zweig = twig
'
'soll man eine eigene Klasse ListOfTree VBProjectTree machen?
Private Sub Class_Initialize()
    ReDim m_Arr(0)
End Sub

Friend Sub New_(aName As String)
    Name = aName
End Sub

Public Sub AddTree(aTree As VBProjectTree) 'As VBProjectTree
    'Set AddTree = aTree
    Dim u As Long: u = UBound(m_Arr)
    If u < m_Count Then ReDim Preserve m_Arr(0 To 2 * u + 1)
    Set m_Arr(m_Count) = aTree
    m_Count = m_Count + 1
End Sub

Public Sub AddLeaf(aLeaf As String)
    m_Leafs.Add aLeaf
End Sub

Public Property Get Tree(ByVal Index As Long) As VBProjectTree
    Set Item = m_Arr(Index)
End Property
