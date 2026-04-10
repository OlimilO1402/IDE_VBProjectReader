VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VBClassHeader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ICodeElement

'ist kein Codeelement
'z.B.:
'VERSION 1.0 CLASS
'BEGIN
'  MultiUse = -1  'True
'  Persistable = 0  'NotPersistable
'  DataBindingBehavior = 0  'vbNone
'  DataSourceBehavior = 0   'vbNone
'  MTSTransactionMode = 0   'NotAnMTSObject
'END
Private mLines As Collection
'OK, entweder Variablen oder wir könnten auch KeyValue nehmen, wäre eigentlich konsequenter
Public VersionNr           As String
Public Class               As String
Public MultiUse            As Boolean
Public Persistable         As Long
Public DataBindingBehavior As Long  '= 0  'vbNone=0 vbSimpleBound=1 vbComplexBound=2
Public DataSourceBehavior  As Long  '= 0  'vbNone=0 vbDataSource=1
Public MTSTransactionMode  As Long  '= 0  'NotAnMTSObject


Private Function ICodeElement_ToCode(aCoder As ICoder) As StringBuilder
    Set ICodeElement_ToCode = aCoder.VBClassHeaderToStr(Me)
End Function

Private Sub Class_Initialize()
  Clear
End Sub
Public Sub Clear()
  Set mLines = New Collection
End Sub
Public Function MatchesMe(ByRef cLine As VBLineElems) As TokenType
Dim i As Long, Str1 As String, strEqu As String, VerPos As Long
  
Try: On Error GoTo Catch
  'If cLine.Count >= 3 Then
    VerPos = cLine.Contains(c_Version, , , True) ' IgnoreCase = True
    If VerPos > 0 Then
      If VerPos = 1 Then
        VerPos = cLine.Contains(c_Class, VerPos + 1, , True) ' IgnoreCase = True
        If VerPos > 0 Then If VerPos = 3 Then MatchesMe = tktHeader
      End If
    End If
  'End If
  Exit Function
Catch:
  MsgBox "Fehler: " & CStr(Err.Number) & " in 'VBClassHeader::MatchesMe' " & Err.Description
End Function
Public Sub ReadLines(ByRef Lines As Collection, ByRef LineNr As Long)
Dim StrLine As String, aLine As VBLineElems

Try: On Error GoTo Catch
  'Lesen bis "END"
  Do
    StrLine = Lines(LineNr)
    Set aLine = New VBLineElems
    Call aLine.ParseIt(StrLine)
    Call mLines.Add(aLine)
    Call Inc(LineNr)
  Loop Until aLine.Contains(c_End, , , True) ' IgnoreCase = True
  Call Dec(LineNr)
  Exit Sub
Catch:
  MsgBox "Fehler: " & CStr(Err.Number) & " in 'VBClassHeader::ReadLines' " & Err.Description
End Sub
Public Sub ParseIt()
Dim i As Long, aLine As VBLineElems

Try: On Error GoTo Catch
  For i = 1 To mLines.Count
    Set aLine = mLines(i)
    Select Case aLine(1)
    Case "VERSION":             VersionNr = aLine(2): Class = aLine(3)
    Case "MultiUse":            MultiUse = CBool(aLine(3))
    Case "Persistable":         Persistable = CByte(aLine(3))
    Case "DataBindingBehavior": DataBindingBehavior = CByte(aLine(3))
    Case "DataSourceBehavior":  DataSourceBehavior = CByte(aLine(3))
    Case "MTSTransactionMode":  MTSTransactionMode = CByte(aLine(3))
    End Select
  Next
  Exit Sub
Catch:
  MsgBox "Fehler: " & CStr(Err.Number) & " in 'VBClassHeader::ParseIt' " & Err.Description
End Sub
'Public Function ToString() As String
''Dim StrL As Variant ', s As String
'    Dim bwc As Boolean: bwc = True 'wc=with comment
'
'Try: On Error GoTo Catch
'
'  ToString = ToString & (UCase(c_Version) & c_Sp & VersionNr & c_Sp & Class & vbCrLf)
'  ToString = ToString & (UCase(c_Begin) & vbCrLf)
'  ToString = ToString & (c_2Sp & "MultiUse" & c_Sp & c_Equ & c_Sp & CStr(CInt(MultiUse)) & IIf(bwc, IIf(Me.MultiUse, "  'True", "  'False"), "") & vbCrLf)
'  ToString = ToString & (c_2Sp & "Persistable" & c_Sp & c_Equ & c_Sp & CStr(Persistable) & IIf(bwc, IIf(Me.Persistable <> 0, " ' ", "  'NotPersistable"), "") & vbCrLf)
'  ToString = ToString & (c_2Sp & "DataBindingBehavior" & c_Sp & c_Equ & c_Sp & CStr(DataBindingBehavior) & IIf(bwc, IIf(Me.DataBindingBehavior = 0, " 'vbNone", IIf(Me.DataBindingBehavior = 1, " 'vbSimpleBound", " 'vbComplexBound")), "") & vbCrLf)
'  ToString = ToString & (c_2Sp & "DataSourceBehavior" & c_2Sp & c_Equ & c_Sp & CStr(DataSourceBehavior) & IIf(bwc, IIf(Me.DataSourceBehavior = 0, " 'vbNone", " 'vbDataSource"), "") & vbCrLf)
'  ToString = ToString & (c_2Sp & "MTSTransactionMode" & c_2Sp & c_Equ & c_Sp & CStr(MTSTransactionMode) & IIf(bwc, IIf(Me.MTSTransactionMode = 0, " 'NotAnMTSObject", " '"), "") & vbCrLf)
'  ToString = ToString & (UCase(c_End))
'  '  Persistable = 0  'NotPersistable
''  DataBindingBehavior = 0  'vbNone
''  DataSourceBehavior = 0   'vbNone
''  MTSTransactionMode = 0   'NotAnMTSObject
'
'  Exit Function
'Catch:
'  MsgBox "Fehler: " & CStr(Err.Number) & " in 'VBClassHeader::ToString' " & Err.Description
'End Function
