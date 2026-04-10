VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VBControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ICodeElement
'soll das Control darstellen as in einer form sitzt
Public DataType   As String
Public Name       As String
Public Properties As ListOfKeyValue
'kann wiederum VBControls enthalten
'deshalb hier eine Liste mit ListOfVBControl
Public Controls   As ListOfVBControl


'hier noch MatchesMe, und ParseIt
Private Function ICodeElement_ToCode(aCoder As ICoder) As StringBuilder
    aCoder.VBControlToStr Me
End Function
