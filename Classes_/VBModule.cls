VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VBModule"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ICodeElement
Public Name    As String
Public VBFile  As VBFile
Public Content As VBCodeContent
'OK ein Header-Objekt für das Standard-Module braucht man eigentlich nicht, ist ja nur eine Zeile und beinhaltet nur den ModulNamen
'hmm braucht man eigentlich nicht, ist einfach eine Klasse die man nicht instanziieren kann, quasi wie ein Monoton, oder?
'Nö, wir machen das so:
'ICodeElement ist das BasisklassenInterface für alle VB-Sprachelemente
'dann gibbet 5 verschiedene Module mit jeweils Property Content As VBCodeContent
'  * VBForm        'Formmodul
'  * VBModule      'Standardmodul
'  * VBClass       'Klasse
'  * VBDesigner    'Designer
'  * VBUserControl 'UserControl
'
'außerdem braucht man eine Parser-Klasse Kein Element sollte sich selbst parsen, oder?
'OK imom lassen wir es noch so
'

Private Function ICodeElement_ToCode(aCoder As ICoder) As StringBuilder
    Set ICodeElement_ToCode = aCoder.VBModuleToStr(Me)
End Function

