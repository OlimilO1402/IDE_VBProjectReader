VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VBProject"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements ICodeElement
'Private m_VBFile As VBFile
Private m_VbpFile As ListOfString

'jeweils eine Liste für Formulare, Module, Klassen, Designer
'Bibliotheken
'Vbp-Optionen
Public Name          As KeyValue '= "VB6Parser"
Public PrjType       As KeyValue

Public References     As ListOfKeyValue 'Externe Bibliotheken

'ähm, ja, jetzt haben wir also die KeyValues gespeichert, und nu, was machen wir mit den eigentlichen Klassen?
'sollen wir in KeyValue sowas wie einen Tag hinzufügen?
'oder sollen wir jeweils eine zusätzliche Liste machen?
'oder sollen wir für die Dateien die KeyValues lassen und stattdessen zwar zuerst die KeyValues einlesen aber nur das jeweilige Datei-KObjekt VBClass oder VBModule speichern?
'ja ich denke so isses besser, also bräcuchten wir für das Projekt eine Klasse
'ListOfVBClass
'ListOfVBModul
'ListOfVBDesigner
'ListOfVBUserControl
'ListOfVBBoundDocuments
'Nö, ListOfVBCodeElem kann nicht verwendet werden,
'1. weil man hier Hash nach Name braucht und VBCodeelem hat keinen Namen und
'2. wird die Reihenfolge der Elemente gebraucht
'also 1. eine eigener Listentyp, 2.
'OK und soll auch als Baum eingelesen und gespeichert werden können.
'also mit Verzeichnissen

'also nochmal der Reihe nach
'in VB soll ein Baum angezeigt werden -> Baum-funktionalität
'in dem Baum sollen Code-Elemente (Klassen,Modul,Form etc.) und Verzeichnisse sein, die wiederum Elemente und Verzeichnisse beinhalten können.
'man muss ein Element über einen Hash-Suchen leicht wiederfinnden -> Hash-funktionalität
'
'jetzt ist die Frage soll man die Elemente genau so speichern wie in einem VB6-Projekt
'also Form, Module, Class, UserControl, Designer, BoundDocuments
'ich wrüde sagen dass der User as einstellen können darf
'alte Projektstruktur und neue Ordner-Struktur, wobei dann Class und Module gemischt angezeigt werden dürfen
'ein Modul oder Class darf niemals gleichen Namen haben.
'also braucht man nur eine Hash-Liste für alle Elemente
'und eine Baum-Struktur, die Baum-Struktur
'wir brauche also tatsächlich nur eine Hash-Liste
'
'OK ein VBProjekt braucht:
'eine Hash-Liste mit allen VBCodeElementen drin Chain enthält die chronologische Reihenfolge
'jeweils eine Liste KeyValue mit den Namen aller Klassen, Module, Designer, UserControls
'und eine BaumStruktur mit den gleichen KeyValue-Objekten diesmal als Baum ein KeyValue kan eine Liste KeyValue beinhalten ode
'ein BaumElement muss haben:
'Liste mit Ordnern (= Liste mit Baumelementen) und Liste mit Leafs-Elementen
'OK genau
'
Public Forms          As ListOfVBCodeElem 'ListOfKeyValue 'Of VBForm
Public Modules        As ListOfVBCodeElem 'ListOfKeyValue 'Of VBModule
Public Classes        As ListOfKeyValue 'Of VBClass    'Class=VBOption; VBParserClasses\cOption.cls
Public Designers      As ListOfKeyValue 'Of VBDesigner
Public UserControls   As ListOfKeyValue 'Of VBUserControl
Public BoundDocuments As ListOfKeyValue
'Public ConnectedDocs  As Collection 'Of VBConnectedDocs 'not yet!
'folgende Optionen sollten in einer Hash-Collection gespeichert werden
'und dan erst daraus zugewiesen, falls vorhanden
'sollte man ini-file verwenden?
'ConfigIniSection
'ConfigIniValue

'enthält alle die KeyValue darunter
Public PrjOptions     As ListOfKeyValue 'Of VBNameValue

Public ResFile32              As KeyValue ' String = "ResScript\klassparser.res"
Public IconForm               As KeyValue '  '= "Form1"
Public Startup                As KeyValue ' String '= "Sub Main"
Public HelpFile               As KeyValue ' String '= ""
Public Title                  As KeyValue ' String '= "VB6Parser"
Public ExeName32              As KeyValue ' String '= "VB6Parser2.exe"
Public Command32              As KeyValue ' String '= ""
Public HelpContextID          As KeyValue ' String '= "0"
Public CompatibleMode         As KeyValue ' String '= "0"
Public MajorVer               As KeyValue ' String '= 2005
Public MinorVer               As KeyValue ' String '= 12
Public RevisionVer            As KeyValue '  String '= 27
Public AutoIncrementVer       As KeyValue ' String '= 1
Public ServerSupportFiles     As KeyValue ' String '= 0
Public VersionCompanyName     As KeyValue ' String '= "MBO-Ing.com"
Public VersionFileDescription As KeyValue ' String '= "Parst eine VB6-Klasse oder Modul und stellt Objekte f VB6-Elemente bereit "
Public VersionLegalCopyright  As KeyValue ' String '= "(C) MBO-Ing.com"
Public CompilationType        As KeyValue ' String '= 0
Public OptimizationType       As KeyValue ' String '= 0
Public FavorPentiumPro        As KeyValue ' String '= 0
Public CodeViewDebugInfo      As KeyValue ' String '= 0
Public NoAliasing             As KeyValue ' String '= 0
Public BoundsCheck            As KeyValue ' String '= 0
Public OverflowCheck          As KeyValue ' String '= 0
Public FlPointCheck           As KeyValue ' String '= 0
Public FDIVCheck              As KeyValue ' String '= 0
Public UnroundedFP            As KeyValue ' String '= 0
Public StartMode              As KeyValue ' String '= 0
Public Unattended             As KeyValue ' String '= 0
Public Retained               As KeyValue ' String '= 0
Public ThreadPerObject        As KeyValue ' String '= 0
Public MaxNumberOfThreads     As KeyValue ' String '= 1
Public DebugStartupOption     As KeyValue ' String '= 0

'[MS Transaction Server]
Public MSTrServerAutoRefresh  As KeyValue ' String '= 1
'[RVB]

Private Function ICodeElement_ToCode(aCoder As ICoder) As StringBuilder
    Set ICodeElement_ToCode = aCoder.VBProjectToStr(Me)
End Function

Private Sub Class_Initialize()
    'hmm speichert man Class mit oder nicht?
    'eigentlich braucht man es nicht weil wir in einzelne getrennte Collection speichern für Class Modul, Form etc.
    'oder sollten wir ein Chain-Objekt mit anlegen?
    'OK wenn man es mal braucht, jetzt erstmal nocht nicht
    'hmm, man könnte alle mit bUseHashes machen, wenn man nicht Class mit speichert sondern nur die Klassennamen und jeweils den Pfad
    Set References = New ListOfKeyValue
    Set Forms = New ListOfKeyValue
    Set Modules = New ListOfKeyValue
    Set Classes = New ListOfKeyValue
    Set Designers = New ListOfKeyValue
    Set UserControls = New ListOfKeyValue
    Set PrjOptions = New_ListOfKeyValue(True)
    
    Set m_VbpFile = New ListOfString
End Sub
Public Sub Clear()
    Class_Initialize
End Sub

Public Sub Parse(spfn As String)
    Clear
    'Set m_VBFile = New VBFile
    'm_VbpFile
    m_VbpFile.ReadFromFile spfn
    'Dim sFile() As String: SAPtr(ArrPtr(sFile)) = SAPtr(m_VBFile.pSFile)
    Dim kv As KeyValue 'kann Class, Form, Modul Designer uder UserControl sein.
    Dim sLine As String
    Dim i As Long
    For i = 0 To m_VbpFile.Count - 1
        sLine = m_VbpFile.Item(i)
        Set kv = MParser.Parse_KeyValue(sLine, "=")
        If Not kv Is Nothing Then
            Select Case LCase(kv.Name)
            'Case "name"
            '    m_Name = kv.Value
            Case "reference"
                Set kv = MParser.Parse_KeyValue(kv.Value, ";")
                References.Add kv
            Case "class"
            
            Case "form"
            
            Case "module"
            
            Case "designer"
            
            Case "usercontrol"
            
            Case Else
                'OK, alle anderen erst in die PrjOptions einspeichern
                'und anschließend da rauslesen
                
            End If
            'AddPrjOption sLine
        End If
    Next
        
    
'        Case "Forms"          ' As Collection 'Of VBForm
'        Case "Modules"        ' As Collection 'Of VBModule"
'        Case "Classes"        ' As Collection 'Of VBClass    'Class=VBOption; VBParserClasses\cOption.cls"
'        Case "Designers"      ' As Collection 'Of VBDesigner"
'        Case "ConnectedDocs"  ' As Collection 'Of VBConnectedDocs 'not yet!
    Set Me.Name = CheckPrjOption("Name")
    Set Me.PrjType = CheckPrjOption("PrjType")
    Set Me.ResFile32 = CheckPrjOption("ResFile32")                           '  '= "ResScript\klassparser.res"
    Set Me.IconForm = CheckPrjOption("IconForm")                             '  '= "Form1"
    Set Me.Startup = CheckPrjOption("Startup")                               '  '= "Sub Main"
    Set Me.HelpFile = CheckPrjOption("HelpFile")                             '  '= ""
    Set Me.Title = CheckPrjOption("Title")                                   '  '= "VB6Parser"
    Set Me.ExeName32 = CheckPrjOption("ExeName32")                           '  '= "VB6Parser2.exe"
    Set Me.Command32 = CheckPrjOption("Command32")                           '  '= ""
    Set Me.HelpContextID = CheckPrjOption("HelpContextID")                   '  '= "0"
    Set Me.CompatibleMode = CheckPrjOption("CompatibleMode")                 '  '= "0"
    Set Me.MajorVer = CheckPrjOption("MajorVer")                             '  '= 2005
    Set Me.MinorVer = CheckPrjOption("MinorVer")                             '  '= 12
    Set Me.RevisionVer = CheckPrjOption("RevisionVer")                       '  '= 27
    Set Me.AutoIncrementVer = CheckPrjOption("AutoIncrementVer")             '  '= 1
    Set Me.ServerSupportFiles = CheckPrjOption("ServerSupportFiles")         '  '= 0
    Set Me.VersionCompanyName = CheckPrjOption("VersionCompanyName")         '  '= "MBO-Ing.com"
    Set Me.VersionFileDescription = CheckPrjOption("VersionFileDescription") '  '= "Parst eine VB6-Klasse oder Modul und stellt Objekte f VB6-Elemente bereit "
    Set Me.VersionLegalCopyright = CheckPrjOption("VersionLegalCopyright")   '  '= "(C) MBO-Ing.com"
    Set Me.CompilationType = CheckPrjOption("CompilationType")               '  '= 0
    Set Me.OptimizationType = CheckPrjOption("OptimizationType")             '  '= 0
    Set Me.FavorPentiumPro = CheckPrjOption("FavorPentiumPro")               '  '= 0
    Set Me.CodeViewDebugInfo = CheckPrjOption("CodeViewDebugInfo")           '  '= 0
    Set Me.NoAliasing = CheckPrjOption("NoAliasing")                         '  '= 0
    Set Me.BoundsCheck = CheckPrjOption("BoundsCheck")                       '  '= 0
    Set Me.OverflowCheck = CheckPrjOption("OverflowCheck")                   '  '= 0
    Set Me.FlPointCheck = CheckPrjOption("FlPointCheck")                     '  '= 0
    Set Me.FDIVCheck = CheckPrjOption("FDIVCheck")                           '  '= 0
    Set Me.UnroundedFP = CheckPrjOption("UnroundedFP")                       '  '= 0
    Set Me.StartMode = CheckPrjOption("StartMode")                           '  '= 0
    Set Me.Unattended = CheckPrjOption("Unattended")                         '  '= 0
    Set Me.Retained = CheckPrjOption("Retained")                             '  '= 0
    Set Me.ThreadPerObject = CheckPrjOption("ThreadPerObject")               '  '= 0
    Set Me.MaxNumberOfThreads = CheckPrjOption("MaxNumberOfThreads")         '  '= 1
    Set Me.DebugStartupOption = CheckPrjOption("DebugStartupOption")         '  '= 0
    
    '[MS Transaction Server]
    Set Me.MSTrServerAutoRefresh = CheckPrjOption("MSTrServerAutoRefresh")   '  '= 1
    
End Sub
Private Function CheckPrjOption(aKey As String) As KeyValue 'VBPrjOption
    If PrjOptions.Contains(UCase(aKey)) Then Set CheckPrjOption = PrjOptions.Item(aKey)
End Function
Private Sub AddPrjOption(sLine As String)
    Dim opt As New KeyValue: opt.Parse sLine
    If Not PrjOptions.Contains(opt.Name) Then PrjOptions.Add opt
End Sub
