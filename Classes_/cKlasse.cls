VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VBClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'So OK, wie macht man das
'wir haben eine Form-Klasse ein Standardmodul ein Klassenmodul, Designer.dsr, Usercontrol.ctl etc.
'Alle beinhalten Spezielles:
'Form: controls
'Stdmodule: kleinen modul-Header
'ClsModule: clsHeader
'aber auch Gleiches wie z.B. einfach den VBCodeContent
'Alle haben Zeilen die den originaltext beinhalten
'd.h. wir brauchen eine Grundklasse "VBFile"
' beinhaltet Dateiname, Zeilen der originaldatei als untouched copy
Public WithEvents VBFile As VBFile
Attribute VBFile.VB_VarHelpID = -1
'die Zuordnung der Kommentare zum Code ist dann zwar genaugenommen
'weg, was den Informationsgehalt der Kommentare schmälern dürfte
'man könnte jedoch auch ZeilenNummern mitspeichern, die sind nach
'rausnehmen von "_" und ":" allerdings nicht mehr konsistent.
'eine ungefähre Zuordnung sollte aber dennoch möglich sein.
'aber es gibt für Kommentare unter VB6 ohnehin keine Regeln wie
'die in den Code eingefügt werden sollen
'sowas ist nur unter C# und VB.NET8 mit Xml möglich
'Listen zum speichern aller Elemente
Private mTmpHeadr As VBClassHeader
Public Header     As VBClassHeader 'der KlassenHeader als eigenes Object

Public WithEvents Content  As VBCodeContent
Attribute Content.VB_VarHelpID = -1

Public Event ParseProgress(ByVal percent As Double)


'OK
'so Dinge wie VBImplements und VBInherits sollten eigentlich nur der Klasse vorbehalten sein, oder?
'd.h. dies hat im VBCodeContent nix verloren, oder?
'oder könnte man sagen, OK, in seltenen Fällen kann auch ein Modul von einer anderem Modul erben?
'wie isses mit einer UserControl-klasse und einer Form-Klasse?
'OK ein Modul hat keinen Konstruktor und kann also nicht mehrfach instanziiert werden
'ein Modul könnte man also als eine spezielle Form einer Klasse betrachten, quasi als Monoton oder Singleton
'könnte also sehr wohl Implements und Inherits haben.

Private Sub Class_Initialize()
    Clear
End Sub
Public Sub Clear()
    'Listen
    Set VBFile = New VBFile
    'Set mOFile = New Collection
    'Set mLines = New Collection
    Set mTmpHeadr = New VBClassHeader
    'Set mHeadr = New VBClassHeader ' hmm nur wenn er auch wirklich gelesen wird
    
    Set Content = New VBCodeContent
'    Set mAtrbs = New Collection
'    Set mOptns = New Collection
'    Set mImpls = New Collection
'    Set mComms = New Collection
'    Set mCnsts = New Collection
'    Set mVarbs = New Collection
'    Set mEnums = New Collection
'    Set mTypes = New Collection
'    Set mDecls = New Collection
'    Set mEvnts = New Collection
'    Set mProps = New Collection
'    Set mFuncs = New Collection
'    Set mSubs = New Collection
'
'    'Einzelne
'    Set mAtrib = New VBAttribute
'    Set mOpton = New VBOption
'    Set mImpl = New VBImplements
'    Set mInht = New VBInherits
'    Set mVarib = New VBVariable
'    Set mConst = New VBConst
'    Set mVarList = New VBVaribCol
'    Set mEnum = New VBEnum
'    Set mType = New VBUDType
'    Set mDecl = New VBDeclareFS
'    Set mEvnt = New VBEvent
'    Set mSub = New VBSub
'    Set mFunc = New VBFunction
'    Set mProp = New VBProperty
End Sub

Public Sub ParseIt()
    Dim i As Long, j As Long, n As Long
    Dim StrLine As String
    Dim aSub As VBSub
    Dim aFunc As VBFunction
    Dim aProp As VBProperty
    Dim aVal As String
    Dim aLine As New VBLineElems, bLine As VBLineElems
    'Dim LCol As New Collection

    'Was zuerst machen? die Kommentare entfernen, oder
    'die neueZeile-Zeichen ":" und " _" entfernen?
    'zuerst Kommentare entfernen, da Kommentare auch : und _
    'enthalten könnten
    RaiseEvent ParseProgress(0#)
    DoEvents
    'man könnte aber auch sofort bei Laden der Datei alle Zeilen durchparsen
    'und in einem Rutsch die Zeile tokisiern und Nw wegmachen
    
    VBFile.RemoveComms ' "'" entferne Kommentare
    RaiseEvent ParseProgress(0.01)
    DoEvents
    
    VBFile.RemoveNewLine ' "_" entferne Neuezeilezeichen
    RaiseEvent ParseProgress(0.02)
    DoEvents
    'Call RemoveDblPt ' ":" entferne CodeInOneLine-Zeichen
    
    i = 1
    'i wird auch von anderen Funktionen incrementiert!!
    n = VBFile.WorkLines.Count
    Dim pc1 As Long: pc1 = Max(n \ 100, 10)
    Dim mc As TMouseCursor: New_MouseCursor(mc) = vbHourglass 'vbArrowHourglass

    Do While i <= n
        If i Mod pc1 = 0 Then
            RaiseEvent ParseProgress(i / n)
            DoEvents
        End If
        'If i >= mLines.Count Then Exit Sub 'sollte nicht gebraucht werden
        'MsgBox CStr(i) & "/" & CStr(mLines.Count)
        StrLine = mLines(i)
        StrLine = Trim(StrLine)
        'If StrLine <> vbNullString Then
        Call aLine.ParseIt(StrLine)
        If aLine.Count > 0 Then
            Select Case MatchesWhat(aLine)
            Case tktHeader
                Set mHeadr = New VBClassHeader
                Call mHeadr.ReadLines(mLines, i)
                Call mHeadr.ParseIt
                mChain.Add mHeadr
'OM 2017_11_07:
'Hier War Funktion abgeschnitten, was ist das?
            Case Else
                'jetzt sollte der Content dran mit parsen
                Content.ParseIt
            End Select
        End If
    Loop
End Sub
Public Sub ReadFile(pfn As String)
    Set m_VBFile = New VBFile
    m_VBFile.ReadFile pfn
    m_VBFile.ParseIt
End Sub
Public Function GetHeader() As String
    If Not mHeadr Is Nothing Then GetHeader = mHeadr.ToString
End Function

'
'Public Property Get Header() As VBClassHeader
'    'liefert den Class-Header
'    Set Header = mHeadr
'End Property


'Private Sub Class_Terminate()
'  'Listen
'  Set mOFile = Nothing
'  Set mLines = Nothing
'  Set mHeadr = Nothing
'  Set mAtrbs = Nothing
'  Set mOptns = Nothing
'  Set mImpls = Nothing
'  Set mComms = Nothing
'  Set mCnsts = Nothing
'  Set mVarbs = Nothing
'  Set mEnums = Nothing
'  Set mTypes = Nothing
'  Set mDecls = Nothing
'  Set mEvnts = Nothing
'  Set mProps = Nothing
'  Set mFuncs = Nothing
'  Set mSubs = Nothing
'
'  'Einzelne
'  Set mAtrib = Nothing
'  Set mOpton = Nothing
'  Set mImpl = Nothing
'  Set mVarib = Nothing
'  Set mVarList = Nothing
'  Set mConst = Nothing
'  Set mEnum = Nothing
'  Set mType = Nothing
'  Set mDecl = Nothing
'  Set mEvnt = Nothing
'  Set mSub = Nothing
'  Set mFunc = Nothing
'  Set mProp = Nothing
'
'End Sub
Private Sub Content_ParseProgress(ByVal percent As Double)
    'hier einfch weiterwerfen
    RaiseEvent ParseProgress(percent)
End Sub

Private Sub VBFile_ParseProgress(ByVal percent As Double)
    RaiseEvent ParseProgress(percent)
End Sub
