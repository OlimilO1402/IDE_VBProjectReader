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
Private m_IniFile     As ConfigIniDocument
Private m_IniRoot     As ConfigIniSection
'a vb-project (*.vbp) has lists for all kinds of vb-files
Private m_References  As List 'Of VBCodeFile 'Reference
Private m_Objects     As List 'Of VBCodeFile 'Object
Private m_Forms       As List 'Of VBCodeFile 'Form
Private m_Modules     As List 'Of VBCodeFile 'Module
Private m_Classes     As List 'Of VBCodeFile 'Class
Private m_UserCtrls   As List 'Of VBCodeFile 'UserControl
Private m_PropPages   As List 'Of VBCodeFile 'PropertyPage
Private m_UserDocs    As List 'Of VBCodeFile 'UserDocument
Private m_WebClasses  As List 'Of VBCodeFile 'WebClass
Private m_DataReports As List 'Of VBCodeFile 'DataReport
Private m_DHtmlPages  As List 'Of VBCodeFile 'DHtmlPage
Private m_Designers   As List 'Of VBCodeFile 'Designer
Private m_Props       As VBProjProps

Private Sub Class_Initialize()
    Set m_References = MNew.List(EDataType.vbObject)   'Of VBCodeFile
    Set m_Objects = MNew.List(EDataType.vbObject)      'Of VBCodeFile
    Set m_Forms = MNew.List(EDataType.vbObject)        'Of VBCodeFile
    Set m_Modules = MNew.List(EDataType.vbObject)      'Of VBCodeFile
    Set m_Classes = MNew.List(EDataType.vbObject)      'Of VBCodeFile
    Set m_UserCtrls = MNew.List(EDataType.vbObject)    'Of VBCodeFile
    Set m_PropPages = MNew.List(EDataType.vbObject)    'Of VBCodeFile
    Set m_UserDocs = MNew.List(EDataType.vbObject)     'Of VBCodeFile
    Set m_WebClasses = MNew.List(EDataType.vbObject)   'Of VBCodeFile
    Set m_DataReports = MNew.List(EDataType.vbObject)  'Of VBCodeFile
    Set m_DHtmlPages = MNew.List(EDataType.vbObject)   'Of VBCodeFile
    Set m_Designers = MNew.List(EDataType.vbObject)    'Of VBCodeFile
    Set m_Props = New VBProjProps
End Sub

Friend Sub New_(ini As ConfigIniDocument)
    Set m_IniFile = ini
    If Not m_IniFile.IsLoaded Then m_IniFile.Load
    Set m_IniRoot = m_IniFile.Root
    Ini_Parse
End Sub

Private Sub Ini_Parse()
    Dim Path As String: Path = m_IniFile.pfn.Path
    
    GetFiltered "Reference", m_References, Path
    GetFiltered "Object", m_Objects, Path
    GetFiltered "Form", m_Forms, Path
    GetFiltered "Module", m_Modules, Path
    GetFiltered "Class", m_Classes, Path
    GetFiltered "UserControl", m_UserCtrls, Path
    GetFiltered "PropertyPage", m_PropPages, Path
    GetFiltered "UserDocument", m_UserDocs, Path
    GetFiltered "WebClass", m_WebClasses, Path
    GetFiltered "DataReport", m_DataReports, Path
    GetFiltered "DHtmlPage", m_DHtmlPages, Path
    GetFiltered "Designer", m_Designers, Path
    
End Sub

Private Sub GetFiltered(ByVal Filter As String, ToList As List, p As String)
    Dim cisf As ConfigIniSection: Set cisf = m_IniRoot.Filter(Filter)
    Dim i As Long, u As Long:     u = cisf.KeyValues.Count - 1
    If 0 <= u Then
        For i = 0 To u
            Dim cikv As ConfigIniKeyValue: Set cikv = cisf.KeyValues.Item(i)
            Dim s As String: s = cikv.Value
            'Form   = Forms\Form1.frm
            'Module = Module1; Modules\Module1.bas
            'Class  = Class1; Classes\Class1.cls
            'UserControls\UserControl1.ctl
            '
            Dim nams() As String: nams = Split(cikv.Value, ";")
            Dim nam As String, pat As String
            Dim un As Long: un = UBound(nams)
            If 0 <= un Then pat = Trim(nams(0))
            If 1 <= un Then nam = Trim(nams(0)): pat = Trim(nams(1))
            'Debug.Print "nam: " & nam & "; pat: " & pat
            Dim cf As VBCodeFile: Set cf = MNew.VBCodeFile(MNew.PathFileName(p & "\" & pat), nam)
            ToList.Add cf
        Next
    End If
End Sub

Public Property Get pfn() As PathFileName:              Set pfn = m_IniFile.pfn:  End Property
Public Property Get References() As List:        Set References = m_References:   End Property
Public Property Get Objects() As List:              Set Objects = m_Objects:      End Property
Public Property Get Forms() As List:                  Set Forms = m_Forms:        End Property
Public Property Get Modules() As List:              Set Modules = m_Modules:      End Property
Public Property Get Classes() As List:              Set Classes = m_Classes:      End Property
Public Property Get UserControls() As List:    Set UserControls = m_UserCtrls:    End Property
Public Property Get PropertyPages() As List:  Set PropertyPages = m_PropPages:    End Property
Public Property Get UserDocuments() As List:  Set UserDocuments = m_UserDocs:     End Property
Public Property Get WebClasses() As List:        Set WebClasses = m_WebClasses:   End Property
Public Property Get DataReports() As List:      Set DataReports = m_DataReports:  End Property
Public Property Get DHtmlPages() As List:        Set DHtmlPages = m_DHtmlPages:   End Property
Public Property Get Designers() As List:          Set Designers = m_Designers:    End Property
Public Property Get Props() As VBProjProps:           Set Props = m_Props:        End Property

'Public Sub EVBProjectType_ToCBLB(CBLB As ComboBox)
'    With CBLB
'        .AddItem "Standard-EXE"          ' Type=Exe     ' Standarad-EXE
'        .AddItem "ActiveX-EXE"           ' Type=OleExe  ' ActiveX-EXE
'        .AddItem "ActiveX-DLL"           ' Type=OleDll  ' ActiveX-DLL
'        .AddItem "ActiveX-Steuerelement" ' Type=OleOcx  ' ActiveX-Steuerelement
'    End With
'End Sub
'
'Private Function EVBProjectType_Parse(ByVal s As String) As EVBProjectType
'    Dim e As EVBProjectType
'    Select Case UCase(s)
'    Case "EXE":    e = EVBProjectType.Standard_Exe
'    Case "OLEEXE": e = EVBProjectType.ActiveX_OleExe
'    Case "OLEDLL": e = EVBProjectType.ActiveX_OleDll
'    Case "OLEOCX": e = EVBProjectType.ActiveX_OleOcx
'    End Select
'    EVBProjectType_Parse = e
'End Function
'
'Private Function EVBProjectType_ToStr(e As EVBProjectType) As String
'    Dim s As String
'    Select Case e
'    Case EVBProjectType.Standard_Exe:   s = "Exe"
'    Case EVBProjectType.ActiveX_OleExe: s = "OleExe"
'    Case EVBProjectType.ActiveX_OleDll: s = "OleDll"
'    Case EVBProjectType.ActiveX_OleOcx: s = "OleOcx"
'    End Select
'    EVBProjectType_ToStr = s
'End Function

Public Function ToStr() As String
    Dim s As String
    s = s & "Type=" & EVBProjectType_ToStr(m_Props.VBProjectType) & vbCrLf
    Dim i As Long
    Dim vcf As VBCodeFile
    For i = 0 To m_References.Count - 1
        Set vcf = m_References.Item(i):
        If Not vcf Is Nothing Then
            s = s & "Reference=" & vcf.pfn.Value & vbCrLf
        End If
    Next
    For i = 0 To m_Objects.Count - 1
        Set vcf = m_Objects.Item(i):
        If Not vcf Is Nothing Then
            s = s & "Object=" & vcf.Name & vbCrLf
        End If
    Next
    For i = 0 To m_Forms.Count - 1
        Set vcf = m_Forms.Item(i):
        If Not vcf Is Nothing Then
            s = s & "Form=" & vcf.pfn.Value & vbCrLf
        End If
    Next
    For i = 0 To m_Modules.Count - 1
        Set vcf = m_Modules.Item(i):
        If Not vcf Is Nothing Then
            s = s & "Module=" & vcf.pfn.Value & vbCrLf
        End If
    Next
    For i = 0 To m_Classes.Count - 1
        Set vcf = m_Classes.Item(i):
        If Not vcf Is Nothing Then
            s = s & "Class=" & vcf.pfn.Value & vbCrLf
        End If
    Next
    For i = 0 To m_UserCtrls.Count - 1
        Set vcf = m_UserCtrls.Item(i):
        If Not vcf Is Nothing Then
            s = s & "UserControl=" & vcf.pfn.Value & vbCrLf
        End If
    Next
    
    For i = 0 To m_PropPages.Count - 1
        Set vcf = m_PropPages.Item(i):
        If Not vcf Is Nothing Then
            s = s & "PropertyPage=" & vcf.pfn.Value & vbCrLf
        End If
    Next
    
    For i = 0 To m_UserDocs.Count - 1
        Set vcf = m_UserDocs.Item(i):
        If Not vcf Is Nothing Then
            s = s & "UserDocument=" & vcf.pfn.Value & vbCrLf
        End If
    Next
    
    For i = 0 To m_WebClasses.Count - 1
        Set vcf = m_WebClasses.Item(i):
        If Not vcf Is Nothing Then
            s = s & "WebClass=" & vcf.pfn.Value & vbCrLf
        End If
    Next
    
    For i = 0 To m_DataReports.Count - 1
        Set vcf = m_DataReports.Item(i):
        If Not vcf Is Nothing Then
            s = s & "DataReport=" & vcf.pfn.Value & vbCrLf
        End If
    Next
    
    For i = 0 To m_DHtmlPages.Count - 1
        Set vcf = m_DHtmlPages.Item(i):
        If Not vcf Is Nothing Then
            s = s & "DHtmlPage=" & vcf.pfn.Value & vbCrLf
        End If
    Next
    
    For i = 0 To m_Designers.Count - 1
        Set vcf = m_Designers.Item(i):
        If Not vcf Is Nothing Then
            s = s & "Designer=" & vcf.pfn.Value & vbCrLf
        End If
    Next
    
    'all files
    If Not m_Props.ResFile32 Is Nothing Then
        s = s & "ResFile32=" & m_Props.ResFile32.Value & vbCrLf
    End If
    s = s & "IconForm=" & m_Props.IconForm.Value & vbCrLf
    s = s & "Startup=" & m_Props.Startup.Value & vbCrLf
    If Not m_Props.HelpFile Is Nothing Then
        s = s & "HelpFile=" & m_Props.HelpFile.Value & vbCrLf
    End If
    s = s & m_Props.ToStr
    ToStr = s
End Function
