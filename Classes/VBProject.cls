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
Private m_iniRoot     As ConfigIniSection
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
'and all the other properties
Public Enum EVBProjectType
    Standard_Exe    '*.exe
    ActiveX_OleExe  '*.exe
    ActiveX_OleDll  '*.dll
    ActiveX_OleOcx  '*.ocx 'Control
End Enum
Private m_Type                   As EVBProjectType 'String       'Type      = Exe | OCX | DLL                       ' Projekteigenschaften->Allgemein->Projekttyp
Private m_ResFile32              As PathFileName 'ResFile32 = "Resources\MyRes.res"                 ' Only if res-file exists
Private m_IconForm               As Nullable 'As String       'IconForm  = "FMain"                               '
Private m_Startup                As Nullable 'As String       'Startup   = "Sub Main" | "FMain" | "Form1" | ...
Private m_HelpFile               As PathFileName 'HelpFile  = ""
Private m_Title                  As Nullable 'As String       'Title     = "PConfigIni"
Private m_ExeName32              As Nullable 'As String       'ExeName32        = "ConfigIni.exe"
Private m_Command32              As Nullable 'As String       'Command32        = ""
Private m_Name                   As Nullable 'As String       'Name             = "PConfigIni"
Private m_HelpContextID          As Nullable 'As String       'HelpContextID    = "0"
Private m_CompatibleMode         As Nullable 'As String       'CompatibleMode   = "0"
'Versionsnummern müssen im Bereich 0 bis 9999 sein!
'Private m_MajorVer               As Long         'MajorVer         = 22
'Private m_MinorVer               As Long         'MinorVer         = 12
'Private m_RevisionVer            As Long         'RevisionVer      = 10
Private m_Version                As Version
Private m_AutoIncrementVer       As Nullable 'As Boolean      'AutoIncrementVer = 0
Private m_ServerSupportFiles     As Nullable 'As Long         'ServerSupportFiles     = 0
Private m_VersionCompanyName     As Nullable 'As String       'VersionCompanyName     = "MBO-Ing.com"
Private m_VersionFileDescription As Nullable 'As String       'VersionFileDescription = "Classes ConfigIniDocument, ConfigIniSection, ConfigIniKeyValue"
Private m_VersionLegalCopyright  As Nullable 'As String       'VersionLegalCopyright  = "MBO-Ing.com"
Private m_VersionProductName     As Nullable 'As String       'VersionProductName     = "ConfigIni"
Private m_CompilationType        As Nullable 'As Long         'CompilationType        = 0
Private m_OptimizationType       As Nullable 'As Long         'OptimizationType       = 0
Private m_FavorPentiumProTm      As Nullable 'As Boolean      'FavorPentiumPro(tm)    = -1
Private m_CodeViewDebugInfo      As Nullable 'As Boolean      'CodeViewDebugInfo      = 0
Private m_NoAliasing             As Nullable 'As Boolean      'NoAliasing             = -1
Private m_BoundsCheck            As Nullable 'As Boolean      'BoundsCheck            = -1
Private m_OverflowCheck          As Nullable 'As Boolean      'OverflowCheck          = -1
Private m_FlPointCheck           As Nullable 'As Boolean      'FlPointCheck           = -1
Private m_FDIVCheck              As Nullable 'As Boolean      'FDIVCheck              = -1
Private m_UnroundedFP            As Nullable 'As Boolean      'UnroundedFP            = -1
Private m_StartMode              As Nullable 'As Boolean      'StartMode              = 0
Private m_Unattended             As Nullable 'As Boolean      'Unattended             = 0
Private m_Retained               As Nullable 'As Boolean      'Retained               = 0
Private m_ThreadPerObject        As Nullable 'As Long         'ThreadPerObject        = 0
Private m_MaxNumberOfThreads     As Nullable 'As Long         'MaxNumberOfThreads     = 1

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
    Set m_Version = MNew.Version(0, 0, 0, 0)
    Set m_IconForm = MNew.Nullable(EVbVarType.vbString) 'As String       'IconForm  = "FMain"                               '
    Set m_Startup = MNew.Nullable(EVbVarType.vbString)  'As String       'Startup   = "Sub Main" | "FMain" | "Form1" | ...
    'Set m_HelpFile               As PathFileName 'HelpFile  = ""
    Set m_Title = MNew.Nullable(EVbVarType.vbString)          'As String       'Title     = "PConfigIni"
    Set m_ExeName32 = MNew.Nullable(EVbVarType.vbString)      'As String       'ExeName32        = "ConfigIni.exe"
    Set m_Command32 = MNew.Nullable(EVbVarType.vbString)      'As String       'Command32        = ""
    Set m_Name = MNew.Nullable(EVbVarType.vbString)           'As String       'Name             = "PConfigIni"
    Set m_HelpContextID = MNew.Nullable(EVbVarType.vbString)  'As String       'HelpContextID    = "0"
    Set m_CompatibleMode = MNew.Nullable(EVbVarType.vbString) 'As String       'CompatibleMode   = "0"
'Versionsnummern müssen im Bereich 0 bis 9999 sein!
'Private m_MajorVer               As Long         'MajorVer         = 22
'Private m_MinorVer               As Long         'MinorVer         = 12
'Private m_RevisionVer            As Long         'RevisionVer      = 10
    Set m_Version = MNew.Version(1, 0)
    Set m_AutoIncrementVer = MNew.Nullable(EVbVarType.vbBoolean)  'As Boolean      'AutoIncrementVer = 0
    Set m_ServerSupportFiles = MNew.Nullable(EVbVarType.vbLong)   'As Long         'ServerSupportFiles     = 0
    Set m_VersionCompanyName = MNew.Nullable(EVbVarType.vbString) 'As String       'VersionCompanyName     = "MBO-Ing.com"
    Set m_VersionFileDescription = MNew.Nullable(EVbVarType.vbString) 'As String       'VersionFileDescription = "Classes ConfigIniDocument, ConfigIniSection, ConfigIniKeyValue"
    Set m_VersionLegalCopyright = MNew.Nullable(EVbVarType.vbString)  'As String       'VersionLegalCopyright  = "MBO-Ing.com"
    Set m_VersionProductName = MNew.Nullable(EVbVarType.vbString)     'As String       'VersionProductName     = "ConfigIni"
    Set m_CompilationType = MNew.Nullable(EVbVarType.vbLong)          'As Long         'CompilationType        = 0
    Set m_OptimizationType = MNew.Nullable(EVbVarType.vbLong)         'As Long         'OptimizationType       = 0
    Set m_FavorPentiumProTm = MNew.Nullable(EVbVarType.vbBoolean) 'As Boolean      'FavorPentiumPro(tm)    = -1
    Set m_CodeViewDebugInfo = MNew.Nullable(EVbVarType.vbBoolean) 'As Boolean      'CodeViewDebugInfo      = 0
    Set m_NoAliasing = MNew.Nullable(EVbVarType.vbBoolean)        'As Boolean      'NoAliasing             = -1
    Set m_BoundsCheck = MNew.Nullable(EVbVarType.vbBoolean)       'As Boolean      'BoundsCheck            = -1
    Set m_OverflowCheck = MNew.Nullable(EVbVarType.vbBoolean)     'As Boolean      'OverflowCheck          = -1
    Set m_FlPointCheck = MNew.Nullable(EVbVarType.vbBoolean)      'As Boolean      'FlPointCheck           = -1
    Set m_FDIVCheck = MNew.Nullable(EVbVarType.vbBoolean)         'As Boolean      'FDIVCheck              = -1
    Set m_UnroundedFP = MNew.Nullable(EVbVarType.vbBoolean)       'As Boolean      'UnroundedFP            = -1
    Set m_StartMode = MNew.Nullable(EVbVarType.vbBoolean)         'As Boolean      'StartMode              = 0
    Set m_Unattended = MNew.Nullable(EVbVarType.vbBoolean)        'As Boolean      'Unattended             = 0
    Set m_Retained = MNew.Nullable(EVbVarType.vbBoolean)          'As Boolean      'Retained               = 0
    Set m_ThreadPerObject = MNew.Nullable(EVbVarType.vbLong)      'As Long         'ThreadPerObject        = 0
    Set m_MaxNumberOfThreads = MNew.Nullable(EVbVarType.vbLong)   'As Long         'MaxNumberOfThreads     = 1
End Sub

Friend Sub New_(ini As ConfigIniDocument)
    Set m_IniFile = ini
    m_IniFile.Load
    Set m_iniRoot = m_IniFile.Root
    Ini_Parse
End Sub

Private Sub Ini_Parse()
    Dim Path As String: Path = m_IniFile.PFN.Path
    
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
    
    If m_iniRoot.Contains("Type") Then m_Type = EVBProjectType_Parse(m_iniRoot.KeyValue("Type").Value)  '      = Exe | OCX | DLL
    If m_iniRoot.Contains("ResFile32") Then Set m_ResFile32 = MNew.PathFileName(m_iniRoot.KeyValue("ResFile32").Value)
    If m_iniRoot.Contains("IconForm") Then m_IconForm.Value = m_iniRoot.KeyValue("IconForm").Value
    If m_iniRoot.Contains("Startup") Then m_Startup.Value = RemoveQuotes(m_iniRoot.KeyValue("Startup").Value) '   = "Sub Main" | "FMain" | "Form1" | ...
    If m_iniRoot.Contains("HelpFile") Then Set m_HelpFile = MNew.PathFileName(m_iniRoot.KeyValue("HelpFile").Value)
    If m_iniRoot.Contains("Title") Then m_Title.Value = m_iniRoot.KeyValue("Title").Value                '"PConfigIni"
    If m_iniRoot.Contains("ExeName32") Then m_ExeName32.Value = RemoveQuotes(m_iniRoot.KeyValue("ExeName32").Value)            ' "ConfigIni.exe"
    If m_iniRoot.Contains("Command32") Then m_Command32.Value = RemoveQuotes(m_iniRoot.KeyValue("Command32").Value) '        = ""
    If m_iniRoot.Contains("Name") Then m_Name.Value = RemoveQuotes(m_iniRoot.KeyValue("Name").Value)                   '= "PConfigIni"
    If m_iniRoot.Contains("HelpContextID") Then m_HelpContextID.Value = RemoveQuotes(m_iniRoot.KeyValue("HelpContextID").Value)        '    = "0"
    If m_iniRoot.Contains("CompatibleMode") Then m_CompatibleMode.Value = RemoveQuotes(m_iniRoot.KeyValue("CompatibleMode").Value)        '   = "0"
'Versionsnummern müssen im Bereich 0 bis 9999 sein!
    Dim mjv As Long, mnv As Long, rev As Long: mjv = 1
    If m_iniRoot.Contains("MajorVer") Then mjv = m_iniRoot.KeyValue("MajorVer").Value                               ' = 22
    If m_iniRoot.Contains("MinorVer") Then mnv = m_iniRoot.KeyValue("MinorVer").Value                               ' = 12
    If m_iniRoot.Contains("RevisionVer") Then rev = m_iniRoot.KeyValue("RevisionVer").Value                         ' = 10
    Set m_Version = MNew.Version(mjv, mnv, , rev)
    
    'If m_iniRoot.Contains("MajorVer") Then m_MajorVer = m_iniRoot.KeyValue("MajorVer").Value                               ' = 22
    'If m_iniRoot.Contains("MinorVer") Then m_MinorVer = m_iniRoot.KeyValue("MinorVer").Value                               ' = 12
    'If m_iniRoot.Contains("RevisionVer") Then m_RevisionVer = m_iniRoot.KeyValue("RevisionVer").Value                         ' = 10
    
    If m_iniRoot.Contains("AutoIncrementVer") Then m_AutoIncrementVer.Value = m_iniRoot.KeyValue("AutoIncrementVer").Value               ' = 0
    If m_iniRoot.Contains("ServerSupportFiles") Then m_ServerSupportFiles.Value = m_iniRoot.KeyValue("ServerSupportFiles").Value           ' = 0
    If m_iniRoot.Contains("VersionCompanyName") Then m_VersionCompanyName.Value = RemoveQuotes(m_iniRoot.KeyValue("VersionCompanyName").Value)           ' = "MBO-Ing.com"
    If m_iniRoot.Contains("VersionFileDescription") Then m_VersionFileDescription.Value = RemoveQuotes(m_iniRoot.KeyValue("VersionFileDescription").Value)   ' = "Classes ConfigIniDocument, ConfigIniSection, ConfigIniKeyValue"
    If m_iniRoot.Contains("VersionLegalCopyright") Then m_VersionLegalCopyright.Value = RemoveQuotes(m_iniRoot.KeyValue("VersionLegalCopyright").Value)     ' = "MBO-Ing.com"
    If m_iniRoot.Contains("VersionProductName") Then m_VersionProductName.Value = RemoveQuotes(m_iniRoot.KeyValue("VersionProductName").Value)           ' = "ConfigIni"
    If m_iniRoot.Contains("CompilationType") Then m_CompilationType.Value = RemoveQuotes(m_iniRoot.KeyValue("CompilationType").Value)                 ' = 0"
    If m_iniRoot.Contains("OptimizationType") Then m_OptimizationType.Value = RemoveQuotes(m_iniRoot.KeyValue("OptimizationType").Value)               ' = 0"
    If m_iniRoot.Contains("FavorPentiumPro") Then m_FavorPentiumProTm.Value = m_iniRoot.KeyValue("FavorPentiumPro(tm)").Value           ' = -1"
    If m_iniRoot.Contains("CodeViewDebugInfo") Then m_CodeViewDebugInfo.Value = m_iniRoot.KeyValue("CodeViewDebugInfo").Value             ' = 0"
    If m_iniRoot.Contains("NoAliasing") Then m_NoAliasing.Value = m_iniRoot.KeyValue("NoAliasing").Value                           ' = -1"
    If m_iniRoot.Contains("BoundsCheck") Then m_BoundsCheck.Value = m_iniRoot.KeyValue("BoundsCheck").Value                         ' = -1"
    If m_iniRoot.Contains("OverflowCheck") Then m_OverflowCheck.Value = m_iniRoot.KeyValue("OverflowCheck").Value                     ' = -1"
    If m_iniRoot.Contains("FlPointCheck") Then m_FlPointCheck.Value = m_iniRoot.KeyValue("FlPointCheck").Value                       ' = -1"
    If m_iniRoot.Contains("FDIVCheck") Then m_FDIVCheck.Value = m_iniRoot.KeyValue("FDIVCheck").Value                             ' = -1"
    If m_iniRoot.Contains("UnroundedFP") Then m_UnroundedFP.Value = m_iniRoot.KeyValue("UnroundedFP").Value                         ' = -1"
    If m_iniRoot.Contains("StartMode") Then m_StartMode.Value = m_iniRoot.KeyValue("StartMode").Value                             ' = 0"
    If m_iniRoot.Contains("Unattended") Then m_Unattended.Value = m_iniRoot.KeyValue("Unattended").Value                           ' = 0"
    If m_iniRoot.Contains("Retained") Then m_Retained.Value = m_iniRoot.KeyValue("Retained").Value                               ' = 0"
    If m_iniRoot.Contains("ThreadPerObject") Then m_ThreadPerObject.Value = m_iniRoot.KeyValue("ThreadPerObject").Value                 ' = 0"
    If m_iniRoot.Contains("MaxNumberOfThreads") Then m_MaxNumberOfThreads.Value = m_iniRoot.KeyValue("MaxNumberOfThreads").Value           ' = 1"
    Debug.Print "nam:" & Me.Name 'ToStr
End Sub

Private Sub GetFiltered(ByVal Filter As String, ToList As List, p As String)
    Dim cisf As ConfigIniSection: Set cisf = m_iniRoot.Filter(Filter)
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

Public Property Get PFN() As PathFileName:              Set PFN = m_IniFile.PFN:  End Property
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

Public Sub EVBProjectType_ToCBLB(CBLB As ComboBox)
    With CBLB
        .AddItem "Standard-EXE"          ' Type=Exe     ' Standarad-EXE
        .AddItem "ActiveX-EXE"           ' Type=OleExe  ' ActiveX-EXE
        .AddItem "ActiveX-DLL"           ' Type=OleDll  ' ActiveX-DLL
        .AddItem "ActiveX-Steuerelement" ' Type=OleOcx  ' ActiveX-Steuerelement
    End With
End Sub

Private Function EVBProjectType_Parse(ByVal s As String) As EVBProjectType
    Dim e As EVBProjectType
    Select Case UCase(s)
    Case "EXE":    e = EVBProjectType.Standard_Exe
    Case "OLEEXE": e = EVBProjectType.ActiveX_OleExe
    Case "OLEDLL": e = EVBProjectType.ActiveX_OleDll
    Case "OLEOCX": e = EVBProjectType.ActiveX_OleOcx
    End Select
    EVBProjectType_Parse = e
End Function

Private Function EVBProjectType_ToStr(e As EVBProjectType) As String
    Dim s As String
    Select Case e
    Case EVBProjectType.Standard_Exe:   s = "Exe"
    Case EVBProjectType.ActiveX_OleExe: s = "OleExe"
    Case EVBProjectType.ActiveX_OleDll: s = "OleDll"
    Case EVBProjectType.ActiveX_OleOcx: s = "OleOcx"
    End Select
    EVBProjectType_ToStr = s
End Function

Public Property Get ProjectType() As String:          ProjectType = EVBProjectType_ToStr(m_Type):          End Property
Public Property Get VBProjectType() As EVBProjectType:           VBProjectType = m_Type:                   End Property
Public Property Let VBProjectType(ByVal Value As EVBProjectType):       m_Type = Value:                    End Property
Public Property Get ResFile32() As PathFileName:                 Set ResFile32 = m_ResFile32:              End Property
Public Property Get IconForm() As String:                             IconForm = m_IconForm.Value:         End Property
Public Property Get Startup() As String:                               Startup = m_Startup.Value:                End Property
Public Property Get HelpFile() As PathFileName:                   Set HelpFile = m_HelpFile:               End Property
Public Property Get Title() As String:                                   Title = m_Title.Value:                  End Property
Public Property Get ExeName32() As String:                           ExeName32 = m_ExeName32.Value:              End Property
Public Property Get Command32() As String:                           Command32 = m_Command32.Value:              End Property
Public Property Get Name() As String:                                     Name = m_Name.Value:                   End Property
Public Property Get HelpContextID() As String:                   HelpContextID = m_HelpContextID.Value:          End Property
Public Property Get CompatibleMode() As String:                 CompatibleMode = m_CompatibleMode.Value:         End Property

Public Property Get MajorVer() As Long:                               MajorVer = m_Version.Major:          End Property
Public Property Get MinorVer() As Long:                               MinorVer = m_Version.Minor:          End Property
Public Property Get RevisionVer() As Long:                         RevisionVer = m_Version.Revision:       End Property

'Public Property Get MajorVer() As Long:                               MajorVer = m_MajorVer:               End Property
'Public Property Get MinorVer() As Long:                               MinorVer = m_MinorVer:               End Property
'Public Property Get RevisionVer() As Long:                         RevisionVer = m_RevisionVer:            End Property
Public Property Get AutoIncrementVer() As Long:               AutoIncrementVer = m_AutoIncrementVer.Value:       End Property
Public Property Get ServerSupportFiles() As Long:           ServerSupportFiles = m_ServerSupportFiles.Value:     End Property
Public Property Get VersionCompanyName() As String:         VersionCompanyName = m_VersionCompanyName.Value:     End Property
Public Property Get VersionFileDescription() As String: VersionFileDescription = m_VersionFileDescription.Value: End Property
Public Property Get VersionLegalCopyright() As String:   VersionLegalCopyright = m_VersionLegalCopyright.Value:  End Property
Public Property Get VersionProductName() As String:         VersionProductName = m_VersionProductName.Value:     End Property
Public Property Get CompilationType() As Long:                 CompilationType = m_CompilationType.Value:        End Property
Public Property Get OptimizationType() As Long:               OptimizationType = m_OptimizationType.Value:       End Property
Public Property Get FavorPentiumProTm() As Boolean:          FavorPentiumProTm = m_FavorPentiumProTm.Value:      End Property
Public Property Get CodeViewDebugInfo() As Boolean:          CodeViewDebugInfo = m_CodeViewDebugInfo.Value:      End Property
Public Property Get NoAliasing() As Boolean:                        NoAliasing = m_NoAliasing.Value:             End Property
Public Property Get BoundsCheck() As Boolean:                      BoundsCheck = m_BoundsCheck.Value:            End Property
Public Property Get OverflowCheck() As Boolean:                  OverflowCheck = m_OverflowCheck.Value:          End Property
Public Property Get FlPointCheck() As Boolean:                    FlPointCheck = m_FlPointCheck.Value:           End Property
Public Property Get FDIVCheck() As Boolean:                          FDIVCheck = m_FDIVCheck.Value:              End Property
Public Property Get UnroundedFP() As Boolean:                      UnroundedFP = m_UnroundedFP.Value:            End Property
Public Property Get StartMode() As Boolean:                          StartMode = m_StartMode.Value:              End Property
Public Property Get Unattended() As Boolean:                        Unattended = m_Unattended.Value:             End Property
Public Property Get Retained() As Boolean:                            Retained = m_Retained.Value:               End Property
Public Property Get ThreadPerObject() As Long:                 ThreadPerObject = m_ThreadPerObject.Value:        End Property
Public Property Get MaxNumberOfThreads() As Long:           MaxNumberOfThreads = m_MaxNumberOfThreads.Value:     End Property

Public Function ToStr() As String
    Dim s As String
    s = s & "Type=" & EVBProjectType_ToStr(m_Type) & vbCrLf
    Dim i As Long
    Dim vcf As VBCodeFile
    For i = 0 To m_References.Count - 1
        Set vcf = m_References.Item(i):
        If Not vcf Is Nothing Then
            s = s & "Reference=" & vcf.Name & vbCrLf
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
            s = s & "Form=" & vcf.PFN.Value & vbCrLf
        End If
    Next
    For i = 0 To m_Modules.Count - 1
        Set vcf = m_Modules.Item(i):
        If Not vcf Is Nothing Then
            s = s & "Module=" & vcf.PFN.Value & vbCrLf
        End If
    Next
    For i = 0 To m_Classes.Count - 1
        Set vcf = m_Classes.Item(i):
        If Not vcf Is Nothing Then
            s = s & "Class=" & vcf.PFN.Value & vbCrLf
        End If
    Next
    For i = 0 To m_UserCtrls.Count - 1
        Set vcf = m_UserCtrls.Item(i):
        If Not vcf Is Nothing Then
            s = s & "UserControl=" & vcf.PFN.Value & vbCrLf
        End If
    Next
    
    For i = 0 To m_PropPages.Count - 1
        Set vcf = m_PropPages.Item(i):
        If Not vcf Is Nothing Then
            s = s & "PropertyPage=" & vcf.PFN.Value & vbCrLf
        End If
    Next
    
    For i = 0 To m_UserDocs.Count - 1
        Set vcf = m_UserDocs.Item(i):
        If Not vcf Is Nothing Then
            s = s & "UserDocument=" & vcf.PFN.Value & vbCrLf
        End If
    Next
    
    For i = 0 To m_WebClasses.Count - 1
        Set vcf = m_WebClasses.Item(i):
        If Not vcf Is Nothing Then
            s = s & "WebClass=" & vcf.PFN.Value & vbCrLf
        End If
    Next
    
    For i = 0 To m_DataReports.Count - 1
        Set vcf = m_DataReports.Item(i):
        If Not vcf Is Nothing Then
            s = s & "DataReport=" & vcf.PFN.Value & vbCrLf
        End If
    Next
    
    For i = 0 To m_DHtmlPages.Count - 1
        Set vcf = m_DHtmlPages.Item(i):
        If Not vcf Is Nothing Then
            s = s & "DHtmlPage=" & vcf.PFN.Value & vbCrLf
        End If
    Next
    
    For i = 0 To m_Designers.Count - 1
        Set vcf = m_Designers.Item(i):
        If Not vcf Is Nothing Then
            s = s & "Designer=" & vcf.PFN.Value & vbCrLf
        End If
    Next
    
    'all files
    If Not Me.ResFile32 Is Nothing Then
        s = s & "ResFile32=" & Me.ResFile32.Value & vbCrLf
    End If
    s = s & "IconForm=" & Me.IconForm & vbCrLf
    s = s & "Startup=" & Me.Startup & vbCrLf
    If Not Me.HelpFile Is Nothing Then
        s = s & "HelpFile=" & Me.HelpFile.Value & vbCrLf
    End If
    s = s & "Title=" & Me.Title & vbCrLf
    s = s & "ExeName32=" & MString.AddQuotesIfNot(Me.ExeName32) & vbCrLf
    s = s & "Command32=" & MString.AddQuotesIfNot(Me.Command32) & vbCrLf
    s = s & "Name=" & MString.AddQuotesIfNot(Me.Name) & vbCrLf
    s = s & "HelpContextID=" & MString.AddQuotesIfNot(Me.HelpContextID) & vbCrLf
    s = s & "CompatibleMode=" & MString.AddQuotesIfNot(Me.CompatibleMode) & vbCrLf
    s = s & "MajorVer=" & m_Version.Major & vbCrLf 'Me.MajorVer & vbCrLf
    s = s & "MinorVer=" & m_Version.Minor & vbCrLf 'Me.MinorVer & vbCrLf
    s = s & "RevisionVer=" & m_Version.Revision & vbCrLf 'Me.RevisionVer & vbCrLf
    s = s & "AutoIncrementVer=" & Me.AutoIncrementVer & vbCrLf
    s = s & "ServerSupportFiles=" & Me.ServerSupportFiles & vbCrLf
    s = s & "VersionCompanyName=" & MString.AddQuotesIfNot(Me.VersionCompanyName) & vbCrLf
    s = s & "VersionFileDescription=" & MString.AddQuotesIfNot(Me.VersionFileDescription) & vbCrLf
    s = s & "VersionLegalCopyright=" & MString.AddQuotesIfNot(Me.VersionLegalCopyright) & vbCrLf
    s = s & "VersionProductName=" & MString.AddQuotesIfNot(Me.VersionProductName) & vbCrLf
    s = s & "CompilationType=" & Me.CompilationType & vbCrLf
    s = s & "OptimizationType=" & Me.OptimizationType & vbCrLf
    s = s & "FavorPentiumPro(Tm)=" & Me.FavorPentiumProTm & vbCrLf
    s = s & "CodeViewDebugInfo=" & Me.CodeViewDebugInfo & vbCrLf
    s = s & "NoAliasing=" & Me.NoAliasing & vbCrLf
    s = s & "BoundsCheck=" & Me.BoundsCheck & vbCrLf
    s = s & "OverflowCheck=" & Me.OverflowCheck & vbCrLf
    s = s & "FlPointCheck=" & Me.FlPointCheck & vbCrLf
    s = s & "FDIVCheck=" & Me.FDIVCheck & vbCrLf
    s = s & "UnroundedFP=" & Me.UnroundedFP & vbCrLf
    s = s & "StartMode=" & Me.StartMode & vbCrLf
    s = s & "Unattended=" & Me.Unattended & vbCrLf
    s = s & "Retained=" & Me.Retained & vbCrLf
    s = s & "ThreadPerObject=" & Me.ThreadPerObject & vbCrLf
    s = s & "MaxNumberOfThreads=" & Me.MaxNumberOfThreads & vbCrLf
    ToStr = s
End Function
