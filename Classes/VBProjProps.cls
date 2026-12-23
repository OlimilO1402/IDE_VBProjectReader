VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VBProjProps"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'and all the other properties
Private m_IniFile As ConfigIniDocument
Private m_IniRoot As ConfigIniSection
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
    Set m_Version = MNew.Version(0, 0)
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
    Set m_IniRoot = m_IniFile.Root
    Ini_Parse
End Sub

Friend Sub NewC(other As VBProjProps)
    With other
        m_Type = .ProjectType
        Set m_ResFile32 = .ResFile32.Clone
        Set m_IconForm = .IconForm.Clone
        Set m_Version = .Version.Clone
        Set m_Startup = .Startup.Clone
        Set m_Title = .Title.Clone
        Set m_ExeName32 = .ExeName32.Clone
        Set m_Command32 = .Command32.Clone
        Set m_Name = .Name.Clone
        Set m_HelpContextID = .HelpContextID.Clone
        Set m_CompatibleMode = .CompatibleMode.Clone
        Set m_Version = .Version.Clone
        Set m_AutoIncrementVer = .AutoIncrementVer.Clone
        Set m_ServerSupportFiles = .ServerSupportFiles.Clone
        Set m_VersionCompanyName = .VersionCompanyName.Clone
        Set m_VersionFileDescription = .VersionFileDescription.Clone
        Set m_VersionLegalCopyright = .VersionLegalCopyright.Clone
        Set m_VersionProductName = .VersionProductName.Clone
        Set m_CompilationType = .CompilationType.Clone
        Set m_OptimizationType = .OptimizationType.Clone
        Set m_FavorPentiumProTm = .FavorPentiumProTm.Clone
        Set m_CodeViewDebugInfo = CodeViewDebugInfo.Clone
        Set m_NoAliasing = .NoAliasing.Clone
        Set m_BoundsCheck = .BoundsCheck.Clone
        Set m_OverflowCheck = .OverflowCheck.Clone
        Set m_FlPointCheck = .FlPointCheck.Clone
        Set m_FDIVCheck = .FDIVCheck.Clone
        Set m_UnroundedFP = .UnroundedFP.Clone
        Set m_StartMode = .StartMode.Clone
        Set m_Unattended = .Unattended.Clone
        Set m_Retained = .Retained.Clone
        Set m_ThreadPerObject = ThreadPerObject.Clone
        Set m_MaxNumberOfThreads = MaxNumberOfThreads.Clone
    End With
End Sub

Public Function Clone() As VBProjProps
    Set Clone = New VBProjProps
    Clone.NewC Me
End Function

Private Sub Ini_Parse()
    If m_IniRoot.Contains("Type") Then m_Type = EVBProjectType_Parse(m_IniRoot.KeyValue("Type").Value)  '      = Exe | OCX | DLL
    If m_IniRoot.Contains("ResFile32") Then Set m_ResFile32 = MNew.PathFileName(m_IniRoot.KeyValue("ResFile32").Value)
    If m_IniRoot.Contains("IconForm") Then m_IconForm.Value = m_IniRoot.KeyValue("IconForm").Value
    If m_IniRoot.Contains("Startup") Then m_Startup.Value = RemoveQuotes(m_IniRoot.KeyValue("Startup").Value) '   = "Sub Main" | "FMain" | "Form1" | ...
    If m_IniRoot.Contains("HelpFile") Then Set m_HelpFile = MNew.PathFileName(m_IniRoot.KeyValue("HelpFile").Value)
    If m_IniRoot.Contains("Title") Then m_Title.Value = m_IniRoot.KeyValue("Title").Value                '"PConfigIni"
    If m_IniRoot.Contains("ExeName32") Then m_ExeName32.Value = RemoveQuotes(m_IniRoot.KeyValue("ExeName32").Value)            ' "ConfigIni.exe"
    If m_IniRoot.Contains("Command32") Then m_Command32.Value = RemoveQuotes(m_IniRoot.KeyValue("Command32").Value) '        = ""
    If m_IniRoot.Contains("Name") Then m_Name.Value = RemoveQuotes(m_IniRoot.KeyValue("Name").Value)                   '= "PConfigIni"
    If m_IniRoot.Contains("HelpContextID") Then m_HelpContextID.Value = RemoveQuotes(m_IniRoot.KeyValue("HelpContextID").Value)        '    = "0"
    If m_IniRoot.Contains("CompatibleMode") Then m_CompatibleMode.Value = RemoveQuotes(m_IniRoot.KeyValue("CompatibleMode").Value)        '   = "0"
'Versionsnummern müssen im Bereich 0 bis 9999 sein!
    Dim mjv As Long, mnv As Long, rev As Long: mjv = 1
    If m_IniRoot.Contains("MajorVer") Then mjv = m_IniRoot.KeyValue("MajorVer").Value                               ' = 22
    If m_IniRoot.Contains("MinorVer") Then mnv = m_IniRoot.KeyValue("MinorVer").Value                               ' = 12
    If m_IniRoot.Contains("RevisionVer") Then rev = m_IniRoot.KeyValue("RevisionVer").Value                         ' = 10
    Set m_Version = MNew.Version(mjv, mnv, , rev)
    
    'If m_iniRoot.Contains("MajorVer") Then m_MajorVer = m_iniRoot.KeyValue("MajorVer").Value                               ' = 22
    'If m_iniRoot.Contains("MinorVer") Then m_MinorVer = m_iniRoot.KeyValue("MinorVer").Value                               ' = 12
    'If m_iniRoot.Contains("RevisionVer") Then m_RevisionVer = m_iniRoot.KeyValue("RevisionVer").Value                         ' = 10
    
    If m_IniRoot.Contains("AutoIncrementVer") Then m_AutoIncrementVer.Value = m_IniRoot.KeyValue("AutoIncrementVer").Value               ' = 0
    If m_IniRoot.Contains("ServerSupportFiles") Then m_ServerSupportFiles.Value = m_IniRoot.KeyValue("ServerSupportFiles").Value           ' = 0
    If m_IniRoot.Contains("VersionCompanyName") Then m_VersionCompanyName.Value = RemoveQuotes(m_IniRoot.KeyValue("VersionCompanyName").Value)           ' = "MBO-Ing.com"
    If m_IniRoot.Contains("VersionFileDescription") Then m_VersionFileDescription.Value = RemoveQuotes(m_IniRoot.KeyValue("VersionFileDescription").Value)   ' = "Classes ConfigIniDocument, ConfigIniSection, ConfigIniKeyValue"
    If m_IniRoot.Contains("VersionLegalCopyright") Then m_VersionLegalCopyright.Value = RemoveQuotes(m_IniRoot.KeyValue("VersionLegalCopyright").Value)     ' = "MBO-Ing.com"
    If m_IniRoot.Contains("VersionProductName") Then m_VersionProductName.Value = RemoveQuotes(m_IniRoot.KeyValue("VersionProductName").Value)           ' = "ConfigIni"
    If m_IniRoot.Contains("CompilationType") Then m_CompilationType.Value = RemoveQuotes(m_IniRoot.KeyValue("CompilationType").Value)                 ' = 0"
    If m_IniRoot.Contains("OptimizationType") Then m_OptimizationType.Value = RemoveQuotes(m_IniRoot.KeyValue("OptimizationType").Value)               ' = 0"
    If m_IniRoot.Contains("FavorPentiumPro") Then m_FavorPentiumProTm.Value = m_IniRoot.KeyValue("FavorPentiumPro(tm)").Value           ' = -1"
    If m_IniRoot.Contains("CodeViewDebugInfo") Then m_CodeViewDebugInfo.Value = m_IniRoot.KeyValue("CodeViewDebugInfo").Value             ' = 0"
    If m_IniRoot.Contains("NoAliasing") Then m_NoAliasing.Value = m_IniRoot.KeyValue("NoAliasing").Value                           ' = -1"
    If m_IniRoot.Contains("BoundsCheck") Then m_BoundsCheck.Value = m_IniRoot.KeyValue("BoundsCheck").Value                         ' = -1"
    If m_IniRoot.Contains("OverflowCheck") Then m_OverflowCheck.Value = m_IniRoot.KeyValue("OverflowCheck").Value                     ' = -1"
    If m_IniRoot.Contains("FlPointCheck") Then m_FlPointCheck.Value = m_IniRoot.KeyValue("FlPointCheck").Value                       ' = -1"
    If m_IniRoot.Contains("FDIVCheck") Then m_FDIVCheck.Value = m_IniRoot.KeyValue("FDIVCheck").Value                             ' = -1"
    If m_IniRoot.Contains("UnroundedFP") Then m_UnroundedFP.Value = m_IniRoot.KeyValue("UnroundedFP").Value                         ' = -1"
    If m_IniRoot.Contains("StartMode") Then m_StartMode.Value = m_IniRoot.KeyValue("StartMode").Value                             ' = 0"
    If m_IniRoot.Contains("Unattended") Then m_Unattended.Value = m_IniRoot.KeyValue("Unattended").Value                           ' = 0"
    If m_IniRoot.Contains("Retained") Then m_Retained.Value = m_IniRoot.KeyValue("Retained").Value                               ' = 0"
    If m_IniRoot.Contains("ThreadPerObject") Then m_ThreadPerObject.Value = m_IniRoot.KeyValue("ThreadPerObject").Value                 ' = 0"
    If m_IniRoot.Contains("MaxNumberOfThreads") Then m_MaxNumberOfThreads.Value = m_IniRoot.KeyValue("MaxNumberOfThreads").Value           ' = 1"
    Debug.Print "nam:" & Me.Name 'ToStrEnd Sub
End Sub

Public Property Get ProjectType() As String:                             ProjectType = EVBProjectType_ToStr(m_Type): End Property
Public Property Get VBProjectType() As EVBProjectType:                 VBProjectType = m_Type:                   End Property
Public Property Let VBProjectType(ByVal Value As EVBProjectType):             m_Type = Value:                    End Property
Public Property Get ResFile32() As PathFileName:                       Set ResFile32 = m_ResFile32:              End Property
Public Property Get IconForm() As Nullable:                             Set IconForm = m_IconForm:               End Property
Public Property Get Startup() As Nullable:                               Set Startup = m_Startup:                End Property
Public Property Get HelpFile() As PathFileName:                         Set HelpFile = m_HelpFile:               End Property
Public Property Get Title() As Nullable:                                   Set Title = m_Title:                  End Property
Public Property Get ExeName32() As Nullable:                           Set ExeName32 = m_ExeName32:              End Property
Public Property Get Command32() As Nullable:                           Set Command32 = m_Command32:              End Property
Public Property Get Name() As Nullable:                                     Set Name = m_Name:                   End Property
Public Property Get HelpContextID() As Nullable:                   Set HelpContextID = m_HelpContextID:          End Property
Public Property Get CompatibleMode() As Nullable:                 Set CompatibleMode = m_CompatibleMode:         End Property
Public Property Get Version() As Version:                                Set Version = m_Version:                End Property
Public Property Get AutoIncrementVer() As Nullable:             Set AutoIncrementVer = m_AutoIncrementVer:       End Property
Public Property Get ServerSupportFiles() As Nullable:         Set ServerSupportFiles = m_ServerSupportFiles:     End Property
Public Property Get VersionCompanyName() As Nullable:         Set VersionCompanyName = m_VersionCompanyName:     End Property
Public Property Get VersionFileDescription() As Nullable: Set VersionFileDescription = m_VersionFileDescription: End Property
Public Property Get VersionLegalCopyright() As Nullable:   Set VersionLegalCopyright = m_VersionLegalCopyright:  End Property
Public Property Get VersionProductName() As Nullable:         Set VersionProductName = m_VersionProductName:     End Property
Public Property Get CompilationType() As Nullable:               Set CompilationType = m_CompilationType:        End Property
Public Property Get OptimizationType() As Nullable:             Set OptimizationType = m_OptimizationType:       End Property
Public Property Get FavorPentiumProTm() As Nullable:           Set FavorPentiumProTm = m_FavorPentiumProTm:      End Property
Public Property Get CodeViewDebugInfo() As Nullable:           Set CodeViewDebugInfo = m_CodeViewDebugInfo:      End Property
Public Property Get NoAliasing() As Nullable:                         Set NoAliasing = m_NoAliasing:             End Property
Public Property Get BoundsCheck() As Nullable:                       Set BoundsCheck = m_BoundsCheck:            End Property
Public Property Get OverflowCheck() As Nullable:                   Set OverflowCheck = m_OverflowCheck:          End Property
Public Property Get FlPointCheck() As Nullable:                     Set FlPointCheck = m_FlPointCheck:           End Property
Public Property Get FDIVCheck() As Nullable:                           Set FDIVCheck = m_FDIVCheck:              End Property
Public Property Get UnroundedFP() As Nullable:                       Set UnroundedFP = m_UnroundedFP:            End Property
Public Property Get StartMode() As Nullable:                           Set StartMode = m_StartMode:              End Property
Public Property Get Unattended() As Nullable:                         Set Unattended = m_Unattended:             End Property
Public Property Get Retained() As Nullable:                             Set Retained = m_Retained:               End Property
Public Property Get ThreadPerObject() As Nullable:               Set ThreadPerObject = m_ThreadPerObject:        End Property
Public Property Get MaxNumberOfThreads() As Nullable:         Set MaxNumberOfThreads = m_MaxNumberOfThreads:     End Property

'Public Property Get ProjectType() As String:          ProjectType = EVBProjectType_ToStr(m_Type):                End Property
'Public Property Get VBProjectType() As EVBProjectType:           VBProjectType = m_Type:                         End Property
'Public Property Let VBProjectType(ByVal Value As EVBProjectType):       m_Type = Value:                          End Property
'Public Property Get ResFile32() As PathFileName:                 Set ResFile32 = m_ResFile32:                    End Property
'Public Property Get IconForm() As String:                             IconForm = m_IconForm.Value:               End Property
'Public Property Get Startup() As String:                               Startup = m_Startup.Value:                End Property
'Public Property Get HelpFile() As PathFileName:                   Set HelpFile = m_HelpFile:                     End Property
'Public Property Get Title() As String:                                   Title = m_Title.Value:                  End Property
'Public Property Get ExeName32() As String:                           ExeName32 = m_ExeName32.Value:              End Property
'Public Property Get Command32() As String:                           Command32 = m_Command32.Value:              End Property
'Public Property Get Name() As String:                                     Name = m_Name.Value:                   End Property
'Public Property Get HelpContextID() As String:                   HelpContextID = m_HelpContextID.Value:          End Property
'Public Property Get CompatibleMode() As String:                 CompatibleMode = m_CompatibleMode.Value:         End Property
'Public Property Get Version() As Version:                          Set Version = m_Ver:                          End Property
'Public Property Get AutoIncrementVer() As Long:               AutoIncrementVer = m_AutoIncrementVer.Value:       End Property
'Public Property Get ServerSupportFiles() As Long:           ServerSupportFiles = m_ServerSupportFiles.Value:     End Property
'Public Property Get VersionCompanyName() As String:         VersionCompanyName = m_VersionCompanyName.Value:     End Property
'Public Property Get VersionFileDescription() As String: VersionFileDescription = m_VersionFileDescription.Value: End Property
'Public Property Get VersionLegalCopyright() As String:   VersionLegalCopyright = m_VersionLegalCopyright.Value:  End Property
'Public Property Get VersionProductName() As String:         VersionProductName = m_VersionProductName.Value:     End Property
'Public Property Get CompilationType() As Long:                 CompilationType = m_CompilationType.Value:        End Property
'Public Property Get OptimizationType() As Long:               OptimizationType = m_OptimizationType.Value:       End Property
'Public Property Get FavorPentiumProTm() As Boolean:          FavorPentiumProTm = m_FavorPentiumProTm.Value:      End Property
'Public Property Get CodeViewDebugInfo() As Boolean:          CodeViewDebugInfo = m_CodeViewDebugInfo.Value:      End Property
'Public Property Get NoAliasing() As Boolean:                        NoAliasing = m_NoAliasing.Value:             End Property
'Public Property Get BoundsCheck() As Boolean:                      BoundsCheck = m_BoundsCheck.Value:            End Property
'Public Property Get OverflowCheck() As Boolean:                  OverflowCheck = m_OverflowCheck.Value:          End Property
'Public Property Get FlPointCheck() As Boolean:                    FlPointCheck = m_FlPointCheck.Value:           End Property
'Public Property Get FDIVCheck() As Boolean:                          FDIVCheck = m_FDIVCheck.Value:              End Property
'Public Property Get UnroundedFP() As Boolean:                      UnroundedFP = m_UnroundedFP.Value:            End Property
'Public Property Get StartMode() As Boolean:                          StartMode = m_StartMode.Value:              End Property
'Public Property Get Unattended() As Boolean:                        Unattended = m_Unattended.Value:             End Property
'Public Property Get Retained() As Boolean:                            Retained = m_Retained.Value:               End Property
'Public Property Get ThreadPerObject() As Long:                 ThreadPerObject = m_ThreadPerObject.Value:        End Property
'Public Property Get MaxNumberOfThreads() As Long:           MaxNumberOfThreads = m_MaxNumberOfThreads.Value:     End Property
Public Function ToStr() As String
    Dim s As String
    If m_Title.HasValue Then s = s & "Title=" & Me.Title & vbCrLf
    If m_ExeName32.HasValue Then s = s & "ExeName32=" & MString.AddQuotesIfNot(Me.ExeName32) & vbCrLf
    If m_Command32.HasValue Then s = s & "Command32=" & MString.AddQuotesIfNot(Me.Command32) & vbCrLf
    If m_Name.HasValue Then s = s & "Name=" & MString.AddQuotesIfNot(Me.Name) & vbCrLf
    If m_HelpContextID.HasValue Then s = s & "HelpContextID=" & MString.AddQuotesIfNot(Me.HelpContextID) & vbCrLf
    If m_CompatibleMode.HasValue Then s = s & "CompatibleMode=" & MString.AddQuotesIfNot(Me.CompatibleMode) & vbCrLf
    s = s & "MajorVer=" & m_Version.Major & vbCrLf
    s = s & "MinorVer=" & m_Version.Minor & vbCrLf
    s = s & "Revision=" & m_Version.Revision & vbCrLf
    'If m_ExeName32.HasValue Then s = s & "MinorVer=" & m_Version.Minor & vbCrLf 'Me.MinorVer & vbCrLf
    'If m_ExeName32.HasValue Then s = s & "RevisionVer=" & m_Version.Revision & vbCrLf 'Me.RevisionVer & vbCrLf
    If AutoIncrementVer.HasValue Then s = s & "AutoIncrementVer=" & Me.AutoIncrementVer & vbCrLf
    If m_ServerSupportFiles.HasValue Then s = s & "ServerSupportFiles=" & Me.ServerSupportFiles & vbCrLf
    If m_VersionCompanyName.HasValue Then s = s & "VersionCompanyName=" & MString.AddQuotesIfNot(Me.VersionCompanyName) & vbCrLf
    If m_ExeName32.HasValue Then s = s & "VersionFileDescription=" & MString.AddQuotesIfNot(Me.VersionFileDescription) & vbCrLf
    If m_ExeName32.HasValue Then s = s & "VersionLegalCopyright=" & MString.AddQuotesIfNot(Me.VersionLegalCopyright) & vbCrLf
    If m_ExeName32.HasValue Then s = s & "VersionProductName=" & MString.AddQuotesIfNot(Me.VersionProductName) & vbCrLf
    If m_ExeName32.HasValue Then s = s & "CompilationType=" & Me.CompilationType & vbCrLf
    If m_ExeName32.HasValue Then s = s & "OptimizationType=" & Me.OptimizationType & vbCrLf
    If m_ExeName32.HasValue Then s = s & "FavorPentiumPro(Tm)=" & Me.FavorPentiumProTm & vbCrLf
    If m_ExeName32.HasValue Then s = s & "CodeViewDebugInfo=" & Me.CodeViewDebugInfo & vbCrLf
    If m_ExeName32.HasValue Then s = s & "NoAliasing=" & Me.NoAliasing & vbCrLf
    If m_ExeName32.HasValue Then s = s & "BoundsCheck=" & Me.BoundsCheck & vbCrLf
    If m_ExeName32.HasValue Then s = s & "OverflowCheck=" & Me.OverflowCheck & vbCrLf
    If m_ExeName32.HasValue Then s = s & "FlPointCheck=" & Me.FlPointCheck & vbCrLf
    If m_ExeName32.HasValue Then s = s & "FDIVCheck=" & Me.FDIVCheck & vbCrLf
    If m_ExeName32.HasValue Then s = s & "UnroundedFP=" & Me.UnroundedFP & vbCrLf
    If m_ExeName32.HasValue Then s = s & "StartMode=" & Me.StartMode & vbCrLf
    If m_ExeName32.HasValue Then s = s & "Unattended=" & Me.Unattended & vbCrLf
    If m_ExeName32.HasValue Then s = s & "Retained=" & Me.Retained & vbCrLf
    If m_ExeName32.HasValue Then s = s & "ThreadPerObject=" & Me.ThreadPerObject & vbCrLf
    If m_MaxNumberOfThreads.HasValue Then s = s & "MaxNumberOfThreads=" & Me.MaxNumberOfThreads & vbCrLf
End Function

