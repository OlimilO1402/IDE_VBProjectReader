VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VBPrjGroup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'e.g.:
'VBGROUP 5.0
'StartupProject=Vbp01\Projekt1.vbp
'Project=Vbp02\Projekt2.vbp
'Project=Vbp03\Projekt3.vbp
'Project=Vbp04\Projekt4.vbp
'Project=Vbp05\DHTMLProject.vbp
Private m_Name    As String
Private m_IniFile As ConfigIniDocument
Private m_IniRoot As ConfigIniSection
'a vb-project-group (*.vbg) has a list of vb-projects
Private m_StartupPrj As VBProject
Private m_VBProjects As List 'Of VBProject

Private Sub Class_Initialize()
    Set m_VBProjects = MNew.List(EDataType.vbObject) ', , True) 'Of VBProject
End Sub

Friend Sub New_(ini As ConfigIniDocument)
    If Not ini.pfn.Exists Then
        MsgBox "File not found:" & vbCrLf & m_IniFile.pfn.Value
        Exit Sub
    End If
    Set m_IniFile = ini
    m_Name = m_IniFile.pfn.FileNameOnly
    If Not m_IniFile.IsLoaded Then m_IniFile.Load
    Set m_IniRoot = m_IniFile.Root
    Ini_Parse
End Sub

Friend Sub NewN(Name As String)
    m_Name = Name
End Sub

Private Sub Ini_Parse()
    
    Dim kv As ConfigIniKeyValue
    Dim s As String
    Dim pfn As PathFileName
    
    Dim startupprojects As ConfigIniSection: Set startupprojects = m_IniRoot.Filter("StartupProject")
    'Set sec = m_iniRoot.Filter("StartupProject")
    Dim u As Long: u = startupprojects.KeyValues.Count - 1
    'If startupprojects.CountEntries > 0 Then
    If 0 <= u Then
        Dim cikv As ConfigIniKeyValue: Set cikv = startupprojects.KeyValues.First
        If cikv.Name = "StartupProject" Then
            s = cikv.Value: Set pfn = MNew.PathFileName(m_IniFile.pfn.Path & "\" & s)
            Set m_StartupPrj = MNew.VBProject(MNew.ConfigIniDocument(pfn))
        End If
    End If
    
    Dim Sec As ConfigIniSection
    Dim vbp As VBProject
    Set Sec = m_IniRoot.Filter("Project")
    Dim i As Long: u = Sec.KeyValues.Count - 1
    For i = 0 To u
        Set kv = Sec.KeyValues.Item(i)
        s = kv.Value: Set pfn = MNew.PathFileName(m_IniFile.pfn.Path & "\" & s)
        Set vbp = MNew.VBProject(MNew.ConfigIniDocument(pfn))
        m_VBProjects.Add vbp
    Next
    
End Sub

Public Property Get Name() As String
    Name = m_Name 'IniFile.PFN.FileNameOnly
End Property

Public Property Get StartupProject() As VBProject
    Set StartupProject = m_StartupPrj
End Property
Public Property Set StartupProject(ByVal Value As VBProject)
    Set m_StartupPrj = Value
End Property

Public Property Get VBProjects() As List 'Of VBProject
    Set VBProjects = m_VBProjects
End Property
