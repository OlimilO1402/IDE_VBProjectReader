Attribute VB_Name = "MVBProject"
Option Explicit

Public Enum EVBProjectType
    Standard_Exe    '*.exe
    ActiveX_OleExe  '*.exe
    ActiveX_OleDll  '*.dll
    ActiveX_OleOcx  '*.ocx 'Control
End Enum

Public Sub EVBProjectType_ToCBLB(CBLB)
    With CBLB
        'select language
        'case .isgerman
            .AddItem "Standard-EXE"          ' Type=Exe     ' Standarad-EXE
            .AddItem "ActiveX-EXE"           ' Type=OleExe  ' ActiveX-EXE
            .AddItem "ActiveX-DLL"           ' Type=OleDll  ' ActiveX-DLL
            .AddItem "ActiveX-Steuerelement" ' Type=OleOcx  ' ActiveX-Steuerelement
        'end select
    End With
End Sub

Public Function EVBProjectType_FromCBLB(CBLB As ComboBox) As EVBProjectType
    EVBProjectType_FromCBLB = CBLB.ListIndex
'    With CBLB
'        .AddItem "Standard-EXE"          ' Type=Exe     ' Standarad-EXE
'        .AddItem "ActiveX-EXE"           ' Type=OleExe  ' ActiveX-EXE
'        .AddItem "ActiveX-DLL"           ' Type=OleDll  ' ActiveX-DLL
'        .AddItem "ActiveX-Steuerelement" ' Type=OleOcx  ' ActiveX-Steuerelement
'    End With
End Function

Public Function EVBProjectType_Parse(ByVal s As String) As EVBProjectType
    Dim e As EVBProjectType
    Select Case UCase(s)
    Case "EXE":    e = EVBProjectType.Standard_Exe
    Case "OLEEXE": e = EVBProjectType.ActiveX_OleExe
    Case "OLEDLL": e = EVBProjectType.ActiveX_OleDll
    Case "OLEOCX": e = EVBProjectType.ActiveX_OleOcx
    End Select
    EVBProjectType_Parse = e
End Function

Public Function EVBProjectType_ToStr(e As EVBProjectType) As String
    'in a vbp-file
    Dim s As String
    Select Case e
    Case EVBProjectType.Standard_Exe:   s = "Exe"
    Case EVBProjectType.ActiveX_OleExe: s = "OleExe"
    Case EVBProjectType.ActiveX_OleDll: s = "OleDll"
    Case EVBProjectType.ActiveX_OleOcx: s = "OleOcx"
    End Select
    EVBProjectType_ToStr = s
End Function

