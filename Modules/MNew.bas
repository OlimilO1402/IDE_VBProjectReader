Attribute VB_Name = "MNew"
Option Explicit

Public Function List(Of_T As EDataType, _
                     Optional ArrColStrTypList, _
                     Optional ByVal IsHashed As Boolean = False, _
                     Optional ByVal Capacity As Long = 32, _
                     Optional ByVal GrowRate As Single = 2, _
                     Optional ByVal GrowSize As Long = 0) As List
    Set List = New List: List.New_ Of_T, ArrColStrTypList, IsHashed, Capacity, GrowRate, GrowSize
End Function

Public Function IndentStack(aTabSize As Long) As IndentStack
    Set IndentStack = New IndentStack: IndentStack.New_ aTabSize
End Function

Public Function Leaf(aName As String, aValue) As Leaf
    Set Leaf = New Leaf: Leaf.New_ aName, aValue
End Function

Public Function Twig(aName As String) As Twig
    Set Twig = New Twig: Twig.New_ aName
End Function

Public Function TreeListBox(aLB As ListBox, aTabSize As Long, aRoot As Twig) As TreeListBox
    Set TreeListBox = New TreeListBox: TreeListBox.New_ aLB, aTabSize, aRoot
End Function

Public Function Splitter(BolMDI As Boolean, Owner As Object, Container As Object, Name As String, LeftTop As Control, RghtBot As Control) As Splitter
    Set Splitter = New Splitter: Splitter.New_ BolMDI, Owner, Container, Name, LeftTop, RghtBot
End Function

Public Function PathFileName(ByVal aPathFileName As String, _
                    Optional ByVal aFileName As String, _
                    Optional ByVal aExt As String) As PathFileName
    Set PathFileName = New PathFileName: PathFileName.New_ aPathFileName, aFileName, aExt
End Function

Public Function ConfigIniDocument(PFN As PathFileName) As ConfigIniDocument
    Set ConfigIniDocument = New ConfigIniDocument: ConfigIniDocument.New_ PFN
End Function

Public Function ConfigIniKeyValue(IniFile As ConfigIniDocument, _
                                  Section As ConfigIniSection, _
                                  KeyName As String, _
                                  Optional VarDefault As Variant) As ConfigIniKeyValue
    Set ConfigIniKeyValue = New ConfigIniKeyValue: ConfigIniKeyValue.New_ IniFile, Section, KeyName, VarDefault
End Function

Public Function ConfigIniKeyValueS(IniFile As ConfigIniDocument, _
                                   SectionName As String, _
                                   KeyName As String, _
                                   Optional VarDefault As Variant) As ConfigIniKeyValue
    Set ConfigIniKeyValueS = New ConfigIniKeyValue: ConfigIniKeyValueS.NewS IniFile, SectionName, KeyName, VarDefault
End Function

Public Function ConfigIniSection(IniFile As ConfigIniDocument, SectionName As String) As ConfigIniSection
    Set ConfigIniSection = New ConfigIniSection: ConfigIniSection.New_ IniFile, SectionName
End Function

Public Function VBPrjGroupN(Name As String) As VBPrjGroup
    Set VBPrjGroupN = New VBPrjGroup: VBPrjGroupN.NewN Name
End Function
Public Function VBPrjGroup(cid As ConfigIniDocument) As VBPrjGroup
    Set VBPrjGroup = New VBPrjGroup: VBPrjGroup.New_ cid
End Function

Public Function VBProject(cid As ConfigIniDocument) As VBProject
    Set VBProject = New VBProject: VBProject.New_ cid
End Function

Public Function VBCodeFile(PFN As PathFileName, ByVal Name As String) As VBCodeFile
    Set VBCodeFile = New VBCodeFile: VBCodeFile.New_ PFN, Name
End Function

