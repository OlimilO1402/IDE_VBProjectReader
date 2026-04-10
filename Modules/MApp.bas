Attribute VB_Name = "MApp"
Option Explicit
Private m_Filefilter As String

Sub Main()
    m_Filefilter = "Project-files (*.vbp;*.vbg)|*.vbp;*.vbg|Project (*.vbp*)|*.vbp|Project-group (*.vbg)|*.vbg|All Files (*.*)|*.*" 'Text-files (*.txt)|*.txt|
    FMain.Show
End Sub

Public Function GetOpenFileName(Frm As Form) As PathFileName
    Dim OFD As OpenFileDialog: Set OFD = New OpenFileDialog
    With OFD
        .Filter = m_Filefilter
        .DefaultExt = "*.vbp"
        .InitialDirectory = App.Path
        If .ShowDialog(Frm) = vbCancel Then Exit Function
        Set GetOpenFileName = MNew.PathFileName(.FileName)
    End With
End Function
