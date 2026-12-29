VERSION 5.00
Begin VB.Form FMain 
   Caption         =   "VBProjectReader"
   ClientHeight    =   7950
   ClientLeft      =   225
   ClientTop       =   870
   ClientWidth     =   12390
   BeginProperty Font 
      Name            =   "Segoe UI"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FMain.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7950
   ScaleWidth      =   12390
   StartUpPosition =   3  'Windows-Standard
   Begin VB.PictureBox Panel1 
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4815
      Left            =   0
      ScaleHeight     =   4815
      ScaleWidth      =   8895
      TabIndex        =   0
      Top             =   0
      Width           =   8895
      Begin VB.PictureBox PnlRight 
         BorderStyle     =   0  'Kein
         Height          =   4455
         Left            =   3240
         ScaleHeight     =   4455
         ScaleWidth      =   5535
         TabIndex        =   2
         Top             =   0
         Width           =   5535
         Begin VB.CommandButton Command1 
            Caption         =   "Command1"
            Height          =   375
            Left            =   360
            TabIndex        =   5
            Top             =   0
            Width           =   495
         End
         Begin VB.TextBox TBCode 
            BeginProperty Font 
               Name            =   "Consolas"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3615
            Left            =   0
            MultiLine       =   -1  'True
            ScrollBars      =   3  'Beides
            TabIndex        =   4
            Top             =   360
            Width           =   5055
         End
         Begin VB.Label LblTreePath 
            Height          =   375
            Left            =   120
            TabIndex        =   3
            Top             =   0
            Width           =   4575
         End
      End
      Begin VB.ListBox LBTree 
         BeginProperty Font 
            Name            =   "Consolas"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4560
         Left            =   0
         TabIndex        =   1
         Top             =   0
         Width           =   3135
      End
   End
   Begin VB.Menu mnuFile 
      Caption         =   "File"
      Begin VB.Menu mnuFileProjectOpen 
         Caption         =   "Open Project"
      End
      Begin VB.Menu mnuFileSep1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileProjectAdd 
         Caption         =   "Add Project"
      End
      Begin VB.Menu mnuFileProjectRemove 
         Caption         =   "Remove Project"
      End
      Begin VB.Menu mnuFileSep2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileExit 
         Caption         =   "Exit"
      End
   End
   Begin VB.Menu mnuVBProject 
      Caption         =   "Project"
      Begin VB.Menu mnuVBProjectProperties 
         Caption         =   "Projekteigenschaften"
      End
   End
End
Attribute VB_Name = "FMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private m_VBPGroup As VBPrjGroup
Private m_CurProj  As VBProject
Private m_Tree     As Twig
Private m_CurLeaf  As Leaf
Private mSpLit1    As Splitter
Private WithEvents mTreeLB As TreeListBox
Attribute mTreeLB.VB_VarHelpID = -1

Private Sub Command1_Click()
    Dim pfn As PathFileName
    Set pfn = MNew.PathFileName("..\AOK_Hooffacker.pdf")
    If pfn.PathJoin(MNew.PathFileName("C:\TestDir\CDIsos\")) Then
        MsgBox "pfn.PathJoin OK"
    End If
    MsgBox pfn.Exists
    MsgBox pfn.Value
End Sub

Private Sub Form_Load()
    Set m_Tree = MNew.Twig("")
    Set mTreeLB = MNew.TreeListBox(LBTree, 4, m_Tree)
    Set mSpLit1 = MNew.Splitter(False, Me, Panel1, "mSplit1", LBTree, PnlRight)
    mSpLit1.LeftTopPos = LBTree.Width
    mSpLit1.BorderStyle = bsXPStyl
    Me.Caption = Me.Caption & " v" & App.Major & "." & App.Minor & "." & App.Revision
End Sub

Private Sub Form_Resize()
    Dim tppx As Single: tppx = IIf(Me.ScaleMode = vbTwips, Screen.TwipsPerPixelX, 1)
    Dim L As Single, T As Single, W As Single, H As Single
    Dim Brdr As Single ': Brdr = 8 * tppx
    L = 1 * Brdr:     W = Me.ScaleWidth - 1 * Brdr - L
    T = Panel1.Top:   H = Me.ScaleHeight - 1 * Brdr - T
    If W > 0 And H > 0 Then
        Panel1.Move L, T, W, H
    End If
End Sub

Private Sub LBTree_Click()
    'dim
End Sub

Private Sub mnuVBProjectProperties_Click()
    'FVBPProperties.Show vbModal, Me
    If m_CurProj Is Nothing Then Exit Sub
    If m_CurProj.Props Is Nothing Then Exit Sub
    If MNew.ModalDialog(FVBPProperties, FVBPProperties.BtnOK, FVBPProperties.BtnCancel).ShowDialog(m_CurProj.Props, Me) = vbCancel Then Exit Sub
    
End Sub

Private Sub PnlRight_Resize()
    'will be triggered through Splitter-resizing
    Dim tppx As Single: tppx = IIf(Me.ScaleMode = vbTwips, Screen.TwipsPerPixelX, 1)
    Dim L As Single, T As Single, W As Single, H As Single
    Dim Brdr As Single ': Brdr = 8 * tppx
    'L = 1 * Brdr:        W = PnlRight.ScaleWidth - 1 * Brdr - L
    L = 3 * tppx:             W = PnlRight.ScaleWidth - 1 * Brdr - L
    'T = LblTreePath.Top: H = LblTreePath.Height
    T = 3 * tppx:             H = LblTreePath.Height
    If W > 0 And H > 0 Then LblTreePath.Move L, T, W, H
    L = 0:    T = T + H:
    W = PnlRight.ScaleWidth - 1 * Brdr: H = PnlRight.ScaleHeight - 1 * Brdr - T
    If W > 0 And H > 0 Then TBCode.Move L, T, W, H
    
End Sub

Sub UpdateView()
    If m_VBPGroup Is Nothing Then Exit Sub
    Dim vbp As VBProject
    If m_VBPGroup.StartupProject Is Nothing Then
        Set vbp = m_VBPGroup.VBProjects.First
        If vbp Is Nothing Then Exit Sub
        Set m_Tree = MNew.Twig(vbp.Props.Name.Value)
        m_Tree.AddLeaf MNew.Leaf(vbp.Props.Name.Value, vbp.ToStr) 'vbp.PFN.Value)
    Else
        Set m_Tree = MNew.Twig(m_VBPGroup.Name)
        Set vbp = m_VBPGroup.StartupProject
        m_Tree.AddLeaf MNew.Leaf("StartupProject", ByVal vbp.ToStr)
        Dim i As Long
        For i = 0 To m_VBPGroup.VBProjects.Count - 1
            Set vbp = m_VBPGroup.VBProjects.Item(i)
            m_Tree.AddLeaf MNew.Leaf(vbp.Props.Name.Value, vbp.ToStr) 'PFN.Value)
        Next
    End If
    Set mTreeLB = MNew.TreeListBox(LBTree, 4, m_Tree)
    mTreeLB.Render
End Sub

Private Sub mnuFileExit_Click()
    Unload Me
End Sub

Private Sub mnuFileProjectOpen_Click()
    'bei Projekt öffnen wird entweder eine vbg-datei ausgewählt oder eine vbp-datei
    'vbg-Datei
    '   die m_VBGGroup neu anlegen mit der ausgewählten PathFilename
    '   die vbg einlesen und
    '   alle vbps darin öffnen
    'vbp-Datei
    '   die m_VBGGroup neu anlegen ohne PathFilename
    '   die ausgewählte vbp öffnen und der m_VBGroup.VBProjects hinzufügen
    
    Dim pfn As PathFileName: Set pfn = MApp.GetOpenFileName(Me)
    If pfn Is Nothing Then Exit Sub
    Dim vbp As VBProject
    Dim ext As String: ext = LCase(pfn.Extension)
    Select Case ext
    Case ".vbp"
        Set m_VBPGroup = MNew.VBPrjGroupN("")
        'unknown unbenannt, ohne Pathfilename
        Set vbp = MNew.VBProject(MNew.ConfigIniDocument(pfn))
        m_VBPGroup.VBProjects.Add vbp
    Case ".vbg"
        Set m_VBPGroup = MNew.VBPrjGroup(MNew.ConfigIniDocument(pfn))
        'Set VBP = MNew.VBProject(MNew.ConfigIniDocument(PFN))
    End Select
    'Set m_VBPGroup = mnew.VBPrjgroup( 'MNew.ConfigIniDocument(PFN)
    
    'TBCode.Text = m_VBPFile.PFN.ReadAllText
    'Now read the file
    'read all Forms, Modules, Classes, UserControls, Designers, Components, Libraries
    'and build up the tree
    UpdateView
End Sub

Private Sub mnuFileProjectAdd_Click()
    'der VBGroup ein anderes/neues VBProject hinzufügen
    '
End Sub

Private Sub mnuFileProjectRemove_Click()
    'remove the currenct project
    'we mus keep track of what is the current project
End Sub

Private Sub mTreeLB_Click()
    
    Set m_CurLeaf = mTreeLB.Selection
    LblTreePath.Caption = m_CurLeaf.Path
    TBCode.text = m_CurLeaf.Value
    'Set m_CurProj = m_VBPGroup.VBProjects.ItemByKey(m_curLeaf.Name)
    'TBValue.Text = m_curLeaf.Value
    'If m_Hist Is Nothing Then
    '    Set m_Hist = New Collection
    'Else
    '    If Not m_HistActionFlag Then
    '        m_Hist.Add m_curLeaf
    '        m_HistIndex = m_HistIndex + 1
    '    End If
    '    UpdateView2
    'End If
End Sub
