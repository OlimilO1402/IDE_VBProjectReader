VERSION 5.00
Begin VB.Form FVBPProperties 
   Caption         =   "Projekteigenschaften"
   ClientHeight    =   8430
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   10530
   BeginProperty Font 
      Name            =   "Segoe UI"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   8430
   ScaleWidth      =   10530
   StartUpPosition =   3  'Windows-Standard
   Begin VB.PictureBox PnlCompile 
      Appearance      =   0  '2D
      ForeColor       =   &H80000008&
      Height          =   5415
      Left            =   360
      ScaleHeight     =   5385
      ScaleWidth      =   7785
      TabIndex        =   34
      Top             =   840
      Width           =   7815
      Begin VB.TextBox TxtDllBaseAddress 
         Height          =   375
         Left            =   2160
         TabIndex        =   71
         Text            =   "&H11000000"
         Top             =   3720
         Width           =   2415
      End
      Begin VB.Frame Frame4 
         Height          =   2775
         Left            =   120
         TabIndex        =   63
         Top             =   840
         Width           =   7575
         Begin VB.CommandButton BtnMoreOptimisations 
            Caption         =   "Weitere Optimierungen ..."
            Height          =   375
            Left            =   120
            TabIndex        =   69
            Top             =   2280
            Width           =   2655
         End
         Begin VB.CheckBox ChkGenerDebugInfos 
            Caption         =   "Debug-Informationen für symbolischen Debugger generieren"
            Height          =   375
            Left            =   120
            TabIndex        =   68
            Top             =   1800
            Width           =   6015
         End
         Begin VB.CheckBox ChkOptimPentPro 
            Caption         =   "Für Pentium Pro (tm) optimieren"
            Height          =   375
            Left            =   120
            TabIndex        =   67
            Top             =   1440
            Width           =   3495
         End
         Begin VB.OptionButton ObNoOptim 
            Caption         =   "Keine Optimierung"
            Height          =   375
            Left            =   120
            TabIndex        =   66
            Top             =   960
            Width           =   5655
         End
         Begin VB.OptionButton ObOptimCodeSize 
            Caption         =   "Code-Größe optimieren"
            Height          =   375
            Left            =   120
            TabIndex        =   65
            Top             =   600
            Width           =   5655
         End
         Begin VB.OptionButton ObOptimExecSpeed 
            Caption         =   "Code-Ausführungsgeschwindigkeit optimieren"
            Height          =   375
            Left            =   120
            TabIndex        =   64
            Top             =   240
            Width           =   5655
         End
      End
      Begin VB.OptionButton ObCompileNative 
         Caption         =   "Kompilieren zu System-Code (Native Code)"
         Height          =   375
         Left            =   240
         TabIndex        =   62
         Top             =   480
         Width           =   4575
      End
      Begin VB.OptionButton ObCompilePCode 
         Caption         =   "Kompilieren zu P-Code"
         Height          =   375
         Left            =   240
         TabIndex        =   61
         Top             =   120
         Width           =   4575
      End
      Begin VB.Label Label17 
         BackStyle       =   0  'Transparent
         Caption         =   "DLL-Basisadresse:"
         Height          =   375
         Left            =   240
         TabIndex        =   70
         Top             =   3720
         Width           =   1815
      End
   End
   Begin VB.PictureBox PnlGeneral 
      Appearance      =   0  '2D
      ForeColor       =   &H80000008&
      Height          =   5295
      Left            =   120
      ScaleHeight     =   5265
      ScaleWidth      =   7785
      TabIndex        =   5
      Top             =   600
      Width           =   7815
      Begin VB.TextBox TxtHlpContextID 
         Height          =   375
         Left            =   5400
         TabIndex        =   31
         Top             =   1800
         Width           =   2295
      End
      Begin VB.CheckBox ChkHoldInMemory 
         Caption         =   "In Speicher erhalten"
         Height          =   375
         Left            =   120
         TabIndex        =   30
         Top             =   4440
         Width           =   2655
      End
      Begin VB.CheckBox ChkLicKeyNecessary 
         Caption         =   "Lizenzierungsschlüssel erforderlich"
         Height          =   375
         Left            =   120
         TabIndex        =   29
         Top             =   4080
         Width           =   3615
      End
      Begin VB.CheckBox ChkUpdateAcXCtrls 
         Caption         =   "ActiveX-Steuerelem. aktualisieren"
         Height          =   375
         Left            =   120
         TabIndex        =   28
         Top             =   3720
         Width           =   3495
      End
      Begin VB.CheckBox ChkUncontrolledExec 
         Caption         =   "Unbeaufsichtigte Ausführung"
         Height          =   375
         Left            =   120
         TabIndex        =   27
         Top             =   3360
         Width           =   3375
      End
      Begin VB.CommandButton Command1 
         Caption         =   "..."
         Height          =   375
         Left            =   4680
         TabIndex        =   26
         Top             =   1800
         Width           =   615
      End
      Begin VB.TextBox TxtProjectDescription 
         Height          =   375
         Left            =   120
         TabIndex        =   25
         Top             =   2760
         Width           =   7575
      End
      Begin VB.TextBox TxtHelpFile 
         Height          =   375
         Left            =   120
         TabIndex        =   23
         Top             =   1800
         Width           =   4575
      End
      Begin VB.TextBox TxtProjectName 
         Height          =   375
         Left            =   120
         TabIndex        =   21
         Top             =   1080
         Width           =   5055
      End
      Begin VB.ComboBox CmbStartObject 
         Height          =   345
         ItemData        =   "FVBProject.frx":0000
         Left            =   4080
         List            =   "FVBProject.frx":000D
         TabIndex        =   18
         Top             =   360
         Width           =   3615
      End
      Begin VB.ComboBox CmbProjectType 
         Height          =   345
         ItemData        =   "FVBProject.frx":0029
         Left            =   120
         List            =   "FVBProject.frx":0039
         TabIndex        =   16
         Top             =   360
         Width           =   3735
      End
      Begin VB.Frame FraThreadingModel 
         Caption         =   "Threading-Modell"
         Height          =   1935
         Left            =   4200
         TabIndex        =   6
         Top             =   3240
         Width           =   3495
         Begin VB.VScrollBar VScroll1 
            Height          =   360
            Left            =   1920
            TabIndex        =   13
            Top             =   1440
            Width           =   375
         End
         Begin VB.TextBox TxtNumOfThreads 
            Height          =   375
            Left            =   840
            TabIndex        =   12
            Text            =   "1"
            Top             =   1440
            Width           =   1095
         End
         Begin VB.OptionButton OptThreadPool 
            Caption         =   "Thread-Pool:"
            Height          =   375
            Left            =   120
            TabIndex        =   11
            Top             =   1080
            Width           =   1575
         End
         Begin VB.OptionButton OptThreadPerObj 
            Caption         =   "Thread pro Objekt"
            Height          =   375
            Left            =   120
            TabIndex        =   10
            Top             =   720
            Width           =   2415
         End
         Begin VB.ComboBox CmbThreadingModel 
            Height          =   345
            ItemData        =   "FVBProject.frx":007C
            Left            =   120
            List            =   "FVBProject.frx":0086
            TabIndex        =   9
            Top             =   360
            Width           =   3255
         End
         Begin VB.Label Label1 
            Caption         =   "Threads"
            Height          =   375
            Left            =   2400
            TabIndex        =   14
            Top             =   1440
            Width           =   855
         End
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "Kontext-ID für Projekthilfe:"
         Height          =   615
         Left            =   5400
         TabIndex        =   32
         Top             =   1320
         Width           =   1935
      End
      Begin VB.Label Label6 
         Caption         =   "Projektbeschreibung:"
         Height          =   255
         Left            =   120
         TabIndex        =   24
         Top             =   2520
         Width           =   2055
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Name der Hilfedatei:"
         Height          =   255
         Left            =   120
         TabIndex        =   22
         Top             =   1560
         Width           =   2055
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Projektname:"
         Height          =   255
         Left            =   120
         TabIndex        =   20
         Top             =   840
         Width           =   1215
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Startobjekt:"
         Height          =   255
         Left            =   4080
         TabIndex        =   17
         Top             =   120
         Width           =   1215
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Projekttyp:"
         Height          =   255
         Left            =   120
         TabIndex        =   15
         Top             =   120
         Width           =   1215
      End
   End
   Begin VB.PictureBox PnlBuild 
      Appearance      =   0  '2D
      ForeColor       =   &H80000008&
      Height          =   5295
      Left            =   240
      ScaleHeight     =   5265
      ScaleWidth      =   7785
      TabIndex        =   33
      Top             =   720
      Width           =   7815
      Begin VB.CheckBox ChkRemoveAcXCtrlInfos 
         Caption         =   "Informationen zu nicht verwendeten ActiveX-Steuerelementen entfernen."
         Height          =   375
         Left            =   240
         TabIndex        =   60
         Top             =   4680
         Width           =   7335
      End
      Begin VB.TextBox TxtCondCompArgs 
         Height          =   345
         Left            =   3480
         TabIndex        =   58
         Top             =   4200
         Width           =   4215
      End
      Begin VB.TextBox TxtCmdlineArgs 
         Height          =   345
         Left            =   3480
         TabIndex        =   56
         Top             =   3720
         Width           =   4215
      End
      Begin VB.Frame Frame3 
         Caption         =   "Versionsinformationen"
         Height          =   1815
         Left            =   120
         TabIndex        =   51
         Top             =   1800
         Width           =   7575
         Begin VB.TextBox TxtVerInfoValue 
            Height          =   1215
            Left            =   2640
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertikal
            TabIndex        =   54
            Top             =   480
            Width           =   4815
         End
         Begin VB.ListBox LbVerInfo 
            Height          =   1185
            ItemData        =   "FVBProject.frx":00B0
            Left            =   120
            List            =   "FVBProject.frx":00C6
            TabIndex        =   53
            Top             =   480
            Width           =   2415
         End
         Begin VB.Label Label14 
            Caption         =   "Wert:"
            Height          =   375
            Left            =   2640
            TabIndex        =   55
            Top             =   240
            Width           =   735
         End
         Begin VB.Label Label13 
            Caption         =   "Typ:"
            Height          =   375
            Left            =   120
            TabIndex        =   52
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Anwendung"
         Height          =   1575
         Left            =   3240
         TabIndex        =   45
         Top             =   120
         Width           =   4455
         Begin VB.PictureBox PbIcon 
            Height          =   855
            Left            =   3360
            ScaleHeight     =   795
            ScaleWidth      =   915
            TabIndex        =   50
            Top             =   600
            Width           =   975
         End
         Begin VB.ComboBox CmbIconOfForm 
            Height          =   345
            ItemData        =   "FVBProject.frx":0115
            Left            =   1080
            List            =   "FVBProject.frx":0122
            TabIndex        =   48
            Top             =   720
            Width           =   2175
         End
         Begin VB.TextBox TxtAppName 
            Height          =   345
            Left            =   1080
            TabIndex        =   47
            Top             =   240
            Width           =   3255
         End
         Begin VB.Label Label12 
            Caption         =   "Symbol:"
            Height          =   255
            Left            =   120
            TabIndex        =   49
            Top             =   720
            Width           =   975
         End
         Begin VB.Label Label11 
            Caption         =   "Name:"
            Height          =   375
            Left            =   120
            TabIndex        =   46
            Top             =   240
            Width           =   735
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Versionsnummer"
         Height          =   1575
         Left            =   120
         TabIndex        =   37
         Top             =   120
         Width           =   3015
         Begin VB.CheckBox ChkVer 
            Caption         =   "Automatisch erhöhen"
            Height          =   255
            Left            =   120
            TabIndex        =   44
            Top             =   1200
            Width           =   2655
         End
         Begin VB.TextBox TxtVerRevision 
            Height          =   345
            Left            =   2040
            TabIndex        =   43
            Top             =   600
            Width           =   855
         End
         Begin VB.TextBox TxtVerMinor 
            Height          =   345
            Left            =   1080
            TabIndex        =   41
            Top             =   600
            Width           =   855
         End
         Begin VB.TextBox TxtVerMajor 
            Height          =   345
            Left            =   120
            TabIndex        =   39
            Top             =   600
            Width           =   855
         End
         Begin VB.Label Label10 
            Caption         =   "Revision:"
            Height          =   375
            Left            =   2040
            TabIndex        =   42
            Top             =   360
            Width           =   855
         End
         Begin VB.Label Label9 
            Caption         =   "Neben:"
            Height          =   375
            Left            =   1080
            TabIndex        =   40
            Top             =   360
            Width           =   855
         End
         Begin VB.Label Label8 
            Caption         =   "Haupt:"
            Height          =   375
            Left            =   120
            TabIndex        =   38
            Top             =   360
            Width           =   855
         End
      End
      Begin VB.Label Label16 
         Caption         =   "Argumente für bedingte Kompilierung:"
         Height          =   375
         Left            =   120
         TabIndex        =   59
         Top             =   4200
         Width           =   3255
      End
      Begin VB.Label Label15 
         Caption         =   "Befehlszeilenargumente:"
         Height          =   375
         Left            =   120
         TabIndex        =   57
         Top             =   3720
         Width           =   3255
      End
   End
   Begin VB.PictureBox PnlDebug 
      Height          =   6255
      Left            =   1080
      ScaleHeight     =   6195
      ScaleWidth      =   8115
      TabIndex        =   36
      Top             =   1560
      Width           =   8175
      Begin VB.Frame Frame8 
         Caption         =   "Wenn dieses Projekt startet"
         Height          =   5535
         Left            =   240
         TabIndex        =   83
         Top             =   240
         Width           =   7575
         Begin VB.CheckBox ChkUseExistringBrowser 
            Caption         =   "Bestehenden Browser verwenden"
            Height          =   495
            Left            =   360
            TabIndex        =   92
            Top             =   3840
            Value           =   1  'Aktiviert
            Width           =   3615
         End
         Begin VB.TextBox TxtStartBrowserURL 
            Height          =   375
            Left            =   600
            TabIndex        =   91
            Top             =   3120
            Width           =   6615
         End
         Begin VB.OptionButton OptStartBrowserURL 
            Caption         =   "Browser starten mit URL:"
            Height          =   495
            Left            =   360
            TabIndex        =   90
            Top             =   2640
            Width           =   2655
         End
         Begin VB.CommandButton BtnStartProgGetPath 
            Caption         =   "..."
            Height          =   375
            Left            =   6480
            TabIndex        =   89
            Top             =   2160
            Width           =   735
         End
         Begin VB.TextBox TxtStartProgram 
            Height          =   375
            Left            =   600
            TabIndex        =   88
            Top             =   2160
            Width           =   5895
         End
         Begin VB.OptionButton ObStartProgram 
            Caption         =   "Programm starten:"
            Height          =   495
            Left            =   360
            TabIndex        =   87
            Top             =   1680
            Width           =   2175
         End
         Begin VB.ComboBox CmbStartCompo 
            Height          =   375
            Left            =   2880
            TabIndex        =   86
            Top             =   1200
            Width           =   4335
         End
         Begin VB.OptionButton OptStartCompo 
            Caption         =   "Komponente starten:"
            Height          =   495
            Left            =   360
            TabIndex        =   85
            Top             =   1080
            Width           =   2415
         End
         Begin VB.OptionButton OptWaitForCompo 
            Caption         =   "Warten bis Komponente erstellt ist"
            Height          =   495
            Left            =   360
            TabIndex        =   84
            Top             =   480
            Width           =   3735
         End
      End
   End
   Begin VB.PictureBox PnlComponent 
      Height          =   6255
      Left            =   840
      ScaleHeight     =   6195
      ScaleWidth      =   8115
      TabIndex        =   35
      Top             =   1320
      Width           =   8175
      Begin VB.Frame Frame7 
         Caption         =   "Versionskompatibilität"
         Height          =   2535
         Left            =   240
         TabIndex        =   77
         Top             =   3240
         Width           =   7695
         Begin VB.CommandButton BtnBinCompatGetPath 
            Caption         =   "..."
            Height          =   375
            Left            =   6600
            TabIndex        =   82
            Top             =   1920
            Width           =   735
         End
         Begin VB.TextBox TxtBinCompatToFile 
            Height          =   375
            Left            =   360
            TabIndex        =   81
            Top             =   1920
            Width           =   6255
         End
         Begin VB.OptionButton ObVerCompatBin 
            Caption         =   "Binär Kompatibilität:"
            Height          =   375
            Left            =   360
            TabIndex        =   80
            Top             =   1440
            Width           =   2535
         End
         Begin VB.OptionButton ObVerCompatProj 
            Caption         =   "Projekt Kompatibilität"
            Height          =   375
            Left            =   360
            TabIndex        =   79
            Top             =   960
            Width           =   2535
         End
         Begin VB.OptionButton ObVerCompatNone 
            Caption         =   "Keine Kompatibilität"
            Height          =   375
            Left            =   360
            TabIndex        =   78
            Top             =   480
            Width           =   2535
         End
      End
      Begin VB.Frame Frame6 
         Caption         =   "Remote-Server"
         Height          =   975
         Left            =   240
         TabIndex        =   75
         Top             =   2040
         Width           =   7695
         Begin VB.CheckBox ChkRemoteServerFiles 
            Caption         =   "Remote-Server-Dateien"
            Height          =   375
            Left            =   360
            TabIndex        =   76
            Top             =   360
            Width           =   2775
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Startmodus"
         Height          =   1575
         Left            =   240
         TabIndex        =   72
         Top             =   240
         Width           =   7695
         Begin VB.OptionButton ObStartModeAcXComp 
            Caption         =   "ActiveX-Komponente"
            Height          =   375
            Left            =   360
            TabIndex        =   74
            Top             =   960
            Width           =   2535
         End
         Begin VB.OptionButton ObStartModeIndepend 
            Caption         =   "Eigenständig"
            Height          =   375
            Left            =   360
            TabIndex        =   73
            Top             =   480
            Width           =   2535
         End
      End
   End
   Begin VB.CommandButton BtnHelp 
      Caption         =   "Hilfe"
      Height          =   375
      Left            =   6720
      TabIndex        =   19
      Top             =   7080
      Width           =   1575
   End
   Begin VB.CommandButton BtnCancel 
      Caption         =   "Abbrechen"
      Height          =   375
      Left            =   5040
      TabIndex        =   8
      Top             =   7080
      Width           =   1575
   End
   Begin VB.CommandButton BtnOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   3360
      TabIndex        =   7
      Top             =   7080
      Width           =   1575
   End
   Begin VB.OptionButton OptDebug 
      Caption         =   "Debug"
      Height          =   465
      Left            =   6360
      Style           =   1  'Grafisch
      TabIndex        =   4
      Top             =   120
      Width           =   1575
   End
   Begin VB.OptionButton OptComponent 
      Caption         =   "Komponente"
      Height          =   465
      Left            =   4800
      Style           =   1  'Grafisch
      TabIndex        =   3
      Top             =   120
      Width           =   1575
   End
   Begin VB.OptionButton OptCompile 
      Caption         =   "Kompilieren"
      Height          =   465
      Left            =   3240
      Style           =   1  'Grafisch
      TabIndex        =   2
      Top             =   120
      Width           =   1575
   End
   Begin VB.OptionButton OptBuild 
      Caption         =   "Erstellen"
      Height          =   465
      Left            =   1680
      Style           =   1  'Grafisch
      TabIndex        =   1
      Top             =   120
      Width           =   1575
   End
   Begin VB.OptionButton OptGeneral 
      Caption         =   "Allgemein"
      Height          =   465
      Left            =   120
      Style           =   1  'Grafisch
      TabIndex        =   0
      Top             =   120
      Width           =   1575
   End
End
Attribute VB_Name = "FVBPProperties"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'Private m_ProjectType As EVBProjectType 'MVBProject.
Private ProjProps As VBProjProps
Private m_Props   As VBProjProps

Private Sub Form_Load()
    Set ProjProps = New VBProjProps
    PnlGeneral.ZOrder 0
    Me.Move Me.Left, Me.Top, 8655, 8160
    CmbProjectType.ListIndex = 0
    CmbStartObject.ListIndex = 0
    EnableControls
End Sub

Private Sub Form_Resize()
    Dim L As Single: L = PnlGeneral.Left
    Dim T As Single: T = PnlGeneral.Top
    Dim W As Single: W = PnlGeneral.Width
    Dim H As Single: H = PnlGeneral.Height
    If W > 0 And H > 0 Then PnlBuild.Move L, T, W, H
    If W > 0 And H > 0 Then PnlCompile.Move L, T, W, H
    If W > 0 And H > 0 Then PnlComponent.Move L, T, W, H
    If W > 0 And H > 0 Then PnlDebug.Move L, T, W, H
End Sub

Private Sub BtnMoreOptimisations_Click()
    FVBPMoreOptimis.Show vbModal, Me
End Sub

Private Sub CmbProjectType_Click()
    m_ProjectType = ProjProps.EVBProjectType_FromCBLB(CmbProjectType)
    EnableControls
    'Debug.Print ProjProps.EVBProjectType_ToStr(m_ProjectType)
End Sub

Private Sub OptGeneral_Click()
    If OptGeneral.Value Then Me.PnlGeneral.ZOrder 0
End Sub

Private Sub OptBuild_Click()
    If OptBuild.Value Then Me.PnlBuild.ZOrder 0
End Sub

Private Sub OptCompile_Click()
    If OptCompile.Value Then Me.PnlCompile.ZOrder 0
End Sub

Private Sub OptComponent_Click()
    If OptComponent.Value Then Me.PnlComponent.ZOrder 0
End Sub

Private Sub OptDebug_Click()
    If OptDebug.Value Then Me.PnlDebug.ZOrder 0
End Sub

Sub EnableControls()
    ChkUncontrolledExec.Enabled = False:     ChkUncontrolledExec.Value = vbUnchecked
    ChkUpdateAcXCtrls.Enabled = True:        ChkUpdateAcXCtrls.Value = vbChecked
    ChkHoldInMemory.Enabled = False:         ChkHoldInMemory.Value = vbUnchecked
    Select Case m_ProjectType
    Case EVBProjectType.Standard_Exe
        ChkLicKeyNecessary.Enabled = False:      ChkLicKeyNecessary.Value = vbUnchecked
        FraThreadingModelEnabled = False
    Case EVBProjectType.ActiveX_OleExe
        ChkLicKeyNecessary.Enabled = False:      ChkLicKeyNecessary.Value = vbUnchecked
        FraThreadingModelEnabled = True
    Case EVBProjectType.ActiveX_OleDll
        ChkLicKeyNecessary.Enabled = False:      ChkLicKeyNecessary.Value = vbUnchecked
        FraThreadingModelEnabled = True
    Case EVBProjectType.ActiveX_OleOcx
        ChkLicKeyNecessary.Enabled = True:      ChkLicKeyNecessary.Value = vbUnchecked
        FraThreadingModelEnabled = True
    End Select

End Sub

Property Let FraThreadingModelEnabled(ByVal bEnabled As Boolean)
    FraThreadingModel.Enabled = bEnabled
    CmbThreadingModel.Enabled = bEnabled And Not m_ProjectType = EVBProjectType.ActiveX_OleExe
    If CmbThreadingModel.Enabled Then CmbThreadingModel.ListIndex = 1 Else CmbThreadingModel.text = ""
    OptThreadPerObj.Enabled = bEnabled
    OptThreadPool.Enabled = bEnabled
    If OptThreadPool.Enabled Then OptThreadPool.Value = True Else OptThreadPool.Value = False
    TxtNumOfThreads.Enabled = bEnabled
    VScroll1.Enabled = bEnabled
    Label1.Enabled = bEnabled
End Property
