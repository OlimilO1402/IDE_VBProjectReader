VERSION 5.00
Begin VB.Form FVBPProperties 
   Caption         =   "Projekteigenschaften"
   ClientHeight    =   8430
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   10530
   BeginProperty Font 
      Name            =   "Segoe UI"
      Size            =   9.75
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
   Begin VB.PictureBox PnlBuild 
      Height          =   6255
      Left            =   360
      ScaleHeight     =   6195
      ScaleWidth      =   8115
      TabIndex        =   33
      Top             =   840
      Width           =   8175
      Begin VB.CheckBox Check6 
         Caption         =   "Informatuionen zu nicht verwendeten ActiveX-Steuerelementen entfernen"
         Height          =   495
         Left            =   240
         TabIndex        =   60
         Top             =   5400
         Width           =   7695
      End
      Begin VB.TextBox Text12 
         Height          =   375
         Left            =   3840
         TabIndex        =   58
         Top             =   4920
         Width           =   4095
      End
      Begin VB.TextBox Text11 
         Height          =   375
         Left            =   3840
         TabIndex        =   56
         Top             =   4440
         Width           =   4095
      End
      Begin VB.Frame Frame3 
         Caption         =   "Versionsinformationen"
         Height          =   2055
         Left            =   240
         TabIndex        =   51
         Top             =   2160
         Width           =   7695
         Begin VB.TextBox Text10 
            Height          =   1095
            Left            =   2760
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertikal
            TabIndex        =   54
            Top             =   720
            Width           =   4695
         End
         Begin VB.ListBox List1 
            Height          =   1080
            ItemData        =   "FVBProject.frx":0000
            Left            =   240
            List            =   "FVBProject.frx":0016
            TabIndex        =   53
            Top             =   720
            Width           =   2415
         End
         Begin VB.Label Label14 
            Caption         =   "Wert:"
            Height          =   375
            Left            =   2760
            TabIndex        =   55
            Top             =   360
            Width           =   735
         End
         Begin VB.Label Label13 
            Caption         =   "Typ:"
            Height          =   375
            Left            =   240
            TabIndex        =   52
            Top             =   360
            Width           =   1095
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Anwendung"
         Height          =   1815
         Left            =   3600
         TabIndex        =   45
         Top             =   240
         Width           =   4335
         Begin VB.PictureBox Picture6 
            Height          =   855
            Left            =   3240
            ScaleHeight     =   795
            ScaleWidth      =   795
            TabIndex        =   50
            Top             =   840
            Width           =   855
         End
         Begin VB.ComboBox Combo3 
            Height          =   375
            ItemData        =   "FVBProject.frx":0065
            Left            =   1080
            List            =   "FVBProject.frx":0072
            TabIndex        =   48
            Top             =   840
            Width           =   2055
         End
         Begin VB.TextBox Text9 
            Height          =   375
            Left            =   1080
            TabIndex        =   47
            Top             =   360
            Width           =   3015
         End
         Begin VB.Label Label12 
            Caption         =   "Symbol:"
            Height          =   255
            Left            =   240
            TabIndex        =   49
            Top             =   840
            Width           =   975
         End
         Begin VB.Label Label11 
            Caption         =   "Name:"
            Height          =   375
            Left            =   240
            TabIndex        =   46
            Top             =   360
            Width           =   735
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Versionsnummer"
         Height          =   1815
         Left            =   240
         TabIndex        =   37
         Top             =   240
         Width           =   3255
         Begin VB.CheckBox Check5 
            Caption         =   "Automatisch erhöhen"
            Height          =   255
            Left            =   240
            TabIndex        =   44
            Top             =   1320
            Width           =   2655
         End
         Begin VB.TextBox Text8 
            Height          =   375
            Left            =   2160
            TabIndex        =   43
            Top             =   840
            Width           =   855
         End
         Begin VB.TextBox Text7 
            Height          =   375
            Left            =   1200
            TabIndex        =   41
            Top             =   840
            Width           =   855
         End
         Begin VB.TextBox Text6 
            Height          =   375
            Left            =   240
            TabIndex        =   39
            Top             =   840
            Width           =   855
         End
         Begin VB.Label Label10 
            Caption         =   "Revision:"
            Height          =   375
            Left            =   2160
            TabIndex        =   42
            Top             =   480
            Width           =   855
         End
         Begin VB.Label Label9 
            Caption         =   "Neben:"
            Height          =   375
            Left            =   1200
            TabIndex        =   40
            Top             =   480
            Width           =   855
         End
         Begin VB.Label Label8 
            Caption         =   "Haupt:"
            Height          =   375
            Left            =   240
            TabIndex        =   38
            Top             =   480
            Width           =   855
         End
      End
      Begin VB.Label Label16 
         Caption         =   "Argumente für bedingte Kompilierung:"
         Height          =   375
         Left            =   240
         TabIndex        =   59
         Top             =   4920
         Width           =   3375
      End
      Begin VB.Label Label15 
         Caption         =   "Befehlszeilenargumente:"
         Height          =   375
         Left            =   240
         TabIndex        =   57
         Top             =   4440
         Width           =   2295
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
         Begin VB.CommandButton Command2 
            Caption         =   "..."
            Height          =   375
            Left            =   6600
            TabIndex        =   82
            Top             =   1920
            Width           =   735
         End
         Begin VB.TextBox Text14 
            Height          =   375
            Left            =   360
            TabIndex        =   81
            Top             =   1920
            Width           =   6255
         End
         Begin VB.OptionButton Option11 
            Caption         =   "Binär Kompatibilität"
            Height          =   375
            Left            =   360
            TabIndex        =   80
            Top             =   1440
            Width           =   2535
         End
         Begin VB.OptionButton Option10 
            Caption         =   "Projekt Kompatibilität"
            Height          =   375
            Left            =   360
            TabIndex        =   79
            Top             =   960
            Width           =   2535
         End
         Begin VB.OptionButton Option9 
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
         Begin VB.CheckBox Check9 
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
         Begin VB.OptionButton Option8 
            Caption         =   "ActiveX-Komponente"
            Height          =   375
            Left            =   360
            TabIndex        =   74
            Top             =   960
            Width           =   2535
         End
         Begin VB.OptionButton Option7 
            Caption         =   "Eigenständig"
            Height          =   375
            Left            =   360
            TabIndex        =   73
            Top             =   480
            Width           =   2535
         End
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
         Begin VB.CheckBox Check10 
            Caption         =   "Bestehenden Browser verwenden"
            Height          =   495
            Left            =   360
            TabIndex        =   92
            Top             =   3840
            Value           =   1  'Aktiviert
            Width           =   3615
         End
         Begin VB.TextBox Text16 
            Height          =   375
            Left            =   600
            TabIndex        =   91
            Top             =   3120
            Width           =   6615
         End
         Begin VB.OptionButton Option15 
            Caption         =   "Browser starten mit URL:"
            Height          =   495
            Left            =   360
            TabIndex        =   90
            Top             =   2640
            Width           =   2655
         End
         Begin VB.CommandButton Command3 
            Caption         =   "..."
            Height          =   375
            Left            =   6480
            TabIndex        =   89
            Top             =   2160
            Width           =   735
         End
         Begin VB.TextBox Text15 
            Height          =   375
            Left            =   600
            TabIndex        =   88
            Top             =   2160
            Width           =   5895
         End
         Begin VB.OptionButton Option14 
            Caption         =   "Programm starten:"
            Height          =   495
            Left            =   360
            TabIndex        =   87
            Top             =   1680
            Width           =   2175
         End
         Begin VB.ComboBox Combo4 
            Height          =   375
            Left            =   2880
            TabIndex        =   86
            Top             =   1200
            Width           =   4335
         End
         Begin VB.OptionButton Option13 
            Caption         =   "Komponente starten:"
            Height          =   495
            Left            =   360
            TabIndex        =   85
            Top             =   1080
            Width           =   2415
         End
         Begin VB.OptionButton Option12 
            Caption         =   "Warten bis Komponente erstellt ist"
            Height          =   495
            Left            =   360
            TabIndex        =   84
            Top             =   480
            Width           =   3735
         End
      End
   End
   Begin VB.PictureBox PnlGeneral 
      Height          =   6255
      Left            =   120
      ScaleHeight     =   6195
      ScaleWidth      =   8115
      TabIndex        =   5
      Top             =   600
      Width           =   8175
      Begin VB.TextBox Text5 
         Height          =   375
         Left            =   5640
         TabIndex        =   31
         Top             =   2280
         Width           =   2295
      End
      Begin VB.CheckBox Check4 
         Caption         =   "In Speicher erhalten"
         Height          =   375
         Left            =   240
         TabIndex        =   30
         Top             =   5160
         Width           =   2655
      End
      Begin VB.CheckBox Check3 
         Caption         =   "Lizenzierungsschlüssel erforderlich"
         Height          =   375
         Left            =   240
         TabIndex        =   29
         Top             =   4680
         Width           =   3615
      End
      Begin VB.CheckBox Check2 
         Caption         =   "ActiveX-Steuerelem. aktualisieren"
         Height          =   375
         Left            =   240
         TabIndex        =   28
         Top             =   4200
         Width           =   3495
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Unbeaufsichtigte Ausführung"
         Height          =   375
         Left            =   240
         TabIndex        =   27
         Top             =   3720
         Width           =   3375
      End
      Begin VB.CommandButton Command1 
         Caption         =   ". . ."
         Height          =   375
         Left            =   4800
         TabIndex        =   26
         Top             =   2280
         Width           =   615
      End
      Begin VB.TextBox Text4 
         Height          =   375
         Left            =   240
         TabIndex        =   25
         Top             =   3120
         Width           =   7695
      End
      Begin VB.TextBox Text3 
         Height          =   375
         Left            =   240
         TabIndex        =   23
         Top             =   2280
         Width           =   4575
      End
      Begin VB.TextBox Text2 
         Height          =   375
         Left            =   240
         TabIndex        =   21
         Top             =   1440
         Width           =   5175
      End
      Begin VB.ComboBox Combo2 
         Height          =   375
         ItemData        =   "FVBProject.frx":008B
         Left            =   4200
         List            =   "FVBProject.frx":0098
         TabIndex        =   18
         Top             =   600
         Width           =   3735
      End
      Begin VB.ComboBox CmbProjectType 
         Height          =   375
         ItemData        =   "FVBProject.frx":00B4
         Left            =   240
         List            =   "FVBProject.frx":00C4
         TabIndex        =   16
         Top             =   600
         Width           =   3735
      End
      Begin VB.Frame FraThreadingModel 
         Caption         =   "Threading-Modell"
         Height          =   2415
         Left            =   4200
         TabIndex        =   6
         Top             =   3600
         Width           =   3735
         Begin VB.VScrollBar VScroll1 
            Height          =   360
            Left            =   2160
            TabIndex        =   13
            Top             =   1800
            Width           =   375
         End
         Begin VB.TextBox Text1 
            Height          =   375
            Left            =   1080
            TabIndex        =   12
            Text            =   "1"
            Top             =   1800
            Width           =   1095
         End
         Begin VB.OptionButton Option1 
            Caption         =   "Thread-Pool:"
            Height          =   375
            Left            =   240
            TabIndex        =   11
            Top             =   1320
            Width           =   1575
         End
         Begin VB.OptionButton Opt 
            Caption         =   "Thread pro Objekt"
            Height          =   375
            Left            =   240
            TabIndex        =   10
            Top             =   840
            Width           =   2415
         End
         Begin VB.ComboBox Combo1 
            Height          =   375
            ItemData        =   "FVBProject.frx":0107
            Left            =   240
            List            =   "FVBProject.frx":0111
            TabIndex        =   9
            Text            =   "Combo1"
            Top             =   360
            Width           =   3255
         End
         Begin VB.Label Label1 
            Caption         =   "Threads"
            Height          =   375
            Left            =   2640
            TabIndex        =   14
            Top             =   1800
            Width           =   855
         End
      End
      Begin VB.Label Label7 
         Caption         =   "Kontext-ID für Projekthilfe:"
         Height          =   615
         Left            =   5640
         TabIndex        =   32
         Top             =   1680
         Width           =   1935
      End
      Begin VB.Label Label6 
         Caption         =   "Projektbeschreibung:"
         Height          =   255
         Left            =   240
         TabIndex        =   24
         Top             =   2760
         Width           =   2055
      End
      Begin VB.Label Label5 
         Caption         =   "Name der Hilfedatei:"
         Height          =   255
         Left            =   240
         TabIndex        =   22
         Top             =   1920
         Width           =   2055
      End
      Begin VB.Label Label4 
         Caption         =   "Projektname:"
         Height          =   255
         Left            =   240
         TabIndex        =   20
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Label Label3 
         Caption         =   "Startobjekt:"
         Height          =   255
         Left            =   4200
         TabIndex        =   17
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label Label2 
         Caption         =   "Projekttyp:"
         Height          =   255
         Left            =   240
         TabIndex        =   15
         Top             =   240
         Width           =   1215
      End
   End
   Begin VB.PictureBox PnlCompile 
      Height          =   6255
      Left            =   600
      ScaleHeight     =   6195
      ScaleWidth      =   8115
      TabIndex        =   34
      Top             =   1080
      Width           =   8175
      Begin VB.TextBox Text13 
         Height          =   375
         Left            =   2400
         TabIndex        =   71
         Text            =   "&H11000000"
         Top             =   5280
         Width           =   2415
      End
      Begin VB.Frame Frame4 
         Height          =   3855
         Left            =   480
         TabIndex        =   63
         Top             =   1200
         Width           =   6975
         Begin VB.CommandButton BtnMoreOptimisations 
            Caption         =   "Weitere Optimierungen ..."
            Height          =   495
            Left            =   480
            TabIndex        =   69
            Top             =   2880
            Width           =   3015
         End
         Begin VB.CheckBox Check8 
            Caption         =   "Debug-Informationen für symbolischen Debugger generieren"
            Height          =   375
            Left            =   480
            TabIndex        =   68
            Top             =   2400
            Width           =   6015
         End
         Begin VB.CheckBox Check7 
            Caption         =   "Für Pentium Pro (tm) optimieren"
            Height          =   375
            Left            =   480
            TabIndex        =   67
            Top             =   1920
            Width           =   3495
         End
         Begin VB.OptionButton Option6 
            Caption         =   "Keine Optimierung"
            Height          =   495
            Left            =   480
            TabIndex        =   66
            Top             =   1320
            Width           =   5655
         End
         Begin VB.OptionButton Option5 
            Caption         =   "Code-Größe optimieren"
            Height          =   495
            Left            =   480
            TabIndex        =   65
            Top             =   840
            Width           =   5655
         End
         Begin VB.OptionButton Option4 
            Caption         =   "Code-Ausführungsgeschwindigkeit optimieren"
            Height          =   495
            Left            =   480
            TabIndex        =   64
            Top             =   360
            Width           =   5655
         End
      End
      Begin VB.OptionButton Option3 
         Caption         =   "Kompilieren zu System-Code (Native Code)"
         Height          =   375
         Left            =   720
         TabIndex        =   62
         Top             =   720
         Width           =   4575
      End
      Begin VB.OptionButton Option2 
         Caption         =   "Kompilieren zu P-Code"
         Height          =   375
         Left            =   720
         TabIndex        =   61
         Top             =   240
         Width           =   4575
      End
      Begin VB.Label Label17 
         Caption         =   "DLL-Basisadresse:"
         Height          =   495
         Left            =   600
         TabIndex        =   70
         Top             =   5280
         Width           =   1815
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

Private Sub BtnMoreOptimisations_Click()
    FVBPMoreOptimis.Show vbModal, Me
End Sub

Private Sub Form_Load()
    PnlGeneral.ZOrder 0
    Me.Move Me.Left, Me.Top, 8655, 8160
    
End Sub

Private Sub Form_Resize()
    Dim l As Single: l = PnlGeneral.Left
    Dim t As Single: t = PnlGeneral.Top
    Dim W As Single: W = PnlGeneral.Width
    Dim H As Single: H = PnlGeneral.Height
    If W > 0 And H > 0 Then PnlBuild.Move l, t, W, H
    If W > 0 And H > 0 Then PnlCompile.Move l, t, W, H
    If W > 0 And H > 0 Then PnlComponent.Move l, t, W, H
    If W > 0 And H > 0 Then PnlDebug.Move l, t, W, H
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


