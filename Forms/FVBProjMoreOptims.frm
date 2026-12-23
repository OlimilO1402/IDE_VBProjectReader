VERSION 5.00
Begin VB.Form FVBPMoreOptimis 
   Caption         =   "Form1"
   ClientHeight    =   4335
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   7215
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
   ScaleHeight     =   4335
   ScaleWidth      =   7215
   StartUpPosition =   3  'Windows-Standard
   Begin VB.CommandButton BtnCancel 
      Caption         =   "Abbrechen"
      Height          =   375
      Left            =   3720
      TabIndex        =   8
      Top             =   3840
      Width           =   1815
   End
   Begin VB.CommandButton BtnOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   1680
      TabIndex        =   7
      Top             =   3840
      Width           =   1815
   End
   Begin VB.CheckBox Check6 
      Caption         =   "Keine Überprüfung auf sichere Pentium(TM)-Fliesskommaoperationen."
      Height          =   375
      Left            =   240
      TabIndex        =   6
      Top             =   3240
      Width           =   6855
   End
   Begin VB.CheckBox Check5 
      Caption         =   "Ungerundete Fliesskommaoperationen zulassen."
      Height          =   375
      Left            =   240
      TabIndex        =   5
      Top             =   2760
      Width           =   6855
   End
   Begin VB.CheckBox Check4 
      Caption         =   "Keine Überprüfung auf Fehler bei Fliesskommaberechnungen."
      Height          =   375
      Left            =   240
      TabIndex        =   4
      Top             =   2280
      Width           =   6855
   End
   Begin VB.CheckBox Check3 
      Caption         =   "Keine Überprüfung auf Ganzzahlüberlauf."
      Height          =   375
      Left            =   240
      TabIndex        =   3
      Top             =   1800
      Width           =   6855
   End
   Begin VB.CheckBox Check2 
      Caption         =   "Keine Überprüfung der Arraygrenzen."
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   1320
      Width           =   6855
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Annehmen, dass kein Aliasing verwendet wird."
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Top             =   840
      Width           =   6855
   End
   Begin VB.Label Label1 
      Caption         =   "Achtung: Nach Aktivierung der folgenden Optimierungen kann das Programm evtl. nicht mehr ausgeführt werden."
      Height          =   615
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   6495
   End
End
Attribute VB_Name = "FVBPMoreOptimis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

