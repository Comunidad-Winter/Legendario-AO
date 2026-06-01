VERSION 5.00
Begin VB.Form frmLanzador 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Launcher de Legendario AO"
   ClientHeight    =   4500
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   4530
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "frmLanzador.frx":0000
   ScaleHeight     =   4500
   ScaleWidth      =   4530
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Versión 1.7 de OpenLegendarioAO - Descárgala de SourceForge"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   375
      Left            =   360
      TabIndex        =   0
      Top             =   3720
      Width           =   3855
   End
   Begin VB.Image Image4 
      Height          =   735
      Left            =   600
      Top             =   2880
      Width           =   3375
   End
   Begin VB.Image Image3 
      Height          =   615
      Left            =   600
      Top             =   2160
      Width           =   3375
   End
   Begin VB.Image Image2 
      Height          =   615
      Left            =   600
      Top             =   600
      Width           =   3375
   End
   Begin VB.Image Image1 
      Height          =   735
      Left            =   600
      Top             =   1320
      Width           =   3375
   End
End
Attribute VB_Name = "frmLanzador"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Image1_Click()
Dim X
'   X = Shell(Me.hWnd, "Open", App.Path & "AoProblemas.exe", &O0, &O0, SW_NORMAL)
X = Shell(App.Path & "AoProblemas.exe")
End Sub

Private Sub Image2_Click()
Call Main
frmLanzador.Hide
End Sub

Private Sub Image3_Click()
Shell ("C:\Archivos de programa\Internet Explorer\iexplore.exe http://dragonfire.iespana.es")
End Sub

Private Sub Image4_Click()
Shell ("http://foro.legendarioao.com")
End Sub

