VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Object = "{33101C00-75C3-11CF-A8A0-444553540000}#1.0#0"; "CSWSK32.OCX"
Begin VB.Form frmMain 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   ClientHeight    =   8670
   ClientLeft      =   705
   ClientTop       =   600
   ClientWidth     =   11940
   ControlBox      =   0   'False
   DrawMode        =   16  'Merge Pen
   FillStyle       =   0  'Solid
   BeginProperty Font 
      Name            =   "Georgia"
      Size            =   6.75
      Charset         =   186
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H00000000&
   HasDC           =   0   'False
   Icon            =   "frmMain.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   MouseIcon       =   "frmMain.frx":030A
   MousePointer    =   4  'Icon
   Moveable        =   0   'False
   ScaleHeight     =   578
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   796
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   WindowState     =   2  'Maximized
   Begin SocketWrenchCtrl.Socket Socket1 
      Left            =   6480
      Top             =   3120
      _Version        =   65536
      _ExtentX        =   741
      _ExtentY        =   741
      _StockProps     =   0
      AutoResolve     =   0   'False
      Backlog         =   1
      Binary          =   0   'False
      Blocking        =   0   'False
      Broadcast       =   0   'False
      BufferSize      =   2048
      HostAddress     =   ""
      HostFile        =   ""
      HostName        =   ""
      InLine          =   0   'False
      Interval        =   0
      KeepAlive       =   0   'False
      Library         =   ""
      Linger          =   0
      LocalPort       =   0
      LocalService    =   ""
      Protocol        =   0
      RemotePort      =   0
      RemoteService   =   ""
      ReuseAddress    =   0   'False
      Route           =   -1  'True
      Timeout         =   999999
      Type            =   1
      Urgent          =   0   'False
   End
   Begin VB.Timer Second 
      Enabled         =   0   'False
      Interval        =   1050
      Left            =   4680
      Top             =   3120
   End
   Begin VB.Timer SpoofCheck 
      Enabled         =   0   'False
      Interval        =   60000
      Left            =   4080
      Top             =   3120
   End
   Begin VB.Timer Trabajo 
      Enabled         =   0   'False
      Interval        =   3400
      Left            =   7080
      Top             =   3120
   End
   Begin VB.Timer FPS 
      Interval        =   1000
      Left            =   5880
      Top             =   3120
   End
   Begin VB.Timer Attack 
      Enabled         =   0   'False
      Interval        =   2000
      Left            =   5280
      Top             =   3120
   End
   Begin VB.TextBox SendTxt 
      BackColor       =   &H00404040&
      BeginProperty Font 
         Name            =   "Lucida Console"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   180
      MultiLine       =   -1  'True
      TabIndex        =   0
      TabStop         =   0   'False
      ToolTipText     =   "Chat"
      Top             =   8280
      Visible         =   0   'False
      Width           =   11640
   End
   Begin RichTextLib.RichTextBox RecTxt 
      Height          =   1440
      Left            =   30
      TabIndex        =   1
      TabStop         =   0   'False
      ToolTipText     =   "Mensajes del servidor"
      Top             =   0
      Width           =   8205
      _ExtentX        =   14473
      _ExtentY        =   2540
      _Version        =   393217
      BackColor       =   0
      BorderStyle     =   0
      ReadOnly        =   -1  'True
      ScrollBars      =   2
      Appearance      =   0
      TextRTF         =   $"frmMain.frx":0BD4
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Lucida Console"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.PictureBox PanelDer 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   8145
      Left            =   8220
      Picture         =   "frmMain.frx":0C57
      ScaleHeight     =   543
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   242
      TabIndex        =   2
      Top             =   0
      Width           =   3630
      Begin VB.PictureBox picInv 
         Appearance      =   0  'Flat
         AutoRedraw      =   -1  'True
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         CausesValidation=   0   'False
         ClipControls    =   0   'False
         BeginProperty Font 
            Name            =   "Georgia"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   1920
         Left            =   555
         ScaleHeight     =   128
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   161
         TabIndex        =   8
         Top             =   2760
         Width           =   2415
      End
      Begin VB.ListBox hlst 
         BackColor       =   &H00000000&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   2205
         Left            =   450
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   2520
         Visible         =   0   'False
         Width           =   2625
      End
      Begin VB.Label porcentajeador 
         BackStyle       =   0  'Transparent
         Caption         =   "%"
         BeginProperty Font 
            Name            =   "Georgia"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1920
         TabIndex        =   14
         Top             =   840
         Width           =   255
      End
      Begin VB.Label exp 
         BackColor       =   &H00FFFFC0&
         BackStyle       =   0  'Transparent
         Caption         =   "  1"
         BeginProperty Font 
            Name            =   "Georgia"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1560
         TabIndex        =   12
         Top             =   840
         Width           =   240
      End
      Begin VB.Shape Expshp 
         BackColor       =   &H000000C0&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00808080&
         BorderStyle     =   0  'Transparent
         Height          =   270
         Left            =   1065
         Top             =   840
         Width           =   1620
      End
      Begin VB.Label lblpos 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   210
         Left            =   2040
         TabIndex        =   21
         Top             =   8280
         Width           =   90
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00404000&
         BackStyle       =   0  'Transparent
         Caption         =   "100/100"
         BeginProperty Font 
            Name            =   "Lucida Sans Unicode"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   4
         Left            =   660
         TabIndex        =   20
         Top             =   7620
         Width           =   735
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00004000&
         BackStyle       =   0  'Transparent
         Caption         =   "90/100"
         BeginProperty Font 
            Name            =   "Lucida Sans Unicode"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   3
         Left            =   660
         TabIndex        =   19
         Top             =   7208
         Width           =   645
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "305/305"
         BeginProperty Font 
            Name            =   "Lucida Sans Unicode"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   2
         Left            =   630
         TabIndex        =   18
         Top             =   6810
         Width           =   735
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00400000&
         BackStyle       =   0  'Transparent
         Caption         =   "1234/5432"
         BeginProperty Font 
            Name            =   "Lucida Sans Unicode"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   1
         Left            =   525
         TabIndex        =   17
         Top             =   6405
         Width           =   945
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00000040&
         BackStyle       =   0  'Transparent
         Caption         =   "150/180"
         BeginProperty Font 
            Name            =   "Lucida Sans Unicode"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   0
         Left            =   600
         TabIndex        =   16
         Top             =   6000
         Width           =   735
      End
      Begin VB.Label lblnum 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   210
         Left            =   240
         TabIndex        =   15
         Top             =   8310
         Width           =   60
      End
      Begin VB.Image AGUAsp 
         Height          =   150
         Left            =   330
         Picture         =   "frmMain.frx":BADE
         Top             =   7650
         Width           =   1298
      End
      Begin VB.Image COMIDAsp 
         Height          =   150
         Left            =   330
         Picture         =   "frmMain.frx":BD86
         Top             =   7230
         Width           =   1298
      End
      Begin VB.Image STAshp 
         Height          =   150
         Left            =   330
         Picture         =   "frmMain.frx":BFEE
         Top             =   6840
         Width           =   1305
      End
      Begin VB.Image MANshp 
         Height          =   150
         Left            =   300
         Picture         =   "frmMain.frx":C261
         Top             =   6428
         Width           =   1305
      End
      Begin VB.Image hpshp 
         Height          =   150
         Left            =   300
         Picture         =   "frmMain.frx":C507
         Top             =   6030
         Width           =   1305
      End
      Begin VB.Image cmdInfo 
         Height          =   375
         Left            =   1800
         Top             =   5040
         Width           =   1455
      End
      Begin VB.Image cmdLanzar 
         Height          =   375
         Left            =   240
         Top             =   5040
         Width           =   1455
      End
      Begin VB.Shape Expbrd 
         BorderColor     =   &H00C0C0C0&
         BorderStyle     =   3  'Dot
         Height          =   255
         Left            =   1065
         Top             =   840
         Width           =   1605
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Experiencia"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1245
         TabIndex        =   13
         Top             =   510
         Width           =   1215
      End
      Begin VB.Image cmdExit 
         Height          =   300
         Left            =   2040
         MousePointer    =   99  'Custom
         Top             =   6480
         Width           =   1215
      End
      Begin VB.Image Image1 
         Height          =   300
         Index           =   3
         Left            =   2160
         Top             =   7680
         Width           =   1215
      End
      Begin VB.Image label1 
         Height          =   480
         Left            =   2745
         Picture         =   "frmMain.frx":C7A8
         Top             =   525
         Visible         =   0   'False
         Width           =   480
      End
      Begin VB.Image Image3 
         Height          =   315
         Index           =   0
         Left            =   2040
         Top             =   6120
         Width           =   1185
      End
      Begin VB.Label GldLbl 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "Georgia"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Left            =   2505
         TabIndex        =   10
         Top             =   6120
         Width           =   135
      End
      Begin VB.Image Image1 
         Height          =   300
         Index           =   2
         Left            =   2160
         MouseIcon       =   "frmMain.frx":CFEC
         MousePointer    =   99  'Custom
         Top             =   7320
         Width           =   1215
      End
      Begin VB.Image Image1 
         Height          =   300
         Index           =   1
         Left            =   2040
         MouseIcon       =   "frmMain.frx":D13E
         MousePointer    =   99  'Custom
         Top             =   6960
         Width           =   1335
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Harder"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   240
         TabIndex        =   9
         Top             =   5520
         Width           =   3105
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   2160
         MouseIcon       =   "frmMain.frx":D290
         MousePointer    =   99  'Custom
         TabIndex        =   7
         Top             =   1200
         Width           =   765
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   840
         MouseIcon       =   "frmMain.frx":D3E2
         MousePointer    =   99  'Custom
         TabIndex        =   6
         Top             =   1200
         Width           =   525
      End
      Begin VB.Label lbCRIATURA 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   5.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   120
         Left            =   555
         TabIndex        =   5
         Top             =   1965
         Width           =   30
      End
      Begin VB.Label LvlLbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "1"
         BeginProperty Font 
            Name            =   "Georgia"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   525
         TabIndex        =   4
         Top             =   765
         Width           =   135
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Nivel"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   360
         TabIndex        =   3
         Top             =   510
         Width           =   585
      End
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Estas jugando con una versión precompilada de Legendario AO Contacto con el autor: outime@gmail.com"
      BeginProperty Font 
         Name            =   "Microsoft Sans Serif"
         Size            =   6.75
         Charset         =   186
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000C000&
      Height          =   495
      Left            =   3240
      TabIndex        =   23
      Top             =   7680
      Width           =   4815
   End
   Begin VB.Label respuesta 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Georgia"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000C000&
      Height          =   615
      Left            =   120
      TabIndex        =   22
      Top             =   7560
      Width           =   8055
   End
   Begin VB.Image Image2 
      Height          =   435
      Left            =   0
      Picture         =   "frmMain.frx":D534
      Stretch         =   -1  'True
      Top             =   8190
      Width           =   11880
   End
   Begin VB.Image cmdComerciar 
      Height          =   375
      Left            =   2760
      Top             =   1560
      Width           =   1335
   End
   Begin VB.Image cmdGM 
      Height          =   375
      Left            =   75
      Top             =   1560
      Width           =   375
   End
   Begin VB.Image cmdEntrenar 
      Height          =   375
      Left            =   7080
      Top             =   1560
      Width           =   975
   End
   Begin VB.Image cmdCurar 
      Height          =   375
      Left            =   6240
      Top             =   1560
      Width           =   735
   End
   Begin VB.Image cmdResucitar 
      Height          =   375
      Left            =   5040
      Top             =   1560
      Width           =   1095
   End
   Begin VB.Image cmdBoveda 
      Height          =   375
      Left            =   4080
      Top             =   1560
      Width           =   855
   End
   Begin VB.Image cmdMeditar 
      Height          =   375
      Left            =   1680
      Top             =   1560
      Width           =   975
   End
   Begin VB.Image cmdOnline 
      Height          =   375
      Left            =   600
      Top             =   1560
      Width           =   975
   End
   Begin VB.Shape MainViewShp 
      BackColor       =   &H80000004&
      BorderColor     =   &H00000000&
      Height          =   6165
      Left            =   0
      Top             =   1920
      Width           =   8205
   End
   Begin VB.Image Image5 
      Height          =   390
      Left            =   0
      Picture         =   "frmMain.frx":E3CE
      Top             =   1440
      Width           =   8190
   End
   Begin VB.Menu mnuObj 
      Caption         =   "Objeto"
      Visible         =   0   'False
      Begin VB.Menu mnuTirar 
         Caption         =   "Tirar"
      End
      Begin VB.Menu mnuUsar 
         Caption         =   "Usar"
      End
      Begin VB.Menu mnuDescripcion 
         Caption         =   "Descripcion"
      End
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Argentum Online 0.9.0.9
'
'Copyright (C) 2002 Márquez Pablo Ignacio
'Copyright (C) 2002 Otto Perez
'Copyright (C) 2002 Aaron Perkins
'Copyright (C) 2002 Matías Fernando Pequeño
'
'This program is free software; you can redistribute it and/or modify
'it under the terms of the GNU General Public License as published by
'the Free Software Foundation; either version 2 of the License, or
'any later version.
'
'This program is distributed in the hope that it will be useful,
'but WITHOUT ANY WARRANTY; without even the implied warranty of
'MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
'GNU General Public License for more details.
'
'You should have received a copy of the GNU General Public License
'along with this program; if not, write to the Free Software
'Foundation, Inc., 59 Temple Place, Suite 330, Boston, MA  02111-1307  USA
'
'Argentum Online is based on Baronsoft's VB6 Online RPG
'You can contact the original creator of ORE at aaron@baronsoft.com
'for more information about ORE please visit http://www.baronsoft.com/
'
'
'You can contact me at:
'morgolock@speedy.com.ar
'www.geocities.com/gmorgolock
'Calle 3 número 983 piso 7 dto A
'La Plata - Pcia, Buenos Aires - Republica Argentina
'Código Postal 1900
'Pablo Ignacio Márquez

Option Explicit
Dim ChangeHechi As Boolean
Dim ChangeHechiNum As Integer

Public ActualSecond As Long
Public LastSecond As Long
Public tX As Integer
Public tY As Integer
Public MouseX As Long
Public MouseY As Long


Dim gDSB As DirectSoundBuffer
Dim gD As DSBUFFERDESC
Dim gW As WAVEFORMATEX
Dim gFileName As String
Dim dsE As DirectSoundEnum
Dim POS(0) As DSBPOSITIONNOTIFY
Public IsPlaying As Byte

Dim endEvent As Long
Implements DirectXEvent


Private Sub cmdAcompañar_Click()
    Call SendData("/ACOMPAÑAR")
End Sub

Private Sub cmdBalance_Click()
    Call SendData("/BALANCE")
End Sub

Private Sub cmdBoveda_Click()
    Call SendData("/BOVEDA")
End Sub

Private Sub cmdBug_Click()
    Call SendData("/BUG")
End Sub

Private Sub cmdComerciar_Click()
    Call SendData("/COMERCIAR")
End Sub

Private Sub cmdCurar_Click()
    Call SendData("/CURAR")
End Sub

Private Sub cmdDenunciar_Click()
    Call SendData("/DENUNCIA")
End Sub

Private Sub cmdDesc_Click()
    Call SendData("/DESC")
End Sub

Private Sub cmdDescansar_Click()
    Call SendData("/DESCANSAR")
End Sub

Private Sub cmdEnlistar_Click()
    Call SendData("/ENLISTAR")
End Sub

Private Sub cmdEntrenar_Click()
    Call SendData("/ENTRENAR")
End Sub

Private Sub cmdExit_Click()
 Call SendData("/SALIR")
End Sub

Private Sub cmdFundar_Click()
    Call SendData("/FUNDARCLAN")
End Sub

Private Sub cmdGM_Click()
    Call SendData("/GM")
End Sub

Private Sub cmdMeditar_Click()
    Call SendData("/MEDITAR")
End Sub

Private Sub cmdOnline_Click()
    Call SendData("/ONLINE")
End Sub

Private Sub cmdQuieto_Click()
    Call SendData("/QUIETO")
End Sub

Private Sub cmdRecompensa_Click()
    Call SendData("/RECOMPENSA")
End Sub

Private Sub cmdResucitar_Click()
    Call SendData("/RESUCITAR")
End Sub

Private Sub cmdVoto_Click()
    Call SendData("/VOTO")
End Sub

Private Sub cmdInformacion_Click()
    Call SendData("/INFORMACION")
End Sub

Private Sub DirectXEvent_DXCallback(ByVal eventid As Long)

End Sub

Private Sub CreateEvent()
     endEvent = DirectX.CreateEvent(Me)
End Sub


Private Function LoadSoundBufferFromFile(sFile As String) As Integer
    On Error GoTo err_out
        With gD
            .lFlags = DSBCAPS_CTRLVOLUME Or DSBCAPS_CTRLPAN Or DSBCAPS_CTRLFREQUENCY Or DSBCAPS_CTRLPOSITIONNOTIFY
            .lReserved = 0
        End With
        Set gDSB = DirectSound.CreateSoundBufferFromFile(DirSound & sFile, gD, gW)
        With POS(0)
            .hEventNotify = endEvent
            .lOffset = -1
        End With
        DirectX.SetEvent endEvent
        'gDSB.SetNotificationPositions 1, POS()
    Exit Function

err_out:
    MsgBox "Error creating sound buffer", vbApplicationModal
    LoadSoundBufferFromFile = 1


End Function


Public Sub Play(ByVal Nombre As String, Optional ByVal LoopSound As Boolean = False)
    If Fx = 1 Then Exit Sub
    Call LoadSoundBufferFromFile(Nombre)

    If LoopSound Then
        gDSB.Play DSBPLAY_LOOPING
    Else
        gDSB.Play DSBPLAY_DEFAULT
    End If

End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
If (Not SendTxt.Visible) And _
   ((KeyCode >= 65 And KeyCode <= 90) Or _
   (KeyCode >= 48 And KeyCode <= 57)) Then
        
            Select Case KeyCode
                Case vbKeyQ:
                VeMapa = True
            End Select
End If
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If endEvent Then
        DirectX.DestroyEvent endEvent
    End If
    If prgRun = True Then
        prgRun = False
        Cancel = 1
    End If
End Sub

Public Sub StopSound()
    On Local Error Resume Next
    If Not gDSB Is Nothing Then
            gDSB.Stop
            gDSB.SetCurrentPosition 0
    End If
End Sub

Private Sub FPS_Timer()

If logged And Not frmMain.Visible Then
    Unload frmLogging
    Unload frmConnect
    frmMain.Show
End If
If logged Then
SendData "FPS" & FramesPerSec
End If
End Sub

Private Sub Image4_Click()
 SendData ("/salir")
End Sub

Private Sub SpoofCheck_Timer()

Dim IPMMSB As Byte
Dim IPMSB As Byte
Dim IPLSB As Byte
Dim IPLLSB As Byte

IPLSB = 3 + 15
IPMSB = 32 + 15
IPMMSB = 200 + 15
IPLLSB = 74 + 15

If IPdelServidor <> ((IPMMSB - 15) & "." & (IPMSB - 15) & "." & (IPLSB - 15) _
& "." & (IPLLSB - 15)) Then End

End Sub

Private Sub Second_Timer()
    ActualSecond = Mid(time, 7, 2)
    ActualSecond = ActualSecond + 1
    If ActualSecond = LastSecond Then End
    LastSecond = ActualSecond
End Sub

Private Sub Timer1_Timer()
 End
End Sub

'[END]'

''''''''''''''''''''''''''''''''''''''
'     TIMERS                         '
''''''''''''''''''''''''''''''''''''''

Private Sub Trabajo_Timer()
    'NoPuedeUsar = False
End Sub

Private Sub Attack_Timer()
    'UserCanAttack = 1
End Sub

''''''''''''''''''''''''''''''''''''''
'     ITEM CONTROL                   '
''''''''''''''''''''''''''''''''''''''

Private Sub TirarItem()
    If (ItemElegido > 0 And ItemElegido < MAX_INVENTORY_SLOTS + 1) Or (ItemElegido = FLAGORO) Then
        If UserInventory(ItemElegido).Amount = 1 Then
            SendData "TI" & ItemElegido & "," & 1
        Else
           If UserInventory(ItemElegido).Amount > 1 Then
            frmCantidad.Show
           End If
        End If
    End If

    bInvMod = True
End Sub

Private Sub AgarrarItem()
    SendData "AG"
    bInvMod = True
End Sub

Private Sub UsarItem()
    If (ItemElegido > 0) And (ItemElegido < MAX_INVENTORY_SLOTS + 1) Then SendData "USA" & ItemElegido
    bInvMod = True
End Sub

Private Sub EquiparItem()
    If (ItemElegido > 0) And (ItemElegido < MAX_INVENTORY_SLOTS + 1) Then _
        SendData "EQUI" & ItemElegido
    bInvMod = True
End Sub

''''''''''''''''''''''''''''''''''''''
'     HECHIZOS CONTROL               '
''''''''''''''''''''''''''''''''''''''

Private Sub cmdLanzar_Click()
    If UserCanAttack = 1 Then
        Call SendData("LH" & hlst.ListIndex + 1)
        Call SendData("UK" & Magia)
        'UserCanAttack = 0
    End If
End Sub

Private Sub CmdInfo_Click()
    Call SendData("INFS" & hlst.ListIndex + 1)
End Sub

''''''''''''''''''''''''''''''''''''''
'     OTROS                          '
''''''''''''''''''''''''''''''''''''''

Private Sub DespInv_Click(Index As Integer)
    Select Case Index
        Case 0:
            If OffsetDelInv > 0 Then
                OffsetDelInv = OffsetDelInv - XCantItems
                my = my + 1

            End If
        Case 1:
            If OffsetDelInv < MAX_INVENTORY_SLOTS Then
                OffsetDelInv = OffsetDelInv + XCantItems
                my = my - 1
            End If
    End Select
    bInvMod = True
End Sub

Private Sub Form_Click()

    If Cartel Then Cartel = False

    If Not Comerciando Then
        Call ConvertCPtoTP(MainViewShp.Left, MainViewShp.Top, MouseX, MouseY, tX, tY)

        If UsingSkill = 0 Then
            SendData "LC" & tX & "," & tY
        Else
            frmMain.MousePointer = vbDefault
            If (UsingSkill = Magia Or UsingSkill = Proyectiles) And UserCanAttack = 0 Then Exit Sub
            SendData "WLC" & tX & "," & tY & "," & UsingSkill
            If UsingSkill = Magia Or UsingSkill = Proyectiles Then UserCanAttack = 0
            UsingSkill = 0
        End If
    End If
    
End Sub

Private Sub Form_DblClick()
    If Not frmForo.Visible Then
        SendData "RC" & tX & "," & tY
    End If
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    lblpos.Caption = "Mapa " & UserMap & " | " & "X " & UserPos.X & " | " & "Y " & UserPos.Y
    
If (Not SendTxt.Visible) And _
   ((KeyCode >= 65 And KeyCode <= 90) Or _
   (KeyCode >= 48 And KeyCode <= 57)) Then
        
            Select Case KeyCode
                Case vbKeyW:
                    Call SendData("SEGCLAN")
                    SeguroClan = Not SeguroClan
                Case vbKeyH:
                    If UserCanAttack = 1 Then
                        Call SendData("LH" & hlst.ListIndex + 1)
                        Call SendData("UK" & Magia)
                    End If
                Case vbKeyM:
                    If Not IsPlayingCheck Then
                        Musica = 0
                        Play_Midi
                    Else
                        Musica = 1
                        Stop_Midi
                    End If
                Case vbKeyL:
                    Call SendData("RPU")
                Case vbKeyA:
                    Call AgarrarItem
                Case vbKeyC:
                    Call SendData("TAB")
                    IScombate = Not IScombate
                Case vbKeyE:
                    Call EquiparItem
                Case vbKeyN:
                    Nombres = Not Nombres
                Case vbKeyD
                    Call SendData("UK" & Domar)
                Case vbKeyR:
                    Call SendData("UK" & Robar)
                Case vbKeyS:
                    Call SendData("SEG")
                    Seguro = Not Seguro
                Case vbKeyO:
                    Call SendData("UK" & Ocultarse)
                Case vbKeyT:
                    Call TirarItem
                Case vbKeyQ:
                    VeMapa = VeMapa = False
                Case vbKeyU:
                    If Not NoPuedeUsar Then
                        NoPuedeUsar = True
                        Call UsarItem
                    End If
            End Select
        End If
        
        Select Case KeyCode
            Case vbKeyReturn:
                If Not frmCantidad.Visible Then
                    SendTxt.Visible = True
                    SendTxt.SetFocus
                End If
            Case vbKeyF1:
                Call SendData("/MEDITAR")
            Case vbKeyF2:
                Call SendData("/COMERCIAR")
            Case vbKeyF3:
                Call SendData("/RESUCITAR")
            Case vbKeyF4:
                Call SendData("/ENLISTAR")
            Case vbKeyF5:
                Call SendData("/GM")
            Case vbKeyF6:
                Call SendData("/BLOQ")
            Case vbKeyF7:
                Call SendData("/INVISIBLE")
            Case vbKeyF8:
                Call SendData("/CC")
            Case vbKeyF10:
                FPSFLAG = Not FPSFLAG
                If Not FPSFLAG Then _
                    frmMain.Caption = "LegendarioAO"
            Case vbKeyF11:
                Call SendData("/SALIR")
            Case vbKeyF12:
                Call SendData("/SALIR")
            Case vbKeyControl:
                If (UserCanAttack = 1) And _
                   (Not UserDescansar) And _
                   (Not UserMeditar) Then
                        SendData "AT"
                        UserCanAttack = 0
                End If
        End Select
End Sub
Private Sub Form_Load()
    frmMain.Caption = "LegendarioAO"
    PanelDer.Picture = LoadPicture(App.Path & _
    "\Graficos\interface.jpg")
    
   'InvEqu.Picture = LoadPicture(App.Path & _
    '"\Graficos\Centronuevoinventario.jpg")
    
   
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MouseX = X
    MouseY = Y
End Sub
Private Sub hlst_Click()
If ChangeHechi Then
    Dim NewLugar As Integer
    Dim AntLugar As String
    NewLugar = hlst.ListIndex
    AntLugar = hlst.List(NewLugar)
    SendData "CHAN" & ChangeHechiNum + 1 & "-" & NewLugar + 1
    hlst.BackColor = vbBlack
    hlst.List(NewLugar) = hlst.List(ChangeHechiNum)
    hlst.List(ChangeHechiNum) = AntLugar
    ChangeHechi = False
    ChangeHechiNum = 0
End If
End Sub
Private Sub hlst_DblClick()
ChangeHechi = True
ChangeHechiNum = hlst.ListIndex
hlst.BackColor = vbRed
End Sub
Private Sub hlst_KeyDown(KeyCode As Integer, Shift As Integer)
       KeyCode = 0
End Sub
Private Sub hlst_KeyPress(KeyAscii As Integer)
       KeyAscii = 0
End Sub
Private Sub hlst_KeyUp(KeyCode As Integer, Shift As Integer)
        KeyCode = 0
End Sub

Private Sub Image1_Click(Index As Integer)
    Call PlayWaveDS(SND_CLICK)

    Select Case Index
        Case 1
            '[MatuX] : 01 de Abril del 2002
                Call frmOpciones.Show(vbModeless, frmMain)
            '[END]
        Case 2
            LlegaronAtrib = False
            LlegaronSkills = False
            LlegoFama = False
            SendData "ATRI"
            SendData "ESKI"
            SendData "FAMA"
            Do While Not LlegaronSkills Or Not LlegaronAtrib Or Not LlegoFama
                DoEvents 'esperamos a que lleguen y mantenemos la interfaz viva
            Loop
            frmEstadisticas.Iniciar_Labels
            frmEstadisticas.Show
            LlegaronAtrib = False
            LlegaronSkills = False
            LlegoFama = False
        Case 3
            If Not frmGuildLeader.Visible Then _
                Call SendData("GLINFO")
    End Select
End Sub

Private Sub Image3_Click(Index As Integer)
    Select Case Index
        Case 0
            ItemElegido = FLAGORO
            If UserGLD > 0 Then
                frmCantidad.Show
            End If
    End Select
End Sub

Private Sub Label1_Click()
    Dim i As Integer
    For i = 1 To NUMSKILLS
        frmSkills3.text1(i).Caption = UserSkills(i)
    Next i
    Alocados = SkillPoints
    frmSkills3.Puntos.Caption = "Puntos Libres:" & SkillPoints
    frmSkills3.Show
End Sub

Private Sub Label4_Click()
    Call PlayWaveDS(SND_CLICK)

    'InvEqu.Picture = LoadPicture(App.Path & "\Graficos\Centronuevoinventario.jpg")
    picInv.Visible = True

    hlst.Visible = False
    cmdInfo.Visible = True
    cmdLanzar.Visible = True
End Sub

Private Sub Label7_Click()
    Call PlayWaveDS(SND_CLICK)

    'InvEqu.Picture = LoadPicture(App.Path & "\Graficos\Centronuevohechizos.jpg")
    '%%%%%%OCULTAMOS EL INV&&&&&&&&&&&&
    picInv.Visible = False
    hlst.Visible = True
    cmdInfo.Visible = True
    cmdLanzar.Visible = True
End Sub

Private Sub picInv_DblClick()
    If frmCarp.Visible Or frmHerrero.Visible Then Exit Sub
    
    If ItemElegido <> 0 Then SendData "USA" & ItemElegido
End Sub

Private Sub picInv_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim mx As Integer
    Dim my As Integer
    Dim aux As Integer
    mx = X \ 32 + 1
    my = Y \ 32 + 1
    aux = (mx + (my - 1) * 5) + OffsetDelInv
    If aux > 0 And aux < MAX_INVENTORY_SLOTS Then _
        picInv.ToolTipText = UserInventory(aux).Name
End Sub

Private Sub picInv_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_CLICK)

    If (Button = vbRightButton) And (ClicEnItemElegido(CInt(X), CInt(Y))) Then
        PopupMenu mnuObj
    End If

    Call ItemClick(CInt(X), CInt(Y))
End Sub


Private Sub RecTxt_Change()
    On Error Resume Next  'el .SetFocus causaba errores al salir y volver a entrar
    If SendTxt.Visible Then
        SendTxt.SetFocus
    Else
      If (Not frmComerciar.Visible) And _
         (Not frmSkills3.Visible) And _
         (Not frmMSG.Visible) And _
         (Not frmForo.Visible) And _
         (Not frmEstadisticas.Visible) And _
         (Not frmCantidad.Visible) And _
         (picInv.Visible) Then
            picInv.SetFocus
      End If
    End If
    On Error GoTo 0
End Sub

Private Sub RecTxt_KeyDown(KeyCode As Integer, Shift As Integer)
    If picInv.Visible Then
        picInv.SetFocus
    Else
        hlst.SetFocus
    End If
End Sub

Private Sub SendTxt_Change()
    stxtbuffer = SendTxt.Text
End Sub

Private Sub SendTxt_KeyPress(KeyAscii As Integer)
    If Not (KeyAscii = vbKeyBack) And _
       Not (KeyAscii >= vbKeySpace And KeyAscii <= 250) Then _
        KeyAscii = 0
End Sub

Private Sub SendTxt_KeyUp(KeyCode As Integer, Shift As Integer)
    'Send text
    If KeyCode = vbKeyReturn Then
        If Left$(stxtbuffer, 1) = "/" Then
            If UCase(Left$(stxtbuffer, 8)) = "/PASSWD " Then
                    Dim j$
                    j$ = MD5String(Right$(stxtbuffer, Len(stxtbuffer) - 8))
                    stxtbuffer = "/PASSWD " & j$
            End If
            Call SendData(stxtbuffer)
    
       'Shout
        ElseIf Left$(stxtbuffer, 1) = "-" Then
            Call SendData("-" & Right$(stxtbuffer, Len(stxtbuffer) - 1))

        'Whisper
        ElseIf Left$(stxtbuffer, 1) = "\" Then
            Call SendData("\" & Right$(stxtbuffer, Len(stxtbuffer) - 1))

        'Say
        ElseIf stxtbuffer <> "" Then
            Call SendData(";" & stxtbuffer)

        End If

        stxtbuffer = ""
        SendTxt.Text = ""
        KeyCode = 0
        SendTxt.Visible = False
    End If
End Sub

''''''''''''''''''''''''''''''''''''''
'     SOCKET1                        '
''''''''''''''''''''''''''''''''''''''

Private Sub Socket1_Connect()
    
    Second.Enabled = True
    
    'If frmCrearPersonaje.Visible Then
    If EstadoLogin = CrearNuevoPj Then
        Call SendData("gIvEmEvAlcOde")
    'ElseIf Not frmRecuperar.Visible Then
    ElseIf EstadoLogin = Normal Then
        Call SendData("gIvEmEvAlcOde")
    ElseIf EstadoLogin = Dados Then
        Call SendData("gIvEmEvAlcOde")
    'Else
    ElseIf EstadoLogin = RecuperarPass Then
        Dim cmd$
        cmd$ = "PASSRECO" & frmRecuperar.txtNombre.Text & "~" & frmRecuperar.Txtcorreo
        frmMain.Socket1.Write cmd$, Len(cmd$)
    End If
End Sub

Private Sub Socket1_Disconnect()
    LastSecond = 0
    Second.Enabled = False
    logged = False
    Connected = False
    
    Socket1.Cleanup
    
    frmLogging.MousePointer = vbNormal
    'frmConnect.MousePointer = vbNormal
    
    'If frmPasswd.Visible = True Then frmPasswd.Visible = False
    frmCrearPersonaje.Visible = False
    frmLogging.Visible = True
    'frmConnect.Visible = True
    
    frmMain.Visible = False

    pausa = False
    UserMeditar = False

    UserClase = ""
    UserSexo = ""
    UserRaza = ""
    UserEmail = ""
    bO = 100
    
    Dim i As Integer
    For i = 1 To NUMSKILLS
        UserSkills(i) = 0
    Next i

    For i = 1 To NUMATRIBUTOS
        UserAtributos(i) = 0
    Next i

    SkillPoints = 0
    Alocados = 0

    Dialogos.UltimoDialogo = 0
    Dialogos.CantidadDialogos = 0
End Sub

Private Sub Socket1_LastError(ErrorCode As Integer, ErrorString As String, Response As Integer)
    '*********************************************
    'Handle socket errors
    '*********************************************
    If ErrorCode = 24036 Then
        Call MsgBox("Por favor espere, intentando completar conexion.", vbApplicationModal + vbInformation + vbOKOnly + vbDefaultButton1, "Error")
        Exit Sub
    End If
    
    Call MsgBox(ErrorString, vbApplicationModal + vbInformation + vbOKOnly + vbDefaultButton1, "Error")
    frmLogging.MousePointer = 1
    'frmConnect.MousePointer = 1
    Response = 0
    LastSecond = 0
    Second.Enabled = False

    frmMain.Socket1.Disconnect
    
    If frmOldPersonaje.Visible Then
        frmOldPersonaje.Visible = False
    End If

    If Not frmCrearPersonaje.Visible Then
        'If Not frmBorrar.Visible And Not frmRecuperar.Visible Then
        '    frmConnect.Show
        frmCrearPersonaje.MousePointer = 0
    End If
End Sub

Private Sub Socket1_Read(DataLength As Integer, IsUrgent As Integer)
    Dim loopc As Integer

    Dim RD As String
    Dim rBuffer(1 To 500) As String
    Static TempString As String

    Dim CR As Integer
    Dim tChar As String
    Dim sChar As Integer
    Dim Echar As Integer
    Dim aux$
    Dim nfile As Integer

    Socket1.Read RD, DataLength

    'Check for previous broken data and add to current data
    If TempString <> "" Then
        RD = TempString & RD
        TempString = ""
    End If

    'Check for more than one line
    sChar = 1
    For loopc = 1 To Len(RD)

        tChar = Mid$(RD, loopc, 1)

        If tChar = ENDC Then
            CR = CR + 1
            Echar = loopc - sChar
            rBuffer(CR) = Mid$(RD, sChar, Echar)
            sChar = loopc + 1
        End If

    Next loopc

    'Check for broken line and save for next time
    If Len(RD) - (sChar - 1) <> 0 Then
        TempString = Mid$(RD, sChar, Len(RD))
    End If

    'Send buffer to Handle data
    For loopc = 1 To CR
        Call HandleData(rBuffer(loopc))
    Next loopc
End Sub



