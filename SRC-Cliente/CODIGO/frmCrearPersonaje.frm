VERSION 5.00
Begin VB.Form frmCrearPersonaje 
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   9000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   MouseIcon       =   "frmCrearPersonaje.frx":0000
   MousePointer    =   4  'Icon
   ScaleHeight     =   600
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   800
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox lstProfesion 
      BackColor       =   &H00404040&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   315
      ItemData        =   "frmCrearPersonaje.frx":08CA
      Left            =   8760
      List            =   "frmCrearPersonaje.frx":0901
      Style           =   2  'Dropdown List
      TabIndex        =   23
      Top             =   3675
      Width           =   1980
   End
   Begin VB.ComboBox lstGenero 
      BackColor       =   &H00404040&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   315
      ItemData        =   "frmCrearPersonaje.frx":0981
      Left            =   8400
      List            =   "frmCrearPersonaje.frx":098B
      Style           =   2  'Dropdown List
      TabIndex        =   22
      Top             =   2760
      Width           =   1860
   End
   Begin VB.ComboBox lstRaza 
      BackColor       =   &H00404040&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   315
      ItemData        =   "frmCrearPersonaje.frx":099E
      Left            =   8040
      List            =   "frmCrearPersonaje.frx":09B1
      Style           =   2  'Dropdown List
      TabIndex        =   21
      Top             =   1920
      Width           =   1860
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Versión precompilada de OpenLegendarioAO - outime@gmail.com - http://sourceforge.net/projects/legendarioao"
      ForeColor       =   &H80000014&
      Height          =   1335
      Left            =   3120
      TabIndex        =   39
      Top             =   5520
      Width           =   3495
   End
   Begin VB.Label lbFuerza 
      BackStyle       =   0  'Transparent
      Caption         =   "10"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   375
      Left            =   9705
      TabIndex        =   38
      Top             =   5160
      Width           =   375
   End
   Begin VB.Label lbInteligencia 
      BackStyle       =   0  'Transparent
      Caption         =   "10"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   375
      Left            =   9705
      TabIndex        =   37
      Top             =   6195
      Width           =   375
   End
   Begin VB.Label lbCarisma 
      BackStyle       =   0  'Transparent
      Caption         =   "10"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   375
      Left            =   9705
      TabIndex        =   36
      Top             =   6660
      Width           =   375
   End
   Begin VB.Label lbConstitucion 
      BackStyle       =   0  'Transparent
      Caption         =   "10"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   375
      Left            =   9705
      TabIndex        =   35
      Top             =   7200
      Width           =   375
   End
   Begin VB.Label lbAgilidad 
      BackStyle       =   0  'Transparent
      Caption         =   "10"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   375
      Left            =   9705
      TabIndex        =   34
      Top             =   5685
      Width           =   375
   End
   Begin VB.Image Image12 
      Height          =   495
      Left            =   600
      Top             =   8280
      Width           =   1575
   End
   Begin VB.Image Image11 
      Height          =   615
      Left            =   9120
      Top             =   8160
      Width           =   2295
   End
   Begin VB.Image Image10 
      Height          =   375
      Left            =   9240
      Top             =   7200
      Width           =   375
   End
   Begin VB.Image Image9 
      Height          =   135
      Left            =   10200
      Top             =   7320
      Width           =   255
   End
   Begin VB.Image Image8 
      Height          =   135
      Left            =   10200
      Top             =   6720
      Width           =   255
   End
   Begin VB.Image Image7 
      Height          =   255
      Left            =   9240
      Top             =   6720
      Width           =   375
   End
   Begin VB.Image Image6 
      Height          =   255
      Left            =   10200
      Top             =   6240
      Width           =   255
   End
   Begin VB.Image Image5 
      Height          =   255
      Left            =   9240
      Top             =   6240
      Width           =   375
   End
   Begin VB.Image Image4 
      Height          =   135
      Left            =   10200
      Top             =   5760
      Width           =   255
   End
   Begin VB.Image Image3 
      Height          =   375
      Left            =   9240
      Top             =   5640
      Width           =   375
   End
   Begin VB.Image Image2 
      Height          =   255
      Left            =   10200
      Top             =   5160
      Width           =   255
   End
   Begin VB.Image Image1 
      Height          =   255
      Left            =   9240
      Top             =   5160
      Width           =   375
   End
   Begin VB.Label Cosa7 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Height          =   495
      Left            =   600
      TabIndex        =   33
      Top             =   8280
      Width           =   1575
   End
   Begin VB.Label Cosa6 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Height          =   495
      Left            =   9120
      TabIndex        =   32
      Top             =   8280
      Width           =   2295
   End
   Begin VB.Label Cosa5 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Script"
         Size            =   30.75
         Charset         =   255
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   615
      Left            =   360
      TabIndex        =   31
      Top             =   7560
      Width           =   4815
   End
   Begin VB.Label Cosa4 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Script"
         Size            =   30.75
         Charset         =   255
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   615
      Left            =   480
      TabIndex        =   30
      Top             =   6240
      Width           =   4695
   End
   Begin VB.Label Cosa3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Script"
         Size            =   30.75
         Charset         =   255
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   615
      Left            =   360
      TabIndex        =   29
      Top             =   4800
      Width           =   4695
   End
   Begin VB.Label Cosa2 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Script"
         Size            =   30.75
         Charset         =   255
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   615
      Left            =   360
      TabIndex        =   28
      Top             =   3480
      Width           =   4695
   End
   Begin VB.Image command1 
      Height          =   120
      Index           =   38
      Left            =   7080
      MouseIcon       =   "frmCrearPersonaje.frx":09DE
      MousePointer    =   99  'Custom
      Top             =   6480
      Width           =   135
   End
   Begin VB.Image command1 
      Height          =   105
      Index           =   36
      Left            =   7080
      MouseIcon       =   "frmCrearPersonaje.frx":0B30
      MousePointer    =   99  'Custom
      Top             =   5880
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   34
      Left            =   7080
      MouseIcon       =   "frmCrearPersonaje.frx":0C82
      MousePointer    =   99  'Custom
      Top             =   6840
      Width           =   135
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   12
      Left            =   7080
      MouseIcon       =   "frmCrearPersonaje.frx":0DD4
      MousePointer    =   99  'Custom
      Top             =   5520
      Width           =   165
   End
   Begin VB.Image command1 
      Height          =   150
      Index           =   8
      Left            =   7080
      MouseIcon       =   "frmCrearPersonaje.frx":0F26
      MousePointer    =   99  'Custom
      Top             =   4800
      Width           =   195
   End
   Begin VB.Image command1 
      Height          =   150
      Index           =   6
      Left            =   7080
      MouseIcon       =   "frmCrearPersonaje.frx":1078
      MousePointer    =   99  'Custom
      Top             =   5160
      Width           =   180
   End
   Begin VB.Image command1 
      Height          =   150
      Index           =   2
      Left            =   7035
      MouseIcon       =   "frmCrearPersonaje.frx":11CA
      MousePointer    =   99  'Custom
      Top             =   6135
      Width           =   195
   End
   Begin VB.Label txtNombre 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Script"
         Size            =   33
         Charset         =   255
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   2640
      TabIndex        =   27
      Top             =   1800
      Width           =   3735
   End
   Begin VB.Label lbAtri 
      AutoSize        =   -1  'True
      BackColor       =   &H80000007&
      BackStyle       =   0  'Transparent
      Caption         =   "0"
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
      Height          =   330
      Left            =   7170
      TabIndex        =   26
      Top             =   7650
      Width           =   645
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "+3"
      ForeColor       =   &H00FFFF80&
      Height          =   195
      Left            =   1140
      TabIndex        =   25
      Top             =   4380
      Visible         =   0   'False
      Width           =   195
   End
   Begin VB.Label Puntos 
      AutoSize        =   -1  'True
      BackColor       =   &H80000007&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   9480
      TabIndex        =   24
      Top             =   3360
      Visible         =   0   'False
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   150
      Index           =   5
      Left            =   10080
      MouseIcon       =   "frmCrearPersonaje.frx":131C
      MousePointer    =   99  'Custom
      Top             =   7080
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   165
      Index           =   11
      Left            =   10200
      MouseIcon       =   "frmCrearPersonaje.frx":146E
      MousePointer    =   99  'Custom
      Top             =   6840
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   165
      Index           =   15
      Left            =   10200
      MouseIcon       =   "frmCrearPersonaje.frx":15C0
      MousePointer    =   99  'Custom
      Top             =   6480
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   165
      Index           =   17
      Left            =   10200
      MouseIcon       =   "frmCrearPersonaje.frx":1712
      MousePointer    =   99  'Custom
      Top             =   6120
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   165
      Index           =   21
      Left            =   10200
      MouseIcon       =   "frmCrearPersonaje.frx":1864
      MousePointer    =   99  'Custom
      Top             =   5760
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   165
      Index           =   25
      Left            =   10200
      MouseIcon       =   "frmCrearPersonaje.frx":19B6
      MousePointer    =   99  'Custom
      Top             =   5520
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   165
      Index           =   27
      Left            =   10200
      MouseIcon       =   "frmCrearPersonaje.frx":1B08
      MousePointer    =   99  'Custom
      Top             =   5160
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   165
      Index           =   1
      Left            =   10080
      MouseIcon       =   "frmCrearPersonaje.frx":1C5A
      MousePointer    =   99  'Custom
      Top             =   7440
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   0
      Left            =   10800
      MouseIcon       =   "frmCrearPersonaje.frx":1DAC
      MousePointer    =   99  'Custom
      Top             =   7440
      Width           =   180
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   4
      Left            =   10800
      MouseIcon       =   "frmCrearPersonaje.frx":1EFE
      MousePointer    =   99  'Custom
      Top             =   7080
      Width           =   195
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   10
      Left            =   10800
      MouseIcon       =   "frmCrearPersonaje.frx":2050
      MousePointer    =   99  'Custom
      Top             =   6840
      Width           =   165
   End
   Begin VB.Image command1 
      Height          =   120
      Index           =   14
      Left            =   10800
      MouseIcon       =   "frmCrearPersonaje.frx":21A2
      MousePointer    =   99  'Custom
      Top             =   6480
      Width           =   135
   End
   Begin VB.Image command1 
      Height          =   120
      Index           =   16
      Left            =   10800
      MouseIcon       =   "frmCrearPersonaje.frx":22F4
      MousePointer    =   99  'Custom
      Top             =   6120
      Width           =   135
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   20
      Left            =   10800
      MouseIcon       =   "frmCrearPersonaje.frx":2446
      MousePointer    =   99  'Custom
      Top             =   5760
      Width           =   165
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   24
      Left            =   10800
      MouseIcon       =   "frmCrearPersonaje.frx":2598
      MousePointer    =   99  'Custom
      Top             =   5520
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   120
      Index           =   26
      Left            =   10800
      MouseIcon       =   "frmCrearPersonaje.frx":26EA
      MousePointer    =   99  'Custom
      Top             =   5160
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   30
      Left            =   7080
      MouseIcon       =   "frmCrearPersonaje.frx":283C
      MousePointer    =   99  'Custom
      Top             =   7440
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   32
      Left            =   10800
      MouseIcon       =   "frmCrearPersonaje.frx":298E
      MousePointer    =   99  'Custom
      Top             =   4800
      Width           =   180
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   33
      Left            =   10200
      MouseIcon       =   "frmCrearPersonaje.frx":2AE0
      MousePointer    =   99  'Custom
      Top             =   4800
      Width           =   180
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   40
      Left            =   10800
      MouseIcon       =   "frmCrearPersonaje.frx":2C32
      MousePointer    =   99  'Custom
      Top             =   4560
      Width           =   165
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   41
      Left            =   10200
      MouseIcon       =   "frmCrearPersonaje.frx":2D84
      MousePointer    =   99  'Custom
      Top             =   4560
      Width           =   135
   End
   Begin VB.Image boton 
      Height          =   255
      Index           =   1
      Left            =   2640
      MouseIcon       =   "frmCrearPersonaje.frx":2ED6
      MousePointer    =   99  'Custom
      Top             =   8520
      Width           =   2565
   End
   Begin VB.Image boton 
      Height          =   210
      Index           =   0
      Left            =   8280
      MouseIcon       =   "frmCrearPersonaje.frx":3028
      MousePointer    =   99  'Custom
      Top             =   8520
      Width           =   3600
   End
   Begin VB.Label Skill 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   20
      Left            =   10560
      TabIndex        =   20
      Top             =   4560
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label Skill 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   19
      Left            =   6840
      TabIndex        =   19
      Top             =   6510
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label Skill 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   18
      Left            =   6840
      TabIndex        =   18
      Top             =   5835
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label Skill 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   17
      Left            =   6840
      TabIndex        =   17
      Top             =   6825
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label Skill 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   16
      Left            =   10560
      TabIndex        =   16
      Top             =   4800
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label Skill 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   15
      Left            =   6840
      TabIndex        =   15
      Top             =   7470
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label Skill 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   14
      Left            =   6840
      TabIndex        =   14
      Top             =   7800
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label Skill 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   13
      Left            =   10560
      TabIndex        =   13
      Top             =   5160
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label Skill 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   12
      Left            =   10560
      TabIndex        =   12
      Top             =   5445
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label Skill 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   11
      Left            =   6840
      TabIndex        =   11
      Top             =   4500
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label Skill 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   10
      Left            =   10560
      TabIndex        =   10
      Top             =   5775
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label Skill 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   9
      Left            =   6840
      TabIndex        =   9
      Top             =   7125
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label Skill 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   8
      Left            =   10560
      TabIndex        =   8
      Top             =   6075
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label Skill 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   7
      Left            =   10560
      TabIndex        =   7
      Top             =   6435
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label Skill 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   6
      Left            =   6840
      TabIndex        =   6
      Top             =   5505
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label Skill 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   5
      Left            =   10560
      TabIndex        =   5
      Top             =   6780
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label Skill 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   4
      Left            =   6840
      TabIndex        =   4
      Top             =   4830
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label Skill 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   3
      Left            =   6840
      TabIndex        =   3
      Top             =   5160
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label Skill 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   2
      Left            =   10560
      TabIndex        =   2
      Top             =   7080
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label Skill 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   0
      Left            =   10560
      TabIndex        =   1
      Top             =   7440
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label Skill 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   1
      Left            =   7080
      TabIndex        =   0
      Top             =   6150
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgHogar 
      Height          =   9000
      Left            =   0
      Picture         =   "frmCrearPersonaje.frx":317A
      Top             =   0
      Visible         =   0   'False
      Width           =   12000
   End
End
Attribute VB_Name = "frmCrearPersonaje"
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

Public SkillPoints As Byte

Function CheckData() As Boolean
If UserRaza = "" Then
    MsgBox "Seleccione la raza del personaje."
    Exit Function
End If

If UserSexo = "" Then
    MsgBox "Seleccione el sexo del personaje."
    Exit Function
End If

If UserClase = "" Then
    MsgBox "Seleccione la clase del personaje."
    Exit Function
End If

If UserClase = "" Then
    MsgBox "Seleccione la clase del personaje."
    Exit Function
End If

If UserHogar = "" Then
    MsgBox "Seleccione el hogar del personaje."
    Exit Function
End If

'If SkillPoints > 0 Then
 '   MsgBox "Asigne los skillpoints del personaje."
  '  Exit Function
'End If

Dim i As Integer
For i = 1 To NUMATRIBUTOS
    If UserAtributos(i) = 0 Then
        MsgBox "Los atributos del personaje son invalidos."
        Exit Function
    End If
Next i

CheckData = True


End Function

Private Sub boton_Click(Index As Integer)

Call PlayWaveDS(SND_CLICK)

Select Case Index
    Case 0
        
        Dim i As Integer
        Dim k As Object
        i = 1
        For Each k In Skill
            UserSkills(i) = k.Caption
            i = i + 1
        Next
        
        'UserName = txtNombre.Text
        
        If Right(UserName, 1) = " " Then
                UserName = RTrim(UserName)
                MsgBox "Nombre invalido, se han removido los espacios al final del nombre"
        End If
        
        UserRaza = lstRaza.List(lstRaza.ListIndex)
        UserSexo = lstGenero.List(lstGenero.ListIndex)
        UserClase = lstProfesion.List(lstProfesion.ListIndex)
        
        UserAtributos(1) = Val(lbFuerza.Caption)
        UserAtributos(2) = Val(lbInteligencia.Caption)
        UserAtributos(3) = Val(lbAgilidad.Caption)
        UserAtributos(4) = Val(lbCarisma.Caption)
        UserAtributos(5) = Val(lbConstitucion.Caption)
        
        'UserHogar = lstHogar.List(lstHogar.ListIndex)
        
        'If CheckData() Then frmPasswd.Show vbModal
        
    Case 1
        If Musica = 0 Then
            CurMidi = DirMidi & "2.mid"
            LoopMidi = 1
            Call CargarMIDI(CurMidi)
            Call Play_Midi
        End If
        
        'frmLogging.FONDO2.Picture = LoadPicture(App.Path & "\Graficos\conectar.jpg")
        Me.Visible = False
        
        
    Case 2
        Call PlayWaveDS(SND_DICE)
        Call TirarDados
      
End Select


End Sub


Function RandomNumber(ByVal LowerBound As Variant, ByVal UpperBound As Variant) As Single

Randomize Timer

RandomNumber = (UpperBound - LowerBound + 1) * Rnd + LowerBound
If RandomNumber > UpperBound Then RandomNumber = UpperBound

End Function


Private Sub TirarDados()
'lbfuerza.Caption = CInt(RandomNumber(1, 6) + RandomNumber(1, 6) + RandomNumber(1, 6))
'lbinteligencia.Caption = CInt(RandomNumber(1, 6) + RandomNumber(1, 6) + RandomNumber(1, 6))
'lbagilidad.Caption = CInt(RandomNumber(1, 6) + RandomNumber(1, 6) + RandomNumber(1, 6))
'lbcarisma.Caption = CInt(RandomNumber(1, 6) + RandomNumber(1, 6) + RandomNumber(1, 6))
'lbconstitucion.Caption = CInt(RandomNumber(1, 6) + RandomNumber(1, 6) + RandomNumber(1, 6))
Call SendData("TIRDAD")
End Sub

Private Sub Command1_Click(Index As Integer)
Call PlayWaveDS(SND_CLICK)

Dim indice
If Index Mod 2 = 0 Then
    If SkillPoints > 0 Then
        indice = Index \ 2
        Skill(indice).Caption = Val(Skill(indice).Caption) + 1
        SkillPoints = SkillPoints - 1
    End If
Else
    If SkillPoints < 10 Then
        
        indice = Index \ 2
        If Val(Skill(indice).Caption) > 0 Then
            Skill(indice).Caption = Val(Skill(indice).Caption) - 1
            SkillPoints = SkillPoints + 1
        End If
    End If
End If

Puntos.Caption = "Puntos Libres:" & SkillPoints
End Sub

Private Sub Command10_Click()
  Call PlayWaveDS(SND_CLICK)
  If Atributos = 0 Then
      MsgBox "No puedes subir más atributos de los disponibles."
  Exit Sub
  ElseIf lbConstitucion = 18 Then
  Exit Sub
  ElseIf lbConstitucion < 10 Then
    lbConstitucion.Caption = "10"
  Exit Sub
  Else
  lbConstitucion = lbConstitucion + 1
  Atributos = Atributos - 1
  lbAtri.Caption = "Atributos Libres:" & Atributos
  End If
End Sub

Private Sub Command11_Click()
  Call PlayWaveDS(SND_CLICK)
  If lbConstitucion > 18 Then
  Exit Sub
  ElseIf lbConstitucion = 10 Then
    lbConstitucion.Caption = "10"
  Exit Sub
  Else
  lbConstitucion = lbConstitucion - 1
  Atributos = Atributos + 1
  lbAtri.Caption = "Atributos Libres:" & Atributos
  End If
End Sub

Private Sub Command2_Click(Index As Integer)
  Call PlayWaveDS(SND_CLICK)
  If Atributos = 0 Then
    MsgBox "No puedes subir más atributos de los disponibles."
  Exit Sub
  ElseIf lbFuerza = 18 Then
  Exit Sub
  ElseIf lbFuerza < 10 Then
    lbFuerza.Caption = "10"
  Exit Sub
  Else
  lbFuerza = lbFuerza + 1
  Atributos = Atributos - 1
  lbAtri.Caption = "Atributos Libres:" & Atributos
  End If
End Sub

Private Sub Command3_Click()
  Call PlayWaveDS(SND_CLICK)
  If lbFuerza > 18 Then
  Exit Sub
  ElseIf lbFuerza = 10 Then
    lbFuerza.Caption = "10"
  Exit Sub
  Else
  lbFuerza = lbFuerza - 1
  Atributos = Atributos + 1
  lbAtri.Caption = "Atributos Libres:" & Atributos
  End If
End Sub

Private Sub Command4_Click()
  Call PlayWaveDS(SND_CLICK)
  If Atributos = 0 Then
    MsgBox "No puedes subir más atributos de los disponibles."
  Exit Sub
  ElseIf lbAgilidad = 18 Then
  Exit Sub
  ElseIf lbAgilidad < 10 Then
    lbAgilidad.Caption = "10"
  Exit Sub
  Else
  lbAgilidad = lbAgilidad + 1
  Atributos = Atributos - 1
  lbAtri.Caption = "Atributos Libres:" & Atributos
  End If
End Sub

Private Sub Command5_Click()
  Call PlayWaveDS(SND_CLICK)
  If lbAgilidad > 18 Then
  Exit Sub
  ElseIf lbAgilidad = 10 Then
    lbAgilidad.Caption = "10"
  Exit Sub
  Else
  lbAgilidad = lbAgilidad - 1
  Atributos = Atributos + 1
  lbAtri.Caption = "Atributos Libres:" & Atributos
  End If
End Sub

Private Sub Command6_Click()
  Call PlayWaveDS(SND_CLICK)
  If Atributos = 0 Then
    MsgBox "No puedes subir más atributos de los disponibles."
  Exit Sub
  ElseIf lbInteligencia = 18 Then
  Exit Sub
  ElseIf lbInteligencia < 10 Then
    lbInteligencia.Caption = "10"
  Exit Sub
  Else
  lbInteligencia = lbInteligencia + 1
  Atributos = Atributos - 1
  lbAtri.Caption = "Atributos Libres:" & Atributos
  End If
End Sub

Private Sub Command7_Click()
  Call PlayWaveDS(SND_CLICK)
  If lbInteligencia > 18 Then
  Exit Sub
  ElseIf lbInteligencia = 10 Then
  lbInteligencia.Caption = "10"
  Exit Sub
  Else
  lbInteligencia = lbInteligencia - 1
  Atributos = Atributos + 1
  lbAtri.Caption = "Atributos Libres:" & Atributos
  End If
End Sub

Private Sub Command8_Click()
  Call PlayWaveDS(SND_CLICK)
  If Atributos = 0 Then
    MsgBox "No puedes subir más atributos de los disponibles."
  Exit Sub
  ElseIf lbCarisma = 18 Then
  Exit Sub
  ElseIf lbCarisma < 10 Then
  lbCarisma.Caption = "10"
  Exit Sub
  Else
  lbCarisma = lbCarisma + 1
  Atributos = Atributos - 1
  lbAtri.Caption = "Atributos Libres:" & Atributos
  End If
End Sub

Private Sub Command9_Click()
  Call PlayWaveDS(SND_CLICK)
  If lbCarisma > 18 Then
  Exit Sub
  ElseIf lbCarisma = 10 Then
  lbCarisma.Caption = "10"
  Exit Sub
  Else
  lbCarisma = lbCarisma - 1
  Atributos = Atributos + 1
    lbAtri.Caption = "Atributos Libres:" & Atributos
  End If
End Sub

Private Sub Cosa1_Click()
NombrePJ.Show vbModal
End Sub

Private Sub Cosa2_Click()
  Correo1.Show vbModal
End Sub

Private Sub Cosa4_Click()
  Password.Show vbModal
End Sub

Private Sub Form_Load()
'SkillPoints = 10
Dim k As Object
For Each k In Skill
    Skill(k).Visible = False
Next
Atributos = 20
'Puntos.Caption = "Puntos Libres:" & SkillPoints
Puntos.Visible = False
lbAtri.Caption = "Atributos Libres:" & Atributos
Me.Picture = LoadPicture(App.Path & "\graficos\CP-Interface.jpg")
'imgHogar.Picture = LoadPicture(App.Path & "\graficos\CP-Ullathorpe.jpg")

Dim a As Integer
lstProfesion.Clear
'For i = LBound(ListaClases) To UBound(ListaClases)
For a = 19 To 20
    lstProfesion.AddItem ListaClases(a)
Next a
lstProfesion.ListIndex = 1

'Image1.Picture = LoadPicture(App.Path & "\graficos\" & lstProfesion.Text & ".jpg")
Call TirarDados
End Sub

'Private Sub lstProfesion_Click()
'On Error Resume Next
'Image1.Picture = LoadPicture(App.Path & "\graficos\" & lstProfesion.Text & ".jpg")
'End Sub


Private Sub txtNombre_GotFocus()
MsgBox "Asigna un nombre a tu personaje. Este será usado para siempre, imposible cambiarlo, así que deberás escogerlo con inteligencia. Recuerda que Argentum es un juego de rol, y quedará mejor si escoges un nombre relacionado."
End Sub

Private Sub txtNombre_KeyPress(KeyAscii As Integer)
 'KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub Image1_Click()
  Call PlayWaveDS(SND_CLICK)
  If Atributos = 0 Then
    MsgBox "No puedes subir más atributos de los disponibles."
  Exit Sub
  ElseIf lbFuerza = 18 Then
  Exit Sub
  ElseIf lbFuerza < 10 Then
    lbFuerza.Caption = "10"
  Exit Sub
  Else
  lbFuerza = lbFuerza + 1
  Atributos = Atributos - 1
  lbAtri.Caption = "Atributos Libres:" & Atributos
  End If
End Sub

Private Sub Image10_Click()
  Call PlayWaveDS(SND_CLICK)
  If Atributos = 0 Then
      MsgBox "No puedes subir más atributos de los disponibles."
  Exit Sub
  ElseIf lbConstitucion = 18 Then
  Exit Sub
  ElseIf lbConstitucion < 10 Then
    lbConstitucion.Caption = "10"
  Exit Sub
  Else
  lbConstitucion = lbConstitucion + 1
  Atributos = Atributos - 1
  lbAtri.Caption = "Atributos Libres:" & Atributos
  End If
End Sub

Private Sub Image11_Click()
        Dim i As Integer
        Dim k As Object
        i = 1
        For Each k In Skill
            UserSkills(i) = k.Caption
            i = i + 1
        Next
        If Val(Val(lbFuerza.Caption) + Val(lbInteligencia.Caption) + Val(lbAgilidad.Caption) + Val(lbCarisma.Caption) + Val(lbConstitucion.Caption)) < 70 Then
            MsgBox "¿Se te ha olvidado subir algún atributo?"
            Exit Sub
        End If
        UserHogar = "Newbie"
        UserName = txtNombre.Caption
        
        If Right(UserName, 1) = " " Then
                UserName = RTrim(UserName)
                MsgBox "Nombre invalido, se han removido los espacios al final del nombre"
        End If
        
        UserRaza = lstRaza.List(lstRaza.ListIndex)
        UserSexo = lstGenero.List(lstGenero.ListIndex)
        UserClase = lstProfesion.List(lstProfesion.ListIndex)
        
        UserAtributos(1) = Val(lbFuerza.Caption)
        UserAtributos(2) = Val(lbInteligencia.Caption)
        UserAtributos(3) = Val(lbAgilidad.Caption)
        UserAtributos(4) = Val(lbCarisma.Caption)
        UserAtributos(5) = Val(lbConstitucion.Caption)
        
        'UserHogar = lstHogar.List(lstHogar.ListIndex)
        
        If CheckData() Then
                UserPassword = MD5String(Cosa4.Caption)
                UserEmail = Cosa2.Caption
                
                If Not CheckMailString(UserEmail) Then
                        MsgBox "Recuerda escribir una dirección real, o no podrás recuperar tu personaje."
                        Exit Sub
                End If
                
                frmMain.Socket1.HostName = CurServerIp
                frmMain.Socket1.RemotePort = CurServerPort
                
                'SendNewChar = True
                EstadoLogin = CrearNuevoPj
                
                Me.MousePointer = 11
                
                If Not frmMain.Socket1.Connected Then
                    frmMain.Socket1.Connect
                Else
                    Call SendData("gIvEmEvAlcOde")
                End If
            
                EstadoLogin = CrearNuevoPj
            
                If Not frmMain.Socket1.Connected Then
                    MsgBox "Error: Se ha perdido la conexion con el server."
                    Unload Me
                    
                Else
                    Call Login(ValidarLoginMSG(CInt(bRK)))
                End If
        End If
End Sub

Private Sub Image12_Click()
            Call SaveGameini
            prgRun = False
            LiberarObjetosDX
            Call UnloadAllForms
            Exit Sub
End Sub

Private Sub Image2_Click()
  Call PlayWaveDS(SND_CLICK)
  If lbFuerza > 18 Then
  Exit Sub
  ElseIf lbFuerza = 10 Then
    lbFuerza.Caption = "10"
  Exit Sub
  Else
  lbFuerza = lbFuerza - 1
  Atributos = Atributos + 1
  lbAtri.Caption = "Atributos Libres:" & Atributos
  End If
End Sub

Private Sub Image3_Click()
  Call PlayWaveDS(SND_CLICK)
  If Atributos = 0 Then
    MsgBox "No puedes subir más atributos de los disponibles."
  Exit Sub
  ElseIf lbAgilidad = 18 Then
  Exit Sub
  ElseIf lbAgilidad < 10 Then
    lbAgilidad.Caption = "10"
  Exit Sub
  Else
  lbAgilidad = lbAgilidad + 1
  Atributos = Atributos - 1
  lbAtri.Caption = "Atributos Libres:" & Atributos
  End If
End Sub

Private Sub Image4_Click()
  Call PlayWaveDS(SND_CLICK)
  If lbAgilidad > 18 Then
  Exit Sub
  ElseIf lbAgilidad = 10 Then
    lbAgilidad.Caption = "10"
  Exit Sub
  Else
  lbAgilidad = lbAgilidad - 1
  Atributos = Atributos + 1
  lbAtri.Caption = "Atributos Libres:" & Atributos
  End If
End Sub

Private Sub Image5_Click()
  Call PlayWaveDS(SND_CLICK)
  If Atributos = 0 Then
    MsgBox "No puedes subir más atributos de los disponibles."
  Exit Sub
  ElseIf lbInteligencia = 18 Then
  Exit Sub
  ElseIf lbInteligencia < 10 Then
    lbInteligencia.Caption = "10"
  Exit Sub
  Else
  lbInteligencia = lbInteligencia + 1
  Atributos = Atributos - 1
  lbAtri.Caption = "Atributos Libres:" & Atributos
  End If
End Sub

Private Sub Image6_Click()
  Call PlayWaveDS(SND_CLICK)
  If lbInteligencia > 18 Then
  Exit Sub
  ElseIf lbInteligencia = 10 Then
  lbInteligencia.Caption = "10"
  Exit Sub
  Else
  lbInteligencia = lbInteligencia - 1
  Atributos = Atributos + 1
  lbAtri.Caption = "Atributos Libres:" & Atributos
  End If
End Sub

Private Sub Image7_Click()
  Call PlayWaveDS(SND_CLICK)
  If Atributos = 0 Then
    MsgBox "No puedes subir más atributos de los disponibles."
  Exit Sub
  ElseIf lbCarisma = 18 Then
  Exit Sub
  ElseIf lbCarisma < 10 Then
  lbCarisma.Caption = "10"
  Exit Sub
  Else
  lbCarisma = lbCarisma + 1
  Atributos = Atributos - 1
  lbAtri.Caption = "Atributos Libres:" & Atributos
  End If
End Sub

Private Sub Image8_Click()
  Call PlayWaveDS(SND_CLICK)
  If lbCarisma > 18 Then
  Exit Sub
  ElseIf lbCarisma = 10 Then
  lbCarisma.Caption = "10"
  Exit Sub
  Else
  lbCarisma = lbCarisma - 1
  Atributos = Atributos + 1
    lbAtri.Caption = "Atributos Libres:" & Atributos
  End If
End Sub

Private Sub Image9_Click()
  Call PlayWaveDS(SND_CLICK)
  If lbConstitucion > 18 Then
  Exit Sub
  ElseIf lbConstitucion = 10 Then
    lbConstitucion.Caption = "10"
  Exit Sub
  Else
  lbConstitucion = lbConstitucion - 1
  Atributos = Atributos + 1
  lbAtri.Caption = "Atributos Libres:" & Atributos
  End If
End Sub

Private Sub txtNombre_Click()
  NombrePJ.Show vbModal
End Sub
