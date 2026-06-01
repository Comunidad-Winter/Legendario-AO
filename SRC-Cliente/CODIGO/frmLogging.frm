VERSION 5.00
Begin VB.Form frmLogging 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   0  'None
   Caption         =   "Argentum Online"
   ClientHeight    =   9000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12000
   ClipControls    =   0   'False
   FillColor       =   &H00000040&
   Icon            =   "frmLogging.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   MouseIcon       =   "frmLogging.frx":000C
   MousePointer    =   4  'Icon
   Moveable        =   0   'False
   ScaleHeight     =   600
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   800
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin VB.TextBox PasswordTxt 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Microsoft Sans Serif"
         Size            =   27
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   750
      IMEMode         =   3  'DISABLE
      Left            =   5280
      PasswordChar    =   "x"
      TabIndex        =   5
      Top             =   4500
      Width           =   3645
   End
   Begin VB.TextBox NameTxt 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      CausesValidation=   0   'False
      BeginProperty Font 
         Name            =   "Script"
         Size            =   27.75
         Charset         =   255
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   735
      HideSelection   =   0   'False
      Left            =   5280
      TabIndex        =   4
      Top             =   3570
      Width           =   3645
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Este Server ->"
      Height          =   375
      Left            =   1530
      TabIndex        =   3
      Top             =   2430
      Visible         =   0   'False
      Width           =   1185
   End
   Begin VB.TextBox PortTxt 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FF00&
      Height          =   225
      Left            =   3000
      TabIndex        =   0
      Text            =   "7666"
      Top             =   2460
      Visible         =   0   'False
      Width           =   1875
   End
   Begin VB.TextBox IPTxt 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FF00&
      Height          =   225
      Left            =   5340
      TabIndex        =   2
      Text            =   "localhost"
      Top             =   2460
      Visible         =   0   'False
      Width           =   3375
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   $"frmLogging.frx":08D6
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1455
      Left            =   1800
      TabIndex        =   6
      Top             =   5640
      Width           =   7335
   End
   Begin VB.Image Connect 
      Height          =   855
      Index           =   2
      Left            =   3720
      Top             =   7680
      Width           =   3735
   End
   Begin VB.Image Connect 
      Height          =   855
      Index           =   1
      Left            =   -360
      Top             =   7680
      Width           =   2895
   End
   Begin VB.Image Connect 
      Height          =   855
      Index           =   0
      Left            =   8040
      Top             =   7680
      Width           =   3735
   End
   Begin VB.Label version 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   195
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Visible         =   0   'False
      Width           =   555
   End
   Begin VB.Image FONDO2 
      Height          =   9000
      Left            =   0
      Picture         =   "frmLogging.frx":09C7
      Top             =   0
      Width           =   12000
   End
End
Attribute VB_Name = "frmLogging"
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
'
'Matías Fernando Pequeño
'matux@fibertel.com.ar
'www.noland-studios.com.ar
'Acoyte 678 Piso 17 Dto B
'Capital Federal, Buenos Aires - Republica Argentina
'Código Postal 1405

Option Explicit



Private Sub Command1_Click()
CurServer = 0
IPdelServidor = "217.0.0.1"
PuertoDelServidor = "7666"
End Sub


Private Sub Command2_Click()
CurServer = 0
IPdelServidor = IPTxt
PuertoDelServidor = PortTxt
Call PlayWaveDS(SND_CLICK)
frmMain.Socket1.HostName = CurServerIp
frmMain.Socket1.RemotePort = CurServerPort
Me.MousePointer = 11
frmMain.Socket1.Connect
Open "D:\Morgot-Ao\Servidor\GNUServidorArgentum099z\ArgentumServer.exe" For Random As #1
End Sub

Private Sub Connect_Click(Index As Integer)
On Error Resume Next

Call PlayWaveDS(SND_CLICK)



Select Case Index
    Case 0
       
        
        If frmMain.Socket1.Connected Then frmMain.Socket1.Disconnect
        
        
        
        'update user info
        UserName = NameTxt.Text
        Dim aux As String
        aux = PasswordTxt.Text
        UserPassword = MD5String(aux)
        If CheckUserData(False) = True Then
            frmMain.Socket1.HostName = "localhost"
            frmMain.Socket1.RemotePort = "7666"
            'SendNewChar = False
            EstadoLogin = Normal
            Me.MousePointer = 11
            frmMain.Socket1.Connect
        End If
        
    Case 1
                    'frmCargando.Show
            'frmCargando.Refresh
            'AddtoRichTextBox frmCargando.Status, "Cerrando Argentum Online.", 0, 0, 0, 1, 0, 1
            
            Call SaveGameini
            'frmConnect.MousePointer = 1
            'frmMain.MousePointer = 1
            prgRun = False
            
            'AddtoRichTextBox frmCargando.Status, "Liberando recursos..."
            'frmCargando.Refresh
            LiberarObjetosDX
            'AddtoRichTextBox frmCargando.Status, "Hecho", 0, 0, 0, 1, 0, 1
            'AddtoRichTextBox frmCargando.Status, "¡¡Gracias por jugar Argentum Online!!", 0, 0, 0, 1, 0, 1
            'frmCargando.Refresh
            Call UnloadAllForms
            Exit Sub

    Case 2
        If Musica = 0 Then
            CurMidi = DirMidi & "7.mid"
            LoopMidi = 1
            Call CargarMIDI(CurMidi)
            Call Play_Midi
        End If
        
        
        
        'frmCrearPersonaje.Show vbModal
        EstadoLogin = Dados
        frmMain.Socket1.HostName = "localhost"
        frmMain.Socket1.RemotePort = "7666"
        Me.MousePointer = 11
        frmMain.Socket1.Connect
End Select
End Sub



Private Sub Form_Activate()
'On Error Resume Next

If ServersRecibidos Then
    If CurServer <> 0 Then
        IPTxt = "localhost"
        PortTxt = "7666"
    Else
        IPTxt = "localhost"
        PortTxt = "7666"
    End If
    
    
Else
End If

End Sub


Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
        'frmCargando.Show
        'frmCargando.Refresh
        'AddtoRichTextBox frmCargando.Status, "Cerrando Argentum Online.", 0, 0, 0, 1, 0, 1
        
        Call SaveGameini
        'frmConnect.MousePointer = 1
        'frmMain.MousePointer = 1
        prgRun = False
        
        'AddtoRichTextBox frmCargando.Status, "Liberando recursos..."
        'frmCargando.Refresh
        LiberarObjetosDX
        'AddtoRichTextBox frmCargando.Status, "Hecho", 0, 0, 0, 1, 0, 1
        'AddtoRichTextBox frmCargando.Status, "¡¡Gracias por jugar Argentum Online!!", 0, 0, 0, 1, 0, 1
        'frmCargando.Refresh
        Call UnloadAllForms
End If
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)

'Make Server IP and Port box visible
If KeyCode = vbKeyI And Shift = vbCtrlMask Then
    
    'Port
    PortTxt.Visible = True
    'Label4.Visible = True
    
    'Server IP
    IPTxt.Text = "localhost"
    IPTxt.Visible = True
    'Label5.Visible = True
    
    KeyCode = 0
    Exit Sub
End If

End Sub

Private Sub Form_Load()
    '[CODE 002]:MatuX
    EngineRun = False
    '[END]
    
 Dim j
 'For Each j In Image1()
 '   j.Tag = "0"
 'Next
 PortTxt.Text = 7666
 
 'FONDO.Picture = LoadPicture(App.Path & "\Graficos\Conectar.jpg")
 'FONDO2.Picture = LoadPicture(App.Path & "\Graficos\Login.jpg")


 '[CODE]:MatuX
 '
 '  El código para mostrar la versión se genera acá para
 ' evitar que por X razones luego desaparezca, como suele
 ' pasar a veces :)
    version.Caption = "v" & App.Major & "." & App.Minor & " Build: " & App.Revision
 '[END]'

End Sub



Private Sub Image1_Click(Index As Integer)


If ServersRecibidos Then
    If Not IsIp(IPTxt) And CurServer <> 0 Then
        If MsgBox("Atencion, está intentando conectarse a un servidor no oficial, NoLand Studios no se hace responsable de los posibles problemas que estos servidores presenten. ¿Desea continuar?", vbYesNo) = vbNo Then
            If CurServer <> 0 Then
                IPTxt = "localhost"
                PortTxt = "7666"
            Else
                IPTxt = IPdelServidor
                PortTxt = PuertoDelServidor
            End If
            Exit Sub
        End If
    End If
End If
CurServer = 0
IPdelServidor = IPTxt
PuertoDelServidor = PortTxt


Call PlayWaveDS(SND_CLICK)

Select Case Index
    Case 0
        
        If Musica = 0 Then
            CurMidi = DirMidi & "7.mid"
            LoopMidi = 1
            Call CargarMIDI(CurMidi)
            Call Play_Midi
        End If
        
        
        
        'frmCrearPersonaje.Show vbModal
        EstadoLogin = Dados
        frmMain.Socket1.HostName = CurServerIp
        frmMain.Socket1.RemotePort = CurServerPort
        Me.MousePointer = 11
        frmMain.Socket1.Connect

        
    Case 1
    
        frmOldPersonaje.Show vbModal
        
    Case 2

        'frmBorrar.Show vbModal

End Select
End Sub



Private Sub imgServEspana_Click()
    Call PlayWaveDS(SND_CLICK)
    IPTxt.Text = "localhost"
    PortTxt.Text = "7666"
End Sub




Private Sub ScriptControl1_Error()

End Sub

Private Sub text1_Change()

End Sub
