VERSION 5.00
Begin VB.Form frmOpciones 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   ClientHeight    =   2985
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6000
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmOpciones.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   MouseIcon       =   "frmOpciones.frx":08CA
   MousePointer    =   4  'Icon
   Picture         =   "frmOpciones.frx":1194
   ScaleHeight     =   2985
   ScaleWidth      =   6000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Command1 
      BackColor       =   &H8000000A&
      Caption         =   "X"
      Height          =   255
      Left            =   5760
      TabIndex        =   0
      Top             =   0
      Width           =   255
   End
   Begin VB.Image Image4 
      Height          =   615
      Left            =   5040
      Top             =   1200
      Width           =   855
   End
   Begin VB.Image Image3 
      Height          =   735
      Left            =   5040
      Top             =   2160
      Width           =   855
   End
   Begin VB.Image Image2 
      Height          =   495
      Left            =   4080
      Top             =   2280
      Width           =   615
   End
   Begin VB.Image Image1 
      Height          =   375
      Left            =   4080
      Top             =   1320
      Width           =   615
   End
End
Attribute VB_Name = "frmOpciones"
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

Private Sub Command2_Click()
Me.Visible = False
End Sub

Function RandomNumber(ByVal LowerBound As Variant, ByVal UpperBound As Variant) As Single

Randomize Timer

RandomNumber = (UpperBound - LowerBound + 1) * Rnd + LowerBound

End Function

Private Sub Command1_Click()
frmOpciones.Hide
End Sub

Private Sub Image1_Click()
            Call PlayWaveDS(SND_CLICK)
            Musica = 0
            Call CargarMIDI(DirMidi & "2.mid")
            Play_Midi
End Sub

Private Sub Image2_Click()
            Call PlayWaveDS(SND_CLICK)
            Fx = 1
End Sub

Private Sub Image3_Click()
            Call PlayWaveDS(SND_CLICK)
            Fx = 0
End Sub

Private Sub Image4_Click()
            Call PlayWaveDS(SND_CLICK)
            Musica = 1
            Stop_Midi
End Sub
