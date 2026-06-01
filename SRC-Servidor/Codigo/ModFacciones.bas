Attribute VB_Name = "ModFacciones"
'Argentum Online 0.9.0.2
'Copyright (C) 2002 Márquez Pablo Ignacio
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

'Versión liberada de Legendario AO, por mí (OuTiMe)
'Contáctame en outime@gmail.com
'Actualizaciones, noticias... http://sourceforge.net/projects/legendarioao


Option Explicit

Public ArmaduraImperial1 As Integer 'Primer jerarquia
Public ArmaduraImperial2 As Integer 'Segunda jerarquía
Public ArmaduraImperial3 As Integer 'Enanos
Public TunicaMagoImperial As Integer 'Magos
Public TunicaMagoImperialEnanos As Integer 'Magos


Public ArmaduraCaos1 As Integer
Public TunicaMagoCaos As Integer
Public TunicaMagoCaosEnanos As Integer
Public ArmaduraCaos2 As Integer
Public ArmaduraCaos3 As Integer

Public Const ExpAlUnirse = 100000
Public Const ExpX100 = 5000
Public Sub SubirClases(ByVal UserIndex As Integer)
Dim j As Integer
For j = 1 To MAX_INVENTORY_SLOTS
    If UserList(UserIndex).Invent.Object(j).Equipped = 1 And UserList(UserIndex).Invent.GemasEqpObjSlot > 0 Then
        If UserList(UserIndex).Stats.ELV > 10 And UserList(UserIndex).Clase = "Luchador" Then
            Select Case ObjData(UserList(UserIndex).Invent.GemasEqpObjIndex).Name
                Case "Gema Guerrero"
                    UserList(UserIndex).Clase = "Guerrero"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Guerrero" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Ladron"
                    UserList(UserIndex).Clase = "Ladron"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Ladron" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Acolito"
                    UserList(UserIndex).Clase = "Acolito"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Acolito" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    UserList(UserIndex).Stats.MaxMAN = 500
                    Exit Sub
                Case "Gema Mago"
                    UserList(UserIndex).Clase = "Mago"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Mago" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    UserList(UserIndex).Stats.MaxMAN = 500
                    Exit Sub
                Case "Gema Arquero"
                    UserList(UserIndex).Clase = "Arquero"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Arquero" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
            End Select
        End If
        
        If UserList(UserIndex).Stats.ELV > 10 And UserList(UserIndex).Clase = "Campesino" Then
            Select Case ObjData(UserList(UserIndex).Invent.GemasEqpObjIndex).Name
                Case "Gema Druida"
                    UserList(UserIndex).Clase = "Druida"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Druida" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    UserList(UserIndex).Stats.MaxMAN = 500
                    Exit Sub
                Case "Gema Herrero"
                    UserList(UserIndex).Clase = "Herrero"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Herrero" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Minero"
                    UserList(UserIndex).Clase = "Minero"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Minero" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Pescador"
                    UserList(UserIndex).Clase = "Pescador"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Pescador" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Leñador"
                    UserList(UserIndex).Clase = "Leñador"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Leñador" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Carpintero"
                    UserList(UserIndex).Clase = "Carpintero"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Carpintero" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
            End Select
        End If
        If UserList(UserIndex).Stats.ELV > 40 And UserList(UserIndex).Clase = "Guerrero" Then
            Select Case ObjData(UserList(UserIndex).Invent.GemasEqpObjIndex).Name
                Case "Gema Gladiador"
                    UserList(UserIndex).Clase = "Gladiador"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Gladiador" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Mercenario"
                    UserList(UserIndex).Clase = "Mercenario"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Mercenario" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Paladin"
                    UserList(UserIndex).Clase = "Paladin"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Paladin" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    UserList(UserIndex).Stats.MaxMAN = 500
                    Exit Sub
            End Select
        End If
        If UserList(UserIndex).Stats.ELV > 40 And UserList(UserIndex).Clase = "Acolito" Then
            Select Case ObjData(UserList(UserIndex).Invent.GemasEqpObjIndex).Name
                Case "Gema Sacerdote"
                    UserList(UserIndex).Clase = "Sacerdote"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Sacerdote" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Clerigo"
                    UserList(UserIndex).Clase = "Clerigo"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Clerigo" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
            End Select
        End If
        If UserList(UserIndex).Stats.ELV > 40 And UserList(UserIndex).Clase = "Arquero" Then
            Select Case ObjData(UserList(UserIndex).Invent.GemasEqpObjIndex).Name
                Case "Gema Cazador"
                    UserList(UserIndex).Clase = "Cazador"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Cazador" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Tirador"
                    UserList(UserIndex).Clase = "Tirador"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Tirador" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
            End Select
        End If
        If UserList(UserIndex).Stats.ELV > 40 And UserList(UserIndex).Clase = "Ladron" Then
            Select Case ObjData(UserList(UserIndex).Invent.GemasEqpObjIndex).Name
                Case "Gema Bandido"
                    UserList(UserIndex).Clase = "Bandido"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Bandido" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Asesino"
                    UserList(UserIndex).Clase = "Asesino"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Asesino" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    UserList(UserIndex).Stats.MaxMAN = 500
                    Exit Sub
            End Select
        End If
        If UserList(UserIndex).Stats.ELV > 40 And UserList(UserIndex).Clase = "Mago" Then
            Select Case ObjData(UserList(UserIndex).Invent.GemasEqpObjIndex).Name
                Case "Gema Hechizero"
                    UserList(UserIndex).Clase = "Hechizero"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Hechizero" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Bardo"
                    UserList(UserIndex).Clase = "Bardo"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Bardo" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Paladin"
                    UserList(UserIndex).Clase = "Paladin"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Paladin" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
            End Select
        End If
        If UserList(UserIndex).Stats.ELV > 40 And UserList(UserIndex).Clase = "Leñador" Or UserList(UserIndex).Clase = "Carpintero" Then
            Select Case ObjData(UserList(UserIndex).Invent.GemasEqpObjIndex).Name
                Case "Gema Aserrador"
                    UserList(UserIndex).Clase = "Aserrador"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Aserrador" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
            End Select
        End If
        If UserList(UserIndex).Stats.ELV > 40 And UserList(UserIndex).Clase = "Minero" Or UserList(UserIndex).Clase = "Herrero" Then
            Select Case ObjData(UserList(UserIndex).Invent.GemasEqpObjIndex).Name
                Case "Gema Artesano"
                    UserList(UserIndex).Clase = "Artesano"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Artesano" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
            End Select
        End If
        If UserList(UserIndex).Stats.ELV > 40 And UserList(UserIndex).Clase = "Druida" Then
            Select Case ObjData(UserList(UserIndex).Invent.GemasEqpObjIndex).Name
                Case "Gema Naturalista"
                    UserList(UserIndex).Clase = "Naturalista"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Naturalista" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Brujo"
                    UserList(UserIndex).Clase = "Brujo"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Brujo" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
            End Select
        End If
        If UserList(UserIndex).Stats.ELV > 40 And UserList(UserIndex).Clase = "Pescador" Then
            Select Case ObjData(UserList(UserIndex).Invent.GemasEqpObjIndex).Name
                Case "Gema Pirata"
                    UserList(UserIndex).Clase = "Pirata"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Pirata" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Marinero"
                    UserList(UserIndex).Clase = "Marinero"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Marinero" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
            End Select
        End If
        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Lo lamento pero no estas preparado todabia para avanzar en tu Clase" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    End If
Next

End Sub

Public Sub EnlistarArmadaReal(ByVal UserIndex As Integer)

If UserList(UserIndex).Faccion.ArmadaReal = 1 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Ya perteneces a las tropas reales!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If UserList(UserIndex).Faccion.FuerzasCaos = 1 Or UserList(UserIndex).Raza = "Gnomo" Or UserList(UserIndex).Raza = "Elfo Oscuro" Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Largo de aquí, bastardo!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If Criminal(UserIndex) Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Largo de aquí, bastardo!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If UserList(UserIndex).Faccion.CriminalesMatados < 15 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Los criminales necesarios para enlistarte en las tropas reales son 15, y sólo has matado " & UserList(UserIndex).Faccion.CriminalesMatados & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If UserList(UserIndex).Stats.ELV < 18 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Para enlistarte, necesitas tener al menos nivel 18." & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If
 
If UserList(UserIndex).Faccion.CiudadanosMatados > 0 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Has asesinado a gente inocente, fuera de aquí, bastardo!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

UserList(UserIndex).Faccion.ArmadaReal = 1
UserList(UserIndex).Faccion.RecompensasReal = UserList(UserIndex).Faccion.CriminalesMatados \ 10

Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Bienvenido al Ejercito Imperial! Aquí tienes tu armadura. Por cada decena de criminales que acabes te dare un recompensa, buena suerte soldado!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))

If UserList(UserIndex).Faccion.RecibioArmaduraReal = 0 Then
    Dim MiObj As Obj
    MiObj.Amount = 1
    If UCase$(UserList(UserIndex).Clase) = "MAGO" Or UCase$(UserList(UserIndex).Clase) = "NIGROMANTE" Then
           If UCase$(UserList(UserIndex).Raza) = "ENANO" Or _
              UCase$(UserList(UserIndex).Raza) = "GNOMO" Then
                  MiObj.ObjIndex = TunicaMagoImperialEnanos
           Else
                  MiObj.ObjIndex = TunicaMagoImperial
           End If
    ElseIf UCase$(UserList(UserIndex).Clase) = "GUERRERO" Or _
           UCase$(UserList(UserIndex).Clase) = "CAZADOR" Or _
           UCase$(UserList(UserIndex).Clase) = "PALADIN" Or _
           UCase$(UserList(UserIndex).Clase) = "BANDIDO" Or _
           UCase$(UserList(UserIndex).Clase) = "ASESINO" Then
              If UCase$(UserList(UserIndex).Raza) = "ENANO" Or _
                 UCase$(UserList(UserIndex).Raza) = "GNOMO" Then
                  MiObj.ObjIndex = ArmaduraImperial3
              Else
                  MiObj.ObjIndex = ArmaduraImperial1
              End If
    Else
              If UCase$(UserList(UserIndex).Raza) = "ENANO" Or _
                 UCase$(UserList(UserIndex).Raza) = "GNOMO" Then
                  MiObj.ObjIndex = ArmaduraImperial3
              Else
                  MiObj.ObjIndex = ArmaduraImperial2
              End If
    End If
    
    If Not MeterItemEnInventario(UserIndex, MiObj) Then
            Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
    End If
    UserList(UserIndex).Faccion.RecibioArmaduraReal = 1
End If

If UserList(UserIndex).Faccion.RecibioExpInicialReal = 0 Then
    Call AddtoVar(UserList(UserIndex).Stats.Exp, ExpAlUnirse, MAXEXP)
    Call SendData(ToIndex, UserIndex, 0, "||Has ganado " & ExpAlUnirse & " puntos de experiencia." & FONTTYPE_FIGHT)
    UserList(UserIndex).Faccion.RecibioExpInicialReal = 1
    Call CheckUserLevel(UserIndex)
End If


Call LogEjercitoReal(UserList(UserIndex).Name)

End Sub

Public Sub RecompensaArmadaReal(ByVal UserIndex As Integer)

If UserList(UserIndex).Faccion.CriminalesMatados \ 10 = _
   UserList(UserIndex).Faccion.RecompensasReal Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Ya has recibido tu recompensa, mata 10 crinales mas para recibir la proxima!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
Else
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Aquí tienes tu recompensa, noble guerrero! Debido a tu valentía, tu rango ha sido aumentado, ¡sigue así!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Call AddtoVar(UserList(UserIndex).Stats.Exp, ExpX100, MAXEXP)
    Call SendData(ToIndex, UserIndex, 0, "||Has ganado " & ExpX100 & " puntos de experiencia." & FONTTYPE_FIGHT)
    UserList(UserIndex).Faccion.RecompensasReal = UserList(UserIndex).Faccion.RecompensasReal + 1
    Call CheckUserLevel(UserIndex)
End If

End Sub

Public Sub ExpulsarFaccionReal(ByVal UserIndex As Integer)
UserList(UserIndex).Faccion.ArmadaReal = 0
Call SendData(ToIndex, UserIndex, 0, "||¡Has sido expulsado de las tropas reales!" & FONTTYPE_FIGHT)
End Sub

Public Sub ExpulsarFaccionCaos(ByVal UserIndex As Integer)
UserList(UserIndex).Faccion.FuerzasCaos = 0
Call SendData(ToIndex, UserIndex, 0, "||¡Has sido expulsado de las tropas del caos!" & FONTTYPE_FIGHT)
End Sub

Public Function TituloReal(ByVal UserIndex As Integer) As String

Select Case UserList(UserIndex).Faccion.RecompensasReal
    Case 0
        TituloReal = "Aprendiz real"
    Case 1
        TituloReal = "Soldado real"
    Case 2
        TituloReal = "Teniente real"
    Case 3
        TituloReal = "Comandante real"
    Case 4
        TituloReal = "Aprendiz de la legión"
    Case 5
        TituloReal = "Soldado de la legión"
    Case 6
        TituloReal = "Teniente de la legión"
    Case 7
        TituloReal = "Comandante de la legión"
    Case 8
        TituloReal = "Sub-General de la legión"
    Case Else
        TituloReal = "General de la legión"
End Select

End Function

Public Sub EnlistarCaos(ByVal UserIndex As Integer)

If Not Criminal(UserIndex) Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Tú no eres de los nuestros!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If UserList(UserIndex).Faccion.FuerzasCaos = 1 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Ya perteneces al caos!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If UserList(UserIndex).Faccion.ArmadaReal = 1 Or UserList(UserIndex).Raza = "Enano" Or UserList(UserIndex).Raza = "Elfo" Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡El mal reinará todo Legendario AO! ¡Fuera de aquí!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If Not Criminal(UserIndex) Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Ja, Ja, Ja! ¡Tú no eres bienvenido aquí!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If UserList(UserIndex).Faccion.CiudadanosMatados < 30 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Para unirte a nuestras fuerzas debes matar al menos 30 ciudadanos, sólo has matado " & UserList(UserIndex).Faccion.CiudadanosMatados & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If UserList(UserIndex).Stats.ELV < 25 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Para unirte a nosotros debes tener al menos nivel 25!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

UserList(UserIndex).Faccion.FuerzasCaos = 1
UserList(UserIndex).Faccion.RecompensasCaos = UserList(UserIndex).Faccion.CiudadanosMatados \ 10

Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Bienvenido al lado oscuro! Aquí tienes tu armadura. Por cada centena de ciudadanos que acabes te dare un recompensa, buena suerte soldado!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))

If UserList(UserIndex).Faccion.RecibioArmaduraCaos = 0 Then
    Dim MiObj As Obj
    MiObj.Amount = 1
    If UCase$(UserList(UserIndex).Clase) = "MAGO" Or UCase$(UserList(UserIndex).Clase) = "NIGROMANTE" Then
                  MiObj.ObjIndex = TunicaMagoCaos
    ElseIf UCase$(UserList(UserIndex).Clase) = "GUERRERO" Or _
           UCase$(UserList(UserIndex).Clase) = "CAZADOR" Or _
           UCase$(UserList(UserIndex).Clase) = "PALADIN" Or _
           UCase$(UserList(UserIndex).Clase) = "BANDIDO" Or _
           UCase$(UserList(UserIndex).Clase) = "ASESINO" Then
              If UCase$(UserList(UserIndex).Raza) = "ENANO" Or _
                 UCase$(UserList(UserIndex).Raza) = "GNOMO" Then
                  MiObj.ObjIndex = ArmaduraCaos3
              Else
                  MiObj.ObjIndex = ArmaduraCaos1
              End If
    Else
              If UCase$(UserList(UserIndex).Raza) = "ENANO" Or _
                 UCase$(UserList(UserIndex).Raza) = "GNOMO" Then
                  MiObj.ObjIndex = ArmaduraCaos3
              Else
                  MiObj.ObjIndex = ArmaduraCaos2
              End If
    End If
    
    If Not MeterItemEnInventario(UserIndex, MiObj) Then
            Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
    End If
    UserList(UserIndex).Faccion.RecibioArmaduraCaos = 1
End If

If UserList(UserIndex).Faccion.RecibioExpInicialCaos = 0 Then
    Call AddtoVar(UserList(UserIndex).Stats.Exp, ExpAlUnirse, MAXEXP)
    Call SendData(ToIndex, UserIndex, 0, "||Has ganado " & ExpAlUnirse & " puntos de experiencia." & FONTTYPE_FIGHT)
    UserList(UserIndex).Faccion.RecibioExpInicialCaos = 1
    Call CheckUserLevel(UserIndex)
End If


Call LogEjercitoCaos(UserList(UserIndex).Name)

End Sub

Public Sub RecompensaCaos(ByVal UserIndex As Integer)

If UserList(UserIndex).Faccion.CiudadanosMatados \ 10 = _
   UserList(UserIndex).Faccion.RecompensasCaos Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Ya has recibido tu recompensa, mata 10 ciudadanos mas para recibir la proxima!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
Else
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Aqui tienes tu recompensa noble guerrero!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Call AddtoVar(UserList(UserIndex).Stats.Exp, ExpX100, MAXEXP)
    Call SendData(ToIndex, UserIndex, 0, "||Has ganado " & ExpX100 & " puntos de experiencia." & FONTTYPE_FIGHT)
    UserList(UserIndex).Faccion.RecompensasCaos = UserList(UserIndex).Faccion.RecompensasCaos + 1
    Call CheckUserLevel(UserIndex)
End If


End Sub

Public Sub ExpulsarCaos(ByVal UserIndex As Integer)
UserList(UserIndex).Faccion.FuerzasCaos = 0
Call SendData(ToIndex, UserIndex, 0, "||Has sido expulsado del ejercito del caos!!!." & FONTTYPE_FIGHT)
End Sub

Public Function TituloCaos(ByVal UserIndex As Integer) As String
Select Case UserList(UserIndex).Faccion.RecompensasCaos
    Case 1
        TituloCaos = "Esclavo de las sombras"
    Case 2
        TituloCaos = "Guerrero del caos"
    Case 3
        TituloCaos = "Teniente del caos"
    Case 4
        TituloCaos = "Comandante del caos"
    Case 5
        TituloCaos = "General del caos"
    Case 6
        TituloCaos = "Elite caos"
    Case 7
        TituloCaos = "Asolador de las sombras"
    Case 8
        TituloCaos = "Caballero Oscuro"
    Case 9
        TituloCaos = "Asesino del caos"
    Case Else
        TituloCaos = "Adorador del demonio"
End Select


End Function

