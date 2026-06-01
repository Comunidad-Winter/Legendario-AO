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
        If UserList(UserIndex).Stats.ELV > 10 And UserList(UserIndex).Clase = "LUCHADOR" Then
            Select Case ObjData(UserList(UserIndex).Invent.GemasEqpObjIndex).Name
                Case "Gema Guerrero"
                    UserList(UserIndex).Clase = "GUERRERO"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Guerrero" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Ladron"
                    UserList(UserIndex).Clase = "LADRON"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Ladron" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Acolito"
                    UserList(UserIndex).Clase = "ACOLITO"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Acolito" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Mago"
                    UserList(UserIndex).Clase = "MAGO"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Mago" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Arquero"
                    UserList(UserIndex).Clase = "ARQUERO"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Arquero" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
            End Select
        End If
        
        If UserList(UserIndex).Stats.ELV > 10 And UserList(UserIndex).Clase = "CAMPESINO" Then
            Select Case ObjData(UserList(UserIndex).Invent.GemasEqpObjIndex).Name
                Case "Gema Druida"
                    UserList(UserIndex).Clase = "DRUIDA"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Druida" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Herrero"
                    UserList(UserIndex).Clase = "HERRERO"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Herrero" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Minero"
                    UserList(UserIndex).Clase = "MINERO"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Minero" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Pescador"
                    UserList(UserIndex).Clase = "PESCADOR"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Pescador" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Leñador"
                    UserList(UserIndex).Clase = "LEÑADOR"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Leñador" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Carpintero"
                    UserList(UserIndex).Clase = "CARPINTERO"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Carpintero" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
            End Select
        End If
        If UserList(UserIndex).Stats.ELV > 40 And UserList(UserIndex).Clase = "GUERRERO" Then
            Select Case ObjData(UserList(UserIndex).Invent.GemasEqpObjIndex).Name
                Case "Gema Gladiador"
                    UserList(UserIndex).Clase = "GLADIADOR"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Gladiador" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Mercenario"
                    UserList(UserIndex).Clase = "MERCENARIO"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Mercenario" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Paladin"
                    UserList(UserIndex).Clase = "PALADIN"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Paladin" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
            End Select
        End If
        If UserList(UserIndex).Stats.ELV > 40 And UserList(UserIndex).Clase = "ACOLITO" Then
            Select Case ObjData(UserList(UserIndex).Invent.GemasEqpObjIndex).Name
                Case "Gema Sacerdote"
                    UserList(UserIndex).Clase = "SACERDOTE"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Sacerdote" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Clerigo"
                    UserList(UserIndex).Clase = "CLERIGO"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Clerigo" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
            End Select
        End If
        If UserList(UserIndex).Stats.ELV > 40 And UserList(UserIndex).Clase = "ARQUERO" Then
            Select Case ObjData(UserList(UserIndex).Invent.GemasEqpObjIndex).Name
                Case "Gema Cazador"
                    UserList(UserIndex).Clase = "CAZADOR"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Cazador" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Tirador"
                    UserList(UserIndex).Clase = "TIRADOR"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Tirador" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
            End Select
        End If
        If UserList(UserIndex).Stats.ELV > 40 And UserList(UserIndex).Clase = "LADRON" Then
            Select Case ObjData(UserList(UserIndex).Invent.GemasEqpObjIndex).Name
                Case "Gema Bandido"
                    UserList(UserIndex).Clase = "BANDIDO"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Bandido" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Asesino"
                    UserList(UserIndex).Clase = "ASESINO"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Asesino" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
            End Select
        End If
        If UserList(UserIndex).Stats.ELV > 40 And UserList(UserIndex).Clase = "MAGO" Then
            Select Case ObjData(UserList(UserIndex).Invent.GemasEqpObjIndex).Name
                Case "Gema Hechizero"
                    UserList(UserIndex).Clase = "HECHIZERO"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Hechizero" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Bardo"
                    UserList(UserIndex).Clase = "BARDO"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Bardo" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Paladin"
                    UserList(UserIndex).Clase = "PALADIN"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Paladin" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
            End Select
        End If
        If UserList(UserIndex).Stats.ELV > 40 And UserList(UserIndex).Clase = "LEÑADOR" Or UserList(UserIndex).Clase = "CARPINTERO" Then
            Select Case ObjData(UserList(UserIndex).Invent.GemasEqpObjIndex).Name
                Case "Gema Aserrador"
                    UserList(UserIndex).Clase = "ASERRADOR"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Aserrador" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
            End Select
        End If
        If UserList(UserIndex).Stats.ELV > 40 And UserList(UserIndex).Clase = "MINERO" Or UserList(UserIndex).Clase = "HERRERO" Then
            Select Case ObjData(UserList(UserIndex).Invent.GemasEqpObjIndex).Name
                Case "Gema Artesano"
                    UserList(UserIndex).Clase = "ARTESANO"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Artesano" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
            End Select
        End If
        If UserList(UserIndex).Stats.ELV > 40 And UserList(UserIndex).Clase = "DRUIDA" Then
            Select Case ObjData(UserList(UserIndex).Invent.GemasEqpObjIndex).Name
                Case "Gema Naturalista"
                    UserList(UserIndex).Clase = "NATURALISTA"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Naturalista" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Brujo"
                    UserList(UserIndex).Clase = "BRUJO"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Brujo" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
            End Select
        End If
        If UserList(UserIndex).Stats.ELV > 40 And UserList(UserIndex).Clase = "PESCADOR" Then
            Select Case ObjData(UserList(UserIndex).Invent.GemasEqpObjIndex).Name
                Case "Gema Pirata"
                    UserList(UserIndex).Clase = "PIRATA"
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena acabas de convertirte en un gran Pirata" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                    Call QuitarObjetos(UserList(UserIndex).Invent.GemasEqpObjIndex, 1, UserIndex)
                    Exit Sub
                Case "Gema Marinero"
                    UserList(UserIndex).Clase = "MARINERO"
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
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Ya perteneces a las tropas reales!!! Ve a combatir criminales!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If UserList(UserIndex).Faccion.FuerzasCaos = 1 Or UserList(UserIndex).Raza = "Gnomo" Or UserList(UserIndex).Raza = "Elfo Oscuro" Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Maldito insolente!!! vete de aqui seguidor de las sombras!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If Criminal(UserIndex) Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No se permiten criminales en el ejercito imperial!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If UserList(UserIndex).Faccion.CriminalesMatados < 10 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Para unirte a nuestras fuerzas debes matar al menos 10 criminales, solo has matado " & UserList(UserIndex).Faccion.CriminalesMatados & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If UserList(UserIndex).Stats.ELV < 18 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Para unirte a nuestras fuerzas debes ser al menos de nivel 18!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If
 
If UserList(UserIndex).Faccion.CiudadanosMatados > 0 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Has asesinado gente inocente, no aceptamos asesinos en las tropas reales!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

UserList(UserIndex).Faccion.ArmadaReal = 1
UserList(UserIndex).Faccion.RecompensasReal = UserList(UserIndex).Faccion.CriminalesMatados \ 100

Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Bienvenido a al Ejercito Imperial!!!, aqui tienes tu armadura. Por cada centena de criminales que acabes te dare un recompensa, buena suerte soldado!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))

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

If UserList(UserIndex).Faccion.CriminalesMatados \ 100 = _
   UserList(UserIndex).Faccion.RecompensasReal Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Ya has recibido tu recompensa, mata 100 crinales mas para recibir la proxima!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
Else
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Aqui tienes tu recompensa noble guerrero!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Call AddtoVar(UserList(UserIndex).Stats.Exp, ExpX100, MAXEXP)
    Call SendData(ToIndex, UserIndex, 0, "||Has ganado " & ExpX100 & " puntos de experiencia." & FONTTYPE_FIGHT)
    UserList(UserIndex).Faccion.RecompensasReal = UserList(UserIndex).Faccion.RecompensasReal + 1
    Call CheckUserLevel(UserIndex)
End If

End Sub

Public Sub ExpulsarFaccionReal(ByVal UserIndex As Integer)
UserList(UserIndex).Faccion.ArmadaReal = 0
Call SendData(ToIndex, UserIndex, 0, "||Has sido expulsado de las tropas reales!!!." & FONTTYPE_FIGHT)
End Sub

Public Sub ExpulsarFaccionCaos(ByVal UserIndex As Integer)
UserList(UserIndex).Faccion.FuerzasCaos = 0
Call SendData(ToIndex, UserIndex, 0, "||Has sido expulsado de las fuerzas del caos!!!." & FONTTYPE_FIGHT)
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
        TituloReal = "General real"
    Case 5
        TituloReal = "Elite real"
    Case 6
        TituloReal = "Guardian del bien"
    Case 7
        TituloReal = "Caballero Imperial"
    Case 8
        TituloReal = "Guardian del bien"
    Case Else
        TituloReal = "Protector de Newbies"
End Select

End Function

Public Sub EnlistarCaos(ByVal UserIndex As Integer)

If Not Criminal(UserIndex) Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Largate de aqui, bufon!!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If UserList(UserIndex).Faccion.FuerzasCaos = 1 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Ya perteneces a las tropas del caos!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If UserList(UserIndex).Faccion.ArmadaReal = 1 Or UserList(UserIndex).Raza = "Enano" Or UserList(UserIndex).Raza = "Elfo" Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Las sombras reinaran en Argentum, largate de aqui estupido ciudadano.!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If Not Criminal(UserIndex) Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Ja ja ja tu no eres bienvenido aqui!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If UserList(UserIndex).Faccion.CiudadanosMatados < 30 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Para unirte a nuestras fuerzas debes matar al menos 150 ciudadanos, solo has matado " & UserList(UserIndex).Faccion.CiudadanosMatados & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If UserList(UserIndex).Stats.ELV < 25 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Para unirte a nuestras fuerzas debes ser al menos de nivel 25!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

UserList(UserIndex).Faccion.FuerzasCaos = 1
UserList(UserIndex).Faccion.RecompensasCaos = UserList(UserIndex).Faccion.CiudadanosMatados \ 100

Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Bienvenido a al lado oscuro!!!, aqui tienes tu armadura. Por cada centena de ciudadanos que acabes te dare un recompensa, buena suerte soldado!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))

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

If UserList(UserIndex).Faccion.CiudadanosMatados \ 100 = _
   UserList(UserIndex).Faccion.RecompensasCaos Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Ya has recibido tu recompensa, mata 100 ciudadanos mas para recibir la proxima!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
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

