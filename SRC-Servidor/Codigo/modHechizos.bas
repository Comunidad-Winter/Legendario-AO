Attribute VB_Name = "modHechizos"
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

Sub NpcLanzaSpellSobreUser(ByVal NpcIndex As Integer, ByVal UserIndex As Integer, ByVal Spell As Integer)
If UserList(UserIndex).flags.Privilegios > 1 Then Exit Sub
If Npclist(NpcIndex).CanAttack = 0 Then Exit Sub
If UserList(UserIndex).flags.Invisible = 1 And Npclist(UserIndex).flags.Veinvis = 0 Then Exit Sub
If UserList(UserIndex).flags.Transformado = 1 Then Exit Sub

Npclist(NpcIndex).CanAttack = 0
Dim daño As Integer

If RandomNumber(0, 100) <= (UserList(UserIndex).Stats.UserAtributos(Carisma) + UserList(UserIndex).Stats.ELV) Then
    Call SendData(ToIndex, UserIndex, 0, "||¡Has fallado!" & FONTTYPE_INFO)
    Exit Sub
Else
If Hechizos(Spell).SubeHP = 1 Then

        daño = RandomNumber(Hechizos(Spell).MinHP, Hechizos(Spell).MaxHP)
        Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & Hechizos(Spell).WAV)
        Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & Hechizos(Spell).FXgrh & "," & Hechizos(Spell).loops)
    
        UserList(UserIndex).Stats.MinHP = UserList(UserIndex).Stats.MinHP + daño
        If UserList(UserIndex).Stats.MinHP > UserList(UserIndex).Stats.MaxHP Then UserList(UserIndex).Stats.MinHP = UserList(UserIndex).Stats.MaxHP
        
        Call SendData(ToIndex, UserIndex, 0, "||" & Npclist(NpcIndex).Name & " te ha quitado " & daño & " puntos de vida." & FONTTYPE_FIGHT)
    
    ElseIf Hechizos(Spell).SubeHP = 2 Then
        
        daño = RandomNumber(Hechizos(Spell).MinHP, Hechizos(Spell).MaxHP)
        Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & Hechizos(Spell).WAV)
        Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & Hechizos(Spell).FXgrh & "," & Hechizos(Spell).loops)
    
        If UserList(UserIndex).flags.Privilegios = 0 Then UserList(UserIndex).Stats.MinHP = UserList(UserIndex).Stats.MinHP - daño
        
        Call SendData(ToIndex, UserIndex, 0, "||" & Npclist(NpcIndex).Name & " te ha quitado " & daño & " puntos de vida." & FONTTYPE_FIGHT)
        
        'Muere
        If UserList(UserIndex).Stats.MinHP < 1 Then
            UserList(UserIndex).Stats.MinHP = 0
            Call UserDie(UserIndex)
        End If
        
    End If
    
    If Hechizos(Spell).Paraliza = 1 Then
         If UserList(UserIndex).flags.Paralizado = 0 Then
              UserList(UserIndex).flags.Paralizado = 1
              UserList(UserIndex).Counters.Paralisis = IntervaloParalizado
              Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & Hechizos(Spell).WAV)
              Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & Hechizos(Spell).FXgrh & "," & Hechizos(Spell).loops)
              Call SendData(ToIndex, UserIndex, 0, "PARADOK")
         End If
    End If
End If

End Sub

Function TieneHechizo(ByVal i As Integer, ByVal UserIndex As Integer) As Boolean

On Error GoTo errhandler
    
    Dim j As Integer
    For j = 1 To MAXUSERHECHIZOS
        If UserList(UserIndex).Stats.UserHechizos(j) = i Then
            TieneHechizo = True
            Exit Function
        End If
    Next

Exit Function
errhandler:

End Function

Sub AgregarHechizo(ByVal UserIndex As Integer, ByVal Slot As Integer)
Dim hIndex As Integer
Dim j As Integer
hIndex = ObjData(UserList(UserIndex).Invent.Object(Slot).ObjIndex).HechizoIndex

If Not TieneHechizo(hIndex, UserIndex) Then
    'Buscamos un slot vacio
    For j = 1 To MAXUSERHECHIZOS
        If UserList(UserIndex).Stats.UserHechizos(j) = 0 Then Exit For
    Next j
        
    If UserList(UserIndex).Stats.UserHechizos(j) <> 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||No tenes espacio para mas hechizos." & FONTTYPE_INFO)
    Else
        UserList(UserIndex).Stats.UserHechizos(j) = hIndex
        Call UpdateUserHechizos(False, UserIndex, CByte(j))
        'Quitamos del inv el item
        Call QuitarUserInvItem(UserIndex, CByte(Slot), 1)
    End If
Else
    Call SendData(ToIndex, UserIndex, 0, "||Ya tenes ese hechizo." & FONTTYPE_INFO)
End If

End Sub
            
Sub DecirPalabrasMagicas(ByVal S As String, ByVal UserIndex As Integer)
On Error Resume Next

    Dim ind As String
    ind = UserList(UserIndex).Char.CharIndex
    Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "||" & vbGreen & "°" & S & "°" & ind)
    Exit Sub
End Sub
Function PuedeLanzar(ByVal UserIndex As Integer, ByVal HechizoIndex As Integer) As Boolean


If UserList(UserIndex).flags.Muerto = 0 Then
    Dim wp2 As WorldPos
    wp2.Map = UserList(UserIndex).flags.TargetMap
    wp2.x = UserList(UserIndex).flags.TargetX
    wp2.y = UserList(UserIndex).flags.TargetY
    
    If Distancia(UserList(UserIndex).Pos, wp2) > 18 Then
            'UserList(UserIndex).Flags.AdministrativeBan = 1
            'Call SendData(ToAll, 0, 0, "||Los Dioses han desterrado a " & UserList(UserIndex).Name & FONTTYPE_INFO)
            'Call LogHackAttemp(UserList(UserIndex).Name & " IP:" & UserList(UserIndex).ip & " trato de lanzar un spell desde otro mapa.")
            'Call Cerrar_Usuario(UserIndex)
            Exit Function
    End If
    
    If UserList(UserIndex).Stats.MinMAN >= Hechizos(HechizoIndex).ManaRequerido Then
        If UserList(UserIndex).Stats.UserSkills(Magia) >= Hechizos(HechizoIndex).MinSkill Then
            PuedeLanzar = (UserList(UserIndex).Stats.MinSta > 0)
        Else
            Call SendData(ToIndex, UserIndex, 0, "||No tenes suficientes puntos de magia para lanzar este hechizo." & FONTTYPE_INFO)
            PuedeLanzar = False
        End If
    Else
            Call SendData(ToIndex, UserIndex, 0, "||No tenes suficiente mana." & FONTTYPE_INFO)
            PuedeLanzar = False
    End If
Else
   Call SendData(ToIndex, UserIndex, 0, "||No puedes lanzar hechizos porque estas muerto." & FONTTYPE_INFO)
   PuedeLanzar = False
End If

End Function

Sub HechizoInvocacion(ByVal UserIndex As Integer, ByRef b As Boolean)

'Call LogTarea("HechizoInvocacion")
If UserList(UserIndex).NroMacotas >= MAXMASCOTAS Then Exit Sub

Dim H As Integer, j As Integer, ind As Integer, Index As Integer
Dim TargetPos As WorldPos


TargetPos.Map = UserList(UserIndex).flags.TargetMap
TargetPos.x = UserList(UserIndex).flags.TargetX
TargetPos.y = UserList(UserIndex).flags.TargetY

H = UserList(UserIndex).Stats.UserHechizos(UserList(UserIndex).flags.Hechizo)
    
    
For j = 1 To Hechizos(H).Cant
    
    If UserList(UserIndex).NroMacotas < MAXMASCOTAS Then
        ind = SpawnNpc(Hechizos(H).NumNpc, TargetPos, True, False)
        If ind <= MAXNPCS Then
            UserList(UserIndex).NroMacotas = UserList(UserIndex).NroMacotas + 1
            
            Index = FreeMascotaIndex(UserIndex)
            
            UserList(UserIndex).MascotasIndex(Index) = ind
            UserList(UserIndex).MascotasType(Index) = Npclist(ind).Numero
            
            Npclist(ind).MaestroUser = UserIndex
            Npclist(ind).Contadores.TiempoExistencia = IntervaloInvocacion
            Npclist(ind).GiveGLD = 0
            
            Call FollowAmo(ind)
        End If
            
    Else
        Exit For
    End If
    
Next j


Call InfoHechizo(UserIndex)
b = True


End Sub
Sub Hechizoteletransportarte(ByVal UserIndex As Integer, ByRef b As Boolean)

Dim H As Integer

H = UserList(UserIndex).Stats.UserHechizos(UserList(UserIndex).flags.Hechizo)

If LegalPos(UserList(UserIndex).flags.TargetMap, UserList(UserIndex).flags.TargetX, UserList(UserIndex).flags.TargetY) = False Then
UserList(UserIndex).flags.PuedeLanzarSpell = 0
Call SendData(ToIndex, UserIndex, 0, "||No puedes teletransportarte a lugares bloqueados." & FONTTYPE_WARNING)
ElseIf MapInfo(UserList(UserIndex).Pos.Map).Pk = False Then
Call SendData(ToIndex, UserIndex, 0, "||Esta es una zona segura, aqui no puedes teletransportarte." & FONTTYPE_WARNING)
UserList(UserIndex).flags.PuedeLanzarSpell = 0
ElseIf UserList(UserIndex).Stats.MinMAN < Hechizos(H).ManaRequerido Then Exit Sub
Else
UserList(UserIndex).flags.PuedeLanzarSpell = 1
Call WarpUserChar(UserIndex, UserList(UserIndex).flags.TargetMap, UserList(UserIndex).flags.TargetX, UserList(UserIndex).flags.TargetY, True)
UserList(UserIndex).Stats.MinMAN = UserList(UserIndex).Stats.MinMAN - Hechizos(H).ManaRequerido
End If
Call SendUserStatsBox(UserIndex)
Exit Sub
Call InfoHechizo(UserIndex)
b = True
End Sub

Sub HandleHechizoTerreno(ByVal UserIndex As Integer, ByVal uh As Integer)

Dim b As Boolean

Select Case Hechizos(uh).Tipo
Case uInvocacion '
If UserList(UserIndex).Stats.MinMAN < Hechizos(uh).ManaRequerido Then Exit Sub
UserList(UserIndex).Stats.MinMAN = UserList(UserIndex).Stats.MinMAN - Hechizos(uh).ManaRequerido
Call SendUserStatsBox(UserIndex)
Call HechizoInvocacion(UserIndex, b)
Exit Sub
Case uTeleportacion '
Call Hechizoteletransportarte(UserIndex, b)
Exit Sub
Case uTerr
Dim y, x As Integer
For y = UserList(UserIndex).Pos.y - MinYBorder + 1 To UserList(UserIndex).Pos.y + MinYBorder - 1
For x = UserList(UserIndex).Pos.x - MinXBorder + 1 To UserList(UserIndex).Pos.x + MinXBorder - 1
If x > 0 And y > 0 And x < 101 And y < 101 Then
If MapData(UserList(UserIndex).Pos.Map, x, y).UserIndex > 0 Then
Call HechizoAllUsuario(UserIndex, MapData(UserList(UserIndex).Pos.Map, x, y).UserIndex, uh)
End If
End If
Next x
Next y
b = True
End Select

If b Then
Call SubirSkill(UserIndex, Magia)
'If Hechizos(uh).Resis = 1 Then Call SubirSkill(UserList(UserIndex).Flags.TargetUser, Resis)
UserList(UserIndex).Stats.MinMAN = UserList(UserIndex).Stats.MinMAN - Hechizos(uh).ManaRequerido
If UserList(UserIndex).Stats.MinMAN < 0 Then UserList(UserIndex).Stats.MinMAN = 0
Call SendUserStatsBox(UserIndex)
End If


End Sub

Sub HechizoAllUsuario(UserIndex As Integer, TargetIndex As Integer, H As Integer)
Dim tempchr As Integer
Dim daño As Integer
tempchr = TargetIndex
If Hechizos(H).SubeHP = 1 Then
daño = RandomNumber(Hechizos(H).MinHP, Hechizos(H).MaxHP)
daño = daño + Porcentaje(daño, 3 * UserList(UserIndex).Stats.ELV)

Call InfoHechizo(UserIndex)

Call AddtoVar(UserList(tempchr).Stats.MinHP, daño, _
UserList(tempchr).Stats.MaxHP)
If UserIndex <> tempchr Then
Call SendData(ToIndex, UserIndex, 0, "||Le has restaurado " & daño & " puntos de vida a " & UserList(tempchr).Name & FONTTYPE_FIGHT)
Call SendData(ToIndex, tempchr, 0, "||" & UserList(UserIndex).Name & " te ha restaurado " & daño & " puntos de vida." & FONTTYPE_FIGHT)
Else
Call SendData(ToIndex, UserIndex, 0, "||Te has restaurado " & daño & " puntos de vida." & FONTTYPE_FIGHT)
End If


ElseIf Hechizos(H).SubeHP = 2 Then

If UserIndex = tempchr Then
Call SendData(ToIndex, UserIndex, 0, "||No puedes atacarte a vos mismo." & FONTTYPE_FIGHT)
Exit Sub
End If

daño = RandomNumber(Hechizos(H).MinHP, Hechizos(H).MaxHP)
daño = daño + Porcentaje(daño, 3 * UserList(UserIndex).Stats.ELV)

If Not PuedeAtacar(UserIndex, tempchr) Then Exit Sub

If UserIndex <> tempchr Then
Call UsuarioAtacadoPorUsuario(UserIndex, tempchr)
End If

Call InfoHechizo(UserIndex)
UserList(tempchr).Stats.MinHP = UserList(tempchr).Stats.MinHP - daño

Call SendData(ToIndex, UserIndex, 0, "||Le has quitado " & daño & " puntos de vida a " & UserList(tempchr).Name & FONTTYPE_FIGHT)
Call SendData(ToIndex, tempchr, 0, "||" & UserList(UserIndex).Name & " te ha quitado " & daño & " puntos de vida." & FONTTYPE_FIGHT)

'Muere
If UserList(tempchr).Stats.MinHP < 1 Then
Call ContarMuerte(tempchr, UserIndex)
UserList(tempchr).Stats.MinHP = 0
Call ActStats(tempchr, UserIndex)
Call UserDie(tempchr)
End If


End If
If Hechizos(H).Envenena = 1 Then
If Not PuedeAtacar(UserIndex, tempchr) Then Exit Sub
If UserIndex <> tempchr Then
Call UsuarioAtacadoPorUsuario(UserIndex, tempchr)
End If
UserList(tempchr).flags.Envenenado = 1
Call InfoHechizo(UserIndex)
End If

If Hechizos(H).CuraVeneno = 1 Then
    If UserList(tempchr).flags.Envenenado = 0 Then
        Call SendData(ToIndex, tempchr, 0, "||El objetivo no parece estar envenenado." & FONTTYPE_INFO)
        Exit Sub
    Else
        UserList(tempchr).flags.Envenenado = 0
        Call InfoHechizo(UserIndex)
    End If
End If
If Hechizos(H).Revivir = 1 Then
If UserList(tempchr).flags.Muerto = 1 Then
If Not Criminal(tempchr) Then
If tempchr <> UserIndex Then
Call AddtoVar(UserList(UserIndex).Reputacion.NobleRep, 500, MAXREP)
Call SendData(ToIndex, UserIndex, 0, "||¡Los Dioses te sonrien, has ganado 500 puntos de nobleza!." & FONTTYPE_INFO)
End If
End If

Call RevivirUsuario(tempchr)
End If
Call InfoHechizo(UserIndex)
End If

End Sub

Sub HandleHechizoUsuario(ByVal UserIndex As Integer, ByVal uh As Integer)
Dim atak As Integer
Dim b As Boolean
If UserIndex <> UserList(UserIndex).flags.TargetUser Then
    atak = UserList(UserIndex).flags.TargetUser
    'If RandomNumber(0, 100) >= ((UserList(UserIndex).Stats.UserAtributos(Carisma) + UserList(UserIndex).Stats.ELV) - UserList(atak).Stats.ELV) Then
        'Call SendData(ToIndex, atak, 0, "||Gracias a tu Carisma no te ha afectado el hechizo." & FONTTYPE_INFO)
    '    Exit Sub
End If
Select Case Hechizos(uh).Tipo
    Case uEstado ' Afectan estados (por ejem : Envenenamiento)
       Call HechizoEstadoUsuario(UserIndex, b)
    Case uPropiedades ' Afectan HP,MANA,STAMINA,ETC
       Call HechizoPropUsuario(UserIndex, b)
End Select
If b Then
    Call SubirSkill(UserIndex, Magia)
    'If Hechizos(uh).Resis = 1 Then Call SubirSkill(UserList(UserIndex).Flags.TargetUser, Resis)
    UserList(UserIndex).Stats.MinMAN = UserList(UserIndex).Stats.MinMAN - Hechizos(uh).ManaRequerido
    If UserList(UserIndex).Stats.MinMAN < 0 Then UserList(UserIndex).Stats.MinMAN = 0
    Call SendUserStatsBox(UserIndex)
    Call SendUserStatsBox(UserList(UserIndex).flags.TargetUser)
    UserList(UserIndex).flags.TargetUser = 0
End If

End Sub

Sub HandleHechizoNPC(ByVal UserIndex As Integer, ByVal uh As Integer)



Dim b As Boolean

Select Case Hechizos(uh).Tipo
    Case uEstado ' Afectan estados (por ejem : Envenenamiento)
       Call HechizoEstadoNPC(UserList(UserIndex).flags.TargetNpc, uh, b, UserIndex)
    Case uPropiedades ' Afectan HP,MANA,STAMINA,ETC
       Call HechizoPropNPC(uh, UserList(UserIndex).flags.TargetNpc, UserIndex, b)
End Select

If b Then
    Call SubirSkill(UserIndex, Magia)
    UserList(UserIndex).flags.TargetNpc = 0
    UserList(UserIndex).Stats.MinMAN = UserList(UserIndex).Stats.MinMAN - Hechizos(uh).ManaRequerido
    If UserList(UserIndex).Stats.MinMAN < 0 Then UserList(UserIndex).Stats.MinMAN = 0
    Call SendUserStatsBox(UserIndex)
End If

End Sub
Sub LanzarHechizo(Index As Integer, UserIndex As Integer)



Dim uh As Integer
Dim exito As Boolean

uh = UserList(UserIndex).Stats.UserHechizos(Index)

If PuedeLanzar(UserIndex, uh) Then
    Select Case Hechizos(uh).Target
        
        Case uUsuarios
            If UserList(UserIndex).flags.TargetUser > 0 Then
                Call HandleHechizoUsuario(UserIndex, uh)
            Else
                Call SendData(ToIndex, UserIndex, 0, "||Este hechizo actua solo sobre usuarios." & FONTTYPE_INFO)
            End If
        Case uNPC
            If UserList(UserIndex).flags.TargetNpc > 0 Then
                Call HandleHechizoNPC(UserIndex, uh)
            Else
                Call SendData(ToIndex, UserIndex, 0, "||Este hechizo solo afecta a los npcs." & FONTTYPE_INFO)
            End If
        Case uUsuariosYnpc
            If UserList(UserIndex).flags.TargetUser > 0 Then
                Call HandleHechizoUsuario(UserIndex, uh)
            ElseIf UserList(UserIndex).flags.TargetNpc > 0 Then
                Call HandleHechizoNPC(UserIndex, uh)
            Else
                Call SendData(ToIndex, UserIndex, 0, "||Target invalido." & FONTTYPE_INFO)
            End If
        Case uTerreno
            Call HandleHechizoTerreno(UserIndex, uh)
    End Select
    
End If
                

End Sub
Sub HechizoEstadoUsuario(ByVal UserIndex As Integer, ByRef b As Boolean)



Dim H As Integer, TU As Integer
H = UserList(UserIndex).Stats.UserHechizos(UserList(UserIndex).flags.Hechizo)
TU = UserList(UserIndex).flags.TargetUser

If Hechizos(H).Metamorfosis = 1 Then

    If UserList(TU).flags.Navegando = 1 Then
        Call SendData(ToIndex, UserIndex, 0, "||¡No puedes transformar a alguien que esta navegando!." & FONTTYPE_INFO)
        Exit Sub
    End If
    If UserList(TU).flags.Muerto = 1 Then
        Call SendData(ToIndex, UserIndex, 0, "||¡El Usuario esta muerto!." & FONTTYPE_INFO)
        Exit Sub
    End If
    If UserList(TU).flags.Transformado = 1 Then
        Call SendData(ToIndex, UserIndex, 0, "||¡El Usuario ya esta transformado!." & FONTTYPE_INFO)
        Exit Sub
    End If
    If UserList(TU).flags.HechizoMeta <> 0 Then
        Dim LoopX As Integer
        For LoopX = 1 To NUMATRIBUTOS
            UserList(TU).Stats.UserAtributos(LoopX) = UserList(TU).Stats.UserAtributosBackUP(LoopX)
        Next
    End If
    UserList(TU).flags.HechizoMeta = H
    UserList(TU).flags.Transformado = 1
    Call DoMetamorfosis(TU, Hechizos(H).Body, True)
    Call InfoHechizo(UserIndex)
    b = True
End If

If Hechizos(H).Invisibilidad = 1 Then
   UserList(TU).flags.Invisible = 1
   Call SendData(ToMap, 0, UserList(TU).Pos.Map, "NOVER" & UserList(TU).Char.CharIndex & ",1")
   Call InfoHechizo(UserIndex)
   Call HechizoPropUsuario(UserIndex, b)
   b = True
End If

If Hechizos(H).Envenena = 1 Then
        If Not PuedeAtacar(UserIndex, TU) Then Exit Sub
        If UserIndex <> TU Then
            Call UsuarioAtacadoPorUsuario(UserIndex, TU)
        End If
        UserList(TU).flags.Envenenado = 1
        Call InfoHechizo(UserIndex)
        Call HechizoPropUsuario(UserIndex, b)
        b = True
Else
    If Hechizos(H).Envenena = 2 Then
            If Not PuedeAtacar(UserIndex, TU) Then Exit Sub
            If UserIndex <> TU Then
                Call UsuarioAtacadoPorUsuario(UserIndex, TU)
            End If
            UserList(TU).flags.Envenenado = 2
            Call InfoHechizo(UserIndex)
            Call HechizoPropUsuario(UserIndex, b)
            b = True
    
    End If
End If
If Hechizos(H).CuraVeneno = 1 Then
    If UserList(TU).flags.Envenenado = 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||El objetivo no parece estar envenenado." & FONTTYPE_INFO)
        Exit Sub
    ElseIf UserList(TU).flags.Envenenado = 1 Then
            UserList(TU).flags.Envenenado = 0
            Call InfoHechizo(UserIndex)
            b = True
    End If
End If

If Hechizos(H).Maldicion = 1 Then
        If Not PuedeAtacar(UserIndex, TU) Then Exit Sub
        If UserIndex <> TU Then
            Call UsuarioAtacadoPorUsuario(UserIndex, TU)
        End If
        UserList(TU).flags.Maldicion = 1
        Call InfoHechizo(UserIndex)
        Call HechizoPropUsuario(UserIndex, b)
        b = True
End If

If Hechizos(H).RemoverMaldicion = 1 Then
        UserList(TU).flags.Maldicion = 0
        Call InfoHechizo(UserIndex)
        Call HechizoPropUsuario(UserIndex, b)
        b = True
End If

If Hechizos(H).Bendicion = 1 Then
        UserList(TU).flags.Bendicion = 1
        Call InfoHechizo(UserIndex)
        Call HechizoPropUsuario(UserIndex, b)
        b = True
End If

If Hechizos(H).Paraliza = 1 Then
     If UserList(TU).flags.Paralizado = 0 Then
            If Not PuedeAtacar(UserIndex, TU) Then Exit Sub
            
            If UserIndex <> TU Then
                Call UsuarioAtacadoPorUsuario(UserIndex, TU)
            End If
            
            UserList(TU).flags.Paralizado = 1
            If UserList(UserIndex).Stats.ELV <= 20 Then
                UserList(TU).Counters.Paralisis = IntervaloParalizado
            Else
                If UserList(UserIndex).Stats.ELV >= 20 And UserList(UserIndex).Stats.ELV <= 40 Then
                    UserList(TU).Counters.Paralisis = IntervaloParalizado * 2
                Else
                    If UserList(UserIndex).Stats.ELV >= 40 Then
                        UserList(TU).Counters.Paralisis = IntervaloParalizado * 3
                    End If
                End If
            End If
            Call SendData(ToIndex, TU, 0, "PARADOK")
            Call InfoHechizo(UserIndex)
            Call HechizoPropUsuario(UserIndex, b)
            b = True
    End If
End If

If Hechizos(H).RemoverParalisis = 1 Then
    If UserList(TU).flags.Paralizado = 1 Then
                UserList(TU).flags.Paralizado = 0
                Call SendData(ToIndex, TU, 0, "PARADOK")
                Call InfoHechizo(UserIndex)
                Call HechizoPropUsuario(UserIndex, b)
                b = True
    End If
End If

If Hechizos(H).Revivir = 1 Then
    If UserList(TU).flags.Muerto = 1 Then
        If Not Criminal(TU) Then
                If TU <> UserIndex Then
                    Call AddtoVar(UserList(UserIndex).Reputacion.NobleRep, 500, MAXREP)
                    Call SendData(ToIndex, UserIndex, 0, "||¡Los Dioses te sonrien, has ganado 500 puntos de nobleza!." & FONTTYPE_INFO)
                End If
        End If
        
        Call RevivirUsuario(TU)
    End If
    Call InfoHechizo(UserIndex)
    Call HechizoPropUsuario(UserIndex, b)
    b = True
End If

If Hechizos(H).Ceguera = 1 Then
        If Not PuedeAtacar(UserIndex, TU) Then Exit Sub
        If UserIndex <> TU Then
            Call UsuarioAtacadoPorUsuario(UserIndex, TU)
        End If
        UserList(TU).flags.Ceguera = 1
            If UserList(UserIndex).Stats.ELV <= 20 Then
                UserList(TU).Counters.Ceguera = IntervaloParalizado
            Else
                If UserList(UserIndex).Stats.ELV >= 20 And UserList(UserIndex).Stats.ELV <= 40 Then
                    UserList(TU).Counters.Ceguera = IntervaloParalizado * 2
                Else
                    If UserList(UserIndex).Stats.ELV >= 40 Then
                        UserList(TU).Counters.Ceguera = IntervaloParalizado * 3
                    End If
                End If
            End If
        Call SendData(ToIndex, TU, 0, "CEGU")
        Call InfoHechizo(UserIndex)
        Call HechizoPropUsuario(UserIndex, b)
        b = True
End If

If Hechizos(H).Estupidez = 1 Then
        If Not PuedeAtacar(UserIndex, TU) Then Exit Sub
        If UserIndex <> TU Then
            Call UsuarioAtacadoPorUsuario(UserIndex, TU)
        End If
        UserList(TU).flags.Estupidez = 1
            If UserList(UserIndex).Stats.ELV <= 20 Then
                UserList(TU).Counters.Ceguera = IntervaloParalizado
            Else
                If UserList(UserIndex).Stats.ELV >= 20 And UserList(UserIndex).Stats.ELV <= 40 Then
                    UserList(TU).Counters.Ceguera = IntervaloParalizado * 2
                Else
                    If UserList(UserIndex).Stats.ELV >= 40 Then
                        UserList(TU).Counters.Ceguera = IntervaloParalizado * 3
                    End If
                End If
            End If
        Call SendData(ToIndex, TU, 0, "DUMB")
        Call InfoHechizo(UserIndex)
        Call HechizoPropUsuario(UserIndex, b)
        b = True
End If

End Sub
Sub HechizoEstadoNPC(ByVal NpcIndex As Integer, ByVal hIndex As Integer, ByRef b As Boolean, ByVal UserIndex As Integer)



If Hechizos(hIndex).Invisibilidad = 1 Then
   Call InfoHechizo(UserIndex)
   Npclist(NpcIndex).flags.Invisible = 1
   b = True
End If

If Hechizos(hIndex).Envenena = 1 Then
   If Npclist(NpcIndex).Attackable = 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar a ese npc." & FONTTYPE_INFO)
        Exit Sub
   End If
   Call InfoHechizo(UserIndex)
   Npclist(NpcIndex).flags.Envenenado = 1
   b = True
End If

If Hechizos(hIndex).CuraVeneno = 1 Then
   Call InfoHechizo(UserIndex)
   Npclist(NpcIndex).flags.Envenenado = 0
   b = True
End If

If Hechizos(hIndex).Maldicion = 1 Then
   If Npclist(NpcIndex).Attackable = 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar a ese npc." & FONTTYPE_INFO)
        Exit Sub
   End If
   Call InfoHechizo(UserIndex)
   Npclist(NpcIndex).flags.Maldicion = 1
   b = True
End If

If Hechizos(hIndex).RemoverMaldicion = 1 Then
   Call InfoHechizo(UserIndex)
   Npclist(NpcIndex).flags.Maldicion = 0
   b = True
End If

If Hechizos(hIndex).Bendicion = 1 Then
   Call InfoHechizo(UserIndex)
   Npclist(NpcIndex).flags.Bendicion = 1
   b = True
End If

If Hechizos(hIndex).Paraliza = 1 Then
   If Npclist(NpcIndex).flags.AfectaParalisis = 0 Then
            Call InfoHechizo(UserIndex)
            Npclist(NpcIndex).flags.Paralizado = 1
            Npclist(NpcIndex).Contadores.Paralisis = IntervaloParalizado
            b = True
   Else
      Call SendData(ToIndex, UserIndex, 0, "||El npc es inmune a este hechizo." & FONTTYPE_FIGHT)
   End If
End If

If Hechizos(hIndex).RemoverParalisis = 1 Then
   If Npclist(NpcIndex).flags.Paralizado = 1 Then
            Call InfoHechizo(UserIndex)
            Npclist(NpcIndex).flags.Paralizado = 0
            Npclist(NpcIndex).Contadores.Paralisis = 0
            b = True
   Else
      Call SendData(ToIndex, UserIndex, 0, "||El npc no esta paralizado." & FONTTYPE_FIGHT)
   End If
End If

 


End Sub

Sub HechizoPropNPC(ByVal hIndex As Integer, ByVal NpcIndex As Integer, ByVal UserIndex As Integer, ByRef b As Boolean)

Dim daño As Integer
Dim experienciaporgolpe As Integer

'Salud
If Hechizos(hIndex).SubeHP = 1 Then
If Npclist(NpcIndex).Stats.MinHP = Npclist(NpcIndex).Stats.MaxHP Then
    Call SendData(ToIndex, UserIndex, 0, "||La criatura parece no tener herida alguna." & FONTTYPE_INFO)
    Exit Sub
End If
daño = RandomNumber(Hechizos(hIndex).MinHP, Hechizos(hIndex).MaxHP)
daño = daño + Porcentaje(daño, 3 * UserList(UserIndex).Stats.ELV)
Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "||" & vbGreen & "°+" & daño & "°" & str(Npclist(NpcIndex).Char.CharIndex))

Call InfoHechizo(UserIndex)
Call AddtoVar(Npclist(NpcIndex).Stats.MinHP, daño, Npclist(NpcIndex).Stats.MaxHP)
Call SendData(ToIndex, UserIndex, 0, "||Has curado " & daño & " puntos de salud a la criatura." & FONTTYPE_FIGHT)
b = True
ElseIf Hechizos(hIndex).SubeHP = 2 Then

If Npclist(NpcIndex).Attackable = 0 Then
Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar a ese npc." & FONTTYPE_INFO)
Exit Sub
End If

daño = RandomNumber(Hechizos(hIndex).MinHP, Hechizos(hIndex).MaxHP)
daño = daño + Porcentaje(daño, 3 * UserList(UserIndex).Stats.ELV)

Call CheckPets(NpcIndex, UserIndex)

Call InfoHechizo(UserIndex)
b = True
Call NpcAtacado(NpcIndex, UserIndex)
If Npclist(NpcIndex).flags.Snd2 > 0 Then Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & Npclist(NpcIndex).flags.Snd2)

Npclist(NpcIndex).Stats.MinHP = Npclist(NpcIndex).Stats.MinHP - daño
If Npclist(NpcIndex).Stats.MinHP < 0 Then Npclist(NpcIndex).Stats.MinHP = 0
experienciaporgolpe = ((daño * Npclist(NpcIndex).GiveEXP) / Npclist(NpcIndex).Stats.MaxHP) / 2

If experienciaporgolpe > Npclist(NpcIndex).GiveEXP Then
experienciaporgolpe = Npclist(NpcIndex).GiveEXP / 2
End If

If daño >= 1 And experienciaporgolpe <= 0 Then
experienciaporgolpe = 1
End If

Npclist(NpcIndex).GiveEXP = Npclist(NpcIndex).GiveEXP - experienciaporgolpe
Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "||" & vbRed & "°-" & daño & "°" & str(Npclist(NpcIndex).Char.CharIndex))
SendData ToIndex, UserIndex, 0, "||Le has causado " & daño & " puntos de daño a la criatura" & FONTTYPE_FIGHT
Call AddtoVar(UserList(UserIndex).Stats.Exp, experienciaporgolpe, MAXEXP)
SendData ToIndex, UserIndex, 0, "||Has ganado " & experienciaporgolpe & " puntos de experiencia" & FONTTYPE_FIGHT
Call SendData(ToIndex, UserIndex, 0, "||" & Npclist(NpcIndex).Name & " le queda " & Npclist(NpcIndex).Stats.MinHP & "/" & Npclist(NpcIndex).Stats.MaxHP & " de vida" & FONTTYPE_FIGHT)
If Npclist(NpcIndex).Stats.MinHP < 0 Then
End If
If Npclist(NpcIndex).Stats.MinHP < 1 Then
Npclist(NpcIndex).Stats.MinHP = 0
Call MuereNpc(NpcIndex, UserIndex)
End If
Call CheckUserLevel(UserIndex)
End If

End Sub


Sub InfoHechizo(ByVal UserIndex As Integer)


    Dim H As Integer
    H = UserList(UserIndex).Stats.UserHechizos(UserList(UserIndex).flags.Hechizo)
    
    
    Call DecirPalabrasMagicas(Hechizos(H).PalabrasMagicas, UserIndex)
    Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & Hechizos(H).WAV)
    
    If UserList(UserIndex).flags.TargetUser > 0 Then
        Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserList(UserIndex).flags.TargetUser).Char.CharIndex & "," & Hechizos(H).FXgrh & "," & Hechizos(H).loops)
    ElseIf UserList(UserIndex).flags.TargetNpc > 0 Then
        Call SendData(ToPCArea, UserIndex, Npclist(UserList(UserIndex).flags.TargetNpc).Pos.Map, "CFX" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & "," & Hechizos(H).FXgrh & "," & Hechizos(H).loops)
    End If
    
    If UserList(UserIndex).flags.TargetUser > 0 Then
        If UserIndex <> UserList(UserIndex).flags.TargetUser Then
            Call SendData(ToIndex, UserIndex, 0, "||" & Hechizos(H).HechizeroMsg & " " & UserList(UserList(UserIndex).flags.TargetUser).Name & FONTTYPE_FIGHT)
            Call SendData(ToIndex, UserList(UserIndex).flags.TargetUser, 0, "||" & UserList(UserIndex).Name & " " & Hechizos(H).TargetMsg & FONTTYPE_FIGHT)
        Else
            Call SendData(ToIndex, UserIndex, 0, "||" & Hechizos(H).PropioMsg & FONTTYPE_FIGHT)
        End If
    ElseIf UserList(UserIndex).flags.TargetNpc > 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||" & Hechizos(H).HechizeroMsg & " " & "la criatura." & FONTTYPE_FIGHT)
    End If
    
End Sub

Sub HechizoPropUsuario(ByVal UserIndex As Integer, ByRef b As Boolean)

Dim H As Integer
Dim daño As Integer
Dim tempchr As Integer
    
H = UserList(UserIndex).Stats.UserHechizos(UserList(UserIndex).flags.Hechizo)
tempchr = UserList(UserIndex).flags.TargetUser
      
'Hambre
If Hechizos(H).SubeHam = 1 Then
    
    Call InfoHechizo(UserIndex)
    
    daño = RandomNumber(Hechizos(H).MinHam, Hechizos(H).MaxHam)
    
    Call AddtoVar(UserList(tempchr).Stats.MinHam, _
         daño, UserList(tempchr).Stats.MaxHam)
    
    If UserIndex <> tempchr Then
        Call SendData(ToIndex, UserIndex, 0, "||Le has restaurado " & daño & " puntos de hambre a " & UserList(tempchr).Name & FONTTYPE_FIGHT)
        Call SendData(ToIndex, tempchr, 0, "||" & UserList(UserIndex).Name & " te ha restaurado " & daño & " puntos de hambre." & FONTTYPE_FIGHT)
    Else
        Call SendData(ToIndex, UserIndex, 0, "||Te has restaurado " & daño & " puntos de hambre." & FONTTYPE_FIGHT)
    End If
    
    Call EnviarHambreYsed(tempchr)
    b = True
    
ElseIf Hechizos(H).SubeHam = 2 Then
    If Not PuedeAtacar(UserIndex, tempchr) Then Exit Sub
    
    If UserIndex <> tempchr Then
        Call UsuarioAtacadoPorUsuario(UserIndex, tempchr)
    End If
    
    Call InfoHechizo(UserIndex)
    
    daño = RandomNumber(Hechizos(H).MinHam, Hechizos(H).MaxHam)
    
    UserList(tempchr).Stats.MinHam = UserList(tempchr).Stats.MinHam - daño
    
    If UserList(tempchr).Stats.MinHam < 0 Then UserList(tempchr).Stats.MinHam = 0
    
    If UserIndex <> tempchr Then
        Call SendData(ToIndex, UserIndex, 0, "||Le has quitado " & daño & " puntos de hambre a " & UserList(tempchr).Name & FONTTYPE_FIGHT)
        Call SendData(ToIndex, tempchr, 0, "||" & UserList(UserIndex).Name & " te ha quitado " & daño & " puntos de hambre." & FONTTYPE_FIGHT)
    Else
        Call SendData(ToIndex, UserIndex, 0, "||Te has quitado " & daño & " puntos de hambre." & FONTTYPE_FIGHT)
    End If
    
    Call EnviarHambreYsed(tempchr)
    
    b = True
    
    If UserList(tempchr).Stats.MinHam < 1 Then
        UserList(tempchr).Stats.MinHam = 0
        UserList(tempchr).flags.Hambre = 1
    End If
    Call CheckUserLevel(UserIndex)
    
End If

'Sed
If Hechizos(H).SubeSed = 1 Then
    
    Call InfoHechizo(UserIndex)
    
    Call AddtoVar(UserList(tempchr).Stats.MinAGU, daño, _
         UserList(tempchr).Stats.MaxAGU)
         
    If UserIndex <> tempchr Then
      Call SendData(ToIndex, UserIndex, 0, "||Le has restaurado " & daño & " puntos de sed a " & UserList(tempchr).Name & FONTTYPE_FIGHT)
      Call SendData(ToIndex, tempchr, 0, "||" & UserList(UserIndex).Name & " te ha restaurado " & daño & " puntos de sed." & FONTTYPE_FIGHT)
    Else
      Call SendData(ToIndex, UserIndex, 0, "||Te has restaurado " & daño & " puntos de sed." & FONTTYPE_FIGHT)
    End If
    
    b = True
    
ElseIf Hechizos(H).SubeSed = 2 Then
    
    If Not PuedeAtacar(UserIndex, tempchr) Then Exit Sub
    
    If UserIndex <> tempchr Then
        Call UsuarioAtacadoPorUsuario(UserIndex, tempchr)
    End If
    
    Call InfoHechizo(UserIndex)
    
    UserList(tempchr).Stats.MinAGU = UserList(tempchr).Stats.MinAGU - daño
    
    If UserIndex <> tempchr Then
        Call SendData(ToIndex, UserIndex, 0, "||Le has quitado " & daño & " puntos de sed a " & UserList(tempchr).Name & FONTTYPE_FIGHT)
        Call SendData(ToIndex, tempchr, 0, "||" & UserList(UserIndex).Name & " te ha quitado " & daño & " puntos de sed." & FONTTYPE_FIGHT)
    Else
        Call SendData(ToIndex, UserIndex, 0, "||Te has quitado " & daño & " puntos de sed." & FONTTYPE_FIGHT)
    End If
    
    If UserList(tempchr).Stats.MinAGU < 1 Then
            UserList(tempchr).Stats.MinAGU = 0
            UserList(tempchr).flags.Sed = 1
    End If
    
    b = True
End If

' <-------- Agilidad ---------->
If Hechizos(H).SubeAgilidad = 1 Then
    
    Call InfoHechizo(UserIndex)
    daño = RandomNumber(Hechizos(H).MinAgilidad, Hechizos(H).MaxAgilidad)
    
    UserList(tempchr).flags.DuracionEfecto = 1200
    Call AddtoVar(UserList(tempchr).Stats.UserAtributos(Agilidad), daño, MAXATRIBUTOS)
    UserList(tempchr).flags.TomoPocion = True
    b = True
    
ElseIf Hechizos(H).SubeAgilidad = 2 Then
    
    If Not PuedeAtacar(UserIndex, tempchr) Then Exit Sub
    
    If UserIndex <> tempchr Then
        Call UsuarioAtacadoPorUsuario(UserIndex, tempchr)
    End If
    
    Call InfoHechizo(UserIndex)
    
    UserList(tempchr).flags.TomoPocion = True
    daño = RandomNumber(Hechizos(H).MinAgilidad, Hechizos(H).MaxAgilidad)
    UserList(tempchr).flags.DuracionEfecto = 700
    UserList(tempchr).Stats.UserAtributos(Agilidad) = UserList(tempchr).Stats.UserAtributos(Agilidad) - daño
    If UserList(tempchr).Stats.UserAtributos(Agilidad) < MINATRIBUTOS Then UserList(tempchr).Stats.UserAtributos(Agilidad) = MINATRIBUTOS
    b = True
    
End If

' <-------- Fuerza ---------->
If Hechizos(H).SubeFuerza = 1 Then
    
    Call InfoHechizo(UserIndex)
    daño = RandomNumber(Hechizos(H).MinFuerza, Hechizos(H).MaxFuerza)
    
    UserList(tempchr).flags.DuracionEfecto = 1200
    
    Call AddtoVar(UserList(tempchr).Stats.UserAtributos(Fuerza), daño, MAXATRIBUTOS)
    UserList(tempchr).flags.TomoPocion = True
    b = True
    
ElseIf Hechizos(H).SubeFuerza = 2 Then

    If Not PuedeAtacar(UserIndex, tempchr) Then Exit Sub
    
    If UserIndex <> tempchr Then
        Call UsuarioAtacadoPorUsuario(UserIndex, tempchr)
    End If
    
    Call InfoHechizo(UserIndex)
    
    UserList(tempchr).flags.TomoPocion = True
    
    daño = RandomNumber(Hechizos(H).MinFuerza, Hechizos(H).MaxFuerza)
    UserList(tempchr).flags.DuracionEfecto = 700
    UserList(tempchr).Stats.UserAtributos(Fuerza) = UserList(tempchr).Stats.UserAtributos(Fuerza) - daño
    If UserList(tempchr).Stats.UserAtributos(Fuerza) < MINATRIBUTOS Then UserList(tempchr).Stats.UserAtributos(Fuerza) = MINATRIBUTOS
    b = True
    
End If

'Salud
If Hechizos(H).SubeHP = 1 Then
    If UserList(tempchr).Stats.MinHP = UserList(tempchr).Stats.MaxHP Then
        Call SendData(ToIndex, UserIndex, 0, "||El objetivo no parece tener herida alguna." & FONTTYPE_INFO)
        Exit Sub
    End If
    daño = RandomNumber(Hechizos(H).MinHP, Hechizos(H).MaxHP)
    daño = daño + Porcentaje(daño, 3 * UserList(UserIndex).Stats.ELV)
    
    Call InfoHechizo(UserIndex)
    
    Call AddtoVar(UserList(tempchr).Stats.MinHP, daño, _
         UserList(tempchr).Stats.MaxHP)
    If UserIndex <> tempchr Then
        Call SendData(ToIndex, UserIndex, 0, "||Le has restaurado " & daño & " puntos de vida a " & UserList(tempchr).Name & FONTTYPE_FIGHT)
        Call SendData(ToIndex, tempchr, 0, "||" & UserList(UserIndex).Name & " te ha restaurado " & daño & " puntos de vida." & FONTTYPE_FIGHT)
    Else
        Call SendData(ToIndex, UserIndex, 0, "||Te has restaurado " & daño & " puntos de vida." & FONTTYPE_FIGHT)
    End If
    
    b = True
ElseIf Hechizos(H).SubeHP = 2 Then
    
    If UserIndex = tempchr Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes atacarte a vos mismo." & FONTTYPE_FIGHT)
        Exit Sub
    End If
    
    daño = RandomNumber(Hechizos(H).MinHP, Hechizos(H).MaxHP)
    daño = daño + Porcentaje(daño, 3 * UserList(UserIndex).Stats.ELV)
    
    If Not PuedeAtacar(UserIndex, tempchr) Then Exit Sub
    
    If UserIndex <> tempchr Then
        Call UsuarioAtacadoPorUsuario(UserIndex, tempchr)
    End If
    
    Call InfoHechizo(UserIndex)
    UserList(tempchr).Stats.MinHP = UserList(tempchr).Stats.MinHP - daño
    
    Call SendData(ToIndex, UserIndex, 0, "||Le has quitado " & daño & " puntos de vida a " & UserList(tempchr).Name & FONTTYPE_FIGHT)
    Call SendData(ToIndex, tempchr, 0, "||" & UserList(UserIndex).Name & " te ha quitado " & daño & " puntos de vida." & FONTTYPE_FIGHT)
    
    'Muere
    If UserList(tempchr).Stats.MinHP < 1 Then
        Call ContarMuerte(tempchr, UserIndex)
        UserList(tempchr).Stats.MinHP = 0
        Call ActStats(tempchr, UserIndex)
        Call UserDie(tempchr)
    End If
    
    b = True
End If

'Mana
If Hechizos(H).SubeMana = 1 Then
    
    Call InfoHechizo(UserIndex)
    Call AddtoVar(UserList(tempchr).Stats.MinMAN, daño, UserList(tempchr).Stats.MaxMAN)
    
    If UserIndex <> tempchr Then
        Call SendData(ToIndex, UserIndex, 0, "||Le has restaurado " & daño & " puntos de mana a " & UserList(tempchr).Name & FONTTYPE_FIGHT)
        Call SendData(ToIndex, tempchr, 0, "||" & UserList(UserIndex).Name & " te ha restaurado " & daño & " puntos de mana." & FONTTYPE_FIGHT)
    Else
        Call SendData(ToIndex, UserIndex, 0, "||Te has restaurado " & daño & " puntos de mana." & FONTTYPE_FIGHT)
    End If
    
    b = True
    
ElseIf Hechizos(H).SubeMana = 2 Then
    If Not PuedeAtacar(UserIndex, tempchr) Then Exit Sub
    
    If UserIndex <> tempchr Then
        Call UsuarioAtacadoPorUsuario(UserIndex, tempchr)
    End If
    
    Call InfoHechizo(UserIndex)
    
    If UserIndex <> tempchr Then
        Call SendData(ToIndex, UserIndex, 0, "||Le has quitado " & daño & " puntos de mana a " & UserList(tempchr).Name & FONTTYPE_FIGHT)
        Call SendData(ToIndex, tempchr, 0, "||" & UserList(UserIndex).Name & " te ha quitado " & daño & " puntos de mana." & FONTTYPE_FIGHT)
    Else
        Call SendData(ToIndex, UserIndex, 0, "||Te has quitado " & daño & " puntos de mana." & FONTTYPE_FIGHT)
    End If
    
    UserList(tempchr).Stats.MinMAN = UserList(tempchr).Stats.MinMAN - daño
    If UserList(tempchr).Stats.MinMAN < 1 Then UserList(tempchr).Stats.MinMAN = 0
    b = True
    
End If

'Stamina
If Hechizos(H).SubeSta = 1 Then
    Call InfoHechizo(UserIndex)
    Call AddtoVar(UserList(tempchr).Stats.MinSta, daño, _
         UserList(tempchr).Stats.MaxSta)
    If UserIndex <> tempchr Then
         Call SendData(ToIndex, UserIndex, 0, "||Le has restaurado " & daño & " puntos de vitalidad a " & UserList(tempchr).Name & FONTTYPE_FIGHT)
         Call SendData(ToIndex, tempchr, 0, "||" & UserList(UserIndex).Name & " te ha restaurado " & daño & " puntos de vitalidad." & FONTTYPE_FIGHT)
    Else
        Call SendData(ToIndex, UserIndex, 0, "||Te has restaurado " & daño & " puntos de vitalidad." & FONTTYPE_FIGHT)
    End If
    b = True
ElseIf Hechizos(H).SubeMana = 2 Then
    If Not PuedeAtacar(UserIndex, tempchr) Then Exit Sub
    
    If UserIndex <> tempchr Then
        Call UsuarioAtacadoPorUsuario(UserIndex, tempchr)
    End If
    
    Call InfoHechizo(UserIndex)
    
    If UserIndex <> tempchr Then
        Call SendData(ToIndex, UserIndex, 0, "||Le has quitado " & daño & " puntos de vitalidad a " & UserList(tempchr).Name & FONTTYPE_FIGHT)
        Call SendData(ToIndex, tempchr, 0, "||" & UserList(UserIndex).Name & " te ha quitado " & daño & " puntos de vitalidad." & FONTTYPE_FIGHT)
    Else
        Call SendData(ToIndex, UserIndex, 0, "||Te has quitado " & daño & " puntos de vitalidad." & FONTTYPE_FIGHT)
    End If
    
    UserList(tempchr).Stats.MinSta = UserList(tempchr).Stats.MinSta - daño
    
    If UserList(tempchr).Stats.MinSta < 1 Then UserList(tempchr).Stats.MinSta = 0
    b = True
End If


End Sub

Sub UpdateUserHechizos(ByVal UpdateAll As Boolean, ByVal UserIndex As Integer, ByVal Slot As Byte)

'Call LogTarea("Sub UpdateUserHechizos")

Dim LoopC As Byte

'Actualiza un solo slot
If Not UpdateAll Then

    'Actualiza el inventario
    If UserList(UserIndex).Stats.UserHechizos(Slot) > 0 Then
        Call ChangeUserHechizo(UserIndex, Slot, UserList(UserIndex).Stats.UserHechizos(Slot))
    Else
        Call ChangeUserHechizo(UserIndex, Slot, 0)
    End If

Else

'Actualiza todos los slots
For LoopC = 1 To MAXUSERHECHIZOS

        'Actualiza el inventario
        If UserList(UserIndex).Stats.UserHechizos(LoopC) > 0 Then
            Call ChangeUserHechizo(UserIndex, LoopC, UserList(UserIndex).Stats.UserHechizos(LoopC))
        Else
            Call ChangeUserHechizo(UserIndex, LoopC, 0)
        End If

Next LoopC

End If

End Sub

Sub ChangeUserHechizo(ByVal UserIndex As Integer, ByVal Slot As Byte, ByVal Hechizo As Integer)

'Call LogTarea("ChangeUserHechizo")

UserList(UserIndex).Stats.UserHechizos(Slot) = Hechizo


If Hechizo > 0 And Hechizo < NumeroHechizos + 1 Then

    Call SendData(ToIndex, UserIndex, 0, "SHS" & Slot & "," & Hechizo & "," & Hechizos(Hechizo).Nombre)

Else

    Call SendData(ToIndex, UserIndex, 0, "SHS" & Slot & "," & "0" & "," & "(None)")

End If


End Sub
