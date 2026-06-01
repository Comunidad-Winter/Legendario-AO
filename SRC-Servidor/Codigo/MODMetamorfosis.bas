Attribute VB_Name = "MODMetamorfosis"


'Versión liberada de Legendario AO, por mí (OuTiMe)
'Contáctame en outime@gmail.com
'Actualizaciones, noticias... http://sourceforge.net/projects/legendarioao

Sub DoMetamorfosis(ByVal UserIndex As Integer, ByVal Body As Integer, Optional FX As Boolean = False)
UserList(UserIndex).flags.Transformado = 1
UserList(UserIndex).Counters.Transformado = IntervaloMetamorfosis
Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, val(UserIndex), Body, 0, UserList(UserIndex).Char.Heading, NingunArma, NingunEscudo, NingunCasco)

If UserList(UserIndex).flags.Desnudo = 1 Then 'No pierdes stamina!
UserList(UserIndex).flags.EDesnudo = 1
UserList(UserIndex).flags.Desnudo = 0
End If
If UserList(UserIndex).flags.HechizoMeta <> 0 Then
Call AddtoVar(UserList(UserIndex).Stats.UserAtributos(Fuerza), Hechizos(UserList(UserIndex).flags.HechizoMeta).Fuerza, MAXATRIBUTOS)
Call AddtoVar(UserList(UserIndex).Stats.UserAtributos(Agilidad), Hechizos(UserList(UserIndex).flags.HechizoMeta).Agilidad, MAXATRIBUTOS)
Call AddtoVar(UserList(UserIndex).Stats.MaxHP, Hechizos(UserList(UserIndex).flags.HechizoMeta).Vida, 15000)
Call AddtoVar(UserList(UserIndex).Stats.MaxMAN, Hechizos(UserList(UserIndex).flags.HechizoMeta).Mana, 15000)
Call AddtoVar(UserList(UserIndex).Stats.MinHP, Hechizos(UserList(UserIndex).flags.HechizoMeta).Vida, 15000)
Call AddtoVar(UserList(UserIndex).Stats.MinMAN, Hechizos(UserList(UserIndex).flags.HechizoMeta).Mana, 15000)


End If
If FX Then
Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_MORPH)
Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXWARPMORPH & "," & 0)
End If

End Sub
Public Sub EfectoMetamorfosis(ByVal UserIndex As Integer)

If UserList(UserIndex).Counters.Transformado > 0 Then
UserList(UserIndex).Counters.Transformado = UserList(UserIndex).Counters.Transformado - 1
Exit Sub
Else
Call SendData(ToIndex, UserIndex, 0, "||Has vuelto a la normalidad." & FONTTYPE_INFO)
Call DoTransformar(UserIndex)
Exit Sub
End If

End Sub
Sub DoTransformar(ByVal UserIndex As Integer, Optional ByVal FX As Boolean = True)
Dim LoopX As Integer
For LoopX = 1 To NUMATRIBUTOS
UserList(UserIndex).Stats.UserAtributos(LoopX) = UserList(UserIndex).Stats.UserAtributosBackUP(LoopX)
Next
UserList(UserIndex).flags.Transformado = 0

If UserList(UserIndex).flags.EDesnudo = 1 Then
UserList(UserIndex).flags.Desnudo = 1
End If

If UserList(UserIndex).flags.Muerto = 0 Then
UserList(UserIndex).Char.Head = UserList(UserIndex).OrigChar.Head

If UserList(UserIndex).Invent.ArmourEqpObjIndex > 0 Then
UserList(UserIndex).Char.Body = ObjData(UserList(UserIndex).Invent.ArmourEqpObjIndex).Ropaje
Else
Call DarCuerpoDesnudo(UserIndex)
End If

If UserList(UserIndex).Invent.EscudoEqpObjIndex > 0 Then _
UserList(UserIndex).Char.ShieldAnim = ObjData(UserList(UserIndex).Invent.EscudoEqpObjIndex).ShieldAnim
If UserList(UserIndex).Invent.WeaponEqpObjIndex > 0 Then _
UserList(UserIndex).Char.WeaponAnim = ObjData(UserList(UserIndex).Invent.WeaponEqpObjIndex).WeaponAnim
If UserList(UserIndex).Invent.CascoEqpObjIndex > 0 Then _
UserList(UserIndex).Char.CascoAnim = ObjData(UserList(UserIndex).Invent.CascoEqpObjIndex).CascoAnim
Else
If UserList(UserIndex).Reputacion.Promedio < 0 Then
UserList(UserIndex).Char.Body = iCuerpoMuertoCriminal
UserList(UserIndex).Char.Head = iCabezaMuertoCriminal
Else
UserList(UserIndex).Char.Body = iCuerpoMuerto
UserList(UserIndex).Char.Head = iCabezaMuerto
End If
UserList(UserIndex).Char.ShieldAnim = NingunEscudo
UserList(UserIndex).Char.WeaponAnim = NingunArma
UserList(UserIndex).Char.CascoAnim = NingunCasco
End If



Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)

If FX Then
Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_WARPMORPH)
Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXWARPMORPH & "," & 0)
End If

End Sub


