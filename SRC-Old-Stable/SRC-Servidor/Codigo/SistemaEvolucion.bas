Attribute VB_Name = "SistemaEvolucion"

'Modulo por Lucas Tavolaro Ortiz
'Alabadme xD



Public Sub MainEvol(ByVal UserIndex As Integer)

If UserList(UserIndex).Stats.ELV < 35 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & " Eres muy Joven para evolucionar por ahora " & "°" & str(Npclist(UserList(UserIndex).flags.TargetNPC).Char.charindex))
Exit Sub
End If

'Depende clase va la evo :P

'DEpende los items se va a ver xD
Select Case UCase$(Clase)
    Case "GUERRERO"
        Call Evo_Gue
    Case "CAZADOR"
        Call Evo_Caza
    Case "PALADIN"
        Call Evo_Pala
    Case "ASESINO"
        Call Evo_Ase
    Case "BARDO"
        Call Evo_Bar
    Case Else
        Call Evo_Resto
End Select


End Sub


Public Sub Subir(ByVal UserIndex As Integer)
'Subimos desde aqui con un Call ;)

Dim H As Integer

Select Case UCase$
    Case VIDA
        H = UserList(UserIndex).Stats.MaxHP
        UserList(UserIndex).Stats.MaxHP = H + "HP"
    Case MANA
        H = UserList(UserIndex).Stats.MaxHP
        UserList(UserIndex).Stats.MaxHP = H + "MANA"
    Case MINGOLPE
        H = UserList(UserIndex).Stats.MinHIT
        UserList(UserIndex).Stats.MinHIT = H + "MENGOLPE"
    Case MAYORGOLPE
        H = UserList(UserIndex).Stats.MaxHIT
        UserList(UserIndex).Stats.MaxHIT = H + "MAYGOLPE"
    Case Defensa
        H = UserList(UserIndex).Stats.Def
        UserList(UserIndex).Stats.Def = H + "DEFENSA"
    Case Else
        Call ErrorMessage
End Select
'NO SE CREA BUCLE
End Sub


Public Sub ErrorMessage()
    MsgBox "Se ha produciodo un error", , "Argentum Online"
        Call SendData(ToAdmins, 0, "||Se ha producido un error al ejecutar una accion" & FONTTYPE_INFO)
    
    Open App.Path & "Errores" & ".TXT" For Append Shared As N
        Print #N, " Error surgido a las " & Date
        Print #N, "_____________________________________________________________"
        Print #N, "ERROR FINISHED"
        Close #N
End Sub
