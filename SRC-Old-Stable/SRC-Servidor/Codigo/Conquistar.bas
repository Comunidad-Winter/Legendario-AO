Attribute VB_Name = "Conquistar"
'Este modulo fue empesado y lo suspendi por la presensia de aprender C
'En el TCP hay que buscar lo siguiente y reemplacarlo por esto

Type MapBlock
    Blocked As Byte
    Graphic(1 To 4) As Integer
    UserIndex As Integer
    NpcIndex As Integer
    OBJInfo As Obj
    TileExit As WorldPos
    trigger As Integer
    '************* Conquistado por razas ***************
    Conquistado_Humano As Byte
    Conquistado_Elfo As Byte
    Conquistado_ElfoOscuro As Byte
    Coqnuistado_Enano As Byte
    Conquistado_Gnomo As Byte
    No_Conquistado As Byte 'Nos ahorramso el trabado de Conquistar = 0
End Type

'eSTA POR EL FINAL PARA DECLARAR CADA RAZA
'Sobre lo otro que hay aca no sirve mucho
'Al principio pone le origen de una gema que no nos gastaremso en poner ese Sub
'Despues esta mas o menos un machete de lo que faltaria agregar o sea
'Cada mapa va a estar programado
'Estoy viendo en eso, vos fijate por el TCP o en algun lugar para declarar cada mapita =)
'Muy pronto pruevo con un programa para mapear para ver si funca la idea
'Hay que buscar los origenes de a penas se comeinza el servidor que se haga lo siguiente:

'Se declare cada mapa

'ACTUALIZACIONES PARA LA PROXIMA VEZ:
' * Pos de lso NPC con uno que contiene una gema
' * Comando para intercambiarla y dominar un mapa

'LO DE LA GEMA NO SIRVE, ERA UN TRABJO PREVIO DEL QUE HABIA HECHO
'Si pdoes hacelo vos porque yo quiero temrinar ocn el C =)
'Saldudos Tavo :D

'Modo Conqusitar

Public MAPA_CONQUISTAR_EJEMPLO As Integer
'Ejemplo que tomamos los datos se va na sacar del server.init

Public Const Lugar_X = 85     'Ejemplo X
Public Const Lugar_Y = 85     'Ejemplo Y


Public Sub Crear_Gema()
'Cremaos al gema de donde se dominara toda la ciudad :D

    Dim wp As WorldPos
    
    wp.Map = MAPA_CONQUISTAR_EJEMPLO
    wp.X = Lugar_X
    wp.Y = Lugar_Y

If InMapBounds(wp.Map, wp.X, wp.Y).ObjIndex = 98 Then     'Si no esta creado se crea nada mas
     Dim MiObj As Obj
     
        MiObj.Amount = 1
        MiObj.ObjIndex = 98     'La Gema seria esta :P
        Call TirarItemAlPiso(wp.Pos, MiObj)
End Sub

Public Sub Map_Stats()

    Dim wp As WorldPos
    
    Select Case wp.Map
        Case MAPA_CONQUISTAR_EJEMPLO
           MapData.Conquistado_Humano = True
'(...)
'Y asi con cada mapa =P
    End Select

End Sub
