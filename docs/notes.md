# Notas Técnicas, Deuda y Bugs - Legendario AO

*Esta documentación fue generada por y para **Comunidad-Winter** con el objetivo de preservar recursos de Argentum Online.*

---

## 1. Estado de Conservación y Preservación Histórica

El código fuente de **Legendario AO v1.7** es un valioso registro de la era de transición técnica de los servidores de Argentum Online a mediados de los 2000. No obstante, al tratarse de una versión liberada de emergencia debido al cese de actividades del servidor comercial, la base de código posee arrastre de deuda técnica crítica y bugs graves de empaquetamiento que impiden su funcionamiento inmediato sin correcciones de programación.

---

## 2. Análisis Detallado de Bugs Críticos Identificados

### 2.1 El Crasheo Inmediato de Conexión (`frmLogging.frm`)
*   **Componente Afectado:** Cliente de juego (`SRC-Cliente`).
*   **Fichero:** [frmLogging.frm](../SRC-Cliente/CODIGO/frmLogging.frm) (subrutina `Command2_Click`).
*   **Línea de Código Crítica:**
    ```vb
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
    ```

#### El Problema Técnico:
La línea `Open "D:\Morgot-Ao\Servidor\...\ArgentumServer.exe" For Random As #1` intenta abrir un fichero binario local de forma exclusiva y directa en una ruta absoluta del desarrollador original (`OuTiMe`). 
1.  Como este directorio e hipervínculo rígido no existen en ordenadores de terceros, al hacer click en el botón de conexión personalizada, Visual Basic 6 arroja inmediatamente un error en tiempo de ejecución **"Error 76: Path not found"** (Ruta no encontrada).
2.  Dado que el controlador de excepciones está desactivado en esta zona específica, el cliente del juego crashea de forma instantánea al escritorio, impidiendo que el intento de conexión TCP iniciado en la línea inmediatamente superior llegue a culminarse de forma satisfactoria.

#### Solución Recomendada para Desarrolladores:
Comentar o eliminar por completo la instrucción `Open` residual de desarrollo, ya que no cumple ningún propósito funcional dentro del flujo operativo de conexión:
```diff
- Open "D:\Morgot-Ao\Servidor\GNUServidorArgentum099z\ArgentumServer.exe" For Random As #1
+ ' Open "D:\Morgot-Ao\Servidor\GNUServidorArgentum099z\ArgentumServer.exe" For Random As #1 (Removido bug de desarrollo)
```

---

### 2.2 Bypass Total del Filtro MD5 del Cliente (`Admin.bas`)
*   **Componente Afectado:** Servidor de juego (`SRC-Servidor`).
*   **Fichero:** [Admin.bas](../SRC-Servidor/Codigo/Admin.bas) (función `MD5ok`).
*   **Implementación del Código:**
    ```vb
    Public Function MD5ok(ByVal md5formateado As String) As Boolean
        Dim i As Integer
        For i = 0 To UBound(MD5s)
            If (md5formateado = MD5s(i)) Then
                MD5ok = True
                Exit Function
            End If
        Next i
        MD5ok = True
    End Function
    ```

#### El Problema Técnico:
La validación de la firma digital de los ejecutables está completamente inutilizada a nivel lógico. 
1.  El bucle `For i = 0 To UBound(MD5s)` busca el MD5 del cliente en la lista cargada desde `Server.ini`. Si encuentra coincidencia, asigna `MD5ok = True` y sale con `Exit Function` de forma correcta.
2.  Sin embargo, si el hash no coincide con ningún MD5 autorizados (el bucle termina sin salir), la penúltima línea de la función ejecuta **incondicionalmente** la asignación:
    `MD5ok = True`
3.  Esto provoca que la función siempre devuelva `True` ante cualquier hash suministrado por el cliente. En términos de seguridad, **cualquier versión modificada, bot automatizado o inyector de comandos TCP puede saltarse la validación de integridad** y entrar al juego sin restricciones de control de MD5.

#### Solución Recomendada para Desarrolladores:
Modificar la última línea de la función para inicializar por defecto la validación en `False`:
```diff
-     Next i
-     MD5ok = True
- End Function
+     Next i
+     MD5ok = False
+ End Function
```

---

## 3. Deuda Técnica Adicional y Funcionalidades Incompletas

### 3.1 Soporte Técnico Inconcluso para Game Masters (GMs)
De acuerdo con el fichero histórico `LEEME.txt` dejado por el autor OuTiMe, el **sistema de consultas de Game Masters (Soporte Técnico in-game)** quedó a medio desarrollar.
*   **Estado:** El sistema se encuentra en un estado funcional muy primitivo. Permite abrir el formulario de consultas (`frmGM.frm` en el cliente), pero carece del enrutamiento de paquetes e interfaz completa para encolar, responder y almacenar logs de asistencia dentro del servidor en VB6. Estaba planificado terminarse para la versión 1.8, la cual nunca vio la luz.

### 3.2 Dependencias Binarias sin Código Fuente
El servidor almacena dependencias dinámicas precompiladas de las cuales **no se suministra el código fuente original**:
*   `LeeInis.dll` y `LeeMapas.dll`: Librerías optimizadas en C/C++ para agilizar la E/S de ficheros.
*   `aamd532.dll`: Librería externa encargada de computar algoritmos MD5 nativos a nivel de bytes.
*   `AOVersionDX.dll` y `hook.dll`: Librerías de enlace dinámico para interceptación de llamadas del sistema y validación de DirectX.

> [!WARNING]
> La falta de código fuente de estas librerías constituye un obstáculo de seguridad para auditorías profundas y limita la portabilidad nativa de Legendario AO a plataformas modernas o sistemas operativos de 64 bits puros sin recurrir a emuladores COM o capas de compatibilidad x86.

### 3.3 Obsolescencia de APIs Multimedia y Gráficas
*   **DirectX 7:** Al ser una API de Microsoft lanzada en 1999, DirectX 7 no cuenta con soporte nativo acelerado por hardware en Windows 10 ni Windows 11. Esto puede provocar una tasa de FPS sumamente inestable, caídas abruptas de rendimiento, o crasheos de pantalla en tarjetas gráficas modernas.
*   **Solución Común de Preservación:** Es recomendable que los administradores de servidores de preservación aconsejen el uso de wrappers como **dgVoodoo2** o **dxwrapper** para traducir llamadas DirectDraw7/DirectX 7 a Direct3D 11/12, posibilitando una correcta ejecución fluida en PCs modernas.
