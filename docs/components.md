# Catálogo de Componentes - Legendario AO

*Esta documentación fue generada por y para **Comunidad-Winter** con el objetivo de preservar recursos de Argentum Online.*

---

## 1. Cliente de Juego (`SRC-Cliente`)

El proyecto cliente está compuesto por **144 archivos** en el directorio `CODIGO`. A continuación se detallan los módulos, clases y formularios de mayor relevancia para su funcionamiento:

### 1.1 Módulos de Código (`.bas`)
*   **[TileEngine.bas](../SRC-Cliente/CODIGO/TileEngine.bas):** El núcleo gráfico. Implementa el bucle de renderizado interactivo usando DirectDraw, calcula recortes de pantalla (*clipping*), renderiza el mapa por capas (terreno, objetos, personajes, techos), maneja el sistema de luces dinámicas (`Mod_Lighting.bas`) y anima los sprites de hechizos y efectos especiales.
*   **[TCP.bas](../SRC-Cliente/CODIGO/TCP.bas):** Gestiona la recepción de datos de red en la subrutina asíncrona `HandleData` e implementa la subrutina `SendData` para empaquetar y encolar los mensajes enviados hacia el servidor. También expone funciones críticas de control de estados como `Login`.
*   **[General.bas](../SRC-Cliente/CODIGO/General.bas):** Biblioteca miscelánea. Contiene rutinas matemáticas del juego, validación de diálogos, sistemas de guardado y lectura de configuraciones de juego (`GameIni.bas`) y el algoritmo criptográfico del handshake inicial `ValidarLoginMSG`.
*   **[Declares.bas](../SRC-Cliente/CODIGO/Declares.bas):** Almacena las declaraciones globales, constantes del protocolo de red, y tipos estructurados de datos del juego (ej: `Char`, `Grh`, `MapData`, `UserFlags`).
*   **[Bass.bas](../SRC-Cliente/CODIGO/Bass.bas):** Interfaz API con la biblioteca de audio comercial **BASS Audio Library**, responsable de inicializar los búferes de sonido 3D, música MIDI (`MoDuLo_MIDI.bas`) y efectos ambientales en formato Wav.
*   **[DX_InIt.bas](../SRC-Cliente/CODIGO/DX_InIt.bas):** Módulo encargado de inicializar y liberar DirectDraw7, configurar la resolución de pantalla del juego (`MODOS_DE_VIDEO.bas`) y gestionar las texturas en las superficies gráficas primarias.

### 1.2 Formularios de Interfaz (`.frm`)
*   **[frmMain.frm](../SRC-Cliente/CODIGO/frmMain.frm):** El panel de juego interactivo. Integra el visor DirectDraw y controles visuales para el inventario, hechizos cargados, consola de chat de texto enriquecido, minimapa táctico y los indicadores de vitalidad (`HP`, `Mana`, `Gold`, `Exp`). Alberga físicamente al control de red `Socket1` (`SocketWrench`).
*   **[frmLogging.frm](../SRC-Cliente/CODIGO/frmLogging.frm) / [frmConectar.frm](../SRC-Cliente/CODIGO/frmConectar.frm):** Formularios de entrada que procesan la IP del servidor, el puerto de red, e implementan los eventos de conexión inicial (`Connect_Click`).
*   **[frmCrearPersonaje.frm](../SRC-Cliente/CODIGO/frmCrearPersonaje.frm) / [frmCrearCaracter.frm](../SRC-Cliente/CODIGO/frmCrearCaracter.frm):** Pantallas interactivas para registrar nuevos avatares. Permiten tirar los dados de atributos básicos, elegir sexo, raza (Humano, Elfo, Elfo Oscuro, Enano, Gnomo) y arquetipo de clase (Guerrero, Mago, clérigo, Paladín, etc.).
*   **Formularios de Comercio e Interacción:** `frmComerciar.frm` (comercio con NPCs vendedores), `frmComerciarUsu.frm` (comercio seguro entre jugadores), `frmBancoObj.frm` (depósito e interacción con cofres y bancos).

### 1.3 Clases de Código (`.cls`)
*   **[CBmpMan.cls](../SRC-Cliente/CODIGO/CBmpMan.cls):** Administrador y gestor de bitmaps. Carga en memoria selectiva las texturas requeridas por el motor gráfico y elimina de forma automática recursos en desuso para mitigar la sobrecarga de memoria VRAM.
*   **[cDialogos.cls](../SRC-Cliente/CODIGO/cDialogos.cls):** Renderiza diálogos flotantes sobre las cabezas de los personajes del juego en función del chat de consola.

---

## 2. Servidor de Juego (`SRC-Servidor`)

Constituye el motor central que arbitra las reglas del mundo. El directorio `Codigo` alberga **61 archivos**:

### 2.1 Módulos de Código (`.bas`)
*   **[TCP.bas](../SRC-Servidor/Codigo/TCP.bas):** Implementa el procesamiento en el backend del protocolo de comunicaciones. Parsea comandos de entrada en la rutina asíncrona, gestiona colas de comandos de usuarios (`ClientsCommandsQueue`) y controla cierres de sockets de red (`CloseSocket`).
*   **[FileIO.bas](../SRC-Servidor/Codigo/FileIO.bas):** Gestor de persistencia. Lee archivos INI globales, datos de balance y ficheros de guardado de los personajes (`charfile/*.chr`). Controla los guardados periódicos del mundo (WorldSave).
*   **[SistemaCombate.bas](../SRC-Servidor/Codigo/SistemaCombate.bas):** Rige la física de combate físico. Calcula las fórmulas de evasión basadas en skills, probabilidades de asestar golpes críticos, mitigación por escudos/armaduras y cálculo de daños en combate PvP y PvE.
*   **[modHechizos.bas](../SRC-Servidor/Codigo/modHechizos.bas):** Ejecuta la lógica de la magia y conjuros. Calcula el gasto de maná, daño mágico elemental, y efectos especiales de control de masas como parálisis, invisibilidad y metamorfosis (`MODMetamorfosis.bas`).
*   **[MODULO_NPCs.bas](../SRC-Servidor/Codigo/MODULO_NPCs.bas) / [AI_NPC.bas](../SRC-Servidor/Codigo/AI_NPC.bas):** Controlan el nacimiento (spawn), estadísticas de vida y hostilidad, e Inteligencia Artificial elemental de monstruos (rutas de patrullaje, detección de usuarios y toma de decisiones para atacar o huir).
*   **[General.bas](../SRC-Servidor/Codigo/General.bas):** Lanza el inicio del servidor, lee variables de entorno y ejecuta el bucle de eventos asíncronos en base a timers internos que actualizan el reloj del juego y los intervalos lógicos.

### 2.2 Formularios (`.frm`)
*   **[frmMain.frm](../SRC-Servidor/Codigo/frmMain.frm) / [frmServidor.frm](../SRC-Servidor/Codigo/frmServidor.frm):** Provee una consola interactiva para el administrador del servidor. Muestra la carga actual de usuarios conectados, estadísticas de tráfico de red, logs del sistema y un botón para realizar un apagado ordenado o guardar el estado del mundo de forma inmediata.

### 2.3 Clases (`.cls`)
*   **[clsAntiDoS.cls](../SRC-Servidor/Codigo/clsAntiDoS.cls):** Monitorea la frecuencia de paquetes entrantes por IP y bloquea de manera temporal conexiones sospechosas que intentan saturar el búfer de sockets.
*   **[clsAntiMassClon.cls](../SRC-Servidor/Codigo/clsAntiMassClon.cls):** Previene que una sola IP inicie demasiadas conexiones simultáneas, limitando el número de clientes activos desde el mismo ordenador.

---

## 3. Herramientas Auxiliares de la Suite

### 3.1 Utilidades de Compilación de Datos (`[Config]`)
*   **[Encoder.vbp](../[Config]/Encode.vbp):** Compilador que toma los archivos de base de datos de texto plano (`.dat`) legibles y los empaqueta en una representación binaria encriptada para el cargador optimizado del cliente.
*   **[IniWorker.vbp](../[Config]/IniWorker.vbp):** Genera e inicializa de forma encriptada el archivo de parámetros iniciales de conexión del cliente (`Inicio.con`).

### 3.2 Editor de Escenarios (`[Map Editor]`)
*   **[Map Editor.vbp](../[Map%20Editor]/Map%20Editor.vbp):** Aplicación de escritorio interactiva en VB6 que permite a los diseñadores de juego (mapeadores) pintar terrenos, colocar objetos decorativos, programar zonas seguras o inseguras y definir triggers sobre celdas para el paso a otros mapas, guardando los resultados directamente en formato binario `.map`.
*   **[Admin.vbp](../[Map%20Editor]/Admin.vbp):** Interfaz auxiliar que permite editar bases de datos cartográficas e información de spawn de monstruos.
*   **[DBw.vbp](../[Map%20Editor]/DBw.vbp):** Herramienta complementaria de base de datos para mapeo de Grhs.

### 3.3 Servidor de Soporte y Recuperación (`[PassRecovery]`)
*   **[PasswdRecoveryServer.vbp](../[PassRecovery]/PasswdRecoveryServer.vbp):** Un servidor dedicado secundario que actúa de forma independiente al de juego. Escucha peticiones en un puerto secundario específico y permite a los jugadores restablecer y recuperar sus contraseñas de personajes procesando los archivos `.chr` directamente y validando hashes MD5 de seguridad.
