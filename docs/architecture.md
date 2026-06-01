# Arquitectura de Sistema y Red - Legendario AO

*Esta documentación fue generada por y para **Comunidad-Winter** con el objetivo de preservar recursos de Argentum Online.*

---

## 1. Visión General de la Arquitectura

Legendario AO se fundamenta en un modelo de **arquitectura Cliente-Servidor** pura sobre protocolo TCP. El servidor centralizado tiene el control total sobre la simulación física, lógica del mundo, combate, inventario y persistencia, mientras que el cliente actúa como un motor de renderizado gráfico, gestor de la interfaz de usuario, y reproductor de sonido, interpretando y enviando comandos en tiempo real.

```mermaid
graph TD
    Client[Cliente: LAO-BETA.exe] <-->|Red: TCP via SocketWrench| Server[Servidor: LegendarioAO.exe]
    Client -.->|DirectX 7| GPU[Renderizado Pantalla]
    Client -.->|BASS Library| Audio[Audio & Música]
    Server -.->|I/O Ficheros| Dat[Archivos .DAT y .INI]
    Server -.->|I/O Binario| Charfile[Ficheros de PJ .chr]
    Server -.->|LeeMapas.dll| Maps[Mapas .map]
```

---

## 2. Protocolo de Red y Comunicación

### 2.1 El Control de Sockets: SocketWrench (`CSWSK32.OCX`)
A diferencia de la mayoría de los servidores clásicos de Argentum Online que empleaban el control Winsock predeterminado de Microsoft (`MSWINSCK.OCX`), Legendario AO implementa **SocketWrench** de Catalyst Development Corporation. 
*   **Motivo de su uso:** SocketWrench ofrece mayor control y fiabilidad sobre sockets asíncronos en Visual Basic 6, mejor buffering de lectura/escritura y eventos más robustos de desconexión sin bloquear el hilo de ejecución principal.
*   **Llamadas nativas:** El proyecto también incorpora soporte auxiliar y declaraciones para interactuar directamente con la API de Windows Sockets de 32 bits a través de los módulos `wsksock.bas` y `wskapiAO.bas`.

### 2.2 Secuencia Completa del Handshake de Seguridad y Login

Para evitar ataques de denegación de servicio (DoS) y el uso de clientes modificados o bots automatizados, Legendario AO implementa un protocolo de negociación asimétrica al momento de conectar:

```mermaid
sequenceDiagram
    autonumber
    participant C as Cliente (Client.vbp)
    participant S as Servidor (server.vbp)
    
    C->>S: Conexión TCP Establecida
    C->>S: Envía cadena literal: "gIvEmEvAlcOde"
    Note over S: Genera un número aleatorio:<br/>ValCoDe (20000 a 32000)
    S-->>C: Envía: "VAL" + RandKey + "," + ValCoDe
    Note over C: Procesa el paquete "VAL"<br/>bRK = ValCoDe
    Note over C: Calcula Checksum:<br/>valcode = ValidarLoginMSG(ValCoDe)
    C->>S: Envía: "OSTABF" + UserName + "," + Password + "," + Version + "," + valcode + MD5HushYo
    Note over S: Valida MD5 (MD5ok) y Checksum:<br/>ValidarLoginMSG(ValCoDe) == valcode
    alt Validación Exitosa
        S-->>C: Envía: "LOGGED" (Permitir Entrada)
    else Validación Fallida o MD5 inválido
        S-->>C: Envía: "ERRLa versión que estás utilizando está desactualizada..."
        S->>C: Cierra Conexión TCP (CloseSocket)
    end
```

#### Análisis Matemático del Checksum (`ValidarLoginMSG`)
La validación del bot-protection se realiza a través de las siguientes funciones localizadas en `General.bas` (Cliente) y `Matematicas.bas` / `Admin.bas` (Servidor):
1.  **`SD(n)` (Suma de Dígitos):** Suma todos los dígitos numéricos del entero recibido.
2.  **`SDM(n)` (Suma de Dígitos Menos Uno):** Suma los dígitos, restando uno a cada dígito en el proceso (`digit = digit - 1`).
3.  **`Complex(n)`:** 
    *   Si `n` es impar: retorna `n * SD(n)`.
    *   Si `n` es par: retorna `n * SDM(n)`.
4.  **`ValidarLoginMSG(ValCoDe)`:** Retorna el resultado de la función `Complex(SD(ValCoDe) + SDM(ValCoDe))`.

### 2.3 Estructura del Protocolo de Datos
*   **Transmisión de Texto:** La comunicación utiliza cadenas de caracteres ASCII simples.
*   **Separador de Campos:** Los campos y parámetros de los paquetes se separan mediante comas `,` (ASCII 44) o caracteres de barra vertical `|` (ASCII 124) y tildes `~` (ASCII 126).
*   **Fin de Mensaje:** Cada paquete enviado por el cliente termina con el delimitador de fin de paquete `"~"` concatenado con las constantes de control `bK` (Byte Key) y `ENDC` (End Code) para asegurar la integridad de la trama en la cola de sockets de Windows.

---

## 3. Motor Gráfico del Cliente (Rendering 2D)

El cliente implementa un motor de visualización interactiva en 2D con vista ortogonal de arriba hacia abajo (Top-Down):

### 3.1 Framework DirectX 7 (`DX7VB.DLL`)
*   **Inicialización:** Gestionada en `DX_InIt.bas`. Crea y vincula el objeto principal de DirectDraw (`DirectDraw7`) en modo exclusivo a pantalla completa o ventana, inicializando las superficies primaria y de back-buffer para la técnica de *Double Buffering* (evita el parpadeo de pantalla).
*   **Motor de Tiles (`TileEngine.bas`):** Controla el bucle de renderizado del mapa de juego. Dibuja el terreno en capas (Capa 1: Suelos, Capa 2: Objetos sobre suelo, Capa 3: Personajes y decoración vertical, Capa 4: Techos e invisibilidad) calculando el desplazamiento dinámico de cámara en función de la posición del personaje del jugador.

### 3.2 El Sistema GRH (Estructura de Animación y Gráficos)
Para dibujar gráficos en pantalla, el motor utiliza estructuras `Grh`:
```vb
Public Type Grh
    GrhIndex As Long      ' Índice que apunta al gráfico
    Frame As Integer      ' Frame actual si es una animación
    Speed As Single       ' Velocidad de la animación
    Active As Byte        ' Si la animación está activa
End Type
```
*   **Indexación:** Los gráficos del juego están empaquetados en archivos `.ind` (gráficos indexados). El cargador asocia cada `GrhIndex` con su textura de origen (`.bmp` dentro de la carpeta `Graficos`), la posición `X, Y` dentro del bitmap, y el ancho y alto del sprite a renderizar.

---

## 4. Gestión de Datos y Persistencia

### 4.1 Ficheros de Configuración de Sistema (`.ini` y `.dat`)
*   **Servidor (`Server.ini`):** Define los parámetros iniciales como el puerto (`StartPort=7666`), versión máxima del cliente, intervalos de acción de combate, regeneración de magia, tiempos de invisibilidad y los Hashes MD5 autorizados para jugar.
*   **Archivos `.dat`:** Contienen la base de datos estructural del juego (`NPCs.dat`, `OBJ.DAT`, `Hechizos.dat`, etc.) mapeando los atributos de items, criaturas y conjuros. Estos archivos son procesados y cifrados de forma binaria por el compilador `Encoder.exe` para agilizar la lectura de memoria en tiempo de ejecución.

### 4.2 Almacenamiento de Personajes (`charfile/`)
La persistencia de las cuentas y personajes se realiza en formato de archivo de texto plano con estructura INI (`charfile/*.chr`):
*   Cada personaje cuenta con su propio archivo `.chr` donde se almacenan variables como el nombre, password (cifrado con hash MD5), coordenadas de mapa (`Map`, `X`, `Y`), estadísticas actuales (`HP`, `Mana`, `Gold`, `Exp`), nivel, inventario de equipamiento e items, y flags del sistema (baneo, nivel de GM, estatus criminal, clan).

### 4.3 Carga de Mapas (`LeeMapas.dll`)
Para agilizar el proceso de lectura de mapas (`Maps/Mapa*.map`), el servidor utiliza una librería dinámica escrita en C llamada `LeeMapas.dll` vinculada mediante el módulo `mdlLeeMapas.bas`. Esto optimiza sustancialmente la carga en memoria del escenario (límites de mapa, bloqueos de paso y triggers) al omitir la lógica interpretada de Visual Basic 6.
