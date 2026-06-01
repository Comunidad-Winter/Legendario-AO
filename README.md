# Legendario AO (OpenLegendarioAO) - Proyecto de Preservación

*Esta documentación fue generada por y para **Comunidad-Winter** con el objetivo de preservar recursos de Argentum Online.*

---

## ¿Qué es?
**Legendario AO** (conocido internamente en el código como *OpenLegendarioAO*) es una versión histórica del clásico videojuego de rol multijugador masivo en línea (MMORPG) argentino **Argentum Online**. 

Esta versión **1.7** fue desarrollada y liberada públicamente por su programador principal, **OuTiMe** (`outime@gmail.com`), debido a dificultades financieras que llevaron al cese del servidor oficial. La liberación del código fuente tuvo el propósito de permitir que entusiastas, programadores y comunidades continúen el desarrollo del proyecto y estudien su base de código.

> [!NOTE]
> Este es un **proyecto de preservación histórica** y de archivo. El repositorio se mantiene en su estado original legacy para salvaguardar y servir de referencia sobre el desarrollo técnico de Argentum Online a mediados de la década del 2000.

---

## Estructura del Repositorio

El repositorio está organizado en subproyectos independientes y utilidades de desarrollo en Visual Basic 6:

*   **[Cliente/](Cliente)**: Contiene el cliente precompilado listo para jugar (`LAO-BETA.exe`), configuradores (`AOSetup.exe`), herramientas de diagnóstico (`AOproblemas.exe`), dependencias ActiveX (`.ocx`, `.dll`) y los directorios de recursos o assets (Gráficos, Mapas, Audio, Música).
*   **[SRC-Cliente/](SRC-Cliente)**: Código fuente completo del cliente de Legendario AO en VB6 (`Client.vbp`).
*   **[SRC-Servidor/](SRC-Servidor)**: Código fuente completo del servidor de Legendario AO en VB6 (`server.vbp`), incluyendo configuraciones de balance, mapas y scripts.
*   **[[Config]/]([Config])**: Utilidades de procesamiento de datos:
    *   *Encoder*: Codificador de archivos `.dat` de configuración en binarios de carga rápida.
    *   *IniWorker*: Generador automático del archivo de configuración inicial del cliente (`Inicio.con`).
*   **[[Indexador]/]([Indexador])**: Recursos y herramientas de indexación gráfico (`GeneradorBD.exe` y archivos `.ind` de mapeo).
*   **[[Map Editor]/]([Map Editor])**: Suite completa de desarrollo cartográfico para el juego (`Map Editor.vbp`), administración de mapas (`Admin.vbp`) y edición de bases de datos (`DBw.vbp`).
*   **[[PassRecovery]/]([PassRecovery])**: Servidor auxiliar (`PasswdRecoveryServer.vbp`) diseñado para gestionar la recuperación de contraseñas de las cuentas de jugadores de forma remota.
*   **[SRC-Old-Stable/](SRC-Old-Stable)**: Copia de seguridad de las fuentes de cliente y servidor de una versión estable previa.

---

## Componentes Principales

1.  **El Cliente (VB6):** Motor de renderizado en 2D basado en **DirectX 7** (`DX7VB.DLL` y `TileEngine.bas`), interfaz gráfica de usuario clásica con formularios, y gestión de audio mediante la librería **BASS** (`Bass.bas`).
2.  **El Servidor (VB6):** Motor de juego asíncrono con control de conexiones múltiples, lógica de combate, facciones, economía de juego, carga y escritura de ficheros del mundo y de jugadores (formato `.ini` y binario de bases de datos).
3.  **El Editor de Mapas (VB6):** Software interactivo para la colocación de tiles, superficies, animaciones, NPCs y triggers, permitiendo exportar mapas en el formato nativo `.map` del juego.
4.  **Herramientas de Configuración y Encriptación (VB6):** Protegen los archivos de datos (`.dat`) mediante empaquetamiento binario cifrado, evitando la manipulación y lectura directa por parte de los usuarios.

---

## ¿Cómo Funciona? (Arquitectura Básica)

La comunicación se basa en sockets TCP usando el control ActiveX **SocketWrench** (`CSWSK32.OCX`).

```mermaid
sequenceDiagram
    participant Cliente as LAO-BETA Cliente
    participant Servidor as LegendarioAO Servidor
    
    Note over Cliente, Servidor: Handshake Inicial
    Cliente->>Servidor: Envía "gIvEmEvAlcOde" (Token Request)
    Servidor-->>Cliente: Responde con "VAL" + RandKey + ValCoDe
    
    Note over Cliente: Calcula checksum:<br/>ValidarLoginMSG(ValCoDe)
    
    Cliente->>Servidor: Envía "OSTABF" (Login) o "NSTABF" (Registro) + Checksum + MD5
    Note over Servidor: Valida Checksum y MD5
    Servidor-->>Cliente: Responde "LOGGED" (Permite entrada) o "ERR..."
```

El servidor lee e inicializa mapas, balanceos e intervalos desde archivos `.ini` y `.dat`, manteniendo el estado de juego y replicándolo de forma constante a los clientes conectados.

---

## Instalación, Compilación y Ejecución

*Para instrucciones detalladas paso a paso sobre cómo preparar el entorno de desarrollo y realizar la compilación, por favor consulta la **[Guía de Compilación](docs/build-and-run.md)**.*

### Pasos rápidos:
1.  **Registrar Componentes ActiveX:** En Windows de 32 o 64 bits, debes registrar las librerías `.OCX` requeridas (ej: `CSWSK32.OCX`, `DX7VB.DLL`) ejecutando la terminal de administrador y usando:
    ```cmd
    regsvr32.exe ruta_del_archivo\CSWSK32.OCX
    ```
2.  **Compilar Utilidades de Configuración:** Compila `Encoder.exe` e `IniWorker.exe` de la carpeta `[Config]` para procesar los datos de juego.
3.  **Compilar el Servidor:** Abre `server.vbp` en Visual Basic 6, configura el puerto en `Server.ini` y compila el ejecutable del servidor (`LegendarioAO.exe`).
4.  **Compilar el Cliente:** Abre `Client.vbp` en VB6 y compila el cliente (`LAO-BETA.exe`).

---

## Estado del Proyecto y Notas de Preservación

*Para conocer la deuda técnica y un análisis de vulnerabilidades exhaustivo, consulta el **[Informe de Notas Técnicas](docs/notes.md)**.*

El proyecto se encuentra **obsoleto e inactivo** y contiene bugs importantes identificados directamente en el análisis del código fuente:
*   **Fallo de Conexión del Cliente:** Existe un comando rígido en el botón de conexión personalizada (`frmLogging.frm`) que intenta abrir un archivo en una ruta de desarrollo de disco inexistente (`D:\Morgot-Ao\...`), provocando crasheos inmediatos.
*   **Fallo de Seguridad (Bypass de MD5):** La función `MD5ok` en `Admin.bas` del servidor está rota de fábrica y siempre retorna `True`, permitiendo conectar cualquier bot o cliente de juego modificado.

---

## Documentación Completa

Para un desglose técnico profundo del sistema, consulta los documentos de la carpeta `docs/`:

1.  **[Visión Arquitectónica (docs/architecture.md)](docs/architecture.md)**: Detalle del protocolo de red, motor de gráficos y el handshake de seguridad.
2.  **[Catálogo de Componentes (docs/components.md)](docs/components.md)**: Inventario descriptivo de módulos, clases y formularios de cada proyecto.
3.  **[Guía de Compilación (docs/build-and-run.md)](docs/build-and-run.md)**: Guía detallada para registrar controles ActiveX y compilar la suite de desarrollo.
4.  **[Notas Técnicas y Bugs (docs/notes.md)](docs/notes.md)**: Desglose del estado real del código, bugs específicos descubiertos y vulnerabilidades lógicas.

---

## Créditos y Licencia

*   **Creador / Programador Principal:** OuTiMe (`outime@gmail.com`).
*   **Licencia de la Liberación:** El código fuente se distribuye bajo una licencia permisiva con fines educativos y de preservación histórica. Se permite cualquier modificación, **con la única restricción de incluir de forma obligatoria la leyenda *"Basado en LegendarioAO"* y enlazar a su repositorio de SourceForge** en cualquier versión derivada que sea lanzada públicamente.
