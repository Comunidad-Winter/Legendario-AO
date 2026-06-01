# Guía de Compilación y Ejecución - Legendario AO

*Esta documentación fue generada por y para **Comunidad-Winter** con el objetivo de preservar recursos de Argentum Online.*

---

## 1. Requisitos del Entorno

Para compilar y ejecutar los componentes de Legendario AO, es necesario contar con un entorno de desarrollo de software clásico:

*   **Sistema Operativo:** Windows XP, Windows 7, Windows 10 o Windows 11 (los sistemas modernos de 64 bits requieren ejecutar el IDE en modo de compatibilidad y con privilegios de administrador).
*   **IDE de Desarrollo:** **Microsoft Visual Basic 6.0 Enterprise Edition** con el Service Pack 6 (SP6) instalado.
*   **Librería Gráfica:** **DirectX 7 SDK** redistribuible para Visual Basic (fichero `DX7VB.DLL`).
*   **Controles ActiveX y Dependencias:** Varios componentes de sistema (`.ocx` y `.dll`) deben copiarse en los directorios de Windows y registrarse manualmente en el registro de componentes COM.

---

## 2. Registro Manual de Componentes (.OCX y .DLL)

Dado que Visual Basic 6.0 y SocketWrench dependen del registro de componentes ActiveX, debes registrar las dependencias antes de abrir los proyectos en el IDE para evitar errores de carga de componentes.

### 2.1 Ubicación de los Componentes según la Arquitectura de Windows
*   **Sistemas de 32 bits (x86):** Copiar los ficheros en `C:\Windows\System32\`
*   **Sistemas de 64 bits (x64):** Copiar los ficheros en `C:\Windows\SysWOW64\`

### 2.2 Dependencias Críticas del Repositorio
Copia los siguientes ficheros desde los directorios `Cliente` o `SRC-Servidor` a la carpeta correspondiente de tu sistema operativo:
*   `CSWSK32.OCX` (Control de sockets SocketWrench)
*   `DX7VB.DLL` (DirectX 7 para Visual Basic)
*   `MSINET.OCX` (Internet Transfer Control)
*   `MSWINSCK.OCX` (Control Winsock clásico)
*   `RICHTX32.OCX` (Control Rich Text Box para consola de chat)
*   `COMCTL32.OCX` (Windows Common Controls)

### 2.3 Comandos de Registro
Abre la consola de comandos de Windows (cmd) como **Administrador** y ejecuta los comandos pertinentes de acuerdo con la arquitectura de tu procesador:

#### En Windows de 32 bits:
```cmd
cd C:\Windows\System32
regsvr32.exe CSWSK32.OCX
regsvr32.exe DX7VB.DLL
regsvr32.exe MSINET.OCX
regsvr32.exe MSWINSCK.OCX
regsvr32.exe RICHTX32.OCX
regsvr32.exe COMCTL32.OCX
```

#### En Windows de 64 bits:
```cmd
cd C:\Windows\SysWOW64
regsvr32.exe CSWSK32.OCX
regsvr32.exe DX7VB.DLL
regsvr32.exe MSINET.OCX
regsvr32.exe MSWINSCK.OCX
regsvr32.exe RICHTX32.OCX
regsvr32.exe COMCTL32.OCX
```

---

## 3. Preparación de Utilidades de Configuración (`[Config]`)

Antes de iniciar el juego, debes preparar y empaquetar los archivos de inicialización y balance.

### 3.1 Compilar y Usar `Encoder.exe`
1.  Abre el IDE de Visual Basic 6.
2.  Carga el proyecto `[Config]\Encode.vbp`.
3.  Ve al menú **File** -> **Make Encoder.exe** para compilar la utilidad.
4.  Ejecuta `Encoder.exe` para convertir los archivos de configuración legibles (`.dat`) en el formato empaquetado binario cifrado que utiliza el cliente.

### 3.2 Compilar y Usar `IniWorker.exe`
1.  Carga el proyecto `[Config]\IniWorker.vbp` en el IDE de VB6.
2.  Ve al menú **File** -> **Make IniWorker.exe**.
3.  Ejecuta `IniWorker.exe` para compilar y generar el archivo cifrado de inicialización de red del cliente (`Inicio.con`).

---

## 4. Compilación del Servidor (`SRC-Servidor`)

1.  Asegúrate de que los archivos DLL nativos (`aamd532.dll`, `LeeInis.dll` y `LeeMapas.dll`) se encuentren en el directorio de código del servidor `SRC-Servidor\`.
2.  Abre el IDE de VB6 y carga el archivo de proyecto `SRC-Servidor\server.vbp`.
3.  Configura los parámetros iniciales en `Server.ini` (por ejemplo, `StartPort=7666` para definir el puerto de escucha).
4.  En el IDE de VB6, selecciona el menú **File** -> **Make LegendarioAO.exe**.
5.  El ejecutable compilado `LegendarioAO.exe` se generará en la carpeta `SRC-Servidor` y estará listo para ejecutarse en modo servidor local.

---

## 5. Compilación del Cliente (`SRC-Cliente`)

1.  Asegúrate de que el archivo `aamd532.dll` esté copiado en la carpeta `SRC-Cliente\`.
2.  Abre el IDE de VB6 y carga el archivo de proyecto `SRC-Cliente\Client.vbp`.
3.  Selecciona el menú **File** -> **Make Client.exe**. Puedes guardar el ejecutable compilado con el nombre `LAO-BETA.exe`.
4.  **Despliegue del Cliente:** Copia el archivo `LAO-BETA.exe` compilado y pégalo dentro de la carpeta raíz **`Cliente/`** del repositorio. Dicha carpeta ya cuenta con las carpetas de recursos estructuradas (`Graficos`, `Init`, `Mapas`, `Midi`, `Wav`) y las librerías dinámicas necesarias (`AOVersionDX.dll`, `hook.dll`, `CSWSK32.OCX`, etc.) para permitir ejecutar el cliente del juego de forma inmediata.
