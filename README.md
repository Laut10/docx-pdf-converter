# DOCX → PDF Converter

> **ES** | [EN below](#english-version)

---

## Español

### ¿Por qué nació este proyecto?

En el día a día es habitual tener documentos Word (`.docx`) que necesitan compartirse o enviarse como PDF: currículums, informes, formularios, contratos. El problema es que abrir Word, ir a *Guardar como* y exportar a PDF de forma manual es un proceso repetitivo que se vuelve tedioso cuando hay varios archivos.

Las alternativas online implican subir documentos potencialmente sensibles a servidores de terceros, lo que representa un riesgo de privacidad. Las herramientas de escritorio existentes suelen ser de pago o instalan software invasivo.

**La necesidad concreta:** una herramienta gratuita, local (sin internet), que permita arrastrar varios `.docx` y convertirlos todos a PDF con un solo clic, preservando el formato original.

---

### Desarrollo

El proyecto se construyó de forma iterativa, ajustando la interfaz y la lógica de conversión en base a pruebas reales:

1. **Definición de requisitos** — app de escritorio, sin dependencias de pago, conversión por lotes, salida configurable.
2. **Elección del stack** — Python + tkinter para la GUI; LibreOffice headless como motor de conversión.
3. **Primer prototipo** — ventana básica con selector de archivos y llamada a LibreOffice por consola.
4. **Iteración de UI** — rediseño del layout para que los botones, la lista y la barra de progreso sean visibles y bien distribuidos a 1024×768.
5. **Corrección de DPI** — se detectó que en pantallas de alta resolución el texto aparecía pixelado; se resolvió activando DPI Awareness de Windows vía `ctypes`.
6. **Documentación** — comentarios internos en el código y este README.

---

### Tecnologías y bibliotecas

| Tecnología | Rol | Por qué se eligió |
|---|---|---|
| **Python 3** | Lenguaje principal | Sintaxis clara, amplio ecosistema, disponible en Windows sin configuración extra |
| **tkinter** | Interfaz gráfica | Viene incluido en Python — cero instalaciones adicionales para la GUI |
| **ttk (themed tkinter)** | Widgets con estilo | Permite aplicar estilos visuales consistentes sobre los widgets base de tkinter |
| **LibreOffice (headless)** | Motor de conversión DOCX → PDF | Software libre, gratuito, y produce PDFs con la mayor fidelidad de formato posible al original de Word |
| **subprocess** | Ejecución de LibreOffice | Módulo estándar de Python para lanzar procesos externos y capturar su salida |
| **threading** | Conversión en segundo plano | Evita que la interfaz se congele mientras LibreOffice procesa archivos pesados |
| **ctypes** | DPI Awareness en Windows | Permite llamar directamente a la API de Windows para indicarle que la app dibuja a resolución real, evitando el escalado borroso |
| **pathlib.Path** | Manejo de rutas | API moderna y legible para trabajar con rutas de archivos sin concatenar strings manualmente |

---

### Técnicas y decisiones de diseño

**Hilo separado para la conversión**
La conversión se ejecuta en un `Thread` secundario (`daemon=True`) para que la ventana principal siga respondiendo mientras LibreOffice trabaja. La comunicación de vuelta al hilo principal de la UI se hace exclusivamente con `self.after(0, callback)`, que es el mecanismo seguro de tkinter para modificar widgets desde otro hilo.

**Diccionario como modelo de datos**
Los archivos en cola se almacenan en un `dict` `{ ruta: estado }`. Esta estructura permite actualizar el estado de un archivo individual en O(1) y reconstruir la lista visual completa con un solo recorrido.

**LibreOffice headless**
Se invoca LibreOffice con los flags `--headless --convert-to pdf --outdir <carpeta>`, lo que lo ejecuta completamente en segundo plano sin abrir ninguna ventana. Esto produce PDFs de alta calidad porque LibreOffice usa el mismo motor de renderizado que su interfaz gráfica.

**DPI Awareness**
En Windows, las apps que no declaran soporte para alta resolución son escaladas automáticamente por el sistema, lo que genera texto borroso. Se llama a `SetProcessDpiAwareness(2)` (modo per-monitor) antes de crear cualquier ventana, lo que instruye a Windows a no interferir con el renderizado.

---

### Requisitos

- Windows 10 u 11
- Python 3.10 o superior
- [LibreOffice](https://www.libreoffice.org/download/libreoffice/) instalado en `C:\Program Files\LibreOffice`

### Uso

```bash
python converter.py
```

O hacer doble clic en `Abrir convertidor.bat`.

---
---

## English version

### Why this project?

It's common to need Word documents (`.docx`) converted to PDF for sharing — resumes, reports, forms, contracts. Doing it manually through Word's *Save As* dialog becomes tedious with multiple files.

Online converters require uploading potentially sensitive documents to third-party servers, posing a privacy risk. Existing desktop tools are often paid or bundle unwanted software.

**The concrete need:** a free, fully local (no internet required) tool that lets you queue multiple `.docx` files and convert them all to PDF in one click, preserving the original formatting.

---

### Development

The project was built iteratively, refining the interface and conversion logic through real-world testing:

1. **Requirements** — desktop app, no paid dependencies, batch conversion, configurable output folder.
2. **Stack selection** — Python + tkinter for the GUI; LibreOffice headless as the conversion engine.
3. **First prototype** — basic window with file picker and LibreOffice subprocess call.
4. **UI iteration** — layout redesign so buttons, file list, and progress bar are properly distributed at 1024×768.
5. **DPI fix** — high-resolution screens rendered blurry text; solved by enabling Windows DPI Awareness via `ctypes`.
6. **Documentation** — inline code comments and this README.

---

### Technologies & libraries

| Technology | Role | Why it was chosen |
|---|---|---|
| **Python 3** | Main language | Clear syntax, rich ecosystem, available on Windows with no extra setup |
| **tkinter** | GUI framework | Ships with Python — zero additional installs for the UI |
| **ttk (themed tkinter)** | Styled widgets | Enables consistent visual styling on top of base tkinter widgets |
| **LibreOffice (headless)** | DOCX → PDF engine | Free, open-source, and produces the highest-fidelity PDFs from Word documents |
| **subprocess** | Run LibreOffice | Python's standard module for launching external processes and capturing output |
| **threading** | Background conversion | Prevents the UI from freezing while LibreOffice processes large files |
| **ctypes** | Windows DPI Awareness | Calls the Windows API directly to tell the OS the app renders at native resolution |
| **pathlib.Path** | File path handling | Modern, readable API for path manipulation without manual string concatenation |

---

### Design decisions & algorithms

**Separate thread for conversion**
Conversion runs in a secondary `Thread` (`daemon=True`) so the main window stays responsive. UI updates from the worker thread are dispatched exclusively via `self.after(0, callback)` — tkinter's thread-safe mechanism for modifying widgets from outside the main thread.

**Dictionary as data model**
Queued files are stored as `{ path: status }`. This allows O(1) individual status updates and a single-pass full list rebuild on every refresh.

**LibreOffice headless**
Invoked with `--headless --convert-to pdf --outdir <folder>`, LibreOffice runs entirely in the background without opening any window. Output quality is high because it uses the same rendering engine as its graphical interface.

**DPI Awareness**
Windows automatically scales apps that don't declare high-DPI support, causing blurry text. `SetProcessDpiAwareness(2)` (per-monitor mode) is called before any window is created, instructing Windows not to interfere with rendering.

---

### Requirements

- Windows 10 or 11
- Python 3.10 or later
- [LibreOffice](https://www.libreoffice.org/download/libreoffice/) installed at `C:\Program Files\LibreOffice`

### Usage

```bash
python converter.py
```

Or double-click `Abrir convertidor.bat`.
