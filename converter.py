# ─────────────────────────────────────────────────────────────────────────────
# Importaciones
# ctypes: permite llamar a funciones de Windows para ajustar el DPI
# tkinter: librería estándar de Python para crear interfaces gráficas
# subprocess: ejecuta programas externos (en este caso LibreOffice)
# threading: permite correr la conversión en segundo plano sin congelar la ventana
# pathlib.Path: manejo de rutas de archivos de forma legible
# ─────────────────────────────────────────────────────────────────────────────
import ctypes
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import subprocess
import threading
from pathlib import Path

# ─────────────────────────────────────────────────────────────────────────────
# Corrección de texto pixelado en pantallas de alta resolución (Windows)
# SetProcessDpiAwareness(2) = modo "por monitor": la app dibuja a resolución real
# sin que Windows la escale y la vuelva borrosa.
# Si falla (Windows 7/8), se intenta el método más antiguo SetProcessDPIAware().
# ─────────────────────────────────────────────────────────────────────────────
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

# Ruta al ejecutable de LibreOffice en Windows (instalación estándar)
SOFFICE = r"C:\Program Files\LibreOffice\program\soffice.exe"

# ─────────────────────────────────────────────────────────────────────────────
# Íconos emoji que se muestran en la columna "Estado" de la lista de archivos.
# Cada clave corresponde a un estado posible de un archivo en la cola.
# ─────────────────────────────────────────────────────────────────────────────
STATUS_ICONS = {
    "pendiente":    "⏳",   # todavía no se procesó
    "convirtiendo": "🔄",   # LibreOffice lo está procesando ahora
    "listo":        "✅",   # se convirtió correctamente
    "error":        "❌",   # ocurrió un error durante la conversión
}

# Colores del texto en la lista según el estado del archivo
STATUS_COLORS = {
    "pendiente":    "#666666",   # gris neutro
    "convirtiendo": "#1565c0",   # azul (en progreso)
    "listo":        "#2e7d32",   # verde (éxito)
    "error":        "#c62828",   # rojo (fallo)
}


# ─────────────────────────────────────────────────────────────────────────────
# Clase principal de la aplicación
# Hereda de tk.Tk, que es la ventana raíz de tkinter.
# Toda la lógica de UI y conversión vive dentro de esta clase.
# ─────────────────────────────────────────────────────────────────────────────
class ConverterApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("DOCX → PDF Converter")
        self.minsize(680, 560)           # tamaño mínimo para que nada se corte
        self.configure(bg="#f0f2f5")     # color de fondo general

        # Diccionario que guarda los archivos en cola: { ruta_completa: estado }
        self._files = {}

        # Carpeta de salida elegida por el usuario (None = misma carpeta del archivo)
        self._out_dir = None

        # Bandera que indica si hay una conversión en curso (evita doble ejecución)
        self._converting = False

        self._build_ui()
        self._center(1024, 768)   # abre centrado en 1024×768

    def _center(self, w, h):
        """Calcula la posición para centrar la ventana en la pantalla y la aplica."""
        self.update_idletasks()
        x = (self.winfo_screenwidth()  - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    # ─────────────────────────────────────────────────────────────────────────
    # Construcción de la interfaz gráfica
    # _build_ui arma todos los widgets y los ubica en la ventana usando grid.
    # Se divide en secciones: encabezado, botones, lista, salida, progreso, convertir.
    # ─────────────────────────────────────────────────────────────────────────

    def _build_ui(self):
        # La ventana tiene una sola celda (0,0) que se estira en todas las direcciones
        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)

        # Frame principal con márgenes internos (padding)
        main = tk.Frame(self, bg="#f0f2f5")
        main.grid(row=0, column=0, sticky="nsew", padx=28, pady=20)
        main.columnconfigure(0, weight=1)
        main.rowconfigure(3, weight=1)   # fila 3 (la lista) se expande al agrandar la ventana

        # ── Encabezado: título y subtítulo ────────────────────────────────────
        header = tk.Frame(main, bg="#f0f2f5")
        header.grid(row=0, column=0, sticky="ew", pady=(0, 16))
        header.columnconfigure(0, weight=1)

        tk.Label(header, text="DOCX  →  PDF",
                 font=("Segoe UI", 22, "bold"),
                 bg="#f0f2f5", fg="#1a1a2e").grid(row=0, column=0)

        tk.Label(header,
                 text="Convertí uno o varios archivos Word a PDF usando LibreOffice",
                 font=("Segoe UI", 10), bg="#f0f2f5", fg="#666").grid(row=1, column=0, pady=(2, 0))

        # ── Barra de botones de gestión de archivos ───────────────────────────
        # Agregar, Eliminar seleccionados y Limpiar toda la lista
        btn_bar = tk.Frame(main, bg="#f0f2f5")
        btn_bar.grid(row=1, column=0, sticky="ew", pady=(0, 10))

        # Guardamos referencia a _btn_add para poder deshabilitarlo durante la conversión
        self._btn_add = self._btn(btn_bar, "＋  Agregar archivos", self._add_files,
                                  bg="#1565c0", fg="white", padx=18, pady=8,
                                  font=("Segoe UI", 10, "bold"))
        self._btn_add.pack(side="left", padx=(0, 8))

        self._btn(btn_bar, "✕  Eliminar seleccionados", self._remove_files,
                  bg="#ffffff", fg="#c62828", padx=14, pady=8,
                  font=("Segoe UI", 10),
                  relief="solid", bd=1).pack(side="left", padx=(0, 8))

        self._btn(btn_bar, "Limpiar lista", self._clear_files,
                  bg="#ffffff", fg="#555", padx=14, pady=8,
                  font=("Segoe UI", 10),
                  relief="solid", bd=1).pack(side="left")

        # ── Lista de archivos (Treeview) ──────────────────────────────────────
        # Muestra cada archivo con su ícono de estado, nombre y estado en texto.
        # La columna "archivo" se estira cuando se agranda la ventana (stretch=True).
        list_outer = tk.Frame(main, bg="#dee1e6", bd=0)
        list_outer.grid(row=3, column=0, sticky="nsew", pady=(0, 14))
        list_outer.columnconfigure(0, weight=1)
        list_outer.rowconfigure(0, weight=1)

        # Estilo visual personalizado para el Treeview (sin bordes, fuente limpia)
        style = ttk.Style()
        style.configure("Files.Treeview",
                         font=("Segoe UI", 10),
                         rowheight=30,
                         background="#ffffff",
                         fieldbackground="#ffffff",
                         borderwidth=0)
        style.configure("Files.Treeview.Heading",
                         font=("Segoe UI", 10, "bold"),
                         background="#e8eaf0",
                         relief="flat")
        style.layout("Files.Treeview", [("Files.Treeview.treearea", {"sticky": "nswe"})])

        cols = ("icono", "archivo", "estado")
        self._tree = ttk.Treeview(list_outer, columns=cols, show="headings",
                                   style="Files.Treeview", selectmode="extended")
        self._tree.heading("icono",   text="")
        self._tree.heading("archivo", text="Archivo")
        self._tree.heading("estado",  text="Estado")
        self._tree.column("icono",   width=36,  minwidth=36,  stretch=False, anchor="center")
        self._tree.column("archivo", width=440, minwidth=200, stretch=True,  anchor="w")
        self._tree.column("estado",  width=140, minwidth=140, stretch=False, anchor="center")

        # Scrollbar vertical vinculada a la lista
        vsb = ttk.Scrollbar(list_outer, orient="vertical", command=self._tree.yview)
        self._tree.configure(yscrollcommand=vsb.set)

        self._tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")

        # Asigna un color de texto por estado usando tags de Treeview
        for st, color in STATUS_COLORS.items():
            self._tree.tag_configure(st, foreground=color)

        # Mensaje que aparece centrado cuando la lista está vacía
        self._placeholder = tk.Label(
            list_outer,
            text="No hay archivos. Hacé clic en «Agregar archivos» para empezar.",
            font=("Segoe UI", 10, "italic"), bg="#ffffff", fg="#aaa"
        )

        # ── Selector de carpeta de salida ─────────────────────────────────────
        # Por defecto los PDF se guardan en la misma carpeta del .docx original.
        # El usuario puede elegir una carpeta distinta con el botón "Cambiar carpeta...".
        out_frame = tk.Frame(main, bg="#f0f2f5")
        out_frame.grid(row=4, column=0, sticky="ew", pady=(0, 12))
        out_frame.columnconfigure(1, weight=1)

        tk.Label(out_frame, text="Guardar en:", font=("Segoe UI", 10, "bold"),
                 bg="#f0f2f5", fg="#333").grid(row=0, column=0, sticky="w")

        # Etiqueta que muestra la carpeta actual (actualizada en _choose_outdir)
        self._out_label = tk.Label(out_frame, text="misma carpeta que el archivo",
                                   font=("Segoe UI", 10, "italic"),
                                   bg="#f0f2f5", fg="#555", anchor="w")
        self._out_label.grid(row=0, column=1, sticky="ew", padx=(10, 0))

        self._btn(out_frame, "Cambiar carpeta...", self._choose_outdir,
                  bg="#ffffff", fg="#333", padx=12, pady=6,
                  font=("Segoe UI", 10), relief="solid", bd=1
                  ).grid(row=0, column=2, padx=(10, 0))

        # ── Barra de progreso y etiqueta de estado ────────────────────────────
        # Se actualiza en tiempo real mientras se convierten los archivos.
        # El porcentaje se calcula como (archivos procesados / total) * 100.
        prog_frame = tk.Frame(main, bg="#f0f2f5")
        prog_frame.grid(row=5, column=0, sticky="ew", pady=(0, 16))
        prog_frame.columnconfigure(0, weight=1)

        self._progress = ttk.Progressbar(prog_frame, mode="determinate", maximum=100)
        self._progress.grid(row=0, column=0, sticky="ew")

        # Muestra el nombre del archivo que se está convirtiendo en este momento
        self._status_label = tk.Label(prog_frame, text="",
                                      font=("Segoe UI", 9), bg="#f0f2f5", fg="#666", anchor="w")
        self._status_label.grid(row=1, column=0, sticky="w", pady=(4, 0))

        # ── Botón principal CONVERTIR ─────────────────────────────────────────
        # Ocupa todo el ancho disponible. Se deshabilita durante la conversión
        # para evitar que el usuario lo presione dos veces.
        convert_outer = tk.Frame(main, bg="#f0f2f5")
        convert_outer.grid(row=6, column=0, sticky="ew", pady=(0, 4))
        convert_outer.columnconfigure(0, weight=1)

        self._btn_convert = tk.Button(
            convert_outer,
            text="  CONVERTIR  ",
            command=self._start_conversion,
            bg="#2e7d32", fg="white",
            font=("Segoe UI", 14, "bold"),
            relief="flat", cursor="hand2",
            activebackground="#388e3c", activeforeground="white",
            bd=0, padx=0, pady=14,
        )
        self._btn_convert.grid(row=0, column=0, sticky="ew")

        # Efecto hover: cambia a verde más claro al pasar el mouse
        self._btn_convert.bind("<Enter>", self._conv_hover_on)
        self._btn_convert.bind("<Leave>", self._conv_hover_off)

    def _conv_hover_on(self, _):
        """Aclara el botón CONVERTIR cuando el mouse entra (solo si no está convirtiendo)."""
        if not self._converting:
            self._btn_convert.config(bg="#388e3c")

    def _conv_hover_off(self, _):
        """Restaura el color original del botón CONVERTIR cuando el mouse sale."""
        if not self._converting:
            self._btn_convert.config(bg="#2e7d32")

    def _btn(self, parent, text, command,
             bg="#e0e0e0", fg="#212121", padx=10, pady=5,
             font=("Segoe UI", 9), relief="flat", bd=0):
        """Fábrica de botones: crea y devuelve un tk.Button con el estilo de la app."""
        return tk.Button(parent, text=text, command=command,
                         bg=bg, fg=fg, font=font,
                         relief=relief, bd=bd, cursor="hand2",
                         activebackground=bg, activeforeground=fg,
                         padx=padx, pady=pady)

    # ─────────────────────────────────────────────────────────────────────────
    # Gestión de la lista de archivos
    # ─────────────────────────────────────────────────────────────────────────

    def _add_files(self):
        """Abre un diálogo para elegir uno o varios .docx y los agrega a la cola."""
        paths = filedialog.askopenfilenames(
            title="Seleccionar archivos DOCX",
            filetypes=[("Documentos Word", "*.docx *.doc"), ("Todos", "*.*")]
        )
        for p in paths:
            if p not in self._files:          # evita duplicados
                self._files[p] = "pendiente"
        self._refresh_tree()

    def _remove_files(self):
        """Elimina de la cola los archivos seleccionados (resaltados) en la lista."""
        for item in self._tree.selection():
            tags = self._tree.item(item, "tags")
            if tags:
                self._files.pop(tags[0], None)   # tags[0] contiene la ruta completa
        self._refresh_tree()

    def _clear_files(self):
        """Vacía toda la lista de archivos."""
        self._files.clear()
        self._refresh_tree()

    def _refresh_tree(self):
        """
        Redibuja la lista desde cero con el estado actual de self._files.
        También muestra u oculta el placeholder según si la lista está vacía.
        """
        self._tree.delete(*self._tree.get_children())
        estado_text = {
            "pendiente":    "Pendiente",
            "convirtiendo": "Convirtiendo...",
            "listo":        "Convertido ✓",
            "error":        "Error",
        }
        for path, status in self._files.items():
            self._tree.insert("", "end",
                               values=(STATUS_ICONS[status],
                                       Path(path).name,    # muestra solo el nombre, no la ruta completa
                                       estado_text[status]),
                               tags=(path, status))         # guardamos la ruta en el tag para recuperarla después

        # Muestra el mensaje de "lista vacía" si no hay archivos
        if self._files:
            self._placeholder.place_forget()
        else:
            self._placeholder.place(relx=0.5, rely=0.5, anchor="center")

    def _choose_outdir(self):
        """Abre un diálogo para elegir la carpeta donde se guardarán los PDFs."""
        d = filedialog.askdirectory(title="Carpeta de salida")
        if d:
            self._out_dir = d
            self._out_label.config(text=d, font=("Segoe UI", 10))
        else:
            # Si el usuario cancela, se vuelve al comportamiento por defecto
            self._out_dir = None
            self._out_label.config(text="misma carpeta que el archivo",
                                   font=("Segoe UI", 10, "italic"))

    # ─────────────────────────────────────────────────────────────────────────
    # Lógica de conversión
    # ─────────────────────────────────────────────────────────────────────────

    def _start_conversion(self):
        """
        Punto de entrada al presionar CONVERTIR.
        Filtra solo los archivos pendientes o con error previo,
        bloquea los botones y lanza _convert_all en un hilo separado
        para no congelar la interfaz durante la conversión.
        """
        if self._converting:
            return   # no hace nada si ya hay una conversión en curso

        pending = [p for p, s in self._files.items() if s in ("pendiente", "error")]
        if not pending:
            messagebox.showinfo("Sin archivos",
                                "Agregá al menos un archivo .docx antes de convertir.")
            return

        self._converting = True
        self._btn_convert.config(state="disabled", bg="#81c784", text="  Convirtiendo...  ")
        self._btn_add.config(state="disabled")

        # daemon=True: el hilo se cierra automáticamente si se cierra la ventana
        threading.Thread(target=self._convert_all, args=(pending,), daemon=True).start()

    def _convert_all(self, files):
        """
        Corre en un hilo secundario. Itera sobre cada archivo pendiente,
        llama a LibreOffice para convertirlo y actualiza el estado en la UI.
        Al terminar reactiva los botones y muestra un resumen.
        """
        total = len(files)
        errors = []

        for i, path in enumerate(files):
            self._set_status(path, "convirtiendo")
            self._update_progress(i, total, f"Convirtiendo: {Path(path).name}")

            # Usa la carpeta elegida o la carpeta del propio archivo
            out_dir = self._out_dir or str(Path(path).parent)
            ok, msg = self._run_libreoffice(path, out_dir)

            self._set_status(path, "listo" if ok else "error")
            if not ok:
                errors.append((Path(path).name, msg))

        # Actualiza la barra al 100% con el mensaje final
        msg_final = "Listo." if not errors else f"Terminado — {len(errors)} error(s)."
        self._update_progress(total, total, msg_final)

        self._converting = False

        # self.after() es necesario porque tkinter solo permite tocar la UI desde el hilo principal
        self.after(0, lambda: self._btn_convert.config(
            state="normal", bg="#2e7d32", text="  CONVERTIR  "))
        self.after(0, lambda: self._btn_add.config(state="normal"))

        if errors:
            detail = "\n".join(f"• {n}: {m}" for n, m in errors)
            self.after(0, lambda: messagebox.showerror("Errores de conversión", detail))
        else:
            dest = self._out_dir or "cada carpeta de origen"
            self.after(0, lambda: messagebox.showinfo(
                "Conversión completa",
                f"Se convirtieron {total} archivo(s) correctamente.\nGuardados en: {dest}"
            ))

    def _run_libreoffice(self, docx_path, out_dir):
        """
        Ejecuta LibreOffice en modo headless (sin ventana) para convertir un archivo.
        --headless: sin interfaz gráfica
        --convert-to pdf: formato de salida
        --outdir: carpeta donde se guarda el PDF resultante

        Retorna (True, "") si tuvo éxito, o (False, mensaje_de_error) si falló.
        """
        try:
            result = subprocess.run(
                [SOFFICE, "--headless", "--convert-to", "pdf",
                 "--outdir", out_dir, docx_path],
                capture_output=True, text=True, timeout=120
            )
            if result.returncode != 0:
                return False, result.stderr.strip() or "Error desconocido"
            return True, ""
        except subprocess.TimeoutExpired:
            return False, "Tiempo de espera agotado (>120s)"
        except Exception as e:
            return False, str(e)

    def _set_status(self, path, status):
        """Actualiza el estado de un archivo en el diccionario y refresca la lista."""
        self._files[path] = status
        self.after(0, self._refresh_tree)

    def _update_progress(self, done, total, text):
        """Actualiza la barra de progreso y el texto de estado debajo de ella."""
        pct = int(done / total * 100) if total else 0
        self.after(0, lambda: self._progress.config(value=pct))
        self.after(0, lambda: self._status_label.config(
            text=f"{text}  ({done}/{total})" if total else text
        ))


# ─────────────────────────────────────────────────────────────────────────────
# Punto de entrada: crea la ventana y arranca el loop de eventos de tkinter
# ─────────────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    app = ConverterApp()
    app.mainloop()
