import customtkinter as ctk
import tkinter.messagebox as messagebox
from core.reconciliator import reconcile_data
from data.reader import read_file
from data.exporter import export_to_excel

class AppMainWindow(ctk.CTk):
    def __init__(self):
        super().__init__()

        # Configuración básica de la ventana
        self.title("Conciliación de Datos DIAN vs ERP")
        self.geometry("900x600")
        
        # Tema de customtkinter
        ctk.set_appearance_mode("Dark")  # Modes: "System" (standard), "Dark", "Light"
        ctk.set_default_color_theme("blue")  # Themes: "blue" (standard), "green", "dark-blue"

        # Configurar grid (layout)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self._setup_sidebar()
        self._setup_main_frame()

    def _setup_sidebar(self):
        """Panel lateral para navegación/acciones rápidas"""
        self.sidebar_frame = ctk.CTkFrame(self, width=200, corner_radius=0)
        self.sidebar_frame.grid(row=0, column=0, sticky="nsew")
        self.sidebar_frame.grid_rowconfigure(4, weight=1)

        self.logo_label = ctk.CTkLabel(self.sidebar_frame, text="Conciliación DIAN", font=ctk.CTkFont(size=20, weight="bold"))
        self.logo_label.grid(row=0, column=0, padx=20, pady=(20, 10))

        self.btn_load_files = ctk.CTkButton(self.sidebar_frame, text="Cargar Archivos", command=self.open_load_files)
        self.btn_load_files.grid(row=1, column=0, padx=20, pady=10)
        
        self.btn_run_process = ctk.CTkButton(self.sidebar_frame, text="Ejecutar Cruce", command=self.run_reconciliation)
        self.btn_run_process.grid(row=2, column=0, padx=20, pady=10)

    def _setup_main_frame(self):
        """Panel central para mostrar información y logs"""
        self.main_frame = ctk.CTkFrame(self)
        self.main_frame.grid(row=0, column=1, padx=20, pady=20, sticky="nsew")
        self.main_frame.grid_rowconfigure(1, weight=1) # El log ocupa el espacio
        self.main_frame.grid_columnconfigure(0, weight=1)

        self.welcome_label = ctk.CTkLabel(self.main_frame, text="Bienvenido. Selecciona los archivos para comenzar.", font=ctk.CTkFont(size=14))
        self.welcome_label.grid(row=0, column=0, padx=20, pady=(20, 10), sticky="nw")

        # Área de Logs
        self.log_textbox = ctk.CTkTextbox(self.main_frame, corner_radius=10, font=ctk.CTkFont(family="Consolas", size=12))
        self.log_textbox.grid(row=1, column=0, padx=20, pady=(0, 20), sticky="nsew")
        self.log_textbox.insert("0.0", "Panel de control listo...\n")
        self.log_textbox.configure(state="disabled")

    def log_message(self, message: str):
        """Agrega un mensaje al área de logs de forma segura para hilos"""
        def _append():
            self.log_textbox.configure(state="normal")
            self.log_textbox.insert("end", f"[{self._get_time()}] {message}\n")
            self.log_textbox.see("end")
            self.log_textbox.configure(state="disabled")
        self.after(0, _append)

    def _get_time(self):
        import datetime
        return datetime.datetime.now().strftime("%H:%M:%S")

    # Eventos base
    def open_load_files(self):
        # Seleccionar archivo de datos
        file1 = ctk.filedialog.askopenfilename(
            title="Seleccionar Archivo de Datos (Excel/CSV)",
            filetypes=[("Archivos Excel y CSV", "*.xlsx *.xls *.csv")]
        )
        if file1:
            self.file1_path = file1
            self.welcome_label.configure(text=f"Archivo cargado:\n{self.file1_path}")
        else:
            self.welcome_label.configure(text="No se seleccionó ningún archivo.")

    def run_reconciliation(self):
        if not hasattr(self, 'file1_path'):
            messagebox.showwarning("Advertencia", "Por favor carga un archivo antes de ejecutar.")
            return

        # Deshabilitar botones para evitar múltiples ejecuciones
        self.btn_run_process.configure(state="disabled")
        self.btn_load_files.configure(state="disabled")
        self.welcome_label.configure(text="Procesando datos... Por favor espera varios segundos.\nLa ventana seguirá respondiendo.")
        self.update()

        # Ejecutar en un hilo separado para no bloquear la UI
        import threading
        thread = threading.Thread(target=self._execute_reconciliation_thread)
        thread.daemon = True
        thread.start()

    def _execute_reconciliation_thread(self):
        """Método que se ejecuta en el hilo secundario"""
        try:
            # 1. Leer archivo
            self.log_message(f"Leyendo archivo: {self.file1_path}...")
            df_datos = read_file(self.file1_path)
            
            # 2. Reconciliar
            from pathlib import Path
            export_path = str(Path(self.file1_path).parent / "resultado_conciliacion.xlsx")
            
            # Pasamos self.log_message como callback para ver el progreso en vivo
            success, msg = reconcile_data(df_datos, export_path, log_callback=self.log_message)
            
            # 3. Volver al hilo principal para actualizar UI
            self.after(0, lambda: self._on_reconciliation_finished(success, msg, export_path))
            
        except Exception as e:
            error_msg = f"Error crítico: {str(e)}"
            self.after(0, lambda: self._on_reconciliation_finished(False, error_msg, ""))

    def _on_reconciliation_finished(self, success, msg, export_path):
        """Actualiza la UI una vez terminado el proceso (ejecutado en hilo principal)"""
        # Re-habilitar botones
        self.btn_run_process.configure(state="normal")
        self.btn_load_files.configure(state="normal")
        
        if success:
            full_msg = f"Éxito:\n{msg}\n\nResumen guardado en:\n{export_path}"
            self.welcome_label.configure(text=full_msg)
            messagebox.showinfo("Proceso Terminado", "Cruce ejecutado exitosamente.")
        else:
            self.welcome_label.configure(text=f"Error en cruce:\n{msg}")
            messagebox.showerror("Error de Proceso", msg)


