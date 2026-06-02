import customtkinter as ctk
import mysql.connector
import pandas as pd
from tkinter import messagebox, filedialog
from contextlib import contextmanager
from src.infrastructure.settings.config import DBConfig
from src.infrastructure.settings.logger import get_logger
from src.infrastructure.settings.logger import get_logger

# Configuración de la ventana
ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue") # Base azul para componentes internos

class AppMedico(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("CLINIC-OS | Terminal de Gestión Médica")
        self.geometry("1100x850")
        self.configure(fg_color="#0a0f12") # Negro azulado profundo (Surgical Dark)

        # --- CONFIGURACIÓN DE CONEXIÓN ---
        self.db_config = DBConfig().as_dict()
        self.logger = get_logger("AppMedico")
        self.logger.info("Aplicación iniciada con DB host=%s database=%s user=%s",
                         self.db_config.get("host"), self.db_config.get("database"), self.db_config.get("user"))

        # Datos por defecto
        self.medico_cabecera_defecto = "Dr. Julián R. Castellanos"
        self.numero_medico_defecto = "+54 11 4582-9900"

        # --- BARRA LATERAL DE NAVEGACIÓN ---
        self.sidebar = ctk.CTkFrame(self, width=200, corner_radius=0, fg_color="#10171d")
        self.sidebar.pack(side="left", fill="y")
        
        self.logo_label = ctk.CTkLabel(self.sidebar, text="✚ CLINIC-OS", font=("Orbitron", 22, "bold"), text_color="#00d4ff")
        self.logo_label.pack(pady=30, padx=20)

        # Info del Servidor en Sidebar
        self.server_info = ctk.CTkFrame(self.sidebar, fg_color="#1a242d", corner_radius=10)
        self.server_info.pack(pady=20, padx=15, fill="x")
        self.lbl_server_status = ctk.CTkLabel(self.server_info, text="SERVIDOR ACTIVO", font=("Segoe UI", 10, "bold"), text_color="#00ff9d")
        self.lbl_server_status.pack(pady=5)
        ctk.CTkLabel(self.server_info, text=self.db_config['host'], font=("Consolas", 9), text_color="#bdc3c7").pack(pady=(0, 5))

        # --- HEADER PRINCIPAL ---
        self.header = ctk.CTkFrame(self, height=70, fg_color="#10171d", corner_radius=0)
        self.header.pack(side="top", fill="x")
        
        self.status_indicator = ctk.CTkLabel(self.header, text="● SISTEMA EN LÍNEA", font=("Segoe UI", 11, "bold"), text_color="#00ff9d")
        self.status_indicator.pack(side="right", padx=30)

        # --- CONTENEDOR DE TRABAJO ---
        self.work_area = ctk.CTkFrame(self, fg_color="transparent")
        self.work_area.pack(fill="both", expand=True, padx=25, pady=25)
        
        self.work_area.grid_columnconfigure(0, weight=1)
        self.work_area.grid_columnconfigure(1, weight=1)
        self.work_area.grid_rowconfigure(0, weight=1)

        # --- PANEL MÉDICO (IZQUIERDO) ---
        self.panel_medico = ctk.CTkScrollableFrame(
            self.work_area, 
            fg_color="#161f27", 
            corner_radius=15,
            border_width=2,
            border_color="#1e2a35",
            label_text="CENTRO DE DIAGNÓSTICO",
            label_font=("Segoe UI", 13, "bold"),
            label_text_color="#00d4ff"
        )
        self.panel_medico.grid(row=0, column=0, sticky="nsew", padx=(0, 15))

        # --- PANEL DE DATOS (DERECHO) ---
        self.panel_datos = ctk.CTkFrame(
            self.work_area, 
            fg_color="#161f27", 
            corner_radius=15,
            border_width=2,
            border_color="#1e2a35"
        )
        self.panel_datos.grid(row=0, column=1, sticky="nsew", padx=(15, 0))
        self.panel_datos.grid_rowconfigure(1, weight=1)
        self.panel_datos.grid_columnconfigure(0, weight=1)

        # --- INPUTS ESTILIZADOS (CYBER-MEDICAL) ---
        style_input = {"width": 380, "height": 45, "fg_color": "#0d1318", "border_color": "#2c3e50", "text_color": "#e0e6ed", "border_width": 2}
        
        # Grupo: Identificación
        self.create_label(self.panel_medico, "IDENTIFICACIÓN DEL PACIENTE")
        self.entry_nombre = ctk.CTkEntry(self.panel_medico, placeholder_text="Nombre Completo", **style_input)
        self.entry_nombre.pack(pady=10)
        
        self.entry_apellido = ctk.CTkEntry(self.panel_medico, placeholder_text="Apellido", **style_input)
        self.entry_apellido.pack(pady=10)
        
        self.entry_dni = ctk.CTkEntry(self.panel_medico, placeholder_text="DNI / Cédula Identidad", **style_input)
        self.entry_dni.pack(pady=10)

        # Grupo: Registro Clínico
        self.create_label(self.panel_medico, "REPORTE CLÍNICO ACTUAL")
        self.entry_medico = ctk.CTkEntry(self.panel_medico, placeholder_text="Especialista Responsable", **style_input)
        self.entry_medico.pack(pady=10)

        self.txt_diagnostico = ctk.CTkTextbox(self.panel_medico, width=380, height=120, fg_color="#0d1318", border_color="#2c3e50", border_width=2, text_color="#00d4ff")
        self.txt_diagnostico.pack(pady=10)
        self.txt_diagnostico.insert("0.0", "DIAGNÓSTICO...")

        self.txt_tratamiento = ctk.CTkTextbox(self.panel_medico, width=380, height=120, fg_color="#0d1318", border_color="#2c3e50", border_width=2, text_color="#00ff9d")
        self.txt_tratamiento.pack(pady=10)
        self.txt_tratamiento.insert("0.0", "PRESCRIPCIÓN / TRATAMIENTO...")

        # --- BOTONES DE ACCIÓN (ESTILO INSTRUMENTAL) ---
        self.btn_guardar = self.create_btn(self.panel_medico, "REGISTRAR INGRESO", self.guardar_paciente, "#2ecc71")
        self.btn_agregar_historial = self.create_btn(self.panel_medico, "VINCULAR HISTORIAL", self.agregar_historial, "#3498db")
        self.btn_historial = self.create_btn(self.panel_medico, "CONSULTAR EXPEDIENTE", self.ver_historial, "#9b59b6")
        self.btn_importar = self.create_btn(self.panel_medico, "IMPORTAR DATA (XLSX)", self.importar_desde_excel, "#e67e22")
        self.btn_exportar = self.create_btn(self.panel_medico, "EXPORTAR REPORTE", self.exportar_a_excel, "#f1c40f", "#2c3e50")

        # --- MONITOR DE ACTIVIDAD (DATA STREAM) ---
        ctk.CTkLabel(self.panel_datos, text="STREAM DE DATOS CLÍNICOS", font=("Segoe UI", 14, "bold"), text_color="#00d4ff").grid(row=0, column=0, pady=15)
        
        self.txt_log = ctk.CTkTextbox(self.panel_datos, fg_color="#0a0f12", border_color="#1e2a35", border_width=2, text_color="#00ff9d", font=("Consolas", 12))
        self.txt_log.grid(row=1, column=0, sticky="nsew", padx=20, pady=(0, 20))
        
        self.actualizar_lista()

    def create_label(self, master, text):
        lbl = ctk.CTkLabel(master, text=text, font=("Segoe UI", 10, "bold"), text_color="#5d6d7e")
        lbl.pack(pady=(20, 0), anchor="w", padx=20)

    def create_btn(self, master, text, command, color, text_col="white"):
        btn = ctk.CTkButton(
            master, text=text, command=command, 
            fg_color=color, hover_color=color, # Efecto clínico sólido
            width=380, height=50, font=("Segoe UI", 12, "bold"),
            text_color=text_col, corner_radius=8
        )
        btn.pack(pady=10)
        return btn

    @contextmanager
    def abrir_conexion_db(self):
        self.logger.debug("Abrir conexión DB host=%s database=%s user=%s",
                          self.db_config.get("host"), self.db_config.get("database"), self.db_config.get("user"))
        conn = mysql.connector.connect(**self.db_config)
        try:
            yield conn
        finally:
            conn.close()

    def ver_historial(self):
        dni = self.entry_dni.get()
        if not dni:
            self.logger.warning("Intento de búsqueda de historial sin DNI")
            messagebox.showwarning("ALERTA", "Ingrese DNI para búsqueda de expediente.")
            return
        
        self.logger.info("Búsqueda de historial para DNI=%s", dni)
        try:
            with self.abrir_conexion_db() as conn:
                cursor = conn.cursor(dictionary=True)
                cursor.execute("SELECT id, nombre, apellido FROM pacientes WHERE dni = %s", (dni,))
                paciente = cursor.fetchone()
                
                if not paciente:
                    self.logger.warning("Paciente no encontrado para DNI=%s", dni)
                    messagebox.showerror("ERROR", f"Paciente DNI {dni} no registrado.")
                    return

                cursor.execute("SELECT fecha, diagnostico, tratamiento, medico FROM registros_clinicos WHERE paciente_id = %s ORDER BY fecha DESC", (paciente['id'],))
                registros = cursor.fetchall()

            # VENTANA CLÍNICA SECUNDARIA
            vent_hist = ctk.CTkToplevel(self)
            vent_hist.title(f"EXPEDIENTE: {paciente['nombre']} {paciente['apellido']}")
            vent_hist.geometry("600x600")
            vent_hist.configure(fg_color="#0a0f12")
            vent_hist.after(100, vent_hist.lift)

            title_frame = ctk.CTkFrame(vent_hist, fg_color="#161f27", height=60, corner_radius=0)
            title_frame.pack(fill="x")
            ctk.CTkLabel(title_frame, text=f"HISTORIAL CLÍNICO - DNI {dni}", font=("Segoe UI", 14, "bold"), text_color="#00d4ff").place(relx=0.5, rely=0.5, anchor="center")

            txt_hist = ctk.CTkTextbox(vent_hist, fg_color="#0d1318", border_color="#1e2a35", border_width=2, text_color="#bdc3c7", font=("Segoe UI", 12))
            txt_hist.pack(padx=25, pady=25, fill="both", expand=True)

            if not registros:
                self.logger.info("No hay registros clínicos para paciente DNI=%s", dni)
                txt_hist.insert("0.0", "SIN REGISTROS CLÍNICOS PREVIOS.")
            else:
                for r in registros:
                    block = f"📅 FECHA: {r['fecha']}\n"
                    block += f"🩺 DIAGNÓSTICO: {r['diagnostico']}\n"
                    block += f"💊 TRATAMIENTO: {r['tratamiento']}\n"
                    block += f"👨‍⚕️ ESPECIALISTA: {r['medico']}\n"
                    block += "═" * 50 + "\n"
                    txt_hist.insert("end", block)

        except Exception as e:
            self.logger.exception("Fallo en lectura de datos para DNI=%s", dni)
            messagebox.showerror("SISTEMA", f"Fallo en lectura de datos: {e}")

    def agregar_historial(self):
        dni = self.entry_dni.get().strip()
        diagnostico = self.txt_diagnostico.get("1.0", "end").strip()
        tratamiento = self.txt_tratamiento.get("1.0", "end").strip()
        medico = self.entry_medico.get().strip()
        medico_cabecera = self.medico_cabecera_defecto
        numero_medico = self.numero_medico_defecto

        if not dni or not diagnostico or diagnostico.lower() == "diagnóstico..." or not tratamiento or tratamiento.lower() == "prescripción / tratamiento..." or not medico:
            self.logger.warning("Intento de agregar historial con campos incompletos para DNI=%s", dni)
            messagebox.showwarning("CAMPOS INCOMPLETOS", "Asegúrese de llenar todos los campos clínicos.")
            return

        medico_detalle = f"Resp: {medico} | Cab: {medico_cabecera} | Tel: {numero_medico}"

        try:
            with self.abrir_conexion_db() as conn:
                cursor = conn.cursor(dictionary=True)
                cursor.execute("SELECT id FROM pacientes WHERE dni = %s", (dni,))
                paciente = cursor.fetchone()

                if not paciente:
                    messagebox.showerror("ERROR", f"DNI {dni} no existe en base de datos.")
                    return

                cursor = conn.cursor()
                cursor.execute(
                    "INSERT INTO registros_clinicos (paciente_id, fecha, diagnostico, tratamiento, medico) VALUES (%s, NOW(), %s, %s, %s)",
                    (paciente['id'], diagnostico, tratamiento, medico_detalle)
                )
                conn.commit()

            self.txt_log.insert("0.0", f"» REGISTRO VINCULADO: DNI {dni}\n")
            self.logger.info("Historial clínico actualizado para DNI=%s", dni)
            messagebox.showinfo("ÉXITO", "Historial clínico actualizado.")
        except Exception as e:
            self.logger.exception("Error de inserción en historial para DNI=%s", dni)
            messagebox.showerror("CRÍTICO", f"Error de inserción: {e}")

    def guardar_paciente(self):
        nombre, apellido, dni = self.entry_nombre.get(), self.entry_apellido.get(), self.entry_dni.get()
        if not nombre or not dni:
            self.logger.warning("Intento de guardar paciente sin datos requeridos")
            messagebox.showwarning("DATOS REQUERIDOS", "Nombre y DNI son obligatorios para el ingreso.")
            return
        try:
            with self.abrir_conexion_db() as conn:
                cursor = conn.cursor()
                cursor.execute("INSERT INTO pacientes (nombre, apellido, dni) VALUES (%s, %s, %s)", (nombre, apellido, dni))
                conn.commit()
            self.txt_log.insert("0.0", f"» PACIENTE INGRESADO: {nombre} {apellido}\n")
            self.logger.info("Paciente ingresado: %s %s DNI=%s", nombre, apellido, dni)
            self.actualizar_lista()
        except Exception as e:
            self.logger.exception("No se pudo registrar paciente DNI=%s", dni)
            messagebox.showerror("DB ERROR", f"No se pudo registrar: {e}")

    def importar_desde_excel(self):
        file_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if not file_path:
            self.logger.info("Importación de Excel cancelada por el usuario")
            return
        self.logger.info("Importación de Excel iniciada: %s", file_path)
        try:
            df = pd.read_excel(file_path)
            with self.abrir_conexion_db() as conn:
                cursor = conn.cursor()
                for _, row in df.iterrows():
                    cursor.execute("INSERT IGNORE INTO pacientes (nombre, apellido, dni) VALUES (%s, %s, %s)", 
                                 (row['nombre'], row['apellido'], row['dni']))
                conn.commit()
            self.txt_log.insert("0.0", "» DATA IMPORT: Lote procesado correctamente.\n")
            self.logger.info("Importación de Excel finalizada: %s", file_path)
            self.actualizar_lista()
        except Exception as e:
            self.logger.exception("Fallo en importación de Excel: %s", file_path)
            messagebox.showerror("IMPORT ERROR", f"Fallo en lectura de archivo: {e}")

    def exportar_a_excel(self):
        try:
            with self.abrir_conexion_db() as conn:
                df = pd.read_sql("SELECT * FROM pacientes", conn)
            path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="REPORTE_CLINICO.xlsx")
            if not path:
                self.logger.info("Exportación a Excel cancelada por el usuario")
                return
            df.to_excel(path, index=False)
            self.txt_log.insert("0.0", "» REPORTE GENERADO: Archivo guardado.\n")
            self.logger.info("Reporte exportado a Excel: %s", path)
        except Exception as e:
            self.logger.exception("Fallo en exportación de reporte a Excel")
            messagebox.showerror("EXPORT ERROR", f"Fallo al generar archivo: {e}")

    def actualizar_lista(self):
        try:
            with self.abrir_conexion_db() as conn:
                cursor = conn.cursor()
                cursor.execute("SELECT nombre, dni FROM pacientes ORDER BY id DESC LIMIT 8")
                self.txt_log.delete("1.0", "end")
                self.txt_log.insert("0.0", " [ ÚLTIMOS INGRESOS ]\n")
                for p in cursor.fetchall():
                    self.txt_log.insert("end", f" • {p[0]} (DNI:{p[1]})\n")
            
            # Conexión exitosa: Indicadores en verde
            self.status_indicator.configure(text="● SISTEMA EN LÍNEA", text_color="#00ff9d")
            self.lbl_server_status.configure(text="SERVIDOR ACTIVO", text_color="#00ff9d")
            
        except mysql.connector.Error as e:
            self.logger.exception("Error de conexión al servidor clínico")
            self.txt_log.delete("1.0", "end")
            self.txt_log.insert("0.0", " [!] SIN CONEXIÓN AL SERVIDOR CLÍNICO\n")
            
            # Error de conexión: Indicadores en rojo
            self.status_indicator.configure(text="● SERVIDOR DESCONECTADO", text_color="#ff4b4b")
            self.lbl_server_status.configure(text="SERVIDOR OFFLINE", text_color="#ff4b4b")

if __name__ == "__main__":
    app = AppMedico()
    app.mainloop()
