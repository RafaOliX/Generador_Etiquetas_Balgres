# Validador/ui.py
import tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog
import os
import sys
import glob
import sqlite3
import json
from datetime import datetime, timedelta
import xlwt

from database import AdminDatabase
from reportes import generar_reporte, generar_reporte_por_rango, actualizar_excel_local, actualizar_excel_diario
from pdf_corrector import regenerar_pdf_con_misma_secuencia

# ==================== CONFIGURACIÓN DE COLUMNAS ====================
TODAS_COLUMNAS = {
    'secuencia': {'texto': 'Secuencia', 'ancho': 80, 'por_defecto': True},
    'fecha': {'texto': 'Fecha', 'ancho': 150, 'por_defecto': True},
    'producto': {'texto': 'Producto', 'ancho': 200, 'por_defecto': True},
    'formato': {'texto': 'Formato', 'ancho': 80, 'por_defecto': True},
    'empaque': {'texto': 'Empaque', 'ancho': 70, 'por_defecto': True},
    'num_cajas': {'texto': 'N° Cajas', 'ancho': 80, 'por_defecto': True},
    'metros_totales': {'texto': 'Metros', 'ancho': 80, 'por_defecto': False},
    'calidad': {'texto': 'Calidad', 'ancho': 70, 'por_defecto': True},
    'tono': {'texto': 'Tono', 'ancho': 60, 'por_defecto': True},
    'calibre': {'texto': 'Calibre', 'ancho': 70, 'por_defecto': True},
    'seleccionadora': {'texto': 'Selec', 'ancho': 60, 'por_defecto': False},
    'turno': {'texto': 'Turno', 'ancho': 60, 'por_defecto': True},
    'empaletador': {'texto': 'Empaletador', 'ancho': 100, 'por_defecto': False},
    'supervisor': {'texto': 'Supervisor', 'ancho': 100, 'por_defecto': False},
    'observaciones': {'texto': 'Observaciones', 'ancho': 150, 'por_defecto': False},
    'estado': {'texto': 'Estado', 'ancho': 80, 'por_defecto': True},
    'validado_por': {'texto': 'Validado por', 'ancho': 100, 'por_defecto': False},
    'fecha_validacion': {'texto': 'Fecha Validación', 'ancho': 150, 'por_defecto': False},
}

# Mapeo para índices en la consulta SQL
INDICE_COLUMNAS = {
    'secuencia': 0, 'fecha': 1, 'producto': 2, 'formato': 3, 'empaque': 4,
    'num_cajas': 5, 'metros_totales': 6, 'calidad': 7, 'tono': 8, 'calibre': 9,
    'seleccionadora': 10, 'turno': 11, 'empaletador': 12, 'supervisor': 13,
    'observaciones': 14, 'estado': 15, 'validado_por': 16, 'fecha_validacion': 17
}

class AdminApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Balgres - Administracion")
        self.root.geometry("1300x750")
        self.root.configure(bg='#e8f0f8')
        
        # Rutas
        self.db_path = r"\\192.0.0.3\Sistemas\SeleccionEtiquetas\produccion_balgres.db"
        self.server_base = r"\\192.0.0.3\Sistemas\SeleccionEtiquetas"
        self.db = AdminDatabase(self.db_path)
        
        # Plantilla Word
        base_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        self.plantilla_word = os.path.join(base_root, "plantilla_etiqueta.docx")
        if not os.path.exists(self.plantilla_word):
            self.plantilla_word = os.path.join(os.path.dirname(os.path.abspath(__file__)), "plantilla_etiqueta.docx")
        
        self._crear_interfaz()
        self._cargar_pendientes()
    
    # ==================== INTERFAZ PRINCIPAL ====================
    def _crear_interfaz(self):
        # Título
        titulo = tk.Label(self.root, text="BALGRES - ADMINISTRACION", 
                         font=("Arial", 16, "bold"), bg='#e8f0f8', fg='#2c3e50')
        titulo.pack(pady=15)
        
        frame_principal = tk.Frame(self.root, bg='#e8f0f8')
        frame_principal.pack(fill='both', expand=True, padx=20, pady=10)
        
        # Panel izquierdo - lista de pendientes
        frame_lista = tk.LabelFrame(frame_principal, text="REGISTROS PENDIENTES DE VALIDAR", 
                                    font=("Arial", 11, "bold"), bg='white', fg='red')
        frame_lista.pack(side=tk.LEFT, fill='both', expand=True, padx=5, pady=5)
        
        # Filtros
        frame_filtros = tk.Frame(frame_lista, bg='white')
        frame_filtros.pack(fill='x', padx=5, pady=5)
        tk.Label(frame_filtros, text="Buscar producto:", bg='white', font=("Arial", 9)).pack(side=tk.LEFT, padx=5)
        self.filtro_var = tk.StringVar()
        self.filtro_entry = tk.Entry(frame_filtros, textvariable=self.filtro_var, width=30)
        self.filtro_entry.pack(side=tk.LEFT, padx=5)
        self.filtro_entry.bind('<KeyRelease>', self._filtrar_lista)
        btn_limpiar = tk.Button(frame_filtros, text="Limpiar", command=self._limpiar_filtro,
                                bg='#95a5a6', fg='white')
        btn_limpiar.pack(side=tk.LEFT, padx=5)
        
        # Frame del Treeview
        frame_tree = tk.Frame(frame_lista)
        frame_tree.pack(fill='both', expand=True, padx=5, pady=5)
        self.scrollbar_y = ttk.Scrollbar(frame_tree, orient=tk.VERTICAL)
        self.scrollbar_x = ttk.Scrollbar(frame_tree, orient=tk.HORIZONTAL)
        
        # Crear Treeview con columnas visibles según configuración
        columnas_iniciales = self._obtener_columnas_visibles()
        self.tree = ttk.Treeview(frame_tree, columns=columnas_iniciales, show='headings',
                                 yscrollcommand=self.scrollbar_y.set, xscrollcommand=self.scrollbar_x.set,
                                 selectmode='extended')
        self.scrollbar_y.config(command=self.tree.yview)
        self.scrollbar_x.config(command=self.tree.xview)
        
        # Configurar columnas
        for col in columnas_iniciales:
            info = TODAS_COLUMNAS.get(col, {'texto': col, 'ancho': 100})
            self.tree.heading(col, text=info['texto'])
            self.tree.column(col, width=info['ancho'], minwidth=info['ancho'])
        
        self.tree.pack(side=tk.LEFT, fill='both', expand=True)
        self.scrollbar_y.pack(side=tk.RIGHT, fill=tk.Y)
        self.scrollbar_x.pack(side=tk.BOTTOM, fill=tk.X)
        
        # Panel derecho - acciones
        frame_acciones = tk.LabelFrame(frame_principal, text="ACCIONES", 
                                       font=("Arial", 11, "bold"), bg='white')
        frame_acciones.pack(side=tk.RIGHT, fill='y', padx=5, pady=5, ipadx=20)
        
        btn_validar = tk.Button(frame_acciones, text="VALIDAR SELECCIONADOS", 
                                command=self._validar_seleccionados,
                                bg='#2ecc71', fg='white', font=("Arial", 11, "bold"),
                                padx=20, pady=10, width=25)
        btn_validar.pack(pady=10)
        
        btn_rechazar = tk.Button(frame_acciones, text="RECHAZAR SELECCIONADOS", 
                                 command=self._rechazar_seleccionados,
                                 bg='#e74c3c', fg='white', font=("Arial", 11, "bold"),
                                 padx=20, pady=10, width=25)
        btn_rechazar.pack(pady=10)
        tk.Frame(frame_acciones, height=2, bg='#ccc').pack(fill='x', pady=10)
        
        btn_validar_todos = tk.Button(frame_acciones, text="VALIDAR TODOS PENDIENTES", 
                                      command=self._validar_todos,
                                      bg='#27ae60', fg='white', font=("Arial", 11, "bold"),
                                      padx=20, pady=10, width=25)
        btn_validar_todos.pack(pady=10)
        tk.Frame(frame_acciones, height=2, bg='#ccc').pack(fill='x', pady=10)
        
        btn_rechazados = tk.Button(frame_acciones, text="VER RECHAZADOS", 
                                   command=self._ver_rechazados,
                                   bg='#e67e22', fg='white', font=("Arial", 11, "bold"),
                                   padx=20, pady=10, width=25)
        btn_rechazados.pack(pady=10)
        tk.Frame(frame_acciones, height=2, bg='#ccc').pack(fill='x', pady=10)
        
        btn_reporte = tk.Button(frame_acciones, text="GENERAR REPORTE EXCEL", 
                                command=self._seleccionar_tipo_reporte,
                                bg='#9b59b6', fg='white', font=("Arial", 11, "bold"),
                                padx=20, pady=10, width=25)
        btn_reporte.pack(pady=10)
        tk.Frame(frame_acciones, height=2, bg='#ccc').pack(fill='x', pady=10)
        
        btn_abrir = tk.Button(frame_acciones, text="ABRIR ETIQUETA", 
                             command=self._abrir_etiqueta,
                             bg='#1abc9c', fg='white', font=("Arial", 11, "bold"),
                             padx=20, pady=10, width=25)
        btn_abrir.pack(pady=10)
        tk.Frame(frame_acciones, height=2, bg='#ccc').pack(fill='x', pady=10)
        
        btn_corregir = tk.Button(frame_acciones, text="CORREGIR ETIQUETA", 
                                 command=self._corregir_etiqueta,
                                 bg='#2980b9', fg='white', font=("Arial", 11, "bold"),
                                 padx=20, pady=10, width=25)
        btn_corregir.pack(pady=10)
        tk.Frame(frame_acciones, height=2, bg='#ccc').pack(fill='x', pady=10)
        
        btn_columnas = tk.Button(frame_acciones, text="COLUMNAS VISIBLES", 
                                 command=self._configurar_columnas,
                                 bg='#34495e', fg='white', font=("Arial", 11, "bold"),
                                 padx=20, pady=10, width=25)
        btn_columnas.pack(pady=10)
        tk.Frame(frame_acciones, height=2, bg='#ccc').pack(fill='x', pady=10)
        
        btn_actualizar = tk.Button(frame_acciones, text="ACTUALIZAR LISTA", 
                                   command=self._cargar_pendientes,
                                   bg='#f39c12', fg='white', font=("Arial", 11, "bold"),
                                   padx=20, pady=10, width=25)
        btn_actualizar.pack(pady=10)
        
        btn_salir = tk.Button(frame_acciones, text="SALIR", command=self.root.destroy,
                              bg='#95a5a6', fg='white', font=("Arial", 11, "bold"),
                              padx=20, pady=10, width=25)
        btn_salir.pack(pady=10)
        
        # Estado y contador
        self.label_estado = tk.Label(self.root, text="Listo", font=("Arial", 10), 
                                     bg='#e8f0f8', fg='green')
        self.label_estado.pack(pady=10)
        self.tree.bind('<<TreeviewSelect>>', self._actualizar_contador)
        self.label_contador = tk.Label(self.root, text="0 seleccionados", font=("Arial", 9), 
                                       bg='#e8f0f8', fg='blue')
        self.label_contador.pack(pady=5)
    
    # ==================== COLUMNAS ====================
    def _obtener_columnas_visibles(self):
        """Obtiene la lista de columnas visibles desde la configuración o por defecto"""
        config_file = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'columnas_config.json')
        if os.path.exists(config_file):
            try:
                with open(config_file, 'r') as f:
                    config = json.load(f)
                # Devolver las columnas que están en True
                return [col for col, visible in config.items() if visible and col in TODAS_COLUMNAS]
            except:
                pass
        # Si no hay configuración, devolver las columnas por defecto
        return [col for col, info in TODAS_COLUMNAS.items() if info.get('por_defecto', False)]
    
    def _guardar_configuracion_columnas(self, columnas_visibles):
        """Guarda la configuración de columnas en un archivo"""
        config = {col: col in columnas_visibles for col in TODAS_COLUMNAS}
        config_file = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'columnas_config.json')
        with open(config_file, 'w') as f:
            json.dump(config, f, indent=4)
    
    def _reconstruir_treeview(self, columnas_visibles):
        """Reconstruye el Treeview solo con las columnas seleccionadas"""
        # Guardar datos actuales (todos los valores completos)
        datos_completos = []
        for item in self.tree.get_children():
            valores = self.tree.item(item)['values']
            datos_completos.append(valores)
        
        # Destruir el Treeview actual
        self.tree.destroy()
        
        # Obtener el frame contenedor
        frame_tree = self.scrollbar_y.master
        self.scrollbar_y.destroy()
        self.scrollbar_x.destroy()
        
        # Crear nuevos scrollbars
        self.scrollbar_y = ttk.Scrollbar(frame_tree, orient=tk.VERTICAL)
        self.scrollbar_x = ttk.Scrollbar(frame_tree, orient=tk.HORIZONTAL)
        
        # Crear nuevo Treeview
        self.tree = ttk.Treeview(frame_tree, columns=columnas_visibles, show='headings',
                                 yscrollcommand=self.scrollbar_y.set, xscrollcommand=self.scrollbar_x.set,
                                 selectmode='extended')
        self.scrollbar_y.config(command=self.tree.yview)
        self.scrollbar_x.config(command=self.tree.xview)
        
        # Configurar columnas
        for col in columnas_visibles:
            info = TODAS_COLUMNAS.get(col, {'texto': col, 'ancho': 100})
            self.tree.heading(col, text=info['texto'])
            self.tree.column(col, width=info['ancho'], minwidth=info['ancho'])
        
        self.tree.pack(side=tk.LEFT, fill='both', expand=True)
        self.scrollbar_y.pack(side=tk.RIGHT, fill=tk.Y)
        self.scrollbar_x.pack(side=tk.BOTTOM, fill=tk.X)
        
        # Reinsertar datos (solo los valores de las columnas visibles)
        for valores_completos in datos_completos:
            valores_filtrados = []
            for col in columnas_visibles:
                indice = INDICE_COLUMNAS.get(col, 0)
                valores_filtrados.append(valores_completos[indice] if indice < len(valores_completos) else "")
            self.tree.insert('', tk.END, values=valores_filtrados)
        
        # Reasignar bindings
        self.tree.bind('<<TreeviewSelect>>', self._actualizar_contador)
        self._ajustar_columnas()
    
    def _configurar_columnas(self):
        """Ventana para seleccionar qué columnas mostrar"""
        ventana = tk.Toplevel(self.root)
        ventana.title("Seleccionar Columnas")
        ventana.geometry("500x550")
        ventana.configure(bg='#e8f0f8')
        ventana.transient(self.root)
        ventana.grab_set()
        
        tk.Label(ventana, text="Seleccione las columnas a mostrar:", 
                 font=("Arial", 12, "bold"), bg='#e8f0f8').pack(pady=10)
        
        frame_checkboxes = tk.Frame(ventana, bg='white', bd=2, relief=tk.GROOVE)
        frame_checkboxes.pack(fill='both', expand=True, padx=20, pady=10)
        
        columnas_actuales = self.tree['columns']
        self.columnas_vars = {}
        
        # Crear checkboxes ordenados
        row = 0
        col = 0
        for nombre, info in TODAS_COLUMNAS.items():
            var = tk.BooleanVar(value=nombre in columnas_actuales)
            self.columnas_vars[nombre] = var
            cb = tk.Checkbutton(frame_checkboxes, text=info['texto'], variable=var,
                               bg='white', anchor='w', width=18)
            cb.grid(row=row, column=col, padx=10, pady=5, sticky='w')
            col += 1
            if col >= 3:
                col = 0
                row += 1
        
        def guardar_columnas():
            columnas_seleccionadas = [nombre for nombre, var in self.columnas_vars.items() if var.get()]
            self._guardar_configuracion_columnas(columnas_seleccionadas)
            self._reconstruir_treeview(columnas_seleccionadas)
            ventana.destroy()
        
        frame_botones = tk.Frame(ventana, bg='#e8f0f8')
        frame_botones.pack(pady=15)
        tk.Button(frame_botones, text="Aplicar", command=guardar_columnas,
                 bg='#2ecc71', fg='white', padx=20, font=("Arial", 10, "bold")).pack(side=tk.LEFT, padx=10)
        tk.Button(frame_botones, text="Cancelar", command=ventana.destroy,
                 bg='#95a5a6', fg='white', padx=20, font=("Arial", 10, "bold")).pack(side=tk.LEFT, padx=10)
    
    def _ajustar_columnas(self):
        """Ajusta el ancho de las columnas al contenido más largo"""
        for col in self.tree['columns']:
            header_text = self.tree.heading(col, 'text')
            max_width = len(header_text) * 10
            for item in self.tree.get_children(''):
                value = self.tree.set(item, col)
                if value:
                    width = len(str(value)) * 8
                    if width > max_width:
                        max_width = width
            if max_width < 60:
                max_width = 60
            elif max_width > 300:
                max_width = 300
            self.tree.column(col, width=max_width, minwidth=max_width)
    
    # ==================== CRUD DE DATOS ====================
    def _cargar_pendientes(self):
        """Carga los registros pendientes desde el servidor"""
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            cursor.execute("""
                SELECT numero_secuencia, fecha, producto, formato, empaque, num_cajas,
                       metros_totales, calidad, tono, calibre, seleccionadora, turno,
                       empaletador, supervisor, observaciones, estado, validado_por, fecha_validacion
                FROM historial 
                WHERE estado = 'PENDIENTE' OR estado IS NULL
                ORDER BY fecha DESC
            """)
            pendientes = cursor.fetchall()
            conn.close()
            
            if not pendientes:
                self.label_estado.config(text="No hay registros pendientes", fg='green')
                return
            
            columnas_visibles = self.tree['columns']
            for p in pendientes:
                valores_filtrados = []
                for col in columnas_visibles:
                    indice = INDICE_COLUMNAS.get(col, 0)
                    valores_filtrados.append(p[indice] if indice < len(p) else "")
                self.tree.insert('', tk.END, values=valores_filtrados)
            
            self.label_estado.config(text="{} registros pendientes".format(len(pendientes)), fg='blue')
            self._actualizar_contador()
            self._ajustar_columnas()
        except Exception as e:
            self.label_estado.config(text="Error: {}".format(str(e)), fg='red')
    
    def _actualizar_contador(self, event=None):
        cantidad = len(self.tree.selection())
        self.label_contador.config(text="{} seleccionados".format(cantidad))
    
    def _filtrar_lista(self, event=None):
        filtro = self.filtro_var.get().lower()
        for item in self.tree.get_children():
            valores = self.tree.item(item)['values']
            if len(valores) >= 3:
                if filtro == "" or filtro in str(valores[2]).lower():
                    self.tree.attach(item)
                else:
                    self.tree.detach(item)
    
    def _limpiar_filtro(self):
        self.filtro_var.set("")
        self._filtrar_lista()
    
    def _obtener_secuencias_seleccionadas(self):
        secuencias = []
        for item in self.tree.selection():
            valores = self.tree.item(item)['values']
            if valores:
                secuencias.append(valores[0])
        return secuencias
    
    # ==================== ACCIONES ====================
    def _validar_seleccionados(self):
        secuencias = self._obtener_secuencias_seleccionadas()
        if not secuencias:
            messagebox.showwarning("Advertencia", "Seleccione al menos un registro")
            return
        validador = simpledialog.askstring("Validar", "Ingrese su nombre:", parent=self.root)
        if not validador:
            return
        try:
            self.db.validar_registros(secuencias, validador)
            actualizar_excel_local(self.db_path)
            self._cargar_pendientes()
            messagebox.showinfo("Éxito", "Registros validados y Excel actualizado")
        except Exception as e:
            messagebox.showerror("Error", str(e))
    
    def _rechazar_seleccionados(self):
        secuencias = self._obtener_secuencias_seleccionadas()
        if not secuencias:
            messagebox.showwarning("Advertencia", "Seleccione al menos un registro")
            return
        motivo = simpledialog.askstring("Rechazar", "Motivo del rechazo:", parent=self.root)
        if not motivo:
            return
        validador = simpledialog.askstring("Rechazar", "Ingrese su nombre:", parent=self.root)
        if not validador:
            return
        try:
            self.db.rechazar_registros(secuencias, motivo, validador)
            actualizar_excel_local(self.db_path)
            self._cargar_pendientes()
            messagebox.showinfo("Éxito", "Registros rechazados y Excel actualizado")
        except Exception as e:
            messagebox.showerror("Error", str(e))
    
    def _validar_todos(self):
        if not messagebox.askyesno("Confirmar", "¿Validar TODOS los registros pendientes?"):
            return
        validador = simpledialog.askstring("Validar", "Ingrese su nombre:", parent=self.root)
        if not validador:
            return
        try:
            afectados = self.db.validar_todos(validador)
            actualizar_excel_local(self.db_path)
            self._cargar_pendientes()
            messagebox.showinfo("Éxito", "Todos los registros validados y Excel actualizado")
        except Exception as e:
            messagebox.showerror("Error", str(e))
    
    def _ver_rechazados(self):
        ventana = tk.Toplevel(self.root)
        ventana.title("Registros Rechazados")
        ventana.geometry("1000x500")
        tree = ttk.Treeview(ventana, columns=('secuencia', 'fecha', 'producto', 'motivo', 'validado_por'),
                            show='headings', height=20)
        tree.heading('secuencia', text='Secuencia')
        tree.heading('fecha', text='Fecha')
        tree.heading('producto', text='Producto')
        tree.heading('motivo', text='Motivo')
        tree.heading('validado_por', text='Rechazado por')
        tree.column('secuencia', width=80)
        tree.column('fecha', width=150)
        tree.column('producto', width=300)
        tree.column('motivo', width=250)
        tree.column('validado_por', width=150)
        scroll = ttk.Scrollbar(ventana, orient=tk.VERTICAL, command=tree.yview)
        tree.pack(side=tk.LEFT, fill='both', expand=True)
        scroll.pack(side=tk.RIGHT, fill=tk.Y)
        tree.configure(yscrollcommand=scroll.set)
        rechazados = self.db.get_rechazados()
        for row in rechazados:
            tree.insert('', tk.END, values=row)
    
    def _abrir_etiqueta(self):
        seleccion = self.tree.selection()
        if not seleccion:
            messagebox.showwarning("Advertencia", "Seleccione una etiqueta primero")
            return
        secuencia = self.tree.item(seleccion[0])['values'][0]
        # Buscar en el servidor
        patron = os.path.join(self.server_base, "reportes", "pdf", "*", "*", "{:04d}_*.pdf".format(secuencia))
        archivos = glob.glob(patron)
        if archivos:
            archivos.sort(key=os.path.getmtime, reverse=True)
            os.startfile(archivos[0])
            return
        # Fallback local
        base_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        patron_local = os.path.join(base_root, "reportes", "pdf", "{:04d}_*.pdf".format(secuencia))
        archivos_local = glob.glob(patron_local)
        if archivos_local:
            os.startfile(archivos_local[0])
        else:
            messagebox.showerror("Error", "No se encontró el PDF de la etiqueta {}".format(secuencia))
    
    # ==================== REPORTES EXCEL ====================
    def _seleccionar_tipo_reporte(self):
        """Ventana para seleccionar tipo de reporte, incluyendo rango de fechas"""
        ventana = tk.Toplevel(self.root)
        ventana.title("Tipo de Reporte")
        ventana.geometry("450x550")
        ventana.configure(bg='#e8f0f8')
        ventana.resizable(False, False)
        ventana.update_idletasks()
        x = (ventana.winfo_screenwidth() // 2) - 225
        y = (ventana.winfo_screenheight() // 2) - 250
        ventana.geometry("450x550+{}+{}".format(x, y))
        
        tk.Label(ventana, text="Seleccione el tipo de reporte", 
                 font=("Arial", 14, "bold"), bg='#e8f0f8', fg='#2c3e50').pack(pady=15)
        
        tipo_reporte = tk.StringVar(value="completo")
        frame_opciones = tk.Frame(ventana, bg='white', bd=2, relief=tk.GROOVE)
        frame_opciones.pack(padx=20, pady=10, fill='both', expand=True)
        
        opciones = [
            ("Reporte Completo (todos los registros)", "completo"),
            ("Solo Registros VALIDADOS", "validados"),
            ("Solo Registros PENDIENTES", "pendientes"),
            ("Solo Registros RECHAZADOS", "rechazados"),
            ("Por Rango de Fechas", "rango"),
        ]
        for texto, valor in opciones:
            rb = tk.Radiobutton(frame_opciones, text=texto, variable=tipo_reporte, 
                                value=valor, bg='white', font=("Arial", 10),
                                anchor='w', padx=20, pady=8)
            rb.pack(fill='x')
        
        # Frame para rango de fechas
        frame_rango = tk.LabelFrame(frame_opciones, text="Rango de fechas", bg='white')
        tk.Label(frame_rango, text="Fecha inicio (YYYY-MM-DD):", bg='white').grid(row=0, column=0, padx=5, pady=5, sticky='w')
        fecha_ini = tk.Entry(frame_rango, width=12)
        fecha_ini.grid(row=0, column=1, padx=5, pady=5)
        fecha_ini.insert(0, (datetime.now() - timedelta(days=7)).strftime('%Y-%m-%d'))
        tk.Label(frame_rango, text="Fecha fin (YYYY-MM-DD):", bg='white').grid(row=1, column=0, padx=5, pady=5, sticky='w')
        fecha_fin = tk.Entry(frame_rango, width=12)
        fecha_fin.grid(row=1, column=1, padx=5, pady=5)
        fecha_fin.insert(0, datetime.now().strftime('%Y-%m-%d'))
        frame_rango.pack_forget()
        
        def mostrar_rango(*args):
            if tipo_reporte.get() == "rango":
                frame_rango.pack(fill='x', padx=20, pady=10)
            else:
                frame_rango.pack_forget()
        tipo_reporte.trace('w', mostrar_rango)
        
        # Totales informativos
        frame_info = tk.Frame(ventana, bg='#e8f0f8')
        frame_info.pack(fill='x', padx=20, pady=10)
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            cursor.execute("SELECT COUNT(*) FROM historial")
            total = cursor.fetchone()[0]
            cursor.execute("SELECT COUNT(*) FROM historial WHERE estado='VALIDADO'")
            validados = cursor.fetchone()[0]
            cursor.execute("SELECT COUNT(*) FROM historial WHERE estado='PENDIENTE' OR estado IS NULL")
            pendientes = cursor.fetchone()[0]
            cursor.execute("SELECT COUNT(*) FROM historial WHERE estado='RECHAZADO'")
            rechazados = cursor.fetchone()[0]
            conn.close()
            info_text = "Totales: {} total | {} validados | {} pendientes | {} rechazados".format(
                total, validados, pendientes, rechazados)
            tk.Label(frame_info, text=info_text, font=("Arial", 9), bg='#e8f0f8', fg='gray').pack()
        except:
            pass
        
        frame_botones = tk.Frame(ventana, bg='#e8f0f8')
        frame_botones.pack(pady=15)
        def aceptar():
            tipo = tipo_reporte.get()
            if tipo == "rango":
                inicio = fecha_ini.get().strip()
                fin = fecha_fin.get().strip()
                if not inicio or not fin:
                    messagebox.showwarning("Advertencia", "Debe ingresar ambas fechas")
                    return
                ventana.destroy()
                self._generar_reporte_por_rango(inicio, fin)
            else:
                ventana.destroy()
                self._generar_reporte(tipo)
        btn_aceptar = tk.Button(frame_botones, text="Generar Reporte", command=aceptar,
                                bg='#2ecc71', fg='white', font=("Arial", 11, "bold"),
                                padx=20, pady=5)
        btn_aceptar.pack(side=tk.LEFT, padx=10)
        btn_cancelar = tk.Button(frame_botones, text="Cancelar", command=ventana.destroy,
                                 bg='#95a5a6', fg='white', font=("Arial", 11, "bold"),
                                 padx=20, pady=5)
        btn_cancelar.pack(side=tk.LEFT, padx=10)
    
    def _generar_reporte(self, tipo):
        nombres = {'completo': 'reporte_completo', 'validados': 'reporte_validados',
                   'pendientes': 'reporte_pendientes', 'rechazados': 'reporte_rechazados'}
        ruta = filedialog.asksaveasfilename(
            defaultextension=".xls",
            filetypes=[("Excel files", "*.xls")],
            initialfile="{}_{}.xls".format(nombres.get(tipo, 'reporte'), datetime.now().strftime('%Y%m%d_%H%M%S'))
        )
        if not ruta:
            return
        exito = generar_reporte(self.db_path, tipo, ruta)
        if exito:
            self.label_estado.config(text="Reporte guardado: {}".format(ruta), fg='green')
            messagebox.showinfo("Éxito", "Reporte generado exitosamente")
            if messagebox.askyesno("Abrir", "¿Desea abrir el reporte?"):
                os.startfile(ruta)
        else:
            messagebox.showinfo("Información", "No hay registros para el tipo de reporte seleccionado")
    
    def _generar_reporte_por_rango(self, fecha_inicio, fecha_fin):
        try:
            ruta = filedialog.asksaveasfilename(
                defaultextension=".xls",
                filetypes=[("Excel files", "*.xls")],
                initialfile="reporte_{}_a_{}.xls".format(fecha_inicio, fecha_fin)
            )
            if not ruta:
                return
            exito = generar_reporte_por_rango(self.db_path, fecha_inicio, fecha_fin, ruta)
            if exito:
                self.label_estado.config(text="Reporte guardado: {}".format(ruta), fg='green')
                messagebox.showinfo("Éxito", "Reporte generado exitosamente")
                if messagebox.askyesno("Abrir", "¿Desea abrir el reporte?"):
                    os.startfile(ruta)
            else:
                messagebox.showinfo("Información", "No hay registros en el rango de fechas seleccionado")
        except Exception as e:
            messagebox.showerror("Error", str(e))
    
    # ==================== CORRECCIÓN DE ETIQUETA ====================
    def _corregir_etiqueta(self):
        secuencia = simpledialog.askinteger("Corregir Etiqueta", 
                                            "Número de secuencia a corregir:",
                                            parent=self.root, minvalue=1)
        if not secuencia:
            return
        registro = self.db.get_etiqueta_data(secuencia)
        if not registro:
            messagebox.showerror("Error", "No existe ninguna etiqueta con ese número")
            return
        self._ventana_edicion(registro)
    
    def _ventana_edicion(self, registro):
        ventana = tk.Toplevel(self.root)
        ventana.title("Corregir Etiqueta - Secuencia {}".format(registro[0]))
        ventana.geometry("600x700")
        ventana.configure(bg='#e8f0f8')
        
        # Variables
        producto_var = tk.StringVar(value=registro[2])
        formato_var = tk.StringVar(value=registro[3])
        empaque_var = tk.StringVar(value=registro[4])
        calidad_var = tk.StringVar(value=registro[5])
        tono_var = tk.IntVar(value=registro[6] if registro[6] else 0)
        calibre_var = tk.StringVar(value=registro[7] if registro[7] else "")
        num_cajas_var = tk.IntVar(value=registro[8] if registro[8] else 0)
        seleccionadora_var = tk.StringVar(value=registro[10] if registro[10] else "15")
        turno_var = tk.StringVar(value=registro[11] if registro[11] else "")
        empaletador_var = tk.StringVar(value=registro[12] if registro[12] else "")
        supervisor_var = tk.StringVar(value=registro[13] if registro[13] else "")
        observaciones_var = tk.StringVar(value=registro[14] if registro[14] else "")
        
        frame = tk.Frame(ventana, bg='white', bd=2, relief=tk.GROOVE)
        frame.pack(fill='both', expand=True, padx=20, pady=10)
        row = 0
        tk.Label(frame, text="Número de secuencia (fijo):", font=("Arial",10,"bold"), bg='white').grid(row=row, column=0, padx=10, pady=5, sticky='w')
        tk.Label(frame, text=str(registro[0]), font=("Arial",10), bg='white', fg='blue').grid(row=row, column=1, padx=10, pady=5, sticky='w')
        row += 1
        tk.Label(frame, text="Producto:", font=("Arial",10,"bold"), bg='white').grid(row=row, column=0, padx=10, pady=5, sticky='w')
        ttk.Combobox(frame, textvariable=producto_var, values=self.db.get_productos_lista(), width=40, state='readonly').grid(row=row, column=1, padx=10, pady=5, sticky='w')
        row += 1
        tk.Label(frame, text="Formato:", font=("Arial",10,"bold"), bg='white').grid(row=row, column=0, padx=10, pady=5, sticky='w')
        ttk.Combobox(frame, textvariable=formato_var, values=['20X20','27X36','36X36','36X48','36X72','48X48'], width=10, state='readonly').grid(row=row, column=1, padx=10, pady=5, sticky='w')
        row += 1
        tk.Label(frame, text="Empaque:", font=("Arial",10,"bold"), bg='white').grid(row=row, column=0, padx=10, pady=5, sticky='w')
        ttk.Combobox(frame, textvariable=empaque_var, values=self.db.get_empaques_lista(), width=10, state='readonly').grid(row=row, column=1, padx=10, pady=5, sticky='w')
        row += 1
        tk.Label(frame, text="Calidad:", font=("Arial",10,"bold"), bg='white').grid(row=row, column=0, padx=10, pady=5, sticky='w')
        ttk.Combobox(frame, textvariable=calidad_var, values=['A','B','C','D'], width=5, state='readonly').grid(row=row, column=1, padx=10, pady=5, sticky='w')
        row += 1
        tk.Label(frame, text="Tono:", font=("Arial",10,"bold"), bg='white').grid(row=row, column=0, padx=10, pady=5, sticky='w')
        tk.Spinbox(frame, from_=0, to=100, increment=5, textvariable=tono_var, width=10).grid(row=row, column=1, padx=10, pady=5, sticky='w')
        row += 1
        tk.Label(frame, text="Calibre:", font=("Arial",10,"bold"), bg='white').grid(row=row, column=0, padx=10, pady=5, sticky='w')
        tk.Entry(frame, textvariable=calibre_var, width=10).grid(row=row, column=1, padx=10, pady=5, sticky='w')
        row += 1
        tk.Label(frame, text="Número de cajas:", font=("Arial",10,"bold"), bg='white').grid(row=row, column=0, padx=10, pady=5, sticky='w')
        tk.Spinbox(frame, from_=1, to=500, textvariable=num_cajas_var, width=10).grid(row=row, column=1, padx=10, pady=5, sticky='w')
        row += 1
        tk.Label(frame, text="Campos opcionales", font=("Arial",9,"bold"), bg='white', fg='gray').grid(row=row, column=0, columnspan=2, pady=10, sticky='w')
        row += 1
        for label, var in [("Seleccionadora:", seleccionadora_var), ("Turno:", turno_var),
                           ("Empaletador:", empaletador_var), ("Supervisor:", supervisor_var),
                           ("Observaciones:", observaciones_var)]:
            tk.Label(frame, text=label, font=("Arial",9), bg='white').grid(row=row, column=0, padx=10, pady=3, sticky='w')
            tk.Entry(frame, textvariable=var, width=30).grid(row=row, column=1, padx=10, pady=3, sticky='w')
            row += 1
        
        frame_botones = tk.Frame(ventana, bg='#e8f0f8')
        frame_botones.pack(pady=15)
        
        def guardar():
            try:
                emp_info = self.db.get_empaque_info(empaque_var.get())
                if not emp_info:
                    metros_totales = 0
                else:
                    mtx_caja, metros_x_pal, cajas_por_paleta = emp_info
                    num_cajas = num_cajas_var.get()
                    paletas = num_cajas // cajas_por_paleta
                    cajas_sueltas = num_cajas % cajas_por_paleta
                    metros_totales = (paletas * metros_x_pal) + (cajas_sueltas * mtx_caja)
                
                pdf_path = regenerar_pdf_con_misma_secuencia(
                    secuencia=registro[0],
                    producto=producto_var.get(),
                    formato=formato_var.get(),
                    empaque=empaque_var.get(),
                    calidad=calidad_var.get(),
                    tono=tono_var.get(),
                    calibre=calibre_var.get().upper(),
                    num_cajas=num_cajas_var.get(),
                    seleccionadora=seleccionadora_var.get(),
                    turno=turno_var.get(),
                    empaletador=empaletador_var.get(),
                    supervisor=supervisor_var.get(),
                    observaciones=observaciones_var.get(),
                    pdf_original=registro[15],
                    plantilla_word=self.plantilla_word,
                    base_dir=os.path.dirname(os.path.abspath(__file__)),
                    server_base=self.server_base
                )
                if not pdf_path:
                    raise Exception("No se pudo regenerar el PDF")
                campos = (
                    producto_var.get(), formato_var.get(), empaque_var.get(),
                    calidad_var.get(), tono_var.get(), calibre_var.get().upper(),
                    num_cajas_var.get(), metros_totales, seleccionadora_var.get(),
                    turno_var.get(), empaletador_var.get(), supervisor_var.get(),
                    observaciones_var.get(), pdf_path,
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    registro[0]
                )
                self.db.update_etiqueta(registro[0], campos)
                actualizar_excel_local(self.db_path)
                # Actualizar también el Excel diario de la fecha actual
                actualizar_excel_diario(self.db_path, datetime.now().strftime('%Y-%m-%d'))
                # Si la fecha original es diferente, actualizar también ese día
                fecha_original = registro[1][:10] if registro[1] else None
                if fecha_original and fecha_original != datetime.now().strftime('%Y-%m-%d'):
                    actualizar_excel_diario(self.db_path, fecha_original)
                if messagebox.askyesno("Abrir", "¿Desea abrir la etiqueta corregida?"):
                    os.startfile(pdf_path)
                messagebox.showinfo("Éxito", "Etiqueta corregida y PDF regenerado.\nNúmero de secuencia: {}".format(registro[0]))
                ventana.destroy()
                self._cargar_pendientes()
            except Exception as e:
                messagebox.showerror("Error", str(e))
        
        btn_guardar = tk.Button(frame_botones, text="Guardar y Regenerar", command=guardar,
                                bg='#2ecc71', fg='white', font=("Arial",11,"bold"), padx=20)
        btn_guardar.pack(side=tk.LEFT, padx=10)
        btn_cancelar = tk.Button(frame_botones, text="Cancelar", command=ventana.destroy,
                                 bg='#95a5a6', fg='white', font=("Arial",11,"bold"), padx=20)
        btn_cancelar.pack(side=tk.LEFT, padx=10)

if __name__ == "__main__":
    root = tk.Tk()
    app = AdminApp(root)
    root.mainloop()