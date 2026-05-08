"""
SISTEMA DE ADMINISTRACIÓN BALGRES
Solo consulta la base de datos del servidor
"""

import tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog
import sqlite3
from datetime import datetime
import os
import sys
import xlwt
import shutil          
import win32com.client 
import pythoncom
# ==================== CONFIGURACION ====================
SERVER_BASE = r"\\192.0.0.3\Sistemas\SeleccionEtiquetas"
DB_PATH = os.path.join(SERVER_BASE, "produccion_balgres.db")

# Para el calendario (si no tienes tkcalendar, puedes usar simpledialog)
try:
    CALENDAR_DISPONIBLE = True
except ImportError:
    CALENDAR_DISPONIBLE = False
    print("Nota: Para mejor selección de fechas, instala tkcalendar: pip install tkcalendar")


# Verificar conexión al servidor
if not os.path.exists(SERVER_BASE):
    print("="*60)
    print("ERROR: No hay conexion al servidor")
    print("Ruta: {}".format(SERVER_BASE))
    print("="*60)
    input("Presione Enter para salir...")
    sys.exit(1)

class AdminApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Balgres - Administracion")
        self.root.geometry("1200x750")
        self.root.configure(bg='#e8f0f8')
        
        self._crear_interfaz()
        self._cargar_pendientes()
    
    def _crear_interfaz(self):
        # Titulo
        titulo = tk.Label(self.root, text="BALGRES - ADMINISTRACION", 
                         font=("Arial", 16, "bold"), bg='#e8f0f8', fg='#2c3e50')
        titulo.pack(pady=15)
        
        # Frame principal
        frame_principal = tk.Frame(self.root, bg='#e8f0f8')
        frame_principal.pack(fill='both', expand=True, padx=20, pady=10)
        
        # Panel izquierdo - Lista de pendientes
        frame_lista = tk.LabelFrame(frame_principal, text="REGISTROS PENDIENTES DE VALIDAR", 
                                    font=("Arial", 11, "bold"), bg='white', fg='red')
        frame_lista.pack(side=tk.LEFT, fill='both', expand=True, padx=5, pady=5)
        
        # Frame para filtros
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
        
        # Instrucciones
        tk.Label(frame_filtros, text="(Ctrl+Click para múltiple | Shift+Click para rango)", 
                bg='white', font=("Arial", 8), fg='gray').pack(side=tk.RIGHT, padx=5)
        
        # Treeview con selección múltiple
        frame_tree = tk.Frame(frame_lista)
        frame_tree.pack(fill='both', expand=True, padx=5, pady=5)
        
        scrollbar_y = ttk.Scrollbar(frame_tree, orient=tk.VERTICAL)
        scrollbar_x = ttk.Scrollbar(frame_tree, orient=tk.HORIZONTAL)
        
        self.tree = ttk.Treeview(frame_tree, columns=('secuencia', 'fecha', 'producto', 'formato', 'cajas', 'turno', 'calidad', 'tono', 'calibre'), 
                                 show='headings', height=20,
                                 yscrollcommand=scrollbar_y.set,
                                 xscrollcommand=scrollbar_x.set,
                                 selectmode='extended')
        
        scrollbar_y.config(command=self.tree.yview)
        scrollbar_x.config(command=self.tree.xview)
        
        self.tree.heading('secuencia', text='Secuencia')
        self.tree.heading('fecha', text='Fecha')
        self.tree.heading('producto', text='Producto')
        self.tree.heading('formato', text='Formato')
        self.tree.heading('cajas', text='N Cajas')
        self.tree.heading('turno', text='Turno')
        self.tree.heading('calidad', text='Calidad')
        self.tree.heading('tono', text='Tono')
        self.tree.heading('calibre', text='Calibre')

        self.tree.column('secuencia', width=80, anchor='center')
        self.tree.column('fecha', width=150)
        self.tree.column('producto', width=300)
        self.tree.column('formato', width=80, anchor='center')
        self.tree.column('cajas', width=80, anchor='center')
        self.tree.column('turno', width=100, anchor='center')
        self.tree.column('calidad', width=70, anchor='center')
        self.tree.column('tono', width=60, anchor='center')
        self.tree.column('calibre', width=70, anchor='center')
        
        self.tree.pack(side=tk.LEFT, fill='both', expand=True)
        scrollbar_y.pack(side=tk.RIGHT, fill=tk.Y)
        scrollbar_x.pack(side=tk.BOTTOM, fill=tk.X)
        
        # Panel derecho - Acciones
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
        
        btn_actualizar = tk.Button(frame_acciones, text="ACTUALIZAR LISTA", 
                                   command=self._cargar_pendientes,
                                   bg='#f39c12', fg='white', font=("Arial", 11, "bold"),
                                   padx=20, pady=10, width=25)
        btn_actualizar.pack(pady=10)
        
        btn_salir = tk.Button(frame_acciones, text="SALIR", 
                              command=self.root.destroy,
                              bg='#95a5a6', fg='white', font=("Arial", 11, "bold"),
                              padx=20, pady=10, width=25)
        btn_salir.pack(pady=10)
        
        # Estado
        self.label_estado = tk.Label(self.root, text="Listo", font=("Arial", 10), 
                                     bg='#e8f0f8', fg='green')
        self.label_estado.pack(pady=10)
        
        # Contador de selección
        self.tree.bind('<<TreeviewSelect>>', self._actualizar_contador)
        self.label_contador = tk.Label(self.root, text="0 seleccionados", font=("Arial", 9), 
                                       bg='#e8f0f8', fg='blue')
        self.label_contador.pack(pady=5)
    
    def _actualizar_contador(self, event=None):
        cantidad = len(self.tree.selection())
        self.label_contador.config(text="{} seleccionados".format(cantidad))
    
    def _cargar_pendientes(self):
        """Carga los registros pendientes desde el servidor"""
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        try:
            conn = sqlite3.connect(DB_PATH)
            cursor = conn.cursor()
            
            cursor.execute("""
                SELECT numero_secuencia, fecha, producto, formato, num_cajas, 
                    turno, calidad, tono, calibre
                FROM historial 
                WHERE estado = 'PENDIENTE' OR estado IS NULL
                ORDER BY fecha DESC
            """)
            
            pendientes = cursor.fetchall()
            conn.close()
            
            if not pendientes:
                self.label_estado.config(text="No hay registros pendientes", fg='green')
                return
            
            for p in pendientes:
                self.tree.insert('', tk.END, values=(p[0], p[1], p[2], p[3], p[4], p[5], p[6], p[7], p[8]))            
            self.label_estado.config(text="{} registros pendientes".format(len(pendientes)), fg='blue')
            self._actualizar_contador()
            
        except Exception as e:
            self.label_estado.config(text="Error: {}".format(str(e)), fg='red')

    def _abrir_etiqueta(self):
        seleccion = self.tree.selection()
        if not seleccion:
            messagebox.showwarning("Advertencia", "Seleccione una etiqueta primero")
            return
        secuencia = self.tree.item(seleccion[0])['values'][0]
        
        # 1. Intentar obtener la ruta guardada en la BD (puede ser local o servidor)
        pdf_path = self.db.get_pdf_path(secuencia)
        if pdf_path and os.path.exists(pdf_path):
            os.startfile(pdf_path)
            return
        
        # 2. Buscar en el servidor usando la estructura de carpetas
        # La estructura es: SERVER_BASE/reportes/pdf/YYYY/MM/archivo.pdf
        import glob
        server_base = r"\\192.0.0.3\Sistemas\SeleccionEtiquetas"
        patron = os.path.join(server_base, "reportes", "pdf", "*", "*", "{:04d}_*.pdf".format(secuencia))
        archivos = glob.glob(patron)
        if archivos:
            # Ordenar por fecha de modificación (el más reciente primero)
            archivos.sort(key=os.path.getmtime, reverse=True)
            os.startfile(archivos[0])
            return
        
        # 3. Fallback local
        base_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        patron_local = os.path.join(base_root, "reportes", "pdf", "{:04d}_*.pdf".format(secuencia))
        archivos_local = glob.glob(patron_local)
        if archivos_local:
            os.startfile(archivos_local[0])
        else:
            messagebox.showerror("Error", "No se encontró el PDF de la etiqueta {}".format(secuencia))
    

    def _seleccionar_tipo_reporte(self):
        """Muestra ventana para seleccionar el tipo de reporte, incluyendo rango de fechas"""
        
        ventana = tk.Toplevel(self.root)
        ventana.title("Tipo de Reporte")
        ventana.geometry("500x500")
        ventana.configure(bg='#e8f0f8')
        ventana.resizable(False, False)
        
        ventana.update_idletasks()
        x = (ventana.winfo_screenwidth() // 2) - (500 // 2)
        y = (ventana.winfo_screenheight() // 2) - (500 // 2)
        ventana.geometry("500x500+{}+{}".format(x, y))
        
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
        
        
                # Frame para rango de fechas (inicialmente oculto)
        frame_rango = tk.LabelFrame(frame_opciones, text="Rango de fechas", bg='white')
        tk.Label(frame_rango, text="Fecha inicio (YYYY-MM-DD):", bg='white').grid(row=0, column=0, padx=5, pady=5, sticky='w')
        fecha_ini = tk.Entry(frame_rango, width=12)
        fecha_ini.grid(row=0, column=1, padx=5, pady=5)
        # Prellenar con fecha de hace 7 días
        from datetime import datetime, timedelta
        hace_7_dias = (datetime.now() - timedelta(days=7)).strftime('%Y-%m-%d')
        fecha_ini.insert(0, hace_7_dias)
        
        tk.Label(frame_rango, text="Fecha fin (YYYY-MM-DD):", bg='white').grid(row=1, column=0, padx=5, pady=5, sticky='w')
        fecha_fin = tk.Entry(frame_rango, width=12)
        fecha_fin.grid(row=1, column=1, padx=5, pady=5)
        fecha_fin.insert(0, datetime.now().strftime('%Y-%m-%d'))
        
        # Botones de ayuda para fechas
        frame_ayuda = tk.Frame(frame_rango, bg='white')
        frame_ayuda.grid(row=2, column=0, columnspan=2, pady=5)
        
        def set_hoy_fin():
            fecha_fin.delete(0, tk.END)
            fecha_fin.insert(0, datetime.now().strftime('%Y-%m-%d'))
        
        def set_hoy_inicio():
            fecha_ini.delete(0, tk.END)
            fecha_ini.insert(0, datetime.now().strftime('%Y-%m-%d'))
        
        def set_ultimos_7():
            fecha_ini.delete(0, tk.END)
            fecha_ini.insert(0, (datetime.now() - timedelta(days=7)).strftime('%Y-%m-%d'))
            fecha_fin.delete(0, tk.END)
            fecha_fin.insert(0, datetime.now().strftime('%Y-%m-%d'))
        
        tk.Button(frame_ayuda, text="Últimos 7 días", command=set_ultimos_7, font=("Arial",8)).pack(side=tk.LEFT, padx=5)
        tk.Button(frame_ayuda, text="Hoy (fin)", command=set_hoy_fin, font=("Arial",8)).pack(side=tk.LEFT, padx=5)
        tk.Button(frame_ayuda, text="Hoy (inicio)", command=set_hoy_inicio, font=("Arial",8)).pack(side=tk.LEFT, padx=5)
        
        # Ocultar inicialmente el frame de rango
        frame_rango.pack_forget()



        def mostrar_rango(*args):
            if tipo_reporte.get() == "rango":
                frame_rango.pack(fill='x', padx=20, pady=10)
            else:
                frame_rango.pack_forget()
        
        tipo_reporte.trace('w', mostrar_rango)
        
        # Frame de información de totales (igual que antes)
        frame_info = tk.Frame(ventana, bg='#e8f0f8')
        frame_info.pack(fill='x', padx=20, pady=10)
        try:
            conn = sqlite3.connect(DB_PATH)
            cursor = conn.cursor()
            cursor.execute("SELECT COUNT(*) FROM historial")
            total = cursor.fetchone()[0]
            cursor.execute("SELECT COUNT(*) FROM historial WHERE estado = 'VALIDADO'")
            validados = cursor.fetchone()[0]
            cursor.execute("SELECT COUNT(*) FROM historial WHERE estado = 'PENDIENTE' OR estado IS NULL")
            pendientes = cursor.fetchone()[0]
            cursor.execute("SELECT COUNT(*) FROM historial WHERE estado = 'RECHAZADO'")
            rechazados = cursor.fetchone()[0]
            conn.close()
            info_text = "Totales: {} total | {} validados | {} pendientes | {} rechazados".format(
                total, validados, pendientes, rechazados)
            lbl_info = tk.Label(frame_info, text=info_text, font=("Arial", 9), bg='#e8f0f8', fg='gray')
            lbl_info.pack()
        except:
            pass
        
        frame_botones = tk.Frame(ventana, bg='#e8f0f8')
        frame_botones.pack(pady=15)
        
        def aceptar():
            tipo = tipo_reporte.get()
            if tipo == "rango":
                inicio = fecha_ini.get()
                fin = fecha_fin.get()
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
    
    def _validar_seleccionados(self):
        secuencias = self._obtener_secuencias_seleccionadas()
        if not secuencias:
            messagebox.showwarning("Advertencia", "Seleccione al menos un registro")
            return
        
        validador = simpledialog.askstring("Validar", "Ingrese su nombre:", parent=self.root)
        if not validador:
            return
        
        try:
            conn = sqlite3.connect(DB_PATH)
            cursor = conn.cursor()
            for secuencia in secuencias:
                cursor.execute("""
                    UPDATE historial 
                    SET estado = 'VALIDADO', validado_por = ?, fecha_validacion = ?
                    WHERE numero_secuencia = ?
                """, (validador, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), secuencia))
            conn.commit()
            conn.close()
            
            self.label_estado.config(text="{} registros VALIDADOS".format(len(secuencias)), fg='green')
            self._cargar_pendientes()
            messagebox.showinfo("Exito", "Registros validados correctamente")
            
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
            conn = sqlite3.connect(DB_PATH)
            cursor = conn.cursor()
            for secuencia in secuencias:
                cursor.execute("""
                    UPDATE historial 
                    SET estado = 'RECHAZADO', validado_por = ?, fecha_validacion = ?, motivo_rechazo = ?
                    WHERE numero_secuencia = ?
                """, (validador, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), motivo, secuencia))
            conn.commit()
            conn.close()
            
            self.label_estado.config(text="{} registros RECHAZADOS".format(len(secuencias)), fg='red')
            self._cargar_pendientes()
            messagebox.showinfo("Exito", "Registros rechazados")
            
        except Exception as e:
            messagebox.showerror("Error", str(e))
    
    def _validar_todos(self):
        if not messagebox.askyesno("Confirmar", "¿Validar TODOS los registros pendientes?"):
            return
        
        validador = simpledialog.askstring("Validar", "Ingrese su nombre:", parent=self.root)
        if not validador:
            return
        
        try:
            conn = sqlite3.connect(DB_PATH)
            cursor = conn.cursor()
            cursor.execute("""
                UPDATE historial 
                SET estado = 'VALIDADO', validado_por = ?, fecha_validacion = ?
                WHERE estado = 'PENDIENTE' OR estado IS NULL
            """, (validador, datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
            afectados = cursor.rowcount
            conn.commit()
            conn.close()
            
            self.label_estado.config(text="{} registros VALIDADOS".format(afectados), fg='green')
            self._cargar_pendientes()
            messagebox.showinfo("Exito", "Todos los registros han sido validados")
            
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
        
        scrollbar = ttk.Scrollbar(ventana, orient=tk.VERTICAL, command=tree.yview)
        tree.pack(side=tk.LEFT, fill='both', expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        try:
            conn = sqlite3.connect(DB_PATH)
            cursor = conn.cursor()
            cursor.execute("""
                SELECT numero_secuencia, fecha, producto, motivo_rechazo, validado_por 
                FROM historial WHERE estado = 'RECHAZADO' ORDER BY fecha DESC
            """)
            for row in cursor.fetchall():
                tree.insert('', tk.END, values=row)
            conn.close()
        except Exception as e:
            messagebox.showerror("Error", str(e))
    
    def _seleccionar_tipo_reporte(self):
        """Muestra ventana para seleccionar el tipo de reporte"""
        
        ventana = tk.Toplevel(self.root)
        ventana.title("Tipo de Reporte")
        ventana.geometry("450x400")
        ventana.configure(bg='#e8f0f8')
        ventana.resizable(False, False)
        
        # Centrar ventana
        ventana.update_idletasks()
        x = (ventana.winfo_screenwidth() // 2) - (450 // 2)
        y = (ventana.winfo_screenheight() // 2) - (400 // 2)
        ventana.geometry("450x400+{}+{}".format(x, y))
        
        # Título
        tk.Label(ventana, text="Seleccione el tipo de reporte", 
                 font=("Arial", 14, "bold"), bg='#e8f0f8', fg='#2c3e50').pack(pady=15)
        
        # Variable para guardar la selección
        tipo_reporte = tk.StringVar(value="completo")
        
        # Frame para opciones
        frame_opciones = tk.Frame(ventana, bg='white', bd=2, relief=tk.GROOVE)
        frame_opciones.pack(padx=20, pady=10, fill='both', expand=True)
        
        # Opciones
        opciones = [
            ("Reporte Completo (todos los registros)", "completo"),
            ("Solo Registros VALIDADOS", "validados"),
            ("Solo Registros PENDIENTES", "pendientes"),
            ("Solo Registros RECHAZADOS", "rechazados"),
        ]
        
        for texto, valor in opciones:
            rb = tk.Radiobutton(frame_opciones, text=texto, variable=tipo_reporte, 
                                value=valor, bg='white', font=("Arial", 10),
                                anchor='w', padx=20, pady=8)
            rb.pack(fill='x')
        
        # Mostrar cantidad de registros por tipo
        frame_info = tk.Frame(ventana, bg='#e8f0f8')
        frame_info.pack(fill='x', padx=20, pady=10)
        
        try:
            conn = sqlite3.connect(DB_PATH)
            cursor = conn.cursor()
            
            cursor.execute("SELECT COUNT(*) FROM historial")
            total = cursor.fetchone()[0]
            
            cursor.execute("SELECT COUNT(*) FROM historial WHERE estado = 'VALIDADO'")
            validados = cursor.fetchone()[0]
            
            cursor.execute("SELECT COUNT(*) FROM historial WHERE estado = 'PENDIENTE' OR estado IS NULL")
            pendientes = cursor.fetchone()[0]
            
            cursor.execute("SELECT COUNT(*) FROM historial WHERE estado = 'RECHAZADO'")
            rechazados = cursor.fetchone()[0]
            
            conn.close()
            
            info_text = "Totales: {} total | {} validados | {} pendientes | {} rechazados".format(
                total, validados, pendientes, rechazados)
            lbl_info = tk.Label(frame_info, text=info_text, font=("Arial", 9), 
                                bg='#e8f0f8', fg='gray')
            lbl_info.pack()
            
        except:
            pass
        
        # Botones
        frame_botones = tk.Frame(ventana, bg='#e8f0f8')
        frame_botones.pack(pady=15)
        
        def aceptar():
            ventana.destroy()
            self._generar_reporte(tipo_reporte.get())
        
        btn_aceptar = tk.Button(frame_botones, text="Generar Reporte", command=aceptar,
                                bg='#2ecc71', fg='white', font=("Arial", 11, "bold"),
                                padx=20, pady=5)
        btn_aceptar.pack(side=tk.LEFT, padx=10)
        
        btn_cancelar = tk.Button(frame_botones, text="Cancelar", command=ventana.destroy,
                                 bg='#95a5a6', fg='white', font=("Arial", 11, "bold"),
                                 padx=20, pady=5)
        btn_cancelar.pack(side=tk.LEFT, padx=10)
    
    def _generar_reporte(self, tipo="completo"):
        """Genera reporte Excel según el tipo seleccionado"""
        try:
            # Nombres de archivo según tipo
            nombres = {
                'completo': 'reporte_completo',
                'validados': 'reporte_validados',
                'pendientes': 'reporte_pendientes',
                'rechazados': 'reporte_rechazados'
            }
            
            ruta = filedialog.asksaveasfilename(
                defaultextension=".xls",
                filetypes=[("Excel files", "*.xls")],
                initialfile="{}_{}.xls".format(nombres.get(tipo, 'reporte'), 
                                               datetime.now().strftime('%Y%m%d_%H%M%S'))
            )
            
            if not ruta:
                return
            
            conn = sqlite3.connect(DB_PATH)
            cursor = conn.cursor()
            
            # Consulta según tipo
            if tipo == 'validados':
                cursor.execute("""
                    SELECT numero_secuencia, fecha, producto, formato, empaque, calidad, tono, 
                           calibre, num_cajas, metros_totales, seleccionadora, turno, 
                           empaletador, supervisor, observaciones, estado, validado_por, fecha_validacion
                    FROM historial 
                    WHERE estado = 'VALIDADO'
                    ORDER BY fecha DESC
                """)
            elif tipo == 'pendientes':
                cursor.execute("""
                    SELECT numero_secuencia, fecha, producto, formato, empaque, calidad, tono, 
                           calibre, num_cajas, metros_totales, seleccionadora, turno, 
                           empaletador, supervisor, observaciones, estado
                    FROM historial 
                    WHERE estado = 'PENDIENTE' OR estado IS NULL
                    ORDER BY fecha DESC
                """)
            elif tipo == 'rechazados':
                cursor.execute("""
                    SELECT numero_secuencia, fecha, producto, formato, empaque, calidad, tono, 
                           calibre, num_cajas, metros_totales, seleccionadora, turno, 
                           empaletador, supervisor, observaciones, estado, validado_por, 
                           fecha_validacion, motivo_rechazo
                    FROM historial 
                    WHERE estado = 'RECHAZADO'
                    ORDER BY fecha DESC
                """)
            else:  # completo
                cursor.execute("""
                    SELECT numero_secuencia, fecha, producto, formato, empaque, calidad, tono, 
                           calibre, num_cajas, metros_totales, seleccionadora, turno, 
                           empaletador, supervisor, observaciones, estado, validado_por, fecha_validacion
                    FROM historial 
                    ORDER BY fecha DESC
                """)
            
            datos = cursor.fetchall()
            conn.close()
            
            if not datos:
                messagebox.showinfo("Informacion", "No hay registros para el tipo de reporte seleccionado")
                return
            
            # Crear Excel
            libro = xlwt.Workbook(encoding='utf-8')
            hoja = libro.add_sheet('Historial')
            
            estilo_titulo = xlwt.easyxf('font: bold on; pattern: pattern solid, fore_colour gray25')
            
            # Encabezados según tipo
            if tipo == 'rechazados':
                headers = ['Secuencia', 'Fecha', 'Producto', 'Formato', 'Empaque', 
                           'Calidad', 'Tono', 'Calibre', 'Numero Cajas', 'Metros Totales',
                           'Seleccionadora', 'Turno', 'Empaletador', 'Supervisor', 'Observaciones',
                           'Estado', 'Validado Por', 'Fecha Validacion', 'Motivo Rechazo']
            elif tipo == 'pendientes':
                headers = ['Secuencia', 'Fecha', 'Producto', 'Formato', 'Empaque', 
                           'Calidad', 'Tono', 'Calibre', 'Numero Cajas', 'Metros Totales',
                           'Seleccionadora', 'Turno', 'Empaletador', 'Supervisor', 'Observaciones',
                           'Estado']
            else:
                headers = ['Secuencia', 'Fecha', 'Producto', 'Formato', 'Empaque', 
                           'Calidad', 'Tono', 'Calibre', 'Numero Cajas', 'Metros Totales',
                           'Seleccionadora', 'Turno', 'Empaletador', 'Supervisor', 'Observaciones',
                           'Estado', 'Validado Por', 'Fecha Validacion']
            
            for col, header in enumerate(headers):
                hoja.write(0, col, header, estilo_titulo)
                hoja.col(col).width = 4000
            
            for i, row in enumerate(datos, start=1):
                for col, valor in enumerate(row):
                    hoja.write(i, col, str(valor) if valor else "")
            
            libro.save(ruta)
            self.label_estado.config(text="Reporte guardado: {}".format(ruta), fg='green')
            messagebox.showinfo("Exito", "Reporte generado exitosamente")
            
            # Preguntar si desea abrir el archivo
            if messagebox.askyesno("Abrir", "¿Desea abrir el reporte?"):
                os.startfile(ruta)
            
        except Exception as e:
            messagebox.showerror("Error", str(e))


    def _corregir_etiqueta(self):
        """Permite corregir una etiqueta existente manteniendo el número de secuencia"""
        
        # Solicitar número de secuencia
        secuencia = simpledialog.askinteger("Corregir Etiqueta", 
                                            "Número de secuencia a corregir:",
                                            parent=self.root, minvalue=1)
        if not secuencia:
            return
        
        # Obtener los datos actuales
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        cursor.execute("""
            SELECT numero_secuencia, fecha, producto, formato, empaque, calidad, tono,
                calibre, num_cajas, metros_totales, seleccionadora, turno,
                empaletador, supervisor, observaciones, pdf_path
            FROM historial 
            WHERE numero_secuencia = ?
        """, (secuencia,))
        registro = cursor.fetchone()
        conn.close()
        
        if not registro:
            messagebox.showerror("Error", "No existe ninguna etiqueta con ese número")
            return
        
        # Actualizar el Excel (reportes)
        try:
            self._actualizar_excel_local()
        except Exception as ex:
            print("Error actualizando Excel:", ex)

        # Preguntar si desea abrir la etiqueta corregida
        if messagebox.askyesno("Abrir", "¿Desea abrir la etiqueta corregida?"):
            os.startfile(pdf_path)

        # Mostrar ventana de edición
        self._ventana_edicion(registro)



    def _actualizar_excel_local(self):
        """Regenera el Excel local (acumulado) con los datos del servidor"""
        try:
            from modules.report_generator import ReportGenerator
            # Necesitamos configurar las rutas para ReportGenerator
            # Como este script es independiente, podemos hacer una versión simple aquí
            import xlwt
            conn = sqlite3.connect(DB_PATH)
            cursor = conn.cursor()
            cursor.execute("""
                SELECT numero_secuencia, fecha, producto, formato, empaque, calidad, tono,
                    calibre, num_cajas, metros_totales, seleccionadora, turno,
                    empaletador, supervisor, observaciones, estado, validado_por, fecha_validacion
                FROM historial ORDER BY fecha DESC
            """)
            datos = cursor.fetchall()
            conn.close()
            if datos:
                excel_path = os.path.join(os.path.dirname(DB_PATH), "reportes", "excel", "historial_acumulado.xls")
                os.makedirs(os.path.dirname(excel_path), exist_ok=True)
                libro = xlwt.Workbook(encoding='utf-8')
                hoja = libro.add_sheet('Historial')
                estilo_titulo = xlwt.easyxf('font: bold on; pattern: pattern solid, fore_colour gray25')
                headers = ['Secuencia', 'Fecha', 'Producto', 'Formato', 'Empaque', 'Calidad', 'Tono',
                        'Calibre', 'Numero Cajas', 'Metros Totales', 'Seleccionadora', 'Turno',
                        'Empaletador', 'Supervisor', 'Observaciones', 'Estado', 'Validado Por', 'Fecha Validacion']
                for col, header in enumerate(headers):
                    hoja.write(0, col, header, estilo_titulo)
                    hoja.col(col).width = 4000
                for i, row in enumerate(datos, start=1):
                    for col, valor in enumerate(row):
                        hoja.write(i, col, str(valor) if valor else "")
                libro.save(excel_path)
        except Exception as e:
            print("Error actualizando Excel local:", e)

    def _ventana_edicion(self, registro):
        """Ventana para modificar los datos de una etiqueta existente"""
        import win32com.client
        import pythoncom
        import shutil
        
        ventana = tk.Toplevel(self.root)
        ventana.title("Corregir Etiqueta - Secuencia {}".format(registro[0]))
        ventana.geometry("600x700")
        ventana.configure(bg='#e8f0f8')
        
        # Variables para los campos
        producto_var = tk.StringVar(value=registro[2])
        formato_var = tk.StringVar(value=registro[3])
        empaque_var = tk.StringVar(value=registro[4])
        calidad_var = tk.StringVar(value=registro[5])
        tono_var = tk.IntVar(value=registro[6])
        calibre_var = tk.StringVar(value=registro[7])
        num_cajas_var = tk.IntVar(value=registro[8])
        seleccionadora_var = tk.StringVar(value=registro[10] if registro[10] else "15")
        turno_var = tk.StringVar(value=registro[11] if registro[11] else "")
        empaletador_var = tk.StringVar(value=registro[12] if registro[12] else "")
        supervisor_var = tk.StringVar(value=registro[13] if registro[13] else "")
        observaciones_var = tk.StringVar(value=registro[14] if registro[14] else "")
        
        # Frame para el formulario
        frame = tk.Frame(ventana, bg='white', bd=2, relief=tk.GROOVE)
        frame.pack(fill='both', expand=True, padx=20, pady=10)
        
        row = 0
        tk.Label(frame, text="Número de secuencia (fijo):", font=("Arial", 10, "bold"), bg='white').grid(row=row, column=0, padx=10, pady=5, sticky='w')
        tk.Label(frame, text=str(registro[0]), font=("Arial", 10), bg='white', fg='blue').grid(row=row, column=1, padx=10, pady=5, sticky='w')
        row += 1
        
        tk.Label(frame, text="Producto:", font=("Arial", 10, "bold"), bg='white').grid(row=row, column=0, padx=10, pady=5, sticky='w')
        producto_entry = ttk.Combobox(frame, textvariable=producto_var, values=self._obtener_productos(), width=40, state='readonly')
        producto_entry.grid(row=row, column=1, padx=10, pady=5, sticky='w')
        row += 1
        
        tk.Label(frame, text="Formato:", font=("Arial", 10, "bold"), bg='white').grid(row=row, column=0, padx=10, pady=5, sticky='w')
        formato_entry = ttk.Combobox(frame, textvariable=formato_var, values=['20X20','27X36','36X36','36X48','36X72','48X48'], width=10, state='readonly')
        formato_entry.grid(row=row, column=1, padx=10, pady=5, sticky='w')
        row += 1
        
        tk.Label(frame, text="Empaque:", font=("Arial", 10, "bold"), bg='white').grid(row=row, column=0, padx=10, pady=5, sticky='w')
        empaque_entry = ttk.Combobox(frame, textvariable=empaque_var, values=self._obtener_empaques(), width=10, state='readonly')
        empaque_entry.grid(row=row, column=1, padx=10, pady=5, sticky='w')
        row += 1
        
        tk.Label(frame, text="Calidad:", font=("Arial", 10, "bold"), bg='white').grid(row=row, column=0, padx=10, pady=5, sticky='w')
        calidad_combo = ttk.Combobox(frame, textvariable=calidad_var, values=['A','B','C','D'], width=5, state='readonly')
        calidad_combo.grid(row=row, column=1, padx=10, pady=5, sticky='w')
        row += 1
        
        tk.Label(frame, text="Tono:", font=("Arial", 10, "bold"), bg='white').grid(row=row, column=0, padx=10, pady=5, sticky='w')
        tono_spin = tk.Spinbox(frame, from_=0, to=100, increment=5, textvariable=tono_var, width=10)
        tono_spin.grid(row=row, column=1, padx=10, pady=5, sticky='w')
        row += 1
        
        tk.Label(frame, text="Calibre:", font=("Arial", 10, "bold"), bg='white').grid(row=row, column=0, padx=10, pady=5, sticky='w')
        calibre_entry = tk.Entry(frame, textvariable=calibre_var, width=10)
        calibre_entry.grid(row=row, column=1, padx=10, pady=5, sticky='w')
        row += 1
        
        tk.Label(frame, text="Número de cajas:", font=("Arial", 10, "bold"), bg='white').grid(row=row, column=0, padx=10, pady=5, sticky='w')
        cajas_spin = tk.Spinbox(frame, from_=1, to=500, textvariable=num_cajas_var, width=10)
        cajas_spin.grid(row=row, column=1, padx=10, pady=5, sticky='w')
        row += 1
        
        # Separador
        tk.Label(frame, text="Campos opcionales", font=("Arial", 9, "bold"), bg='white', fg='gray').grid(row=row, column=0, columnspan=2, pady=10, sticky='w')
        row += 1
        
        tk.Label(frame, text="Seleccionadora:", font=("Arial", 9), bg='white').grid(row=row, column=0, padx=10, pady=3, sticky='w')
        selec_entry = tk.Entry(frame, textvariable=seleccionadora_var, width=20)
        selec_entry.grid(row=row, column=1, padx=10, pady=3, sticky='w')
        row += 1
        
        tk.Label(frame, text="Turno:", font=("Arial", 9), bg='white').grid(row=row, column=0, padx=10, pady=3, sticky='w')
        turno_entry = tk.Entry(frame, textvariable=turno_var, width=30)
        turno_entry.grid(row=row, column=1, padx=10, pady=3, sticky='w')
        row += 1
        
        tk.Label(frame, text="Empaletador:", font=("Arial", 9), bg='white').grid(row=row, column=0, padx=10, pady=3, sticky='w')
        emp_entry = tk.Entry(frame, textvariable=empaletador_var, width=30)
        emp_entry.grid(row=row, column=1, padx=10, pady=3, sticky='w')
        row += 1
        
        tk.Label(frame, text="Supervisor:", font=("Arial", 9), bg='white').grid(row=row, column=0, padx=10, pady=3, sticky='w')
        sup_entry = tk.Entry(frame, textvariable=supervisor_var, width=30)
        sup_entry.grid(row=row, column=1, padx=10, pady=3, sticky='w')
        row += 1
        
        tk.Label(frame, text="Observaciones:", font=("Arial", 9), bg='white').grid(row=row, column=0, padx=10, pady=3, sticky='w')
        obs_entry = tk.Entry(frame, textvariable=observaciones_var, width=40)
        obs_entry.grid(row=row, column=1, padx=10, pady=3, sticky='w')
        row += 1
        
        # Botones
        frame_botones = tk.Frame(ventana, bg='#e8f0f8')
        frame_botones.pack(pady=15)
        
        def guardar():
            try:
                # Calcular metros totales (necesitamos la información del empaque)
                conn = sqlite3.connect(DB_PATH)
                cursor = conn.cursor()
                cursor.execute("SELECT mtx_caja, metros_x_pal, cajas_por_paleta FROM empaques WHERE codigo = ?", (empaque_var.get(),))
                emp_info = cursor.fetchone()
                conn.close()
                
                if not emp_info:
                    metros_totales = 0
                else:
                    mtx_caja, metros_x_pal, cajas_por_paleta = emp_info
                    num_cajas = num_cajas_var.get()
                    paletas = num_cajas // cajas_por_paleta
                    cajas_sueltas = num_cajas % cajas_por_paleta
                    metros_totales = (paletas * metros_x_pal) + (cajas_sueltas * mtx_caja)
                
                # Generar nuevo PDF con los mismos datos pero el mismo número de secuencia
                pdf_path = self._regenerar_pdf_con_misma_secuencia(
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
                    pdf_original=registro[15]  # ruta del PDF original
                )
                
                if not pdf_path:
                    raise Exception("No se pudo regenerar el PDF")
                
                # Actualizar la base de datos del servidor
                conn = sqlite3.connect(DB_PATH)
                cursor = conn.cursor()
                cursor.execute("""
                    UPDATE historial SET
                        producto = ?, formato = ?, empaque = ?, calidad = ?, tono = ?,
                        calibre = ?, num_cajas = ?, metros_totales = ?, seleccionadora = ?,
                        turno = ?, empaletador = ?, supervisor = ?, observaciones = ?,
                        pdf_path = ?, fecha_validacion = ?
                    WHERE numero_secuencia = ?
                """, (
                    producto_var.get(), formato_var.get(), empaque_var.get(),
                    calidad_var.get(), tono_var.get(), calibre_var.get().upper(),
                    num_cajas_var.get(), metros_totales, seleccionadora_var.get(),
                    turno_var.get(), empaletador_var.get(), supervisor_var.get(),
                    observaciones_var.get(), pdf_path,
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    registro[0]
                ))
                conn.commit()
                conn.close()
                
                messagebox.showinfo("Éxito", "Etiqueta corregida y PDF regenerado.\nNúmero de secuencia: {}".format(registro[0]))
                ventana.destroy()
                self._cargar_pendientes()  # refrescar lista
                
            except Exception as e:
                messagebox.showerror("Error", str(e))
        
        btn_guardar = tk.Button(frame_botones, text="Guardar y Regenerar", command=guardar,
                                bg='#2ecc71', fg='white', font=("Arial", 11, "bold"), padx=20)
        btn_guardar.pack(side=tk.LEFT, padx=10)
        
        btn_cancelar = tk.Button(frame_botones, text="Cancelar", command=ventana.destroy,
                                bg='#95a5a6', fg='white', font=("Arial", 11, "bold"), padx=20)
        btn_cancelar.pack(side=tk.LEFT, padx=10)

    def _regenerar_pdf_con_misma_secuencia(self, secuencia, producto, formato, empaque, calidad, tono, calibre, num_cajas, seleccionadora, turno, empaletador, supervisor, observaciones, pdf_original):
        import shutil
        import pythoncom
        import win32com.client
        from datetime import datetime
        import os
        
        base_dir = os.path.dirname(os.path.abspath(__file__))
        PLANTILLA_WORD = os.path.join(base_dir, "plantilla_etiqueta.docx")
        if not os.path.exists(PLANTILLA_WORD):
            alt = r"C:\Balgres_Etiquetas\plantilla_etiqueta.docx"
            if os.path.exists(alt):
                PLANTILLA_WORD = alt
            else:
                raise Exception("Plantilla no encontrada en: {}".format(PLANTILLA_WORD))
        
        temp_dir = os.path.join(base_dir, "temp_admin")
        os.makedirs(temp_dir, exist_ok=True)
        temp_docx = os.path.join(temp_dir, "temp_correccion.docx")
        shutil.copy2(PLANTILLA_WORD, temp_docx)
        
        fecha_actual = datetime.now().strftime("%d/%m/%Y")
        codigo_barras = "*{}{}{}{}*".format(producto[:4].upper(), calidad.upper(), str(tono).zfill(2), calibre.upper())
        codigo_barras = codigo_barras.replace(" ", "").replace("_", "")
        
        valores = {
            'producto_1': producto, 'producto_2': producto,
            'formato_1': formato, 'formato_2': formato,
            'empaque_1': empaque, 'empaque_2': empaque,
            'calidad_1': calidad, 'calidad_2': calidad,
            'tono_1': str(tono), 'tono_2': str(tono),
            'calibre_1': calibre, 'calibre_2': calibre,
            'num_cajas_1': str(num_cajas), 'num_cajas_2': str(num_cajas),
            'fecha_1': fecha_actual, 'fecha_2': fecha_actual,
            'seleccionadora_1': seleccionadora, 'seleccionadora_2': seleccionadora,
            'turno_1': turno, 'turno_2': turno,
            'empaletador_1': empaletador, 'empaletador_2': empaletador,
            'supervisor_1': supervisor, 'supervisor_2': supervisor,
            'observaciones_1': observaciones, 'observaciones_2': observaciones,
            'codigo_1': codigo_barras, 'codigo_2': codigo_barras,
            'secuencia_1': str(secuencia), 'secuencia_2': str(secuencia)
        }
        
        pdf_path = None
        try:
            pythoncom.CoInitialize()
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            doc = word.Documents.Open(temp_docx)
            
            # Desproteger
            try:
                doc.Unprotect()
            except:
                pass
            
            # Llenar controles
            for control in doc.ContentControls:
                titulo = control.Title
                if titulo and titulo in valores:
                    control.LockContentControl = False
                    control.LockContents = False
                    control.Range.Text = valores[titulo]
            
            # Generar nombre de PDF
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S_%f')[:-3]
            nombre_limpio = producto.replace(" ", "_").replace("-", "_").replace("/", "_")
            pdf_filename = "{:04d}_{}_{}_{}_{}_{}_{}_{}.pdf".format(
                secuencia, nombre_limpio[:20], formato, calidad, str(tono), calibre, str(num_cajas), timestamp
            )
            pdf_dir = os.path.join(base_dir, "reportes", "pdf")
            os.makedirs(pdf_dir, exist_ok=True)
            pdf_path = os.path.join(pdf_dir, pdf_filename)
            
            # Guardar como PDF usando ExportAsFixedFormat (más robusto)
            doc.ExportAsFixedFormat(pdf_path, 17)  # 17 = wdFormatPDF
            print("PDF guardado:", pdf_path)
            
            doc.Close()
            word.Quit()
            
            # Mover PDF antiguo si existe
            if pdf_original and os.path.exists(pdf_original):
                corregidos_dir = os.path.join(pdf_dir, "corregidos")
                os.makedirs(corregidos_dir, exist_ok=True)
                nombre_antiguo = os.path.basename(pdf_original)
                timestamp_ant = datetime.now().strftime('%Y%m%d_%H%M%S')
                shutil.move(pdf_original, os.path.join(corregidos_dir, "{}.antiguo_{}".format(nombre_antiguo, timestamp_ant)))
            
        except Exception as e:
            raise Exception("Error regenerando PDF: {}".format(e))
        finally:
            try:
                doc.Close()
            except:
                pass
            try:
                word.Quit()
            except:
                pass
            pythoncom.CoUninitialize()
            if os.path.exists(temp_docx):
                os.remove(temp_docx)
        
        return pdf_path
    def _obtener_productos(self):
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        cursor.execute("SELECT nombre FROM productos ORDER BY nombre")
        productos = [row[0] for row in cursor.fetchall()]
        conn.close()
        return productos

    def _obtener_empaques(self):
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        cursor.execute("SELECT codigo FROM empaques ORDER BY codigo")
        empaques = [row[0] for row in cursor.fetchall()]
        conn.close()
        return empaques

if __name__ == "__main__":
    root = tk.Tk()
    app = AdminApp(root)
    root.mainloop()