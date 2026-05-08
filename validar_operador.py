"""
SISTEMA DE ADMINISTRACIÓN BALGRES - VERSIÓN OPERADOR
Solo consulta la base de datos del servidor, sin opción de corregir etiquetas.
"""

import tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog
import sqlite3
from datetime import datetime
import os
import sys
import xlwt
import shutil
# win32com y pythoncom no son necesarios en esta versión porque no se regeneran PDFs
# pero los dejamos comentados para evitar importaciones innecesarias
# import win32com.client
# import pythoncom

# ==================== CONFIGURACION ====================
SERVER_BASE = r"\\192.0.0.3\Sistemas\SeleccionEtiquetas"
DB_PATH = os.path.join(SERVER_BASE, "produccion_balgres.db")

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
        self.root.title("Balgres - Administracion ")
        self.root.geometry("1200x750")
        self.root.configure(bg='#e8f0f8')
        
        self._crear_interfaz()
        self._cargar_pendientes()
    
    def _crear_interfaz(self):
        # Titulo
        titulo = tk.Label(self.root, text="BALGRES - ADMINISTRACION ", 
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

if __name__ == "__main__":
    root = tk.Tk()
    app = AdminApp(root)
    root.mainloop()