"""
SISTEMA BALGRES - USA WORD PARA GENERAR ETIQUETAS EXACTAS
Solo reemplaza los datos en tu plantilla Word y guarda como PDF
Etiquetas_balgres.py
"""

import tkinter as tk
from tkinter import ttk, messagebox
import sqlite3
from datetime import datetime
import os
import sys
import tempfile
import shutil

# ==================== CONFIGURACION ====================
BASE_DIR = r"C:\Balgres_Etiquetas"
CONFIG = {
    'nombre_archivo': os.path.join(BASE_DIR, 'produccion_balgres.db'),
    'plantilla_word': os.path.join(BASE_DIR, 'plantilla_etiqueta.docx'),
    'pdf_dir': os.path.join(BASE_DIR, 'etiquetas_generadas'),
}

for carpeta in [BASE_DIR, CONFIG['pdf_dir']]:
    if not os.path.exists(carpeta):
        os.makedirs(carpeta)
        print("Carpeta creada: {}".format(carpeta))

# ==================== BASE DE DATOS ====================
def inicializar_db():
    conn = sqlite3.connect(CONFIG['nombre_archivo'])
    cursor = conn.cursor()
    
    # Tabla de productos con formato y empaque
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS productos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nombre TEXT UNIQUE NOT NULL,
            formato TEXT DEFAULT '48X48',
            empaque TEXT DEFAULT 'BA'
        )
    ''')
    
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS historial (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            fecha TEXT NOT NULL,
            producto TEXT NOT NULL,
            formato TEXT NOT NULL,
            empaque TEXT NOT NULL,
            calidad TEXT NOT NULL,
            tono INTEGER NOT NULL,
            calibre TEXT NOT NULL,
            num_cajas INTEGER NOT NULL,
            seleccionadora TEXT,
            turno TEXT,
            empaletador TEXT,
            supervisor TEXT,
            observaciones TEXT,
            pdf_path TEXT
        )
    ''')
    
    cursor.execute("SELECT COUNT(*) FROM productos")
    if cursor.fetchone()[0] == 0:
        productos_ejemplo = [
            ("GENEOVA ROSA", "48X48", "WO"),
            ("GENEOVA BLANCA", "48X48", "WZ"),
            ("GRES PORCELANICO", "60X60", "BA"),
        ]
        cursor.executemany("INSERT INTO productos (nombre, formato, empaque) VALUES (?,?,?)", productos_ejemplo)
    
    conn.commit()
    conn.close()

def cargar_productos():
    conn = sqlite3.connect(CONFIG['nombre_archivo'])
    cursor = conn.cursor()
    cursor.execute("SELECT nombre FROM productos ORDER BY nombre")
    productos = [row[0] for row in cursor.fetchall()]
    conn.close()
    return productos

def cargar_formato(producto):
    conn = sqlite3.connect(CONFIG['nombre_archivo'])
    cursor = conn.cursor()
    cursor.execute("SELECT formato FROM productos WHERE nombre = ?", (producto,))
    resultado = cursor.fetchone()
    conn.close()
    return resultado[0] if resultado else "48X48"

def cargar_empaque(producto):
    conn = sqlite3.connect(CONFIG['nombre_archivo'])
    cursor = conn.cursor()
    cursor.execute("SELECT empaque FROM productos WHERE nombre = ?", (producto,))
    resultado = cursor.fetchone()
    conn.close()
    return resultado[0] if resultado else ""

def guardar_historial(producto, formato, empaque, calidad, tono, calibre, num_cajas, 
                       seleccionadora, turno, empaletador, supervisor, observaciones, pdf_path):
    conn = sqlite3.connect(CONFIG['nombre_archivo'])
    cursor = conn.cursor()
    cursor.execute('''
        INSERT INTO historial 
        (fecha, producto, formato, empaque, calidad, tono, calibre, num_cajas, 
         seleccionadora, turno, empaletador, supervisor, observaciones, pdf_path)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    ''', (
        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        producto, formato, empaque, calidad, tono, calibre, num_cajas,
        seleccionadora, turno, empaletador, supervisor, observaciones, pdf_path
    ))
    conn.commit()
    conn.close()

# ==================== USAR WORD PARA GENERAR PDF ====================
def generar_con_word(producto, formato, empaque, calidad, tono, calibre, num_cajas,
                      seleccionadora, turno, empaletador, supervisor, observaciones):
    """Usa Word para llenar controles y guardar como PDF"""
    
    import win32com.client
    import pythoncom
    
    pythoncom.CoInitialize()
    
    fecha_actual = datetime.now().strftime("%d/%m/%Y")
    
    # Valor por defecto para seleccionadora si está vacío
    if not seleccionadora:
        seleccionadora = "15"
    
    # Generar código de barras
    codigo_barras = "*{}{}{}{}*".format(
        producto[:4].upper(),
        calidad.upper(),
        str(tono).zfill(2),
        calibre.upper()
    )
    codigo_barras = codigo_barras.replace(" ", "").replace("_", "")
    print("Codigo de barras generado: {}".format(codigo_barras))
    
    # Diccionario de valores para los títulos
    valores = {
        # Etiqueta 1 (inferior)
        'producto_1': producto,
        'formato_1': formato,
        'empaque_1': empaque,
        'calidad_1': calidad,
        'tono_1': str(tono),
        'calibre_1': calibre,
        'num_cajas_1': str(num_cajas),
        'fecha_1': fecha_actual,
        'seleccionadora_1': seleccionadora,
        'turno_1': turno if turno else "_________________",
        'empaletador_1': empaletador if empaletador else "_______________",
        'supervisor_1': supervisor if supervisor else "_________________",
        'observaciones_1': observaciones if observaciones else "___________________",
        'codigo_1': codigo_barras,
        
        # Etiqueta 2 (superior)
        'producto_2': producto,
        'formato_2': formato,
        'empaque_2': empaque,
        'calidad_2': calidad,
        'tono_2': str(tono),
        'calibre_2': calibre,
        'num_cajas_2': str(num_cajas),
        'fecha_2': fecha_actual,
        'seleccionadora_2': seleccionadora,
        'turno_2': turno if turno else "_________________",
        'empaletador_2': empaletador if empaletador else "_______________",
        'supervisor_2': supervisor if supervisor else "_________________",
        'observaciones_2': observaciones if observaciones else "___________________",
        'codigo_2': codigo_barras,
    }
    
    temp_dir = r"C:\TempBalgres"
    if not os.path.exists(temp_dir):
        os.makedirs(temp_dir)
    
    temp_docx = os.path.join(temp_dir, 'temp_etiqueta.docx')
    
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    nombre_limpio = producto.replace(" ", "_").replace("-", "_")
    pdf_filename = "etiqueta_{}_{}.pdf".format(nombre_limpio, timestamp)
    pdf_path = os.path.join(CONFIG['pdf_dir'], pdf_filename)
    
    doc = None
    word = None
    
    try:
        shutil.copy2(CONFIG['plantilla_word'], temp_docx)
        print("Plantilla copiada a: {}".format(temp_docx))
        
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = False
        
        doc = word.Documents.Open(temp_docx)
        print("Documento abierto")
        
        # Desproteger
        try:
            doc.Unprotect()
            print("Documento desprotegido")
        except:
            print("Documento no protegido")
        
        # Obtener todos los controles
        controles = doc.ContentControls
        total = controles.Count
        print("Total controles encontrados: {}".format(total))
        
        # Listar para depuración
        print("\n=== CONTROLES DETECTADOS ===")
        for idx, control in enumerate(controles):
            titulo = control.Title
            print("Control {}: Titulo = '{}'".format(idx+1, titulo))
        
        # Llenar controles
        contador = 0
        for control in controles:
            titulo = control.Title
            if titulo and titulo in valores:
                try:
                    control.LockContentControl = False
                    control.LockContents = False
                    control.Range.Text = valores[titulo]
                    contador += 1
                    print("Control '{}' llenado con: {}".format(titulo, valores[titulo]))
                except Exception as e:
                    print("Error en control '{}': {}".format(titulo, str(e)))
            elif titulo:
                print("Control '{}' NO ESTA EN DICCIONARIO".format(titulo))
        
        print("Total controles llenados: {}".format(contador))
        
        # Guardar como PDF
        doc.SaveAs(pdf_path, FileFormat=17)
        print("PDF guardado en: {}".format(pdf_path))
        
        doc.Close()
        word.Quit()
        pythoncom.CoUninitialize()
        
        try:
            os.remove(temp_docx)
        except:
            pass
        
        return pdf_path
        
    except Exception as e:
        print("ERROR: {}".format(str(e)))
        try:
            if doc:
                doc.Close()
        except:
            pass
        try:
            if word:
                word.Quit()
        except:
            pass
        pythoncom.CoUninitialize()
        raise Exception("No se pudo generar la etiqueta: {}".format(str(e)))

# ==================== INTERFAZ GRAFICA ====================
class AppBalgres:
    def __init__(self, root):
        self.root = root
        self.root.title("Balgres - Sistema de Etiquetas")
        self.root.geometry("900x800")
        self.root.configure(bg='#e8f0f8')
        
        self.crear_interfaz()
    
    def crear_interfaz(self):
        titulo = tk.Label(self.root, text="BALGRES - SISTEMA DE ETIQUETAS", 
                         font=("Arial", 16, "bold"), bg='#e8f0f8')
        titulo.pack(pady=15)
        
        frame = tk.Frame(self.root, bg='white', bd=2, relief=tk.GROOVE)
        frame.pack(padx=30, pady=10, fill='both', expand=True)
        
        row = 0
        
        # Producto
        tk.Label(frame, text="PRODUCTO:", font=("Arial", 11, "bold"), bg='white').grid(row=row, column=0, padx=15, pady=8, sticky='w')
        self.producto_var = tk.StringVar()
        self.producto_combo = ttk.Combobox(frame, textvariable=self.producto_var, values=cargar_productos(), width=40, state='readonly')
        self.producto_combo.grid(row=row, column=1, padx=15, pady=8)
        self.producto_combo.bind('<<ComboboxSelected>>', self.actualizar_datos)
        row += 1
        
        # Formato
        tk.Label(frame, text="FORMATO:", font=("Arial", 11, "bold"), bg='white').grid(row=row, column=0, padx=15, pady=8, sticky='w')
        self.formato_var = tk.StringVar()
        self.formato_entry = tk.Entry(frame, textvariable=self.formato_var, width=20, font=("Arial", 11))
        self.formato_entry.grid(row=row, column=1, padx=15, pady=8, sticky='w')
        row += 1
        
        # Empaque
        tk.Label(frame, text="EMPAQUE:", font=("Arial", 11, "bold"), bg='white').grid(row=row, column=0, padx=15, pady=8, sticky='w')
        self.empaque_var = tk.StringVar()
        self.empaque_combo = ttk.Combobox(frame, textvariable=self.empaque_var, values=['BA', 'WO', 'WZ'], width=20, state='readonly')
        self.empaque_combo.grid(row=row, column=1, padx=15, pady=8, sticky='w')
        row += 1
        
        # Calidad
        tk.Label(frame, text="CALIDAD (A,B,C,D):", font=("Arial", 11, "bold"), bg='white').grid(row=row, column=0, padx=15, pady=8, sticky='w')
        self.calidad_var = tk.StringVar()
        self.calidad_combo = ttk.Combobox(frame, textvariable=self.calidad_var, values=['A', 'B', 'C', 'D'], width=10, state='readonly')
        self.calidad_combo.grid(row=row, column=1, padx=15, pady=8, sticky='w')
        row += 1
        
        # Tono
        tk.Label(frame, text="TONO (0-100, múltiplos de 5):", font=("Arial", 11, "bold"), bg='white').grid(row=row, column=0, padx=15, pady=8, sticky='w')
        self.tono_var = tk.IntVar(value=0)
        self.tono_spin = tk.Spinbox(frame, from_=0, to=100, increment=5, textvariable=self.tono_var, width=10, font=("Arial", 11))
        self.tono_spin.grid(row=row, column=1, padx=15, pady=8, sticky='w')
        row += 1
        
        # Calibre
        tk.Label(frame, text="CALIBRE (C,H,M):", font=("Arial", 11, "bold"), bg='white').grid(row=row, column=0, padx=15, pady=8, sticky='w')
        self.calibre_var = tk.StringVar()
        self.calibre_combo = ttk.Combobox(frame, textvariable=self.calibre_var, values=['C', 'H', 'M'], width=10, state='readonly')
        self.calibre_combo.grid(row=row, column=1, padx=15, pady=8, sticky='w')
        row += 1
        
        # Nº Cajas
        tk.Label(frame, text="NUMERO DE CAJAS:", font=("Arial", 11, "bold"), bg='white').grid(row=row, column=0, padx=15, pady=8, sticky='w')
        self.cajas_var = tk.IntVar(value=1)
        self.cajas_spin = tk.Spinbox(frame, from_=1, to=500, textvariable=self.cajas_var, width=10, font=("Arial", 11))
        self.cajas_spin.grid(row=row, column=1, padx=15, pady=8, sticky='w')
        row += 1
        
        # Separador
        tk.Label(frame, text="CAMPOS OPCIONALES", font=("Arial", 10, "bold"), bg='white', fg='#555').grid(row=row, column=0, columnspan=3, pady=10, sticky='w')
        row += 1
        
        # Seleccionadora (con valor por defecto 15)
        tk.Label(frame, text="SELECIONADORA:", font=("Arial", 10), bg='white').grid(row=row, column=0, padx=15, pady=5, sticky='w')
        self.seleccionadora_var = tk.StringVar(value="15")
        tk.Entry(frame, textvariable=self.seleccionadora_var, width=40, font=("Arial", 10)).grid(row=row, column=1, padx=15, pady=5, sticky='w')
        row += 1
        
        # Turno
        tk.Label(frame, text="TURNO:", font=("Arial", 10), bg='white').grid(row=row, column=0, padx=15, pady=5, sticky='w')
        self.turno_var = tk.StringVar()
        tk.Entry(frame, textvariable=self.turno_var, width=40, font=("Arial", 10)).grid(row=row, column=1, padx=15, pady=5, sticky='w')
        row += 1
        
        # Empaletador
        tk.Label(frame, text="EMPALETADOR:", font=("Arial", 10), bg='white').grid(row=row, column=0, padx=15, pady=5, sticky='w')
        self.empaletador_var = tk.StringVar()
        tk.Entry(frame, textvariable=self.empaletador_var, width=40, font=("Arial", 10)).grid(row=row, column=1, padx=15, pady=5, sticky='w')
        row += 1
        
        # Supervisor
        tk.Label(frame, text="SUPERVISOR:", font=("Arial", 10), bg='white').grid(row=row, column=0, padx=15, pady=5, sticky='w')
        self.supervisor_var = tk.StringVar()
        tk.Entry(frame, textvariable=self.supervisor_var, width=40, font=("Arial", 10)).grid(row=row, column=1, padx=15, pady=5, sticky='w')
        row += 1
        
        # Observaciones
        tk.Label(frame, text="OBSERVACIONES:", font=("Arial", 10), bg='white').grid(row=row, column=0, padx=15, pady=5, sticky='w')
        self.obs_var = tk.StringVar()
        tk.Entry(frame, textvariable=self.obs_var, width=40, font=("Arial", 10)).grid(row=row, column=1, padx=15, pady=5, sticky='w')
        row += 1
        
        # Botones
        frame_botones = tk.Frame(self.root, bg='#e8f0f8')
        frame_botones.pack(pady=20)
        
        self.btn_generar = tk.Button(frame_botones, text="GENERAR ETIQUETA", command=self.generar, 
                                    bg='#2ecc71', fg='white', font=("Arial", 14, "bold"), padx=30, pady=10)
        self.btn_generar.pack(side=tk.LEFT, padx=10)
        
        self.btn_historial = tk.Button(frame_botones, text="VER HISTORIAL", command=self.ver_historial, 
                                      bg='#3498db', fg='white', font=("Arial", 10), padx=15, pady=10)
        self.btn_historial.pack(side=tk.LEFT, padx=10)
        
        self.label_estado = tk.Label(self.root, text="Listo", font=("Arial", 10), bg='#e8f0f8', fg='green')
        self.label_estado.pack(pady=10)
        
        if cargar_productos():
            self.producto_combo.current(0)
            self.actualizar_datos()
    
    def actualizar_datos(self, event=None):
        producto = self.producto_var.get()
        if producto:
            formato = cargar_formato(producto)
            empaque = cargar_empaque(producto)
            self.formato_var.set(formato)
            self.empaque_var.set(empaque)
    
    def generar(self):
        producto = self.producto_var.get()
        formato = self.formato_var.get()
        empaque = self.empaque_var.get()
        calidad = self.calidad_var.get()
        tono = self.tono_var.get()
        calibre = self.calibre_var.get()
        num_cajas = self.cajas_var.get()
        
        if not producto or not calidad or not calibre:
            messagebox.showwarning("Datos incompletos", "Complete los campos obligatorios")
            return
        
        if not os.path.exists(CONFIG['plantilla_word']):
            messagebox.showerror("Error", "No se encuentra la plantilla Word.\n\nArchivo requerido: plantilla_etiqueta.docx")
            return
        
        self.label_estado.config(text="Generando etiqueta...", fg='orange')
        self.btn_generar.config(state=tk.DISABLED)
        self.root.update()
        
        try:
            pdf_path = generar_con_word(
                producto, formato, empaque, calidad, tono, calibre, num_cajas,
                self.seleccionadora_var.get(), self.turno_var.get(),
                self.empaletador_var.get(), self.supervisor_var.get(), self.obs_var.get()
            )
            guardar_historial(
                producto, formato, empaque, calidad, tono, calibre, num_cajas,
                self.seleccionadora_var.get(), self.turno_var.get(),
                self.empaletador_var.get(), self.supervisor_var.get(), self.obs_var.get(), pdf_path
            )
            self.label_estado.config(text="Etiqueta generada!", fg='green')
            messagebox.showinfo("Exito", "Etiqueta generada exitosamente!\n\n{}".format(pdf_path))
            
            os.startfile(pdf_path)
            
        except Exception as e:
            self.label_estado.config(text="Error", fg='red')
            messagebox.showerror("Error", str(e))
        finally:
            self.btn_generar.config(state=tk.NORMAL)
    
    def ver_historial(self):
        os.startfile(CONFIG['pdf_dir'])

if __name__ == "__main__":
    inicializar_db()
    root = tk.Tk()
    app = AppBalgres(root)
    root.mainloop()