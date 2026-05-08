"""
Módulo de interfaz gráfica (Tkinter)
Los datos se cargan desde la base de datos del servidor
"""

import tkinter as tk
from tkinter import ttk, messagebox
import os
import sys
import time
import sqlite3
import shutil
import subprocess
import threading
from datetime import datetime
from .config import Config
from .database import Database
from .models import EtiquetaData
from .word_generator import WordGenerator
from .report_generator import ReportGenerator

class BalgresApp:
    """Aplicación principal de etiquetas"""
    
    def __init__(self, root):
        self.root = root
        self.db = Database()
        self.word_gen = WordGenerator()
        
        self.root.title("Balgres - Sistema de Etiquetas")
        self.root.geometry("900x850")
        self.root.configure(bg='#e8f0f8')
        self.root.protocol("WM_DELETE_WINDOW", lambda: None)
        self.root.bind('<Control-Alt-Shift-F12>', lambda e: self._cierre_administrador())

        self._crear_interfaz()
        self._cargar_datos()
        self._imprimiendo = False
        
        # Iniciar sincronizacion automatica en segundo plano
        self._iniciar_sincronizador()
        self._print_lock = threading.Lock()
        self.sumatra_path = self._get_sumatra_path()
        # Iniciar limpieza automática silenciosa (sin mostrar nada al usuario)
        from .limpieza_automatica import LimpiezaAutomatica
        self.limpieza = LimpiezaAutomatica()

        try:
            ultima_limpieza_file = os.path.join(Config.DATA_DIR, "ultima_limpieza.txt")
            hoy = datetime.now().strftime('%Y-%m-%d')
            if not os.path.exists(ultima_limpieza_file) or open(ultima_limpieza_file).read().strip() != hoy:
                # Limpiar carpeta temporal
                temp_dir = Config.TEMP_DIR
                if os.path.exists(temp_dir):
                    shutil.rmtree(temp_dir, ignore_errors=True)
                    os.makedirs(temp_dir, exist_ok=True)
                # Guardar fecha de última limpieza
                with open(ultima_limpieza_file, 'w') as f:
                    f.write(hoy)
        except:
            pass
    def _cierre_administrador(self):
        """Cierra el programa con confirmación (solo para administradores)"""
        from tkinter import messagebox
        resultado = messagebox.askyesno("Cierre de emergencia", 
                                        "¿Está seguro que desea cerrar el programa?\n"
                                        "Esta acción requiere autorización del administrador.")
        if resultado:
            self.root.destroy()
    def _crear_interfaz(self):
        """Crea todos los elementos de la interfaz"""
        # Título
        titulo = tk.Label(
            self.root,
            text="BALGRES - SISTEMA DE ETIQUETAS",
            font=("Arial", 16, "bold"),
            bg='#e8f0f8'
        )
        titulo.pack(pady=15)
        # Frame superior con información de secuencia y metraje
        frame_info_sup = tk.Frame(self.root, bg='#e8f0f8')
        frame_info_sup.pack(pady=5, fill='x')

        # Próxima secuencia
        self.label_proxima_secuencia = tk.Label(frame_info_sup, text="Próxima secuencia: --", 
                                                font=("Arial", 14, "bold"), bg='#e8f0f8', fg='#2c3e50')
        self.label_proxima_secuencia.pack(side=tk.LEFT, padx=20)

        # Metraje calculado (ya lo tienes, pero lo moveremos aquí)
        self.label_metraje = tk.Label(frame_info_sup, text="", font=("Arial", 12, "bold"), bg='#e8f0f8', fg='blue')
        self.label_metraje.pack(side=tk.RIGHT, padx=20)
        # Frame principal
        frame = tk.Frame(self.root, bg='white', bd=2, relief=tk.GROOVE)
        frame.pack(padx=30, pady=10, fill='both', expand=True)
        
        self._crear_campos_formulario(frame)

        # Frame de botones
        frame_botones = tk.Frame(self.root, bg='#e8f0f8')
        frame_botones.pack(pady=20)
        
        self.btn_generar = tk.Button(
            frame_botones,
            text="GENERAR ETIQUETA",
            command=self._generar,
            bg='#2ecc71',
            fg='white',
            font=("Arial", 18, "bold"),
            padx=30,
            pady=10
        )
        self.btn_generar.pack(side=tk.LEFT, padx=10)
        
        self.btn_historial = tk.Button(
            frame_botones,
            text="VER HISTORIAL",
            command=self._ver_historial,
            bg='#3498db',
            fg='white',
            font=("Arial", 10),
            padx=15,
            pady=10
        )
        self.btn_historial.pack(side=tk.LEFT, padx=10)
        
        self.btn_mantenimiento = tk.Button(
            frame_botones,
            text="MANTENIMIENTO",
            command=self._abrir_mantenimiento,
            bg='#e67e22',
            fg='white',
            font=("Arial", 10),
            padx=15,
            pady=10
        )
        self.btn_mantenimiento.pack(side=tk.LEFT, padx=10)
        
        # ========== BOTON REINICIAR SECUENCIA ==========
        self.btn_reiniciar = tk.Button(
            frame_botones,
            text="REINICIAR SECUENCIA",
            command=self._reiniciar_secuencia,
            bg='#e74c3c',
            fg='white',
            font=("Arial", 10),
            padx=15,
            pady=10
        )
        self.btn_reiniciar.pack(side=tk.LEFT, padx=10)
        
        # Estado
        self.label_estado = tk.Label(
            self.root,
            text="Listo",
            font=("Arial", 10),
            bg='#e8f0f8',
            fg='green'
        )
        self.label_estado.pack(pady=10)
        
        



    def _crear_campos_formulario(self, frame):
        """Crea los campos de entrada del formulario"""
        row = 0
        
        # Producto
        tk.Label(frame, text="PRODUCTO:", font=("Arial", 12, "bold"), bg='white')\
            .grid(row=row, column=0, padx=15, pady=10, sticky='w')
        self.producto_var = tk.StringVar()
        self.producto_combo = ttk.Combobox(
            frame,
            textvariable=self.producto_var,
            width=45,                    # Más ancho
            font=("Arial", 13),          # Fuente más grande
            state='readonly',
            height=20                    # Altura de la lista desplegable
        )
        self.producto_combo.grid(row=row, column=1, padx=15, pady=10)
        row += 1



        # Formato
        tk.Label(frame, text="FORMATO:", font=("Arial", 12, "bold"), bg='white')\
            .grid(row=row, column=0, padx=15, pady=10, sticky='w')
        self.formato_var = tk.StringVar()
        self.formato_combo = ttk.Combobox(
            frame,
            textvariable=self.formato_var,
            width=25,                    # Más ancho
            font=("Arial", 13),          # Fuente más grande
            state='readonly',
            height=10
        )
        self.formato_combo.grid(row=row, column=1, padx=15, pady=10, sticky='w')
        row += 1

        # Empaque
        tk.Label(frame, text="EMPAQUE:", font=("Arial", 12, "bold"), bg='white')\
            .grid(row=row, column=0, padx=15, pady=10, sticky='w')
        self.empaque_var = tk.StringVar()
        self.empaque_combo = ttk.Combobox(
            frame,
            textvariable=self.empaque_var,
            width=25,                    # Más ancho
            font=("Arial", 13),          # Fuente más grande
            state='readonly',
            height=15
        )
        self.empaque_combo.grid(row=row, column=1, padx=15, pady=10, sticky='w')
        self.empaque_combo.bind('<<ComboboxSelected>>', self._actualizar_metraje)
        row += 1
        
        # Calidad (Radio buttons más grandes)
        tk.Label(frame, text="CALIDAD:", font=("Arial", 12, "bold"), bg='white')\
            .grid(row=row, column=0, padx=15, pady=10, sticky='w')

        self.calidad_var = tk.StringVar(value="A")
        frame_calidad = tk.Frame(frame, bg='white')
        frame_calidad.grid(row=row, column=1, padx=15, pady=10, sticky='w')

        # Radio buttons más grandes
        self.calidad_a = tk.Radiobutton(frame_calidad, text="A", variable=self.calidad_var, value="A", 
                                        bg='white', font=("Arial", 13, "bold"),
                                        padx=10, pady=5,
                                        command=self._actualizar_tono_por_calidad)
        self.calidad_a.pack(side=tk.LEFT, padx=8)

        self.calidad_b = tk.Radiobutton(frame_calidad, text="B", variable=self.calidad_var, value="B", 
                                        bg='white', font=("Arial", 13, "bold"),
                                        padx=10, pady=5,
                                        command=self._actualizar_tono_por_calidad)
        self.calidad_b.pack(side=tk.LEFT, padx=8)

        self.calidad_c = tk.Radiobutton(frame_calidad, text="C", variable=self.calidad_var, value="C", 
                                        bg='white', font=("Arial", 13, "bold"),
                                        padx=10, pady=5,
                                        command=self._actualizar_tono_por_calidad)
        self.calidad_c.pack(side=tk.LEFT, padx=8)

        self.calidad_d = tk.Radiobutton(frame_calidad, text="D", variable=self.calidad_var, value="D", 
                                        bg='white', font=("Arial", 13, "bold"),
                                        padx=10, pady=5,
                                        command=self._actualizar_tono_por_calidad)
        self.calidad_d.pack(side=tk.LEFT, padx=8)
        row += 1

        # Tono - Spinbox con validación (múltiplos de 5)
        tk.Label(frame, text="TONO:", font=("Arial", 12, "bold"), bg='white')\
            .grid(row=row, column=0, padx=15, pady=10, sticky='w')

        def validar_tono_input(valor):
            if valor == "" or valor == "-":
                return True
            try:
                num = int(valor)
                if num % 5 == 0 and 5 <= num <= 100:
                    return True
                return False
            except:
                return False

        vcmd = (self.root.register(validar_tono_input), '%P')

        self.tono_var = tk.IntVar(value=50)
        self.tono_spin = tk.Spinbox(
            frame,
            from_=5,
            to=100,
            increment=5,
            textvariable=self.tono_var,
            width=12,
            font=("Arial", 16, "bold"),
            bg='#f0f0f0',
            relief=tk.SUNKEN,
            justify='center',
            validate='key',
            validatecommand=vcmd
        )
        self.tono_spin.grid(row=row, column=1, padx=15, pady=10, sticky='w')
        row += 1
        
        # ... resto del código (calibre, cajas, etc.)
        # Calibre - Ahora es un Entry (pueden poner cualquier letra)
        tk.Label(frame, text="CALIBRE:", font=("Arial", 11, "bold"), bg='white')\
            .grid(row=row, column=0, padx=15, pady=8, sticky='w')
        self.calibre_var = tk.StringVar()
        self.calibre_entry = tk.Entry(frame, textvariable=self.calibre_var, width=10, font=("Arial", 11))

        # Convertir a mayúsculas mientras escribe
        def convertir_mayusculas(*args):
            self.calibre_var.set(self.calibre_var.get().upper())

        self.calibre_var.trace('w', convertir_mayusculas)

        self.calibre_entry.grid(row=row, column=1, padx=15, pady=8, sticky='w')
        row += 1
        
        # Nº Cajas - Spinbox más grande
        tk.Label(frame, text="NUMERO DE CAJAS:", font=("Arial", 11, "bold"), bg='white')\
            .grid(row=row, column=0, padx=15, pady=8, sticky='w')

        self.cajas_var = tk.IntVar(value=1)
        self.cajas_spin = tk.Spinbox(
            frame,
            from_=1,
            to=500,
            textvariable=self.cajas_var,
            width=15,           # Antes 10, ahora 15
            font=("Arial", 14, "bold"),  # Fuente más grande y en negrita
            bg='#f0f0f0',
            relief=tk.SUNKEN,
            justify='center',
            command=self._actualizar_metraje
        )
        self.cajas_spin.grid(row=row, column=1, padx=15, pady=8, sticky='w')
        self.cajas_spin.bind('<KeyRelease>', self._actualizar_metraje)
        row += 1
        
        # Separador
        tk.Label(frame, text="CAMPOS OPCIONALES", font=("Arial", 10, "bold"), bg='white', fg='#555')\
            .grid(row=row, column=0, columnspan=3, pady=10, sticky='w')
        row += 1
        
        
        # Empaletador
        tk.Label(frame, text="EMPALETADOR:", font=("Arial", 10), bg='white')\
            .grid(row=row, column=0, padx=15, pady=5, sticky='w')
        self.empaletador_var = tk.StringVar()
        tk.Entry(frame, textvariable=self.empaletador_var, width=40, font=("Arial", 10))\
            .grid(row=row, column=1, padx=15, pady=5, sticky='w')
        row += 1
        
        # Supervisor
        tk.Label(frame, text="SUPERVISOR:", font=("Arial", 10), bg='white')\
            .grid(row=row, column=0, padx=15, pady=5, sticky='w')
        self.supervisor_var = tk.StringVar()
        tk.Entry(frame, textvariable=self.supervisor_var, width=40, font=("Arial", 10))\
            .grid(row=row, column=1, padx=15, pady=5, sticky='w')
        row += 1
        
        # Observaciones
        tk.Label(frame, text="OBSERVACIONES:", font=("Arial", 10), bg='white')\
            .grid(row=row, column=0, padx=15, pady=5, sticky='w')
        self.obs_var = tk.StringVar()
        tk.Entry(frame, textvariable=self.obs_var, width=40, font=("Arial", 10))\
            .grid(row=row, column=1, padx=15, pady=5, sticky='w')
        row += 1
    

    
        
    def _cargar_datos(self):
        """Carga los datos desde la base de datos y precarga la última etiqueta"""
        # Productos
        productos = self.db.get_productos()
        self.producto_combo['values'] = [p['nombre'] for p in productos]
        
        # Formatos
        self.formato_combo['values'] = self.db.get_formatos()
        
        # Empaques
        empaques = self.db.get_empaques()
        self.empaque_combo['values'] = [e['codigo'] for e in empaques]
        
        # Precargar última etiqueta generada
        ultima = self.db.obtener_ultima_etiqueta()
        
        if ultima:
            # Producto (debe existir en la lista)
            if ultima['producto'] in self.producto_combo['values']:
                self.producto_var.set(ultima['producto'])
            else:
                # Si el producto no está en la lista, seleccionar el primero
                if productos:
                    self.producto_combo.current(0)
            
            # Formato
            if ultima['formato'] in self.formato_combo['values']:
                self.formato_var.set(ultima['formato'])
            elif self.formato_combo['values']:
                self.formato_combo.current(0)
            
            # Empaque
            if ultima['empaque'] in self.empaque_combo['values']:
                self.empaque_var.set(ultima['empaque'])
            elif self.empaque_combo['values']:
                self.empaque_combo.current(0)
            
            # Calidad
            self.calidad_var.set(ultima['calidad'])
            
            # Tono
            self.tono_var.set(ultima['tono'])
            
            # Calibre (asegurar mayúsculas)
            self.calibre_var.set(ultima['calibre'].upper())
            
            # Número de cajas
            self.cajas_var.set(ultima['num_cajas'])
        else:
            # Si no hay última etiqueta, establecer valores por defecto
            if productos:
                self.producto_combo.current(0)
            if self.formato_combo['values']:
                self.formato_combo.current(0)
            if self.empaque_combo['values']:
                self.empaque_combo.current(0)
            self.calidad_var.set("A")
            self.tono_var.set(50)
            self.calibre_var.set("")
            self.cajas_var.set(1)
        
        # Actualizar estado de tono/calibre según calidad
        self._actualizar_tono_por_calidad()
        
        # Calcular metraje
        self._actualizar_metraje()
        
        # Mostrar próxima secuencia
        self._actualizar_proxima_secuencia()
        
        
    def _actualizar_tono_por_calidad(self, event=None):
        """Actualiza el tono y calibre según la calidad seleccionada"""
        calidad_nombre = self.calidad_var.get()
        
        if calidad_nombre in ['B', 'C']:
            # Calidad B o C: tono fijo en 50, calibre por defecto "-"
            self.tono_var.set(50)
            self.tono_spin.config(state='disabled')
            self.calibre_var.set("-")
            self.calibre_entry.config(state='disabled')
        else:
            # Calidad A o D: tono variable, calibre editable (mínimo 5)
            self.tono_var.set(5)  # <-- Cambiado de 0 a 5
            self.tono_spin.config(state='normal', from_=5, to=100, increment=5)
            self.calibre_var.set("")
            self.calibre_entry.config(state='normal')
    
    
    def _mostrar_ventana_generando(self, mensaje="Procesando..."):
        """Muestra una ventana modal de 'Generando...' con barra de progreso"""
        ventana = tk.Toplevel(self.root)
        ventana.title("Procesando")
        ventana.geometry("350x180")
        ventana.configure(bg='#2c3e50')
        ventana.transient(self.root)
        ventana.grab_set()
        ventana.resizable(False, False)
        
        # Centrar
        ventana.update_idletasks()
        x = (ventana.winfo_screenwidth() // 2) - (350 // 2)
        y = (ventana.winfo_screenheight() // 2) - (180 // 2)
        ventana.geometry("350x180+{}+{}".format(x, y))
        
        # Logo o título
        tk.Label(ventana, text="BALGRES", font=("Arial", 18, "bold"), 
                bg='#2c3e50', fg='white').pack(pady=(20, 5))
        tk.Label(ventana, text="Sistema de Etiquetas", font=("Arial", 10), 
                bg='#2c3e50', fg='#bdc3c7').pack(pady=(0, 15))
        
        # Mensaje de estado
        lbl_mensaje = tk.Label(ventana, text=mensaje, font=("Arial", 10), 
                            bg='#2c3e50', fg='#ecf0f1')
        lbl_mensaje.pack(pady=5)
        
        # Barra de progreso indeterminada
        progress = ttk.Progressbar(ventana, mode='indeterminate', length=250)
        progress.pack(pady=20)
        progress.start(10)
        
        return ventana, progress, lbl_mensaje


    def _actualizar_proxima_secuencia(self):
        if os.path.exists(Config.SERVER_BASE):
            try:
                import sqlite3
                conn = sqlite3.connect(Config.SERVER_DB)
                cursor = conn.cursor()
                cursor.execute("SELECT ultimo_numero FROM secuencia WHERE id = 1")
                row = cursor.fetchone()
                servidor_actual = row[0] if row else 0
                conn.close()
                proximo = servidor_actual + 1
                self.label_proxima_secuencia.config(text="Próxima secuencia: {}".format(proximo))
                return
            except Exception as e:
                print("Error consultando servidor: {}".format(e))
        # Fallback local
        ultimo = self.db.get_ultimo_numero()
        proximo = ultimo + 1
        self.label_proxima_secuencia.config(text="Próxima secuencia (local): {}".format(proximo))

        
    def _actualizar_metraje(self, event=None):
        """Actualiza la visualización del metraje calculado"""
        empaque = self.empaque_var.get()
        try:
            num_cajas = self.cajas_var.get()
        except:
            num_cajas = 1
        
        if empaque and num_cajas > 0:
            info = self.db.get_empaque_info(empaque)
            if info and 'cajas_por_paleta' in info:
                cajas_por_paleta = info['cajas_por_paleta']
                mtx_caja = info['mtx_caja']
                metros_x_pal = info['metros_x_pal']
                
                paletas = num_cajas // cajas_por_paleta
                cajas_sueltas = num_cajas % cajas_por_paleta
                total_metros = (paletas * metros_x_pal) + (cajas_sueltas * mtx_caja)
                
                if paletas > 0 and cajas_sueltas > 0:
                    texto = "{} paleta(s) + {} caja(s) = {:.2f} metros".format(paletas, cajas_sueltas, total_metros)
                elif paletas > 0:
                    texto = "{} paleta(s) = {:.2f} metros".format(paletas, total_metros)
                else:
                    texto = "{} caja(s) x {:.2f} m/caja = {:.2f} metros".format(num_cajas, mtx_caja, total_metros)
                
                self.label_metraje.config(text=texto, fg='blue')
            else:
                self.label_metraje.config(text="Empaque sin datos completos", fg='red')
        else:
            self.label_metraje.config(text="", fg='blue')


    def _preguntar_seleccionadora(self):
        """Ventana para elegir seleccionadora (15 o 16). Retorna el valor o None si cierra."""
        resultado = None
        ventana = tk.Toplevel(self.root)
        ventana.title("Seleccionadora")
        ventana.geometry("350x150")
        ventana.configure(bg='#e8f0f8')
        ventana.transient(self.root)
        ventana.grab_set()
        ventana.resizable(False, False)
        
        # Centrar
        ventana.update_idletasks()
        x = (ventana.winfo_screenwidth() // 2) - (350 // 2)
        y = (ventana.winfo_screenheight() // 2) - (150 // 2)
        ventana.geometry("350x150+{}+{}".format(x, y))
        
        tk.Label(ventana, text="Seleccione la SELECCIONADORA:", font=("Arial", 12, "bold"), bg='#e8f0f8').pack(pady=15)
        frame = tk.Frame(ventana, bg='#e8f0f8')
        frame.pack()
        
        def elegir(val):
            nonlocal resultado
            resultado = val
            ventana.destroy()
        
        btn_15 = tk.Button(frame, text="15", command=lambda: elegir("15"), width=10, bg='#3498db', fg='white', font=("Arial", 12))
        btn_15.pack(side=tk.LEFT, padx=20)
        btn_16 = tk.Button(frame, text="16", command=lambda: elegir("16"), width=10, bg='#3498db', fg='white', font=("Arial", 12))
        btn_16.pack(side=tk.LEFT, padx=20)
        
        self.root.wait_window(ventana)
        return resultado
   

    def _preguntar_turno(self):
        """Ventana para elegir turno (1 o 2). Retorna el valor o None si cierra."""
        resultado = None
        ventana = tk.Toplevel(self.root)
        ventana.title("Turno")
        ventana.geometry("350x150")
        ventana.configure(bg='#e8f0f8')
        ventana.transient(self.root)
        ventana.grab_set()
        ventana.resizable(False, False)
        
        ventana.update_idletasks()
        x = (ventana.winfo_screenwidth() // 2) - (350 // 2)
        y = (ventana.winfo_screenheight() // 2) - (150 // 2)
        ventana.geometry("350x150+{}+{}".format(x, y))
        
        tk.Label(ventana, text="Seleccione el TURNO:", font=("Arial", 12, "bold"), bg='#e8f0f8').pack(pady=15)
        frame = tk.Frame(ventana, bg='#e8f0f8')
        frame.pack()
        
        def elegir(val):
            nonlocal resultado
            resultado = val
            ventana.destroy()
        
        btn_1 = tk.Button(frame, text="Turno 1", command=lambda: elegir("1"), width=10, bg='#2ecc71', fg='white', font=("Arial", 12))
        btn_1.pack(side=tk.LEFT, padx=20)
        btn_2 = tk.Button(frame, text="Turno 2", command=lambda: elegir("2"), width=10, bg='#2ecc71', fg='white', font=("Arial", 12))
        btn_2.pack(side=tk.LEFT, padx=20)
        
        self.root.wait_window(ventana)
        return resultado
    
    def _validar_tono(self):
        """Verifica que el tono sea múltiplo de 5 y esté entre 5 y 100"""
        tono = self.tono_var.get()
        
        # Verificar si es múltiplo de 5 y está en rango
        if tono % 5 != 0:
            messagebox.showwarning("Tono inválido", 
                                "El tono debe ser múltiplo de 5.\n"
                                "Valores válidos: 5, 10, 15, 20, ..., 100.\n"
                                "Valor ingresado: {}".format(tono))
            # Redondear al múltiplo de 5 más cercano
            nuevo_tono = round(tono / 5) * 5
            if nuevo_tono < 5:
                nuevo_tono = 5
            elif nuevo_tono > 100:
                nuevo_tono = 100
            self.tono_var.set(nuevo_tono)
            messagebox.showinfo("Tono corregido", 
                            "El tono se ha corregido a: {}".format(nuevo_tono))
            return False
        elif tono < 5 or tono > 100:
            messagebox.showwarning("Tono fuera de rango", 
                                "El tono debe estar entre 5 y 100.\n"
                                "Valor ingresado: {}".format(tono))
            # Ajustar al rango
            if tono < 5:
                self.tono_var.set(5)
            else:
                self.tono_var.set(100)
            return False
        return True


    
    def _generar(self):
        """Genera la etiqueta con el flujo completo optimizado (sin bloqueos de red)"""
        
        # Validar que el tono sea múltiplo de 5 (excepto cuando es calidad B o C que es fijo)
        if self.calidad_var.get() in ['A', 'D']:
            tono = self.tono_var.get()
            if tono % 5 != 0:
                tono_redondeado = round(tono / 5) * 5
                if tono_redondeado < 5:
                    tono_redondeado = 5
                elif tono_redondeado > 100:
                    tono_redondeado = 100
                
                respuesta = messagebox.askyesno(
                    "Tono inválido",
                    "El tono {} no es válido (debe ser múltiplo de 5).\n"
                    "¿Desea usar {} en su lugar?".format(tono, tono_redondeado)
                )
                if respuesta:
                    self.tono_var.set(tono_redondeado)
                else:
                    return
        
        # Validar campos obligatorios
        if not self.producto_var.get():
            messagebox.showwarning("Datos incompletos", "Seleccione un PRODUCTO")
            return
        if not self.formato_var.get():
            messagebox.showwarning("Datos incompletos", "Seleccione un FORMATO")
            return
        if not self.empaque_var.get():
            messagebox.showwarning("Datos incompletos", "Seleccione un EMPAQUE")
            return
        if not self.calidad_var.get():
            messagebox.showwarning("Datos incompletos", "Seleccione una CALIDAD")
            return
        if not self.calibre_var.get():
            messagebox.showwarning("Datos incompletos", "Seleccione un CALIBRE")
            return
        
        # VALIDAR TONO (múltiplo de 5 entre 5 y 100)
        if not self._validar_tono():
            return
        
        # Mostrar ventana de "Generando..."
        ventana_gen, progress, lbl_mensaje = self._mostrar_ventana_generando("Iniciando...")
        self.root.update()
        
        try:
            # Seleccionadora
            lbl_mensaje.config(text="Seleccionando seleccionadora...")
            ventana_gen.update()
            selec = self._preguntar_seleccionadora()
            if selec is None:
                ventana_gen.destroy()
                return
            
            # Turno
            lbl_mensaje.config(text="Seleccionando turno...")
            ventana_gen.update()
            turno = self._preguntar_turno()
            if turno is None:
                ventana_gen.destroy()
                return
            
            # Datos del formulario
            producto = self.producto_var.get()
            formato = self.formato_var.get()
            empaque = self.empaque_var.get()
            calidad = self.calidad_var.get()
            tono = self.tono_var.get()
            calibre = self.calibre_var.get().upper()
            num_cajas = self.cajas_var.get()
            codigo_producto = self.db.get_codigo_producto(producto)   

            data = EtiquetaData(
                producto=producto,
                formato=formato,
                empaque=empaque,
                calidad=calidad,
                tono=tono,
                calibre=calibre,
                num_cajas=num_cajas,
                seleccionadora=selec,
                turno=turno,
                empaletador=self.empaletador_var.get().strip(),     # Tomar del campo
                supervisor=self.supervisor_var.get().strip(),       # Tomar del campo
                observaciones=self.obs_var.get().strip(),           # Tomar del campo
                codigo_producto=codigo_producto
            )
            
            # Calcular metros totales
            info = self.db.get_empaque_info(empaque)
            if info and 'cajas_por_paleta' in info:
                cajas_por_paleta = info['cajas_por_paleta']
                paletas = num_cajas // cajas_por_paleta
                cajas_sueltas = num_cajas % cajas_por_paleta
                metros_totales = (paletas * info['metros_x_pal']) + (cajas_sueltas * info['mtx_caja'])
            else:
                metros_totales = 0
            
            # Generar PDF
            lbl_mensaje.config(text="Generando PDF...")
            ventana_gen.update()
            
            self.label_estado.config(text="Generando etiqueta...", fg='orange')
            self.btn_generar.config(state=tk.DISABLED)
            self.root.update()
            
            from .word_generator import WordGenerator
            wg = WordGenerator()
            
            numero_secuencia = self.db.get_siguiente_numero()
            pdf_path = wg.generar_etiqueta_con_numero(data, numero_secuencia)
            if not pdf_path:
                raise Exception("No se pudo generar el PDF")
            
            # ========== OPERACIONES EN SEGUNDO PLANO (NO BLOQUEAN) ==========
            
            # 1. Copiar PDF al servidor (en segundo plano)
            if os.path.exists(Config.SERVER_BASE):
                def copiar_pdf():
                    try:
                        carpeta_anio = datetime.now().strftime('%Y')
                        carpeta_mes = datetime.now().strftime('%m')
                        server_pdf_dir = os.path.join(Config.SERVER_BASE, "reportes", "pdf", carpeta_anio, carpeta_mes)
                        os.makedirs(server_pdf_dir, exist_ok=True)
                        server_pdf_path = os.path.join(server_pdf_dir, os.path.basename(pdf_path))
                        shutil.copy2(pdf_path, server_pdf_path)
                        print("PDF copiado al servidor: {}".format(server_pdf_path))
                    except Exception as e:
                        print("No se pudo copiar PDF al servidor: {}".format(e))
                threading.Thread(target=copiar_pdf, daemon=True).start()
            
            # 2. Guardar en historial local (rápido)
            lbl_mensaje.config(text="Guardando en historial...")
            ventana_gen.update()
            self.db.guardar_historial(data, pdf_path, metros_totales, numero_secuencia)
            
            # 3. Actualizar Excel (en segundo plano)
            def actualizar_excel():
                try:
                    from .report_generator import ReportGenerator
                    rg = ReportGenerator()
                    rg.actualizar_excel()
                    print("Excel actualizado")
                except Exception as e:
                    print("Error actualizando Excel: {}".format(e))
            threading.Thread(target=actualizar_excel, daemon=True).start()
            
            # ================================================================
            
            # Actualizar próxima secuencia en interfaz
            self._actualizar_proxima_secuencia()
            
            # Cerrar ventana de generando
            ventana_gen.destroy()
            
            # Imprimir en segundo plano
            try:
                self._imprimir_pdf(pdf_path)
                print("Etiqueta enviada a impresora")
            except Exception as e:
                print("Error al imprimir: {}".format(str(e)))
            
            # Mostrar ventana de éxito
            self._mostrar_resultado_simple(data, metros_totales, numero_secuencia)
            
            self.label_estado.config(text="Etiqueta generada! Secuencia: {}".format(numero_secuencia), fg='green')
            
        except Exception as e:
            ventana_gen.destroy()
            self.label_estado.config(text="Error", fg='red')
            messagebox.showerror("Error", str(e))
            import traceback
            traceback.print_exc()
        finally:
            self.btn_generar.config(state=tk.NORMAL)


    def _ver_historial(self):
        """Abre la carpeta local de reportes (donde están PDFs y Excel)"""
        # Carpeta local de reportes
        reportes_local_dir = os.path.join(Config.BASE_DIR, "reportes")
        
        # Si no existe, crearla
        if not os.path.exists(reportes_local_dir):
            os.makedirs(reportes_local_dir)
            print("Carpeta creada: {}".format(reportes_local_dir))
        
        # Abrir la carpeta
        os.startfile(reportes_local_dir)
        print("Abriendo carpeta de reportes: {}".format(reportes_local_dir))
    
    def _abrir_mantenimiento(self):
        """Abre la ventana de mantenimiento (para administradores)"""
        from tkinter import simpledialog
        
        password = simpledialog.askstring("Acceso restringido", 
                                        "Ingrese contrasena de administrador:", 
                                        show='*')
        if password == Config.PASSWORD_MANTENIMIENTO:
            self._ventana_mantenimiento()
        elif password is not None:
            messagebox.showerror("Acceso denegado", "Contrasena incorrecta")

    def _reiniciar_secuencia(self):
        """Reinicia la secuencia numérica"""
        from tkinter import simpledialog
        
        password = simpledialog.askstring("Reiniciar Secuencia", 
                                        "Ingrese contrasena de administrador:", 
                                        show='*')
        if password:
            ok, msg = self.db.reiniciar_secuencia(password)
            if ok:
                messagebox.showinfo("Exito", msg)
            else:
                messagebox.showerror("Error", msg)
    





    def _copiar_pdf_servidor(self, pdf_path):
        """Copia el PDF al servidor en segundo plano (no bloquea)"""
        try:
            if not os.path.exists(Config.SERVER_BASE):
                return
            carpeta_anio = datetime.now().strftime('%Y')
            carpeta_mes = datetime.now().strftime('%m')
            server_pdf_dir = os.path.join(Config.SERVER_BASE, "reportes", "pdf", carpeta_anio, carpeta_mes)
            os.makedirs(server_pdf_dir, exist_ok=True)
            server_pdf_path = os.path.join(server_pdf_dir, os.path.basename(pdf_path))
            shutil.copy2(pdf_path, server_pdf_path)
            print("PDF copiado al servidor (background): {}".format(server_pdf_path))
        except Exception as e:
            print("Error copiando PDF al servidor: {}".format(e))

    def _sincronizar_servidor(self):
        """Sincroniza con el servidor en segundo plano"""
        try:
            from .database import Database
            db_temp = Database()
            db_temp.sincronizar_con_servidor()
            db_temp.close()
            print("Sincronización con servidor completada (background)")
        except Exception as e:
            print("Error en sincronización background: {}".format(e))

    def _actualizar_excel(self):
        """Actualiza Excel en segundo plano"""
        try:
            from .report_generator import ReportGenerator
            rg = ReportGenerator()
            rg.actualizar_excel()
            print("Excel actualizado (background)")
        except Exception as e:
            print("Error actualizando Excel: {}".format(e))

    def _iniciar_sincronizador(self):
        """Inicia un hilo que sincroniza cada 30 segundos"""
        import threading
        import time
        
        def sincronizar():
            while True:
                time.sleep(30)
                try:
                    # Verificar conexión al servidor
                    if os.path.exists(Config.SERVER_BASE):
                        # Crear una NUEVA instancia de Database para este hilo
                        from .database import Database
                        db_temp = Database()
                        db_temp.sincronizar_con_servidor()
                        db_temp.close()
                        print("Sincronización automática ejecutada")
                    else:
                        print("Sin conexión al servidor")
                except Exception as e:
                    print("Error en sincronización: {}".format(str(e)))
        
        thread = threading.Thread(target=sincronizar, daemon=True)
        thread.start()
        print("Sincronizador automático iniciado (cada 30 segundos)")


    def _ventana_mantenimiento(self):
        """Ventana de mantenimiento de datos maestros"""
        ventana = tk.Toplevel(self.root)
        ventana.title("Mantenimiento - Datos Maestros")
        ventana.geometry("850x700")
        
        notebook = ttk.Notebook(ventana)
        notebook.pack(fill='both', expand=True, padx=10, pady=10)
        
        # ========== PESTAÑA 1: PRODUCTOS ==========
        frame_productos = ttk.Frame(notebook)
        notebook.add(frame_productos, text="Productos")
        
        # Formulario para agregar individual
        frame_alta = tk.LabelFrame(frame_productos, text="Agregar producto individual", padx=10, pady=10)
        frame_alta.pack(fill='x', padx=10, pady=10)
        
        tk.Label(frame_alta, text="Nombre:").grid(row=0, column=0, padx=5, pady=5)
        nuevo_nombre = tk.Entry(frame_alta, width=40)
        nuevo_nombre.grid(row=0, column=1, padx=5, pady=5)
        
        tk.Label(frame_alta, text="Codigo base:").grid(row=0, column=2, padx=5, pady=5)
        nuevo_codigo_base = tk.Entry(frame_alta, width=20)
        nuevo_codigo_base.grid(row=0, column=3, padx=5, pady=5)
        
        tk.Label(frame_alta, text="Formato:").grid(row=1, column=0, padx=5, pady=5)
        nuevo_formato = ttk.Combobox(frame_alta, values=self.db.get_formatos(), width=15)
        nuevo_formato.grid(row=1, column=1, padx=5, pady=5)
        
        def agregar_producto():
            nombre = nuevo_nombre.get().strip()
            codigo_base = nuevo_codigo_base.get().strip()
            formato = nuevo_formato.get()
            if nombre and formato:
                ok, msg = self.db.agregar_producto(nombre, formato, codigo_base)
                if ok:
                    messagebox.showinfo("Exito", msg)
                    nuevo_nombre.delete(0, tk.END)
                    nuevo_codigo_base.delete(0, tk.END)
                    self._cargar_datos()
                    cargar_lista()
                else:
                    messagebox.showerror("Error", msg)
        
        tk.Button(frame_alta, text="Agregar Producto", command=agregar_producto, 
                bg='#2ecc71', fg='white').grid(row=2, column=0, columnspan=4, pady=10)
        
        # Botón eliminar producto
        frame_eliminar = tk.Frame(frame_productos)
        frame_eliminar.pack(fill='x', padx=10, pady=5)
        
        def eliminar_producto():
            seleccion = lista_productos.curselection()
            if not seleccion:
                messagebox.showwarning("Advertencia", "Seleccione un producto para eliminar")
                return
            texto = lista_productos.get(seleccion[0])
            nombre = texto.split(" - ")[0]
            if messagebox.askyesno("Confirmar", "¿Eliminar producto '{}'?".format(nombre)):
                ok, msg = self.db.eliminar_producto(nombre)
                if ok:
                    messagebox.showinfo("Exito", msg)
                    self._cargar_datos()
                    cargar_lista()
                else:
                    messagebox.showerror("Error", msg)
        
        tk.Button(frame_eliminar, text="Eliminar producto seleccionado", command=eliminar_producto,
                bg='#e74c3c', fg='white').pack()
        
        # Lista de productos
        frame_lista = tk.LabelFrame(frame_productos, text="Productos existentes", padx=10, pady=10)
        frame_lista.pack(fill='both', expand=True, padx=10, pady=10)
        
        scroll = tk.Scrollbar(frame_lista)
        scroll.pack(side=tk.RIGHT, fill=tk.Y)
        
        lista_productos = tk.Listbox(frame_lista, yscrollcommand=scroll.set, height=15)
        lista_productos.pack(fill='both', expand=True)
        scroll.config(command=lista_productos.yview)
        
        def cargar_lista():
            lista_productos.delete(0, tk.END)
            for p in self.db.get_productos():
                codigo = p.get('codigo', '')
                nombre = p['nombre']
                formato = p['formato']
                if codigo:
                    lista_productos.insert(tk.END, "{} - {} - {}".format(codigo, nombre, formato))
                else:
                    lista_productos.insert(tk.END, "{} - {}".format(nombre, formato))
        
        cargar_lista()
        
        # ========== PESTAÑA 2: IMPORTAR CSV ==========
        frame_importar = ttk.Frame(notebook)
        notebook.add(frame_importar, text="Importar CSV")
        
        frame_csv = tk.LabelFrame(frame_importar, text="Importar productos desde archivo CSV", padx=10, pady=10)
        frame_csv.pack(fill='x', padx=10, pady=10)
        
        instrucciones = """1. Crea un archivo CSV con la siguiente estructura:
        - Columna 1: Correspondencia (opcional)
        - Columna 2: DESCRIPCION (nombre del producto)
        - Columna 3: CODIGO (codigo base del producto)
        
        El formato se detecta automáticamente de la descripcion
        2. Haz clic en 'Seleccionar archivo' y luego en 'Importar'"""
        
        tk.Label(frame_csv, text=instrucciones, justify='left', font=("Arial", 9)).pack(anchor='w', pady=5)
        
        archivo_seleccionado = tk.StringVar()
        frame_archivo = tk.Frame(frame_csv)
        frame_archivo.pack(pady=10)
        
        tk.Entry(frame_archivo, textvariable=archivo_seleccionado, width=50).pack(side=tk.LEFT, padx=5)
        
        def seleccionar_archivo():
            from tkinter import filedialog
            archivo = filedialog.askopenfilename(
                title="Seleccionar archivo CSV",
                filetypes=[("Archivos CSV", "*.csv"), ("Todos los archivos", "*.*")]
            )
            if archivo:
                archivo_seleccionado.set(archivo)
        
        tk.Button(frame_archivo, text="Seleccionar archivo", command=seleccionar_archivo,
                bg='#3498db', fg='white').pack(side=tk.LEFT, padx=5)
        
        # Área de log
        frame_log = tk.LabelFrame(frame_importar, text="Resultado de importación", padx=10, pady=10)
        frame_log.pack(fill='both', expand=True, padx=10, pady=10)
        
        log_texto = tk.Text(frame_log, height=15, width=80)
        log_texto.pack(fill='both', expand=True)
        
        scroll_log = tk.Scrollbar(frame_log, command=log_texto.yview)
        scroll_log.pack(side=tk.RIGHT, fill=tk.Y)
        log_texto.config(yscrollcommand=scroll_log.set)
        
        
        def importar_csv():
            archivo = archivo_seleccionado.get()
            if not archivo:
                messagebox.showwarning("Advertencia", "Seleccione un archivo CSV primero")
                return
            
            log_texto.delete(1.0, tk.END)
            log_texto.insert(tk.END, "Iniciando importacion...\n")
            log_texto.insert(tk.END, "Archivo: {}\n".format(archivo))
            log_texto.insert(tk.END, "-" * 50 + "\n")
            
            try:
                import csv
                contador = 0
                errores = 0
                
                with open(archivo, 'r', encoding='utf-8') as f:
                    # Detectar delimitador
                    primera_linea = f.readline()
                    f.seek(0)
                    if ';' in primera_linea:
                        delimitador = ';'
                    else:
                        delimitador = ','
                    
                    reader = csv.reader(f, delimiter=delimitador)
                    cabecera = next(reader)
                    log_texto.insert(tk.END, "Cabecera: {}\n".format(cabecera))
                    
                    # ========== DETECCIÓN DE COLUMNAS (MEJORADA) ==========
                    idx_nombre = None
                    idx_codigo = None
                    
                    for i, col in enumerate(cabecera):
                        col_lower = col.lower().strip()
                        log_texto.insert(tk.END, "  Columna {}: '{}'\n".format(i, col))
                        
                        # Detectar columna de NOMBRE
                        es_nombre = False
                        if 'nombre' in col_lower:
                            es_nombre = True
                        elif 'producto' in col_lower and 'codigo' not in col_lower:
                            es_nombre = True
                        elif 'descripcion' in col_lower:
                            es_nombre = True
                        
                        if es_nombre and idx_nombre is None:
                            idx_nombre = i
                            log_texto.insert(tk.END, "    -> NOMBRE\n")
                        
                        # Detectar columna de CODIGO
                        es_codigo = False
                        if 'codigo' in col_lower:
                            es_codigo = True
                        elif 'cod' in col_lower and 'producto' not in col_lower:
                            es_codigo = True
                        
                        if es_codigo and idx_codigo is None:
                            idx_codigo = i
                            log_texto.insert(tk.END, "    -> CODIGO\n")
                    
                    # Valores por defecto
                    if idx_nombre is None:
                        idx_nombre = 0
                        log_texto.insert(tk.END, "  Usando columna 0 como NOMBRE (defecto)\n")
                    if idx_codigo is None:
                        idx_codigo = 1
                        log_texto.insert(tk.END, "  Usando columna 1 como CODIGO (defecto)\n")
                    
                    # Si son iguales, forzar
                    if idx_nombre == idx_codigo:
                        log_texto.insert(tk.END, "  ERROR: Misma columna. Forzando NOMBRE=0, CODIGO=1\n")
                        idx_nombre = 0
                        idx_codigo = 1
                    
                    log_texto.insert(tk.END, "Resultado final:\n")
                    log_texto.insert(tk.END, "  Columna NOMBRE: índice {}\n".format(idx_nombre))
                    log_texto.insert(tk.END, "  Columna CODIGO: índice {}\n".format(idx_codigo))
                    log_texto.insert(tk.END, "-" * 50 + "\n")
                    
                    # ========== PROCESAR FILAS ==========
                    for row in reader:
                        if len(row) <= max(idx_nombre, idx_codigo):
                            log_texto.insert(tk.END, "Fila ignorada (muy corta)\n")
                            continue
                        
                        nombre_completo = row[idx_nombre].strip()
                        codigo_base = row[idx_codigo].strip()
                        
                        log_texto.insert(tk.END, "Fila: '{}' | '{}'\n".format(nombre_completo, codigo_base))
                        
                        if not nombre_completo:
                            continue
                        
                        # Extraer nombre limpio (sin formato)
                        nombre_limpio = nombre_completo
                        formatos = ["48X48", "36X48", "36X36", "20X20", "36X72", "27X36"]
                        for fmt in formatos:
                            if nombre_limpio.endswith(" " + fmt):
                                nombre_limpio = nombre_limpio[:-len(fmt)-1]
                            elif nombre_limpio.startswith(fmt + " "):
                                nombre_limpio = nombre_limpio[len(fmt)+1:]
                            elif fmt in nombre_limpio:
                                nombre_limpio = nombre_limpio.replace(fmt, "").strip()
                        
                        # Detectar formato
                        formato = "48X48"
                        if "48X48" in nombre_completo:
                            formato = "48X48"
                        elif "36X48" in nombre_completo:
                            formato = "36X48"
                        elif "36X36" in nombre_completo:
                            formato = "36X36"
                        elif "27X36" in nombre_completo:
                            formato = "27X36"
                        elif "20X20" in nombre_completo:
                            formato = "20X20"
                        elif "36X72" in nombre_completo:
                            formato = "36X72"
                        
                        log_texto.insert(tk.END, "  -> Nombre: '{}', Formato: '{}', Codigo: '{}'\n".format(
                            nombre_limpio, formato, codigo_base))
                        
                        try:
                            ok, msg = self.db.agregar_producto(nombre_limpio, formato, codigo_base)
                            if ok:
                                contador += 1
                                log_texto.insert(tk.END, "     OK\n")
                            else:
                                errores += 1
                                log_texto.insert(tk.END, "     ERROR: {}\n".format(msg))
                        except Exception as e:
                            errores += 1
                            log_texto.insert(tk.END, "     EXCEPCION: {}\n".format(str(e)))
                        
                        ventana.update()
                
                log_texto.insert(tk.END, "-" * 50 + "\n")
                log_texto.insert(tk.END, "IMPORTACION FINALIZADA\n")
                log_texto.insert(tk.END, "Importados: {}\n".format(contador))
                log_texto.insert(tk.END, "Errores: {}\n".format(errores))
                
                if contador > 0:
                    messagebox.showinfo("Importacion", "Se importaron {} productos".format(contador))
                    self._cargar_datos()
                    cargar_lista()
                else:
                    messagebox.showwarning("Importacion", "No se importaron productos. Revise el archivo.")
                
            except Exception as e:
                log_texto.insert(tk.END, "ERROR FATAL: {}\n".format(str(e)))
                import traceback
                traceback.print_exc(file=log_texto)
                messagebox.showerror("Error", str(e))
                
        tk.Button(frame_csv, text="IMPORTAR PRODUCTOS", command=importar_csv,
                bg='#2ecc71', fg='white', font=("Arial", 12, "bold"), padx=20, pady=10).pack(pady=10)
        







                # ========== PESTAÑA 3: FORMATOS ==========
        frame_formatos = ttk.Frame(notebook)
        notebook.add(frame_formatos, text="Formatos")
        
        # Formulario para agregar formato
        frame_alta_fmt = tk.LabelFrame(frame_formatos, text="Agregar nuevo formato", padx=10, pady=10)
        frame_alta_fmt.pack(fill='x', padx=10, pady=10)
        
        tk.Label(frame_alta_fmt, text="Nombre del formato:").grid(row=0, column=0, padx=5, pady=5)
        nuevo_formato_nombre = tk.Entry(frame_alta_fmt, width=20)
        nuevo_formato_nombre.grid(row=0, column=1, padx=5, pady=5)
        
        def agregar_formato():
            nombre = nuevo_formato_nombre.get().strip()
            if nombre:
                ok, msg = self.db.agregar_formato(nombre)
                if ok:
                    messagebox.showinfo("Exito", msg)
                    nuevo_formato_nombre.delete(0, tk.END)
                    cargar_lista_formatos()
                    self._cargar_datos()  # Recargar combobox de formatos
                else:
                    messagebox.showerror("Error", msg)
        
        tk.Button(frame_alta_fmt, text="Agregar Formato", command=agregar_formato, 
                  bg='#2ecc71', fg='white').grid(row=1, column=0, columnspan=2, pady=10)
        
        # Botón eliminar formato
        frame_eliminar_fmt = tk.Frame(frame_formatos)
        frame_eliminar_fmt.pack(fill='x', padx=10, pady=5)
        
        def eliminar_formato():
            seleccion = lista_formatos.curselection()
            if not seleccion:
                messagebox.showwarning("Advertencia", "Seleccione un formato para eliminar")
                return
            nombre = lista_formatos.get(seleccion[0])
            if messagebox.askyesno("Confirmar", "¿Eliminar formato '{}'?".format(nombre)):
                ok, msg = self.db.eliminar_formato(nombre)
                if ok:
                    messagebox.showinfo("Exito", msg)
                    cargar_lista_formatos()
                    self._cargar_datos()
                else:
                    messagebox.showerror("Error", msg)
        
        tk.Button(frame_eliminar_fmt, text="Eliminar formato seleccionado", command=eliminar_formato,
                  bg='#e74c3c', fg='white').pack()
        
        # Lista de formatos
        frame_lista_fmt = tk.LabelFrame(frame_formatos, text="Formatos existentes", padx=10, pady=10)
        frame_lista_fmt.pack(fill='both', expand=True, padx=10, pady=10)
        
        scroll_fmt = tk.Scrollbar(frame_lista_fmt)
        scroll_fmt.pack(side=tk.RIGHT, fill=tk.Y)
        
        lista_formatos = tk.Listbox(frame_lista_fmt, yscrollcommand=scroll_fmt.set, height=15)
        lista_formatos.pack(fill='both', expand=True)
        scroll_fmt.config(command=lista_formatos.yview)
        
        def cargar_lista_formatos():
            lista_formatos.delete(0, tk.END)
            for f in self.db.get_formatos():
                lista_formatos.insert(tk.END, f)
        
        cargar_lista_formatos()

        # ========== PESTAÑA 4: EMPAQUES ==========
        frame_empaques = ttk.Frame(notebook)
        notebook.add(frame_empaques, text="Empaques")
        
        frame_alta_emp = tk.LabelFrame(frame_empaques, text="Agregar nuevo empaque", padx=10, pady=10)
        frame_alta_emp.pack(fill='x', padx=10, pady=10)
        
        tk.Label(frame_alta_emp, text="Codigo:").grid(row=0, column=0, padx=5, pady=5)
        nuevo_codigo = tk.Entry(frame_alta_emp, width=10)
        nuevo_codigo.grid(row=0, column=1, padx=5, pady=5)
        
        tk.Label(frame_alta_emp, text="Mtx caja:").grid(row=0, column=2, padx=5, pady=5)
        nuevo_mtx = tk.Entry(frame_alta_emp, width=10)
        nuevo_mtx.grid(row=0, column=3, padx=5, pady=5)
        
        tk.Label(frame_alta_emp, text="M/paleta:").grid(row=1, column=0, padx=5, pady=5)
        nuevo_mpal = tk.Entry(frame_alta_emp, width=10)
        nuevo_mpal.grid(row=1, column=1, padx=5, pady=5)
        
        tk.Label(frame_alta_emp, text="Cajas/paleta:").grid(row=1, column=2, padx=5, pady=5)
        nuevo_cajas_pal = tk.Entry(frame_alta_emp, width=10)
        nuevo_cajas_pal.grid(row=1, column=3, padx=5, pady=5)
        
        def agregar_empaque():
            try:
                codigo = nuevo_codigo.get().strip().upper()
                mtx = float(nuevo_mtx.get())
                mpal = float(nuevo_mpal.get())
                cajas_pal = int(float(nuevo_cajas_pal.get()))
                if codigo:
                    ok, msg = self.db.agregar_empaque(codigo, mtx, mpal, cajas_pal)
                    if ok:
                        messagebox.showinfo("Exito", msg)
                        # Limpiar campos
                        nuevo_codigo.delete(0, tk.END)
                        nuevo_mtx.delete(0, tk.END)
                        nuevo_mpal.delete(0, tk.END)
                        nuevo_cajas_pal.delete(0, tk.END)
                        # Recargar listas
                        cargar_lista_empaques()
                        self._recargar_empaques()  # <--- AGREGAR ESTA LÍNEA
                    else:
                        messagebox.showerror("Error", msg)
            except:
                messagebox.showerror("Error", "Verifique los valores numericos")
        
        tk.Button(frame_alta_emp, text="Agregar Empaque", command=agregar_empaque,
                bg='#2ecc71', fg='white').grid(row=2, column=0, columnspan=4, pady=10)
        
        # Botón eliminar empaque
        frame_eliminar_emp = tk.Frame(frame_empaques)
        frame_eliminar_emp.pack(fill='x', padx=10, pady=5)
        
        def eliminar_empaque():
            seleccion = lista_empaques.curselection()
            if not seleccion:
                messagebox.showwarning("Advertencia", "Seleccione un empaque para eliminar")
                return
            texto = lista_empaques.get(seleccion[0])
            codigo = texto.split(" - ")[0]
            if messagebox.askyesno("Confirmar", "¿Eliminar empaque '{}'?".format(codigo)):
                ok, msg = self.db.eliminar_empaque(codigo)
                if ok:
                    messagebox.showinfo("Exito", msg)
                    cargar_lista_empaques()
                    self._recargar_empaques() 
                else:
                    messagebox.showerror("Error", msg)
        
        tk.Button(frame_eliminar_emp, text="Eliminar empaque seleccionado", command=eliminar_empaque,
                bg='#e74c3c', fg='white').pack()
        
        frame_lista_emp = tk.LabelFrame(frame_empaques, text="Empaques existentes", padx=10, pady=10)
        frame_lista_emp.pack(fill='both', expand=True, padx=10, pady=10)
        
        scroll_emp = tk.Scrollbar(frame_lista_emp)
        scroll_emp.pack(side=tk.RIGHT, fill=tk.Y)
        
        lista_empaques = tk.Listbox(frame_lista_emp, yscrollcommand=scroll_emp.set, height=15)
        lista_empaques.pack(fill='both', expand=True)
        scroll_emp.config(command=lista_empaques.yview)
        
        def cargar_lista_empaques():
            lista_empaques.delete(0, tk.END)
            for e in self.db.get_empaques():
                lista_empaques.insert(tk.END, "{} - Mtx:{:.2f} - M/pal:{:.2f} - Cajas/paleta:{}".format(
                    e['codigo'], e['mtx_caja'], e['metros_x_pal'], e.get('cajas_por_paleta', 'N/A')))
        
        cargar_lista_empaques()
        
        # Instrucciones
        tk.Label(ventana, text="Consejo: Para importar muchos productos, usa la pestaña 'Importar CSV'",
                font=("Arial", 9), fg='gray').pack(pady=5)
        
        # ========== PESTAÑA: CONFIGURACION DE RED ==========
        frame_red = ttk.Frame(notebook)
        notebook.add(frame_red, text="Configuracion Red")

        # ========== 1. ESTADO DE CONEXION ==========
        frame_estado = tk.LabelFrame(frame_red, text="Estado de Conexion", padx=10, pady=10)
        frame_estado.pack(fill='x', padx=10, pady=10)

        def verificar_conexion():
            try:
                import socket
                socket.setdefaulttimeout(2)
                if Config.SERVER_BASE:
                    ip = Config.SERVER_BASE.split('\\')[2]
                    socket.gethostbyname(ip)
                    return True, "Conectado a {}".format(ip)
            except:
                pass
            return False, "Sin conexion al servidor"

        conectado, msg = verificar_conexion()
        color = 'green' if conectado else 'red'
        tk.Label(frame_estado, text="Estado:", font=("Arial", 10, "bold")).grid(row=0, column=0, padx=5, pady=5, sticky='w')
        tk.Label(frame_estado, text=msg, fg=color).grid(row=0, column=1, padx=5, pady=5, sticky='w')

        # ========== 2. RUTAS ACTUALES ==========
        frame_rutas = tk.LabelFrame(frame_red, text="Rutas Actuales", padx=10, pady=10)
        frame_rutas.pack(fill='x', padx=10, pady=10)

        tk.Label(frame_rutas, text="Ruta Local:", font=("Arial", 9, "bold")).grid(row=0, column=0, padx=5, pady=5, sticky='w')
        tk.Label(frame_rutas, text=Config.BASE_DIR, fg='blue').grid(row=0, column=1, padx=5, pady=5, sticky='w')

        tk.Label(frame_rutas, text="Ruta Servidor:", font=("Arial", 9, "bold")).grid(row=1, column=0, padx=5, pady=5, sticky='w')
        lbl_ruta_servidor = tk.Label(frame_rutas, text=Config.SERVER_BASE if Config.SERVER_BASE else "No configurado", fg='blue')
        lbl_ruta_servidor.grid(row=1, column=1, padx=5, pady=5, sticky='w')

        # ========== 3. CONFIGURAR SERVIDOR ==========
        frame_configurar = tk.LabelFrame(frame_red, text="Configurar Servidor", padx=10, pady=10)
        frame_configurar.pack(fill='x', padx=10, pady=10)

        tk.Label(frame_configurar, text="Ruta del Servidor:").grid(row=0, column=0, padx=5, pady=5, sticky='w')
        nueva_ruta_var = tk.StringVar(value=Config.SERVER_BASE)
        tk.Entry(frame_configurar, textvariable=nueva_ruta_var, width=50).grid(row=0, column=1, padx=5, pady=5)

        tk.Label(frame_configurar, text="Ejemplo: \\\\192.168.1.100\\CarpetaCompartida", font=("Arial", 8), fg='gray').grid(row=1, column=1, padx=5, pady=0, sticky='w')

        def probar_conexion_red():
            ruta = nueva_ruta_var.get().strip()
            if not ruta:
                messagebox.showwarning("Advertencia", "Ingrese una ruta de servidor")
                return
            if os.path.exists(ruta):
                messagebox.showinfo("Conexion OK", "La ruta del servidor es accesible")
            else:
                messagebox.showerror("Conexion Fallida", "No se puede acceder a la ruta del servidor")

        tk.Button(frame_configurar, text="Probar Conexion", command=probar_conexion_red, bg='#3498db', fg='white').grid(row=2, column=0, columnspan=2, pady=10)

        # ========== 4. SINCRONIZACION (primero para que auto_var exista) ==========
        frame_sincro = tk.LabelFrame(frame_red, text="Sincronizacion", padx=10, pady=10)
        frame_sincro.pack(fill='x', padx=10, pady=10)

        # Cargar configuración actual para auto_var
        import json
        config_local_path = os.path.join(Config.BASE_DIR, "config_red.json")
        sincronizar_auto = True
        if os.path.exists(config_local_path):
            try:
                with open(config_local_path, 'r') as f:
                    data = json.load(f)
                    sincronizar_auto = data.get('sincronizar_auto', True)
            except:
                pass

        auto_var = tk.BooleanVar(value=sincronizar_auto)
        chk_auto = tk.Checkbutton(frame_sincro, text="Sincronizar automaticamente con el servidor (cada 60 segundos)", 
                                variable=auto_var, bg='white')
        chk_auto.pack(anchor='w', pady=5)

        # Boton Sincronizar Ahora
        def sincronizar_ahora():
            try:
                self.label_estado.config(text="Sincronizando...", fg='orange')
                self.root.update()
                
                if not Config.SERVER_BASE:
                    messagebox.showwarning("Advertencia", "No hay servidor configurado.\nConfigure la ruta del servidor primero.")
                    self.label_estado.config(text="Sin servidor configurado", fg='red')
                    return
                
                if not os.path.exists(Config.SERVER_BASE):
                    messagebox.showwarning("Sin Conexion", "No hay conexion al servidor.\nVerifique la ruta y la red.")
                    self.label_estado.config(text="Sin conexion al servidor", fg='red')
                    return
                
                if not os.path.exists(Config.LOCAL_DB):
                    messagebox.showwarning("Advertencia", "No hay base de datos local para sincronizar")
                    self.label_estado.config(text="No hay datos locales", fg='red')
                    return
                
                import shutil
                os.makedirs(os.path.dirname(Config.SERVER_DB), exist_ok=True)
                shutil.copy2(Config.LOCAL_DB, Config.SERVER_DB)
                
                self.label_estado.config(text="Sincronizacion completada", fg='green')
                messagebox.showinfo("Exito", "Base de datos sincronizada con el servidor")
                
            except Exception as e:
                self.label_estado.config(text="Error de sincronizacion", fg='red')
                messagebox.showerror("Error", str(e))

        tk.Button(frame_sincro, text="Sincronizar Ahora", command=sincronizar_ahora, 
                bg='#e67e22', fg='white', padx=20, pady=5).pack(pady=10)

        # ========== 5. GUARDAR CONFIGURACION (después de auto_var) ==========
        def guardar_configuracion_red():
            nueva_ruta = nueva_ruta_var.get().strip()
            
            import json
            config_path = os.path.join(Config.BASE_DIR, "config_red.json")
            config_data = {
                'servidor_base': nueva_ruta,
                'sincronizar_auto': auto_var.get(),
                'carpeta_reportes': 'reportes',
                'carpeta_logs': 'logs',
                'carpeta_backups': 'backups'
            }
            
            try:
                with open(config_path, 'w') as f:
                    json.dump(config_data, f, indent=4)
                
                Config.SERVER_BASE = nueva_ruta
                if nueva_ruta:
                    Config.SERVER_DB = os.path.join(nueva_ruta, "produccion_balgres.db")
                    Config.SERVER_REPORTES = os.path.join(nueva_ruta, "reportes")
                    Config.SERVER_LOGS = os.path.join(nueva_ruta, "logs")
                    Config.SERVER_BACKUPS = os.path.join(nueva_ruta, "backups")
                
                Config.SINCRONIZAR_AUTO = auto_var.get()
                
                # Actualizar la etiqueta de la ruta
                lbl_ruta_servidor.config(text=nueva_ruta if nueva_ruta else "No configurado")
                
                messagebox.showinfo("Exito", "Configuracion guardada.\nLa ruta se mantendra al reiniciar.")
            except Exception as e:
                messagebox.showerror("Error", str(e))

        tk.Button(frame_configurar, text="Guardar Configuracion", command=guardar_configuracion_red, 
                bg='#2ecc71', fg='white', padx=20, pady=5).grid(row=3, column=0, columnspan=2, pady=10)

        # ========== 6. INFORMACION ==========
        frame_info = tk.LabelFrame(frame_red, text="Informacion", padx=10, pady=10)
        frame_info.pack(fill='x', padx=10, pady=10)

        info_text = """1. Configure la ruta del servidor (ej: \\\\192.168.1.100\\CarpetaCompartida)
        2. Use 'Probar Conexion' para verificar que la ruta es accesible
        3. Use 'Guardar Configuracion' para guardar la ruta
        4. Active la sincronizacion automatica si lo desea
        5. Use 'Sincronizar Ahora' para forzar una sincronizacion manual
        6. Los datos se guardan localmente y se respaldan en el servidor
        7. Si no hay conexion, el sistema trabaja en modo local"""

        tk.Label(frame_info, text=info_text, justify='left', font=("Arial", 9)).pack(anchor='w', padx=5, pady=5)
    def _recargar_empaques(self):
        """Recarga la lista de empaques en el combobox"""
        empaques = self.db.get_empaques()
        self.empaque_combo['values'] = [e['codigo'] for e in empaques]
        if self.empaque_combo['values']:
            self.empaque_combo.current(0)
        self._actualizar_metraje()


    def _recargar_productos(self):
        """Recarga la lista de productos en el combobox"""
        productos = self.db.get_productos()
        self.producto_combo['values'] = [p['nombre'] for p in productos]
        if self.producto_combo['values']:
            self.producto_combo.current(0)
    

    def _get_sumatra_path(self):
        import shutil
        # Primero en RESOURCE_DIR (si está congelado)
        if getattr(sys, 'frozen', False):
            resource_path = os.path.join(Config.RESOURCE_DIR, "SumatraPDF.exe")
            if os.path.exists(resource_path):
                return resource_path
        # Luego en BASE_DIR
        local_path = os.path.join(Config.BASE_DIR, "SumatraPDF.exe")
        if os.path.exists(local_path):
            return local_path
        # Finalmente en PATH
        return shutil.which("SumatraPDF.exe")

    def obtener_ultima_etiqueta(self):
        """Obtiene la última etiqueta generada (del servidor si está disponible, sino local)"""
        # Intentar del servidor primero si hay conexión
        if os.path.exists(Config.SERVER_BASE):
            try:
                server_conn = sqlite3.connect(Config.SERVER_DB)
                cursor = server_conn.cursor()
                cursor.execute("""
                    SELECT producto, formato, empaque, calidad, tono, calibre, num_cajas
                    FROM historial 
                    ORDER BY numero_secuencia DESC, fecha DESC LIMIT 1
                """)
                row = cursor.fetchone()
                server_conn.close()
                if row:
                    return {
                        'producto': row[0],
                        'formato': row[1],
                        'empaque': row[2],
                        'calidad': row[3],
                        'tono': row[4],
                        'calibre': row[5],
                        'num_cajas': row[6]
                    }
            except Exception as e:
                print("Error obteniendo última etiqueta del servidor: {}".format(e))
        
        # Fallback a base local
        cursor = self.conn.cursor()
        cursor.execute("""
            SELECT producto, formato, empaque, calidad, tono, calibre, num_cajas
            FROM historial 
            ORDER BY numero_secuencia DESC, fecha DESC LIMIT 1
        """)
        row = cursor.fetchone()
        if row:
            return {
                'producto': row[0],
                'formato': row[1],
                'empaque': row[2],
                'calidad': row[3],
                'tono': row[4],
                'calibre': row[5],
                'num_cajas': row[6]
            }
        return None

    def _imprimir_pdf(self, pdf_path):
        if hasattr(self, '_imprimiendo') and self._imprimiendo:
            return
        self._imprimiendo = True

        def imprimir():
            try:
                # Obtener ruta de SumatraPDF
                sumatra = os.path.join(Config.BASE_DIR, "SumatraPDF.exe")
                print("DEBUG: Sumatra esperado en:", sumatra)
                if not os.path.exists(sumatra):
                    print("ERROR: No existe SumatraPDF.exe en", sumatra)
                    return

                # Ejecutar y esperar (bloqueante pero dentro del hilo)
                cmd = [sumatra, "-print-to-default", pdf_path, "-silent"]
                print("Ejecutando subprocess.call con:", cmd)
                ret = subprocess.call(cmd, shell=False)
                if ret == 0:
                    print("Impresión enviada correctamente")
                else:
                    print("ERROR: subprocess.call devolvió", ret)
            except Exception as e:
                print("Excepción en impresión:", e)
            finally:
                self._imprimiendo = False

        threading.Thread(target=imprimir, daemon=True).start()
                    
    def _imprimir_pdf_fallback(self, pdf_path):
        """Método de respaldo usando os.startfile (puede fallar con error 1155 en XP)."""
        try:
            os.startfile(pdf_path, "print")
        except Exception as e:
            error_msg = "Error crítico al imprimir: {}".format(e)
            print(error_msg)
            from tkinter import messagebox
            messagebox.showerror("Error de Impresión", 
                                "No se pudo imprimir.\nAsegúrate de tener SumatraPDF.exe en la carpeta del programa.\nDetalles: {}".format(e))

   
    def _mostrar_resultado_simple(self, data, metros_totales, numero_secuencia):
        ventana = tk.Toplevel(self.root)
        ventana.title("Éxito")
        ventana.geometry("550x500")
        ventana.configure(bg='#e8f0f8')
        ventana.resizable(False, False)
        
        # Centrar
        ventana.update_idletasks()
        x = (ventana.winfo_screenwidth() // 2) - (550 // 2)
        y = (ventana.winfo_screenheight() // 2) - (500 // 2)
        ventana.geometry("550x500+{}+{}".format(x, y))
        
        # Mensaje principal
        tk.Label(ventana, text="✔ ETIQUETA GENERADA", font=("Arial", 18, "bold"), bg='#e8f0f8', fg='green').pack(pady=20)
        
        # Secuencia grande
        frame_sec = tk.Frame(ventana, bg='#3498db', bd=2, relief=tk.RIDGE)
        frame_sec.pack(pady=10, padx=20, fill='x')
        tk.Label(frame_sec, text="NÚMERO DE SECUENCIA", font=("Arial", 14, "bold"), bg='#3498db', fg='white').pack(pady=(10,0))
        tk.Label(frame_sec, text=str(numero_secuencia), font=("Arial", 48, "bold"), bg='#3498db', fg='yellow').pack(pady=(0,10))
        
        # Metraje
        frame_met = tk.Frame(ventana, bg='#2ecc71', bd=2, relief=tk.RIDGE)
        frame_met.pack(pady=10, padx=20, fill='x')
        tk.Label(frame_met, text="METRAJE TOTAL", font=("Arial", 14, "bold"), bg='#2ecc71', fg='white').pack(pady=(10,0))
        tk.Label(frame_met, text="{:.2f} metros".format(metros_totales), font=("Arial", 24, "bold"), bg='#2ecc71', fg='white').pack(pady=(0,10))
        def cerrar():
            ventana.destroy()
            ventana.update()
        # Detalles
        frame_info = tk.Frame(ventana, bg='white', bd=1, relief=tk.GROOVE)
        frame_info.pack(padx=20, pady=10, fill='both', expand=True)
        info_text = "Producto: {}\nFormato: {} | Empaque: {}\nCalidad: {} | Tono: {} | Calibre: {}\nCajas: {}".format(
            data.producto, data.formato, data.empaque, data.calidad, data.tono, data.calibre, data.num_cajas)
        tk.Label(frame_info, text=info_text, justify='left', font=("Arial", 11), bg='white').pack(anchor='w', padx=15, pady=15)
        
        # Botón Aceptar
        btn_aceptar = tk.Button(ventana, text="ACEPTAR", command=ventana.destroy,
                                bg='#2ecc71', fg='white', font=("Arial", 14, "bold"), padx=40, pady=10)
        btn_aceptar.pack(pady=20)
        
        ventana.transient(self.root)
        ventana.grab_set()
        # No usamos wait_window para que no bloquee, o si queremos bloquear, lo dejamos
        # Pero para que la impresión no espere, ya lanzamos impresión antes de abrir esta ventana.
        self.root.wait_window(ventana)