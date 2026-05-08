# modules/splash_screen.py
import tkinter as tk

class SplashScreen:
    def __init__(self):
        self.root = tk.Tk()
        self.root.overrideredirect(True)  # Sin bordes
        self.root.attributes('-topmost', True)  # Siempre visible
        
        # Centrar la ventana
        ancho = 400
        alto = 200
        x = (self.root.winfo_screenwidth() - ancho) // 2
        y = (self.root.winfo_screenheight() - alto) // 2
        self.root.geometry("{}x{}+{}+{}".format(ancho, alto, x, y))
        
        self.root.configure(bg='#2c3e50')
        
        # Logo o título
        self.label_titulo = tk.Label(self.root, text="BALGRES", 
                                     font=("Arial", 28, "bold"), 
                                     bg='#2c3e50', fg='white')
        self.label_titulo.pack(pady=(50, 10))
        
        self.label_sub = tk.Label(self.root, text="Sistema de Etiquetas", 
                                  font=("Arial", 12), 
                                  bg='#2c3e50', fg='#bdc3c7')
        self.label_sub.pack(pady=(0, 20))
        
        # Mensaje de estado (cambiará durante la carga)
        self.label_mensaje = tk.Label(self.root, text="Iniciando...", 
                                      font=("Arial", 10), 
                                      bg='#2c3e50', fg='#ecf0f1')
        self.label_mensaje.pack(pady=(10, 10))
        
        # Barra de progreso
        self.canvas = tk.Canvas(self.root, width=300, height=8, bg='#34495e', highlightthickness=0)
        self.canvas.pack(pady=10)
        self.progreso = self.canvas.create_rectangle(0, 0, 0, 8, fill='#2ecc71')
        
        self.root.update()
    
    def actualizar_mensaje(self, mensaje):
        """Actualiza el mensaje de la pantalla de carga"""
        self.label_mensaje.config(text=mensaje)
        self.root.update()
    
    def actualizar_progreso(self, porcentaje):
        """Actualiza la barra de progreso (0-100)"""
        ancho = 300
        nuevo_ancho = (porcentaje * ancho) // 100
        self.canvas.coords(self.progreso, 0, 0, nuevo_ancho, 8)
        self.root.update()
    
    def cerrar(self):
        """Cierra la pantalla de carga"""
        self.root.destroy()