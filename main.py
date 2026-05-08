"""
SISTEMA DE ETIQUETAS BALGRES - PORTABLE
Crea toda la estructura necesaria al primer inicio
"""

import sys
import os
import tkinter as tk
import win32event
import win32api
import winerror
from modules.config import Config, setup_logging
from modules.database import Database
from modules.gui import BalgresApp
from modules.splash_screen import SplashScreen

def main():
    """Punto de entrada principal con pantalla de carga y prevención de múltiples instancias"""
    
    # ========== PREVENIR MÚLTIPLES INSTANCIAS ==========
    mutex_name = "Balgres_Etiquetas_Mutex"
    mutex = win32event.CreateMutex(None, False, mutex_name)
    
    if win32api.GetLastError() == winerror.ERROR_ALREADY_EXISTS:
        # Ya hay una instancia ejecutándose
        from tkinter import messagebox
        messagebox.showwarning("Aplicación ya en ejecución", 
                               "Balgres - Sistema de Etiquetas ya está abierto.\n"
                               "No se puede abrir otra instancia.")
        return  # Salir sin iniciar otra ventana
    # ===================================================
    
    # Mostrar pantalla de carga
    splash = SplashScreen()
    splash.actualizar_mensaje("Cargando configuración...")
    splash.actualizar_progreso(10)
    
    Config.cargar_configuracion()
    
    splash.actualizar_mensaje("Configurando logs...")
    splash.actualizar_progreso(30)
    logger = setup_logging()
    
    splash.actualizar_mensaje("Verificando base de datos...")
    splash.actualizar_progreso(50)
    db = Database()
    
    splash.actualizar_mensaje("Sincronizando datos...")
    splash.actualizar_progreso(70)
    try:
        db.sincronizar_secuencia()
    except:
        pass
    
    splash.actualizar_mensaje("Verificando plantilla Word...")
    splash.actualizar_progreso(90)
    if not os.path.exists(Config.PLANTILLA_WORD):
        print("ADVERTENCIA: No se encuentra la plantilla Word en: {}".format(Config.PLANTILLA_WORD))
    
    splash.actualizar_mensaje("Iniciando interfaz...")
    splash.actualizar_progreso(100)
    
    splash.cerrar()
    
    # Iniciar aplicación principal
    root = tk.Tk()
    root.title("Balgres - Sistema de Etiquetas")
    root.geometry("{}x{}".format(Config.VENTANA_ANCHO, Config.VENTANA_ALTO))
    root.configure(bg=Config.COLOR_FONDO)
    
    # Deshabilitar el cierre con X
    root.protocol("WM_DELETE_WINDOW", lambda: None)
    
    app = BalgresApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()