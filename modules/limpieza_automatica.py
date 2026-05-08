# modules/limpieza_automatica.py
import os
import time
import threading
import shutil
import sqlite3
from datetime import datetime
from .config import Config

class LimpiezaAutomatica:
    """Limpieza automática programada (diaria a las 3 AM) - SIN INTERVENCIÓN DEL USUARIO"""
    
    def __init__(self):
        self.ejecutando = True
        self._iniciar_hilo()
    
    def _iniciar_hilo(self):
        def monitorear():
            ultima_limpieza = None
            while self.ejecutando:
                ahora = datetime.now()
                # Verificar si son las 3:00 AM (y no se ha hecho limpieza hoy)
                if ahora.hour == 3 and ahora.minuto == 0 and ahora.second == 0:
                    if ultima_limpieza != ahora.date():
                        self._realizar_limpieza()
                        ultima_limpieza = ahora.date()
                time.sleep(60)  # Revisar cada minuto
        threading.Thread(target=monitorear, daemon=True).start()
    
    def _realizar_limpieza(self):
        """Ejecuta limpieza y guarda log en el servidor"""
        try:
            # 1. Limpiar carpeta temporal
            temp_dir = Config.TEMP_DIR
            if os.path.exists(temp_dir):
                shutil.rmtree(temp_dir, ignore_errors=True)
                os.makedirs(temp_dir, exist_ok=True)
            
            # 2. Limpiar archivos temporales de Word en sistema
            temp_system = os.environ.get('TEMP', 'C:\\Temp')
            if os.path.exists(temp_system):
                for archivo in os.listdir(temp_system):
                    if archivo.startswith('~') and archivo.endswith('.docx'):
                        try:
                            os.remove(os.path.join(temp_system, archivo))
                        except:
                            pass
            
            # 3. Limpiar PDFs temporales antiguos (más de 7 días)
            pdf_temp_dir = os.path.join(Config.BASE_DIR, "reportes", "pdf", "temp")
            if os.path.exists(pdf_temp_dir):
                ahora = time.time()
                for archivo in os.listdir(pdf_temp_dir):
                    ruta = os.path.join(pdf_temp_dir, archivo)
                    if os.path.isfile(ruta):
                        if ahora - os.path.getmtime(ruta) > 7 * 24 * 3600:
                            try:
                                os.remove(ruta)
                            except:
                                pass
            
            # 4. Optimizar base de datos local
            db_path = Config.LOCAL_DB
            if os.path.exists(db_path):
                conn = sqlite3.connect(db_path)
                conn.execute("VACUUM")
                conn.close()
            
            # 5. Guardar log en el servidor
            self._guardar_log_servidor("Limpieza automática completada")
            
        except Exception as e:
            self._guardar_log_servidor("Error en limpieza: {}".format(str(e)))
    
    def _guardar_log_servidor(self, mensaje):
        """Guarda el log en el servidor (archivo de texto)"""
        try:
            # Ruta del log en el servidor
            log_dir = os.path.join(Config.SERVER_BASE, "logs")
            os.makedirs(log_dir, exist_ok=True)
            log_file = os.path.join(log_dir, "limpieza_automatica.log")
            
            with open(log_file, 'a') as f:
                f.write("{} - {}\n".format(datetime.now().strftime('%Y-%m-%d %H:%M:%S'), mensaje))
        except:
            pass  # Si falla, no hacer nada (no molestar al usuario)
    
    def detener(self):
        self.ejecutando = False