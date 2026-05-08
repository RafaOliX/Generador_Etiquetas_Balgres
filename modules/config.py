"""
Archivo de configuración - Sistema PORTABLE
"""

import os
import sys
import json

class Config:
    if getattr(sys, 'frozen', False):
        BASE_DIR = os.path.dirname(sys.executable)
        RESOURCE_DIR = sys._MEIPASS
    else:
        BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        RESOURCE_DIR = BASE_DIR

    
    # ========== RUTAS LOCALES (ESCRITURA) ==========
    DATA_DIR = os.path.join(BASE_DIR, "data")
    LOGS_DIR = os.path.join(DATA_DIR, "logs")
    REPORTES_DIR = os.path.join(DATA_DIR, "reportes")
    REPORTES_PDF_DIR = os.path.join(REPORTES_DIR, "pdf")
    REPORTES_EXCEL_DIR = os.path.join(REPORTES_DIR, "excel")
    TEMP_DIR = os.path.join(DATA_DIR, "temp")
    
    # Base de datos LOCAL (fallback)
    LOCAL_DB = os.path.join(DATA_DIR, "produccion_balgres.db")
    
    # Plantilla de Word (RECURSO SOLO LECTURA)
    if getattr(sys, 'frozen', False):
        # En ejecutable: la plantilla está dentro de la carpeta 'modules' extraída
        PLANTILLA_WORD = os.path.join(RESOURCE_DIR, "modules", "plantilla_etiqueta.docx")
    else:
        # En desarrollo: subimos un nivel desde modules/config.py
        PLANTILLA_WORD = os.path.join(os.path.dirname(os.path.abspath(__file__)), "plantilla_etiqueta.docx")    
    # ========== CONFIGURACIÓN DEL SERVIDOR ==========
    SERVER_BASE = r"\\192.0.0.3\Sistemas\SeleccionEtiquetas"
    SERVER_DB = os.path.join(SERVER_BASE, "produccion_balgres.db")
    
    # ========== CONFIGURACIÓN DE INTERFAZ ==========
    WORD_VISIBLE = False
    WORD_DISPLAY_ALERTS = False
    VENTANA_ANCHO = 900
    VENTANA_ALTO = 850
    COLOR_FONDO = "#e8f0f8"
    PASSWORD_MANTENIMIENTO = "balgres2024"
    
    # ========== VALORES POR DEFECTO ==========
    SELECIONADORA_DEFAULT = "15"
    TONO_MIN = 0
    TONO_MAX = 100
    TONO_INCREMENTO = 5
    TONO_FIJO = 50
    NUM_CAJAS_MIN = 1
    NUM_CAJAS_MAX = 500
    
    FORMATOS = ["20X20", "27X36", "36X36", "36X48", "36X72", "48X48"]
    CALIBRES = ["A", "B", "C"]
    CALIDAD_TONO_VARIABLE = ["A", "D"]
    CALIDAD_TONO_FIJO = ["B", "C"]
    
    @classmethod
    def get_db_path(cls):
        # Siempre usar la base local como caché principal
        os.makedirs(cls.DATA_DIR, exist_ok=True)
        return cls.LOCAL_DB
            
    @classmethod
    def cargar_configuracion(cls):
        """Crea los directorios necesarios"""
        directorios = [
            cls.DATA_DIR,
            cls.LOGS_DIR,
            cls.REPORTES_DIR,
            cls.REPORTES_PDF_DIR,
            cls.REPORTES_EXCEL_DIR,
            cls.TEMP_DIR
        ]
        
        for d in directorios:
            if not os.path.exists(d):
                os.makedirs(d)
                print("Directorio creado: {}".format(d))
        
        print("Sistema iniciado")
        if os.path.exists(cls.SERVER_BASE):
            print("Base de datos SERVIDOR: {}".format(cls.SERVER_DB))
        else:
            print("ADVERTENCIA: Sin conexión al servidor")
            print("Usando base de datos LOCAL: {}".format(cls.LOCAL_DB))


def setup_logging():
    """Configura el sistema de logs"""
    import logging
    from logging.handlers import RotatingFileHandler
    from datetime import datetime
    
    log_dir = Config.LOGS_DIR
    if not os.path.exists(log_dir):
        os.makedirs(log_dir)
    
    log_file = os.path.join(log_dir, 'balgres_{}.log'.format(datetime.now().strftime('%Y%m%d')))
    
    logger = logging.getLogger('Balgres')
    logger.setLevel(logging.DEBUG)
    
    if logger.handlers:
        logger.handlers.clear()
    
    handler = RotatingFileHandler(log_file, maxBytes=5*1024*1024, backupCount=5, encoding='utf-8')
    formatter = logging.Formatter('%(asctime)s - %(levelname)s - %(funcName)s:%(lineno)d - %(message)s')
    handler.setFormatter(formatter)
    logger.addHandler(handler)
    
    console = logging.StreamHandler()
    console.setLevel(logging.INFO)
    console.setFormatter(formatter)
    logger.addHandler(console)
    
    logger.info("="*60)
    logger.info("SISTEMA BALGRES INICIADO")
    logger.info("Base de datos: {}".format(Config.get_db_path()))
    
    return logger