"""
Módulo de generación de reportes Excel con respaldos diarios y sincronización al servidor
"""

import os
import sqlite3
import shutil
from datetime import datetime
import xlwt
from .config import Config

class ReportGenerator:
    def __init__(self):
        # Siempre usar la base local como fuente de verdad
        self.db_path = Config.LOCAL_DB
        
        # Directorios locales
        self.excel_dir = Config.REPORTES_EXCEL_DIR
        self.backup_dir = os.path.join(self.excel_dir, "backups")
        
        # Directorios en el servidor (si existe)
        self.server_excel_dir = None
        if os.path.exists(Config.SERVER_BASE):
            self.server_excel_dir = os.path.join(Config.SERVER_BASE, "reportes", "excel")
            self.server_backup_dir = os.path.join(self.server_excel_dir, "backups")
        
        # Asegurar directorios locales
        os.makedirs(self.excel_dir, exist_ok=True)
        os.makedirs(self.backup_dir, exist_ok=True)
        
        print("[Excel] Inicializado. Directorio local: {}".format(self.excel_dir))
    
    def actualizar_excel(self):
        """Actualiza los reportes: acumulado y diario, con respaldo automático y copia al servidor"""
        print("=== ACTUALIZANDO REPORTES EXCEL ===")
        
        # 1. Respaldo del acumulado anterior (si existe)
        self._respaldar_acumulado()
        
        # 2. Generar acumulado general (local)
        ruta_acumulado = self._generar_acumulado()
        
        # 3. Generar Excel diario (local)
        ruta_diario = self._generar_diario()
        
        # 4. Copiar al servidor si está disponible
        self._sincronizar_con_servidor(ruta_acumulado, ruta_diario)
        
        print("[Excel] Reportes actualizados correctamente")
    
    def _respaldar_acumulado(self):
        """Copia de seguridad del acumulado antes de sobrescribir"""
        acumulado_path = os.path.join(self.excel_dir, "historial_acumulado.xls")
        if os.path.exists(acumulado_path):
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            backup_name = "historial_acumulado_backup_{}.xls".format(timestamp)
            backup_path = os.path.join(self.backup_dir, backup_name)
            shutil.copy2(acumulado_path, backup_path)
            print("[Excel] Respaldo local creado: {}".format(backup_path))
    
    def _generar_acumulado(self):
        """Genera el Excel con todos los registros históricos (local)"""
        ruta = os.path.join(self.excel_dir, "historial_acumulado.xls")
        self._generar_excel_desde_db(self.db_path, ruta, "HISTORIAL COMPLETO")
        return ruta
    
    def _generar_diario(self):
        """Genera un Excel solo con los registros del día actual (local)"""
        hoy_str = datetime.now().strftime('%Y-%m-%d')
        ruta = os.path.join(self.excel_dir, "historial_{}.xls".format(hoy_str))
        
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        
        hoy_inicio = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0).strftime("%Y-%m-%d %H:%M:%S")
        cursor.execute("""
            SELECT numero_secuencia, fecha, producto, formato, empaque, calidad, tono, 
                   calibre, num_cajas, metros_totales, seleccionadora, turno, 
                   empaletador, supervisor, observaciones, estado, validado_por, fecha_validacion
            FROM historial 
            WHERE fecha >= ?
            ORDER BY numero_secuencia
        """, (hoy_inicio,))
        datos = cursor.fetchall()
        conn.close()
        
        if not datos:
            print("[Excel] No hay registros para hoy, Excel diario no generado.")
            return None
        
        self._crear_libro_excel(datos, ruta, "REGISTROS DEL DÍA {}".format(hoy_str))
        print("[Excel] Diario generado: {} ({} registros)".format(ruta, len(datos)))
        return ruta
    
    def _generar_excel_desde_db(self, db_path, excel_path, titulo):
        """Genera Excel desde una base de datos específica"""
        conn = sqlite3.connect(db_path)
        cursor = conn.cursor()
        cursor.execute('''
            SELECT numero_secuencia, fecha, producto, formato, empaque, calidad, tono, 
                calibre, num_cajas, metros_totales, seleccionadora, turno, 
                empaletador, supervisor, observaciones,
                COALESCE(estado, 'PENDIENTE'), validado_por, fecha_validacion
            FROM historial 
            ORDER BY fecha DESC
        ''')
        datos = cursor.fetchall()
        conn.close()
        
        if not datos:
            print("[Excel] No hay datos para generar {}".format(titulo))
            return
        
        self._crear_libro_excel(datos, excel_path, titulo)
        print("[Excel] {} generado: {} ({} registros)".format(titulo, excel_path, len(datos)))
    
    def _crear_libro_excel(self, datos, excel_path, titulo):
        """Crea el libro de Excel con los datos proporcionados"""
        libro = xlwt.Workbook(encoding='utf-8')
        hoja = libro.add_sheet(titulo[:31])  # Excel limita a 31 caracteres
        
        # Estilos
        estilo_titulo = xlwt.easyxf('font: bold on; pattern: pattern solid, fore_colour gray25')
        
        # Encabezados
        headers = ['Secuencia', 'Fecha', 'Producto', 'Formato', 'Empaque', 
                   'Calidad', 'Tono', 'Calibre', 'Numero Cajas', 'Metros Totales',
                   'Seleccionadora', 'Turno', 'Empaletador', 'Supervisor', 'Observaciones',
                   'ESTADO', 'VALIDADO POR', 'FECHA VALIDACION']
        
        for col, header in enumerate(headers):
            hoja.write(0, col, header, estilo_titulo)
            hoja.col(col).width = 4000
        
        # Escribir datos
        for fila, row in enumerate(datos, start=1):
            for col, valor in enumerate(row):
                hoja.write(fila, col, str(valor) if valor is not None else "")
        
        # Guardar localmente
        os.makedirs(os.path.dirname(excel_path), exist_ok=True)
        libro.save(excel_path)
        print("[Excel] Archivo guardado: {}".format(excel_path))
    
    def _sincronizar_con_servidor(self, ruta_acumulado, ruta_diario):
        """Copia los Excel al servidor si está disponible"""
        if not self.server_excel_dir:
            print("[Excel] Servidor no disponible, no se sincronizan Excel")
            return
        
        try:
            # Crear directorios en servidor
            os.makedirs(self.server_excel_dir, exist_ok=True)
            os.makedirs(self.server_backup_dir, exist_ok=True)
            
            # Copiar acumulado
            if ruta_acumulado and os.path.exists(ruta_acumulado):
                destino_acumulado = os.path.join(self.server_excel_dir, "historial_acumulado.xls")
                shutil.copy2(ruta_acumulado, destino_acumulado)
                print("[Excel] Acumulado copiado al servidor: {}".format(destino_acumulado))
            
            # Copiar diario
            if ruta_diario and os.path.exists(ruta_diario):
                destino_diario = os.path.join(self.server_excel_dir, os.path.basename(ruta_diario))
                shutil.copy2(ruta_diario, destino_diario)
                print("[Excel] Diario copiado al servidor: {}".format(destino_diario))
                
        except Exception as e:
            print("[Excel] Error al sincronizar con el servidor: {}".format(e))