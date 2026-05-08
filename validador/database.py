# Validador/database.py
import sqlite3
from datetime import datetime

class AdminDatabase:
    def __init__(self, db_path):
        self.db_path = db_path

    def get_pendientes(self):
        """Devuelve lista de registros pendientes."""
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        cursor.execute("""
            SELECT numero_secuencia, fecha, producto, formato, num_cajas, 
                   turno, calidad, tono, calibre
            FROM historial 
            WHERE estado = 'PENDIENTE' OR estado IS NULL
            ORDER BY fecha DESC
        """)
        data = cursor.fetchall()
        conn.close()
        return data

    def validar_registros(self, secuencias, validador):
        """Marca registros como VALIDADO."""
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        for sec in secuencias:
            cursor.execute("""
                UPDATE historial 
                SET estado = 'VALIDADO', validado_por = ?, fecha_validacion = ?
                WHERE numero_secuencia = ?
            """, (validador, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), sec))
        conn.commit()
        conn.close()

    def rechazar_registros(self, secuencias, motivo, validador):
        """Marca registros como RECHAZADO."""
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        for sec in secuencias:
            cursor.execute("""
                UPDATE historial 
                SET estado = 'RECHAZADO', validado_por = ?, fecha_validacion = ?, motivo_rechazo = ?
                WHERE numero_secuencia = ?
            """, (validador, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), motivo, sec))
        conn.commit()
        conn.close()

    def validar_todos(self, validador):
        """Valida todos los registros pendientes."""
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        cursor.execute("""
            UPDATE historial 
            SET estado = 'VALIDADO', validado_por = ?, fecha_validacion = ?
            WHERE estado = 'PENDIENTE' OR estado IS NULL
        """, (validador, datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
        afectados = cursor.rowcount
        conn.commit()
        conn.close()
        return afectados

    def get_rechazados(self):
        """Devuelve lista de registros rechazados (para ventana)."""
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        cursor.execute("""
            SELECT numero_secuencia, fecha, producto, motivo_rechazo, validado_por 
            FROM historial WHERE estado = 'RECHAZADO' ORDER BY fecha DESC
        """)
        data = cursor.fetchall()
        conn.close()
        return data

    def get_etiqueta_data(self, secuencia):
        """Obtiene todos los datos de una etiqueta por número de secuencia."""
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        cursor.execute("""
            SELECT numero_secuencia, fecha, producto, formato, empaque, calidad, tono,
                   calibre, num_cajas, metros_totales, seleccionadora, turno,
                   empaletador, supervisor, observaciones, pdf_path
            FROM historial 
            WHERE numero_secuencia = ?
        """, (secuencia,))
        row = cursor.fetchone()
        conn.close()
        return row

    def update_etiqueta(self, secuencia, campos):
        """Actualiza los campos de una etiqueta (producto, formato, etc.)."""
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        cursor.execute("""
            UPDATE historial SET
                producto = ?, formato = ?, empaque = ?, calidad = ?, tono = ?,
                calibre = ?, num_cajas = ?, metros_totales = ?, seleccionadora = ?,
                turno = ?, empaletador = ?, supervisor = ?, observaciones = ?,
                pdf_path = ?, fecha_validacion = ?
            WHERE numero_secuencia = ?
        """, campos)
        conn.commit()
        conn.close()

    def get_productos_lista(self):
        """Devuelve lista de nombres de productos."""
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        cursor.execute("SELECT nombre FROM productos ORDER BY nombre")
        productos = [row[0] for row in cursor.fetchall()]
        conn.close()
        return productos

    def get_empaques_lista(self):
        """Devuelve lista de códigos de empaques."""
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        cursor.execute("SELECT codigo FROM empaques ORDER BY codigo")
        empaques = [row[0] for row in cursor.fetchall()]
        conn.close()
        return empaques

    def get_empaque_info(self, codigo):
        """Obtiene mtx_caja, metros_x_pal, cajas_por_paleta de un empaque."""
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        cursor.execute("SELECT mtx_caja, metros_x_pal, cajas_por_paleta FROM empaques WHERE codigo = ?", (codigo,))
        row = cursor.fetchone()
        conn.close()
        return row

    def get_pdf_path(self, secuencia):
        """Obtiene la ruta del PDF de una etiqueta."""
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        cursor.execute("SELECT pdf_path FROM historial WHERE numero_secuencia = ?", (secuencia,))
        row = cursor.fetchone()
        conn.close()
        return row[0] if row else None