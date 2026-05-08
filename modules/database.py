"""
Módulo de base de datos
Todos los datos maestros están en la BD para facilitar su edición
"""

import sqlite3
import os
import json
from datetime import datetime
from .config import Config

class Database:
    """Gestor de base de datos"""
    
    def __init__(self):
        self.conn = None
        self._conectar()
        self._inicializar_tablas()
        # Sincronizar maestros desde servidor si está disponible
        self.sincronizar_maestros_desde_servidor()
        # Sincronizar la secuencia (tomar el máximo entre local y servidor)
        self.sincronizar_secuencia()
        self._cargar_configuracion()
    
    def sincronizar_maestros_desde_servidor(self):
        """Copia las tablas de productos, formatos, empaques, calidades, calibres desde el servidor a la base local."""
        if not os.path.exists(Config.SERVER_BASE):
            print("Sin conexión al servidor, no se sincronizan maestros")
            return False
        
        try:
            server_conn = sqlite3.connect(Config.SERVER_DB)
            server_conn.row_factory = sqlite3.Row
            local_conn = self.conn  # ya está conectado a la BD local
            
            # Lista de tablas maestras a sincronizar
            tablas = ['productos', 'formatos', 'empaques', 'calidades', 'calibres']
            
            for tabla in tablas:
                # Obtener datos del servidor
                cursor_serv = server_conn.cursor()
                cursor_serv.execute("SELECT * FROM {}".format(tabla))
                filas = cursor_serv.fetchall()
                
                # Limpiar tabla local
                cursor_loc = local_conn.cursor()
                cursor_loc.execute("DELETE FROM {}".format(tabla))
                
                # Insertar datos del servidor
                if filas:
                    columnas = [desc[0] for desc in cursor_serv.description]
                    placeholders = ','.join(['?'] * len(columnas))
                    sql_insert = "INSERT INTO {} ({}) VALUES ({})".format(
                        tabla, ','.join(columnas), placeholders
                    )
                    for fila in filas:
                        valores = tuple(fila)
                        cursor_loc.execute(sql_insert, valores)
            
            local_conn.commit()
            server_conn.close()
            print("Tablas maestras sincronizadas desde el servidor")
            return True
        except Exception as e:
            print("Error sincronizando maestros: {}".format(e))
            return False

    def _conectar(self):
        """Establece conexión con la base de datos"""
        db_path = Config.get_db_path()
        
        # Asegurar que el directorio existe para base local
        if db_path == Config.LOCAL_DB:
            os.makedirs(os.path.dirname(db_path), exist_ok=True)
        
        self.conn = sqlite3.connect(db_path)
        self.conn.row_factory = sqlite3.Row
        print("Conectado a base de datos: {}".format(db_path))
    
    def _cargar_configuracion(self):
        """Carga configuración desde JSON o usa valores por defecto"""
        try:
            if os.path.exists(Config.CONFIG_FILE):
                with open(Config.CONFIG_FILE, 'r') as f:
                    self.config = json.load(f)
            else:
                self.config = {
                    "formato_por_defecto": "48X48",
                    "seleccionadora_por_defecto": "15",
                    "tono_min": 0,
                    "tono_max": 100,
                    "tono_incremento": 5,
                    "calidad_tono_fijo": ["B", "C"],
                    "tono_fijo": 50
                }
        except:
            self.config = {}
    
    def _inicializar_tablas(self):
        """Crea todas las tablas necesarias"""
        cursor = self.conn.cursor()
        
        # Tabla de productos
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS productos (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nombre TEXT UNIQUE NOT NULL,
                formato TEXT DEFAULT '48X48',
                codigo TEXT,
                activo INTEGER DEFAULT 1
            )
        ''')
        
        # Tabla de empaques
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS empaques (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo TEXT UNIQUE NOT NULL,
                mtx_caja REAL NOT NULL,
                metros_x_pal REAL NOT NULL,
                cajas_por_paleta INTEGER NOT NULL
            )
        ''')
        
        # Tabla de formatos
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS formatos (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nombre TEXT UNIQUE NOT NULL,
                orden INTEGER DEFAULT 0
            )
        ''')
        
        # Tabla de calidades
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS calidades (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nombre TEXT UNIQUE NOT NULL,
                tono_fijo INTEGER DEFAULT 0,
                orden INTEGER DEFAULT 0
            )
        ''')
        
        # Tabla de calibres
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS calibres (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nombre TEXT UNIQUE NOT NULL,
                orden INTEGER DEFAULT 0
            )
        ''')
        
        # Tabla de historial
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
                metros_totales REAL,
                seleccionadora TEXT,
                turno TEXT,
                empaletador TEXT,
                supervisor TEXT,
                observaciones TEXT,
                pdf_path TEXT,
                operador TEXT,
                numero_secuencia INTEGER,
                estado TEXT DEFAULT 'PENDIENTE',
                validado_por TEXT,
                fecha_validacion TEXT,
                motivo_rechazo TEXT,
                sincronizado INTEGER DEFAULT 0
            )
        ''')
        
        # Tabla de secuencia
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS secuencia (
                id INTEGER PRIMARY KEY,
                ultimo_numero INTEGER DEFAULT 0
            )
        ''')
        cursor.execute('INSERT OR IGNORE INTO secuencia (id, ultimo_numero) VALUES (1, 0)')
        
        # Insertar datos por defecto si las tablas están vacías
        self._insertar_datos_por_defecto(cursor)
        
        self.conn.commit()
    
    def _insertar_datos_por_defecto(self, cursor):
        """Inserta datos por defecto si las tablas están vacías"""
        
        # Empaques por defecto
        cursor.execute("SELECT COUNT(*) FROM empaques")
        if cursor.fetchone()[0] == 0:
            empaques = [
                ('BA', 2.3, 110.4, 48),
                ('WZ', 2.076, 124.56, 60), ('CX', 2.33, 111.84, 48),
            ]
            for e in empaques:
                cursor.execute("INSERT INTO empaques (codigo, mtx_caja, metros_x_pal, cajas_por_paleta) VALUES (?, ?, ?, ?)", e)
            print("Empaques por defecto insertados")
        
        # Formatos por defecto
        cursor.execute("SELECT COUNT(*) FROM formatos")
        if cursor.fetchone()[0] == 0:
            formatos = ['20X20', '27X36', '36X36', '36X48', '36X72', '48X48']
            for i, f in enumerate(formatos):
                cursor.execute("INSERT INTO formatos (nombre, orden) VALUES (?, ?)", (f, i))
            print("Formatos por defecto insertados")
        
        # Calidades por defecto
        cursor.execute("SELECT COUNT(*) FROM calidades")
        if cursor.fetchone()[0] == 0:
            calidades = [('A', 0, 1), ('B', 1, 2), ('C', 1, 3), ('D', 0, 4)]
            for c in calidades:
                cursor.execute("INSERT INTO calidades (nombre, tono_fijo, orden) VALUES (?, ?, ?)", c)
            print("Calidades por defecto insertadas")
        
        # Calibres por defecto
        cursor.execute("SELECT COUNT(*) FROM calibres")
        if cursor.fetchone()[0] == 0:
            calibres = ['A', 'B', 'C']
            for i, c in enumerate(calibres):
                cursor.execute("INSERT INTO calibres (nombre, orden) VALUES (?, ?)", (c, i))
            print("Calibres por defecto insertados")
    
    # ========== MÉTODOS PARA CONSULTAR DATOS MAESTROS ==========
    
    def get_productos(self):
        """Obtiene lista de productos"""
        cursor = self.conn.cursor()
        cursor.execute("SELECT nombre, formato, codigo FROM productos ORDER BY nombre")
        return [dict(row) for row in cursor.fetchall()]
    
    def get_formatos(self):
        """Obtiene lista de formatos"""
        cursor = self.conn.cursor()
        cursor.execute("SELECT nombre FROM formatos ORDER BY orden")
        return [row[0] for row in cursor.fetchall()]
    
    def get_empaques(self):
        """Obtiene lista de empaques"""
        cursor = self.conn.cursor()
        cursor.execute("SELECT codigo, mtx_caja, metros_x_pal, cajas_por_paleta FROM empaques ORDER BY codigo")
        return [dict(row) for row in cursor.fetchall()]
    
    def get_calidades(self):
        """Obtiene lista de calidades"""
        cursor = self.conn.cursor()
        cursor.execute("SELECT nombre, tono_fijo FROM calidades ORDER BY orden")
        return [dict(row) for row in cursor.fetchall()]
    
    def get_calibres(self):
        """Obtiene lista de calibres"""
        cursor = self.conn.cursor()
        cursor.execute("SELECT nombre FROM calibres ORDER BY orden")
        return [row[0] for row in cursor.fetchall()]
    
    def get_empaque_info(self, codigo):
        """Devuelve información de un empaque específico"""
        cursor = self.conn.cursor()
        cursor.execute("SELECT codigo, mtx_caja, metros_x_pal, cajas_por_paleta FROM empaques WHERE codigo = ?", (codigo,))
        row = cursor.fetchone()
        if row:
            return {
                "codigo": row[0], 
                "mtx_caja": row[1], 
                "metros_x_pal": row[2],
                "cajas_por_paleta": row[3]
            }
        return None

    def get_calidad_info(self, nombre):
        """Devuelve información de una calidad específica"""
        cursor = self.conn.cursor()
        cursor.execute("SELECT nombre, tono_fijo FROM calidades WHERE nombre = ?", (nombre,))
        row = cursor.fetchone()
        return dict(row) if row else None
    
    # ========== SECUENCIA (LOCAL-FIRST CON RESPALDO Y SINCRONIZACIÓN) ==========
    
    def get_siguiente_numero(self):
        """Obtiene el siguiente número de secuencia con bloqueo de transacción para evitar duplicados"""
        cursor = self.conn.cursor()
        
        # Iniciar transacción exclusiva (previene concurrencia)
        self.conn.execute("BEGIN IMMEDIATE")
        
        try:
            # Asegurar que el registro existe
            cursor.execute("INSERT OR IGNORE INTO secuencia (id, ultimo_numero) VALUES (1, 0)")
            self.conn.commit()
            
            # Leer y actualizar
            cursor.execute("SELECT ultimo_numero FROM secuencia WHERE id = 1")
            row = cursor.fetchone()
            actual = row[0] if row else 0
            siguiente = actual + 1
            
            cursor.execute("UPDATE secuencia SET ultimo_numero = ? WHERE id = 1", (siguiente,))
            self.conn.commit()
            
            print("Secuencia local asignada: {}".format(siguiente))
            self._respaldo_secuencia_en_servidor(siguiente)
            return siguiente
            
        except Exception as e:
            self.conn.rollback()
            print("Error en secuencia: {}".format(e))
            raise
    

    def obtener_ultima_etiqueta(self):
        """Obtiene la última etiqueta generada (del servidor si está disponible, luego local)"""
        # Intentar primero leer del servidor si hay conexión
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
    def get_codigo_producto(self, nombre_producto):
        """Devuelve el código base de un producto dado su nombre."""
        cursor = self.conn.cursor()
        cursor.execute("SELECT codigo FROM productos WHERE nombre = ?", (nombre_producto,))
        row = cursor.fetchone()
        return row[0] if row else ""
    
    def _respaldo_secuencia_en_servidor(self, numero):
        """Actualiza la tabla secuencia en el servidor con el número dado (solo si es mayor)"""
        if not os.path.exists(Config.SERVER_BASE):
            return
        try:
            server_conn = sqlite3.connect(Config.SERVER_DB)
            cursor = server_conn.cursor()
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS secuencia (
                    id INTEGER PRIMARY KEY,
                    ultimo_numero INTEGER DEFAULT 0
                )
            ''')
            cursor.execute("INSERT OR IGNORE INTO secuencia (id, ultimo_numero) VALUES (1, 0)")
            cursor.execute("SELECT ultimo_numero FROM secuencia WHERE id = 1")
            row = cursor.fetchone()
            servidor_actual = row[0] if row else 0
            if numero > servidor_actual:
                cursor.execute("UPDATE secuencia SET ultimo_numero = ? WHERE id = 1", (numero,))
                server_conn.commit()
                print("Secuencia respaldada en servidor: {}".format(numero))
            server_conn.close()
        except Exception as e:
            print("Error respaldando secuencia: {}".format(e))

    def sincronizar_secuencia(self):
        """Sincroniza la secuencia local con el servidor (toma el máximo)"""
        if not os.path.exists(Config.SERVER_BASE):
            return
        try:
            server_conn = sqlite3.connect(Config.SERVER_DB)
            cursor_serv = server_conn.cursor()
            cursor_serv.execute("SELECT ultimo_numero FROM secuencia WHERE id = 1")
            row_serv = cursor_serv.fetchone()
            servidor_num = row_serv[0] if row_serv else 0

            cursor_loc = self.conn.cursor()
            cursor_loc.execute("SELECT ultimo_numero FROM secuencia WHERE id = 1")
            row_loc = cursor_loc.fetchone()
            local_num = row_loc[0] if row_loc else 0

            max_num = max(local_num, servidor_num)
            if max_num > local_num:
                cursor_loc.execute("UPDATE secuencia SET ultimo_numero = ? WHERE id = 1", (max_num,))
                self.conn.commit()
                print("Secuencia local actualizada a {} (desde servidor)".format(max_num))
            if max_num > servidor_num:
                cursor_serv.execute("UPDATE secuencia SET ultimo_numero = ? WHERE id = 1", (max_num,))
                server_conn.commit()
                print("Secuencia servidor actualizada a {} (desde local)".format(max_num))
            server_conn.close()
        except Exception as e:
            print("Error sincronizando secuencia: {}".format(e))

    def reiniciar_secuencia(self, password):
        """Reinicia la secuencia (requiere contraseña)"""
        if password != "balgres2024":
            return False, "Contraseña incorrecta"
        
        cursor = self.conn.cursor()
        cursor.execute("UPDATE secuencia SET ultimo_numero = 0 WHERE id = 1")
        self.conn.commit()
        return True, "Secuencia reiniciada correctamente"
    
    def get_ultimo_numero(self):
        """Obtiene el último número de secuencia"""
        cursor = self.conn.cursor()
        cursor.execute("SELECT ultimo_numero FROM secuencia WHERE id = 1")
        row = cursor.fetchone()
        return row[0] if row else 0
    
    # ========== CRUD PARA MANTENIMIENTO ==========
    
    def agregar_producto(self, nombre, formato, codigo=""):
        """Agrega un nuevo producto"""
        cursor = self.conn.cursor()
        try:
            cursor.execute("""
                INSERT INTO productos (nombre, formato, codigo) 
                VALUES (?, ?, ?)
            """, (nombre, formato, codigo))
            self.conn.commit()
            return True, "Producto agregado correctamente"
        except Exception as e:
            return False, str(e)
    
    def eliminar_producto(self, nombre):
        """Elimina un producto"""
        cursor = self.conn.cursor()
        try:
            cursor.execute("DELETE FROM productos WHERE nombre = ?", (nombre,))
            self.conn.commit()
            return True, "Producto eliminado correctamente"
        except Exception as e:
            return False, str(e)
    
    def agregar_empaque(self, codigo, mtx_caja, metros_x_pal, cajas_por_paleta):
        """Agrega un nuevo empaque"""
        cursor = self.conn.cursor()
        try:
            cursor.execute("""
                INSERT INTO empaques (codigo, mtx_caja, metros_x_pal, cajas_por_paleta)
                VALUES (?, ?, ?, ?)
            """, (codigo, mtx_caja, metros_x_pal, cajas_por_paleta))
            self.conn.commit()
            return True, "Empaque agregado correctamente"
        except Exception as e:
            return False, str(e)
    
    def eliminar_empaque(self, codigo):
        """Elimina un empaque"""
        cursor = self.conn.cursor()
        try:
            cursor.execute("DELETE FROM empaques WHERE codigo = ?", (codigo,))
            self.conn.commit()
            return True, "Empaque eliminado correctamente"
        except Exception as e:
            return False, str(e)
    
    def guardar_historial(self, data, pdf_path, metros_totales, numero_secuencia):
        """Guarda un registro en el historial (marcado como NO sincronizado)
        Si hay conflicto de secuencia duplicada, obtiene una nueva y reintenta"""
        try:
            cursor = self.conn.cursor()
            cursor.execute('''
                INSERT INTO historial 
                (fecha, producto, formato, empaque, calidad, tono, calibre, num_cajas, 
                metros_totales, seleccionadora, turno, empaletador, supervisor, observaciones, 
                pdf_path, operador, numero_secuencia, estado, sincronizado)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                data.producto,
                data.formato,
                data.empaque,
                data.calidad,
                data.tono,
                data.calibre,
                data.num_cajas,
                metros_totales,
                data.seleccionadora,
                data.turno,
                data.empaletador,
                data.supervisor,
                data.observaciones,
                pdf_path,
                os.getenv('USERNAME', 'OPERARIO'),
                numero_secuencia,
                'PENDIENTE',
                0  # 0 = NO sincronizado
            ))
            self.conn.commit()
            
        except sqlite3.IntegrityError as e:
            # Verificar si es error de secuencia duplicada
            if "UNIQUE constraint failed" in str(e) and "numero_secuencia" in str(e):
                print("ADVERTENCIA: Secuencia {} ya existe. Obteniendo nueva...".format(numero_secuencia))
                nueva_secuencia = self.get_siguiente_numero()
                # Reintentar con la nueva secuencia
                return self.guardar_historial(data, pdf_path, metros_totales, nueva_secuencia)
            else:
                # Otro tipo de error de integridad
                print("Error de integridad al guardar historial: {}".format(e))
                raise

    def sincronizar_con_servidor(self):
        """Envía registros pendientes al servidor (thread-safe) y recibe actualizaciones"""
        
        # Verificar si hay conexión al servidor
        if not Config.SERVER_BASE or not os.path.exists(Config.SERVER_BASE):
            print("Sin conexión al servidor, no se puede sincronizar")
            return False
        
        try:
            # Conectar a base local
            local_conn = sqlite3.connect(Config.LOCAL_DB)
            local_conn.row_factory = sqlite3.Row
            local_cursor = local_conn.cursor()
            
            # Conectar al servidor
            server_conn = sqlite3.connect(Config.SERVER_DB)
            server_cursor = server_conn.cursor()
            
            # 1. Contar pendientes antes de sincronizar
            local_cursor.execute("SELECT COUNT(*) FROM historial WHERE sincronizado = 0 OR sincronizado IS NULL")
            total_pendientes = local_cursor.fetchone()[0]
            print("Pendientes por sincronizar: {}".format(total_pendientes))
            
            if total_pendientes == 0:
                # No hay pendientes, pero igual recibir actualizaciones del servidor
                pass
            
            # 2. Enviar registros NO sincronizados al servidor
            local_cursor.execute("""
                SELECT fecha, producto, formato, empaque, calidad, tono, calibre, 
                    num_cajas, metros_totales, seleccionadora, turno, empaletador, 
                    supervisor, observaciones, pdf_path, operador, numero_secuencia, estado
                FROM historial 
                WHERE sincronizado = 0 OR sincronizado IS NULL
                ORDER BY numero_secuencia ASC
            """)
            
            pendientes = local_cursor.fetchall()
            enviados = 0
            
            for row in pendientes:
                try:
                    # Usar INSERT OR REPLACE para evitar duplicados
                    server_cursor.execute("""
                        INSERT OR REPLACE INTO historial 
                        (fecha, producto, formato, empaque, calidad, tono, calibre, 
                        num_cajas, metros_totales, seleccionadora, turno, empaletador, 
                        supervisor, observaciones, pdf_path, operador, numero_secuencia, estado)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """, tuple(row))
                    enviados += 1
                    print("  Enviado registro secuencia {}".format(row['numero_secuencia']))
                except Exception as e:
                    print("Error enviando registro {}: {}".format(row['numero_secuencia'], str(e)))
            
            # 3. Recibir actualizaciones de estado desde el servidor
            server_cursor.execute("""
                SELECT numero_secuencia, estado, validado_por, fecha_validacion, motivo_rechazo
                FROM historial 
                WHERE estado IN ('VALIDADO', 'RECHAZADO')
            """)
            
            actualizaciones = server_cursor.fetchall()
            actualizados = 0
            
            for row in actualizaciones:
                local_cursor.execute("""
                    UPDATE historial 
                    SET estado = ?, validado_por = ?, fecha_validacion = ?, motivo_rechazo = ?, sincronizado = 1
                    WHERE numero_secuencia = ?
                """, (row[1], row[2], row[3], row[4], row[0]))
                if local_cursor.rowcount > 0:
                    actualizados += 1
            
            # 4. Marcar registros como sincronizados (todos los que se enviaron)
            local_cursor.execute("UPDATE historial SET sincronizado = 1 WHERE sincronizado = 0 OR sincronizado IS NULL")
            
            server_conn.commit()
            local_conn.commit()
            
            server_conn.close()
            local_conn.close()
            
            if enviados > 0:
                print("Sincronización completada: {} registros enviados al servidor".format(enviados))
            if actualizados > 0:
                print("Sincronización: {} registros actualizados desde servidor".format(actualizados))
            
            return True
            
        except Exception as e:
            print("Error en sincronización: {}".format(str(e)))
            import traceback
            traceback.print_exc()
            return False

    def close(self):
        """Cierra la conexión a la base de datos"""
        if self.conn:
            self.conn.close()