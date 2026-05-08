import sqlite3
import xlwt
import os
from datetime import datetime

def generar_reporte(db_path, tipo, ruta):
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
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
    else:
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
        return False

    libro = xlwt.Workbook(encoding='utf-8')
    hoja = libro.add_sheet('Historial')
    estilo_titulo = xlwt.easyxf('font: bold on; pattern: pattern solid, fore_colour gray25')

    if tipo == 'rechazados':
        headers = ['Secuencia', 'Fecha', 'Producto', 'Formato', 'Empaque', 'Calidad', 'Tono',
                   'Calibre', 'Numero Cajas', 'Metros Totales', 'Seleccionadora', 'Turno',
                   'Empaletador', 'Supervisor', 'Observaciones', 'Estado', 'Validado Por',
                   'Fecha Validacion', 'Motivo Rechazo']
    elif tipo == 'pendientes':
        headers = ['Secuencia', 'Fecha', 'Producto', 'Formato', 'Empaque', 'Calidad', 'Tono',
                   'Calibre', 'Numero Cajas', 'Metros Totales', 'Seleccionadora', 'Turno',
                   'Empaletador', 'Supervisor', 'Observaciones', 'Estado']
    else:
        headers = ['Secuencia', 'Fecha', 'Producto', 'Formato', 'Empaque', 'Calidad', 'Tono',
                   'Calibre', 'Numero Cajas', 'Metros Totales', 'Seleccionadora', 'Turno',
                   'Empaletador', 'Supervisor', 'Observaciones', 'Estado', 'Validado Por',
                   'Fecha Validacion']

    for col, header in enumerate(headers):
        hoja.write(0, col, header, estilo_titulo)
        hoja.col(col).width = 4000

    for i, row in enumerate(datos, start=1):
        for col, valor in enumerate(row):
            hoja.write(i, col, str(valor) if valor else "")
    libro.save(ruta)
    return True

def generar_reporte_por_rango(db_path, fecha_inicio, fecha_fin, ruta):
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    cursor.execute("""
        SELECT numero_secuencia, fecha, producto, formato, empaque, calidad, tono,
               calibre, num_cajas, metros_totales, seleccionadora, turno,
               empaletador, supervisor, observaciones, estado, validado_por, fecha_validacion
        FROM historial
        WHERE date(fecha) BETWEEN ? AND ?
        ORDER BY fecha DESC
    """, (fecha_inicio, fecha_fin))
    datos = cursor.fetchall()
    conn.close()
    if not datos:
        return False
    libro = xlwt.Workbook(encoding='utf-8')
    hoja = libro.add_sheet('Historial')
    estilo_titulo = xlwt.easyxf('font: bold on; pattern: pattern solid, fore_colour gray25')
    headers = ['Secuencia', 'Fecha', 'Producto', 'Formato', 'Empaque', 'Calidad', 'Tono',
               'Calibre', 'Numero Cajas', 'Metros Totales', 'Seleccionadora', 'Turno',
               'Empaletador', 'Supervisor', 'Observaciones', 'Estado', 'Validado Por',
               'Fecha Validacion']
    for col, header in enumerate(headers):
        hoja.write(0, col, header, estilo_titulo)
        hoja.col(col).width = 4000
    for i, row in enumerate(datos, start=1):
        for col, valor in enumerate(row):
            hoja.write(i, col, str(valor) if valor else "")
    libro.save(ruta)
    return True


def actualizar_excel_local(db_path):
    try:
        import xlwt, sqlite3, os
        conn = sqlite3.connect(db_path)
        cursor = conn.cursor()
        cursor.execute("""
            SELECT numero_secuencia, fecha, producto, formato, empaque, calidad, tono,
                   calibre, num_cajas, metros_totales, seleccionadora, turno,
                   empaletador, supervisor, observaciones, estado, validado_por, fecha_validacion
            FROM historial ORDER BY fecha DESC
        """)
        datos = cursor.fetchall()
        conn.close()
        if not datos:
            print("No hay datos para actualizar Excel")
            return

        # Construir ruta del Excel en el servidor
        excel_dir = os.path.join(os.path.dirname(db_path), "reportes", "excel")
        os.makedirs(excel_dir, exist_ok=True)
        excel_path = os.path.join(excel_dir, "historial_acumulado.xls")

        libro = xlwt.Workbook(encoding='utf-8')
        hoja = libro.add_sheet('Historial')
        estilo_titulo = xlwt.easyxf('font: bold on; pattern: pattern solid, fore_colour gray25')

        headers = ['Secuencia', 'Fecha', 'Producto', 'Formato', 'Empaque', 'Calidad', 'Tono',
                   'Calibre', 'Numero Cajas', 'Metros Totales', 'Seleccionadora', 'Turno',
                   'Empaletador', 'Supervisor', 'Observaciones', 'Estado', 'Validado Por', 'Fecha Validacion']
        for col, header in enumerate(headers):
            hoja.write(0, col, header, estilo_titulo)
            hoja.col(col).width = 4000

        for i, row in enumerate(datos, start=1):
            for col, valor in enumerate(row):
                hoja.write(i, col, str(valor) if valor else "")

        libro.save(excel_path)
        print("Excel actualizado correctamente en {}".format(excel_path))
    except Exception as e:
        print("ERROR actualizando Excel: {}".format(e))


    
def actualizar_excel_diario(db_path, fecha=None):
    """Regenera el Excel diario para una fecha específica (o la fecha actual si no se especifica)"""
    try:
        import xlwt
        import sqlite3
        import os
        from datetime import datetime
        
        if fecha is None:
            fecha = datetime.now().strftime('%Y-%m-%d')
        
        conn = sqlite3.connect(db_path)
        cursor = conn.cursor()
        
        # Obtener registros de la fecha especificada (usando LIKE o BETWEEN)
        fecha_inicio = fecha + " 00:00:00"
        fecha_fin = fecha + " 23:59:59"
        cursor.execute("""
            SELECT numero_secuencia, fecha, producto, formato, empaque, calidad, tono,
                   calibre, num_cajas, metros_totales, seleccionadora, turno,
                   empaletador, supervisor, observaciones, estado, validado_por, fecha_validacion
            FROM historial
            WHERE fecha BETWEEN ? AND ?
            ORDER BY numero_secuencia
        """, (fecha_inicio, fecha_fin))
        
        datos = cursor.fetchall()
        conn.close()
        
        if not datos:
            print("No hay registros para la fecha {}".format(fecha))
            return
        
        excel_dir = os.path.join(os.path.dirname(db_path), "reportes", "excel")
        os.makedirs(excel_dir, exist_ok=True)
        excel_path = os.path.join(excel_dir, "historial_{}.xls".format(fecha))
        
        libro = xlwt.Workbook(encoding='utf-8')
        hoja = libro.add_sheet('Registros del día')
        estilo_titulo = xlwt.easyxf('font: bold on; pattern: pattern solid, fore_colour gray25')
        
        headers = ['Secuencia', 'Fecha', 'Producto', 'Formato', 'Empaque', 'Calidad', 'Tono',
                   'Calibre', 'Numero Cajas', 'Metros Totales', 'Seleccionadora', 'Turno',
                   'Empaletador', 'Supervisor', 'Observaciones', 'Estado', 'Validado Por', 'Fecha Validacion']
        
        for col, header in enumerate(headers):
            hoja.write(0, col, header, estilo_titulo)
            hoja.col(col).width = 4000
        
        for i, row in enumerate(datos, start=1):
            for col, valor in enumerate(row):
                hoja.write(i, col, str(valor) if valor else "")
        
        libro.save(excel_path)
        print("Excel diario actualizado: {}".format(excel_path))
    except Exception as e:
        print("Error actualizando Excel diario: {}".format(e))