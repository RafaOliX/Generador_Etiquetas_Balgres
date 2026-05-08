# reparar_secuencias.py
import sqlite3
import os

DB_PATH = r"\\192.0.0.3\Sistemas\SeleccionEtiquetas\produccion_balgres.db"
LOCAL_DB = r"C:\Users\RafaelO\papeletas_seleccion\data\produccion_balgres.db"

def reparar():
    # Conectar a la BD (usa la que tengas, servidor o local)
    conn = sqlite3.connect(DB_PATH)
    cursor = conn.cursor()
    
    # Obtener todas las secuencias ordenadas por fecha (para decidir cuál conservar)
    cursor.execute("""
        SELECT id, numero_secuencia, fecha, producto, pdf_path
        FROM historial 
        WHERE numero_secuencia IN (
            SELECT numero_secuencia FROM historial GROUP BY numero_secuencia HAVING COUNT(*) > 1
        )
        ORDER BY numero_secuencia, fecha ASC
    """)
    
    duplicados = cursor.fetchall()
    print("Duplicados encontrados:", len(duplicados))
    
    # Para cada secuencia duplicada, conservar la más antigua (o la que tenga PDF válido)
    # y eliminar las demás
    actual = None
    primera = None
    for row in duplicados:
        if row[1] != actual:
            actual = row[1]
            primera = row
            print("\nSecuencia {}: conservando ID {} (fecha {})".format(actual, primera[0], primera[2]))
        else:
            print("  Eliminando ID {} (fecha {})".format(row[0], row[2]))
            cursor.execute("DELETE FROM historial WHERE id = ?", (row[0],))
    
    # Actualizar la tabla secuencia al máximo valor
    cursor.execute("SELECT MAX(numero_secuencia) FROM historial")
    max_seq = cursor.fetchone()[0] or 0
    cursor.execute("INSERT OR IGNORE INTO secuencia (id, ultimo_numero) VALUES (1, 0)")
    cursor.execute("UPDATE secuencia SET ultimo_numero = ? WHERE id = 1", (max_seq,))
    
    conn.commit()
    conn.close()
    print("\n Reparación completada. Última secuencia: {}".format(max_seq))

if __name__ == "__main__":
    reparar()