import sqlite3

DB_PATH = r"\\192.0.0.3\Sistemas\SeleccionEtiquetas\produccion_balgres.db"

try:
    conn = sqlite3.connect(DB_PATH)
    cursor = conn.cursor()
    
    # Ver todas las tablas
    cursor.execute("SELECT name FROM sqlite_master WHERE type='table'")
    tablas = cursor.fetchall()
    print("=== TABLAS EN LA BASE DE DATOS ===")
    for t in tablas:
        print(" -", t[0])
    
    print("\n=== REGISTROS EN HISTORIAL ===")
    cursor.execute("SELECT * FROM historial")
    rows = cursor.fetchall()
    
    if len(rows) == 0:
        print("No hay registros en historial")
    else:
        print("Total registros:", len(rows))
        # Obtener nombres de columnas
        cursor.execute("PRAGMA table_info(historial)")
        columnas = [col[1] for col in cursor.fetchall()]
        print("Columnas:", columnas)
        
        print("\nPrimeros 5 registros:")
        for i, row in enumerate(rows[:5]):
            print("\nRegistro", i+1)
            for j, col in enumerate(columnas):
                print("  {}: {}".format(col, row[j]))
    
    conn.close()
    
except Exception as e:
    print("Error:", e)