import sqlite3

DB_PATH = r'\\192.0.0.3\Sistemas\SeleccionEtiquetas\produccion_balgres.db'

print('Conectando a:', DB_PATH)
conn = sqlite3.connect(DB_PATH)
cursor = conn.cursor()

# Verificar columnas actuales
cursor.execute('PRAGMA table_info(historial)')
columnas = [col[1] for col in cursor.fetchall()]
print('Columnas actuales:', columnas)

if 'numero_secuencia' not in columnas:
    cursor.execute('ALTER TABLE historial ADD COLUMN numero_secuencia INTEGER')
    print('Columna numero_secuencia agregada')
else:
    print('La columna ya existe')

conn.commit()
conn.close()
print('Listo!')
