cd C:\Users\RafaelO\papeletas_seleccion
echo import sqlite3 > verificar.py
echo conn = sqlite3.connect(r'\\192.0.0.3\Sistemas\SeleccionEtiquetas\produccion_balgres.db') >> verificar.py
echo cursor = conn.cursor() >> verificar.py
echo cursor.execute('SELECT numero_secuencia, producto, estado FROM historial') >> verificar.py
echo rows = cursor.fetchall() >> verificar.py
echo print('Total registros:', len(rows)) >> verificar.py
echo for r in rows: >> verificar.py
echo     print(r[0], r[1], r[2]) >> verificar.py
echo conn.close() >> verificar.py