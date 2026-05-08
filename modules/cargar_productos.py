"""
Script para cargar productos desde un archivo CSV
Ejecutar: C:\Python34\python.exe cargar_productos.py
"""

import sqlite3
import csv
import os

# Ruta de la base de datos en el servidor
DB_PATH = r"\\192.0.0.3\Sistemas\SeleccionEtiquetas\produccion_balgres.db"

def cargar_productos_desde_csv(archivo_csv):
    """Carga productos desde un archivo CSV"""
    
    # Conectar a la base de datos
    conn = sqlite3.connect(DB_PATH)
    cursor = conn.cursor()
    
    # Leer CSV
    with open(archivo_csv, 'r', encoding='utf-8') as f:
        reader = csv.reader(f)
        next(reader)  # Saltar encabezado
        
        contador = 0
        for row in reader:
            # Formato: correspondencia, descripcion, codigo, um, ef, calidad, tono, codigo_compuesto
            descripcion = row[1].strip()
            codigo = row[2].strip()
            calidad = row[5].strip()
            tono = row[6].strip()
            
            # Extraer formato de la descripción (ej: "ACACIA 48X48" -> "48X48")
            if "48X48" in descripcion:
                formato = "48X48"
            elif "36X48" in descripcion:
                formato = "36X48"
            elif "36X36" in descripcion:
                formato = "36X36"
            elif "27X36" in descripcion:
                formato = "27X36"
            elif "20X20" in descripcion:
                formato = "20X20"
            elif "36X72" in descripcion:
                formato = "36X72"
            else:
                formato = "48X48"  # Default
            
            # Insertar producto (evitar duplicados)
            try:
                cursor.execute("""
                    INSERT INTO productos (nombre, formato) 
                    VALUES (?, ?)
                """, (descripcion, formato))
                contador += 1
            except sqlite3.IntegrityError:
                pass  # Producto ya existe
        
        conn.commit()
    
    conn.close()
    print("Productos cargados: {}".format(contador))

if __name__ == "__main__":
    # Crear archivo CSV con tus datos
    print("Este script carga productos desde un archivo CSV")
    print("El archivo debe estar en la misma carpeta y llamarse 'productos.csv'")
    
    csv_file = "productos.csv"
    if os.path.exists(csv_file):
        cargar_productos_desde_csv(csv_file)
    else:
        print("No se encuentra el archivo {}".format(csv_file))
        print("\nCrea un archivo 'productos.csv' con el formato:")
        print("Correspondencia,DESCRIPCION,CODIGO,U.M.,E.F,CALIDAD,TONO,Codigo Compuesto")