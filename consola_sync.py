"""
CONSOLA DE SINCRONIZACIÓN BALGRES
Permite ver y controlar la sincronización entre local y servidor
Ejecutar: C:\Python34\python.exe consola_sync.py
"""

import os
import sys
import sqlite3
import shutil
from datetime import datetime

# ==================== CONFIGURACION ====================
# Ruta de la base de datos local
LOCAL_DB = r"C:\Balgres_Etiquetas\data\produccion_balgres.db"

# Ruta del servidor
SERVER_BASE = r"\\192.0.0.3\Sistemas\SeleccionEtiquetas"
SERVER_DB = os.path.join(SERVER_BASE, "produccion_balgres.db")

def limpiar_pantalla():
    os.system('cls' if os.name == 'nt' else 'clear')

def verificar_conexion():
    """Verifica si hay conexión al servidor"""
    if os.path.exists(SERVER_BASE):
        return True, "Conectado al servidor"
    return False, "Sin conexion al servidor"

def mostrar_estadisticas():
    """Muestra estadísticas de la base de datos local"""
    if not os.path.exists(LOCAL_DB):
        print("Base de datos local no encontrada")
        return
    
    conn = sqlite3.connect(LOCAL_DB)
    cursor = conn.cursor()
    
    cursor.execute("SELECT COUNT(*) FROM historial")
    total = cursor.fetchone()[0]
    
    cursor.execute("SELECT COUNT(*) FROM historial WHERE estado = 'PENDIENTE' OR estado IS NULL")
    pendientes = cursor.fetchone()[0]
    
    cursor.execute("SELECT COUNT(*) FROM historial WHERE estado = 'VALIDADO'")
    validados = cursor.fetchone()[0]
    
    cursor.execute("SELECT COUNT(*) FROM historial WHERE estado = 'RECHAZADO'")
    rechazados = cursor.fetchone()[0]
    
    cursor.execute("SELECT MAX(numero_secuencia) FROM historial")
    ultima = cursor.fetchone()[0] or 0
    
    conn.close()
    
    print("\n" + "="*50)
    print("ESTADISTICAS LOCALES")
    print("="*50)
    print("Total registros:     {}".format(total))
    print("Pendientes:          {}".format(pendientes))
    print("Validados:           {}".format(validados))
    print("Rechazados:          {}".format(rechazados))
    print("Ultima secuencia:    {}".format(ultima))
    print("="*50)

def mostrar_pendientes():
    """Muestra los registros pendientes"""
    if not os.path.exists(LOCAL_DB):
        print("Base de datos local no encontrada")
        return
    
    conn = sqlite3.connect(LOCAL_DB)
    cursor = conn.cursor()
    
    cursor.execute("""
        SELECT numero_secuencia, fecha, producto, formato, num_cajas 
        FROM historial 
        WHERE estado = 'PENDIENTE' OR estado IS NULL
        ORDER BY fecha DESC
        LIMIT 20
    """)
    
    pendientes = cursor.fetchall()
    conn.close()
    
    if not pendientes:
        print("\nNo hay registros pendientes")
        return
    
    print("\n" + "="*80)
    print("REGISTROS PENDIENTES (ultimos 20)")
    print("="*80)
    print("{:<12} {:<20} {:<30} {:<10} {:<10}".format("Secuencia", "Fecha", "Producto", "Formato", "Cajas"))
    print("-"*80)
    
    for p in pendientes:
        print("{:<12} {:<20} {:<30} {:<10} {:<10}".format(p[0], p[1], p[2][:28], p[3], p[4]))
    
    print("="*80)

def sincronizar_local_a_servidor():
    """Sincroniza datos locales al servidor"""
    conectado, msg = verificar_conexion()
    if not conectado:
        print("\nERROR: {}".format(msg))
        return False
    
    if not os.path.exists(LOCAL_DB):
        print("\nERROR: Base de datos local no encontrada")
        return False
    
    try:
        # Crear directorio en servidor si no existe
        os.makedirs(os.path.dirname(SERVER_DB), exist_ok=True)
        
        # Copiar base de datos
        shutil.copy2(LOCAL_DB, SERVER_DB)
        print("\n✓ Base de datos copiada al servidor")
        print("  Origen:  {}".format(LOCAL_DB))
        print("  Destino: {}".format(SERVER_DB))
        return True
    except Exception as e:
        print("\nERROR: {}".format(str(e)))
        return False

def sincronizar_servidor_a_local():
    """Sincroniza datos del servidor a local"""
    conectado, msg = verificar_conexion()
    if not conectado:
        print("\nERROR: {}".format(msg))
        return False
    
    if not os.path.exists(SERVER_DB):
        print("\nERROR: Base de datos en servidor no encontrada")
        return False
    
    try:
        # Hacer backup de la base local
        if os.path.exists(LOCAL_DB):
            backup = LOCAL_DB.replace(".db", "_backup_{}.db".format(datetime.now().strftime('%Y%m%d_%H%M%S')))
            shutil.copy2(LOCAL_DB, backup)
            print("\nBackup local creado: {}".format(backup))
        
        # Copiar desde servidor
        shutil.copy2(SERVER_DB, LOCAL_DB)
        print("\n✓ Base de datos descargada del servidor")
        print("  Origen:  {}".format(SERVER_DB))
        print("  Destino: {}".format(LOCAL_DB))
        return True
    except Exception as e:
        print("\nERROR: {}".format(str(e)))
        return False

def validar_registro(secuencia, validador):
    """Valida un registro manualmente"""
    if not os.path.exists(LOCAL_DB):
        print("Base de datos local no encontrada")
        return
    
    conn = sqlite3.connect(LOCAL_DB)
    cursor = conn.cursor()
    
    cursor.execute("""
        UPDATE historial 
        SET estado = 'VALIDADO', 
            validado_por = ?, 
            fecha_validacion = ?
        WHERE numero_secuencia = ? AND (estado = 'PENDIENTE' OR estado IS NULL)
    """, (validador, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), secuencia))
    
    if cursor.rowcount > 0:
        conn.commit()
        print("\n✓ Registro {} validado por {}".format(secuencia, validador))
    else:
        print("\n✗ Registro {} no encontrado o ya validado".format(secuencia))
    
    conn.close()

def menu():
    print("\n" + "="*50)
    print("CONSOLA DE SINCRONIZACION BALGRES")
    print("="*50)
    print("1. Ver estadisticas")
    print("2. Ver registros pendientes")
    print("3. Sincronizar LOCAL -> SERVIDOR")
    print("4. Sincronizar SERVIDOR -> LOCAL")
    print("5. Validar un registro manualmente")
    print("6. Ver estado de conexion")
    print("0. Salir")
    print("-"*50)

def main():
    while True:
        limpiar_pantalla()
        menu()
        
        opcion = input("\nSeleccione una opcion: ").strip()
        
        if opcion == "1":
            mostrar_estadisticas()
            input("\nPresione Enter para continuar...")
        
        elif opcion == "2":
            mostrar_pendientes()
            input("\nPresione Enter para continuar...")
        
        elif opcion == "3":
            print("\n" + "="*50)
            print("SINCRONIZAR LOCAL -> SERVIDOR")
            print("="*50)
            sincronizar_local_a_servidor()
            input("\nPresione Enter para continuar...")
        
        elif opcion == "4":
            print("\n" + "="*50)
            print("SINCRONIZAR SERVIDOR -> LOCAL")
            print("="*50)
            sincronizar_servidor_a_local()
            input("\nPresione Enter para continuar...")
        
        elif opcion == "5":
            print("\n" + "="*50)
            print("VALIDAR REGISTRO")
            print("="*50)
            mostrar_pendientes()
            secuencia = input("\nIngrese el numero de secuencia a validar: ").strip()
            if secuencia.isdigit():
                validador = input("Ingrese su nombre: ").strip()
                if validador:
                    validar_registro(int(secuencia), validador)
            else:
                print("\nNumero de secuencia invalido")
            input("\nPresione Enter para continuar...")
        
        elif opcion == "6":
            conectado, msg = verificar_conexion()
            print("\n" + "="*50)
            print("ESTADO DE CONEXION")
            print("="*50)
            print("Estado: {}".format(msg))
            if conectado:
                print("Servidor: {}".format(SERVER_BASE))
            input("\nPresione Enter para continuar...")
        
        elif opcion == "0":
            print("\nHasta luego!")
            break
        
        else:
            print("\nOpcion invalida")
            input("\nPresione Enter para continuar...")

if __name__ == "__main__":
    main()