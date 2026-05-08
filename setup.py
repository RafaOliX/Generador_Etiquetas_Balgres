"""
Archivo de compilación para py2exe
Genera un .exe que funciona en Windows XP
"""

import sys
import os

# Usar setuptools en lugar de distutils
from setuptools import setup
import py2exe

# Configuración para Windows
sys.argv.append('py2exe')

# Buscar archivos Tcl/Tk necesarios para tkinter
def find_tcl_files():
    tcl_files = []
    python_path = sys.prefix
    tcl_paths = [
        os.path.join(python_path, 'tcl'),
        os.path.join(python_path, 'Lib', 'tcl'),
    ]
    
    for path in tcl_paths:
        if os.path.exists(path):
            for root, dirs, files in os.walk(path):
                for file in files:
                    if file.endswith(('.tcl', '.tm', '.dll')):
                        tcl_files.append(os.path.join(root, file))
    
    return tcl_files

# Verificar que existe la plantilla
if not os.path.exists('plantilla_etiqueta.docx'):
    print("ADVERTENCIA: No se encuentra plantilla_etiqueta.docx")

setup(
    name='Balgres Etiquetas',
    version='1.0',
    description='Sistema de impresion de etiquetas para Balgres',
    
    windows=[{
        'script': 'etiquetas_balgres.py',
        'icon_resources': [],
        'dest_base': 'Balgres_Etiquetas'
    }],
    
    options={
        'py2exe': {
            'bundle_files': 1,
            'compressed': True,
            'optimize': 2,
            'includes': [
                'tkinter',
                'tkinter.ttk',
                'sqlite3',
                'datetime',
                'os',
                'sys',
                'shutil',
                'tempfile',
                'win32com',
                'win32com.client',
                'pythoncom',
            ],
            'excludes': [
                'unittest',
                'email',
                'http',
                'logging',
                'pdb',
                'doctest',
            ],
            'dll_excludes': [
                'w9xpopen.exe',
                'libcrypto-1_1.dll',
                'libssl-1_1.dll',
                'IPHLPAPI.DLL',
                'NSI.dll',
                'WINNSI.DLL',
            ]
        }
    },
    
    data_files=[
        ('.', ['plantilla_etiqueta.docx']) if os.path.exists('plantilla_etiqueta.docx') else [],
    ],
    
    zipfile=None,
)