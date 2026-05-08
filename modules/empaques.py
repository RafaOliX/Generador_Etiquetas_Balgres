"""
Tabla de empaques - EDITABLE
Puedes agregar, modificar o eliminar empaques sin recompilar
"""

# Estructura: {codigo: {"mtx_caja": float, "metros_x_pal": float, "metros": float}}
EMPAQUES = {
    "BA": {"mtx_caja": 2.3, "metros_x_pal": 110.4, "metros": 112.7},
    "GC": {"mtx_caja": 1.55, "metros_x_pal": 117.8, "metros": 119.35},
    "GK": {"mtx_caja": 1.7, "metros_x_pal": 129.2, "metros": 130.9},
    "GO": {"mtx_caja": 2.0, "metros_x_pal": 114.0, "metros": 116.0},
    "GP": {"mtx_caja": 1.89, "metros_x_pal": 107.73, "metros": 109.62},
    "IO": {"mtx_caja": 1.3, "metros_x_pal": 130.0, "metros": 131.3},
    "NA": {"mtx_caja": 1.45, "metros_x_pal": 69.6, "metros": 71.05},
    "WA": {"mtx_caja": 1.83, "metros_x_pal": 87.84, "metros": 89.67},
    "WD": {"mtx_caja": 1.56, "metros_x_pal": 74.88, "metros": 76.44},
    "WO": {"mtx_caja": 1.73, "metros_x_pal": 124.56, "metros": 126.29},
    "14": {"mtx_caja": 1.45, "metros_x_pal": 78.3, "metros": 79.75},
    "15": {"mtx_caja": 1.26, "metros_x_pal": 56.7, "metros": 57.96},
    "16": {"mtx_caja": 1.45, "metros_x_pal": 69.6, "metros": 71.05},
    "25": {"mtx_caja": 1.6, "metros_x_pal": 51.2, "metros": 52.8},
    "41": {"mtx_caja": 1.32, "metros_x_pal": 105.6, "metros": 106.92},
    "43": {"mtx_caja": 1.6, "metros_x_pal": 51.2, "metros": 52.8},
    "47": {"mtx_caja": 1.23, "metros_x_pal": 68.88, "metros": 70.11},
    "55": {"mtx_caja": 1.92, "metros_x_pal": 76.8, "metros": 78.72},
    "WZ": {"mtx_caja": 2.076, "metros_x_pal": 124.56, "metros": 126.636},
    "CX": {"mtx_caja": 2.33, "metros_x_pal": 111.84, "metros": 114.17},
    "CH": {"mtx_caja": 2.33, "metros_x_pal": 84.88, "metros": 87.21},
}

def get_empaque_info(codigo):
    """Devuelve la información de un empaque"""
    return EMPAQUES.get(codigo, None)

def get_lista_empaques():
    """Devuelve la lista de códigos de empaque"""
    return sorted(EMPAQUES.keys())