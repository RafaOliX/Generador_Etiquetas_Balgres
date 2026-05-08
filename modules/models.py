"""
Modelos de datos para la aplicación
Compatible con Python 3.4
"""

from datetime import datetime
from .config import Config

class Producto:
    """Modelo de producto"""
    def __init__(self, nombre, formato="48X48", empaque="STANDARD"):
        self.nombre = nombre
        self.formato = formato
        self.empaque = empaque

class EtiquetaData:
    def __init__(self, producto, formato, empaque, calidad, tono, calibre, num_cajas,
                 seleccionadora="", turno="", empaletador="", supervisor="", observaciones="",
                 codigo_producto=""):   # <-- nuevo parámetro
        self.producto = producto
        self.formato = formato
        self.empaque = empaque
        self.calidad = calidad
        self.tono = tono
        self.calibre = calibre
        self.num_cajas = num_cajas
        self.seleccionadora = seleccionadora
        self.turno = turno
        self.empaletador = empaletador
        self.supervisor = supervisor
        self.observaciones = observaciones
        self.codigo_producto = codigo_producto   # <-- guardar

    @property
    def codigo_barras(self):
        """Genera código de barras con asteriscos: *CODIGO+EMPAQUE+CALIDAD+TONO* (sin calibre)"""
        # Usar el código del producto si existe, sino usar primeras letras del nombre
        if self.codigo_producto:
            codigo_base = self.codigo_producto
        else:
            codigo_base = self.producto[:8].upper().replace(" ", "")
        
        # Formato: {base}{empaque}{calidad}{tono(2 dígitos)}  (sin calibre)
        codigo = "{}{}{}{:02d}".format(
            codigo_base,
            self.empaque.upper(),
            self.calidad.upper(),
            self.tono
        )
        # Limpiar caracteres no permitidos (solo letras mayúsculas, números, guiones)
        codigo = "".join(c for c in codigo if c.isalnum() or c == '-')
        # Envolver con asteriscos
        return "*{}*".format(codigo)
    
    @property
    def fecha_actual(self):
        return datetime.now().strftime("%d/%m/%Y")
    
    
    def calcular_metraje(self):
        """Calcula el metraje total basado en el empaque"""
        # Diccionario directo con todos los valores
        empaques = {
            "BA": {"mtx_caja": 2.3, "metros_x_pal": 110.4, "cajas_por_paleta": 48},
            "GC": {"mtx_caja": 1.55, "metros_x_pal": 117.8, "cajas_por_paleta": 76},
            "GK": {"mtx_caja": 1.7, "metros_x_pal": 129.2, "cajas_por_paleta": 76},
            "GO": {"mtx_caja": 2.0, "metros_x_pal": 114.0, "cajas_por_paleta": 57},
            "GP": {"mtx_caja": 1.89, "metros_x_pal": 107.73, "cajas_por_paleta": 57},
            "IO": {"mtx_caja": 1.3, "metros_x_pal": 130.0, "cajas_por_paleta": 100},
            "NA": {"mtx_caja": 1.45, "metros_x_pal": 69.6, "cajas_por_paleta": 48},
            "WA": {"mtx_caja": 1.83, "metros_x_pal": 87.84, "cajas_por_paleta": 48},
            "WD": {"mtx_caja": 1.56, "metros_x_pal": 74.88, "cajas_por_paleta": 48},
            "WO": {"mtx_caja": 1.73, "metros_x_pal": 124.56, "cajas_por_paleta": 72},
            "14": {"mtx_caja": 1.45, "metros_x_pal": 78.3, "cajas_por_paleta": 54},
            "15": {"mtx_caja": 1.26, "metros_x_pal": 56.7, "cajas_por_paleta": 45},
            "16": {"mtx_caja": 1.45, "metros_x_pal": 69.6, "cajas_por_paleta": 48},
            "25": {"mtx_caja": 1.6, "metros_x_pal": 51.2, "cajas_por_paleta": 32},
            "41": {"mtx_caja": 1.32, "metros_x_pal": 105.6, "cajas_por_paleta": 80},
            "43": {"mtx_caja": 1.6, "metros_x_pal": 51.2, "cajas_por_paleta": 32},
            "47": {"mtx_caja": 1.23, "metros_x_pal": 68.88, "cajas_por_paleta": 56},
            "55": {"mtx_caja": 1.92, "metros_x_pal": 76.8, "cajas_por_paleta": 40},
            "WZ": {"mtx_caja": 2.076, "metros_x_pal": 124.56, "cajas_por_paleta": 60},
            "CX": {"mtx_caja": 2.33, "metros_x_pal": 111.84, "cajas_por_paleta": 48},
            "CH": {"mtx_caja": 2.33, "metros_x_pal": 84.88, "cajas_por_paleta": 36},
        }
        
        info = empaques.get(self.empaque, None)
        if info:
            cajas_por_paleta = info["cajas_por_paleta"]
            mtx_caja = info["mtx_caja"]
            metros_x_pal = info["metros_x_pal"]
            
            paletas = self.num_cajas // cajas_por_paleta
            cajas_sueltas = self.num_cajas % cajas_por_paleta
            
            total_metros = (paletas * metros_x_pal) + (cajas_sueltas * mtx_caja)
            
            return {
                "empaque": self.empaque,
                "mtx_caja": mtx_caja,
                "metros_x_pal": metros_x_pal,
                "cajas_por_paleta": cajas_por_paleta,
                "paletas": paletas,
                "cajas_sueltas": cajas_sueltas,
                "num_cajas": self.num_cajas,
                "total_metros": total_metros
            }
        return None
    
    def to_dict(self):
        """Convierte a diccionario para reemplazos en Word"""
        return {
            'secuencia_1': '0',  # Se actualizará después
            'secuencia_2': '0',
            'producto_1': self.producto,
            'producto_2': self.producto,
            'formato_1': self.formato,
            'formato_2': self.formato,
            'empaque_1': self.empaque,
            'empaque_2': self.empaque,
            'calidad_1': self.calidad,
            'calidad_2': self.calidad,
            'tono_1': str(self.tono),
            'tono_2': str(self.tono),
            'calibre_1': self.calibre,
            'calibre_2': self.calibre,
            'num_cajas_1': str(self.num_cajas),
            'num_cajas_2': str(self.num_cajas),
            'fecha_1': self.fecha_actual,
            'fecha_2': self.fecha_actual,
            'seleccionadora_1': self.seleccionadora or "_________________",
            'seleccionadora_2': self.seleccionadora or "_________________",
            'turno_1': self.turno or "_________________",
            'turno_2': self.turno or "_________________",
            'empaletador_1': self.empaletador or "_______________",
            'empaletador_2': self.empaletador or "_______________",
            'supervisor_1': self.supervisor or "_________________",
            'supervisor_2': self.supervisor or "_________________",
            'observaciones_1': self.observaciones or "___________________",
            'observaciones_2': self.observaciones or "___________________",
            'codigo_1': self.codigo_barras,
            'codigo_2': self.codigo_barras,
        }

class HistorialRegistro:
    """Registro de historial"""
    def __init__(self, fecha, producto, formato, empaque, calidad, tono, calibre, 
                 num_cajas, seleccionadora, turno, empaletador, supervisor, 
                 observaciones, metros_totales, pdf_path, operador=""):
        self.fecha = fecha
        self.producto = producto
        self.formato = formato
        self.empaque = empaque
        self.calidad = calidad
        self.tono = tono
        self.calibre = calibre
        self.num_cajas = num_cajas
        self.seleccionadora = seleccionadora
        self.turno = turno
        self.empaletador = empaletador
        self.supervisor = supervisor
        self.observaciones = observaciones
        self.metros_totales = metros_totales
        self.pdf_path = pdf_path
        self.operador = operador

    def to_dict(self):
        """Convierte a diccionario para reemplazos en Word"""
        metraje = self.calcular_metraje()
        return {
            'secuencia_1': '0',  # Se actualizará después
            'secuencia_2': '0',
            'producto_1': self.producto,
            'producto_2': self.producto,
            # ... resto de campos
    }