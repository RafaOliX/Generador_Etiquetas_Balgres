import os
import shutil
import pythoncom
import win32com.client
from datetime import datetime

def regenerar_pdf_con_misma_secuencia(secuencia, producto, formato, empaque, calidad, tono, calibre,
                                      num_cajas, seleccionadora, turno, empaletador, supervisor,
                                      observaciones, pdf_original, plantilla_word, base_dir, server_base):
    """
    Regenera un PDF con los datos corregidos, manteniendo la misma secuencia.
    Guarda el PDF en el servidor (reemplazando el original).
    Retorna la ruta del nuevo PDF.
    """
    import shutil
    import pythoncom
    import win32com.client
    from datetime import datetime
    import os

    temp_dir = os.path.join(base_dir, "temp_admin")
    os.makedirs(temp_dir, exist_ok=True)
    temp_docx = os.path.join(temp_dir, "temp_correccion.docx")
    shutil.copy2(plantilla_word, temp_docx)

    fecha_actual = datetime.now().strftime("%d/%m/%Y")
    codigo_barras = "*{}{}{}{}*".format(producto[:4].upper(), calidad.upper(), str(tono).zfill(2), calibre.upper())
    codigo_barras = codigo_barras.replace(" ", "").replace("_", "")

    valores = {
        'producto_1': producto, 'producto_2': producto,
        'formato_1': formato, 'formato_2': formato,
        'empaque_1': empaque, 'empaque_2': empaque,
        'calidad_1': calidad, 'calidad_2': calidad,
        'tono_1': str(tono), 'tono_2': str(tono),
        'calibre_1': calibre, 'calibre_2': calibre,
        'num_cajas_1': str(num_cajas), 'num_cajas_2': str(num_cajas),
        'fecha_1': fecha_actual, 'fecha_2': fecha_actual,
        'seleccionadora_1': seleccionadora, 'seleccionadora_2': seleccionadora,
        'turno_1': turno, 'turno_2': turno,
        'empaletador_1': empaletador, 'empaletador_2': empaletador,
        'supervisor_1': supervisor, 'supervisor_2': supervisor,
        'observaciones_1': observaciones, 'observaciones_2': observaciones,
        'codigo_1': codigo_barras, 'codigo_2': codigo_barras,
        'secuencia_1': str(secuencia), 'secuencia_2': str(secuencia)
    }

    pdf_path = None
    try:
        pythoncom.CoInitialize()
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(temp_docx)
        try:
            doc.Unprotect()
        except:
            pass
        for control in doc.ContentControls:
            titulo = control.Title
            if titulo and titulo in valores:
                control.LockContentControl = False
                control.LockContents = False
                control.Range.Text = valores[titulo]
        
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S_%f')[:-3]
        nombre_limpio = producto.replace(" ", "_").replace("-", "_").replace("/", "_")
        pdf_filename = "{:04d}_{}_{}_{}_{}_{}_{}_{}.pdf".format(
            secuencia, nombre_limpio[:20], formato, calidad, str(tono), calibre, str(num_cajas), timestamp
        )
        
        # Guardar en el servidor (reemplazar el original)
        pdf_dir = os.path.join(server_base, "reportes", "pdf", datetime.now().strftime('%Y'), datetime.now().strftime('%m'))
        os.makedirs(pdf_dir, exist_ok=True)
        pdf_path = os.path.join(pdf_dir, pdf_filename)
        
        doc.ExportAsFixedFormat(pdf_path, 17)
        doc.Close()
        word.Quit()
        
        # Mover PDF antiguo a carpeta "corregidos" (solo si existe y es diferente)
        if pdf_original and os.path.exists(pdf_original):
            corregidos_dir = os.path.join(pdf_dir, "corregidos")
            os.makedirs(corregidos_dir, exist_ok=True)
            nombre_antiguo = os.path.basename(pdf_original)
            timestamp_ant = datetime.now().strftime('%Y%m%d_%H%M%S')
            shutil.move(pdf_original, os.path.join(corregidos_dir, "{}.antiguo_{}".format(nombre_antiguo, timestamp_ant)))
        
    except Exception as e:
        raise Exception("Error regenerando PDF: {}".format(e))
    finally:
        try:
            doc.Close()
        except:
            pass
        try:
            word.Quit()
        except:
            pass
        pythoncom.CoUninitialize()
        if os.path.exists(temp_docx):
            os.remove(temp_docx)
    
    return pdf_path