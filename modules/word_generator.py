# word_generator.py completo y optimizado para Windows XP

import os
import shutil
import time
import pythoncom
import win32com.client
import gc
from datetime import datetime
from .config import Config


class WordGenerator:
    """Genera etiquetas usando Microsoft Word (una instancia por uso)"""
    
    def generar_etiqueta(self, data):
        """Genera la etiqueta y devuelve (pdf_path, numero_secuencia). Cada llamada es independiente."""
        pythoncom.CoInitialize()
        word = None
        doc = None
        pdf_path = ""
        numero_secuencia = 0
        
        try:
            from .database import Database
            db = Database()
            numero_secuencia = db.get_siguiente_numero()
            db.close()
            print("DEBUG - Secuencia obtenida: {}".format(numero_secuencia))

            if not os.path.exists(Config.PLANTILLA_WORD):
                raise Exception("Plantilla no encontrada: {}".format(Config.PLANTILLA_WORD))

            temp_docx = os.path.join(Config.TEMP_DIR, 'temp_etiqueta.docx')
            if not os.path.exists(Config.TEMP_DIR):
                os.makedirs(Config.TEMP_DIR)
            shutil.copy2(Config.PLANTILLA_WORD, temp_docx)

            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            doc = word.Documents.Open(temp_docx)

            try:
                doc.Unprotect()
            except:
                pass

            valores = data.to_dict()
            valores['secuencia_1'] = str(numero_secuencia)
            valores['secuencia_2'] = str(numero_secuencia)

            for control in doc.ContentControls:
                titulo = control.Title
                if titulo and titulo in valores:
                    try:
                        control.LockContentControl = False
                        control.LockContents = False
                        control.Range.Text = valores[titulo]
                    except Exception as e:
                        print("Error en control {}: {}".format(titulo, e))

            pdf_path = self._guardar_pdf(doc, data.producto, data, numero_secuencia)
            print("PDF generado: {}".format(pdf_path))
            
            return pdf_path, numero_secuencia

        except Exception as e:
            print("ERROR en generar_etiqueta: {}".format(str(e)))
            import traceback
            traceback.print_exc()
            return "", 0

        finally:
            if doc:
                try:
                    doc.Close(SaveChanges=False)
                except:
                    pass
            if word:
                try:
                    word.Quit()
                except:
                    pass
            time.sleep(0.1)
            pythoncom.CoUninitialize()
            gc.collect()  # Forzar liberación de memoria

    def _guardar_pdf(self, doc, producto, data, numero_secuencia):
        """Guarda el documento como PDF sin mostrar diálogos"""
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S_%f')[:-3]
        nombre_limpio = producto.replace(" ", "_").replace("-", "_").replace("/", "_")
        
        pdf_filename = "{:04d}_{}_{}_{}_{}_{}_{}_{}.pdf".format(
            numero_secuencia, nombre_limpio[:20], data.formato, data.calidad,
            str(data.tono), data.calibre if data.calibre else "X",
            str(data.num_cajas), timestamp
        )
        
        pdf_local_dir = os.path.join(Config.BASE_DIR, "reportes", "pdf")
        if not os.path.exists(pdf_local_dir):
            os.makedirs(pdf_local_dir)
        pdf_path_local = os.path.join(pdf_local_dir, pdf_filename)
        
        if os.path.exists(pdf_path_local):
            os.remove(pdf_path_local)
        
        try:
            doc.SaveAs(pdf_path_local, FileFormat=17)
            print("PDF guardado en LOCAL: {}".format(pdf_path_local))
        except Exception as e:
            print("Error al guardar PDF: {}".format(e))
            raise
        
        try:
            carpeta_anio = str(datetime.now().year)
            carpeta_mes = str(datetime.now().month).zfill(2)
            pdf_server_dir = os.path.join(Config.SERVER_BASE, "reportes", "pdf", carpeta_anio, carpeta_mes)
            if not os.path.exists(pdf_server_dir):
                os.makedirs(pdf_server_dir)
            pdf_path_server = os.path.join(pdf_server_dir, pdf_filename)
            shutil.copy2(pdf_path_local, pdf_path_server)
        except Exception as e:
            print("No se pudo copiar al servidor: {}".format(e))
        
        return pdf_path_local

    def limpiar_temp_dir(self):
        """Elimina archivos temporales antiguos (más de 1 hora)"""
        temp_dir = Config.TEMP_DIR
        if not os.path.exists(temp_dir):
            return
        ahora = time.time()
        eliminados = 0
        for archivo in os.listdir(temp_dir):
            ruta = os.path.join(temp_dir, archivo)
            if os.path.isfile(ruta):
                if ahora - os.path.getmtime(ruta) > 3600:
                    try:
                        os.remove(ruta)
                        eliminados += 1
                    except:
                        pass
        if eliminados > 0:
            print("Limpieza automática: {} archivos eliminados".format(eliminados))

    def generar_pdf_temporal(self, data):
        """Genera el PDF con un nombre temporal (sin número de secuencia) y devuelve la ruta del archivo."""
        pythoncom.CoInitialize()
        word = None
        doc = None
        pdf_temp_path = None
        try:
            if not os.path.exists(Config.PLANTILLA_WORD):
                raise Exception("Plantilla no encontrada: {}".format(Config.PLANTILLA_WORD))

            temp_docx = os.path.join(Config.TEMP_DIR, 'temp_etiqueta.docx')
            if not os.path.exists(Config.TEMP_DIR):
                os.makedirs(Config.TEMP_DIR)
            shutil.copy2(Config.PLANTILLA_WORD, temp_docx)

            word = win32com.client.Dispatch("Word.Application")
            word.Visible = Config.WORD_VISIBLE
            word.DisplayAlerts = 0
            doc = word.Documents.Open(temp_docx)

            try:
                doc.Unprotect()
            except:
                pass

            valores = data.to_dict()
            valores['secuencia_1'] = "0"
            valores['secuencia_2'] = "0"

            for control in doc.ContentControls:
                titulo = control.Title
                if titulo and titulo in valores:
                    control.LockContentControl = False
                    control.LockContents = False
                    control.Range.Text = valores[titulo]

            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S_%f')[:-3]
            pdf_temp_filename = "temp_{}.pdf".format(timestamp)
            pdf_temp_dir = os.path.join(Config.BASE_DIR, "reportes", "pdf", "temp")
            if not os.path.exists(pdf_temp_dir):
                os.makedirs(pdf_temp_dir)
            pdf_temp_path = os.path.join(pdf_temp_dir, pdf_temp_filename)

            doc.SaveAs(pdf_temp_path, FileFormat=17)
            print("PDF temporal guardado: {}".format(pdf_temp_path))
            return pdf_temp_path

        except Exception as e:
            print("Error generando PDF temporal: {}".format(e))
            raise
        finally:
            if doc:
                try:
                    doc.Close(SaveChanges=False)
                except:
                    pass
            if word:
                try:
                    word.Quit()
                except:
                    pass
            time.sleep(0.3)
            pythoncom.CoUninitialize()

    def generar_etiqueta_con_numero(self, data, numero_secuencia):
        import pythoncom
        import win32com.client
        import shutil
        import time
        import uuid
        import gc
        from datetime import datetime

        pythoncom.CoInitialize()
        word = None
        doc = None
        pdf_path = ""

        try:
            if not os.path.exists(Config.PLANTILLA_WORD):
                raise Exception("Plantilla no encontrada: {}".format(Config.PLANTILLA_WORD))

            temp_dir = Config.TEMP_DIR
            if not os.path.exists(temp_dir):
                os.makedirs(temp_dir, exist_ok=True)

            temp_filename = "temp_{}_{}.docx".format(datetime.now().strftime('%Y%m%d_%H%M%S'), uuid.uuid4().hex[:6])
            temp_docx = os.path.join(temp_dir, temp_filename)

            if os.path.exists(temp_docx):
                try:
                    os.remove(temp_docx)
                except:
                    pass

            shutil.copy2(Config.PLANTILLA_WORD, temp_docx)
            print("Plantilla copiada a temporal:", temp_docx)

            word = win32com.client.Dispatch("Word.Application")
            word.Visible = Config.WORD_VISIBLE
            word.DisplayAlerts = 0
            doc = word.Documents.Open(temp_docx)

            try:
                doc.Unprotect()
            except:
                pass

            valores = data.to_dict()
            valores['secuencia_1'] = str(numero_secuencia)
            valores['secuencia_2'] = str(numero_secuencia)

            for control in doc.ContentControls:
                titulo = control.Title
                if titulo and titulo in valores:
                    control.LockContentControl = False
                    control.LockContents = False
                    control.Range.Text = valores[titulo]

            pdf_path = self._guardar_pdf(doc, data.producto, data, numero_secuencia)
            
            # Limpieza automática cada 20 generaciones
            if not hasattr(WordGenerator, '_contador_gen'):
                WordGenerator._contador_gen = 0
            WordGenerator._contador_gen += 1
            if WordGenerator._contador_gen >= 20:
                self.limpiar_temp_dir()
                WordGenerator._contador_gen = 0
            
            return pdf_path

        except Exception as e:
            print("Error generando PDF con número:", e)
            raise
        finally:
            if doc:
                try:
                    doc.Close(SaveChanges=False)
                except:
                    pass
            if word:
                try:
                    word.Quit()
                except:
                    pass
            time.sleep(0.3)
            pythoncom.CoUninitialize()
            if os.path.exists(temp_docx):
                try:
                    os.remove(temp_docx)
                except:
                    pass
            gc.collect()  # Liberar memoria