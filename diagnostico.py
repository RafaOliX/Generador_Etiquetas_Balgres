import win32com.client
import pythoncom

pythoncom.CoInitialize()
word = win32com.client.Dispatch("Word.Application")
word.Visible = True

doc = word.Documents.Open(r"C:\Balgres_Etiquetas\plantilla_etiqueta.docx")

print("\n=== LISTA DE CONTROLES EN LA PLANTILLA ===")
controles = doc.ContentControls
print("Total de controles: {}".format(controles.Count))

for i in range(1, controles.Count + 1):
    control = controles(i)
    titulo = control.Title
    print("{}. Título: '{}'".format(i, titulo))

input("\nPresiona Enter para cerrar Word...")

doc.Close()
word.Quit()
pythoncom.CoUninitialize()