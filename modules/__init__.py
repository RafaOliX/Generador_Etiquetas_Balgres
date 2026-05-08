def __init__(self, root):
    self.root = root
    self.db = Database()
    self.word_gen = WordGenerator()
    
    self.root.title("Balgres - Sistema de Etiquetas")
    self.root.geometry("900x850")
    self.root.configure(bg='#e8f0f8')
    
    self._crear_interfaz()
    self._cargar_datos()
    
    # Iniciar sincronizador automático
    self._iniciar_sincronizador()