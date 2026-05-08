# main.py
import sys
import os
sys.path.insert(0, os.path.dirname(__file__))

from ui import AdminApp  
import tkinter as tk

if __name__ == "__main__":
    root = tk.Tk()
    app = AdminApp(root)
    root.mainloop()