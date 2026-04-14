import sys
import os

# Asegurar que la ruta base esté en sys.path para importaciones relativas si se ejecuta desde aquí
sys.path.insert(0, os.path.abspath(os.path.dirname(__file__)))

from ui.main_window import AppMainWindow

def main():
    """Punto de entrada principal de la aplicación."""
    # Instanciar y ejecutar la ventana principal (GUI)
    app = AppMainWindow()
    app.mainloop()

if __name__ == "__main__":
    main()
