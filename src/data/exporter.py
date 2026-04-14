import pandas as pd
from pathlib import Path
from typing import Optional

def export_to_excel(df: pd.DataFrame, output_path: str) -> bool:
    """
    Exporta un DataFrame a un archivo Excel.
    
    Args:
        df (pd.DataFrame): El DataFrame con los datos a exportar.
        output_path (str): La ruta donde se guardará el archivo Excel.
        
    Returns:
        bool: True si la exportación fue exitosa, False en caso contrario.
    """
    try:
        # Asegurarse de que el directorio padre exista
        path = Path(output_path)
        path.parent.mkdir(parents=True, exist_ok=True)
        
        # Opcional: Escribir con un formato amigable usando xlsxwriter si se desea en el futuro
        df.to_excel(output_path, index=False)
        return True
    except Exception as e:
        print(f"Error exportando archivo: {e}")
        return False
