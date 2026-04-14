import pandas as pd
from pathlib import Path

def read_file(file_path: str) -> pd.DataFrame:
    """
    Lee un archivo Excel (.xlsx, .xls) o CSV y lo convierte a pandas DataFrame.
    """
    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f"El archivo no existe: {file_path}")
        
    ext = path.suffix.lower()
    
    if ext in ['.xlsx', '.xls']:
        return pd.read_excel(file_path)
    elif ext == '.csv':
        return pd.read_csv(file_path)
    else:
        raise ValueError(f"Formato no soportado: {ext}. Solo Excel y CSV.")
