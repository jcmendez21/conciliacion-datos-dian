import sys
import os
import pandas as pd
import time
from pathlib import Path

# Asegurar que importamos desde src
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '../src')))

from core.reconciliator import reconcile_data

def generate_stress_data(num_rows=10000):
    """Genera datos de prueba estresantes"""
    data = []
    # Generar 5000 parejas exactas (10000 filas)
    for i in range(num_rows // 2):
        cuenta = str(1000 + (i % 20)) # 20 cuentas distintas
        tercero = str(50 + (i % 50))  # 50 terceros distintos
        val_usd = float(100.0 + i)
        val_total = val_usd * 4000
        
        # Fila A
        data.append({
            "Cuenta": cuenta, "TERCERO": tercero, 
            "USD": val_usd, "TOTAL": val_total
        })
        # Fila B (Opuesta)
        data.append({
            "Cuenta": cuenta, "TERCERO": tercero, 
            "USD": -val_usd, "TOTAL": -val_total
        })
    return pd.DataFrame(data)

def test_stress_performance():
    print("\n--- INICIANDO TEST DE ESTRÉS (10,000 FILAS) ---")
    df = generate_stress_data(10000)
    
    out_file = "stress_result.xlsx"
    
    start_time = time.time()
    success, msg = reconcile_data(df, out_file)
    end_time = time.time()
    
    duration = end_time - start_time
    print(f"Resultado: {msg}")
    print(f"Tiempo total: {duration:.2f} segundos")
    
    if os.path.exists(out_file):
        os.remove(out_file)
        
    assert success is True
    assert duration < 10.0, f"El proceso tomó demasiado tiempo: {duration:.2f}s"
    print("--- TEST DE ESTRÉS COMPLETADO EXITOSAMENTE ---")

if __name__ == "__main__":
    test_stress_performance()
