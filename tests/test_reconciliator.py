import sys
import os
import pandas as pd
import pytest

# Asegurar que importamos desde src
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '../src')))

from core.reconciliator import reconcile_data

def test_reconcile_data_success(tmp_path):
    # Arrange
    # Data simple que las sumas en USD y TOTAL den 0.0 para crear un "Grupo Exacto"
    df_test = pd.DataFrame({
        "Cuenta": ["1105", "1105"], 
        "TERCERO": ["123", "123"],
        "USD": [100.0, -100.0],
        "TOTAL": [400000.0, -400000.0]
    })
    
    out_file = tmp_path / "resultado.xlsx"
    
    # Act
    success, msg = reconcile_data(df_test, str(out_file))
    
    # Assert
    assert success is True
    assert "Grupos exactos: 1" in msg
    assert out_file.exists()
