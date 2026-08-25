"""Prueba de integración de validador/reportes.py: exportar_errores() escribe
el Excel de errores con el offset de fila +8 (para que coincida con el número
de fila real en el Excel original) y siempre lanza una excepción."""
import pandas as pd
import pytest
from openpyxl import load_workbook

from validador.reportes import exportar_errores


def test_exportar_errores_escribe_con_offset_y_lanza(tmp_path):
    # Fila de índice 5 en el DataFrame -> debe reportarse como fila 13 (5 + 8).
    df = pd.DataFrame({"campo_evento": ["TIPO"], "descripcion": ["X"]}, index=[5])
    ruta = tmp_path / "errores.xlsx"

    with pytest.raises(Exception, match="mensaje de prueba"):
        exportar_errores(df, str(ruta), "mensaje de prueba", sheet_name="Hoja")

    assert ruta.exists()
    wb = load_workbook(ruta)
    ws = wb["Hoja"]
    assert ws.cell(row=1, column=1).value == "Fila en Excel"
    assert ws.cell(row=2, column=1).value == 13
