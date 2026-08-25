"""Pruebas de validador/montos_mayores.py, incluida la regresión del fix
errors="coerce" (un valor no numérico en 'valor ajuste' no debe crashear)."""
import pandas as pd

from validador.montos_mayores import montos_mayores


def test_montos_mayores_agrupa_y_filtra_por_umbral(tmp_path):
    df = pd.DataFrame({
        "numero de la cuenta": ["123456789", "123456789", "223456789"],
        "valor ajuste": ["2000000", "2000000", "500"],
    })
    ruta_salida = tmp_path / "montos_mayores.xlsx"

    resultado = montos_mayores(df, 3000000, str(ruta_salida), "comentario de prueba")

    assert list(resultado["numero de la cuenta"]) == ["123456789"]
    assert ruta_salida.exists()


def test_montos_mayores_sin_superar_umbral_no_genera_archivo(tmp_path):
    df = pd.DataFrame({
        "numero de la cuenta": ["123456789"],
        "valor ajuste": ["100"],
    })
    ruta_salida = tmp_path / "montos_mayores.xlsx"

    resultado = montos_mayores(df, 3000000, str(ruta_salida), "comentario de prueba")

    assert resultado.empty
    assert not ruta_salida.exists()


def test_montos_mayores_valor_no_numerico_no_crashea(tmp_path):
    # Regresión: antes del fix, un valor no numérico en 'valor ajuste' hacía
    # que pd.to_numeric() lanzara ValueError sin control.
    df = pd.DataFrame({
        "numero de la cuenta": ["123456789", "123456789"],
        "valor ajuste": ["4000000", "no-es-un-numero"],
    })
    ruta_salida = tmp_path / "montos_mayores.xlsx"

    resultado = montos_mayores(df, 3000000, str(ruta_salida), "comentario de prueba")

    # El valor basura se excluye de la suma (NaN), el resto se procesa normal.
    assert list(resultado["numero de la cuenta"]) == ["123456789"]
