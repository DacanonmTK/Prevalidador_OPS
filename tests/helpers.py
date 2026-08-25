"""Helpers compartidos para construir DataFrames de prueba de una fila 100% válida."""
import pandas as pd

FILA_VALIDA_BASE = {
    "Entidad de la cuenta": "0013",
    "Centro cuenta": "1234",
    "filler": "0",
    "numero de la cuenta": "123456789",
    "tipo": "P",
    "valor ajuste": "100.00",
    "Cuenta a afectar": "A" * 20,
    "Justificacion contable": "ABONOS",
    "Cuentas contables contrapartida": "123456789",
    "Detalle del ajuste realizado": "detalle de prueba",
    "TIPO DE DOCUMENTO": "1",
    "NUMERO DE DOCUMENTO": "999",
    "DIGITO DE VERIFICACION": "1",
    "__archivo_origen": "OPS PRUEBA 01-01-2026.xlsx",
}


def df_de_filas(*filas_parciales):
    """Construye un DataFrame de N filas: cada una es la fila válida base con overrides puntuales."""
    filas = []
    for parcial in filas_parciales:
        fila = FILA_VALIDA_BASE.copy()
        fila.update(parcial)
        filas.append(fila)
    return pd.DataFrame(filas)
