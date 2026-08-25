"""Pruebas de validador/carga.py: validación de columnas, recorte de footer
dinámico, y una integración liviana de obtener_datos() con archivos .xlsx
reales en tmp_path (sin tocar C:\\Prevalidador)."""
import pandas as pd
import pytest
from openpyxl import Workbook

from Configuracion_parametros import Campos_a_validar
from validador.carga import validar_columnas, recortar_footer_dinamico, obtener_datos


# ---------------------------------------------------------------------------
# validar_columnas
# ---------------------------------------------------------------------------

def test_validar_columnas_exacto_no_lanza():
    df = pd.DataFrame(columns=Campos_a_validar)
    validar_columnas(df, "archivo_prueba.xlsx")  # no debe lanzar


def test_validar_columnas_faltante_lanza_error_critico():
    columnas = [c for c in Campos_a_validar if c != "tipo"]
    df = pd.DataFrame(columns=columnas)
    with pytest.raises(Exception, match="ERROR CRÍTICO"):
        validar_columnas(df, "archivo_prueba.xlsx")


def test_validar_columnas_extra_lanza_advertencia():
    # La columna extra debe ir ANTES de "DIGITO DE VERIFICACION": todo lo que
    # esté después de esa columna límite se ignora a propósito (columnas de
    # relleno al final del archivo no se consideran extras).
    columnas = list(Campos_a_validar[:-1]) + ["Columna Sorpresa"] + [Campos_a_validar[-1]]
    df = pd.DataFrame(columns=columnas)
    with pytest.raises(Exception, match="Advertencia"):
        validar_columnas(df, "archivo_prueba.xlsx")


# ---------------------------------------------------------------------------
# recortar_footer_dinamico
# ---------------------------------------------------------------------------

def test_recortar_footer_descarta_filas_finales_sin_datos():
    df = pd.DataFrame({
        "Entidad de la cuenta": ["0013", "0013", ""],
        "Centro cuenta": ["1234", "1234", ""],
        "numero de la cuenta": ["123456789", "123456789", ""],
        "tipo": ["P", "N", "Total:"],
    })
    resultado = recortar_footer_dinamico(df)
    assert len(resultado) == 2


def test_recortar_footer_conserva_fila_final_con_suficientes_datos():
    df = pd.DataFrame({
        "Entidad de la cuenta": ["0013", "0013"],
        "Centro cuenta": ["1234", "1234"],
        "numero de la cuenta": ["123456789", "123456789"],
        "tipo": ["P", "N"],
    })
    resultado = recortar_footer_dinamico(df)
    assert len(resultado) == 2


# ---------------------------------------------------------------------------
# obtener_datos (integración liviana con archivos .xlsx reales en tmp_path)
# ---------------------------------------------------------------------------

def _escribir_xlsx_prueba(ruta, fila_datos):
    wb = Workbook()
    ws = wb.active
    for _ in range(6):
        ws.append([])  # 6 filas antes del encabezado (skiprows=6)
    ws.append(Campos_a_validar)
    ws.append(fila_datos)
    wb.save(ruta)


def test_obtener_datos_lee_archivo_valido_y_lo_etiqueta(tmp_path):
    carpeta = tmp_path / "archivos"
    carpeta.mkdir()
    fila = [
        None, None, "0013", "1234", "0", "123456789", "P", "100.00",
        "A" * 20, "ABONOS", "123456789", "detalle", "1", "999", "1",
    ]
    _escribir_xlsx_prueba(carpeta / "OPS PRUEBA 01-01-2026.xlsx", fila)

    datos = obtener_datos(carpeta, "OPS", {".xlsx"}, [])

    assert len(datos) == 1
    df = datos[0]
    assert len(df) == 1
    assert (df["__archivo_origen"] == "OPS PRUEBA 01-01-2026.xlsx").all()


def test_obtener_datos_ignora_archivos_en_lista_omitir(tmp_path):
    carpeta = tmp_path / "archivos"
    carpeta.mkdir()
    fila = [None, None, "0013", "1234", "0", "123456789", "P", "100.00",
            "A" * 20, "ABONOS", "123456789", "detalle", "1", "999", "1"]
    _escribir_xlsx_prueba(carpeta / "soporte OPS 01-01-2026.xlsx", fila)

    # El mensaje real va en mayúsculas (comportamiento original preservado).
    with pytest.raises(Exception, match="NO HAY ARCHIVOS"):
        obtener_datos(carpeta, "OPS", {".xlsx"}, ["soporte OPS"])
