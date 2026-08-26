"""Pruebas unitarias de validador/validaciones.py.

exportar_errores() se reemplaza por un doble que captura el DataFrame de
errores (para poder inspeccionarlo) y respeta el mismo contrato del real:
siempre lanza una excepción. Así se prueban las 9 validaciones sin tocar
disco y sin cambiar su comportamiento observable.
"""
import pytest

from validador import validaciones
from tests.helpers import df_de_filas


@pytest.fixture
def capturar_exportar_errores(monkeypatch):
    capturado = {}

    def fake_exportar_errores(df_errores, ruta, mensaje, sheet_name="Errores"):
        capturado["df"] = df_errores.copy()
        capturado["ruta"] = ruta
        capturado["mensaje"] = mensaje
        capturado["sheet_name"] = sheet_name
        raise Exception(mensaje)

    monkeypatch.setattr(validaciones, "exportar_errores", fake_exportar_errores)
    return capturado


# ---------------------------------------------------------------------------
# validar_largo_campos
# ---------------------------------------------------------------------------

def test_largo_campos_fila_valida_no_reporta_error(capturar_exportar_errores):
    df = df_de_filas({})
    validaciones.validar_largo_campos(df)
    assert capturado_vacio(capturar_exportar_errores)


def test_largo_campos_campo_int_longitud_incorrecta(capturar_exportar_errores):
    df = df_de_filas({"Entidad de la cuenta": "13"})  # largo 2, se esperan 4
    with pytest.raises(Exception):
        validaciones.validar_largo_campos(df)
    errores = capturar_exportar_errores["df"]
    assert (errores["campo_evento"] == "ENTIDAD DE LA CUENTA").all()
    assert (errores["descripcion"] == "LONGITUD INCORRECTA").all()
    assert (errores["Causal"] == "ERROR").all()


@pytest.mark.parametrize("largo,valido", [(9, True), (12, True), (10, False), (11, False)])
def test_largo_campos_lista_solo_acepta_valores_exactos(capturar_exportar_errores, largo, valido):
    # 'Cuentas contables contrapartida' usa una lista [9, 12]: solo esos dos
    # largos exactos son válidos, 10 y 11 (en medio del rango) NO lo son.
    df = df_de_filas({"Cuentas contables contrapartida": "1" * largo})
    if valido:
        validaciones.validar_largo_campos(df)
        assert capturado_vacio(capturar_exportar_errores)
    else:
        with pytest.raises(Exception):
            validaciones.validar_largo_campos(df)
        assert (capturar_exportar_errores["df"]["campo_evento"] == "CUENTAS CONTABLES CONTRAPARTIDA").all()


def test_largo_campos_ignora_valores_vacios(capturar_exportar_errores):
    df = df_de_filas({"Cuenta a afectar": ""})
    validaciones.validar_largo_campos(df)
    assert capturado_vacio(capturar_exportar_errores)


def test_largo_campos_ignora_valores_nan(capturar_exportar_errores):
    df = df_de_filas({"Cuenta a afectar": None})
    validaciones.validar_largo_campos(df)
    assert capturado_vacio(capturar_exportar_errores)


# ---------------------------------------------------------------------------
# validar_campos_vacios
# ---------------------------------------------------------------------------

def test_campos_vacios_fila_valida_no_reporta_alerta(capturar_exportar_errores):
    df = df_de_filas({})
    validaciones.validar_campos_vacios(df)
    assert capturado_vacio(capturar_exportar_errores)


def test_campos_vacios_detecta_campo_vacio(capturar_exportar_errores):
    df = df_de_filas({"Cuenta a afectar": "   "})  # solo espacios -> vacío tras strip()
    with pytest.raises(Exception):
        validaciones.validar_campos_vacios(df)
    alertas = capturar_exportar_errores["df"]
    assert (alertas["campo_evento"] == "CUENTA A AFECTAR").all()
    assert (alertas["Causal"] == "ALERTA").all()


def test_campos_vacios_no_confunde_cero_con_vacio(capturar_exportar_errores):
    # "0.0" se limpia a "0" (no vacío) por la regex de ceros finales.
    df = df_de_filas({"numero de la cuenta": "0.0"})
    validaciones.validar_campos_vacios(df)
    assert capturado_vacio(capturar_exportar_errores)


# ---------------------------------------------------------------------------
# validar_columna_tipo
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("valor", ["P", "N"])
def test_columna_tipo_valores_validos(capturar_exportar_errores, valor):
    df = df_de_filas({"tipo": valor, "Justificacion contable": "ABONOS" if valor == "P" else "CARGOS"})
    validaciones.validar_columna_tipo(df)
    assert capturado_vacio(capturar_exportar_errores)


def test_columna_tipo_minuscula_es_invalida(capturar_exportar_errores):
    df = df_de_filas({"tipo": "p"})
    with pytest.raises(Exception):
        validaciones.validar_columna_tipo(df)
    assert (capturar_exportar_errores["df"]["campo_evento"] == "TIPO").all()


def test_columna_tipo_vacio_se_omite(capturar_exportar_errores):
    df = df_de_filas({"tipo": ""})
    validaciones.validar_columna_tipo(df)
    assert capturado_vacio(capturar_exportar_errores)


# ---------------------------------------------------------------------------
# validar_redondeo_valores
# ---------------------------------------------------------------------------

def test_redondeo_dos_decimales_exactos_es_valido(capturar_exportar_errores):
    df = df_de_filas({"valor ajuste": "10.10"})
    validaciones.validar_redondeo_valores(df)
    assert capturado_vacio(capturar_exportar_errores)


def test_redondeo_mas_de_dos_decimales_es_invalido(capturar_exportar_errores):
    df = df_de_filas({"valor ajuste": "10.123"})
    with pytest.raises(Exception):
        validaciones.validar_redondeo_valores(df)
    assert (capturar_exportar_errores["df"]["campo_evento"] == "VALOR AJUSTE").all()


def test_redondeo_valor_no_numerico_se_omite(capturar_exportar_errores):
    # Lo no-numérico ya lo cubren otras validaciones (tipo/campos vacíos);
    # esta validación no debe reventar ni reportarlo por su cuenta.
    df = df_de_filas({"valor ajuste": "no-es-un-numero"})
    validaciones.validar_redondeo_valores(df)
    assert capturado_vacio(capturar_exportar_errores)


# ---------------------------------------------------------------------------
# validar_inicio_numero_cuenta
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("valor", ["123456789", "223456789", "1"])
def test_inicio_numero_cuenta_prefijos_validos(capturar_exportar_errores, valor):
    df = df_de_filas({"numero de la cuenta": valor})
    validaciones.validar_inicio_numero_cuenta(df, "numero de la cuenta", ("1", "2"))
    assert capturado_vacio(capturar_exportar_errores)


def test_inicio_numero_cuenta_prefijo_invalido(capturar_exportar_errores):
    df = df_de_filas({"numero de la cuenta": "323456789"})
    with pytest.raises(Exception):
        validaciones.validar_inicio_numero_cuenta(df, "numero de la cuenta", ("1", "2"))
    assert (capturar_exportar_errores["df"]["campo_evento"] == "NUMERO DE LA CUENTA").all()


# ---------------------------------------------------------------------------
# validar_entidad_cuenta
# ---------------------------------------------------------------------------

def test_entidad_cuenta_se_completa_con_ceros_a_la_izquierda(capturar_exportar_errores):
    df = df_de_filas({"Entidad de la cuenta": "13"})  # zfill(4) -> "0013"
    validaciones.validar_entidad_cuenta(df)
    assert capturado_vacio(capturar_exportar_errores)


def test_entidad_cuenta_mas_larga_que_4_no_se_trunca(capturar_exportar_errores):
    df = df_de_filas({"Entidad de la cuenta": "13000"})  # zfill no reduce, sigue siendo inválido
    with pytest.raises(Exception):
        validaciones.validar_entidad_cuenta(df)
    assert (capturar_exportar_errores["df"]["campo_evento"] == "ENTIDAD DE LA CUENTA").all()


# ---------------------------------------------------------------------------
# validar_filler
# ---------------------------------------------------------------------------

def test_filler_cero_es_valido(capturar_exportar_errores):
    df = df_de_filas({"filler": "0"})
    validaciones.validar_filler(df)
    assert capturado_vacio(capturar_exportar_errores)


def test_filler_distinto_de_cero_es_invalido(capturar_exportar_errores):
    df = df_de_filas({"filler": "1"})
    with pytest.raises(Exception):
        validaciones.validar_filler(df)
    assert (capturar_exportar_errores["df"]["campo_evento"] == "FILLER").all()


# ---------------------------------------------------------------------------
# validar_duplicados
# ---------------------------------------------------------------------------

def test_duplicados_fila_unica_no_reporta(capturar_exportar_errores):
    df = df_de_filas({})
    validaciones.validar_duplicados(df)
    assert capturado_vacio(capturar_exportar_errores)


def test_duplicados_dos_filas_identicas_marcan_ambas(capturar_exportar_errores):
    df = df_de_filas({}, {})
    with pytest.raises(Exception):
        validaciones.validar_duplicados(df)
    errores = capturar_exportar_errores["df"]
    assert len(errores) == 2
    assert (errores["campo_evento"] == "DUPLICADOS").all()


def test_duplicados_una_columna_distinta_no_marca(capturar_exportar_errores):
    df = df_de_filas({"NUMERO DE DOCUMENTO": "1"}, {"NUMERO DE DOCUMENTO": "2"})
    validaciones.validar_duplicados(df)
    assert capturado_vacio(capturar_exportar_errores)


# ---------------------------------------------------------------------------
# validar_justificacion_contable
# ---------------------------------------------------------------------------

def test_justificacion_contable_valida_para_su_tipo(capturar_exportar_errores):
    df = df_de_filas({"tipo": "N", "Justificacion contable": "CARGOS"})
    validaciones.validar_justificacion_contable(df)
    assert capturado_vacio(capturar_exportar_errores)


def test_justificacion_contable_valida_para_el_otro_tipo_es_invalida(capturar_exportar_errores):
    # "CARGOS" es válida para tipo N, no para tipo P.
    df = df_de_filas({"tipo": "P", "Justificacion contable": "CARGOS"})
    with pytest.raises(Exception):
        validaciones.validar_justificacion_contable(df)
    assert (capturar_exportar_errores["df"]["campo_evento"] == "JUSTIFICACION CONTABLE").all()


def test_justificacion_contable_vacia_se_omite(capturar_exportar_errores):
    df = df_de_filas({"Justificacion contable": ""})
    validaciones.validar_justificacion_contable(df)
    assert capturado_vacio(capturar_exportar_errores)


def capturado_vacio(capturado: dict) -> bool:
    return "df" not in capturado
