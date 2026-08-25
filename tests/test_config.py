"""Pruebas del cargador de config.ini en Configuracion_parametros.py.

Se llama directamente a _cargar_config_externa() con _ubicar_config_ini()
monkeypatcheado hacia un archivo en tmp_path, en vez de reimportar el módulo
completo. monkeypatch.setattr sobre los tres nombres sobreescribibles
garantiza que sus valores originales queden restaurados al final de cada
prueba, sin importar cómo los mute la función bajo prueba.
"""
import Configuracion_parametros as cp


def _preparar_restauracion(monkeypatch):
    monkeypatch.setattr(cp, "base_path", cp.base_path)
    monkeypatch.setattr(cp, "RUTA_SERVIDOR_REPORTES", cp.RUTA_SERVIDOR_REPORTES)
    monkeypatch.setattr(cp, "NOMBRE_ARCHIVO_MAESTRO", cp.NOMBRE_ARCHIVO_MAESTRO)


def test_sin_config_ini_mantiene_los_defaults(tmp_path, monkeypatch):
    _preparar_restauracion(monkeypatch)
    base_previo = cp.base_path
    servidor_previo = cp.RUTA_SERVIDOR_REPORTES

    monkeypatch.setattr(cp, "_ubicar_config_ini", lambda: tmp_path / "no_existe.ini")
    cp._cargar_config_externa()

    assert cp.base_path == base_previo
    assert cp.RUTA_SERVIDOR_REPORTES == servidor_previo


def test_config_parcial_solo_sobreescribe_las_claves_presentes(tmp_path, monkeypatch):
    _preparar_restauracion(monkeypatch)
    servidor_previo = cp.RUTA_SERVIDOR_REPORTES
    nueva_base = tmp_path / "otra_base"

    ini = tmp_path / "config.ini"
    ini.write_text(f"[Rutas]\nbase_path = {nueva_base}\n", encoding="utf-8")
    monkeypatch.setattr(cp, "_ubicar_config_ini", lambda: ini)

    cp._cargar_config_externa()

    assert str(cp.base_path) == str(nueva_base)
    assert cp.RUTA_SERVIDOR_REPORTES == servidor_previo  # no estaba en el .ini


def test_config_corrupto_no_crashea_y_mantiene_defaults(tmp_path, monkeypatch):
    _preparar_restauracion(monkeypatch)
    base_previo = cp.base_path

    ini = tmp_path / "config.ini"
    ini.write_bytes(b"\x00\x01esto no es un .ini valido")
    monkeypatch.setattr(cp, "_ubicar_config_ini", lambda: ini)

    cp._cargar_config_externa()  # no debe lanzar

    assert cp.base_path == base_previo


def test_recalcular_rutas_derivadas_sigue_a_base_path(tmp_path, monkeypatch):
    # Se pre-registran TODAS las rutas derivadas (no solo base_path) para que
    # monkeypatch las restaure a su valor real al terminar la prueba, sin
    # importar qué reasigne _recalcular_rutas_derivadas() por dentro.
    derivadas = [
        "base_path", "carpeta_archivos", "ruta_error_txt", "ruta_error_largo_campos",
        "ruta_columna_tipo", "ruta_alertas", "ruta_redondeo", "log_exitoso",
        "ruta_inicio_campo", "ruta_entidad_cuenta", "ruta_filler",
        "ruta_justificacion_contable", "ruta_duplicados", "ruta_monto_mayor",
    ]
    for nombre in derivadas:
        monkeypatch.setattr(cp, nombre, getattr(cp, nombre))

    cp.base_path = tmp_path
    cp._recalcular_rutas_derivadas()

    assert cp.carpeta_archivos == tmp_path / "archivos"
    assert cp.ruta_error_txt == str(tmp_path / "errores.txt")
    assert cp.ruta_monto_mayor == str(tmp_path / "montos_mayores.xlsx")
