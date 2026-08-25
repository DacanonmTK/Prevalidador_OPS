"""Pruebas de validador/utils.py."""
import pytest

from validador.utils import formatea_nombre_columna


@pytest.mark.parametrize("nombre,esperado", [
    ("Unnamed: 0", "Columna A"),
    ("Unnamed: 1", "Columna B"),
    ("Unnamed: 25", "Columna Z"),
    ("tipo", "tipo"),
    ("Entidad de la cuenta", "Entidad de la cuenta"),
])
def test_formatea_nombre_columna(nombre, esperado):
    assert formatea_nombre_columna(nombre) == esperado
