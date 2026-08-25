"""Prueba de reporteria/usuario.py: registrar_usuario() debe agregar un
usuario nuevo y reemplazar (no duplicar) uno ya existente."""
import reporteria.usuario as usuario_mod


def test_registrar_usuario_agrega_uno_nuevo(tmp_path, monkeypatch):
    archivo_servidor = tmp_path / "usuarios.txt"
    monkeypatch.setattr(usuario_mod, "ARCHIVO_USUARIOS_SERVIDOR", archivo_servidor)
    monkeypatch.setattr(usuario_mod, "RUTA_SERVIDOR_REPORTES", str(tmp_path))

    usuario_mod.registrar_usuario("jdoe", "Jane Doe")

    assert "jdoe=Jane Doe" in archivo_servidor.read_text(encoding="utf-8")


def test_registrar_usuario_reemplaza_uno_existente_sin_duplicar(tmp_path, monkeypatch):
    archivo_servidor = tmp_path / "usuarios.txt"
    archivo_servidor.write_text("jdoe=Nombre Viejo\notro=Otro Usuario\n", encoding="utf-8")
    monkeypatch.setattr(usuario_mod, "ARCHIVO_USUARIOS_SERVIDOR", archivo_servidor)
    monkeypatch.setattr(usuario_mod, "RUTA_SERVIDOR_REPORTES", str(tmp_path))

    usuario_mod.registrar_usuario("jdoe", "Nombre Nuevo")

    lineas = archivo_servidor.read_text(encoding="utf-8").splitlines()
    assert "jdoe=Nombre Nuevo" in lineas
    assert "otro=Otro Usuario" in lineas
    assert "jdoe=Nombre Viejo" not in lineas
    assert len(lineas) == 2
