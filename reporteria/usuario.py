import os
import time
from pathlib import Path
from Configuracion_parametros import RUTA_SERVIDOR_REPORTES, escribir, base_path




# --- Configuración de nombres de usuario (centralizada en el servidor) ---
ARCHIVO_USUARIOS_SERVIDOR = Path(RUTA_SERVIDOR_REPORTES) / "Reporte" / "usuarios.txt"
ARCHIVO_USUARIOS_LOCAL = base_path / "usuarios_backup.txt"

# Diccionario de respaldo en caso de no poder leer el archivo del servidor
NOMBRES_USUARIOS_FALLBACK = {
    "dacanonm": "David Cañón",

}

def obtener_nombre_real_usuario():
    """
    Obtiene el nombre real del usuario desde el archivo de usuarios en el servidor.
    Si el usuario no está registrado, pregunta el nombre y lo agrega al archivo.
    En caso de no poder leer el archivo del servidor, usa respaldo local o el usuario Windows.
    """
    usuario_windows = os.getlogin()
    nombre = None
    
    # 1. Intentar leer el archivo de usuarios del servidor
    try:
        if ARCHIVO_USUARIOS_SERVIDOR.exists():
            with open(ARCHIVO_USUARIOS_SERVIDOR, "r", encoding="utf-8") as f:
                for linea in f:
                    linea = linea.strip()
                    if linea and "=" in linea:
                        clave, valor = linea.split("=", 1)
                        if clave.strip() == usuario_windows:
                            nombre = valor.strip()
                            break
    except Exception as e:
        escribir(f"➖ No se pudo leer el archivo de usuarios del servidor: {e}")
    
    # 2. Si no se encontró en el archivo del servidor, preguntar y registrar
    if not nombre:
        # Intentar leer desde backup local
        try:
            if ARCHIVO_USUARIOS_LOCAL.exists():
                with open(ARCHIVO_USUARIOS_LOCAL, "r", encoding="utf-8") as f:
                    for linea in f:
                        linea = linea.strip()
                        if linea and "=" in linea:
                            clave, valor = linea.split("=", 1)
                            if clave.strip() == usuario_windows:
                                nombre = valor.strip()
                                break
        except Exception as e:
            escribir(f"➖ No se pudo leer el respaldo local de usuarios: {e}")
    
    # 3. Si aún no hay nombre, preguntar al usuario
    if not nombre:
        try:
            nombre = input(f"\nHola, no tienes un nombre registrado. Ingresa tu nombre completo: ").strip()
        except Exception as e:
            escribir(f"➖ No se pudo leer el nombre por consola: {e}")
        
        if not nombre:
            nombre = NOMBRES_USUARIOS_FALLBACK.get(usuario_windows, usuario_windows)
        
        # 4. Registrar en el archivo del servidor (y también en local)
        registrar_usuario(usuario_windows, nombre)
    
    return nombre

def registrar_usuario(usuario_windows, nombre):
    """
    Registra o actualiza el nombre del usuario en el archivo del servidor.
    Si ya existe, lo reemplaza; si no, lo añade.
    Usa lock para evitar conflictos de escritura.
    """
    lock_file = Path(RUTA_SERVIDOR_REPORTES) / "usuarios.lock"
    TTL_LOCK = 30  # 30 segundos
    
    # Adquirir lock
    for intento in range(5):
        try:
            if lock_file.exists():
                if time.time() - os.path.getmtime(lock_file) > TTL_LOCK:
                    lock_file.unlink()
                else:
                    time.sleep(1)
                    continue
            lock_file.touch()
            break
        except Exception:
            time.sleep(1)
    else:
        # Si no se pudo adquirir lock, escribir localmente
        try:
            with open(ARCHIVO_USUARIOS_LOCAL, "a", encoding="utf-8") as f:
                f.write(f"{usuario_windows}={nombre}\n")
        except Exception as e:
            escribir(f"➖ No se pudo registrar el usuario en el respaldo local: {e}")
        return
    
    try:
        # Leer el archivo completo
        lineas = []
        if ARCHIVO_USUARIOS_SERVIDOR.exists():
            with open(ARCHIVO_USUARIOS_SERVIDOR, "r", encoding="utf-8") as f:
                lineas = f.readlines()
        
        # Buscar y actualizar o agregar
        encontrado = False
        for i, linea in enumerate(lineas):
            if linea.strip() and "=" in linea:
                clave = linea.split("=", 1)[0].strip()
                if clave == usuario_windows:
                    lineas[i] = f"{usuario_windows}={nombre}\n"
                    encontrado = True
                    break
        
        if not encontrado:
            lineas.append(f"{usuario_windows}={nombre}\n")
        
        # Escribir el archivo completo
        with open(ARCHIVO_USUARIOS_SERVIDOR, "w", encoding="utf-8") as f:
            f.writelines(lineas)
        
        escribir(f"✔️ Usuario registrado en el servidor: {usuario_windows}={nombre}")
        
    except Exception as e:
        escribir(f"⚠️ No se pudo registrar en el servidor: {e}")
        # Escribir en local como respaldo
        try:
            with open(ARCHIVO_USUARIOS_LOCAL, "a", encoding="utf-8") as f:
                f.write(f"{usuario_windows}={nombre}\n")
            escribir(f"✔️ Usuario registrado en backup local: {usuario_windows}={nombre}")
        except Exception as e2:
            escribir(f"➖ No se pudo registrar el usuario en el respaldo local: {e2}")
    finally:
        if lock_file.exists():
            try:
                lock_file.unlink()
            except Exception as e:
                escribir(f"➖ No se pudo liberar el lock de usuarios ({lock_file}): {e}")