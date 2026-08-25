from pathlib import Path
import time as t
import os
import sys

# La consola de Windows no siempre usa UTF-8 (algunas quedan en cp1252/850
# según la configuración regional). Sin esto, cualquier escribir()/print() con
# símbolos (✔️, ⚠️, 🚧, etc. - usados en todo el programa) puede lanzar
# UnicodeEncodeError y detener la validación por un problema de consola, no
# de datos. errors="replace" evita el crash mostrando "?" en el peor caso.
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

# Definición de columnas ancla para la validación de filas válidas
columna_ancla = [
    'Entidad de la cuenta', 
    'Centro cuenta', 
    'numero de la cuenta', 
    'tipo'
    ]

# Configuración de parámetros para el pre-validador
Campos_a_validar = [
    'Unnamed: 0',
    'Unnamed: 1',
    'Entidad de la cuenta',
    'Centro cuenta','filler',
    'numero de la cuenta',
    'tipo',
    'valor ajuste',
    'Cuenta a afectar',
    'Justificacion contable',
    'Cuentas contables contrapartida',
    'Detalle del ajuste realizado',
    'TIPO DE DOCUMENTO',
    'NUMERO DE DOCUMENTO',
    'DIGITO DE VERIFICACION']


# Configuración de validación de largo de campos (longitud máxima permitida)
largo_campos = {
    'Entidad de la cuenta': 4, 
    'Centro cuenta': 4, 
    'filler': 1, 
    'numero de la cuenta': 9,
    'tipo': 1, 
    'Cuenta a afectar': 20, 
    'Cuentas contables contrapartida': [9,12],
    'TIPO DE DOCUMENTO': 1, 
    'DIGITO DE VERIFICACION': 1}

#Conceptos atados a la justificación y tipo de ajuste
justificacion_contable = {
    "N": [
        "CARGO AJUSTE POR NUEVO MODELO DE RECUPERACIONES",
        "CARGO DEPOSITOS ELECTRONICOS",
        "CARGO DEVOLUCION QR",
        "CARGO NO APLICADO POR TX INTERNACIONAL CUENTA 400",
        "CARGO POR DOBLE ABONO A LA TARJETA",
        "CARGO POR TRANSFERENCIA ERRADA",
        "CARGO REEMBOLSOS",
        "CARGO RELIQUIDACION COMISIONES",
        "CARGO REVERSO PAGO",
        "CARGO SALDO A FAVOR",
        "CARGO SALDO A FAVOR ADELANTO DE NOMINA",
        "CARGOS",
        "RECUPERACION TRXS PENDIENTE DE COBRO A CLIENTES, APLICATIVO CONCISO"
    ],
    "P": [
        "ABONO AJUSTE POR NUEVO MODELO DE RECUPERACIONES",
        "ABONO DEPOSITOS ELECTRONICOS",
        "ABONO DEVOLUCION QR",
        "ABONO POR REVERSO PAGO NACIONAL AUTORIZACION",
        "ABONO RECLAMO ATM",
        "ABONO REEMBOLSOS",
        "ABONO RELIQUIDACION COMISIONES",
        "ABONO SALDO A FAVOR",
        "ABONO REVERSO PAGO",
        "ABONO SALDO A FAVOR ADELANTO DE NOMINA",
        "ABONOS",
        "ABONOS RECLAMACION",
        "DEVOLUCION INTERN VISA",
        "REINTEGRO TRANSFERENCIA P2P SIN COMPENSAR"
    ]
}

#Configuración para búsqueda de archivos
base_path = Path(r"C:\Prevalidador")
carpeta_archivos = base_path / "archivos"

def crear_carpeta_si_no_existe(base_path, carpeta_archivos):
    for path in [base_path, carpeta_archivos]:
        if path.exists():
            continue
        try:
            escribir(f"Creando carpeta: {path}")
            path.mkdir(parents=True, exist_ok=True)
        except Exception as e:
            raise Exception(
                f"No se pudo crear la carpeta de trabajo en '{path}'. "
                f"Verifique permisos de escritura. Detalle: {e}"
            )

# Función para imprimir texto con efecto de máquina de escribir
def escribir(texto, velocidad=0.01):
    for char in texto:
        print(char, end="", flush=True)
        t.sleep(velocidad)
    print()  # Salto de línea solo al final


#Configuración para búsqueda de archivos
clave = 'OPS'
omitir = ['soporte OPS', 'soportes OPS', 'nueva OPS', 'CHECK LIST OPS']
exts = {'.xlsx', '.xls', '.xlsb', '.xlsm'}

# Rutas para guardar archivos de errores y alertas
ruta_error_txt = r"C:\Prevalidador\errores.txt"
ruta_error_largo_campos = r"C:\Prevalidador\02 - errores_largo_campos.xlsx"
ruta_columna_tipo = r"C:\Prevalidador\03 - errores_columna_tipo.xlsx"
ruta_alertas = r"C:\Prevalidador\04 - alertas_campos.xlsx"
ruta_redondeo = r"C:\Prevalidador\05 - errores_redondeo.xlsx"
log_exitoso = r"C:\Prevalidador\log.txt"
ruta_inicio_campo = r"C:\Prevalidador\06 - errores_inicio_numero_cuenta.xlsx"
ruta_entidad_cuenta = r"C:\Prevalidador\07 - errores_entidad_cuenta.xlsx"
ruta_filler = r"C:\Prevalidador\08 - errores_filler.xlsx"
ruta_justificacion_contable = r"C:\Prevalidador\09 - errores_justificacion.xlsx"
ruta_duplicados = r"C:\Prevalidador\ALERTA_DUPLICADOS.xlsx"
ruta_monto_mayor = r"C:\Prevalidador\montos_mayores.xlsx"


# Ruta del servidor para reportes consolidados (ajustable vía config.ini; ver bloque al final del archivo)
RUTA_SERVIDOR_REPORTES = str(base_path / "ServidorReportes")
NOMBRE_ARCHIVO_MAESTRO = "reporte_maestro.xlsx"

# ---------------------------------------------------------------------------
# Configuración externa opcional (config.ini)
#
# Todo lo definido arriba son los valores por defecto embebidos. Si existe un
# "config.ini" junto al ejecutable (o junto a este archivo, en desarrollo),
# sus valores de la sección [Rutas] los sobreescriben, sin necesidad de
# recompilar. Un config.ini ausente, incompleto o corrupto nunca detiene la
# validación: se conservan los defaults y solo se avisa por consola.
# ---------------------------------------------------------------------------
import sys
import configparser


def _ubicar_config_ini() -> Path:
    if getattr(sys, "frozen", False):
        directorio = Path(sys.executable).parent
    else:
        directorio = Path(__file__).resolve().parent
    return directorio / "config.ini"


def _recalcular_rutas_derivadas():
    global carpeta_archivos, ruta_error_txt, ruta_error_largo_campos, ruta_columna_tipo
    global ruta_alertas, ruta_redondeo, log_exitoso, ruta_inicio_campo, ruta_entidad_cuenta
    global ruta_filler, ruta_justificacion_contable, ruta_duplicados, ruta_monto_mayor

    carpeta_archivos = base_path / "archivos"
    ruta_error_txt = str(base_path / "errores.txt")
    ruta_error_largo_campos = str(base_path / "02 - errores_largo_campos.xlsx")
    ruta_columna_tipo = str(base_path / "03 - errores_columna_tipo.xlsx")
    ruta_alertas = str(base_path / "04 - alertas_campos.xlsx")
    ruta_redondeo = str(base_path / "05 - errores_redondeo.xlsx")
    log_exitoso = str(base_path / "log.txt")
    ruta_inicio_campo = str(base_path / "06 - errores_inicio_numero_cuenta.xlsx")
    ruta_entidad_cuenta = str(base_path / "07 - errores_entidad_cuenta.xlsx")
    ruta_filler = str(base_path / "08 - errores_filler.xlsx")
    ruta_justificacion_contable = str(base_path / "09 - errores_justificacion.xlsx")
    ruta_duplicados = str(base_path / "ALERTA_DUPLICADOS.xlsx")
    ruta_monto_mayor = str(base_path / "montos_mayores.xlsx")


def _cargar_config_externa():
    global base_path, RUTA_SERVIDOR_REPORTES, NOMBRE_ARCHIVO_MAESTRO

    ruta_config = _ubicar_config_ini()
    if not ruta_config.exists():
        return

    try:
        config = configparser.ConfigParser()
        config.read(ruta_config, encoding="utf-8")
        seccion = config["Rutas"] if config.has_section("Rutas") else {}

        if "base_path" in seccion:
            base_path = Path(seccion["base_path"])
        if "ruta_servidor_reportes" in seccion:
            RUTA_SERVIDOR_REPORTES = seccion["ruta_servidor_reportes"]
        if "nombre_archivo_maestro" in seccion:
            NOMBRE_ARCHIVO_MAESTRO = seccion["nombre_archivo_maestro"]

        escribir(f"✔ Configuración externa cargada desde: {ruta_config}")
    except Exception as e:
        escribir(f"⚠️ No se pudo leer '{ruta_config}' ({e}). Se usan los valores por defecto.")


_cargar_config_externa()
_recalcular_rutas_derivadas()

