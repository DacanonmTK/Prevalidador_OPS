

from validador import concatenar_datos, validar_largo_campos, validar_columna_tipo, validar_campos_vacios, validar_redondeo_valores, borrar_archivos_temporales, validar_inicio_numero_cuenta, validar_entidad_cuenta, validar_filler, validar_duplicados, validar_justificacion_contable, montos_mayores
from Configuracion_parametros import *
from validador.utils import formato_para_columnas
from datetime import datetime
from typing import Callable, List, NamedTuple
import os
import re
from validador.montos_mayores import montos_mayores
from reporteria.reporte_consolidado import consolidar_reportes   # Solo importamos lo necesario
from reporteria.usuario import obtener_nombre_real_usuario   # Solo importamos lo necesario


class PasoValidacion(NamedTuple):
    """Un paso de la secuencia de validaciones: qué corre, qué mostrar/loggear si falla, y qué reporte formatear."""
    encabezado_log: str
    mensaje_progreso: str
    funcion: Callable[[], None]
    mensaje_falla: str
    ruta_reporte: str
    hoja: str
    columnas_formato: list
    cuenta_como_error: bool = True
    etiqueta_log: str = "error"


errores_totales = 0  # Contador global de errores encontrados

try:
    print("=" * 115)
    escribir("¡Hola!:D Bienvenido al pre-validador de archivos de OPS. Iniciando proceso de validación...\n"
        "Primero, antes de comenzar limpiemos la información de validaciones anteriores para tener un entorno limpio.\n")
    print("=" * 115)
    # Crear carpetas necesarias para el proceso (si no existen)
    escribir("Verificando que las carpetas necesarias para el proceso existan...\n")
    
    crear_carpeta_si_no_existe(base_path, carpeta_archivos)
    # Limpiar archivos de validaciones anteriores
    borrar_archivos_temporales()
    
    # 01 - CARGA Y VALIDACIÓN DE COLUMNAS
    print("=" * 115)
    escribir("Ahora, vamos a cargar el archivo y validar que las columnas sean correctas...")
    df = concatenar_datos()
    print("=" * 115)
    
    escribir("Validación de columnas completada exitosamente."
        "\nPerfecto todo marcha bien, Empecemos la validación de campos...\n")
    
    # Eliminar columnas no deseadas
    df = df.drop(columns=["Unnamed: 0", "Unnamed: 1"], errors="ignore")
    
    # ---------- OBTENER NOMBRE DEL PROCESO Y AUTOR ----------
    def obtener_nombre_proceso(df):
        if "__archivo_origen" in df.columns:
            # Tomar el primer nombre de archivo (puede haber varios, pero se asume que todos pertenecen al mismo proceso)
            nombre_archivo = df["__archivo_origen"].iloc[0]
            # Buscar patrón: OPS_NOMBREPROCESO_fecha.xlsx (ajustar según formato real)
            match = re.search(r"OPS ([A-Za-z0-9_]+) \d{2}-\d{2}-\d{4}", nombre_archivo)
            if match:
                return match.group(1)
        # Si no se pudo extraer, preguntar al usuario
        return input("No se pudo detectar el nombre del proceso. Por favor ingréselo (ej. CORRESPONSALES): ").strip().upper()

    nombre_proceso = obtener_nombre_proceso(df)
    autor = obtener_nombre_real_usuario()  # Nombre real
    escribir(f"Proceso: {nombre_proceso} | Autor: {autor}")
    # ----------------------------------------------------------------
    
    # 02-09 y ALERTA_DUPLICADOS - SECUENCIA DE VALIDACIONES DE CAMPOS
    #
    # Cada paso corre de forma independiente: si uno falla, se registra el
    # error/alerta y se continúa con el siguiente (comportamiento idéntico al
    # de los bloques try/except individuales que reemplaza esta lista).
    PASOS_VALIDACION: List[PasoValidacion] = [
        PasoValidacion(
            encabezado_log="02 - Validación de largo de campos.",
            mensaje_progreso="Validando largo de campos...\n",
            funcion=lambda: validar_largo_campos(df),
            mensaje_falla="Vaya! Se han encontrado errores en la validación de largo de campos.\n",
            ruta_reporte=ruta_error_largo_campos,
            hoja="Errores Largo Campos",
            columnas_formato=['Fila en Excel', '__archivo_origen', 'Causal', 'campo_evento', 'descripcion'],
        ),
        PasoValidacion(
            encabezado_log="03 - Validación de campos específicos.",
            mensaje_progreso="Validando valores de columna 'tipo'...\n",
            funcion=lambda: validar_columna_tipo(df),
            mensaje_falla="Ups! Se han encontrado errores en la validación de la columna 'tipo'.\n",
            ruta_reporte=ruta_columna_tipo,
            hoja="Errores Columna Tipo",
            columnas_formato=['Fila en Excel', '__archivo_origen', 'campo_evento', 'descripcion'],
        ),
        PasoValidacion(
            encabezado_log="04 - Validación de campos vacíos.",
            mensaje_progreso="Validando campos vacíos...\n",
            funcion=lambda: validar_campos_vacios(df),
            mensaje_falla="Oh no! Se han encontrado campos vacíos que requieren atención.\n",
            ruta_reporte=ruta_alertas,
            hoja="Alertas Campos Vacíos",
            columnas_formato=['Fila en Excel', '__archivo_origen', 'Causal', 'campo_evento', 'descripcion'],
            etiqueta_log="alerta",
        ),
        PasoValidacion(
            encabezado_log="05 - Validación de decimales en campos de valor.",
            mensaje_progreso="Validando redondeo de valores en campos de valor...\n",
            funcion=lambda: validar_redondeo_valores(df),
            mensaje_falla="valores con decimales que no estan redondeados a 2 decimales Detectados.\n",
            ruta_reporte=ruta_redondeo,
            hoja="Errores Valor Ajuste",
            columnas_formato=['Fila en Excel', '__archivo_origen', 'Causal', 'campo_evento', 'descripcion'],
        ),
        PasoValidacion(
            encabezado_log="06 - Validación de inicio de campo 'numero de la cuenta'.",
            mensaje_progreso="Validando inicio de campo 'numero de la cuenta'...\n",
            funcion=lambda: validar_inicio_numero_cuenta(df, "numero de la cuenta", ("1", "2")),
            mensaje_falla="La columna de numero de la cuenta no inicia por los prefijos permitidos 1(Cuenta de ahorros) o 2(Cuenta corriente).\n",
            ruta_reporte=ruta_inicio_campo,
            hoja="Errores Inicio Campo",
            columnas_formato=['Fila en Excel', '__archivo_origen', 'Causal', 'campo_evento', 'descripcion'],
        ),
        PasoValidacion(
            encabezado_log="07 - errores_entidad_de_cuenta.",
            mensaje_progreso="Validando el campo 'entidad de la cuenta'...\n",
            funcion=lambda: validar_entidad_cuenta(df),
            mensaje_falla="Se encontraron valores no permitidos en la columna 'entidad de la cuenta' (diferentes de 0013).\n",
            ruta_reporte=ruta_entidad_cuenta,
            hoja="Errores Entidad Cuenta",
            columnas_formato=['Fila en Excel', '__archivo_origen', 'Causal', 'campo_evento', 'descripcion'],
        ),
        PasoValidacion(
            encabezado_log="08 - errores_filler.",
            mensaje_progreso="Validando el campo 'filler'...\n",
            funcion=lambda: validar_filler(df),
            mensaje_falla="Se encontraron valores no permitidos en la columna 'filler' (diferentes de 0).\n",
            ruta_reporte=ruta_filler,
            hoja="Errores Filler",
            columnas_formato=['Fila en Excel', '__archivo_origen', 'Causal', 'campo_evento', 'descripcion'],
        ),
        PasoValidacion(
            encabezado_log="09 - errores_justificacion_contable.",
            mensaje_progreso="Validando el campo 'justificacion contable' sea coincidente con el campo 'tipo'...\n",
            funcion=lambda: validar_justificacion_contable(df),
            mensaje_falla="Se encontraron valores no permitidos y/o no coincidentes en la columna 'justificacion contable' con el campo 'tipo' (diferentes a los establecidos).\n",
            ruta_reporte=ruta_justificacion_contable,
            hoja="Errores Justificacion Contable",
            columnas_formato=['Fila en Excel', '__archivo_origen', 'Causal', 'campo_evento', 'descripcion'],
        ),
        PasoValidacion(
            encabezado_log="ALERTA_DUPLICADOS.",
            mensaje_progreso="Validando la tapa de OPS para verificar duplicados...\n",
            funcion=lambda: validar_duplicados(df),
            mensaje_falla="Se encontraron valores duplicados -> 🚧¡REVISA TU ARCHIVO ANTES DE MONTAR EN LA RUTA! Se pueden encontrar transacciones duplicadas fuera del proceso habitual.🚧\n",
            ruta_reporte=ruta_duplicados,
            hoja="Alerta Duplicados",
            columnas_formato=['Fila en Excel', '__archivo_origen', 'campo_evento', 'descripcion'],
            cuenta_como_error=False,
        ),
    ]

    for paso in PASOS_VALIDACION:
        print("=" * 115)
        try:
            escribir(paso.mensaje_progreso)
            paso.funcion()
        except Exception as e:
            error_msg = str(e)

            escribir(paso.mensaje_falla)
            escribir(error_msg)

            if paso.cuenta_como_error:
                errores_totales += 1  # Incrementar el contador de errores
                print(f"Errores totales hasta ahora: {errores_totales}\n")

            with open(
                ruta_error_txt,
                "a", encoding="utf-8"
            ) as f:
                f.write(f"\n-------{paso.encabezado_log}--------\n")
                f.write(f"\nLog de {paso.etiqueta_log}: {datetime.now()} - {error_msg}\n")

            if os.path.exists(paso.ruta_reporte):
                # formatar las columnas con el error detectado
                formato_para_columnas(paso.ruta_reporte, paso.hoja, columnas_formato=paso.columnas_formato)

    # MONTOS MAYORES DE NUMERO DE LA CUENTA
    print("=" * 115)
    print("\nAntes de validar el detalle de Montos mayores.")
    try:
        if nombre_proceso == "CBS_L60":
            escribir("Creando el detalle de montos mayores a 1 millon...\n")
            montos_mayores(df,1000000,ruta_monto_mayor, f'Recuerda confirmar que los valores indicados en este archivo coincidan con los relacionados en la OPS para el proceso {nombre_proceso}' )
        else:
            escribir("Creando el detalle de montos mayores a 3 millones...\n")
            montos_mayores(df,3000000,ruta_monto_mayor, f'Recuerda confirmar que los valores indicados en este archivo coincidan con los relacionados en la OPS para el proceso {nombre_proceso}' )

        if os.path.exists(ruta_monto_mayor):
            formato_para_columnas(ruta_monto_mayor,"Sheet1", columnas_formato=['numero de la cuenta','cantidad_registros','suma_valor'])

    except Exception as e:
        error_msg = str(e)

        escribir("Se encontro columnas no coincidente con las establecidas de nombre 'numero de la cuenta' y/o 'valor ajuste'.\n")
        escribir(error_msg)

        errores_totales += 1
        with open(
            ruta_error_txt,
            "a", encoding="utf-8"
        ) as f:
            f.write("\n-------DETALLE DE MONTOS MAYORES.--------\n")
            f.write(f"\nLog de error: {datetime.now()} - {error_msg}\n")
    print("=" * 115)
#------------------------------------------------------------------------------
    # RESULTADOS FINALES DE LA VALIDACIÓN
    print("=" * 115)
    if os.path.exists(ruta_duplicados):
        escribir(f"\nRevisa el archivo alertas de duplicados antes de montar el archivo en la ruta de la OPS para evitar posibles duplicados fuera del proceso normal.\n")
        escribir("👀COMO SE PRESENTO UNA DUPLICIDAD Y VALIDA QUE SEA NORMAL(archivo 'ALERTAS_DUPLICADOS.xlsx')👀, DESPUES SIGUE LOS PROXIMOS PASOS:\n")
    
    elif errores_totales == 0:
        escribir(f"\nPerfecto! No se han encontrado errores en las validaciones(no errores críticos). El archivo está listo para ser montado en la ruta de la OPS.\n"
            "Recuerda revisar el archivo Log.txt y te comparto recomendaciones generales: \n")
        print("1. Asegúrate de que en la ruta se crea la carpeta de tu proceso\n"
            "2. Verifica que las Tapas de OPS se monten en la ruta correcta y con el formato correcto\n"
            f"3. El archivo debe llevar la fecha del día (Ejemplo: OPS 'Nombre proceso' {datetime.now().strftime('%d-%m-%Y')}.xlsx)\n".upper())
        with open(
            log_exitoso,
            "a", encoding="utf-8"
        ) as f:
            f.write(f"\nLog de validación exitosa: {datetime.now()} - Perfecto! No se han encontrado errores en las validaciones. Los archivos estan listos para seguir los siguientes pasos del validador\n")
        
        # NOTA: Ya no llamamos a registrar_proceso_ok porque consolidar_reportes se encarga
        # de añadir un registro de "EJECUCION_OK" al maestro si no hay errores.
        
    elif errores_totales > 0:
        escribir(f"\nSe han encontrado {errores_totales} errores en las validaciones. Los archivos no estan listos para seguir los siguientes pasos del validador\n")
    else:
        escribir(f"\nNo se pudo determinar si se han encontrado errores en las validaciones. Los archivos no estan listos para seguir los siguientes pasos del validador\n")

#------------------------------------------------------------------------------
# EXCEPCIÓN GENERAL (ERRORES DE INGESTA O COLUMNAS)
except Exception as e:
    escribir("\n✕ ERROR DURANTE EL PROCESO DE VALIDACIÓN\n")
    escribir(str(e))
    
    with open(
        ruta_error_txt,
        "a", encoding="utf-8"
    ) as f:
        f.write("\n-------01 - Validación de columnas Y entrada de archivos.--------\n")
        f.write(f"\nLog de error: {datetime.now()} - {e}\n")
        
    escribir("El error ha sido registrado en errores.txt")
    # No se genera reporte consolidado porque no hay df definido
    exit()

# ---------- GENERACIÓN DEL REPORTE CONSOLIDADO (SIEMPRE QUE EXISTA df) ----------
finally:
    # Intentar consolidar los reportes independientemente de si hubo errores o no,
    # pero solo si el DataFrame 'df' existe.
    if 'df' in locals():
        try:
            # nombre_proceso y autor ya están definidos si se llegó a cargar df
            # Si por algún motivo no están definidos, los obtenemos de nuevo
            if 'nombre_proceso' not in locals():
                # Intentar extraer de nuevo (puede fallar si no hay archivos)
                nombre_proceso = "DESCONOCIDO"
            if 'autor' not in locals():
                autor = obtener_nombre_real_usuario()  # Nombre real
            consolidar_reportes(nombre_proceso, autor, df)
        except Exception as e_cons:
            escribir(f"✖️ Error al generar el reporte consolidado: {e_cons}")
    else:
        escribir("No se generó reporte consolidado porque no se pudo cargar el DataFrame.")