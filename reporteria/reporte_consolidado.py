# validador/reporte_consolidado.py

import os
import shutil
import socket
import time
from datetime import datetime
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from Configuracion_parametros import base_path, RUTA_SERVIDOR_REPORTES, NOMBRE_ARCHIVO_MAESTRO, escribir

# Columnas que se conservarán en el detalle del maestro (en el orden deseado)
COLUMNAS_DETALLE_MAESTRO = [
    '__archivo_origen',
    'Causal',
    'campo_evento',
    'descripcion',
    'Tipo_error',
    'Proceso',
    'Autor',
    'Computador',
    'Fecha',
    'Hora'
]


def formatear_archivo_excel(ruta_archivo: Path, hojas=None) -> None:
    """
    Aplica autoajuste de ancho, formato elegante y resaltado de estado
    (OK/ERROR) en la hoja 'Resumen_Proceso_Estado' si existe.
    """
    if not ruta_archivo.exists():
        return

    try:
        wb = load_workbook(ruta_archivo)
        if hojas is None:
            hojas = wb.sheetnames
        elif isinstance(hojas, str):
            hojas = [hojas]

        # Estilos
        header_font = Font(name='Segoe UI', bold=True, color='FFFFFF', size=11)
        header_fill = PatternFill(start_color='2B579A', end_color='2B579A', fill_type='solid')
        header_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

        data_font = Font(name='Segoe UI', size=10)
        data_alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
        thin_border = Border(
            left=Side(style='thin', color='D0D0D0'),
            right=Side(style='thin', color='D0D0D0'),
            top=Side(style='thin', color='D0D0D0'),
            bottom=Side(style='thin', color='D0D0D0')
        )

        for sheet_name in hojas:
            if sheet_name not in wb.sheetnames:
                continue
            ws = wb[sheet_name]

            # Autoajustar ancho de columnas
            for col in ws.columns:
                max_length = 0
                col_letter = get_column_letter(col[0].column)
                for cell in col:
                    if cell.value is not None:
                        try:
                            length = len(str(cell.value))
                            if length > max_length:
                                max_length = length
                        except:
                            pass
                adjusted_width = min(max(max_length + 2, 12), 60)
                ws.column_dimensions[col_letter].width = adjusted_width

            # Aplicar formato a encabezados (fila 1)
            for cell in ws[1]:
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_alignment
                cell.border = thin_border

            # Aplicar formato a datos (desde fila 2)
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    cell.font = data_font
                    cell.alignment = data_alignment
                    cell.border = thin_border

            ws.row_dimensions[1].height = 25

            # --- Resaltado especial para la hoja 'Resumen_Proceso_Estado' ---
            if sheet_name == "Resumen_Proceso_Estado":
                # Buscar columna 'Ultimo_estado'
                estado_col = None
                for col_idx, cell in enumerate(ws[1], start=1):
                    if cell.value == "Ultimo_estado":
                        estado_col = col_idx
                        break
                if estado_col:
                    for row_idx in range(2, ws.max_row + 1):
                        estado_cell = ws.cell(row=row_idx, column=estado_col)
                        if estado_cell.value == "OK":
                            fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
                            # Pintar toda la fila de verde claro
                            for col in range(1, ws.max_column + 1):
                                ws.cell(row=row_idx, column=col).fill = fill
                        elif estado_cell.value == "ERROR":
                            fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
                            for col in range(1, ws.max_column + 1):
                                ws.cell(row=row_idx, column=col).fill = fill

        wb.save(ruta_archivo)
        escribir(f"✔️ Formato aplicado a: {ruta_archivo.name}")
    except Exception as e:
        escribir(f"✖️ Error al formatear {ruta_archivo.name}: {e}")


def consolidar_reportes(nombre_proceso: str, autor: str, df_original: pd.DataFrame) -> None:
    """
    Consolidar todos los archivos de error/alertas generados en la sesión en un único Excel,
    guardarlo localmente, enviar una copia individual al servidor (dentro de una carpeta
    con el nombre del autor) y actualizar el maestro siempre (con errores o con un
    registro de ejecución OK).
    """
    base_local = Path(base_path)
    reporte_local = base_local / "reporte_consolidado.xlsx"

    archivos_error = {
        "Largo de campos": "02 - errores_largo_campos.xlsx",
        "Columna tipo": "03 - errores_columna_tipo.xlsx",
        "Campos vacíos": "04 - alertas_campos.xlsx",
        "Redondeo": "05 - errores_redondeo.xlsx",
        "Inicio número cuenta": "06 - errores_inicio_numero_cuenta.xlsx",
        "Entidad cuenta": "07 - errores_entidad_cuenta.xlsx",
        "Filler": "08 - errores_filler.xlsx",
        "Justificación contable": "09 - errores_justificacion.xlsx",
        "Duplicados": "ALERTA_DUPLICADOS.xlsx"
    }

    datos = []
    metadatos_ejecucion = {
        "Proceso": nombre_proceso,
        "Autor": autor,
        "Computador": socket.gethostname(),
        "Fecha": datetime.now().strftime("%Y-%m-%d"),
        "Hora": datetime.now().strftime("%H:%M:%S")
    }

    # Leer archivos de error existentes
    for tipo, nombre in archivos_error.items():
        ruta = base_local / nombre
        if ruta.exists():
            try:
                df_temp = pd.read_excel(ruta, sheet_name=0, engine="openpyxl")
                df_temp["Tipo_error"] = tipo
                datos.append(df_temp)
                escribir(f"✔ Leído: {nombre} ({len(df_temp)} filas)")
            except Exception as e:
                escribir(f"➖ No se pudo leer {nombre}: {e}")

    # Crear Excel consolidado local (con todas las columnas, para reporte individual)
    try:
        with pd.ExcelWriter(reporte_local, engine="openpyxl") as writer:

            # Metadata
            metadata = metadatos_ejecucion.copy()
            if df_original is not None:
                metadata["Archivos procesados"] = ", ".join(df_original["__archivo_origen"].unique())
                metadata["Total registros"] = str(len(df_original))
            else:
                metadata["Archivos procesados"] = "No disponible"
                metadata["Total registros"] = "0"
            pd.DataFrame([metadata]).to_excel(writer, sheet_name="Metadata", index=False)

            # Resumen
            if datos:
                todos_errores = pd.concat(datos, ignore_index=True)
                resumen = todos_errores["Tipo_error"].value_counts().reset_index()
                resumen.columns = ["Tipo_error", "Cantidad"]
                resumen = resumen.sort_values("Cantidad", ascending=False)
                resumen.to_excel(writer, sheet_name="Resumen", index=False)
            else:
                pd.DataFrame({"Mensaje": ["✔️ No se encontraron errores en esta ejecución"]}) \
                    .to_excel(writer, sheet_name="Resumen", index=False)

            # Detalle (con todas las columnas, para el reporte local)
            if datos:
                detalle = pd.concat(datos, ignore_index=True)
                cols = ["Tipo_error"] + [c for c in detalle.columns if c != "Tipo_error"]
                detalle = detalle[cols]
                detalle.to_excel(writer, sheet_name="Detalle", index=False)

        escribir(f"✔️ Reporte consolidado local: {reporte_local}")

        # Aplicar formato al reporte local
        formatear_archivo_excel(reporte_local)

    except Exception as e:
        escribir(f"✖️ Error al generar el reporte consolidado local: {e}")
        return

    # --- Copia individual al servidor dentro de una carpeta por usuario ---
    try:
        ruta_servidor = Path(RUTA_SERVIDOR_REPORTES)
        carpeta_usuario = ruta_servidor / autor
        carpeta_usuario.mkdir(parents=True, exist_ok=True)

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        nombre_individual = f"reporte_{nombre_proceso}_{timestamp}_{socket.gethostname()}.xlsx"
        destino_individual = carpeta_usuario / nombre_individual

        shutil.copy2(reporte_local, destino_individual)
        escribir(f"✔️ Copia individual enviada al servidor: {destino_individual}")

    except Exception as e:
        escribir(f"✖️ Error al copiar el reporte individual: {e}")

    # --- Preparar el detalle para el maestro (solo las columnas definidas) ---
    if datos:
        detalle_completo = pd.concat(datos, ignore_index=True)
        columnas_base = [col for col in COLUMNAS_DETALLE_MAESTRO if col in detalle_completo.columns and col not in metadatos_ejecucion.keys()]
        if not columnas_base:
            if 'Tipo_error' in detalle_completo.columns:
                columnas_base = ['Tipo_error']
            else:
                columnas_base = []

        detalle_filtrado = detalle_completo[columnas_base].copy()
        for key, value in metadatos_ejecucion.items():
            detalle_filtrado[key] = value

        columnas_finales = [col for col in COLUMNAS_DETALLE_MAESTRO if col in detalle_filtrado.columns]
        detalle_filtrado = detalle_filtrado[columnas_finales]
    else:
        detalle_filtrado = pd.DataFrame([{
            "Tipo_error": "EJECUCION_OK",
            **metadatos_ejecucion
        }])
        columnas_finales = [col for col in COLUMNAS_DETALLE_MAESTRO if col in detalle_filtrado.columns]
        detalle_filtrado = detalle_filtrado[columnas_finales]

    # Actualizar el maestro con el detalle filtrado
    actualizar_maestro_servidor(detalle_filtrado, metadatos_ejecucion)


def actualizar_maestro_servidor(nuevo_detalle: pd.DataFrame, metadatos: dict) -> None:
    """
    Añade las filas del nuevo detalle al archivo maestro en el servidor,
    actualizando también las hojas de resumen (general, por proceso y diario).
    Maneja concurrencia con archivo de bloqueo con TTL y eliminación forzada.
    """
    ruta_servidor = Path(RUTA_SERVIDOR_REPORTES)
    carpeta_maestro = ruta_servidor / 'Reporte'
    carpeta_maestro.mkdir(parents=True, exist_ok=True)
    ruta_maestro = carpeta_maestro / NOMBRE_ARCHIVO_MAESTRO
    lock_file = ruta_servidor / "maestro.lock"
    TTL_LOCK = 60  # 1 minuto (ajustable)

    # Intentar adquirir el lock con reintentos y eliminación forzada
    lock_adquirido = False
    for intento in range(10):
        try:
            if lock_file.exists():
                # Si el lock es antiguo (más de TTL_LOCK segundos), eliminarlo
                if time.time() - os.path.getmtime(lock_file) > TTL_LOCK:
                    lock_file.unlink()
                    continue
                else:
                    time.sleep(1)
                    continue
            # Crear el lock
            lock_file.touch()
            lock_adquirido = True
            break
        except Exception:
            time.sleep(1)

    # Si no se pudo adquirir después de 10 intentos, forzar eliminación y reintentar una vez
    if not lock_adquirido:
        if lock_file.exists():
            try:
                lock_file.unlink()
                lock_file.touch()
                lock_adquirido = True
            except Exception as e:
                escribir(f"➖ No se pudo forzar la adquisición del lock del maestro: {e}")

    if not lock_adquirido:
        escribir("➖ No se pudo adquirir el lock. Se omite actualización del maestro.")
        return

    try:
        # Leer maestro existente
        if ruta_maestro.exists():
            with pd.ExcelFile(ruta_maestro) as xls:
                detalle_existente = pd.read_excel(xls, sheet_name="Detalle") if "Detalle" in xls.sheet_names else pd.DataFrame()
        else:
            detalle_existente = pd.DataFrame()

        # Concatenar
        detalle_actualizado = pd.concat([detalle_existente, nuevo_detalle], ignore_index=True)

        # --- Asegurar que tenemos Fecha y Hora como texto, y crear FechaHora combinada ---
        if 'Fecha' in detalle_actualizado.columns and 'Hora' in detalle_actualizado.columns:
            detalle_actualizado['FechaHora'] = pd.to_datetime(
                detalle_actualizado['Fecha'] + ' ' + detalle_actualizado['Hora'],
                errors='coerce'
            )
        else:
            detalle_actualizado['FechaHora'] = pd.NaT

        # --- Resumen General (por tipo de error) ---
        if not detalle_actualizado.empty:
            resumen_general = detalle_actualizado["Tipo_error"].value_counts().reset_index()
            resumen_general.columns = ["Tipo_error", "Cantidad"]
            resumen_general = resumen_general.sort_values("Cantidad", ascending=False)
        else:
            resumen_general = pd.DataFrame({"Mensaje": ["Sin registros"]})

        # --- Resumen Diario ---
        if "Fecha" in detalle_actualizado.columns and not detalle_actualizado.empty:
            resumen_diario = detalle_actualizado.groupby("Fecha").size().reset_index(name="Total_registros")
            resumen_diario = resumen_diario.sort_values("Fecha", ascending=False)
        else:
            resumen_diario = pd.DataFrame({"Mensaje": ["Sin datos de fecha"]})

        # --- Resumen por Proceso y Estado (mejorado) ---
        if not detalle_actualizado.empty:
            # Agrupar por Proceso y Tipo_error
            resumen_proc_estado = detalle_actualizado.groupby(['Proceso', 'Tipo_error']).size().unstack(fill_value=0).reset_index()
            # Asegurar columna EJECUCION_OK
            if 'EJECUCION_OK' not in resumen_proc_estado.columns:
                resumen_proc_estado['EJECUCION_OK'] = 0
            ok_col = 'EJECUCION_OK'

            # Calcular total y errores
            columnas_tipo = [col for col in resumen_proc_estado.columns if col != 'Proceso']
            resumen_proc_estado['Total'] = resumen_proc_estado[columnas_tipo].sum(axis=1)
            resumen_proc_estado['Con_errores'] = resumen_proc_estado['Total'] - resumen_proc_estado[ok_col]
            resumen_proc_estado['%_OK'] = (resumen_proc_estado[ok_col] / resumen_proc_estado['Total'] * 100).round(1).astype(str) + '%'

            # --- Última ejecución por proceso (usando FechaHora) ---
            if 'FechaHora' in detalle_actualizado.columns and not detalle_actualizado['FechaHora'].isna().all():
                # Obtener el índice de la fila con FechaHora máxima para cada proceso
                idx_ultimas = detalle_actualizado.groupby('Proceso')['FechaHora'].idxmax()
                ultimas_filas = detalle_actualizado.loc[idx_ultimas, ['Proceso', 'Fecha', 'Hora', 'Tipo_error']]
                ultimas_dict = {}
                for _, row in ultimas_filas.iterrows():
                    proc = row['Proceso']
                    ultimas_dict[proc] = {
                        'Fecha': row['Fecha'],
                        'Hora': row['Hora'],
                        'Tipo_error': row['Tipo_error']
                    }
                # Mapear al resumen
                resumen_proc_estado['Ultima_fecha'] = resumen_proc_estado['Proceso'].map(
                    lambda p: f"{ultimas_dict.get(p, {}).get('Fecha', '')} {ultimas_dict.get(p, {}).get('Hora', '')}"
                )
                resumen_proc_estado['Ultimo_estado'] = resumen_proc_estado['Proceso'].map(
                    lambda p: 'OK' if ultimas_dict.get(p, {}).get('Tipo_error') == 'EJECUCION_OK' else 'ERROR'
                )
            else:
                resumen_proc_estado['Ultima_fecha'] = ''
                resumen_proc_estado['Ultimo_estado'] = ''

            # Reordenar columnas
            columnas_orden = ['Proceso', 'Total', 'EJECUCION_OK', 'Con_errores', '%_OK', 'Ultima_fecha', 'Ultimo_estado']
            otras_columnas = [col for col in columnas_tipo if col not in ['EJECUCION_OK']]
            if otras_columnas:
                columnas_orden.extend(otras_columnas)
            resumen_proc_estado = resumen_proc_estado[[col for col in columnas_orden if col in resumen_proc_estado.columns]]
            resumen_proc_estado = resumen_proc_estado.sort_values('Proceso')
        else:
            resumen_proc_estado = pd.DataFrame({"Mensaje": ["Sin registros"]})

        # --- Guardar todas las hojas ---
        with pd.ExcelWriter(ruta_maestro, engine="openpyxl") as writer:
            detalle_actualizado.to_excel(writer, sheet_name="Detalle", index=False)
            resumen_general.to_excel(writer, sheet_name="Resumen_General", index=False)
            resumen_diario.to_excel(writer, sheet_name="Resumen_Diario", index=False)
            resumen_proc_estado.to_excel(writer, sheet_name="Resumen_Proceso_Estado", index=False)

            pd.DataFrame({
                "Ultima_actualizacion": [datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
                "Total_acumulado": [len(detalle_actualizado)]
            }).to_excel(writer, sheet_name="Metadata_Maestro", index=False)

        escribir(f"✔️ Maestro actualizado en el servidor: {ruta_maestro}")

        # Aplicar formato al maestro (todas las hojas)
        formatear_archivo_excel(ruta_maestro)

    except Exception as e:
        escribir(f"✖️ Error al actualizar el maestro: {e}")
    finally:
        # Eliminar el lock si existe
        if lock_file.exists():
            try:
                lock_file.unlink()
            except Exception as e:
                escribir(f"➖ No se pudo liberar el lock del maestro ({lock_file}): {e}")