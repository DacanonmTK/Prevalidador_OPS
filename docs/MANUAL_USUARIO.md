# Manual de Usuario — Pre-Validador OPS

Guía de instalación y uso para analistas de back-office.

Versión del manual: 2.1 — Agosto 2026 (actualiza al manual anterior, `README_PreValidador_OPS_v2.docx`, incorporando la nueva forma de instalación y la configuración de rutas).

---

## 1. ¿Qué es el Pre-Validador OPS?

Es una herramienta que revisa los archivos Excel de ajustes contables ("OPS") **antes** de que se monten en la ruta oficial del sistema bancario. Detecta errores de estructura, longitud de campos, valores inválidos, duplicados y coherencia de negocio, y genera reportes independientes por cada tipo de error encontrado.

No requiere conocimientos técnicos: se ejecuta con un doble clic y el propio programa va indicando en pantalla qué está haciendo y qué encontró.

---

## 2. Dos formas de usar el programa

Actualmente conviven dos formas de instalar y ejecutar el Pre-Validador. Para el uso diario, **ambas hacen exactamente lo mismo**: validan los mismos archivos, con las mismas reglas, y generan los mismos reportes. Lo único que cambia es cómo se arranca el programa.

| | Producción (recomendada) | Piloto / Prueba (nueva) |
|---|---|---|
| Qué es | Carpeta con los archivos del programa (Python) + `executer.bat` | Carpeta `PreValidadorOPS` con `PreValidadorOPS.exe` |
| Requiere Python instalado | Sí | No |
| Cómo se ejecuta | Doble clic en `executer.bat` | Doble clic en `PreValidadorOPS.exe` |
| Estado | Forma estándar, en uso desde la versión anterior | En prueba piloto en equipos seleccionados |

**¿Por qué existen dos formas?** La versión `.exe` se está probando en algunos equipos para confirmar que se instala y ejecuta sin problemas con los antivirus/EDR corporativos y que puede distribuirse fácilmente desde Software Center, antes de convertirla en la forma oficial de instalación (sin depender de tener Python instalado en cada equipo).

Si a tu equipo te instalaron la carpeta `PreValidadorOPS` con el `.exe`, usa la sección **"Piloto"** de este manual. Si tenés la carpeta clásica con `executer.bat`, usa la sección **"Producción"**. El resto del manual (uso diario, reportes, solución de problemas) aplica igual para ambas.

---

## 3. Estructura de archivos

### Canal Producción

| Archivo / Carpeta | Descripción |
|---|---|
| `Configuracion_parametros.py` | Configuración central: rutas, columnas, reglas de longitud y diccionarios de validación. |
| `config.ini` | Archivo de texto editable con las rutas de trabajo (ver sección 5). Opcional. |
| `pre-validador.py` | Orquestador principal. Punto de entrada del programa. |
| `executer.bat` | Único archivo que el usuario ejecuta. Lanza `pre-validador.py` con Python. |
| `validador/` | Paquete con la lógica de las validaciones de negocio. |
| `reporteria/` | Paquete que genera el reporte consolidado, el maestro compartido y gestiona el registro de usuarios. |
| `archivos/` | Carpeta donde se depositan los archivos OPS a validar. Se crea sola la primera vez. |

Todas estas carpetas y archivos deben copiarse juntos, en la misma ubicación, para que el programa funcione. Si falta `validador/` o `reporteria/`, el programa no inicia.

### Canal Piloto (.exe)

| Archivo / Carpeta | Descripción |
|---|---|
| `PreValidadorOPS.exe` | Programa ejecutable. Es lo único en lo que hay que hacer doble clic. |
| `config.ini` | Junto al `.exe`, editable de la misma forma que en el canal Producción. |
| (otros archivos internos) | Dependencias del programa. No es necesario tocarlos. |

---

## 4. Requisitos previos

**Solo aplica al canal Producción.** Si usás el `.exe` (canal Piloto), no necesitás instalar nada de esto: el ejecutable ya trae todo lo necesario.

- **Python 3.9 o superior**
  - Descarga: https://www.python.org/downloads/
  - Durante la instalación, marcar la casilla **"Add Python to PATH"**.
- **Librerías requeridas**: ejecutar en la consola (cmd):
  ```
  pip install pandas openpyxl
  ```
  Las demás librerías que usa el programa (`pathlib`, `os`, `re`, `time`) vienen incluidas con Python.

---

## 5. Instalación

### 5.1 Canal Producción

1. Crear la carpeta de trabajo (por defecto `C:\Prevalidador\`, salvo que sistemas indique otra).
2. Copiar dentro todos los archivos: `Configuracion_parametros.py`, `pre-validador.py`, `config.ini`, `executer.bat` y las carpetas `validador/` y `reporteria/` completas.
3. Hacer doble clic en `executer.bat`. El programa crea automáticamente la subcarpeta `archivos\`.
4. Crear un acceso directo de `executer.bat` y de la carpeta `archivos\` en el Escritorio para el uso diario.

### 5.2 Canal Piloto (.exe)

1. Copiar la carpeta completa `PreValidadorOPS` (tal como te la entregaron) a tu equipo, por ejemplo en `C:\Prevalidador\PreValidadorOPS`.
2. Hacer doble clic en `PreValidadorOPS.exe`. El programa crea automáticamente la subcarpeta `archivos\` la primera vez.
3. Crear un acceso directo de `PreValidadorOPS.exe` en el Escritorio para el uso diario.

No es necesario instalar Python ni ninguna librería adicional para este canal.

---

## 6. Configuración de rutas (`config.ini`)

Junto al programa (en ambos canales) hay un archivo de texto llamado **`config.ini`**. Es opcional y editable con el Bloc de notas — no requiere reinstalar ni recompilar nada para que un cambio surta efecto, solo guardarlo y volver a ejecutar el programa.

Controla tres cosas:

| Clave | Para qué sirve |
|---|---|
| `base_path` | Carpeta de trabajo local: ahí se crea `archivos\` (donde se colocan los Excel a validar) y se guardan los reportes de cada corrida. Por defecto `C:\Prevalidador`. |
| `ruta_servidor_reportes` | Carpeta o recurso de red compartido donde se guarda el reporte "maestro" con el historial de todos los usuarios (ver sección 9). Por defecto apunta a una subcarpeta local, así que el programa funciona igual sin tocar esta clave. |
| `nombre_archivo_maestro` | Nombre del archivo Excel maestro. Por defecto `reporte_maestro.xlsx`. |

**Para sistemas / soporte:** si hay que apuntar una instalación a otra carpeta local o a un servidor de red distinto, basta con editar estos valores en `config.ini` y guardar — no hace falta pedir un instalador nuevo ni tocar código.

**Importante:** si `config.ini` no existe, tiene una clave mal escrita, o no se puede leer por cualquier motivo, el programa **no se detiene**: simplemente usa los valores por defecto (los mismos que traía la versión anterior) y lo avisa por pantalla. Nunca es un error que impida validar el archivo.

---

## 7. Uso cotidiano

1. Copiar el archivo Excel dentro de la carpeta `archivos\`. El nombre debe contener la palabra **OPS** y tener extensión `.xlsx`, `.xls`, `.xlsm` o `.xlsb`.
2. Ejecutar el programa (`executer.bat` o `PreValidadorOPS.exe`, según tu instalación) desde el acceso directo del Escritorio.
3. La primera vez que lo uses en tu equipo, es posible que te pida tu **nombre completo** (ver sección 10).
4. Revisar los reportes generados en la carpeta de trabajo (por defecto `C:\Prevalidador\`).
5. Corregir los errores en el archivo original y repetir el proceso hasta obtener una validación exitosa.

---

## 8. Validaciones del programa

| Etapa | Validación | Descripción |
|---|---|---|
| 01 | Carga y columnas | Lee los archivos OPS, recorta el footer dinámicamente y verifica que estén todas las columnas esperadas. |
| 02 | Largo de campos | Verifica que cada campo tenga la longitud exacta o dentro del rango permitido. |
| 03 | Columna tipo | Solo acepta `P` o `N`, en mayúscula. |
| 04 | Campos vacíos | Alerta por campos requeridos que estén vacíos. No detiene el proceso. |
| 05 | Redondeo de valores | El campo "valor ajuste" debe tener exactamente 2 decimales. |
| 06 | Inicio de cuenta | El número de cuenta debe iniciar por 1 (ahorros) o 2 (corriente). |
| 07 | Entidad de cuenta | Solo se permite el código `0013`. |
| 08 | Filler | Solo se permite el valor `0`. |
| 09 | Justificación contable | Verifica coherencia entre el tipo (P/N) y la justificación contable registrada. |
| 10 | Duplicados | Alerta si hay registros completamente iguales. No detiene el proceso. |

Estas reglas de negocio no cambiaron respecto a la versión anterior.

---

## 9. Archivos de salida

| Archivo | Contenido |
|---|---|
| `errores.txt` | Log de errores críticos, con fecha y hora. |
| `log.txt` | Confirmación de éxito con recomendaciones. Solo se genera si la validación pasa sin errores. |
| `02 - errores_largo_campos.xlsx` | Filas con longitud de campo incorrecta. |
| `03 - errores_columna_tipo.xlsx` | Filas con valor inválido en la columna "tipo". |
| `04 - alertas_campos.xlsx` | Campos vacíos detectados (alerta, no error). |
| `05 - errores_redondeo.xlsx` | Valores sin redondeo a 2 decimales. |
| `06 - errores_inicio_numero_cuenta.xlsx` | Cuentas con prefijo inválido. |
| `07 - errores_entidad_cuenta.xlsx` | Entidades distintas a `0013`. |
| `08 - errores_filler.xlsx` | Valores de filler distintos a `0`. |
| `09 - errores_justificacion.xlsx` | Justificaciones no coherentes con el tipo P/N. |
| `ALERTA_DUPLICADOS.xlsx` | Registros duplicados detectados (alerta, no error). |
| `montos_mayores.xlsx` | Cuentas cuyo valor de ajuste acumulado supera el umbral definido (ver detalle abajo). |
| `reporte_consolidado.xlsx` | Resumen de toda la corrida en un solo archivo (ver sección 10). |

### Detalle: `montos_mayores.xlsx`

Este reporte agrupa las filas del archivo por número de cuenta y suma el "valor ajuste" de cada una. Si esa suma supera un umbral, la cuenta aparece en el archivo `montos_mayores.xlsx` como recordatorio para que confirmes que esos valores coinciden con lo relacionado en la OPS antes de montarla. El umbral depende del proceso:

- **Proceso `CBS_L60`:** el umbral es **$1.000.000**.
- **Cualquier otro proceso:** el umbral es **$3.000.000**.

Si ninguna cuenta supera el umbral, el archivo no se genera (y si existía uno de una corrida anterior, se elimina para no dejar información vieja).

---

## 10. Reporte consolidado y maestro compartido

Al final de cada corrida, además de los archivos de error individuales, el programa genera dos cosas:

1. **`reporte_consolidado.xlsx`** (local, en tu carpeta de trabajo): un único Excel con una hoja de metadatos de la corrida (proceso, autor, fecha, hora, archivos procesados), un resumen por tipo de error y el detalle completo. Es el archivo que conviene revisar primero después de cada validación.
2. **Reporte maestro compartido** (`reporte_maestro.xlsx`, en la carpeta configurada como servidor de reportes): además de guardar tu reporte local, el programa envía una copia a una carpeta compartida y actualiza un archivo maestro común a todos los usuarios. Ese maestro acumula el historial de todas las ejecuciones (con errores o exitosas) de todos los procesos, con un resumen de estado "OK" o "ERROR" por proceso y su última ejecución. Sirve para que alguien pueda revisar de un vistazo el historial de validaciones de todo el equipo, sin tener que pedirle el reporte a cada analista.

No necesitás hacer nada para que esto ocurra: sucede automáticamente al final de cada corrida, incluso cuando la validación es exitosa (se registra igualmente como una ejecución "OK").

---

## 11. ¿Por qué me pide mi nombre completo?

El programa identifica quién ejecutó cada validación (para el reporte maestro de la sección anterior). Si es la **primera vez** que corrés el programa en ese equipo (o en esa red, si aún no estás registrado), te va a pedir una sola vez que escribas tu nombre completo. Una vez que lo ingresás, el programa lo recuerda automáticamente y no te lo vuelve a preguntar en las siguientes corridas.

---

## 12. Parámetros configurables

Además de las rutas de `config.ini` (sección 6), el resto de los parámetros de negocio se definen en `Configuracion_parametros.py` (solo canal Producción; en el canal Piloto ya vienen incluidos en el `.exe`):

| Parámetro | Uso |
|---|---|
| `base_path` | Ruta de instalación. Por defecto `C:\Prevalidador\` (también editable desde `config.ini`). |
| `clave` | Palabra clave que debe contener el nombre del archivo. Por defecto `'OPS'`. |
| `Campos_a_validar` | Lista de columnas esperadas en el archivo OPS. |
| `largo_campos` | Reglas de longitud por campo (exacta o rango). |
| `justificacion_contable` | Diccionario con las justificaciones válidas por tipo P y N. |
| `columna_ancla` | Columnas usadas para detectar el fin real de los datos (recorte de footer). |

Estos parámetros son de negocio: si necesitás modificarlos (por ejemplo, agregar una nueva justificación contable), coordinalo con el equipo responsable de la herramienta en lugar de editarlos por tu cuenta.

---

## 13. Solución de problemas frecuentes

| Síntoma | Solución |
|---|---|
| `'python' no reconocido` | (Solo canal Producción) Reinstalar Python marcando "Add to PATH", o agregarlo manualmente al PATH del sistema. |
| `ModuleNotFoundError: pandas / openpyxl` | (Solo canal Producción) Ejecutar `pip install pandas openpyxl`. |
| `ModuleNotFoundError: validador` (o `reporteria`) | (Solo canal Producción) Verificar que las carpetas `validador/` y `reporteria/` estén en la misma ubicación que `pre-validador.py`. |
| No se encontró ningún archivo válido | Verificar que el nombre del archivo contenga la palabra **OPS**, que esté ubicado en la carpeta `archivos\` correcta, y que su extensión sea `.xlsx`, `.xls`, `.xlsm` o `.xlsb`. |
| El archivo no se pudo leer (posiblemente abierto) | El mensaje sugiere que el archivo puede estar abierto en Excel u otro programa en ese momento. Cerrarlo e intentar de nuevo. |
| El archivo no se pudo leer (error al abrirlo) | Puede estar dañado o protegido con contraseña. Verificar el archivo original y, si es necesario, pedir una copia sin contraseña. |
| Columnas faltantes | El Excel no tiene el formato esperado. Los encabezados deben estar en la fila 7. |
| No se pudo crear la carpeta de trabajo | El mensaje indica que puede ser un problema de permisos de escritura en esa ruta. Verificar permisos o avisar a sistemas, especialmente si `base_path`/`config.ini` apunta a una ruta de red. |
| La ventana se cierra al instante (canal Producción) | Ejecutar `executer.bat` desde una consola (cmd) para ver el mensaje de error completo antes de que se cierre. |

---

## 14. Notas adicionales

- El programa omite las primeras 6 filas del Excel; los encabezados deben estar en la fila 7.
- El recorte del footer descarta las filas finales que no tengan datos en al menos 3 de las 4 columnas de referencia definidas.
- Si colocás varios archivos OPS en la carpeta `archivos\`, todos se procesan en una sola corrida, y cada fila queda marcada con el archivo del que proviene para poder rastrearla.
- El número de fila que aparece en los reportes corresponde a la fila real dentro del Excel (ya ajustado automáticamente).
- Los campos numéricos se tratan como texto durante la validación, por lo que los ".0" sobrantes se eliminan antes de revisar longitudes.
- La experiencia de uso diario (copiar el archivo, ejecutar, revisar reportes) es la misma sin importar si tu instalación es del canal Producción o del canal Piloto.
