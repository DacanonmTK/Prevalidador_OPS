# Documentación técnica — Pre-Validador OPS

Documento dirigido a desarrolladores/mantenedores del proyecto. Describe el estado **actual** del código, tras la ronda de optimización, corrección de defectos, pruebas y empaquetamiento con PyInstaller. No es el manual de usuario final (ver `docs/MANUAL_USUARIO.md`).

## 1. Propósito y flujo general

El Pre-Validador OPS es un script Python que valida archivos Excel de ajustes contables ("OPS") contra un conjunto de reglas de negocio, antes de que esos archivos se monten en un proceso bancario externo. No es una librería ni un servicio: es un programa de un solo disparo (`python pre-validador.py`) pensado para correrse de forma interactiva en la consola, por cada usuario, cada vez que necesita validar un archivo.

Flujo de punta a punta, tal como está orquestado en `pre-validador.py`:

1. **Preparación**: se asegura que exista la carpeta de trabajo (`base_path` y `base_path/archivos`) y se borran los reportes de una ejecución anterior (`borrar_archivos_temporales()`).
2. **Carga**: `validador.carga.concatenar_datos()` busca en `carpeta_archivos` los Excel cuyo nombre contenga la palabra clave `OPS`, los lee, recorta el footer dinámicamente y valida que tengan las columnas esperadas; todos los archivos encontrados se concatenan en un único `DataFrame`.
3. **Metadatos de la corrida**: se extrae el nombre del proceso desde el nombre del primer archivo (o se pregunta por consola si no se pudo inferir) y se resuelve el nombre real del usuario (`reporteria.usuario.obtener_nombre_real_usuario()`).
4. **Validaciones de campos**: una secuencia de 9 pasos (`PASOS_VALIDACION`, ver sección 4) corre sobre el `DataFrame`, cada uno de forma independiente. Cada paso que encuentra problemas escribe su propio Excel de errores/alertas bajo `base_path` y no detiene a los demás.
5. **Montos mayores**: `validador.montos_mayores.montos_mayores()` agrupa por `numero de la cuenta` y genera un detalle de cuentas cuya suma de `valor ajuste` supera un umbral (1.000.000 si el proceso es `CBS_L60`, 3.000.000 en cualquier otro caso).
6. **Resultado en consola**: según haya o no duplicados/errores, se imprime un resumen y recomendaciones, y se registra un log de éxito en `log_exitoso` si no hubo errores.
7. **Reporte consolidado y maestro compartido**: en un bloque `finally` (corre siempre que exista `df`, haya habido error o no), `reporteria.reporte_consolidado.consolidar_reportes()` junta todos los reportes de error/alerta generados en la corrida en un único Excel local, envía una copia individual a una carpeta por usuario en `RUTA_SERVIDOR_REPORTES`, y agrega una fila de resumen a un Excel maestro compartido entre todos los usuarios (`Reporte/reporte_maestro.xlsx`), protegido con un lock de archivo con TTL para tolerar ejecuciones concurrentes de distintos usuarios contra el mismo recurso de red.

## 2. Mapa de módulos

| Archivo | Responsabilidad |
|---|---|
| `Configuracion_parametros.py` | Única fuente de verdad de configuración: rutas, esquema esperado (`Campos_a_validar`), reglas de negocio (`largo_campos`, `justificacion_contable`), la función `escribir()` (print con efecto máquina de escribir usado en todo el programa), `crear_carpeta_si_no_existe()`, y al final del archivo el mecanismo de carga de `config.ini` (sección 3). |
| `pre-validador.py` | Orquestador / entry point. Define `PasoValidacion` y `PASOS_VALIDACION`, corre el loop de validaciones, invoca montos mayores, imprime el resumen final y llama a `consolidar_reportes()` en el `finally`. |
| `validador/__init__.py` | Reexporta las funciones públicas de `carga`, `validaciones`, `reportes` y `montos_mayores` para que `pre-validador.py` pueda importarlas desde `validador` directamente. |
| `validador/carga.py` | `validar_columnas()` (columnas faltantes = error crítico, columnas extra al final = advertencia), `recortar_footer_dinamico()` (descarta filas finales sin datos usando las columnas ancla), `obtener_datos()` (descubre y lee archivos por extensión/motor, maneja archivos bloqueados o dañados) y `concatenar_datos()`. |
| `validador/validaciones.py` | Las 9 funciones `validar_*` que implementan cada regla de negocio (largo de campo, tipo, campos vacíos, redondeo, prefijo de cuenta, entidad, filler, justificación contable, duplicados). Todas comparten el mismo contrato con `exportar_errores()` (ver sección 4). |
| `validador/reportes.py` | `borrar_archivos_temporales()` (limpieza previa a cada corrida) y `exportar_errores()`, el sumidero común de todas las validaciones: escribe el Excel de errores con el offset de fila +8 y **siempre lanza una excepción**. |
| `validador/montos_mayores.py` | `montos_mayores()`: agrupa por cuenta, suma `valor ajuste` (con `pd.to_numeric(..., errors="coerce")`), filtra por umbral y exporta el detalle a Excel. |
| `validador/utils.py` | `formato_para_columnas()` (aplica estilos de encabezado/celda con `openpyxl` a un reporte ya escrito) y `formatea_nombre_columna()` (convierte `Unnamed: N` en `Columna <LETRA>` para mensajes legibles). |
| `reporteria/reporte_consolidado.py` | `formatear_archivo_excel()` (estilo genérico + resaltado OK/ERROR en la hoja `Resumen_Proceso_Estado`), `consolidar_reportes()` (arma el consolidado local + copia individual al servidor + detalle para el maestro) y `actualizar_maestro_servidor()` (mezcla el detalle nuevo en el maestro compartido, recalcula hojas de resumen general/diario/por-proceso, y maneja el lock `maestro.lock`). |
| `reporteria/usuario.py` | `obtener_nombre_real_usuario()` (resuelve el login de Windows a un nombre real leyendo `usuarios.txt` en el servidor, con respaldo local y `input()` interactivo como último recurso) y `registrar_usuario()` (agrega o reemplaza la línea del usuario, con su propio lock). |
| `tests/` | Suite de pytest (sección 6). |
| `pre_validador.spec` / `version_info.txt` | Especificación de PyInstaller y metadata de versión del `.exe` (sección 7). |
| `config.ini` | Configuración externa de rutas, shipeada junto al `.exe` y también presente en el repo para desarrollo (sección 3). |

## 3. Configuración externa (`config.ini`)

### Mecanismo

Al final de `Configuracion_parametros.py`, después de que **todos** los valores por defecto ya quedaron definidos como constantes normales del módulo, se ejecuta un bloque que intenta sobreescribir un subconjunto de esos valores desde un archivo `config.ini` externo:

- `_ubicar_config_ini()`: decide dónde buscar el archivo. Si `sys.frozen` es verdadero (el programa corre como `.exe` empaquetado por PyInstaller), busca junto al ejecutable (`Path(sys.executable).parent`); si no, junto al propio `Configuracion_parametros.py` (`Path(__file__).resolve().parent`), es decir la raíz del repo en desarrollo.
- `_cargar_config_externa()`: si el archivo no existe, retorna sin hacer nada (los defaults embebidos quedan intactos). Si existe, lo parsea con `configparser.ConfigParser()` y, solo si están presentes, sobreescribe `base_path`, `RUTA_SERVIDOR_REPORTES` y `NOMBRE_ARCHIVO_MAESTRO` desde la sección `[Rutas]`. Cualquier excepción durante la lectura/parseo (archivo corrupto, sección ausente, encoding inválido) se captura, se avisa por `escribir()` y **nunca se propaga**: un `config.ini` roto no puede detener la validación.
- `_recalcular_rutas_derivadas()`: como `carpeta_archivos` y las 12 rutas de reporte (`ruta_error_largo_campos`, `ruta_columna_tipo`, etc.) se calculan originalmente a partir de `base_path`, si `config.ini` cambió `base_path` hace falta recalcularlas explícitamente; esta función las reconstruye todas como `str(base_path / "...")`. Se llama siempre, exista o no `config.ini`, justo después de `_cargar_config_externa()`.

Precedencia: **`config.ini` > defaults embebidos en el código**. Nunca al revés, y nunca hay una tercera fuente (no hay variables de entorno ni argumentos de línea de comandos).

### Qué claves controla (y qué NO)

`config.ini` solo cubre tres claves, todas rutas/nombres de infraestructura, bajo `[Rutas]`:

- `base_path`: carpeta de trabajo local (de aquí cuelgan `archivos/` y todos los reportes por-ejecución).
- `ruta_servidor_reportes`: ubicación del "servidor" compartido donde se consolida el maestro entre todos los usuarios.
- `nombre_archivo_maestro`: nombre del Excel maestro dentro de `ruta_servidor_reportes/Reporte/`.

Deliberadamente **no** cubre reglas de negocio: `largo_campos`, `justificacion_contable`, `Campos_a_validar`, `columna_ancla`, `clave`, `omitir`, `exts` siguen siendo solo-código. Esto es intencional: esas reglas definen qué es un archivo válido y cambiarlas sin control de versiones ni revisión sería un riesgo operativo; las únicas cosas que un usuario/TI debe poder tocar sin recompilar son rutas de infraestructura, que varían por máquina o por entorno pero no cambian el criterio de validación.

### Default fail-safe de `ruta_servidor_reportes`

El default embebido de `RUTA_SERVIDOR_REPORTES` es `base_path / "ServidorReportes"` (una subcarpeta local, no una ruta de red). Esto es deliberado: un valor que apuntara a un recurso de red inexistente o específico de un desarrollador rompería la consolidación del maestro para cualquier otra máquina (ver defecto corregido en sección 5). Con el default actual, el programa funciona de punta a punta sin configurar nada — para consolidar el maestro entre varios equipos hace falta editar `config.ini` y apuntar `ruta_servidor_reportes` a un recurso compartido real.

## 4. El loop de validaciones (`PasoValidacion`)

### Antes / después

`pre-validador.py` reemplazó 9 bloques `try/except` casi idénticos (llamar a la validación → si falla, mostrar mensaje → incrementar contador → loggear a `errores.txt` → formatear el Excel de salida con `openpyxl`) por una lista de datos (`PASOS_VALIDACION: List[PasoValidacion]`) y un único loop `for paso in PASOS_VALIDACION:` que ejecuta esa misma secuencia de acciones para cualquier paso.

`PasoValidacion` es un `NamedTuple` con estos campos:

```python
class PasoValidacion(NamedTuple):
    encabezado_log: str          # título que va al bloque en errores.txt
    mensaje_progreso: str        # se imprime antes de correr la validación
    funcion: Callable[[], None]  # la validación en sí, ej. lambda: validar_largo_campos(df)
    mensaje_falla: str           # mensaje mostrado si la validación lanza excepción
    ruta_reporte: str            # ruta del Excel que esa validación pudo haber escrito
    hoja: str                    # nombre de hoja dentro de ese Excel
    columnas_formato: list       # columnas a las que formato_para_columnas() aplica estilo
    cuenta_como_error: bool = True
    etiqueta_log: str = "error"  # "error" o "alerta", solo afecta el texto del log
```

### Contrato que debe cumplir cada `validar_*`

Todas las funciones de `validador/validaciones.py` (y `montos_mayores`, aunque corre fuera del loop, ver más abajo) siguen el mismo contrato:

- Si no encuentra ningún problema, **retorna normalmente** (devuelve el `df`, sin lanzar nada). El loop no hace nada especial en ese caso: simplemente pasa al siguiente paso.
- Si encuentra filas con problemas, arma un DataFrame de errores/alertas, le agrega las columnas `Causal`, `campo_evento` y `descripcion`, y se lo pasa a `validador.reportes.exportar_errores(df_errores, ruta, mensaje, sheet_name)`. Esa función escribe el Excel (con el índice de fila desplazado +8 para que coincida con la fila real en el archivo Excel original) y **siempre lanza una excepción** con el mensaje recibido — nunca retorna. Ese `raise` es la señal que el `except Exception as e:` del loop en `pre-validador.py` captura para: mostrar `paso.mensaje_falla` y el mensaje real, incrementar `errores_totales` (si `cuenta_como_error` es `True`), escribir el bloque correspondiente en `errores.txt`, y llamar a `formato_para_columnas(paso.ruta_reporte, paso.hoja, paso.columnas_formato)` para darle estilo al Excel recién escrito.

En otras palabras: **una validación nunca decide por sí misma si "cuenta como error"** ni si detiene el programa — eso lo decide enteramente el loop, a través de los campos de `PasoValidacion`. La función de validación solo decide si hay o no filas problemáticas.

### Cómo agregar un nuevo paso de validación

1. Escribir la función `validar_nueva_regla(df)` en `validador/validaciones.py` siguiendo el patrón de las demás: filtrar filas problemáticas, agregar `Causal`/`campo_evento`/`descripcion`, llamar a `exportar_errores(...)` si hay alguna, o `escribir("✔ ...")` y retornar `df` si no hay ninguna.
2. Definir una ruta de salida para su reporte en `Configuracion_parametros.py` (constante `ruta_nueva_regla`, agregada también a `_recalcular_rutas_derivadas()` y a la lista de `borrar_archivos_temporales()` en `validador/reportes.py`).
3. Exportar la función desde `validador/__init__.py` e importarla en `pre-validador.py`.
4. Agregar un nuevo `PasoValidacion(...)` a la lista `PASOS_VALIDACION`, por ejemplo:

```python
PasoValidacion(
    encabezado_log="10 - Validación de nueva regla.",
    mensaje_progreso="Validando nueva regla...\n",
    funcion=lambda: validar_nueva_regla(df),
    mensaje_falla="Se encontraron errores en la nueva regla.\n",
    ruta_reporte=ruta_nueva_regla,
    hoja="Errores Nueva Regla",
    columnas_formato=['Fila en Excel', '__archivo_origen', 'Causal', 'campo_evento', 'descripcion'],
),
```

No hace falta tocar el loop en sí: agregar el paso a la lista es suficiente.

### Dos comportamientos especiales a no romper (paso de duplicados)

El paso `ALERTA_DUPLICADOS` (última entrada de `PASOS_VALIDACION`) es distinto de los demás en dos aspectos, preservados a propósito desde el comportamiento original:

- **No cuenta como error**: usa `cuenta_como_error=False`, así que aunque `validar_duplicados()` lance excepción (porque encontró duplicados), `errores_totales` no se incrementa. Un archivo con solo duplicados sigue considerándose "sin errores críticos" a efectos del resumen final, aunque el programa igual avisa explícitamente que hay que revisarlos antes de montar el archivo.
- **Sin columna `Causal` en `columnas_formato`**: a diferencia de los demás pasos, su lista de columnas a formatear es `['Fila en Excel', '__archivo_origen', 'campo_evento', 'descripcion']`, sin `'Causal'`. El DataFrame que exporta `validar_duplicados()` sí incluye la columna `Causal` (con valor `"ALERTA"`), pero el formateo visual del Excel de salida deliberadamente no le aplica estilo a esa columna en particular.

Quien agregue un paso nuevo copiando el de duplicados como plantilla debe revisar explícitamente si estos dos comportamientos aplican a su caso o si debe usar los defaults (`cuenta_como_error=True`, `Causal` incluida en `columnas_formato`), que es lo que usan los otros 7 pasos.

### `montos_mayores` queda fuera del loop

`montos_mayores()` no está en `PASOS_VALIDACION`: su firma es distinta (recibe el `df`, un umbral numérico, una ruta y un comentario) y su umbral depende del nombre del proceso (`CBS_L60` vs. cualquier otro), una decisión que no encaja limpiamente en la tabla de pasos. Se sigue invocando con su propio `try/except` inmediatamente después del loop, en `pre-validador.py`.

## 5. Defectos corregidos en este refactor

Lista de qué se corrigió y por qué (no se tocó ninguna regla de negocio: umbrales, valores válidos y criterios de validación quedaron intactos):

- **`RUTA_SERVIDOR_REPORTES`/`base_local` apuntando a una ruta fija de un desarrollador**: antes apuntaba al OneDrive personal de quien desarrolló el script originalmente, lo que rompía la consolidación del maestro para cualquier otro usuario/máquina. Ahora el default embebido es `base_path / "ServidorReportes"` (subcarpeta local, funciona sin configurar nada) y es sobreescribible vía `config.ini` (sección 3).
- **`except: pass` silenciosos**: en `reporteria/usuario.py` y en la limpieza del lock de `reporteria/reporte_consolidado.py`, varios bloques atrapaban errores de I/O de red (lectura/escritura de `usuarios.txt`, liberación del lock) sin dejar ningún rastro. Se reemplazaron por `except Exception as e: escribir(f"➖ ...: {e}")`, reutilizando el patrón de aviso suave (`➖`) ya usado en el mismo archivo. La tolerancia a fallos no cambió — ahora esos fallos son visibles en consola/log en vez de desaparecer silenciosamente.
- **`errors="coerce"` en `montos_mayores.py`**: `pd.to_numeric(df['valor ajuste'])` se llamaba sin `errors="coerce"`, a diferencia del resto del código; un valor no numérico en `valor ajuste` lanzaba una excepción no controlada. `groupby().sum()` ya ignora `NaN`, así que el fix solo evita el crash.
- **Rama muerta de `engine='calamine'`**: en `validador/carga.py`, un bloque para leer `.xlsb` con `python-calamine` nunca se ejecutaba porque esa dependencia no está instalada en el proyecto; siempre caía a `engine='pyxlsb'`. Se eliminó, dejando `pyxlsb` como único motor para `.xlsb`.
- **`while True` muerto**: un bloque `while True: ... break` alrededor de la llamada a `montos_mayores()` en `pre-validador.py` no iteraba nunca (siempre hacía `break` en la primera pasada) y tenía un `else` inalcanzable. Se limpió a un `try/except` simple.
- **Guard de creación de carpeta de trabajo**: `crear_carpeta_si_no_existe()` antes solo registraba el error con `escribir()` si fallaba por permisos y seguía como si la carpeta existiera, garantizando un crash más adelante con un error de bajo nivel y menos claro. Ahora, si la creación falla, lanza una excepción explícita ("No se pudo crear la carpeta de trabajo en `<ruta>`. Verifique permisos de escritura...") que el `try/except` general de `pre-validador.py` captura y reporta de forma controlada.
- **`UnicodeEncodeError` en consolas sin UTF-8**: el programa usa símbolos Unicode (✔️, ⚠️, 🚧, etc.) en casi todos los `escribir()`/`print()`. En una consola Windows configurada en cp1252/850 (frecuente según la configuración regional), eso lanzaba `UnicodeEncodeError` y detenía el programa por un problema de consola, no de datos. Fix de un único punto al inicio de `Configuracion_parametros.py`: `sys.stdout.reconfigure(encoding="utf-8", errors="replace")`.
- **Mensajes de error más accionables al leer archivos**: en `obtener_datos()` (`validador/carga.py`), un archivo bloqueado (abierto en Excel) o dañado ya se capturaba y se seguía con el siguiente, pero el mensaje mostraba la excepción cruda de pandas/openpyxl. Ahora nombra la causa probable ("es posible que esté abierto en Excel u otro programa", "verifique que el archivo no esté dañado o protegido con contraseña"). El caso de no encontrar ningún archivo válido también amplía el mensaje para sugerir revisar la clave `OPS` en el nombre y la carpeta correcta.

## 6. Pruebas (`tests/`)

### Cómo correr

Desde la raíz del repo (necesario para que las rutas relativas de `tests/conftest.py` resuelvan bien):

```bash
pip install -r requirements.txt   # incluye pytest
pytest
```

`tests/conftest.py` agrega la raíz del repo a `sys.path` para que `validador`, `reporteria` y `Configuracion_parametros` sean importables sin instalar el proyecto como paquete (no hay `pyproject.toml`/`setup.py`).

### Qué cubre cada archivo

- **`tests/helpers.py`**: no es un archivo de pruebas en sí — define `FILA_VALIDA_BASE` (una fila 100% válida según todas las reglas) y `df_de_filas(*overrides)` para construir DataFrames de prueba variando solo el campo bajo prueba, usado por `test_validaciones.py`.
- **`tests/test_validaciones.py`**: las 9 funciones `validar_*` de `validador/validaciones.py`, con casos válido/límite/inválido por regla (longitud exacta vs. lista `[9,12]` vs. rango; `tipo` en minúscula como caso inválido documentado, sin corregir por ser regla de negocio; entidad de cuenta con `zfill(4)`; duplicados con coincidencia total en ≥2 filas vs. una sola columna distinta). Usa el patrón de mock descrito abajo.
- **`tests/test_carga.py`**: `validar_columnas()` (exacto, faltante = error crítico, extra después del límite = advertencia), `recortar_footer_dinamico()` (descarta filas finales sin datos, conserva filas finales con suficiente dato), y una integración liviana de `obtener_datos()` escribiendo `.xlsx` reales con `openpyxl` en `tmp_path` (no toca `C:\Prevalidador`).
- **`tests/test_montos_mayores.py`**: agrupación y filtro por umbral, el caso "no supera umbral → no genera archivo", y la regresión específica del fix `errors="coerce"` (un valor no numérico en `valor ajuste` no debe crashear).
- **`tests/test_reportes.py`**: `exportar_errores()` — verifica el offset de fila `índice + 8` (para que la fila reportada coincida con la fila real del Excel original) y que siempre lanza excepción.
- **`tests/test_usuario.py`**: `registrar_usuario()` — agregar un usuario nuevo y reemplazar (no duplicar) uno ya existente en el archivo de usuarios, con rutas parcheadas hacia `tmp_path`.
- **`tests/test_utils.py`**: `formatea_nombre_columna()`, parametrizado sobre varios índices de `Unnamed: N` y nombres de columna normales.
- **`tests/test_config.py`**: el cargador de `config.ini` — sin archivo mantiene los defaults, un archivo parcial solo sobreescribe las claves presentes, un archivo corrupto no crashea, y `_recalcular_rutas_derivadas()` sigue correctamente a un `base_path` cambiado.

Deliberadamente sin pruebas automatizadas (documentado como decisión, no como omisión): la generación multi-hoja de `reporte_consolidado.py`, el formateo visual de `formato_para_columnas()`/`formatear_archivo_excel()`, y el timing del lock TTL — su retorno frente a mockear todo eso es bajo comparado con una revisión visual del Excel resultante.

### Patrón para probar `validar_*` sin tocar disco

`tests/test_validaciones.py` reemplaza `validaciones.exportar_errores` (vía `monkeypatch.setattr`) por un doble que **respeta el contrato real**: captura el DataFrame de errores en un diccionario para poder inspeccionarlo después, y — igual que el real — **siempre lanza una excepción**:

```python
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
```

Esto permite probar las 9 validaciones sin escribir ningún Excel a disco y sin cambiar el comportamiento observable: el test para el caso "sin errores" verifica que `capturado` siga vacío (la función retornó normalmente), y el test para el caso "con errores" usa `pytest.raises(Exception)` e inspecciona `capturado["df"]` para verificar `campo_evento`, `descripcion` y `Causal`. Cualquier prueba nueva de una validación que siga el mismo contrato (retorna normal / exporta y lanza) puede reutilizar este mismo fixture.

## 7. Empaquetamiento con PyInstaller

### El spec (`pre_validador.spec`)

Modo **`--onedir`** (no `--onefile`): la salida es una carpeta `dist/PreValidadorOPS/` con `PreValidadorOPS.exe` y sus dependencias, en vez de un único ejecutable autoextraíble. Se eligió así porque el patrón de auto-extracción a una carpeta temporal antes de correr, propio de `--onefile`, es exactamente el comportamiento que un EDR como SentinelOne suele interpretar como "dropper" (malware que se descomprime a sí mismo en tiempo de ejecución).

Puntos clave del `Analysis(...)`/`EXE(...)`:

- **`hiddenimports=['pyxlsb']`**: `pyxlsb` solo se referencia en `validador/carga.py` como el string `engine='pyxlsb'` pasado a `pd.read_excel`, nunca como `import pyxlsb` explícito. El análisis estático de PyInstaller no puede detectar esa dependencia dinámica por sí solo: sin este hidden import, el build compila y funciona bien contra `.xlsx`/`.xlsm` de prueba, y solo falla con `ModuleNotFoundError` la primera vez que un usuario real abre un `.xlsb`.
- **`datas=[('config.ini', '.')]`**: empaqueta el `config.ini` del repo dentro del build, para que quede junto al `.exe` en `dist/PreValidadorOPS/` y sea editable por TI sin recompilar.
- **`upx=False`**: UPX (compresión de ejecutables) queda desactivado a propósito — un `.exe` comprimido con UPX, sin metadata de versión, es un patrón clásico de falso positivo para EDR/antivirus corporativo (SentinelOne, Qualys).
- **`version='version_info.txt'`**: agrega metadata real de versión (compañía `Indra`, nombre de producto `Pre-Validador OPS`, descripción, versión `2.0.0.0`) al `.exe`, otra señal que ese tipo de heurísticas usa para distinguir software legítimo de malware.
- **`console=True`**: obligatorio — `escribir()` y los `input()` interactivos (nombre de proceso de respaldo cuando no se puede inferir del nombre del archivo, registro de usuario la primera vez que corre en una máquina) requieren una consola real, no una ventana sin consola.
- **`contents_directory='.'`**: PyInstaller 6.x por defecto mete todo el contenido del `--onedir` (incluido `config.ini` vía `datas`) dentro de una subcarpeta `_internal/`, lejos del `.exe`. Este ajuste restaura el layout plano clásico donde `config.ini` queda justo al lado del ejecutable, visible y editable a simple vista — sin él, un usuario buscando `config.ini` junto al `.exe` no lo encontraría.

### Build

```bash
pyinstaller pre_validador.spec
```

Salida: `dist/PreValidadorOPS/` (`PreValidadorOPS.exe` + dependencias + `config.ini`).

### Checklist de smoke test (ya corrido manualmente)

- Creación de carpetas de trabajo al primer arranque (`base_path`, `carpeta_archivos`) cuando no existen.
- Lectura de archivos `.xlsx` y `.xlsm` reales de punta a punta.
- Edición de `config.ini` junto al `.exe`, cambiando `base_path`/`ruta_servidor_reportes`/`nombre_archivo_maestro` y confirmando que el comportamiento cambia sin recompilar.
- Los `input()` interactivos (nombre de proceso de respaldo, registro de usuario) funcionan correctamente dentro de la consola del ejecutable empaquetado.

**Pendiente**: verificar la lectura de un `.xlsb` real contra el `.exe` empaquetado. No se pudo generar un `.xlsb` genuino en el entorno de desarrollo (requiere Microsoft Excel instalado para producirlo correctamente); el `hiddenimport` de `pyxlsb` está declarado en el spec por la razón ya explicada, pero el camino completo con un archivo `.xlsb` real todavía no se ejecutó de punta a punta contra el build empaquetado.

## 8. Los dos canales de distribución

El proyecto se distribuye por dos canales, **ambos ejecutando exactamente el mismo código fuente y el mismo `config.ini`** (ninguna regla de negocio ni comportamiento difiere entre uno y otro):

- **`executer.bat` + código fuente Python — canal de PRODUCCIÓN.** Simplemente hace `cd` a su propio directorio y corre `python pre-validador.py` (con `pause` al final para que la consola no se cierre sola). Requiere que el equipo tenga Python y las dependencias de `requirements.txt` (`pandas`, `openpyxl`, `pyxlsb`) ya instaladas. Es el flujo ya usado y aceptado por los controles de seguridad existentes, y sigue siendo el canal de producción mientras el `.exe` no esté validado por el equipo de seguridad.
- **`PreValidadorOPS.exe` — canal de PRUEBA/PILOTO.** Build de PyInstaller (`--onedir`), pensado para instalarse en un conjunto reducido de equipos seleccionados y validar que SentinelOne, Qualys y Zscaler no lo bloqueen, y que pueda desplegarse a través de Configuration Manager/Software Center como una aplicación gestionada. No requiere Python instalado en el equipo destino. Su eventual promoción a canal de producción, en reemplazo de `executer.bat`, es una decisión futura condicionada a que el piloto no reporte bloqueos ni falsos positivos por parte del equipo de seguridad.

Ningún ajuste de build garantiza por sí solo que el `.exe` no sea puesto en cuarentena la primera vez que se ejecuta en un equipo con esos controles activos — eso requiere coordinación explícita con el equipo de seguridad (lista blanca por hash/ruta) antes de cualquier distribución más allá del piloto.
