# Pre-Validador OPS

Herramienta interna que valida archivos Excel de ajustes contables ("OPS") contra un conjunto de reglas de
negocio, antes de que se monten en el proceso bancario correspondiente. Detecta errores de estructura,
longitud de campos, valores inválidos, duplicados y coherencia de negocio, y genera un reporte independiente
por cada tipo de problema encontrado.

## Documentación

- **[docs/MANUAL_USUARIO.md](docs/MANUAL_USUARIO.md)** — instalación y uso diario, para analistas de back-office.
- **[docs/DOCUMENTACION_TECNICA.md](docs/DOCUMENTACION_TECNICA.md)** — arquitectura, configuración, pruebas y
  empaquetamiento, para quien mantenga el código.

## Dos formas de instalar y ejecutar

| | Producción | Piloto |
|---|---|---|
| Qué es | Código fuente Python + `executer.bat` | Carpeta con `PreValidadorOPS.exe` |
| Requiere Python instalado | Sí | No |
| Cómo se ejecuta | Doble clic en `executer.bat` | Doble clic en `PreValidadorOPS.exe` |
| Estado | Canal estándar en uso | En prueba en equipos seleccionados, antes de coordinar con el equipo de seguridad su distribución más amplia |

Ambos canales corren el mismo código y leen el mismo `config.ini` (rutas de trabajo, editable sin recompilar).
Detalle completo en el manual de usuario.

## Desarrollo

```bash
pip install -r requirements.txt   # pandas, openpyxl, pyxlsb + pytest y pyinstaller (build/dev)
pytest                            # 54 pruebas, no tocan C:\Prevalidador
python pre-validador.py           # correr desde código fuente
```

### Generar el `.exe` (canal piloto)

```bash
pyinstaller pre_validador.spec
```

La salida queda en `dist/PreValidadorOPS/` (`.exe` + dependencias + `config.ini`, todo en la misma carpeta).
Detalle de por qué el spec está armado así (modo `--onedir`, `upx=False`, metadata de versión) en la
documentación técnica.

## Estructura del repositorio

```
pre-validador.py            Orquestador / entry point
Configuracion_parametros.py Configuración central + carga de config.ini
config.ini                  Configuración externa de rutas (editable)
validador/                  Lógica de las 9 reglas de validación de negocio
reporteria/                 Reporte consolidado, maestro compartido, registro de usuarios
tests/                      Suite de pytest
docs/                       Documentación técnica y manual de usuario
pre_validador.spec          Spec de PyInstaller para el .exe
executer.bat                Lanza el programa desde código fuente
```
