# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

A Spanish-language internal back-office tool ("Pre-Validador de OPS") that validates Excel files containing
accounting adjustment orders ("OPS") before they are submitted into a downstream process. It is a standalone
script, not a library or web app: there is no test suite, no build step, and no dependency manifest
(`requirements.txt`/`pyproject.toml`) — dependencies (`pandas`, `openpyxl`, `pyxlsb`, optionally
`python-calamine` for `.xlsb`) must already be installed in the environment.

## Running it

```bash
python pre-validador.py
```

or double-click `executer.bat` (runs the script from its own directory, then pauses so the console stays open).

There is no CLI argument parsing, no test runner, and no linter configured. Input files are discovered
automatically from a fixed folder (see below) — there is no way to pass a file path on the command line.

## Big-picture architecture

**Everything is driven by hardcoded configuration in `Configuracion_parametros.py`.** When asked to change
validation rules, column names, field lengths, valid values, or file paths, that module is almost always the
right place — not the validation functions themselves. It defines:
- File discovery: `base_path` (`C:\Prevalidador`), `carpeta_archivos`, the filename `clave` ("OPS") files must
  contain, the `omitir` list of filename substrings to exclude, and accepted `exts`.
- Expected schema: `Campos_a_validar` (required columns), `columna_ancla` (columns used to detect the real
  end of data vs. footer junk), `largo_campos` (per-field length rules: int = exact, list = allowed set,
  tuple = min/max range), `justificacion_contable` (allowed accounting-justification text per `tipo` P/N).
  All row-based validations in `validador/validaciones.py` read their rules from these dicts.
- Output paths: one path per validation report (`ruta_error_largo_campos`, `ruta_columna_tipo`, etc.), all
  written under `C:\Prevalidador`.
- `escribir()`: a typewriter-effect `print` used everywhere instead of plain `print` for user-facing messages.

**Pipeline, orchestrated top-to-bottom in `pre-validador.py`:**
1. `validador.carga.concatenar_datos()` → `obtener_datos()`: scans `carpeta_archivos` for matching files,
   reads each with the engine appropriate to its extension (skipping the first 6 header rows), calls
   `recortar_footer_dinamico()` to drop trailing footer rows (a row counts as "real data" only if at least 3
   of the anchor columns are non-empty), validates the column set via `validar_columnas()` (missing columns
   → fatal exception; extra columns → exception too, caught and reported as a warning), tags every row with
   `__archivo_origen`, and concatenates all matched files into one `DataFrame`.
2. A sequence of independent validations from `validador/validaciones.py`, each run in its own `try/except`
   block in `pre-validador.py` so one failing validation doesn't stop the rest: field length, `tipo` (must be
   `P`/`N`), empty-field alerts, 2-decimal rounding on `valor ajuste`, account-number prefix, account entity
   code, `filler` value, accounting-justification/`tipo` consistency, and full-row duplicate detection.
3. `validador.reportes.exportar_errores()` is the shared sink every validation funnels through: it writes the
   offending rows to a per-validation `.xlsx` under `C:\Prevalidador` (row index shifted by 8 to match the
   original Excel row numbers) and then **always raises an exception** — that raise is the signal
   `pre-validador.py`'s `except` blocks catch to log the error and increment `errores_totales`. A validation
   function that finds no problems returns normally instead.
4. `validador.montos_mayores.montos_mayores()` builds a "large amounts" summary grouped by account number,
   with the threshold depending on the process name (`CBS_L60` → 1,000,000; anything else → 3,000,000).
5. `validador/utils.py`'s `formato_para_columnas()` re-opens each generated report with `openpyxl` to apply
   header/cell styling — called once per report, right after that report is written.
6. `reporteria/reporte_consolidado.py`'s `consolidar_reportes()` always runs in the `finally` block (whether
   or not validations failed), regardless of exceptions earlier: it re-reads every per-validation report file
   that exists, builds a consolidated local workbook (`C:\Prevalidador\reporte_consolidado.xlsx`), copies it
   to a network location under the current user's name (`RUTA_SERVIDOR_REPORTES/<autor>/`), and appends a
   summary row into a **shared cross-user master workbook** (`Reporte/reporte_maestro.xlsx`) with per-process
   OK/error rollups. Writing to that shared master is guarded by a simple TTL-based lock file
   (`maestro.lock`) since multiple users can run the validator concurrently against the same network share.
7. `reporteria/usuario.py`'s `obtener_nombre_real_usuario()` resolves the current Windows login to a display
   name by reading a shared `usuarios.txt` on the network path first, falling back to a local backup file,
   and finally prompting the user interactively and registering the answer back to the shared file (also
   lock-guarded). This is why running the script can block on `input()` if the user isn't already registered.

**Key implication for edits:** most functions in `validador/validaciones.py` follow the same shape — filter
rows, tag them with `Causal`/`campo_evento`/`descripcion`, and hand off to `exportar_errores()`. A new
validation should follow that same pattern rather than inventing a new reporting mechanism.

## Environment coupling to be aware of

Several paths are hardcoded to this machine/user, not relative to the repo or configurable via env vars:
- `Configuracion_parametros.base_path` = `C:\Prevalidador` (all working files, input folder, and per-run
  reports live here, regardless of where the repo is checked out).
- `Configuracion_parametros.RUTA_SERVIDOR_REPORTES` = this repo's own path on the current user's OneDrive —
  used as the "server" location for the shared master workbook and user registry.
