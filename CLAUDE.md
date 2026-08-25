# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

A Spanish-language internal back-office tool ("Pre-Validador de OPS") that validates Excel files containing
accounting adjustment orders ("OPS") before they are submitted into a downstream process. Dependencies
(`pandas`, `openpyxl`, `pyxlsb`) are pinned in `requirements.txt`; `pyinstaller` and `pytest` are build/dev-only
dependencies listed in the same file.

## Running it

```bash
python pre-validador.py
```

or double-click `executer.bat` (runs the script from its own directory, then pauses so the console stays open).

There is no CLI argument parsing. Input files are discovered automatically from a fixed folder (see
Configuration below) — there is no way to pass a file path on the command line.

**Two distribution channels ship from this same code:**
- **Producción**: `executer.bat` + the Python source (requires Python + `requirements.txt` installed on the
  machine). This is the established, already-trusted channel.
- **Prueba/Piloto**: `PreValidadorOPS.exe`, built via `pyinstaller pre_validador.spec` (`--onedir`, no Python
  needed on the target machine). Being piloted on selected machines to confirm it isn't blocked by endpoint
  security (SentinelOne/Qualys/Zscaler) and can be deployed via Configuration Manager/Software Center, before
  it's considered as a replacement for the `.bat` channel. Both channels run identical code and read the same
  `config.ini` format.

## Tests

```bash
pytest
```

53 tests in `tests/`, no network/real-filesystem dependencies beyond `tmp_path`. The `validar_*` functions in
`validador/validaciones.py` are tested by monkeypatching `exportar_errores` with a double that captures the
DataFrame passed to it and re-raises (preserving the real "write then always raise" contract) — see
`tests/test_validaciones.py` for the pattern to follow when adding new validations. `tests/conftest.py` adds
the repo root to `sys.path` so `validador`/`reporteria`/`Configuracion_parametros` are importable without
installing the project as a package.

## Configuration: embedded defaults + optional `config.ini`

`Configuracion_parametros.py` still defines every setting as a plain module-level constant — file discovery
(`base_path`, `clave`, `omitir`, `exts`), expected schema (`Campos_a_validar`, `columna_ancla`, `largo_campos`,
`justificacion_contable`), and per-report output paths. These are the **embedded defaults**.

An append-only block at the end of the file (`_ubicar_config_ini()`, `_cargar_config_externa()`,
`_recalcular_rutas_derivadas()`) optionally overrides three of them — `base_path`, `RUTA_SERVIDOR_REPORTES`,
`NOMBRE_ARCHIVO_MAESTRO` — from a `config.ini` (stdlib `configparser`, `[Rutas]` section) located next to the
running script (or next to `PreValidadorOPS.exe` when frozen, via `sys.frozen`/`sys.executable`). A missing,
partial, or corrupt `config.ini` never raises — it just falls back to the embedded defaults and logs a notice
via `escribir()`. **Business rules (`largo_campos`, `justificacion_contable`, thresholds, valid values) are
deliberately NOT externalized** — only paths are, so a site can point the tool at its own server without
anyone being able to silently change validation behavior via a config file. `_recalcular_rutas_derivadas()`
must be re-run after changing `base_path` anywhere (tests do this explicitly) — every per-report path
(`ruta_error_txt`, `ruta_monto_mayor`, etc.) and `carpeta_archivos` are derived from it, not independently
settable.

`RUTA_SERVIDOR_REPORTES`'s embedded default is a **local fail-safe** subfolder (`base_path/ServidorReportes`),
not a real network path — the tool works out of the box with zero configuration, but the shared cross-user
master workbook only actually gets shared once `config.ini` points it at a real network location.

## Big-picture architecture

**Pipeline, orchestrated top-to-bottom in `pre-validador.py`:**
1. `validador.carga.concatenar_datos()` → `obtener_datos()`: scans `carpeta_archivos` for matching files,
   reads each with the engine appropriate to its extension (`openpyxl` for xlsx/xlsm, `pyxlsb` for xlsb —
   `pyxlsb` is only ever referenced as the string `engine='pyxlsb'`, never `import pyxlsb`, which is why it
   needs an explicit `hiddenimports` entry in `pre_validador.spec`), skipping the first 6 header rows. Calls
   `recortar_footer_dinamico()` to drop trailing footer rows (a row counts as "real data" only if at least 3
   of the anchor columns are non-empty), validates the column set via `validar_columnas()` (missing columns
   → fatal exception; extra columns *before* the `DIGITO DE VERIFICACION` limit → exception too, caught and
   reported as a warning — columns after that limit are intentionally ignored), tags every row with
   `__archivo_origen`, and concatenates all matched files into one `DataFrame`. Read failures (locked/corrupt
   files) are caught per-file with an actionable message and skipped rather than aborting the whole run.
2. A sequence of independent validations from `validador/validaciones.py`, driven by a data-driven loop in
   `pre-validador.py`: a list of `PasoValidacion` (a `NamedTuple`) — one entry per validation, each naming its
   progress/failure messages, the `validar_*` call, its report path/sheet/columns, and whether it counts toward
   `errores_totales` — run through a single `for paso in PASOS_VALIDACION:` loop. This replaced 9 nearly
   identical `try/except` blocks. **To add a new validation step**, add a new `PasoValidacion` entry rather
   than writing a new try/except block; only the "duplicados" step deviates from the others (it does not
   increment `errores_totales`, and its `columnas_formato` omits `'Causal'`) — preserve those two quirks if
   you ever reorder or refactor the list further.
3. `validador.reportes.exportar_errores()` is the shared sink every validation funnels through: it writes the
   offending rows to a per-validation `.xlsx` (row index shifted by 8 to match the original Excel row numbers)
   and then **always raises an exception** — that raise is what each `PasoValidacion`'s iteration in the loop
   catches to log the error/alert and conditionally increment `errores_totales`. A validation function that
   finds no problems returns normally instead.
4. `validador.montos_mayores.montos_mayores()` builds a "large amounts" summary grouped by account number,
   with the threshold depending on the process name (`CBS_L60` → 1,000,000; anything else → 3,000,000).
   `valor ajuste` is coerced numeric (`errors="coerce"`) so junk values are excluded rather than crashing.
5. `validador/utils.py`'s `formato_para_columnas()` re-opens each generated report with `openpyxl` to apply
   header/cell styling — called once per report, right after that report is written.
6. `reporteria/reporte_consolidado.py`'s `consolidar_reportes()` always runs in the `finally` block (whether
   or not validations failed): it re-reads every per-validation report file that exists, builds a consolidated
   local workbook (`base_path/reporte_consolidado.xlsx`), copies it to `RUTA_SERVIDOR_REPORTES/<autor>/`, and
   appends a summary row into a **shared cross-user master workbook** (`Reporte/reporte_maestro.xlsx`) with
   per-process OK/error rollups. Writing to that shared master is guarded by a TTL-based lock file
   (`maestro.lock`) since multiple users can run the validator concurrently against the same network share.
7. `reporteria/usuario.py`'s `obtener_nombre_real_usuario()` resolves the current Windows login to a display
   name by reading a shared `usuarios.txt` on the network path first, falling back to a local backup file,
   and finally prompting the user interactively and registering the answer back to the shared file (also
   lock-guarded). This is why running the tool can block on `input()` if the user isn't already registered —
   true for both the `.bat` and the frozen `.exe` (the packaged console supports interactive `input()`).

**Key implication for edits:** most functions in `validador/validaciones.py` follow the same shape — filter
rows, tag them with `Causal`/`campo_evento`/`descripcion`, and hand off to `exportar_errores()`. A new
validation should follow that same pattern rather than inventing a new reporting mechanism.

## PyInstaller packaging

`pre_validador.spec` is the single source of truth for the `.exe` build (`pyinstaller pre_validador.spec`).
Notable non-obvious choices, all commented in the spec itself: `--onedir` (not `--onefile`, to avoid the
self-extracting-to-temp pattern that EDR tools flag as dropper-like behavior), `upx=False` + `version_info.txt`
(an unsigned, UPX-compressed exe with no version metadata is a classic AV/EDR false-positive pattern),
`contents_directory='.'` (PyInstaller 6.x defaults to hiding everything except the exe inside `_internal/` —
this restores the flat pre-6.0 layout so `config.ini`, bundled via `datas`, lands next to `PreValidadorOPS.exe`
where it's actually editable). Manual smoke test before trusting a new build: fresh-folder creation, a real
`.xlsx` and `.xlsm`, editing `config.ini` next to the built exe and confirming it takes effect without
rebuilding, and the interactive `input()` prompts inside the packaged console — a real `.xlsb` still needs
manual verification (requires Excel to generate a genuine sample; not available in every dev environment).

## Documentation

`docs/DOCUMENTACION_TECNICA.md` and `docs/MANUAL_USUARIO.md` cover the architecture/build process and the
end-user instructions respectively, in more depth than this file. `README_PreValidador_OPS_v2.docx` is the
original pre-refactor manual — kept as-is, not maintained further; `docs/MANUAL_USUARIO.md` is its replacement
going forward.

## Known gaps (not fixed, tracked deliberately)

- `validar_justificacion_contable` compares justification text case-sensitively (no `.upper()`/`.strip()`
  normalization beyond whitespace) — a deliberate scope boundary, since changing matching behavior would be a
  business-rule change, not a defect fix.
- The TTL-based lock files (`maestro.lock`, `usuarios.lock`) use `Path.touch()`, which isn't atomic — a
  low-frequency race condition under concurrent network access, already true in production before this
  refactor and not touched.
- No `.xlsb` file has been used to smoke-test the packaged `.exe` (see PyInstaller section above).
