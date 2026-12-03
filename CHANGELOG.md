# Changelog

Todos los cambios relevantes de `xlsform-to-registro` se documentan en este archivo.

## [2.0.0] - 2026-12-03

### Novedades principales
- **Perfil institucional `--profile indec`:** Genera un Diseño de Registro de estándar estadístico (INDEC / EPH / CEPAL) con:
  - **Hoja 0 `Portada`**: metadatos del relevamiento (`form_title`, `form_id`, `version`, idioma), mapa relacional de bases con claves de cruce Kobo/ODK (`_uuid` ↔ `_submission__uuid`, `_index` ↔ `_parent_index`), índice de catálogos anexos, historial `changelog` (si existe) y convenciones de lectura.
  - **8 columnas estadísticas**: `Nombre de la variable`, `Tipo / Formato`, `Etiqueta de la variable`, `Valor`, `Etiqueta de valor`, `Universo de referencia`, `Reglas / Validación` y `Observaciones / Notas`.
  - Se mantiene `--profile classic` (5 columnas) como valor por defecto 100% retrocompatible.
- **Traductor semántico de universos y validaciones (`core/relevant_parser.py`):**
  - Resuelve códigos a sus etiquetas reales de `choices` (ej. `condicion_actividad = 1 (Ocupado/a)`).
  - Soporta allowlists (`selected('1 6 7', ${var})`), negaciones (`not(selected(...))`, `not(...)`), controles de vacío (`= ''` / `!= ''`), `count-selected(...)` y `contains(...)`.
  - Traduce expresiones `constraint` comunes y `constraint_message`.
- **Manejo inteligente de `calculate` (`--calculate-mode {none,derived,all}`):**
  - El modo `derived` documenta variables analíticas/canónicas en una sección diferenciada al final de cada base (`Variables derivadas / construidas`) excluyendo auxiliares técnicos (`tok_*`, `*_raw`, `*_lbl`, `*_pregunta`, etc.).
- **Filtros de opciones y listas dinámicas (`core/choice_filter.py`):**
  - Aplica filtros estáticos de `choice_filter` (ej. `tipo = 'banco'`) directamente sobre el catálogo, evitando repetir cientos de opciones irrelevantes.
  - Reconoce listas dinámicas basadas en repeats (`select_one ${var}`) en lugar de etiquetarlas como CSV externo.
- **Mejoras editoriales en Excel (`exporters/excel_styler.py`):**
  - Altura dinámica de filas (incluso en bloques con celdas combinadas verticalmente).
  - Separación visual entre encabezados y barras de sección (pastel suave + verde para variables derivadas).
  - `freeze_panes`, configuración de impresión apaisada lista para PDF (`fitToWidth = 1`, `print_title_rows`) e hipervínculos internos entre `Portada`, hojas de bases y `catalogo_*`.
- **Control seguro de `No aplica` (`--na-code {0,blanco,none}`):**
  - Por defecto mantiene `0 = No aplica`, pero detecta si el código `0` ya existe en `choices` y hace fallback automático a `Blanco / NA` para evitar colisiones silenciosas.
- **Metadatos de sistema opcionales (`--include-metadata`):**
  - Oculta por defecto `start`, `end`, `deviceid`, `username`, `audit` y los documenta en español solo cuando se solicita explícitamente.

### Correcciones
- **B1:** Corregido el espaciado de operadores que rompía `<=` y `>=` en `< =` y `> =`.
- **B2:** `--main-sheet-name` ahora tiene prioridad sobre `settings.form_id` / `form_title`.
- **B3:** `begin_repeat` ahora propaga su propio `relevant` al universo de la tabla y de sus variables hijas.
- **B4:** Se omiten filas desactivadas (`relevant = false()`) y las alertas `acknowledge` se adjuntan como observación de la variable anterior en lugar de emitirse como respuestas continuas.
- **B5:** Resolución de `choice_filter` estático y detección de referencias dinámicas `select_one ${var}`.
- **B6:** `No aplica` evalúa saltos heredados de grupos/repeats (`has_skip`) y evita colisiones con código `0`.
- **B7:** Eliminada la altura fija de `20pt` que recortaba etiquetas y universos largos.
- **B8:** Limpieza de sintaxis Markdown (`**negrita**`, `*cursiva*`, `` `código` ``) además de HTML.
- Cerrado explícito del manejador de `pd.ExcelFile` (evita bloqueos de archivo en Windows).

### Calidad e Ingeniería
- Suite de 31 tests unitarios (`unittest`) cubriendo `text_cleaner`, `choice_filter`, `relevant_parser`, `parser`, `excel_styler` y `cli`.
- Agregado `ruff check` al workflow de CI en GitHub Actions.

## [1.0.0] - 2026-03-01

- Versión inicial de `xlsform-to-registro`: parser básico de XLSForm (`survey`, `choices`, `settings`), generación de Excel con 5 columnas, hojas de `repeat`, catálogos extensos y CLI.
