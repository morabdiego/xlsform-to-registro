# XLSForm to Registro (Data Dictionary Generator)

[![PyPI version](https://img.shields.io/pypi/v/xlsform-to-registro.svg)](https://pypi.org/project/xlsform-to-registro/)
[![Python 3.10+](https://img.shields.io/badge/python-3.10+-blue.svg)](https://www.python.org/downloads/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)

Herramienta autónoma en Python para convertir **cualquier formulario XLSForm estándar** (`.xlsx` o `.xls`) de KoboToolbox, ODK o Enketo en un **Diseño de Registro institucional (Diccionario de Datos / Codebook)** en formato Excel, con formato editorial profesional, traductor semántico de universos, soporte para estándar estadístico estilo **INDEC / EPH / CEPAL** y hojas complementarias para catálogos extensos.

---

## Características principales

- **100% basado en el estándar XLSForm**: Lee directamente `survey`, `choices`, `settings` y (opcionalmente) `changelog`, sin conexión a internet ni bases de datos.
- **Dos perfiles editoriales (`--profile classic|indec`)**:
  - **`classic` (por defecto, retrocompatible v1)**: 5 columnas clásicas (`Nombre`, `Etiqueta`, `Valor`, `Etiqueta de valor`, `Universo de referencia`).
  - **`indec` (estándar estadístico)**: agrega **Hoja 0 `Portada`** (metadatos, mapa relacional de bases con claves `_uuid` / `_submission__uuid` / `_parent_index`, índice de catálogos, `changelog` y convenciones) + **8 columnas institucionales** (`Tipo / Formato`, `Reglas / Validación`, `Observaciones / Notas`) e hipervínculos internos de navegación.
- **Detección automática de entidades y `repeat`**:
  - Cada bloque `begin_repeat` genera una hoja independiente y propaga automáticamente su condición `relevant` a todas las variables hijas.
- **Traductor semántico de `relevant` y `constraint`**:
  - Traduce reglas complejas (`<=`, `>=`, `selected('1 6 7', ${var})`, `not(selected(...))`, controles de vacío `= ''` / `!= ''`, `count-selected`, `contains`) y resuelve los códigos a sus etiquetas reales (ej. `condicion_actividad = 1 (Ocupado/a)`).
- **Soporte real de `choice_filter` y listas dinámicas**:
  - Filtra catálogos estáticos (`tipo = 'banco'`) para mostrar únicamente las opciones pertinentes en cada pregunta y reconoce listas dinámicas de repeats (`select_one ${var}`).
- **Manejo inteligente de variables `calculate` (`--calculate-mode`)**:
  - `none` (default), `derived` (documenta solo variables analíticas/construidas en una sección diferenciada al final de cada base, omitiendo auxiliares técnicos `tok_*`, `*_lbl`, `*_pregunta`) o `all`.
- **Calidad editorial en Excel (`openpyxl`)**:
  - Alturas de fila dinámicas (sin recortes en textos multilínea o celdas combinadas).
  - Barras de sección diferenciadas, paneles inmovilizados (`freeze_panes`), hipervínculos a catálogos y configuración de impresión apaisada lista para exportar a PDF.
  - Manejo seguro de `No aplica` (`--na-code 0|blanco|none`): evita colisiones automáticamente si el código `0` ya existe en la pregunta.

---

## Instalación

```bash
pip install xlsform-to-registro
```

Requiere Python 3.10 o superior (`pandas` y `openpyxl`).

---

## Uso desde la Línea de Comandos (CLI)

```bash
# Uso básico (perfil classic, 5 columnas, retrocompatible)
xlsform-to-registro ruta/a/tu_formulario.xlsx

# Diseño de Registro estándar estadístico (Portada + 8 columnas + variables derivadas)
xlsform-to-registro formulario.xlsx -o diseño_registro_indec.xlsx --profile indec --calculate-mode derived

# Especificar idioma, hoja principal y convención de No aplica en blanco (Kobo/ODK)
xlsform-to-registro formulario.xlsx --profile indec --lang es --main-sheet-name base_hogar --na-code blanco

# Personalizar color de encabezados y umbral de catálogos anexos
xlsform-to-registro formulario.xlsx --header-color 1F4E78 --catalogue-threshold 20
```

*(También se puede invocar como módulo: `python -m xlsform_to_registro ruta/a/tu_formulario.xlsx`)*.

### Opciones disponibles en CLI

| Argumento | Descripción | Valor por defecto |
| :--- | :--- | :--- |
| `xlsform` | Ruta al archivo XLSForm de entrada (`.xlsx` o `.xls`). | *(Obligatorio)* |
| `-o`, `--output` | Ruta del archivo Excel de salida. | `diseño_registro_<nombre>.xlsx` |
| `--profile` | Perfil editorial: `classic` (5 columnas) o `indec` (Portada + 8 columnas). | `classic` |
| `--lang` | Idioma o sufijo de etiqueta a utilizar (ej. `es`, `Español`, `en`). | Primer `label` disponible |
| `--header-color` | Color hexadecimal de encabezados (sin `#`). | `64b692` (`classic`) / `1F4E78` (`indec`) |
| `--calculate-mode` | Manejo de `calculate`: `none`, `derived` (solo analíticas) o `all`. | `none` |
| `--include-calculate` | Alias retrocompatible de `--calculate-mode all`. | `False` |
| `--include-notes` | Incluye filas de tipo `note`. | `False` |
| `--include-metadata` | Incluye metadatos de sistema (`start`, `end`, `deviceid`, `username`, `audit`). | `False` |
| `--catalogue-threshold` | Umbral de opciones a partir del cual una lista pasa a hoja `catalogo_*`. | `30` |
| `--main-sheet-name` | Nombre explícito de la hoja principal (prioritario sobre `settings`). | `form_id` de `settings` o `base_hogar` |
| `--na-code` | Convención de `No aplica` en preguntas con salto: `0` (fallback seguro si 0 existe), `blanco` o `none`. | `0` |
| `--no-na-code` | Alias retrocompatible de `--na-code none`. | `False` |

---

## Uso como Librería en Python

```python
from xlsform_to_registro import XLSFormToRegistro

converter = XLSFormToRegistro(
    xlsform_path="tu_formulario.xlsx",
    profile="indec",
    calculate_mode="derived",
    na_code="0",
    lang="es",
    catalogue_threshold=30,
    custom_replacements={
        "nombre": "la persona entrevistada",
        "organizacion": "la organización comunitaria",
    },
)

output_file = converter.to_excel("diseño_registro_modelo.xlsx")
print(f"Generado exitosamente en: {output_file}")
```

---

## Estructura del Proyecto

```text
xlsform-to-registro/
├── .github/workflows/
│   ├── ci.yml                     # Ruff lint + unittest en Python 3.10–3.13
│   └── publish.yml                # Publicación a PyPI con Trusted Publishing
├── src/xlsform_to_registro/
│   ├── __init__.py                # Exporta XLSFormToRegistro y __version__
│   ├── __main__.py                # Soporte para python -m xlsform_to_registro
│   ├── cli.py                     # Interfaz de línea de comandos
│   ├── generator.py               # Orquestador de parsing y generación Excel
│   ├── core/
│   │   ├── parser.py              # Lectura de survey, choices, settings y changelog
│   │   ├── schema.py              # Dataclasses del modelo lógico
│   │   ├── relevant_parser.py     # Traductor semántico de relevant y constraint
│   │   ├── choice_filter.py       # Evaluación segura de choice_filter y listas dinámicas
│   │   └── text_cleaner.py        # Limpieza de HTML, Markdown y placeholders
│   └── exporters/
│       └── excel_styler.py        # Motor editorial openpyxl (classic e indec)
├── tests/                         # Suite de tests unitarios (unittest)
├── CHANGELOG.md                   # Historial de versiones
├── pyproject.toml                 # Configuración de paquete (Hatchling) y Ruff
├── LICENSE                        # Licencia MIT
└── README.md
```

---

## Licencia

Este proyecto se distribuye bajo la licencia [MIT](LICENSE).
