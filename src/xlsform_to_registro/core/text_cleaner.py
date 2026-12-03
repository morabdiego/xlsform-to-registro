import re

# Reemplazos comunes de variables de texto en preguntas tipo ODK
DEFAULT_VAR_REPLACEMENTS: dict[str, str] = {
    "nombre": "la persona entrevistada",
    "nombre_integrante": "el/la integrante",
    "integrante": "el/la integrante",
    "miembro": "el/la integrante",
    "persona": "la persona",
    "jefe": "el/la jefe/a de hogar",
}


def clean_html(text: str) -> str:
    """Elimina etiquetas HTML comunes."""
    if not text:
        return ""
    text = re.sub(r"<br\s*/?>", " ", text, flags=re.IGNORECASE)
    text = re.sub(r"<[^>]+>", "", text)
    return text


def clean_markdown(text: str) -> str:
    """Elimina formato Markdown común sin romper guiones bajos de identificadores ni multiplicaciones."""
    if not text:
        return ""
    # Encabezados al inicio de línea (# Título)
    text = re.sub(r"(?m)^\s{0,3}#{1,6}\s+", "", text)
    # Negrita **texto** y __texto__
    text = re.sub(r"\*\*(.+?)\*\*", r"\1", text)
    text = re.sub(r"(?<!\w)__(?!\s)(.+?)(?<!\s)__(?!\w)", r"\1", text)
    # Cursiva *texto* y _texto_ (solo fuera de identificadores y sin espacios pegados)
    text = re.sub(r"(?<!\w)\*(?!\s)(.+?)(?<!\s)\*(?!\w)", r"\1", text)
    text = re.sub(r"(?<!\w)_(?!\s)(.+?)(?<!\s)_(?!\w)", r"\1", text)
    # Código en línea `texto`
    text = re.sub(r"`([^`]+)`", r"\1", text)
    return text


def clean_text_placeholders(
    text: str, custom_replacements: dict[str, str] | None = None
) -> str:
    """Reemplaza placeholders tipo ${nombre} por texto legible."""
    if not text:
        return ""

    replacements = DEFAULT_VAR_REPLACEMENTS.copy()
    if custom_replacements:
        replacements.update({k.lower(): v for k, v in custom_replacements.items()})

    def repl(match: re.Match) -> str:
        raw_name = match.group(1).strip()
        lower_name = raw_name.lower()
        if lower_name in replacements:
            return replacements[lower_name]
        return f"[{raw_name}]"

    return re.sub(r"\$\{([a-zA-Z0-9_]+)\}", repl, text)


def clean_label(
    text: str | None, custom_replacements: dict[str, str] | None = None
) -> str:
    """Aplica la secuencia completa de limpieza a una etiqueta."""
    if text is None:
        return ""
    s = str(text)
    s = clean_html(s)
    s = clean_markdown(s)
    s = clean_text_placeholders(s, custom_replacements)
    s = re.sub(r"\r\n?", "\n", s)
    lines = [re.sub(r"[ \t]+", " ", line).strip() for line in s.split("\n")]
    return "\n".join(line for line in lines if line).strip()
