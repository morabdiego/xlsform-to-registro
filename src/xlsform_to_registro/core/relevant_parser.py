import re

from .schema import Choice
from .text_cleaner import clean_label

_MAX_CHOICE_LABEL_LEN = 42


def is_always_false(relevant_expr: str | None) -> bool:
    """Indica si una expresión relevant desactiva la fila de forma estática."""
    if not relevant_expr:
        return False
    normalized = relevant_expr.strip().lower().replace(" ", "")
    return normalized in {"false()", "false", "0"}


def _strip_outer_parens(expr: str) -> str:
    """Quita paréntesis envolventes redundantes si encierran toda la expresión."""
    expr = expr.strip()
    while expr.startswith("(") and expr.endswith(")"):
        depth = 0
        all_enclosed = True
        for i, char in enumerate(expr):
            if char == "(":
                depth += 1
            elif char == ")":
                depth -= 1
                if depth == 0 and i < len(expr) - 1:
                    all_enclosed = False
                    break
        if all_enclosed:
            expr = expr[1:-1].strip()
        else:
            break
    return expr


def _lookup_choice_label(
    var_name: str,
    code: str,
    choices_by_list: dict[str, list[Choice]] | None,
    var_to_list: dict[str, str] | None,
) -> str | None:
    """Busca la etiqueta legible de un código para una variable categórica."""
    if not choices_by_list or not var_to_list:
        return None
    list_name = var_to_list.get(var_name)
    if not list_name or list_name not in choices_by_list:
        return None
    code_norm = str(code).strip()
    for ch in choices_by_list[list_name]:
        ch_code = str(int(ch.name)) if isinstance(ch.name, float) and ch.name.is_integer() else str(ch.name).strip()
        if ch_code == code_norm:
            lbl = clean_label(ch.label)
            if len(lbl) > _MAX_CHOICE_LABEL_LEN:
                lbl = lbl[: _MAX_CHOICE_LABEL_LEN - 1].rstrip() + "…"
            return lbl
    return None


def _format_code(
    var_name: str,
    code: str,
    quoted: bool,
    choices_by_list: dict[str, list[Choice]] | None,
    var_to_list: dict[str, str] | None,
) -> str:
    label = _lookup_choice_label(var_name, code, choices_by_list, var_to_list)
    if label:
        return f"{code} ({label})"
    return f"'{code}'" if quoted else code


def _replace_selected_calls(
    expr: str,
    choices_by_list: dict[str, list[Choice]] | None,
    var_to_list: dict[str, str] | None,
) -> str:
    """Traduce selected(...) y not(selected(...)), tanto normal como allowlist."""

    def _fmt_standard(match: re.Match) -> str:
        neg = bool(match.group(1))
        var_name = match.group(2)
        code = match.group(3)
        formatted = _format_code(var_name, code, True, choices_by_list, var_to_list)
        verb = "no incluye" if neg else "incluye"
        return f"{var_name} {verb} {formatted}"

    def _fmt_allowlist(match: re.Match) -> str:
        neg = bool(match.group(1))
        codes_str = match.group(2).strip()
        var_name = match.group(3)
        tokens = [t for t in codes_str.split() if t]
        formatted_items = [
            _format_code(var_name, tok, False, choices_by_list, var_to_list) for tok in tokens
        ]
        verb = "no está en" if neg else "en"
        return f"{var_name} {verb} {{{', '.join(formatted_items)}}}"

    # 1. Allowlist: not(selected('1 6 7', ${var})) y selected('1 6 7', ${var})
    expr = re.sub(
        r"(not\s*\(\s*)?selected\s*\(\s*['\"]([^'\"]+)['\"]\s*,\s*\$\{([a-zA-Z0-9_]+)\}\s*\)(?(1)\s*\))",
        _fmt_allowlist,
        expr,
        flags=re.IGNORECASE,
    )

    # 2. Estándar con ${var} o var: not(selected(${var}, 'val')) y selected(${var}, 'val')
    expr = re.sub(
        r"(not\s*\(\s*)?selected\s*\(\s*(?:\$\{)?([a-zA-Z0-9_]+)\}?\s*,\s*['\"]([^'\"]+)['\"]\s*\)(?(1)\s*\))",
        _fmt_standard,
        expr,
        flags=re.IGNORECASE,
    )
    return expr


def _replace_comparisons(
    expr: str,
    choices_by_list: dict[str, list[Choice]] | None,
    var_to_list: dict[str, str] | None,
) -> str:
    """Traduce controles de vacío y comparaciones ${var} = 'cod' con etiquetas."""
    # Vacíos: ${var} != '' / ${var} = ''
    expr = re.sub(
        r"\$\{([a-zA-Z0-9_]+)\}\s*!=\s*(?:''|\"\")",
        r"\1 tiene respuesta",
        expr,
    )
    expr = re.sub(
        r"\$\{([a-zA-Z0-9_]+)\}\s*=\s*(?:''|\"\")",
        r"\1 está vacío",
        expr,
    )
    expr = re.sub(
        r"string-length\s*\(\s*\$\{([a-zA-Z0-9_]+)\}\s*\)\s*>\s*0",
        r"\1 tiene respuesta",
        expr,
        flags=re.IGNORECASE,
    )

    # Comparaciones con códigos conocidos: ${var} = '1' / ${var} != '1' / ${var} = 1
    def _fmt_cmp(match: re.Match) -> str:
        var_name = match.group(1)
        op = match.group(2)
        val_single = match.group(3)
        val_double = match.group(4)
        val_num = match.group(5)
        quoted = val_num is None
        code = val_single if val_single is not None else (val_double if val_double is not None else val_num)
        op_out = "≠" if op == "!=" else "="
        formatted = _format_code(var_name, code, quoted, choices_by_list, var_to_list)
        return f"{var_name} {op_out} {formatted}"

    expr = re.sub(
        r"\$\{([a-zA-Z0-9_]+)\}\s*(!=|=)\s*(?:'([^']*)'|\"([^\"]*)\"|(-?[0-9]+(?:\.[0-9]+)?))",
        _fmt_cmp,
        expr,
    )
    return expr


def parse_relevant_to_universe(
    relevant_expr: str | None,
    parent_relevant: str | None = None,
    default_universe: str = "Población total",
    choices_by_list: dict[str, list[Choice]] | None = None,
    var_to_list: dict[str, str] | None = None,
) -> str:
    """
    Traduce una expresión relevant de ODK / XLSForm a una descripción
    de universo de referencia comprensible en el diseño de registro.
    """
    combined: list[str] = []
    for raw_part in (parent_relevant, relevant_expr):
        if raw_part and raw_part.strip():
            part = _strip_outer_parens(raw_part.strip())
            if re.search(r"\bor\b", part, flags=re.IGNORECASE):
                combined.append(f"({part})")
            else:
                combined.append(part)

    if not combined:
        return default_universe

    expr = " and ".join(combined) if len(combined) > 1 else combined[0]
    expr = _strip_outer_parens(expr)

    # 1. Funciones de selección (antes de remover ${...})
    expr = _replace_selected_calls(expr, choices_by_list, var_to_list)

    # 2. count-selected y contains
    expr = re.sub(
        r"count-selected\s*\(\s*(?:\$\{)?([a-zA-Z0-9_]+)\}?\s*\)",
        r"cantidad seleccionada en \1",
        expr,
        flags=re.IGNORECASE,
    )
    expr = re.sub(
        r"contains\s*\(\s*(?:\$\{)?([a-zA-Z0-9_]+)\}?\s*,\s*['\"]([^'\"]+)['\"]\s*\)",
        r"\1 contiene '\2'",
        expr,
        flags=re.IGNORECASE,
    )

    # 3. Comparaciones de igualdad / vacío con resolución semántica
    expr = _replace_comparisons(expr, choices_by_list, var_to_list)

    # 4. Reemplazar cualquier ${variable} restante
    expr = re.sub(r"\$\{([a-zA-Z0-9_]+)\}", r"\1", expr)

    # 5. Negación general not(...)
    expr = re.sub(r"\bnot\s*\(", "no (", expr, flags=re.IGNORECASE)

    # 6. Operadores lógicos y de comparación sin corromper <= ni >=
    expr = re.sub(r"\band\b", "y", expr, flags=re.IGNORECASE)
    expr = re.sub(r"\bor\b", "o", expr, flags=re.IGNORECASE)
    expr = re.sub(r"\s*!=\s*", " ≠ ", expr)
    expr = re.sub(r"\s*<=\s*", " <= ", expr)
    expr = re.sub(r"\s*>=\s*", " >= ", expr)
    expr = re.sub(r"(?<![<>!≠])\s*=\s*(?!=)", " = ", expr)
    expr = re.sub(r"(?<!<)\s*<\s*(?!=)", " < ", expr)
    expr = re.sub(r"(?<!>)\s*>\s*(?!=)", " > ", expr)

    # Limpiar espacios repetidos y paréntesis redundantes
    expr = re.sub(r"\s+", " ", expr).strip()
    expr = re.sub(r"\(\s+", "(", expr)
    expr = re.sub(r"\s+\)", ")", expr)
    return _strip_outer_parens(expr)


def translate_constraint_expr(constraint_expr: str | None) -> str:
    """Traduce expresiones constraint comunes de XLSForm a texto legible."""
    if not constraint_expr or not constraint_expr.strip():
        return ""

    expr = _strip_outer_parens(constraint_expr.strip())

    # Rango cerrado: . >= A and . <= B  (o invertido)
    m_range = re.match(
        r"^\.\s*>=\s*(-?[0-9]+(?:\.[0-9]+)?)\s+and\s+\.\s*<=\s*(-?[0-9]+(?:\.[0-9]+)?)$",
        expr,
        flags=re.IGNORECASE,
    )
    if m_range:
        return f"Valor entre {m_range.group(1)} y {m_range.group(2)}"

    m_range_rev = re.match(
        r"^\.\s*<=\s*(-?[0-9]+(?:\.[0-9]+)?)\s+and\s+\.\s*>=\s*(-?[0-9]+(?:\.[0-9]+)?)$",
        expr,
        flags=re.IGNORECASE,
    )
    if m_range_rev:
        return f"Valor entre {m_range_rev.group(2)} y {m_range_rev.group(1)}"

    # Exclusividad en select_multiple: not(selected(., '99')) or count-selected(.) = 1
    m_excl = re.search(
        r"not\s*\(\s*selected\s*\(\s*\.\s*,\s*['\"]([^'\"]+)['\"]\s*\)\s*\)\s+or\s+count-selected\s*\(\s*\.\s*\)\s*=\s*1",
        expr,
        flags=re.IGNORECASE,
    )
    if m_excl:
        return f"Opción '{m_excl.group(1)}' excluyente (no combinable con otras)"

    # Regex
    if re.match(r"^regex\s*\(", expr, flags=re.IGNORECASE):
        return "Validación de formato (expresión regular)"

    # Comparaciones simples contra .
    m_simple = re.match(r"^\.\s*(>=|<=|>|<|!=|=)\s*(.+)$", expr)
    if m_simple:
        op, rhs = m_simple.group(1), m_simple.group(2).strip()
        rhs_clean = re.sub(r"\$\{([a-zA-Z0-9_]+)\}", r"\1", rhs)
        op_out = "≠" if op == "!=" else op
        return f"Valor {op_out} {rhs_clean}"

    # Fallback genérico seguro
    clean = re.sub(r"\$\{([a-zA-Z0-9_]+)\}", r"\1", expr)
    clean = re.sub(r"\band\b", "y", clean, flags=re.IGNORECASE)
    clean = re.sub(r"\bor\b", "o", clean, flags=re.IGNORECASE)
    return re.sub(r"\s+", " ", clean).strip()


def parse_constraint(
    constraint_expr: str | None,
    constraint_message: str | None = None,
) -> str:
    """Devuelve la descripción de la regla de validación para el diseño de registro."""
    if not constraint_expr or not constraint_expr.strip():
        return ""
    msg = clean_label(constraint_message) if constraint_message else ""
    if msg:
        return msg
    return translate_constraint_expr(constraint_expr)
