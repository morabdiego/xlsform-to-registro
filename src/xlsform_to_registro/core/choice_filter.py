import re
from typing import Any

from .schema import Choice

_DYNAMIC_LIST_RE = re.compile(r"^\$\{([a-zA-Z0-9_]+)\}$")
_EQ_CLAUSE_RE = re.compile(
    r"^([a-zA-Z0-9_]+)\s*(=|!=)\s*(?:'([^']*)'|\"([^\"]*)\"|([0-9]+(?:\.[0-9]+)?))$"
)
_SELECTED_CLAUSE_RE = re.compile(
    r"^(not\s*\(\s*)?selected\s*\(\s*([a-zA-Z0-9_]+)\s*,\s*(?:'([^']*)'|\"([^\"]*)\")\s*\)(\s*\))?$",
    flags=re.IGNORECASE,
)


def parse_dynamic_list_ref(choice_list: str | None) -> str | None:
    """Detecta referencias dinámicas tipo ${var} en select_one/select_multiple."""
    if not choice_list:
        return None
    match = _DYNAMIC_LIST_RE.match(choice_list.strip())
    return match.group(1) if match else None


def _normalize_value(val: Any) -> str:
    """Normaliza valores de celda para comparaciones estáticas consistentes."""
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).strip()


def _get_choice_attr(choice: Choice, column: str) -> str:
    """Obtiene el valor de una columna de la hoja choices para una opción."""
    if column == "name":
        return _normalize_value(choice.name)
    if column == "label":
        return _normalize_value(choice.label)
    if column in choice.extra_cols:
        return _normalize_value(choice.extra_cols[column])
    # Búsqueda insensible a mayúsculas
    col_lower = column.lower()
    for k, v in choice.extra_cols.items():
        if str(k).strip().lower() == col_lower:
            return _normalize_value(v)
    return ""


def _split_top_level_and(expr: str) -> list[str]:
    """Divide una expresión en cláusulas separadas por 'and' fuera de paréntesis/comillas."""
    parts: list[str] = []
    depth = 0
    in_quote: str | None = None
    start = 0
    i = 0
    n = len(expr)

    while i < n:
        ch = expr[i]
        if in_quote:
            if ch == in_quote:
                in_quote = None
            i += 1
            continue
        if ch in ("'", '"'):
            in_quote = ch
        elif ch == "(":
            depth += 1
        elif ch == ")":
            depth = max(0, depth - 1)
        elif depth == 0 and re.match(r"\band\b", expr[i:], flags=re.IGNORECASE):
            if i == 0 or not expr[i - 1].isalnum():
                parts.append(expr[start:i].strip())
                i += 3
                start = i
                continue
        i += 1

    tail = expr[start:].strip()
    if tail:
        parts.append(tail)
    return parts


def _strip_outer_parens(clause: str) -> str:
    clause = clause.strip()
    while clause.startswith("(") and clause.endswith(")"):
        depth = 0
        enclosed = True
        for idx, ch in enumerate(clause):
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
                if depth == 0 and idx < len(clause) - 1:
                    enclosed = False
                    break
        if enclosed:
            clause = clause[1:-1].strip()
        else:
            break
    return clause


def _eval_static_clause(choice: Choice, clause: str) -> bool | None:
    """Evalúa una cláusula estática contra una opción. Devuelve None si no es reconocible."""
    clean = _strip_outer_parens(clause)

    eq_match = _EQ_CLAUSE_RE.match(clean)
    if eq_match:
        col, op, v_single, v_double, v_num = eq_match.groups()
        target = v_single if v_single is not None else (v_double if v_double is not None else v_num)
        actual = _get_choice_attr(choice, col)
        is_equal = actual == _normalize_value(target)
        return is_equal if op == "=" else not is_equal

    sel_match = _SELECTED_CLAUSE_RE.match(clean)
    if sel_match:
        neg_open, col, v_single, v_double, neg_close = sel_match.groups()
        if bool(neg_open) != bool(neg_close):
            return None
        target = v_single if v_single is not None else v_double
        tokens = _get_choice_attr(choice, col).split()
        matched = _normalize_value(target) in tokens
        return (not matched) if neg_open else matched

    return None


def make_filter_slug(choice_filter: str) -> str:
    """Genera un sufijo compacto y seguro para identificar catálogos filtrados."""
    slug = re.sub(r"[^a-zA-Z0-9]+", "_", choice_filter.strip()).strip("_").lower()
    return slug[:20] if slug else "filtrado"


def filter_choices(
    choices: list[Choice], choice_filter: str | None
) -> tuple[list[Choice], str | None, bool]:
    """
    Aplica filtros estáticos de choice_filter sobre una lista de opciones.

    Retorna: (opciones_resultantes, nota_descriptiva, fue_filtrado_estaticamente)
    """
    if not choice_filter or not choice_filter.strip():
        return list(choices), None, False

    expr = choice_filter.strip()
    clauses = _split_top_level_and(expr)
    static_clauses: list[str] = []
    dynamic_clauses: list[str] = []
    unknown_clauses: list[str] = []

    for clause in clauses:
        if "${" in clause:
            dynamic_clauses.append(clause)
        elif choices and _eval_static_clause(choices[0], clause) is not None:
            static_clauses.append(clause)
        else:
            unknown_clauses.append(clause)

    result = list(choices)
    applied_static = False
    if static_clauses:
        filtered = [
            ch
            for ch in result
            if all(_eval_static_clause(ch, cl) is True for cl in static_clauses)
        ]
        if filtered:
            result = filtered
            applied_static = True

    notes: list[str] = []
    if applied_static:
        notes.append(f"Catálogo filtrado ({' y '.join(static_clauses)})")
    if dynamic_clauses:
        clean_dyn = re.sub(r"\$\{([a-zA-Z0-9_]+)\}", r"\1", " y ".join(dynamic_clauses))
        notes.append(f"Filtrado dinámicamente según: {clean_dyn}")
    if unknown_clauses and not applied_static and not dynamic_clauses:
        notes.append(f"Filtro de opciones en formulario: {expr}")

    return result, ("; ".join(notes) if notes else None), applied_static
