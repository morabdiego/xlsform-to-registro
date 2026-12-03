import os
from typing import Any

import openpyxl


def write_xlsform(
    path: str,
    survey_rows: list[dict[str, Any]],
    choices_rows: list[dict[str, Any]] | None = None,
    settings_rows: list[dict[str, Any]] | None = None,
    changelog_rows: list[dict[str, Any]] | None = None,
) -> str:
    """Crea un archivo XLSForm sintético en disco para tests unitarios."""
    wb = openpyxl.Workbook()
    ws_survey = wb.active
    ws_survey.title = "survey"
    _write_dict_sheet(ws_survey, survey_rows)

    if choices_rows is not None:
        ws_choices = wb.create_sheet("choices")
        _write_dict_sheet(ws_choices, choices_rows)

    if settings_rows is not None:
        ws_settings = wb.create_sheet("settings")
        _write_dict_sheet(ws_settings, settings_rows)

    if changelog_rows is not None:
        ws_changelog = wb.create_sheet("changelog")
        _write_dict_sheet(ws_changelog, changelog_rows)

    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    wb.save(path)
    return path


def _write_dict_sheet(ws: Any, rows: list[dict[str, Any]]) -> None:
    if not rows:
        return
    headers: list[str] = []
    for row in rows:
        for key in row.keys():
            if key not in headers:
                headers.append(key)
    ws.append(headers)
    for row in rows:
        ws.append([row.get(h, None) for h in headers])
