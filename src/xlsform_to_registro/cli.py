import argparse
import os
import sys

from .generator import XLSFormToRegistro


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Generador automático de Diseño de Registro (Data Dictionary) en Excel a partir de un XLSForm."
    )
    parser.add_argument(
        "xlsform",
        help="Ruta al archivo XLSForm (.xlsx o .xls).",
    )
    parser.add_argument(
        "-o",
        "--output",
        help="Ruta al archivo Excel de salida. Por defecto: diseño_registro_<nombre>.xlsx",
        default=None,
    )
    parser.add_argument(
        "--profile",
        choices=["classic", "indec"],
        default="classic",
        help="Perfil de salida: 'classic' (5 columnas, default v1) o 'indec' (Portada + 8 columnas estadísticas).",
    )
    parser.add_argument(
        "--lang",
        help="Idioma o sufijo de etiqueta a utilizar (ej. 'es', 'Español', 'en').",
        default=None,
    )
    parser.add_argument(
        "--header-color",
        help="Color hexadecimal de los encabezados (sin '#'). Por defecto: 64b692 (classic) o 1F4E78 (indec).",
        default=None,
    )
    parser.add_argument(
        "--calculate-mode",
        choices=["none", "derived", "all"],
        default=None,
        help="Manejo de variables 'calculate': 'none' (default), 'derived' (solo analíticas) o 'all' (todas).",
    )
    parser.add_argument(
        "--include-calculate",
        help="Alias retrocompatible de --calculate-mode all.",
        action="store_true",
    )
    parser.add_argument(
        "--include-notes",
        help="Incluir variables de tipo 'note' en el diseño de registro.",
        action="store_true",
    )
    parser.add_argument(
        "--include-metadata",
        help="Incluir metadatos de sistema (start, end, deviceid, username, audit).",
        action="store_true",
    )
    parser.add_argument(
        "--catalogue-threshold",
        type=int,
        help="Umbral de opciones para separar una lista en hoja de catálogo independiente. Por defecto: 30",
        default=30,
    )
    parser.add_argument(
        "--main-sheet-name",
        help="Nombre explícito de la hoja principal (si se omite, usa form_id de settings o 'base_hogar').",
        default=None,
    )
    parser.add_argument(
        "--na-code",
        choices=["0", "blanco", "none"],
        default=None,
        help="Convención de 'No aplica' en variables con salto: '0' (default, con fallback seguro), 'blanco' o 'none'.",
    )
    parser.add_argument(
        "--no-na-code",
        help="Alias retrocompatible de --na-code none.",
        action="store_true",
    )
    return parser


def main(argv: list[str] | None = None) -> None:
    parser = build_arg_parser()
    args = parser.parse_args(argv)

    if not os.path.exists(args.xlsform):
        print(
            f"Error: No se encontró el archivo de entrada '{args.xlsform}'.",
            file=sys.stderr,
        )
        sys.exit(1)

    output_path = args.output
    if not output_path:
        base_name = os.path.splitext(os.path.basename(args.xlsform))[0]
        output_path = f"diseño_registro_{base_name}.xlsx"

    header_color = args.header_color
    if header_color is None:
        header_color = "1F4E78" if args.profile == "indec" else "64b692"

    na_code = args.na_code
    if na_code is None:
        na_code = "none" if args.no_na_code else "0"

    calculate_mode = args.calculate_mode
    if calculate_mode is None and args.include_calculate:
        calculate_mode = "all"

    print(f"-> Procesando XLSForm: {args.xlsform} (perfil: {args.profile})")
    try:
        converter = XLSFormToRegistro(
            xlsform_path=args.xlsform,
            lang=args.lang,
            header_color=header_color,
            include_calculate=args.include_calculate,
            calculate_mode=calculate_mode,
            include_notes=args.include_notes,
            include_metadata=args.include_metadata,
            catalogue_threshold=args.catalogue_threshold,
            main_sheet_name=args.main_sheet_name,
            na_code=na_code,
            profile=args.profile,
        )
        converter.to_excel(output_path)
        print(f"-> Diseño de registro generado con éxito en: {output_path}")

        print("\nHojas generadas:")
        if args.profile == "indec":
            print("  • [Portada] Portada: metadatos y mapa relacional de bases")
        for es in converter.entity_sheets:
            total_vars = sum(len(sec.variables) for sec in es.sections)
            print(
                f"  • [Entidad] {es.name}: {len(es.sections)} secciones, {total_vars} variables"
            )
        for cat in converter.catalogue_sheets:
            print(f"  • [Catálogo] {cat.sheet_name}: {len(cat.rows)} opciones")

    except (ValueError, OSError, KeyError) as e:
        print(f"Error durante la generación: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
