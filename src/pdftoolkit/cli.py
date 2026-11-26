"""Interfaz de línea de comandos: ``pdftool <comando> ...``"""

from __future__ import annotations

import argparse
import sys
from collections.abc import Sequence
from pathlib import Path

from . import __version__, core


def _cmd_extraer(a: argparse.Namespace) -> int:
    filas = core.extraer(
        a.pdfs, a.patron, todas=not a.primera, ignorar_mayusculas=a.ignorar_mayusculas
    )
    if a.salida:
        core.guardar_tabla(filas, a.salida)
        print(f"✔ {len(filas)} coincidencias guardadas en {a.salida}")
    else:
        for c in filas:
            print(f"{c.archivo}\tp.{c.pagina}\t{c.valor}")
        print(f"— {len(filas)} coincidencias", file=sys.stderr)
    return 0


def _cmd_buscar(a: argparse.Namespace) -> int:
    paginas = core.buscar(a.pdf, a.texto, ignorar_mayusculas=not a.exacto)
    if paginas:
        print(f"✔ '{a.texto}' aparece en las páginas: {', '.join(map(str, paginas))}")
        return 0
    print(f"✘ '{a.texto}' no se encontró en {a.pdf}")
    return 1


def _cmd_separar(a: argparse.Namespace) -> int:
    creados = core.separar(a.pdf, a.salida, rangos=a.paginas)
    print(f"✔ {len(creados)} archivos creados en {a.salida}")
    return 0


def _cmd_dividir(a: argparse.Namespace) -> int:
    valores = core.leer_lista(a.lista, columna=a.columna, hoja=a.hoja)
    res = core.dividir(a.pdf, valores, a.salida, patron=a.patron, todas=a.todas)
    print(f"✔ {len(res.creados)} PDFs creados en {a.salida}")
    if res.no_encontrados:
        print(f"⚠ {len(res.no_encontrados)} sin coincidencia: {', '.join(res.no_encontrados)}")
    return 0 if not res.no_encontrados else 2


def _cmd_unir(a: argparse.Namespace) -> int:
    core.unir(a.pdfs, a.salida)
    print(f"✔ PDF unido: {a.salida}")
    return 0


def _cmd_unir_pares(a: argparse.Namespace) -> int:
    res = core.unir_pares(
        a.carpeta_a, a.carpeta_b, a.salida,
        patron_a=a.patron_a, patron_b=a.patron_b, sobrescribir=a.sobrescribir,
    )
    print("=== Resumen ===")
    print(f"Unidos:     {len(res.unidos)}")
    print(f"Sin pareja: {len(res.sin_pareja)}")
    print(f"Saltados:   {len(res.saltados)} (ya existían)")
    for n in res.sin_pareja:
        print(f"  ⚠ sin pareja: {n}")
    return 0


def _cmd_imagenes(a: argparse.Namespace) -> int:
    creados = core.a_imagenes(a.pdf, a.salida, dpi=a.dpi)
    print(f"✔ {len(creados)} imágenes creadas en {a.salida}")
    return 0


def _cmd_demo(a: argparse.Namespace) -> int:
    from .demo import crear_ejemplos

    carpeta = crear_ejemplos(a.salida)
    print(f"✔ Archivos de ejemplo (ficticios) en {carpeta}/")
    print("  Prueba:")
    print(f"    pdftool extraer {carpeta}/oficios.pdf -p \"OF/ADM/(\\d+)\" -o folios.xlsx")
    print(f"    pdftool dividir {carpeta}/oficios.pdf {carpeta}/folios.csv -c folio")
    print(f"    pdftool unir-pares {carpeta}/caratulas {carpeta}/acuses")
    return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="pdftool",
        description="Automatización de PDFs: extraer datos, buscar, separar, dividir y unir.",
    )
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    sub = p.add_subparsers(dest="comando", required=True, metavar="<comando>")

    s = sub.add_parser("extraer", help="Extrae valores con regex a Excel/CSV")
    s.add_argument("pdfs", nargs="+", type=Path, help="PDFs o carpetas")
    s.add_argument("-p", "--patron", action="append", required=True,
                   help="Regex (repetible). Usa un grupo () para capturar sólo el valor")
    s.add_argument("-o", "--salida", type=Path, help="Archivo .xlsx o .csv (si no, imprime)")
    s.add_argument("--primera", action="store_true",
                   help="Sólo la primera coincidencia por página (patrones como respaldo)")
    s.add_argument("-i", "--ignorar-mayusculas", action="store_true")
    s.set_defaults(func=_cmd_extraer)

    s = sub.add_parser("buscar", help="Indica en qué páginas aparece un texto")
    s.add_argument("pdf", type=Path)
    s.add_argument("texto")
    s.add_argument("--exacto", action="store_true", help="Distinguir mayúsculas")
    s.set_defaults(func=_cmd_buscar)

    s = sub.add_parser("separar", help="Un PDF por página")
    s.add_argument("pdf", type=Path)
    s.add_argument("-o", "--salida", type=Path, default=Path("paginas"))
    s.add_argument("--paginas", help="Rangos, p. ej. '1-3,5,8-'")
    s.set_defaults(func=_cmd_separar)

    s = sub.add_parser("dividir", help="Una página por cada valor de una lista (Excel/CSV/TXT)")
    s.add_argument("pdf", type=Path)
    s.add_argument("lista", type=Path, help=".xlsx, .csv o .txt")
    s.add_argument("-o", "--salida", type=Path, default=Path("divididos"))
    s.add_argument("-c", "--columna", default="0", help="Índice o nombre de columna")
    s.add_argument("--hoja", help="Hoja del Excel (por defecto la activa)")
    s.add_argument("-p", "--patron", help="Regex con grupo para comparar exacto")
    s.add_argument("--todas", action="store_true", help="Juntar todas las páginas que coincidan")
    s.set_defaults(func=_cmd_dividir)

    s = sub.add_parser("unir", help="Une varios PDFs en uno")
    s.add_argument("pdfs", nargs="+", type=Path, help="PDFs o carpetas, en orden")
    s.add_argument("-o", "--salida", type=Path, required=True)
    s.set_defaults(func=_cmd_unir)

    s = sub.add_parser("unir-pares", help="Empareja dos carpetas por número y une A+B")
    s.add_argument("carpeta_a", type=Path)
    s.add_argument("carpeta_b", type=Path)
    s.add_argument("-o", "--salida", type=Path, default=Path("unidos"))
    s.add_argument("--patron-a", default=r"(\d+)", help=r"Regex clave en nombres A (def. (\d+))")
    s.add_argument("--patron-b", default=r"(\d+)", help=r"Regex clave en nombres B (def. (\d+))")
    s.add_argument("--sobrescribir", action="store_true")
    s.set_defaults(func=_cmd_unir_pares)

    s = sub.add_parser("imagenes", help="Exporta páginas a PNG (extra [imagenes])")
    s.add_argument("pdf", type=Path)
    s.add_argument("-o", "--salida", type=Path, default=Path("imagenes"))
    s.add_argument("--dpi", type=int, default=150)
    s.set_defaults(func=_cmd_imagenes)

    s = sub.add_parser("demo", help="Genera archivos de ejemplo para probar")
    s.add_argument("-o", "--salida", type=Path, default=Path("ejemplos"))
    s.set_defaults(func=_cmd_demo)

    return p


def _consola_segura() -> None:
    """Evita UnicodeEncodeError en consolas Windows (cp1252/cp850) o salida redirigida."""
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="replace")


def main(argv: Sequence[str] | None = None) -> int:
    _consola_segura()
    args = build_parser().parse_args(argv)
    try:
        return args.func(args)
    except (FileNotFoundError, ValueError, RuntimeError) as e:
        print(f"Error: {e}", file=sys.stderr)
        return 1


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())
