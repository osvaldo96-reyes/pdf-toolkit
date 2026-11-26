"""Operaciones principales de pdf-toolkit.

Cada función es pura (recibe rutas / parámetros y devuelve resultados),
para que se pueda usar desde la CLI, desde otro script o desde los tests.
"""

from __future__ import annotations

import csv
import re
from collections.abc import Iterable, Iterator, Sequence
from dataclasses import dataclass
from pathlib import Path

from pypdf import PdfReader, PdfWriter


# --------------------------------------------------------------------------- #
# Utilidades
# --------------------------------------------------------------------------- #
def iter_pdfs(rutas: Iterable[str | Path]) -> Iterator[Path]:
    """Expande archivos y carpetas a una lista ordenada de PDFs."""
    for ruta in rutas:
        p = Path(ruta)
        if p.is_dir():
            yield from sorted(x for x in p.iterdir() if x.suffix.lower() == ".pdf")
        elif p.suffix.lower() == ".pdf" and p.exists():
            yield p
        else:
            raise FileNotFoundError(f"No es un PDF o carpeta válida: {p}")


def _texto_paginas(pdf: Path) -> Iterator[tuple[int, str]]:
    """Devuelve (numero_pagina_1_based, texto) por cada página."""
    reader = PdfReader(str(pdf))
    for i, page in enumerate(reader.pages, start=1):
        yield i, page.extract_text() or ""


def _compilar(patrones: Sequence[str], ignorar_mayusculas: bool) -> list[re.Pattern[str]]:
    flags = re.IGNORECASE if ignorar_mayusculas else 0
    return [re.compile(p, flags) for p in patrones]


def _valor(match: re.Match[str]) -> str:
    """Si el patrón tiene grupo de captura, devuelve el grupo; si no, todo el match."""
    return match.group(1) if match.re.groups else match.group(0)


def _nombre_seguro(texto: str) -> str:
    return re.sub(r'[\\/:*?"<>|\s]+', "_", str(texto)).strip("_") or "sin_nombre"


# --------------------------------------------------------------------------- #
# extraer: patrones regex -> Excel / CSV
# --------------------------------------------------------------------------- #
@dataclass(frozen=True)
class Coincidencia:
    archivo: str
    pagina: int
    patron: str
    valor: str


def extraer(
    pdfs: Iterable[str | Path],
    patrones: Sequence[str],
    *,
    todas: bool = True,
    ignorar_mayusculas: bool = False,
) -> list[Coincidencia]:
    """Busca uno o varios patrones regex en cada página.

    - ``todas=True``: devuelve todas las coincidencias de todos los patrones.
    - ``todas=False``: por página, sólo la primera coincidencia del primer
      patrón que encuentre algo (útil cuando hay patrones "de respaldo").
    """
    regexes = _compilar(patrones, ignorar_mayusculas)
    resultados: list[Coincidencia] = []
    for pdf in iter_pdfs(pdfs):
        for num, texto in _texto_paginas(pdf):
            for rx in regexes:
                encontrados = list(rx.finditer(texto))
                if not encontrados:
                    continue
                if not todas:
                    encontrados = encontrados[:1]
                resultados.extend(
                    Coincidencia(pdf.name, num, rx.pattern, _valor(m)) for m in encontrados
                )
                if not todas:
                    break
    return resultados


def guardar_tabla(filas: Sequence[Coincidencia], salida: str | Path) -> Path:
    """Guarda las coincidencias en .xlsx o .csv según la extensión."""
    salida = Path(salida)
    salida.parent.mkdir(parents=True, exist_ok=True)
    encabezado = ["archivo", "pagina", "patron", "valor"]
    datos = [[c.archivo, c.pagina, c.patron, c.valor] for c in filas]

    if salida.suffix.lower() == ".csv":
        with salida.open("w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(encabezado)
            w.writerows(datos)
    elif salida.suffix.lower() == ".xlsx":
        from openpyxl import Workbook
        from openpyxl.styles import Font

        wb = Workbook()
        ws = wb.active
        ws.title = "Coincidencias"
        ws.append(encabezado)
        for celda in ws[1]:
            celda.font = Font(bold=True)
        for fila in datos:
            ws.append(fila)
        ws.freeze_panes = "A2"
        wb.save(salida)
    else:
        raise ValueError("La salida debe ser .xlsx o .csv")
    return salida


# --------------------------------------------------------------------------- #
# buscar: texto -> páginas
# --------------------------------------------------------------------------- #
def buscar(pdf: str | Path, texto: str, *, ignorar_mayusculas: bool = True) -> list[int]:
    """Devuelve las páginas (1-based) donde aparece ``texto``."""
    aguja = texto.lower() if ignorar_mayusculas else texto
    paginas = []
    for num, contenido in _texto_paginas(Path(pdf)):
        heno = contenido.lower() if ignorar_mayusculas else contenido
        if aguja in heno:
            paginas.append(num)
    return paginas


# --------------------------------------------------------------------------- #
# separar: un PDF por página (o por rangos)
# --------------------------------------------------------------------------- #
def parse_rangos(rangos: str, total: int) -> list[int]:
    """Convierte '1-3,5,8-' en índices 0-based válidos."""
    indices: list[int] = []
    for parte in rangos.split(","):
        parte = parte.strip()
        if not parte:
            continue
        if "-" in parte:
            ini_s, fin_s = parte.split("-", 1)
            ini = int(ini_s) if ini_s else 1
            fin = int(fin_s) if fin_s else total
        else:
            ini = fin = int(parte)
        if ini < 1 or fin > total or ini > fin:
            raise ValueError(f"Rango fuera de límites (1-{total}): {parte}")
        indices.extend(range(ini - 1, fin))
    return indices


def separar(pdf: str | Path, carpeta: str | Path, *, rangos: str | None = None) -> list[Path]:
    """Guarda cada página seleccionada como un PDF independiente."""
    pdf, carpeta = Path(pdf), Path(carpeta)
    carpeta.mkdir(parents=True, exist_ok=True)
    reader = PdfReader(str(pdf))
    total = len(reader.pages)
    indices = parse_rangos(rangos, total) if rangos else range(total)
    ancho = len(str(total))
    creados = []
    for i in indices:
        writer = PdfWriter()
        writer.add_page(reader.pages[i])
        destino = carpeta / f"{pdf.stem}_pagina_{i + 1:0{ancho}d}.pdf"
        with destino.open("wb") as f:
            writer.write(f)
        creados.append(destino)
    return creados


# --------------------------------------------------------------------------- #
# dividir: lista de valores (Excel/CSV/TXT) -> un PDF por valor
# --------------------------------------------------------------------------- #
def leer_lista(ruta: str | Path, *, columna: str | int = 0, hoja: str | None = None) -> list[str]:
    """Lee valores de un .xlsx, .csv o .txt (uno por línea).

    ``columna`` puede ser índice (0-based) o el nombre del encabezado.
    Para .xlsx/.csv se asume que la primera fila es encabezado.
    """
    ruta = Path(ruta)
    ext = ruta.suffix.lower()
    if ext == ".txt":
        return [x.strip() for x in ruta.read_text(encoding="utf-8").splitlines() if x.strip()]

    if ext == ".csv":
        with ruta.open(newline="", encoding="utf-8-sig") as f:
            filas = list(csv.reader(f))
    elif ext == ".xlsx":
        from openpyxl import load_workbook

        wb = load_workbook(ruta, read_only=True, data_only=True)
        ws = wb[hoja] if hoja else wb.active
        filas = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
    else:
        raise ValueError("La lista debe ser .xlsx, .csv o .txt")

    if not filas:
        return []
    encabezado, cuerpo = filas[0], filas[1:]
    if isinstance(columna, str) and not columna.isdigit():
        try:
            idx = [str(c).strip() if c is not None else "" for c in encabezado].index(columna)
        except ValueError as e:
            raise ValueError(f"No existe la columna '{columna}'. Hay: {encabezado}") from e
    else:
        idx = int(columna)

    valores = []
    for fila in cuerpo:
        if idx < len(fila) and fila[idx] not in (None, ""):
            v = fila[idx]
            # Excel guarda 1234 como 1234.0
            if isinstance(v, float) and v.is_integer():
                v = int(v)
            valores.append(str(v).strip())
    return valores


@dataclass
class ResultadoDividir:
    creados: list[Path]
    no_encontrados: list[str]


def dividir(
    pdf: str | Path,
    valores: Sequence[str],
    carpeta: str | Path,
    *,
    patron: str | None = None,
    todas: bool = False,
) -> ResultadoDividir:
    """Por cada valor, guarda en ``carpeta/<valor>.pdf`` la(s) página(s) donde aparece.

    - Sin ``patron``: busca el valor como texto literal en la página.
    - Con ``patron`` (regex con grupo de captura): extrae el identificador de
      cada página y lo compara exactamente con el valor. Evita falsos
      positivos tipo '12' dentro de '3125'.
    - ``todas=True`` junta todas las páginas que coinciden; si no, sólo la primera.
    """
    pdf, carpeta = Path(pdf), Path(carpeta)
    carpeta.mkdir(parents=True, exist_ok=True)
    reader = PdfReader(str(pdf))
    textos = [p.extract_text() or "" for p in reader.pages]
    rx = re.compile(patron) if patron else None

    # Índice valor -> páginas (una sola pasada por el PDF si hay patrón)
    indice: dict[str, list[int]] = {}
    if rx:
        for i, t in enumerate(textos):
            for m in rx.finditer(t):
                indice.setdefault(_valor(m).strip(), []).append(i)

    creados, faltan = [], []
    for valor in valores:
        if rx:
            paginas = indice.get(valor, [])
        else:
            paginas = [i for i, t in enumerate(textos) if valor in t]
        paginas = sorted(set(paginas))
        if not paginas:
            faltan.append(valor)
            continue
        if not todas:
            paginas = paginas[:1]
        writer = PdfWriter()
        for i in paginas:
            writer.add_page(reader.pages[i])
        destino = carpeta / f"{_nombre_seguro(valor)}.pdf"
        with destino.open("wb") as f:
            writer.write(f)
        creados.append(destino)
    return ResultadoDividir(creados, faltan)


# --------------------------------------------------------------------------- #
# unir / unir-pares
# --------------------------------------------------------------------------- #
def unir(pdfs: Iterable[str | Path], salida: str | Path) -> Path:
    """Une varios PDFs (o carpetas de PDFs) en uno solo, en el orden dado."""
    salida = Path(salida)
    salida.parent.mkdir(parents=True, exist_ok=True)
    writer = PdfWriter()
    archivos = list(iter_pdfs(pdfs))
    if not archivos:
        raise ValueError("No hay PDFs para unir")
    for pdf in archivos:
        writer.append(str(pdf))
    with salida.open("wb") as f:
        writer.write(f)
    return salida


@dataclass
class ResultadoPares:
    unidos: list[Path]
    sin_pareja: list[str]
    saltados: list[str]


def unir_pares(
    carpeta_a: str | Path,
    carpeta_b: str | Path,
    salida: str | Path,
    *,
    patron_a: str = r"(\d+)",
    patron_b: str = r"(\d+)",
    sobrescribir: bool = False,
) -> ResultadoPares:
    """Empareja archivos de dos carpetas por una clave y une A + B.

    La clave se extrae del nombre de archivo con ``patron_a`` / ``patron_b``
    (primer grupo de captura). Ejemplo: ``OFICIO_1911_2025.pdf`` + ``1911.pdf``
    -> ``salida/OFICIO_1911_2025.pdf``.
    """
    carpeta_a, carpeta_b, salida = Path(carpeta_a), Path(carpeta_b), Path(salida)
    salida.mkdir(parents=True, exist_ok=True)
    rx_a, rx_b = re.compile(patron_a, re.IGNORECASE), re.compile(patron_b, re.IGNORECASE)

    mapa_b: dict[str, Path] = {}
    for f in iter_pdfs([carpeta_b]):
        m = rx_b.search(f.stem)
        if m:
            mapa_b[_valor(m)] = f

    res = ResultadoPares([], [], [])
    for fa in iter_pdfs([carpeta_a]):
        m = rx_a.search(fa.stem)
        if not m:
            continue
        clave = _valor(m)
        fb = mapa_b.get(clave)
        if fb is None:
            res.sin_pareja.append(fa.name)
            continue
        destino = salida / fa.name
        if destino.exists() and not sobrescribir:
            res.saltados.append(fa.name)
            continue
        unir([fa, fb], destino)
        res.unidos.append(destino)
    return res


# --------------------------------------------------------------------------- #
# imagenes: páginas -> PNG (requiere el extra [imagenes] / PyMuPDF)
# --------------------------------------------------------------------------- #
def a_imagenes(pdf: str | Path, carpeta: str | Path, *, dpi: int = 150) -> list[Path]:
    """Exporta cada página como PNG usando PyMuPDF."""
    try:
        import pymupdf as fitz
    except ImportError:
        try:
            import fitz  # PyMuPDF < 1.24
        except ImportError as e:  # pragma: no cover - depende del entorno
            raise RuntimeError(
                "Esta función requiere PyMuPDF. Instala con: pip install 'pdf-toolkit[imagenes]'"
            ) from e

    pdf, carpeta = Path(pdf), Path(carpeta)
    carpeta.mkdir(parents=True, exist_ok=True)
    creados = []
    with fitz.open(pdf) as doc:
        ancho = len(str(len(doc)))
        for i, page in enumerate(doc, start=1):
            pix = page.get_pixmap(dpi=dpi)
            destino = carpeta / f"{pdf.stem}_pagina_{i:0{ancho}d}.png"
            pix.save(destino)
            creados.append(destino)
    return creados
