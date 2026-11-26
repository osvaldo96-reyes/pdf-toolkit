"""Genera PDFs de ejemplo (sin dependencias extra) para probar la herramienta.

Los datos son ficticios. Se escribe el PDF "a mano" con la fuente estándar
Helvetica, lo suficiente para que el texto sea extraíble.
"""

from __future__ import annotations

import csv
from collections.abc import Sequence
from pathlib import Path


def _escapar(linea: str) -> bytes:
    s = linea.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
    return s.encode("cp1252", errors="replace")


def crear_pdf(paginas: Sequence[str], ruta: str | Path) -> Path:
    """Crea un PDF donde cada elemento de ``paginas`` es el texto de una página."""
    ruta = Path(ruta)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    n = len(paginas)
    # Objetos: 1 catálogo, 2 páginas, 3 fuente, luego (página, contenido) por cada hoja
    objetos: list[bytes] = []
    kids = " ".join(f"{4 + 2 * i} 0 R" for i in range(n))
    objetos.append(b"<< /Type /Catalog /Pages 2 0 R >>")
    objetos.append(f"<< /Type /Pages /Kids [{kids}] /Count {n} >>".encode())
    objetos.append(
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>"
    )
    for i, texto in enumerate(paginas):
        lineas = texto.splitlines() or [""]
        stream = b"BT /F1 12 Tf 16 TL 72 720 Td " + b" T* ".join(
            b"(" + _escapar(linea) + b") Tj" for linea in lineas
        ) + b" ET"
        objetos.append(
            f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
            f"/Resources << /Font << /F1 3 0 R >> >> /Contents {5 + 2 * i} 0 R >>".encode()
        )
        objetos.append(
            f"<< /Length {len(stream)} >>\nstream\n".encode() + stream + b"\nendstream"
        )

    salida = bytearray(b"%PDF-1.4\n")
    offsets = []
    for num, obj in enumerate(objetos, start=1):
        offsets.append(len(salida))
        salida += f"{num} 0 obj\n".encode() + obj + b"\nendobj\n"
    xref = len(salida)
    salida += f"xref\n0 {len(objetos) + 1}\n0000000000 65535 f \n".encode()
    for off in offsets:
        salida += f"{off:010d} 00000 n \n".encode()
    salida += (
        f"trailer\n<< /Size {len(objetos) + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n"
    ).encode()
    ruta.write_bytes(bytes(salida))
    return ruta


def crear_ejemplos(carpeta: str | Path) -> Path:
    """Crea un set de archivos ficticios para probar todos los comandos."""
    carpeta = Path(carpeta)
    folios = [1911, 2034, 2035, 3120, 4471]
    paginas = [
        f"OFICINA DE EJEMPLO S.A.\nOficio No. OF/ADM/{f}/2025\n"
        f"Asunto: Entrega de documentacion\nCliente: Cliente Demo {i + 1}\n"
        f"Total: ${(i + 1) * 1250:,}.00"
        for i, f in enumerate(folios)
    ]
    crear_pdf(paginas, carpeta / "oficios.pdf")

    with (carpeta / "folios.csv").open("w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["folio", "cliente"])
        for i, f in enumerate(folios[:3] + [9999]):
            w.writerow([f, f"Cliente Demo {i + 1}"])

    for f in folios[:3]:
        crear_pdf([f"Caratula del oficio {f}"], carpeta / "caratulas" / f"OFICIO_{f}_2025.pdf")
        crear_pdf([f"Acuse de recibo del folio {f}"], carpeta / "acuses" / f"{f}.pdf")
    return carpeta
