from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from pypdf import PdfReader

from pdftoolkit import core
from pdftoolkit.cli import main
from pdftoolkit.demo import crear_ejemplos, crear_pdf


@pytest.fixture
def ejemplos(tmp_path: Path) -> Path:
    return crear_ejemplos(tmp_path / "ej")


def paginas(pdf: Path) -> int:
    return len(PdfReader(str(pdf)).pages)


def texto(pdf: Path) -> str:
    return "\n".join(p.extract_text() for p in PdfReader(str(pdf)).pages)


# ---------------------------------------------------------------- demo -------
def test_demo_crea_pdf_con_texto_extraible(ejemplos):
    pdf = ejemplos / "oficios.pdf"
    assert paginas(pdf) == 5
    assert "OF/ADM/1911/2025" in texto(pdf)


def test_pdf_con_acentos_y_parentesis(tmp_path):
    pdf = crear_pdf(["Núm. (copia) 1\\2"], tmp_path / "a.pdf")
    t = texto(pdf)
    assert "Núm." in t and "(copia)" in t


# ------------------------------------------------------------- extraer -------
def test_extraer_con_grupo_captura(ejemplos):
    filas = core.extraer([ejemplos / "oficios.pdf"], [r"OF/ADM/(\d+)"])
    assert [c.valor for c in filas] == ["1911", "2034", "2035", "3120", "4471"]
    assert [c.pagina for c in filas] == [1, 2, 3, 4, 5]


def test_extraer_sin_grupo_devuelve_match_completo(ejemplos):
    filas = core.extraer([ejemplos / "oficios.pdf"], [r"\$[\d,]+\.00"])
    assert filas[0].valor == "$1,250.00"


def test_extraer_primera_usa_patrones_de_respaldo(tmp_path):
    pdf = crear_pdf(["Folio A-10 y B-20", "solo B-30"], tmp_path / "x.pdf")
    filas = core.extraer([pdf], [r"A-(\d+)", r"B-(\d+)"], todas=False)
    assert [(c.pagina, c.valor) for c in filas] == [(1, "10"), (2, "30")]


def test_extraer_carpeta_y_guardar_xlsx_csv(ejemplos, tmp_path):
    filas = core.extraer([ejemplos / "acuses"], [r"folio (\d+)"])
    assert {c.archivo for c in filas} == {"1911.pdf", "2034.pdf", "2035.pdf"}

    xlsx = core.guardar_tabla(filas, tmp_path / "out" / "r.xlsx")
    ws = load_workbook(xlsx).active
    assert ws["A1"].value == "archivo" and ws.max_row == 4

    csv_ = core.guardar_tabla(filas, tmp_path / "r.csv")
    assert csv_.read_text(encoding="utf-8-sig").splitlines()[0] == "archivo,pagina,patron,valor"

    with pytest.raises(ValueError):
        core.guardar_tabla(filas, tmp_path / "r.txt")


def test_iter_pdfs_ruta_invalida(tmp_path):
    with pytest.raises(FileNotFoundError):
        list(core.iter_pdfs([tmp_path / "no.pdf"]))


# -------------------------------------------------------------- buscar -------
def test_buscar(ejemplos):
    pdf = ejemplos / "oficios.pdf"
    assert core.buscar(pdf, "cliente demo 3") == [3]
    assert core.buscar(pdf, "cliente demo 3", ignorar_mayusculas=False) == []
    assert core.buscar(pdf, "Asunto") == [1, 2, 3, 4, 5]


# ------------------------------------------------------------- separar -------
@pytest.mark.parametrize(
    "rangos,esperado",
    [("1-3", [0, 1, 2]), ("2,5", [1, 4]), ("4-", [3, 4]), ("-2", [0, 1])],
)
def test_parse_rangos(rangos, esperado):
    assert core.parse_rangos(rangos, 5) == esperado


@pytest.mark.parametrize("malo", ["0", "6", "4-2"])
def test_parse_rangos_invalidos(malo):
    with pytest.raises(ValueError):
        core.parse_rangos(malo, 5)


def test_separar(ejemplos, tmp_path):
    creados = core.separar(ejemplos / "oficios.pdf", tmp_path / "p")
    assert len(creados) == 5 and creados[0].name == "oficios_pagina_1.pdf"
    assert all(paginas(c) == 1 for c in creados)
    assert "4471" in texto(creados[4])

    parcial = core.separar(ejemplos / "oficios.pdf", tmp_path / "q", rangos="2,4")
    assert [c.name for c in parcial] == ["oficios_pagina_2.pdf", "oficios_pagina_4.pdf"]


# ------------------------------------------------------------- dividir -------
def test_leer_lista_csv_txt_xlsx(ejemplos, tmp_path):
    assert core.leer_lista(ejemplos / "folios.csv", columna="folio") == [
        "1911", "2034", "2035", "9999"
    ]
    txt = tmp_path / "l.txt"
    txt.write_text("10\n\n20\n", encoding="utf-8")
    assert core.leer_lista(txt) == ["10", "20"]

    wb = Workbook()
    ws = wb.active
    ws.append(["folio"])
    ws.append([1911.0])
    ws.append([None])
    ws.append([2034])
    wb.save(tmp_path / "l.xlsx")
    assert core.leer_lista(tmp_path / "l.xlsx") == ["1911", "2034"]

    with pytest.raises(ValueError, match="No existe la columna"):
        core.leer_lista(ejemplos / "folios.csv", columna="nope")


def test_dividir_literal(ejemplos, tmp_path):
    res = core.dividir(
        ejemplos / "oficios.pdf", ["1911", "2035", "9999"], tmp_path / "d"
    )
    assert [p.name for p in res.creados] == ["1911.pdf", "2035.pdf"]
    assert res.no_encontrados == ["9999"]
    assert "Cliente Demo 3" in texto(res.creados[1])


def test_dividir_con_patron_evita_falsos_positivos(tmp_path):
    pdf = crear_pdf(["Folio F-3125", "Folio F-12"], tmp_path / "x.pdf")
    literal = core.dividir(pdf, ["12"], tmp_path / "a")
    assert "3125" in texto(literal.creados[0])  # falso positivo por texto literal

    exacto = core.dividir(pdf, ["12"], tmp_path / "b", patron=r"F-(\d+)")
    assert "F-12" in texto(exacto.creados[0]) and "3125" not in texto(exacto.creados[0])


def test_dividir_todas_las_paginas(tmp_path):
    pdf = crear_pdf(["exp 7 hoja 1", "otro", "exp 7 hoja 2"], tmp_path / "x.pdf")
    res = core.dividir(pdf, ["exp 7"], tmp_path / "d", todas=True)
    assert paginas(res.creados[0]) == 2
    assert res.creados[0].name == "exp_7.pdf"


# ---------------------------------------------------------------- unir -------
def test_unir(ejemplos, tmp_path):
    out = core.unir([ejemplos / "acuses"], tmp_path / "u" / "todo.pdf")
    assert paginas(out) == 3
    with pytest.raises(ValueError):
        (tmp_path / "vacia").mkdir()
        core.unir([tmp_path / "vacia"], tmp_path / "x.pdf")


def test_unir_pares(ejemplos, tmp_path):
    crear_pdf(["huerfano"], ejemplos / "caratulas" / "OFICIO_5555_2025.pdf")
    salida = tmp_path / "unidos"
    res = core.unir_pares(
        ejemplos / "caratulas", ejemplos / "acuses", salida,
        patron_a=r"OFICIO_(\d+)_\d{4}",
    )
    assert sorted(p.name for p in res.unidos) == [
        "OFICIO_1911_2025.pdf", "OFICIO_2034_2025.pdf", "OFICIO_2035_2025.pdf"
    ]
    assert res.sin_pareja == ["OFICIO_5555_2025.pdf"]
    unido = salida / "OFICIO_1911_2025.pdf"
    assert paginas(unido) == 2
    assert texto(unido).index("Caratula") < texto(unido).index("Acuse")

    # Segunda corrida: no duplica trabajo
    res2 = core.unir_pares(ejemplos / "caratulas", ejemplos / "acuses", salida,
                           patron_a=r"OFICIO_(\d+)_\d{4}")
    assert len(res2.saltados) == 3 and not res2.unidos


# ----------------------------------------------------------------- CLI -------
def test_cli_flujo_completo(ejemplos, tmp_path, capsys):
    pdf = str(ejemplos / "oficios.pdf")
    xlsx = tmp_path / "f.xlsx"

    assert main(["extraer", pdf, "-p", r"OF/ADM/(\d+)", "-o", str(xlsx)]) == 0
    assert load_workbook(xlsx).active.max_row == 6

    assert main(["extraer", pdf, "-p", r"OF/ADM/(\d+)"]) == 0
    assert "1911" in capsys.readouterr().out

    assert main(["buscar", pdf, "Cliente Demo 2"]) == 0
    assert main(["buscar", pdf, "no existe"]) == 1

    assert main(["separar", pdf, "-o", str(tmp_path / "s"), "--paginas", "1-2"]) == 0
    assert main(["dividir", pdf, str(ejemplos / "folios.csv"), "-c", "folio",
                 "-o", str(tmp_path / "d")]) == 2  # 9999 no existe
    assert main(["unir", pdf, pdf, "-o", str(tmp_path / "u.pdf")]) == 0
    assert paginas(tmp_path / "u.pdf") == 10
    assert main(["unir-pares", str(ejemplos / "caratulas"), str(ejemplos / "acuses"),
                 "-o", str(tmp_path / "up")]) == 0
    assert main(["demo", "-o", str(tmp_path / "demo")]) == 0


def test_imagenes(ejemplos, tmp_path):
    pytest.importorskip("pymupdf")
    creados = core.a_imagenes(ejemplos / "oficios.pdf", tmp_path / "img", dpi=50)
    assert len(creados) == 5
    assert creados[0].read_bytes()[:8] == b"\x89PNG\r\n\x1a\n"
    assert main(["imagenes", str(ejemplos / "oficios.pdf"), "-o", str(tmp_path / "i2")]) == 0


def test_cli_error_controlado(tmp_path, capsys):
    assert main(["unir", str(tmp_path / "no.pdf"), "-o", str(tmp_path / "x.pdf")]) == 1
    assert "Error:" in capsys.readouterr().err


def test_cli_no_truena_con_consola_cp1252(ejemplos, tmp_path):
    """Regresión: en Windows con salida redirigida, '✔' causaba UnicodeEncodeError."""
    import subprocess
    import sys

    r = subprocess.run(
        [sys.executable, "-m", "pdftoolkit", "demo", "-o", str(tmp_path / "d")],
        capture_output=True,
        env={**__import__("os").environ, "PYTHONIOENCODING": "cp1252"},
    )
    assert r.returncode == 0, r.stderr.decode("cp1252", "replace")
