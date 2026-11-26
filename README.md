<!-- Encabezado -->
<p align="center">
  <img src="https://capsule-render.vercel.app/api?type=waving&color=0:0D1117,50:1F6FEB,100:2F81F7&height=170&section=header&text=pdf-toolkit&fontColor=ffffff&fontSize=46&desc=Automatizaci%C3%B3n%20de%20PDFs%20desde%20la%20terminal&descAlignY=72&animation=fadeIn" alt="pdf-toolkit" />
</p>

<p align="center">
  <a href="https://github.com/osvaldo96-reyes/pdf-toolkit/actions/workflows/ci.yml"><img src="https://github.com/osvaldo96-reyes/pdf-toolkit/actions/workflows/ci.yml/badge.svg" alt="CI" /></a>
  <img src="https://img.shields.io/badge/Python-3.10%2B-2F81F7?style=flat-square&logo=python&logoColor=white" alt="Python" />
  <img src="https://img.shields.io/badge/pypdf-PDF-1F6FEB?style=flat-square&logo=adobeacrobatreader&logoColor=white" alt="pypdf" />
  <img src="https://img.shields.io/badge/openpyxl-Excel-217346?style=flat-square&logo=microsoftexcel&logoColor=white" alt="openpyxl" />
  <img src="https://img.shields.io/badge/PyInstaller-.exe-333333?style=flat-square&logo=windows&logoColor=white" alt="PyInstaller" />
  <img src="https://img.shields.io/badge/licencia-MIT-238636?style=flat-square" alt="MIT" />
</p>

---

### 📄 ¿Qué es?

CLI para **automatizar el trabajo repetitivo con PDFs**: sacar folios o cualquier dato con **regex** a Excel, saber en qué página aparece algo, **separar** un PDF escaneado en un archivo por documento y **unir** pares de archivos por número.

Nació de scripts que escribí para procesar **oficios escaneados** en una oficina de gobierno. Esta es la versión genérica: sin rutas fijas, sin datos reales y con tests, CI y un `.exe` listo para usuarios no técnicos.

> 💡 **Si lo hago dos veces, lo automatizo.** Copiar folios a mano a Excel y recortar PDFs página por página ahora se hace con un solo comando.

### 🧭 Cómo funciona

```mermaid
flowchart LR
    subgraph Entrada
        A[📄 PDF escaneado<br/>o carpeta]
        L[(📊 Lista<br/>xlsx / csv / txt)]
    end
    A --> X[🔍 extraer<br/>regex → valores]
    A --> B[🔎 buscar<br/>texto → páginas]
    A --> S[✂️ separar<br/>1 PDF por página]
    A --> D[🗂 dividir<br/>1 PDF por valor]
    L --> D
    X --> E[(📊 Excel / CSV)]
    S --> P[📁 paginas/]
    D --> Q[📁 divididos/1911.pdf ...]
    subgraph Unir
        C[📁 caratulas/OFICIO_1911_2025.pdf] --> U[🔗 unir-pares<br/>empareja por número]
        K[📁 acuses/1911.pdf] --> U
    end
    U --> R[📁 unidos/OFICIO_1911_2025.pdf]
```

### ⚡ Comandos

| Comando | Qué hace | Ejemplo |
|---|---|---|
| `extraer` | Busca uno o varios patrones regex y guarda los valores en Excel/CSV | `pdftool extraer scans/ -p "Folio (\d+)" -o folios.xlsx` |
| `buscar` | Indica en qué páginas aparece un texto | `pdftool buscar acuses.pdf "Juan Pérez"` |
| `separar` | Un PDF por página (o por rangos `1-3,5,8-`) | `pdftool separar lote.pdf --paginas 2-10` |
| `dividir` | Por cada valor de una lista, guarda la página donde aparece como `<valor>.pdf` | `pdftool dividir lote.pdf folios.xlsx -c folio -p "Folio (\d+)"` |
| `unir` | Une PDFs o carpetas completas en orden | `pdftool unir portada.pdf anexos/ -o final.pdf` |
| `unir-pares` | Empareja dos carpetas por número y une A + B | `pdftool unir-pares caratulas/ acuses/ --patron-a "OFICIO_(\d+)_\d{4}"` |
| `imagenes` | Exporta páginas a PNG *(extra `[imagenes]`)* | `pdftool imagenes doc.pdf --dpi 200` |
| `demo` | Genera archivos **ficticios** para probar todo | `pdftool demo` |

### 🚀 Instalación

**Opción 1. Ejecutable para Windows (sin instalar Python).** Descarga `pdftool.exe` desde [Releases](https://github.com/osvaldo96-reyes/pdf-toolkit/releases).

**Opción 2. Con pip:**

```bash
pip install "git+https://github.com/osvaldo96-reyes/pdf-toolkit.git"
# con exportación a imágenes:
pip install "pdf-toolkit[imagenes] @ git+https://github.com/osvaldo96-reyes/pdf-toolkit.git"
```

### 🧪 Pruébalo en 30 segundos

```text
$ pdftool demo
✔ Archivos de ejemplo (ficticios) en ejemplos/

$ pdftool extraer ejemplos/oficios.pdf -p "OF/ADM/(\d+)"
oficios.pdf   p.1   1911
oficios.pdf   p.2   2034
oficios.pdf   p.3   2035
oficios.pdf   p.4   3120
oficios.pdf   p.5   4471

$ pdftool dividir ejemplos/oficios.pdf ejemplos/folios.csv -c folio
✔ 3 PDFs creados en divididos
⚠ 1 sin coincidencia: 9999

$ pdftool unir-pares ejemplos/caratulas ejemplos/acuses --patron-a "OFICIO_(\d+)_\d{4}"
=== Resumen ===
Unidos:     3
Sin pareja: 0
Saltados:   0 (ya existían)
```

### 💡 Detalles de diseño

- **Regex con grupo de captura**: `-p "Folio (\d+)"` guarda sólo el número; sin grupo guarda el texto completo. Con `--primera` los patrones funcionan como **respaldo** (útil cuando el OCR escribe `Núm.` o `Num.` según el escaneo).
- **Comparación exacta en `dividir`**: con `-p`, el folio `12` ya **no** coincide con `3125`. Ese era un bug real de los scripts originales.
- **Idempotente**: `unir-pares` salta lo que ya existe, así que se puede volver a correr sin duplicar trabajo.
- **Códigos de salida útiles para automatizar**: `buscar` devuelve `1` si no encuentra nada y `dividir` devuelve `2` si faltaron valores.
- **Uso como librería**: `from pdftoolkit import core; core.extraer(["scan.pdf"], [r"Folio (\d+)"])`.

### 🛠 Desarrollo

```bash
git clone https://github.com/osvaldo96-reyes/pdf-toolkit.git && cd pdf-toolkit
python -m venv .venv && .venv/Scripts/activate   # Linux/mac: source .venv/bin/activate
pip install -e ".[dev,imagenes]"
ruff check . && pytest
```

**CI/CD** (GitHub Actions):

- `ruff` y `pytest` en **Windows y Linux** con Python 3.10 y 3.12
- Compila `pdftool.exe` con PyInstaller y le hace un *smoke test*
- Al crear un tag `v*`, publica el `.exe` en Releases

Los tests generan sus propios PDFs, así que el repo no incluye ningún documento real.

<p align="center">
  <img src="https://capsule-render.vercel.app/api?type=waving&color=0:2F81F7,100:0D1117&height=100&section=footer" alt="" />
</p>
