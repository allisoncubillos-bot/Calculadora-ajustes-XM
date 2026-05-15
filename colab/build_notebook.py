"""
Genera Calculadora_Ajustes_ASIC.ipynb a partir de las celdas definidas abajo.

Uso:
    python build_notebook.py

Salida:
    Calculadora_Ajustes_ASIC.ipynb  (subir a Drive y abrir con Colab)
"""
from __future__ import annotations

import json
from pathlib import Path


# ---------------------------------------------------------------------------
# CELDA 1 — MD: Header e instrucciones
# ---------------------------------------------------------------------------
MD_INTRO = r"""# Calculadora de Ajustes ASIC / XM — BIA Energy (agente BIAC)

Lee los archivos de XM (**afac**, **trsm**, **tserv**) en sus versiones sucesivas (`TXF → TX3 → TX4 → TX5 …`), calcula los **deltas (ajustes)** entre versiones consecutivas y genera un **Google Sheets** con el resultado.

---

## Cómo usar (cada mes)

1. **Subí los archivos `.tx*` del mes** a la carpeta `Ajustes a procesar` de tu Drive. Para `2026-05` ya están listos: `afac02.txf / .tx3`, `trsm02.txf / .tx3`, `tserv02.txf / .tx3`, `afac10.tx3 / .tx4`, etc.
2. Anda a la **celda de configuración** y poné el período: `PERIODO = "2026-05"`
3. Menú **Entorno de ejecución → Ejecutar todas** (o `Ctrl+F9`).
4. La primera vez Colab te pide autorizar acceso a Drive y Sheets → **Aceptar**.
5. Al final del notebook aparece el link al Google Sheets generado.

## Qué hace el script

- Detecta automáticamente todos los pares de versiones (`txf → tx3`, `tx3 → tx4`, …) en la carpeta de entrada.
- Calcula 7 variables para BIAC: `MC`, `Restricciones Aliviadas`, `Rentas en Congestion`, `Ventas en Desviacion`, `CND`, `SIC`, `IVA`.
- El **Δ A CARGAR del mes** = suma de los deltas de todos los ajustes (con **fórmulas reales** en Sheets).
- Crea un Google Sheets con 3 hojas: **Resumen**, **Detalle**, **Fuentes**.
- **Mueve los archivos procesados** a `Procesados/AAAA-MM/` para que la carpeta de entrada quede limpia para el mes siguiente.

## Estructura de carpetas en Drive

```
ASIC Ajustes BIAC/        ← carpeta raíz (folder ID configurado abajo)
├── Ajustes a procesar/   ← pegás aquí los .tx* del mes
├── Calculadoras generadas/ ← se guardan los Google Sheets
└── Procesados/AAAA-MM/   ← se archivan los .tx* después de procesar
```

Si las subcarpetas no existen, el script las crea automáticamente la primera vez.
"""


# ---------------------------------------------------------------------------
# CELDA 2 — CODE: Setup (deps, auth, servicios)
# ---------------------------------------------------------------------------
CODE_SETUP = r"""# === SETUP — instalación, autenticación y servicios de Google ===

# unidecode no viene preinstalado en Colab; el resto sí (pandas, openpyxl, gspread, google-api-python-client)
!pip install -q unidecode

# Autenticación con tu cuenta de Google (acepta el popup la primera vez)
from google.colab import auth
auth.authenticate_user()

from google.auth import default
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload

CREDS, _ = default()
DRIVE = build("drive", "v3", credentials=CREDS, cache_discovery=False)

print("✓ Autenticado y servicios Drive listos.")
"""


# ---------------------------------------------------------------------------
# CELDA 3 — MD: Configuración mensual
# ---------------------------------------------------------------------------
MD_CONFIG = r"""## Configuración del mes — **editá solo esta celda**

- `PERIODO`: el mes que estás liquidando, formato `AAAA-MM`. Ej: `"2026-05"` para mayo 2026.
- `ROOT_FOLDER_ID`: ID de tu carpeta raíz en Drive (ya viene con la tuya).

> **Tip**: el ID está en la URL de la carpeta de Drive. Por ejemplo, en `https://drive.google.com/drive/folders/1_kwsGRj6gFVNTfsd-v4uYFJBYo_4Dkiq` el ID es `1_kwsGRj6gFVNTfsd-v4uYFJBYo_4Dkiq`.
"""


# ---------------------------------------------------------------------------
# CELDA 4 — CODE: Configuración (lo único que toca el usuario)
# ---------------------------------------------------------------------------
CODE_CONFIG = r'''# ═══════════════════════════════════════════════════════════════
#   CONFIGURACIÓN DEL MES — editar aquí
# ═══════════════════════════════════════════════════════════════

PERIODO = "2026-05"                                    # ← cambiar cada mes

ROOT_FOLDER_ID = "1_kwsGRj6gFVNTfsd-v4uYFJBYo_4Dkiq"   # carpeta raíz en Drive

# Nombres de subcarpetas (no las edites a menos que quieras renombrar)
SUB_ENTRADA = "Ajustes a procesar"
SUB_SALIDA = "Calculadoras generadas"
SUB_ARCHIVO = "Procesados"

# Agente y razón social
AGENTE = "BIAC"
RAZON_SOCIAL = "BIA Energy"
'''


# ---------------------------------------------------------------------------
# CELDA 5 — MD: Motor (constantes, parsers, calc, writer)
# ---------------------------------------------------------------------------
MD_MOTOR = r"""## Motor del proceso

> Las siguientes celdas son la lógica interna. **No necesitás editar nada**. Solo se ejecutan una vez y dejan las funciones disponibles.
"""


# ---------------------------------------------------------------------------
# CELDA 6 — CODE: Constantes + Modelos + Utils
# ---------------------------------------------------------------------------
CODE_CONSTANTES = r'''# === CONSTANTES, MODELOS Y UTILS ============================================
from __future__ import annotations

import io
import logging
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd
from unidecode import unidecode

logging.basicConfig(level=logging.INFO, format="%(levelname)s | %(message)s")
log = logging.getLogger("asic")

# --- Constantes de negocio ---
VARIABLES_OUTPUT = [
    "MC",
    "Restricciones Aliviadas",
    "Rentas en Congestion",
    "Ventas en Desviacion",
    "CND",
    "SIC",
    "IVA",
]

AFAC_COLUMNAS = {
    "Ventas en Desviacion": "VENTAS EN DESVIACION ($)",
    "Rentas en Congestion": "RENTAS DE CONGESTION ($)",
    "Restricciones Aliviadas": "RESTRICCIONES ALIVIADAS ($)",
}
TRSM_CODIGO_MC = "MC"
TSERV_CONCEPTOS = {"CND": "CND", "SIC": "SIC", "IVA": "SIC_IVA"}

ORDEN_VERSIONES = {
    "txf": 0, "tx3": 1, "tx4": 2, "tx5": 3, "tx6": 4, "tx7": 5, "tx8": 6, "tx9": 7,
}
MESES = {
    "01": "Enero", "02": "Febrero", "03": "Marzo", "04": "Abril",
    "05": "Mayo", "06": "Junio", "07": "Julio", "08": "Agosto",
    "09": "Septiembre", "10": "Octubre", "11": "Noviembre", "12": "Diciembre",
}

ENCODING = "ISO-8859-1"
SEP = ";"

VariableValues = Dict[str, float]


@dataclass
class AdjustmentPair:
    """Un par de versiones (nueva vs base) para un mes específico."""
    mes_label: str
    ajuste_num: int
    version_nueva: str
    version_base: str
    # Bytes en lugar de Path (todo está en Drive, no en disco)
    afac_nueva_bytes: Optional[bytes] = None
    afac_base_bytes: Optional[bytes] = None
    trsm_nueva_bytes: Optional[bytes] = None
    trsm_base_bytes: Optional[bytes] = None
    tserv_nueva_bytes: Optional[bytes] = None
    tserv_base_bytes: Optional[bytes] = None
    # Nombres para trazabilidad
    afac_nueva_name: str = ""
    afac_base_name: str = ""
    trsm_nueva_name: str = ""
    trsm_base_name: str = ""
    tserv_nueva_name: str = ""
    tserv_base_name: str = ""
    # Resultados
    values_nueva: VariableValues = field(default_factory=dict)
    values_base: VariableValues = field(default_factory=dict)
    deltas: VariableValues = field(default_factory=dict)

    @property
    def header_label(self) -> str:
        return (
            f"Ajs. #{self.ajuste_num} {self.mes_label} "
            f"({self.version_nueva.upper()} vs {self.version_base.upper()})"
        )


@dataclass
class MonthResult:
    mes_label: str
    ajustes: List[AdjustmentPair] = field(default_factory=list)
    total_delta: VariableValues = field(default_factory=dict)


# --- Utils ---
TIPOS_VALIDOS = ("afac", "trsm", "tserv")


def detectar_tipo(nombre: str) -> str:
    n = nombre.lower()
    for t in TIPOS_VALIDOS:
        if n.startswith(t):
            return t
    raise ValueError(f"Tipo no detectado en '{nombre}'")


def detectar_version(nombre: str) -> str:
    ext = nombre.rsplit(".", 1)[-1].lower()
    if ext not in ORDEN_VERSIONES:
        raise ValueError(f"Versión no reconocida '{ext}' en '{nombre}'")
    return ext


def detectar_mes(nombre: str) -> str:
    stem = nombre.rsplit(".", 1)[0].lower()
    m = re.search(r"(\d{2})$", stem)
    if not m:
        raise ValueError(f"No se pudo detectar mes en '{nombre}'")
    mes = m.group(1)
    if mes not in MESES:
        raise ValueError(f"Mes inválido '{mes}'")
    return mes


def normalizar_columna(texto: str) -> str:
    if texto is None:
        return ""
    t = unidecode(str(texto)).upper().strip()
    return re.sub(r"\s+", " ", t)


def parse_periodo(periodo: str) -> Tuple[str, str]:
    m = re.match(r"^(\d{4})[-_/]?(\d{2})$", periodo.strip())
    if not m:
        raise ValueError(f"Periodo inválido '{periodo}'. Usa AAAA-MM (ej. 2026-05)")
    year, month = m.group(1), m.group(2)
    if month not in MESES:
        raise ValueError(f"Mes inválido '{month}'")
    return year, month


print("✓ Constantes, modelos y utils cargados.")
'''


# ---------------------------------------------------------------------------
# CELDA 7 — CODE: Parsers
# ---------------------------------------------------------------------------
CODE_PARSERS = r'''# === PARSERS de archivos .tx* ===============================================

def _read_csv_bytes(data: bytes) -> pd.DataFrame:
    """Lee un .tx* desde bytes (Drive nos da bytes, no Path)."""
    return pd.read_csv(io.BytesIO(data), sep=SEP, encoding=ENCODING, dtype=str)


def parse_afac(data: bytes, nombre: str = "") -> Dict[str, float]:
    """afac: filtra primera col == AGENTE; extrae 3 columnas de pesos."""
    df = _read_csv_bytes(data)
    if df.empty:
        raise ValueError(f"Archivo afac vacío: {nombre}")

    cols_norm = {normalizar_columna(c): c for c in df.columns}
    mapping = {}
    for var, header_esp in AFAC_COLUMNAS.items():
        clave = normalizar_columna(header_esp)
        if clave not in cols_norm:
            raise KeyError(
                f"Columna '{header_esp}' no encontrada en {nombre}. "
                f"Disponibles: {sorted(cols_norm.values())}"
            )
        mapping[var] = cols_norm[clave]

    primera = df.columns[0]
    df[primera] = df[primera].astype(str).str.strip().str.upper()
    fila = df[df[primera] == AGENTE.upper()]

    resultado: Dict[str, float] = {}
    if fila.empty:
        log.warning("Agente %s no encontrado en %s — valores en 0", AGENTE, nombre)
        return {v: 0.0 for v in AFAC_COLUMNAS}

    f = fila.iloc[0]
    for var, col in mapping.items():
        crudo = f[col]
        try:
            resultado[var] = (
                float(str(crudo).replace(",", ".").strip())
                if crudo and str(crudo).strip() else 0.0
            )
        except ValueError:
            log.warning("Valor no numérico %s/%s='%s' → 0", nombre, col, crudo)
            resultado[var] = 0.0
    return resultado


def parse_trsm(data: bytes, nombre: str = "") -> Dict[str, float]:
    """trsm: filtra CODIGO == 'MC'."""
    df = _read_csv_bytes(data)
    cols_norm = {normalizar_columna(c): c for c in df.columns}
    col_codigo = cols_norm.get("CODIGO")
    col_valor = cols_norm.get("VALOR")
    if not (col_codigo and col_valor):
        raise KeyError(f"CODIGO/VALOR no encontradas en {nombre}")

    df[col_codigo] = df[col_codigo].astype(str).str.strip().str.upper()
    fila = df[df[col_codigo] == TRSM_CODIGO_MC]
    if fila.empty:
        raise ValueError(f"Código MC no encontrado en {nombre}")

    crudo = fila.iloc[0][col_valor]
    try:
        return {"MC": float(str(crudo).replace(",", ".").strip())}
    except ValueError as e:
        raise ValueError(f"MC no numérico en {nombre}: '{crudo}'") from e


def parse_tserv(data: bytes, nombre: str = "") -> Dict[str, float]:
    """tserv: filtra AGENTE==BIAC y extrae conceptos CND, SIC, SIC_IVA."""
    df = _read_csv_bytes(data)
    cols_norm = {normalizar_columna(c): c for c in df.columns}
    c_agente = cols_norm.get("AGENTE")
    c_concepto = cols_norm.get("CONCEPTO")
    c_valor = cols_norm.get("VALOR")
    if not all([c_agente, c_concepto, c_valor]):
        raise KeyError(f"AGENTE/CONCEPTO/VALOR no encontradas en {nombre}")

    df[c_agente] = df[c_agente].astype(str).str.strip().str.upper()
    df[c_concepto] = df[c_concepto].astype(str).str.strip().str.upper()
    sub = df[df[c_agente] == AGENTE.upper()]

    if sub.empty:
        log.warning("Agente %s no encontrado en %s — conceptos en 0", AGENTE, nombre)
        return {v: 0.0 for v in TSERV_CONCEPTOS}

    resultado = {}
    for var, concepto in TSERV_CONCEPTOS.items():
        filas = sub[sub[c_concepto] == concepto.upper()]
        total = 0.0
        for crudo in filas[c_valor]:
            try:
                total += float(str(crudo).replace(",", ".").strip()) if crudo and str(crudo).strip() else 0.0
            except ValueError:
                log.warning("Valor no numérico %s/%s='%s' → 0", nombre, concepto, crudo)
        resultado[var] = total
    return resultado


print("✓ Parsers (afac, trsm, tserv) listos.")
'''


# ---------------------------------------------------------------------------
# CELDA 8 — CODE: Calculator
# ---------------------------------------------------------------------------
CODE_CALC = r'''# === CALCULADORA de deltas ==================================================

def _merge_valores(*dicts: Dict[str, float]) -> Dict[str, float]:
    out = {}
    for d in dicts:
        out.update(d)
    for var in VARIABLES_OUTPUT:
        out.setdefault(var, 0.0)
    return out


def cargar_valores(pair: AdjustmentPair) -> AdjustmentPair:
    """Lee los 6 archivos y rellena values_nueva / values_base del pair."""
    pair.values_nueva = _merge_valores(
        parse_afac(pair.afac_nueva_bytes, pair.afac_nueva_name),
        parse_trsm(pair.trsm_nueva_bytes, pair.trsm_nueva_name),
        parse_tserv(pair.tserv_nueva_bytes, pair.tserv_nueva_name),
    )
    pair.values_base = _merge_valores(
        parse_afac(pair.afac_base_bytes, pair.afac_base_name),
        parse_trsm(pair.trsm_base_bytes, pair.trsm_base_name),
        parse_tserv(pair.tserv_base_bytes, pair.tserv_base_name),
    )
    return pair


def calcular_deltas(pair: AdjustmentPair) -> AdjustmentPair:
    """delta = nueva - base por variable."""
    pair.deltas = {
        v: pair.values_nueva.get(v, 0.0) - pair.values_base.get(v, 0.0)
        for v in VARIABLES_OUTPUT
    }
    log.info(
        "Ajs. #%s (%s vs %s) — deltas: %s",
        pair.ajuste_num, pair.version_nueva.upper(), pair.version_base.upper(),
        {k: round(v, 6) for k, v in pair.deltas.items()},
    )
    return pair


def consolidar(pairs: List[AdjustmentPair], mes_label: str) -> MonthResult:
    """Acumula los deltas de todos los ajustes."""
    result = MonthResult(mes_label=mes_label)
    total = {v: 0.0 for v in VARIABLES_OUTPUT}
    for p in pairs:
        for v in VARIABLES_OUTPUT:
            total[v] += p.deltas.get(v, 0.0)
        result.ajustes.append(p)
    result.total_delta = total
    return result


print("✓ Calculadora de deltas lista.")
'''


# ---------------------------------------------------------------------------
# CELDA 9 — CODE: Excel writer (idéntico al pro, en BytesIO)
# ---------------------------------------------------------------------------
CODE_WRITER = r'''# === GENERADOR de Excel con fórmulas y formato pro =========================
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FMT_MC = '_-* #,##0.000000_-;[Red]-* #,##0.000000_-;_-* "-"??????_-;_-@_-'
FMT_PESOS = '_-"$ "* #,##0_-;[Red]-"$ "* #,##0_-;_-"$ "* "-"_-;_-@_-'

NAVY = "1F3864"; NAVY_LIGHT = "2F5597"; BLUE_SOFT = "D9E1F2"
ORANGE_STRONG = "ED7D31"; ORANGE_SOFT = "FCE4D6"
YELLOW_SOFT = "FFF2CC"; GREEN_SOFT = "E2EFDA"; RED_SOFT = "FCE4E4"
GRAY_BORDER = "BFBFBF"; WHITE = "FFFFFF"

WHITE_BOLD = Font(name="Calibri", color=WHITE, bold=True, size=11)
WHITE_BIG = Font(name="Calibri", color=WHITE, bold=True, size=14)
BOLD = Font(name="Calibri", bold=True, size=11)
BIG_BOLD = Font(name="Calibri", bold=True, size=12)
TITLE_FONT = Font(name="Calibri", bold=True, size=20, color=NAVY)
SUBTITLE_FONT = Font(name="Calibri", bold=True, size=11, color=NAVY_LIGHT)
MUTED = Font(name="Calibri", italic=True, color="595959", size=10)

FILL_HEADER = PatternFill("solid", fgColor=NAVY)
FILL_SUBHEADER = PatternFill("solid", fgColor=NAVY_LIGHT)
FILL_ORANGE = PatternFill("solid", fgColor=ORANGE_STRONG)
FILL_ORANGE_SOFT = PatternFill("solid", fgColor=ORANGE_SOFT)
FILL_BLUE_SOFT = PatternFill("solid", fgColor=BLUE_SOFT)
FILL_YELLOW = PatternFill("solid", fgColor=YELLOW_SOFT)

THIN = Side(border_style="thin", color=GRAY_BORDER)
MEDIUM = Side(border_style="medium", color=NAVY)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BORDER_BOLD = Border(left=MEDIUM, right=MEDIUM, top=MEDIUM, bottom=MEDIUM)

CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", indent=1)
RIGHT = Alignment(horizontal="right", vertical="center")


def _fmt(var: str) -> str:
    return FMT_MC if var == "MC" else FMT_PESOS


def _build_resumen(ws, result, contexto, formula_refs):
    ws.sheet_view.showGridLines = False
    ws.merge_cells("B2:H3")
    c = ws["B2"]
    c.value = "CALCULADORA DE AJUSTES ASIC / XM"
    c.font = TITLE_FONT
    c.alignment = Alignment(horizontal="left", vertical="center")

    ws.merge_cells("B4:H4")
    sub = ws["B4"]
    sub.value = f"{contexto.get('razon_social', 'BIA Energy')}  ·  Agente {contexto.get('agente', 'BIAC')}  ·  Periodo {contexto.get('periodo', '')}"
    sub.font = SUBTITLE_FONT
    sub.alignment = Alignment(horizontal="left", vertical="center")

    meta = [
        ("Periodo de liquidacion", contexto.get("periodo", "")),
        ("Carpeta de insumos", contexto.get("carpeta_origen", "")),
        ("Fecha de generacion", contexto.get("fecha_generacion", "")),
        ("Numero de ajustes", str(len(result.ajustes))),
    ]
    for i, (lbl, val) in enumerate(meta):
        r = 6 + i
        c = ws.cell(row=r, column=2, value=lbl)
        c.font = BOLD; c.fill = FILL_BLUE_SOFT; c.border = BORDER; c.alignment = LEFT
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
        cv = ws.cell(row=r, column=3, value=val)
        cv.alignment = LEFT; cv.border = BORDER
        for col in (4, 5):
            ws.cell(row=r, column=col).border = BORDER

    row = 6 + len(meta) + 1
    ws.cell(row=row, column=2, value="Ajustes incluidos").font = BOLD
    row += 1
    for j, h in enumerate(["#", "Mes del ajuste", "Version nueva", "Version base"], start=2):
        c = ws.cell(row=row, column=j, value=h)
        c.fill = FILL_HEADER; c.font = WHITE_BOLD; c.alignment = CENTER; c.border = BORDER
    row += 1
    for pair in result.ajustes:
        for j, val in enumerate(
            [pair.ajuste_num, pair.mes_label, pair.version_nueva.upper(), pair.version_base.upper()],
            start=2,
        ):
            c = ws.cell(row=row, column=j, value=val)
            c.alignment = CENTER; c.border = BORDER
        row += 1

    row += 2
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=4)
    t = ws.cell(row=row, column=2, value="Δ A CARGAR del mes")
    t.font = Font(name="Calibri", bold=True, size=14, color=WHITE)
    t.fill = FILL_ORANGE; t.alignment = CENTER; t.border = BORDER_BOLD
    for col in (3, 4):
        ws.cell(row=row, column=col).fill = FILL_ORANGE
        ws.cell(row=row, column=col).border = BORDER_BOLD
    ws.row_dimensions[row].height = 26
    row += 1

    for j, h in enumerate(["Variable", "Δ A CARGAR", "Unidad"], start=2):
        c = ws.cell(row=row, column=j, value=h)
        c.fill = FILL_HEADER; c.font = WHITE_BOLD; c.alignment = CENTER; c.border = BORDER
    row += 1

    unidades = {
        "MC": "COP/kWh",
        "Restricciones Aliviadas": "$ COP",
        "Rentas en Congestion": "$ COP",
        "Ventas en Desviacion": "$ COP",
        "CND": "$ COP", "SIC": "$ COP", "IVA": "$ COP",
    }
    for var in VARIABLES_OUTPUT:
        c = ws.cell(row=row, column=2, value=var)
        c.font = BOLD; c.border = BORDER; c.alignment = LEFT
        ref = formula_refs[var]
        cv = ws.cell(row=row, column=3, value=f"={ref}")
        cv.number_format = _fmt(var); cv.font = BIG_BOLD
        cv.fill = FILL_ORANGE_SOFT; cv.alignment = RIGHT; cv.border = BORDER
        cu = ws.cell(row=row, column=4, value=unidades[var])
        cu.alignment = CENTER; cu.border = BORDER; cu.font = MUTED
        row += 1

    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 22
    ws.column_dimensions["D"].width = 18
    for c in "EFGH":
        ws.column_dimensions[c].width = 14 if c in "EF" else 4


def _build_detalle(ws, result):
    ws.sheet_view.showGridLines = False
    last_col = 3 + len(result.ajustes) * 4
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    t = ws.cell(row=1, column=1, value=f"Detalle de Ajustes — {result.mes_label}")
    t.font = TITLE_FONT; t.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
    sub = ws.cell(row=2, column=1, value="Δ A CARGAR = suma de los delta de cada ajuste  ·  Verde: +  ·  Rojo: −")
    sub.font = MUTED

    c = ws.cell(row=3, column=1, value="Variable")
    c.fill = FILL_HEADER; c.font = WHITE_BOLD; c.alignment = CENTER; c.border = BORDER
    ws.merge_cells(start_row=3, start_column=1, end_row=4, end_column=1)
    ws.cell(row=4, column=1).border = BORDER

    c = ws.cell(row=3, column=2, value="Δ A CARGAR del mes")
    c.fill = FILL_ORANGE; c.font = WHITE_BIG; c.alignment = CENTER; c.border = BORDER_BOLD
    ws.merge_cells(start_row=3, start_column=2, end_row=4, end_column=2)
    ws.cell(row=4, column=2).border = BORDER_BOLD

    ws.column_dimensions["C"].width = 2

    col = 4
    for pair in result.ajustes:
        ws.merge_cells(start_row=3, start_column=col, end_row=3, end_column=col + 2)
        h = ws.cell(row=3, column=col, value=pair.header_label)
        h.fill = FILL_HEADER; h.font = WHITE_BOLD; h.alignment = CENTER; h.border = BORDER
        for o in range(3):
            ws.cell(row=3, column=col + o).border = BORDER
        for o, lbl in enumerate([pair.version_nueva.lower(), pair.version_base.lower(), "ajuste mes"]):
            c2 = ws.cell(row=4, column=col + o, value=lbl)
            c2.fill = FILL_SUBHEADER; c2.font = WHITE_BOLD
            c2.alignment = CENTER; c2.border = BORDER
        col += 4

    formula_refs = {}
    for i, var in enumerate(VARIABLES_OUTPUT):
        row = 5 + i
        fmt = _fmt(var)
        cA = ws.cell(row=row, column=1, value=var)
        cA.font = BOLD; cA.alignment = LEFT; cA.border = BORDER

        delta_cells = []
        col = 4
        for pair in result.ajustes:
            v_n = pair.values_nueva.get(var, 0.0)
            v_b = pair.values_base.get(var, 0.0)
            L_n = get_column_letter(col)
            L_b = get_column_letter(col + 1)
            L_d = get_column_letter(col + 2)

            cn = ws.cell(row=row, column=col, value=v_n)
            cn.fill = FILL_YELLOW; cn.number_format = fmt; cn.alignment = RIGHT; cn.border = BORDER
            cb = ws.cell(row=row, column=col + 1, value=v_b)
            cb.fill = FILL_YELLOW; cb.number_format = fmt; cb.alignment = RIGHT; cb.border = BORDER

            cd = ws.cell(row=row, column=col + 2, value=f"={L_n}{row}-{L_b}{row}")
            cd.number_format = fmt; cd.alignment = RIGHT; cd.font = BOLD; cd.border = BORDER

            delta_cells.append(f"{L_d}{row}")
            col += 4

        formula = "=" + "+".join(delta_cells) if delta_cells else "=0"
        cB = ws.cell(row=row, column=2, value=formula)
        cB.fill = FILL_ORANGE_SOFT; cB.font = BIG_BOLD; cB.number_format = fmt
        cB.alignment = RIGHT; cB.border = BORDER_BOLD
        formula_refs[var] = f"Detalle!$B${row}"

    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 22
    col = 4
    for _ in result.ajustes:
        for o in range(3):
            ws.column_dimensions[get_column_letter(col + o)].width = 16
        ws.column_dimensions[get_column_letter(col + 3)].width = 2
        col += 4
    ws.row_dimensions[3].height = 32; ws.row_dimensions[4].height = 20
    for i in range(len(VARIABLES_OUTPUT)):
        ws.row_dimensions[5 + i].height = 22
    ws.freeze_panes = "D5"

    delta_letters = []
    col = 4
    for _ in result.ajustes:
        delta_letters.append(get_column_letter(col + 2))
        col += 4
    rs, re = 5, 5 + len(VARIABLES_OUTPUT) - 1
    rangos = [f"B{rs}:B{re}"] + [f"{L}{rs}:{L}{re}" for L in delta_letters]
    for rng in rangos:
        ws.conditional_formatting.add(
            rng,
            CellIsRule(operator="lessThan", formula=["0"],
                       fill=PatternFill("solid", fgColor=RED_SOFT),
                       font=Font(color="9C0006", bold=True)),
        )
        ws.conditional_formatting.add(
            rng,
            CellIsRule(operator="greaterThan", formula=["0"],
                       fill=PatternFill("solid", fgColor=GREEN_SOFT),
                       font=Font(color="006100", bold=True)),
        )
    return formula_refs


def _build_fuentes(ws, result, agente):
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:I1")
    t = ws["A1"]
    t.value = f"Trazabilidad de Fuentes — {result.mes_label}"
    t.font = TITLE_FONT; t.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 28

    headers = ["Ajuste", "Mes", "Variable", "Valor TX_nueva", "Valor TX_base",
               "Δ", "Archivo nueva", "Archivo base", "Filtro aplicado"]
    for j, h in enumerate(headers, start=1):
        c = ws.cell(row=3, column=j, value=h)
        c.fill = FILL_HEADER; c.font = WHITE_BOLD; c.alignment = CENTER; c.border = BORDER
    ws.row_dimensions[3].height = 28

    afac_filtro = f"col1 == '{agente}'"
    trsm_filtro = f"CODIGO == '{TRSM_CODIGO_MC}'"
    tserv_filtro = f"AGENTE == '{agente}' y CONCEPTO == '{{}}'"

    fuentes_map = {
        "MC": ("trsm", trsm_filtro),
        "Restricciones Aliviadas": ("afac", afac_filtro + f" / col {AFAC_COLUMNAS['Restricciones Aliviadas']}"),
        "Rentas en Congestion": ("afac", afac_filtro + f" / col {AFAC_COLUMNAS['Rentas en Congestion']}"),
        "Ventas en Desviacion": ("afac", afac_filtro + f" / col {AFAC_COLUMNAS['Ventas en Desviacion']}"),
        "CND": ("tserv", tserv_filtro.format(TSERV_CONCEPTOS["CND"])),
        "SIC": ("tserv", tserv_filtro.format(TSERV_CONCEPTOS["SIC"])),
        "IVA": ("tserv", tserv_filtro.format(TSERV_CONCEPTOS["IVA"])),
    }

    row = 4
    for pair in result.ajustes:
        names_map = {
            "afac": (pair.afac_nueva_name, pair.afac_base_name),
            "trsm": (pair.trsm_nueva_name, pair.trsm_base_name),
            "tserv": (pair.tserv_nueva_name, pair.tserv_base_name),
        }
        for var in VARIABLES_OUTPUT:
            tipo, filtro = fuentes_map[var]
            n_name, b_name = names_map.get(tipo, ("", ""))
            fmt = _fmt(var)
            ws.cell(row=row, column=1, value=f"Ajs. #{pair.ajuste_num}").alignment = CENTER
            ws.cell(row=row, column=2, value=pair.mes_label).alignment = CENTER
            ws.cell(row=row, column=3, value=var).font = BOLD
            cN = ws.cell(row=row, column=4, value=pair.values_nueva.get(var, 0.0))
            cN.number_format = fmt
            cB_ = ws.cell(row=row, column=5, value=pair.values_base.get(var, 0.0))
            cB_.number_format = fmt
            cD = ws.cell(row=row, column=6, value=f"=D{row}-E{row}")
            cD.number_format = fmt; cD.font = BOLD
            ws.cell(row=row, column=7, value=n_name)
            ws.cell(row=row, column=8, value=b_name)
            ws.cell(row=row, column=9, value=filtro).font = MUTED
            for col in range(1, 10):
                ws.cell(row=row, column=col).border = BORDER
            row += 1

    ws.auto_filter.ref = f"A3:I{row-1}"
    ws.freeze_panes = "A4"
    for i, w in enumerate([10, 16, 24, 18, 18, 18, 28, 28, 55], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def build_xlsx_bytes(result: MonthResult, contexto: dict) -> bytes:
    """Genera el .xlsx en memoria y retorna los bytes (para subir a Drive)."""
    wb = Workbook()
    ws_detalle = wb.active
    ws_detalle.title = "Detalle"
    formula_refs = _build_detalle(ws_detalle, result)

    ws_resumen = wb.create_sheet("Resumen", 0)
    _build_resumen(ws_resumen, result, contexto, formula_refs)

    ws_fuentes = wb.create_sheet("Fuentes")
    _build_fuentes(ws_fuentes, result, contexto.get("agente", "BIAC"))

    wb.active = 0
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


print("✓ Excel writer (con fórmulas y formato pro) listo.")
'''


# ---------------------------------------------------------------------------
# CELDA 10 — MD: Helpers de Drive
# ---------------------------------------------------------------------------
MD_DRIVE = r"""## Helpers de Google Drive

Funciones para: encontrar/crear subcarpetas, listar archivos, descargar bytes, subir el .xlsx convirtiéndolo a Google Sheets, y mover archivos a `Procesados/`.
"""


# ---------------------------------------------------------------------------
# CELDA 11 — CODE: Drive helpers
# ---------------------------------------------------------------------------
CODE_DRIVE = r'''# === HELPERS de Google Drive ================================================

MIME_FOLDER = "application/vnd.google-apps.folder"
MIME_SHEET = "application/vnd.google-apps.spreadsheet"
MIME_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def drive_find_folder(parent_id: str, name: str) -> Optional[str]:
    """Busca una subcarpeta por nombre dentro de parent_id. Devuelve su ID o None."""
    safe_name = name.replace("'", "\\'")
    query = (
        f"'{parent_id}' in parents and name = '{safe_name}' "
        f"and mimeType = '{MIME_FOLDER}' and trashed = false"
    )
    resp = DRIVE.files().list(q=query, fields="files(id, name)", pageSize=10).execute()
    files = resp.get("files", [])
    return files[0]["id"] if files else None


def drive_get_or_create_folder(parent_id: str, name: str) -> str:
    """Devuelve el ID de la subcarpeta; la crea si no existe."""
    existing = drive_find_folder(parent_id, name)
    if existing:
        return existing
    meta = {"name": name, "mimeType": MIME_FOLDER, "parents": [parent_id]}
    folder = DRIVE.files().create(body=meta, fields="id").execute()
    log.info("Carpeta creada en Drive: %s/%s", parent_id, name)
    return folder["id"]


def drive_list_files(folder_id: str, exclude_folders: bool = True) -> List[dict]:
    """Lista todos los archivos en una carpeta de Drive (paginado)."""
    files = []
    page_token = None
    while True:
        q = f"'{folder_id}' in parents and trashed = false"
        if exclude_folders:
            q += f" and mimeType != '{MIME_FOLDER}'"
        resp = DRIVE.files().list(
            q=q,
            fields="nextPageToken, files(id, name, mimeType, size)",
            pageSize=100,
            pageToken=page_token,
        ).execute()
        files.extend(resp.get("files", []))
        page_token = resp.get("nextPageToken")
        if not page_token:
            break
    return files


def drive_download_bytes(file_id: str) -> bytes:
    """Descarga el contenido de un archivo de Drive como bytes."""
    req = DRIVE.files().get_media(fileId=file_id)
    buf = io.BytesIO()
    downloader = MediaIoBaseDownload(buf, req)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    return buf.getvalue()


def drive_upload_xlsx_as_sheet(parent_id: str, name: str, xlsx_bytes: bytes) -> dict:
    """
    Sube el .xlsx a Drive convirtiéndolo automáticamente a Google Sheets nativo.
    Devuelve {id, name, webViewLink}.
    """
    media = MediaIoBaseUpload(
        io.BytesIO(xlsx_bytes),
        mimetype=MIME_XLSX,
        resumable=False,
    )
    metadata = {
        "name": name,
        "parents": [parent_id],
        "mimeType": MIME_SHEET,  # ← esto dispara la conversión
    }
    return DRIVE.files().create(
        body=metadata,
        media_body=media,
        fields="id, name, webViewLink",
    ).execute()


def drive_move_file(file_id: str, new_parent_id: str) -> None:
    """Mueve un archivo de Drive a otra carpeta."""
    # Obtener parents actuales
    f = DRIVE.files().get(fileId=file_id, fields="parents").execute()
    prev_parents = ",".join(f.get("parents", []))
    DRIVE.files().update(
        fileId=file_id,
        addParents=new_parent_id,
        removeParents=prev_parents,
        fields="id, parents",
    ).execute()


print("✓ Helpers de Drive listos.")
'''


# ---------------------------------------------------------------------------
# CELDA 12 — MD: Orquestador
# ---------------------------------------------------------------------------
MD_RUN = r"""## Ejecutar

La siguiente celda hace todo el trabajo:

1. Crea (si faltan) las subcarpetas `Ajustes a procesar`, `Calculadoras generadas`, `Procesados/AAAA-MM/`.
2. Descarga todos los `.tx*` de `Ajustes a procesar`.
3. Los agrupa por mes y los ordena por versión.
4. Construye los pares de ajustes consecutivos.
5. Calcula los deltas.
6. Genera el Google Sheets con formato profesional y fórmulas reales.
7. **Mueve** los archivos procesados a `Procesados/AAAA-MM/` para dejar limpia la carpeta de entrada.
8. Imprime el link al Sheets generado.
"""


# ---------------------------------------------------------------------------
# CELDA 13 — CODE: orquestador
# ---------------------------------------------------------------------------
CODE_RUN = r'''# === EJECUCIÓN ==============================================================
from datetime import datetime

def ejecuta_calculadora(periodo: str, root_folder_id: str) -> dict:
    """Pipeline completo. Devuelve dict con info del Sheets generado."""
    year, month = parse_periodo(periodo)
    mes_label_periodo = f"{MESES[month]}/{year}"
    periodo_mes_int = int(month)

    # 1. Resolver subcarpetas
    log.info("Resolviendo subcarpetas en Drive…")
    id_entrada = drive_get_or_create_folder(root_folder_id, SUB_ENTRADA)
    id_salida = drive_get_or_create_folder(root_folder_id, SUB_SALIDA)
    id_procesados_root = drive_get_or_create_folder(root_folder_id, SUB_ARCHIVO)
    id_procesados_mes = drive_get_or_create_folder(id_procesados_root, periodo)

    # 2. Listar archivos en "Ajustes a procesar"
    archivos = drive_list_files(id_entrada)
    if not archivos:
        raise RuntimeError(
            f"No hay archivos en 'Ajustes a procesar'. Sube los .tx* de {periodo} y reintentá."
        )
    log.info("Encontrados %d archivos en 'Ajustes a procesar'", len(archivos))

    # 3. Clasificar por (mes, tipo, version)
    inventario = {}  # mes -> tipo -> list of (version, file_dict)
    for f in archivos:
        try:
            tipo = detectar_tipo(f["name"])
            mes = detectar_mes(f["name"])
            ver = detectar_version(f["name"])
        except ValueError as e:
            log.warning("Saltando %s: %s", f["name"], e)
            continue
        inventario.setdefault(mes, {}).setdefault(tipo, []).append((ver, f))

    # Ordenar por versión
    for mes_dict in inventario.values():
        for tipo, lst in mes_dict.items():
            lst.sort(key=lambda x: ORDEN_VERSIONES[x[0]])

    # 4. Construir pares (nueva, base) por cada mes presente
    pairs: List[AdjustmentPair] = []
    ajuste_seq = 1
    files_a_mover = []  # acumulamos IDs para mover al final

    for mes_codigo in sorted(inventario):
        contenido = inventario[mes_codigo]
        for tipo in ("afac", "trsm", "tserv"):
            if tipo not in contenido or len(contenido[tipo]) < 2:
                raise RuntimeError(
                    f"En 'Ajustes a procesar', mes {mes_codigo} ({MESES[mes_codigo]}): "
                    f"faltan archivos de tipo '{tipo}' o solo hay una versión."
                )

        afac_list = contenido["afac"]
        trsm_list = contenido["trsm"]
        tserv_list = contenido["tserv"]
        n = min(len(afac_list), len(trsm_list), len(tserv_list))

        # Año real del ajuste: si el mes del archivo > mes del periodo, es del año anterior
        anio = int(year) - 1 if int(mes_codigo) > periodo_mes_int else int(year)
        mes_label = f"{MESES[mes_codigo]}/{anio}"

        for i in range(1, n):
            base_v, base_files = afac_list[i-1][0], (afac_list[i-1][1], trsm_list[i-1][1], tserv_list[i-1][1])
            new_v, new_files = afac_list[i][0], (afac_list[i][1], trsm_list[i][1], tserv_list[i][1])

            # Descargar los 6 archivos
            log.info("Descargando archivos para Ajs. #%d (%s, %s vs %s)…",
                     ajuste_seq, mes_label, new_v.upper(), base_v.upper())
            afac_n_b = drive_download_bytes(new_files[0]["id"])
            afac_b_b = drive_download_bytes(base_files[0]["id"])
            trsm_n_b = drive_download_bytes(new_files[1]["id"])
            trsm_b_b = drive_download_bytes(base_files[1]["id"])
            tserv_n_b = drive_download_bytes(new_files[2]["id"])
            tserv_b_b = drive_download_bytes(base_files[2]["id"])

            pair = AdjustmentPair(
                mes_label=mes_label,
                ajuste_num=ajuste_seq,
                version_nueva=new_v, version_base=base_v,
                afac_nueva_bytes=afac_n_b, afac_base_bytes=afac_b_b,
                trsm_nueva_bytes=trsm_n_b, trsm_base_bytes=trsm_b_b,
                tserv_nueva_bytes=tserv_n_b, tserv_base_bytes=tserv_b_b,
                afac_nueva_name=new_files[0]["name"], afac_base_name=base_files[0]["name"],
                trsm_nueva_name=new_files[1]["name"], trsm_base_name=base_files[1]["name"],
                tserv_nueva_name=new_files[2]["name"], tserv_base_name=base_files[2]["name"],
            )
            cargar_valores(pair)
            calcular_deltas(pair)
            pairs.append(pair)
            ajuste_seq += 1

        # Marcar todos los archivos del mes para mover (no solo los del par)
        for tipo_list in (afac_list, trsm_list, tserv_list):
            for _, fdict in tipo_list:
                files_a_mover.append(fdict["id"])

    # 5. Consolidar
    resultado = consolidar(pairs, mes_label_periodo)

    # 6. Generar Excel (en memoria) y subirlo como Google Sheets
    contexto = {
        "periodo": f"{MESES[month]} {year}",
        "periodo_corto": periodo,
        "agente": AGENTE,
        "razon_social": RAZON_SOCIAL,
        "carpeta_origen": f"Drive: {SUB_ENTRADA}/",
        "fecha_generacion": datetime.now().strftime("%Y-%m-%d %H:%M"),
    }
    log.info("Generando Excel en memoria…")
    xlsx_bytes = build_xlsx_bytes(resultado, contexto)

    nombre_sheet = f"Calculadora Ajustes {periodo} - {MESES[month]} {year}"
    log.info("Subiendo a Drive como Google Sheets…")
    sheet = drive_upload_xlsx_as_sheet(id_salida, nombre_sheet, xlsx_bytes)

    # 7. Mover archivos procesados (los movemos al final para no romper si falla algo antes)
    log.info("Moviendo %d archivos a Procesados/%s/…", len(files_a_mover), periodo)
    for fid in set(files_a_mover):
        drive_move_file(fid, id_procesados_mes)

    return {
        "sheet_id": sheet["id"],
        "sheet_name": sheet["name"],
        "sheet_url": sheet["webViewLink"],
        "ajustes": len(pairs),
        "total_delta": resultado.total_delta,
    }


# --- correr ---
resultado = ejecuta_calculadora(PERIODO, ROOT_FOLDER_ID)

print("\n" + "═" * 72)
print(f"  ✓ Listo: {resultado['sheet_name']}")
print(f"  Ajustes procesados: {resultado['ajustes']}")
print(f"  Archivos movidos a: Procesados/{PERIODO}/")
print("═" * 72)
print(f"\n  🔗 Abrir Google Sheets:\n  {resultado['sheet_url']}\n")
print("  Delta A CARGAR del mes:")
for var, v in resultado["total_delta"].items():
    if var == "MC":
        print(f"    {var:30s}  {v:+,.6f}")
    else:
        print(f"    {var:30s}  {v:+,.0f}")
'''


# ===========================================================================
#  Construcción del notebook
# ===========================================================================

def md(source: str) -> dict:
    return {
        "cell_type": "markdown",
        "metadata": {},
        "source": source.splitlines(keepends=True),
    }


def code(source: str) -> dict:
    return {
        "cell_type": "code",
        "metadata": {},
        "execution_count": None,
        "outputs": [],
        "source": source.splitlines(keepends=True),
    }


CELLS = [
    md(MD_INTRO),
    code(CODE_SETUP),
    md(MD_CONFIG),
    code(CODE_CONFIG),
    md(MD_MOTOR),
    code(CODE_CONSTANTES),
    code(CODE_PARSERS),
    code(CODE_CALC),
    code(CODE_WRITER),
    md(MD_DRIVE),
    code(CODE_DRIVE),
    md(MD_RUN),
    code(CODE_RUN),
]

NOTEBOOK = {
    "cells": CELLS,
    "metadata": {
        "colab": {
            "name": "Calculadora_Ajustes_ASIC.ipynb",
            "private_outputs": True,
            "provenance": [],
            "toc_visible": True,
        },
        "kernelspec": {
            "display_name": "Python 3",
            "name": "python3",
        },
        "language_info": {
            "name": "python",
        },
    },
    "nbformat": 4,
    "nbformat_minor": 5,
}


def main() -> None:
    out = Path(__file__).resolve().parent / "Calculadora_Ajustes_ASIC.ipynb"
    out.write_text(json.dumps(NOTEBOOK, indent=1, ensure_ascii=False), encoding="utf-8")
    print(f"Notebook generado: {out}")


if __name__ == "__main__":
    main()
