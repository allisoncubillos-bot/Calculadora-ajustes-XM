"""Parser para archivos tserv{MM}.tx* — Transacciones de servicios."""
from __future__ import annotations

import logging
from pathlib import Path
from typing import Dict

import pandas as pd

from config import AGENTE, ENCODING, SEPARADOR, TSERV_CONCEPTOS
from utils import normalizar_columna

logger = logging.getLogger(__name__)


def parse_tserv(path: Path) -> Dict[str, float]:
    """
    Lee un archivo tserv y retorna los valores de los conceptos CND, SIC, IVA para BIAC.

    Si un concepto no existe para BIAC, el valor es 0.
    """
    path = Path(path)
    logger.debug("Leyendo tserv: %s", path)
    df = pd.read_csv(path, sep=SEPARADOR, encoding=ENCODING, dtype=str)

    cols_norm = {normalizar_columna(c): c for c in df.columns}
    col_agente = cols_norm.get("AGENTE")
    col_concepto = cols_norm.get("CONCEPTO")
    col_valor = cols_norm.get("VALOR")
    if not all([col_agente, col_concepto, col_valor]):
        raise KeyError(
            f"Columnas AGENTE/CONCEPTO/VALOR no encontradas en {path.name}. "
            f"Disponibles: {list(df.columns)}"
        )

    df[col_agente] = df[col_agente].astype(str).str.strip().str.upper()
    df[col_concepto] = df[col_concepto].astype(str).str.strip().str.upper()
    sub = df[df[col_agente] == AGENTE.upper()]

    resultado: Dict[str, float] = {}
    if sub.empty:
        logger.warning("Agente %s no encontrado en %s — todos los conceptos en 0", AGENTE, path.name)
        for var in TSERV_CONCEPTOS:
            resultado[var] = 0.0
        return resultado

    for var, concepto in TSERV_CONCEPTOS.items():
        filas = sub[sub[col_concepto] == concepto.upper()]
        if filas.empty:
            resultado[var] = 0.0
            continue
        total = 0.0
        for crudo in filas[col_valor]:
            try:
                total += float(str(crudo).replace(",", ".").strip()) if crudo and str(crudo).strip() else 0.0
            except ValueError:
                logger.warning(
                    "Valor no numerico en %s/%s='%s' — se interpreta como 0",
                    path.name, concepto, crudo,
                )
        resultado[var] = total

    return resultado
