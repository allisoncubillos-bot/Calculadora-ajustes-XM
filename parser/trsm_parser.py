"""Parser para archivos trsm{MM}.tx* — Tasas y tarifas."""
from __future__ import annotations

import logging
from pathlib import Path
from typing import Dict

import pandas as pd

from config import ENCODING, SEPARADOR, TRSM_CODIGO_MC
from utils import normalizar_columna

logger = logging.getLogger(__name__)


def parse_trsm(path: Path) -> Dict[str, float]:
    """
    Lee un archivo trsm y retorna el valor de MC.

    Devuelve { 'MC': float }. Si MC no esta presente, lanza ValueError.
    """
    path = Path(path)
    logger.debug("Leyendo trsm: %s", path)
    df = pd.read_csv(path, sep=SEPARADOR, encoding=ENCODING, dtype=str)

    cols_norm = {normalizar_columna(c): c for c in df.columns}
    col_codigo = cols_norm.get("CODIGO")
    col_valor = cols_norm.get("VALOR")
    if col_codigo is None or col_valor is None:
        raise KeyError(
            f"Columnas CODIGO/VALOR no encontradas en {path.name}. "
            f"Disponibles: {list(df.columns)}"
        )

    df[col_codigo] = df[col_codigo].astype(str).str.strip().str.upper()
    fila = df[df[col_codigo] == TRSM_CODIGO_MC.upper()]
    if fila.empty:
        raise ValueError(f"Codigo MC no encontrado en {path.name}")

    crudo = fila.iloc[0][col_valor]
    try:
        valor = float(str(crudo).replace(",", ".").strip())
    except ValueError as e:
        raise ValueError(f"Valor MC no numerico en {path.name}: '{crudo}'") from e

    return {"MC": valor}
