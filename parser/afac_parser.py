"""Parser para archivos afac{MM}.tx* — Facturacion de energia por agente."""
from __future__ import annotations

import logging
from pathlib import Path
from typing import Dict

import pandas as pd

from config import AFAC_COLUMNAS, AGENTE, ENCODING, SEPARADOR
from utils import normalizar_columna

logger = logging.getLogger(__name__)


def _resolver_columnas(df: pd.DataFrame, path: Path) -> Dict[str, str]:
    """Mapea cada variable de salida al nombre real de columna en el DataFrame."""
    cols_norm = {normalizar_columna(c): c for c in df.columns}
    mapping: Dict[str, str] = {}
    faltantes = []
    for var, header_esperado in AFAC_COLUMNAS.items():
        clave = normalizar_columna(header_esperado)
        if clave in cols_norm:
            mapping[var] = cols_norm[clave]
        else:
            faltantes.append((var, header_esperado))
    if faltantes:
        disponibles = sorted(cols_norm.values())
        msg = (
            f"Columnas no encontradas en {path.name}: "
            f"{[h for _, h in faltantes]}. Columnas disponibles: {disponibles}"
        )
        raise KeyError(msg)
    return mapping


def parse_afac(path: Path) -> Dict[str, float]:
    """
    Lee un archivo afac y retorna los valores de BIAC.

    Devuelve un dict con claves: 'Ventas en Desviacion', 'Rentas en Congestion',
    'Restricciones Aliviadas'. Si BIAC no esta presente, devuelve 0 con warning.
    """
    path = Path(path)
    logger.debug("Leyendo afac: %s", path)
    df = pd.read_csv(path, sep=SEPARADOR, encoding=ENCODING, dtype=str)

    if df.empty:
        raise ValueError(f"Archivo afac vacio: {path}")

    mapping = _resolver_columnas(df, path)
    primera_col = df.columns[0]
    df[primera_col] = df[primera_col].astype(str).str.strip().str.upper()
    fila = df[df[primera_col] == AGENTE.upper()]

    resultado: Dict[str, float] = {}
    if fila.empty:
        logger.warning("Agente %s no encontrado en %s — valores en 0", AGENTE, path.name)
        for var in AFAC_COLUMNAS:
            resultado[var] = 0.0
        return resultado

    fila = fila.iloc[0]
    for var, col_real in mapping.items():
        crudo = fila[col_real]
        try:
            valor = float(str(crudo).replace(",", ".").strip()) if crudo and str(crudo).strip() else 0.0
        except ValueError:
            logger.warning(
                "Valor no numerico en %s/%s='%s' — se interpreta como 0",
                path.name, col_real, crudo,
            )
            valor = 0.0
        resultado[var] = valor

    return resultado
