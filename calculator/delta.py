"""Calculadora de deltas entre versiones de un ajuste."""
from __future__ import annotations

import logging
from typing import Iterable, List

from config import VARIABLES_OUTPUT
from models import AdjustmentPair, MonthResult, VariableValues
from parser import parse_afac, parse_trsm, parse_tserv

logger = logging.getLogger(__name__)


def _merge_valores(*dicts: VariableValues) -> VariableValues:
    """Une varios dicts en uno solo; los conflictos son ultimo gana."""
    out: VariableValues = {}
    for d in dicts:
        out.update(d)
    for var in VARIABLES_OUTPUT:
        out.setdefault(var, 0.0)
    return out


def cargar_valores_pair(pair: AdjustmentPair) -> AdjustmentPair:
    """Lee los 6 archivos del par y rellena pair.values_nueva / pair.values_base."""
    nueva_parts: List[VariableValues] = []
    base_parts: List[VariableValues] = []

    if pair.afac_nueva and pair.afac_base:
        nueva_parts.append(parse_afac(pair.afac_nueva))
        base_parts.append(parse_afac(pair.afac_base))

    if pair.trsm_nueva and pair.trsm_base:
        nueva_parts.append(parse_trsm(pair.trsm_nueva))
        base_parts.append(parse_trsm(pair.trsm_base))

    if pair.tserv_nueva and pair.tserv_base:
        nueva_parts.append(parse_tserv(pair.tserv_nueva))
        base_parts.append(parse_tserv(pair.tserv_base))

    pair.values_nueva = _merge_valores(*nueva_parts)
    pair.values_base = _merge_valores(*base_parts)
    return pair


def calcular_deltas_pair(pair: AdjustmentPair) -> AdjustmentPair:
    """Calcula deltas = values_nueva - values_base para cada variable estandar."""
    if not pair.values_nueva or not pair.values_base:
        cargar_valores_pair(pair)

    pair.deltas = {
        var: pair.values_nueva.get(var, 0.0) - pair.values_base.get(var, 0.0)
        for var in VARIABLES_OUTPUT
    }
    logger.info(
        "Ajs. #%s (%s vs %s) — deltas: %s",
        pair.ajuste_num,
        pair.version_nueva.upper(),
        pair.version_base.upper(),
        {k: round(v, 6) for k, v in pair.deltas.items()},
    )
    return pair


def consolidar_resultado(
    pairs: Iterable[AdjustmentPair],
    mes_label: str,
) -> MonthResult:
    """Acumula los deltas de todos los ajustes en un MonthResult."""
    result = MonthResult(mes_label=mes_label)
    total: VariableValues = {var: 0.0 for var in VARIABLES_OUTPUT}

    for pair in pairs:
        if not pair.deltas:
            calcular_deltas_pair(pair)
        for var in VARIABLES_OUTPUT:
            total[var] += pair.deltas.get(var, 0.0)
        result.ajustes.append(pair)

    result.total_delta = total
    return result
