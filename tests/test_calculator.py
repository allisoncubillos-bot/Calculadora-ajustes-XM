"""Tests del calculador de deltas."""
from __future__ import annotations

import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from calculator import calcular_deltas_pair, cargar_valores_pair, consolidar_resultado  # noqa: E402
from models import AdjustmentPair  # noqa: E402


SAMPLE = Path(__file__).resolve().parent / "sample_data"


def _pair_tx3_tx4() -> AdjustmentPair:
    return AdjustmentPair(
        mes_label="Sep/2025",
        ajuste_num=1,
        version_nueva="tx4",
        version_base="tx3",
        afac_nueva=SAMPLE / "afac09.tx4", afac_base=SAMPLE / "afac09.tx3",
        trsm_nueva=SAMPLE / "trsm09.tx4", trsm_base=SAMPLE / "trsm09.tx3",
        tserv_nueva=SAMPLE / "tserv09.tx4", tserv_base=SAMPLE / "tserv09.tx3",
    )


def test_calcular_deltas_unico():
    pair = _pair_tx3_tx4()
    cargar_valores_pair(pair)
    calcular_deltas_pair(pair)

    assert pair.deltas["MC"] == pytest.approx(0.333333, abs=1e-6)
    assert pair.deltas["Restricciones Aliviadas"] == 2000
    assert pair.deltas["Rentas en Congestion"] == 0
    assert pair.deltas["Ventas en Desviacion"] == 500
    assert pair.deltas["CND"] == 220
    assert pair.deltas["SIC"] == 79
    assert pair.deltas["IVA"] == -10940


def test_consolidar_suma_ajustes():
    p1 = _pair_tx3_tx4()
    p2 = _pair_tx3_tx4()  # mismo par dos veces -> total es el doble
    p2.ajuste_num = 2

    for p in (p1, p2):
        cargar_valores_pair(p)
        calcular_deltas_pair(p)

    result = consolidar_resultado([p1, p2], "Sep/2025")
    assert result.total_delta["Restricciones Aliviadas"] == 4000
    assert result.total_delta["IVA"] == -21880
    assert result.total_delta["MC"] == pytest.approx(0.666666, abs=1e-6)
    assert len(result.ajustes) == 2
