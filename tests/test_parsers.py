"""Tests unitarios de los parsers."""
from __future__ import annotations

import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from parser import parse_afac, parse_trsm, parse_tserv  # noqa: E402


SAMPLE = Path(__file__).resolve().parent / "sample_data"


def test_parse_afac_tx3():
    vals = parse_afac(SAMPLE / "afac09.tx3")
    assert vals["Ventas en Desviacion"] == 1000.0
    assert vals["Rentas en Congestion"] == 2000.0
    assert vals["Restricciones Aliviadas"] == 3000.0


def test_parse_afac_tx4():
    vals = parse_afac(SAMPLE / "afac09.tx4")
    assert vals["Ventas en Desviacion"] == 1500.0
    assert vals["Rentas en Congestion"] == 2000.0
    assert vals["Restricciones Aliviadas"] == 5000.0


def test_parse_trsm_mc():
    assert parse_trsm(SAMPLE / "trsm09.tx3")["MC"] == pytest.approx(300.123456)
    assert parse_trsm(SAMPLE / "trsm09.tx4")["MC"] == pytest.approx(300.456789)


def test_parse_tserv():
    v3 = parse_tserv(SAMPLE / "tserv09.tx3")
    v4 = parse_tserv(SAMPLE / "tserv09.tx4")
    assert v3["CND"] == 80000000
    assert v3["SIC"] == 29000000
    assert v3["IVA"] == 55000
    assert v4["CND"] == 80000220
    assert v4["SIC"] == 29000079
    assert v4["IVA"] == 44060
