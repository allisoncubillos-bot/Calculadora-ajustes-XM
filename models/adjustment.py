"""Modelos de datos del proyecto."""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional


VariableValues = Dict[str, float]


@dataclass
class AdjustmentPair:
    """Un par de versiones (nueva vs base) para un mes especifico."""

    mes_label: str          # ej: "Sep/2025"
    ajuste_num: int          # numero secuencial del ajuste (1, 2, ...)
    version_nueva: str       # ej: "tx4"
    version_base: str        # ej: "tx3"
    afac_nueva: Optional[Path] = None
    afac_base: Optional[Path] = None
    trsm_nueva: Optional[Path] = None
    trsm_base: Optional[Path] = None
    tserv_nueva: Optional[Path] = None
    tserv_base: Optional[Path] = None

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
class AjusteResult:
    """Resultado de procesar un AdjustmentPair (alias semantico)."""
    pair: AdjustmentPair


@dataclass
class MonthResult:
    """Resultado agregado de todos los ajustes."""

    mes_label: str
    ajustes: List[AdjustmentPair] = field(default_factory=list)
    total_delta: VariableValues = field(default_factory=dict)
