"""Carga y resuelve la configuracion persistente desde settings.json."""
from __future__ import annotations

import json
import re
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Tuple

from config import MESES

SETTINGS_PATH = Path(__file__).resolve().parent / "settings.json"


@dataclass
class Settings:
    base_input_path: str
    default_output_dir: str
    output_filename_pattern: str
    agente: str
    razon_social: str

    def resolve_input_dir(self, year: str, month: str) -> Path:
        """Resuelve la ruta de entrada para un periodo YYYY-MM."""
        ruta = self.base_input_path.format(year=year, month=month)
        return Path(ruta)

    def resolve_output_path(self, year: str, month: str) -> Path:
        """Resuelve la ruta de salida para un periodo YYYY-MM."""
        nombre = self.output_filename_pattern.format(
            year=year,
            month=month,
            month_name=MESES[month],
            timestamp=datetime.now().strftime("%Y%m%d_%H%M"),
        )
        return Path(self.default_output_dir) / nombre


def load_settings() -> Settings:
    """Carga settings.json ignorando claves que empiezan por '_'."""
    if not SETTINGS_PATH.exists():
        raise FileNotFoundError(
            f"No se encuentra {SETTINGS_PATH}. Crealo o copia el template."
        )
    raw = json.loads(SETTINGS_PATH.read_text(encoding="utf-8"))
    clean = {k: v for k, v in raw.items() if not k.startswith("_")}
    return Settings(**clean)


PERIODO_RE = re.compile(r"^(?P<year>\d{4})[-_/]?(?P<month>\d{2})$")


def parse_periodo(periodo: str) -> Tuple[str, str]:
    """Acepta '2026-05', '2026_05', '2026/05', '202605' -> ('2026', '05')."""
    m = PERIODO_RE.match(periodo.strip())
    if not m:
        raise ValueError(
            f"Periodo invalido '{periodo}'. Usa formato YYYY-MM (ej. 2026-05)."
        )
    year, month = m["year"], m["month"]
    if month not in MESES:
        raise ValueError(f"Mes invalido '{month}'.")
    return year, month
