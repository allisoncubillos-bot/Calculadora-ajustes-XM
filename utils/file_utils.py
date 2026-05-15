"""Utilidades para detectar tipo, version y mes de archivos XM."""
from __future__ import annotations

import re
from pathlib import Path
from typing import Dict, List, Tuple

from unidecode import unidecode

from config import MESES, ORDEN_VERSIONES


TIPOS_VALIDOS = ("afac", "trsm", "tserv")


def detectar_tipo_archivo(path: Path) -> str:
    """Devuelve 'afac', 'trsm' o 'tserv' segun el prefijo del nombre."""
    name = path.name.lower()
    for tipo in TIPOS_VALIDOS:
        if name.startswith(tipo):
            return tipo
    raise ValueError(
        f"Tipo de archivo no detectado para '{path.name}'. "
        f"Debe empezar por uno de: {TIPOS_VALIDOS}"
    )


def detectar_version(path: Path) -> str:
    """Extrae la version (txf, tx3, tx4, ...) de la extension."""
    ext = path.suffix.lower().lstrip(".")
    if ext not in ORDEN_VERSIONES:
        raise ValueError(
            f"Version no reconocida '{ext}' en '{path.name}'. "
            f"Versiones validas: {list(ORDEN_VERSIONES)}"
        )
    return ext


def detectar_mes(path: Path) -> str:
    """Extrae '01'..'12' del nombre base (ej. 'afac09.tx4' -> '09')."""
    stem = path.stem.lower()
    m = re.search(r"(\d{2})$", stem)
    if not m:
        raise ValueError(f"No se pudo detectar mes en '{path.name}'")
    mes = m.group(1)
    if mes not in MESES:
        raise ValueError(f"Mes invalido '{mes}' en '{path.name}'")
    return mes


def normalizar_columna(texto: str) -> str:
    """Normaliza un nombre de columna: sin tildes, upper, strip, sin dobles espacios."""
    if texto is None:
        return ""
    t = unidecode(str(texto)).upper().strip()
    t = re.sub(r"\s+", " ", t)
    return t


def parse_mes_label(mes_codigo: str, year_hint: str | int | None = None) -> str:
    """Convierte '09' -> 'Septiembre/2025' usando hint del anio."""
    nombre = MESES[mes_codigo]
    if year_hint is None:
        return nombre
    return f"{nombre}/{year_hint}"


def agrupar_archivos_por_mes(
    folder: Path,
) -> Dict[str, Dict[str, List[Path]]]:
    """
    Agrupa los archivos por mes y por tipo.

    Retorna: { '09': { 'afac': [Path, ...], 'trsm': [...], 'tserv': [...] }, ... }
    Los paths dentro de cada lista vienen ordenados por version ascendente.
    """
    grupos: Dict[str, Dict[str, List[Path]]] = {}
    for p in folder.iterdir():
        if not p.is_file():
            continue
        try:
            tipo = detectar_tipo_archivo(p)
            mes = detectar_mes(p)
            _ = detectar_version(p)
        except ValueError:
            continue
        grupos.setdefault(mes, {}).setdefault(tipo, []).append(p)

    for mes_dict in grupos.values():
        for tipo, paths in mes_dict.items():
            paths.sort(key=lambda x: ORDEN_VERSIONES[detectar_version(x)])

    return grupos


def construir_pares_de_versiones(
    paths_ordenados: List[Path],
) -> List[Tuple[Path, Path]]:
    """Dada una lista ordenada por version, devuelve los pares (nueva, base) consecutivos."""
    pares: List[Tuple[Path, Path]] = []
    for i in range(1, len(paths_ordenados)):
        base = paths_ordenados[i - 1]
        nueva = paths_ordenados[i]
        pares.append((nueva, base))
    return pares
