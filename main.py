"""CLI principal — Calculadora de Ajustes ASIC/XM para BIA Energy."""
from __future__ import annotations

import logging
from datetime import datetime
from pathlib import Path
from typing import List, Optional

import click

from calculator import calcular_deltas_pair, cargar_valores_pair, consolidar_resultado
from config import MESES
from exporter import write_excel
from models import AdjustmentPair
from settings import Settings, load_settings, parse_periodo
from utils import (
    agrupar_archivos_por_mes,
    detectar_version,
    parse_mes_label,
)


def _setup_logging(verbose: bool) -> None:
    level = logging.DEBUG if verbose else logging.INFO
    logging.basicConfig(
        level=level,
        format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
        datefmt="%H:%M:%S",
    )


def _pairs_desde_folder(folder: Path, periodo_default_year: str) -> List[AdjustmentPair]:
    """Detecta automaticamente los pares (nueva, base) por mes en una carpeta."""
    grupos = agrupar_archivos_por_mes(folder)
    if not grupos:
        raise click.UsageError(f"No se encontraron archivos validos en {folder}")

    pairs: List[AdjustmentPair] = []
    ajuste_seq = 1
    for mes_codigo in sorted(grupos):
        contenido = grupos[mes_codigo]
        for tipo in ("afac", "trsm", "tserv"):
            if tipo not in contenido or len(contenido[tipo]) < 2:
                raise click.UsageError(
                    f"En {folder}, mes {mes_codigo} ({MESES[mes_codigo]}): "
                    f"faltan archivos de tipo '{tipo}' o solo hay una version."
                )

        afac_list = contenido["afac"]
        trsm_list = contenido["trsm"]
        tserv_list = contenido["tserv"]
        n = min(len(afac_list), len(trsm_list), len(tserv_list))

        anio_ajuste = _inferir_anio_para_mes(mes_codigo, periodo_default_year)
        mes_label = parse_mes_label(mes_codigo, anio_ajuste)

        for i in range(1, n):
            base = afac_list[i - 1], trsm_list[i - 1], tserv_list[i - 1]
            nueva = afac_list[i], trsm_list[i], tserv_list[i]
            pair = AdjustmentPair(
                mes_label=mes_label,
                ajuste_num=ajuste_seq,
                version_nueva=detectar_version(nueva[0]),
                version_base=detectar_version(base[0]),
                afac_nueva=nueva[0], afac_base=base[0],
                trsm_nueva=nueva[1], trsm_base=base[1],
                tserv_nueva=nueva[2], tserv_base=base[2],
            )
            pairs.append(pair)
            ajuste_seq += 1

    return pairs


def _inferir_anio_para_mes(mes_codigo: str, periodo_year: str) -> str:
    """
    Si el mes del ajuste es posterior al mes del periodo, asumimos que es del anio anterior.
    Ej: periodo=2026-05, archivo afac10 -> Octubre/2025; afac02 -> Febrero/2026.
    """
    # Esto se hace fuera porque depende del contexto del periodo procesado.
    return periodo_year  # Se sobreescribe abajo si hace falta


@click.group(context_settings={"help_option_names": ["-h", "--help"]})
def cli() -> None:
    """Calculadora de Ajustes ASIC / XM — BIA Energy (agente BIAC)."""


@cli.command("periodo")
@click.argument("periodo", type=str)
@click.option(
    "--input-dir", type=click.Path(exists=True, file_okay=False, path_type=Path),
    help="Sobrescribe la carpeta de insumos (por defecto se toma de settings.json).",
)
@click.option(
    "--output", "-o", type=click.Path(dir_okay=False, path_type=Path),
    help="Sobrescribe el archivo de salida (por defecto se toma de settings.json).",
)
@click.option("--verbose", "-v", is_flag=True, default=False)
def cmd_periodo(periodo: str, input_dir: Optional[Path], output: Optional[Path], verbose: bool) -> None:
    """
    Procesa un periodo YYYY-MM.

    Ejemplo: python main.py periodo 2026-05

    Lee automaticamente la carpeta configurada en settings.json y detecta
    todos los pares de versiones (.txf->.tx3->.tx4...) para todos los meses
    presentes en la carpeta.
    """
    _setup_logging(verbose)
    log = logging.getLogger("main")
    s = load_settings()

    year, month = parse_periodo(periodo)
    folder = input_dir or s.resolve_input_dir(year, month)
    if not folder.exists():
        raise click.UsageError(
            f"Carpeta no encontrada: {folder}\n"
            f"Tip: editar 'base_input_path' en settings.json o usar --input-dir."
        )

    out_path = output or s.resolve_output_path(year, month)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    log.info("Periodo: %s | carpeta: %s", periodo, folder)

    pairs = _pairs_desde_folder(folder, year)
    # Inferir anio por mes: si el mes del archivo es > mes del periodo, es del anio anterior.
    periodo_mes_int = int(month)
    for p in pairs:
        # Reconstruir mes_label con anio inferido a partir del mes del archivo
        mes_nombre = p.mes_label.split("/")[0]
        mes_num = next(k for k, v in MESES.items() if v == mes_nombre)
        anio = int(year) - 1 if int(mes_num) > periodo_mes_int else int(year)
        p.mes_label = f"{mes_nombre}/{anio}"

    for pair in pairs:
        log.info(
            "Ajs. #%s | %s | %s vs %s",
            pair.ajuste_num, pair.mes_label,
            pair.version_nueva.upper(), pair.version_base.upper(),
        )
        cargar_valores_pair(pair)
        calcular_deltas_pair(pair)

    mes_global = f"{MESES[month]}/{year}"
    resultado = consolidar_resultado(pairs, mes_global)

    contexto = {
        "periodo": f"{MESES[month]} {year}",
        "periodo_corto": f"{year}-{month}",
        "agente": s.agente,
        "razon_social": s.razon_social,
        "carpeta_origen": str(folder),
        "fecha_generacion": datetime.now().strftime("%Y-%m-%d %H:%M"),
    }
    write_excel(resultado, out_path, contexto=contexto)

    click.echo("")
    click.echo(f"  Periodo : {contexto['periodo']}")
    click.echo(f"  Carpeta : {folder}")
    click.echo(f"  Ajustes : {len(pairs)}")
    for p in pairs:
        click.echo(f"            - Ajs. #{p.ajuste_num} {p.mes_label} ({p.version_nueva.upper()} vs {p.version_base.upper()})")
    click.echo(f"  Output  : {out_path}")
    click.echo("")
    click.echo("  Delta A CARGAR del mes:")
    for var, v in resultado.total_delta.items():
        if var == "MC":
            click.echo(f"    {var:30s}  {v:+,.6f}")
        else:
            click.echo(f"    {var:30s}  {v:+,.0f}")


@cli.command("manual")
@click.option("--nueva", "nuevas_groups", multiple=True, nargs=3,
              type=click.Path(exists=True, dir_okay=False, path_type=Path),
              help="Trio (afac, trsm, tserv) de la version NUEVA. Repetible.")
@click.option("--base", "bases_groups", multiple=True, nargs=3,
              type=click.Path(exists=True, dir_okay=False, path_type=Path),
              help="Trio (afac, trsm, tserv) de la version BASE. Repetible.")
@click.option("--mes", "meses", multiple=True, type=str, help="Etiqueta de mes por ajuste.")
@click.option("--output", "-o", type=click.Path(dir_okay=False, path_type=Path), required=True)
@click.option("--verbose", "-v", is_flag=True, default=False)
def cmd_manual(nuevas_groups, bases_groups, meses, output, verbose):
    """Modo manual: especificar a mano cada par de archivos (caso raro)."""
    from utils import detectar_tipo_archivo
    _setup_logging(verbose)
    log = logging.getLogger("main")
    s = load_settings()

    if len(nuevas_groups) != len(bases_groups) or len(nuevas_groups) == 0:
        raise click.UsageError("Debe haber el mismo numero de --nueva y --base (>=1).")
    if meses and len(meses) != len(nuevas_groups):
        raise click.UsageError("Numero de --mes debe coincidir con --nueva.")

    pairs: List[AdjustmentPair] = []
    for idx, (nuevas, bases) in enumerate(zip(nuevas_groups, bases_groups)):
        def _trio(paths):
            mapping = {}
            for p in paths:
                mapping[detectar_tipo_archivo(p)] = p
            return mapping.get("afac"), mapping.get("trsm"), mapping.get("tserv")
        afac_n, trsm_n, tserv_n = _trio(list(nuevas))
        afac_b, trsm_b, tserv_b = _trio(list(bases))
        mes_label = meses[idx] if meses else f"Ajuste{idx+1}"
        pair = AdjustmentPair(
            mes_label=mes_label, ajuste_num=idx + 1,
            version_nueva=detectar_version(nuevas[0]),
            version_base=detectar_version(bases[0]),
            afac_nueva=afac_n, afac_base=afac_b,
            trsm_nueva=trsm_n, trsm_base=trsm_b,
            tserv_nueva=tserv_n, tserv_base=tserv_b,
        )
        pairs.append(pair)

    for pair in pairs:
        log.info("Procesando %s", pair.header_label)
        cargar_valores_pair(pair)
        calcular_deltas_pair(pair)

    mes_global = pairs[0].mes_label if len({p.mes_label for p in pairs}) == 1 else "Multimes"
    resultado = consolidar_resultado(pairs, mes_global)

    output.parent.mkdir(parents=True, exist_ok=True)
    contexto = {
        "periodo": mes_global, "periodo_corto": mes_global, "agente": s.agente,
        "razon_social": s.razon_social, "carpeta_origen": "(modo manual)",
        "fecha_generacion": datetime.now().strftime("%Y-%m-%d %H:%M"),
    }
    write_excel(resultado, output, contexto=contexto)
    click.echo(f"\nGenerado: {output}")


if __name__ == "__main__":
    cli()
