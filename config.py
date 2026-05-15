"""Constantes de configuracion del proyecto ASIC/XM."""

AGENTE = "BIAC"

ENCODING = "ISO-8859-1"
SEPARADOR = ";"

VARIABLES_OUTPUT = [
    "MC",
    "Restricciones Aliviadas",
    "Rentas en Congestion",
    "Ventas en Desviacion",
    "CND",
    "SIC",
    "IVA",
]

AFAC_COLUMNAS = {
    "Ventas en Desviacion": "VENTAS EN DESVIACION ($)",
    "Rentas en Congestion": "RENTAS DE CONGESTION ($)",
    "Restricciones Aliviadas": "RESTRICCIONES ALIVIADAS ($)",
}

TRSM_CODIGO_MC = "MC"

TSERV_CONCEPTOS = {
    "CND": "CND",
    "SIC": "SIC",
    "IVA": "SIC_IVA",
}

ORDEN_VERSIONES = {
    "txf": 0,
    "tx3": 1,
    "tx4": 2,
    "tx5": 3,
    "tx6": 4,
    "tx7": 5,
    "tx8": 6,
    "tx9": 7,
}

MESES = {
    "01": "Enero",
    "02": "Febrero",
    "03": "Marzo",
    "04": "Abril",
    "05": "Mayo",
    "06": "Junio",
    "07": "Julio",
    "08": "Agosto",
    "09": "Septiembre",
    "10": "Octubre",
    "11": "Noviembre",
    "12": "Diciembre",
}
