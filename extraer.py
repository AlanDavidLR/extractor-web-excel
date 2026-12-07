#!/usr/bin/env python3
"""Extrae libros de books.toscrape.com (sitio de práctica) a un reporte de Excel.

Ejemplos:
    python extraer.py                                   # todo el sitio -> libros.xlsx
    python extraer.py --categoria Travel -o viajes.xlsx
    python extraer.py --max-paginas 1                   # prueba rápida
    python extraer.py --anterior libros_ayer.xlsx       # añade la hoja "Cambios"
"""
import argparse
import sys

from salida_excel import comparar, escribir_excel, leer_reporte
from scraping import AGENTE, Cliente, ErrorScraping, extraer_todo

URL_BASE = "https://books.toscrape.com"


def main():
    ap = argparse.ArgumentParser(description="Extrae datos de una web pública a Excel.")
    ap.add_argument("-o", "--salida", default="libros.xlsx")
    ap.add_argument("--categoria", help="solo esta categoría (ej. Travel)")
    ap.add_argument("--max-paginas", type=int, help="máximo de páginas por categoría")
    ap.add_argument("--espera", type=float, default=1.0,
                    help="segundos entre peticiones (por defecto 1; sé amable con el sitio)")
    ap.add_argument("--anterior", help="reporte previo para detectar cambios de precio")
    a = ap.parse_args()
    if a.espera < 0.5:
        print("Aviso: una pausa menor a 0.5 s puede saturar el sitio; se usará 0.5.")
        a.espera = 0.5
    try:
        previo = leer_reporte(a.anterior) if a.anterior else None
        print(f"Extrayendo de {URL_BASE} (pausa {a.espera}s, agente: {AGENTE})")
        df, avisos = extraer_todo(Cliente(URL_BASE, espera=a.espera), a.categoria,
                                  a.max_paginas, progreso=print)
    except ErrorScraping as e:
        print(f"Error: {e}")
        sys.exit(1)
    for aviso in avisos:
        print("Aviso:", aviso)
    cambios = comparar(previo, df) if previo is not None else None
    escribir_excel(df, a.salida, cambios)
    print(f"\n{len(df)} libros -> {a.salida}")
    if cambios is not None:
        print(f"Cambios detectados: {len(cambios)}")


if __name__ == "__main__":
    main()
