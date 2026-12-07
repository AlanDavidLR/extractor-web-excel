#!/usr/bin/env python3
"""Crea un reporte 'anterior' SIMULADO de la categoría Travel para demostrar la
hoja de cambios (el sitio de práctica no cambia sus precios por sí solo).

Cambios inventados a propósito: 3 precios distintos, 1 libro que "no existía"
(aparecerá como Nuevo) y 1 libro ficticio (aparecerá como Retirado).
"""
import os
import sys

import pandas as pd

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from salida_excel import escribir_excel, leer_reporte

AQUI = os.path.dirname(os.path.abspath(__file__))
df = leer_reporte(os.path.join(AQUI, "libros_ejemplo.xlsx"))
anterior = df[df["categoria"] == "Travel"].copy().reset_index(drop=True)
anterior.loc[0, "precio"] += 3.00          # antes costaba 3.00 más (hoy bajó)
anterior.loc[1, "precio"] -= 5.50          # antes costaba 5.50 menos (hoy subió)
anterior.loc[2, "precio"] = round(anterior.loc[2, "precio"] * 1.20, 2)   # antes era 20% más caro que hoy
anterior = anterior.drop(index=3)          # este "no existía" -> aparece como Nuevo
anterior = pd.concat([anterior, pd.DataFrame([{
    "titulo": "Libro ficticio que ya no se vende", "categoria": "Travel", "precio": 19.99,
    "calificacion": 3, "en_stock": True, "url": "https://books.toscrape.com/catalogue/ficticio_0/index.html"}])])
escribir_excel(anterior, os.path.join(AQUI, "travel_anterior_simulado.xlsx"), titulo="Travel (anterior, SIMULADO)")
print("travel_anterior_simulado.xlsx creado")
