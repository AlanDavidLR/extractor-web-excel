"""salida_excel.py — Reporte en Excel y comparación contra una extracción anterior."""
import pandas as pd

from scraping import COLUMNAS, ErrorDatos

ENCABEZADOS = {"titulo": "Título", "categoria": "Categoría", "precio": "Precio (£)",
               "calificacion": "Calificación (1-5)", "en_stock": "En stock", "url": "Enlace"}


def comparar(anterior, actual):
    """Qué cambió entre dos extracciones (se identifican los libros por su URL).

    Devuelve un DataFrame con: tipo (Nuevo / Retirado / Cambió precio), titulo,
    categoria, precio_anterior, precio_actual, diferencia y porcentaje.
    """
    a, b = anterior.set_index("url"), actual.set_index("url")
    filas = []
    for url in b.index.difference(a.index):
        filas.append(("Nuevo", b.at[url, "titulo"], b.at[url, "categoria"],
                      None, b.at[url, "precio"], None, None))
    for url in a.index.difference(b.index):
        filas.append(("Retirado", a.at[url, "titulo"], a.at[url, "categoria"],
                      a.at[url, "precio"], None, None, None))
    for url in a.index.intersection(b.index):
        antes, ahora = float(a.at[url, "precio"]), float(b.at[url, "precio"])
        dif = round(ahora - antes, 2)
        if abs(dif) >= 0.005:
            filas.append(("Cambió precio", b.at[url, "titulo"], b.at[url, "categoria"],
                          antes, ahora, dif, round(dif / antes * 100, 1) if antes else None))
    cols = ["tipo", "titulo", "categoria", "precio_anterior", "precio_actual",
            "diferencia", "porcentaje"]
    orden = {"Cambió precio": 0, "Nuevo": 1, "Retirado": 2}
    out = pd.DataFrame(filas, columns=cols)
    return out.sort_values(by="tipo", key=lambda c: c.map(orden), kind="stable").reset_index(drop=True)


def leer_reporte(ruta):
    """Lee la hoja 'Libros' de un reporte generado antes por este programa."""
    try:
        df = pd.read_excel(ruta, sheet_name="Libros")
    except Exception as e:
        raise ErrorDatos(f"No pude leer el reporte anterior ({e})") from e
    df = df.rename(columns={v: k for k, v in ENCABEZADOS.items()})
    faltan = [c for c in COLUMNAS if c not in df.columns]
    if faltan:
        raise ErrorDatos("El reporte anterior no tiene las columnas: " + ", ".join(faltan))
    df["en_stock"] = df["en_stock"].astype(str).str.strip().eq("Sí")   # "Sí"/"No" -> bool
    return df[COLUMNAS]


def escribir_excel(df, ruta, cambios=None, titulo="Libros extraídos"):
    """Escribe el reporte. Hojas: Resumen, Libros y (si hay) Cambios."""
    resumen = (df.groupby("categoria")
                 .agg(libros=("titulo", "size"), precio_medio=("precio", "mean"),
                      precio_min=("precio", "min"), precio_max=("precio", "max"),
                      calificacion_media=("calificacion", "mean"))
                 .sort_values("libros", ascending=False).reset_index())
    with pd.ExcelWriter(ruta, engine="xlsxwriter") as xl:
        wb = xl.book
        azul = "#2F4F7F"
        f_enc = wb.add_format({"bold": True, "bg_color": azul, "font_color": "white",
                               "border": 1, "align": "center"})
        f_din = wb.add_format({"num_format": "£#,##0.00", "border": 1})
        f_num = wb.add_format({"num_format": "#,##0", "border": 1})
        f_dec = wb.add_format({"num_format": "0.0", "border": 1})
        f_txt = wb.add_format({"border": 1})
        f_pct = wb.add_format({"num_format": "0.0\\%", "border": 1})
        f_tit = wb.add_format({"bold": True, "font_size": 18, "font_color": azul})
        f_kt = wb.add_format({"font_color": "#666666", "font_size": 10})
        f_kv = wb.add_format({"bold": True, "font_size": 15, "font_color": azul})
        f_kd = wb.add_format({"bold": True, "font_size": 15, "font_color": azul,
                              "num_format": "£#,##0.00"})
        f_link = wb.add_format({"font_color": "blue", "underline": 1, "border": 1})

        # ---- Resumen
        ws = wb.add_worksheet("Resumen")
        xl.sheets["Resumen"] = ws
        ws.hide_gridlines(2)
        ws.set_column("A:A", 24); ws.set_column("B:F", 17)
        ws.write("A1", titulo, f_tit)
        kpis = [("A", "Libros", len(df), f_kv), ("B", "Categorías", df["categoria"].nunique(), f_kv),
                ("C", "Precio medio", float(df["precio"].mean()), f_kd),
                ("D", "En stock", f"{df['en_stock'].mean() * 100:.0f}%", f_kv),
                ("E", "Calificación media", round(float(df["calificacion"].mean()), 2), f_kv)]
        for col, nombre, valor, fmt in kpis:
            ws.write(f"{col}3", nombre, f_kt)
            ws.write(f"{col}4", valor, fmt)
        for j, h in enumerate(["Categoría", "Libros", "Precio medio", "Precio mín.",
                               "Precio máx.", "Calificación media"]):
            ws.write(5, j, h, f_enc)
        for i, r in resumen.iterrows():
            ws.write(6 + i, 0, r["categoria"], f_txt)
            ws.write(6 + i, 1, r["libros"], f_num)
            ws.write(6 + i, 2, r["precio_medio"], f_din)
            ws.write(6 + i, 3, r["precio_min"], f_din)
            ws.write(6 + i, 4, r["precio_max"], f_din)
            ws.write(6 + i, 5, r["calificacion_media"], f_dec)
        n = len(resumen)
        graf = wb.add_chart({"type": "bar"})
        graf.add_series({"name": "Libros", "categories": ["Resumen", 6, 0, 5 + n, 0],
                         "values": ["Resumen", 6, 1, 5 + n, 1], "fill": {"color": azul}})
        graf.set_title({"name": "Libros por categoría"}); graf.set_legend({"none": True})
        graf.set_y_axis({"reverse": True, "num_font": {"size": 8}})
        graf.set_size({"width": 560, "height": max(300, 18 * n + 80)})
        ws.insert_chart("H3", graf)

        # ---- Libros
        ws_l = wb.add_worksheet("Libros")
        xl.sheets["Libros"] = ws_l
        for j, c in enumerate(COLUMNAS):
            ws_l.write(0, j, ENCABEZADOS[c], f_enc)
        for i, r in enumerate(df.itertuples(index=False), start=1):
            ws_l.write(i, 0, r.titulo, f_txt)
            ws_l.write(i, 1, r.categoria, f_txt)
            ws_l.write(i, 2, r.precio, f_din)
            if pd.notna(r.calificacion):
                ws_l.write(i, 3, int(r.calificacion), f_num)
            else:
                ws_l.write_blank(i, 3, None, f_txt)
            ws_l.write(i, 4, "Sí" if r.en_stock else "No", f_txt)
            ws_l.write_url(i, 5, r.url, f_link, string=r.url)   # la celda conserva la URL (clave para comparar)
        ws_l.autofilter(0, 0, len(df), len(COLUMNAS) - 1)
        ws_l.freeze_panes(1, 0)
        ws_l.set_column("A:A", 48); ws_l.set_column("B:B", 18); ws_l.set_column("C:F", 16)

        # ---- Cambios (opcional)
        if cambios is not None:
            ws_c = wb.add_worksheet("Cambios")
            xl.sheets["Cambios"] = ws_c
            for j, h in enumerate(["Tipo", "Título", "Categoría", "Precio anterior",
                                   "Precio actual", "Diferencia", "Cambio %"]):
                ws_c.write(0, j, h, f_enc)
            for i, r in enumerate(cambios.itertuples(index=False), start=1):
                ws_c.write(i, 0, r.tipo, f_txt)
                ws_c.write(i, 1, r.titulo, f_txt)
                ws_c.write(i, 2, r.categoria, f_txt)
                for j, v, fmt in ((3, r.precio_anterior, f_din), (4, r.precio_actual, f_din),
                                  (5, r.diferencia, f_din), (6, r.porcentaje, f_pct)):
                    if pd.notna(v):
                        ws_c.write(i, j, v, fmt)
                    else:
                        ws_c.write_blank(i, j, None, f_txt)
            ws_c.freeze_panes(1, 0)
            ws_c.set_column("A:A", 15); ws_c.set_column("B:B", 48); ws_c.set_column("C:G", 16)
            if len(cambios) == 0:
                ws_c.write(2, 1, "Sin cambios respecto a la extracción anterior.")
    return resumen
