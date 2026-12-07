import os
import re
import sys

import openpyxl
import pandas as pd
import pytest
import requests

QUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(QUI))
from salida_excel import comparar, escribir_excel, leer_reporte
from scraping import (Cliente, ErrorDatos, ErrorHTTP, PermisoDenegado, _precio,
                      extraer_todo, parsear_categorias, parsear_listado)

BASE = "https://books.toscrape.com"


def fixture(nombre):
    with open(os.path.join(QUI, "fixtures", nombre), encoding="utf-8") as f:
        return f.read()


TRAVEL = fixture("categoria_travel.html")
PORTADA = fixture("portada.html")
URL_TRAVEL = BASE + "/catalogue/category/books/travel_2/index.html"


# ---------------------------------------------------------------- análisis
def test_parsea_todos_los_libros_de_la_pagina():
    esperados = len(re.findall(r'<article class="product_pod">', TRAVEL))   # conteo independiente
    libros, sig, omitidos = parsear_listado(TRAVEL, URL_TRAVEL, "Travel")
    assert len(libros) == esperados == 11 and omitidos == 0
    assert sig is None                                   # categoría de una sola página


def test_campos_correctos_en_un_libro_conocido():
    libros, _, _ = parsear_listado(TRAVEL, URL_TRAVEL, "Travel")
    l = next(x for x in libros if "Himalayas" in x["titulo"])
    assert l["titulo"] == "It's Only the Himalayas"       # el &#39; se decodifica
    assert l["precio"] == 45.17
    assert l["calificacion"] == 2
    assert l["en_stock"] is True
    assert l["categoria"] == "Travel"
    assert l["url"] == BASE + "/catalogue/its-only-the-himalayas_981/index.html"


def test_calificaciones_y_precios_siempre_validos():
    libros, _, _ = parsear_listado(TRAVEL, URL_TRAVEL, "Travel")
    assert all(1 <= l["calificacion"] <= 5 for l in libros)
    assert all(l["precio"] > 0 for l in libros)
    assert all(l["url"].startswith(BASE + "/catalogue/") for l in libros)


def test_detecta_pagina_siguiente():
    _, sig, _ = parsear_listado(PORTADA, BASE + "/", "Todos")
    assert sig == BASE + "/catalogue/page-2.html"


@pytest.mark.parametrize("texto,esperado", [("£45.17", 45.17), ("Â£45.17", 45.17),
                                             ("£ 9.50 ", 9.5), ("", None), ("agotado", None)])
def test_precio_tolera_mala_codificacion(texto, esperado):
    assert _precio(texto) == esperado


def test_omite_y_cuenta_libros_sin_precio():
    html = ('<article class="product_pod"><h3><a href="a.html" title="Sin precio">x</a></h3>'
            '</article><article class="product_pod"><h3><a href="b.html" title="Bien">x</a></h3>'
            '<p class="price_color">£10.00</p></article>')
    libros, _, omitidos = parsear_listado(html, BASE + "/", "X")
    assert [l["titulo"] for l in libros] == ["Bien"] and omitidos == 1


def test_categorias_de_la_portada():
    cats = parsear_categorias(PORTADA, BASE + "/")
    nombres = [n for n, _ in cats]
    assert len(cats) == 50 and "Books" not in nombres
    assert dict(cats)["Travel"] == URL_TRAVEL


# ----------------------------------------------------------------- cliente
class Resp:
    def __init__(self, codigo, texto=""):
        self.status_code, self.content = codigo, texto.encode("utf-8")


class SesionFalsa:
    """Responde según un diccionario url -> lista de respuestas (en orden)."""

    def __init__(self, respuestas):
        self.respuestas, self.pedidos = respuestas, []

    def get(self, url, headers=None, timeout=None):
        self.pedidos.append((url, headers))
        r = self.respuestas.get(url, [Resp(404)])
        if isinstance(r, Exception):
            raise r
        return r.pop(0) if len(r) > 1 else r[0]


def cliente(respuestas, **kw):
    robots = {BASE + "/robots.txt": [Resp(404)]}
    robots.update(respuestas)
    ses = SesionFalsa(robots)
    pausas = []
    return Cliente(BASE, sesion=ses, dormir=pausas.append, **kw), ses, pausas


def test_sin_robots_txt_esta_permitido_y_se_identifica():
    c, ses, _ = cliente({URL_TRAVEL: [Resp(200, TRAVEL)]})
    assert "Himalayas" in c.get(URL_TRAVEL)
    assert "extractor-web-excel" in ses.pedidos[-1][1]["User-Agent"]


def test_respeta_disallow_de_robots_txt():
    c, _, _ = cliente({BASE + "/robots.txt": [Resp(200, "User-agent: *\nDisallow: /catalogue/")],
                       URL_TRAVEL: [Resp(200, TRAVEL)]})
    with pytest.raises(PermisoDenegado):
        c.get(URL_TRAVEL)


def test_robots_403_bloquea_todo():
    c, _, _ = cliente({BASE + "/robots.txt": [Resp(403)]})
    with pytest.raises(PermisoDenegado):
        c.get(BASE + "/")


def test_nunca_sale_del_dominio():
    c, ses, _ = cliente({})
    with pytest.raises(PermisoDenegado):
        c.get("https://otro-sitio.com/pagina")
    assert all("otro-sitio" not in u for u, _ in ses.pedidos)


def test_reintenta_ante_error_del_servidor_y_luego_funciona():
    c, ses, pausas = cliente({URL_TRAVEL: [Resp(503), Resp(503), Resp(200, "ok")]})
    assert c.get(URL_TRAVEL) == "ok"
    assert 1 in pausas and 2 in pausas                    # espera exponencial 2**0, 2**1


def test_se_rinde_tras_los_reintentos():
    c, _, _ = cliente({URL_TRAVEL: [Resp(429)]})
    with pytest.raises(ErrorHTTP, match="tras 3 intentos"):
        c.get(URL_TRAVEL)


def test_404_no_se_reintenta():
    c, ses, _ = cliente({URL_TRAVEL: [Resp(404)]})
    with pytest.raises(ErrorHTTP, match="404"):
        c.get(URL_TRAVEL)
    assert sum(1 for u, _ in ses.pedidos if u == URL_TRAVEL) == 1


def test_error_de_red_se_reintenta():
    c, _, _ = cliente({URL_TRAVEL: [Resp(200, "ok")]})
    llamadas = {"n": 0}
    original = c.sesion.get

    def inestable(url, headers=None, timeout=None):
        if url == URL_TRAVEL and llamadas["n"] == 0:
            llamadas["n"] += 1
            raise requests.ConnectionError("cae la red")
        return original(url, headers, timeout)
    c.sesion.get = inestable
    assert c.get(URL_TRAVEL) == "ok"


def test_respeta_la_pausa_entre_peticiones():
    reloj = {"t": 100.0}
    c, _, pausas = cliente({URL_TRAVEL: [Resp(200, "a")], BASE + "/x": [Resp(200, "b")]}, espera=2.0)
    c._reloj = lambda: reloj["t"]
    c.get(URL_TRAVEL)
    reloj["t"] += 0.5                                      # solo pasó 0.5 s
    c.get(BASE + "/x")
    assert pausas == [pytest.approx(1.5)]                  # esperó lo que faltaba


# --------------------------------------------------------------- recorrido
def sitio_falso(extra=None):
    pag = {BASE + "/": [Resp(200, PORTADA)], URL_TRAVEL: [Resp(200, TRAVEL)]}
    cats = parsear_categorias(PORTADA, BASE + "/")
    for _, url in cats:
        pag.setdefault(url, [Resp(200, "<html></html>")])
    pag.update(extra or {})
    return cliente(pag, espera=0)


def test_extrae_una_categoria_completa():
    c, _, _ = sitio_falso()
    df, avisos = extraer_todo(c, categoria="travel")       # no distingue mayúsculas
    assert len(df) == 11 and df["categoria"].unique().tolist() == ["Travel"]
    assert avisos == [] and not df["url"].duplicated().any()


def test_categoria_inexistente_da_error_claro():
    c, _, _ = sitio_falso()
    with pytest.raises(ErrorDatos, match="Disponibles:.*Travel"):
        extraer_todo(c, categoria="Cocina marciana")


def _sitio_con_pagina_2():
    pagina1 = TRAVEL.replace("</body>", '<ul class="pager"><li class="next">'
                             '<a href="page-2.html">next</a></li></ul></body>')
    assert 'class="next"' in pagina1                      # la preparación funcionó
    url2 = BASE + "/catalogue/category/books/travel_2/page-2.html"
    c, ses, _ = sitio_falso({URL_TRAVEL: [Resp(200, pagina1)], url2: [Resp(200, "<html></html>")]})
    return c, ses, url2


def test_sigue_la_paginacion_cuando_no_hay_limite():
    c, ses, url2 = _sitio_con_pagina_2()
    extraer_todo(c, categoria="Travel")
    assert any(u == url2 for u, _ in ses.pedidos)         # control: sí pide la página 2


def test_max_paginas_limita_el_recorrido():
    c, ses, url2 = _sitio_con_pagina_2()
    extraer_todo(c, categoria="Travel", max_paginas=1)
    assert all(u != url2 for u, _ in ses.pedidos)


# ------------------------------------------------------------------- Excel
def _df():
    return pd.DataFrame([
        {"titulo": "A", "categoria": "X", "precio": 10.0, "calificacion": 3, "en_stock": True, "url": "https://x.test/a"},
        {"titulo": "B", "categoria": "X", "precio": 20.0, "calificacion": 5, "en_stock": False, "url": "https://x.test/b"},
        {"titulo": "C", "categoria": "Y", "precio": 30.0, "calificacion": 1, "en_stock": True, "url": "https://x.test/c"}])


def test_comparar_detecta_nuevos_retirados_y_cambios_de_precio():
    antes = _df()
    ahora = _df()
    ahora.loc[ahora.titulo == "A", "precio"] = 12.0                  # +2.00 (+20%)
    ahora = ahora[ahora.titulo != "C"]                               # C retirado
    ahora = pd.concat([ahora, pd.DataFrame([{"titulo": "D", "categoria": "Y", "precio": 5.0,
                                             "calificacion": 4, "en_stock": True, "url": "https://x.test/d"}])])
    c = comparar(antes, ahora)
    assert c["tipo"].tolist() == ["Cambió precio", "Nuevo", "Retirado"]
    cambio = c.iloc[0]
    assert (cambio["precio_anterior"], cambio["precio_actual"], cambio["diferencia"]) == (10.0, 12.0, 2.0)
    assert cambio["porcentaje"] == 20.0
    assert c.iloc[1]["titulo"] == "D" and c.iloc[2]["titulo"] == "C"


def test_comparar_sin_cambios_devuelve_vacio():
    assert comparar(_df(), _df()).empty


def test_excel_tiene_las_hojas_y_los_datos(tmp_path):
    ruta = str(tmp_path / "r.xlsx")
    escribir_excel(_df(), ruta, comparar(_df(), _df()))
    wb = openpyxl.load_workbook(ruta)
    assert wb.sheetnames == ["Resumen", "Libros", "Cambios"]
    libros = wb["Libros"]
    assert libros["A1"].value == "Título" and libros["A2"].value == "A"
    assert libros["C3"].value == 20.0 and libros["E3"].value == "No"
    assert libros.max_row == 4
    assert wb["Resumen"]["A4"].value == 3                              # 3 libros


def test_el_reporte_se_puede_releer_para_comparar(tmp_path):
    ruta = str(tmp_path / "r.xlsx")
    escribir_excel(_df(), ruta)
    pd.testing.assert_frame_equal(leer_reporte(ruta).reset_index(drop=True), _df(),
                                  check_dtype=False)


def test_leer_reporte_invalido_da_error_claro(tmp_path):
    ruta = str(tmp_path / "malo.xlsx")
    pd.DataFrame({"x": [1]}).to_excel(ruta, sheet_name="Libros", index=False)
    with pytest.raises(ErrorDatos, match="columnas"):
        leer_reporte(ruta)


@pytest.mark.parametrize("palabra,numero", [("One", 1), ("Two", 2), ("Three", 3),
                                             ("Four", 4), ("Five", 5)])
def test_cada_calificacion_se_convierte_bien(palabra, numero):
    html = (f'<article class="product_pod"><p class="star-rating {palabra}"></p>'
            '<h3><a href="a.html" title="T">T</a></h3><p class="price_color">£1.00</p></article>')
    assert parsear_listado(html, BASE + "/", "X")[0][0]["calificacion"] == numero
