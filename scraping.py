"""scraping.py — Extracción de datos de una web pública (demo: books.toscrape.com).

Tres piezas separadas para poder probarlas sin internet:
  - parsear_*  : convierten HTML en datos (funciones puras).
  - Cliente    : descarga con buenas maneras (robots.txt, pausa, reintentos,
                 identificación clara y solo el dominio indicado).
  - extraer_todo : recorre categorías y páginas y devuelve un DataFrame.

books.toscrape.com es un sitio creado a propósito para practicar scraping.
Antes de usar esto en otra web, revisa sus términos de uso y su robots.txt.
"""
import re
import time
from urllib import robotparser
from urllib.parse import urljoin, urlparse

import pandas as pd
import requests
from bs4 import BeautifulSoup

CALIFICACION = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}
COLUMNAS = ["titulo", "categoria", "precio", "calificacion", "en_stock", "url"]
AGENTE = "extractor-web-excel/1.0 (proyecto educativo de portafolio)"


class ErrorScraping(Exception):
    pass


class PermisoDenegado(ErrorScraping):
    """robots.txt (o el dominio) no permite pedir esa dirección."""


class ErrorHTTP(ErrorScraping):
    pass


class ErrorDatos(ErrorScraping):
    pass


# ---------------------------------------------------------------- análisis
def _precio(texto):
    """'£45.17' o 'Â£45.17' (mala codificación) -> 45.17. None si no hay número."""
    limpio = re.sub(r"[^\d.]", "", texto or "")
    try:
        return float(limpio)
    except ValueError:
        return None


def parsear_listado(html, url_pagina, categoria):
    """Libros de una página de listado.

    Devuelve (libros, url_siguiente_o_None, omitidos). Un libro sin título o sin
    precio legible se omite y se cuenta, en lugar de falsear los datos.
    """
    soup = BeautifulSoup(html, "html.parser")
    libros, omitidos = [], 0
    for art in soup.select("article.product_pod"):
        enlace = art.select_one("h3 a")
        precio = _precio(art.select_one("p.price_color").get_text()) \
            if art.select_one("p.price_color") else None
        if enlace is None or precio is None:
            omitidos += 1
            continue
        estrella = art.select_one("p.star-rating")
        clases = estrella.get("class", []) if estrella else []
        disp = art.select_one("p.availability")
        libros.append({
            "titulo": enlace.get("title") or enlace.get_text(strip=True),
            "categoria": categoria,
            "precio": precio,
            "calificacion": next((CALIFICACION[c] for c in clases if c in CALIFICACION), None),
            "en_stock": bool(disp and "instock" in disp.get("class", [])),
            "url": urljoin(url_pagina, enlace["href"]),
        })
    sig = soup.select_one("li.next a")
    return libros, (urljoin(url_pagina, sig["href"]) if sig else None), omitidos


def parsear_categorias(html, url_base):
    """[(nombre, url)] de la barra lateral, sin la categoría raíz 'Books'."""
    soup = BeautifulSoup(html, "html.parser")
    return [(a.get_text(strip=True), urljoin(url_base, a["href"]))
            for a in soup.select("div.side_categories ul ul li a")]


# ----------------------------------------------------------------- cliente
class Cliente:
    """Descarga páginas con buenas maneras. `sesion`, `dormir` y `reloj` se
    pueden sustituir en las pruebas."""

    def __init__(self, base, espera=1.0, agente=AGENTE, reintentos=3,
                 sesion=None, dormir=time.sleep, reloj=time.monotonic):
        self.base = base.rstrip("/")
        self.host = urlparse(self.base).netloc
        self.espera = espera
        self.agente = agente
        self.reintentos = reintentos
        self.sesion = sesion or requests.Session()
        self._dormir, self._reloj = dormir, reloj
        self._ultimo = None
        self._robots = None

    def _pedir(self, url):
        return self.sesion.get(url, headers={"User-Agent": self.agente}, timeout=20)

    def _cargar_robots(self):
        rp = robotparser.RobotFileParser()
        try:
            r = self._pedir(self.base + "/robots.txt")
        except requests.RequestException as e:
            raise ErrorHTTP("No pude consultar robots.txt; no continúo por prudencia.") from e
        if r.status_code == 200:
            rp.parse(r.content.decode("utf-8", errors="replace").splitlines())
            rp.modified()
        elif r.status_code in (404, 410):
            rp.allow_all = True              # sin robots.txt: no hay restricciones
        elif r.status_code in (401, 403):
            rp.disallow_all = True
        else:
            raise ErrorHTTP(f"robots.txt respondió {r.status_code}; no continúo por prudencia.")
        self._robots = rp

    def permitido(self, url):
        if urlparse(url).netloc != self.host:
            return False
        if self._robots is None:
            self._cargar_robots()
        return self._robots.can_fetch(self.agente, url)

    def get(self, url):
        if not self.permitido(url):
            raise PermisoDenegado(f"No está permitido pedir: {url}")
        for intento in range(self.reintentos):
            if self._ultimo is not None:
                falta = self.espera - (self._reloj() - self._ultimo)
                if falta > 0:
                    self._dormir(falta)
            self._ultimo = self._reloj()
            try:
                r = self._pedir(url)
            except requests.RequestException:
                r = None
            if r is not None and r.status_code == 200:
                return r.content.decode("utf-8", errors="replace")
            if r is not None and r.status_code not in (429, 500, 502, 503, 504):
                raise ErrorHTTP(f"{url} respondió {r.status_code}")
            self._dormir(2 ** intento)       # el servidor está saturado: esperar más
        raise ErrorHTTP(f"No pude descargar {url} tras {self.reintentos} intentos")


# ---------------------------------------------------------------- recorrido
def extraer_todo(cliente, categoria=None, max_paginas=None, progreso=None):
    """Recorre las categorías y devuelve (DataFrame, [advertencias])."""
    inicio = cliente.base + "/"
    todas = parsear_categorias(cliente.get(inicio), inicio)
    cats = todas
    if categoria:
        cats = [c for c in todas if c[0].lower() == categoria.strip().lower()]
        if not cats:
            raise ErrorDatos(f"La categoría '{categoria}' no existe. Disponibles: "
                             + ", ".join(n for n, _ in todas))
    libros, omitidos = {}, 0
    for nombre, url in cats:
        pagina = 0
        while url and (max_paginas is None or pagina < max_paginas):
            items, url_sig, om = parsear_listado(cliente.get(url), url, nombre)
            omitidos += om
            for libro in items:
                libros.setdefault(libro["url"], libro)    # sin duplicados
            pagina += 1
            url = url_sig
        if progreso:
            progreso(f"  {nombre}: {sum(1 for l in libros.values() if l['categoria'] == nombre)} libros")
    avisos = [f"Se omitieron {omitidos} libros sin título o precio legible."] if omitidos else []
    return pd.DataFrame(list(libros.values()), columns=COLUMNAS), avisos
