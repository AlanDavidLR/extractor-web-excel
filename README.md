# extractor-web-excel

Extrae datos de una página web pública y los entrega en un **reporte de Excel** listo para usar: tabla filtrable, resumen por categoría con gráfica y, si lo pides, una hoja que te dice **qué precios cambiaron, qué productos son nuevos y cuáles ya no están** desde la última vez.

Útil para quien hoy copia y pega precios a mano para vigilar a la competencia, armar un catálogo o seguir un mercado.

> **Demo con [books.toscrape.com](https://books.toscrape.com)**, un sitio creado a propósito para practicar scraping. Antes de usar esta técnica en otra web, revisa sus términos de uso y su `robots.txt`.

📎 **Ejemplos ya generados** (en [`ejemplo/`](ejemplo/)):
- [`libros_ejemplo.xlsx`](ejemplo/libros_ejemplo.xlsx): los 1000 libros del sitio, 50 categorías.
- [`cambios_ejemplo.xlsx`](ejemplo/cambios_ejemplo.xlsx): incluye la hoja *Cambios*. El reporte "anterior" es **simulado** (los precios del sitio de práctica no cambian solos), con cambios inventados a propósito para mostrar la función.

## Qué entrega

| Hoja | Contenido |
|---|---|
| **Resumen** | Libros, categorías, precio medio, % en stock, calificación media, tabla por categoría y gráfica |
| **Libros** | Título, categoría, precio, calificación (1-5), disponibilidad y enlace; con filtros y encabezado fijo |
| **Cambios** *(opcional)* | Cambio de precio (con diferencia y %), productos nuevos y retirados |

## Uso

```bash
pip install -r requirements.txt
python extraer.py                                      # todo el sitio -> libros.xlsx (~1.5 min)
python extraer.py --categoria Travel -o viajes.xlsx    # solo una categoría
python extraer.py --max-paginas 1                      # prueba rápida
python extraer.py --anterior libros_ayer.xlsx          # añade la hoja "Cambios"
```

Para vigilar precios, ejecuta el programa cada semana y pásale el reporte anterior con `--anterior`.

## Buenas maneras con el sitio (importante)

Un extractor mal hecho puede saturar o molestar a un sitio. Este:

- **Lee `robots.txt`** y no pide nada que esté prohibido.
- **Espera entre peticiones** (1 s por defecto; no permite menos de 0.5 s).
- **Se identifica** con un nombre de agente claro, sin disfrazarse de navegador.
- **Solo pide páginas del dominio indicado**; nunca se sale a otros sitios.
- **Reintenta con espera creciente** si el servidor está saturado (429/5xx) y se rinde con un error claro en lugar de insistir.

## Datos fiables

- Los libros sin título o sin precio legible **se omiten y se te avisa cuántos**, en vez de falsear los datos.
- Sin duplicados (cada libro se identifica por su URL).
- Verificado contra el sitio: **1000 libros únicos y 50 categorías**, y el conteo de cada categoría coincide con el que muestra el propio sitio.
- Los precios están en **libras (£)**, tal como los publica el sitio.

## Pruebas

```bash
python -m pytest -q tests      # 34 pruebas, no necesitan internet
```

Las pruebas usan páginas reales guardadas (`tests/fixtures/`) y un servidor simulado. Cubren el análisis del HTML, `robots.txt`, la pausa entre peticiones, los reintentos, el límite de dominio, la paginación, la comparación de cambios y el Excel generado. Se comprobó que fallan si se rompe a propósito cada una de esas reglas.

## Estructura

| Archivo | Qué hace |
|---|---|
| `scraping.py` | Análisis del HTML, cliente educado y recorrido de categorías |
| `salida_excel.py` | Reporte en Excel y comparación contra una extracción anterior |
| `extraer.py` | Línea de comandos |
| `tests/` | Pruebas y páginas de ejemplo |

## Adaptarlo a otra web

Los selectores (`article.product_pod`, `p.price_color`…) están en `parsear_listado` y `parsear_categorias`, aislados del resto. Para otro sitio basta con cambiarlos y ajustar las columnas, siempre que el sitio lo permita.

## Limitaciones

- Está hecho para la estructura de este sitio; cada web nueva necesita sus propios selectores.
- No ejecuta JavaScript: sirve para páginas con el contenido en el HTML (la mayoría de catálogos sencillos).
- No esquiva bloqueos ni protecciones, y no debe usarse para eso.

## Tecnologías

Python · requests · BeautifulSoup · pandas · XlsxWriter · pytest

## Autor

Alan David López Rojas — Ingeniero en Desarrollo de Software. Hecho con asistencia de IA; el diseño, las pruebas y la revisión son del autor.

## Licencia

MIT
