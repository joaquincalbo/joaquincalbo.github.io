#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Genera la web a partir de datos_web.xlsx.

    python _herramientas/excel_a_web.py              (usa datos_web.xlsx de la raíz)
    python _herramientas/excel_a_web.py otro.xlsx

Escribe, a partir del Excel:
    index.md               la portada
    _pages/<página>.md     una página por cada fila publicada de la pestaña «Páginas»
    _data/navigation.yml   el menú de la barra superior
    _config.yml            solo título, logo, tema de color y datos del autor

GitHub lo ejecuta solo cada vez que se sube un cambio al repositorio
(.github/workflows/publicar-web.yml) y después construye la web con Jekyll.
Para añadir contenido no hace falta tocar este archivo: basta con añadir filas al Excel.
"""

import html
import json
import os
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path
from urllib.parse import quote, unquote, unquote_plus

try:
    import openpyxl
    import yaml
except ImportError:  # pragma: no cover
    sys.exit("Faltan librerías. Instálalas con:  pip install openpyxl pyyaml")

RAIZ = Path(__file__).resolve().parent.parent
EXCEL = "datos_web.xlsx"
DIR_IMAGENES = "assets/images"
DIR_DOCUMENTOS = "assets/documents"
NO_BUSCAR_EN = {".git", ".github", "_site", "vendor", "node_modules", "docs", "test",
                ".jekyll-cache", ".sass-cache", "_herramientas"}
AVISO_GENERADO = "Generado automáticamente desde datos_web.xlsx: no lo edites aquí, cambia el Excel."

avisos = []   # problemas que conviene revisar (salen en el resumen de GitHub)
notas = []    # información (secciones creadas solas, etc.)


def aviso(msg):
    avisos.append(msg)
    print("AVISO:", msg)


def nota(msg):
    notas.append(msg)
    print("nota:", msg)


class ErrorExcel(Exception):
    pass


# ----------------------------------------------------------------------------- utilidades

def norm(s):
    """Texto normalizado para comparar: sin tildes, minúsculas, solo letras y números."""
    s = unicodedata.normalize("NFD", str(s or ""))
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"[^a-z0-9]", "", s.lower())


def slug(s):
    s = unicodedata.normalize("NFD", str(s or ""))
    s = "".join(c for c in s if not unicodedata.combining(c)).lower()
    return re.sub(r"[^a-z0-9]+", "-", s).strip("-")


def texto(v):
    """Valor de una celda como texto limpio."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "Sí" if v else "No"
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, datetime):
        return v.strftime("%d/%m/%Y")
    if isinstance(v, date):
        return v.strftime("%d/%m/%Y")
    s = str(v).replace("\r\n", "\n").replace("\r", "\n").replace(" ", " ")
    s = s.replace("_x000D_", "")
    return s.strip()


def anio(v):
    """Año (número) a partir de un número, una fecha o un texto con un año."""
    if v is None or v == "":
        return None
    if isinstance(v, (datetime, date)):
        return v.year
    if isinstance(v, (int, float)):
        n = int(v)
        if 1900 <= n <= 2200:
            return n
        if 20000 < n < 80000:      # fecha guardada como número de serie de Excel
            return (datetime(1899, 12, 30) + timedelta(days=n)).year
        return None
    m = re.search(r"(19|20|21)\d\d", str(v))
    return int(m.group(0)) if m else None


def es_si(v):
    return norm(v) in {"si", "s", "yes", "y", "x", "true", "1", "verdadero"}


def es_no(v):
    return norm(v) in {"no", "n", "false", "0", "falso", "oculto", "ocultar", "hidden"}


def esc(s):
    return html.escape(str(s or ""), quote=False)


def esc_attr(s):
    return html.escape(str(s or ""), quote=True)


def proteger(s):
    """Evita que Jekyll interprete {{ }} o {% %} escritos en el Excel."""
    if "{{" in s or "{%" in s:
        return "{% raw %}" + s + "{% endraw %}"
    return s


def numero(v):
    try:
        return float(str(v).replace(",", "."))
    except (TypeError, ValueError):
        return None


def ordenar(filas):
    """Por la columna Orden (si la hay); si no, en el orden de las filas del Excel."""
    def clave(f):
        n = numero(f.get("orden"))
        return (0, n, f["_fila"]) if n is not None else (1, 0, f["_fila"])
    return sorted(filas, key=clave)


# ----------------------------------------------------------------------------- lectura del Excel

COLUMNAS = {
    "paginas": {
        "pagina": ["pagina", "direccion", "direccionurl", "url", "clave", "id"],
        "titulo": ["titulo", "tituloenelmenu", "nombre"],
        "diseno": ["diseno", "formato", "plantilla"],
        "menu": ["enelmenu", "menu", "mostrarenelmenu"],
        "orden": ["orden"],
        "publicar": ["publicar", "visible"],
    },
    "secciones": {
        "pagina": ["pagina"],
        "orden": ["orden"],
        "titulo": ["titulo", "titulodelaseccion", "seccion"],
        "tipo": ["tipo", "contenido"],
        "texto": ["texto"],
        "imagen": ["imagen", "foto"],
        "mapa": ["mapa"],
        "publicar": ["publicar", "visible"],
    },
    "listas": {
        "pagina": ["pagina"],
        "seccion": ["seccion"],
        "grupo": ["grupo", "subgrupo", "apartado"],
        "texto": ["texto", "nombre", "titulo"],
        "enlace": ["enlace", "url", "direccion", "archivo"],
        "detalle": ["detalle", "descripcion", "nota"],
        "icono": ["icono"],
        "orden": ["orden"],
        "publicar": ["publicar", "visible"],
    },
    "personas": {
        "nombre": ["nombre"],
        "cargo": ["cargo", "puesto", "categoria"],
        "email": ["email", "correo", "correoelectronico"],
        "enlace": ["enlace", "perfil", "web", "enlacealperfil"],
        "foto": ["foto", "imagen"],
        "orden": ["orden"],
        "publicar": ["publicar", "visible"],
    },
    "antiguos": {
        "nombre": ["nombre"],
        "titulacion": ["titulacion", "papel", "puesto", "cargo", "descripcion", "etapa"],
        "desde": ["desde", "inicio"],
        "hasta": ["hasta", "fin"],
        "publicar": ["publicar", "visible"],
    },
    "proyectos": {
        "inicio": ["inicio", "desde", "ano", "anodeinicio"],
        "fin": ["fin", "hasta", "anodefin"],
        "financiador": ["financiador", "entidad", "financia"],
        "convocatoria": ["convocatoria", "programa", "tipo"],
        "titulo": ["titulo"],
        "referencia": ["referencia", "codigo"],
        "enlace": ["enlace", "web", "url"],
        "publicar": ["publicar", "visible"],
    },
    "galeria": {
        "pagina": ["pagina"],
        "seccion": ["seccion"],
        "imagen": ["imagen", "foto", "archivo"],
        "enlace": ["enlace", "url"],
        "descripcion": ["descripcion", "textoalternativo", "alt", "pie"],
        "orden": ["orden"],
        "publicar": ["publicar", "visible"],
    },
}

NOMBRES_PESTANAS = {
    "general": ["general", "configuracion", "datosgenerales"],
    "paginas": ["paginas", "menu"],
    "secciones": ["secciones"],
    "listas": ["listas", "enlaces"],
    "personas": ["personas", "miembros", "equipo"],
    "antiguos": ["antiguos", "antiguosmiembros", "alumni"],
    "proyectos": ["proyectos"],
    "galeria": ["galeria", "galerias", "imagenes"],
}


def leer_excel(ruta):
    try:
        wb = openpyxl.load_workbook(ruta, data_only=True)
    except FileNotFoundError:
        raise ErrorExcel(f"No encuentro el Excel «{ruta}». Debe estar en la raíz del repositorio con ese nombre.")
    except Exception as e:  # archivo dañado, formato .xls antiguo, etc.
        raise ErrorExcel(f"No he podido abrir «{ruta}» ({e}). Guárdalo como «Libro de Excel (.xlsx)» y vuelve a subirlo.")
    hojas = {norm(ws.title): ws for ws in wb.worksheets}
    datos = {}
    for clave, alias in NOMBRES_PESTANAS.items():
        ws = next((hojas[a] for a in alias if a in hojas), None)
        if ws is None:
            datos[clave] = None
            continue
        datos[clave] = leer_general(ws) if clave == "general" else leer_tabla(ws, clave)
    return datos


def leer_general(ws):
    """Pestaña de dos columnas: Campo | Valor."""
    valores = {}
    for fila in ws.iter_rows(min_row=1):
        if len(fila) < 2:
            continue
        campo, valor = fila[0].value, fila[1].value
        if campo is None or norm(campo) in {"campo", ""}:
            continue
        v = texto(valor)
        if not v and fila[1].hyperlink is not None and fila[1].hyperlink.target:
            v = fila[1].hyperlink.target
        valores[norm(campo)] = v
    return valores


def leer_tabla(ws, clave):
    spec = COLUMNAS[clave]
    cabecera = [norm(c.value) for c in ws[1]]
    columnas = {}
    for campo, alias in spec.items():
        for i, h in enumerate(cabecera):
            if h and h in alias:
                columnas[campo] = i
                break
    filas = []
    for fila in ws.iter_rows(min_row=2):
        d = {"_fila": fila[0].row, "_enlaces": {}}
        vacia = True
        for campo, i in columnas.items():
            if i >= len(fila):
                d[campo] = None
                continue
            celda = fila[i]
            v = celda.value
            d[campo] = v
            if celda.hyperlink is not None and celda.hyperlink.target:
                d["_enlaces"][campo] = celda.hyperlink.target
            if campo not in ("publicar", "orden", "menu", "diseno", "tipo") and texto(v):
                vacia = False
        if not vacia:
            filas.append(d)
    return filas


def visibles(filas):
    return [f for f in (filas or []) if not es_no(f.get("publicar"))]


# ----------------------------------------------------------------------------- archivos, imágenes y enlaces

_indice_archivos = None


def indice_archivos():
    global _indice_archivos
    if _indice_archivos is None:
        _indice_archivos = {}
        for dirpath, dirnames, filenames in os.walk(RAIZ):
            dirnames[:] = [d for d in dirnames if d not in NO_BUSCAR_EN]
            for f in filenames:
                rel = os.path.relpath(os.path.join(dirpath, f), RAIZ).replace(os.sep, "/")
                _indice_archivos.setdefault(f.lower(), []).append(rel)
    return _indice_archivos


def url_de_ruta(rel):
    return "/" + quote(rel.lstrip("/"), safe="/-_.~")


def buscar_archivo(nombre, carpetas, extensiones=()):
    """Busca un archivo por su nombre: primero en las carpetas indicadas y luego en todo el repositorio."""
    nombre = nombre.replace("\\", "/").strip()
    base = nombre.split("/")[-1]
    candidatos = [base] if "." in base else [base + e for e in extensiones] + [base]
    for c in candidatos:
        for carpeta in carpetas:
            if (RAIZ / carpeta / c).is_file():
                return f"{carpeta}/{c}"
    idx = indice_archivos()
    for c in candidatos:
        encontrados = idx.get(c.lower())
        if encontrados:
            preferidos = [p for p in encontrados if any(p.startswith(cp + "/") for cp in carpetas)]
            return sorted(preferidos or encontrados, key=len)[0]
    return None


def es_url(v):
    return bool(re.match(r"^(https?:)?//", v)) or v.lower().startswith(("mailto:", "tel:"))


def resolver_imagen(v, donde):
    v = texto(v)
    if not v or v.startswith("#"):
        return ""
    if es_url(v):
        return v
    if v.lower().startswith("www."):
        return "https://" + v
    if v.startswith("/") and (RAIZ / v.lstrip("/")).is_file():
        return url_de_ruta(v)
    rel = buscar_archivo(v, [DIR_IMAGENES, "assets"], (".jpg", ".png", ".jpeg", ".gif", ".webp", ".svg"))
    if rel:
        return url_de_ruta(rel)
    aviso(f"{donde}: no encuentro la imagen «{v}». Súbela a la carpeta {DIR_IMAGENES} del repositorio.")
    return url_de_ruta(f"{DIR_IMAGENES}/{v.lstrip('/').split('/')[-1]}")


PAGINAS_CONOCIDAS = {}   # norm(clave) -> url, se rellena al leer «Páginas»


def resolver_enlace(v, donde):
    v = texto(v)
    if not v:
        return ""
    if re.fullmatch(r"[^@\s/]+@[^@\s/]+\.[a-z]{2,}", v, re.I):
        return "mailto:" + v
    if es_url(v) or v.startswith("#"):
        return v
    if v.lower().startswith("www."):
        return "https://" + v
    if norm(v) in PAGINAS_CONOCIDAS:
        return PAGINAS_CONOCIDAS[norm(v)]
    if v.startswith("/"):
        if not v.endswith("/") and not (RAIZ / unquote(v.lstrip("/").split("#")[0])).exists():
            aviso(f"{donde}: no encuentro «{v}» en el repositorio.")
        return url_de_ruta(v) if " " in v else v
    rel = buscar_archivo(v, [DIR_DOCUMENTOS, DIR_IMAGENES, "assets"])
    if rel:
        return url_de_ruta(rel)
    if "." not in v.split("/")[-1] and "/" not in v:
        aviso(f"{donde}: «{v}» no es una dirección web ni una página de la pestaña Páginas.")
        return "/" + slug(v) + "/"
    aviso(f"{donde}: no encuentro el archivo «{v}». Súbelo a la carpeta {DIR_DOCUMENTOS} del repositorio.")
    return url_de_ruta(f"{DIR_DOCUMENTOS}/{v.split('/')[-1]}")


def enlace_html(url, contenido):
    if not url:
        return contenido
    # las direcciones externas y los archivos (PDF, presentaciones…) se abren en otra pestaña
    nueva = url.startswith(("http://", "https://", "//", "/assets/"))
    extra = ' target="_blank" rel="noopener"' if nueva else ""
    return f'<a href="{esc_attr(url)}"{extra}>{contenido}</a>'


MD_ENLACE = re.compile(r"\[([^\]\n]+)\]\(([^)\s]+)\)")
URL_SUELTA = re.compile(r"(?<![\w\"'=(<>/])((?:https?://|www\.)[^\s<>()\"']*[^\s<>()\"'.,;:!?])")


def con_enlaces(s, donde="texto"):
    """Convierte [texto](enlace) y las direcciones sueltas en enlaces."""
    def sueltas(t):
        return URL_SUELTA.sub(lambda m: enlace_html(resolver_enlace(m.group(1), donde), m.group(1)), t)
    out, pos = [], 0
    for m in MD_ENLACE.finditer(s):
        out.append(sueltas(s[pos:m.start()]))
        out.append(enlace_html(resolver_enlace(m.group(2), donde), m.group(1)))
        pos = m.end()
    out.append(sueltas(s[pos:]))
    return "".join(out)


def markdown_de_texto(s, donde):
    """Texto del Excel -> Markdown: saltos de línea, párrafos, viñetas y enlaces."""
    lineas = texto(s).split("\n")
    out, previa = [], None
    for linea in lineas:
        linea = linea.rstrip()
        if not linea.strip():
            if previa != "blanco":
                out.append("")
            previa = "blanco"
            continue
        m = re.match(r"^\s*[-•·*]\s+(.*)$", linea)
        if m:
            if previa == "p":
                out.append("")
            out.append("- " + con_enlaces(m.group(1).strip(), donde))
            previa = "li"
        else:
            if previa == "li":
                out.append("")
            if previa == "p":
                out[-1] += "  "          # salto de línea dentro del párrafo
            out.append(con_enlaces(linea.strip(), donde))
            previa = "p"
    return proteger("\n".join(out).strip("\n"))


ICONOS = {
    "google": "fab fa-google", "googlescholar": "fab fa-google", "scholar": "fab fa-google",
    "researchgate": "fab fa-researchgate", "scopus": "fas fa-flask", "orcid": "fab fa-orcid",
    "github": "fab fa-github", "gitlab": "fab fa-gitlab", "linkedin": "fab fa-linkedin",
    "twitter": "fab fa-twitter", "x": "fab fa-twitter", "youtube": "fab fa-youtube",
    "email": "fas fa-envelope", "correo": "fas fa-envelope", "telefono": "fas fa-phone",
    "web": "fas fa-link", "enlace": "fas fa-link", "pdf": "fas fa-file-pdf",
    "documento": "fas fa-file-alt", "presentacion": "fas fa-file-powerpoint",
    "powerpoint": "fas fa-file-powerpoint", "libro": "fas fa-book", "video": "fas fa-video",
    "codigo": "fas fa-code", "datos": "fas fa-database", "universidad": "fas fa-university",
    "ubicacion": "fas fa-map-marker-alt", "noticia": "fas fa-newspaper", "premio": "fas fa-award",
}


def icono(v, donde):
    v = texto(v)
    if not v:
        return ""
    if re.match(r"^fa[bsrl]?\s+fa-", v):
        return v
    if norm(v) in ICONOS:
        return ICONOS[norm(v)]
    aviso(f"{donde}: icono «{v}» desconocido (se muestra sin icono).")
    return ""


# ----------------------------------------------------------------------------- piezas de cada sección

def linea_de_lista(f, donde):
    t = texto(f.get("texto"))
    enlace = texto(f.get("enlace")) or f["_enlaces"].get("enlace") or f["_enlaces"].get("texto") or ""
    url = resolver_enlace(enlace, donde)
    partes = []
    ic = icono(f.get("icono"), donde)
    if ic:
        partes.append(f'<i class="{ic}"></i> ')
    if url:
        partes.append(enlace_html(url, t or esc(enlace)))
    else:
        partes.append(con_enlaces(t, donde))
    d = texto(f.get("detalle"))
    if d:
        partes.append((" " if d[0] in "([,;–—-" else ": ") + con_enlaces(d, donde))
    return proteger("".join(partes))


def bloque_lista(filas, viñetas, donde):
    grupos = {}          # grupo -> filas, en el orden en que aparece cada grupo
    for f in ordenar(filas):
        grupos.setdefault(texto(f.get("grupo")), []).append(f)
    trozos = []
    for g, fs in grupos.items():
        lineas = [linea_de_lista(f, f"{donde}, fila {f['_fila']}") for f in fs]
        cuerpo = "\n".join("- " + l for l in lineas) if viñetas else "  \n".join(lineas)
        if g:
            etiqueta = g if g.endswith(":") else g + ":"
            trozos.append(proteger(esc(etiqueta)) + "\n\n" + cuerpo)
        else:
            trozos.append(cuerpo)
    return "\n\n".join(trozos)


def bloque_antiguos(filas, nota_texto):
    def periodo(f):
        a, b = anio(f.get("desde")), anio(f.get("hasta"))
        if a and b:
            return f"{a}-{b}" if a != b else str(a)
        return str(a or b or texto(f.get("hasta")) or texto(f.get("desde")))
    # los más recientes primero (por año de fin); si coincide, como estén en el Excel
    def reciente(f):
        fin = anio(f.get("hasta"))
        return fin if fin else (9999 if anio(f.get("desde")) else 0)
    filas = sorted(filas, key=lambda f: (-reciente(f), f["_fila"]))
    lineas = []
    for f in filas:
        desc = ", ".join(x for x in [texto(f.get("titulacion")), periodo(f)] if x)
        linea = f"· {esc(texto(f.get('nombre')))}"
        if desc:
            linea += f' - <span style="color:salmon">{esc(desc)}</span>'
        lineas.append(linea)
    out = '<p style="font-size:0.8em">\n' + "<br>\n".join(lineas) + "\n</p>"
    if nota_texto:
        out += '\n\n<p style="font-size:0.8em; color:salmon">' + con_enlaces(texto(nota_texto), "Antiguos").replace("\n", "<br>") + "</p>"
    return proteger(out)


def bloque_proyectos(filas, donde):
    filas = sorted(filas, key=lambda f: (-(anio(f.get("inicio")) or 0), -(anio(f.get("fin")) or 0), f["_fila"]))
    items = []
    for f in filas:
        a, b = anio(f.get("inicio")), anio(f.get("fin"))
        periodo = f"{a}-{b}" if a and b and a != b else (f"{a}-" if a and not b else str(a or b or ""))
        cab = " ".join(x for x in [periodo, texto(f.get("financiador"))] if x)
        if texto(f.get("convocatoria")):
            cab += f" ({texto(f.get('convocatoria'))})"
        titulo = texto(f.get("titulo"))
        url = resolver_enlace(texto(f.get("enlace")) or f["_enlaces"].get("titulo", ""), f"{donde}, fila {f['_fila']}")
        lineas = [cab.strip()]
        if titulo:
            lineas.append('"' + enlace_html(url, esc(titulo)) + '"')
        if texto(f.get("referencia")):
            lineas.append(esc(texto(f.get("referencia"))))
        lineas = [l for l in lineas if l]
        items.append("- " + "  \n  ".join(lineas))
    return proteger("\n  \n".join(items))


def mapa_html(v, texto_seccion, donde):
    v = texto(v)
    if not v or es_no(v):
        return ""
    consulta = None
    if v.lower().startswith("<iframe"):
        m = re.search(r'src=["\']([^"\']+)', v)
        src = html.unescape(m.group(1)) if m else ""
    elif es_si(v):
        consulta = ", ".join(l.strip() for l in texto(texto_seccion).split("\n") if l.strip())
        src = ""
    elif v.startswith("http"):
        if "/maps/embed" in v or "output=embed" in v:
            src = v
        else:
            m = re.search(r"/maps/place/([^/@?]+)", v)
            consulta = unquote_plus(m.group(1)) if m else None
            if not consulta:
                aviso(f"{donde}: el enlace del mapa no se puede insertar. En Google Maps usa «Compartir → Insertar un mapa» "
                      "y copia el enlace, o escribe la dirección en la celda.")
                consulta = ", ".join(l.strip() for l in texto(texto_seccion).split("\n") if l.strip())
            src = ""
    else:
        consulta, src = v, ""
    if consulta:
        src = "https://www.google.com/maps?q=" + quote(consulta) + "&output=embed"
    if not src:
        return ""
    return ('<div class="map-responsive">\n'
            f'<iframe src="{esc_attr(src)}" width="600" height="450" frameborder="0" style="border:0" '
            'allowfullscreen loading="lazy"></iframe>\n</div>')


# ----------------------------------------------------------------------------- construcción de la web

TIPOS = {
    "texto": "texto", "parrafo": "texto",
    "lista": "lista", "listaconvinetas": "lista", "vinetas": "lista", "conviñetas": "lista",
    "listasinvinetas": "lineas", "sinvinetas": "lineas", "lineas": "lineas", "enlaces": "lineas",
    "galeria": "galeria", "galeriadeimagenes": "galeria", "imagenes": "galeria",
    "carrusel": "carrusel", "carousel": "carrusel", "carrousel": "carrusel",
    "personas": "personas", "miembros": "personas", "equipo": "personas",
    "antiguosmiembros": "antiguos", "antiguos": "antiguos", "alumni": "antiguos",
    "proyectos": "proyectos",
}

DISENOS = {"conperfil": "perfil", "perfil": "perfil", "sinperfil": "normal", "normal": "normal",
           "anchocompleto": "ancho", "completo": "ancho", "splash": "ancho", "portada": "ancho"}

CLAVES_INICIO = {"inicio", "home", "portada", "index"}


def construir(datos):
    g = datos.get("general") or {}
    if datos.get("paginas") is None:
        raise ErrorExcel("Falta la pestaña «Páginas» en el Excel (no cambies los nombres de las pestañas).")

    def gen(*claves):
        for c in claves:
            if g.get(c):
                return g[c]
        return ""

    # ---------- páginas ----------
    paginas, vistas, ocultas = [], set(), set()
    for f in ordenar(datos["paginas"]):
        clave_txt = texto(f.get("pagina"))
        if not clave_txt:
            aviso(f"Páginas, fila {f['_fila']}: falta la columna «Página» (el nombre corto de la dirección).")
            continue
        externo = es_url(clave_txt) or clave_txt.lower().startswith("www.")
        k = "inicio" if norm(clave_txt) in CLAVES_INICIO else (clave_txt if externo else slug(clave_txt))
        if norm(k) in vistas:
            aviso(f"Páginas, fila {f['_fila']}: la página «{clave_txt}» está repetida; uso solo la primera.")
            continue
        if es_no(f.get("publicar")) and k != "inicio":
            ocultas.add(norm(k))
            continue
        vistas.add(norm(k))
        diseno = DISENOS.get(norm(f.get("diseno")), "ancho" if k == "inicio" else "perfil")
        if texto(f.get("diseno")) and norm(f.get("diseno")) not in DISENOS:
            aviso(f"Páginas, fila {f['_fila']}: diseño «{texto(f.get('diseno'))}» desconocido; uso «Con perfil».")
        url = "/" if k == "inicio" else (resolver_enlace(clave_txt, "Páginas") if externo else f"/{k}/")
        p = {"clave": k, "norm": norm(k), "titulo": texto(f.get("titulo")) or clave_txt, "diseno": diseno,
             "menu": (not es_no(f.get("menu"))) if k != "inicio" else es_si(f.get("menu")),
             "externo": externo, "url": url, "secciones": [], "fila": f["_fila"]}
        paginas.append(p)
        if not externo:
            PAGINAS_CONOCIDAS[norm(k)] = url
            PAGINAS_CONOCIDAS[norm(clave_txt)] = url
    if not any(p["clave"] == "inicio" for p in paginas):
        paginas.insert(0, {"clave": "inicio", "norm": "inicio", "titulo": "Home", "diseno": "ancho", "menu": False,
                           "externo": False, "url": "/", "secciones": [], "fila": 0})
    por_clave = {p["norm"]: p for p in paginas if not p["externo"]}

    def pagina_de(f, hoja):
        v = texto(f.get("pagina"))
        n = "inicio" if norm(v) in CLAVES_INICIO else norm(slug(v))
        if not v:
            aviso(f"{hoja}, fila {f['_fila']}: falta la columna «Página»; no sé dónde ponerla.")
            return None
        if n in ocultas:        # página con Publicar = No: su contenido tampoco sale
            return None
        if n not in por_clave:
            aviso(f"{hoja}, fila {f['_fila']}: la página «{v}» no está en la pestaña Páginas (o no se publica).")
            return None
        return por_clave[n]

    # ---------- secciones ----------
    for f in ordenar(visibles(datos.get("secciones"))):
        p = pagina_de(f, "Secciones")
        if not p:
            continue
        tipo_txt = texto(f.get("tipo"))
        tipo = TIPOS.get(norm(tipo_txt), "texto")
        if tipo_txt and norm(tipo_txt) not in TIPOS:
            aviso(f"Secciones, fila {f['_fila']}: tipo «{tipo_txt}» desconocido; la trato como «Texto».")
        p["secciones"].append({"titulo": texto(f.get("titulo")), "tipo": tipo, "texto": f.get("texto"),
                               "imagen": f.get("imagen"), "mapa": f.get("mapa"), "fila": f["_fila"],
                               "items": [], "imagenes": []})

    def buscar_seccion(p, nombre, tipos, crear_tipo, hoja, fila):
        n = norm(nombre)
        for s in p["secciones"]:
            if norm(s["titulo"]) == n and s["tipo"] in tipos:
                return s
        if not n:   # sin nombre de sección: la primera de ese tipo
            for s in p["secciones"]:
                if s["tipo"] in tipos and not s["titulo"]:
                    return s
            for s in p["secciones"]:
                if s["tipo"] in tipos:
                    return s
        s = {"titulo": texto(nombre), "tipo": crear_tipo, "texto": "", "imagen": "", "mapa": "",
             "fila": None, "items": [], "imagenes": []}
        p["secciones"].append(s)
        nota(f"{hoja}, fila {fila}: la sección «{texto(nombre) or '(sin título)'}» no estaba en la pestaña Secciones; "
             f"la he añadido al final de la página «{p['titulo']}».")
        return s

    for f in visibles(datos.get("listas")):
        p = pagina_de(f, "Listas")
        if p:
            s = buscar_seccion(p, f.get("seccion"), ("lista", "lineas", "texto"), "lista", "Listas", f["_fila"])
            if s["tipo"] == "texto":
                s["tipo"] = "lista"
            s["items"].append(f)

    for f in visibles(datos.get("galeria")):
        p = pagina_de(f, "Galería")
        if p:
            s = buscar_seccion(p, f.get("seccion"), ("galeria", "carrusel"), "galeria", "Galería", f["_fila"])
            s["imagenes"].append(f)

    personas = ordenar(visibles(datos.get("personas")))
    antiguos = visibles(datos.get("antiguos"))
    proyectos = visibles(datos.get("proyectos"))

    # ---------- escribir ----------
    salida = {}
    for p in paginas:
        if p["externo"]:
            continue
        salida[p["clave"]] = pagina_markdown(p, gen, personas, antiguos, proyectos)

    navegacion = {"main": [{"title": p["titulo"], "url": p["url"]} for p in paginas if p["menu"]]}

    autor = {
        "name": gen("nombre"),
        "avatar": resolver_imagen(gen("fotodeperfil", "foto", "avatar"), "General, Foto de perfil").lstrip("/"),
        "bio": "<br>".join(l.strip() for l in gen("presentacion", "bio").split("\n")),
        "location": gen("ubicacion", "lugar"),
        "email": gen("email", "correo", "correoelectronico"),
    }
    sitio = {
        "title": gen("titulodelaweb", "titulo"),
        "description": gen("descripcionparabuscadores", "descripcion"),
        "name": gen("nombre"),
        "logo": resolver_imagen(gen("logo"), "General, Logo"),
        "minimal_mistakes_skin": norm(gen("temadecolor", "tema")) or "",
    }
    pieles = {"default", "air", "aqua", "contrast", "dark", "dirt", "neon", "mint", "plum", "sunrise"}
    if sitio["minimal_mistakes_skin"] and sitio["minimal_mistakes_skin"] not in pieles:
        aviso(f"General: tema de color «{gen('temadecolor', 'tema')}» desconocido; uso «dark».")
        sitio["minimal_mistakes_skin"] = "dark"
    sitio = {k: v for k, v in sitio.items() if v}   # si una celda de General queda vacía, se deja lo que había
    resumen = {"paginas": paginas, "personas": len(personas), "antiguos": len(antiguos), "proyectos": len(proyectos)}
    return salida, navegacion, sitio, autor, resumen


def pagina_markdown(p, gen, personas, antiguos, proyectos):
    front = {}
    if p["clave"] != "inicio":
        front["title"] = p["titulo"]
    front["layout"] = "splash" if p["diseno"] == "ancho" else "single"
    if p["clave"] != "inicio":
        front["permalink"] = p["url"]
    if p["diseno"] == "perfil":
        front["author_profile"] = True
    cuerpo = []
    if p["clave"] == "inicio":
        t, img, frase = gen("portadatitulo"), gen("portadaimagen"), gen("portadafrase")
        portada = []
        if t:
            portada.append(f'<span style="font-size:1.5em;"><b>{proteger(esc(t))}</b></span>')
        if img:
            portada.append(f"![]({resolver_imagen(img, 'General, Portada: imagen')})")
        if frase:
            portada.append(f'<span style="color:{gen("portadacolordelafrase") or "#588286"}"><em>{proteger(esc(frase))}</em></span>')
        if portada:
            cuerpo.append("\n\n".join(portada))

    n_gal, n_fil = 0, 0
    for s in p["secciones"]:
        donde = f"Secciones, fila {s['fila']}" if s["fila"] else f"página {p['titulo']}"
        trozos = []
        if s["titulo"]:
            trozos.append("## " + proteger(s["titulo"]))
        if s["texto"] and s["tipo"] != "antiguos":
            trozos.append(markdown_de_texto(s["texto"], donde))
        if texto(s["imagen"]):
            trozos.append(f"![]({resolver_imagen(s['imagen'], donde)})")
        tipo = s["tipo"]
        if tipo in ("lista", "lineas") and s["items"]:
            trozos.append(bloque_lista(s["items"], tipo == "lista", f"Listas ({p['titulo']} / {s['titulo'] or 'sin título'})"))
        elif tipo in ("lista", "lineas"):
            if s["fila"]:
                nota(f"{donde}: la lista «{s['titulo']}» no tiene filas en la pestaña Listas.")
        elif tipo in ("galeria", "carrusel"):
            imgs = []
            for f in ordenar(s["imagenes"]):
                src = resolver_imagen(f.get("imagen"), f"Galería, fila {f['_fila']}")
                if not src:
                    continue
                enlace = texto(f.get("enlace")) or f["_enlaces"].get("imagen", "")
                imgs.append((src, resolver_enlace(enlace, f"Galería, fila {f['_fila']}") if enlace else src,
                             texto(f.get("descripcion"))))
            if not imgs:
                nota(f"{donde}: la galería no tiene imágenes en la pestaña Galería.")
            elif tipo == "galeria":
                n_gal += 1
                clave = "gallery" if n_gal == 1 else f"gallery{n_gal}"
                front[clave] = [{"url": e, "image_path": i, "alt": d, "title": d} if d else
                                {"url": e, "image_path": i, "alt": ""} for i, e, d in imgs]
                trozos.append("{% include gallery %}" if n_gal == 1 else f'{{% include gallery id="{clave}" %}}')
            else:
                front.setdefault("carousels", []).append({"images": [{"image": i} for i, _, _ in imgs]})
                n = len(front["carousels"])
                trozos.append(f'{{% include carousel.html height="50" unit="%" duration="3" number="{n}" %}}')
        elif tipo == "personas":
            if personas:
                n_fil += 1
                clave = "feature_row" if n_fil == 1 else f"feature_row{n_fil}"
                filas = []
                for f in personas:
                    d = f"Personas, fila {f['_fila']}"
                    nombre = esc(texto(f.get("nombre")))
                    url = resolver_enlace(texto(f.get("enlace")) or f["_enlaces"].get("nombre", ""), d)
                    exc = enlace_html(url, nombre)
                    if texto(f.get("cargo")):
                        exc += "<br>" + esc(texto(f.get("cargo")))
                    if texto(f.get("email")):
                        exc += "<br><sub>" + esc(texto(f.get("email"))) + "</sub>"
                    item = {}
                    foto = resolver_imagen(f.get("foto"), d)
                    if foto:
                        item["image_path"] = foto
                        item["alt"] = texto(f.get("nombre"))
                    else:
                        aviso(f"{d}: «{texto(f.get('nombre'))}» no tiene foto.")
                    item["excerpt"] = exc
                    filas.append(item)
                front[clave] = filas
                trozos.append("{% include feature_row %}" if n_fil == 1 else f'{{% include feature_row id="{clave}" %}}')
        elif tipo == "antiguos":
            if antiguos:
                trozos.append(bloque_antiguos(antiguos, s["texto"]))
        elif tipo == "proyectos":
            if proyectos:
                trozos.append(bloque_proyectos(proyectos, "Proyectos"))
        mapa = mapa_html(s["mapa"], s["texto"], donde)
        if mapa:
            trozos.append(mapa)
        if trozos:
            cuerpo.append("\n\n".join(trozos))

    cuerpo = [c for c in cuerpo if c]
    if p["diseno"] == "ancho":      # pequeño margen superior, como en las páginas a ancho completo originales
        if cuerpo and not cuerpo[0].startswith(("#", "{%", "<div", "<p", "- ", "![")):
            cuerpo[0] = "<br>\n" + cuerpo[0]
        else:
            cuerpo.insert(0, "<br>")
    fm = yaml.safe_dump(front, allow_unicode=True, sort_keys=False, width=100000, default_flow_style=False)
    return f"---\n# {AVISO_GENERADO}\n{fm}---\n\n" + "\n\n\n".join(cuerpo) + "\n"


# ----------------------------------------------------------------------------- _config.yml

def valor_yaml(v):
    if v is None or v == "":
        return ""
    return json.dumps(v, ensure_ascii=False)


def fijar_clave(lineas, clave, valor, desde=0, hasta=None, sangria=""):
    hasta = len(lineas) if hasta is None else hasta
    patron = re.compile(r"^" + re.escape(sangria) + re.escape(clave) + r"(\s*):\s*(.*)$")
    for i in range(desde, hasta):
        m = patron.match(lineas[i])
        if m:
            resto = m.group(2)
            comentario = ""
            mc = re.match(r'^("(?:[^"\\]|\\.)*"|\'[^\']*\'|[^#]*?)\s*(#.*)?$', resto)
            if mc and mc.group(2):
                comentario = " " + mc.group(2)
            nuevo = f"{sangria}{clave}{m.group(1)}: {valor_yaml(valor)}".rstrip() + comentario
            lineas[i] = nuevo
            return True
    return False


def actualizar_config(ruta, sitio, autor):
    original = ruta.read_text(encoding="utf-8")
    lineas = original.split("\n")
    for k, v in sitio.items():
        if not fijar_clave(lineas, k, v):
            lineas.insert(0, f"{k}: {valor_yaml(v)}")
    ini = next((i for i, l in enumerate(lineas) if re.match(r"^author\s*:\s*$", l)), None)
    if ini is None:
        lineas += ["", "author:"]
        ini = len(lineas) - 1
    fin = ini + 1
    while fin < len(lineas) and (not lineas[fin].strip() or lineas[fin].startswith((" ", "\t", "#"))):
        fin += 1
    for k, v in autor.items():
        if not fijar_clave(lineas, k, v, ini + 1, fin, sangria="  "):
            lineas.insert(ini + 1, f"  {k:<16} : {valor_yaml(v)}")
            fin += 1
    nuevo = "\n".join(lineas)
    yaml.safe_load(nuevo)   # comprobación: debe seguir siendo YAML válido
    if nuevo != original:
        ruta.write_text(nuevo, encoding="utf-8")


# ----------------------------------------------------------------------------- principal

def escribir(ruta, contenido):
    ruta.parent.mkdir(parents=True, exist_ok=True)
    if not ruta.exists() or ruta.read_text(encoding="utf-8") != contenido:
        ruta.write_text(contenido, encoding="utf-8")


def resumen_markdown(resumen):
    lineas = ["## Web generada desde datos_web.xlsx", ""]
    lineas.append("| Página | Dirección | En el menú | Secciones |")
    lineas.append("|---|---|---|---|")
    for p in resumen["paginas"]:
        lineas.append(f"| {p['titulo']} | {p['url']} | {'Sí' if p['menu'] else 'No'} | "
                      f"{', '.join(s['titulo'] or s['tipo'] for s in p['secciones']) or '—'} |")
    lineas += ["", f"Personas: {resumen['personas']} · Antiguos miembros: {resumen['antiguos']} · "
                   f"Proyectos: {resumen['proyectos']}", ""]
    if avisos:
        lineas += ["### ⚠️ Revisa", ""] + [f"- {a}" for a in avisos] + [""]
    if notas:
        lineas += ["### Notas", ""] + [f"- {n}" for n in notas] + [""]
    if not avisos:
        lineas.append("✅ Sin avisos.")
    return "\n".join(lineas) + "\n"


def main(argv):
    ruta_excel = Path(argv[1]) if len(argv) > 1 else RAIZ / EXCEL
    if not ruta_excel.is_absolute():
        ruta_excel = (Path.cwd() / ruta_excel).resolve()
    try:
        datos = leer_excel(ruta_excel)
        salida, navegacion, sitio, autor, resumen = construir(datos)
    except ErrorExcel as e:
        print("ERROR:", e)
        if os.environ.get("GITHUB_STEP_SUMMARY"):
            with open(os.environ["GITHUB_STEP_SUMMARY"], "a", encoding="utf-8") as fh:
                fh.write(f"## ❌ No se ha podido generar la web\n\n{e}\n\nLa versión anterior de la web sigue publicada.\n")
        return 1

    # páginas: se rehacen todas (el Excel manda)
    carpeta = RAIZ / "_pages"
    carpeta.mkdir(exist_ok=True)
    nuevas = {f"{k}.md" for k in salida if k != "inicio"}
    for viejo in list(carpeta.glob("*.md")) + list(carpeta.glob("*.html")):
        if viejo.name not in nuevas:
            viejo.unlink()
    for k, contenido in salida.items():
        escribir(RAIZ / "index.md" if k == "inicio" else carpeta / f"{k}.md", contenido)

    nav = f"# {AVISO_GENERADO}\n" + yaml.safe_dump(navegacion, allow_unicode=True, sort_keys=False, width=100000)
    escribir(RAIZ / "_data" / "navigation.yml", nav)
    actualizar_config(RAIZ / "_config.yml", sitio, autor)

    texto_resumen = resumen_markdown(resumen)
    print()
    print(texto_resumen)
    if os.environ.get("GITHUB_STEP_SUMMARY"):
        with open(os.environ["GITHUB_STEP_SUMMARY"], "a", encoding="utf-8") as fh:
            fh.write(texto_resumen)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
