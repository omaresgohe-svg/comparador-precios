"""
Comparador de precios - prototipo
Consulta una lista fija de productos en Olimpica y Falabella (Colombia), suma
los precios anotados a mano de otras tiendas y genera un Excel con el comparativo.

Instalar:  pip install requests beautifulsoup4 openpyxl
Ejecutar:  python comparador_precios.py

Como se consulta cada tienda:
- Olimpica:  catalogo VTEX con un solo parametro y UNA sola palabra. Su
             robots.txt excluye las URL que contienen "&" o "%", y la tienda
             rechaza (400) las busquedas con espacio.
- Falabella: JSON incluido en la pagina de busqueda (__NEXT_DATA__).
             Tambien trae lo que Homecenter vende alli.
- Otras (Exito, Alkosto...): bloquean o no permiten la consulta automatica.
             Sus precios se anotan a mano en precios_manuales.csv, que el
             script crea la primera vez. Se ignoran a los DIAS_VIGENCIA dias.
"""
import csv
import json
import os
import re
import time
import unicodedata
from datetime import datetime

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

PAUSA = 3  # segundos entre consultas
DIAS_VIGENCIA = 7  # antiguedad maxima de un precio manual
MANUALES = "precios_manuales.csv"
HEADERS = {"User-Agent": "Mozilla/5.0 (comparador de precios personal)",
           "Accept-Language": "es-CO,es;q=0.9"}

# --------------------------------------------------------------------------
# PRODUCTOS. Los patrones se comparan con el nombre en minusculas y sin tildes.
#   base:     deben aparecer todos; si falta alguno, la oferta se descarta
#   confirma: basta con uno para marcar "Coincide"; si no hay, queda "Revisar"
#   excluye:  si aparece alguno, la oferta se descarta
# --------------------------------------------------------------------------
PRODUCTOS = [
    {
        "nombre": "Samsung Galaxy A56 5G 256 GB / 8 GB RAM",
        "busqueda": "samsung galaxy a56",
        "busqueda_olimpica": "a56",
        "base": [r"\ba56\b", r"256"],
        "confirma": [r"\b8 ?(gb|ram)", r"\b8 ?\+ ?256", r"sm-a566e\w*ltc"],
        "excluye": [r"\b12 ?(gb|ram)", r"\b12 ?\+ ?256", r"buds", r"funda", r"estuche",
                    r"vidrio", r"protector", r"reacondicionado", r"combo"],
    },
    {
        "nombre": "Lavadora LG 19 kg WT19MVTB",
        "busqueda": "WT19MVTB",
        "base": [r"wt19mvtb"],
        "confirma": [r"wt19mvtb"],
        "excluye": [r"repuesto", r"filtro", r"forro", r"tarjeta"],
    },
    {
        "nombre": "Freidora de aire Oster 4 L manual CKSTAF401MDF",
        "busqueda": "CKSTAF401MDF",
        "busqueda_olimpica": "diamondforce",
        "base": [r"freidora", r"\b4 ?(l|lt|lts|litros)\b|ckstaf401"],
        "confirma": [r"ckstaf401", r"manual.*diamond ?force", r"diamond ?force.*manual"],
        "excluye": [r"digital", r"3[.,]8", r"repuesto", r"canasta para", r"papel"],
    },
]


# ----------------------------- utilidades ---------------------------------
def normalizar(texto):
    texto = unicodedata.normalize("NFD", str(texto or "").lower())
    return "".join(c for c in texto if unicodedata.category(c) != "Mn")


def a_numero(valor):
    """1812000.0, '1812000', '1812000.00', '1.812.000' o '$ 1.812.000' -> 1812000"""
    if isinstance(valor, (int, float)):
        return int(round(valor)) or None
    texto = re.sub(r"[^\d.,]", "", str(valor or ""))
    texto = re.sub(r"[.,]\d{1,2}$", "", texto)      # decimales
    texto = re.sub(r"[.,]", "", texto)              # separador de miles
    return int(texto) or None if texto else None


def clasificar(nombre, producto):
    """'Coincide', 'Revisar' o None si se descarta."""
    n = normalizar(nombre)
    if any(re.search(p, n) for p in producto["excluye"]):
        return None
    if not all(re.search(p, n) for p in producto["base"]):
        return None
    return "Coincide" if any(re.search(p, n) for p in producto["confirma"]) else "Revisar"


def descargar(url, params=None):
    time.sleep(PAUSA)
    r = requests.get(url, params=params, headers=HEADERS, timeout=30)
    r.raise_for_status()
    return r


def recorrer(obj):
    """Entrega todos los diccionarios contenidos en un JSON."""
    if isinstance(obj, dict):
        yield obj
        for v in obj.values():
            yield from recorrer(v)
    elif isinstance(obj, list):
        for v in obj:
            yield from recorrer(v)


def oferta(tienda, nombre, vendedor, precio, antes, tarjeta, disponible, url):
    if antes and precio and antes <= precio:
        antes = None
    return {"tienda": tienda, "nombre": nombre, "vendedor": vendedor, "precio": precio,
            "antes": antes, "tarjeta": tarjeta, "disponible": disponible, "url": url}


# ------------------------------ conectores --------------------------------
def ofertas_json_ld(html, tienda, url):
    """Datos de producto schema.org, presentes en muchas tiendas."""
    salida = []
    for tag in BeautifulSoup(html, "html.parser").find_all("script", type="application/ld+json"):
        try:
            datos = json.loads(tag.string or "")
        except ValueError:
            continue
        for d in recorrer(datos):
            if d.get("@type") not in ("Product", ["Product"]):
                continue
            ofs = d.get("offers") or []
            ofs = ofs if isinstance(ofs, list) else [ofs]
            for o in ofs:
                internas = o.get("offers")
                if isinstance(internas, dict):
                    internas = [internas]
                for x in internas or [o]:
                    vendedor = x.get("seller") or {}
                    vendedor = vendedor.get("name", "") if isinstance(vendedor, dict) else str(vendedor)
                    precio = a_numero(x.get("price") or x.get("lowPrice") or o.get("lowPrice"))
                    disp = "InStock" in str(x.get("availability", "InStock")) and bool(precio)
                    salida.append(oferta(tienda, d.get("name", ""), vendedor, precio,
                                         a_numero(x.get("listPrice")), None, disp, url))
    return salida


def leer_vtex(datos, tienda):
    salida = []
    for p in datos:
        for item in p.get("items", []):
            for s in item.get("sellers", []):
                c = s.get("commertialOffer", {})
                precio = a_numero(c.get("Price"))
                salida.append(oferta(tienda, p.get("productName", ""), s.get("sellerName", ""), precio,
                                     a_numero(c.get("ListPrice")), None,
                                     bool(precio) and c.get("AvailableQuantity", 0) > 0, p.get("link", "")))
    return salida


def olimpica(producto):
    texto = producto.get("busqueda_olimpica", producto["busqueda"])
    if " " in texto:
        raise ValueError("busqueda_olimpica debe ser una sola palabra")
    r = descargar("https://www.olimpica.com/api/catalog_system/pub/products/search", {"ft": texto})
    return leer_vtex(r.json(), "Olímpica")


def leer_falabella(html, url_busqueda):
    tag = BeautifulSoup(html, "html.parser").find("script", id="__NEXT_DATA__")
    if tag is None:
        raise ValueError("no aparece __NEXT_DATA__ (cambio en la página o bloqueo)")
    salida, vistos = [], set()
    for d in recorrer(json.loads(tag.string)):
        if not (d.get("displayName") and isinstance(d.get("prices"), list)):
            continue
        clave = d.get("skuId") or d.get("productId") or d.get("url")
        if clave in vistos:
            continue
        vistos.add(clave)
        vigentes, tachados, tarjeta = [], [], None
        for p in d["prices"]:
            crudo = p.get("price")
            valor = a_numero(crudo[0] if isinstance(crudo, list) and crudo else crudo)
            if not valor:
                continue
            if "cmr" in str(p.get("type", "")).lower():
                tarjeta = valor
            elif p.get("crossed"):
                tachados.append(valor)
            else:
                vigentes.append(valor)
        # Si solo hay precio con tarjeta y precio tachado, sin tarjeta se paga el tachado
        precio = min(vigentes) if vigentes else (min(tachados) if tachados else None)
        salida.append(oferta("Falabella", f'{d.get("brand") or ""} {d["displayName"]}'.strip(),
                             d.get("sellerName") or "Falabella", precio,
                             max(tachados) if tachados else None, tarjeta, bool(precio),
                             d.get("url") or url_busqueda))
    # Una busqueda con un solo resultado puede abrir directamente la ficha
    return salida or ofertas_json_ld(html, "Falabella", url_busqueda)


def falabella(producto):
    r = descargar("https://www.falabella.com.co/falabella-co/search", {"Ntt": producto["busqueda"]})
    return leer_falabella(r.text, r.url)


TIENDAS = {"Olímpica": olimpica, "Falabella": falabella}


# ----------------------------- precios manuales ----------------------------
COLUMNAS = ["producto", "tienda", "vendedor", "precio", "fecha", "url"]
EJEMPLOS = [  # precios vistos en exito.com el 16/12/2026
    [PRODUCTOS[0]["nombre"], "Éxito", "", "1789860", "2026-12-16",
     "https://www.exito.com/celular-samsung-galaxy-a56-256-gb-8-gb-ram-gris-3206240/p"],
    [PRODUCTOS[1]["nombre"], "Éxito", "", "1812000", "2026-12-16",
     "https://www.exito.com/lavadora-lg-carga-superior-19-kg-wt19mvtb-negro-124164116/p"],
]


def leer_fecha(texto):
    for formato in ("%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(texto.strip(), formato)
        except ValueError:
            pass
    raise ValueError(f"fecha no válida: {texto!r}")


def precios_manuales():
    """Lee el CSV (separado por ; para abrirlo directo en Excel)."""
    if not os.path.exists(MANUALES):
        with open(MANUALES, "w", newline="", encoding="utf-8-sig") as f:
            csv.writer(f, delimiter=";").writerows([COLUMNAS, *EJEMPLOS])
    with open(MANUALES, "rb") as f:
        crudo = f.read()
    try:
        texto = crudo.decode("utf-8-sig")
    except UnicodeDecodeError:          # Excel puede guardarlo en ANSI
        texto = crudo.decode("cp1252")
    ofertas, estado = [], []
    nombres = {p["nombre"] for p in PRODUCTOS}
    for n, f in enumerate(csv.DictReader(texto.splitlines(), delimiter=";"), 2):
        if not any((v or "").strip() for v in f.values() if isinstance(v, (str, type(None)))):
            continue
        producto, tienda = (f.get("producto") or "").strip(), (f.get("tienda") or "").strip()
        try:
            if producto not in nombres:
                raise ValueError("el producto no está en la lista PRODUCTOS")
            precio = a_numero(f.get("precio"))
            if not precio or not tienda:
                raise ValueError("falta el precio o la tienda")
            dias = (datetime.now() - leer_fecha(f.get("fecha") or "")).days
            if dias > DIAS_VIGENCIA:
                estado.append((producto, tienda, "Vencido", f"Precio manual de hace {dias} días: actualízalo"))
                continue
            ofertas.append({"producto": producto, "match": "Coincide",
                            **oferta(tienda, producto + " (manual)", f.get("vendedor") or "", precio,
                                     None, None, True, f.get("url") or "")})
            estado.append((producto, tienda, "Manual", f"Precio anotado el {f['fecha']}"))
        except ValueError as e:
            estado.append((producto, tienda, "Error", f"{MANUALES}, fila {n}: {e}"))
    return ofertas, estado


# -------------------------------- proceso ----------------------------------
def consultar():
    ofertas, estado = [], []
    for producto in PRODUCTOS:
        for tienda, conector in TIENDAS.items():
            try:
                crudas = conector(producto)
                utiles = 0
                for o in crudas:
                    match = clasificar(o["nombre"], producto)
                    if match:
                        ofertas.append({"producto": producto["nombre"], "match": match, **o})
                        utiles += 1
                detalle = f"{len(crudas)} resultados, {utiles} del producto"
                estado.append((producto["nombre"], tienda, "OK" if utiles else "Sin coincidencias", detalle))
            except Exception as e:  # una tienda caida no detiene las demas
                estado.append((producto["nombre"], tienda, "Error", f"{type(e).__name__}: {e}"[:200]))
            print(f"{tienda:10} | {producto['nombre'][:40]:40} | {estado[-1][2]}: {estado[-1][3]}")
    manuales, estado_manual = precios_manuales()
    for e in estado_manual:
        print(f"{e[1]:10} | {e[0][:40]:40} | {e[2]}: {e[3]}")
    return ofertas + manuales, estado + estado_manual


def columnas_tienda(ofertas):
    return list(TIENDAS) + sorted({o["tienda"] for o in ofertas} - set(TIENDAS))


def resumir(ofertas):
    filas = []
    for producto in PRODUCTOS:
        validas = [o for o in ofertas if o["producto"] == producto["nombre"]
                   and o["match"] == "Coincide" and o["disponible"]]
        fila = [producto["nombre"]]
        for tienda in columnas_tienda(ofertas):
            fila.append(min((o["precio"] for o in validas if o["tienda"] == tienda), default=None))
        if validas:
            mejor = min(validas, key=lambda o: o["precio"])
            mayor = max(o["precio"] for o in validas)
            fila += [mejor["precio"], mejor["tienda"], mejor["vendedor"],
                     mayor - mejor["precio"], len(validas), mejor["url"]]
        else:
            fila += [None, "Sin ofertas confirmadas", None, None, 0, None]
        filas.append(fila)
    return filas


def escribir_hoja(ws, encabezados, filas, anchos, dinero=(), enlaces=()):
    ws.append(encabezados)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for f in filas:
        ws.append(list(f))
    for i, ancho in enumerate(anchos, 1):
        ws.column_dimensions[get_column_letter(i)].width = ancho
    for fila in ws.iter_rows(min_row=2):
        for c in fila:
            if c.column in dinero:
                c.number_format = '"$" #,##0'
            if c.column in enlaces and str(c.value or "").startswith("http"):
                c.hyperlink = c.value
                c.value = "Ver"
                c.font = Font(color="0563C1", underline="single")
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = ws.dimensions


def guardar(ofertas, estado, archivo):
    wb = Workbook()
    ws = wb.active
    ws.title = "Resumen"
    tiendas = columnas_tienda(ofertas)
    n = len(tiendas)
    escribir_hoja(ws, ["Producto", *tiendas, "Mejor precio", "Tienda", "Vendedor",
                       "Diferencia con el más caro", "Ofertas comparadas", "Enlace"],
                  resumir(ofertas), [46, *[14] * n, 14, 22, 26, 16, 13, 10],
                  dinero=(*range(2, n + 3), n + 5), enlaces=(n + 7,))
    orden = sorted(ofertas, key=lambda o: (o["producto"], o["match"], not o["disponible"], o["precio"] or 0))
    escribir_hoja(wb.create_sheet("Ofertas"),
                  ["Producto", "Match", "Tienda", "Vendedor", "Nombre publicado", "Precio",
                   "Precio anterior", "Precio con tarjeta", "Disponible", "Enlace"],
                  [[o["producto"], o["match"], o["tienda"], o["vendedor"], o["nombre"], o["precio"],
                    o["antes"], o["tarjeta"], "Sí" if o["disponible"] else "No", o["url"]] for o in orden],
                  [44, 11, 12, 26, 62, 14, 14, 14, 12, 10], dinero=(6, 7, 8), enlaces=(10,))
    escribir_hoja(wb.create_sheet("Estado"), ["Producto", "Tienda", "Estado", "Detalle"],
                  estado, [46, 12, 18, 80])
    wb.save(archivo)


if __name__ == "__main__":
    ofertas, estado = consultar()
    archivo = f"comparativo_{datetime.now():%Y%m%d_%H%M}.xlsx"
    guardar(ofertas, estado, archivo)
    print(f"\nListo: {archivo} ({len(ofertas)} ofertas)")
