"""
Prueba si la API oficial de Mercado Libre Colombia entrega precios a tu app.

Antes: crea una app en https://developers.mercadolibre.com.co y ten a mano
su App ID y su Secret Key. El script los pide al ejecutarse y no los guarda.

Ejecutar:  python probar_mercadolibre.py
"""
import time
from getpass import getpass

import requests

API = "https://api.mercadolibre.com"
BUSQUEDA = "lavadora lg wt19mvtb"


def pedir(nombre, ruta, token, **params):
    time.sleep(1)
    r = requests.get(API + ruta, params=params, timeout=30,
                     headers={"Authorization": f"Bearer {token}"})
    try:
        datos = r.json()
    except ValueError:
        datos = {}
    print(f"[{r.status_code}] {nombre}")
    if r.status_code != 200:
        d = datos if isinstance(datos, dict) else {}
        print("      ", d.get("code") or d.get("error") or "", "-", d.get("message", "sin detalle"))
        return None
    return datos


def main():
    app_id = input("App ID: ").strip()
    clave = getpass("Secret Key (no se ve al escribir): ").strip()
    r = requests.post(API + "/oauth/token", timeout=30, data={
        "grant_type": "client_credentials", "client_id": app_id, "client_secret": clave})
    print(f"[{r.status_code}] Token")
    if r.status_code != 200:
        print("       No se obtuvo el token: revisa App ID, Secret Key y que la app permita client_credentials.")
        return
    token = r.json()["access_token"]

    dominios = pedir("Detectar categoría", "/sites/MCO/domain_discovery/search", token, q=BUSQUEDA, limit=1)
    filtro = {"domain_id": dominios[0]["domain_id"]} if dominios else {}
    datos = pedir("Buscar en el catálogo", "/products/search", token,
                  site_id="MCO", status="active", q=BUSQUEDA, **filtro)
    productos = (datos or {}).get("results", [])
    for p in productos[:5]:
        print("       -", p.get("id"), p.get("name"))

    con_precio = respondio = False
    for p in productos[:5]:
        ofertas = pedir(f"Precios de {p['id']}", f"/products/{p['id']}/items", token)
        if ofertas is None:
            continue
        respondio = True
        for o in ofertas.get("results", [])[:5]:
            if o.get("price"):
                con_precio = True
                print(f"       ${o['price']:,.0f}  vendedor {o.get('seller_id')}  {o.get('item_id')}")

    print()
    if con_precio:
        print("RESULTADO: la API entrega precios. Se puede agregar el conector.")
    elif not productos:
        print("RESULTADO: no concluyente, el catálogo no devolvió productos.")
    elif respondio:
        print("RESULTADO: no concluyente, hubo respuesta pero sin ofertas para estos productos.")
    else:
        print("RESULTADO: ninguna consulta de precios funcionó. Si dice 403, tu app no tiene acceso.")


if __name__ == "__main__":
    main()
