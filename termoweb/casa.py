"""Consumo de toda la casa desde Datadis (la web oficial de las distribuidoras, gratis).

datadis.json (no se sube nunca): {"usuario": "tu NIF", "contrasena": "tu contraseña de datadis.es"}
Datadis da el consumo hora a hora del contador con 1 o 2 dias de retraso. Para no pasarse de las
consultas que permite, se guarda lo leido en casa_cache.json y se pregunta como mucho cada 6 horas.
"""

import datetime as dt
import json
import time
import urllib.parse
import urllib.request
from pathlib import Path

CARPETA = Path(__file__).resolve().parent
CREDENCIALES = CARPETA / "datadis.json"
CACHE = CARPETA / "casa_cache.json"
HOST = "https://datadis.es"
CADA = 6 * 3600


def _leer(p):
    try:
        with open(p, encoding="utf-8") as f:
            return json.load(f)
    except (FileNotFoundError, ValueError):
        return None


def _get(ruta, token, params=None):
    url = HOST + ruta + ("?" + urllib.parse.urlencode(params) if params else "")
    peticion = urllib.request.Request(url, headers={"Authorization": f"Bearer {token}"})
    with urllib.request.urlopen(peticion, timeout=90) as r:
        return json.load(r)


def _token(cred):
    datos = urllib.parse.urlencode({"username": cred["usuario"], "password": cred["contrasena"]}).encode()
    with urllib.request.urlopen(urllib.request.Request(HOST + "/nikola-auth/tokens/login", data=datos),
                                timeout=60) as r:
        return r.read().decode().strip()


def _lista(respuesta, *claves):
    """Datadis devuelve una lista o un objeto con la lista dentro, segun la version."""
    if isinstance(respuesta, list):
        return respuesta
    for k in claves:
        if isinstance(respuesta, dict) and isinstance(respuesta.get(k), list):
            return respuesta[k]
    return []


def _consultar(cred, mes):
    token = _token(cred)
    sum_ = _lista(_get("/api-private/api/get-supplies", token), "supplies")
    if not sum_:
        raise RuntimeError("Datadis no devuelve ningún suministro para este usuario")
    s = next((x for x in sum_ if not cred.get("cups") or x.get("cups") == cred["cups"]), sum_[0])
    filas = _lista(_get("/api-private/api/get-consumption-data", token, {
        "cups": s["cups"], "distributorCode": s["distributorCode"],
        "startDate": f"{mes:%Y/%m}", "endDate": f"{mes:%Y/%m}",
        "measurementType": 0, "pointType": s.get("pointType", 5),
    }), "timeCurve")
    por_dia = {}
    for f in filas:
        d = f["date"].replace("/", "-")
        por_dia[d] = por_dia.get(d, 0) + float(f.get("consumptionKWh") or 0)
    return por_dia


def dias_del_mes(mes=None):
    """{fecha iso: kWh de toda la casa} del mes, o None sin datadis.json. Lanza error si falla."""
    cred = _leer(CREDENCIALES)
    if not cred:
        return None
    mes = (mes or dt.date.today()).replace(day=1)
    cache = _leer(CACHE) or {}
    clave = f"{mes:%Y-%m}"
    if clave in cache and time.time() - cache[clave]["leido"] < CADA:
        return cache[clave]["dias"]
    try:
        por_dia = _consultar(cred, mes)
    except Exception:
        if clave in cache:  # si Datadis falla, se usa lo ultimo que se leyo
            return cache[clave]["dias"]
        raise
    cache[clave] = {"leido": time.time(), "dias": por_dia}
    with open(CACHE, "w", encoding="utf-8") as f:
        json.dump(cache, f, indent=1)
    return por_dia
