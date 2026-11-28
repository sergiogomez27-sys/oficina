"""Programa los radiadores TermoWeb por estancias: horario semanal hora a hora y temperaturas segun el tiempo.

Cada radiador toma la configuracion de la estancia cuyo nombre aparece en su nombre de la app
(ver "estancias" en config.json). Los que no encajan usan "por_defecto".

Uso:
    python termoweb.py ver                 muestra los radiadores, sus temperaturas y su horario actual
    python termoweb.py horario [--prueba]  envia a cada radiador el horario de su estancia y lo pone en automatico
    python termoweb.py ajustar [--prueba]  calcula las temperaturas de hoy con la prevision y las envia
    python termoweb.py tiempo              muestra las temperaturas de hoy de cada estancia sin cambiar nada

Con --prueba no se cambia nada: solo se muestra lo que se enviaria.
Solo usa la biblioteca estandar de Python (no hace falta instalar nada).
"""

import base64
import datetime as dt
import json
import sys
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

CARPETA = Path(__file__).resolve().parent
SERVIDOR = "https://control.termoweb.net"
# Identificador de la aplicacion oficial (el mismo para todos los usuarios, no es un secreto tuyo).
CLIENTE = base64.b64encode(b"52172dc84f63d6c759000005:bxv4Z3xUSe").decode()

DIAS = ["lunes", "martes", "miercoles", "jueves", "viernes", "sabado", "domingo"]
# Valores de cada hora en el programa de TermoWeb
ANTIHIELO, ECO, CONFORT = 0, 1, 2
LETRA = {ANTIHIELO: "a", ECO: "·", CONFORT: "C"}


def registrar(texto):
    print(texto)
    try:
        with open(CARPETA / "registro.txt", "a", encoding="utf-8") as f:
            f.write(f"{dt.datetime.now():%Y-%m-%d %H:%M}  {texto}\n")
    except OSError:
        pass


def leer_json(nombre):
    with open(CARPETA / nombre, encoding="utf-8") as f:
        return json.load(f)


# ---------------------------------------------------------------- TermoWeb

class TermoWeb:
    def __init__(self, usuario, contrasena):
        datos = urllib.parse.urlencode(
            {"grant_type": "password", "username": usuario, "password": contrasena}
        ).encode()
        peticion = urllib.request.Request(
            SERVIDOR + "/client/token",
            data=datos,
            headers={
                "Authorization": "Basic " + CLIENTE,
                "Content-Type": "application/x-www-form-urlencoded",
            },
        )
        try:
            with urllib.request.urlopen(peticion, timeout=20) as r:
                self.token = json.load(r)["access_token"]
        except urllib.error.HTTPError as e:
            if e.code in (400, 401):
                sys.exit("TermoWeb no acepta el usuario o la contrasena de credenciales.json.")
            raise

    def _pedir(self, ruta, cuerpo=None):
        peticion = urllib.request.Request(
            SERVIDOR + ruta,
            data=None if cuerpo is None else json.dumps(cuerpo).encode(),
            headers={
                "Authorization": "Bearer " + self.token,
                "Content-Type": "application/json",
                "Accept": "application/json",
                "User-Agent": "TermoWeb/2.5.1 (Android)",
                "X-Requested-With": "com.casple.termoweb.v2",
            },
            method="GET" if cuerpo is None else "POST",
        )
        with urllib.request.urlopen(peticion, timeout=20) as r:
            texto = r.read().decode() or "{}"
        return json.loads(texto)

    def radiadores(self):
        """Devuelve [(dev_id, tipo, addr, nombre)] de todas las centrales de la cuenta."""
        lista = []
        respuesta = self._pedir("/api/v2/devs/")
        if isinstance(respuesta, dict):
            respuesta = respuesta.get("devs") or respuesta.get("devices") or []
        for dev in respuesta:
            dev_id = dev["dev_id"]
            for nodo in self._pedir(f"/api/v2/devs/{dev_id}/mgr/nodes").get("nodes", []):
                if nodo.get("type") in ("htr", "acm"):
                    nombre = nodo.get("name") or f"{nodo['type']} {nodo['addr']}"
                    lista.append((dev_id, nodo["type"], nodo["addr"], nombre.strip()))
        return lista

    def ajustes(self, dev_id, tipo, addr):
        return self._pedir(f"/api/v2/devs/{dev_id}/{tipo}/{addr}/settings")

    def cambiar(self, dev_id, tipo, addr, cambios):
        return self._pedir(f"/api/v2/devs/{dev_id}/{tipo}/{addr}/settings", cambios)


def conectar():
    try:
        cred = leer_json("credenciales.json")
    except FileNotFoundError:
        sys.exit(
            "Falta credenciales.json. Copia credenciales.ejemplo.json como credenciales.json "
            "y pon tu correo y contrasena de TermoWeb."
        )
    return TermoWeb(cred["usuario"], cred["contrasena"])


def sin_acentos(texto):
    import unicodedata
    return "".join(c for c in unicodedata.normalize("NFD", texto.lower())
                   if unicodedata.category(c) != "Mn")


def estancia_de(nombre, config):
    """Busca la estancia cuyo nombre o palabras clave aparecen en el nombre del radiador."""
    n = sin_acentos(nombre)
    for clave, datos in config["estancias"].items():
        palabras = [clave] + datos.get("buscar", [])
        if any(sin_acentos(p) in n for p in palabras):
            return clave, datos
    return None, config["por_defecto"]


# ---------------------------------------------------------------- Horario

def tramos_del_dia(horario, i):
    dia = DIAS[i]
    if dia in horario:
        return horario[dia]
    return horario.get("fin_de_semana" if i >= 5 else "laborables", [])


def programa_semanal(horario):
    """Convierte el horario de una estancia en las 168 horas (lunes 0:00 primero)."""
    prog = []
    for i in range(7):
        horas = [ECO] * 24
        for tramo in tramos_del_dia(horario, i):
            desde, hasta = (int(x) for x in tramo.split("-"))
            for h in range(desde, hasta):
                horas[h] = CONFORT
        prog.extend(horas)
    return prog


def dibujar(prog, sangria="  "):
    print(sangria + "          " + "".join(f"{h:<3}" for h in range(0, 24, 3)).rstrip())
    for i, dia in enumerate(DIAS):
        fila = "".join(LETRA.get(v, "?") for v in prog[i * 24:(i + 1) * 24])
        print(f"{sangria}{dia:<10}{fila}")


LEYENDA = "  C = confort   · = eco   a = antihielo"


# ---------------------------------------------------------------- Tiempo

def prevision(ubicacion):
    q = urllib.parse.urlencode({
        "latitude": ubicacion["lat"],
        "longitude": ubicacion["lon"],
        "hourly": "apparent_temperature,temperature_2m,shortwave_radiation",
        "timezone": ubicacion.get("zona_horaria", "Europe/Madrid"),
        "forecast_days": 2,
    })
    with urllib.request.urlopen("https://api.open-meteo.com/v1/forecast?" + q, timeout=20) as r:
        d = json.load(r)["hourly"]
    return [
        (dt.datetime.fromisoformat(t), sens, temp, sol)
        for t, sens, temp, sol in zip(d["time"], d["apparent_temperature"],
                                      d["temperature_2m"], d["shortwave_radiation"])
    ]


def sumar_segun(tabla, clave, valor):
    for fila in tabla:
        if valor < fila[clave]:
            return fila["sumar"]
    return 0


def media(valores):
    valores = [v for v in valores if v is not None]
    return sum(valores) / len(valores) if valores else None


def temperaturas_de_hoy(estancia, config, datos, hoy):
    """Devuelve (confort, eco, explicacion) de una estancia para hoy."""
    confort, eco = estancia["confort"], estancia["eco"]
    ajuste = config.get("ajuste_clima", {})
    if not ajuste.get("activo") or not datos:
        return confort, eco, "temperaturas base"

    prog = programa_semanal(estancia["horario"])
    horas = {h for h in range(24) if prog[hoy.weekday() * 24 + h] == CONFORT} or set(range(8, 22))
    manana = hoy + dt.timedelta(days=1)
    sensacion = media([s for t, s, _, _ in datos if t.date() == hoy and t.hour in horas])
    minima = min((x for t, _, x, _ in datos
                  if (t.date() == hoy and t.hour >= 21) or (t.date() == manana and t.hour < 9)),
                 default=None)
    sol = media([r for t, _, _, r in datos if t.date() == hoy and 10 <= t.hour < 17])
    if sensacion is None or minima is None:
        return confort, eco, "sin prevision, temperaturas base"

    confort += sumar_segun(ajuste["confort"], "si_sensacion_menor_de", sensacion)
    eco += sumar_segun(ajuste["eco"], "si_minima_menor_de", minima)
    notas = [f"sensacion {sensacion:.1f} °C", f"minima noche {minima:.1f} °C", f"sol {sol or 0:.0f} W/m2"]

    orientacion = estancia.get("orientacion")
    regla = ajuste.get(orientacion)
    if orientacion == "norte" and regla and sensacion < regla["si_sensacion_menor_de"]:
        confort += regla["sumar"]
        eco += regla["sumar"]
        notas.append("norte y frio")
    if orientacion == "sur" and regla and (sol or 0) > regla["si_sol_mayor_de"]:
        confort += regla["sumar"]
        notas.append("sur con sol")

    lim = ajuste.get("limites", {})
    lc, le = lim.get("confort", [0, 99]), lim.get("eco", [0, 99])
    confort = min(max(confort, lc[0]), lc[1])
    eco = min(max(eco, le[0]), le[1], confort - 1)
    return round(confort * 2) / 2, round(eco * 2) / 2, ", ".join(notas)


def leer_prevision(config):
    if not config.get("ajuste_clima", {}).get("activo"):
        return []
    try:
        return prevision(config["ubicacion"])
    except (urllib.error.URLError, KeyError, ValueError) as e:
        registrar(f"no se pudo leer la prevision ({e}); uso las temperaturas base")
        return []


# ---------------------------------------------------------------- Ordenes

def orden_ver(config):
    tw = conectar()
    radiadores = tw.radiadores()
    if not radiadores:
        print("La cuenta no tiene radiadores.")
    for dev_id, tipo, addr, nombre in radiadores:
        clave, _ = estancia_de(nombre, config)
        a = tw.ajustes(dev_id, tipo, addr)
        print(f"\n{nombre}  -> {clave or 'SIN ESTANCIA (usa por_defecto)'}   (central {dev_id}, {tipo} {addr})")
        print(f"  modo: {a.get('mode')}   ahora: {a.get('mtemp')} °C   objetivo: {a.get('stemp')} °C")
        pt = a.get("ptemp")
        if pt and len(pt) == 3:
            print(f"  temperaturas: antihielo {pt[0]}  eco {pt[1]}  confort {pt[2]}  ({a.get('units', 'C')})")
        if a.get("prog") and len(a["prog"]) == 168:
            dibujar(a["prog"])
    print("\n" + LEYENDA)
    print("Comprueba que cada radiador va a su estancia y que el horario coincide con la app.")


def plan(config, radiadores=None):
    """Lista de (nombre, clave, estancia). Sin radiadores, una fila por estancia de config.json."""
    if radiadores is None:
        return [(clave, clave, datos) for clave, datos in config["estancias"].items()]
    return [(r[3], *estancia_de(r[3], config), r) for r in radiadores]


def orden_horario(config, prueba):
    if prueba:
        for nombre, _, est in plan(config):
            print(f"\n{nombre}")
            dibujar(programa_semanal(est["horario"]))
        print("\n" + LEYENDA + "\n--prueba: no se ha cambiado nada.")
        return
    tw = conectar()
    for nombre, clave, est, (dev_id, tipo, addr, _) in plan(config, tw.radiadores()):
        tw.cambiar(dev_id, tipo, addr, {"units": "C", "prog": programa_semanal(est["horario"])})
        tw.cambiar(dev_id, tipo, addr, {"mode": "auto"})
        registrar(f"horario de {clave or 'por_defecto'} enviado a {nombre} y puesto en automatico")


def orden_ajustar(config, prueba):
    hoy = dt.date.today()
    datos = leer_prevision(config)
    antihielo = config.get("antihielo", 7)
    if prueba:
        print(f"{config['ubicacion']['nombre']}, {hoy:%d/%m/%Y}")
        for nombre, _, est in plan(config):
            c, e, nota = temperaturas_de_hoy(est, config, datos, hoy)
            print(f"  {nombre:<14} confort {c:>4} °C   eco {e:>4} °C   ({nota})")
        print("--prueba: no se ha cambiado nada.")
        return
    tw = conectar()
    for nombre, clave, est, (dev_id, tipo, addr, _) in plan(config, tw.radiadores()):
        c, e, nota = temperaturas_de_hoy(est, config, datos, hoy)
        ptemp = [f"{antihielo:.1f}", f"{e:.1f}", f"{c:.1f}"]
        tw.cambiar(dev_id, tipo, addr, {"ptemp": ptemp, "units": "C"})
        registrar(f"{nombre} ({clave or 'por_defecto'}): confort {c}, eco {e}  ({nota})")


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    prueba = "--prueba" in sys.argv
    orden = args[0] if args else "ver"
    config = leer_json("config.json")
    try:
        if orden == "ver":
            orden_ver(config)
        elif orden == "horario":
            orden_horario(config, prueba)
        elif orden == "ajustar":
            orden_ajustar(config, prueba)
        elif orden == "tiempo":
            orden_ajustar(config, prueba=True)
        else:
            print(__doc__)
    except urllib.error.HTTPError as e:
        registrar(f"error del servidor ({e.code}) en {e.url}: {e.read().decode(errors='replace')[:300]}")
        sys.exit(1)
    except urllib.error.URLError as e:
        registrar(f"sin conexion: {e.reason}")
        sys.exit(1)


if __name__ == "__main__":
    main()
