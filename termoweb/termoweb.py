"""Programa los radiadores TermoWeb por estancias: horario semanal hora a hora y temperaturas segun el tiempo.

Cada radiador toma la configuracion de la estancia cuyo nombre aparece en su nombre de la app
(ver "estancias" en config.json). Los que no encajan usan "por_defecto".

Uso:
    python termoweb.py ver                 muestra los radiadores, sus temperaturas y su horario actual
    python termoweb.py horario [--prueba]  envia a cada radiador el horario de su estancia y lo pone en automatico
    python termoweb.py ajustar [--prueba]  calcula las temperaturas de hoy con la prevision y las envia
    python termoweb.py tiempo              muestra las temperaturas de hoy de cada estancia sin cambiar nada
    python termoweb.py sensores            muestra los sensores SwitchBot y a que estancia va cada uno
    python termoweb.py aprendizaje         lo aprendido: cuanto mas marca cada radiador que su habitacion
    python termoweb.py enchufes            radiadores sin conexion en un enchufe SwitchBot: los enciende o apaga
    python termoweb.py registro            abre registro.html: incidencias y cambios de temperatura
    python termoweb.py consumo [dias]      kWh y euros de cada radiador, dia a dia (7 dias por defecto)

Si existe switchbot.json, "ajustar" lee tambien la temperatura real de cada habitacion y corrige
su radiador poco a poco (medio grado cada vez, como mucho 2 °C). Conviene ejecutarlo cada hora.

Con --prueba no se cambia nada: solo se muestra lo que se enviaria.
Solo usa la biblioteca estandar de Python (no hace falta instalar nada).
"""

import base64
import csv
import datetime as dt
import hashlib
import hmac
import json
import time
import uuid
import sys
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

import aprende
import diario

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
        self.perdidos = set()
        respuesta = self._pedir("/api/v2/devs/")
        if isinstance(respuesta, dict):
            respuesta = respuesta.get("devs") or respuesta.get("devices") or []
        for dev in respuesta:
            dev_id = dev["dev_id"]
            for nodo in self._pedir(f"/api/v2/devs/{dev_id}/mgr/nodes").get("nodes", []):
                if nodo.get("type") in ("htr", "acm"):
                    nombre = nodo.get("name") or f"{nodo['type']} {nodo['addr']}"
                    lista.append((dev_id, nodo["type"], nodo["addr"], nombre.strip()))
                    if nodo.get("lost"):
                        self.perdidos.add((dev_id, nodo["addr"]))
        return lista

    def muestras(self, dev_id, tipo, addr, desde, hasta):
        """[(segundos, Wh acumulados)] del contador de energia del radiador (una por hora)."""
        r = self._pedir(f"/api/v2/devs/{dev_id}/{tipo}/{addr}/samples?start={int(desde)}&end={int(hasta)}")
        lista = r.get("samples", []) if isinstance(r, dict) else (r or [])
        salida = []
        for m in lista:
            t, c = m.get("t", m.get("timestamp")), m.get("counter", m.get("value"))
            if isinstance(c, dict):
                c = c.get("value")
            try:
                t, c = float(t), float(c)
            except (TypeError, ValueError):
                continue
            salida.append((t / 1000 if t >= 1e12 else t, c))
        return sorted(salida)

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


def exterior(datos, desde, horas=1):
    """Temperatura y sol medios de fuera en las horas [desde, desde + horas). (None, None) sin datos."""
    desde = desde.replace(minute=0, second=0, microsecond=0)
    sel = [(x, r) for t, _, x, r in datos if desde <= t < desde + dt.timedelta(hours=horas)]
    if not sel:
        return None, None
    return media([x for x, _ in sel]), media([r for _, r in sel]) or 0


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
        diario.anotar("Horario enviado", nombre, f"horario de {clave or 'por_defecto'}, modo automático")
    diario.generar_pagina(leer_estado().get("_ahora"))


# ---------------------------------------------------------------- SwitchBot

SWITCHBOT = "https://api.switch-bot.com/v1.1"


class SwitchBot:
    def __init__(self, token, secreto):
        self.token, self.secreto = token, secreto

    def _pedir(self, ruta, cuerpo=None):
        t = str(int(time.time() * 1000))
        nonce = str(uuid.uuid4())
        firma = base64.b64encode(hmac.new(self.secreto.encode(), (self.token + t + nonce).encode(),
                                          hashlib.sha256).digest()).decode()
        peticion = urllib.request.Request(SWITCHBOT + ruta, headers={
            "Authorization": self.token, "sign": firma, "t": t, "nonce": nonce,
            "Content-Type": "application/json; charset=utf8",
        }, data=json.dumps(cuerpo).encode() if cuerpo is not None else None)
        with urllib.request.urlopen(peticion, timeout=20) as r:
            datos = json.load(r)
        if datos.get("statusCode") != 100:
            raise RuntimeError(f"SwitchBot: {datos.get('message')} ({datos.get('statusCode')})")
        return datos.get("body", {})

    def dispositivos(self):
        return self._pedir("/devices").get("deviceList", [])

    def orden(self, id_, orden):
        """turnOn / turnOff para un enchufe."""
        return self._pedir(f"/devices/{id_}/commands",
                           {"command": orden, "parameter": "default", "commandType": "command"})

    def sensores(self, dispositivos=None):
        """Devuelve [(nombre, temperatura, humedad)] de los sensores con temperatura."""
        lista = []
        for d in dispositivos if dispositivos is not None else self.dispositivos():
            tipo = d.get("deviceType", "")
            if "Meter" in tipo or "IOSensor" in tipo or tipo.startswith("Hub 2"):
                estado = self._pedir(f"/devices/{d['deviceId']}/status")
                if "temperature" in estado:
                    lista.append((d.get("deviceName", d["deviceId"]).strip(),
                                  float(estado["temperature"]), estado.get("humidity")))
        return lista


def conectar_switchbot():
    try:
        cred = leer_json("switchbot.json")
    except FileNotFoundError:
        return None
    return SwitchBot(cred["token"], cred["secreto"])


def sensor_de(clave, estancia, sensores):
    """El sensor de una estancia: el indicado en "sensor" o el que lleva su nombre."""
    if not clave:
        return None
    nombre = estancia.get("sensor")
    for s in sensores:
        if nombre and sin_acentos(s[0]) == sin_acentos(nombre):
            return s
    palabras = [clave] + estancia.get("buscar", [])
    for s in sensores:
        if any(sin_acentos(p) in sin_acentos(s[0]) for p in palabras):
            return s
    return None


def leer_sensores(config):
    sb = conectar_switchbot()
    if not sb:
        return None
    try:
        return sb.sensores()
    except Exception as e:  # sin sensores se sigue funcionando como antes
        registrar(f"no se pudieron leer los sensores SwitchBot ({e}); sin correccion esta vez")
        return None


def horas_seguidas_en_confort(prog, ahora):
    """Cuantas horas lleva la estancia en confort hasta la hora actual incluida."""
    i = ahora.weekday() * 24 + ahora.hour
    n = 0
    while n < 168 and prog[(i - n) % 168] == CONFORT:
        n += 1
    return n


def tope_habitacion(config):
    """Lo maximo que debe marcar el sensor de una habitacion: 20 °C si config.json no dice otra cosa."""
    return float(config.get("temperatura_maxima_habitacion") or 20.0)


def corregir(clave, est, confort, sensores, estado, ahora, config):
    """Ajusta la correccion de la estancia con su sensor. Devuelve (correccion, nota)."""
    lim = config.get("sensores", {}).get("correccion_maxima", 2.0)
    corr = max(-lim, min(lim, estado.get(clave or "", 0.0)))  # si se baja el maximo, se aplica ya
    if sensores is None:
        return corr, ""
    s = sensor_de(clave, est, sensores)
    if not s:
        return corr, ""
    real = s[1]
    nota = f"sensor {real:.1f} °C"
    confort = min(confort, tope_habitacion(config))  # lo que debe marcar el sensor
    prog = programa_semanal(est["horario"])
    # Solo se aprende cuando la habitacion lleva 2 horas en confort y le ha dado tiempo a calentarse
    # y como mucho un cambio cada 2 horas: los radiadores tardan en notar el cambio.
    ultimos = estado.setdefault("_ultimo_cambio", {})
    ultimo = ultimos.get(clave)
    reposo = ultimo and (ahora - dt.datetime.fromisoformat(ultimo)) < dt.timedelta(hours=2)
    if real >= confort + 0.5:
        reposo = False  # si se pasa del maximo de la habitacion, se baja sin esperar
    if horas_seguidas_en_confort(prog, ahora) >= 2 and not reposo:
        antes = corr
        error = confort - real
        if error >= 0.3:
            corr = min(corr + 0.5, lim)
        elif error <= -0.3:
            corr = max(corr - 0.5, -lim)
        if corr != antes:
            ultimos[clave] = ahora.isoformat(timespec="minutes")
            nota += f" (quiere {confort} °C): correccion {antes:+.1f} -> {corr:+.1f}"
    estado[clave] = corr
    return corr, nota


def consumo(config, dias=7):
    """Devuelve (dias, filas, precio): filas = [(radiador, {fecha: kWh})]."""
    hoy = dt.date.today()
    inicio = dt.datetime.combine(hoy - dt.timedelta(days=dias - 1), dt.time())
    fechas = [(inicio + dt.timedelta(days=i)).date() for i in range(dias)]
    tw = conectar()
    filas = []
    for dev_id, tipo, addr, nombre in tw.radiadores():
        m = tw.muestras(dev_id, tipo, addr, inicio.timestamp() - 3600, time.time())
        por_dia = {f: 0.0 for f in fechas}
        for (t0, c0), (t1, c1) in zip(m, m[1:]):
            dia = dt.datetime.fromtimestamp(t1 - 1).date()
            if dia in por_dia and c1 >= c0:  # si el contador se reinicia, se ignora ese tramo
                por_dia[dia] += (c1 - c0) / 1000
        filas.append((nombre, por_dia))
    for nombre, info in leer_estado().get("_enchufes", {}).items():
        kwh = info.get("kwh", {})
        if nombre in config.get("enchufes", {}):
            filas.append((nombre + " (aprox.)", {f: kwh.get(f.isoformat(), 0.0) for f in fechas}))
    return fechas, filas, config.get("precio_kwh", 0.15)


def texto_consumo(config, dias=7):
    fechas, filas, precio = consumo(config, dias)
    lineas = [f"Consumo de los ultimos {dias} dias (hoy hasta ahora), a {precio:.2f} €/kWh:".replace(".", ","), ""]
    total_dia = {f: sum(r[1][f] for r in filas) for f in fechas}
    for f in fechas:
        nombre = DIAS[f.weekday()][:3]
        lineas.append(f"  {nombre} {f:%d/%m}  {total_dia[f]:5.1f} kWh  {total_dia[f] * precio:5.2f} €".replace(".", ","))
    total = sum(total_dia.values())
    completos = [total_dia[f] for f in fechas[:-1]] or [total]
    lineas += ["", f"  Total     {total:5.1f} kWh  {total * precio:5.2f} €".replace(".", ","),
               f"  Media de un dia completo: {sum(completos) / len(completos):.1f} kWh, "
               f"{sum(completos) / len(completos) * precio:.2f} € (unos {sum(completos) / len(completos) * precio * 30:.0f} € al mes)".replace(".", ","),
               "", "  Por radiador:"]
    for nombre, por_dia in sorted(filas, key=lambda r: -sum(r[1].values())):
        kwh = sum(por_dia.values())
        parte = kwh / total * 100 if total else 0
        lineas.append(f"  {nombre:<18} {kwh:5.1f} kWh  {kwh * precio:5.2f} €  ({parte:.0f} %)".replace(".", ","))
    return "\n".join(lineas)


def orden_sensores(config):
    sb = conectar_switchbot()
    if not sb:
        sys.exit("Falta switchbot.json. Copia switchbot.ejemplo.json como switchbot.json y pon tu token y clave.")
    sensores = sb.sensores()
    if not sensores:
        print("SwitchBot no devuelve sensores de temperatura. Revisa que tengan activado el servicio en la nube.")
    for s in sensores:
        estancia = next((c for c, e in config["estancias"].items() if sensor_de(c, e, [s])), None) or \
            next((f"{c} (sin radiador, solo mide)" for c, e in config.get("solo_sensor", {}).items()
                  if sensor_de(c, e, [s])), None)
        print(f"  {s[0]:<24} {s[1]:>5.1f} °C  {s[2] or '-':>3} %   -> {estancia or 'SIN ESTANCIA'}")
    estado = {k: v for k, v in leer_estado().items() if not k.startswith("_")}
    if estado:
        print("\nCorreccion actual de cada radiador:", ", ".join(f"{k} {v:+.1f}" for k, v in estado.items()))


def orden_enchufes(config):
    """Radiadores sin conexion enchufados a un enchufe SwitchBot: hace de termostato con el sensor
    de su habitacion. Solo calienta en las horas de confort, hasta el confort de esa habitacion."""
    conf = config.get("enchufes") or {}
    sb = conectar_switchbot() if conf else None
    if not sb:
        return
    ahora = dt.datetime.now()
    estado = leer_estado()
    info = estado.setdefault("_enchufes", {})
    try:
        lista = sb.dispositivos()
        sensores = sb.sensores(lista)
    except Exception as e:
        registrar(f"enchufes: no se pudo leer SwitchBot ({e})")
        return
    filas = [r for r in estado.get("_ahora", []) if not r.get("enchufe")]
    tope = min(config.get("temperatura_maxima") or 99, tope_habitacion(config))
    try:
        for nombre, e in conf.items():
            yo = info.setdefault(nombre, {})
            clave = e["estancia"]
            est = config["estancias"][clave]
            d = next((x for x in lista if sin_acentos(x.get("deviceName", "").strip()) == sin_acentos(e["enchufe"])), None)
            if not d:
                if not yo.get("perdido"):
                    diario.anotar("Sin conexión", nombre, f"no encuentro el enchufe «{e['enchufe']}» en SwitchBot", ahora)
                    yo["perdido"] = True
                continue
            if yo.pop("perdido", None):
                diario.anotar("Conectado de nuevo", nombre, "el enchufe vuelve a responder", ahora)
            encendido = sb._pedir(f"/devices/{d['deviceId']}/status").get("power") == "on"

            # gasto aproximado: tiempo encendido x potencia del radiador
            if yo.get("on") and yo.get("visto"):
                minutos = min((ahora.timestamp() - yo["visto"]) / 60, 15)
                kwh = yo.setdefault("kwh", {})
                dia = ahora.date().isoformat()
                kwh[dia] = round(kwh.get(dia, 0) + minutos / 60 * e.get("potencia", 1000) / 1000, 3)
                for viejo in sorted(kwh)[:-62]:
                    kwh.pop(viejo)

            s = sensor_de(clave, est, sensores)
            fila = next((r for r in filas if r.get("clave") == clave), {})
            prog = programa_semanal(est["horario"])
            en_confort = prog[ahora.weekday() * 24 + ahora.hour] == CONFORT and not estado.get("_fuera")
            objetivo = min(fila.get("base") or est["confort"], tope) if en_confort else None
            if estado.get("_enchufes_pausa") or not s or objetivo is None:
                quiere, motivo = False, ("en pausa" if estado.get("_enchufes_pausa") else
                                         "sin sensor" if not s else "fuera de las horas de confort")
            elif s[1] <= objetivo - e.get("margen", 0.3):
                quiere, motivo = True, f"{coma(s[1])} °C, quiere {coma(objetivo)} °C"
            elif s[1] >= objetivo:
                quiere, motivo = False, f"{coma(s[1])} °C, ya llega a {coma(objetivo)} °C"
            else:
                quiere, motivo = encendido, f"{coma(s[1])} °C, sigue como está"
            # no encender y apagar seguido: como poco 10 minutos entre cambios (apagar por horario, siempre)
            if quiere and not encendido and ahora.timestamp() - yo.get("cambio", 0) < 600:
                quiere = False
            if quiere != encendido:
                sb.orden(d["deviceId"], "turnOn" if quiere else "turnOff")
                yo["cambio"] = ahora.timestamp()
                registrar(f"{nombre}: enchufe {'encendido' if quiere else 'apagado'} ({motivo})")
            yo.update(on=quiere, visto=ahora.timestamp())
            filas.append({"radiador": nombre, "enchufe": True, "encendido": quiere, "clave": clave,
                          "toca": "confort" if objetivo else "apagado", "objetivo": objetivo,
                          "sensor": s[1] if s else None, "humedad": s[2] if s else None, "motivo": motivo})
    except Exception as ex:  # un fallo de SwitchBot no debe parar nada; se reintenta en 5 minutos
        registrar(f"enchufes: error ({ex})")
        filas += [r for r in estado.get("_ahora", []) if r.get("enchufe") and r not in filas]
    estado["_ahora"] = filas
    guardar_estado(estado)
    diario.generar_pagina(filas, ahora)


def leer_estado():
    try:
        return leer_json("estado.json")
    except (FileNotFoundError, ValueError):
        return {}


def guardar_estado(estado):
    with open(CARPETA / "estado.json", "w", encoding="utf-8") as f:
        json.dump(estado, f, ensure_ascii=False, indent=1)


def orden_ajustar(config, prueba):
    ahora = dt.datetime.now()
    hoy = ahora.date()
    datos = leer_prevision(config)
    sensores = leer_sensores(config)
    estado = leer_estado()
    antihielo = config.get("antihielo", 7)
    lim = config.get("ajuste_clima", {}).get("limites", {})
    lc, le = lim.get("confort", [0, 99]), lim.get("eco", [0, 99])

    base = {}  # confort de cada estancia antes de la correccion del sensor
    tope_hab = tope_habitacion(config)

    extra = leer_extra()

    aprendido = aprende.leer()
    ext, sol = exterior(datos, ahora, 2) if datos else (None, None)  # las 2 proximas horas

    def calcular(clave, est):
        c, e, nota = temperaturas_de_hoy(est, config, datos, hoy)
        d = extra.get(clave or "", 0)
        if d:
            c, e = c + d, e + d
            nota += f", ajuste pedido {d:+.1f}"
        base[clave] = c
        des = aprende.desfase(clave, ext, sol, aprendido) if clave and ext is not None else None
        if des is not None:
            # Lo aprendido manda: la habitacion debe estar a su confort y el radiador marca «des» de mas
            objetivo = min(est["confort"] + d, tope_hab)
            if clave not in estado.setdefault("_aprendido", {}):
                estado["_aprendido"][clave] = ahora.isoformat(timespec="minutes")
                estado[clave] = 0.0  # la correccion de antes ya va dentro de lo aprendido
            c = min(max(round((objetivo + des) * 2) / 2, lc[0]), lc[1])
            nota = (f"aprendido: habitación {objetivo} °C + {des:.1f} que marca de más el radiador"
                    f" con {ext:.1f} °C fuera")
            base[clave] = objetivo
        corr, nota_s = corregir(clave, est, base[clave], sensores, estado, ahora, config)
        if corr:
            c = min(max(c + corr, lc[0]), lc[1] + 1)
            if config.get("sensores", {}).get("corregir_eco", True):
                e = e + corr
            e = min(max(e, le[0]), le[1], c - 1)
        if corr and "->" not in nota_s:
            nota_s += f", correccion {corr:+.1f}"
        tope = config.get("temperatura_maxima")
        if tope and c > tope:  # regla fija: ningun radiador por encima de este tope
            c = tope
            nota_s += f", tope {tope} °C"
        e = min(e, c - 1)
        return c, e, ", ".join(x for x in (nota, nota_s) if x)

    if prueba:
        print(f"{config['ubicacion']['nombre']}, {ahora:%d/%m/%Y %H:%M}")
        for nombre, clave, est in plan(config):
            c, e, nota = calcular(clave, est)
            print(f"  {nombre:<20} confort {c:>4} °C   eco {e:>4} °C   ({nota})")
        print("--prueba: no se ha cambiado nada.")
        return
    tw = conectar()
    enviado = estado.pop("_enviado", {})
    modos = estado.setdefault("_modo", {})
    avisos = estado.setdefault("_aviso", {})
    forzar = "--siempre" in sys.argv
    if sensores is None and conectar_switchbot():
        if not estado.get("_sin_sensores"):
            diario.anotar("Sensor sin datos", "Sensores SwitchBot", "no responden; se sigue sin corrección", ahora)
        estado["_sin_sensores"] = True
    elif estado.pop("_sin_sensores", None):
        diario.anotar("Conexión recuperada", "Sensores SwitchBot", "vuelven a responder", ahora)
    ahora_estado = []
    for nombre, clave, est, (dev_id, tipo, addr, _) in plan(config, tw.radiadores()):
        c, e, nota = calcular(clave, est)
        ptemp = [f"{antihielo:.1f}", f"{e:.1f}", f"{c:.1f}"]
        clave_envio = f"{dev_id}/{addr}"
        try:
            a = tw.ajustes(dev_id, tipo, addr)
        except urllib.error.URLError:
            a = {}
        vigilar(nombre, clave, est, a, (dev_id, addr) in tw.perdidos, min(base[clave], tope_hab), sensores, modos, avisos, ahora, e)

        prog = a.get("prog") if len(a.get("prog") or []) == 168 else programa_semanal(est["horario"])
        s = sensor_de(clave, est, sensores or [])
        if (s and clave and a.get("mtemp") not in (None, "") and a.get("mode") == "auto" and datos
                and (dev_id, addr) not in tw.perdidos and horas_seguidas_en_confort(prog, ahora) >= 2):
            x, r = exterior(datos, ahora, 1)
            if x is not None:
                pt = a.get("ptemp") or []
                aprende.apuntar(clave, ahora, x, r, float(a["mtemp"]), s[1],
                                float(pt[2]) if len(pt) == 3 else None)
        toca = {CONFORT: "confort", ECO: "eco", ANTIHIELO: "antihielo"}.get(
            prog[ahora.weekday() * 24 + ahora.hour], "—")
        s = sensor_de(clave, est, sensores or [])
        ahora_estado.append({
            "radiador": nombre, "clave": clave, "base": min(base[clave], config.get("temperatura_maxima") or 99, tope_hab),
            "modo": a.get("mode"), "perdido": (dev_id, addr) in tw.perdidos,
            "toca": toca, "objetivo": c if toca == "confort" else e if toca == "eco" else antihielo,
            "sensor": s[1] if s else None, "humedad": s[2] if s else None, "radiador_mide": a.get("mtemp"), "confort": c, "eco": e,
        })

        if not forzar and enviado.get(clave_envio) == ptemp:
            continue  # sin cambios desde la ultima vez
        tw.cambiar(dev_id, tipo, addr, {"ptemp": ptemp, "units": "C"})
        antes = a.get("ptemp") or enviado.get(clave_envio)
        enviado[clave_envio] = ptemp
        registrar(f"{nombre} ({clave or 'por_defecto'}): confort {c}, eco {e}  ({nota})")
        if antes and len(antes) == 3 and [float(x) for x in antes] != [float(x) for x in ptemp]:
            diario.anotar("Cambio de temperatura", nombre,
                          f"confort {coma(antes[2])} → {coma(c)} °C, eco {coma(antes[1])} → {coma(e)} °C"
                          f" · {legible(nota)}",
                          ahora)
    for clave, est in config.get("solo_sensor", {}).items():
        s = sensor_de(clave, est, sensores or [])
        ahora_estado.append({"radiador": clave.capitalize(), "solo_sensor": True,
                             "sensor": s[1] if s else None, "humedad": s[2] if s else None})
    historial(ahora_estado, ahora, estado)
    ahora_estado += [r for r in estado.get("_ahora", []) if r.get("enchufe")]
    estado["_enviado"] = enviado
    estado["_ahora"] = ahora_estado
    guardar_estado(estado)
    diario.generar_pagina(ahora_estado, ahora)


HISTORIAL = CARPETA / "temperaturas.csv"


def historial(filas, ahora, estado):
    """Una linea por habitacion y hora en temperaturas.csv (para el parte diario)."""
    hora = f"{ahora:%Y-%m-%d %H}"
    if estado.get("_historial") == hora:
        return
    estado["_historial"] = hora
    nuevo = not HISTORIAL.exists()
    with open(HISTORIAL, "a", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        if nuevo:
            w.writerow(["fecha", "hora", "habitacion", "sensor", "humedad", "toca", "objetivo_habitacion"])
        for r in filas:
            if r.get("enchufe"):
                continue
            num = lambda x: "" if x is None else f"{float(x):.1f}"  # noqa: E731
            w.writerow([f"{ahora:%Y-%m-%d}", f"{ahora:%H}", r.get("clave") or r["radiador"].lower(),
                        num(r.get("sensor")), "" if r.get("humedad") is None else f"{float(r['humedad']):.0f}",
                        "" if r.get("solo_sensor") else r.get("toca", ""),
                        num(r.get("base")) if r.get("toca") == "confort" else ""])


def legible(nota):
    """Nota tecnica -> texto para el diario."""
    import re
    for a, b in (("temperaturas base", "sin ajuste por el tiempo"), ("sensacion", "sensación"),
                 ("minima noche", "mínima esta noche"), ("correccion", "corrección"), (" -> ", " → "),
                 ("norte y frio", "norte y frío"), ("sur con sol", "al sur y con sol")):
        nota = nota.replace(a, b)
    return re.sub(r"(\d)\.(\d)", r"\1,\2", nota)


def coma(x):
    return f"{float(x):.1f}".replace(".", ",")


def vigilar(nombre, clave, est, a, perdido, confort, sensores, modos, avisos, ahora, eco=None):
    """Anota en el diario cuando un radiador cambia de estado (solo el cambio, no cada hora)."""
    k = nombre
    antes = modos.get(k)
    ahora_m = "perdido" if perdido else a.get("mode")
    if ahora_m and ahora_m != antes:
        if ahora_m == "perdido":
            diario.anotar("Sin conexión", nombre, "la centralita no lo encuentra (¿sin corriente o fuera de alcance?)", ahora)
        elif ahora_m == "off":
            diario.anotar("Apagado", nombre, "el radiador está apagado", ahora)
        elif ahora_m in ("manual", "modified_auto"):
            diario.anotar("Cambiado a mano", nombre,
                          f"modo {'manual' if ahora_m == 'manual' else 'automático cambiado a mano'}"
                          f", {coma(a.get('stemp') or 0)} °C", ahora)
        elif ahora_m == "auto" and antes:
            tipo = {"perdido": "Conectado de nuevo", "off": "Encendido de nuevo"}.get(antes, "Vuelve al programa")
            diario.anotar(tipo, nombre, "funciona otra vez en automático", ahora)
        modos[k] = ahora_m

    s = sensor_de(clave, est, sensores or []) if sensores else None
    if not s:
        return
    real = s[1]
    prog = programa_semanal(est["horario"])
    aviso = None
    if CONFORT not in prog:
        # siempre en eco (cuarto bici): solo avisa si se queda muy frio; al entrenar es normal que suba
        confort, en_confort = eco, True
        if real <= eco - 1.0:
            aviso = "frio"
    else:
        en_confort = horas_seguidas_en_confort(prog, ahora) >= 2
        if en_confort and real <= confort - 1.0:
            aviso = "frio"
        elif real >= confort + 1.5:
            aviso = "calor"
    previo = avisos.get(k)
    if aviso is None and previo and not en_confort:
        avisos[k] = None  # fuera de las horas de confort deja de avisar, sin anotarlo
        return
    if aviso != previo:
        if aviso == "frio":
            diario.anotar("Habitación fría", nombre, f"{coma(real)} °C y debería estar a {coma(confort)} °C", ahora)
        elif aviso == "calor":
            diario.anotar("Demasiado calor", nombre, f"{coma(real)} °C, por encima de {coma(confort)} °C", ahora)
        elif previo:
            diario.anotar("Temperatura normal", nombre, f"{coma(real)} °C", ahora)
        avisos[k] = aviso


def leer_extra():
    """Ajustes pedidos por el bot: {estancia: grados de mas o de menos}."""
    try:
        return leer_json("ajustes_bot.json")
    except (FileNotFoundError, ValueError):
        return {}


def guardar_extra(extra):
    with open(CARPETA / "ajustes_bot.json", "w", encoding="utf-8") as f:
        json.dump({k: v for k, v in extra.items() if v}, f, ensure_ascii=False, indent=1)


def poner_fuera(config, fuera):
    """Todos en eco todo el dia (fuera=True) o vuelta al horario normal."""
    tw = conectar()
    for nombre, clave, est, (dev_id, tipo, addr, _) in plan(config, tw.radiadores()):
        prog = [ECO] * 168 if fuera else programa_semanal(est["horario"])
        tw.cambiar(dev_id, tipo, addr, {"units": "C", "prog": prog})
        tw.cambiar(dev_id, tipo, addr, {"mode": "auto"})
    estado = leer_estado()
    estado["_fuera"] = fuera
    guardar_estado(estado)
    diario.anotar("Horario enviado", "Todos",
                  "fuera de casa: todos en eco todo el día" if fuera else "en casa: horario normal")
    diario.generar_pagina(estado.get("_ahora"))


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    prueba = "--prueba" in sys.argv
    orden = args[0] if args else "ver"
    if not ejecutar(orden, prueba):
        sys.exit(1)


def ejecutar(orden, prueba=False):
    """Ejecuta una orden. Devuelve False si ha fallado la conexion (ya queda anotado)."""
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
        elif orden == "consumo":
            dias = next((int(a) for a in sys.argv[2:] if a.isdigit()), 7)
            print(texto_consumo(config, dias))
        elif orden == "aprendizaje":
            print(aprende.resumen())
        elif orden == "enchufes":
            orden_enchufes(config)
        elif orden == "sensores":
            orden_sensores(config)
        elif orden == "registro":
            diario.generar_pagina(leer_estado().get("_ahora"))
            print("Registro:", diario.PAGINA)
            if hasattr(__import__("os"), "startfile"):
                __import__("os").startfile(diario.PAGINA)
            return True
        else:
            print(__doc__)
            return True
    except urllib.error.HTTPError as e:
        return fallo(orden, f"error del servidor TermoWeb ({e.code})",
                     f"error del servidor ({e.code}) en {e.url}: {e.read().decode(errors='replace')[:300]}")
    except urllib.error.URLError as e:
        return fallo(orden, "sin conexión a internet o con TermoWeb", f"sin conexion: {e.reason}")
    else:
        if orden == "ajustar" and not prueba:
            estado = leer_estado()
            if estado.pop("_error", None):
                diario.anotar("Conexión recuperada", "Todos", "vuelve a funcionar la conexión")
                guardar_estado(estado)
                diario.generar_pagina(estado.get("_ahora"))
        return True


def fallo(orden, corto, largo):
    registrar(largo)
    if orden == "ajustar":
        estado = leer_estado()
        if not estado.get("_error"):  # solo la primera vez, no cada hora
            diario.anotar("Error", "Todos", corto)
            estado["_error"] = corto
            guardar_estado(estado)
        diario.generar_pagina(estado.get("_ahora"))
    return False


if __name__ == "__main__":
    main()
