"""Bot de Telegram de la calefaccion. Se deja funcionando siempre (en el PC o en una Raspberry).

- Cada hora (a y 5) hace lo mismo que "termoweb.py ajustar": tiempo, sensores y registro.
- Avisa por Telegram de las incidencias en cuanto se apuntan en eventos.csv.
- Entiende mensajes como "estado", "sube medio grado al salon", "fuera", "en casa", "registro".

Configuracion en telegram.json (ver telegram.ejemplo.json). La primera persona que escribe /start
al bot queda como duena; para dar acceso a alguien mas, escribe "invitar" y pasale el codigo.
"""

import csv
import datetime as dt
import json
import os
import random
import re
import socket
import sys
import time
import traceback
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

CARPETA = Path(__file__).resolve().parent
sys.path.insert(0, str(CARPETA))

import actualizar  # noqa: E402
import aprende  # noqa: E402
import diario  # noqa: E402
import parte  # noqa: E402
import termoweb as tw  # noqa: E402

AJUSTES = CARPETA / "telegram.json"
AVISAR = {"mal", "aviso", "bien"}  # tipos del diario que se mandan por Telegram

AYUDA = """Puedo hacer esto:

• estado: cómo está cada habitación ahora
• sube medio grado al salón / baja 1 grado en el cuarto de Fede / sube todo 0,5
• normal salón (o normal todo): quita lo que hayas subido o bajado
• fuera: todos los radiadores en eco hasta que vuelvas
• en casa: vuelve el horario normal
• registro: los últimos sucesos
• consumo (o consumo 30): kWh y euros de cada día y de cada radiador
• ajustar: aplica ahora el tiempo y los sensores (lo hago solo cada hora)
• enchufe apagado / enchufe auto: parar o volver a poner solo el radiador del enchufe de Fede
• mes: lo gastado este mes, toda la casa y cuánto son las calefacciones
• parte: el resumen de ayer (te lo mando solo cada mañana)
• aprendizaje: lo que he aprendido de cada radiador
• actualizar: me descargo los últimos cambios de Claude y me reinicio
• invitar: código para que otra persona use el bot
• avisos de cambios sí / no: avisarte también de cada cambio de temperatura"""


# ---------------------------------------------------------------- Telegram

def leer_ajustes():
    with open(AJUSTES, encoding="utf-8") as f:
        return json.load(f)


def guardar_ajustes(a):
    with open(AJUSTES, "w", encoding="utf-8") as f:
        json.dump(a, f, ensure_ascii=False, indent=1)


def api(token, metodo, **datos):
    peticion = urllib.request.Request(
        f"https://api.telegram.org/bot{token}/{metodo}",
        data=json.dumps(datos).encode(), headers={"Content-Type": "application/json"})
    with urllib.request.urlopen(peticion, timeout=70) as r:
        return json.load(r).get("result")


def enviar(a, texto, chat=None):
    for c in ([chat] if chat else a.get("chats", [])):
        try:
            api(a["token"], "sendMessage", chat_id=c, text=texto[:4000])
        except Exception as e:  # sin internet: se pierde ese mensaje, el registro lo conserva
            tw.registrar(f"telegram: no se pudo enviar ({e})")


# ---------------------------------------------------------------- Ordenes

NUM = {"medio": 0.5, "un": 1.0, "uno": 1.0, "dos": 2.0}


def cantidad(texto):
    m = re.search(r"(\d+(?:[.,]\d+)?)", texto)
    if m:
        return float(m.group(1).replace(",", "."))
    for palabra, v in NUM.items():
        if re.search(rf"\b{palabra}\b", texto):
            return v
    return 0.5


def estancias_en(texto, config):
    if re.search(r"\b(todo|todos|toda|casa)\b", texto):
        return list(config["estancias"])
    halladas = []
    for clave, est in config["estancias"].items():
        palabras = [clave] + clave.split() + est.get("buscar", [])
        palabras = [p for p in palabras if len(p) > 3 and p not in ("cuarto", "habitacion")]
        if any(tw.sin_acentos(p) in texto for p in palabras):
            halladas.append(clave)
    return halladas


def texto_estado():
    estado = tw.leer_estado()
    filas = estado.get("_ahora") or []
    if not filas:
        return "Todavía no tengo datos. Escribe «ajustar» y te lo digo."
    lineas = []
    for r in filas:
        if r.get("enchufe"):
            lineas.append(f"• {r['radiador']}: {'ENCENDIDO' if r.get('encendido') else 'apagado'} ({r.get('motivo', '')})")
            continue
        if r.get("solo_sensor"):
            if r.get("sensor") is not None:
                hum = f", {r['humedad']:.0f} % de humedad" if isinstance(r.get("humedad"), (int, float)) else ""
                lineas.append(f"• {r['radiador']}: {tw.coma(r['sensor'])} °C{hum} (sin radiador)")
            else:
                lineas.append(f"• {r['radiador']}: sensor sin datos (sin radiador)")
            continue
        modo = {"auto": "", "off": " · APAGADO", "manual": " · manual",
                "modified_auto": " · cambiado a mano"}.get(r.get("modo"), "")
        if r.get("perdido"):
            modo = " · SIN CONEXIÓN"
        sensor = f"{tw.coma(r['sensor'])} °C" if r.get("sensor") is not None else "sin sensor"
        lineas.append(f"• {r['radiador']}: {sensor}, toca {r['toca']} "
                      f"({tw.coma(r['objetivo'])} °C){modo}")
    extra = tw.leer_extra()
    if extra:
        lineas.append("\nAjustes pedidos: " + ", ".join(f"{k} {tw.coma(v)}" for k, v in extra.items()))
    if estado.get("_enchufes_pausa"):
        lineas.append("\nEnchufes en pausa: escribe «enchufe auto» para que vuelvan a funcionar solos.")
    if estado.get("_fuera"):
        lineas.append("\nModo FUERA: todos en eco. Escribe «en casa» para volver al horario.")
    return "\n".join(lineas)


def texto_registro(n=12):
    filas = diario.leer_eventos(dias=7)[-n:]
    if not filas:
        return "No hay sucesos en los últimos 7 días."
    return "\n".join(f"{r['fecha'][8:10]}/{r['fecha'][5:7]} {r['hora']} · {r['radiador']} · "
                     f"{r['tipo']}: {r['detalle'].split(' · ')[0]}" for r in reversed(filas))


def atender(a, chat, texto):
    t = tw.sin_acentos(texto.strip())
    config = tw.leer_json("config.json")

    if t in ("/start", "/ayuda", "ayuda", "hola", "?"):
        return AYUDA
    if t.startswith("estado") or "como esta" in t or t == "/estado":
        tw.ejecutar("ajustar")
        return texto_estado()
    if "consumo" in t or "gasto" in t or "gastado" in t or "factura" in t:
        m = re.search(r"\d+", t)
        return tw.texto_consumo(config, min(int(m.group()), 60) if m else 7)
    if t.startswith("registro") or "incidencia" in t or t == "/registro":
        return texto_registro()
    if t.startswith("ajustar") or t == "/ajustar":
        ok = tw.ejecutar("ajustar")
        return ("Hecho.\n\n" + texto_estado()) if ok else "No he podido conectar con TermoWeb. Lo reintento cada hora."
    if t.startswith("fuera") or "nos vamos" in t or "no estamos" in t:
        tw.poner_fuera(config, True)
        return "Hecho: todos los radiadores en eco todo el día. Escribe «en casa» cuando volváis."
    if t.startswith("en casa") or "volvemos" in t or "ya estamos" in t:
        tw.poner_fuera(config, False)
        tw.ejecutar("ajustar")
        return "Bienvenidos. Vuelve el horario normal.\n\n" + texto_estado()
    if t.startswith("actualiza") or t == "/actualizar":
        try:
            return actualizar.actualizar()
        except Exception as e:
            return f"No he podido actualizar: {e}\nNo he cambiado nada."
    if t in ("mes", "/mes") or "del mes" in t or "este mes" in t:
        return parte.texto_mes(config)
    if t.startswith("parte") or t == "/parte":
        return parte.texto_parte(config)
    if "aprend" in t:
        return aprende.resumen()
    if t.startswith("enchufe"):
        estado = tw.leer_estado()
        pausa = bool(re.search(r"\b(apaga|apagado|apagalo|pausa|para|no|off)\b", t))
        estado["_enchufes_pausa"] = pausa
        tw.guardar_estado(estado)
        tw.ejecutar("enchufes")
        return ("Enchufes apagados y en pausa. Escribe «enchufe auto» para que vuelvan a funcionar solos."
                if pausa else "Enchufes en automático otra vez.") + "\n\n" + texto_estado()
    if t.startswith("invitar"):
        codigo = f"{random.randint(0, 999999):06d}"
        a["invitacion"] = {"codigo": codigo, "hasta": time.time() + 600}
        guardar_ajustes(a)
        return f"Código: {codigo}\nLa otra persona tiene que escribírmelo en los próximos 10 minutos."
    if t.startswith("avisos de cambios"):
        a["avisar_cambios"] = t.rstrip(" .!").endswith("si")
        guardar_ajustes(a)
        return "Te avisaré también de cada cambio de temperatura." if a["avisar_cambios"] \
            else "Solo te avisaré de las incidencias."

    sube = re.search(r"\b(sube|subir|subele|subid)\b|mas calor|(tengo|tenemos|hace|pasamos) frio", t)
    baja = re.search(r"\b(baja|bajar|bajale|bajad)\b|menos calor|(tengo|tenemos|hace|pasamos) calor", t)
    normal = t.startswith("normal") or "quita" in t
    if sube or baja or normal:
        cuales = estancias_en(t, config)
        if not cuales:
            return ("¿En qué habitación? Por ejemplo: «sube medio grado al salón». "
                    "Habitaciones: " + ", ".join(config["estancias"]))
        extra = tw.leer_extra()
        for k in cuales:
            if normal:
                extra.pop(k, None)
            else:
                v = extra.get(k, 0) + (cantidad(t) if sube else -cantidad(t))
                extra[k] = max(-3.0, min(3.0, round(v * 2) / 2))
        tw.guardar_extra(extra)
        diario.anotar("Cambio de temperatura", ", ".join(cuales),
                      "pedido por Telegram: " + ("vuelve a lo normal" if normal else
                                                 ", ".join(f"{k} {tw.coma(extra.get(k, 0))} °C" for k in cuales)))
        ok = tw.ejecutar("ajustar")
        return ("Hecho. " if ok else "Apuntado, pero ahora no conecto con TermoWeb: lo aplico en cuanto pueda. ") \
            + "\n\n" + texto_estado()
    return "No te he entendido.\n\n" + AYUDA


# ---------------------------------------------------------------- Bucle

def avisos_nuevos(a):
    """Manda por Telegram las incidencias apuntadas desde la ultima vez."""
    if not diario.EVENTOS.exists():
        return
    with open(diario.EVENTOS, encoding="utf-8-sig", newline="") as f:
        filas = list(csv.DictReader(f, delimiter=";"))
    visto = a.get("visto", None)
    if visto is None:  # primera vez: no mandar todo el historial
        a["visto"] = len(filas)
        guardar_ajustes(a)
        return
    nuevas = filas[visto:]
    if not nuevas:
        return
    for r in nuevas:
        clase = diario.TIPOS.get(r["tipo"], "")
        if clase in AVISAR or (clase == "cambio" and a.get("avisar_cambios")):
            icono = {"mal": "🔴", "aviso": "🟠", "bien": "🟢"}.get(clase, "🔵")
            enviar(a, f"{icono} {r['hora']} · {r['radiador']}\n{r['tipo']}: {r['detalle']}")
    a["visto"] = len(filas)
    guardar_ajustes(a)


def una_sola_vez():
    """Evita dos bots a la vez (por ejemplo, si se abre dos veces)."""
    s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        s.bind(("127.0.0.1", 47321))
    except OSError:
        sys.exit("El bot ya está funcionando.")
    return s


CODIGO = [CARPETA / n for n in ("bot.py", "termoweb.py", "diario.py", "aprende.py", "parte.py", "casa.py", "actualizar.py")]


def version():
    return [p.stat().st_mtime for p in CODIGO if p.exists()]


def main():
    candado = una_sola_vez()
    inicial = version()
    a = leer_ajustes()
    a.setdefault("chats", [])
    a.setdefault("parte", dt.date.today().isoformat())  # el primer parte, la mañana siguiente
    offset = a.get("offset")
    ultima_hora = None
    ultimo_enchufe = 0
    try:  # cambios de config.json que llegaron con «actualizar» (se aplican una sola vez)
        for motivo in actualizar._cambios_forzados():
            tw.registrar(f"config.json cambiado: {motivo}")
    except Exception:
        tw.registrar("bot: no se pudieron aplicar los cambios de config.json\n" + traceback.format_exc())
    tw.registrar("bot de Telegram en marcha")
    if a["chats"]:
        enviar(a, "Calefacción en marcha. Escribe «ayuda» para ver lo que puedo hacer.")

    while True:
        if version() != inicial:  # se ha copiado una version nueva: el bot se reinicia solo
            tw.registrar("bot: version nueva, reiniciando")
            candado.close()
            os.execv(sys.executable, [sys.executable, str(CARPETA / "bot.py")])
        try:
            ahora = dt.datetime.now()
            hora = ahora.strftime("%Y-%m-%d %H")
            if ahora.minute >= 5 and hora != ultima_hora:
                ultima_hora = hora
                tw.ejecutar("ajustar")
            cuando = tw.leer_json("config.json").get("parte_diario", "06:30")
            if cuando and ahora.strftime("%H:%M") >= cuando and a.get("parte") != ahora.date().isoformat():
                a["parte"] = ahora.date().isoformat()  # una vez al dia, aunque falle
                guardar_ajustes(a)
                try:
                    enviar(a, parte.texto_parte())
                except Exception:
                    tw.registrar("bot: error en el parte diario\n" + traceback.format_exc())
            if time.time() - ultimo_enchufe >= 300:  # radiadores con enchufe: cada 5 minutos
                ultimo_enchufe = time.time()
                tw.ejecutar("enchufes")
            avisos_nuevos(a)

            novedades = api(a["token"], "getUpdates", offset=offset, timeout=50,
                            allowed_updates=["message"]) or []
            for u in novedades:
                offset = u["update_id"] + 1
                m = u.get("message") or {}
                chat, texto = (m.get("chat") or {}).get("id"), m.get("text") or ""
                if not chat or not texto:
                    continue
                if chat not in a["chats"]:
                    inv = a.get("invitacion") or {}
                    if not a["chats"] and texto.strip().startswith("/start"):
                        a["chats"].append(chat)
                        respuesta = "Hola. Desde ahora te aviso de la calefacción.\n\n" + AYUDA
                    elif inv and texto.strip() == inv.get("codigo") and time.time() < inv.get("hasta", 0):
                        a["chats"].append(chat)
                        a.pop("invitacion")
                        respuesta = "Bienvenido/a. Ya puedes usar el bot.\n\n" + AYUDA
                    else:
                        respuesta = "Este bot es privado. Pide un código a quien lo usa (escribiendo «invitar»)."
                    a["offset"] = offset
                    guardar_ajustes(a)
                    enviar(a, respuesta, chat)
                    continue
                try:
                    respuesta = atender(a, chat, texto)
                except SystemExit as e:
                    respuesta = f"No he podido: {e}"
                except Exception:
                    tw.registrar("bot: error atendiendo un mensaje\n" + traceback.format_exc())
                    respuesta = "Ha habido un error. Está apuntado en registro.txt."
                enviar(a, respuesta, chat)
                a["offset"] = offset
                guardar_ajustes(a)
        except (urllib.error.URLError, socket.timeout, ConnectionError, TimeoutError):
            time.sleep(30)  # sin internet: se reintenta
        except SystemExit as e:
            tw.registrar(f"bot: {e}")
            time.sleep(60)
        except Exception:
            tw.registrar("bot: error\n" + traceback.format_exc())
            time.sleep(30)


if __name__ == "__main__":
    main()
