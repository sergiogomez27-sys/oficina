"""Parte diario: resumen del dia anterior (tiempo, consumo, temperaturas, enchufe, incidencias y
aprendizaje). El bot lo manda por Telegram cada mañana a las 6:30; tambien con «parte»."""

import csv
import datetime as dt
import json
import urllib.parse
import urllib.request

import aprende
import casa
import diario
import termoweb as tw

DIAS = ["lunes", "martes", "miércoles", "jueves", "viernes", "sábado", "domingo"]


def c(x, d=1):
    return f"{x:.{d}f}".replace(".", ",")


def tiempo_de(config, dia):
    """(minima, maxima, media) de fuera ese dia, de Open-Meteo (tambien guarda los dias pasados)."""
    u = config["ubicacion"]
    q = urllib.parse.urlencode({"latitude": u["lat"], "longitude": u["lon"], "hourly": "temperature_2m",
                                "timezone": u.get("zona_horaria", "Europe/Madrid"),
                                "start_date": dia.isoformat(), "end_date": dia.isoformat()})
    with urllib.request.urlopen("https://api.open-meteo.com/v1/forecast?" + q, timeout=20) as r:
        t = [x for x in json.load(r)["hourly"]["temperature_2m"] if x is not None]
    return min(t), max(t), sum(t) / len(t)


def temperaturas_de(dia):
    """{habitacion: [filas de temperaturas.csv]} de ese dia."""
    if not tw.HISTORIAL.exists():
        return {}
    hab = {}
    with open(tw.HISTORIAL, encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f, delimiter=";"):
            if r["fecha"] == dia.isoformat():
                hab.setdefault(r["habitacion"], []).append(r)
    return hab


def num(x):
    try:
        return float(x)
    except (TypeError, ValueError):
        return None


def texto_parte(config=None, dia=None):
    config = config or tw.leer_json("config.json")
    dia = dia or dt.date.today() - dt.timedelta(days=1)
    lineas = [f"📋 Parte del {DIAS[dia.weekday()]} {dia:%d/%m}", ""]

    try:
        mn, mx, md = tiempo_de(config, dia)
        lineas.append(f"🌡 Fuera: mínima {c(mn)} °C, máxima {c(mx)} °C (media {c(md)} °C)")
    except Exception:
        lineas.append("🌡 Fuera: sin datos del tiempo")

    try:
        fechas, filas, precio = tw.consumo(config, (dt.date.today() - dia).days + 8)
        total = sum(r[1].get(dia, 0) for r in filas)
        antes = [f for f in fechas if f < dia][-7:]
        media = sum(sum(r[1].get(f, 0) for r in filas) for f in antes) / len(antes) if antes else None
        comp = ""
        if media:
            dif = (total - media) / media * 100
            comp = (f" ({abs(dif):.0f} % {'más' if dif >= 0 else 'menos'} que la media de la semana,"
                    f" {c(media)} kWh)")
        lineas.append(f"⚡ Consumo: {c(total)} kWh · {c(total * precio, 2)} €{comp}")
        por = sorted(((n, r.get(dia, 0)) for n, r in filas), key=lambda x: -x[1])
        lineas.append("   " + " · ".join(f"{n} {c(k)}" for n, k in por if k >= 0.05))
    except Exception as e:
        lineas.append(f"⚡ Consumo: no he podido leerlo ({e})")

    hab = temperaturas_de(dia)
    if hab:
        lineas += ["", "🏠 Habitaciones (horas de confort):"]
        for nombre, filas in hab.items():
            conf = [(num(r["sensor"]), num(r["objetivo_habitacion"])) for r in filas
                    if r["toca"] == "confort" and num(r["sensor"]) is not None]
            todas = [num(r["sensor"]) for r in filas if num(r["sensor"]) is not None]
            if conf:
                vals = [s for s, _ in conf]
                obj = max(o for _, o in conf if o is not None) if any(o for _, o in conf) else None
                bien = sum(1 for s, o in conf if o is None or s >= o - 0.5)
                lineas.append(f"• {nombre}: media {c(sum(vals) / len(vals))} °C, mínima {c(min(vals))} °C"
                              + (f", objetivo {c(obj)} °C → {bien} de {len(conf)} h bien" if obj else ""))
            elif todas:
                hum = [num(r["humedad"]) for r in filas if num(r["humedad"]) is not None]
                lineas.append(f"• {nombre}: entre {c(min(todas))} y {c(max(todas))} °C"
                              + (f", humedad máxima {max(hum):.0f} %" if hum else ""))
    else:
        lineas += ["", "🏠 Habitaciones: todavía no hay historial (se apunta cada hora desde hoy)."]

    est = tw.leer_estado()
    for nombre, e in config.get("enchufes", {}).items():
        kwh = est.get("_enchufes", {}).get(nombre, {}).get("kwh", {}).get(dia.isoformat(), 0)
        horas = kwh / (e.get("potencia", 1000) / 1000)
        lineas.append(f"🔌 {nombre}: {c(horas)} h encendido (unos {c(kwh)} kWh)")

    ev = [r for r in diario.leer_eventos(dias=(dt.date.today() - dia).days + 1)
          if r["fecha"] == dia.isoformat() and diario.TIPOS.get(r["tipo"]) in ("mal", "aviso")]
    if ev:
        lineas += ["", f"⚠ Incidencias ({len(ev)}):"]
        lineas += [f"   {r['hora']} {r['radiador']}: {r['tipo']}" for r in ev[:6]]
        if len(ev) > 6:
            lineas.append(f"   … y {len(ev) - 6} más (escribe «registro»)")
    else:
        lineas += ["", "✅ Sin incidencias."]

    lineas += ["", texto_mes(config)]

    apr = aprende.leer()
    if apr:
        listas = [k for k, m in apr.items() if m["n"] >= aprende.MINIMO]
        faltan = [f"{k} {m['n']}/{aprende.MINIMO}" for k, m in apr.items() if m["n"] < aprende.MINIMO]
        lineas.append("🧠 Aprendizaje: " + "; ".join(
            x for x in ((", ".join(listas) + " ya aprendido") if listas else "",
                        ("aprendiendo " + ", ".join(faltan)) if faltan else "") if x))
    return "\n".join(lineas)


MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre",
         "octubre", "noviembre", "diciembre"]


def texto_mes(config=None):
    """Lo que lleva gastado el mes: toda la casa (Datadis) y cuanto de eso son las calefacciones."""
    config = config or tw.leer_json("config.json")
    hoy = dt.date.today()
    inicio = hoy.replace(day=1)
    precio = config.get("precio_kwh", 0.15)
    lineas = [f"📅 {MESES[hoy.month - 1].capitalize()} hasta hoy ({hoy.day} días)"]

    try:
        fechas, filas, precio = tw.consumo(config, hoy.day)
        cal = {f: sum(r[1].get(f, 0) for r in filas) for f in fechas if f >= inicio}
    except Exception as e:
        return "\n".join(lineas + [f"No he podido leer las calefacciones ({e})."])
    total_cal = sum(cal.values())

    try:
        dias_casa = casa.dias_del_mes(hoy)
    except Exception as e:
        dias_casa, error = None, str(e)
    else:
        error = None

    if dias_casa:
        con_datos = sorted(d for d, k in dias_casa.items() if k > 0)
        ultimo = dt.date.fromisoformat(con_datos[-1]) if con_datos else None
        if ultimo:
            total_casa = sum(dias_casa.values())
            cal_mismos = sum(k for f, k in cal.items() if f <= ultimo)
            parte_cal = cal_mismos / total_casa * 100 if total_casa else 0
            lineas += [f"🏠 Toda la casa (hasta el {ultimo:%d/%m}): {c(total_casa)} kWh · unos {c(total_casa * precio, 2)} €",
                       f"🔥 Calefacciones esos días: {c(cal_mismos)} kWh · {c(cal_mismos * precio, 2)} € "
                       f"({parte_cal:.0f} % de la casa)",
                       f"   Resto de la casa: {c(total_casa - cal_mismos)} kWh"]
            if ultimo < hoy:
                lineas.append(f"🔥 Calefacciones hasta hoy: {c(total_cal)} kWh · {c(total_cal * precio, 2)} €")
        else:
            dias_casa = None
    if not dias_casa:
        lineas.append(f"🔥 Calefacciones: {c(total_cal)} kWh · {c(total_cal * precio, 2)} €")
        if error:
            lineas.append(f"🏠 Toda la casa: Datadis no responde ahora ({error[:80]}).")
        elif not casa.CREDENCIALES.exists():
            lineas.append("🏠 Toda la casa: falta datadis.json (alta gratis en datadis.es).")
        else:
            lineas.append("🏠 Toda la casa: Datadis aún no tiene datos de este mes.")
    completos = [k for f, k in cal.items() if f < hoy]
    if completos:
        dias_mes = ((inicio + dt.timedelta(days=32)).replace(day=1) - inicio).days
        prev = sum(completos) / len(completos) * dias_mes
        lineas.append(f"   Calefacciones a final de mes, a este ritmo: unos {c(prev, 0)} kWh · {c(prev * precio, 0)} €")
    lineas.append("   (€ solo de energía con impuestos, sin la potencia)")
    return "\n".join(lineas)


if __name__ == "__main__":
    print(texto_parte())
