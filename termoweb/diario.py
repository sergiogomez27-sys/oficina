"""Registro facil de leer: incidencias y cambios de temperatura de cada radiador.

- eventos.csv: una linea por suceso (fecha;hora;radiador;tipo;detalle). Se abre con Excel u Oficina.
- registro.html: el mismo registro como pagina, con el estado de ahora arriba. Se abre con doble clic.
"""

import csv
import datetime as dt
import html
from pathlib import Path

CARPETA = Path(__file__).resolve().parent
EVENTOS = CARPETA / "eventos.csv"
PAGINA = CARPETA / "registro.html"
DIAS_EN_PAGINA = 30

# tipo -> clase de color en la pagina
TIPOS = {
    "Cambio de temperatura": "cambio",
    "Horario enviado": "cambio",
    "Apagado": "mal",
    "Sin conexión": "mal",
    "Error": "mal",
    "Habitación fría": "aviso",
    "Demasiado calor": "aviso",
    "Cambiado a mano": "aviso",
    "Sensor sin datos": "aviso",
    "Encendido de nuevo": "bien",
    "Conectado de nuevo": "bien",
    "Temperatura normal": "bien",
    "Vuelve al programa": "bien",
    "Conexión recuperada": "bien",
}

NOMBRE_DIA = ["lunes", "martes", "miercoles", "jueves", "viernes", "sabado", "domingo"]
NOMBRE_MES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
              "septiembre", "octubre", "noviembre", "diciembre"]


def anotar(tipo, radiador, detalle, ahora=None):
    ahora = ahora or dt.datetime.now()
    nuevo = not EVENTOS.exists()
    try:
        with open(EVENTOS, "a", encoding="utf-8-sig" if nuevo else "utf-8", newline="") as f:
            w = csv.writer(f, delimiter=";")
            if nuevo:
                w.writerow(["fecha", "hora", "radiador", "tipo", "detalle"])
            w.writerow([f"{ahora:%Y-%m-%d}", f"{ahora:%H:%M}", radiador, tipo, detalle])
    except OSError:
        pass


def leer_eventos(dias=DIAS_EN_PAGINA):
    if not EVENTOS.exists():
        return []
    desde = (dt.date.today() - dt.timedelta(days=dias)).isoformat()
    with open(EVENTOS, encoding="utf-8-sig", newline="") as f:
        filas = [r for r in csv.DictReader(f, delimiter=";") if r.get("fecha", "") >= desde]
    return filas


def _e(x):
    return html.escape(str(x if x is not None else ""))


def _num(x, sufijo=" °C"):
    if x in (None, ""):
        return "—"
    try:
        return f"{float(x):.1f}".replace(".", ",") + sufijo
    except (TypeError, ValueError):
        return _e(x)


def generar_pagina(ahora_estado=None, ultima=None):
    """Escribe registro.html. ahora_estado: lista de dicts con el estado de cada radiador."""
    eventos = leer_eventos()
    por_dia = {}
    for r in reversed(eventos):
        por_dia.setdefault(r["fecha"], []).append(r)

    incidencias_hoy = sum(1 for r in por_dia.get(dt.date.today().isoformat(), [])
                          if TIPOS.get(r["tipo"]) in ("mal", "aviso"))

    filas_ahora = ""
    for r in ahora_estado or []:
        humedad = f" · {r['humedad']:.0f} %" if isinstance(r.get("humedad"), (int, float)) else ""
        if r.get("enchufe"):
            filas_ahora += (
                f"<tr><td>{_e(r['radiador'])}</td><td><span class='et {'cambio' if r.get('encendido') else ''}'>"
                f"{'enchufe encendido' if r.get('encendido') else 'enchufe apagado'}</span></td>"
                f"<td>{_e(r.get('toca', '—'))}</td><td>{_num(r.get('objetivo'))}</td>"
                f"<td>{_num(r.get('sensor'))}{humedad}</td><td>—</td><td>{_e(r.get('motivo', ''))}</td></tr>\n")
            continue
        if r.get("solo_sensor"):
            filas_ahora += (
                f"<tr><td>{_e(r['radiador'])}</td><td><span class='et'>sin radiador</span></td>"
                f"<td>—</td><td>—</td><td>{_num(r.get('sensor'))}{humedad}</td><td>—</td><td>—</td></tr>\n")
            continue
        modo = {"auto": "automático", "off": "APAGADO", "manual": "manual",
                "modified_auto": "cambiado a mano"}.get(r.get("modo"), r.get("modo") or "—")
        clase = "mal" if r.get("modo") == "off" or r.get("perdido") else (
            "aviso" if r.get("modo") in ("manual", "modified_auto") else "")
        if r.get("perdido"):
            modo = "SIN CONEXIÓN"
        filas_ahora += (
            f"<tr><td>{_e(r['radiador'])}</td><td><span class='et {clase}'>{_e(modo)}</span></td>"
            f"<td>{_e(r.get('toca', '—'))}</td><td>{_num(r.get('objetivo'))}</td>"
            f"<td>{_num(r.get('sensor'))}{humedad}</td><td>{_num(r.get('radiador_mide'))}</td>"
            f"<td>{_num(r.get('confort'))} / {_num(r.get('eco'))}</td></tr>\n")

    bloques = ""
    for fecha, filas in por_dia.items():
        d = dt.date.fromisoformat(fecha)
        titulo = f"{NOMBRE_DIA[d.weekday()]} {d.day} de {NOMBRE_MES[d.month - 1]}"
        titulo = titulo[0].upper() + titulo[1:]
        if d == dt.date.today():
            titulo = "Hoy, " + titulo
        elif d == dt.date.today() - dt.timedelta(days=1):
            titulo = "Ayer, " + titulo
        lineas = "".join(
            f"<tr><td class='hora'>{_e(r['hora'])}</td><td class='rad'>{_e(r['radiador'])}</td>"
            f"<td class='que'><span class='et {TIPOS.get(r['tipo'], '')}'>{_e(r['tipo'])}</span></td>"
            f"<td class='det'>{_e(r['detalle'])}</td></tr>\n" for r in filas)
        bloques += (f"<h3>{_e(titulo)}</h3><div class='tabla'><table class='ev'><thead><tr><th>Hora</th>"
                    f"<th>Radiador</th><th>Qué</th><th>Detalle</th></tr></thead>"
                    f"<tbody>{lineas}</tbody></table></div>\n")
    if not bloques:
        bloques = "<p class='vacio'>Todavía no hay sucesos anotados.</p>"

    ultima = ultima or dt.datetime.now()
    resumen = ("Sin incidencias hoy." if incidencias_hoy == 0 else
               f"{incidencias_hoy} incidencia{'s' if incidencias_hoy != 1 else ''} hoy.")
    pagina = f"""<!doctype html>
<html lang="es"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta http-equiv="refresh" content="600">
<title>Registro calefacción</title>
<style>
:root {{ --fondo:#f6f7f9; --papel:#fff; --texto:#1d2330; --suave:#5d6675; --linea:#e2e5ea;
  --mal:#b42318; --mal-f:#fde8e7; --aviso:#9a5b00; --aviso-f:#fff3dc; --bien:#1b7a3d; --bien-f:#e4f5ea;
  --cambio:#1f5fb8; --cambio-f:#e6eefb; }}
@media (prefers-color-scheme: dark) {{ :root {{ --fondo:#14171c; --papel:#1c2027; --texto:#e7eaf0;
  --suave:#9aa3b2; --linea:#2c323c; --mal:#ff8a80; --mal-f:#3a1d1c; --aviso:#ffc368; --aviso-f:#3a2d14;
  --bien:#7fd69b; --bien-f:#173323; --cambio:#8ab4ff; --cambio-f:#1a2840; }} }}
* {{ box-sizing:border-box; }}
body {{ margin:0; background:var(--fondo); color:var(--texto);
  font:15px/1.45 "Segoe UI", system-ui, sans-serif; }}
main {{ max-width:1000px; margin:0 auto; padding:24px 16px 48px; }}
h1 {{ font-size:24px; margin:0 0 4px; }} h2 {{ font-size:18px; margin:32px 0 8px; }}
h3 {{ font-size:15px; margin:24px 0 6px; color:var(--suave); }}
.sub {{ color:var(--suave); margin:0; }}
.tabla {{ overflow-x:auto; background:var(--papel); border:1px solid var(--linea); border-radius:10px; }}
table {{ border-collapse:collapse; width:100%; }}
th, td {{ text-align:left; padding:8px 12px; border-bottom:1px solid var(--linea); vertical-align:top; }}
tr:last-child td {{ border-bottom:0; }}
th {{ font-size:12px; color:var(--suave); font-weight:600; text-transform:uppercase; letter-spacing:.03em; }}
td.hora {{ font-variant-numeric:tabular-nums; color:var(--suave); white-space:nowrap; }}
.et {{ display:inline-block; padding:1px 8px; border-radius:99px; font-size:13px; white-space:nowrap;
  background:var(--linea); }}
.et.mal {{ background:var(--mal-f); color:var(--mal); font-weight:600; }}
.et.aviso {{ background:var(--aviso-f); color:var(--aviso); }}
.et.bien {{ background:var(--bien-f); color:var(--bien); }}
.et.cambio {{ background:var(--cambio-f); color:var(--cambio); }}
.vacio {{ color:var(--suave); }}
@media (max-width: 640px) {{
  table.ev thead {{ display:none; }}
  table.ev tr {{ display:grid; grid-template-columns:auto 1fr auto; gap:2px 10px; padding:10px 12px;
    border-bottom:1px solid var(--linea); align-items:center; }}
  table.ev tr:last-child {{ border-bottom:0; }}
  table.ev td {{ padding:0; border:0; }}
  table.ev td.rad {{ font-weight:600; }}
  table.ev td.det {{ grid-column:1 / -1; color:var(--suave); font-size:14px; }}
}}
</style></head><body><main>
<h1>Registro de la calefacción</h1>
<p class="sub">Actualizado el {ultima:%d/%m/%Y} a las {ultima:%H:%M}. {_e(resumen)}</p>
<h2>Ahora</h2>
<div class="tabla"><table><thead><tr><th>Radiador</th><th>Modo</th><th>Toca</th><th>Quiere</th>
<th>Habitación (sensor)</th><th>Mide el radiador</th><th>Confort / eco</th></tr></thead>
<tbody>{filas_ahora or "<tr><td colspan='7' class='vacio'>Sin datos todavía.</td></tr>"}</tbody></table></div>
<h2>Sucesos de los últimos {DIAS_EN_PAGINA} días</h2>
{bloques}
</main></body></html>
"""
    try:
        PAGINA.write_text(pagina, encoding="utf-8")
    except OSError:
        pass
