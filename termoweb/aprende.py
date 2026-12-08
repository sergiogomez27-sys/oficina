"""Aprendizaje: que temperatura hay que programar en cada radiador para que el sensor de la
habitacion marque la que queremos.

Cada radiador regula con su propia sonda, que esta pegada a el y marca mas que la habitacion.
Esa diferencia (desfase = lo que mide el radiador - lo que marca el sensor) depende sobre todo
del frio que hace fuera y del sol. Cada hora en confort se apunta una muestra y se ajusta, por
habitacion, este modelo:

    desfase = a + b * (exterior - 10) / 10 + c * sol / 500

con minimos cuadrados recursivos que van olvidando poco a poco lo viejo (las ultimas semanas
pesan mas). Despues, para que la habitacion este a X °C, el radiador se programa a X + desfase.

- aprendizaje.json guarda lo aprendido; datos_aprendizaje.csv, todas las muestras (para
  revisarlas con el plano de la casa o en Excel).
- Hasta tener MINIMO muestras de una habitacion se sigue con la tabla del tiempo de config.json.
"""

import csv
import datetime as dt
import json
from pathlib import Path

CARPETA = Path(__file__).resolve().parent
ARCHIVO = CARPETA / "aprendizaje.json"
DATOS = CARPETA / "datos_aprendizaje.csv"

MINIMO = 12          # muestras antes de fiarse del modelo
OLVIDO = 0.995       # cada muestra nueva pesa un poco mas que las viejas (memoria de ~200 horas)
RUIDO = 0.25         # varianza esperada de una medida (°C²)
INICIO = [1.0, 0.0, 0.0]               # antes de aprender: el radiador marca 1 °C mas
DUDA = [1.0, 0.5, 0.5]                 # cuanto puede moverse cada parametro al principio
LIMITES = (-1.0, 4.0)                  # desfase razonable


def _x(exterior, sol):
    return [1.0, (exterior - 10) / 10, (sol or 0) / 500]


def leer():
    try:
        with open(ARCHIVO, encoding="utf-8") as f:
            return json.load(f)
    except (FileNotFoundError, ValueError):
        return {}


def guardar(datos):
    with open(ARCHIVO, "w", encoding="utf-8") as f:
        json.dump(datos, f, ensure_ascii=False, indent=1)


def _nuevo():
    return {"theta": list(INICIO), "P": [[DUDA[i] if i == j else 0.0 for j in range(3)] for i in range(3)],
            "n": 0, "sin_potencia": 0, "ultima": None, "error_medio": None}


def apuntar(clave, ahora, exterior, sol, radiador, sensor, programado):
    """Una muestra en una habitacion que lleva 2 horas en confort. Como mucho una por hora."""
    todo = leer()
    m = todo.setdefault(clave, _nuevo())
    hora = ahora.strftime("%Y-%m-%d %H")
    if m.get("ultima") == hora:
        return
    x = _x(exterior, sol)
    y = radiador - sensor
    th, P = m["theta"], m["P"]
    prevista = sum(a * b for a, b in zip(th, x))
    error = y - prevista
    Px = [sum(P[i][j] * x[j] for j in range(3)) for i in range(3)]
    s = OLVIDO * RUIDO + sum(x[i] * Px[i] for i in range(3))
    k = [v / s for v in Px]
    m["theta"] = [th[i] + k[i] * error for i in range(3)]
    m["P"] = [[(P[i][j] - k[i] * Px[j]) / OLVIDO for j in range(3)] for i in range(3)]
    m["n"] += 1
    m["ultima"] = hora
    m["error_medio"] = round(abs(error) if m["error_medio"] is None else 0.9 * m["error_medio"] + 0.1 * abs(error), 2)
    if programado is not None and radiador < programado - 0.5:
        m["sin_potencia"] += 1  # el radiador no llega a lo programado: le falta potencia
    guardar(todo)

    nuevo = not DATOS.exists()
    with open(DATOS, "a", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        if nuevo:
            w.writerow(["fecha", "hora", "habitacion", "exterior", "sol", "radiador_mide", "sensor",
                        "programado", "desfase", "desfase_previsto"])
        w.writerow([f"{ahora:%Y-%m-%d}", f"{ahora:%H:%M}", clave, f"{exterior:.1f}", f"{sol or 0:.0f}",
                    f"{radiador:.1f}", f"{sensor:.1f}", "" if programado is None else f"{programado:.1f}",
                    f"{y:.2f}", f"{prevista:.2f}"])


def desfase(clave, exterior, sol, todo=None):
    """Lo que hay que sumar al objetivo de la habitacion para programar el radiador, o None."""
    m = (todo if todo is not None else leer()).get(clave)
    if not m or m["n"] < MINIMO:
        return None
    d = sum(a * b for a, b in zip(m["theta"], _x(exterior, sol)))
    return min(max(d, LIMITES[0]), LIMITES[1])


def resumen(config=None):
    """Texto para la orden «aprendizaje» y el bot."""
    todo = leer()
    if not todo:
        return ("Todavía no he aprendido nada: apunto una muestra por hora en cada habitación con sensor "
                "cuando lleva 2 horas en confort.")
    lineas = ["Lo que he aprendido (cuánto más marca el radiador que la habitación):", ""]
    for clave, m in todo.items():
        def c(x):
            return f"{x:+.1f}".replace(".", ",")
        if m["n"] < MINIMO:
            lineas.append(f"• {clave}: aprendiendo ({m['n']} de {MINIMO} muestras)")
            continue
        frio, templado = desfase(clave, 0, 0, todo), desfase(clave, 12, 0, todo)
        lineas.append(f"• {clave}: {c(frio)} °C con 0 °C fuera, {c(templado)} °C con 12 °C fuera"
                      f" ({m['n']} muestras, acierta ±{str(m['error_medio']).replace('.', ',')} °C)")
        if m["sin_potencia"] >= max(5, m["n"] // 4):
            lineas.append("   ⚠ a menudo no llega a lo programado: le falta potencia a ese radiador")
    return "\n".join(lineas)


if __name__ == "__main__":
    print(resumen())
