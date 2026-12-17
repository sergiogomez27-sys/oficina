"""Actualiza la herramienta desde GitHub (la orden «actualizar» del bot, o doble clic aqui).

- Descarga solo los archivos de la carpeta termoweb que hayan cambiado en GitHub.
- Nunca toca los archivos con claves ni los datos (no estan en GitHub).
- config.json no se sobrescribe: solo se le añaden los ajustes nuevos que no tenga.
- Antes de cambiar nada guarda una copia de lo anterior en la carpeta «copia_anterior».
- Comprueba que cada .py nuevo se puede leer antes de instalar nada: o se instala todo o nada.
"""

import hashlib
import json
import shutil
import sys
import urllib.parse
import urllib.request
from pathlib import Path

CARPETA = Path(__file__).resolve().parent
REPO = "sergiogomez27-sys/oficina"
RAMA = "main"
RUTA = "termoweb"
NO_TOCAR = {"config.json"}  # se mezcla, no se sobrescribe
APLICADOS = CARPETA / "cambios_aplicados.json"
COPIA = CARPETA / "copia_anterior"


def _pedir(url):
    peticion = urllib.request.Request(url, headers={"User-Agent": "termoweb-actualizar",
                                                    "Accept": "application/vnd.github+json"})
    with urllib.request.urlopen(peticion, timeout=60) as r:
        return r.read()


def _sha_git(datos):
    return hashlib.sha1(b"blob %d\0" % len(datos) + datos).hexdigest()


def _mezclar_config(nuevo):
    """Añade a config.json los ajustes de primer nivel que aun no tiene. Devuelve los añadidos."""
    actual_txt = (CARPETA / "config.json").read_text(encoding="utf-8")
    actual = json.loads(actual_txt)
    faltan = {k: v for k, v in json.loads(nuevo).items() if k not in actual}
    if not faltan:
        return []
    actual.update(faltan)
    (CARPETA / "config.json").write_text(json.dumps(actual, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return [k for k in faltan if not k.startswith("_")]


def _cambios_forzados():
    """Aplica una sola vez los cambios de cambios_config.json. Devuelve los motivos."""
    try:
        cambios = json.loads((CARPETA / "cambios_config.json").read_text(encoding="utf-8")).get("cambios", [])
        hechos = json.loads(APLICADOS.read_text(encoding="utf-8")) if APLICADOS.exists() else []
    except (FileNotFoundError, ValueError):
        return []
    pendientes = [c for c in cambios if c["id"] not in hechos]
    if not pendientes or not (CARPETA / "config.json").exists():
        return []
    config = json.loads((CARPETA / "config.json").read_text(encoding="utf-8"))
    for c in pendientes:
        config[c["clave"]] = c["valor"]
        hechos.append(c["id"])
    (CARPETA / "config.json").write_text(json.dumps(config, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    APLICADOS.write_text(json.dumps(hechos, indent=1), encoding="utf-8")
    return [c.get("motivo") or c["clave"] for c in pendientes]


def actualizar():
    """Devuelve un texto con lo que ha hecho."""
    lista = json.loads(_pedir(f"https://api.github.com/repos/{REPO}/contents/{RUTA}?ref={RAMA}"))
    nuevos = {}
    config_nueva = None
    for f in lista:
        if f.get("type") != "file":
            continue
        local = CARPETA / f["name"]
        if f["name"] in NO_TOCAR:
            config_nueva = _pedir(f["download_url"]).decode("utf-8")
            continue
        if local.exists() and _sha_git(local.read_bytes()) == f["sha"]:
            continue
        datos = _pedir(f["download_url"])
        if _sha_git(datos) != f["sha"]:
            raise RuntimeError(f"{f['name']} ha llegado incompleto; no he cambiado nada")
        if f["name"].endswith(".py"):
            compile(datos, f["name"], "exec")  # si no se puede leer, no se instala nada
        nuevos[f["name"]] = datos

    if nuevos:
        COPIA.mkdir(exist_ok=True)
        for nombre in nuevos:
            if (CARPETA / nombre).exists():
                shutil.copy2(CARPETA / nombre, COPIA / nombre)
        for nombre, datos in nuevos.items():
            temporal = CARPETA / (nombre + ".nuevo")
            temporal.write_bytes(datos)
            temporal.replace(CARPETA / nombre)
    añadidos = _mezclar_config(config_nueva) if config_nueva and (CARPETA / "config.json").exists() else []
    forzados = _cambios_forzados()

    if not nuevos and not añadidos and not forzados:
        return "Ya está todo al día. No había nada nuevo."
    texto = []
    if nuevos:
        texto.append("Actualizado: " + ", ".join(sorted(nuevos)) + ".")
        texto.append("Lo anterior queda en la carpeta copia_anterior.")
    if añadidos:
        texto.append("Ajustes nuevos en config.json: " + ", ".join(añadidos) + ".")
    if forzados:
        texto.append("Cambiado en config.json: " + "; ".join(forzados) + ".")
    if any(n.endswith(".py") for n in nuevos):
        texto.append("Me reinicio en unos segundos con la versión nueva.")
    return "\n".join(texto)


if __name__ == "__main__":
    try:
        print(actualizar())
    except Exception as e:
        print("No he podido actualizar:", e)
    if sys.stdin and sys.stdin.isatty():
        input("\nPulsa Intro para cerrar.")
