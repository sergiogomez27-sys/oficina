"""Doble clic aqui para aplicarlo todo: muestra los radiadores, envia el horario y las temperaturas
y crea la tarea que lo repite cada hora. La ventana no se cierra hasta que pulses Intro."""

import subprocess
import sys
import traceback
from pathlib import Path

CARPETA = Path(__file__).resolve().parent
sys.path.insert(0, str(CARPETA))


def esperar(texto="\nPulsa Intro para cerrar esta ventana."):
    try:
        input(texto)
    except EOFError:
        pass


def crear_tarea():
    python = Path(sys.executable)
    # pythonw no abre ventana: asi la tarea de cada hora no se ve
    if (python.parent / "pythonw.exe").exists():
        python = python.parent / "pythonw.exe"
    orden = f'"{python}" "{CARPETA / "termoweb.py"}" ajustar'
    r = subprocess.run(
        ["schtasks", "/Create", "/F", "/SC", "HOURLY", "/MO", "1", "/ST", "00:05", "/TN", "TermoWeb ajustar", "/TR", orden],
        capture_output=True, text=True,
    )
    if r.returncode == 0:
        print("Tarea creada: cada hora (a y 5) se ajustan las temperaturas con el tiempo y los sensores.")
    else:
        print("No se pudo crear la tarea:", (r.stderr or r.stdout).strip())


def main():
    import termoweb as t

    if not (CARPETA / "credenciales.json").exists():
        print("Falta credenciales.json en esta carpeta:", CARPETA)
        print("Copia credenciales.ejemplo.json como credenciales.json y pon tu correo y contrasena de TermoWeb.")
        return

    config = t.leer_json("config.json")
    print("=== 1. Radiadores de tu cuenta ===")
    t.orden_ver(config)

    if (CARPETA / "switchbot.json").exists():
        print("\n=== Sensores SwitchBot ===")
        try:
            t.orden_sensores(config)
        except Exception as e:
            print("No se pudieron leer los sensores:", e)

    respuesta = input("\n¿Envio el horario y las temperaturas a estos radiadores? (s/n): ").strip().lower()
    if not respuesta.startswith("s"):
        print("No se ha cambiado nada.")
        return

    print("\n=== 2. Horario ===")
    t.orden_horario(config, prueba=False)
    print("\n=== 3. Temperaturas de hoy ===")
    sys.argv.append("--siempre")
    t.orden_ajustar(config, prueba=False)
    print("\n=== 4. Tarea cada hora ===")
    crear_tarea()
    print("\nListo. Incidencias y cambios: abre registro.html (doble clic) o eventos.csv (Excel).")


if __name__ == "__main__":
    try:
        main()
    except SystemExit as e:
        if e.code not in (None, 0):
            print(e.code if isinstance(e.code, str) else "Ha habido un error (ver arriba).")
    except Exception:
        print("\nHa habido un error. Hazle una foto a esta ventana y mandasela a Claude:\n")
        traceback.print_exc()
    esperar()
