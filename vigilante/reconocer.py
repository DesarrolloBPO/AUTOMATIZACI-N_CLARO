# -*- coding: utf-8 -*-
"""
RECONOCER — se corre UNA VEZ en cada máquina de robot
=====================================================

No toca nada. Solo mira el equipo y responde las tres cosas que hacen falta
para dejar el vigilante andando:

  1. ¿Se ve el buzón desde aquí, y con qué robots dentro?
  2. ¿Dónde están los scripts del RPA?
  3. ¿En qué variable de cada uno se pega hoy la ruta del Excel?

Y con eso imprime el bloque `SCRIPTS` ya hecho, para copiar y pegar dentro de
`vigilante.py`.

    python reconocer.py

Busca reconociendo la forma de la línea que hoy se edita a mano: un nombre, un
igual, y una ruta que termina en .xlsx. Por eso encuentra los scripts sin que
haya que decirle cómo se llaman.
"""

import io
import json
import os
import re
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import vigilante


# Hasta dónde bajar en cada sitio. Poco a propósito: los scripts del RPA están
# a la vista, no enterrados; y bajar más es esperar minutos sin necesidad.
HONDURA = 4

# Lo que no se mira: el sistema, los programas y las carpetas de librerías.
# Sin esto, la búsqueda se va media hora dentro de site-packages.
SALTAR = {
    "windows", "program files", "program files (x86)", "programdata",
    "appdata", "node_modules", "site-packages", "__pycache__", ".git",
    ".venv", "venv", "env", "system volume information", "intel", "perflogs",
    "recovery", "boot", "msocache",
}


def saltar(nombre):
    return nombre.lower() in SALTAR or nombre.startswith(".") or "Recycle" in nombre


def raices():
    """Dónde buscar: las unidades del equipo y la carpeta del usuario."""
    sitios = []

    for letra in "CDEF":
        unidad = letra + ":" + os.sep

        if os.path.isdir(unidad):
            sitios.append(unidad)

    casa = os.path.expanduser("~")

    if os.path.isdir(casa):
        sitios.append(casa)

    return sitios


def scripts_del_equipo():
    """
    Todos los .py del equipo que tienen una ruta de Excel pegada dentro.

    Se devuelve, por cada uno, qué variable la lleva y qué ruta trae ahora
    —la de la última corrida—, que es lo que permite reconocerlos de un
    vistazo cuando salen varios.
    """
    mio = os.path.dirname(os.path.abspath(__file__)).lower()
    vistos = set()
    hallazgos = []
    aplicativos = []
    agendamientos = []

    for raiz in raices():
        base = raiz.rstrip(os.sep).count(os.sep)

        for carpeta, subcarpetas, archivos in os.walk(raiz):
            # Se poda la lista de subcarpetas en el sitio: os.walk la respeta,
            # y así ni se entra a lo que no queremos mirar
            if carpeta.rstrip(os.sep).count(os.sep) - base >= HONDURA:
                subcarpetas[:] = []
            else:
                subcarpetas[:] = [s for s in subcarpetas if not saltar(s)]

            if carpeta.lower().startswith(mio):
                continue

            # El aplicativo del RPA y la carpeta de agendamiento se anotan al
            # pasar por ellos: son la respuesta a cómo hay que darle la ruta
            if "app_config.json" in archivos:
                aplicativos.append(os.path.join(carpeta, "app_config.json"))

            if os.path.basename(carpeta).lower() == "rpa_agendamiento":
                agendamientos.append(carpeta)

            for archivo in archivos:
                if not archivo.lower().endswith(".py"):
                    continue

                ruta = os.path.join(carpeta, archivo)
                clave = ruta.lower()

                if clave in vistos:
                    continue

                vistos.add(clave)

                try:
                    contenido = vigilante.leer_script(ruta)[0]
                except OSError:
                    continue

                variables = vigilante.variables_de_ruta(contenido)

                if not variables:
                    continue

                elegida = vigilante.variable_del_script(ruta, contenido, avisar=False)

                hallazgos.append({
                    "ruta": ruta,
                    "elegida": elegida,
                    "otras": [n for n in variables if n != elegida],
                    "pegada": ruta_pegada(contenido, elegida),
                    "tocado": os.path.getmtime(ruta),
                })

    return hallazgos, aplicativos, agendamientos


def ruta_pegada(contenido, variable):
    """La ruta que el script trae puesta ahora mismo, para poder reconocerlo."""
    for nombre, _comilla, valor in vigilante.ASIGNACION.findall(contenido):
        if nombre == variable:
            return valor

    return ""


# El orden en que se corren: primero agendamiento, después RR. Lo que no se
# reconozca va al final, para que se vea pero no se cuele en medio.
ORDEN = ("agendamiento", "agenda", "rr")


def peso(hallazgo):
    nombre = os.path.basename(hallazgo["ruta"]).lower()

    for posicion, clave in enumerate(ORDEN):
        if clave in nombre:
            return (posicion, nombre)

    return (len(ORDEN), nombre)


def contar_aplicativo(aplicativos, agendamientos):
    """
    Si el equipo tiene el aplicativo del RPA, es por ahí por donde hay que entrar.

    Importa la diferencia: con el aplicativo, la ruta del Excel se pone en su
    configuración y en el `.env` de agendamiento, y cada bot corre con SU
    intérprete —Consulta RR necesita uno de 32 bits por el DLL del emulador, y
    Agendamiento uno de 64—. Sin él, la ruta va pegada dentro del código.
    """
    if not aplicativos and not agendamientos:
        print("  No veo el aplicativo RPA_App ni una carpeta RPA_Agendamiento.")
        print("  Entonces la ruta va pegada en el código, como en la lista de abajo.")
        print()
        return

    for config in aplicativos:
        print(f"  Aplicativo RPA_App:  {config}")

        try:
            datos = json.loads(io.open(config, encoding="utf-8").read())
        except (OSError, ValueError) as error:
            print(f"      no se pudo leer ({error})")
            continue

        for bot in ("consulta", "agendamiento"):
            trozo = datos.get(bot) or {}
            script = trozo.get("script", "")
            piton = trozo.get("python", "")
            print(f"      {bot}:")
            print(f"          script:  {script}{'' if os.path.isfile(script) else '   <- NO EXISTE'}")
            print(f"          python:  {piton or '(sin configurar)'}"
                  f"{'' if not piton or os.path.isfile(piton) else '   <- NO EXISTE'}")

        encadena = (datos.get("app") or {}).get("encadenar")
        print(f"      encadena Consulta RR -> Agendamiento: {'sí' if encadena else 'no'}")
        print()

    for carpeta in agendamientos:
        env = os.path.join(carpeta, ".env")
        principal = os.path.join(carpeta, "main.py")
        print(f"  Agendamiento:  {carpeta}")
        print(f"      main.py:   {'está' if os.path.isfile(principal) else 'NO ESTÁ'}")
        print(f"      .env:      {'está' if os.path.isfile(env) else 'NO ESTÁ'}"
              f"{'  (la ruta del Excel va en LOCAL_EXCEL_PATH)' if os.path.isfile(env) else ''}")
        print()


def contar(cantidad, singular, plural):
    return f"{cantidad} {singular if cantidad == 1 else plural}"


def main():
    print("=" * 68)
    print("  RECONOCER — qué hay en este equipo")
    print("=" * 68)
    print(f"  Equipo:   {os.environ.get('COMPUTERNAME', '?')}")
    print(f"  Usuario:  {os.environ.get('USERNAME', '?')}")
    print(f"  Python:   {sys.version.split()[0]}  ({sys.executable})")
    print()

    # --- 1. El buzón ---
    print("-- 1. El buzón " + "-" * 52)
    buzon = vigilante.descubrir_buzon()

    if buzon:
        robots = sorted(
            n for n in os.listdir(buzon) if re.fullmatch(r"RPA\d+", n)
        )
        print(f"  Se ve en:  {buzon}")
        print(f"  Robots:    {', '.join(robots)}")
        print()
        print("  Pon en ROBOT, dentro de vigilante.py, cuál de esos es este equipo.")
    else:
        print("  NO se ve. Busqué en:")

        for relativa in vigilante.CANDIDATAS:
            ruta = os.path.join(os.path.expanduser("~"), relativa)
            estado = "existe pero sin robots" if os.path.isdir(ruta) else "no existe"
            print(f"     {estado:24s} {ruta}")

        print()
        print("  Falta enlazarlo: en SharePoint, sobre la carpeta AuRPA_Buzon,")
        print("  «Agregar acceso directo a OneDrive».")

    print()

    # --- 2 y 3. Los scripts y su variable ---
    print("-- 2. El RPA en este equipo " + "-" * 39)
    print("  Buscando… (tarda un poco, está mirando el disco)")
    empezo = time.time()
    encontrados, aplicativos, agendamientos = scripts_del_equipo()
    hallazgos = sorted(encontrados, key=peso)
    print(f"  Listo en {time.time() - empezo:.0f} s.")
    print()

    contar_aplicativo(aplicativos, agendamientos)

    print(f"  {contar(len(hallazgos), 'script', 'scripts')} con una ruta de Excel "
          f"pegada dentro:")
    print()

    if not hallazgos:
        print("  No encontré ninguno. Puede ser que el script guarde la ruta de otra")
        print("  forma, o que esté en un sitio al que no llegué. Ábrelo y mira cómo se")
        print("  llama la variable donde se pega la ruta; eso es lo que hay que poner.")
        return 1

    for hallazgo in hallazgos:
        print(f"  {hallazgo['ruta']}")
        print(f"      variable:  {hallazgo['elegida']}")

        if hallazgo["otras"]:
            print(f"      (también:  {', '.join(hallazgo['otras'])})")

        print(f"      trae hoy:  {hallazgo['pegada']}")
        print(f"      tocado:    {time.strftime('%d/%m/%Y %H:%M', time.localtime(hallazgo['tocado']))}")
        print()

    # --- El bloque listo para pegar ---
    print("-- 3. Para pegar en vigilante.py " + "-" * 35)
    print()
    print("SCRIPTS = [")

    for hallazgo in hallazgos:
        medio = '", "variable": "'
        print('    {"ruta": r"' + hallazgo["ruta"] + medio + hallazgo["elegida"] + '"},')

    print("]")
    print()
    print("  Deja solo los que corre este robot, y en el orden en que se corren.")
    print("  Si el orden de arriba ya es el bueno, se copia tal cual.")
    print()

    return 0


if __name__ == "__main__":
    try:
        codigo = main()
    except KeyboardInterrupt:
        codigo = 1

    input("Enter para cerrar…")
    sys.exit(codigo)
