# -*- coding: utf-8 -*-
"""
VIGILANTE RPA — se ejecuta EN CADA MÁQUINA DE ROBOT
===================================================

Vigila la bandeja `entrada` de SU robot dentro del buzón. En cuanto llega un
Excel nuevo, hace solo lo que hoy se hace a mano:

  1. Espera a que el archivo termine de llegar (copia o sincronizacion).
  2. Lo pasa a `trabajando`, para que se vea que este robot ya lo tomó.
  3. Le pega la ruta del Excel a cada script del RPA, en su variable.
  4. Ejecuta los scripts, en orden.
  5. Deja el resultado en `salida` y va contando cómo va en `estado`.

Con esto ya no hay que entrar por RustDesk a copiar la ruta ni a darle play.

QUÉ HACE FALTA EN LA MÁQUINA
    Python instalado —el mismo con el que ya corres el RPA— y nada más: no usa
    ninguna librería de fuera.

CÓMO SE DEJA CORRIENDO
    Doble clic a «Vigilante.bat», y se deja esa ventana abierta. Para que
    arranque solo con el equipo, ver el LEEME.

LO ÚNICO QUE HAY QUE TOCAR ES EL BLOQUE DE ABAJO.
"""

import os
import re
import shutil
import subprocess
import sys
import time
import traceback
from datetime import datetime

# La consola de Windows viene en cp1252 y revienta al imprimir cualquier cosa
# fuera de esa tabla —una flecha, una comilla angular—. Sin esto, un mensaje
# con un carácter raro tumbaría la vuelta en vez de contar lo que pasó.
for flujo in (sys.stdout, sys.stderr):
    try:
        flujo.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        # Python viejo o salida redirigida: se sigue igual, solo que los
        # acentos pueden salir raros en pantalla
        pass

# =====================================================================
#  CONFIGURACIÓN — esto es lo que cambia en cada equipo
# =====================================================================

# La carpeta del buzón, tal como se ve DESDE ESTE EQUIPO: la que contiene
# RPA1, RPA2, RPA3…
#
# Dejándolo en None la busca sola entre los sitios donde suele quedar al
# enlazar la carpeta de SharePoint, que no es siempre el mismo: OneDrive le
# antepone el nombre del sitio y cambia según dónde se haya puesto el acceso
# directo. Si en este equipo está en otro lado, se pone la ruta aquí a mano.
BUZON = None

# Cuál robot es este equipo. Se puede pasar también como argumento:
#     python vigilante.py RPA2
ROBOT = "RPA1"

# Los scripts del RPA que hay que correr, EN ORDEN. Es lo que hoy se hace
# pegando la ruta a mano y dándole play a cada uno.
#
#   "ruta"     dónde está el script en ESTE equipo
#   "variable" opcional. El nombre de la variable que lleva la ruta del Excel.
#              Si se deja fuera, el vigilante la busca sola dentro del script:
#              es la línea donde quedó pegada la ruta de la base anterior.
#
# Si alguno no aplica en este equipo, se borra de la lista.
#
# ¿No sabes las rutas? Corre `python reconocer.py` en este equipo: las busca
# y te imprime esta lista ya hecha, para copiar y pegar.
SCRIPTS = [
    {"ruta": r"C:\RPA_Claro_V3\agendamiento.py"},
    {"ruta": r"C:\RR\RR.py"},
]

# Con qué se ejecutan. Por defecto, el mismo Python que corre este vigilante.
PYTHON = sys.executable

# Dónde deja el RPA el archivo terminado.
#
#   None  →  el RPA modifica el MISMO Excel que se le pasó (lo más común:
#            va llenando las columnas «Estado», «Resultado…» del propio
#            archivo). El vigilante mueve ese archivo a `salida`.
#
#   ruta  →  el RPA escribe el resultado en otra carpeta. El vigilante busca
#            ahí el archivo más reciente creado durante la corrida y ese es el
#            que lleva a `salida`; el original se guarda en `historico`.
CARPETA_RESULTADO = None

# Cada cuántos segundos mira la bandeja.
INTERVALO = 5

# Qué archivos son «una base». Lo demás se ignora.
EXTENSIONES = (".xlsx", ".xls", ".csv")

# =====================================================================
#  DE AQUÍ PARA ABAJO NO HACE FALTA TOCAR NADA
# =====================================================================

ETAPAS = ("entrada", "trabajando", "salida", "estado", "historico")

# Dónde suele quedar el buzón al enlazar la carpeta de SharePoint. Cambia según
# el equipo y según dónde se haya puesto el acceso directo, así que se prueban
# en orden y se toma la primera que exista y tenga robots adentro.
CANDIDATAS = (
    r"OneDrive - BPO Global Services\Claro Hogar Recuperaciones - AuRPA_Buzon",
    r"OneDrive - BPO Global Services\Shortcuts\AuRPA_Buzon",
    r"OneDrive - BPO Global Services\Accesos directos\AuRPA_Buzon",
    r"OneDrive - BPO Global Services\AuRPA_Buzon",
)


def parece_buzon(ruta):
    """Que exista no basta: tiene que tener al menos un RPA adentro.

    Sin esto, la carpeta vieja —la que quedó del buzón anterior, vacía— se
    tomaría como buena y el vigilante se quedaría esperando para siempre algo
    que va a llegar a otra parte.
    """
    if not os.path.isdir(ruta):
        return False

    try:
        return any(re.fullmatch(r"RPA\d+", n) for n in os.listdir(ruta))
    except OSError:
        return False


def descubrir_buzon():
    """Busca el buzón entre los sitios donde suele quedar."""
    if BUZON:
        return BUZON

    casa = os.path.expanduser("~")

    for relativa in CANDIDATAS:
        ruta = os.path.join(casa, relativa)

        if parece_buzon(ruta):
            return ruta

    return None


def ahora():
    return datetime.now().strftime("%H:%M:%S")


def log(mensaje):
    """A la ventana y al archivo de registro, con la hora."""
    linea = f"[{ahora()}] {mensaje}"
    print(linea, flush=True)

    # Antes de descubrir el buzón no hay dónde escribir el registro. Pasa al
    # arrancar y al reconocer el equipo: se dice por pantalla y ya
    if not BUZON:
        return

    try:
        with open(os.path.join(carpeta("estado"), "vigilante.log"), "a", encoding="utf-8") as f:
            f.write(f"{datetime.now():%Y-%m-%d %H:%M:%S}  {mensaje}\n")
    except OSError:
        # Que no se pueda escribir el registro no es motivo para parar
        pass


def carpeta(etapa):
    return os.path.join(BUZON, ROBOT, etapa)


def preparar():
    """Crea las cinco bandejas si no están. Es idempotente."""
    for etapa in ETAPAS:
        os.makedirs(carpeta(etapa), exist_ok=True)


def escribir_estado(texto):
    """
    Deja en `estado` una línea con cómo va.

    Es lo que lee el tablero de la aplicación, así que se sobrescribe en vez de
    ir acumulando: lo que importa es el ahora, y el histórico ya está en el log.
    """
    try:
        with open(os.path.join(carpeta("estado"), "estado.txt"), "w", encoding="utf-8") as f:
            f.write(f"{texto}\n({datetime.now():%d/%m/%Y %H:%M:%S})\n")
    except OSError as error:
        log(f"AVISO: no se pudo escribir el estado ({error}).")


def es_base(nombre):
    """Descarta temporales de Excel, parciales de copia y lo que no es base."""
    if nombre.startswith("~$") or nombre.startswith("."):
        return False
    if nombre.endswith((".tmp", ".partial", ".crdownload", ".laccdb")):
        return False

    return nombre.lower().endswith(EXTENSIONES)


def esperar_a_que_termine_de_llegar(ruta, estable=3):
    """
    Espera a que el archivo deje de crecer.

    Hace falta porque el archivo puede estar a medio copiar —o a medio bajar,
    si el buzón viene por OneDrive o SharePoint—, y abrirlo antes de tiempo da
    un Excel corrupto. Se considera listo cuando el tamaño no cambia durante
    `estable` vueltas seguidas.
    """
    anterior = -1
    quietas = 0

    while quietas < estable:
        try:
            actual = os.path.getsize(ruta)
        except OSError:
            # Puede desaparecer si alguien lo mueve mientras tanto
            return False

        quietas = quietas + 1 if actual == anterior else 0
        anterior = actual
        time.sleep(1)

    return True


# Cómo se ve la línea donde hoy se pega la ruta a mano: un nombre, un igual, y
# entre comillas una ruta. El prefijo opcional es por las cadenas crudas
# —`ruta = r"C:\\..."`—, que es como se escribe una ruta de Windows.
ASIGNACION = re.compile(
    r"^[ \t]*([A-Za-z_]\w*)[ \t]*=[ \t]*[rRbBuU]{0,2}(\"|')(.*?)\2[ \t]*(?:#.*)?$",
    re.MULTILINE,
)

# Cuando en el script hay más de una ruta de Excel, hay que elegir. Primero se
# descartan las que claramente son de ida —la plantilla, el resultado— y entre
# las que quedan se prefiere la que suena a la base que entra.
SUENA_A_SALIDA = re.compile(r"salida|resultado|destino|plantilla|reporte|log", re.IGNORECASE)
SUENA_A_ENTRADA = re.compile(r"origen|entrada|base|datos|archivo|ruta|excel", re.IGNORECASE)


def leer_script(script):
    """El texto del script, venga en UTF-8 o en la codificación vieja de Windows."""
    for codificacion in ("utf-8", "cp1252"):
        try:
            with open(script, "r", encoding=codificacion) as f:
                return f.read(), codificacion
        except UnicodeDecodeError:
            continue

    # Último recurso: leerlo aunque se pierda algún acento, antes que no correr
    with open(script, "r", encoding="utf-8", errors="replace") as f:
        return f.read(), "utf-8"


def variables_de_ruta(contenido):
    """
    Los nombres de variable que ya tienen pegada una ruta de Excel.

    Es la manera de no depender de que alguien nos diga cómo se llama: el
    script del RPA trae dentro la ruta de la última base que se corrió, así que
    la línea que hay que reemplazar se reconoce sola.
    """
    encontradas = [
        nombre
        for nombre, _comilla, valor in ASIGNACION.findall(contenido)
        if valor.lower().endswith(EXTENSIONES)
    ]

    # Sin repetidos y en el orden en que aparecen
    return list(dict.fromkeys(encontradas))


def variable_del_script(script, contenido, avisar=True):
    """
    Cuál es la variable de la ruta, cuando no viene puesta en la configuración.

    Devuelve None si no hay ninguna candidata; quien llama decide qué hacer,
    porque no es lo mismo estar reconociendo el equipo que estar a mitad de una
    corrida.
    """
    candidatas = variables_de_ruta(contenido)

    if not candidatas:
        return None

    if len(candidatas) > 1:
        quedan = [n for n in candidatas if not SUENA_A_SALIDA.search(n)] or candidatas
        preferidas = [n for n in quedan if SUENA_A_ENTRADA.search(n)]
        elegida = (preferidas or quedan)[0]

        # `avisar` lo apaga «reconocer», que ya lista las otras candidatas en
        # su informe: ahí el aviso sería ruido, aquí es lo único que se ve
        if avisar:
            log(
                f"AVISO: en {os.path.basename(script)} hay varias rutas de Excel "
                f"({', '.join(candidatas)}); tomo «{elegida}». Si no es esa, ponla "
                f"a mano en SCRIPTS."
            )

        return elegida

    return candidatas[0]


def poner_ruta_en_script(script, variable, ruta_excel):
    """
    Reemplaza en el script la línea de la variable por la ruta del Excel.

    Es exactamente lo que se hace hoy a mano: buscar la variable y pegarle la
    ruta. Se escribe como cadena cruda (r"…") para que las barras invertidas de
    Windows no se coman nada.

    Si la variable no está en el script, se agrega al principio y se avisa: es
    preferible a fallar en silencio y correr el RPA con la base de ayer.
    """
    with open(script, "r", encoding="utf-8") as f:
        contenido = f.read()

    linea = f'{variable} = r"{ruta_excel}"'
    patron = re.compile(rf"^\s*{re.escape(variable)}\s*=.*$", re.MULTILINE)

    if patron.search(contenido):
        # El reemplazo va como función y no como cadena a propósito: re.sub
        # trata la cadena como plantilla y se come las barras invertidas de la
        # ruta. Una ruta que empiece por «Users» revienta con «bad escape», y
        # una que empiece por «nuevo» metería un salto de línea sin avisar.
        # Con una función, el texto se pega tal cual está.
        nuevo = patron.sub(lambda _: linea, contenido, count=1)
    else:
        log(f"AVISO: no encontré la variable «{variable}» en {os.path.basename(script)}; la agrego al inicio.")
        nuevo = f"{linea}\n{contenido}"

    with open(script, "w", encoding="utf-8") as f:
        f.write(nuevo)


def correr(script):
    """
    Ejecuta un script del RPA y espera a que termine.

    La salida del script se ve en esta misma ventana, que es lo que permite
    entender qué pasó cuando algo falla.
    """
    resultado = subprocess.run(
        [PYTHON, script],
        cwd=os.path.dirname(script) or None,
    )

    return resultado.returncode


def resultado_mas_reciente(desde):
    """El archivo que el RPA dejó en su carpeta de resultado durante la corrida."""
    if not CARPETA_RESULTADO or not os.path.isdir(CARPETA_RESULTADO):
        return None

    candidatos = [
        os.path.join(CARPETA_RESULTADO, n)
        for n in os.listdir(CARPETA_RESULTADO)
        if es_base(n) and os.path.getmtime(os.path.join(CARPETA_RESULTADO, n)) >= desde
    ]

    return max(candidatos, key=os.path.getmtime) if candidatos else None


def mover(origen, destino_carpeta):
    """
    Mueve sin pisar: si allá ya hay uno igual, se le pone un sufijo.

    Pisar un resultado sería perder el trabajo de una corrida entera.
    """
    nombre = os.path.basename(origen)
    destino = os.path.join(destino_carpeta, nombre)

    if os.path.exists(destino):
        base, ext = os.path.splitext(nombre)
        destino = os.path.join(destino_carpeta, f"{base}_{datetime.now():%H%M%S}{ext}")

    shutil.move(origen, destino)

    return destino


def procesar(nombre):
    """El recorrido completo de un archivo: entrada → trabajando → salida."""
    origen = os.path.join(carpeta("entrada"), nombre)

    log(f"Llegó: {nombre}")
    escribir_estado(f"Recibido {nombre}, esperando a que termine de llegar…")

    if not esperar_a_que_termine_de_llegar(origen):
        log(f"{nombre} desapareció antes de poder tomarlo.")
        return

    try:
        en_trabajo = mover(origen, carpeta("trabajando"))
    except FileNotFoundError:
        # Se lo llevó alguien más entre que se vio y se fue a tomar: otro
        # vigilante corriendo en paralelo, o alguien moviéndolo a mano. No es
        # un error, es que ya no es nuestro
        log(f"{nombre} ya no está en la entrada; lo tomó alguien más.")
        return

    log(f"Tomado: {nombre} -> trabajando")
    escribir_estado(f"Trabajando en {nombre}")

    empezo = time.time()

    for paso, script in enumerate(SCRIPTS, 1):
        ruta = script["ruta"]
        cual = os.path.basename(ruta)

        if not os.path.isfile(ruta):
            log(f"ERROR: no encuentro el script {ruta}. Reviso la configuración del vigilante.")
            escribir_estado(f"ERROR con {nombre}: no existe el script {cual}")
            return

        variable = script.get("variable") or variable_del_script(ruta, leer_script(ruta)[0])

        if not variable:
            # Sin variable no hay dónde pegar la ruta, y correr el script así
            # sería correrlo con la base de la vez pasada: peor que no correrlo
            log(
                f"ERROR: en {cual} no encuentro ninguna línea con una ruta de "
                f"Excel, así que no sé dónde pegar la del archivo. Ponle el "
                f"nombre de la variable a mano en SCRIPTS."
            )
            escribir_estado(f"ERROR con {nombre}: no sé dónde pegar la ruta en {cual}")
            return

        log(f"({paso}/{len(SCRIPTS)}) {cual} <- {en_trabajo}  (variable «{variable}»)")
        poner_ruta_en_script(ruta, variable, en_trabajo)

        escribir_estado(f"{nombre}: corriendo {cual} ({paso} de {len(SCRIPTS)})")
        codigo = correr(ruta)

        if codigo != 0:
            log(f"ERROR: {cual} terminó con código {codigo}. El archivo se queda en «trabajando».")
            escribir_estado(f"ERROR con {nombre}: {cual} falló (código {codigo})")
            return

        log(f"({paso}/{len(SCRIPTS)}) {cual} terminó bien.")

    # Qué se devuelve: el archivo que el RPA modificó, o el que dejó aparte
    producido = resultado_mas_reciente(empezo)

    if producido:
        shutil.copy2(producido, carpeta("salida"))
        mover(en_trabajo, carpeta("historico"))
        log(f"Listo: {os.path.basename(producido)} -> salida")
    else:
        mover(en_trabajo, carpeta("salida"))
        log(f"Listo: {nombre} -> salida")

    minutos = (time.time() - empezo) / 60
    escribir_estado(f"Terminado {nombre} en {minutos:.1f} min. Esperando el siguiente.")


def main():
    global ROBOT, BUZON

    if len(sys.argv) > 1:
        ROBOT = sys.argv[1].strip().upper()

    BUZON = descubrir_buzon()

    if not BUZON:
        print("No encuentro el buzón. Busqué en:\n")
        for relativa in CANDIDATAS:
            ruta = os.path.join(os.path.expanduser("~"), relativa)
            print(f"   {'existe pero sin robots' if os.path.isdir(ruta) else 'no existe'}   {ruta}")

        print("\nEl buzón es la carpeta que contiene RPA1, RPA2… vista DESDE ESTE EQUIPO.")
        print("Si en este equipo está en otro sitio, ponle la ruta a la variable BUZON,")
        print("al inicio de vigilante.py.")
        print("\nY si todavía no está enlazada: en SharePoint, sobre la carpeta AuRPA_Buzon,")
        print("«Agregar acceso directo a OneDrive».")
        input("\nEnter para cerrar…")
        return 1

    preparar()

    print("=" * 62)
    print(f"  VIGILANTE {ROBOT}")
    print("=" * 62)
    print(f"  Buzón:    {BUZON}")
    print(f"  Bandeja:  {carpeta('entrada')}")
    print(f"  Scripts:  {', '.join(os.path.basename(s['ruta']) for s in SCRIPTS)}")
    print("=" * 62)
    print("  Esperando archivos… (deja esta ventana abierta)")
    print()

    escribir_estado("Libre, esperando archivos.")

    while True:
        try:
            pendientes = sorted(n for n in os.listdir(carpeta("entrada")) if es_base(n))

            for nombre in pendientes:
                procesar(nombre)

        except KeyboardInterrupt:
            print("\nVigilante detenido.")
            escribir_estado("Detenido a mano.")
            return 0

        except Exception as error:  # noqa: BLE001 - la vuelta no puede morirse
            # Un fallo en una vuelta no puede tumbar el vigilante: mañana a las
            # 6 de la mañana no va a haber nadie para volver a arrancarlo.
            # Va con el detalle completo: un «no se encuentra el archivo» sin
            # decir cuál no sirve para nada cuando esto corre solo de noche
            log(f"ERROR en la vuelta: {error}")
            log(traceback.format_exc().strip())

        time.sleep(INTERVALO)


if __name__ == "__main__":
    sys.exit(main())
