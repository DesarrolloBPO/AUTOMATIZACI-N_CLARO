# Vigilante RPA

> **Superado el 30-ago-2026. No lo instales.**
>
> El agente que se usa es `C:\AuRPA\agente\agente_buzon.py`, que ya estaba
> construido y probado y va bastante por delante de esto. Este vigilante partía
> de una idea que resultó ser solo medio cierta: que la ruta del Excel se pega
> dentro del código de los dos bots.
>
> Lo que se midió el 30-ago en el equipo:
>
> | | Consulta RR | Agendamiento |
> |---|---|---|
> | Cómo recibe la ruta | `EXCEL_PATH`, pegada en el código | **no se pega**: lee `LOCAL_EXCEL_PATH` del `.env` y guarda sobre esa ruta |
> | Intérprete | Python **32 bits** (el DLL del emulador AS/400) | Python **64 bits** (playwright) |
> | Orden | primero | después, y solo si Consulta RR sale con código 0 |
>
> Este vigilante corría los dos con el mismo Python y en el orden inverso, y con
> Agendamiento no habría funcionado de ninguna manera. Se deja el código como
> referencia, y porque `reconocer.py` **sí sigue sirviendo**: es el diagnóstico
> que se corre en un equipo para ver qué hay (buzón, `RPA_App`, `.env`, scripts
> y en qué variable va la ruta), y no toca nada.
>
> El estado de lo que sí va es `C:\AuRPA\ESTADO.md`.

Lo que se instala **en cada equipo de robot** para que no haya que entrar por
RustDesk a copiar la ruta del Excel y darle play.

Vigila la bandeja `entrada` de su robot dentro del buzón y, en cuanto llega un
archivo:

```
entrada  →  trabajando  →  [ agendamiento.py ]  →  [ RR.py ]  →  salida
                                                                  + estado
```

Es lo mismo que se hace hoy a mano, pero solo: pega la ruta del archivo en la
variable de cada script y los ejecuta en orden.

## Qué hace falta

Python instalado en el equipo — el mismo con el que ya corre el RPA. No usa
ninguna librería de fuera.

## Cómo se monta, en tres pasos

**1. Copiar esta carpeta al equipo del robot.** Donde sea; por ejemplo
`C:\Vigilante`.

**2. Abrir `vigilante.py` y editar el bloque de configuración de arriba.** Es lo
único que se toca:

| Variable | Qué se pone |
| --- | --- |
| `BUZON` | La carpeta del buzón **vista desde ese equipo**: la que contiene `RPA1`, `RPA2`, `RPA3`… |
| `ROBOT` | Cuál robot es ese equipo: `RPA1`, `RPA2` o `RPA3` |
| `SCRIPTS` | Los scripts a ejecutar, **en orden**, y en qué variable de cada uno va la ruta del Excel |
| `CARPETA_RESULTADO` | `None` si el RPA modifica el mismo Excel. Si lo escribe aparte, la carpeta donde lo deja |

Sobre `SCRIPTS`: hoy quedó puesto `agendamiento.py` y después `RR.py`, con la
variable `RUTA_ARCHIVO` en los dos. **Hay que ajustar las rutas reales y el
nombre real de la variable** — es la que hoy se edita a mano para pegar la ruta.
Si en ese equipo solo corre uno de los dos, se borra el otro de la lista.

**3. Doble clic a `Vigilante.bat`** y dejar esa ventana abierta. Dentro del
`.bat` va el nombre del robot: cambiar `RPA1` por el que corresponda.

## Que arranque solo con el equipo

Para no depender de que alguien le dé doble clic cada mañana: tecla Windows +
`R`, escribir `shell:startup`, y dejar ahí un acceso directo a `Vigilante.bat`.
Arranca al iniciar sesión.

## Cómo saber qué está pasando

- **En la ventana**: cada paso queda escrito con su hora.
- **Desde tu PC**, sin entrar al equipo: el tablero de RPA Excel muestra qué
  tiene cada robot en la mano, y lee lo que el vigilante escribe en `estado`.
- **El histórico**: `<buzón>/<robot>/estado/vigilante.log`.

## Qué pasa cuando algo sale mal

| Situación | Qué hace |
| --- | --- |
| El archivo todavía se está copiando o bajando | Espera a que deje de crecer antes de tocarlo |
| Un script del RPA falla | Para ahí, deja el archivo en `trabajando` y escribe el error en `estado`. No lo manda a `salida`: no se puede dar por bueno lo que no terminó |
| No encuentra un script | Lo dice con la ruta que buscó y no toca el archivo |
| No encuentra la variable en el script | La agrega al principio y avisa — mejor eso que correr el RPA con la base de ayer |
| Ya hay un archivo con ese nombre en el destino | No lo pisa: le pone la hora al final del nombre |
| Otro vigilante se le adelantó | Lo detecta y sigue con el siguiente, sin romperse |
| Cualquier otro error | Lo escribe con el detalle completo y **sigue vivo** esperando el siguiente archivo |

## Probado

Se probó de punta a punta contra dos scripts de mentira que verifican que la
ruta llegó bien: el archivo recorrió `entrada → trabajando → salida`, los dos
scripts recibieron la ruta correcta del Excel y `estado.txt` quedó con el
resultado. Los tres fallos que aparecieron en esas pruebas —la consola de
Windows sin UTF-8, las barras invertidas comiéndose en el reemplazo, y dos
vigilantes peleando por el mismo archivo— están corregidos.
