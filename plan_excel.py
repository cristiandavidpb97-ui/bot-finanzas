"""
plan_excel.py - Lee el Excel del plan: los gastos que una persona piensa hacer.

  * Lee la hoja «Control»: los títulos van en la fila 9 y debajo va un gasto por fila. Las columnas se buscan por su
    título. Las que no conoce y las demás hojas se ignoran.
  * Aquí no se guarda nada. leer() devuelve lo que entendió y lo que no, y la persona decide en el bot.

Es el único archivo que recibe el bot, y puede venir dañado o hecho con mala intención: con 34 KB se arma un Excel que
gasta 2 GB de memoria al abrirlo, y la Pi se quedaría sin bot. Por eso se abre en otro proceso, con un tope de memoria
y otro de tiempo: si se pasa, se cierra ese proceso y el bot sigue como si nada. El archivo nunca toca el disco.
"""
from __future__ import annotations

import contextlib
import datetime
import io
import json
import logging
import os
import subprocess
import sys
import zipfile

from openpyxl import load_workbook

import categorias as cats

log = logging.getLogger("plan_excel")

MAX_BYTES = 1024 * 1024               # del archivo como llega
MAX_DESCOMPRIMIDO = 20 * 1024 * 1024  # y como queda por dentro: un .xlsx es un .zip
MAX_FILAS = 1000
MAX_MEMORIA = 256 * 1024 * 1024       # un Excel normal de 1.000 filas gasta menos de 20 MB
MAX_SEGUNDOS = 20
MAX_CONCEPTO, MAX_NOTA = 100, 200     # letras
MAX_PRESUPUESTO = 10_000_000_000      # pesos; más que eso es un error

HOJA, FILA_TITULOS = "Control", 9
TITULOS = ("Fecha", "Concepto", "Presupuesto", "Medio de pago", "Categoría", "Nota")
MEDIOS = {"credito": "tarjeta", "tarjeta": "tarjeta", "tarjeta credito": "tarjeta", "tarjeta de credito": "tarjeta",
          "tc": "tarjeta", "debito": "debito", "tarjeta debito": "debito", "tarjeta de debito": "debito",
          "transferencia": "debito", "nequi": "debito", "daviplata": "debito", "pse": "debito", "efectivo": "efectivo"}
ESTE_ARCHIVO = os.path.abspath(__file__)

PESA_MUCHO = "Ese Excel pesa mucho: puedo leer hasta 1 MB. Quítale las imágenes y las hojas que no uses."
MUCHAS_FILAS = "Ese Excel trae más de 1.000 gastos, y puedo leer hasta ahí."
NO_ABRE = ("No pude abrir ese archivo. Ábrelo en Excel, quítale la contraseña si tiene, guárdalo como .xlsx y "
           "mándamelo otra vez.")


class ExcelError(Exception):
    """No se pudo leer el Excel. El texto es para la persona."""


def leer(contenido: bytes) -> dict:
    """Lo que trae un Excel: {"gastos": [...], "sin_entender": [...], "avisos": [...]}. Si no se puede leer, lanza
    ExcelError. Se queda esperando al otro proceso: el bot la llama en un hilo aparte, para seguir contestando."""
    if len(contenido) > MAX_BYTES:
        raise ExcelError(PESA_MUCHO)
    try:
        # Sin las variables del bot, que traen sus claves: para leer un Excel no hacen falta. Y lo que ese proceso
        # escriba como error se bota: puede traer textos del Excel, o ser tanto que le llene la memoria al bot.
        proceso = subprocess.run([sys.executable, ESTE_ARCHIVO, str(MAX_MEMORIA)], input=contenido, timeout=MAX_SEGUNDOS,
                                 stdout=subprocess.PIPE, stderr=subprocess.DEVNULL,
                                 env={"SYSTEMROOT": os.getenv("SYSTEMROOT", "")})  # Python la necesita en Windows
        respuesta = json.loads(proceso.stdout)
    except (subprocess.TimeoutExpired, ValueError):  # ValueError: el proceso se murió sin contestar
        log.warning("Un Excel se pasó del tiempo o de la memoria que puede gastar")
        raise ExcelError(NO_ABRE) from None
    if "error" in respuesta:
        if respuesta.get("tipo"):
            log.warning("No pude abrir un Excel: %s", respuesta["tipo"])
        raise ExcelError(respuesta["error"])
    return respuesta


# ----------------------------------------------------------------------------- lo que corre en el otro proceso

def interpretar(contenido: bytes) -> dict:
    """Abre el Excel y saca los gastos."""
    with zipfile.ZipFile(io.BytesIO(contenido)) as partes:
        if sum(parte.file_size for parte in partes.infolist()) > MAX_DESCOMPRIMIDO:
            raise ExcelError(PESA_MUCHO)
    # read_only lee solo la hoja que se le pida; data_only trae el resultado de cada fórmula, y no la fórmula
    libro = load_workbook(io.BytesIO(contenido), read_only=True, data_only=True)
    hoja = next((h for h in libro.worksheets if cats.normalizar(h.title) == cats.normalizar(HOJA)), None)
    if hoja is None:
        raise ExcelError(f"Ese Excel no tiene la hoja «{HOJA}», que es donde van los gastos.")
    hoja.reset_dimensions()  # algunos programas anotan mal hasta dónde llega la hoja, y se leería solo una parte
    filas = hoja.iter_rows(min_row=FILA_TITULOS, values_only=True)
    titulos = [cats.normalizar(_texto(celda)) for celda in next(filas, ())]
    faltan = [titulo for titulo in TITULOS if cats.normalizar(titulo) not in titulos]
    if faltan:
        raise ExcelError(f"En la hoja «{HOJA}», los títulos van en la fila {FILA_TITULOS}. Ahí no encontré: "
                         f"{', '.join(faltan)}.")
    columnas = [titulos.index(cats.normalizar(titulo)) for titulo in TITULOS]

    gastos, sin_entender, avisos, vistas = [], [], [], {}
    for numero, fila in enumerate(filas, start=FILA_TITULOS + 1):
        celdas = [fila[i] if i < len(fila) else None for i in columnas]
        if not any(_texto(celda) for celda in celdas):
            continue  # vacía, o solo con fórmulas en las columnas que no se leen
        if len(gastos) + len(sin_entender) == MAX_FILAS:
            raise ExcelError(MUCHAS_FILAS)
        gasto, problemas = _leer_fila(*celdas)
        if gasto["fecha"] and gasto["concepto"]:  # con estos dos se reconoce cada gasto cuando el Excel vuelva a llegar
            primera = vistas.setdefault((gasto["fecha"], cats.normalizar(gasto["concepto"])), numero)
            if primera != numero:
                problemas.append(f"repite la fecha y el concepto de la fila {primera}")
        if problemas:
            sin_entender.append({"fila": numero, "problema": "; ".join(problemas),
                                 "fecha": gasto["fecha"], "concepto": gasto["concepto"]})
            continue
        gastos.append(gasto)
        medio = _texto(celdas[3], 30)
        if medio and not gasto["medio_pago"]:  # el gasto sirve igual: lo que falta es saber con qué se va a pagar
            avisos.append({"fila": numero, "problema": f"no conozco el medio de pago «{medio}»"})
    return {"gastos": gastos, "sin_entender": sin_entender, "avisos": avisos}


def _leer_fila(fecha, concepto, presupuesto, medio, categoria, nota) -> tuple[dict, list[str]]:
    """Un gasto del plan, y la lista de lo que no se le entendió."""
    problemas = []
    if not isinstance(fecha, datetime.date):  # un texto como "28 de dic" no es una fecha
        problemas.append(f"«{_texto(fecha, 30)}» no es una fecha de Excel" if _texto(fecha) else "no tiene fecha")
        fecha = None
    elif not 2000 <= fecha.year <= 2100:  # los años que entiende /plan; un 28 suelto con formato de fecha es de 1900
        problemas.append(f"su fecha es del año {fecha.year}")
    if not _texto(concepto):
        problemas.append("no tiene concepto")
    # True también es un número para Python, pero no es un presupuesto
    if isinstance(presupuesto, bool) or not isinstance(presupuesto, (int, float)) or not 1 <= presupuesto <= MAX_PRESUPUESTO:
        problemas.append(f"«{_texto(presupuesto, 30)}» no sirve como presupuesto" if _texto(presupuesto)
                         else "no tiene presupuesto")
        presupuesto = 0
    clave = cats.buscar(_texto(categoria), "gasto")
    if clave is None:  # no cae en «otros»: la persona pensaría que quedó en su categoría
        problemas.append(f"no conozco la categoría «{_texto(categoria, 30)}»" if _texto(categoria)
                         else "no tiene categoría")
    return {
        "fecha": fecha.isoformat()[:10] if fecha else None,
        "concepto": _texto(concepto),
        "presupuesto": round(float(presupuesto), 2),
        "medio_pago": MEDIOS.get(cats.normalizar(_texto(medio))),
        "categoria": clave,
        "nota": _texto(nota, MAX_NOTA) or None,
        "semanal": str(concepto).lower().strip().endswith("(semana)"),
    }, problemas


def _texto(celda, tope: int = MAX_CONCEPTO) -> str:
    """El texto de una celda en un solo renglón y con un tope de largo."""
    return "" if celda is None else " ".join(str(celda)[:tope].split())


def _limitar_memoria(maximo: int) -> None:
    """Desde aquí, este proceso solo puede pedir 'maximo' bytes más: si se pasa, falla con MemoryError. Se cuenta desde lo
    que Python ya usa, porque cambia con cada equipo: si está instalado numpy, openpyxl lo carga y arranca en 240 MB.
    Solo funciona en Linux, como el de la Pi. En los demás queda el tope de tiempo."""
    with contextlib.suppress(ImportError, OSError, ValueError):
        import resource
        with open("/proc/self/statm") as f:  # el primer número es la memoria de este proceso, en páginas
            ya_usa = int(f.read().split()[0]) * resource.getpagesize()
        resource.setrlimit(resource.RLIMIT_AS, (ya_usa + maximo, ya_usa + maximo))


if __name__ == "__main__":
    _limitar_memoria(int(sys.argv[1]) if len(sys.argv) > 1 else MAX_MEMORIA)
    try:
        salida = interpretar(sys.stdin.buffer.read())
    except ExcelError as e:
        salida = {"error": str(e)}
    except Exception as e:  # un archivo dañado falla de mil formas; del error solo sale el tipo, porque el resto puede traer datos
        salida = {"error": NO_ABRE, "tipo": type(e).__name__}
    print(json.dumps(salida))
