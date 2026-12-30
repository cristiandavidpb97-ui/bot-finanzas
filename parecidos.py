"""
parecidos.py - Dice a qué cosas del plan se parece un gasto.

Aquí no hay base ni Telegram: recibe el plan de una persona y un gasto, y devuelve lo que se le parece, de lo más a lo
menos. Nada se une solo: el bot pregunta y la persona decide.
"""
from __future__ import annotations

import datetime
import re

import categorias as cats

DIAS_CERCA = 7       # una semana antes o después: hasta ahí basta con que sea de la misma categoría
DIAS_DE_UN_MES = 20  # dos cosas con casi el mismo nombre, y separadas por más de esto, se repiten cada mes
MAX_COSAS = 200      # de un plan enorme se miran solo las de fecha más cercana, para no dejar quieto al bot


def _raices(texto: str) -> set[str]:
    """Las palabras de un texto, sin tildes ni números. También sin la terminación: así «regalo» y «regalos», o «flor» y
    «flores», son la misma."""
    return {re.sub(r"(?<=\w{3})(?:es|s|e)$", "", palabra)
            for palabra in re.findall(r"[^\W\d_]{2,}", cats.normalizar(texto))}


# No dicen de qué es un gasto. «Casa» tampoco: «uber a la casa» no tiene que ver con «aporte de la casa».
VACIAS = _raices("""de del la el los las lo un una unos unas al en con sin por para pa mi mis tu su sus que se me le les no
                    este esta ese esa compra compre gasto pago pague semana mes dia casa cosa otro otra""")
# Dicen cuál de dos cosas iguales es: el internet de enero o el de febrero, lo que va de contado o lo que va a cuotas.
# Pero solas tampoco dicen de qué es el gasto.
CUAL = _raices("""enero febrero marzo abril mayo junio julio agosto septiembre octubre noviembre diciembre navidad
                  ene feb mar abr may jun jul ago sep sept oct nov dic contado cuota""")
# Y estas no dicen más que la categoría: con «regalo» no se sabe cuál de todos los regalos es.
DE_LA_CATEGORIA = {clave: _raices(nombre) for clave, nombre in cats.NOMBRES.items()}
# Lo mismo con su ayuda, donde salen los gastos más comunes: en uno de comida, «almuerzo» solo dice que es comida.
CON_SU_AYUDA = {clave: _raices(f"{nombre} {ayuda}") for clave, nombre, ayuda in cats.GASTOS}


def palabras(texto: str) -> set[str]:
    """Las que sirven para comparar."""
    return _raices(texto) - VACIAS


def buscar(plan: list[dict], gasto: dict) -> list[dict]:
    """Lo que hay en el plan (lo que devuelve db.plan) parecido a un gasto, de lo más parecido a lo menos."""
    dichas, compra = palabras(gasto["descripcion"]), datetime.date.fromisoformat(gasto["fecha"])
    cosas = [{**p, "dias": (compra - datetime.date.fromisoformat(p["fecha"])).days}
             for p in plan if p["cierre"] != "descartado"]
    cosas = sorted(cosas, key=lambda p: abs(p["dias"]))[:MAX_COSAS]
    for p in cosas:
        suyas = palabras(p["concepto"])
        p["nombre"] = suyas - CUAL
        p["en_comun"] = suyas & dichas
        p["propias"] = p["en_comun"] - CUAL - DE_LA_CATEGORIA.get(p["categoria"], set())
        p["misma"] = p["categoria"] == gasto["subtipo"]
        # Las que valen para el orden. A lo de otra categoría no le suman las que solo dicen la del gasto: «almuerzo» no
        # pone el almuerzo de cumpleaños de la abuela, que es un regalo, antes que el mercado de esos días
        p["suman"] = p["en_comun"] if p["misma"] else p["en_comun"] - CON_SU_AYUDA.get(gasto["subtipo"], set())
    opciones = [p for p in cosas if _se_parece(p, dichas, cosas)]

    def parecido(p: dict) -> tuple:
        sobra = gasto["monto"] - (p["presupuesto"] - p["van"])
        return (
            # 1. Las palabras. Si comparten las mismas, manda la categoría: «cine con Laura» es el cine, y no su regalo
            -len(p["suman"]), not p["misma"],
            # 2. De lo que se repite cada mes, la fecha más cercana, aunque en otro mes el monto sea más parecido
            sum(_se_repite(p, otra) and abs(otra["dias"]) < abs(p["dias"]) for otra in opciones),
            # 3. Las palabras que dicen de qué es: entre «regalo Navidad tía» y «regalo mamá», «mamá» dice más que «Navidad»
            -len(p["suman"] & p["propias"]),
            # 4. El monto. A lo semanal, y a lo que dejaste en «Faltan compras», le caben varias: basta con que quepa
            max(sobra, 0) if p["semanal"] or _faltan_compras(p) else abs(sobra),
            # 5. La fecha
            abs(p["dias"]), p["id"])

    lugar = {p["id"]: parecido(p) for p in opciones}
    # Una misma cosa puede estar en dos filas, una de contado y otra a cuotas. Van seguidas, para que salgan las dos
    return sorted(opciones, key=lambda p: (min(lugar[otra["id"]] for otra in opciones if otra["nombre"] == p["nombre"]),
                                           lugar[p["id"]]))


def _se_parece(p: dict, dichas: set[str], cosas: list[dict]) -> bool:
    """Si vale la pena ofrecer esa cosa del plan para ese gasto."""
    if p["semanal"]:
        if not 0 <= p["dias"] <= 6:  # solo la semana en que cae la compra, aunque ya esté cerrada
            return False
    elif p["hecho"]:
        return False
    cerca = _faltan_compras(p) or abs(p["dias"]) <= DIAS_CERCA
    completo = bool(p["nombre"]) and p["nombre"] <= dichas  # dijo todo el nombre
    if p["misma"]:
        return bool(cerca or p["propias"] or completo
                    or (p["nombre"] & dichas and any(_se_repite(p, otra) for otra in cosas)))
    # Quizá quedó en otra categoría, pero ahí hacen falta más señales: «almuerzo con mi mamá» no es el regalo de mamá
    return bool((cerca and p["propias"]) or (completo and (len(p["nombre"]) > 1 or p["nombre"] == dichas)))


def _faltan_compras(p: dict) -> bool:
    """La persona compró una parte y dijo que falta más."""
    return p["cierre"] == "abierto" and p["compras"] > 0


def _se_repite(p: dict, otra: dict) -> bool:
    """Las dos cosas tienen casi el mismo nombre, en meses distintos: como el internet, o el aporte de la casa."""
    if abs(p["dias"] - otra["dias"]) < DIAS_DE_UN_MES:
        return False
    return 2 * len(p["nombre"] & otra["nombre"]) >= len(p["nombre"] | otra["nombre"])
