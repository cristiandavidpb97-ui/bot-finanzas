"""
parecidos.py - Dice a qué cosas del plan se parece un gasto.

Aquí no hay base ni Telegram: recibe el plan de una persona y un gasto, y devuelve lo que se le parece, de lo más a lo
menos. Para ponerse al día recibe varios gastos, y dice cuáles son pareja segura de algo del plan. Nada se une solo: el
bot pregunta y la persona decide.
"""
from __future__ import annotations

import datetime
import itertools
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


# ------------------------------------------------------------------ ponerse al día: qué gasto va con qué cosa del plan

# «Navidad» aquí sí es parte del nombre: «Cena con Laura» no es la «Cena de Navidad»
SIN_NOMBRE = CUAL - _raices("navidad")


def emparejar(plan: list[dict], gastos: list[dict], hoy: str) -> tuple[dict, dict]:
    """Con qué gastos se puede cerrar cada cosa del plan que ya llegó a su fecha. 'gastos' son los que no están unidos, por
    fecha.

    Devuelve dos diccionarios por número del plan. En el primero van las parejas seguras, {número: [gastos]}: se unen en
    grupo y quedan completas, y por eso una equivocada inventaría un ahorro. En el segundo, las dudosas, {número: ([gastos],
    [otras cosas a las que se parecen igual])}: de esas se pregunta una por una."""
    cosas = [_preparar(p, p["concepto"]) for p in plan]
    quieren = [(gasto, *_de_que_es(_preparar(gasto, gasto["descripcion"]), cosas)) for gasto in gastos]
    # Escogen primero los que más se parecen: así un «Regalo» a secas no le quita su lugar a «Regalo mamá». Después, los que
    # tienen menos de donde escoger
    quieren.sort(key=lambda q: (-q[1][0], not q[1][1], len(q[2])))
    parejas, sobran = {}, []
    for gasto, puntos, suyas, segura, semanas in quieren:
        # En grupo, a lo que no es semanal se le une un solo gasto. Lo que ya va a medias se pregunta
        libre = next((p for p in suyas if _espera(p, hoy) and (p["semanal"] or not (p["compras"] or p["id"] in parejas))), None)
        if libre and segura:
            parejas.setdefault(libre["id"], []).append((puntos, gasto))
        else:
            sobran.append((puntos, gasto, suyas, semanas))

    dudosas = {}
    for p in cosas:
        suyos = [gasto for _, gasto in parejas.get(p["id"], [])]
        if suyos and not p["semanal"] and not p["presupuesto"] / 2 <= suyos[0]["monto"] <= 2 * p["presupuesto"]:
            dudosas[p["id"]] = (suyos, [])

    def preguntar(puntos: tuple, gasto: dict, suyas: list[dict], semanas: list[dict]) -> bool:
        """Pone un gasto que se quedó sin pareja en la pregunta de cada cosa a la que se parece. Devuelve False si ninguna va a
        preguntar por él."""
        alguna = False
        for p in suyas:
            pareja = parejas.get(p["id"], [])
            # El que se parece menos no pone en duda la de otro. Pero si salió de lo semanal solo por esa cosa, se pregunta
            ocupada = pareja and (p["semanal"] or (puntos < pareja[0][0] and not (semanas and len(suyas) == 1)))
            if _espera(p, hoy) and not ocupada:
                varios, otras = dudosas.setdefault(p["id"], ([g for _, g in pareja], []))
                varios.append(gasto)
                otras += [otra for otra in suyas if otra is not p and otra not in otras and not _da_igual([p, otra])]
                alguna = True
            elif p["fecha"] > hoy:  # se pregunta cuando le llegue la fecha
                alguna = True
        return alguna

    callados = []
    for puntos, gasto, suyas, semanas in sobran:
        if not preguntar(puntos, gasto, suyas, semanas):
            callados.append((puntos, gasto, semanas))
    # Estos salieron de su semana por algo que ya tiene su pareja. Vuelven, como si nunca hubieran salido: si no, se perderían
    # sin que nadie lo supiera
    for puntos, gasto, semanas in callados:
        libre = next((p for p in semanas if _espera(p, hoy)), None)
        if libre and _da_igual(semanas) and libre["id"] not in dudosas:
            parejas.setdefault(libre["id"], []).append((puntos, gasto))
        else:  # su semana ya tiene una pregunta, o cabe en dos distintas
            preguntar(puntos, gasto, semanas, [])
    seguras = {numero: [gasto for _, gasto in suyos] for numero, suyos in parejas.items() if numero not in dudosas}
    return seguras, dudosas


def ordenar(planeado: dict, gastos: list[dict]) -> list[dict]:
    """Los gastos con que se pudo pagar algo del plan, del más parecido al menos: primero cuentan las palabras que comparten,
    después la categoría, la fecha y el monto. De los que ya son de otra cosa ('sobra' dice cuánto costó de más), antes de la
    fecha van los que alcanzan para las dos."""
    suyas = palabras(planeado["concepto"])
    desde, hasta = (datetime.date.fromisoformat(planeado[campo]) for campo in ("fecha", "hasta"))

    def lejos(gasto: dict) -> tuple:
        compra = datetime.date.fromisoformat(gasto["fecha"][:10])
        dias = max((desde - compra).days, (compra - hasta).days, 0)  # 0 si es de ese día o, en lo semanal, de sus 7 días
        no_alcanza = gasto.get("sobra", 0) < planeado["presupuesto"] / 2
        return (-len(suyas & palabras(gasto["descripcion"] or "")), gasto["subtipo"] != planeado["categoria"], no_alcanza,
                dias, abs(gasto["monto"] - planeado["presupuesto"]), gasto["id"])
    return sorted(gastos, key=lejos)


def _preparar(algo: dict, texto: str | None) -> dict:
    """Una cosa del plan, o un gasto, con lo que hace falta para compararlos: todas sus palabras, las de su nombre y su día."""
    todas = palabras(texto or "")
    return {**algo, "palabras": todas, "nombre": todas - SIN_NOMBRE, "dia": datetime.date.fromisoformat(algo["fecha"][:10])}


def _de_que_es(gasto: dict, cosas: list[dict]) -> tuple[tuple, list[dict], bool, list[dict]]:
    """De qué cosas del plan parece ser un gasto. Devuelve cuánto se parecen, cuáles son, si basta para unirlos en grupo, y de
    cuáles semanas salió por parecerse más a ellas."""
    puntos, suyas = _las_mas_parecidas(gasto, [p for p in cosas if not p["semanal"] and _casi_el_mismo(gasto, p)])
    semanas = [p for p in cosas if p["semanal"] and p["categoria"] == gasto["subtipo"] and _cerca(gasto, p)]
    if not semanas:
        return puntos, suyas, _da_igual(suyas), []

    # En lo semanal cabe todo lo de su categoría en sus 7 días, diga lo que diga. Solo lo saca de ahí otra cosa de esos días
    # con la que comparta más palabras, aunque sea de otra categoría: «Gasolina playa» es del paseo a la playa. Tiene que
    # seguir pendiente: por lo que ya está hecho no se pregunta, y el gasto quedaría por fuera sin que nadie lo supiera
    puntos, semanas = _las_mas_parecidas(gasto, semanas)
    otras = [p for p in cosas if not p["cerrado_por"] and _cerca(gasto, p) and _puntos(gasto, p)[0] > puntos[0]
             and _dicen_algo(gasto, p)]
    if not otras:
        return puntos, semanas, _da_igual(semanas), []
    puntos, otras = _las_mas_parecidas(gasto, otras)
    return puntos, otras, otras == suyas and _da_igual(suyas), semanas


def _las_mas_parecidas(gasto: dict, cosas: list[dict]) -> tuple[tuple, list[dict]]:
    """De varias cosas del plan, las que más se parecen a un gasto, primero las de fecha más cercana. Devuelve también cuánto se
    parecen.

    Primero mira en todas y después la fecha: así «Internet de diciembre», pagado el 8 de enero, no queda como el de enero."""
    mejor = max((_puntos(gasto, p) for p in cosas), default=(0, False))
    suyas = sorted((p for p in cosas if _puntos(gasto, p) == mejor and _cerca(gasto, p)),
                   key=lambda p: abs((gasto["dia"] - p["dia"]).days))
    if mejor[0]:  # entre las que comparten las mismas palabras, la de nombre más corto: «Droguería» antes que «Droguería mamá»
        corto = min((len(p["palabras"]) for p in suyas), default=0)
        suyas = [p for p in suyas if len(p["palabras"]) == corto]
    return mejor, suyas


def _puntos(gasto: dict, p: dict) -> tuple[int, bool]:
    """Cuánto se parecen: cuántas palabras comparten y, si empatan, si son de la misma categoría."""
    return len(p["palabras"] & gasto["palabras"]), p["categoria"] == gasto["subtipo"]


def _cerca(gasto: dict, p: dict) -> bool:
    """Si el gasto es de los días de esa cosa: hasta 7 antes o después o, si es semanal, uno de sus 7 días."""
    dias = (gasto["dia"] - p["dia"]).days
    return 0 <= dias <= 6 if p["semanal"] else abs(dias) <= DIAS_CERCA


def _casi_el_mismo(gasto: dict, p: dict) -> bool:
    """Si por el nombre pueden ser pareja segura."""
    if p["categoria"] == gasto["subtipo"]:
        return _casi_igual(p["nombre"], gasto["nombre"])
    # Quedó en otra categoría: tiene que traer el nombre completo, y que diga algo más que «regalo»
    if len(p["nombre"]) == 1:
        return p["nombre"] == gasto["nombre"]
    return bool(p["nombre"]) and p["nombre"] <= gasto["nombre"]


def _dicen_algo(gasto: dict, p: dict) -> bool:
    """Si alguna de las palabras que comparten dice de qué es el gasto. El mes no lo dice. Y si son de categorías distintas,
    tampoco las que solo dicen la del gasto: un «Almuerzo» no es el almuerzo de cumpleaños de la abuela, que es un regalo."""
    comunes = p["nombre"] & gasto["nombre"]
    if p["categoria"] != gasto["subtipo"]:
        comunes -= CON_SU_AYUDA.get(gasto["subtipo"], set())
    return bool(comunes)


def _espera(p: dict, hoy: str) -> bool:
    """Si a esa cosa del plan ya le llegó la fecha y todavía le cabe un gasto. A lo semanal le caben más, aunque ya tenga
    compras y esté hecho."""
    return p["fecha"] <= hoy and (not p["cerrado_por"] or bool(p["semanal"] and p["cerrado_por"] == "compra"))


def _casi_igual(uno: set[str], otro: set[str]) -> bool:
    """Si dos nombres comparten al menos la mitad de las palabras."""
    return bool(uno) and 2 * len(uno & otro) >= len(uno | otro)


def _da_igual(cosas: list[dict]) -> bool:
    """Si da lo mismo con cuál de esas cosas se una un gasto, como «Regalo sobrino 1» y «Regalo sobrino 2»: casi el mismo
    nombre y el mismo valor."""
    return all(a["semanal"] == b["semanal"] and round(a["presupuesto"]) == round(b["presupuesto"])
               and _casi_igual(a["nombre"], b["nombre"]) for a, b in itertools.combinations(cosas, 2))
