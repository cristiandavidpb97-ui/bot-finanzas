"""
ia_gemini.py - La parte de IA del bot de finanzas: convierte un mensaje o una nota de voz en un registro.

  * Gemini responde con la estructura exacta de la clase Registro (salida estructurada con Pydantic),
    y _limpiar() revisa todo antes de guardarlo: montos, fechas, categorías y horas.
  * Detecta el medio de pago si lo dices ("con tarjeta", "en efectivo", "por Nequi") y a cuántas cuotas
    fue la compra ("a 3 cuotas").
  * Separa el pago de la factura de la tarjeta ("pagué la tarjeta"): no es un gasto, porque las compras
    ya se registraron una por una.
  * Calcula "hoy", "ayer" o "el martes" desde la fecha en que mandaste el mensaje,
    no desde la hora en que el bot lo lee (sirve si estuvo apagado un rato).
  * Los turnos (horas de trabajo) solo se aceptan para quien tiene nómina activa.

Uso desde bot.py:
    datos = await ia_gemini.interpretar_texto("almuerzo 18 lucas", hoy=fecha, turnos=False, con_pistas=False)
    datos = await ia_gemini.interpretar_audio(audio_en_bytes, "audio/ogg", hoy=fecha)
    # datos = {"tipo": "gasto", "categoria": "comida", "monto": 18000.0, "descripcion": "Almuerzo",
    #          "fecha": "2026-12-18", "medio_pago": None, "cuotas": None, "sin_interes": False,
    #          "transcripcion": ""}

Si algo falla, lanza ia_gemini.IAError con un mensaje listo para mostrar en Telegram.

Configuración en el .env:
    GEMINI_API_KEY=tu_clave
    GEMINI_MODEL=gemini-3.5-flash-lite       (opcional)
    PISTAS=mascota: Luna; seguros: Mi Seguro  (opcional: palabras del administrador que ayudan a clasificar)
"""
from __future__ import annotations

import datetime
import logging
import math
import os
import re
from typing import Literal
from zoneinfo import ZoneInfo

from google import genai
from google.genai import errors, types
from pydantic import BaseModel, Field, ValidationError

import categorias as cats

log = logging.getLogger("ia_gemini")

ZONA = ZoneInfo("America/Bogota")
# Google retiró gemini-2.5-flash el 1 de diciembre de 2026 y manda esas consultas a este modelo.
MODELO_POR_DEFECTO = "gemini-3.5-flash-lite"
MONTO_MAXIMO = 10_000_000_000   # pesos; más que eso es un error de lectura
HORAS_MAXIMAS = 24              # por turno
CUOTAS_MAXIMAS = 60             # por compra
MAX_LETRAS = 500                # de un mensaje, para leer frases sin Gemini

TURNOS = ["HED", "HEN", "RECARGO", "SABADO NOCHE", "DOMINGO"]
DIAS = ["lunes", "martes", "miércoles", "jueves", "viernes", "sábado", "domingo"]
MEDIOS = ["tarjeta", "debito", "efectivo"]

# Nombres viejos que Gemini a veces devuelve, por costumbre
ALIAS = {"transporte": "uber", "entretenimiento": "salidas", "vivienda": "aportes_casa",
         "ropa": "compras", "educacion": "formacion", "dulces": "comida", "motocicleta": "moto",
         "deporte": "otros", "hogar": "otros", "casa": "otros"}

# Lo que sigue es para leer frases sin Gemini. Va sin tildes y en minúsculas, como deja el texto _ordenar().
EN_LETRAS = ("dos|tres|cuatro|cinco|seis|siete|ocho|nueve|diez|once|doce|trece|catorce|quince|dieciseis|diecisiete|dieciocho"
             "|diecinueve|veinte|veinti(?:un[oa]?|dos|tres|cuatro|cinco|seis|siete|ocho|nueve)|treinta|cuarenta|cincuenta"
             "|sesenta|setenta|ochenta|noventa|cien(?:to)?|(?:dos|tres|cuatro|seis|sete|ocho|nove)cient[oa]s|quinient[oa]s"
             "|mil|millon|millones|medio|media")
# "Un" y "una" solo son un número en "un millón" o "una cuota": en "una tarjeta de cumpleaños" no, y "uña" sin tilde
# también queda "una".
_UNO = "(?:una?|uno)(?= (?:mil|millon|palo|luca|barra|sola|cuota))"
_NUMERO = rf"(?:\$ ?)?\d[\d.,'’/-]*(?:k|mil)?|{EN_LETRAS}|{_UNO}"
PALABRA = re.compile(r"[^\s.,;:!?¡¿()\"'’$%*+=/-]+")  # un emoji también cuenta: "pago tarjeta 🍕" dice qué compró
# "770 mil", "$1.200.000", "200k", "medio palo", "un millón de pesos". "Palo" y "lucas" solo cuentan después de un
# número, y "melón" nunca: también es una fruta.
MONTO = re.compile(rf"(?<![\w.,])(?:{_NUMERO})(?: (?:{_NUMERO}|y (?:{_NUMERO}|una?|uno|pico)"
                   r"|k|palos?|lucas?|luquitas|barras|(?:de )?pesos|cop))*(?!\w)")

# Pagar la factura de la tarjeta (ver parece_pago_tarjeta): cómo, cuándo, con qué y a qué banco. Ninguna de estas
# palabras nombra una compra. Por eso faltan "corte" (de pelo), "línea" (de celular), "crédito" (un préstamo) y los
# almacenes que tienen tarjeta: ahí decide Gemini.
PALABRAS_DE_PAGO = set("""
    pague pago pagos pagar pagamos pagando pagado pagada paga abone abono abonos abonar abonamos cancele cancelar
    consigne transferi transferencia mande envie hice hago realice acabo quedo registra registrame anota anotame apunta
    tarjeta tarjetas targeta targetas tc tdc visa mastercard amex diners gold platinum black signature infinite
    factura extracto deuda saldo cuota cuotas valor total minimo minima parte resto capital completa completo toda todo
    ya se le lo el la las los mi mis de del a al en con por para desde este esta fue fueron son ambas otra
    hoy ayer antier anteayer anoche manana tarde noche dia semana mes pasado pasada anterior mensual
    lunes martes miercoles jueves viernes sabado domingo
    enero febrero marzo abril mayo junio julio agosto septiembre octubre noviembre diciembre dic
    pse nequi daviplata transfiya breb debito automatico efectivo corresponsal efecty cajero
    banco bancolombia davivienda davibank bbva colpatria scotiabank itau nu nubank serfinanza finandina pichincha
    sudameris bancoomeva citibank rappicard""".split())
# En /gasto no hay Gemini que decida, y guardar el pago de una tarjeta es contar esa plata dos veces. Por eso ahí
# también cuentan los almacenes que tienen tarjeta y otras palabras que salen en una factura.
SOLO_EN_GASTO = set("""
    falabella cmr exito tuya rappi codensa alkosto olimpica cencosud lulo occidente bogota popular credito master
    credencial virtual online titular atrasada vencida mia y""".split())
# Y estas solo sirven juntas: "social", "app", "la prima" o "la cuenta" (del restaurante) sí nombrarían algo más.
FRASES_DE_PAGO = re.compile(
    r"\b(?:tar[jg]etas? (?:de )?credito|corte de (?:la|mi) tarjeta|master card|american express|diners club|bre-b|bre b"
    r"|banco (?:de )?(?:bogota|occidente|popular|agrario|falabella)|(?:banco )?(?:caja social|av villas)|lulo bank"
    r"|(?:(?:de|desde) )?(?:(?:la|mi) )?cuenta (?:de ahorros|corriente)|(?:de|desde) (?:la|mi) cuenta"
    r"|por (?:la )?(?:app|internet)|en linea|con (?:la (?:prima|quincena)|el sueldo|(?:los )?intereses))\b"
    r"|\bpase\b(?=.* a (?:(?:la|mi|las|mis) )?(?:tar[jg]etas?|tc|tdc)\b)")  # "PASÉ 200 mil A LA tarjeta"
CORTE_CON_FECHA = re.compile(r"\bcorte (?:del? )?(?=\d|(?:enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre"
                             r"|octubre|noviembre|diciembre)\b)")  # y no "corte de pelo"
TARJETA = re.compile(r"\b(?:tar[jg]etas?|tc|tdc)\b")
TARJETA_DEBITO = re.compile(r"\b(?:(?:con|por|de) )?(?:(?:la|mi) )?tar[jg]eta (?:de )?debito\b")
# "Pagué CON LA tarjeta", "con las dos tarjetas", "lo puse EN LA tarjeta". Pero "aboné 100 mil en la tarjeta" no: es
# pagarla.
CON_TARJETA = re.compile(r"(?:\b(?:con|por)|^(?!.*\b(?:abon|consign)).*\ben)"
                         r"(?: (?:la|las|mi|mis|su|una|esta|esa|otra|misma|ambas|dos))* (?:tar[jg]etas?|tc|tdc)\b")
DICE_CREDITO = re.compile(r"\b(?:tar[jg]etas?|tc|tdc|visa|master|mastercard|amex|american express|diners|nu|nubank"
                          r"|(?:a|con|la de) credito)\b")
OTRO_MEDIO = re.compile(r"\b(?:nequi|daviplata|pse|bre-?b|transfiya|transferencia|transferi|debito|efectivo|cash)\b")

# Comprar a cuotas (ver leer_cuotas): "a 3 cuotas", "en doce cuotas", "a una sola cuota". En las notas de voz el
# número puede llegar en letras.
CUOTAS_EN_LETRAS = {"una": 1, "dos": 2, "tres": 3, "cuatro": 4, "cinco": 5, "seis": 6, "siete": 7, "ocho": 8,
                    "nueve": 9, "diez": 10, "once": 11, "doce": 12, "quince": 15, "dieciocho": 18, "veinte": 20,
                    "veinticuatro": 24, "treinta": 30, "treinta y seis": 36, "cuarenta y ocho": 48}
_CUANTAS_CUOTAS = rf"(\d{{1,3}}|{'|'.join(CUOTAS_EN_LETRAS)}) (?:solas? )?cuotas?\b"
CUANTAS_CUOTAS = re.compile(rf"\b(?:(?:a|en) )?{_CUANTAS_CUOTAS}")
COMPRA_A_CUOTAS = re.compile(rf"\b(?:a|en) {_CUANTAS_CUOTAS}")
# Pagar algo que ya se tenía a cuotas (ver paga_cuotas). Aquí "@" es "a 12 cuotas" y "#" es un monto, para que las
# reglas sean cortas. Estas son seguras: "la CUOTA 5 del televisor", "ABONÉ # a la moto", "EL RESTO @", "ATRASADO @".
PAGA_CUOTAS = re.compile(r"^[^@]*\b(?:cuota|letra)\b|\babon(?:e|amos|ar|ando)\b|\bprest(?:e|o|ar|amos?)\b"
                         r"|\b(?:el resto|el saldo|lo demas|lo otro|lo que falta|la diferencia)\b"
                         r"|\b(?:voy|vamos|atrasad[oa]s?|al dia) @")
# Y estas dos dicen poco por separado: "PAGUÉ los zapatos @" y "la chaqueta QUE compré ayer @" son compras. Juntas sí:
# "PAGUÉ la moto QUE financié @", "PAGUÉ LA PRIMERA @", "90 mil DEL televisor QUE saqué @".
HABLA_DE_PAGAR = re.compile(r"\b(?:pag(?:ue|o|os|ar|amos|ando|ado|ada)|di|dimos|consigne|mensualidad)\b"
                            r"|\babono (?:de )?(?:al?\b|#)|# (?:del|de (?:la|los|las|mis?|lo))\b")
YA_LO_TENIA = re.compile(r"\bque (?!(?:me |nos |se )?(?:val|cuest|cost|sal))(?=.*@)"  # y no "zapatos QUE valen # @"
                         r"|@ (?:del|de (?!(?:a |unos )?#))|@.*\bcuota\b"
                         r"|\b(?:la primera|la segunda|la ultima|primer pago|primer mes|deuda|prestamo|acuerdo"
                         r"|debia|debo|fiaron)\b")
# "Sin interés", "sin ningún interés", "no me cobraron intereses", "interés 0", "0 % de interés", "al 0 %". El 0 de
# "10 %" no cuenta, ni el de "0,9 %", ni un 0 % de otra cosa: "0 % DE IVA", "0 % CUOTA inicial".
SIN_INTERES = re.compile(
    r"\b(?:sin|cero|libres? de|no (?:(?:me|nos|le) )?(?:cobr\w+|pag\w+|genera\w*|tiene\w*|lleva\w*|hay))"
    r" (?:(?:ningun|nada|tipo|de|cobro|cobrar|pagar) )*interes(?:es)?\b"
    r"|\binteres(?:es)? (?:de |del |al )?(?:cero|0)(?![\d.,]*\d)|\btasa (?:cero\b|0(?![\d.,]*\d))"
    r"|(?:(?<![\d.,])0 ?(?:%|por ciento|interes(?:es)?\b)|\bcero por ciento\b)"
    r"(?! (?:de (?!interes)|iva|cuota|comision|descuento|grasa|alcohol|azucar))")
# Lo que puede ir con un número sin decir de qué es (ver es_solo_numero): "a 10 cuotas", "28 % E.A.", "son 3".
JUNTO_A_UN_NUMERO = re.compile(r"\b(?:a|en|son|fue|fueron|solas?|cuotas?|por ciento|e ?\.? ?a|sin interes(?:es)?)\b")


class IAError(Exception):
    """Error de la IA, con un mensaje apto para mostrar en Telegram. Si Telegram también falla, el mensaje queda en el
    registro del servidor: por eso nunca repite lo que dijo la persona."""
    transcripcion = ""  # lo que se oyó en una nota de voz, si se alcanzó a leer


class MensajeSinRegistro(IAError):
    """Gemini respondió bien, pero el mensaje no trae un registro que se pueda guardar."""


class Registro(BaseModel):
    """Lo que Gemini debe devolver. Todos los campos son obligatorios."""

    es_registro: bool = Field(description="true si el mensaje trae un gasto, un ingreso, un pago de tarjeta o un turno")
    tipo: Literal["gasto", "ingreso", "pago_tarjeta", "turno"] = Field(
        description="gasto, ingreso, pago_tarjeta o turno")
    categoria: str = Field(description="Clave de la categoría del gasto o ingreso, o tipo de turno")
    monto: float = Field(description="Pesos colombianos (gasto, ingreso o pago de tarjeta) u horas (turno)")
    descripcion: str = Field(description="Qué fue, máximo 8 palabras")
    fecha: str = Field(description="Fecha del evento en formato YYYY-MM-DD")
    medio_pago: Literal["tarjeta", "debito", "efectivo", "ninguno"] = Field(
        description="Cómo pagó, si lo dice; 'ninguno' si no lo menciona")
    transcripcion: str = Field(description="Lo que dijo la persona si llegó un audio; vacío si fue texto")


def hoy_colombia() -> datetime.date:
    """Fecha de hoy en Colombia, sin importar la zona horaria de la Pi."""
    return datetime.datetime.now(ZONA).date()


def modelo_actual() -> str:
    return os.getenv("GEMINI_MODEL", "").strip() or MODELO_POR_DEFECTO


def pistas() -> dict[str, str]:
    """Palabras tuyas que ayudan a clasificar, desde PISTAS en el .env. Van allá y no en el código
    porque son personales. Formato:  PISTAS=mascota: Luna; seguros: Mi Seguro
    Solo se le mandan a Gemini con los mensajes del administrador: otra persona podría pedirle que las repita."""
    resultado = {}
    for parte in os.getenv("PISTAS", "").split(";"):
        clave, _, texto = parte.partition(":")
        if clave.strip() in cats.NOMBRES and texto.strip():
            resultado[clave.strip()] = texto.strip()
    return resultado


def _lista(categorias, propias: dict[str, str]) -> str:
    return "\n".join(f"  - {clave}: {nombre} ({ayuda}{'; también ' + propias[clave] if clave in propias else ''})"
                     for clave, nombre, ayuda in categorias)


def _instrucciones(hoy: datetime.date, turnos: bool, con_pistas: bool = False) -> str:
    ayer = hoy - datetime.timedelta(days=1)
    propias = pistas() if con_pistas else {}
    tipos = ('Hay 4 tipos de registro: "gasto", "ingreso", "pago_tarjeta" y "turno".' if turnos
             else 'Hay 3 tipos de registro: "gasto", "ingreso" y "pago_tarjeta". '
                  'Esta persona no registra turnos.')
    bloque_turnos = (f'\n- "turno": horas trabajadas. categoria: una de {", ".join(TURNOS)}. '
                     f'monto: cantidad de horas.' if turnos else "")
    ejemplos_turnos = (f'\n"Ayer trabajé 7 horas dominical" -> turno, DOMINGO, monto 7, fecha {ayer.isoformat()}, ninguno'
                       f'\n"Trabajé 5 horas el sábado por la noche" -> turno, SABADO NOCHE, monto 5, ninguno'
                       if turnos else "")
    return f"""Eres un asistente experto en finanzas personales de una persona en Colombia.
Analiza el mensaje (escrito o nota de voz) y extrae UN registro.

HOY es {DIAS[hoy.weekday()]} {hoy.isoformat()}. Úsalo para calcular la fecha si la persona
dice "ayer", "antier", "el martes", etc. Si no menciona fecha, usa la de hoy ({hoy.isoformat()}).
La fecha va siempre en formato YYYY-MM-DD y nunca puede ser posterior a hoy.

{tipos}
- "gasto": dinero que sale. categoria: escribe SOLO la clave de una de estas:
{_lista(cats.GASTOS, propias)}
- "ingreso": dinero que entra. categoria: escribe SOLO la clave de una de estas:
{_lista(cats.INGRESOS, propias)}
- "pago_tarjeta": pagar la factura de la tarjeta de crédito, toda o una parte ("pagué la tarjeta", "abono a la
  Mastercard"). No es un gasto, porque esas compras ya se registraron una por una. categoria: otros. Si no
  dice cuánto pagó, monto 0. Ojo: si dice qué compró es un "gasto", aunque empiece por "pago tarjeta": ahí la
  tarjeta es el medio de pago. "Pasé la tarjeta" también es un "gasto" pagado con ella. Y son "gasto" el seguro
  de la tarjeta, la cuota de manejo y la cuota de un préstamo.{bloque_turnos}

Si habla de cuotas, fíjate si compró algo o si está pagando:
- Compró a cuotas ("a 12 cuotas", "en seis cuotas"): "gasto", medio_pago "tarjeta". El monto es el valor total
  de la compra, no el de cada cuota.
- Pagó una cuota de algo que ya tenía ("la cuota 5 del televisor", "la cuota del carro", "pagué la moto que
  financié a 36 cuotas"): "gasto" por lo que pagó ahora. Si no dice con qué lo pagó, medio_pago "ninguno".
- Pagó cuotas de la tarjeta ("dos cuotas de la Visa"): "pago_tarjeta".

Cómo leer montos en Colombia:
- "lucas", "luquitas", "barras" o "k" significan mil: 20 lucas = 20000.
- "palo" o "melón" significan un millón: medio palo = 500000.
- "12.500" y "12,500" son doce mil quinientos (12500).
- Si el número es menor de 1000 y no dice "pesos", casi siempre son miles: "42 de costillas" = 42000.
monto: número entero sin símbolos.

medio_pago: "tarjeta" si dice tarjeta, crédito, TC o que compró a cuotas; "debito" si dice débito,
transferencia, Nequi, Daviplata, PSE o "de la cuenta"; "efectivo" si dice efectivo, cash o "en plata";
"ninguno" si no lo dice.
descripcion: qué fue, máximo 8 palabras, con mayúscula inicial.
es_registro: false si el mensaje no trae un registro (una pregunta, una charla, un audio sin voz).
En ese caso llena los demás campos con cualquier valor.
transcripcion: si llega un audio, escribe lo que dijo la persona; si es texto, déjalo vacío.

Ejemplos:
"almuerzo 18 lucas" -> gasto, comida, monto 18000, fecha {hoy.isoformat()}, ninguno
"ayer tanqueé la moto, 45 mil" -> gasto, gasolina, monto 45000, fecha {ayer.isoformat()}, ninguno
"Netflix 26.900 con la tarjeta" -> gasto, suscripciones, monto 26900, tarjeta
"uber a la casa 12 mil en efectivo" -> gasto, uber, monto 12000, efectivo
"me pagaron 150 mil por una reunión" -> ingreso, extra, monto 150000, ninguno
"pagué la tarjeta, 770 mil" -> pago_tarjeta, otros, monto 770000, ninguno
"pagué el mercado con la tarjeta, 120 mil" -> gasto, comida, monto 120000, tarjeta
"computador 2 millones a 12 cuotas" -> gasto, compras, monto 2000000, tarjeta
"pagué la cuota 5 de 24 del televisor, 90 mil" -> gasto, compras, monto 90000, ninguno{ejemplos_turnos}"""


_cliente: genai.Client | None = None


def _clave() -> str:
    return os.getenv("GEMINI_API_KEY") or os.getenv("GOOGLE_API_KEY") or ""


def _get_cliente() -> genai.Client:
    """Crea el cliente de Gemini la primera vez que se necesita."""
    global _cliente
    if _cliente is None:
        if not _clave():
            raise IAError("Falta la clave de Gemini: revisa GEMINI_API_KEY en el archivo .env")
        _cliente = genai.Client(
            api_key=_clave(),
            http_options=types.HttpOptions(
                timeout=30_000,  # milisegundos; el bot atiende un mensaje a la vez, así que no conviene más
                retry_options=types.HttpRetryOptions(attempts=3, initial_delay=2.0, max_delay=15.0),
            ),
        )
        log.info("Gemini listo con el modelo %s", modelo_actual())
    return _cliente


def _razonamiento(modelo: str) -> types.ThinkingConfig | None:
    """Razonamiento mínimo: para extraer un registro no hace falta, y así responde más rápido."""
    if os.getenv("GEMINI_THINKING", "auto").strip().lower() == "off":
        return None
    if "flash" in modelo and not modelo.startswith("gemini-2"):
        return types.ThinkingConfig(thinking_level=types.ThinkingLevel.MINIMAL)
    return None


def _error_para_usuario(e: errors.APIError) -> IAError:
    codigo, detalle = getattr(e, "code", None), str(e)
    if _clave():  # Google a veces la repite en el error: "Consumer 'api_key:...' has been suspended"
        detalle = detalle.replace(_clave(), "<clave>")
    log.error("Error de Gemini (%s): %s", codigo, detalle)
    if codigo == 429:
        return IAError("Superaste el límite de consultas a Gemini. Espera un minuto y vuelve a intentar.")
    if codigo in (401, 403) or "api key" in str(e).lower():  # la clave inválida llega como error 400
        return IAError("La clave de Gemini no es válida. Revisa GEMINI_API_KEY en el .env.")
    if codigo == 404:
        return IAError(f"El modelo {modelo_actual()} no está disponible. Cambia GEMINI_MODEL en el .env.")
    if isinstance(codigo, int) and codigo >= 500:
        return IAError("Gemini no está respondiendo en este momento. Intenta de nuevo en un rato.")
    return IAError(f"Gemini rechazó la solicitud (error {codigo}).")


async def _pedir(contenido: list, config: types.GenerateContentConfig) -> types.GenerateContentResponse:
    cliente = _get_cliente()
    modelo = modelo_actual()
    try:
        return await cliente.aio.models.generate_content(model=modelo, contents=contenido, config=config)
    except errors.ClientError as e:
        # Si el modelo no acepta la configuración de razonamiento, se reintenta sin ella.
        if e.code == 400 and config.thinking_config is not None and "thinking" in str(e).lower():
            log.warning("El modelo %s no acepta thinking_config; reintento sin ella", modelo)
            sin_razonamiento = config.model_copy(update={"thinking_config": None})
            try:
                return await cliente.aio.models.generate_content(
                    model=modelo, contents=contenido, config=sin_razonamiento
                )
            except errors.APIError as e2:
                raise _error_para_usuario(e2) from None  # el detalle ya quedó en el registro, y sin la clave
        raise _error_para_usuario(e) from None
    except errors.APIError as e:
        raise _error_para_usuario(e) from None
    except Exception as e:  # sin internet, tiempo agotado, etc.
        log.exception("No pude comunicarme con Gemini")
        raise IAError("No pude comunicarme con Gemini. Revisa la conexión a internet de la Pi.") from e


def _categoria(tipo: str, valor: str) -> str:
    """Lleva la categoría que dijo Gemini a una clave válida para ese tipo de movimiento."""
    clave = valor.strip().lower().replace(" ", "_")
    validas = cats.CLAVES_GASTO if tipo == "gasto" else cats.CLAVES_INGRESO
    if clave in validas:
        return clave
    clave = ALIAS.get(clave, clave)
    if clave in validas:
        return clave
    encontrada = cats.buscar(valor, tipo)
    if encontrada:
        return encontrada
    log.info("Categoría desconocida para un %s; la guardo en otros", tipo)
    return "otros" if tipo == "gasto" else "otros_ingresos"


def _ordenar(texto: str) -> str:
    """Minúsculas, sin tildes y con un solo espacio entre palabras, para comparar frases. Primero se recorta: hay signos
    que al normalizar se vuelven 18 letras, y un mensaje lleno de ellos dejaba quieto al bot para todos."""
    return " ".join(cats.normalizar(texto[:MAX_LETRAS]).split())


def leer_monto(texto: str, permitir_cero: bool = False) -> float:
    """'18000', '300.000', '15k', '20mil', '2.5k' o '1,5 mil' -> pesos. Si no es un monto claro, ValueError."""
    t = texto.lower().replace("$", "").replace(" ", "")
    multiplicador = 1
    for sufijo, valor in (("mil", 1000), ("k", 1000)):
        if t.endswith(sufijo):
            t, multiplicador = t[: -len(sufijo)], valor
            break
    if not re.fullmatch(r"\d+(?:[.,]\d+)*", t):
        raise ValueError("monto inválido")
    partes = re.split(r"[.,]", t)
    if len(partes) == 1:
        numero = float(t)
    elif all(len(p) == 3 for p in partes[1:]):
        numero = float("".join(partes))              # 300.000 o 1.268.800: puntos de miles
    elif len(partes) == 2 and multiplicador > 1:
        numero = float(f"{partes[0]}.{partes[1]}")   # 2.5k o 1,5 mil
    else:
        raise ValueError("monto ambiguo")            # 2.5 o 1,5 sin "mil": en pesos no hay centavos
    numero *= multiplicador
    minimo_ok = numero >= 0 if permitir_cero else numero > 0
    if not math.isfinite(numero) or not minimo_ok or numero > MONTO_MAXIMO:
        raise ValueError("monto fuera de rango")
    return numero


def dice_sin_interes(texto: str) -> bool:
    return SIN_INTERES.search(_ordenar(texto)) is not None


def paga_cuotas(texto: str, con_tarjeta: bool = False) -> bool:
    """True si está pagando algo que ya tenía a cuotas ("la cuota 5 del televisor"), y no comprándolo ahora.

    Con 'con_tarjeta' Gemini ya entendió que es una compra con crédito, y para llevarle la contraria hacen falta dos
    señales. Si no lo dijo, basta una: preguntar de más es mejor que guardar una compra a crédito que no existe."""
    # "Cada cuota de 100 mil", "sin cuota inicial" y "0 % de cuota inicial" son de una compra, no de un pago.
    t = re.sub(r"\b(?:cada|sin|(?:cero|0) ?(?:%|por ciento)?(?: de)?) cuota\b", " ", _ordenar(texto))
    t = MONTO.sub("#", CUANTAS_CUOTAS.sub("@", t))  # "pagué 90 mil del tv a 12 cuotas" -> "pague # del tv @"
    if PAGA_CUOTAS.search(t):
        return True
    paga, ya_lo_tenia = HABLA_DE_PAGAR.search(t) is not None, YA_LO_TENIA.search(t) is not None
    otro_medio = OTRO_MEDIO.search(t) is not None  # "en 2 cuotas por Nequi" no es crédito
    if con_tarjeta or (DICE_CREDITO.search(t) and not otro_medio):
        return paga and ya_lo_tenia
    return paga or ya_lo_tenia or otro_medio


def _dan_el_total(cuotas: int, resto: str, monto: float) -> bool:
    """"A 12 cuotas DE 100 MIL", y la compra es de 1.200.000: ya dijo cuánto paga cada mes, y no hay nada que sumarle.

    Se comparan los valores, con 1 % de diferencia por si los redondeó. Si 'resto', lo que dice después de "cuotas", no
    se lee con seguridad ("de 1 millón 200 mil", "de 100 mil más intereses"), quedan los intereses."""
    cada_una = re.fullmatch(r" de (?:a )?(.*\w)\W*", resto)
    try:
        return cada_una is not None and abs(leer_monto(cada_una[1]) * cuotas - monto) <= monto / 100
    except ValueError:
        return False


def leer_cuotas(texto: str, con_tarjeta: bool = False, monto: float = 0) -> tuple[int | None, bool]:
    """A cuántas cuotas fue la compra y si fue sin intereses: "a 3 cuotas sin interés" -> (3, True).

    Lo lee el código y no Gemini, para que /gasto y las notas de voz sigan la misma regla. Solo cuenta "a" o "en"
    tantas cuotas. Si no es claro, el número va en None y el bot pregunta (ver paga_cuotas). El "sin interés" se
    devuelve aunque falte el número: "a 12 meses sin intereses" -> (None, True)."""
    t, sin_interes = _ordenar(texto), dice_sin_interes(texto)
    compra = COMPRA_A_CUOTAS.search(t)
    if not compra or paga_cuotas(texto, con_tarjeta):
        return None, sin_interes
    cuotas = CUOTAS_EN_LETRAS.get(compra[1]) or int(compra[1])
    if not 1 <= cuotas <= CUOTAS_MAXIMAS:
        return None, sin_interes
    return cuotas, sin_interes or _dan_el_total(cuotas, t[compra.end():], monto)


def parece_pago_tarjeta(texto: str, en_gasto: bool = False) -> bool:
    """True si el mensaje es el pago de la factura y no nombra nada más: "pagué la tarjeta", "abono a la TC".

    Es el seguro por si Gemini se equivoca. Con una sola palabra que no esté en la lista, antes o después de
    "tarjeta", manda lo que dijo Gemini: "pago tarjeta CORTE DE PELO 25 mil", "SEGURO de la tarjeta". En "pagué CON
    la tarjeta" la tarjeta es el medio de pago, igual que la tarjeta débito. Con 'en_gasto' acepta unas palabras
    más: /gasto no pasa por Gemini."""
    t = TARJETA_DEBITO.sub("debito", _ordenar(texto))
    if not TARJETA.search(t) or CON_TARJETA.search(t) or leer_cuotas(texto)[0]:
        return False
    aceptadas = PALABRAS_DE_PAGO
    if en_gasto:
        t, aceptadas = CORTE_CON_FECHA.sub(" ", t), PALABRAS_DE_PAGO | SOLO_EN_GASTO
    return all(p in aceptadas for p in PALABRA.findall(FRASES_DE_PAGO.sub(" ", MONTO.sub(" ", t))))


def es_solo_numero(texto: str) -> bool:
    """True si el mensaje es un número y no dice de qué: "10", "29,1 %", "a 10 cuotas", "veinte mil", "una"."""
    t = _ordenar(texto)
    sobra = MONTO.sub(" ", t)
    return t in ("un", "una", "uno") or (sobra != t and not PALABRA.search(JUNTO_A_UN_NUMERO.sub(" ", sobra)))


def cuotas_de_un_numero(texto: str) -> int | None:
    """Si el mensaje es solo un número y sirven tantas cuotas, cuántas son: "10" -> 10, "a doce cuotas" -> 12."""
    numero = " ".join(PALABRA.findall(JUNTO_A_UN_NUMERO.sub(" ", _ordenar(texto))))
    cuotas = CUOTAS_EN_LETRAS.get(numero) or (int(numero) if re.fullmatch(r"[0-9]{1,3}", numero) else 0)
    return cuotas if 1 <= cuotas <= CUOTAS_MAXIMAS else None


def _limpiar(reg: Registro, hoy: datetime.date, turnos: bool, dicho: str = "") -> dict:
    """Revisa y ordena lo que devolvió Gemini antes de guardarlo. 'dicho' es lo que escribió o dijo la persona."""
    if not reg.es_registro:
        raise MensajeSinRegistro("No encontré un gasto ni un ingreso en tu mensaje. Ejemplo: \"almuerzo 18 mil\".")
    tipo, monto = reg.tipo, float(reg.monto)
    if tipo != "turno":
        categoria = _categoria("ingreso" if tipo == "ingreso" else "gasto", reg.categoria)
        if tipo != "pago_tarjeta" and parece_pago_tarjeta(dicho):
            log.info("Gemini lo dejó como %s, pero es el pago de la tarjeta", tipo)
            # La categoría se conserva: si el que se equivocó fue el bot, el botón «Es un gasto normal» la usa.
            tipo, categoria = "pago_tarjeta", categoria if tipo == "gasto" else "otros"
    if tipo == "pago_tarjeta" and not monto > 0:
        monto = 0.0  # "ya pagué la tarjeta": sin monto también sirve, porque no se guarda como gasto
    elif not math.isfinite(monto) or monto <= 0:
        raise MensajeSinRegistro("No encontré el monto. Intenta de nuevo diciendo cuánto fue.")
    if monto > (HORAS_MAXIMAS if tipo == "turno" else MONTO_MAXIMO):
        raise MensajeSinRegistro("Entendí un número demasiado grande. Dime otra vez cuánto fue.")

    try:
        fecha = datetime.date.fromisoformat(reg.fecha.strip())
    except ValueError:
        log.warning("Fecha inválida de Gemini; uso la de hoy")
        fecha = hoy
    if fecha > hoy:
        log.warning("Fecha futura de Gemini (%s); uso la de hoy", fecha)
        fecha = hoy

    if tipo == "turno":
        if not turnos:
            raise MensajeSinRegistro("Las horas de trabajo todavía no están activas para tu cuenta. "
                                     "Si era un gasto o un ingreso, dilo con el monto en pesos.")
        categoria = cats.normalizar(reg.categoria).upper()
        if categoria not in TURNOS:
            raise MensajeSinRegistro(f"No reconocí el tipo de turno. Usa uno de estos: {', '.join(TURNOS)}.")

    medio = reg.medio_pago if reg.medio_pago in MEDIOS else None
    if tipo == "pago_tarjeta" and medio == "tarjeta":
        medio = None  # la tarjeta es lo que se pagó, no con qué se pagó
    cuotas, sin_interes = leer_cuotas(dicho, medio == "tarjeta", monto) if tipo == "gasto" else (None, False)
    if medio in ("debito", "efectivo"):  # "a 2 cuotas por Nequi": manda el medio, y ahí no hay cuotas
        cuotas, sin_interes = None, False
    elif cuotas:
        medio = "tarjeta"  # "a 3 cuotas" ya quiere decir crédito
    elif medio == "tarjeta" and paga_cuotas(dicho, True) and not DICE_CREDITO.search(_ordenar(dicho)):
        medio = None  # "la cuota 5 del televisor que saqué a 12 cuotas" no dice con qué pagó la cuota: se pregunta
    descripcion = reg.descripcion.strip()
    return {
        "tipo": tipo,
        "categoria": categoria,
        "monto": monto,
        "descripcion": descripcion[:1].upper() + descripcion[1:],
        "fecha": fecha.isoformat(),
        "medio_pago": medio,
        "cuotas": cuotas,
        "sin_interes": sin_interes,
        "transcripcion": reg.transcripcion.strip(),
    }


async def _interpretar(contenido: list, hoy: datetime.date | None, turnos: bool, con_pistas: bool,
                       texto: str = "") -> dict:
    hoy = hoy or hoy_colombia()
    config = types.GenerateContentConfig(
        system_instruction=_instrucciones(hoy, turnos, con_pistas),
        response_mime_type="application/json",
        response_schema=Registro,
        thinking_config=_razonamiento(modelo_actual()),
    )
    respuesta = await _pedir(contenido, config)
    reg = respuesta.parsed
    if not isinstance(reg, Registro):
        try:
            reg = Registro.model_validate_json(respuesta.text or "")
        except ValidationError:
            # El texto puede traer datos personales: en el registro solo queda el tamaño. Por eso también el "from
            # None": el error de Pydantic copia un pedazo de la respuesta.
            log.error("Respuesta de Gemini que no se pudo leer (%d caracteres)", len(respuesta.text or ""))
            log.debug("Texto: %r", respuesta.text)
            raise IAError("Gemini se confundió con el mensaje. Intenta decirlo de otra forma.") from None
    log.debug("Detalle: %s", reg.model_dump())
    try:
        datos = _limpiar(reg, hoy, turnos, texto or reg.transcripcion)
    except IAError as e:
        e.transcripcion = reg.transcripcion.strip()
        raise
    # Se anota la categoría ya revisada, que sale de la lista. La que mandó Gemini puede traer palabras de la persona.
    log.info("Gemini entendió un %s (%s)", datos["tipo"], datos["categoria"])
    return datos


async def interpretar_texto(texto: str, hoy: datetime.date | None = None, turnos: bool = False,
                            con_pistas: bool = False) -> dict:
    """Extrae un gasto, un ingreso, un pago de tarjeta o un turno de un mensaje escrito."""
    return await _interpretar([texto], hoy, turnos, con_pistas, texto)


async def interpretar_audio(audio: bytes, mime_type: str = "audio/ogg", hoy: datetime.date | None = None,
                            turnos: bool = False, con_pistas: bool = False) -> dict:
    """Extrae un gasto, un ingreso, un pago de tarjeta o un turno de una nota de voz, en una sola llamada."""
    parte = types.Part.from_bytes(data=bytes(audio), mime_type=mime_type)
    return await _interpretar([parte, "Esta es una nota de voz. Extrae el registro."], hoy, turnos, con_pistas)
