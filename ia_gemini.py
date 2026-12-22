"""
ia_gemini.py - La parte de IA del bot de finanzas: convierte un mensaje o una nota de voz en un registro.

  * Gemini responde con la estructura exacta de la clase Registro (salida estructurada con Pydantic),
    y _limpiar() revisa todo antes de guardarlo: montos, fechas, categorías y horas.
  * Detecta el medio de pago si lo dices ("con tarjeta", "en efectivo", "por Nequi").
  * Calcula "hoy", "ayer" o "el martes" desde la fecha en que mandaste el mensaje,
    no desde la hora en que el bot lo lee (sirve si estuvo apagado un rato).
  * Los turnos (horas de trabajo) solo se aceptan para quien tiene nómina activa.

Uso desde bot.py:
    datos = await ia_gemini.interpretar_texto("almuerzo 18 lucas", hoy=fecha, turnos=False)
    datos = await ia_gemini.interpretar_audio(audio_en_bytes, "audio/ogg", hoy=fecha)
    # datos = {"tipo": "gasto", "categoria": "comida", "monto": 18000.0, "descripcion": "Almuerzo",
    #          "fecha": "2026-12-18", "medio_pago": None, "transcripcion": ""}

Si algo falla, lanza ia_gemini.IAError con un mensaje listo para mostrar en Telegram.

Configuración en el .env:
    GEMINI_API_KEY=tu_clave
    GEMINI_MODEL=gemini-3.5-flash-lite       (opcional)
    PISTAS=mascota: Luna; seguros: Mi Seguro  (opcional: palabras tuyas que ayudan a clasificar)
"""
from __future__ import annotations

import datetime
import logging
import math
import os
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

TURNOS = ["HED", "HEN", "RECARGO", "SABADO NOCHE", "DOMINGO"]
DIAS = ["lunes", "martes", "miércoles", "jueves", "viernes", "sábado", "domingo"]
MEDIOS = ["tarjeta", "debito", "efectivo"]

# Nombres viejos que Gemini a veces devuelve, por costumbre
ALIAS = {"transporte": "uber", "entretenimiento": "salidas", "vivienda": "aportes_casa",
         "ropa": "compras", "educacion": "formacion", "dulces": "comida", "motocicleta": "moto",
         "deporte": "otros", "hogar": "otros", "casa": "otros"}


class IAError(Exception):
    """Error de la IA, con un mensaje apto para mostrar en Telegram."""


class MensajeSinRegistro(IAError):
    """Gemini respondió bien, pero el mensaje no trae un registro que se pueda guardar."""


class Registro(BaseModel):
    """Lo que Gemini debe devolver. Todos los campos son obligatorios."""

    es_registro: bool = Field(description="true si el mensaje trae un gasto, un ingreso o un turno")
    tipo: Literal["gasto", "ingreso", "turno"] = Field(description="gasto, ingreso o turno")
    categoria: str = Field(description="Clave de la categoría del gasto o ingreso, o tipo de turno")
    monto: float = Field(description="Pesos colombianos (gasto o ingreso) u horas (turno)")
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
    porque son personales. Formato:  PISTAS=mascota: Luna; seguros: Mi Seguro"""
    resultado = {}
    for parte in os.getenv("PISTAS", "").split(";"):
        clave, _, texto = parte.partition(":")
        if clave.strip() in cats.NOMBRES and texto.strip():
            resultado[clave.strip()] = texto.strip()
    return resultado


def _lista(categorias) -> str:
    propias = pistas()
    return "\n".join(f"  - {clave}: {nombre} ({ayuda}{'; también ' + propias[clave] if clave in propias else ''})"
                     for clave, nombre, ayuda in categorias)


def _instrucciones(hoy: datetime.date, turnos: bool) -> str:
    ayer = hoy - datetime.timedelta(days=1)
    tipos = ('Hay 3 tipos de registro: "gasto", "ingreso" y "turno".' if turnos
             else 'Hay 2 tipos de registro: "gasto" e "ingreso". Esta persona no registra turnos.')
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
{_lista(cats.GASTOS)}
- "ingreso": dinero que entra. categoria: escribe SOLO la clave de una de estas:
{_lista(cats.INGRESOS)}{bloque_turnos}

Cómo leer montos en Colombia:
- "lucas", "luquitas", "barras" o "k" significan mil: 20 lucas = 20000.
- "palo" o "melón" significan un millón: medio palo = 500000.
- "12.500" y "12,500" son doce mil quinientos (12500).
- Si el número es menor de 1000 y no dice "pesos", casi siempre son miles: "42 de costillas" = 42000.
monto: número entero sin símbolos.

medio_pago: "tarjeta" si dice tarjeta, crédito o TC; "debito" si dice débito, transferencia, Nequi,
Daviplata, PSE o "de la cuenta"; "efectivo" si dice efectivo, cash o "en plata"; "ninguno" si no lo dice.
descripcion: qué fue, máximo 8 palabras, con mayúscula inicial.
es_registro: false si el mensaje no trae un registro (una pregunta, una charla, un audio sin voz).
En ese caso llena los demás campos con cualquier valor.
transcripcion: si llega un audio, escribe lo que dijo la persona; si es texto, déjalo vacío.

Ejemplos:
"almuerzo 18 lucas" -> gasto, comida, monto 18000, fecha {hoy.isoformat()}, ninguno
"ayer tanqueé la moto, 45 mil" -> gasto, gasolina, monto 45000, fecha {ayer.isoformat()}, ninguno
"Netflix 26.900 con la tarjeta" -> gasto, suscripciones, monto 26900, tarjeta
"uber a la casa 12 mil en efectivo" -> gasto, uber, monto 12000, efectivo
"me pagaron 150 mil por una reunión" -> ingreso, extra, monto 150000, ninguno{ejemplos_turnos}"""


_cliente: genai.Client | None = None


def _get_cliente() -> genai.Client:
    """Crea el cliente de Gemini la primera vez que se necesita."""
    global _cliente
    if _cliente is None:
        clave = os.getenv("GEMINI_API_KEY") or os.getenv("GOOGLE_API_KEY")
        if not clave:
            raise IAError("Falta la clave de Gemini: revisa GEMINI_API_KEY en el archivo .env")
        _cliente = genai.Client(
            api_key=clave,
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
    codigo = getattr(e, "code", None)
    log.error("Error de Gemini (%s): %s", codigo, e)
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
                raise _error_para_usuario(e2) from e2
        raise _error_para_usuario(e) from e
    except errors.APIError as e:
        raise _error_para_usuario(e) from e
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
    log.info("Categoría desconocida %r para %s; la guardo en otros", valor[:40], tipo)
    return "otros" if tipo == "gasto" else "otros_ingresos"


def _limpiar(reg: Registro, hoy: datetime.date, turnos: bool) -> dict:
    """Revisa y ordena lo que devolvió Gemini antes de guardarlo."""
    if not reg.es_registro:
        raise MensajeSinRegistro("No encontré un gasto ni un ingreso en tu mensaje. Ejemplo: \"almuerzo 18 mil\".")
    if not math.isfinite(reg.monto) or reg.monto <= 0:
        raise MensajeSinRegistro("No encontré el monto. Intenta de nuevo diciendo cuánto fue.")
    if reg.monto > (HORAS_MAXIMAS if reg.tipo == "turno" else MONTO_MAXIMO):
        raise MensajeSinRegistro("Entendí un número demasiado grande. Dime otra vez cuánto fue.")

    try:
        fecha = datetime.date.fromisoformat(reg.fecha.strip())
    except ValueError:
        log.warning("Fecha inválida de Gemini (%r); uso la de hoy", reg.fecha)
        fecha = hoy
    if fecha > hoy:
        log.warning("Fecha futura de Gemini (%s); uso la de hoy", fecha)
        fecha = hoy

    if reg.tipo == "turno":
        if not turnos:
            raise MensajeSinRegistro("Las horas de trabajo todavía no están activas para tu cuenta. "
                                     "Si era un gasto o un ingreso, dilo con el monto en pesos.")
        categoria = cats.normalizar(reg.categoria).upper()
        if categoria not in TURNOS:
            raise MensajeSinRegistro(f"No reconocí el tipo de turno \"{reg.categoria}\". "
                                     f"Usa uno de estos: {', '.join(TURNOS)}.")
    else:
        categoria = _categoria(reg.tipo, reg.categoria)

    descripcion = reg.descripcion.strip()
    return {
        "tipo": reg.tipo,
        "categoria": categoria,
        "monto": float(reg.monto),
        "descripcion": descripcion[:1].upper() + descripcion[1:],
        "fecha": fecha.isoformat(),
        "medio_pago": reg.medio_pago if reg.medio_pago in MEDIOS else None,
        "transcripcion": reg.transcripcion.strip(),
    }


async def _interpretar(contenido: list, hoy: datetime.date | None, turnos: bool) -> dict:
    hoy = hoy or hoy_colombia()
    config = types.GenerateContentConfig(
        system_instruction=_instrucciones(hoy, turnos),
        response_mime_type="application/json",
        response_schema=Registro,
        thinking_config=_razonamiento(modelo_actual()),
    )
    respuesta = await _pedir(contenido, config)
    reg = respuesta.parsed
    if not isinstance(reg, Registro):
        try:
            reg = Registro.model_validate_json(respuesta.text or "")
        except ValidationError as e:
            # El texto puede traer datos personales: en el registro solo queda el tamaño.
            log.error("Respuesta de Gemini que no se pudo leer (%d caracteres)", len(respuesta.text or ""))
            log.debug("Texto: %r", respuesta.text)
            raise IAError("Gemini se confundió con el mensaje. Intenta decirlo de otra forma.") from e
    log.info("Gemini entendió un %s (%s)", reg.tipo, reg.categoria)  # sin montos ni textos de nadie
    log.debug("Detalle: %s", reg.model_dump())
    return _limpiar(reg, hoy, turnos)


async def interpretar_texto(texto: str, hoy: datetime.date | None = None, turnos: bool = False) -> dict:
    """Extrae un gasto, ingreso o turno de un mensaje escrito."""
    return await _interpretar([texto], hoy, turnos)


async def interpretar_audio(audio: bytes, mime_type: str = "audio/ogg",
                            hoy: datetime.date | None = None, turnos: bool = False) -> dict:
    """Extrae un gasto, ingreso o turno de una nota de voz, en una sola llamada."""
    parte = types.Part.from_bytes(data=bytes(audio), mime_type=mime_type)
    return await _interpretar([parte, "Esta es una nota de voz. Extrae el registro."], hoy, turnos)
