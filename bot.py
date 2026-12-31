# =============================================================================
# bot.py - Asistente de finanzas personales en Telegram (versión 2, etapa 2)
#
#   * Escribes o mandas una nota de voz con lo que gastaste o recibiste; Gemini la convierte en
#     un registro (ia_gemini.py) y queda guardado en SQLite (db.py).
#   * Pagar la factura de la tarjeta no se guarda como gasto: cada compra ya se registró cuando se hizo.
#   * Con crédito pregunta a cuántas cuotas, y calcula los intereses con la tasa que tenía tu tarjeta ese mes.
#   * Varias cuentas: cada persona usa el mismo bot desde su Telegram y solo ve lo suyo.
#     Quien escribe /start queda pendiente hasta que el administrador lo aprueba.
#   * Topes por mes y categoría, con un aviso al llegar al 80 % y otro si te pasas.
#   * /corregir arregla la fecha, el valor o la categoría de un movimiento sin borrarlo.
#   * Mandas el Excel con lo que piensas gastar y, si confirmas el resumen, queda como tu plan (plan_excel.py).
#     Al registrar un gasto, te pregunta si es alguno de los que tenías planeados (parecidos.py).
#   * El día 1 manda el reporte del mes que terminó y trae los topes del mes anterior. Si el bot
#     estaba apagado o sin internet, lo intenta otra vez más tarde.
#   * /dashboard da un código para entrar al dashboard, que es otro proyecto. Él lo busca en la base (db.py).
#   * Los turnos de trabajo van a una hoja de Google Sheets (solo el administrador).
#
# "Hoy" es siempre la fecha en Colombia en que se mandó el mensaje, aunque el bot lo lea después.
# =============================================================================
from __future__ import annotations

import asyncio
import calendar
import contextlib
import datetime
import html
import itertools
import logging
import math
import os
import re
import secrets
import tempfile
from pathlib import Path
from types import SimpleNamespace
from zoneinfo import ZoneInfo

from dotenv import load_dotenv

load_dotenv()  # antes de importar db: así DB_PATH y las demás variables del .env ya están listas

import gspread  # noqa: E402
import httpx  # noqa: E402  (viene con python-telegram-bot: con ella habla con Telegram)
from openpyxl import Workbook  # noqa: E402
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE  # noqa: E402
from telegram import BotCommand, InlineKeyboardButton, InlineKeyboardMarkup, Update  # noqa: E402
from telegram.constants import ParseMode  # noqa: E402
from telegram.error import Conflict, Forbidden, InvalidToken, NetworkError, TelegramError  # noqa: E402
from telegram.ext import (ApplicationBuilder, CallbackQueryHandler, CommandHandler, ContextTypes,  # noqa: E402
                          MessageHandler, filters)
from telegram.request import HTTPXRequest  # noqa: E402

import categorias as cats  # noqa: E402
import db  # noqa: E402
import ia_gemini  # noqa: E402
import parecidos  # noqa: E402
import plan_excel  # noqa: E402
from ia_gemini import leer_monto  # noqa: E402

TOKEN = os.getenv("TELEGRAM_TOKEN")
ADMIN_ID = int(os.getenv("MI_TELEGRAM_ID", "0") or 0)
NOMBRE_HOJA = os.getenv("HOJA_NOMINA", "").strip() or "Nomina"   # tu archivo de nómina en Google Drive
PESTANA_NOMINA = "Registro_Bot"
DASHBOARD_URL = os.getenv("DASHBOARD_URL", "").strip()   # vacía: el dashboard todavía no está listo
ZONA = ZoneInfo("America/Bogota")
HTML = ParseMode.HTML
PREGUNTA_PLAN = "🔗 ¿Es de tu plan?"
PREGUNTA_MEDIO = "¿Cómo lo pagaste?"
PREGUNTA_CUOTAS = "💳 Crédito. ¿A cuántas cuotas?"
DONDE_TASA = "Sale en el extracto como tasa efectiva anual (E.A.)."
PAGO_TARJETA = "Pago de tarjeta"  # la descripción, si no hay otra
MAX_DESCRIPCION = 200       # letras; más largo no cabe en los mensajes de Telegram
MAX_TRANSCRIPCION = 500     # letras de una nota de voz que se muestran de vuelta
MAX_MENSAJE = 4000          # letras; Telegram recibe hasta 4.096
MAX_BOTON = 40              # letras que caben en un botón, en un celular angosto
MAX_OPCIONES = 3            # cosas del plan que se ofrecen a la vez
MAX_FACTURAS = 3            # las que salen a la vez en «Otras facturas»
MESES = ["", "enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
         "septiembre", "octubre", "noviembre", "diciembre"]
SALUDOS = {"hola", "hola tú", "hola gemini", "hola bot", "buenas", "buenos dias", "buenos días",
           "buenas tardes", "buenas noches", "ping", "estas ahi", "estás ahí"}
ARCHIVO_LISTO = Path(".listo")  # actualizar.sh lo mira para saber que el bot arrancó bien
UN_TOKEN = re.compile(r"\d{6,}:[\w-]{20,}")  # la forma que tienen los de Telegram

log = logging.getLogger("bot")


# ============================================================================ utilidades

def esc(texto) -> str:
    return html.escape(str(texto), quote=False)


def pesos(valor: float) -> str:
    """$1.268.800, como se escribe en Colombia."""
    signo = "−" if valor < 0 else ""
    return f"{signo}${abs(valor):,.0f}".replace(",", ".")


def ahora() -> datetime.datetime:
    return datetime.datetime.now(ZONA)


def hoy() -> datetime.date:
    return ahora().date()


def fecha_mensaje(update: Update) -> datetime.date:
    """Fecha en Colombia en que la persona mandó el mensaje."""
    mensaje = update.effective_message
    if mensaje is not None and mensaje.date is not None:
        return mensaje.date.astimezone(ZONA).date()
    return hoy()


def nombre_mes(mes: str) -> str:
    return f"{MESES[int(mes[5:7])]} de {mes[:4]}"


def fecha_bonita(fecha: str) -> str:
    """'2026-12-18' -> '18/12/2026'"""
    return datetime.date.fromisoformat(fecha).strftime("%d/%m/%Y")


def queda_lejos(dia: datetime.date) -> bool:
    """Si esa fecha queda a más de medio año. Ahí ya no es obvio de cuál año es, y hay que decirlo."""
    return abs((dia - hoy()).days) > 180


def dia_corto(fecha: str) -> str:
    """'2026-12-28' -> '28 dic'"""
    dia = datetime.date.fromisoformat(fecha)
    return f"{dia.day} {MESES[dia.month][:3]}{f' {dia.year}' if queda_lejos(dia) else ''}"


def dia_largo(fecha: str) -> str:
    """'2027-01-10' -> '10 de enero'"""
    dia = datetime.date.fromisoformat(fecha)
    return f"{dia.day} de {MESES[dia.month]}{f' de {dia.year}' if queda_lejos(dia) else ''}"


def cuantos(n: int, uno: str, varios: str) -> str:
    """'1 gasto', '40 gastos'"""
    return f"{n} {uno if n == 1 else varios}"


def con_y(textos: list[str]) -> str:
    """['enero', 'febrero', 'marzo'] -> 'enero, febrero y marzo'"""
    *primeros, ultimo = textos
    return f"{', '.join(primeros)} y {ultimo}" if primeros else ultimo


def en_mensajes(lineas: list[str]) -> list[str]:
    """Reparte los renglones en mensajes que le quepan a Telegram, sin partir ninguno."""
    mensajes = [""]
    for linea in lineas:
        if len(mensajes[-1]) + len(linea) > MAX_MENSAJE:
            mensajes.append("")
        mensajes[-1] += linea + "\n"
    return [mensaje.strip() for mensaje in mensajes]


async def enviar(context, uid: int, texto: str, **kwargs) -> bool:
    """Manda un mensaje. Si Telegram falla, lo anota y devuelve False en vez de romper lo demás."""
    try:
        await context.bot.send_message(uid, texto, parse_mode=HTML, **kwargs)
        return True
    except Exception:
        log.exception("No pude enviarle un mensaje a %s", uid)
        return False


async def editar(mensaje, texto: str, respaldo: str, **kwargs) -> None:
    """Cambia un mensaje del bot. Si Telegram falla, intenta con un texto corto y, si tampoco, con un mensaje nuevo.
    Nunca lanza error."""
    try:
        await mensaje.edit_text(texto, **kwargs)
        return
    except Exception:
        log.exception("No pude editar el mensaje; pruebo con el texto corto")
    for intento in (mensaje.edit_text, mensaje.reply_text):
        try:
            # Se conservan los botones (por ejemplo, los del medio de pago): pueden ser la única forma de elegirlo.
            await intento(respaldo, reply_markup=kwargs.get("reply_markup"))
            return
        except Exception:
            log.exception("Tampoco pude mandar el texto corto")


async def contestar(consulta, texto: str | None = None, alerta: bool = False) -> None:
    """Le quita el "cargando" a un botón. Si el toque es viejo (el bot estaba apagado), Telegram ya no
    deja contestarlo: se anota y se sigue, para que lo que la persona decidió no se pierda."""
    try:
        await consulta.answer(texto, show_alert=alerta)
    except TelegramError as e:
        log.warning("No pude contestar el toque de un botón: %s", e)


def leer_id(texto: str) -> int:
    """'45' -> 45. Un número que no le cabe a SQLite se vuelve 0, que no es el ID de nada: así el bot responde
    «no lo encontré» en vez de dañarse."""
    if not re.fullmatch(r"[0-9]+", texto):
        raise ValueError("no es un ID")
    return int(texto) if len(texto) <= 18 else 0


def leer_mes(args: list[str], actual: datetime.date, cercano: bool = False) -> str:
    """'' -> mes actual; '11' -> noviembre más reciente; '2 2027' o '2 27' -> febrero de 2027. Con 'cercano', '1' es
    el enero más cercano, aunque no haya llegado: un plan habla de lo que viene.
    'actual' es la fecha del mensaje: uno del 31 que el bot lee el 1 habla del mes que terminó."""
    if not args:
        return f"{actual.year}-{actual.month:02d}"
    mes = int(args[0])
    if not 1 <= mes <= 12:
        raise ValueError("mes fuera de rango")
    if len(args) > 1:
        anio = int(args[1])
        if 0 <= anio < 100:
            anio += 2000
        if not 2000 <= anio <= 2100:
            raise ValueError("año fuera de rango")
    elif cercano:
        distancia = mes - actual.month
        anio = actual.year + (1 if distancia <= -6 else -1 if distancia > 6 else 0)
    else:
        anio = actual.year if mes <= actual.month else actual.year - 1
    return f"{anio}-{mes:02d}"


def leer_tasa(texto: str) -> float:
    """'28', '29,1' o '29.1' -> la tasa efectiva anual. El texto del ValueError es para la persona."""
    if not re.fullmatch(r"\d+(?:[.,]\d+)?", texto):
        raise ValueError("Escribe la tasa así: /tasa 29,1")
    tasa = float(texto.replace(",", "."))
    if tasa < 10:
        raise ValueError(f"{texto} parece la tasa mensual, y necesito la anual. {DONDE_TASA} Ejemplo: /tasa 29,1")
    if tasa > 100:
        raise ValueError(f"{texto} es demasiado. ¿Te faltó la coma? Ejemplo: /tasa 29,1")
    return tasa


def leer_fecha(texto: str, actual: datetime.date) -> datetime.date:
    """'20/1' -> el 20 de enero más cercano; '20/1/2027' o '20/1/27', el de ese año."""
    partes = re.fullmatch(r"([0-9]{1,2})/([0-9]{1,2})(?:/(?:20)?([0-9]{2}))?", texto)
    if not partes:
        raise ValueError("no es una fecha")
    dia, mes, anio = partes.groups()
    if anio:
        return datetime.date(2000 + int(anio), int(mes), int(dia))
    fechas = []
    for cerca in (actual.year - 1, actual.year, actual.year + 1):
        with contextlib.suppress(ValueError):  # el 29 de febrero no sale todos los años
            fechas.append(datetime.date(cerca, int(mes), int(dia)))
    return min(fechas, key=lambda fecha: abs((fecha - actual).days))  # si no hay ninguna, también es un ValueError


def fecha_para_escribir(fecha: str) -> str:
    """'2026-12-18' -> '18/12', para un comando que la persona va a copiar: leer_fecha() la entiende igual. Si queda lejos
    lleva el año, porque sin él entendería el otro."""
    dia = datetime.date.fromisoformat(fecha)
    return f"{dia.day}/{dia.month}{f'/{dia.year}' if queda_lejos(dia) else ''}"


def un_mes_despues(dia: datetime.date) -> datetime.date:
    """El mismo día del otro mes. Si no existe, el último: del 31 de enero pasa al 28 de febrero."""
    otro_mes = dia.replace(day=1) + datetime.timedelta(days=32)
    return otro_mes.replace(day=min(dia.day, calendar.monthrange(otro_mes.year, otro_mes.month)[1]))


def porcentaje(valor: float) -> str:
    """29.1 -> '29,1 %'"""
    return f"{round(valor, 2):g} %".replace(".", ",")


def es_admin(cuenta_: dict | None) -> bool:
    return bool(cuenta_) and cuenta_["rol"] == "admin"


def esta_activa(uid: int) -> bool:
    """Los botones siguen en el chat aunque a la persona ya le hayan quitado el acceso."""
    fila = db.usuario(uid)
    return bool(fila) and fila["estado"] == "activo"


# ============================================================================ cuentas

async def cuenta(update: Update, context: ContextTypes.DEFAULT_TYPE) -> dict | None:
    """Devuelve la cuenta activa de quien escribe, o le responde por qué todavía no puede usar el bot."""
    persona = update.effective_user
    if persona is None:
        return None
    fila = db.usuario(persona.id)
    if fila and fila["estado"] == "activo":
        nombre = persona.first_name or fila["nombre"]
        if nombre and nombre != fila["nombre"]:
            db.actualizar_nombre(persona.id, nombre)
            fila["nombre"] = nombre
        return fila
    mensaje = update.effective_message
    if mensaje is not None:
        if fila is None:
            await mensaje.reply_text("Hola 👋 Este es un bot privado. Escribe /start para pedir acceso.")
        elif fila["estado"] == "pendiente":
            await mensaje.reply_text("Tu solicitud de acceso sigue pendiente. Te aviso apenas la aprueben.")
    return None  # rechazado: silencio


def texto_ayuda(fila: dict) -> str:
    texto = (
        f"¡Hola {esc(fila['nombre'])}! Escríbeme o mándame una nota de voz con lo que gastaste "
        "o recibiste, por ejemplo:\n"
        "• almuerzo 18 lucas\n"
        "• uber 12 mil en efectivo\n"
        "• zapatos 300 mil a 3 cuotas\n"
        "• me pagaron 150 mil por una reunión\n\n"
        "<b>Comandos</b>\n"
        "/mes – cómo vas este mes (o /mes 11 para noviembre)\n"
        "/tope – tus topes del mes; /tope comida 300000 lo cambia\n"
        "/plan – cuánto ahorras con tu plan y qué falta (para cargarlo, mándame tu Excel)\n"
        "/unir 12 5 – el gasto 12 es el 5 de tu plan; /unir 12 0 lo suelta\n"
        "/mover 5 20/1 – pasa el 5 de tu plan para el 20 de enero\n"
        "/gastos – tus últimos movimientos\n"
        "/corregir 12 valor 90000 – arregla el movimiento 12; también «fecha 14/12» o «categoria comida»\n"
        "/borrar 12 – borra el movimiento 12\n"
        "/cuotas 12 3 – el gasto 12 fue con crédito, a 3 cuotas; /cuotas 12 0 se las quita\n"
        "/tarjeta – cuánto va tu próxima factura (o /tarjeta 3 para la de marzo)\n"
        "/tasa – la tasa de tu tarjeta; /tasa 29,1 la cambia\n"
        "/categorias – las categorías y sus claves\n"
        "/exportar – todos tus movimientos en Excel\n"
        "/gasto 15000 comida Almuerzo – registrar sin IA"
    )
    if DASHBOARD_URL:
        texto += "\n/dashboard – un código para entrar al dashboard"
    if es_admin(fila):
        texto += ("\n\n<b>Solo tú</b>\n/turno HED 2 – horas a la nómina\n/usuarios – cuentas y solicitudes\n"
                  "/aprobar ID y /rechazar ID – responder una solicitud")
    return texto


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    persona = update.effective_user
    fila = db.usuario(persona.id)
    if fila and fila["estado"] == "activo":
        await update.message.reply_text(texto_ayuda(fila), parse_mode=HTML)
        return
    if fila and fila["estado"] == "rechazado":
        return

    nombre = persona.full_name or persona.first_name or "Sin nombre"
    db.registrar_pendiente(persona.id, nombre)
    # Primero el administrador. Si Telegram falla, no queda anotado y se intenta con el siguiente /start.
    aviso = f"solicitud:{persona.id}"
    avisado = db.hecho(aviso)
    if not avisado:
        usuario_tg = f" (@{persona.username})" if persona.username else ""
        avisado = await enviar(context, ADMIN_ID,
                               f"🔔 <b>{esc(nombre)}</b>{esc(usuario_tg)} pide acceso al bot.\n"
                               f"ID de Telegram: <code>{persona.id}</code>\n"
                               f"Si el botón no responde, escribe /aprobar {persona.id}",
                               reply_markup=teclado_acceso(persona.id, nombre))
        if avisado:
            db.marcar_hecho(aviso)
    if not avisado:
        respuesta = "Anoté tu solicitud, pero no pude avisarle al administrador. Escribe /start otra vez en un rato."
    elif fila:
        respuesta = "Tu solicitud de acceso sigue pendiente. Te aviso apenas la aprueben."
    else:
        respuesta = "¡Hola! Le envié tu solicitud al administrador. Te aviso cuando te dé acceso."
    await update.message.reply_text(respuesta)


def teclado_acceso(telegram_id: int, nombre: str) -> InlineKeyboardMarkup:
    corto = nombre.split()[0] if nombre.split() else "solicitud"
    return InlineKeyboardMarkup([[
        InlineKeyboardButton(f"✅ Aprobar a {corto}", callback_data=f"acceso:si:{telegram_id}"),
        InlineKeyboardButton("❌ Rechazar", callback_data=f"acceso:no:{telegram_id}"),
    ]])


async def aplicar_decision(context: ContextTypes.DEFAULT_TYPE, telegram_id: int, aprobar: bool, responder):
    """Aprueba o rechaza una cuenta. 'responder' escribe la respuesta para el admin."""
    actual = db.usuario(telegram_id)
    if actual is None:
        await responder("No encontré una solicitud con ese ID. Revisa /usuarios.")
        return
    if actual["rol"] == "admin":
        await responder("Esa es la cuenta de administrador: no se aprueba ni se rechaza.")
        return
    nombre = esc(actual["nombre"])
    estado = "activo" if aprobar else "rechazado"
    if actual["estado"] == estado:
        await responder(f"La cuenta de <b>{nombre}</b> ya estaba {'aprobada' if aprobar else 'rechazada'}.",
                        parse_mode=HTML)
        return
    fila = db.cambiar_estado(telegram_id, estado)
    try:
        await responder(f"✅ Aprobaste a <b>{nombre}</b>. Ya puede usar el bot." if aprobar
                        else f"❌ Rechazaste a <b>{nombre}</b>.", parse_mode=HTML)
    except TelegramError:
        log.exception("La cuenta %s quedó en «%s», pero no pude decírselo al administrador", telegram_id, estado)
    if aprobar:
        await enviar(context, telegram_id, "🎉 ¡Ya tienes acceso!\n\n" + texto_ayuda(fila))


async def responder_acceso(update: Update, context: ContextTypes.DEFAULT_TYPE):
    consulta = update.callback_query
    await contestar(consulta)  # primero, para que el botón deje de cargar pase lo que pase
    try:
        _, decision, telegram_id = consulta.data.split(":")
        telegram_id = leer_id(telegram_id)
    except ValueError:
        return

    async def responder(texto, **_):
        await cambiar_mensaje(context, consulta, texto)
    try:
        if es_admin(db.usuario(consulta.from_user.id)):  # solo le llegan al admin; si otro los toca, no pasa nada
            await aplicar_decision(context, telegram_id, decision == "si", responder)
    except Exception:
        log.exception("No pude cambiar el acceso de %s", telegram_id)
        await enviar(context, consulta.from_user.id, "❌ No pude guardar tu respuesta. Toca el botón otra vez.")


async def decidir_por_comando(update: Update, context: ContextTypes.DEFAULT_TYPE, aprobar: bool):
    """/aprobar 123456789 y /rechazar 123456789: lo mismo que los botones, escrito."""
    fila = await cuenta(update, context)
    if not es_admin(fila):
        return
    try:
        telegram_id = leer_id(context.args[0])
    except (IndexError, ValueError):
        comando = "aprobar" if aprobar else "rechazar"
        await update.message.reply_text(f"⚠️ Uso: /{comando} <ID de Telegram>. Los ID salen en /usuarios.")
        return
    await aplicar_decision(context, telegram_id, aprobar, update.message.reply_text)


async def aprobar(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await decidir_por_comando(update, context, True)


async def rechazar(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await decidir_por_comando(update, context, False)


async def ver_usuarios(update: Update, context: ContextTypes.DEFAULT_TYPE):
    fila = await cuenta(update, context)
    if not es_admin(fila):
        return
    iconos = {"activo": "✅", "pendiente": "⏳", "rechazado": "❌"}
    lineas = ["👥 <b>Cuentas del bot</b>"]
    for u in db.usuarios():
        rol = " (admin)" if u["rol"] == "admin" else ""
        lineas.append(f"{iconos[u['estado']]} {esc(u['nombre'])}{rol} · <code>{u['telegram_id']}</code> · {u['estado']}")
    for i in range(0, len(lineas), 20):  # de a 20: en un solo mensaje de Telegram no cabe una lista larga
        await update.message.reply_text("\n".join(lineas[i:i + 20]), parse_mode=HTML)
    for u in db.usuarios("pendiente"):
        await update.message.reply_text(f"⏳ {esc(u['nombre'])} está esperando respuesta. "
                                        f"También puedes escribir /aprobar {u['telegram_id']}", parse_mode=HTML,
                                        reply_markup=teclado_acceso(u["telegram_id"], u["nombre"]))


# ============================================================================ registrar movimientos

def botones_medio(datos: str) -> list[InlineKeyboardButton]:
    """Los tres medios de pago. Cada botón lleva por dentro 'datos' y su respuesta: 'medio:45:efectivo'."""
    return [InlineKeyboardButton("💳 Crédito", callback_data=f"{datos}:tarjeta"),
            InlineKeyboardButton("🏦 Débito", callback_data=f"{datos}:debito"),
            InlineKeyboardButton("💵 Efectivo", callback_data=f"{datos}:efectivo")]


def teclado_medio(mov_id: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup([botones_medio(f"medio:{mov_id}")])


async def revisar_tope(context: ContextTypes.DEFAULT_TYPE, uid: int, categoria: str, mes: str,
                       con_mes: bool = False) -> list[str]:
    """Línea con cómo va el tope de la categoría y, una sola vez por mes, dos alertas: al llegar al 80 % y
    al pasarse. Gastar justo lo planeado (un pago fijo, como el de la casa) no es una alarma. Con 'con_mes', la línea
    también dice de qué mes habla."""
    nombre = cats.nombre(categoria)
    if mes == db.mes_de(hoy()):
        db.preparar_mes(uid, mes)  # por si el día 1 el bot estaba apagado y no trajo los topes
    limite = db.tope(uid, mes, categoria)
    gastado = db.gastado(uid, mes, categoria)
    if limite is None:
        if db.tiene_topes(uid, mes):
            return [f"ℹ️ {esc(nombre)} no tiene tope en {nombre_mes(mes)}: queda por fuera de tus topes."]
        return []
    pct = gastado / limite * 100 if limite else 100.0
    if gastado > limite and not db.alerta_enviada(uid, mes, categoria, 100):
        texto = (f"🚨 <b>Pasaste el tope de {esc(nombre)}</b> en {nombre_mes(mes)}.\n"
                 f"Llevas {pesos(gastado)} y el tope era {pesos(limite)}.")
        if await enviar(context, uid, texto):  # se anota solo si de verdad llegó
            db.marcar_alerta(uid, mes, categoria, 100)
            db.marcar_alerta(uid, mes, categoria, 80)
    elif pct >= 80 and gastado < limite and not db.alerta_enviada(uid, mes, categoria, 80):
        texto = (f"⚠️ <b>Ojo con {esc(nombre)}</b>: vas en {pct:.0f} % del tope de {nombre_mes(mes)}.\n"
                 f"Te quedan {pesos(limite - gastado)}.")
        if await enviar(context, uid, texto):
            db.marcar_alerta(uid, mes, categoria, 80)
    cuando = f" en {nombre_mes(mes)}" if con_mes else ""
    return [f"🎯 {esc(nombre)}{cuando}: llevas {pesos(gastado)} de {pesos(limite)} ({pct:.0f} %)."]


def aviso_monto_bajo(mov_id: int, monto: float) -> str:
    return (f"⚠️ El monto parece muy bajo. Si querías decir miles: <code>/corregir {mov_id} valor "
            f"{monto * 1000:.0f}</code>")


async def guardar_registro(update: Update, context: ContextTypes.DEFAULT_TYPE, fila: dict, datos: dict, mensaje):
    datos = {**datos, "descripcion": datos["descripcion"][:MAX_DESCRIPCION]}

    if datos["tipo"] == "turno":
        if not es_admin(fila):
            await mensaje.edit_text("Las horas de trabajo todavía no están activas para tu cuenta.")
            return
        await anotar_turno(mensaje, fecha_bonita(datos["fecha"]), datos["categoria"], float(datos["monto"]),
                           datos["descripcion"])
        return
    if datos["tipo"] == "pago_tarjeta":
        await avisar_pago_tarjeta(mensaje, datos)
        return

    uid = fila["telegram_id"]
    mov_id = db.agregar_movimiento(uid, datos["fecha"], datos["tipo"], datos["categoria"], datos["monto"],
                                   datos["descripcion"], datos["medio_pago"], datos["cuotas"], datos["sin_interes"])
    await mostrar_registro(context, uid, mov_id, datos, mensaje)


async def mostrar_registro(context: ContextTypes.DEFAULT_TYPE, uid: int, mov_id: int, datos: dict, mensaje) -> None:
    """Muestra lo que quedó guardado, revisa el tope y hace la primera pregunta: si es del plan, el medio de pago o las
    cuotas. El movimiento YA está en la base: pase lo que pase con Telegram, aquí nunca se dice que no."""
    medio = datos["medio_pago"]
    con_credito = datos["tipo"] == "gasto" and medio == "tarjeta"
    respaldo = f"✅ Guardado (ID {mov_id}). No pude mostrar el detalle; míralo con /gastos."
    try:
        icono, tipo = ("💸", "Gasto") if datos["tipo"] == "gasto" else ("💵", "Ingreso")
        lineas = [
            f"✨ <b>Registrado</b> (ID {mov_id})",
            f"🗓️ {fecha_bonita(datos['fecha'])}",
            f"{icono} {tipo} · {esc(cats.nombre(datos['categoria']))}",
            f"💰 {pesos(datos['monto'])}",
            f"📝 {esc(datos['descripcion'])}",
        ]
        if con_credito and datos["cuotas"]:
            lineas.append(texto_cuotas(uid, datos))
        elif medio and not con_credito:
            lineas.append(f"💳 Medio de pago: {db.NOMBRE_MEDIO[medio]}")
        if datos["monto"] < 1000:
            lineas.append(f"\n{aviso_monto_bajo(mov_id, datos['monto'])}")
        if datos["tipo"] == "gasto":
            extra = await revisar_tope(context, uid, datos["categoria"], db.mes_de(datos["fecha"]))
            if extra:
                lineas.append("")
                lineas.extend(extra)

        pregunta = teclado = None
        if datos["tipo"] == "gasto":
            pregunta, teclado = primera_pregunta(uid, {**datos, "id": mov_id, "subtipo": datos["categoria"]})
        if pregunta:  # siempre de última: responder un botón la cambia por la respuesta
            lineas.append(f"\n{pregunta}")
            respaldo += f"\n\n{pregunta}"
    except Exception:
        log.exception("Guardé el movimiento %s, pero falló el resumen", mov_id)
        await editar(mensaje, respaldo, respaldo)
        return
    await editar(mensaje, "\n".join(lineas), respaldo, parse_mode=HTML, reply_markup=teclado)


def primera_pregunta(uid: int, gasto: dict) -> tuple[str | None, InlineKeyboardMarkup | None]:
    """Lo primero que se pregunta de un gasto recién guardado, con sus botones: si es del plan o, si no se parece a nada
    de lo planeado, cómo lo pagó."""
    try:
        opciones = parecidos.buscar(db.plan(uid), gasto)
        if opciones:
            return PREGUNTA_PLAN, teclado_plan(gasto["id"], opciones)
    except Exception:  # el gasto ya está guardado: se sigue sin esa pregunta
        log.exception("No pude buscar en el plan de %s", uid)
    return pregunta_pago(gasto)


def pregunta_pago(gasto: dict, planeado: dict | None = None) -> tuple[str | None, InlineKeyboardMarkup | None]:
    """Lo que falta por saber de cómo se pagó un gasto, con sus botones: el medio o las cuotas. (None, None) si ya se
    sabe todo."""
    if not gasto["medio_pago"]:
        recuerdo = ""
        if planeado and planeado["medio_pago"]:
            recuerdo = f" Lo planeaste con {db.NOMBRE_MEDIO[planeado['medio_pago']].lower()}."
        return PREGUNTA_MEDIO + recuerdo, teclado_medio(gasto["id"])
    if gasto["medio_pago"] == "tarjeta" and not gasto["cuotas"]:
        return PREGUNTA_CUOTAS, teclado_cuotas(gasto["id"])
    return None, None


async def avisar_pago_tarjeta(mensaje, datos: dict) -> None:
    """Pagar la factura no se guarda: cada compra ya se registró cuando se hizo, y se contaría dos veces.
    Por si el bot entendió mal, un botón lo guarda como gasto. Los datos van en el botón y en la primera
    línea del mensaje: así el botón sirve aunque el bot se reinicie antes de que lo toquen."""
    primera = f"💳 {datos['descripcion'] or PAGO_TARJETA}"
    teclado = None
    if datos["monto"] >= 1:  # "ya pagué la tarjeta" no trae monto: no habría qué guardar
        primera += f" · {pesos(datos['monto'])}"
        boton = f"gasto:{datos['fecha']}:{datos['monto']:.0f}:{datos['categoria']}:{datos['medio_pago'] or ''}"
        teclado = InlineKeyboardMarkup([[InlineKeyboardButton("Es un gasto normal, guárdalo", callback_data=boton)]])
    explicacion = "No lo guardé como gasto: tus compras ya están una por una."
    await editar(mensaje, f"{primera}\n{explicacion}", explicacion, reply_markup=teclado)


async def responder_gasto_normal(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """El botón «Es un gasto normal, guárdalo»: lo que parecía el pago de la tarjeta sí era un gasto."""
    consulta = update.callback_query
    mensaje = consulta.message
    try:
        _, fecha, monto, categoria, medio = consulta.data.split(":")
        fecha, monto = datetime.date.fromisoformat(fecha).isoformat(), leer_monto(monto)
        if categoria not in cats.CLAVES_GASTO or medio not in ("", *db.MEDIOS):
            raise ValueError("datos raros en el botón")
    except ValueError:
        await contestar(consulta)
        return
    if not getattr(mensaje, "text", None):  # Telegram ya no deja leer ni cambiar los mensajes muy viejos
        await contestar(consulta, "Ese mensaje ya es muy viejo. Escríbeme el gasto otra vez.", alerta=True)
        return
    # La primera línea es "💳 Pago de tarjeta · $770.000": de ahí sale la descripción.
    descripcion = mensaje.text.split("\n")[0].removeprefix("💳 ").rpartition(" · ")[0] or PAGO_TARJETA
    datos = {"tipo": "gasto", "categoria": categoria, "monto": monto, "descripcion": descripcion,
             "fecha": fecha, "medio_pago": medio or None, "cuotas": None, "sin_interes": False}
    uid = consulta.from_user.id
    try:
        if not esta_activa(uid):
            await contestar(consulta)
            return
        mov_id = db.agregar_movimiento(uid, fecha, "gasto", categoria, monto, descripcion, medio,
                                       una_vez=f"gasto_normal:{uid}:{mensaje.message_id}")
    except Exception:
        log.exception("No pude guardar como gasto normal lo que parecía un pago de tarjeta")
        await contestar(consulta, "No pude guardarlo. Intenta de nuevo.", alerta=True)
        return
    if mov_id is None:
        await contestar(consulta, "Ese ya lo guardé.")
        return
    await contestar(consulta, "Listo, lo guardé como gasto")
    await mostrar_registro(context, uid, mov_id, datos, mensaje)


async def cambiar_mensaje(context, consulta, texto: str, teclado: InlineKeyboardMarkup | None = None) -> None:
    """Cambia el mensaje de un botón. Si Telegram no deja, porque es muy viejo por ejemplo, manda uno nuevo: lo que
    la persona eligió ya quedó guardado y tiene que enterarse."""
    try:
        await consulta.edit_message_text(texto, parse_mode=HTML, reply_markup=teclado)
    except (TelegramError, TypeError) as e:  # TypeError: así avisa la librería que el mensaje ya no se puede leer
        if "not modified" in str(e).lower():  # doble toque: el mensaje ya estaba así
            return
        log.warning("No pude cambiar el mensaje de un botón y mando uno nuevo: %s", e)
        await enviar(context, consulta.from_user.id, texto, reply_markup=teclado)


async def cambiar_pregunta(context, consulta, mov_id: int, pregunta: str, respuesta: str,
                           teclado: InlineKeyboardMarkup | None = None) -> None:
    """Pone la respuesta donde estaba la pregunta, que siempre va de última en el mensaje. Si el mensaje es de /corregir, su
    «Deshacer» se queda debajo de lo que siga."""
    # De los mensajes muy viejos ya no llega el texto: ahí solo se puede decir de qué movimiento se habla.
    texto = getattr(consulta.message, "text_html", None) or f"ID {mov_id}\n{pregunta}"
    antes, estaba, _ = texto.rpartition(pregunta)
    tenia = getattr(consulta.message, "reply_markup", None)
    deshacer = [fila for fila in (tenia.inline_keyboard if tenia else ()) if str(fila[0].callback_data).startswith("cor:")]
    if deshacer:
        teclado = InlineKeyboardMarkup([*(teclado.inline_keyboard if teclado else ()), *deshacer])
    await cambiar_mensaje(context, consulta, antes + respuesta if estaba else f"{texto}\n{respuesta}", teclado)


async def responder_medio(update: Update, context: ContextTypes.DEFAULT_TYPE):
    consulta = update.callback_query
    uid = consulta.from_user.id
    try:
        _, mov_id, medio = consulta.data.split(":")
        mov_id = leer_id(mov_id)
    except ValueError:
        await contestar(consulta)
        return
    try:
        guardado = esta_activa(uid) and db.fijar_medio(uid, mov_id, medio)
    except Exception:
        log.exception("No pude guardar el medio de pago del movimiento %s", mov_id)
        await contestar(consulta, "No pude guardar el medio de pago. Intenta de nuevo.", alerta=True)
        return
    if not guardado:
        await contestar(consulta, "No encontré ese movimiento entre los tuyos.", alerta=True)
        return
    nombre = db.NOMBRE_MEDIO[medio]
    await contestar(consulta, f"Listo: {nombre}")
    if medio == "tarjeta":
        await cambiar_pregunta(context, consulta, mov_id, PREGUNTA_MEDIO, PREGUNTA_CUOTAS, teclado_cuotas(mov_id))
    else:
        await cambiar_pregunta(context, consulta, mov_id, PREGUNTA_MEDIO, f"💳 Medio de pago: {nombre}")


def preguntar_numero(uid: int, texto: str) -> str:
    """Respuesta a un mensaje que es solo un número. Puede ser un gasto, unas cuotas o la tasa: no se adivina, y se le
    muestra a la persona cómo escribirlo, con su número si sirve."""
    numero = re.sub(r"[^0-9.,]", "", texto).strip(".,")  # "28 % E.A." -> "28"
    cuotas = ia_gemini.cuotas_de_un_numero(texto) or 3
    tasa = numero if re.fullmatch(r"[0-9]{2}(?:[.,][0-9]{1,2})?", numero) else "29,1"
    # Si acaba de comprar con crédito y no ha dicho las cuotas, lo más seguro es que esté respondiendo eso.
    mov_id, sin_interes = "ID", ia_gemini.dice_sin_interes(texto)
    for m in db.ultimos(uid, 1):
        if m["tipo"] == "gasto" and m["medio_pago"] == "tarjeta" and not m["cuotas"]:
            mov_id, sin_interes = m["id"], sin_interes or m["sin_interes"]
    promocion = " sin interes" if sin_interes else ""
    return ("¿Ese número qué es? No guardé nada.\n"
            "• Un gasto: dime también en qué. Ejemplo: almuerzo 18 mil\n"
            f"• Las cuotas de una compra: /cuotas {mov_id} {cuotas}{promocion}\n"
            f"• La tasa de tu tarjeta: /tasa {tasa}")


async def procesar_texto(update: Update, context: ContextTypes.DEFAULT_TYPE):
    fila = await cuenta(update, context)
    if not fila:
        return
    texto = update.message.text
    if texto.lower().strip(" !¡?¿.") in SALUDOS:
        await update.message.reply_text(f"¡Hola {fila['nombre']}! 👋 Estoy activo y listo para registrar tus movimientos.")
        return
    if ia_gemini.es_solo_numero(texto):
        await update.message.reply_text(preguntar_numero(fila["telegram_id"], texto))
        return
    espera = await update.message.reply_text("🧠 Analizando tu mensaje...")
    try:
        datos = await ia_gemini.interpretar_texto(texto, hoy=fecha_mensaje(update), turnos=es_admin(fila),
                                                  con_pistas=es_admin(fila))
        await guardar_registro(update, context, fila, datos, espera)
    except ia_gemini.IAError as e:
        await editar(espera, f"❌ {e}", "❌ No pude entender tu mensaje.")
    except Exception:
        log.exception("Error procesando un texto")
        await editar(espera, "❌ No pude guardar el registro. Intenta de nuevo en un momento.",
                     "❌ No pude guardar el registro.")


async def procesar_audio(update: Update, context: ContextTypes.DEFAULT_TYPE):
    fila = await cuenta(update, context)
    if not fila:
        return
    uid = fila["telegram_id"]
    espera = await update.message.reply_text("🎧 Escuchando tu nota de voz...")
    try:
        archivo = await context.bot.get_file(update.message.voice.file_id)
        audio = await archivo.download_as_bytearray()
        tipo_audio = update.message.voice.mime_type or "audio/ogg"
        datos = await ia_gemini.interpretar_audio(bytes(audio), tipo_audio, hoy=fecha_mensaje(update),
                                                  turnos=es_admin(fila), con_pistas=es_admin(fila))
    except ia_gemini.IAError as e:
        # "A doce cuotas" no trae un gasto, pero puede ser la respuesta a las cuotas: se le dice cómo escribirla.
        solo_numero = ia_gemini.es_solo_numero(e.transcripcion)
        await editar(espera, preguntar_numero(uid, e.transcripcion) if solo_numero else f"❌ {e}",
                     "❌ No pude entender tu nota de voz.")
        return
    except Exception:
        log.exception("Error procesando un audio")
        await editar(espera, "❌ Hubo un error procesando el audio.", "❌ Hubo un error procesando el audio.")
        return

    dicho = datos["transcripcion"]
    if len(dicho) > MAX_TRANSCRIPCION:
        dicho = dicho[:MAX_TRANSCRIPCION] + "…"
    await editar(espera, f"🗣️ Entendí: '{dicho}'", "🗣️ Entendí tu nota de voz.")
    if ia_gemini.es_solo_numero(dicho):
        await update.message.reply_text(preguntar_numero(uid, dicho))
        return
    resultado = await update.message.reply_text("🧠 Registrando...")
    try:
        await guardar_registro(update, context, fila, datos, resultado)
    except Exception:
        log.exception("Error guardando un audio")
        await editar(resultado, "❌ Entendí el audio, pero no pude guardarlo. Intenta de nuevo.",
                     "❌ No pude guardar el audio.")


async def registrar_gasto(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """/gasto 15000 comida Almuerzo: registrar sin pasar por Gemini."""
    fila = await cuenta(update, context)
    if not fila:
        return
    try:
        monto = leer_monto(context.args[0])
        texto_categoria = context.args[1]
    except (IndexError, ValueError):
        await update.message.reply_text("⚠️ Uso: /gasto <monto> <categoría> <descripción>\n"
                                        "Ejemplo: /gasto 15000 comida Almuerzo")
        return
    clave = cats.buscar(texto_categoria, "gasto")
    if clave is None:
        await update.message.reply_text(f"No conozco la categoría «{texto_categoria}». Mira /categorias.")
        return
    descripcion = " ".join(context.args[2:]).strip() or cats.nombre(clave)
    # Aquí la categoría la escribió la persona, y también nombra algo: "18000 comida pago tarjeta" es una compra.
    es_pago = clave == "otros" and ia_gemini.parece_pago_tarjeta(descripcion, en_gasto=True)
    cuotas, sin_interes = ia_gemini.leer_cuotas(descripcion, monto=monto)
    datos = {"tipo": "pago_tarjeta" if es_pago else "gasto", "categoria": clave, "monto": monto,
             "descripcion": descripcion[:1].upper() + descripcion[1:],
             "fecha": fecha_mensaje(update).isoformat(), "medio_pago": "tarjeta" if cuotas else None,
             "cuotas": cuotas, "sin_interes": sin_interes}
    mensaje = await update.message.reply_text("💾 Guardando...")
    try:
        await guardar_registro(update, context, fila, datos, mensaje)
    except Exception:
        log.exception("Error guardando un /gasto")
        await editar(mensaje, "❌ No pude guardar el gasto. Intenta de nuevo en un momento.",
                     "❌ No pude guardar el gasto.")


# ============================================================================ crédito: cuotas y tasa

def botones_cuotas(datos: str) -> list[list[InlineKeyboardButton]]:
    """A cuántas cuotas, en dos filas. Cada botón lleva por dentro 'datos' y su respuesta: 'cuotas:45:3'."""
    def boton(texto) -> InlineKeyboardButton:
        return InlineKeyboardButton(str(texto), callback_data=f"{datos}:{str(texto).lower()}")
    return [[boton(n) for n in (1, 2, 3, 6)], [boton(n) for n in (12, 24, 36, "Otro")]]


def teclado_cuotas(mov_id: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(botones_cuotas(f"cuotas:{mov_id}"))


def ejemplo_cuotas(compra: dict) -> str:
    """Para «Otro»: cómo escribir las cuotas de esa compra."""
    comando = f"/cuotas {compra['id']} 10"
    if compra["sin_interes"]:
        return f"Por ejemplo, para 10: {comando} sin interes"
    return f"Por ejemplo, para 10: {comando}\nSi es una promoción: {comando} sin interes"


def plural_cuotas(n: int) -> str:
    return "1 cuota" if n == 1 else f"{n} cuotas"


def valor_cuotas(monto: float, cuotas: int, tasa_mes: float) -> list[float]:
    """Cuánto se paga en cada cuota: siempre el mismo abono, más el interés del mes sobre lo que falta por pagar.
    Por eso cada cuota es un poco menor que la anterior. A 1 cuota no hay intereses."""
    if cuotas == 1:
        return [monto]
    abono = monto / cuotas
    return [abono + (monto - abono * pagadas) * tasa_mes / 100 for pagadas in range(cuotas)]


def como_escribir_tasa(mes: str) -> str:
    """El comando para escribir la tasa de ese mes. El actual no hay que decirlo; los demás sí."""
    return "/tasa 29,1" if mes == db.mes_de(hoy()) else f"/tasa 29,1 {int(mes[5:7])} {mes[:4]}"


def texto_cuotas(uid: int, compra: dict) -> str:
    """Cómo queda una compra con crédito: de cuánto son las cuotas y cuántos intereses se pagan en total."""
    monto, cuotas, mes = compra["monto"], compra["cuotas"], db.mes_de(compra["fecha"])
    if cuotas == 1:
        return "💳 Crédito, a 1 cuota: sin intereses"
    if compra["sin_interes"]:
        return f"💳 {cuotas} cuotas de {pesos(monto / cuotas)}, sin intereses"
    tasa = db.tasa(uid, mes)
    if tasa is None:
        return (f"💳 {cuotas} cuotas de {pesos(monto / cuotas)} más intereses\n"
                f"Para calcularlos me falta la tasa de tu tarjeta en {nombre_mes(mes)}: {como_escribir_tasa(mes)}\n"
                f"{DONDE_TASA}")
    total = sum(valor_cuotas(monto, cuotas, tasa["tasa_mes"]))
    # Cada cuota es distinta, así que se dice el promedio, y sin precisión de más: $104.157 -> $104.000
    promedio = total / cuotas
    promedio = round(promedio, -3) if promedio >= 10_000 else promedio
    return (f"💳 {cuotas} cuotas de unos {pesos(promedio)}\n"
            f"Pagarás cerca de {pesos(total - monto)} de intereses ({porcentaje(tasa['tasa_ea'])} E.A.)")


async def responder_cuotas(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Los botones de «¿A cuántas cuotas?»."""
    consulta = update.callback_query
    uid = consulta.from_user.id
    try:
        _, mov_id, cuotas = consulta.data.split(":")
        mov_id = leer_id(mov_id)
        if cuotas != "otro" and not 1 <= int(cuotas) <= ia_gemini.CUOTAS_MAXIMAS:
            raise ValueError("cuotas fuera de rango")
    except ValueError:
        await contestar(consulta)
        return
    try:
        if not esta_activa(uid):
            compra = None
        elif cuotas == "otro":
            compra = db.gasto(uid, mov_id)
        else:
            compra = db.fijar_cuotas(uid, mov_id, int(cuotas))  # si ya había dicho "sin intereses", se conserva
    except Exception:
        log.exception("No pude guardar las cuotas del movimiento %s", mov_id)
        await contestar(consulta, "No pude guardar las cuotas. Intenta de nuevo.", alerta=True)
        return
    if compra is None:
        await contestar(consulta, "No encontré ese gasto entre los tuyos.", alerta=True)
        return
    if cuotas == "otro":  # la pregunta y los botones se quedan, por si se arrepiente
        await contestar(consulta)
        await cambiar_pregunta(context, consulta, mov_id, PREGUNTA_CUOTAS, f"{PREGUNTA_CUOTAS}\n{ejemplo_cuotas(compra)}",
                               teclado_cuotas(mov_id))
        return
    await contestar(consulta, f"Listo: {plural_cuotas(compra['cuotas'])}")
    await cambiar_pregunta(context, consulta, mov_id, PREGUNTA_CUOTAS, texto_cuotas(uid, compra))


async def fijar_cuotas(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """/cuotas 45 3: el gasto 45 fue a 3 cuotas; /cuotas 45 3 sin interes, si era una promoción; /cuotas 45 0 se las
    quita y vuelve a preguntar cómo lo pagaste."""
    fila = await cuenta(update, context)
    if not fila:
        return
    uid = fila["telegram_id"]
    try:
        mov_id, cuotas = leer_id(context.args[0]), int(context.args[1])
        promocion = " ".join(context.args[2:])
        sin_interes = ia_gemini.dice_sin_interes(promocion)
        if not 0 <= cuotas <= ia_gemini.CUOTAS_MAXIMAS or (promocion and (not sin_interes or cuotas == 0)):
            raise ValueError("no entendí las cuotas")
    except (IndexError, ValueError):
        await update.message.reply_text("⚠️ Uso: /cuotas <ID> <cuotas>. Los ID salen en /gastos.\n"
                                        "Ejemplo: /cuotas 45 3\nSi es una promoción: /cuotas 45 3 sin interes\n"
                                        "Para quitarlas: /cuotas 45 0")
        return
    antes = db.gasto(uid, mov_id)
    if antes is None:
        await update.message.reply_text("❌ No encontré un gasto tuyo con ese ID. Usa /gastos para ver los números.")
        return
    titulo = f"{antes['descripcion'] or 'Compra'} · {pesos(antes['monto'])}"
    if cuotas == 0:
        db.quitar_cuotas(uid, mov_id)
        await update.message.reply_text(f"↩️ {titulo}\nQuedó sin cuotas.\n\n{PREGUNTA_MEDIO}",
                                        reply_markup=teclado_medio(mov_id))
        return
    lineas = [f"✅ {titulo}", texto_cuotas(uid, db.fijar_cuotas(uid, mov_id, cuotas, sin_interes))]
    if antes["medio_pago"] in ("debito", "efectivo"):  # puede ser que se equivocó de ID
        lineas.append(f"Antes decía {db.NOMBRE_MEDIO[antes['medio_pago']]}. Si no era este gasto: /cuotas {mov_id} 0")
    await update.message.reply_text("\n".join(lineas))


async def fijar_tasa(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """/tasa muestra la actual y las anteriores; /tasa 29,1 cambia la de este mes; /tasa 29,1 12, la de diciembre."""
    fila = await cuenta(update, context)
    if not fila:
        return
    fecha = fecha_mensaje(update)
    uid, este_mes = fila["telegram_id"], db.mes_de(fecha)
    # También sirve escribirla como la muestra el bot: /tasa 29,1 % E.A.
    args = re.sub(r"%|\be\.?a\b\.?", " ", " ".join(context.args).lower()).split()
    if not args:
        tasas = db.tasas(uid)
        if not tasas:
            await update.message.reply_text("💳 Todavía no sé la tasa de tu tarjeta. "
                                            f"Escríbela así: /tasa 29,1\n{DONDE_TASA}")
            return
        actual = db.tasa(uid, este_mes) or tasas[0]
        lineas = [f"💳 <b>Tu tasa: {porcentaje(actual['tasa_ea'])} E.A.</b> "
                  f"({porcentaje(actual['tasa_mes'])} mensual)", ""]
        lineas += [f"• {nombre_mes(t['mes']).capitalize()}: {porcentaje(t['tasa_ea'])}" for t in tasas[:12]]
        lineas += ["", "Cambia la de este mes con /tasa 29,1",
                   "La de otro mes lleva su número: /tasa 29,1 11"]
        await update.message.reply_text("\n".join(lineas), parse_mode=HTML)
        return
    try:
        tasa = leer_tasa(args[0])
    except ValueError as e:
        await update.message.reply_text(f"⚠️ {e}")
        return
    try:
        mes = leer_mes(args[1:], fecha)
        if mes > este_mes:
            raise ValueError("ese mes todavía no llega")
    except ValueError:
        await update.message.reply_text("⚠️ Después de la tasa va el número de un mes que ya empezó.\n"
                                        "Ejemplo: /tasa 29,1 12")
        return
    db.fijar_tasa(uid, mes, tasa)
    await update.message.reply_text(f"💳 Tasa de {nombre_mes(mes)}: {porcentaje(tasa)} E.A.\n"
                                    "La usan las compras que hiciste ese mes, hasta la última cuota.")


async def responder_tasa(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Los botones de la pregunta del día 1. El mes va en el botón: así sirven aunque los toquen después."""
    consulta = update.callback_query
    uid = consulta.from_user.id
    try:
        _, decision, mes = consulta.data.split(":")
        datetime.date.fromisoformat(f"{mes}-01")
        if decision not in ("igual", "cambio"):
            raise ValueError("datos raros en el botón")
    except ValueError:
        await contestar(consulta)
        return
    try:
        if not esta_activa(uid):
            await contestar(consulta)
            return
        tasa = db.repetir_tasa(uid, mes) if decision == "igual" else None
    except Exception:
        log.exception("No pude guardar la tasa de %s", uid)
        await contestar(consulta, "No pude guardar la tasa. Intenta de nuevo.", alerta=True)
        return
    await contestar(consulta)
    texto = (f"💳 Tasa de {nombre_mes(mes)}: {porcentaje(tasa['tasa_ea'])} E.A." if tasa else
             f"💳 Escribe la tasa de {nombre_mes(mes)} así: {como_escribir_tasa(mes)}\n{DONDE_TASA}")
    await cambiar_mensaje(context, consulta, texto)


# ============================================================================ plan de gastos

COMO_PLANEAR = (f"Mándame un Excel (.xlsx) con lo que piensas gastar, una cosa por fila. Va en la hoja «{plan_excel.HOJA}», "
                f"con estos títulos en la fila {plan_excel.FILA_TITULOS}: {', '.join(plan_excel.TITULOS[:-1])} y "
                f"{plan_excel.TITULOS[-1]}.\n"
                "Las categorías son las de /categorias. Si algo es para toda la semana, termina el concepto en «(semana)».\n"
                "Te muestro un resumen y solo lo guardo si me dices que sí.")
MAX_LISTA = 5    # renglones de cada lista del resumen; los demás solo se cuentan
UN_EXCEL = asyncio.Lock()  # se leen de a uno, porque abrirlos puede gastar mucha memoria
# Lo que trajo el Excel de cada persona, mientras decide si lo guarda. Está solo en la memoria: si el bot se reinicia
# antes de que toque «Guardar», no queda nada y hay que mandarlo otra vez.
POR_CONFIRMAR: dict[int, dict] = {}


async def recibir_plan(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Llegó un archivo: si es el Excel del plan, muestra qué trae y pregunta si lo guarda."""
    fila = await cuenta(update, context)
    if not fila:
        return
    uid, archivo = fila["telegram_id"], update.message.document
    if not (archivo.file_name or "").lower().endswith(".xlsx"):
        await update.message.reply_text(f"Los únicos archivos que leo son los planes de gastos.\n{COMO_PLANEAR}")
        return
    if (archivo.file_size or 0) > plan_excel.MAX_BYTES:  # se sabe antes de bajarlo
        await update.message.reply_text(f"❌ {plan_excel.PESA_MUCHO}")
        return
    if UN_EXCEL.locked():
        await update.message.reply_text("Estoy leyendo otro Excel. Mándamelo otra vez en un momento.")
        return
    async with UN_EXCEL:
        espera = await update.message.reply_text("📥 Leyendo tu Excel...")
        try:
            bajado = await context.bot.get_file(archivo.file_id)
            contenido = await bajado.download_as_bytearray()
            # En otro hilo, para que el bot les siga contestando a todos
            lectura, texto, hay_cambios = await asyncio.to_thread(leer_plan, uid, bytes(contenido))
        except plan_excel.ExcelError as e:
            await editar(espera, f"❌ {e}", "❌ No pude leer ese Excel.")
            return
        except Exception:
            log.exception("Error leyendo el Excel de un plan")
            await editar(espera, "❌ No pude leer ese Excel. Mándamelo otra vez en un momento.", "❌ No pude leer ese Excel.")
            return
    teclado = None
    if hay_cambios:
        clave = str(update.message.message_id)  # para que cada botón guarde su Excel, y no uno que llegó después
        POR_CONFIRMAR[uid] = {"clave": clave, "lectura": lectura}
        teclado = InlineKeyboardMarkup([[InlineKeyboardButton("✅ Guardar", callback_data=f"plan:si:{clave}"),
                                         InlineKeyboardButton("❌ Cancelar", callback_data=f"plan:no:{clave}")]])
    respaldo = f"📥 Leí {cuantos(len(lectura['gastos']), 'gasto', 'gastos')}, pero no pude mostrarte el resumen."
    await editar(espera, texto, respaldo, parse_mode=HTML, reply_markup=teclado)


def leer_plan(uid: int, contenido: bytes) -> tuple[dict, str, bool]:
    """Lo que trae un Excel, su resumen y si hay algo que guardar. Un Excel sin gastos que sirvan no se guarda: dejaría
    el plan vacío."""
    lectura = plan_excel.leer(contenido)
    cambios = db.comparar_plan(uid, lectura["gastos"], lectura["sin_entender"])
    hay_cambios = bool(lectura["gastos"] and (cambios["nuevos"] or cambios["cambian"] or cambios["salen"]))
    return lectura, resumen_plan(uid, lectura, cambios), hay_cambios


def linea_plan(gasto: dict) -> str:
    """'28 dic · Droguería · $60.000'"""
    return f"{dia_corto(gasto['fecha'])} · {esc(gasto['concepto'])} · {pesos(gasto['presupuesto'])}"


def linea_cambio(gasto: dict) -> str:
    """'28 dic · Droguería · $60.000 (antes $50.000, cambia la categoría)'"""
    antes = gasto["antes"]
    nombres = {"concepto": "el concepto", "categoria": "la categoría", "medio_pago": "el medio de pago",
               "nota": "la nota", "semanal": "si es semanal"}
    cambios = [f"cambia {nombre}" for campo, nombre in nombres.items() if antes[campo] != gasto[campo]]
    if antes["presupuesto"] != gasto["presupuesto"]:
        cambios.insert(0, f"antes {pesos(antes['presupuesto'])}")
    return f"{linea_plan(gasto)} ({', '.join(cambios)})"


def lista_corta(renglones: list[str]) -> list[str]:
    """Los primeros renglones de una lista larga, y cuántos faltan por mostrar."""
    resto = len(renglones) - MAX_LISTA
    return renglones[:MAX_LISTA] + ([f"… y {resto} más"] if resto > 0 else [])


def topes_pasados(uid: int, plan: list[dict]) -> list[str]:
    """Dónde lo planeado pasa del tope de ese mes. Solo avisa: importar un plan nunca cambia los topes."""
    sumas = {}  # {mes: {categoría: pesos}}
    for gasto in plan:
        if gasto.get("cierre") != "descartado":
            del_mes = sumas.setdefault(db.mes_de(gasto.get("fecha_bot") or gasto["fecha"]), {})
            del_mes[gasto["categoria"]] = del_mes.get(gasto["categoria"], 0) + gasto["presupuesto"]
    lineas = []
    for mes, por_categoria in sorted(sumas.items()):
        topes = db.topes_previstos(uid, mes)
        lineas += [f"🎯 {esc(cats.nombre(categoria))}, {MESES[int(mes[5:7])]}: el plan suma {pesos(suma)} "
                   f"y el tope es {pesos(topes[categoria])}"
                   for categoria, suma in por_categoria.items()
                   if categoria in topes and round(suma - topes[categoria]) > 0]  # sin contar los centavos
    return lineas


# Por qué algo que ya no está en el Excel sigue en el plan. Si no es por esto, es porque tiene compras
SE_QUEDA_POR = {"no_lo_hare": "dijiste «No lo haré»", "otra_compra": "iba en otra compra"}


def resumen_plan(uid: int, lectura: dict, cambios: dict) -> str:
    """Qué trae el Excel y qué cambiaría en el plan, para que la persona decida si lo guarda."""
    gastos, nuevos, cambian, salen = lectura["gastos"], cambios["nuevos"], cambios["cambian"], cambios["salen"]
    ya_estaban = cambian + cambios["iguales"] + cambios["se_quedan"]
    lineas = [f"📥 No encontré gastos para guardar en la hoja «{plan_excel.HOJA}»."]
    if gastos:
        fechas = [g["fecha"] for g in gastos]
        lineas = [f"📥 Leí {cuantos(len(gastos), 'gasto', 'gastos')} · {pesos(sum(g['presupuesto'] for g in gastos))} · "
                  f"del {dia_corto(min(fechas))} al {dia_corto(max(fechas))}"]
        conteo = [("🔁", sum(g["semanal"] for g in gastos), "semanal", "semanales"), ("🆕", len(nuevos), "nuevo", "nuevos"),
                  ("✏️", len(cambian), "cambia", "cambian"), ("🗑️", len(salen), "sale del plan", "salen del plan")]
        if any(n for _, n, _, _ in conteo):
            lineas.append(" · ".join(f"{icono} {cuantos(n, uno, varios)}" for icono, n, uno, varios in conteo if n))
    lineas += lista_corta([f"⚠️ No entendí la fila {f['fila']}: {esc(f['problema'])}" for f in lectura["sin_entender"]])
    lineas += lista_corta([f"💳 Fila {f['fila']}: {esc(f['problema'])}. Queda sin medio de pago"
                           for f in lectura["avisos"]])
    if not gastos:
        return en_mensajes(lineas)[0]
    lineas += lista_corta(topes_pasados(uid, nuevos + ya_estaban))
    if not (nuevos or cambian or salen):
        lineas += ["", "Tu plan ya está así: no hay nada que guardar."]
    elif ya_estaban or salen:  # la primera vez todo es nuevo, y no hace falta contarlo uno por uno
        lineas += ["", "<b>Qué cambia</b>",
                   *lista_corta([f"🆕 {linea_plan(g)}" for g in nuevos]),
                   *lista_corta([f"✏️ {linea_cambio(g)}" for g in cambian]),
                   *lista_corta([f"🗑️ {linea_plan(g)}" for g in salen]),
                   *lista_corta([f"🔗 {linea_plan(g)}: no está en el Excel, pero se queda porque "
                                 f"{SE_QUEDA_POR.get(g['cerrado_por'], 'ya tiene compras')}" for g in cambios["se_quedan"]])]
    texto, *sobra = en_mensajes(lineas)
    return texto + ("…" if sobra else "")


async def responder_plan(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Los botones «Guardar» y «Cancelar» del resumen."""
    consulta = update.callback_query
    uid = consulta.from_user.id
    _, decision, clave = (consulta.data.split(":") + ["", ""])[:3]
    pendiente = POR_CONFIRMAR.get(uid, {})
    try:
        if not esta_activa(uid):
            await contestar(consulta)
            return
        if pendiente.get("clave") != clave:  # el bot se reinició, ya lo canceló o mandó otro Excel después
            await contestar(consulta, "Ese resumen ya no sirve. Mándame el Excel otra vez.", alerta=True)
            return
        if "lectura" not in pendiente:  # doble toque
            await contestar(consulta, "Tu plan ya quedó guardado.")
            return
        if decision == "si":
            db.guardar_plan(uid, pendiente["lectura"]["gastos"], pendiente["lectura"]["sin_entender"])
    except Exception:
        log.exception("No pude guardar el plan de %s", uid)
        await contestar(consulta, "No pude guardar tu plan. Intenta de nuevo.", alerta=True)
        return
    if decision != "si":
        del POR_CONFIRMAR[uid]
        await contestar(consulta)
        await cambiar_mensaje(context, consulta, "❌ Cancelado: no guardé nada.")
        return
    POR_CONFIRMAR[uid] = {"clave": clave}
    await contestar(consulta, "Listo, guardé tu plan")
    # Debajo del resumen, para que se siga viendo lo que no se entendió
    texto = getattr(consulta.message, "text_html", None) or "📥 Tu plan"
    await cambiar_mensaje(context, consulta, f"{texto}\n\n✅ Guardado. Míralo con /plan")


async def ver_plan(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """/plan: cómo va el plan de este mes y lo que falta; /plan 1, el de enero."""
    fila = await cuenta(update, context)
    if not fila:
        return
    try:
        mes = leer_mes(context.args, fecha_mensaje(update), cercano=True)
    except ValueError:
        await update.message.reply_text("⚠️ Usa un número de mes. Ejemplo: /plan 1 o /plan 1 2027")
        return
    for texto, teclado in mensajes_plan(fila["telegram_id"], mes):
        await update.message.reply_text(texto, parse_mode=HTML, reply_markup=teclado)


def como_va(valor: float) -> str:
    """'ahorras $38.000', 'déficit de $27.000' o, si la diferencia son solo centavos, 'vas justo'."""
    if abs(valor) < 1:
        return "vas justo"
    return f"ahorras {pesos(valor)}" if valor > 0 else f"déficit de {pesos(-valor)}"


def dias_contados(desde: str, hasta: str) -> str:
    """' desde el 14 dic', ' hasta el 19 dic' o ' del 14 al 19 dic'. Nada, si es el mes completo."""
    primero, ultimo = datetime.date.fromisoformat(desde), datetime.date.fromisoformat(hasta)
    empezado, sin_terminar = primero.day > 1, (ultimo + datetime.timedelta(days=1)).day > 1
    if empezado and sin_terminar:
        return f" del {primero.day} al {dia_corto(hasta)}"
    return f" desde el {dia_corto(desde)}" if empezado else f" hasta el {dia_corto(hasta)}" if sin_terminar else ""


def lineas_ahorro(m: dict) -> list[str]:
    """Cuánto ahorras en un mes del plan. Las sumas vienen de v_plan_mes, la vista que también lee el dashboard: aquí
    solo se escriben."""
    lineas, planeado = [], m["presupuesto"] - m["descartado"]
    if round(planeado):
        lineas.append(f"En lo planeado: {como_va(planeado - m['gastado'])} ({pesos(planeado)} − {pesos(m['gastado'])})")
    if m["descartado"]:
        lineas.append(f"«No lo haré»: ahorras {pesos(m['descartado'])}")
    if m["fuera_cuantos"]:
        lineas.append(f"Fuera del plan: {pesos(-m['fuera'])} · {cuantos(m['fuera_cuantos'], 'gasto', 'gastos')}"
                      f"{dias_contados(m['fuera_desde'], m['fuera_hasta'])}")
    hay_cuenta = bool(lineas)
    if hay_cuenta:
        lineas.append(f"{'📉' if m['ahorro'] <= -1 else '📈'} <b>Total: {como_va(m['ahorro'])}</b>")
    if m["sin_revisar"]:
        aviso = "cosa ya pasó y está" if m["sin_revisar"] == 1 else "cosas ya pasaron y están"
        lineas.append(f"⚠️ {m['sin_revisar']} {aviso} sin revisar{': esta cuenta va a cambiar' if hay_cuenta else ''}.")
    if m["en_curso_presupuesto"]:
        lineas += ["", f"En curso: {pesos(m['en_curso_gastado'])} de {pesos(m['en_curso_presupuesto'])}"]
    return lineas


def mensajes_plan(uid: int, mes: str) -> list[tuple[str, InlineKeyboardMarkup | None]]:
    """Cómo va el plan de un mes y lo que falta, en los mensajes que hagan falta. Los otros meses van en botones debajo del
    último: un «/plan 1» escrito ahí no serviría, porque al tocarlo Telegram manda solo «/plan»."""
    plan = db.plan(uid)
    if not plan:
        return [(f"📋 Todavía no tienes un plan.\n{COMO_PLANEAR}", None)]
    pendientes = [p for p in plan if not p["hecho"]]
    del_mes = [p for p in pendientes if db.mes_de(p["fecha"]) == mes]
    lineas, m = [f"📋 <b>{nombre_mes(mes).capitalize()}</b>"], db.plan_mes(uid, mes)
    if m:  # None: ese mes no hay nada, ni planeado ni comprado
        if m["planeados"]:
            lineas[0] += f" · {cuantos(m['hechos'], 'hecho', 'hechos')} de {m['planeados']}"
        lineas += lineas_ahorro(m)
    lineas.append("")
    if del_mes:
        falta = sum(p["presupuesto"] - p["van"] for p in del_mes)
        lineas.append(f"{cuantos(len(del_mes), 'pendiente', 'pendientes')} · {pesos(falta)}")
        for p in del_mes[:100]:
            lineas.append(f"{p['id']} · {linea_plan(p)}" + (f" (van {pesos(p['van'])})" if p["compras"] else ""))
        if len(del_mes) > 100:
            lineas.append(f"… y {len(del_mes) - 100} más")
    else:
        lineas.append("No tienes nada pendiente.")
    otros = sorted({db.mes_de(p["fecha"]) for p in pendientes} - {mes})[-12:]  # para no llenar la pantalla de botones
    filas, sin_revisar = [], sum(p["sin_revisar"] for p in plan)  # de todos los meses
    if otros:
        lineas += ["", "Otros meses:"]
        botones = [InlineKeyboardButton(f"{MESES[int(m[5:7])].capitalize()} {m[:4]}", callback_data=f"verplan:{m}")
                   for m in otros]
        filas = [botones[i:i + 2] for i in range(0, len(botones), 2)]
    if sin_revisar:
        filas.append([InlineKeyboardButton(f"🔗 Ponerse al día ({sin_revisar})", callback_data="aldia")])
    *primeros, ultimo = en_mensajes(lineas)
    return [(texto, None) for texto in primeros] + [(ultimo, InlineKeyboardMarkup(filas) if filas else None)]


async def responder_mes_plan(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Los botones con los otros meses, debajo de /plan: cada uno muestra el suyo en un mensaje nuevo."""
    consulta = update.callback_query
    uid = consulta.from_user.id
    try:
        mes = consulta.data.partition(":")[2]
        datetime.date.fromisoformat(f"{mes}-01")
    except ValueError:
        await contestar(consulta)
        return
    try:
        mensajes = mensajes_plan(uid, mes) if esta_activa(uid) else []
    except Exception:
        log.exception("No pude mostrar el plan de %s", uid)
        await contestar(consulta, "No pude mirar tu plan. Intenta de nuevo.", alerta=True)
        return
    await contestar(consulta)
    for texto, teclado in mensajes:
        await enviar(context, uid, texto, reply_markup=teclado)


# ============================================================================ unir un gasto con el plan

def concepto_y_cuando(planeado: dict) -> tuple[str, str]:
    """('Droguería', '28 dic') o, si es para toda la semana, ('Mercado', 'sem. 14 dic')."""
    concepto, cuando = planeado["concepto"], dia_corto(planeado["fecha"])
    if planeado["semanal"]:
        return re.sub(r"\s*\(semana\)$", "", concepto, flags=re.IGNORECASE) or concepto, f"sem. {cuando}"
    return concepto, cuando


def acortar(texto: str, caben: int) -> str:
    """Si no cabe, le quita letras del medio, porque muchos conceptos empiezan igual («Regalo de…»)."""
    if len(texto) <= caben:
        return texto
    mitad = caben // 2
    return f"{texto[:caben - mitad - 1].strip()}…{texto[-mitad:].strip()}"


def texto_boton(antes: str, nombre: str, despues: str) -> str:
    """A un botón muy largo Telegram le corta el final, que es donde van la fecha y el monto: si no cabe, se acorta el
    nombre."""
    return antes + acortar(nombre, max(MAX_BOTON - len(antes) - len(despues), 9)) + despues


def boton_planeado(mov_id: int, planeado: dict) -> InlineKeyboardButton:
    """«12 · Droguería · 28 dic · $60.000», o «8 · Mercado · sem. 14 dic · $120.000» si es para toda la semana."""
    concepto, cuando = concepto_y_cuando(planeado)
    texto = texto_boton(f"{planeado['id']} · ", concepto, f" · {cuando} · {pesos(planeado['presupuesto'])}")
    return InlineKeyboardButton(texto, callback_data=f"unir:{mov_id}:{planeado['id']}")


def teclado_plan(mov_id: int, opciones: list[dict], desde: int = 0) -> InlineKeyboardMarkup:
    """Los botones de «¿Es de tu plan?»: máximo tres opciones, «No está en el plan» y, si hay más parecidas, «Ver otros»."""
    hasta = desde + MAX_OPCIONES
    filas = [[boton_planeado(mov_id, planeado)] for planeado in opciones[desde:hasta]]
    filas.append([InlineKeyboardButton("No está en el plan", callback_data=f"unir:{mov_id}:0")])
    if len(opciones) > MAX_OPCIONES:
        siguiente = hasta if hasta < len(opciones) else 0  # después de las últimas, otra vez las primeras
        filas[-1].append(InlineKeyboardButton("Ver otros", callback_data=f"otros:{mov_id}:{siguiente}"))
    return InlineKeyboardMarkup(filas)


def linea_union(planeado: dict | None) -> str:
    """'🔗 12 · Droguería: van $35.000 de $60.000'. El número es para corregir con /unir: lo completo ya no sale en /plan."""
    if planeado is None:
        return "🔗 No está en tu plan"
    return (f"🔗 {planeado['id']} · {esc(planeado['concepto'])}: "
            f"van {pesos(planeado['van'])} de {pesos(planeado['presupuesto'])}")


def con_pregunta_pago(linea: str, gasto: dict, planeado: dict | None) -> tuple[str, InlineKeyboardMarkup | None]:
    """Un renglón y, debajo, lo que falte por preguntar de cómo pagó."""
    pregunta, teclado = pregunta_pago(gasto, planeado)
    return f"{linea}\n{pregunta}" if pregunta else linea, teclado


def botones_cierre(mov_id: int, plan_id: int) -> list[InlineKeyboardButton]:
    """Para algo del plan que no llegó a lo planeado: si eso era todo, o faltan compras."""
    return [InlineKeyboardButton("Ya está completo", callback_data=f"cierre:{mov_id}:{plan_id}:completo"),
            InlineKeyboardButton("Faltan compras", callback_data=f"cierre:{mov_id}:{plan_id}:abierto")]


def como_quedo(gasto: dict, planeado: dict | None, al_registrar: bool = True) -> tuple[str, InlineKeyboardMarkup | None]:
    """Con qué quedó unido un gasto, y la pregunta que sigue: si ya está completo o, si eso no hace falta, cómo lo pagó."""
    linea = linea_union(planeado)
    if planeado is None or planeado["presupuesto"] - planeado["van"] < 1:  # llegó a lo planeado, sin contar los centavos
        return con_pregunta_pago(linea, gasto, planeado)
    if planeado["semanal"] and (al_registrar or planeado["hecho"]):  # se cierra solo; antes de tiempo, únicamente con /unir
        return con_pregunta_pago(linea, gasto, planeado)
    return linea, InlineKeyboardMarkup([botones_cierre(gasto["id"], planeado["id"])])


async def cambiar_union(context, consulta, mov_id: int, texto: str, teclado: InlineKeyboardMarkup | None) -> None:
    """Cambia lo que el mensaje dice del plan, sea la pregunta o una respuesta de antes, y lo que siga debajo."""
    await cambiar_pregunta(context, consulta, mov_id, "\n🔗 ", f"\n{texto}", teclado)


async def responder_unir(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Los botones de «¿Es de tu plan?»: una de las opciones, o «No está en el plan»."""
    consulta = update.callback_query
    uid = consulta.from_user.id
    try:
        _, mov_id, plan_id = consulta.data.split(":")
        mov_id, plan_id = leer_id(mov_id), leer_id(plan_id)
    except ValueError:
        await contestar(consulta)
        return
    planeado = None
    try:
        gasto = db.gasto(uid, mov_id) if esta_activa(uid) else None
        if gasto and plan_id:
            planeado = db.unir(uid, mov_id, plan_id)
        elif gasto:
            db.soltar(uid, mov_id)
    except Exception:
        log.exception("No pude unir el gasto %s con el plan", mov_id)
        await contestar(consulta, "No pude unirlo con tu plan. Intenta de nuevo.", alerta=True)
        return
    if gasto is None:
        await contestar(consulta, "No encontré ese gasto entre los tuyos.", alerta=True)
        return
    if plan_id and planeado is None:
        await contestar(consulta, "Eso ya no está en tu plan.", alerta=True)
        return
    await contestar(consulta)
    texto, teclado = como_quedo(gasto, planeado)
    await cambiar_union(context, consulta, mov_id, texto, teclado)


async def responder_otros(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """El botón «Ver otros»: cambia las opciones por las que siguen."""
    consulta = update.callback_query
    uid = consulta.from_user.id
    try:
        _, mov_id, desde = consulta.data.split(":")
        mov_id, desde = leer_id(mov_id), leer_id(desde)
    except ValueError:
        await contestar(consulta)
        return
    try:
        gasto = db.gasto(uid, mov_id) if esta_activa(uid) else None
        opciones = parecidos.buscar(db.plan(uid), gasto) if gasto else []
    except Exception:
        log.exception("No pude buscar en el plan de %s", uid)
        await contestar(consulta, "No pude mirar tu plan. Intenta de nuevo.", alerta=True)
        return
    if not opciones:  # borró el gasto, o importó otro plan
        await contestar(consulta, "Ya no encuentro nada parecido en tu plan.", alerta=True)
        return
    await contestar(consulta)
    teclado = teclado_plan(mov_id, opciones, desde if desde < len(opciones) else 0)
    await cambiar_union(context, consulta, mov_id, PREGUNTA_PLAN, teclado)


async def responder_cierre(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Los botones «Ya está completo» y «Faltan compras»."""
    consulta = update.callback_query
    uid = consulta.from_user.id
    try:
        _, mov_id, plan_id, cierre = consulta.data.split(":")
        mov_id, plan_id = leer_id(mov_id), leer_id(plan_id)
        if cierre not in db.CIERRES:
            raise ValueError("no es una de las dos respuestas")
    except ValueError:
        await contestar(consulta)
        return
    try:
        gasto = db.gasto(uid, mov_id) if esta_activa(uid) else None
        planeado = db.cerrar(uid, mov_id, plan_id, cierre) if gasto else None
    except Exception:
        log.exception("No pude guardar si lo planeado %s quedó completo", plan_id)
        await contestar(consulta, "No pude guardarlo. Intenta de nuevo.", alerta=True)
        return
    if planeado is None:
        await contestar(consulta, "Ese gasto ya no está unido con eso.", alerta=True)
        return
    await contestar(consulta)
    respuesta = "completo" if cierre == "completo" else "faltan compras"
    texto, teclado = con_pregunta_pago(f"{linea_union(planeado)}, {respuesta}", gasto, planeado)
    await cambiar_union(context, consulta, mov_id, texto, teclado)


async def unir_gasto(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """/unir 46 12: el gasto 46 es lo que está en el plan con el número 12; /unir 46 0 lo suelta."""
    fila = await cuenta(update, context)
    if not fila:
        return
    uid = fila["telegram_id"]
    try:
        mov_id, plan_id = [leer_id(numero) for numero in context.args]
    except ValueError:  # no son números, o no son dos
        await update.message.reply_text("⚠️ Uso: /unir <ID del gasto> <número del plan>. El ID sale en /gastos y el "
                                        "número, en /plan.\nEjemplo: /unir 46 12\nPara soltarlo: /unir 46 0")
        return
    gasto = db.gasto(uid, mov_id)
    if gasto is None:
        await update.message.reply_text("❌ No encontré un gasto tuyo con ese ID. Usa /gastos para ver los números.")
        return
    icono, planeado = "✅", None
    if context.args[1] == "0":
        db.soltar(uid, mov_id)
        icono = "↩️"
    else:
        planeado = db.unir(uid, mov_id, plan_id)
        if planeado is None:
            await update.message.reply_text("❌ No encontré ese número en tu plan. Usa /plan para verlos.")
            return
    texto, teclado = como_quedo(gasto, planeado, al_registrar=False)
    await update.message.reply_text(f"{icono} {esc(gasto['descripcion'] or 'Gasto')} · {pesos(gasto['monto'])}\n{texto}",
                                    parse_mode=HTML, reply_markup=teclado)


# ============================================================================ ponerse al día con el plan

MAX_GRUPO = 20      # cosas del plan que van en una lista: si hay más, quedan para la siguiente
MAX_NOMBRE = 40     # letras de cada nombre en esas listas
MAX_LISTAS = 200    # listas que se recuerdan; las más viejas se van olvidando
MAX_GASTOS = 5      # gastos que se ofrecen a la vez para escoger
MAX_DATOS = 64      # letras que puede llevar un botón por dentro; es un límite de Telegram
# Las listas que el bot ha mostrado, {clave: lista}, con lo que hace falta para deshacerlas. Están solo en la memoria: si el
# bot se reinicia, sus botones dejan de servir. La clave es al azar, para que uno viejo nunca caiga en una lista nueva.
LISTAS: dict[str, dict] = {}
# Los números del plan que cada persona quitó de una lista: no se le vuelven a proponer en grupo
QUITADAS: dict[int, set[int]] = {}
# Los gastos que cada persona va marcando en «Ya lo pagué», {(persona, número del plan): {IDs}}
ESCOGIDOS: dict[tuple[int, int], set[int]] = {}
# La última pregunta que se le mandó a cada persona, para no mandarla dos veces seguidas
ULTIMA: dict[int, str] = {}
YA_NO_SE_DESHACE = "⚠️ Ese «Deshacer» ya no sirve, porque el bot se reinició. No cambié nada.\n"
COMO_CORREGIR = {  # el «Deshacer» de las parejas y el de las semanas
    "deshacer": ("Para corregir algo de esta lista usa sus números: <code>/unir 46 12</code> une el gasto con ID 46 con el "
                 "12 de tu plan, y <code>/unir 46 0</code> lo suelta."),
    "reabrir": "Para volver a abrir una de estas semanas usa su número y su fecha: <code>/mover 2 14/12</code>",
}
YA_NO_ESTA = "Eso ya no está en tu plan."


def boton_seguir(texto: str = "Seguir") -> InlineKeyboardButton:
    return InlineKeyboardButton(texto, callback_data="aldia")


def enumerar(gastos: list[dict]) -> str:
    """Sus ID, de menor a mayor: '32, 33 y 34'. Si pasan de 30, los primeros y cuántos faltan."""
    ids = [str(numero) for numero in sorted(gasto["id"] for gasto in gastos)]
    if len(ids) > 30:
        ids[29:] = [f"{len(ids) - 29} más"]
    return con_y(ids)


def nombre_gasto(gasto: dict) -> str:
    """'«Droguería» (ID 42)'. /corregir también la usa con los ingresos."""
    return f"«{esc(acortar(gasto['descripcion'] or gasto['tipo'].capitalize(), MAX_NOMBRE))}» (ID {gasto['id']})"


def nombre_planeado(planeado: dict) -> str:
    """'15 · Droguería · 28 dic'. El número es el de /plan: con él se puede corregir, aunque el bot se haya reiniciado."""
    concepto, cuando = concepto_y_cuando(planeado)
    return f"{planeado['id']} · {esc(acortar(concepto, MAX_NOMBRE))} · {cuando}"


def linea_pareja(planeado: dict, gastos: list[dict]) -> str:
    """'15 · Droguería · 28 dic: «Droguería» (ID 42) · $55.000 de $60.000' o, si no hay gastos,
    '2 · Transporte · sem. 14 dic · $45.000'."""
    if not gastos:
        return f"{nombre_planeado(planeado)} · {pesos(planeado['presupuesto'])}"
    compras = f"{len(gastos)} compras (ID {enumerar(gastos)})"
    if len(gastos) == 1:
        compras = nombre_gasto(gastos[0])
    van, antes = planeado["van"] + sum(gasto["monto"] for gasto in gastos), ""
    if planeado["compras"]:
        antes = "con las de antes, "
    return f"{nombre_planeado(planeado)}: {compras} · {antes}{pesos(van)} de {pesos(planeado['presupuesto'])}"


def nueva_lista(uid: int, parejas: list[tuple[dict, list[dict]]]) -> str:
    """Recuerda una lista antes de mostrarla, y devuelve la clave que va en sus botones. Las semanas sin compras son parejas
    sin gastos."""
    clave = secrets.token_hex(4)
    LISTAS[clave] = {"uid": uid, "parejas": parejas, "semanas": not parejas[0][1], "estado": "abierta", "quitando": False,
                     "quitadas": set()}
    while len(LISTAS) > MAX_LISTAS:
        del LISTAS[next(iter(LISTAS))]
    return clave


def mostrar_lista(clave: str) -> tuple[str, InlineKeyboardMarkup | None]:
    """El mensaje de una lista, según en qué vaya."""
    estado = LISTAS[clave]["estado"]
    if estado == "abierta":
        return lista_abierta(clave)
    if estado == "hecha":
        return lista_hecha(clave)
    if estado == "deshecha":
        return lista_deshecha(clave)
    return "👌 No cambié nada. Cuando quieras seguir, está en /plan.", None


def lista_abierta(clave: str) -> tuple[str, InlineKeyboardMarkup]:
    """Las parejas seguras, o las semanas sin compras. Con «Quitar alguna» sale un botón por cada una, para dejarla por
    fuera o volverla a poner."""
    lista = LISTAS[clave]
    total = len(lista["parejas"])
    van = total - len(lista["quitadas"])
    if lista["semanas"]:
        lineas = ["📅 Estas semanas pasaron sin compras:"]
        hacer = "No gasté en la otra" if van == 1 else f"No gasté en las otras {van}" if van else "No cerrar ninguna"
        if van == total:
            hacer = "No gasté en ninguna"
    else:
        lineas = [f"🔗 Encontré pareja para {cuantos(total, 'cosa', 'cosas')} de tu plan:"]
        hacer = "Unirla" if van == 1 else f"Unir las {van}" if van else "No unir ninguna"
    for planeado, gastos in lista["parejas"]:
        linea = linea_pareja(planeado, gastos)
        lineas.append(f"<s>{linea}</s>" if planeado["id"] in lista["quitadas"] else linea)
    unir = InlineKeyboardButton(hacer, callback_data=f"grupo:unir:{clave}")
    ahora_no = InlineKeyboardButton("Ahora no", callback_data=f"grupo:no:{clave}")
    if not lista["quitando"]:
        quitar = InlineKeyboardButton("Quitar alguna", callback_data=f"grupo:quitar:{clave}")
        return "\n".join(lineas), InlineKeyboardMarkup([[unir], [quitar, ahora_no]])
    lineas += ["", "Toca las que quieras quitar. Después te las pregunto de a una."]
    filas = []
    for planeado, _ in lista["parejas"]:
        concepto, cuando = concepto_y_cuando(planeado)
        marca = "▫️" if planeado["id"] in lista["quitadas"] else "✅"
        filas.append([InlineKeyboardButton(texto_boton(f"{marca} {planeado['id']} · ", concepto, f" · {cuando}"),
                                           callback_data=f"grupo:quitar:{clave}:{planeado['id']}")])
    return "\n".join(lineas), InlineKeyboardMarkup([*filas, [unir, ahora_no]])


def quedan_por_revisar(uid: int) -> int | None:
    """Cuántas cosas del plan ya pasaron y siguen pendientes. Si no se puede saber es None, y no un error: se usa después de
    guardar, y parecería que no se guardó."""
    try:
        return sum(planeado["sin_revisar"] for planeado in db.plan(uid))
    except Exception:
        log.exception("No pude contar lo que falta por revisar de %s", uid)
        return None


def lista_hecha(clave: str) -> tuple[str, InlineKeyboardMarkup | None]:
    """Qué quedó unido, o cuáles semanas quedaron cerradas, y cuánto falta por revisar."""
    lista = LISTAS[clave]
    hechas = [linea_pareja(*pareja) for pareja in lista["parejas"] if pareja[0]["id"] in lista["cambio"]]
    cambiaron, quedan = len(lista["parejas"]) - len(lista["quitadas"]) - len(hechas), quedan_por_revisar(lista["uid"])
    if lista["semanas"]:
        texto = f"👌 Cerré {cuantos(len(hechas), 'semana', 'semanas')} sin compras." if hechas else "📅 No cerré ninguna."
    else:
        texto = f"✅ Uní {cuantos(len(hechas), 'cosa', 'cosas')} de tu plan." if hechas else "🔗 No uní ninguna."
    if quedan is not None:
        faltan = f"{'Queda' if quedan == 1 else 'Quedan'} {quedan} por revisar." if quedan else "No queda nada por revisar."
        texto += f" {faltan}"
    if cambiaron:
        texto += f"\n⚠️ No toqué {cambiaron}, porque {'cambió' if cambiaron == 1 else 'cambiaron'} mientras decidías."
    botones = [] if quedan == 0 else [boton_seguir()]
    if hechas:
        texto += "\n\n" + "\n".join(hechas)
        deshacer = "reabrir" if lista["semanas"] else "deshacer"  # si el bot se reinicia, así se sabe qué lista era
        botones.append(InlineKeyboardButton("↩️ Deshacer", callback_data=f"grupo:{deshacer}:{clave}"))
    return texto, InlineKeyboardMarkup([botones]) if botones else None


def lista_deshecha(clave: str) -> tuple[str, InlineKeyboardMarkup]:
    """Cuántas cosas volvieron a quedar como estaban."""
    hechas, volvieron = len(LISTAS[clave]["cambio"]), len(LISTAS[clave]["volvieron"])
    texto = f"↩️ Listo: {cuantos(volvieron, 'cosa quedó', 'cosas quedaron')} como antes."
    if volvieron < hechas:
        texto = f"↩️ Deshice {volvieron} de {hechas}. Lo demás ya lo habías cambiado, y no lo toqué."
    return texto, InlineKeyboardMarkup([[boton_seguir("🔗 Ponerse al día")]])


def siguiente_paso(uid: int, despues_de: dict | None = None) -> tuple[str, InlineKeyboardMarkup | None]:
    """Lo que sigue para ponerse al día: las parejas seguras, en una lista; después las semanas sin compras, en otra; y lo
    demás de a uno, por fecha. Con 'despues_de' va directo a la pregunta que sigue de esa. Cuando no hay más, vuelve a mirar
    si hay parejas seguras: un gasto que parecía de algo que ya cerró puede ser de su semana."""
    plan, quitadas = db.plan(uid), QUITADAS.get(uid, set())
    seguras, dudosas = parecidos.emparejar(plan, db.gastos_sueltos(uid), str(hoy()))
    faltan = [planeado for planeado in plan if planeado["sin_revisar"]]
    siguen = [planeado for planeado in faltan
              if despues_de is None or (planeado["fecha"], planeado["id"]) > (despues_de["fecha"], despues_de["id"])]
    if despues_de is None or not siguen:
        parejas = [(planeado, seguras[planeado["id"]]) for planeado in plan
                   if planeado["id"] in seguras and planeado["id"] not in quitadas]
        semanas = [(planeado, []) for planeado in siguen
                   if planeado["semanal"] and planeado["id"] not in {*seguras, *dudosas, *quitadas}]
        lista = parejas or (semanas if len(semanas) > 1 else [])
        del lista[MAX_GRUPO:]
        while len("\n".join(linea_pareja(*pareja) for pareja in lista)) > MAX_MENSAJE - 800:  # las que no quepan, después
            lista.pop()
        if lista:
            return mostrar_lista(nueva_lista(uid, lista))
    if siguen:
        return pregunta_del_plan(siguen[0], seguras, dudosas)
    if faltan:
        quedan = "Queda 1" if len(faltan) == 1 else f"Quedan {len(faltan)}"
        return (f"🔗 Eso era todo por ahora. {quedan} para después.",
                InlineKeyboardMarkup([[boton_seguir("Empezar otra vez")]]))
    return "✅ Ya estás al día con tu plan.", InlineKeyboardMarkup(
        [[InlineKeyboardButton("📋 Ver mi plan", callback_data=f"verplan:{db.mes_de(hoy())}")]])


async def mandar_paso(context, uid: int, paso: tuple[str, InlineKeyboardMarkup | None]) -> None:
    """Manda una lista o una pregunta en un mensaje nuevo."""
    ULTIMA[uid] = paso[0]
    await enviar(context, uid, paso[0], reply_markup=paso[1])


async def responder_al_dia(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """«Ponerse al día», debajo de /plan, y «Seguir»: lo que sigue sale en un mensaje nuevo."""
    consulta = update.callback_query
    uid = consulta.from_user.id
    try:
        paso = siguiente_paso(uid) if esta_activa(uid) else None
    except Exception:
        log.exception("No pude buscar lo que falta por revisar de %s", uid)
        await contestar(consulta, "No pude mirar tu plan. Intenta de nuevo.", alerta=True)
        return
    await contestar(consulta)
    if paso:
        await mandar_paso(context, uid, paso)


async def responder_grupo(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Los botones de una lista: unirlas (o cerrarlas, si son semanas), quitar alguna, ahora no y deshacer. Si eso ya se
    hizo, como con un doble toque, no cambia nada y muestra cómo quedó."""
    consulta = update.callback_query
    uid = consulta.from_user.id
    _, accion, clave, numero = (consulta.data.split(":") + ["", ""])[:4]
    lista = LISTAS.get(clave)
    try:
        if not esta_activa(uid):
            await contestar(consulta)
            return
        if lista is None or lista["uid"] != uid:
            await contestar_lista_vieja(context, consulta, accion)
            return
        if accion == "unir" and lista["estado"] == "abierta":
            quedan = [pareja for pareja in lista["parejas"] if pareja[0]["id"] not in lista["quitadas"]]
            if lista["semanas"]:
                lista["cambio"] = db.corregir(uid, [semana for semana, _ in quedan], cierre="descartado", va_con=None)
            else:
                lista["cambio"] = db.unir_grupo(uid, quedan)
            lista["estado"] = "hecha"
            QUITADAS.setdefault(uid, set()).update(lista["quitadas"])
        elif accion in COMO_CORREGIR and lista["estado"] == "hecha":
            lista["volvieron"] = db.deshacer(uid, lista["cambio"])
            lista["estado"] = "deshecha"
    except Exception:
        log.exception("No pude cambiar las uniones de %s", uid)
        await contestar(consulta, "No pude hacerlo. Intenta de nuevo.", alerta=True)
        return
    if lista["estado"] == "abierta" and accion == "quitar":
        lista["quitando"] = True
        # Con ^ la que no estaba quitada se quita, y la que sí, vuelve
        lista["quitadas"] ^= {planeado["id"] for planeado, _ in lista["parejas"] if str(planeado["id"]) == numero}
    elif lista["estado"] == "abierta" and accion == "no":
        lista["estado"] = "cerrada"
    await contestar(consulta)
    await cambiar_mensaje(context, consulta, *mostrar_lista(clave))


async def contestar_lista_vieja(context, consulta, accion: str) -> None:
    """El botón de una lista de antes de que el bot se reiniciara. Ya no se sabe qué tenía: no cambia nada y dice qué
    hacer."""
    if accion not in COMO_CORREGIR:
        await contestar(consulta, "Esa lista ya no sirve. Toca «Ponerse al día» en /plan y te muestro otra.", alerta=True)
        return
    await contestar(consulta)
    texto = getattr(consulta.message, "text_html", None) or ""  # la lista queda a la vista, para copiar sus números
    await cambiar_mensaje(context, consulta, f"{texto}\n\n{YA_NO_SE_DESHACE}{COMO_CORREGIR[accion]}".strip(),
                          InlineKeyboardMarkup([[boton_seguir()]]))


# ============================================================================ lo que falta del plan, de a uno

def pregunta_del_plan(planeado: dict, seguras: dict, dudosas: dict) -> tuple[str, InlineKeyboardMarkup]:
    """Algo del plan que ya pasó, por qué no se unió en el grupo y qué se puede hacer. 'seguras' y 'dudosas' son lo que
    devuelve parecidos.emparejar()."""
    def boton(texto: str, datos: str) -> InlineKeyboardButton:
        return InlineKeyboardButton(texto, callback_data=f"{datos}:{planeado['id']}")
    moverlo, despues = boton("Moverlo", "ver:fechas"), boton("Después", "ver:siguiente")
    gastos, otras = dudosas.get(planeado["id"]) or (seguras.get(planeado["id"], []), [])
    if planeado["compras"]:  # ya le unió algo, y contestó «Faltan compras»
        texto = f"❓ {nombre_planeado(planeado)}\nVan {pesos(planeado['van'])} de {pesos(planeado['presupuesto'])}."
        return (f"{texto}\n{que_se_parece(planeado, gastos, otras)}" if gastos else texto,
                InlineKeyboardMarkup([[boton("Ya está completo", "rev:completo"), boton("Unir otro gasto", "ver:gastos")],
                                      [moverlo, despues]]))
    return (f"❓ {linea_pareja(planeado, [])}\n{que_se_parece(planeado, gastos, otras)}",
            InlineKeyboardMarkup([[boton("Ya lo pagué", "ver:gastos"), moverlo], [boton("No lo haré", "rev:no"), despues]]))


def que_se_parece(planeado: dict, gastos: list[dict], otras: list[dict]) -> str:
    """El renglón que explica la duda. 'otras' son las cosas del plan a las que ese gasto se parece igual."""
    if not gastos:
        return "No encontré un gasto parecido."
    if len(gastos) > 1:
        return f"Se parecen {len(gastos)} gastos: ID {enumerar(gastos)}."
    texto, monto = f"Se parece {nombre_gasto(gastos[0])}", gastos[0]["monto"]
    if otras:
        return f"{texto}, pero también puede ser {' o '.join(nombre_planeado(otra) for otra in otras[:3])}."
    if monto < planeado["presupuesto"] / 2 and not planeado["compras"]:  # si faltan compras, una pequeña es normal
        return f"{texto}, pero costó {pesos(monto)}: menos de la mitad."
    if monto > 2 * planeado["presupuesto"]:
        return f"{texto}, pero costó {pesos(monto)}: más del doble."
    # Era pareja segura, y la persona la quitó del grupo. O cabía en algo semanal, pero se parece más a esto
    return f"{texto}, que costó {pesos(monto)}."


def del_plan(uid: int, plan_id: int) -> dict | None:
    """Algo del plan de esa persona; None si ya no está o si le quitaron el acceso."""
    return next((planeado for planeado in db.plan(uid) if planeado["id"] == plan_id), None) if esta_activa(uid) else None


# ---- Lo que muestran los botones «ver:…», que no guardan nada

def ver_pregunta(uid: int, planeado: dict) -> tuple[str, InlineKeyboardMarkup]:
    """La pregunta completa, con lo que se le parece en este momento."""
    return pregunta_del_plan(planeado, *parecidos.emparejar(db.plan(uid), db.gastos_sueltos(uid), str(hoy())))


def ver_fechas(uid: int, planeado: dict) -> tuple[str, InlineKeyboardMarkup]:
    """«Moverlo»: en una semana, en dos o en un mes. Para otra fecha está /mover."""
    fechas = [hoy() + datetime.timedelta(days=7), hoy() + datetime.timedelta(days=14), un_mes_despues(hoy())]
    otra = hoy() + datetime.timedelta(days=21)
    botones = [InlineKeyboardButton(dia_corto(str(fecha)), callback_data=f"rev:fecha:{planeado['id']}:{fecha}")
               for fecha in fechas]
    volver = InlineKeyboardButton("Volver", callback_data=f"ver:pregunta:{planeado['id']}")
    return (f"📅 {linea_pareja(planeado, [])}\n¿Para cuándo lo pasas? Otra fecha se escribe así: "
            f"<code>/mover {planeado['id']} {otra.day}/{otra.month}</code>", InlineKeyboardMarkup([botones, [volver]]))


def boton_gasto(gasto: dict, datos: str, marca: str = "") -> InlineKeyboardButton:
    """«✅ Droguería · 27 dic · $22.000»"""
    despues = f" · {dia_corto(gasto['fecha'][:10])} · {pesos(gasto['monto'])}"
    texto = texto_boton(marca, gasto["descripcion"] or "Gasto", despues)
    return InlineKeyboardButton(texto, callback_data=f"{datos}:{gasto['id']}")


def ver_gastos_sueltos(uid: int, planeado: dict, desde: int | None = None) -> tuple[str, InlineKeyboardMarkup]:
    """«Ya lo pagué»: los gastos sin unir, para marcar uno o varios. Primero van los más parecidos. Los que ya marcó en otra
    página salen arriba, para que siempre vea cuáles van."""
    plan_id = planeado["id"]
    if desde is None:  # acaba de tocar «Ya lo pagué»: empieza sin ninguno
        ESCOGIDOS[uid, plan_id] = set()
    gastos = parecidos.ordenar(planeado, db.gastos_sueltos(uid))
    escogidos = [gasto for gasto in gastos if gasto["id"] in ESCOGIDOS.get((uid, plan_id), ())]
    ESCOGIDOS[uid, plan_id] = {gasto["id"] for gasto in escogidos}  # sin los que ya borró o unió con otra cosa
    desde = desde if desde and desde < len(gastos) else 0
    pagina = gastos[desde:desde + MAX_GASTOS]
    texto = f"❓ {linea_pareja(planeado, [])}\n" + (
        "¿Con qué lo pagaste? Puedes escoger varios." if gastos else "No tienes gastos sin unir desde que empezó tu plan.")
    filas = [[boton_gasto(gasto, f"ver:marcar:{plan_id}:{desde}", "✅ " if gasto in escogidos else "▫️ ")]
             for gasto in [*(gasto for gasto in escogidos if gasto not in pagina), *pagina]]
    abajo = []
    if escogidos:
        van = planeado["van"] + sum(gasto["monto"] for gasto in escogidos)
        texto += f"\nVan {pesos(van)} de {pesos(planeado['presupuesto'])}."
        # El botón lleva por dentro cuáles son: une justo lo que muestra este mensaje, aunque haya otro o el bot se reinicie
        ids = juntar_ids([gasto["id"] for gasto in escogidos])
        abajo.append(InlineKeyboardButton("Unirlo" if len(escogidos) == 1 else f"Unir los {len(escogidos)}",
                                          callback_data=f"rev:unir:{plan_id}:{ids}"))
    if len(gastos) > MAX_GASTOS:
        siguiente = desde + MAX_GASTOS if desde + MAX_GASTOS < len(gastos) else 0  # de los últimos vuelve a los primeros
        abajo.append(InlineKeyboardButton("Ver otros", callback_data=f"ver:gastos:{plan_id}:{siguiente}"))
    otros = [InlineKeyboardButton("No está registrado", callback_data=f"ver:escribir:{plan_id}")]
    if not planeado["compras"]:
        otros.insert(0, InlineKeyboardButton("Iba en otra compra", callback_data=f"ver:unidas:{plan_id}"))
    volver = InlineKeyboardButton("Volver", callback_data=f"ver:pregunta:{plan_id}")
    return texto, InlineKeyboardMarkup([fila for fila in (*filas, abajo, otros, [volver]) if fila])


def marcar(uid: int, planeado: dict, mov_id: int) -> str | None:
    """Marca un gasto en «Ya lo pagué» o, si ya estaba marcado, lo desmarca. Devuelve un aviso si ya no cabe otro: el
    «Deshacer» de después lleva todos sus ID, y en un botón no caben tantos."""
    escogidos = ESCOGIDOS.get((uid, planeado["id"]), set()) ^ {mov_id}
    quedaria, estaba = {"cierre": "completo", "va_con": None}, {campo: planeado[campo] for campo in ("cierre", "va_con")}
    if len(boton_deshacer(planeado["id"], (list(escogidos), quedaria, estaba)).callback_data) > MAX_DATOS:
        return ("No me caben más de una vez. Primero une estos. Los demás los unes después con /unir, o aquí mismo si "
                "contestas «Faltan compras».")
    ESCOGIDOS[uid, planeado["id"]] = escogidos
    return None


def ver_compras_unidas(uid: int, planeado: dict, desde: int = 0) -> tuple[str, InlineKeyboardMarkup]:
    """«Iba en otra compra»: las que ya unió con otras cosas del plan, para decir en cuál iba esta."""
    compras = parecidos.ordenar(planeado, db.compras_unidas(uid))
    desde = desde if desde < len(compras) else 0
    filas = [[boton_gasto(compra, f"rev:iba:{planeado['id']}")] for compra in compras[desde:desde + MAX_GASTOS]]
    abajo = [InlineKeyboardButton("Volver", callback_data=f"ver:gastos:{planeado['id']}:0")]
    if len(compras) > MAX_GASTOS:
        siguiente = desde + MAX_GASTOS if desde + MAX_GASTOS < len(compras) else 0
        abajo.insert(0, InlineKeyboardButton("Ver otras", callback_data=f"ver:unidas:{planeado['id']}:{siguiente}"))
    return (f"❓ {linea_pareja(planeado, [])}\n" + ("¿En cuál compra iba?" if compras else
            "Todavía no hay ninguna compra unida con tu plan. Primero une esa compra con la otra cosa que pagaste ahí."),
            InlineKeyboardMarkup([*filas, abajo]))


def ver_como_escribirlo(uid: int, planeado: dict) -> tuple[str, InlineKeyboardMarkup]:
    """«No está registrado»: el mensaje que hay que mandar, con la fecha para que no quede con la de hoy."""
    concepto, fecha = concepto_y_cuando(planeado)[0], datetime.date.fromisoformat(planeado["fecha"])
    miles, sobra = divmod(planeado["presupuesto"], 1000)
    monto = f"{miles:.0f} mil" if miles < 1000 and not sobra else pesos(planeado["presupuesto"])
    nombre = re.sub(r"\W*\d+$", "", concepto) or concepto  # «Regalo sobrino 1 50 mil» se podría leer como 150 mil
    return (f"✍️ {linea_pareja(planeado, [])}\nEscríbelo con su fecha y lo que costó:\n"
            f"<code>{esc(nombre)} {monto} el {fecha.day} de {MESES[fecha.month]}</code>\n"
            f"Cuando te pregunte si es de tu plan, toca {esc(concepto)}.\n"
            f"Si ya sale en /gastos, no lo repitas: únelo con <code>/unir ID {planeado['id']}</code>",
            InlineKeyboardMarkup([[InlineKeyboardButton("Volver", callback_data=f"ver:gastos:{planeado['id']}:0"),
                                   InlineKeyboardButton("Seguir", callback_data=f"ver:siguiente:{planeado['id']}")]]))


PANTALLAS = {"pregunta": ver_pregunta, "siguiente": siguiente_paso, "fechas": ver_fechas, "gastos": ver_gastos_sueltos,
             "marcar": ver_gastos_sueltos, "unidas": ver_compras_unidas, "escribir": ver_como_escribirlo}


async def responder_ver(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Los botones de una pregunta que solo cambian lo que se ve: ver:<pantalla>:<número del plan>[:<más datos>]."""
    consulta = update.callback_query
    uid = consulta.from_user.id
    try:
        _, cual, plan_id, *datos = consulta.data.split(":")
        plan_id, datos, pantalla = leer_id(plan_id), [leer_id(dato) for dato in datos], PANTALLAS[cual]
    except (ValueError, KeyError):
        await contestar(consulta)
        return
    aviso = None
    try:
        planeado = del_plan(uid, plan_id)
        if planeado is None:
            await contestar(consulta, YA_NO_ESTA, alerta=True)
            return
        if planeado["hecho"] and cual != "siguiente":  # contestó en otro mensaje, o fue un doble toque
            await contestar(consulta, "Eso ya quedó hecho.")
            return
        if cual == "marcar":
            aviso = marcar(uid, planeado, datos.pop())
        texto, teclado = pantalla(uid, planeado, *datos)
    except Exception:
        log.exception("No pude mostrar lo que falta por revisar de %s", uid)
        await contestar(consulta, "No pude mirar tu plan. Intenta de nuevo.", alerta=True)
        return
    if cual == "siguiente":
        ULTIMA[uid] = texto
    await contestar(consulta, aviso, alerta=bool(aviso))
    await cambiar_mensaje(context, consulta, texto, teclado)


# ---- Los botones «rev:…» contestan la pregunta. Cada función guarda y devuelve el texto de la respuesta, lo que cambió
# (vacío si ya no se podía) y los botones de lo que falte por contestar. None es que ya estaba así, como con un doble toque

def no_lo_hare(uid: int, planeado: dict) -> tuple[str, dict, list]:
    """Cuenta como gastado $0: lo que pensaba gastar es ahorro."""
    cambio = {} if planeado["compras"] else db.corregir(uid, [planeado], cierre="descartado", va_con=None)
    return f"👌 {nombre_planeado(planeado)}: no lo harás. Ahorras {pesos(planeado['presupuesto'])}.", cambio, []


def ya_esta_completo(uid: int, planeado: dict) -> tuple[str, dict, list]:
    """Lo que tenía compras y decía «Faltan compras»."""
    cambio = db.corregir(uid, [planeado], cierre="completo", va_con=None) if planeado["compras"] else {}
    van = f"{pesos(planeado['van'])} de {pesos(planeado['presupuesto'])}"
    return f"✅ {nombre_planeado(planeado)}: {van}\nYa está completo.", cambio, []


def mover_a(uid: int, planeado: dict, fecha: str) -> tuple[str, dict, list] | None:
    """Pasa algo del plan para otra fecha. Lo que había cerrado sin compras vuelve a quedar pendiente."""
    fecha = str(datetime.date.fromisoformat(fecha))
    if planeado["fecha"] == fecha and not planeado["hecho"]:
        return None
    # «abierto» se borra con la primera compra: así, si después la une, el «Deshacer» de este mensaje ya no cambia nada
    cierre = "abierto" if planeado["hecho"] else planeado["cierre"]
    cambio = db.corregir(uid, [planeado], cierre=cierre, va_con=None, fecha_bot=fecha)
    texto = f"📅 {nombre_planeado({**planeado, 'fecha': fecha})}"
    if planeado["fecha"] != fecha:
        texto += f"\nAntes era para el {dia_corto(planeado['fecha'])}."
    return texto + ("\nVuelve a estar pendiente." if planeado["hecho"] else ""), cambio, []


def iba_en_otra(uid: int, planeado: dict, mov_id: str) -> tuple[str, dict, list]:
    """Una sola compra pagó dos cosas del plan: la segunda queda hecha con $0, para que la suma de las dos dé bien."""
    plan, compra = db.plan(uid), db.gasto(uid, leer_id(mov_id))
    otra = next((p for p in plan if compra and p["id"] == compra["plan_id"] and p["cerrado_por"] == "compra"), None)
    if otra is None or planeado["compras"]:
        return "", {}, []
    cambio = db.corregir(uid, [planeado], cierre=None, va_con=otra["id"])
    juntas = [otra, planeado, *(p for p in plan if p["va_con"] == otra["id"])]
    cuantas = "Las dos cosas" if len(juntas) == 2 else f"Las {len(juntas)} cosas"
    return (f"✅ {nombre_planeado(planeado)} iba en {nombre_gasto(compra)}.\n"
            f"{cuantas}: {pesos(otra['van'])} de {pesos(sum(p['presupuesto'] for p in juntas))}", cambio, [])


def unir_escogidos(uid: int, planeado: dict, ids: str) -> tuple[str, dict, list] | None:
    """Une los gastos que marcó en «Ya lo pagué». Si costaron menos de lo planeado, falta saber si ya está completo."""
    plan_id, gastos = planeado["id"], [db.gasto(uid, mov_id) for mov_id in separar_ids(ids)]
    if all(gasto and gasto["plan_id"] == plan_id for gasto in gastos):  # ya los unió: es un doble toque
        return None
    if not all(gasto and gasto["plan_id"] is None and not gasto["fuera_plan"] for gasto in gastos):  # alguno cambió
        return "", {}, []
    cambio = db.unir_grupo(uid, [(planeado, gastos)], completas=False)
    linea, van = linea_pareja(planeado, gastos), planeado["van"] + sum(gasto["monto"] for gasto in gastos)
    if not cambio or planeado["semanal"] or van > planeado["presupuesto"] - 1:
        return f"✅ {linea}", cambio, []
    datos = datos_cambio(plan_id, cambio[plan_id])
    return f"🔗 {linea}\n¿Ya está completo?", cambio, [InlineKeyboardButton("Ya está completo", callback_data=f"com:{datos}"),
                                                       InlineKeyboardButton("Faltan compras", callback_data=f"fal:{datos}")]


RESPUESTAS = {"no": no_lo_hare, "completo": ya_esta_completo, "fecha": mover_a, "iba": iba_en_otra, "unir": unir_escogidos}


async def responder_revision(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Los botones que contestan una pregunta: rev:<respuesta>:<número del plan>[:<más datos>]. La respuesta queda en ese
    mensaje, con «Deshacer», y la pregunta que sigue sale en otro."""
    consulta = update.callback_query
    uid = consulta.from_user.id
    try:
        _, cual, plan_id, *datos = consulta.data.split(":")
        plan_id, contesta = leer_id(plan_id), RESPUESTAS[cual]
    except (ValueError, KeyError):
        await contestar(consulta)
        return
    try:
        planeado = del_plan(uid, plan_id)
        if planeado is None:
            await contestar(consulta, YA_NO_ESTA, alerta=True)
            return
        respuesta = None if planeado["hecho"] else contesta(uid, planeado, *datos)
        otra_vez = ver_pregunta(uid, planeado) if respuesta and not respuesta[1] else None
    except Exception:
        log.exception("No pude guardar lo que contestó %s de su plan", uid)
        await contestar(consulta, "No pude guardarlo. Intenta de nuevo.", alerta=True)
        return
    if respuesta is None:
        await contestar(consulta, "Eso ya quedó guardado.")
        return
    if otra_vez:
        await contestar(consulta, "Algo cambió mientras decidías, y no guardé nada. Contesta otra vez.", alerta=True)
        await cambiar_mensaje(context, consulta, *otra_vez)
        return
    await contestar(consulta)
    texto, cambio, botones = respuesta
    teclado = [fila for fila in (botones, [boton_deshacer(plan_id, cambio[plan_id])]) if fila]
    await cambiar_mensaje(context, consulta, texto, InlineKeyboardMarkup(teclado))
    if not botones:
        await mandar_siguiente(context, uid, planeado)


async def mandar_siguiente(context, uid: int, planeado: dict) -> None:
    """La pregunta que sigue después de contestar esa. Nunca lanza error: la respuesta ya quedó guardada."""
    try:
        paso = siguiente_paso(uid, planeado)
    except Exception:
        log.exception("No pude buscar la pregunta que sigue de %s", uid)
        return
    if paso[0] != ULTIMA.get(uid):  # si deshizo una y la contestó otra vez, la que sigue ya está en el chat
        await mandar_paso(context, uid, paso)


async def responder_completo(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """«Ya está completo» y «Faltan compras», después de unir unos gastos que costaron menos de lo planeado."""
    consulta = update.callback_query
    uid = consulta.from_user.id
    cual, _, datos = consulta.data.partition(":")
    cierre = "completo" if cual == "com" else "abierto"
    try:
        plan_id, (ids, quedo, estaba) = leer_cambio(datos)
    except (ValueError, KeyError):
        await contestar(consulta)
        return
    try:
        planeado = del_plan(uid, plan_id)
        gastos = [gasto for gasto in (db.gasto(uid, mov_id) for mov_id in ids) if gasto and gasto["plan_id"] == plan_id]
        cerrado = db.cerrar(uid, gastos[0]["id"], plan_id, cierre) if planeado and gastos else None
    except Exception:
        log.exception("No pude guardar si lo planeado %s quedó completo", plan_id)
        await contestar(consulta, "No pude guardarlo. Intenta de nuevo.", alerta=True)
        return
    if cerrado is None:
        await contestar(consulta, "Esos gastos ya no están unidos con eso.", alerta=True)
        return
    await contestar(consulta)
    # linea_pareja() suma esos gastos a los que ya había: por eso aquí se quitan
    antes = {"van": planeado["van"] - sum(gasto["monto"] for gasto in gastos), "compras": planeado["compras"] - len(gastos)}
    linea = linea_pareja({**planeado, **antes}, gastos)
    texto = f"✅ {linea}\nYa está completo." if cierre == "completo" else f"🔗 {linea}\nFaltan compras."
    cambio = ([gasto["id"] for gasto in gastos], {**quedo, "cierre": cierre}, estaba)
    await cambiar_mensaje(context, consulta, texto, InlineKeyboardMarkup([[boton_deshacer(plan_id, cambio)]]))
    await mandar_siguiente(context, uid, planeado)


# ---- «Deshacer» una respuesta. El botón lleva por dentro lo que cambió: por eso sirve aunque el bot se reinicie

CIERRE_DE = {"": None, "a": "abierto", "c": "completo", "d": "descartado"}


def juntar_ids(ids: list[int]) -> str:
    """'42.3.75' son el 42, el 45 y el 120: de cada uno va lo que le suma al anterior, para que en un botón quepan más."""
    return ".".join(str(este - anterior) for anterior, este in itertools.pairwise([0, *sorted(ids)]))


def separar_ids(texto: str) -> list[int]:
    """Lo contrario de juntar_ids()."""
    return list(itertools.accumulate(leer_id(salto) for salto in texto.split("."))) if texto else []


def datos_cambio(plan_id: int, cambio: tuple[list[int], dict, dict]) -> str:
    """Un cambio de db.corregir() o de db.unir_grupo(), escrito en pocas letras. '15:42.3:c,:,8' es el 15 del plan, los
    gastos 42 y 45 y, de cada columna, cómo quedó y cómo estaba."""
    gastos, quedo, estaba = cambio
    columnas = [",".join((como["cierre"] or "")[:1] for como in (quedo, estaba))]  # de cómo se cerró basta la inicial
    columnas += [f"{quedo[campo] or ''},{estaba[campo] or ''}" for campo in ("va_con", "fecha_bot") if campo in quedo]
    return ":".join([str(plan_id), juntar_ids(gastos), *columnas])


def leer_cambio(datos: str) -> tuple[int, tuple[list[int], dict, dict]]:
    """Lo contrario de datos_cambio()."""
    plan_id, gastos, cierre, va_con, *fecha = datos.split(":")
    quedo, estaba = ({"cierre": CIERRE_DE[letra], "va_con": leer_id(numero) if numero else None}
                     for letra, numero in zip(cierre.split(","), va_con.split(","), strict=True))
    if fecha:
        quedo["fecha_bot"], estaba["fecha_bot"] = (str(datetime.date.fromisoformat(dia)) if dia else None
                                                   for dia in fecha[0].split(","))
    return leer_id(plan_id), (separar_ids(gastos), quedo, estaba)


def boton_deshacer(plan_id: int, cambio: tuple[list[int], dict, dict]) -> InlineKeyboardButton:
    return InlineKeyboardButton("↩️ Deshacer", callback_data=f"des:{datos_cambio(plan_id, cambio)}")


async def responder_deshacer(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """«Deshacer», debajo de una respuesta: deja todo como estaba y vuelve a preguntar."""
    consulta = update.callback_query
    uid = consulta.from_user.id
    try:
        plan_id, cambio = leer_cambio(consulta.data.partition(":")[2])
    except (ValueError, KeyError):
        await contestar(consulta)
        return
    try:
        volvio = db.deshacer(uid, {plan_id: cambio}) if esta_activa(uid) else None
    except Exception:
        log.exception("No pude deshacer lo que contestó %s de su plan", uid)
        await contestar(consulta, "No pude deshacerlo. Intenta de nuevo.", alerta=True)
        return
    if not volvio:
        await contestar(consulta, "No cambié nada: eso ya no está como lo dejaste aquí. Para corregirlo usa /unir o /mover.",
                        alerta=True)
        return
    await contestar(consulta)
    await cambiar_mensaje(context, consulta, *volver_a_preguntar(uid, plan_id))


def volver_a_preguntar(uid: int, plan_id: int) -> tuple[str, InlineKeyboardMarkup | None]:
    """Lo que se muestra después de deshacer. Nunca lanza error: ya se deshizo, y parecería que no."""
    try:
        planeado = del_plan(uid, plan_id)
        if planeado["sin_revisar"]:
            return ver_pregunta(uid, planeado)
        return f"↩️ Listo: {nombre_planeado(planeado)} quedó como antes.", None
    except Exception:
        log.exception("No pude mostrar cómo quedó lo planeado %s", plan_id)
        return "↩️ Listo: quedó como antes.", None


async def mover(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """/mover 15 20/1: pasa el 15 del plan para el 20 de enero. También vuelve a abrir lo que se cerró sin compras: con «No
    lo haré», con «Iba en otra compra» o como semana sin gastos."""
    fila = await cuenta(update, context)
    if not fila:
        return
    uid = fila["telegram_id"]
    try:
        numero, fecha = context.args
        plan_id, fecha = leer_id(numero), leer_fecha(fecha, fecha_mensaje(update))
    except ValueError:  # algo no se entiende, o no son dos cosas
        await update.message.reply_text("⚠️ Uso: /mover <número del plan> <día/mes>. El número sale en /plan.\n"
                                        "Ejemplo: /mover 15 20/1")
        return
    planeado = del_plan(uid, plan_id)
    if planeado is None:
        await update.message.reply_text("❌ No encontré ese número en tu plan. Usa /plan para verlos.")
        return
    if planeado["cerrado_por"] == "compra":
        await update.message.reply_text(f"✅ {nombre_planeado(planeado)} ya está comprado, y no se puede mover. Si uno de "
                                        "sus gastos no era de ahí, suéltalo con /unir ID 0", parse_mode=HTML)
        return
    respuesta = mover_a(uid, planeado, str(fecha))
    if respuesta is None:
        await update.message.reply_text(f"📅 {nombre_planeado(planeado)}: ya estaba para esa fecha.", parse_mode=HTML)
        return
    texto, cambio, _ = respuesta
    await enviar(context, uid, texto, reply_markup=InlineKeyboardMarkup([[boton_deshacer(plan_id, cambio[plan_id])]]))


# ============================================================================ la factura de la tarjeta

COMO_TARJETA = ("💳 Te digo cuánto va tu factura si me cuentas qué día corta tu tarjeta y qué día la pagas:\n"
                "<code>/tarjeta corte 20 pago 10</code>\nLos dos salen en el extracto.")


def por_pagar(uid: int) -> list[dict]:
    """Las facturas que no se han pagado, hasta la de lo que se compra hoy: una o dos. Ninguna si no ha dicho los días de su
    tarjeta. v_tarjeta sabe cuándo sale la que ya cerró, y así el dashboard muestra las mismas."""
    dia = str(hoy())
    abierta = db.factura(uid, dia=dia)
    if abierta is None:
        return []
    return [f for f in db.facturas(uid) if dia <= f["fecha_pago"] < abierta["fecha_pago"]] + [abierta]


def dias_sin_sumar(f: dict, desde: str) -> str | None:
    """'18 al 20 dic': los primeros días de esa factura, si el bot empezó a sumar después. Pasa cuando la persona corrige los
    días de su tarjeta, porque «desde» no se mueve solo. None si los suma todos, o si no suma ninguno."""
    if not f["corte_desde"] < desde <= f["corte_hasta"]:
        return None
    ultimo = str(datetime.date.fromisoformat(desde) - datetime.timedelta(days=1))
    if ultimo == f["corte_desde"]:
        return dia_corto(ultimo)
    mismo_mes = db.mes_de(ultimo) == db.mes_de(f["corte_desde"])
    return f"{int(f['corte_desde'][8:]) if mismo_mes else dia_corto(f['corte_desde'])} al {dia_corto(ultimo)}"


def lineas_factura(f: dict, pide_saldo: bool, desde: str) -> list[str]:
    """Una factura, renglón por renglón. Las sumas vienen de v_tarjeta, la vista que también lee el dashboard: aquí solo se
    escriben. Con 'pide_saldo' dice si falta el saldo, para que el total no parezca completo. Y por lo mismo, si el bot suma
    'desde' un día que cae a mitad de ella, dice cuáles faltan."""
    sin_saldo = pide_saldo and f["tu_saldo"] is None
    ya_cerro, ya_paso = f["corte_hasta"] < str(hoy()), f["fecha_pago"] < str(hoy())
    periodo = f"compras del {dia_corto(f['corte_desde'])} al {dia_corto(f['corte_hasta'])}"
    lineas = [f"💳 <b>{'Se pagó' if ya_paso else 'Se paga'} el {dia_largo(f['fecha_pago'])}</b> · "
              f"{'ya cerró' if ya_cerro and not ya_paso else periodo}"]
    if sin_saldo:
        lineas.append("Tu saldo: sin escribir")
    for nombre, valor in (("Tu saldo", f["tu_saldo"]), ("Cuotas de compras anteriores", f["cuotas_anteriores"]),
                          ("Compras", f["compras"]), ("Pendientes del plan", f["pendientes_plan"])):
        if valor:
            lineas.append(f"{nombre}: {pesos(valor)}")
    if f["total_estimado"]:
        intereses = f" · de eso, {pesos(f['intereses'])} son intereses" if f["intereses"] else ""
        lineas.append(f"<b>Total: {pesos(f['total_estimado'])}</b>{intereses}")
    elif not sin_saldo:
        lineas.append("No tengo nada de esa factura." if ya_cerro else "Todavía no tiene nada.")
    faltan = dias_sin_sumar(f, desde)
    if faltan:
        porque = f"porque sumo desde el {dia_corto(desde)}"
        comando = f"<code>/tarjeta desde {fecha_para_escribir(f['corte_desde'])}</code>"
        # Si ya escribió un saldo, esos días pueden ir ahí. El bot no lo sabe, y sumarlos también sería contarlos dos veces
        lineas.append(f"Lo del {faltan} va en tu saldo, {porque}. Si no lo incluiste: {comando}" if f["tu_saldo"]
                      else f"⚠️ Falta lo del {faltan}, {porque}. Para completarla: {comando}")
    if sin_saldo:
        mes = int(f["fecha_pago"][5:7])
        lineas += [f"✏️ <code>/tarjeta saldo 350000 {mes}</code> – lo que llega en ella y no está aquí",
                   f"<code>/tarjeta saldo 0 {mes}</code> – si no trae nada más{', o ya la pagaste' if ya_cerro else ''}"]
    return lineas


def avisos_factura(uid: int, faltan: list[tuple[str, dict]], atrasadas: int, facturas: list[dict]) -> list[str]:
    """Por qué la cuenta de esas facturas puede no ser exacta."""
    lineas = []
    sin_medio = [que for que, cosa in faltan if cosa["sin_medio"]]
    if sin_medio:
        cuales = [cuantos(sin_medio.count("gasto"), "gasto", "gastos")] if "gasto" in sin_medio else []
        if "plan" in sin_medio:
            cuales.append(cuantos(sin_medio.count("plan"), "cosa del plan", "cosas del plan"))
        total = sum(cosa["cuanto"] for _, cosa in faltan if cosa["sin_medio"])
        suman = "suma" if len(sin_medio) == 1 else "suman"
        lineas.append(f"Sin medio de pago, así que no {suman}: {con_y(cuales)} ({pesos(total)}).")
    sin_cuotas = len(faltan) - len(sin_medio)
    if sin_cuotas:
        lineas.append(cuantos(sin_cuotas, "compra sin confirmar cuotas cuenta como 1.",
                              "compras sin confirmar cuotas cuentan como 1."))
    if lineas:
        lineas[0] = f"⚠️ {lineas[0]}"
    if atrasadas:
        lineas.append("⏰ " + cuantos(atrasadas, "cosa del plan con crédito ya pasó y sigue pendiente. Si ya la compraste, "
                                                "puede estar contada dos veces.",
                                     "cosas del plan con crédito ya pasaron y siguen pendientes. Las que ya compraste pueden "
                                     "estar contadas dos veces."))
    return lineas + avisos_tasa(uid, facturas)


def avisos_tasa(uid: int, facturas: list[dict]) -> list[str]:
    """Con qué tasa se calcularon los intereses de esas facturas, si no es la del mes de la compra."""
    prestadas = {}  # {de qué mes es la tasa: [en qué meses se compró]}. None si no hay ninguna tasa
    for mes in db.meses_con_intereses(uid, facturas[0], facturas[-1]):
        tasa = db.tasa(uid, mes)
        if tasa is None or tasa["mes"] != mes:
            prestadas.setdefault(tasa and tasa["mes"], []).append(mes)
    lineas = []
    for origen, meses in prestadas.items():
        cuando = f"en {nombre_mes(meses[0])}"
        if len(meses) > 1:
            cuando = f"entre {nombre_mes(meses[0])} y {nombre_mes(meses[-1])}"
        compras = f"💡 Lo que compraste a cuotas {cuando}"
        if origen:
            tasa = porcentaje(db.tasa(uid, origen)["tasa_ea"])
            lineas.append(f"{compras} usa la tasa de {nombre_mes(origen)} ({tasa} E.A.). Si cambió: "
                          f"<code>{como_escribir_tasa(meses[-1])}</code>")
        else:
            lineas.append(f"{compras} no suma intereses, porque me falta tu tasa: "
                          f"<code>{como_escribir_tasa(meses[0])}</code>")
    return lineas[-3:]  # las más recientes: con años de compras a cuotas, el mensaje no puede crecer sin fin


def botones_facturas(fechas: list[str], mes: str | None, desde: int) -> list[list[InlineKeyboardButton]]:
    """Las otras facturas, de a tres: una compra a 36 cuotas trae 35. «Ver más» lleva a las que siguen."""
    desde = desde if desde < len(fechas) else 0  # después de las últimas, otra vez las primeras
    hasta = desde + MAX_FACTURAS
    botones = [InlineKeyboardButton(dia_largo(fecha), callback_data=f"tarjeta:{db.mes_de(fecha)}") for fecha in fechas[desde:hasta]]
    if len(fechas) > MAX_FACTURAS:
        botones.append(InlineKeyboardButton("Ver más", callback_data=f"tarjeta:{mes or ''}:{hasta}"))
    return [botones[i:i + 2] for i in range(0, len(botones), 2)]


def mensaje_tarjeta(uid: int, mes: str | None = None, otras_desde: int = 0) -> tuple[str, InlineKeyboardMarkup | None]:
    """Las facturas por pagar, hasta la de lo que se compra hoy, o solo la que se paga ese mes. Debajo va lo que falta para que
    la cuenta dé, y las otras facturas en botones. 'otras_desde' es por cuál de ellas va, si tocó «Ver más»."""
    sin_pagar = por_pagar(uid)
    if not sin_pagar:
        return COMO_TARJETA, None
    primera, abierta = sin_pagar[0]["fecha_pago"], sin_pagar[-1]["fecha_pago"]
    facturas = [db.factura(uid, mes=mes)] if mes else sin_pagar
    fechas = [f["fecha_pago"] for f in facturas]
    desde = db.usuario(uid)["tarjeta_desde"]
    partes = [lineas_factura(f, f["fecha_pago"] == primera, desde) for f in facturas]
    faltan, atrasadas = db.lo_que_falta(uid, str(hoy()), mes), 0
    if abierta in fechas:  # lo del plan que ya pasó y sigue pendiente se suma en ella
        atrasadas = sum(p["sin_revisar"] and p["medio_pago"] == "tarjeta" for p in db.plan(uid))
    partes.append(avisos_factura(uid, faltan, atrasadas, facturas))
    otras = [f["fecha_pago"] for f in db.facturas(uid) if f["fecha_pago"] >= str(hoy()) and f["fecha_pago"] not in fechas]
    filas = botones_facturas(otras, mes, otras_desde)
    if faltan:
        texto = "Completarlo" if len(faltan) == 1 else f"Completarlos ({len(faltan)})"
        filas.append([InlineKeyboardButton(texto, callback_data=f"completar:{mes or ''}")])
    if atrasadas:
        filas.append([InlineKeyboardButton("🔗 Ponerse al día", callback_data="aldia")])
    if otras:
        partes.append(["Otras facturas:"])
    return "\n\n".join("\n".join(parte) for parte in partes if parte), InlineKeyboardMarkup(filas) if filas else None


# ---- /tarjeta con más palabras. Estas funciones leen lo que sigue y lo guardan. El texto del ValueError es para la persona

def guardar_dias(uid: int, args: list[str]) -> str:
    """/tarjeta corte 20 pago 10"""
    try:
        dias = dict(zip(args[::2], args[1::2], strict=True))  # {'corte': '20', 'pago': '10'}
        corte, pago = int(dias["corte"]), int(dias["pago"])
        if len(args) > 4 or not (1 <= corte <= 31 and 1 <= pago <= 31):
            raise ValueError("no son los días de una tarjeta")
    except (KeyError, ValueError):
        raise ValueError("Escríbelo así: <code>/tarjeta corte 20 pago 10</code>") from None
    db.fijar_tarjeta(uid, corte, pago, str(hoy()))
    facturas = por_pagar(uid)
    primera, abierta = facturas[0]["fecha_pago"], facturas[-1]["fecha_pago"]
    desde, mes = db.usuario(uid)["tarjeta_desde"], int(primera[5:7])
    otro_dia = str(datetime.date.fromisoformat(desde) - datetime.timedelta(days=16))  # uno cualquiera de antes, de ejemplo
    para_que = "para sumar desde otro día"
    for f in facturas:
        if dias_sin_sumar(f, desde):  # había escrito otros días, y «desde» quedó a mitad de esta
            otro_dia = f["corte_desde"]
            para_que = f"para completar la de {MESES[int(f['fecha_pago'][5:7])]}, que empieza el {dia_corto(otro_dia)}"
    return (f"✅ Tu tarjeta corta el {corte} y se paga el {pago}.\n"
            f"Lo que compres hoy llega en la factura del {dia_largo(abierta)}.\n\n"
            f"Sumo tus compras desde el {dia_largo(desde)}. Lo de antes lo escribes tú:\n"
            f"<code>/tarjeta saldo 350000 {mes}</code> – lo que llega en la de {MESES[mes]} y no está aquí\n"
            f"<code>/tarjeta desde {fecha_para_escribir(otro_dia)}</code> – {para_que}")


def guardar_desde(uid: int, args: list[str], dia: datetime.date) -> str:
    """/tarjeta desde 5/12"""
    try:
        _, texto = args
        desde = leer_fecha(texto, dia)
        if desde > dia:
            raise ValueError("ese día no ha llegado")
    except ValueError:
        raise ValueError("Escribe un día que ya haya pasado, así: <code>/tarjeta desde 5/12</code>\n"
                         f"Si es de otro año, escríbelo también: 5/12/{dia.year - 1}") from None
    db.fijar_tarjeta_desde(uid, str(desde))
    return f"✅ Sumo tus compras desde el {dia_largo(str(desde))}. En tus saldos va solo lo de antes."


def guardar_saldo(uid: int, args: list[str], dia: datetime.date) -> tuple[str, str | None]:
    """/tarjeta saldo 350000 1. Si esa factura no es de las que salen en /tarjeta, devuelve también su mes, para mostrarla."""
    try:
        _, monto, *cual = args
        if len(cual) not in (1, 2):
            raise ValueError("falta el mes")
        saldo, mes = leer_monto(monto, permitir_cero=True), leer_mes(cual, dia, cercano=True)
    except ValueError:
        raise ValueError("Escribe el monto y el mes en que se paga: <code>/tarjeta saldo 350000 1</code>") from None
    se_paga = db.factura(uid, mes=mes)["fecha_pago"]
    if se_paga < str(hoy()) and len(cual) == 1:  # en diciembre, «12» puede ser la que ya se pagó o la del otro año
        raise ValueError(f"La factura de {nombre_mes(mes)} ya se pagó. Si hablas de otra, escribe también el año: "
                         f"<code>/tarjeta saldo {esc(monto)} {int(mes[5:7])} {int(mes[:4]) + 1}</code>")
    db.fijar_saldo(uid, mes, saldo)
    trae = f"trae {pesos(saldo)} que no están aquí" if saldo else "no trae nada más"
    en_el_resumen = str(hoy()) <= se_paga <= por_pagar(uid)[-1]["fecha_pago"]
    return f"✅ Listo: la factura del {dia_largo(se_paga)} {trae}.", None if en_el_resumen else mes


def leer_factura(args: list[str], dia: datetime.date) -> str:
    """/tarjeta 3"""
    try:
        return leer_mes(args, dia, cercano=True)
    except ValueError:
        raise ValueError("Usa el número del mes en que se paga. Ejemplo: /tarjeta 3 o /tarjeta 3 2027") from None


async def ver_tarjeta(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """/tarjeta: cuánto va la próxima factura; /tarjeta 3, la que se paga en marzo. Con «corte», «desde» o «saldo» guarda lo que
    hace falta para calcularla."""
    fila = await cuenta(update, context)
    if not fila:
        return
    uid, dia, args = fila["telegram_id"], fecha_mensaje(update), [arg.lower() for arg in context.args]
    listo, mes = "", None
    try:
        if args and args[0] in ("corte", "pago"):
            await update.message.reply_text(guardar_dias(uid, args), parse_mode=HTML)
            return
        if args and fila["corte_tarjeta"]:  # sin esos días no hay facturas: mensaje_tarjeta dice cómo empezar
            if args[0] == "desde":
                listo = guardar_desde(uid, args, dia)
            elif args[0] == "saldo":
                listo, mes = guardar_saldo(uid, args, dia)
            else:
                mes = leer_factura(args, dia)
    except ValueError as e:
        await update.message.reply_text(f"⚠️ {e}", parse_mode=HTML)
        return
    texto, teclado = mensaje_tarjeta(uid, mes)
    await update.message.reply_text(f"{listo}\n\n{texto}" if listo else texto, parse_mode=HTML, reply_markup=teclado)


async def responder_tarjeta(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Los botones con las otras facturas, debajo de /tarjeta: cada uno muestra la suya en un mensaje nuevo. «Ver más» lleva por
    dentro tarjeta:<el mes, si el mensaje es de una sola>:<desde cuál sigue>, y cambia los botones del mismo mensaje."""
    consulta = update.callback_query
    uid = consulta.from_user.id
    try:
        mes, ver_mas, desde = consulta.data.removeprefix("tarjeta:").partition(":")
        if mes or not ver_mas:
            datetime.date.fromisoformat(f"{mes}-01")
        desde = leer_id(desde) if ver_mas else 0
    except ValueError:
        await contestar(consulta)
        return
    try:
        mensaje = mensaje_tarjeta(uid, mes, desde) if esta_activa(uid) else None
    except Exception:
        log.exception("No pude mostrar la factura de %s", uid)
        await contestar(consulta, "No pude calcular esa factura. Intenta de nuevo.", alerta=True)
        return
    await contestar(consulta)
    if mensaje and ver_mas:
        await cambiar_mensaje(context, consulta, *mensaje)
    elif mensaje:
        await enviar(context, uid, mensaje[0], reply_markup=mensaje[1])


# ---- «Completarlos»: pregunta, uno por uno, lo que falta para que la cuenta dé. Cada botón lleva por dentro
# dato:<mes>:<cuenta>:<gasto o plan>:<su número>:<respuesta>. El mes sale solo si está completando una sola factura. La cuenta
# es «2-5» si va en el 2 de 5, y queda vacía después de «Cambiar»: ahí no sigue otra pregunta, porque esa ya salió

def nombre_dato(que: str, cosa: dict) -> str:
    """'26 dic · Helado · $8.000 (ID 45)' o, si es del plan, 'sem. 4 ene · Transporte · $45.000 (12 de tu plan)'."""
    if que == "gasto":
        concepto, cuando = cosa["descripcion"] or "Gasto", dia_corto(cosa["fecha"][:10])
        valor, numero = pesos(cosa["monto"]), f"ID {cosa['id']}"
    else:
        concepto, cuando = concepto_y_cuando(cosa)
        valor, numero = pesos(cosa["presupuesto"] - cosa["van"]), f"{cosa['id']} de tu plan"
        if cosa["van"]:
            valor = f"faltan {valor}"
    return f"{cuando} · {esc(acortar(concepto, MAX_NOMBRE))} · {valor} ({numero})"


def pregunta_dato(uid: int, mes: str, cuenta: str, que: str, cosa: dict) -> tuple[str, InlineKeyboardMarkup]:
    """La pregunta de un gasto (cómo lo pagó o a cuántas cuotas) o de algo del plan (cómo lo va a pagar)."""
    datos = f"dato:{mes}:{cuenta}:{que}:{cosa['id']}"
    pregunta, filas = "¿Cómo lo vas a pagar?", [botones_medio(datos)]
    if que == "gasto":
        pregunta, _ = pregunta_pago(cosa, del_plan(uid, cosa["plan_id"]))
        if cosa["medio_pago"]:
            filas = botones_cuotas(datos)
    nombre = nombre_dato(que, cosa)
    if cuenta:
        nombre = f"{cuenta.replace('-', ' de ')} · {nombre}"
        filas.append([InlineKeyboardButton("Después", callback_data=f"{datos}:despues")])
    return f"{nombre}\n{pregunta}", InlineKeyboardMarkup(filas)


def siguiente_dato(uid: int, mes: str, cuenta: str = "0-0", anterior: tuple[str, dict] | None = None) -> tuple:
    """La pregunta que sigue después de 'anterior' o, si ya no hay más, la factura con lo que quedó."""
    def puesto(que, cosa):
        return que == "plan", cosa["fecha"], cosa["id"]
    faltan = [falta for falta in db.lo_que_falta(uid, str(hoy()), mes) if anterior is None or puesto(*falta) > puesto(*anterior)]
    if not faltan:
        return mensaje_tarjeta(uid, mes)
    van = int(cuenta.split("-")[0])
    return pregunta_dato(uid, mes, f"{van + 1}-{van + len(faltan)}", *faltan[0])


def guardar_dato(uid: int, que: str, cosa: dict, respuesta: str) -> dict:
    """Guarda cómo se pagó (o se va a pagar) o a cuántas cuotas, y devuelve cómo quedó."""
    if que == "plan":
        db.corregir(uid, [cosa], medio_bot=respuesta)
        return del_plan(uid, cosa["id"])
    if respuesta in db.NOMBRE_MEDIO:
        db.fijar_medio(uid, cosa["id"], respuesta)
    elif respuesta != "otro":
        db.fijar_cuotas(uid, cosa["id"], int(respuesta))  # si ya había dicho "sin intereses", se conserva
    return db.gasto(uid, cosa["id"])


def dato_guardado(uid: int, que: str, cosa: dict, respuesta: str) -> tuple[str, InlineKeyboardMarkup]:
    """Lo que queda en el mensaje después de contestar."""
    if respuesta == "otro":
        texto = f"💳 Crédito. {ejemplo_cuotas(cosa)}"
    elif que == "gasto" and cosa["medio_pago"] == "tarjeta":
        texto = texto_cuotas(uid, cosa)
    else:
        texto = f"💳 Medio de pago: {db.NOMBRE_MEDIO[cosa['medio_pago']]}"
    cambiar = InlineKeyboardButton("Cambiar", callback_data=f"dato:::{que}:{cosa['id']}:cambiar")
    return f"{nombre_dato(que, cosa)}\n{texto}", InlineKeyboardMarkup([[cambiar]])


async def responder_completar(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """«Completarlos», debajo de /tarjeta: la primera pregunta sale en un mensaje nuevo."""
    consulta = update.callback_query
    uid = consulta.from_user.id
    try:
        paso = siguiente_dato(uid, consulta.data.partition(":")[2]) if esta_activa(uid) else None
    except Exception:
        log.exception("No pude buscar lo que falta para la factura de %s", uid)
        await contestar(consulta, "No pude buscar lo que falta. Intenta de nuevo.", alerta=True)
        return
    await contestar(consulta)
    if paso:
        await mandar_paso(context, uid, paso)


async def responder_dato(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Los botones de esas preguntas. La respuesta queda en ese mensaje, con «Cambiar», y la que sigue sale en otro. «Después»
    no guarda nada: pone la que sigue en el mismo mensaje."""
    consulta = update.callback_query
    uid = consulta.from_user.id
    try:
        _, mes, cuenta, que, numero, respuesta = consulta.data.split(":")
        numero, respuestas = leer_id(numero), {*db.NOMBRE_MEDIO, "despues", "cambiar"}
        if que == "gasto":
            respuestas |= {"otro", *(str(n) for n in range(1, ia_gemini.CUOTAS_MAXIMAS + 1))}
        if respuesta not in respuestas:
            raise ValueError("no es una respuesta")
    except ValueError:
        await contestar(consulta)
        return
    sigue = False
    try:
        if not esta_activa(uid):
            await contestar(consulta)
            return
        cosa = db.gasto(uid, numero) if que == "gasto" else del_plan(uid, numero)
        if cosa is None or cosa.get("hecho"):  # la borró o la compró después de ver la pregunta: se empieza con lo que falte
            await contestar(consulta, "Eso ya está hecho." if cosa else "Ya no está entre lo tuyo.", alerta=True)
            if cuenta:
                await cambiar_mensaje(context, consulta, *siguiente_dato(uid, mes))
            return
        if respuesta == "despues":
            paso = siguiente_dato(uid, mes, cuenta, (que, cosa))
        elif respuesta == "cambiar":
            paso = pregunta_dato(uid, mes, cuenta, que, {**cosa, "medio_pago": None})
        else:
            cosa = guardar_dato(uid, que, cosa, respuesta)
            if que == "gasto" and respuesta == "tarjeta":  # falta la otra mitad: las cuotas
                paso = pregunta_dato(uid, mes, cuenta, que, {**cosa, "cuotas": None})
            else:
                paso, sigue = dato_guardado(uid, que, cosa, respuesta), bool(cuenta)
    except Exception:
        log.exception("No pude guardar lo que contestó %s en «Completarlos»", uid)
        await contestar(consulta, "No pude guardarlo. Intenta de nuevo.", alerta=True)
        return
    await contestar(consulta)
    await cambiar_mensaje(context, consulta, *paso)
    if sigue:
        try:
            paso = siguiente_dato(uid, mes, cuenta, (que, cosa))
        except Exception:  # la respuesta ya quedó guardada
            log.exception("No pude buscar el dato que sigue de %s", uid)
            return
        if paso[0] != ULTIMA.get(uid):  # con un doble toque, la que sigue ya salió
            await mandar_paso(context, uid, paso)


# ============================================================================ corregir un movimiento

# Lo que arregla /corregir, como lo escribe la persona: {qué: (su columna en la base, el nombre que se muestra)}
CORREGIBLES = {"fecha": ("fecha", "Fecha"), "valor": ("monto", "Valor"), "categoria": ("subtipo", "Categoría")}
USO_CORREGIR = ("⚠️ Uso: /corregir <ID> y lo que vas a arreglar. El ID sale en /gastos.\nEjemplos:\n"
                "/corregir 45 fecha 14/12\n/corregir 45 valor 90000\n/corregir 45 categoria suscripciones")
NO_LO_ENCONTRE = "❌ No encontré un movimiento tuyo con ese ID. Usa /gastos para ver los números."


def leer_correccion(que: str, texto: str, mov: dict, dia: datetime.date) -> str | float:
    """Lo que debe decir el movimiento, listo para guardarlo. El texto del ValueError es para la persona."""
    comando = f"/corregir {mov['id']} {que}"
    if que == "fecha":
        try:
            fecha = leer_fecha(texto, dia)
        except ValueError:
            raise ValueError(f"No entendí esa fecha. Escríbela así: {comando} 14/12") from None
        if fecha <= dia:
            return str(fecha)
        anio = dia.year if (fecha.month, fecha.day) <= (dia.month, dia.day) else dia.year - 1  # el de la última vez que pasó
        raise ValueError(f"El {dia_largo(str(fecha))} todavía no ha llegado. Si es el de {anio}, escríbelo así: "
                         f"{comando} {fecha.day}/{fecha.month}/{anio}")
    if que == "valor":
        try:
            if not re.fullmatch(r"\S+( mil)?", texto.lower()):  # leer_monto() junta todo, y «90000 12000» sería un solo número
                raise ValueError("no es un solo número")
            return leer_monto(texto)
        except ValueError:
            raise ValueError(f"Escribe un solo número, mayor que 0. Ejemplo: {comando} 90000") from None
    clave = cats.buscar(texto, mov["tipo"])
    if clave is None:
        raise ValueError(f"«{acortar(texto, MAX_NOMBRE)}» no es una categoría de {mov['tipo']}s. Míralas en /categorias.")
    return clave


def lo_que_dice(que: str, mov: dict) -> str:
    """'14 dic', '$90.000' o 'Suscripciones'."""
    if que == "fecha":
        return dia_corto(mov["fecha"][:10])
    return pesos(mov["monto"]) if que == "valor" else esc(cats.nombre(mov["subtipo"]))


def topes_movidos(antes: dict, ahora: dict) -> list[tuple[str, str]]:
    """En qué categorías y meses cambió lo gastado al corregir un movimiento: de donde salió y, de última, donde quedó. Los
    ingresos no tienen topes."""
    if ahora["tipo"] != "gasto":
        return []
    sale, entra = [(mov["subtipo"], db.mes_de(mov["fecha"])) for mov in (antes, ahora)]
    if sale != entra:
        return [sale, entra]
    return [entra] if antes["monto"] != ahora["monto"] else []


def su_factura(uid: int, compra: dict) -> str | None:
    """Qué día se paga la factura en la que empieza a sumar una compra con crédito. None si no suma en ninguna: es de antes del
    día en que empieza /tarjeta, o la persona no ha dicho los días de la suya."""
    dia, desde = compra["fecha"][:10], db.usuario(uid)["tarjeta_desde"]
    return db.factura(uid, dia=dia)["fecha_pago"] if desde and dia >= desde else None


def lineas_credito(uid: int, antes: dict, ahora: dict) -> list[str]:
    """Lo que cambió en la tarjeta al corregir una compra con crédito: en qué factura va, y sus cuotas e intereses."""
    lineas, (sale, entra) = [], [su_factura(uid, compra) for compra in (antes, ahora)]
    if sale and entra and sale != entra:
        pasa = "Su primera cuota pasó" if (ahora["cuotas"] or 1) > 1 else "Pasó"
        lineas.append(f"💳 {pasa} de la factura del {dia_largo(sale)} a la del {dia_largo(entra)}.")
    elif sale and not entra:
        desde = dia_corto(db.usuario(uid)["tarjeta_desde"])
        lineas.append(f"💳 Salió de la factura del {dia_largo(sale)}, y no suma en otra: /tarjeta suma desde el {desde}. Lo de "
                      "antes va en tu saldo.")
    elif entra and not sale:
        lineas.append(f"💳 Ahora suma en la factura del {dia_largo(entra)}.")
    if ahora["cuotas"] and texto_cuotas(uid, ahora) != texto_cuotas(uid, antes):
        lineas.append(texto_cuotas(uid, ahora))
    return lineas


def linea_plan_corregido(gasto: dict, antes: list[dict], ahora: list[dict]) -> tuple[str, list[InlineKeyboardButton]]:
    """Lo que cambió en el plan al corregir uno de sus gastos: '🔗 15 · Droguería: van $45.000 de $60.000. Vuelve a estar
    pendiente'. Si dejó de estar completo, también los botones para decir si eso era todo."""
    estaba = {planeado["id"]: planeado for planeado in antes}

    def cambio(planeado, *campos) -> bool:
        return any(planeado[campo] != estaba[planeado["id"]][campo] for campo in campos)
    suyo = next((planeado for planeado in ahora if planeado["id"] == gasto["plan_id"]), None)
    if suyo is None or not cambio(suyo, "van", "hecho", "cuenta_en"):
        return "", []
    linea, botones = linea_union(suyo) + (", completo" if suyo["cierre"] == "completo" else ""), []
    if cambio(suyo, "cuenta_en"):
        linea += f". En /plan ahora cuenta en {nombre_mes(suyo['cuenta_en'])}"
    if cambio(suyo, "hecho"):
        linea += ". Ya está completo" if suyo["hecho"] else ". Vuelve a estar pendiente"
        if not suyo["hecho"] and not suyo["semanal"]:  # lo semanal se cierra solo
            botones = botones_cierre(gasto["id"], suyo["id"])
    otras = [nombre_planeado(p) for p in ahora if p["va_con"] == suyo["id"] and cambio(p, "hecho", "cuenta_en")]
    if len(otras) > MAX_LISTA:
        otras[MAX_LISTA:] = [f"{len(otras) - MAX_LISTA} más"]
    if otras:
        linea += f", igual que lo que iba en esa compra: {con_y(otras)}"
    return linea, botones


async def lo_que_movio(context: ContextTypes.DEFAULT_TYPE, uid: int, antes: dict, ahora: dict,
                       plan_antes: list[dict]) -> tuple[list[str], list[InlineKeyboardButton]]:
    """Lo que cambió en otras partes al corregir un movimiento, un renglón por cosa: el mes, los topes, la tarjeta y el plan.
    El del plan va de último, porque al contestar sus botones se cambia por la respuesta."""
    lineas, meses, topes = [], [db.mes_de(mov["fecha"]) for mov in (antes, ahora)], topes_movidos(antes, ahora)
    if meses[0] != meses[1]:
        lineas.append(f"🗓️ Pasó de {nombre_mes(meses[0])} a {nombre_mes(meses[1])}.")
    for categoria, mes in topes:
        # Sin tope solo hay algo que decir si acaba de llegar ahí: «queda por fuera de tus topes»
        if (categoria, mes) != topes[0] or db.tope(uid, mes, categoria):
            lineas += await revisar_tope(context, uid, categoria, mes, con_mes=True)
    if ahora["tipo"] == "gasto" and ahora["medio_pago"] == "tarjeta":
        lineas += lineas_credito(uid, antes, ahora)
    linea, botones = linea_plan_corregido(ahora, plan_antes, db.plan(uid)) if ahora["plan_id"] else ("", [])
    return lineas + [linea] if linea else lineas, botones


def boton_como_estaba(que: str, antes: dict, ahora: dict) -> InlineKeyboardButton | None:
    """«Deshacer», debajo de una corrección. Lleva por dentro cómo quedó y cómo estaba: por eso sirve aunque el bot se reinicie.
    None si no cabe: una categoría que ya no está en categorias.py puede tener un nombre muy largo."""
    columna = CORREGIBLES[que][0]
    quedo, estaba = [mov["fecha"][:10] if que == "fecha" else mov[columna] for mov in (ahora, antes)]
    datos = f"cor:{ahora['id']}:{que}:{quedo}:{estaba}"
    return InlineKeyboardButton("↩️ Deshacer", callback_data=datos) if len(datos.encode()) <= MAX_DATOS else None


async def corregir(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """/corregir 45 fecha 14/12, /corregir 45 valor 90000 o /corregir 45 categoria suscripciones: arregla un movimiento sin
    borrarlo. Conserva el ID, la unión con el plan, el medio de pago y las cuotas."""
    fila = await cuenta(update, context)
    if not fila:
        return
    uid = fila["telegram_id"]
    try:
        numero, que, *resto = context.args
        mov_id, que = leer_id(numero), cats.normalizar(que)
        if que not in CORREGIBLES or not resto:
            raise ValueError("falta decir qué se arregla")
    except ValueError:
        await update.message.reply_text(USO_CORREGIR)
        return
    mov = db.movimiento(uid, mov_id)  # antes de leer lo demás: con el ID de otra persona se contesta siempre lo mismo
    if mov is None:
        await update.message.reply_text(NO_LO_ENCONTRE)
        return
    try:
        valor = leer_correccion(que, " ".join(resto), mov, fecha_mensaje(update))
    except ValueError as e:
        await update.message.reply_text(f"⚠️ {e}")
        return
    columna, nombre = CORREGIBLES[que]
    mensaje = await update.message.reply_text("✏️ Corrigiendo...")
    try:
        plan_antes = db.plan(uid) if mov["plan_id"] else []
        antes, ahora = db.corregir_movimiento(uid, mov_id, columna, valor)
    except Exception:
        log.exception("No pude corregir el movimiento %s", mov_id)
        await editar(mensaje, "❌ No pude corregirlo. Intenta de nuevo en un momento.", "❌ No pude corregirlo.")
        return
    if antes == ahora:
        await editar(mensaje, f"✏️ {nombre_gasto(ahora)} ya estaba así: {lo_que_dice(que, ahora)}.", "✏️ Ya estaba así.",
                     parse_mode=HTML)
        return
    # Desde aquí ya quedó guardado: si algo falla, la persona se entera de eso y puede deshacerlo
    texto = respaldo = f"✅ Corregí el movimiento {mov_id}, pero no pude mostrarte el detalle."
    deshacer = boton_como_estaba(que, antes, ahora)
    filas = [[deshacer]] if deshacer else []
    try:
        lineas = [f"✏️ Corregí {nombre_gasto(ahora)}", f"{nombre}: {lo_que_dice(que, antes)} → {lo_que_dice(que, ahora)}"]
        if que == "valor" and valor < 1000:
            lineas.append(aviso_monto_bajo(mov_id, valor))
        movio, botones = await lo_que_movio(context, uid, antes, ahora, plan_antes)
        texto = "\n".join([*lineas, "", *movio] if movio else lineas)
        if botones:
            filas.insert(0, botones)
    except Exception:
        log.exception("Corregí el movimiento %s, pero falló el resumen", mov_id)
    await editar(mensaje, texto, respaldo, parse_mode=HTML, reply_markup=InlineKeyboardMarkup(filas) if filas else None)


async def responder_correccion(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """El «Deshacer» de /corregir: cor:<ID>:<qué>:<cómo quedó>:<cómo estaba>. Si el movimiento ya no está como quedó, no lo
    toca."""
    consulta = update.callback_query
    uid = consulta.from_user.id
    try:
        _, mov_id, que, *datos = consulta.data.split(":", 4)
        mov_id, (columna, nombre) = leer_id(mov_id), CORREGIBLES[que]
        if que == "fecha":
            datos = [str(datetime.date.fromisoformat(dato)) for dato in datos]
        elif que == "valor":
            datos = [float(dato) for dato in datos]
            if not all(math.isfinite(dato) for dato in datos):
                raise ValueError("no es un monto")
        quedo, estaba = datos
    except (KeyError, ValueError):
        await contestar(consulta)
        return
    try:
        cambio = db.corregir_movimiento(uid, mov_id, columna, estaba, si_dice=quedo) if esta_activa(uid) else None
    except Exception:
        log.exception("No pude deshacer la corrección del movimiento %s", mov_id)
        await contestar(consulta, "No pude deshacerlo. Intenta de nuevo.", alerta=True)
        return
    if cambio is None:
        await contestar(consulta, "No cambié nada: ya lo habías deshecho, o ese movimiento cambió después. Para arreglarlo usa "
                                  "/corregir.", alerta=True)
        return
    await contestar(consulta)
    antes, ahora = cambio
    await cambiar_mensaje(context, consulta, f"↩️ Listo: {nombre_gasto(ahora)} quedó como antes.\n"
                                             f"{nombre}: {lo_que_dice(que, ahora)}")
    try:
        for categoria, mes in topes_movidos(antes, ahora):  # por si con esto se vuelve a pasar un tope
            await revisar_tope(context, uid, categoria, mes)
    except Exception:  # ya se deshizo, y la persona ya lo sabe
        log.exception("No pude revisar los topes de %s", uid)


# ============================================================================ consultas

async def ver_gastos(update: Update, context: ContextTypes.DEFAULT_TYPE):
    fila = await cuenta(update, context)
    if not fila:
        return
    movimientos = db.ultimos(fila["telegram_id"], 5)
    if not movimientos:
        await update.message.reply_text("Todavía no tienes movimientos registrados.")
        return
    lineas = ["📋 <b>Tus últimos 5 movimientos</b>", ""]
    for m in movimientos:
        signo = "" if m["tipo"] == "gasto" else "+"
        medio = f" · {db.NOMBRE_MEDIO[m['medio_pago']]}" if m["medio_pago"] in db.NOMBRE_MEDIO else ""
        if m["cuotas"] and m["medio_pago"] == "tarjeta":  # la 1.3 puede cambiar el medio sin quitar las cuotas
            medio += f" a {plural_cuotas(m['cuotas'])}"
        fecha = datetime.date.fromisoformat(str(m["fecha"])[:10]).strftime("%d/%m")
        lineas.append(f"🔹 ID {m['id']} · {fecha} · {signo}{pesos(m['monto'])} · "
                      f"{esc(cats.nombre(m['subtipo']))} · {esc(m['descripcion'] or '')}{medio}")
    lineas.append("\n✏️ Para corregir uno: /corregir ID valor 90000 (o fecha 14/12, o categoria comida)\n"
                  "🗑️ Para borrar uno: /borrar ID")
    await update.message.reply_text("\n".join(lineas), parse_mode=HTML)


async def borrar_gasto(update: Update, context: ContextTypes.DEFAULT_TYPE):
    fila = await cuenta(update, context)
    if not fila:
        return
    try:
        mov_id = leer_id(context.args[0])
    except (IndexError, ValueError):
        await update.message.reply_text("⚠️ Escribe el ID así: /borrar 12. Los ves con /gastos.")
        return
    borrado = db.borrar_movimiento(fila["telegram_id"], mov_id)
    if borrado:
        await update.message.reply_text(
            f"✅ Borré el movimiento {mov_id}: {pesos(borrado['monto'])} en {cats.nombre(borrado['subtipo'])} "
            f"({borrado['descripcion'] or 'sin descripción'}).")
    else:
        await update.message.reply_text(NO_LO_ENCONTRE)


async def resumen(update: Update, context: ContextTypes.DEFAULT_TYPE):
    fila = await cuenta(update, context)
    if not fila:
        return
    try:
        mes = leer_mes(context.args, fecha_mensaje(update))
    except ValueError:
        await update.message.reply_text("⚠️ Escribe el número del mes. Ejemplo: /resumen 11")
        return
    total = db.total(fila["telegram_id"], mes, "gasto")
    if not total:
        await update.message.reply_text(f"📊 En {nombre_mes(mes)} no hay gastos registrados.")
    else:
        await update.message.reply_text(f"📊 <b>{nombre_mes(mes).capitalize()}</b>\n💸 Total gastado: {pesos(total)}",
                                        parse_mode=HTML)


def icono_pct(pct: float) -> str:
    return "✅" if pct < 80 else ("⚠️" if pct <= 100 else "🚨")


def reporte_mes(uid: int, mes: str) -> str:
    ingresos = db.total(uid, mes, "ingreso")
    gastos = db.total(uid, mes, "gasto")
    lineas = [f"📊 <b>{nombre_mes(mes).capitalize()}</b>", "",
              f"💵 Ingresos: {pesos(ingresos)}",
              f"💸 Gastos: {pesos(gastos)}",
              f"⚖️ Balance: {pesos(ingresos - gastos)}"]
    topes = db.topes(uid, mes)
    por_cat = dict(db.por_categoria(uid, mes, "gasto"))
    if topes:
        total_topes = sum(t["presupuesto"] for t in topes)
        lineas.append(f"🎯 Topes del mes: {pesos(total_topes)} · usado {gastos / total_topes * 100:.0f} %")
    if not por_cat and not topes:
        lineas.append("\nNo hay gastos registrados en ese mes.")
        return "\n".join(lineas)

    lineas.append("\n<b>Por categoría</b>")
    con_tope = set()
    for t in topes:
        con_tope.add(t["categoria"])
        gastado = por_cat.get(t["categoria"], 0.0)
        pct = gastado / t["presupuesto"] * 100 if t["presupuesto"] else 0.0
        lineas.append(f"{icono_pct(pct)} {esc(t['categoria_nombre'])}: {pesos(gastado)} de "
                      f"{pesos(t['presupuesto'])} ({pct:.0f} %)")
    sin_tope = [(c, v) for c, v in por_cat.items() if c not in con_tope]
    for categoria, valor in sorted(sin_tope, key=lambda x: -x[1]):
        marca = "➕" if topes else "•"
        detalle = " (sin tope)" if topes else ""
        lineas.append(f"{marca} {esc(cats.nombre(categoria))}: {pesos(valor)}{detalle}")
    return "\n".join(lineas)


async def consultar_mes(update: Update, context: ContextTypes.DEFAULT_TYPE):
    fila = await cuenta(update, context)
    if not fila:
        return
    try:
        mes = leer_mes(context.args, fecha_mensaje(update))
    except ValueError:
        await update.message.reply_text("⚠️ Usa un número de mes. Ejemplo: /mes 11 o /mes 2 2027")
        return
    if mes == db.mes_de(hoy()):
        db.preparar_mes(fila["telegram_id"], mes)
    await update.message.reply_text(reporte_mes(fila["telegram_id"], mes), parse_mode=HTML)


async def fijar_tope(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """/tope muestra los topes del mes; /tope comida 300000 cambia uno; /tope comida 0 lo quita."""
    fila = await cuenta(update, context)
    if not fila:
        return
    uid = fila["telegram_id"]
    mes = db.mes_de(fecha_mensaje(update))
    db.preparar_mes(uid, mes)  # trae los topes del mes pasado si este mes todavía no se ha preparado
    if not context.args:
        topes = db.topes(uid, mes)
        if not topes:
            await update.message.reply_text(
                f"No tienes topes en {nombre_mes(mes)}.\nFíjalos así: /tope comida 300000")
            return
        lineas = [f"🎯 <b>Topes de {nombre_mes(mes)}</b>", ""]
        for t in topes:
            pct = t["gastado"] / t["presupuesto"] * 100 if t["presupuesto"] else 0.0
            lineas.append(f"{icono_pct(pct)} {esc(t['categoria_nombre'])}: {pesos(t['gastado'])} de "
                          f"{pesos(t['presupuesto'])} ({pct:.0f} %)")
        lineas += ["", f"Total: {pesos(sum(t['presupuesto'] for t in topes))}",
                   "Para cambiar uno: /tope comida 300000 · para quitarlo: /tope comida 0"]
        await update.message.reply_text("\n".join(lineas), parse_mode=HTML)
        return
    try:
        monto = leer_monto(context.args[-1], permitir_cero=True)
        texto_categoria = " ".join(context.args[:-1])
        if not texto_categoria:
            raise ValueError
    except ValueError:
        await update.message.reply_text("⚠️ Uso: /tope <categoría> <monto>\nEjemplo: /tope comida 300000")
        return
    clave = cats.buscar(texto_categoria, "gasto")
    if clave is None:
        await update.message.reply_text(f"No conozco la categoría «{texto_categoria}». Mira /categorias.")
        return
    db.fijar_tope(uid, mes, clave, monto)
    nombre = cats.nombre(clave)
    if monto <= 0:
        await update.message.reply_text(f"🗑️ Quité el tope de {nombre} en {nombre_mes(mes)}.")
        return
    gastado = db.gastado(uid, mes, clave)
    await update.message.reply_text(
        f"🎯 Tope de {nombre} para {nombre_mes(mes)}: {pesos(monto)}\n"
        f"Llevas {pesos(gastado)} ({gastado / monto * 100:.0f} %).")


async def ver_categorias(update: Update, context: ContextTypes.DEFAULT_TYPE):
    fila = await cuenta(update, context)
    if not fila:
        return
    lineas = ["🏷️ <b>Categorías de gastos</b> (la clave va en /tope y /gasto)", ""]
    lineas += [f"• {esc(nombre)} – <code>{clave}</code>" for clave, nombre, _ in cats.GASTOS]
    lineas += ["", "💵 <b>Ingresos</b>", ""]
    lineas += [f"• {esc(nombre)} – <code>{clave}</code>" for clave, nombre, _ in cats.INGRESOS]
    await update.message.reply_text("\n".join(lineas), parse_mode=HTML)


def crear_excel(filas: list[dict], ruta: str) -> None:
    """Las fechas y los montos quedan como fechas y números, para ordenar y sumar. Los textos quedan como
    texto: una descripción que empieza por "=" no se vuelve una fórmula."""
    libro = Workbook()
    hoja = libro.active
    hoja.title = "Movimientos"
    hoja.append(list(filas[0]))
    for fila in filas:
        valores = {k: ILLEGAL_CHARACTERS_RE.sub("", v) if isinstance(v, str) else v for k, v in fila.items()}
        valores["Fecha"] = datetime.date.fromisoformat(fila["Fecha"]) if fila["Fecha"] else None
        valores["Medio de pago"] = db.NOMBRE_MEDIO.get(fila["Medio de pago"], "")
        hoja.append(list(valores.values()))
    # El formato va en un solo recorrido. Buscar cada fila por su número revisa toda la hoja cada vez: con unos miles
    # de movimientos, el bot se quedaba sin atender a nadie varios segundos.
    for celdas in hoja.iter_rows(min_row=2):
        for celda in celdas:
            if isinstance(celda.value, str):
                celda.data_type = "s"
        celdas[1].number_format = "dd/mm/yyyy"
        celdas[4].number_format = "#,##0"
    for columna, ancho in zip("ABCDEFG", (7, 12, 10, 28, 14, 42, 15), strict=True):
        hoja.column_dimensions[columna].width = ancho
    hoja.freeze_panes = "A2"
    hoja.auto_filter.ref = hoja.dimensions
    libro.save(ruta)


async def exportar_excel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    fila = await cuenta(update, context)
    if not fila:
        return
    espera = await update.message.reply_text("⏳ Generando tu Excel...")
    ruta = None
    try:
        filas = db.para_exportar(fila["telegram_id"])
        if not filas:
            await espera.edit_text("Todavía no tienes movimientos para exportar.")
            return
        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
            ruta = tmp.name
        crear_excel(filas, ruta)
        nombre = f"Finanzas_{hoy().isoformat()}.xlsx"
        with open(ruta, "rb") as archivo:
            await update.message.reply_document(document=archivo, filename=nombre)
    except Exception:
        log.exception("Error exportando")
        await editar(espera, "❌ No pude generar o enviar el Excel. Intenta de nuevo.", "❌ No pude enviar el Excel.")
        return
    finally:
        if ruta and os.path.exists(ruta):
            os.remove(ruta)
    try:
        await espera.delete()
    except TelegramError as e:  # el Excel ya llegó: no hay que decir que falló
        log.warning("No pude borrar el «Generando…»: %s", e)


# ============================================================================ dashboard

async def dar_codigo(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """/dashboard: un código para entrar al dashboard. El código no se escribe en el registro del servidor."""
    fila = await cuenta(update, context)
    if not fila:
        return
    if not DASHBOARD_URL:
        await update.message.reply_text("El dashboard todavía no está listo.")
        return
    codigo = db.nuevo_codigo(fila["telegram_id"])
    if codigo is None:  # le quitaron el acceso en este mismo instante
        return
    await enviar(context, fila["telegram_id"],
                 "🔑 Tu código para entrar al dashboard. Tócalo para copiarlo:\n\n"
                 f"<code>{codigo}</code>\n\n"
                 f"{esc(DASHBOARD_URL)}\n\n"
                 f"Dura {db.MINUTOS_CODIGO} minutos y sirve una sola vez. Si pides otro, este deja de servir.\n"
                 "⚠️ No lo compartas: quien lo tenga ve tus gastos.",
                 disable_web_page_preview=True)


# ============================================================================ nómina (solo admin)

_sheets = None


def hoja_nomina():
    """Abre la pestaña Registro_Bot de tu archivo de nómina (se conecta la primera vez que se usa)."""
    global _sheets
    if _sheets is None:
        cliente = gspread.service_account(filename="credenciales.json")
        cliente.set_timeout(20)  # segundos. Sin un límite, si Google no contesta, el bot no atiende a nadie más
        _sheets = cliente
    return _sheets.open(NOMBRE_HOJA).worksheet(PESTANA_NOMINA)


async def anotar_turno(mensaje, fecha: str, tipo: str, horas: float, detalle: str = "") -> None:
    """Agrega el turno a la hoja y lo confirma. Si la fila ya quedó escrita, nunca dice que falló."""
    hoja = None
    try:
        hoja = hoja_nomina()
        hoja.append_row([fecha, tipo, horas])
    except (gspread.SpreadsheetNotFound, gspread.WorksheetNotFound):
        log.exception("No encontré la hoja de nómina")
        texto = (f"❌ No encontré la hoja «{NOMBRE_HOJA}» con la pestaña {PESTANA_NOMINA}. Revisa HOJA_NOMINA en el "
                 ".env y que la hoja esté compartida con el correo de credenciales.json.")
        await editar(mensaje, texto, "❌ No encontré la hoja de nómina.")
        return
    except Exception:
        log.exception("Error escribiendo un turno")
        if hoja is None:
            texto = "❌ No pude abrir la hoja de Google Sheets. Intenta de nuevo en un rato."
        else:  # la fila ya iba en camino: si Google se demoró en contestar, puede que sí la haya escrito
            texto = "⚠️ Google no confirmó el turno. Antes de repetirlo, mira si quedó en la hoja."
        await editar(mensaje, texto, texto)
        return
    lineas = ["☁️ ¡Anotado en Google Sheets!", "", f"🗓️ Fecha: {fecha}", f"⏱️ {tipo}: {horas:g} horas"]
    if detalle:
        lineas.append(f"📝 Detalle: {detalle}")
    await editar(mensaje, "\n".join(lineas), "☁️ Quedó anotado en Google Sheets.")


async def registrar_turno(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """/turno HED 2 o /turno SABADO NOCHE 5: horas a la nómina, sin pasar por Gemini."""
    fila = await cuenta(update, context)
    if not es_admin(fila):
        return
    try:
        horas = float(context.args[-1].replace(",", "."))
        tipo = cats.normalizar(" ".join(context.args[:-1])).upper()
        if tipo not in ia_gemini.TURNOS or not 0 < horas <= ia_gemini.HORAS_MAXIMAS:
            raise ValueError("turno inválido")
    except (IndexError, ValueError):
        await update.message.reply_text("⚠️ Uso: /turno <TIPO> <HORAS>. Ejemplo: /turno HED 2\n"
                                        f"Tipos: {', '.join(ia_gemini.TURNOS)}")
        return
    mensaje = await update.message.reply_text("🔄 Conectando con Google Sheets...")
    await anotar_turno(mensaje, fecha_mensaje(update).strftime("%d/%m/%Y"), tipo, horas)


# ============================================================================ tareas automáticas

async def mandar_y_anotar(context, uid: int, clave: str, texto: str, teclado: InlineKeyboardMarkup | None) -> None:
    """Manda un mensaje del día 1 y lo anota, para no repetirlo. Se anota antes de mandarlo: así, si dos tareas
    coinciden, solo una lo manda. Si no salió, se borra lo anotado para intentarlo más tarde."""
    db.marcar_hecho(clave)
    try:
        await context.bot.send_message(uid, texto, parse_mode=HTML, reply_markup=teclado)
    except Forbidden:  # la persona bloqueó el bot: insistir no sirve, y se queda anotado
        log.warning("%s bloqueó el bot y no recibe los mensajes del día 1", uid)
    except Exception as e:
        if isinstance(e.__cause__, httpx.ReadTimeout):
            # El mensaje salió y lo que se demoró fue la respuesta de Telegram: casi siempre sí llegó. Si se repitiera,
            # con internet lento la persona lo recibiría cada 15 minutos.
            log.warning("Telegram no confirmó un mensaje del día 1 para %s; no lo repito", uid)
            return
        log.exception("No pude mandarle a %s un mensaje del día 1; lo intento más tarde", uid)
        db.desmarcar_hecho(clave)


async def mandar_a_todos(context, nombre: str, mes: str, armar) -> None:
    """Un mensaje del día 1 para cada cuenta activa. armar(cuenta, mes) devuelve el texto y los botones, o None si a
    esa persona no le toca. Si algo falla con una, las demás igual reciben el suyo."""
    for u in db.usuarios("activo"):
        uid = u["telegram_id"]
        clave = f"{nombre}:{mes}:{uid}"
        try:
            mensaje = None if db.hecho(clave) else armar(u, mes)
            if mensaje:
                await mandar_y_anotar(context, uid, clave, *mensaje)
        except Exception:
            log.exception("No pude armar un mensaje del día 1 para %s; lo intento más tarde", uid)


def texto_reporte(uid: int, mes: str) -> str:
    """El resumen de un mes y, si en la próxima factura de la tarjeta llegan intereses, cuántos."""
    texto = f"🔔 <b>Tu reporte mensual</b>\n\n{reporte_mes(uid, mes)}"
    try:
        proxima = next(iter(por_pagar(uid)), None)
    except Exception:  # sin ese renglón el resumen sirve igual
        log.exception("No pude calcular los intereses de %s para el reporte", uid)
        return texto
    if proxima and proxima["intereses"]:
        texto += f"\n\n💳 En la factura del {dia_largo(proxima['fecha_pago'])} llegan {pesos(proxima['intereses'])} de intereses."
    return texto


def mensaje_reporte(u: dict, mes: str) -> tuple | None:
    # La base anota las horas en UTC, cinco adelante: quien llegó el 31 a las 8 p. m., ahí sale como del 1.
    creado = datetime.datetime.fromisoformat(u["creado"]).replace(tzinfo=datetime.timezone.utc).astimezone(ZONA)
    if not u["reportes"] or db.mes_de(creado) > mes:  # no los quiere, o llegó después de ese mes
        return None
    return texto_reporte(u["telegram_id"], mes), None


def mensaje_topes(u: dict, mes: str) -> tuple:
    """Prepara el mes (trae los topes del anterior si hace falta) y los muestra."""
    db.preparar_mes(u["telegram_id"], mes)
    topes = db.topes(u["telegram_id"], mes)
    if not topes:
        return ("🗓️ <b>¡Nuevo mes!</b> Todavía no tienes topes.\n"
                "Fíjalos así para que te avise si te pasas: /tope comida 300000"), None
    lineas = [f"🗓️ <b>¡Nuevo mes!</b> Tus topes de {nombre_mes(mes)}:", ""]
    lineas += [f"• {esc(t['categoria_nombre'])}: {pesos(t['presupuesto'])}" for t in topes]
    lineas += ["", f"Total: {pesos(sum(t['presupuesto'] for t in topes))}", "Cámbialos con /tope comida 300000"]
    return "\n".join(lineas), None


def mensaje_tasa(u: dict, mes: str) -> tuple | None:
    """La tasa de la tarjeta puede cambiar cada mes. Se le pregunta a quien usa crédito y todavía no la ha escrito."""
    ultima = db.tasa(u["telegram_id"], mes)
    if not db.usa_credito(u["telegram_id"]) or (ultima and ultima["mes"] == mes):
        return None
    texto = "💳 ¿Qué tasa tiene tu tarjeta este mes?"
    if not ultima:  # compró a cuotas, pero nunca ha escrito una tasa
        return f"{texto} Escríbela así: {como_escribir_tasa(mes)}\n{DONDE_TASA}", None
    return (f"{texto} La última fue {porcentaje(ultima['tasa_ea'])} E.A.",
            InlineKeyboardMarkup([[InlineKeyboardButton("Sigue igual", callback_data=f"tasa:igual:{mes}"),
                                   InlineKeyboardButton("Cambió", callback_data=f"tasa:cambio:{mes}")]]))


async def reporte_mensual(context: ContextTypes.DEFAULT_TYPE):
    """Día 1, 8:00 a. m.: el reporte del mes que terminó."""
    await mandar_a_todos(context, "reporte", db.mes_anterior(db.mes_de(hoy())), mensaje_reporte)


async def nuevo_mes(context: ContextTypes.DEFAULT_TYPE):
    """Día 1, 9:00 a. m.: los topes del mes que empieza, y después la pregunta de la tasa."""
    mes = db.mes_de(hoy())
    await mandar_a_todos(context, "aviso_mes", mes, mensaje_topes)
    await mandar_a_todos(context, "tasa", mes, mensaje_tasa)


async def ponerse_al_dia(app) -> None:
    """Manda lo que falte del día 1, si el bot estaba apagado o sin internet a esa hora. Solo del 1 al 3 de cada mes,
    nunca de madrugada, y nunca dos veces lo mismo (cada envío queda anotado)."""
    momento = ahora()
    if momento.day > 3:
        return
    contexto = SimpleNamespace(bot=app.bot)
    if momento.hour >= 8:
        await reporte_mensual(contexto)
    if momento.hour >= 9:
        await nuevo_mes(contexto)


async def ponerse_al_dia_luego(context: ContextTypes.DEFAULT_TYPE):
    """Cada 15 minutos: así lo que no salió por falta de internet sale cuando vuelve."""
    await ponerse_al_dia(context.application)


async def probar_reporte(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """/testreporte: el reporte del mes pasado, como llegaría el día 1."""
    fila = await cuenta(update, context)
    if not es_admin(fila):
        return
    mes = db.mes_anterior(db.mes_de(hoy()))
    await update.message.reply_text(texto_reporte(fila["telegram_id"], mes), parse_mode=HTML)


async def manejar_error(update: object, context: ContextTypes.DEFAULT_TYPE):
    """Lo que nadie más atrapó. Si venía de un mensaje, la persona se entera en vez de quedarse esperando."""
    error = context.error
    if isinstance(error, Conflict):
        log.error("Otro programa está usando el mismo token de Telegram: deja un solo bot prendido "
                  "(revisa con: pgrep -af bot.py)")
        return
    if update is None and isinstance(error, NetworkError):
        log.warning("Sin conexión con Telegram, sigo intentando: %s", error)
        return
    log.error("Error no controlado", exc_info=error)
    mensaje = getattr(update, "message", None)
    if mensaje is not None:
        try:
            await mensaje.reply_text("⚠️ Algo falló con tu último mensaje. Antes de repetirlo, mira /gastos "
                                     "por si alcanzó a quedar guardado.")
        except TelegramError as e:
            log.warning("Tampoco pude avisarle a la persona: %s", e)


async def al_iniciar(app):
    comandos = [
        BotCommand("mes", "Cómo vas este mes"),
        BotCommand("tope", "Tus topes del mes"),
        BotCommand("plan", "Tu plan: cuánto ahorras y qué falta"),
        BotCommand("unir", "Unir un gasto con algo de tu plan"),
        BotCommand("mover", "Pasar algo de tu plan para otra fecha"),
        BotCommand("gastos", "Tus últimos movimientos"),
        BotCommand("corregir", "Arreglar un movimiento sin borrarlo"),
        BotCommand("borrar", "Borrar un movimiento por su ID"),
        BotCommand("cuotas", "A cuántas cuotas fue un gasto"),
        BotCommand("tarjeta", "Cuánto va tu próxima factura"),
        BotCommand("tasa", "La tasa de tu tarjeta"),
        BotCommand("categorias", "Las categorías y sus claves"),
        BotCommand("exportar", "Tus movimientos en Excel"),
        BotCommand("gasto", "Registrar un gasto sin IA"),
        BotCommand("start", "Ayuda"),
    ]
    if DASHBOARD_URL:
        comandos.insert(-1, BotCommand("dashboard", "Un código para entrar al dashboard"))  # antes de «Ayuda»
    await app.bot.set_my_commands(comandos)
    try:
        ARCHIVO_LISTO.write_text(str(os.getpid()))  # para actualizar.sh: "arranqué y hablé con Telegram"
    except OSError:
        log.warning("No pude escribir %s", ARCHIVO_LISTO)


# ============================================================================ encendido

class RegistroSinToken(logging.Formatter):
    """Tapa el token en lo que va al registro: si Telegram lo rechaza, la librería lo escribe completo."""

    def format(self, record: logging.LogRecord) -> str:
        return UN_TOKEN.sub("<token>", super().format(record))


class Escucha(HTTPXRequest):
    """Lo que usa la librería para preguntarle a Telegram si hay mensajes nuevos. Si Telegram rechaza el token, aunque
    sea una sola vez, deja de preguntar para siempre: el bot queda prendido, pero sordo, y systemd no se entera. Así lo
    toma como una falla de la red, y vuelve a preguntar."""

    async def do_request(self, *args, **kwargs):
        codigo, respuesta = await super().do_request(*args, **kwargs)
        if codigo in (401, 404):
            raise NetworkError(f"Telegram rechazó el token (error {codigo})")
        return codigo, respuesta


def main():
    os.umask(0o077)  # los archivos que cree el bot, como la base, solo los puede leer su usuario
    salida = logging.StreamHandler()
    salida.setFormatter(RegistroSinToken("%(asctime)s %(levelname)s %(name)s: %(message)s"))
    logging.basicConfig(level=logging.WARNING, handlers=[salida])
    logging.getLogger("ia_gemini").setLevel(logging.INFO)
    logging.getLogger("bot").setLevel(logging.INFO)
    # Si Telegram manda una respuesta cortada, la librería la anota completa, con los mensajes de la gente. La falla
    # igual se sabe: también lanza un error, que no trae ese texto.
    logging.getLogger("telegram.request").setLevel(logging.CRITICAL)
    if not TOKEN or not ADMIN_ID:
        raise SystemExit("Falta TELEGRAM_TOKEN o MI_TELEGRAM_ID en el archivo .env")
    db.preparar(ADMIN_ID, os.getenv("MI_NOMBRE", "").strip() or "Admin")

    app = (ApplicationBuilder().token(TOKEN).get_updates_request(Escucha(connection_pool_size=1))
           .post_init(al_iniciar).build())
    solo_nuevos = filters.UpdateType.MESSAGE & filters.ChatType.PRIVATE  # nada de grupos: tus finanzas son privadas
    app.add_handler(CommandHandler("start", start, filters=solo_nuevos))
    app.add_handler(CommandHandler("ayuda", start, filters=solo_nuevos))
    app.add_handler(CommandHandler("gasto", registrar_gasto, filters=solo_nuevos))
    app.add_handler(CommandHandler("gastos", ver_gastos, filters=solo_nuevos))
    app.add_handler(CommandHandler("corregir", corregir, filters=solo_nuevos))
    app.add_handler(CommandHandler("borrar", borrar_gasto, filters=solo_nuevos))
    app.add_handler(CommandHandler("cuotas", fijar_cuotas, filters=solo_nuevos))
    app.add_handler(CommandHandler("tarjeta", ver_tarjeta, filters=solo_nuevos))
    app.add_handler(CommandHandler("tasa", fijar_tasa, filters=solo_nuevos))
    app.add_handler(CommandHandler("resumen", resumen, filters=solo_nuevos))
    app.add_handler(CommandHandler("mes", consultar_mes, filters=solo_nuevos))
    app.add_handler(CommandHandler("tope", fijar_tope, filters=solo_nuevos))
    app.add_handler(CommandHandler("plan", ver_plan, filters=solo_nuevos))
    app.add_handler(CommandHandler("unir", unir_gasto, filters=solo_nuevos))
    app.add_handler(CommandHandler("mover", mover, filters=solo_nuevos))
    app.add_handler(CommandHandler("categorias", ver_categorias, filters=solo_nuevos))
    app.add_handler(CommandHandler("exportar", exportar_excel, filters=solo_nuevos))
    app.add_handler(CommandHandler("dashboard", dar_codigo, filters=solo_nuevos))
    app.add_handler(CommandHandler("turno", registrar_turno, filters=solo_nuevos))
    app.add_handler(CommandHandler("usuarios", ver_usuarios, filters=solo_nuevos))
    app.add_handler(CommandHandler("aprobar", aprobar, filters=solo_nuevos))
    app.add_handler(CommandHandler("rechazar", rechazar, filters=solo_nuevos))
    app.add_handler(CommandHandler("testreporte", probar_reporte, filters=solo_nuevos))
    app.add_handler(CallbackQueryHandler(responder_acceso, pattern=r"^acceso:"))
    app.add_handler(CallbackQueryHandler(responder_medio, pattern=r"^medio:"))
    app.add_handler(CallbackQueryHandler(responder_gasto_normal, pattern=r"^gasto:"))
    app.add_handler(CallbackQueryHandler(responder_cuotas, pattern=r"^cuotas:"))
    app.add_handler(CallbackQueryHandler(responder_tarjeta, pattern=r"^tarjeta:"))
    app.add_handler(CallbackQueryHandler(responder_completar, pattern=r"^completar:"))
    app.add_handler(CallbackQueryHandler(responder_dato, pattern=r"^dato:"))
    app.add_handler(CallbackQueryHandler(responder_tasa, pattern=r"^tasa:"))
    app.add_handler(CallbackQueryHandler(responder_plan, pattern=r"^plan:"))
    app.add_handler(CallbackQueryHandler(responder_mes_plan, pattern=r"^verplan:"))
    app.add_handler(CallbackQueryHandler(responder_unir, pattern=r"^unir:"))
    app.add_handler(CallbackQueryHandler(responder_otros, pattern=r"^otros:"))
    app.add_handler(CallbackQueryHandler(responder_cierre, pattern=r"^cierre:"))
    app.add_handler(CallbackQueryHandler(responder_al_dia, pattern=r"^aldia$"))
    app.add_handler(CallbackQueryHandler(responder_grupo, pattern=r"^grupo:"))
    app.add_handler(CallbackQueryHandler(responder_ver, pattern=r"^ver:"))
    app.add_handler(CallbackQueryHandler(responder_revision, pattern=r"^rev:"))
    app.add_handler(CallbackQueryHandler(responder_completo, pattern=r"^(com|fal):"))
    app.add_handler(CallbackQueryHandler(responder_deshacer, pattern=r"^des:"))
    app.add_handler(CallbackQueryHandler(responder_correccion, pattern=r"^cor:"))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND & solo_nuevos, procesar_texto))
    app.add_handler(MessageHandler(filters.VOICE & solo_nuevos, procesar_audio))
    # block=False: no hay que esperar a que termine para atender el siguiente mensaje
    app.add_handler(MessageHandler(filters.Document.ALL & solo_nuevos, recibir_plan, block=False))
    app.add_error_handler(manejar_error)

    # Si el bot está ocupado justo a esa hora, la tarea igual corre dentro de la hora siguiente.
    tolerancia = {"misfire_grace_time": 3600, "coalesce": True}
    app.job_queue.run_monthly(reporte_mensual, when=datetime.time(8, 0, tzinfo=ZONA), day=1, job_kwargs=tolerancia)
    app.job_queue.run_monthly(nuevo_mes, when=datetime.time(9, 0, tzinfo=ZONA), day=1, job_kwargs=tolerancia)
    # La primera vez, minuto y medio después de arrancar y no antes: así alcanza a leer los mensajes que llegaron
    # mientras estaba apagado, que pueden ser gastos del mes que terminó.
    app.job_queue.run_repeating(ponerse_al_dia_luego, interval=15 * 60, first=90, job_kwargs=tolerancia)

    log.info("¡Bot v2 encendido y escuchando a Telegram!")
    # Pedir todos los tipos de actualización: Telegram recuerda la última lista que se le pidió,
    # y si alguna vez quedó sin los botones (callback_query), estos se quedan cargando.
    try:
        app.run_polling(allowed_updates=Update.ALL_TYPES)
    except InvalidToken:  # el error de la librería trae el token completo; este no
        raise SystemExit("Telegram rechazó el token: revisa TELEGRAM_TOKEN en el archivo .env") from None


if __name__ == "__main__":
    main()
