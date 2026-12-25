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
#   * El día 1 manda el reporte del mes que terminó y trae los topes del mes anterior. Si el bot
#     estaba apagado o sin internet, lo intenta otra vez más tarde.
#   * Los turnos de trabajo van a una hoja de Google Sheets (solo el administrador).
#
# "Hoy" es siempre la fecha en Colombia en que se mandó el mensaje, aunque el bot lo lea después.
# =============================================================================
from __future__ import annotations

import datetime
import html
import logging
import math
import os
import re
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

TOKEN = os.getenv("TELEGRAM_TOKEN")
ADMIN_ID = int(os.getenv("MI_TELEGRAM_ID", "0") or 0)
NOMBRE_HOJA = os.getenv("HOJA_NOMINA", "").strip() or "Nomina"   # tu archivo de nómina en Google Drive
PESTANA_NOMINA = "Registro_Bot"
ZONA = ZoneInfo("America/Bogota")
HTML = ParseMode.HTML
PREGUNTA_MEDIO = "¿Cómo lo pagaste?"
PREGUNTA_CUOTAS = "💳 Crédito. ¿A cuántas cuotas?"
DONDE_TASA = "Sale en el extracto como tasa efectiva anual (E.A.)."
PAGO_TARJETA = "Pago de tarjeta"  # la descripción, si no hay otra
MAX_DESCRIPCION = 200       # letras; más largo no cabe en los mensajes de Telegram
MAX_TRANSCRIPCION = 500     # letras de una nota de voz que se muestran de vuelta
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
    if not math.isfinite(numero) or not minimo_ok or numero > ia_gemini.MONTO_MAXIMO:
        raise ValueError("monto fuera de rango")
    return numero


def leer_id(texto: str) -> int:
    """'45' -> 45. Un número que no le cabe a SQLite se vuelve 0, que no es el ID de nada: así el bot responde
    «no lo encontré» en vez de dañarse."""
    if not re.fullmatch(r"[0-9]+", texto):
        raise ValueError("no es un ID")
    return int(texto) if len(texto) <= 18 else 0


def leer_mes(args: list[str], actual: datetime.date) -> str:
    """'' -> mes actual; '11' -> noviembre más reciente; '2 2027' o '2 27' -> febrero de 2027.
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
        "/gastos – tus últimos movimientos\n"
        "/borrar 12 – borra el movimiento 12\n"
        "/cuotas 12 3 – el gasto 12 fue con crédito, a 3 cuotas; /cuotas 12 0 se las quita\n"
        "/tasa – la tasa de tu tarjeta; /tasa 29,1 la cambia\n"
        "/categorias – las categorías y sus claves\n"
        "/exportar – todos tus movimientos en Excel\n"
        "/gasto 15000 comida Almuerzo – registrar sin IA"
    )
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

def teclado_medio(mov_id: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup([[
        InlineKeyboardButton("💳 Crédito", callback_data=f"medio:{mov_id}:tarjeta"),
        InlineKeyboardButton("🏦 Débito", callback_data=f"medio:{mov_id}:debito"),
        InlineKeyboardButton("💵 Efectivo", callback_data=f"medio:{mov_id}:efectivo"),
    ]])


async def revisar_tope(context: ContextTypes.DEFAULT_TYPE, uid: int, categoria: str, mes: str) -> list[str]:
    """Línea con cómo va el tope de la categoría y, una sola vez por mes, dos alertas: al llegar al 80 % y
    al pasarse. Gastar justo lo planeado (un pago fijo, como el de la casa) no es una alarma."""
    nombre = cats.nombre(categoria)
    if mes == db.mes_de(hoy()):
        db.preparar_mes(uid, mes)  # por si el día 1 el bot estaba apagado y no trajo los topes
    limite = db.tope(uid, mes, categoria)
    gastado = db.gastado(uid, mes, categoria)
    if limite is None:
        if db.tiene_topes(uid, mes):
            return [f"ℹ️ {esc(nombre)} no tiene tope en {nombre_mes(mes)}: queda como gasto fuera del plan."]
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
    return [f"🎯 {esc(nombre)}: llevas {pesos(gastado)} de {pesos(limite)} ({pct:.0f} %)."]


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
    """Muestra lo que quedó guardado, revisa el tope y pregunta lo que falte: el medio de pago o las cuotas.
    El movimiento YA está en la base: pase lo que pase con Telegram, aquí nunca se dice que no."""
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
            lineas.append(f"\n⚠️ El monto parece muy bajo. Si querías decir miles, bórralo con /borrar {mov_id} "
                          "y escríbelo de nuevo.")
        if datos["tipo"] == "gasto":
            extra = await revisar_tope(context, uid, datos["categoria"], db.mes_de(datos["fecha"]))
            if extra:
                lineas.append("")
                lineas.extend(extra)

        pregunta = teclado = None
        if datos["tipo"] == "gasto" and not medio:
            pregunta, teclado = PREGUNTA_MEDIO, teclado_medio(mov_id)
        elif con_credito and not datos["cuotas"]:
            pregunta, teclado = PREGUNTA_CUOTAS, teclado_cuotas(mov_id)
        if pregunta:  # siempre de última: responder un botón la cambia por la respuesta
            lineas.append(f"\n{pregunta}")
            respaldo += f"\n\n{pregunta}"
    except Exception:
        log.exception("Guardé el movimiento %s, pero falló el resumen", mov_id)
        await editar(mensaje, respaldo, respaldo)
        return
    await editar(mensaje, "\n".join(lineas), respaldo, parse_mode=HTML, reply_markup=teclado)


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
    """Pone la respuesta donde estaba la pregunta, que siempre va de última en el mensaje."""
    # De los mensajes muy viejos ya no llega el texto: ahí solo se puede decir de qué movimiento se habla.
    texto = getattr(consulta.message, "text_html", None) or f"ID {mov_id}\n{pregunta}"
    antes, estaba, _ = texto.rpartition(pregunta)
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

def teclado_cuotas(mov_id: int) -> InlineKeyboardMarkup:
    def boton(texto) -> InlineKeyboardButton:
        return InlineKeyboardButton(str(texto), callback_data=f"cuotas:{mov_id}:{str(texto).lower()}")
    return InlineKeyboardMarkup([[boton(n) for n in (1, 2, 3, 6)], [boton(n) for n in (12, 24, 36, "Otro")]])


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
        ejemplo = f"Por ejemplo, para 10: /cuotas {mov_id} 10"
        if compra["sin_interes"]:
            ejemplo += " sin interes"
        else:
            ejemplo += f"\nSi es una promoción: /cuotas {mov_id} 10 sin interes"
        await contestar(consulta)
        await cambiar_pregunta(context, consulta, mov_id, PREGUNTA_CUOTAS, f"{PREGUNTA_CUOTAS}\n{ejemplo}",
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
    lineas.append("\n🗑️ Para borrar uno: /borrar ID")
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
        await update.message.reply_text("❌ No encontré un movimiento tuyo con ese ID. Usa /gastos para ver los números.")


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
        plan = sum(t["presupuesto"] for t in topes)
        lineas.append(f"🎯 Plan del mes: {pesos(plan)} · usado {gastos / plan * 100:.0f} %")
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
        total_plan = sum(t["presupuesto"] for t in topes)
        lineas += ["", f"Total: {pesos(total_plan)}",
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


def mensaje_reporte(u: dict, mes: str) -> tuple | None:
    # La base anota las horas en UTC, cinco adelante: quien llegó el 31 a las 8 p. m., ahí sale como del 1.
    creado = datetime.datetime.fromisoformat(u["creado"]).replace(tzinfo=datetime.timezone.utc).astimezone(ZONA)
    if not u["reportes"] or db.mes_de(creado) > mes:  # no los quiere, o llegó después de ese mes
        return None
    return f"🔔 <b>Tu reporte mensual</b>\n\n{reporte_mes(u['telegram_id'], mes)}", None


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
    await update.message.reply_text(f"🔔 <b>Tu reporte mensual</b>\n\n{reporte_mes(fila['telegram_id'], mes)}",
                                    parse_mode=HTML)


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
    await app.bot.set_my_commands([
        BotCommand("mes", "Cómo vas este mes"),
        BotCommand("tope", "Tus topes del mes"),
        BotCommand("gastos", "Tus últimos movimientos"),
        BotCommand("borrar", "Borrar un movimiento por su ID"),
        BotCommand("cuotas", "A cuántas cuotas fue un gasto"),
        BotCommand("tasa", "La tasa de tu tarjeta"),
        BotCommand("categorias", "Las categorías y sus claves"),
        BotCommand("exportar", "Tus movimientos en Excel"),
        BotCommand("gasto", "Registrar un gasto sin IA"),
        BotCommand("start", "Ayuda"),
    ])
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
    app.add_handler(CommandHandler("borrar", borrar_gasto, filters=solo_nuevos))
    app.add_handler(CommandHandler("cuotas", fijar_cuotas, filters=solo_nuevos))
    app.add_handler(CommandHandler("tasa", fijar_tasa, filters=solo_nuevos))
    app.add_handler(CommandHandler("resumen", resumen, filters=solo_nuevos))
    app.add_handler(CommandHandler("mes", consultar_mes, filters=solo_nuevos))
    app.add_handler(CommandHandler("tope", fijar_tope, filters=solo_nuevos))
    app.add_handler(CommandHandler("categorias", ver_categorias, filters=solo_nuevos))
    app.add_handler(CommandHandler("exportar", exportar_excel, filters=solo_nuevos))
    app.add_handler(CommandHandler("turno", registrar_turno, filters=solo_nuevos))
    app.add_handler(CommandHandler("usuarios", ver_usuarios, filters=solo_nuevos))
    app.add_handler(CommandHandler("aprobar", aprobar, filters=solo_nuevos))
    app.add_handler(CommandHandler("rechazar", rechazar, filters=solo_nuevos))
    app.add_handler(CommandHandler("testreporte", probar_reporte, filters=solo_nuevos))
    app.add_handler(CallbackQueryHandler(responder_acceso, pattern=r"^acceso:"))
    app.add_handler(CallbackQueryHandler(responder_medio, pattern=r"^medio:"))
    app.add_handler(CallbackQueryHandler(responder_gasto_normal, pattern=r"^gasto:"))
    app.add_handler(CallbackQueryHandler(responder_cuotas, pattern=r"^cuotas:"))
    app.add_handler(CallbackQueryHandler(responder_tasa, pattern=r"^tasa:"))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND & solo_nuevos, procesar_texto))
    app.add_handler(MessageHandler(filters.VOICE & solo_nuevos, procesar_audio))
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
