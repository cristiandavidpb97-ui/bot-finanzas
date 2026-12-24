"""Pruebas del bot con mensajes de Telegram simulados.

No se conectan a Telegram, a Gemini ni a Google, y no tocan tu finanzas.db: cada grupo usa una base
temporal con datos inventados. Tampoco dependen del día en que se corren. Desde la carpeta del bot:

    ./venv/bin/python pruebas/pruebas_bot.py
"""
import asyncio
import atexit
import contextlib
import datetime
import io
import itertools
import logging
import os
import shutil
import sqlite3
import sys
import tempfile
import traceback
from types import SimpleNamespace
from unittest.mock import AsyncMock, MagicMock, patch

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TMP = tempfile.mkdtemp(prefix="pruebas_bot_")
tempfile.tempdir = TMP  # los archivos temporales del bot también van aquí
atexit.register(shutil.rmtree, TMP, True)
# Todo lo que el .env de verdad podría cambiar se fija aquí. Las claves van en blanco: así ninguna
# prueba puede llamar a Gemini de verdad.
os.environ.update(DB_PATH=os.path.join(TMP, "inicial.db"), TELEGRAM_TOKEN="123:ABC", MI_TELEGRAM_ID="111111111",
                  MI_NOMBRE="Admin", HOJA_NOMINA="Nomina de prueba", PISTAS="mascota: Luna; inventada: x",
                  GEMINI_API_KEY="", GOOGLE_API_KEY="", GEMINI_MODEL="", GEMINI_THINKING="auto")
os.chdir(TMP)
sys.path.insert(0, RAIZ)

import gspread  # noqa: E402
import openpyxl  # noqa: E402
from google.genai import errors, types  # noqa: E402
from telegram.error import BadRequest, Conflict, NetworkError, TimedOut  # noqa: E402
from telegram.ext import CallbackQueryHandler, CommandHandler  # noqa: E402

import bot  # noqa: E402
import categorias as cats  # noqa: E402
import db  # noqa: E402
import ia_gemini  # noqa: E402
import probar_ia  # noqa: E402

ADMIN, ANA, LAURA = 111111111, 222222222, 333333333
FALLAS = []
_numero = itertools.count(1)


# ------------------------------------------------------------------------------ herramientas

def revisar(condicion, descripcion):
    print(("  ok  " if condicion else "  FALLA ") + descripcion)
    if not condicion:
        FALLAS.append(descripcion)


def rechaza(error, funcion, *args, **kwargs):
    """True si la función lanza ese error."""
    try:
        funcion(*args, **kwargs)
    except error:
        return True
    return False


def dia(anio, mes, d, hora=12, minuto=0):
    """Hace que para el bot sea ese día y esa hora en Colombia."""
    return patch.object(bot, "ahora", return_value=datetime.datetime(anio, mes, d, hora, minuto, tzinfo=bot.ZONA))


def base_nueva():
    """Base limpia con el administrador y Ana, un plan pequeño y unos gastos de noviembre y diciembre."""
    os.environ["DB_PATH"] = os.path.join(TMP, f"base_{next(_numero)}.db")
    db.preparar(ADMIN, "Admin")
    db.registrar_pendiente(ANA, "Ana Prueba")
    db.cambiar_estado(ANA, "activo")
    with db.conectar() as con:  # llegaron en noviembre, sin importar cuándo se corran las pruebas
        con.execute("UPDATE usuarios SET creado = '2026-11-01 12:00:00'")
    for mes, categoria, monto in [("2026-12", "aportes_casa", 400000), ("2026-12", "comida", 50000),
                                  ("2026-12", "salidas", 200000), ("2027-01", "aportes_casa", 400000)]:
        db.fijar_tope(ADMIN, mes, categoria, monto)
    db.agregar_movimiento(ADMIN, "2026-11-20", "gasto", "comida", 20000, "Corrientazo", "efectivo")
    db.agregar_movimiento(ADMIN, "2026-12-05", "gasto", "comida", 50000, "Mercado", "debito")
    db.agregar_movimiento(ADMIN, "2026-12-10", "gasto", "regalos", 30000, "Regalo", "efectivo")


class Enviado:
    """Un mensaje que mandó el bot."""

    def __init__(self, texto, kw):
        self.text, self.kw, self.message_id = texto, kw, next(_numero)
        self.edit_text = AsyncMock(side_effect=self._editar)
        self.delete = AsyncMock()

    async def _editar(self, texto, **kw):
        if len(texto) > 4096:  # el límite de Telegram
            raise BadRequest("Message is too long")
        self.text, self.kw = texto, kw

    @property
    def text_html(self):
        return self.text


def mensaje(texto):
    m = SimpleNamespace(text=texto, date=datetime.datetime(2026, 12, 18, 15, 0, tzinfo=datetime.timezone.utc),
                        enviados=[], reply_document=AsyncMock())

    async def reply_text(t, **kw):
        if len(t) > 4096:
            raise BadRequest("Message is too long")
        m.enviados.append(Enviado(t, kw))
        return m.enviados[-1]
    m.reply_text = reply_text
    return m


def persona(uid, nombre, usuario=None):
    return SimpleNamespace(id=uid, first_name=nombre, full_name=f"{nombre} Prueba", username=usuario)


def escribe(texto, uid=ADMIN, nombre=None):
    """Update de alguien que escribe un mensaje."""
    m = mensaje(texto)
    nombre = nombre or {ADMIN: "Admin", ANA: "Ana"}.get(uid, "Laura")
    return SimpleNamespace(effective_user=persona(uid, nombre), effective_message=m, message=m, callback_query=None)


def toca(data, uid=ADMIN, texto_html="", contesta=None):
    """Update de alguien que toca un botón. 'contesta' puede ser un error de Telegram al contestar."""
    q = SimpleNamespace(data=data, from_user=persona(uid, "Alguien"), answer=AsyncMock(side_effect=contesta),
                        edit_message_text=AsyncMock(), message=SimpleNamespace(text_html=texto_html))
    return SimpleNamespace(effective_user=q.from_user, effective_message=q.message, message=None, callback_query=q)


def botones(enviado):
    """Los botones de un mensaje, fila por fila: {texto: datos}."""
    return [{b.text: b.callback_data for b in fila} for fila in enviado.kw["reply_markup"].inline_keyboard]


def toca_boton(enviado, uid=ADMIN, contesta=None, boton=None):
    """Alguien toca un botón de un mensaje que mandó el bot: el que dice eso o, si no, el primero."""
    datos = {texto: data for fila in botones(enviado) for texto, data in fila.items()}
    b = toca(datos[boton or next(iter(datos))], uid, contesta=contesta)
    b.callback_query.message, b.callback_query.edit_message_text = enviado, enviado.edit_text
    return b


def contexto(*args, falla=None):
    """Contexto con los argumentos del comando. 'falla' es un error de Telegram al mandar mensajes aparte."""
    return SimpleNamespace(args=list(args), error=None,
                           bot=SimpleNamespace(send_message=AsyncMock(side_effect=falla), get_file=AsyncMock()))


def avisos(c):
    """Textos que el bot mandó por fuera de la respuesta (alertas, bienvenida, reportes)."""
    return [a.args[1] for a in c.bot.send_message.await_args_list]


def entiende(**cambios):
    """Lo que Gemini habría entendido. Reemplaza a interpretar_texto o interpretar_audio."""
    datos = {"tipo": "gasto", "categoria": "comida", "monto": 18000.0, "descripcion": "Almuerzo",
             "fecha": "2026-12-18", "medio_pago": None, "cuotas": None, "sin_interes": False, "transcripcion": ""}
    return AsyncMock(return_value=datos | cambios)


def registro(**cambios):
    """La respuesta de Gemini tal como llega, antes de que ia_gemini la revise."""
    datos = {"es_registro": True, "tipo": "gasto", "categoria": "comida", "monto": 8000, "descripcion": "pan",
             "fecha": "2026-12-18", "medio_pago": "ninguno", "transcripcion": ""}
    return ia_gemini.Registro(**(datos | cambios))


def gemini_contesta(**cambios):
    """Un Gemini de mentira que contesta eso. A diferencia de entiende(), sí pasa por la revisión de ia_gemini."""
    generar = AsyncMock(return_value=SimpleNamespace(parsed=registro(**cambios), text=""))
    cliente = SimpleNamespace(aio=SimpleNamespace(models=SimpleNamespace(generate_content=generar)))
    return patch.object(ia_gemini, "_get_cliente", return_value=cliente)


async def manda(uid=ADMIN, c=None, **cambios):
    """Alguien escribe un gasto y Gemini lo entiende así. Devuelve (lo que respondió el bot, avisos)."""
    c = c or contexto()
    u = escribe("un gasto", uid)
    with patch.object(ia_gemini, "interpretar_texto", entiende(**cambios)):
        await bot.procesar_texto(u, c)
    return u.message.enviados[0], avisos(c)


async def dice(frase, uid=ADMIN, **gemini):
    """Alguien escribe esa frase y Gemini contesta eso, bien o mal. Devuelve lo que respondió el bot."""
    u = escribe(frase, uid)
    with gemini_contesta(**gemini):
        await bot.procesar_texto(u, contexto())
    return u.message.enviados[0]


async def comando(funcion, orden="", uid=ADMIN):
    """Alguien escribe un comando con esos argumentos. Devuelve el texto que respondió el bot."""
    u = escribe("/comando", uid)
    await funcion(u, contexto(*orden.split()))
    return u.message.enviados[-1].text


# ------------------------------------------------------------------------------ pruebas

async def prueba_utilidades():
    revisar(bot.pesos(1268800) == "$1.268.800" and bot.pesos(-5000) == "−$5.000", "pesos con puntos de miles")
    buenos = {"300.000": 300000, "15k": 15000, "20mil": 20000, "2.5k": 2500, "1,5 mil": 1500, "1.268.800": 1268800,
              "$18.500": 18500, "18000": 18000}
    revisar(all(bot.leer_monto(t) == v for t, v in buenos.items()), "leer_monto con puntos, k, mil y decimales de miles")
    malos = ["nan", "inf", "1e400", "0", "-5", "2.5", "1,5", "abc", "", "15kk", "99999999999"]
    revisar(all(rechaza(ValueError, bot.leer_monto, t) for t in malos),
            "leer_monto rechaza nan, 0, negativos, decimales sin «mil» y cifras absurdas")
    revisar(bot.leer_monto("0", permitir_cero=True) == 0, "el 0 solo sirve para quitar un tope")
    with dia(2027, 1, 10):
        revisar(bot.leer_mes([]) == "2027-01" and bot.leer_mes(["12"]) == "2026-12"
                and bot.leer_mes(["2", "2027"]) == "2027-02" and bot.leer_mes(["2", "27"]) == "2027-02",
                "leer_mes elige el año correcto y entiende «2 27»")
        revisar(all(rechaza(ValueError, bot.leer_mes, a) for a in (["0"], ["13"], ["x"], ["2", "202"], ["2", "99999"])),
                "leer_mes rechaza meses y años que no existen")
    revisar(cats.buscar("gasolina") == "gasolina" and cats.buscar("Casa") == "aportes_casa"
            and cats.buscar("drogueria") == "salud" and cats.buscar("xyz") is None and cats.buscar("") is None,
            "buscar categorías por parte del nombre y sin tildes")


async def prueba_base():
    base_nueva()
    with db.conectar() as con:
        revisar(db.version(con) == db.VERSION and con.execute("SELECT COUNT(*) FROM categorias").fetchone()[0] == 22,
                "la base nueva queda con su versión y las 22 categorías")
        revisar(con.execute("PRAGMA journal_mode").fetchone()[0] == "wal", "modo WAL: se puede leer mientras el bot escribe")

    ruta = os.path.join(TMP, "v1.db")
    con = sqlite3.connect(ruta)  # base de la versión 1: la misma tabla, sin cuentas y sin número de versión
    con.execute("CREATE TABLE transacciones (id INTEGER PRIMARY KEY, fecha TEXT, tipo TEXT, subtipo TEXT, monto REAL, "
                "descripcion TEXT)")
    con.commit()
    con.close()
    revisar(rechaza(RuntimeError, db.preparar, 1, "X", ruta), "una base de la versión 1 pide migrarla")

    # Una base ya en uso, con una vista vieja y un número de versión más nuevo
    with db.conectar() as con:
        con.execute("DROP VIEW v_presupuesto_mes")
        con.execute("CREATE VIEW v_presupuesto_mes AS SELECT 1 AS vieja")
        con.execute("PRAGMA user_version = 9")
    antes = len(db.ultimos(ADMIN, 99))
    db.preparar(ADMIN, "Admin")
    with db.conectar() as con:
        filas = {f["categoria"]: dict(f) for f in con.execute(
            "SELECT * FROM v_presupuesto_mes WHERE usuario_id = ? AND mes = '2026-12'", (ADMIN,))}
        revisar(db.version(con) == 9 and len(db.ultimos(ADMIN, 99)) == antes,
                "al encender pone al día las vistas, sin tocar los datos ni bajar la versión")
    revisar(filas["regalos"]["presupuesto"] == 0 and filas["regalos"]["gastado"] == 30000 and filas["regalos"]["pct"] is None,
            "v_presupuesto_mes también trae los gastos sin tope")
    revisar(filas["comida"]["gastado"] == 50000 and filas["comida"]["pct"] == 100.0
            and filas["salidas"]["gastado"] == 0 and filas["salidas"]["restante"] == 200000,
            "v_presupuesto_mes suma bien lo gastado, lo que resta y el porcentaje")
    revisar([t["categoria"] for t in db.topes(ADMIN, "2026-12")] == ["aportes_casa", "comida", "salidas"],
            "topes() solo trae las categorías con tope")
    otra = os.path.join(TMP, "otra.db")
    with patch.dict(os.environ, DB_PATH=otra):
        revisar(db.ruta_base() == otra, "DB_PATH se lee en cada conexión (sirve aunque venga del .env)")

    db.preparar(LAURA, "Laura")  # como si cambiaras MI_TELEGRAM_ID
    revisar(db.usuario(ADMIN)["rol"] == "usuario" and db.usuario(LAURA)["rol"] == "admin", "un solo administrador: el del .env")


async def prueba_acceso():
    base_nueva()
    u = escribe("hola", LAURA)
    await bot.procesar_texto(u, contexto())
    revisar("Escribe /start" in u.message.enviados[0].text, "a una persona desconocida le pide /start")

    u, c = escribe("/start", LAURA), contexto(falla=TimedOut("lento"))
    await bot.start(u, c)
    revisar(db.usuario(LAURA)["estado"] == "pendiente" and "no pude avisarle" in u.message.enviados[0].text,
            "/start deja la cuenta pendiente y, si Telegram falla, dice que el administrador no se enteró")
    u, c = escribe("/start", LAURA), contexto()
    await bot.start(u, c)
    revisar(c.bot.send_message.await_args.args[0] == ADMIN
            and f"acceso:si:{LAURA}" in str(c.bot.send_message.await_args.kwargs["reply_markup"]),
            "con el siguiente /start, al administrador sí le llegan los botones")
    c = contexto()
    await bot.start(escribe("/start", LAURA), c)
    revisar(not avisos(c), "si ya le llegó la solicitud, no se la manda otra vez")

    u = escribe("almuerzo 10 mil", LAURA)
    await bot.procesar_texto(u, contexto())
    revisar("pendiente" in u.message.enviados[0].text and not db.ultimos(LAURA), "con la cuenta pendiente no se puede registrar")
    b = toca(f"acceso:si:{LAURA}", LAURA)
    await bot.responder_acceso(b, contexto())
    revisar(db.usuario(LAURA)["estado"] == "pendiente" and b.callback_query.answer.await_count == 1
            and not b.callback_query.edit_message_text.await_count, "nadie se aprueba solo")
    b = toca("acceso:si:abc")
    await bot.responder_acceso(b, contexto())
    revisar(b.callback_query.answer.await_count == 1, "un botón con datos raros deja de cargar y no rompe nada")

    b, c = toca(f"acceso:si:{LAURA}", contesta=BadRequest("Query is too old and response timeout expired")), contexto()
    await bot.responder_acceso(b, c)
    revisar(db.usuario(LAURA)["estado"] == "activo" and c.bot.send_message.await_args.args[0] == LAURA
            and "Ya tienes acceso" in avisos(c)[0], "aprobar sirve aunque el toque sea de cuando el bot estaba apagado")
    u, c = escribe("/aprobar"), contexto(str(LAURA))
    await bot.aprobar(u, c)
    revisar("ya estaba aprobada" in u.message.enviados[0].text and not avisos(c), "aprobar dos veces no repite la bienvenida")
    u = escribe("/rechazar")
    await bot.rechazar(u, contexto(str(LAURA)))
    revisar("Rechazaste" in u.message.enviados[0].text and db.usuario(LAURA)["estado"] == "rechazado", "/rechazar ID")
    u = escribe("hola", LAURA)
    await bot.procesar_texto(u, contexto())
    await bot.start(u, contexto())
    revisar(not u.message.enviados, "a una cuenta rechazada no le contesta")
    b, c = toca(f"acceso:si:{LAURA}"), contexto()
    b.callback_query.edit_message_text = AsyncMock(side_effect=TimedOut("lento"))
    await bot.responder_acceso(b, c)
    revisar(db.usuario(LAURA)["estado"] == "activo" and "Ya tienes acceso" in avisos(c)[0],
            "si falla la confirmación al administrador, la persona aprobada igual se entera")

    u = escribe("/aprobar")
    await bot.aprobar(u, contexto())
    revisar("Uso" in u.message.enviados[0].text, "/aprobar sin ID explica el uso")
    u = escribe("/aprobar")
    await bot.aprobar(u, contexto("999"))
    revisar("No encontré" in u.message.enviados[0].text, "/aprobar con un ID desconocido")
    u = escribe("/rechazar")
    await bot.rechazar(u, contexto(str(ADMIN)))
    revisar("administrador" in u.message.enviados[0].text and db.usuario(ADMIN)["estado"] == "activo",
            "el administrador no se puede rechazar a sí mismo")
    for nombre, comando, args in [("/aprobar", bot.aprobar, [str(ANA)]), ("/rechazar", bot.rechazar, [str(ADMIN)]),
                                  ("/usuarios", bot.ver_usuarios, []), ("/turno", bot.registrar_turno, ["HED", "2"]),
                                  ("/testreporte", bot.probar_reporte, [])]:
        u = escribe(nombre, ANA)
        await comando(u, contexto(*args))
        revisar(not u.message.enviados, f"{nombre} no hace nada para quien no es administrador")
    u = escribe("/usuarios")
    await bot.ver_usuarios(u, contexto())
    revisar("Ana" in u.message.enviados[0].text and str(ANA) in u.message.enviados[0].text, "/usuarios para el administrador")


async def prueba_registrar():
    base_nueva()
    u, c = escribe("almuerzo 18 lucas"), contexto()
    with dia(2026, 12, 18), patch.object(ia_gemini, "interpretar_texto", entiende()) as gemini:
        await bot.procesar_texto(u, c)
    revisar(gemini.await_args.kwargs == {"hoy": datetime.date(2026, 12, 18), "turnos": True},
            "administrador: turnos activos, y «hoy» es la fecha del mensaje")
    r = u.message.enviados[0]
    revisar("Comida y mercado" in r.text and "$18.000" in r.text and bot.PREGUNTA_MEDIO in r.text
            and "medio:" in str(r.kw["reply_markup"]), "confirma categoría y monto, y pregunta cómo se pagó")

    r, _ = await manda(ANA, categoria="uber", monto=12000.0, descripcion="Uber <b>a la casa</b>", medio_pago="efectivo")
    mov = db.ultimos(ANA, 1)[0]
    revisar(mov["usuario_id"] == ANA and mov["subtipo"] == "uber" and mov["medio_pago"] == "efectivo",
            "cada movimiento queda a nombre de quien lo escribió")
    revisar("Medio de pago: Efectivo" in r.text and r.kw["reply_markup"] is None, "si ya dijo cómo pagó, no pregunta")
    revisar("&lt;b&gt;" in r.text, "lo que escribe la gente no se interpreta como formato")
    revisar("🎯" not in r.text and "ℹ️" not in r.text, "a quien no tiene topes no le habla de topes")
    r, _ = await manda(ANA, tipo="ingreso", categoria="extra", monto=150000.0, descripcion="Reunión")
    revisar("Ingreso" in r.text and r.kw["reply_markup"] is None, "un ingreso no pregunta el medio de pago")
    r, _ = await manda(ANA, monto=42.0)
    revisar("parece muy bajo" in r.text, "avisa si el monto parece muy bajo")

    u = escribe("algo", ANA)
    with patch.object(ia_gemini, "interpretar_texto", AsyncMock(side_effect=ia_gemini.IAError("Gemini dormido"))):
        await bot.procesar_texto(u, contexto())
    revisar("Gemini dormido" in u.message.enviados[0].text, "si Gemini falla, dice por qué")
    u = escribe("¡Hola!", ANA)
    await bot.procesar_texto(u, contexto())
    revisar("Estoy activo" in u.message.enviados[0].text, "un saludo no gasta consultas de Gemini")

    await bot.registrar_gasto(escribe("/gasto", ANA), contexto("25000", "gasolina", "Tanqueo"))
    revisar(db.ultimos(ANA, 1)[0]["subtipo"] == "gasolina", "/gasto sin IA")
    for args, respuesta in [(["25000", "inventada"], "No conozco"), (["nan", "comida"], "Uso"), ([], "Uso")]:
        u = escribe("/gasto", ANA)
        await bot.registrar_gasto(u, contexto(*args))
        revisar(respuesta in u.message.enviados[0].text, f"/gasto {' '.join(args)}: lo explica y no guarda")
    await bot.registrar_gasto(escribe("/gasto", ANA), contexto("5000", "comida", *["palabra"] * 600))
    u = escribe("/gastos", ANA)
    await bot.ver_gastos(u, contexto())
    revisar(len(db.ultimos(ANA, 1)[0]["descripcion"]) == bot.MAX_DESCRIPCION and "Tus últimos" in u.message.enviados[0].text,
            "una descripción larguísima se recorta y /gastos se sigue viendo")

    u, c = escribe("", ANA), contexto()
    u.message.voice = SimpleNamespace(file_id="abc", mime_type="audio/ogg")
    c.bot.get_file.return_value = SimpleNamespace(download_as_bytearray=AsyncMock(return_value=bytearray(b"OggS")))
    with patch.object(ia_gemini, "interpretar_audio", entiende(descripcion="Empanadas", transcripcion="empanadas " * 600)) as g:
        await bot.procesar_audio(u, c)
    revisar(g.await_args.args == (b"OggS", "audio/ogg") and g.await_args.kwargs["turnos"] is False
            and "Entendí: 'empanadas" in u.message.enviados[0].text and "Empanadas" in u.message.enviados[1].text
            and db.ultimos(ANA, 1)[0]["descripcion"] == "Empanadas", "una nota de voz larga también queda guardada")


async def prueba_medio_de_pago():
    base_nueva()
    await manda()
    mov = db.ultimos(ADMIN, 1)[0]["id"]
    pregunta = f"Almuerzo\n{bot.PREGUNTA_MEDIO}"
    b = toca(f"medio:{mov}:tarjeta", ANA, pregunta)
    await bot.responder_medio(b, contexto())
    revisar(b.callback_query.answer.await_args.kwargs["show_alert"] and db.movimiento(ADMIN, mov)["medio_pago"] is None,
            "nadie puede tocar un movimiento ajeno")
    b = toca(f"medio:{mov}:debito", ADMIN, pregunta, contesta=BadRequest("Query is too old"))
    await bot.responder_medio(b, contexto())
    nuevo = b.callback_query.edit_message_text.await_args.args[0]
    revisar(db.movimiento(ADMIN, mov)["medio_pago"] == "debito" and "Medio de pago: Débito" in nuevo
            and bot.PREGUNTA_MEDIO not in nuevo, "guarda el medio y cambia la pregunta, aunque el toque sea viejo")
    b = toca(f"medio:{mov}:tarjeta", ADMIN, pregunta)
    await bot.responder_medio(b, contexto())
    revisar(db.movimiento(ADMIN, mov)["medio_pago"] == "tarjeta"
            and b.callback_query.edit_message_text.await_args.args[0] == f"Almuerzo\n{bot.PREGUNTA_CUOTAS}",
            "con crédito, el mismo mensaje pregunta las cuotas")
    b = toca(f"medio:{mov}:tarjeta", ADMIN, pregunta)
    b.callback_query.edit_message_text = AsyncMock(side_effect=BadRequest("Message is not modified"))
    await bot.responder_medio(b, contexto())
    revisar(True, "un doble toque no rompe nada")
    for data in ("medio:abc:tarjeta", "medio:1:2:3", f"medio:{mov}:bitcoin"):
        b = toca(data, ADMIN, pregunta)
        await bot.responder_medio(b, contexto())
        revisar(b.callback_query.answer.await_count == 1 and db.movimiento(ADMIN, mov)["medio_pago"] == "tarjeta",
                f"botón con datos raros ({data.split(':', 1)[1]}): deja de cargar y no cambia nada")
    b = toca(f"medio:{mov}:debito", ADMIN, pregunta)
    with patch.object(db, "fijar_medio", side_effect=sqlite3.OperationalError("database is locked")):
        await bot.responder_medio(b, contexto())
    revisar("Intenta de nuevo" in b.callback_query.answer.await_args.args[0], "si la base falla, lo dice")
    await manda(ANA)
    mov = db.ultimos(ANA, 1)[0]["id"]
    db.cambiar_estado(ANA, "rechazado")
    await bot.responder_medio(toca(f"medio:{mov}:debito", ANA, pregunta), contexto())
    revisar(db.movimiento(ANA, mov)["medio_pago"] is None, "una cuenta rechazada ya no cambia nada")


def guardados(uid=ADMIN):
    return len(db.ultimos(uid, 99))


async def prueba_pago_de_tarjeta():
    base_nueva()
    pagos = ["Pagué la tarjeta", "pagué la tarjeta de crédito, 770 mil por PSE", "ayer le aboné 200k a la tarjeta",
             "acabo de pagar la tarjeta", "el pago mínimo de la TC", "Factura tarjeta Visa", "Tarjeta de crédito 770.000",
             "pagué 2 cuotas de la tarjeta, 300 mil"]
    otros = ["pagué con la tarjeta 50 mil", "almuerzo 18 mil, pago tarjeta", "seguro de la tarjeta 15 mil",
             "pagué la factura del celular con la tarjeta", "pagué la cuota de manejo de la tarjeta",
             "pagué la cuota del préstamo", "pagué la tarjeta profesional", "pagué la tarjeta de propiedad de la moto",
             "recargué la tarjeta del bus", "tarjeta de cumpleaños 5 mil", "pan 8 mil", "",
             "tarjeta 300 mil a 3 cuotas", "pagué la cuota 3 de 12 del celular, 80 mil"]
    confundidas = ([t for t in pagos if not ia_gemini.parece_pago_tarjeta(t, "otros")]
                   + [t for t in otros if ia_gemini.parece_pago_tarjeta(t, "otros")])
    revisar(not confundidas, f"distingue pagar la tarjeta de comprar con ella {confundidas or ''}".strip())

    # Aunque Gemini se equivoque y lo deje como un gasto de «otros»
    for frase, se_guarda in [("pagué con la tarjeta", True), ("seguro de la tarjeta", True),
                             ("cuota del préstamo", True), ("pagué la tarjeta", False)]:
        antes, u = guardados(), escribe(frase)
        with gemini_contesta(categoria="otros", monto=770000, descripcion="pago de tarjeta"):
            await bot.procesar_texto(u, contexto())
        revisar(guardados() == antes + se_guarda, f"«{frase}» {'sí' if se_guarda else 'no'} se guarda como gasto")
    r = u.message.enviados[0]
    revisar(r.text == "💳 Pago de tarjeta · $770.000\nNo lo guardé como gasto: tus compras ya están una por una."
            and "Es un gasto normal, guárdalo" in str(r.kw["reply_markup"]), "explica por qué y ofrece guardarlo")
    for error in ({"tipo": "ingreso", "categoria": "otros_ingresos"}, {"categoria": "tarjeta de crédito"}):
        antes, u = guardados(), escribe("pagué la tarjeta")
        with gemini_contesta(**error, monto=770000):
            await bot.procesar_texto(u, contexto())
        revisar(guardados() == antes and ":otros:" in str(u.message.enviados[0].kw["reply_markup"]),
                f"tampoco se guarda si Gemini contesta {error.get('tipo', 'gasto')} de «{error['categoria']}»")

    # Si Gemini le encontró otra categoría es una compra, aunque empiece por «pago tarjeta»
    for frase, categoria, monto in [("pago tarjeta almuerzo 18 mil", "comida", 18000),
                                    ("pagué tarjeta gasolina 45 mil", "gasolina", 45000),
                                    ("pago tarjeta netflix 26.900", "suscripciones", 26900)]:
        antes = guardados()
        with gemini_contesta(categoria=categoria, monto=monto, medio_pago="tarjeta"):
            await bot.procesar_texto(escribe(frase), contexto())
        m = db.ultimos(ADMIN, 1)[0]
        revisar(guardados() == antes + 1 and (m["tipo"], m["subtipo"], m["monto"], m["medio_pago"])
                == ("gasto", categoria, monto, "tarjeta"), f"«{frase}» se guarda en {categoria}, pagado con tarjeta")

    antes, u, c = guardados(), escribe(""), contexto()
    u.message.voice = SimpleNamespace(file_id="abc", mime_type="audio/ogg")
    c.bot.get_file.return_value = SimpleNamespace(download_as_bytearray=AsyncMock(return_value=bytearray(b"OggS")))
    with gemini_contesta(categoria="otros", monto=770000, transcripcion="Pagué la tarjeta, 770 mil"):
        await bot.procesar_audio(u, c)
    revisar(guardados() == antes and "No lo guardé" in u.message.enviados[1].text,
            "tampoco se guarda si lo dices en una nota de voz")
    u = escribe("ya pagué la tarjeta")
    with gemini_contesta(tipo="pago_tarjeta", categoria="otros", monto=0, descripcion="", medio_pago="tarjeta"):
        await bot.procesar_texto(u, contexto())
    r = u.message.enviados[0]
    revisar(guardados() == antes and r.text.startswith("💳 Pago de tarjeta\nNo lo guardé")
            and r.kw["reply_markup"] is None, "si no dices el monto, no hay qué guardar y no sale el botón")

    u = escribe("/gasto")
    await bot.registrar_gasto(u, contexto("770000", "otros", "Pago", "tarjeta"))
    revisar(guardados() == antes and "No lo guardé" in u.message.enviados[0].text, "/gasto también pregunta")
    for orden in ("18000 comida Pago tarjeta almuerzo", "15000 otros Seguro de la tarjeta"):
        antes = guardados()
        await bot.registrar_gasto(escribe("/gasto"), contexto(*orden.split()))
        m = db.ultimos(ADMIN, 1)[0]
        revisar(guardados() == antes + 1 and [f"{m['monto']:.0f}", m["subtipo"]] == orden.split()[:2],
                f"«/gasto {orden}» sí se guarda")


async def prueba_gasto_normal():
    """El botón «Es un gasto normal, guárdalo», para cuando el bot entendió mal."""
    base_nueva()
    pago = {"tipo": "pago_tarjeta", "categoria": "otros", "monto": 770000.0, "descripcion": "Tarjeta de <b>mi mamá</b>"}
    r, _ = await manda(**pago)
    revisar("<b>mi mamá</b> · $770.000" in r.text and "parse_mode" not in r.kw,
            "lo que escribe la gente no se interpreta como formato")
    antes, b = guardados(), toca_boton(r)
    with patch.object(db, "agregar_movimiento", side_effect=sqlite3.OperationalError("database is locked")):
        await bot.responder_gasto_normal(b, contexto())
    revisar("Intenta de nuevo" in b.callback_query.answer.await_args.args[0] and "gasto:" in str(r.kw["reply_markup"]),
            "si la base falla, lo dice y el botón sigue ahí")
    # Un tipo que no existe: la base recibe la marca, pero rechaza el movimiento.
    revisar(rechaza(sqlite3.IntegrityError, db.agregar_movimiento, ADMIN, "2026-12-18", "tipo raro", "otros", 5000, "X",
                    una_vez="marca") and not db.hecho("marca"),
            "si falla el guardado, no queda la marca en «hechos»")

    primero, segundo = toca_boton(r, contesta=BadRequest("Query is too old")), toca_boton(r)
    await bot.responder_gasto_normal(primero, contexto())
    m = db.ultimos(ADMIN, 1)[0]
    revisar((m["tipo"], m["subtipo"], m["monto"], m["fecha"], m["descripcion"], m["medio_pago"])
            == ("gasto", "otros", 770000, "2026-12-18", "Tarjeta de <b>mi mamá</b>", None),
            "lo guarda con sus datos y la fecha en que lo escribiste, aunque el toque sea viejo")
    revisar("Registrado" in r.text and "&lt;b&gt;" in r.text and f"medio:{m['id']}:" in str(r.kw["reply_markup"]),
            "después pregunta cómo lo pagaste, como en cualquier gasto")
    await bot.responder_gasto_normal(segundo, contexto())
    revisar(guardados() == antes + 1 and "ya lo guardé" in segundo.callback_query.answer.await_args.args[0],
            "tocarlo dos veces lo guarda una sola vez")

    r, _ = await manda(**pago, medio_pago="debito")
    antes, b = guardados(), toca_boton(r)
    r.edit_text = AsyncMock(side_effect=TimedOut("lento"))
    await bot.responder_gasto_normal(b, contexto())
    await bot.responder_gasto_normal(toca_boton(r), contexto())
    revisar(guardados() == antes + 1 and db.ultimos(ADMIN, 1)[0]["medio_pago"] == "debito"
            and "No pude" not in str(b.callback_query.answer.await_args_list),
            "si Telegram falla después de guardar, no dice que no pudo ni lo repite")

    antes = guardados()
    b = toca("gasto:2026-12-18:50000:otros:")  # de los mensajes muy viejos, Telegram ya no manda el texto
    await bot.responder_gasto_normal(b, contexto())
    revisar(guardados() == antes and "otra vez" in b.callback_query.answer.await_args.args[0],
            "si el mensaje es muy viejo, pide escribirlo otra vez")
    r, _ = await manda(**pago)
    for datos in ("", "ayer:50000:otros:", "2026-12-18:nan:otros:", "2026-12-18:50000:inventada:",
                  "2026-12-18:50000:otros:bitcoin"):
        b = toca_boton(r)
        b.callback_query.data = f"gasto:{datos}"
        await bot.responder_gasto_normal(b, contexto())
        revisar(guardados() == antes and b.callback_query.answer.await_count == 1,
                f"botón con datos raros ({datos or 'vacío'}): deja de cargar y no guarda nada")
    r, _ = await manda(ANA, **pago)
    db.cambiar_estado(ANA, "rechazado")
    await bot.responder_gasto_normal(toca_boton(r, ANA), contexto())
    revisar(guardados(ANA) == 0, "una cuenta rechazada ya no guarda nada")

    largos = []
    for categoria in cats.CLAVES_GASTO:
        r, _ = await manda(**pago | {"categoria": categoria, "monto": ia_gemini.MONTO_MAXIMO, "medio_pago": "efectivo"})
        largos.append(len(toca_boton(r).callback_query.data.encode()))
    revisar(max(largos) <= 64, "los datos del botón caben en lo que deja Telegram (64 letras)")


async def prueba_cuotas():
    compras = {"zapatos 300 mil a 3 cuotas": (3, False), "Televisor a DOCE cuotas sin interés": (12, True),
               "celular a 1 cuota": (1, False), "la compra fue en una sola cuota": (1, False),
               "sin intereses, a treinta y seis cuotas con la tarjeta": (36, True), "a 3 cuotas de 100 mil": (3, False)}
    otras = ["pagué la cuota 3 de 12 del celular, 80 mil", "pagué 2 cuotas de la tarjeta, 300 mil",
             "le aboné a 2 cuotas del préstamo", "la cuota del celular, quedan 5 cuotas", "cuota de manejo",
             "a 0 cuotas", "a 99 cuotas", "lo saqué a cuotas", ""]
    confundidas = ([t for t, v in compras.items() if ia_gemini.leer_cuotas(t) != v]
                   + [t for t in otras if ia_gemini.leer_cuotas(t) != (None, False)])
    revisar(not confundidas, f"distingue comprar a cuotas de pagar una cuota {confundidas or ''}".strip())

    base_nueva()
    db.fijar_tasa(ADMIN, "2026-12", 28)
    tasa = db.tasa(ADMIN, "2026-12")["tasa_mes"]
    revisar([round(v) for v in bot.valor_cuotas(300000, 3, tasa)] == [106235, 104157, 102078],
            "$300.000 a 3 cuotas al 28 % dan $106.235, $104.157 y $102.078")
    revisar(bot.valor_cuotas(300000, 1, tasa) == [300000] and bot.valor_cuotas(300000, 3, 0) == [100000] * 3,
            "a 1 cuota no hay intereses, y con tasa 0 tampoco")

    # Las tres frases de probar_ia.py, con lo que contesta Gemini
    r = await dice("zapatos 300 mil a 3 cuotas", categoria="compras", monto=300000, descripcion="zapatos")
    m = db.ultimos(ADMIN, 1)[0]
    revisar((m["tipo"], m["monto"], m["medio_pago"], m["cuotas"], m["sin_interes"]) == ("gasto", 300000, "tarjeta", 3, 0),
            "«zapatos 300 mil a 3 cuotas» queda por $300.000, con tarjeta y a 3 cuotas")
    revisar("💳 3 cuotas de unos $104.000\nPagarás cerca de $12.471 de intereses (28 % E.A.)" in r.text
            and r.kw["reply_markup"] is None, "dice cuánto pagarás, y no pregunta nada más")
    r = await dice("pagué la cuota 3 de 12 del celular, 80 mil", categoria="compras", monto=80000)
    m = db.ultimos(ADMIN, 1)[0]
    revisar((m["tipo"], m["monto"], m["medio_pago"], m["cuotas"]) == ("gasto", 80000, None, None)
            and r.text.endswith(bot.PREGUNTA_MEDIO), "«pagué la cuota 3 de 12 del celular» es un gasto de $80.000, sin cuotas")
    antes = guardados()
    for tipo, detalle in [("pago_tarjeta", "bien"), ("gasto", "mal")]:
        r = await dice("pagué 2 cuotas de la tarjeta, 300 mil", tipo=tipo, categoria="otros", monto=300000)
        revisar(guardados() == antes and "No lo guardé como gasto" in r.text,
                f"«pagué 2 cuotas de la tarjeta» es el pago de la tarjeta, aunque Gemini lo entienda {detalle}")

    # Preguntando con los botones
    r = await dice("zapatos 300 mil", categoria="compras", monto=300000)
    revisar(list(botones(r)[0]) == ["💳 Crédito", "🏦 Débito", "💵 Efectivo"], "el botón de la tarjeta dice «Crédito»")
    await bot.responder_medio(toca_boton(r, boton="💳 Crédito"), contexto())
    mov = db.ultimos(ADMIN, 1)[0]["id"]
    revisar(r.text.endswith(bot.PREGUNTA_CUOTAS) and bot.PREGUNTA_MEDIO not in r.text
            and [list(f) for f in botones(r)] == [["1", "2", "3", "6"], ["12", "24", "36", "Otro"]],
            "al tocarlo, el mismo mensaje pregunta las cuotas")
    revisar(db.movimiento(ADMIN, mov)["cuotas"] is None, "si no contestas, las cuotas quedan sin confirmar")
    await bot.responder_cuotas(toca_boton(r, boton="Otro"), contexto())
    revisar(f"para 10: /cuotas {mov} 10\n" in r.text and "sin interes" in r.text and len(botones(r)) == 2,
            "«Otro» muestra cómo escribirlo y deja los botones")
    uno, otro = (toca_boton(r, contesta=BadRequest("Query is too old"), boton=b) for b in ("3", "3"))
    await bot.responder_cuotas(uno, contexto())
    revisar(db.movimiento(ADMIN, mov)["cuotas"] == 3 and r.text.endswith("$12.471 de intereses (28 % E.A.)")
            and "/cuotas" not in r.text and r.kw["reply_markup"] is None,
            "tocar 3 lo guarda y cambia la pregunta, aunque el toque sea viejo")
    r.edit_text.side_effect = BadRequest("Message is not modified")
    with TestLog("bot") as log:
        await bot.responder_cuotas(otro, contexto())
    revisar(db.movimiento(ADMIN, mov)["cuotas"] == 3 and "No pude cambiar" not in log.texto, "un doble toque no rompe nada")

    r = await dice("mercado 90 mil con la tarjeta", categoria="comida", monto=90000, medio_pago="tarjeta")
    mov = db.ultimos(ADMIN, 1)[0]["id"]
    revisar(r.text.endswith(bot.PREGUNTA_CUOTAS) and "cuotas:" in str(botones(r)), "«con la tarjeta» pregunta solo las cuotas")
    await bot.responder_cuotas(toca_boton(r, boton="1"), contexto())
    revisar(db.movimiento(ADMIN, mov)["cuotas"] == 1 and r.text.endswith("a 1 cuota: sin intereses"),
            "a 1 cuota no hay intereses")
    r = await dice("me devolvieron 50 mil a la tarjeta", tipo="ingreso", categoria="otros_ingresos", monto=50000,
                   medio_pago="tarjeta")
    revisar("Ingreso" in r.text and r.kw["reply_markup"] is None, "un ingreso no pregunta las cuotas")
    await dice("me pagaron 300 mil en 2 cuotas", tipo="ingreso", categoria="extra", monto=300000)
    m = db.ultimos(ADMIN, 1)[0]
    revisar((m["tipo"], m["medio_pago"], m["cuotas"]) == ("ingreso", None, None), "ni queda a cuotas, aunque las nombre")

    # Lo que dices manda, por escrito, en una nota de voz o en /gasto
    r = await dice("zapatos 300 mil a 6 cuotas sin interés", categoria="compras", monto=300000)
    revisar("6 cuotas de $50.000, sin intereses" in r.text and db.ultimos(ADMIN, 1)[0]["sin_interes"] == 1,
            "«sin interés» no cobra intereses")
    await dice("le pagué al mecánico en 2 cuotas por Nequi, 90 mil", categoria="moto", monto=90000, medio_pago="debito")
    m = db.ultimos(ADMIN, 1)[0]
    revisar((m["medio_pago"], m["cuotas"]) == ("debito", None), "si dices otro medio de pago, no hay cuotas")
    u, c = escribe(""), contexto()
    u.message.voice = SimpleNamespace(file_id="abc", mime_type="audio/ogg")
    c.bot.get_file.return_value = SimpleNamespace(download_as_bytearray=AsyncMock(return_value=bytearray(b"OggS")))
    with gemini_contesta(categoria="compras", monto=300000, transcripcion="Unos zapatos de 300 mil a tres cuotas"):
        await bot.procesar_audio(u, c)
    revisar(db.ultimos(ADMIN, 1)[0]["cuotas"] == 3 and "3 cuotas" in u.message.enviados[1].text, "también en una nota de voz")
    texto = await comando(bot.registrar_gasto, "300000 compras Zapatos a 3 cuotas")
    m = db.ultimos(ADMIN, 1)[0]
    revisar((m["medio_pago"], m["cuotas"]) == ("tarjeta", 3) and "3 cuotas de unos $104.000" in texto, "y en /gasto")

    # Los topes y las vistas no cambian: la compra cuenta completa el día que la hiciste
    base_nueva()
    with dia(2026, 12, 18):
        r = await dice("zapatos 300 mil a 3 cuotas", categoria="salidas", monto=300000)
    with db.conectar() as con:
        fila = con.execute("SELECT monto, mes, medio_pago FROM v_movimientos WHERE categoria = 'salidas'").fetchone()
    revisar("llevas $300.000 de $200.000" in r.text and tuple(fila) == (300000, "2026-12", "tarjeta")
            and "Gastos: $380.000" in bot.reporte_mes(ADMIN, "2026-12"),
            "los topes, /mes y v_movimientos cuentan la compra completa ese mes")

    r = await dice("computador 300 mil a 3 cuotas", categoria="compras", monto=300000)
    mov = db.ultimos(ADMIN, 1)[0]["id"]
    r2 = await dice("zapatos 300 mil con la tarjeta", categoria="compras", monto=300000, medio_pago="tarjeta")
    for data in ("cuotas:abc:3", f"cuotas:{mov}:0", f"cuotas:{mov}:99", f"cuotas:{mov}:muchas", "cuotas:1:2:3"):
        b = toca_boton(r2)
        b.callback_query.data = data
        await bot.responder_cuotas(b, contexto())
        revisar(b.callback_query.answer.await_count == 1 and db.movimiento(ADMIN, mov)["cuotas"] == 3,
                f"botón con datos raros ({data.split(':', 1)[1]}): deja de cargar y no cambia nada")
    b = toca_boton(r2, boton="6")
    with patch.object(db, "fijar_cuotas", side_effect=sqlite3.OperationalError("database is locked")):
        await bot.responder_cuotas(b, contexto())
    revisar("Intenta de nuevo" in b.callback_query.answer.await_args.args[0] and r2.text.endswith(bot.PREGUNTA_CUOTAS),
            "si la base falla, lo dice y la pregunta sigue ahí")
    b, r2.edit_text = toca_boton(r2, boton="6"), AsyncMock(side_effect=TimedOut("lento"))
    b.callback_query.edit_message_text = r2.edit_text
    await bot.responder_cuotas(b, contexto())
    revisar(db.ultimos(ADMIN, 1)[0]["cuotas"] == 6 and "No pude" not in str(b.callback_query.answer.await_args_list),
            "si Telegram falla después de guardar, no dice que no pudo")
    b = toca(f"cuotas:{mov}:12")
    b.callback_query.message = SimpleNamespace(message_id=1)  # de los mensajes muy viejos ya no llega el texto
    await bot.responder_cuotas(b, contexto())
    revisar(db.movimiento(ADMIN, mov)["cuotas"] == 12 and "12 cuotas" in b.callback_query.answer.await_args.args[0],
            "en un mensaje muy viejo también las guarda")


async def prueba_corregir_cuotas():
    """/cuotas, y que nadie pueda cambiar las cuotas de otra persona."""
    base_nueva()
    db.fijar_tasa(ADMIN, "2026-12", 28)
    mov = db.agregar_movimiento(ADMIN, "2026-12-18", "gasto", "compras", 300000, "Zapatos <3", "debito")
    texto = await comando(bot.fijar_cuotas, f"{mov} 3")
    m = db.movimiento(ADMIN, mov)
    revisar((m["medio_pago"], m["cuotas"], m["sin_interes"]) == ("tarjeta", 3, 0) and "Zapatos <3 · $300.000" in texto
            and "$12.471" in texto, "/cuotas ID 3 lo pasa a crédito, a 3 cuotas")
    revisar("Crédito a 3 cuotas" in await comando(bot.ver_gastos), "/gastos dice a cuántas cuotas quedó")
    texto = await comando(bot.fijar_cuotas, f"{mov} 3 sin interés")
    revisar(db.movimiento(ADMIN, mov)["sin_interes"] == 1 and "3 cuotas de $100.000, sin intereses" in texto,
            "/cuotas ID 3 sin interes no cobra intereses")
    await comando(bot.fijar_cuotas, f"{mov} 6")
    revisar([db.movimiento(ADMIN, mov)[c] for c in ("cuotas", "sin_interes")] == [6, 0], "y se puede volver a corregir")
    for orden in ("", f"{mov}", f"{mov} 0", f"{mov} 61", f"{mov} tres", f"{mov} 3 con interes", "x 3"):
        revisar("Uso" in await comando(bot.fijar_cuotas, orden) and db.movimiento(ADMIN, mov)["cuotas"] == 6,
                f"/cuotas {orden.replace(str(mov), 'ID')}: lo explica y no cambia nada")

    db.agregar_movimiento(ANA, "2026-12-18", "gasto", "compras", 50000, "Camisa", "tarjeta")
    revisar("No encontré" in await comando(bot.fijar_cuotas, f"{mov} 12", ANA), "/cuotas no toca lo ajeno")
    b = toca(f"cuotas:{mov}:12", ANA, bot.PREGUNTA_CUOTAS)
    await bot.responder_cuotas(b, contexto())
    revisar(b.callback_query.answer.await_args.kwargs["show_alert"] and db.movimiento(ADMIN, mov)["cuotas"] == 6,
            "tampoco con los botones")
    ingreso = db.agregar_movimiento(ADMIN, "2026-12-18", "ingreso", "extra", 50000, "Venta")
    revisar("No encontré" in await comando(bot.fijar_cuotas, f"{ingreso} 3") and db.movimiento(ADMIN, ingreso)["cuotas"] is None,
            "un ingreso no tiene cuotas")
    db.cambiar_estado(ANA, "rechazado")
    suyo = db.ultimos(ANA, 1)[0]["id"]
    await bot.responder_cuotas(toca(f"cuotas:{suyo}:3", ANA, bot.PREGUNTA_CUOTAS), contexto())
    revisar(db.movimiento(ANA, suyo)["cuotas"] is None, "una cuenta rechazada ya no cambia nada")
    await comando(bot.fijar_cuotas, f"{mov} 3 sin interes")
    db.fijar_medio(ADMIN, mov, "efectivo")
    m = db.movimiento(ADMIN, mov)
    revisar((m["medio_pago"], m["cuotas"], m["sin_interes"]) == ("efectivo", None, 0), "si pasa a efectivo, pierde las cuotas")


async def prueba_tasa():
    base_nueva()
    with dia(2026, 12, 18):
        r = await dice("zapatos 300 mil a 3 cuotas", categoria="compras", monto=300000)
        revisar("3 cuotas de $100.000 más intereses" in r.text and r.text.count("/tasa 29,1") == 1
                and "diciembre de 2026: /tasa 29,1\n" in r.text, "si no sabe la tasa, la pide")
        r = await dice("ayer zapatos 300 mil a 3 cuotas", categoria="compras", monto=300000, fecha="2026-11-30")
        revisar("noviembre de 2026: /tasa 29,1 11 2026\n" in r.text, "si la compra es de otro mes, pide la de ese mes")
        revisar("Todavía no sé" in await comando(bot.fijar_tasa), "/tasa sin ninguna guardada dice cómo escribirla")

        for texto, tasa in [("28", 28), ("29,1", 29.1), ("29.1", 29.1), ("27,5%", 27.5), ("28 % E.A.", 28)]:
            respuesta = await comando(bot.fijar_tasa, texto)
            revisar(db.tasa(ADMIN, "2026-12")["tasa_ea"] == tasa and "diciembre de 2026" in respuesta, f"/tasa {texto}")
        for texto, pista in [("2,1", "mensual"), ("291", "coma"), ("29,", "así: /tasa"), ("veinte", "así: /tasa"),
                             ("-28", "así: /tasa"), ("29,1 13", "número de un mes"), ("29,1 enero", "número de un mes"),
                             ("29,1 1 2027", "ya empezó")]:
            revisar(pista in await comando(bot.fijar_tasa, texto) and [t["tasa_ea"] for t in db.tasas(ADMIN)] == [28],
                    f"/tasa {texto}: lo explica y no la guarda")
        await comando(bot.fijar_tasa, "24 11")
        texto = await comando(bot.fijar_tasa)
        revisar("Tu tasa: 28 % E.A.</b> (2,08 % mensual)" in texto
                and "Diciembre de 2026: 28 %\n• Noviembre de 2026: 24 %" in texto, "/tasa muestra la actual y las anteriores")
        revisar("Todavía no sé" in await comando(bot.fijar_tasa, uid=ANA) and db.tasa(ANA, "2026-12") is None,
                "la tasa de una persona no es la de otra")

        # Cada compra usa la tasa de su mes, hasta la última cuota
        for fecha, tasa in [("2026-11-30", "24 %"), ("2026-12-01", "28 %")]:
            r = await dice("zapatos 300 mil a 3 cuotas", categoria="compras", monto=300000, fecha=fecha)
            revisar(f"({tasa} E.A.)" in r.text, f"una compra del {fecha} usa la tasa de ese mes")
    with dia(2027, 2, 10):
        mov = db.agregar_movimiento(ADMIN, "2027-02-10", "gasto", "compras", 300000, "Zapatos", "tarjeta")
        revisar("(28 % E.A.)" in await comando(bot.fijar_cuotas, f"{mov} 3"),
                "si ese mes no tiene tasa, usa la última anterior")
        await comando(bot.fijar_tasa, "31,5")
        await comando(bot.fijar_tasa, "20 12")
        revisar("(31,5 % E.A.)" in await comando(bot.fijar_cuotas, f"{mov} 3")
                and [t["tasa_ea"] for t in db.tasas(ADMIN)] == [31.5, 20, 24],
                "cambiar la de un mes no toca las demás, y en febrero «12» es el diciembre que pasó")
        revisar(db.tasa(ADMIN, "2026-10") is None, "una tasa nueva no sirve para lo que compraste antes")


async def prueba_tasa_dia_1():
    """La pregunta del día 1: a quién, cuándo y una sola vez."""
    async def nuevo_mes(falla=None):
        c = contexto(falla=falla)
        await bot.nuevo_mes(c)
        return [(a.args[0], Enviado(a.args[1], a.kwargs)) for a in c.bot.send_message.await_args_list]

    base_nueva()
    db.registrar_pendiente(LAURA, "Laura")
    db.cambiar_estado(LAURA, "activo")
    db.fijar_tasa(ADMIN, "2026-11", 28)
    db.agregar_movimiento(ANA, "2026-12-18", "gasto", "compras", 300000, "Zapatos", "tarjeta", 3)
    db.agregar_movimiento(LAURA, "2026-12-18", "gasto", "comida", 50000, "Mercado", "tarjeta", 1)
    with dia(2027, 1, 1, 9):
        mandados = await nuevo_mes()
        preguntas = {uid: e for uid, e in mandados if "¿Qué tasa tiene" in e.text}
        revisar([uid for uid, _ in mandados[-2:]] == [ADMIN, ANA] and set(preguntas) == {ADMIN, ANA},
                "el día 1, después de los topes, solo pregunta a quien usa crédito")
        revisar(preguntas[ADMIN].text == "💳 ¿Qué tasa tiene tu tarjeta este mes? La última fue 28 % E.A."
                and list(botones(preguntas[ADMIN])[0]) == ["Sigue igual", "Cambió"], "ofrece dejar la última")
        revisar("Escríbela así: /tasa 29,1" in preguntas[ANA].text and preguntas[ANA].kw["reply_markup"] is None,
                "a quien nunca ha escrito una, se la pide")
        revisar(not await nuevo_mes(), "no pregunta dos veces el mismo mes")

        r = preguntas[ADMIN]
        for data in ("tasa:igual:enero", "tasa:otra:2027-01", "tasa:igual"):
            b = toca_boton(r)
            b.callback_query.data = data
            await bot.responder_tasa(b, contexto())
            revisar(b.callback_query.answer.await_count == 1 and len(db.tasas(ADMIN)) == 1,
                    f"botón con datos raros ({data}): deja de cargar y no guarda nada")
        b = toca_boton(r)
        with patch.object(db, "repetir_tasa", side_effect=sqlite3.OperationalError("database is locked")):
            await bot.responder_tasa(b, contexto())
        revisar("Intenta de nuevo" in b.callback_query.answer.await_args.args[0] and r.text.startswith("💳 ¿Qué tasa"),
                "si la base falla, lo dice y la pregunta sigue ahí")
        await bot.responder_tasa(toca_boton(r, contesta=BadRequest("Query is too old")), contexto())
        revisar(db.tasa(ADMIN, "2027-01")["mes"] == "2027-01" and r.text == "💳 Tasa de enero de 2027: 28 % E.A.",
                "«Sigue igual» guarda la misma para este mes")

    with dia(2027, 2, 2):  # el bot estaba apagado el día 1
        db.marcar_hecho(f"tasa:2027-02:{ANA}")
        app = SimpleNamespace(bot=SimpleNamespace(send_message=AsyncMock()))
        with patch.object(bot, "reporte_mensual", AsyncMock()):
            await bot.ponerse_al_dia(app)
            await bot.ponerse_al_dia(app)
        preguntas = [a for a in app.bot.send_message.await_args_list if "¿Qué tasa tiene" in a.args[1]]
        revisar(len(preguntas) == 1, "si estaba apagado, pregunta al prender, una sola vez")
        r = Enviado(preguntas[0].args[1], preguntas[0].kwargs)
        igual, cambio = toca_boton(r, boton="Sigue igual"), toca_boton(r, boton="Cambió")
        await bot.responder_tasa(cambio, contexto())
        revisar("febrero de 2027 así: /tasa 29,1\n" in r.text and len(db.tasas(ADMIN)) == 2, "«Cambió» dice cómo escribirla")
        await comando(bot.fijar_tasa, "30")
        await bot.responder_tasa(igual, contexto())
        revisar(db.tasa(ADMIN, "2027-02")["tasa_ea"] == 30 and "30 %" in r.text,
                "un «Sigue igual» atrasado no borra la que ya escribiste")
    with dia(2027, 3, 5):
        await bot.responder_tasa(cambio, contexto())
        revisar("febrero de 2027 así: /tasa 29,1 2 2027" in r.text, "y un «Cambió» atrasado pide la de su mes")

    with dia(2027, 3, 1, 9):
        await comando(bot.fijar_tasa, "31")
        db.cambiar_estado(ANA, "rechazado")
        revisar(not [e for _, e in await nuevo_mes() if "tasa" in e.text],
                "no pregunta si ya la escribiste, ni a una cuenta rechazada")
    b = toca("tasa:igual:2027-03", ANA)
    db.fijar_tasa(ANA, "2027-02", 25)
    await bot.responder_tasa(b, contexto())
    revisar(len(db.tasas(ANA)) == 1, "una cuenta rechazada ya no guarda nada")
    with db.conectar() as con:
        con.execute("UPDATE usuarios SET corte_tarjeta = 20 WHERE telegram_id = ?", (LAURA,))
    with dia(2027, 4, 1, 9):
        db.marcar_hecho("aviso_mes:2027-04:" + str(ADMIN))
        db.marcar_hecho("tasa:2027-04:" + str(ADMIN))
        primera, segunda = await nuevo_mes(falla=[None, TimedOut("lento")]), await nuevo_mes()
        revisar([uid for uid, _ in primera] == [LAURA, LAURA] and [uid for uid, _ in segunda] == [LAURA],
                "también pregunta a quien configuró su tarjeta, y si no le llega se reintenta")


# Lo que la versión 1.3 crea y escribe en la base, tal como era. actualizar.sh puede devolver el código a una
# versión anterior, pero no los datos: esa versión tiene que poder trabajar con la base nueva.
TABLA_1_3 = """
CREATE TABLE transacciones (
    id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    tipo TEXT CHECK (tipo IN ('ingreso', 'gasto')), subtipo TEXT, monto REAL, descripcion TEXT, usuario_id INTEGER,
    medio_pago TEXT, plan_id INTEGER, creado TEXT)
"""
VISTAS_1_3 = """
DROP VIEW IF EXISTS v_movimientos;
CREATE VIEW v_movimientos AS
SELECT t.id, t.usuario_id, date(t.fecha) AS fecha, substr(t.fecha, 1, 7) AS mes, t.tipo, t.subtipo AS categoria,
       COALESCE(c.nombre, t.subtipo) AS categoria_nombre, t.monto, t.descripcion, t.medio_pago, t.plan_id,
       (t.plan_id IS NOT NULL) AS planeado
FROM transacciones t LEFT JOIN categorias c ON c.clave = t.subtipo;
DROP VIEW IF EXISTS v_presupuesto_mes;
CREATE VIEW v_presupuesto_mes AS
SELECT m.usuario_id, m.mes, m.categoria, COALESCE(c.nombre, m.categoria) AS categoria_nombre,
       SUM(m.presupuesto) AS presupuesto, SUM(m.gastado) AS gastado, SUM(m.presupuesto) - SUM(m.gastado) AS restante,
       CASE WHEN SUM(m.presupuesto) > 0 THEN ROUND(100.0 * SUM(m.gastado) / SUM(m.presupuesto), 1) END AS pct
FROM (SELECT usuario_id, mes, categoria, monto AS presupuesto, 0.0 AS gastado FROM presupuestos
      UNION ALL
      SELECT usuario_id, substr(fecha, 1, 7), subtipo, 0.0, COALESCE(monto, 0) FROM transacciones WHERE tipo = 'gasto') m
LEFT JOIN categorias c ON c.clave = m.categoria
GROUP BY m.usuario_id, m.mes, m.categoria
"""
GUARDAR_1_3 = """
INSERT INTO transacciones (fecha, tipo, subtipo, monto, descripcion, usuario_id, medio_pago, creado)
VALUES (?, ?, ?, ?, ?, ?, ?, datetime('now'))
"""


async def prueba_cambio_de_version():
    """Una base de la 1.3 recibe el bot nuevo, y una base nueva vuelve a manos de la 1.3."""
    os.environ["DB_PATH"] = os.path.join(TMP, "vieja.db")
    gasto = ("2026-12-05", "gasto", "comida", 50000, "Mercado", ADMIN, "tarjeta")
    with db.conectar() as con:
        con.execute(TABLA_1_3)
        con.execute(GUARDAR_1_3, gasto)
        con.execute("PRAGMA user_version = 2")
    db.preparar(ADMIN, "Admin")
    db.preparar(ADMIN, "Admin")  # la segunda vez ya no hay nada que agregar
    m = db.ultimos(ADMIN, 9)
    revisar([(x["monto"], x["medio_pago"], x["cuotas"], x["sin_interes"]) for x in m] == [(50000, "tarjeta", None, 0)],
            "una base de la 1.3 recibe las columnas nuevas y conserva sus gastos")
    revisar("3 cuotas" in await comando(bot.fijar_cuotas, f"{m[0]['id']} 3"), "y se les pueden poner cuotas")

    vieja = db.ruta_base()
    base_nueva()
    with db.conectar() as una, db.conectar(vieja) as otra:
        columnas = [[tuple(c) for c in con.execute("PRAGMA table_info(transacciones)")] for con in (una, otra)]
    revisar(columnas[0] == columnas[1], "una base nueva y una actualizada quedan con las mismas columnas")

    db.fijar_tasa(ADMIN, "2026-12", 28)
    compra = db.agregar_movimiento(ADMIN, "2026-12-18", "gasto", "salidas", 300000, "Concierto", "tarjeta", 3)

    def vistas(con):
        return [[tuple(f) for f in con.execute(f"SELECT * FROM {v} ORDER BY 1, 2, 3")]
                for v in ("v_movimientos", "v_presupuesto_mes")]
    with db.conectar() as con:  # aquí trabaja la 1.3
        antes = vistas(con)
        db.ejecutar_sql(con, VISTAS_1_3)
        mov = con.execute(GUARDAR_1_3, gasto).lastrowid
        durante = vistas(con)
        con.execute("DELETE FROM transacciones WHERE id = ? AND usuario_id = ?", (mov, ADMIN))
        revisar(vistas(con) == antes and len(durante[0]) == len(antes[0]) + 1,
                "la 1.3 rehace sus vistas, registra y borra en la base nueva")
    db.preparar(ADMIN, "Admin")
    revisar(db.movimiento(ADMIN, compra)["cuotas"] == 3 and db.tasa(ADMIN, "2026-12")["tasa_ea"] == 28,
            "al volver el bot nuevo, las cuotas y las tasas siguen ahí")


async def prueba_probar_ia():
    """probar_ia.py, con un Gemini de mentira que siempre acierta."""
    acierta = {frase: esperado for frase, esperado in probar_ia.EJEMPLOS}

    async def interpretar(frase, turnos):
        if acierta.get(frase, {}) is None:
            raise ia_gemini.MensajeSinRegistro("No es un registro")
        return entiende().return_value | acierta.get(frase, {})

    async def correr_con(*args):
        with patch.object(ia_gemini, "interpretar_texto", interpretar), patch.object(sys, "argv", ["probar_ia.py", *args]), \
                patch.object(asyncio, "sleep", AsyncMock()) as espera, contextlib.redirect_stdout(io.StringIO()) as salida:
            resultado = await probar_ia.main()
        return resultado, [a.args[0] for a in espera.await_args_list], salida.getvalue()

    resultado, esperas, salida = await correr_con()
    revisar(resultado == 0 and "Todo bien" in salida and esperas == [probar_ia.ESPERA] * (len(acierta) - 1),
            "espera entre una consulta y otra")
    revisar(60 / probar_ia.ESPERA <= 12, "hace máximo 12 consultas por minuto")
    revisar((await correr_con("pan 8 mil"))[1] == [], "con una sola frase no espera")


async def prueba_topes():
    base_nueva()
    with dia(2026, 12, 18):
        r, alertas = await manda(categoria="aportes_casa", monto=400000.0)
        revisar("llevas $400.000 de $400.000 (100 %)" in r.text and not alertas, "gastar justo lo planeado no es una alarma")
        _, alertas = await manda(categoria="salidas", monto=170000.0)
        revisar(len(alertas) == 1 and "Ojo con Salidas" in alertas[0] and "85 %" in alertas[0], "avisa al llegar al 80 %")
        _, alertas = await manda(categoria="salidas", monto=1000.0)
        revisar(not alertas, "ese aviso no se repite")
        _, alertas = await manda(categoria="salidas", monto=3000000.0)
        revisar(len(alertas) == 1 and "Pasaste el tope" in alertas[0], "avisa cuando se pasa")
        _, alertas = await manda(categoria="salidas", monto=1000.0)
        revisar(not alertas, "ese aviso tampoco se repite")
        for m in db.ultimos(ADMIN, 2):
            db.borrar_movimiento(ADMIN, m["id"])
        _, alertas = await manda(categoria="salidas", monto=100000.0)
        revisar(len(alertas) == 1 and "Pasaste el tope" in alertas[0],
                "si borras un gasto mal escrito, el aviso vuelve a servir cuando te pasas de verdad")
        r, _ = await manda(categoria="regalos", monto=5000.0)
        revisar("no tiene tope" in r.text, "un gasto sin tope se marca como fuera del plan")

        u = escribe("/tope")
        await bot.fijar_tope(u, contexto())
        revisar("Topes de diciembre de 2026" in u.message.enviados[0].text and "Total: $650.000" in u.message.enviados[0].text
                and "Regalos" not in u.message.enviados[0].text, "/tope muestra el plan del mes")
        await bot.fijar_tope(escribe("/tope", ANA), contexto("uber", "60.000"))
        revisar(db.tope(ANA, "2026-12", "uber") == 60000, "/tope uber 60.000 lo fija")
        await bot.fijar_tope(escribe("/tope", ANA), contexto("uber", "0"))
        revisar(db.tope(ANA, "2026-12", "uber") is None, "/tope uber 0 lo quita")
        for args, respuesta in [(["300000"], "Uso"), (["comida", "nan"], "Uso"), (["inventada", "5000"], "No conozco")]:
            u = escribe("/tope", ANA)
            await bot.fijar_tope(u, contexto(*args))
            revisar(respuesta in u.message.enviados[0].text, f"/tope {' '.join(args)}: lo explica")


async def prueba_consultas():
    base_nueva()
    await manda(ANA, categoria="uber", descripcion="Uber de Ana")
    suyo = db.ultimos(ADMIN, 1)[0]
    u = escribe("/gastos", ANA)
    await bot.ver_gastos(u, contexto())
    revisar("Uber de Ana" in u.message.enviados[0].text and "Regalo" not in u.message.enviados[0].text,
            "/gastos solo muestra lo propio")
    u = escribe("/borrar", ANA)
    await bot.borrar_gasto(u, contexto(str(suyo["id"])))
    revisar("No encontré" in u.message.enviados[0].text and db.movimiento(ADMIN, suyo["id"]), "/borrar no toca lo ajeno")
    u = escribe("/borrar")
    await bot.borrar_gasto(u, contexto(str(suyo["id"])))
    revisar("Borré" in u.message.enviados[0].text and db.movimiento(ADMIN, suyo["id"]) is None, "/borrar lo propio")
    await manda(categoria="regalos", monto=30000.0)
    with dia(2026, 12, 18):
        for args, esperado in [([], ["Diciembre de 2026", "Plan del mes: $650.000", "(sin tope)"]),
                               (["11"], ["Noviembre de 2026", "$20.000"]), (["1", "27"], ["Enero de 2027"]),
                               (["2", "202"], ["Usa un número de mes"])]:
            u = escribe("/mes")
            await bot.consultar_mes(u, contexto(*args))
            revisar(all(t in u.message.enviados[0].text for t in esperado), f"/mes {' '.join(args)}".strip())
        for args, esperado in [(["11"], "Total gastado: $20.000"), (["10"], "no hay gastos"), (["99"], "Escribe el número")]:
            u = escribe("/resumen")
            await bot.resumen(u, contexto(*args))
            revisar(esperado in u.message.enviados[0].text, f"/resumen {args[0]}")
    u = escribe("/categorias", ANA)
    await bot.ver_categorias(u, contexto())
    revisar("aportes_casa" in u.message.enviados[0].text and "otros_ingresos" in u.message.enviados[0].text, "/categorias")


async def prueba_exportar():
    base_nueva()
    db.agregar_movimiento(ANA, "2026-12-18", "gasto", "comida", 5000, "=) helado\x0b", "debito")
    u, recibido = escribe("/exportar", ANA), {}

    async def reply_document(document, filename):
        recibido.update(datos=document.read(), nombre=filename)
    u.message.reply_document = reply_document
    original = u.message.reply_text

    async def reply_text(t, **kw):  # el Excel llega, pero falla borrar el «Generando…»
        e = await original(t, **kw)
        e.delete = AsyncMock(side_effect=TimedOut("lento"))
        return e
    u.message.reply_text = reply_text
    with dia(2026, 12, 18):
        await bot.exportar_excel(u, contexto())
    hoja = openpyxl.load_workbook(io.BytesIO(recibido["datos"])).active
    filas = list(hoja.values)
    revisar(recibido["nombre"] == "Finanzas_2026-12-18.xlsx" and len(filas) == 2 and filas[1][4] == 5000
            and filas[1][6] == "Débito", "/exportar trae solo lo propio")
    revisar(hoja["B2"].is_date and hoja["B2"].value.date() == datetime.date(2026, 12, 18), "las fechas del Excel son fechas")
    revisar(hoja["F2"].data_type != "f" and hoja["F2"].value == "=) helado", "un texto que empieza por «=» no se vuelve fórmula")
    revisar("No pude" not in u.message.enviados[0].text, "si el Excel ya llegó, no dice que falló")
    u = escribe("/exportar", ANA)
    u.message.reply_document = AsyncMock(side_effect=TimedOut("lento"))
    await bot.exportar_excel(u, contexto())
    revisar("No pude generar o enviar" in u.message.enviados[0].text and not [f for f in os.listdir(TMP) if f.endswith(".xlsx")],
            "si no llega, lo dice y no deja el archivo tirado")
    db.registrar_pendiente(LAURA, "Laura")
    db.cambiar_estado(LAURA, "activo")
    u = escribe("/exportar", LAURA)
    await bot.exportar_excel(u, contexto())
    revisar("Todavía no tienes" in u.message.enviados[0].text, "/exportar sin movimientos")


async def prueba_dia_1():
    base_nueva()
    db.fijar_tope(ANA, "2026-12", "comida", 300000)
    c = contexto()
    with dia(2027, 1, 1, 9):
        await bot.nuevo_mes(c)
        await bot.reporte_mensual(c)
        await bot.nuevo_mes(c)
        await bot.reporte_mensual(c)
    destinos = [a.args[0] for a in c.bot.send_message.await_args_list]
    revisar(destinos.count(ADMIN) == 2 and destinos.count(ANA) == 2, "cada cuenta recibe el mes nuevo y el reporte, una sola vez")
    revisar(db.tope(ANA, "2027-01", "comida") == 300000, "los topes de Ana pasan a enero")
    revisar(db.tope(ADMIN, "2027-01", "aportes_casa") == 400000 and db.tope(ADMIN, "2027-01", "comida") is None,
            "si enero ya tenía topes, no los toca")

    with dia(2027, 2, 10):  # el bot estuvo apagado el día 1
        r, _ = await manda(ANA, monto=10000.0, fecha="2027-02-10")
    revisar("de $300.000" in r.text, "el primer gasto del mes trae los topes si nadie preparó el mes")
    db.fijar_tope(ANA, "2027-02", "comida", 0)
    revisar(db.preparar_mes(ANA, "2027-02") == 0 and db.tope(ANA, "2027-02", "comida") is None,
            "si quitas los topes de un mes, no vuelven a aparecer")
    c = contexto()
    with dia(2027, 3, 1, 7, 59):
        await bot.ponerse_al_dia(c)
    revisar(not avisos(c), "el día 1 antes de las 8 no manda nada")
    with dia(2027, 3, 2, 10):
        await bot.ponerse_al_dia(c)
        primera = len(avisos(c))
        await bot.ponerse_al_dia_luego(SimpleNamespace(application=c))
    revisar(primera == 4 and len(avisos(c)) == 4, "si prende el día 2, manda lo que faltó, una sola vez")
    c = contexto()
    with dia(2027, 4, 10):
        await bot.ponerse_al_dia(c)
    revisar(not avisos(c), "después del día 3 no manda nada atrasado")
    db.fijar_tope(LAURA, "2027-01", "comida", 100000)
    revisar(db.preparar_mes(LAURA, "2027-03") == 1 and db.tope(LAURA, "2027-03", "comida") == 100000,
            "si un mes no se usó, el siguiente trae los topes del último que los tenía")
    revisar(db.tope(ANA, "2027-03", "comida") is None, "pero respeta un mes que quedó sin topes a propósito")

    base_nueva()
    with db.conectar() as con:
        con.execute("UPDATE usuarios SET creado = '2027-01-02 15:00:00' WHERE telegram_id = ?", (ANA,))
    c = contexto(falla=[TimedOut("lento"), None])
    with dia(2027, 1, 2):
        await bot.reporte_mensual(c)
        await bot.reporte_mensual(c)
    destinos = [a.args[0] for a in c.bot.send_message.await_args_list]
    revisar(destinos == [ADMIN, ADMIN], "si el reporte no llega se reintenta, y a quien entró en enero no le manda diciembre")


async def prueba_gemini():
    hoy = datetime.date(2026, 12, 18)

    def limpio(turnos=False, **cambios):
        return ia_gemini._limpiar(registro(**cambios), hoy, turnos)

    d = limpio(categoria="transporte", fecha="2026-12-25")
    revisar(d["categoria"] == "uber" and d["fecha"] == "2026-12-18" and d["medio_pago"] is None and d["descripcion"] == "Pan",
            "nombre viejo de categoría, fecha futura y medio vacío")
    revisar(limpio(categoria="cosas raras")["categoria"] == "otros" and limpio(fecha="ayer")["fecha"] == "2026-12-18",
            "categoría desconocida a «otros» y fecha ilegible a hoy")
    revisar(limpio(tipo="ingreso", medio_pago="debito")["categoria"] == "otros_ingresos", "ingreso con categoría de gasto")
    malos = [{"es_registro": False}, {"monto": 0}, {"monto": float("nan")}, {"monto": 5e10},
             {"tipo": "turno", "categoria": "HED"}, {"tipo": "pago_tarjeta", "monto": float("inf")}]
    revisar(all(rechaza(ia_gemini.IAError, limpio, **m) for m in malos),
            "rechaza charla, montos vacíos o absurdos y turnos de quien no tiene nómina")
    revisar(limpio(True, tipo="turno", categoria="Sábado noche", monto=5)["categoria"] == "SABADO NOCHE", "turno con tilde")
    revisar(rechaza(ia_gemini.IAError, limpio, True, tipo="turno", categoria="HED", monto=70)
            and rechaza(ia_gemini.IAError, limpio, True, tipo="turno", categoria="XYZ", monto=5),
            "no pasa a la nómina un turno de 70 horas ni un tipo inventado")
    pago = {"tipo": "pago_tarjeta", "categoria": "otros"}
    revisar(limpio(**pago, medio_pago="tarjeta")["medio_pago"] is None
            and limpio(**pago, medio_pago="debito")["medio_pago"] == "debito",
            "en un pago de tarjeta, la tarjeta es lo que se pagó y no con qué se pagó")

    con, sin = ia_gemini._instrucciones(hoy, True), ia_gemini._instrucciones(hoy, False)
    revisar("aportes_casa" in con and "HED" in con and "HED" not in sin and "viernes 2026-12-18" in con,
            "instrucciones con y sin turnos")
    revisar("Hay 4 tipos" in con and "Hay 3 tipos" in sin and all('- "pago_tarjeta"' in i for i in (con, sin)),
            "a todos les separa el pago de la tarjeta de los gastos")
    revisar("juguetes; también Luna)" in con and "inventada" not in con, "las pistas personales salen del .env")

    respuesta = SimpleNamespace(parsed=registro(), text="")
    generar = AsyncMock(return_value=respuesta)
    cliente = SimpleNamespace(aio=SimpleNamespace(models=SimpleNamespace(generate_content=generar)))

    def error(codigo, texto):
        clase = errors.ServerError if codigo >= 500 else errors.ClientError
        return clase(codigo, {"error": {"code": codigo, "message": texto, "status": "X"}})

    async def mensaje_de_error(efecto):
        generar.side_effect = efecto
        try:
            await ia_gemini.interpretar_texto("pan 8 mil", hoy=hoy)
        except ia_gemini.IAError as e:
            return str(e)
        return ""

    with patch.object(ia_gemini, "_get_cliente", return_value=cliente):
        d = await ia_gemini.interpretar_texto("pan 8 mil", hoy=hoy)
        pedido = generar.await_args.kwargs
        revisar(d["monto"] == 8000 and pedido["model"] == ia_gemini.MODELO_POR_DEFECTO == "gemini-3.5-flash-lite"
                and pedido["config"].response_schema is ia_gemini.Registro
                and pedido["config"].thinking_config.thinking_level == types.ThinkingLevel.MINIMAL,
                "pide el modelo vigente, con la estructura de Registro y razonamiento mínimo")
        await ia_gemini.interpretar_audio(b"OggS", "audio/ogg", hoy=hoy)
        revisar(generar.await_args.kwargs["contents"][0].inline_data.mime_type == "audio/ogg",
                "la nota de voz va en la misma consulta")
        generar.side_effect = [error(400, "Thinking level is not supported"), respuesta]
        await ia_gemini.interpretar_texto("pan 8 mil", hoy=hoy)
        revisar(generar.await_args.kwargs["config"].thinking_config is None,
                "si el modelo no acepta razonamiento, reintenta sin él")
        esperados = {429: "límite", 403: "clave", 404: "no está disponible", 503: "no está respondiendo", 400: "error 400"}
        textos = {codigo: await mensaje_de_error(error(codigo, "x")) for codigo in esperados}
        revisar(all(esperados[codigo] in textos[codigo] for codigo in esperados), "cada error de Gemini tiene su explicación")
        revisar("clave" in await mensaje_de_error(error(400, "API key not valid. Please pass a valid API key.")),
                "una clave inválida llega como error 400 y también se explica")
        revisar("conexión" in await mensaje_de_error(OSError("sin red")), "sin internet, lo dice")
        generar.side_effect = None
        generar.return_value = SimpleNamespace(parsed=None, text="almuerzo secreto de Ana")
        with TestLog("ia_gemini") as log:
            texto = await mensaje_de_error(None)
        revisar("se confundió" in texto and "secreto" not in log.texto,
                "una respuesta ilegible no deja textos de nadie en el registro")
    revisar(rechaza(ia_gemini.IAError, ia_gemini._get_cliente), "sin clave de Gemini, lo dice")


class TestLog:
    """Captura lo que un módulo escribe en el registro."""

    def __init__(self, nombre):
        self.logger, self.salida = logging.getLogger(nombre), io.StringIO()
        self.manejador = logging.StreamHandler(self.salida)

    def __enter__(self):
        self.nivel = self.logger.level
        self.logger.setLevel(logging.INFO)
        self.logger.addHandler(self.manejador)
        return self

    def __exit__(self, *_):
        self.logger.removeHandler(self.manejador)
        self.logger.setLevel(self.nivel)

    @property
    def texto(self):
        return self.salida.getvalue()


async def prueba_turnos():
    base_nueva()
    hoja = MagicMock()
    with patch.object(bot, "hoja_nomina", return_value=hoja):
        r, _ = await manda(tipo="turno", categoria="HED", monto=2.0, descripcion="Extra")
        revisar(hoja.append_row.call_args.args[0] == ["18/12/2026", "HED", 2.0] and "Anotado en Google Sheets" in r.text,
                "un turno escrito va a la hoja")
        await bot.registrar_turno(escribe("/turno"), contexto("Sábado", "noche", "4,5"))
        revisar(hoja.append_row.call_args.args[0] == ["18/12/2026", "SABADO NOCHE", 4.5], "/turno sábado noche 4,5")
        escritos = hoja.append_row.call_count
        for args in (["XYZ", "3"], ["HED", "-3"], ["HED", "nan"], ["HED", "70"], ["HED"], []):
            u = escribe("/turno")
            await bot.registrar_turno(u, contexto(*args))
            revisar("Uso" in u.message.enviados[0].text and hoja.append_row.call_count == escritos,
                    f"/turno {' '.join(args)}: lo explica y no escribe nada en la nómina")
        r, _ = await manda(ANA, tipo="turno", categoria="HED", monto=2.0)
        revisar("no están activas" in r.text and hoja.append_row.call_count == escritos, "los turnos son solo del administrador")
        u = escribe("/turno")
        original = u.message.reply_text

        async def reply_text(t, **kw):
            e = await original(t, **kw)
            e.edit_text = AsyncMock(side_effect=[TimedOut("lento"), None])
            return e
        u.message.reply_text = reply_text
        await bot.registrar_turno(u, contexto("HED", "2"))
        revisar("Quedó anotado" in u.message.enviados[0].edit_text.await_args.args[0],
                "si la fila ya quedó escrita, nunca dice que falló")
    with patch.object(bot, "hoja_nomina", side_effect=gspread.SpreadsheetNotFound("x")):
        u = escribe("/turno")
        await bot.registrar_turno(u, contexto("HED", "2"))
    revisar("Nomina de prueba" in u.message.enviados[0].text and "HOJA_NOMINA" in u.message.enviados[0].text,
            "si no encuentra la hoja, dice cuál busca y dónde cambiarla")
    with patch.object(bot, "_sheets", None), patch.object(gspread, "service_account") as cuenta:
        bot.hoja_nomina()
    revisar(cuenta.call_args.kwargs == {"filename": "credenciales.json"}
            and cuenta.return_value.open.call_args.args == ("Nomina de prueba",), "abre la hoja con la cuenta de servicio")


async def prueba_fallas():
    base_nueva()
    with dia(2026, 12, 18):
        r, _ = await manda(c=contexto(falla=TimedOut("lento")), categoria="salidas", monto=250000.0)
        revisar("Registrado" in r.text and not db.alerta_enviada(ADMIN, "2026-12", "salidas", 100),
                "si la alerta no llega, el gasto igual se confirma y la alerta queda pendiente")
        _, alertas = await manda(categoria="salidas", monto=1000.0)
        revisar(len(alertas) == 1 and db.alerta_enviada(ADMIN, "2026-12", "salidas", 100),
                "la alerta llega con el siguiente gasto")

    u = escribe("uber 5 mil")
    original = u.message.reply_text

    async def reply_text(t, **kw):
        e = await original(t, **kw)
        e.edit_text = AsyncMock(side_effect=[TimedOut("lento"), None])
        return e
    u.message.reply_text = reply_text
    antes = len(db.ultimos(ADMIN, 99))
    with patch.object(ia_gemini, "interpretar_texto", entiende(categoria="uber")):
        await bot.procesar_texto(u, contexto())
    ultimo = u.message.enviados[0].edit_text.await_args
    revisar(len(db.ultimos(ADMIN, 99)) == antes + 1 and "Guardado (ID" in ultimo.args[0]
            and ultimo.args[0].endswith(bot.PREGUNTA_MEDIO) and ultimo.kwargs["reply_markup"] is not None,
            "si falla la confirmación, dice que sí guardó y deja la pregunta con sus botones")
    with patch.object(db, "agregar_movimiento", side_effect=sqlite3.OperationalError("disk full")):
        r, _ = await manda()
        u = escribe("/gasto")
        await bot.registrar_gasto(u, contexto("5000", "comida"))
    revisar("No pude guardar" in r.text and "No pude guardar" in u.message.enviados[0].text, "si no guardó, lo dice")

    u, c = escribe("algo"), contexto()
    c.error = RuntimeError("inesperado")
    with TestLog("bot"):
        await bot.manejar_error(u, c)
    revisar("Algo falló" in u.message.enviados[0].text and "/gastos" in u.message.enviados[0].text,
            "un error inesperado no deja a la persona esperando")
    for falla, texto in [(Conflict("x"), "mismo token"), (NetworkError("sin red"), "Sin conexión con Telegram")]:
        c.error = falla
        with TestLog("bot") as log:
            await bot.manejar_error(None, c)
        revisar(texto in log.texto and "Traceback" not in log.texto, f"{type(falla).__name__}: una línea clara en el registro")


async def prueba_arranque():
    base_nueva()
    app = SimpleNamespace(bot=SimpleNamespace(set_my_commands=AsyncMock(), send_message=AsyncMock()))
    with dia(2027, 5, 15):
        await bot.al_iniciar(app)
    revisar(bot.ARCHIVO_LISTO.read_text() == str(os.getpid()), "al arrancar avisa que está listo (lo usa actualizar.sh)")

    capturado = {}

    def polling_falso(self, *args, **kwargs):
        capturado.update(app=self, kwargs=kwargs)
    with patch("telegram.ext.Application.run_polling", polling_falso):
        bot.main()
    manejadores = capturado["app"].handlers[0]
    comandos = [h for h in manejadores if isinstance(h, CommandHandler)]
    revisar("callback_query" in capturado["kwargs"]["allowed_updates"], "le pide a Telegram también los toques de los botones")
    revisar(sorted(h.pattern.pattern for h in manejadores if isinstance(h, CallbackQueryHandler))
            == ["^acceso:", "^cuotas:", "^gasto:", "^medio:", "^tasa:"], "los cinco tipos de botón están conectados")
    revisar(len(comandos) == 17 and all("ChatType.PRIVATE" in str(h.filters) for h in comandos),
            "los 17 comandos solo funcionan en chats privados")
    trabajos = {j.name: j.job for j in capturado["app"].job_queue.jobs()}
    revisar(set(trabajos) == {"reporte_mensual", "nuevo_mes", "ponerse_al_dia_luego"}
            and trabajos["reporte_mensual"].misfire_grace_time == trabajos["nuevo_mes"].misfire_grace_time == 3600,
            "las tareas del día 1 quedan programadas, con una hora de tolerancia")


async def correr():
    grupos = [("Utilidades", prueba_utilidades), ("Base de datos", prueba_base), ("Acceso y permisos", prueba_acceso),
              ("Registrar", prueba_registrar), ("Medio de pago", prueba_medio_de_pago),
              ("Pago de la tarjeta", prueba_pago_de_tarjeta), ("Botón «gasto normal»", prueba_gasto_normal),
              ("Cuotas", prueba_cuotas), ("Corregir las cuotas", prueba_corregir_cuotas),
              ("Tasa de la tarjeta", prueba_tasa), ("La tasa, el día 1", prueba_tasa_dia_1),
              ("Cambio de versión", prueba_cambio_de_version), ("probar_ia.py", prueba_probar_ia),
              ("Topes y alertas", prueba_topes), ("Consultas", prueba_consultas), ("Exportar a Excel", prueba_exportar),
              ("Tareas del día 1", prueba_dia_1), ("Gemini (sin llamar a Google)", prueba_gemini),
              ("Turnos", prueba_turnos), ("Cuando algo falla", prueba_fallas), ("Arranque", prueba_arranque)]
    for titulo, prueba in grupos:
        print(titulo)
        try:
            await prueba()
        except Exception:
            revisar(False, f"{titulo}: la prueba se interrumpió")
            traceback.print_exc()


if __name__ == "__main__":
    asyncio.run(correr())
    print("\n" + ("TODO BIEN" if not FALLAS else f"{len(FALLAS)} FALLAS"))
    sys.exit(1 if FALLAS else 0)
