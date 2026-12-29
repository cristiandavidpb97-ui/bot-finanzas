#!/usr/bin/env python3
"""
probar_ia.py - Prueba la parte de IA con el Gemini de verdad. No toca la base ni Google Sheets.

Uso, dentro de la carpeta del bot:
    ./venv/bin/python probar_ia.py                          prueba las frases de ejemplo y las califica
    ./venv/bin/python probar_ia.py "almuerzo 18 lucas"      prueba tu propia frase
    ./venv/bin/python probar_ia.py --sin-turnos "..."       prueba como otra persona: sin turnos y sin tus PISTAS
    ./venv/bin/python probar_ia.py --audio nota.ogg         prueba una nota de voz

Sirve para comprobar la clave de Gemini, y también para comparar modelos: cambia GEMINI_MODEL en el
.env y mira si sigue acertando en todas. Tarda unos dos minutos, porque espera entre una frase y otra.
"""
import argparse
import asyncio
import datetime
import json
import logging
import sys
from pathlib import Path

from dotenv import load_dotenv

load_dotenv()
import categorias  # noqa: E402
import ia_gemini  # noqa: E402  (se importa después de cargar el .env)

ESPERA = 5  # segundos entre consultas: Gemini las limita por minuto
AYER = (ia_gemini.hoy_colombia() - datetime.timedelta(days=1)).isoformat()
# Frase y lo que debe entender. None: no es un registro.
EJEMPLOS = [
    ("almuerzo 18 lucas", {"tipo": "gasto", "categoria": "comida", "monto": 18000}),
    ("ayer tanqueé la moto, 45 mil", {"categoria": "gasolina", "monto": 45000, "fecha": AYER}),
    ("Netflix 26.900 con la tarjeta", {"categoria": "suscripciones", "monto": 26900, "medio_pago": "tarjeta"}),
    ("uber a la casa 12 mil en efectivo", {"categoria": "uber", "monto": 12000, "medio_pago": "efectivo"}),
    ("pagué el seguro de vida 28 mil por Nequi", {"categoria": "seguros", "monto": 28000, "medio_pago": "debito"}),
    ("medio palo en ropa", {"categoria": "compras", "monto": 500000}),
    ("me pagaron 150 mil por una reunión", {"tipo": "ingreso", "categoria": "extra", "monto": 150000}),
    ("ayer trabajé 7 horas dominical", {"tipo": "turno", "categoria": "DOMINGO", "monto": 7, "fecha": AYER}),
    # Pagar la tarjeta no es un gasto; comprar con ella, su seguro o la cuota de un préstamo sí.
    ("pagué la tarjeta de crédito, 770 mil por PSE", {"tipo": "pago_tarjeta", "monto": 770000}),
    ("le aboné 200 mil a la Visa", {"tipo": "pago_tarjeta", "monto": 200000}),
    ("pagué unos zapatos con la tarjeta, 150 mil",
     {"tipo": "gasto", "categoria": "compras", "monto": 150000, "medio_pago": "tarjeta"}),
    ("pago tarjeta almuerzo 18 mil", {"tipo": "gasto", "categoria": "comida", "monto": 18000, "medio_pago": "tarjeta"}),
    ("pago tarjeta corte de pelo 25 mil", {"tipo": "gasto", "monto": 25000, "medio_pago": "tarjeta"}),
    ("hoy pasé la tarjeta por 120 mil", {"tipo": "gasto", "monto": 120000, "medio_pago": "tarjeta"}),
    ("seguro de la tarjeta 15 mil", {"tipo": "gasto", "categoria": "seguros", "monto": 15000}),
    ("pagué la cuota del préstamo, 200 mil", {"tipo": "gasto", "categoria": "otros", "monto": 200000}),
    # Comprar a cuotas es crédito; pagar una cuota de algo no; y pagar cuotas de la tarjeta es pagar la tarjeta.
    ("zapatos 300 mil a 3 cuotas", {"tipo": "gasto", "monto": 300000, "medio_pago": "tarjeta", "cuotas": 3}),
    ("pagué la cuota 3 de 12 del celular, 80 mil",
     {"tipo": "gasto", "monto": 80000, "medio_pago": None, "cuotas": None}),
    ("pagué la cuota 5 del televisor que saqué a 12 cuotas, 90 mil",
     {"tipo": "gasto", "monto": 90000, "medio_pago": None, "cuotas": None}),
    ("pagué la moto que financié a 36 cuotas, 350 mil",
     {"tipo": "gasto", "monto": 350000, "medio_pago": None, "cuotas": None}),
    ("cuota inicial de la moto 2 millones, el resto a 36 cuotas",
     {"tipo": "gasto", "monto": 2000000, "medio_pago": None, "cuotas": None}),
    ("pagué 2 cuotas de la tarjeta, 300 mil", {"tipo": "pago_tarjeta", "monto": 300000, "cuotas": None}),
    ("¿cuánto llevo gastado este mes?", None),
]
TIPOS_AUDIO = {".ogg": "audio/ogg", ".oga": "audio/ogg", ".mp3": "audio/mp3", ".wav": "audio/wav"}


def mostrar(datos):
    if datos["tipo"] != "turno":
        datos = dict(datos, categoria=f"{datos['categoria']} ({categorias.nombre(datos['categoria'])})")
    print("  " + json.dumps(datos, ensure_ascii=False))


async def main() -> int:
    parser = argparse.ArgumentParser(description="Prueba la parte de IA del bot de finanzas")
    parser.add_argument("frase", nargs="*", help="frase a probar")
    parser.add_argument("--audio", help="ruta de una nota de voz (.ogg, .mp3 o .wav)")
    parser.add_argument("--sin-turnos", action="store_true", help="prueba como otra persona: sin turnos y sin tus PISTAS")
    args = parser.parse_args()
    logging.basicConfig(level=logging.WARNING, format="%(levelname)s %(name)s: %(message)s")
    turnos = not args.sin_turnos  # lo que solo tiene el administrador: los turnos y sus PISTAS

    print(f"Modelo: {ia_gemini.modelo_actual()} | Hoy en Colombia: {ia_gemini.hoy_colombia()} | "
          f"Turnos: {'sí' if turnos else 'no'}")
    calificar = not args.frase and not args.audio and turnos
    if args.audio:
        ruta = Path(args.audio)
        tipo = TIPOS_AUDIO.get(ruta.suffix.lower())
        if tipo is None:
            print(f"Formato no soportado: {ruta.suffix}. Usa .ogg, .mp3 o .wav")
            return 2
        entradas = [(ruta.name, None, lambda: ia_gemini.interpretar_audio(ruta.read_bytes(), tipo, turnos=turnos,
                                                                                con_pistas=turnos))]
    else:
        frases = [(" ".join(args.frase), None)] if args.frase else EJEMPLOS
        entradas = [(f, e, (lambda f=f: ia_gemini.interpretar_texto(f, turnos=turnos, con_pistas=turnos)))
                    for f, e in frases]

    if len(entradas) > 1:
        print(f"Son {len(entradas)} frases, con {ESPERA} segundos entre una y otra: tarda unos dos minutos.")
    fallas = errores = 0
    for numero, (nombre, esperado, llamada) in enumerate(entradas):
        if numero > 0:
            await asyncio.sleep(ESPERA)
        print(f"\n> {nombre}")
        datos = None
        try:
            datos = await llamada()
            mostrar(datos)
        except ia_gemini.MensajeSinRegistro as e:
            print(f"  ({e})")
        except ia_gemini.IAError as e:  # Gemini no respondió: clave, modelo, límite o internet
            print(f"  ❌ {e}")
            fallas += 1
            continue
        if calificar:
            bien = datos is None if esperado is None else (
                datos is not None and all(datos[k] == v for k, v in esperado.items()))
            errores += not bien
            print("  ✔ como se esperaba" if bien else f"  ✘ se esperaba {json.dumps(esperado, ensure_ascii=False)}")

    if fallas:
        print("\nHay un problema con Gemini: revisa los mensajes de arriba.")
        return 1
    if errores:
        print(f"\nGemini responde, pero se equivocó en {errores} de {len(entradas)}.")
        return 1
    print("\nTodo bien: la parte de IA funciona.")
    return 0


if __name__ == "__main__":
    sys.exit(asyncio.run(main()))
