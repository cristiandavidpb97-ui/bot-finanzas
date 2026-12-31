# Bot de finanzas personales en Telegram

Registra gastos e ingresos con un mensaje o una nota de voz: «almuerzo 18 lucas», «uber 12 mil en efectivo», «me pagaron 150 mil por una reunión». Gemini convierte el mensaje en un registro ordenado; el bot lo valida, lo guarda en SQLite, lo compara con el presupuesto del mes y avisa antes de que te pases.

Está hecho en Python y corre las 24 horas en una Raspberry Pi 4.

## Qué hace

- **Entiende español de Colombia.** «Lucas», «palo», «42 de costillas», «ayer», «por Nequi». También notas de voz.
- **Varias cuentas.** Cada persona usa el mismo bot y solo ve lo suyo. Quien llega nuevo queda pendiente hasta que el administrador lo aprueba con un botón.
- **Presupuesto por categoría.** Topes mensuales, con un aviso al llegar al 80 % y otro si te pasas. El día 1 manda el reporte del mes que terminó y trae los topes al mes nuevo.
- **Medio de pago.** Si no lo dijiste, lo pregunta con botones: crédito, débito o efectivo.
- **Cuotas e intereses.** «Zapatos 300 mil a 3 cuotas» queda con crédito, y te dice cuántos intereses vas a pagar con la tasa que tenía tu tarjeta ese mes. El día 1 te pregunta si la tasa cambió.
- **Corregir sin borrar.** `/corregir 45 valor 90000` arregla el valor, la fecha o la categoría de un movimiento. Te dice qué cambió en tus topes, tu plan y tu factura, y se puede deshacer.
- **Plan de gastos.** Le mandas un Excel con lo que piensas gastar, te muestra un resumen y solo lo guarda si confirmas. Al registrar un gasto te pregunta si es alguno de los que tenías planeados, y `/plan` dice cuánto ahorras y qué falta. «Ponerse al día» une en grupo los que ya habías registrado, y por los demás pregunta de a uno.
- **Factura de la tarjeta.** Con los días de corte y de pago, `/tarjeta` dice cuánto va la próxima factura: tus compras, las cuotas de las anteriores, los intereses y lo que falta por comprar del plan. «Completarlos» pregunta, uno por uno, por los gastos que quedaron sin medio de pago o sin cuotas.
- **Entrada al tablero web.** `/dashboard` te da un código para entrar al tablero, que es otro proyecto. Dura 10 minutos y sirve una sola vez.
- **No cuenta dos veces.** Pagar la factura de la tarjeta no es un gasto, porque cada compra ya se registró. El bot lo reconoce y no la suma.
- **Tus datos son tuyos.** `/exportar` manda todos tus movimientos en Excel.
- **Turnos de trabajo.** El administrador anota horas extra y recargos, que van a una hoja de Google Sheets.

## Cómo funciona

```mermaid
flowchart LR
    P["Persona en Telegram"] -->|"texto, voz o botón"| B["bot.py"]
    B -->|"mensaje"| I["ia_gemini.py"]
    I -->|"consulta"| G["Gemini"]
    G -->|"JSON con estructura fija"| I
    I -->|"registro validado"| B
    B -->|"Excel del plan"| E["plan_excel.py"]
    E -->|"gastos planeados"| B
    B -->|"un gasto y el plan"| C["parecidos.py"]
    C -->|"a qué se parece"| B
    B --> D["db.py"]
    D --> S[("SQLite")]
    S -->|"vistas"| T["Tablero web<br/>(otro proyecto)"]
    S -->|"copia diaria"| R["Google Drive"]
    B -->|"turnos"| H["Google Sheets"]
```

| Archivo | Para qué sirve |
|---|---|
| `bot.py` | Conversación en Telegram: cuentas, registro, correcciones, botones, topes, cuotas, plan, factura, reportes y tareas del día 1 |
| `ia_gemini.py` | Le pide a Gemini que entienda cada mensaje y revisa la respuesta |
| `plan_excel.py` | Lee el Excel del plan en un proceso aparte, con un tope de memoria y otro de tiempo |
| `parecidos.py` | Busca qué gastos y qué cosas del plan se parecen, en qué orden ofrecerlos y cuáles son pareja segura |
| `db.py` | Todo lo que se guarda y se consulta en SQLite |
| `categorias.py` | La lista de categorías, con lo que va en cada una |
| `probar_ia.py` | Frases de ejemplo contra el Gemini de verdad, con calificación |
| `pruebas/pruebas_bot.py` | Pruebas de todo el bot, sin red y con datos inventados |
| `actualizar.sh` | Instala la última versión en la Pi y vuelve atrás sola si algo falla |
| `pruebas/pruebas_actualizar.py` | Pruebas de `actualizar.sh`, con un GitHub y una Pi de mentira |
| `servicios/` | Servicios de systemd y respaldo diario |

## Los datos

| Tabla | Qué guarda |
|---|---|
| `transacciones` | Cada gasto o ingreso: fecha, categoría, monto, descripción, medio de pago, cuotas, dueño y a qué cosa del plan pertenece |
| `presupuestos` | El tope de cada categoría, por persona y mes |
| `tasas` | La tasa de la tarjeta de cada persona, mes por mes |
| `saldos_tarjeta` | Lo que llega en cada factura y no está en el bot, como cuotas viejas y seguro |
| `plan` | Lo que cada persona planea gastar, con lo que corrigió en el bot |
| `usuarios` | Cuentas, con su rol, su estado (pendiente, activa o rechazada), los días de su tarjeta y el SHA-256 de su código para el tablero |
| `categorias` | Copia de `categorias.py`, para que las consultas muestren nombres |
| `alertas` y `hechos` | Qué avisos y tareas ya se hicieron, para no repetirlos |

Las vistas `v_movimientos`, `v_presupuesto_mes`, `v_plan`, `v_plan_mes`, `v_tarjeta` y `v_cuentas` son el contrato con el tablero: él lee las vistas y no las tablas, así el esquema puede cambiar por dentro sin romperlo. `plan_detalle` es solo para el bot. Por ejemplo, en qué se fue el presupuesto de diciembre:

```sql
SELECT categoria_nombre, presupuesto, gastado, pct
FROM v_presupuesto_mes
WHERE usuario_id = 111111111 AND mes = '2026-12'
ORDER BY pct DESC;
```

## Decisiones de diseño

- **La IA propone y el código decide.** Gemini responde con una estructura fija (Pydantic) y después el código revisa montos, fechas, categorías y horas. Una fecha futura se corrige; un turno de 70 horas se rechaza.
- **Nunca decir «no pude guardar» si sí se guardó.** Si Telegram falla después de escribir en la base, el bot lo aclara. De lo contrario, la persona repite el gasto y el presupuesto queda inflado.
- **Un archivo ajeno se abre aparte.** Con 34 KB se puede armar un Excel que gasta 2 GB de memoria al abrirse. Por eso se lee en otro proceso, con límites: si se pasa, se cierra ese proceso y el bot sigue contestando.
- **Tareas que se pueden repetir sin daño.** Cada reporte y cada aviso queda anotado, para no repetirlo. Si el día 1 el bot estaba apagado o sin internet, lo intenta cada 15 minutos hasta el día 3.
- **Actualizar con marcha atrás.** `actualizar.sh` copia la base, baja los cambios, corre las pruebas, reinicia el bot y espera a que avise que arrancó. Si algo falla, devuelve el código y las librerías; si se fue la luz a mitad de camino, lo hace la próxima vez que lo corras.
- **El repositorio no conoce a nadie.** Claves, nombres y pistas personales van en `.env`, y `.gitignore` es una lista de lo permitido: lo que no está nombrado no se sube.

## Pruébalo

Necesitas Python 3.11 o más nuevo, un bot creado con [@BotFather](https://t.me/BotFather) y una clave de [Google AI Studio](https://aistudio.google.com/apikey).

```bash
git clone https://github.com/USUARIO/bot-finanzas.git
cd bot-finanzas
python3 -m venv venv
./venv/bin/python -m pip install -r requirements.txt
cp .env.ejemplo .env        # y llena TELEGRAM_TOKEN, MI_TELEGRAM_ID y GEMINI_API_KEY
./venv/bin/python bot.py
```

La base se crea sola la primera vez. En Windows, cambia `./venv/bin/python` por `venv\Scripts\python`.

Las pruebas no necesitan ninguna clave:

```bash
./venv/bin/python pruebas/pruebas_bot.py
```

Si cambias `actualizar.sh`, corre también `python3 pruebas/pruebas_actualizar.py` (solo sirve en Linux).

Para dejarlo corriendo en una Raspberry Pi, con respaldo diario y actualizaciones desde GitHub, sigue [docs/instalacion.md](docs/instalacion.md).

## Privacidad

- En Telegram nadie ve los movimientos de otra persona. Quien administra el equipo sí tiene acceso al archivo de la base.
- El texto y las notas de voz pasan por Gemini. En el plan gratuito, [Google puede usar ese contenido para mejorar sus productos](https://ai.google.dev/gemini-api/terms) y pide no enviar información sensible; en el plan pago no lo usa para eso.
- El Excel del plan no pasa por Gemini ni se guarda: solo quedan los gastos que confirmas.
- El registro del servidor no guarda montos, descripciones, transcripciones ni códigos para el tablero.

## Límites conocidos

- Un mensaje, un registro: «almuerzo 18 mil y taxi 9 mil» hay que mandarlo en dos.
- Atiende un mensaje a la vez, menos los Excel, que se leen aparte. Alcanza para una familia, no para cientos de personas.
- Telegram guarda los mensajes pendientes hasta 24 horas: si el bot pasa más tiempo apagado, los más viejos se pierden.
