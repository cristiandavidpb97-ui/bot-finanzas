"""
db.py - Todo lo que el bot guarda y consulta en finanzas.db (varias cuentas).

Cada movimiento, tope y alerta lleva el telegram_id de su dueño (usuario_id),
así cada persona solo ve lo suyo. Las fechas se guardan como texto YYYY-MM-DD
y los meses como YYYY-MM.
"""
from __future__ import annotations

import contextlib
import datetime
import hashlib
import os
import secrets
import sqlite3

import categorias as cats


def ruta_base() -> str:
    """La ruta de la base se lee en cada conexión, así DB_PATH sirve aunque el .env se cargue después."""
    return os.getenv("DB_PATH") or "finanzas.db"


VERSION = 2
MEDIOS = ("tarjeta", "debito", "efectivo")
# En la base sigue siendo "tarjeta", que es lo que leen el dashboard y las versiones anteriores del bot
NOMBRE_MEDIO = {"tarjeta": "Crédito", "debito": "Débito", "efectivo": "Efectivo"}
MINUTOS_CODIGO = 10  # lo que dura un código. El dashboard cuenta con que son 10: así calcula cuándo se pidió

TABLAS = """
CREATE TABLE IF NOT EXISTS usuarios (
    telegram_id   INTEGER PRIMARY KEY,
    nombre        TEXT NOT NULL,
    rol           TEXT NOT NULL DEFAULT 'usuario' CHECK (rol IN ('admin', 'usuario')),
    estado        TEXT NOT NULL DEFAULT 'pendiente' CHECK (estado IN ('pendiente', 'activo', 'rechazado')),
    creado        TEXT NOT NULL DEFAULT (datetime('now')),
    reportes      INTEGER NOT NULL DEFAULT 1,
    corte_tarjeta INTEGER,
    pago_tarjeta  INTEGER,
    hoja_nomina   TEXT
);

CREATE TABLE IF NOT EXISTS categorias (
    clave  TEXT PRIMARY KEY,
    nombre TEXT NOT NULL,
    tipo   TEXT NOT NULL CHECK (tipo IN ('gasto', 'ingreso')),
    orden  INTEGER NOT NULL,
    ayuda  TEXT NOT NULL DEFAULT ''
);

CREATE TABLE IF NOT EXISTS transacciones (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    fecha       TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    tipo        TEXT CHECK (tipo IN ('ingreso', 'gasto')),
    subtipo     TEXT,
    monto       REAL,
    descripcion TEXT,
    usuario_id  INTEGER,
    medio_pago  TEXT,
    plan_id     INTEGER,
    creado      TEXT
);

CREATE TABLE IF NOT EXISTS presupuestos (
    usuario_id INTEGER NOT NULL,
    mes        TEXT NOT NULL,
    categoria  TEXT NOT NULL,
    monto      REAL NOT NULL CHECK (monto >= 0),
    PRIMARY KEY (usuario_id, mes, categoria)
);

CREATE TABLE IF NOT EXISTS alertas (
    usuario_id INTEGER NOT NULL,
    mes        TEXT NOT NULL,
    categoria  TEXT NOT NULL,
    nivel      INTEGER NOT NULL,
    PRIMARY KEY (usuario_id, mes, categoria, nivel)
);

CREATE TABLE IF NOT EXISTS hechos (
    clave  TEXT PRIMARY KEY,
    cuando TEXT NOT NULL DEFAULT (datetime('now'))
);

CREATE TABLE IF NOT EXISTS tasas (
    usuario_id INTEGER NOT NULL,
    mes        TEXT NOT NULL,
    tasa_ea    REAL NOT NULL,
    tasa_mes   REAL NOT NULL,
    PRIMARY KEY (usuario_id, mes)
);

CREATE TABLE IF NOT EXISTS saldos_tarjeta (
    usuario_id INTEGER NOT NULL,
    mes        TEXT NOT NULL,                        -- en el que se paga esa factura
    saldo      REAL NOT NULL,                        -- lo que llega en ella y no está en el bot. 0 también es una respuesta
    PRIMARY KEY (usuario_id, mes)
);

CREATE TABLE IF NOT EXISTS plan (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    usuario_id  INTEGER NOT NULL,
    fecha       TEXT NOT NULL,                       -- de aquí hasta 'semanal', lo que dice el Excel
    concepto    TEXT NOT NULL,
    presupuesto REAL NOT NULL,
    medio_pago  TEXT,
    categoria   TEXT NOT NULL,
    nota        TEXT,
    semanal     INTEGER NOT NULL DEFAULT 0,
    fecha_bot   TEXT,                                -- lo que se corrige en el bot: manda sobre el Excel
    medio_bot   TEXT,
    cierre      TEXT,                                -- 'completo', 'abierto' (faltan compras) o 'descartado' (no lo voy a hacer)
    creado      TEXT NOT NULL DEFAULT (datetime('now')),
    UNIQUE (usuario_id, fecha, concepto)
);

CREATE INDEX IF NOT EXISTS idx_mov_usuario_fecha ON transacciones (usuario_id, fecha);
CREATE INDEX IF NOT EXISTS idx_mov_plan ON transacciones (plan_id);
"""

# Columnas que llegaron después que su tabla. Van aparte porque CREATE TABLE IF NOT EXISTS no le hace nada a
# una tabla que ya existe: la base de la Pi se quedaría sin ellas.
COLUMNAS_NUEVAS = [
    ("transacciones", "cuotas", "INTEGER"),                          # vacío: todavía no ha dicho a cuántas
    ("transacciones", "sin_interes", "INTEGER NOT NULL DEFAULT 0"),  # 1: promoción sin intereses
    ("transacciones", "fuera_plan", "INTEGER NOT NULL DEFAULT 0"),   # 1: la persona dijo que no está en su plan
    ("usuarios", "codigo", "TEXT"),        # el SHA-256 del último código que pidió para entrar al dashboard
    ("usuarios", "codigo_vence", "TEXT"),  # en UTC, como 'creado'
    ("plan", "va_con", "INTEGER"),         # «Iba en otra compra»: el número de lo otro del plan que se pagó en esa compra
    ("usuarios", "tarjeta_desde", "TEXT"),  # el primer día de compras que suma la factura. Lo de antes va en los saldos
]

# Vistas que lee el dashboard (otro proyecto). Todas traen usuario_id: quien las lea debe filtrar
# siempre por la cuenta, o mezclaría los gastos de varias personas. En v_cuentas busca de quién es un código.
VISTAS = """
DROP VIEW IF EXISTS v_movimientos;
CREATE VIEW v_movimientos AS
SELECT t.id,
       t.usuario_id,
       date(t.fecha)                     AS fecha,
       substr(t.fecha, 1, 7)             AS mes,
       t.tipo,
       t.subtipo                         AS categoria,
       COALESCE(c.nombre, t.subtipo)     AS categoria_nombre,
       t.monto,
       t.descripcion,
       t.medio_pago,
       t.plan_id,
       (t.plan_id IS NOT NULL)           AS planeado
FROM transacciones t
LEFT JOIN categorias c ON c.clave = t.subtipo;

DROP VIEW IF EXISTS v_presupuesto_mes;
CREATE VIEW v_presupuesto_mes AS
SELECT m.usuario_id,
       m.mes,
       m.categoria,
       COALESCE(c.nombre, m.categoria)      AS categoria_nombre,
       SUM(m.presupuesto)                   AS presupuesto,
       SUM(m.gastado)                       AS gastado,
       SUM(m.presupuesto) - SUM(m.gastado)  AS restante,
       CASE WHEN SUM(m.presupuesto) > 0
            THEN ROUND(100.0 * SUM(m.gastado) / SUM(m.presupuesto), 1) END AS pct
FROM (SELECT usuario_id, mes, categoria, monto AS presupuesto, 0.0 AS gastado
      FROM presupuestos
      UNION ALL
      SELECT usuario_id, substr(fecha, 1, 7), subtipo, 0.0, COALESCE(monto, 0)
      FROM transacciones
      WHERE tipo = 'gasto') m
LEFT JOIN categorias c ON c.clave = m.categoria
GROUP BY m.usuario_id, m.mes, m.categoria;

DROP VIEW IF EXISTS v_cuentas;
CREATE VIEW v_cuentas AS
SELECT telegram_id                                                    AS usuario_id,
       nombre,
       CASE WHEN codigo_vence > datetime('now') THEN codigo END       AS codigo,
       CASE WHEN codigo_vence > datetime('now') THEN codigo_vence END AS codigo_vence
FROM usuarios
WHERE estado = 'activo';
"""

# Las tres vistas del plan y v_tarjeta empiezan con estos mismos pasos. Están escritos una sola vez, para que el bot y el
# dashboard nunca digan cosas distintas. Y se copian en cada vista, en vez de que una lea otra: si el código vuelve a una versión
# anterior, que rehace solo las suyas, las demás siguen sirviendo.
# Si algo está hecho no se guarda, se calcula: al borrar el gasto vuelve a quedar pendiente. El - 1 es para que no falten
# solo los centavos: una fórmula del Excel puede dar 33.333,33.
PASOS_PLAN = """
WITH compras AS (  -- cuánto suman los gastos unidos a cada cosa del plan
    SELECT usuario_id, plan_id, COUNT(*) AS cuantas, SUM(monto) AS total, MAX(fecha) AS ultima
    FROM transacciones
    WHERE tipo = 'gasto' AND plan_id IS NOT NULL
    GROUP BY usuario_id, plan_id
),
cosas AS (  -- lo que dice el Excel, con lo que se corrigió en el bot. Lo semanal va hasta el último de sus 7 días
    SELECT p.id, p.usuario_id, p.concepto, p.presupuesto, p.categoria, p.nota, p.semanal, p.cierre, p.va_con,
           COALESCE(p.fecha_bot, p.fecha)                                       AS fecha,
           date(COALESCE(p.fecha_bot, p.fecha), iif(p.semanal, '+6', '+0') || ' days')  AS hasta,
           COALESCE(p.medio_bot, p.medio_pago)                                  AS medio_pago,
           COALESCE(c.cuantas, 0)                                               AS compras,
           COALESCE(c.total, 0)                                                 AS van,
           c.ultima                                                             AS su_ultima
    FROM plan p
    LEFT JOIN compras c ON c.usuario_id = p.usuario_id AND c.plan_id = p.id
),
compradas AS (  -- cuáles ya se terminaron de comprar
    SELECT *, (compras > 0 AND (cierre IS 'completo'
                                OR van > presupuesto - 1
                                OR (semanal AND hasta < date('now', '-5 hours')))) AS comprada
    FROM cosas
),
cerradas AS (  -- cómo se cerró cada una. Si tiene compras propias, lo que se dijo antes de ellas ya no vale. Y si iba en
               -- otra compra, vale cuando esa otra se terminó de comprar: mientras vaya a medias, esta sigue pendiente
    SELECT a.*, COALESCE(a.su_ultima, b.su_ultima) AS ultima,
           CASE WHEN a.comprada THEN 'compra'
                WHEN a.compras > 0 THEN NULL
                WHEN a.cierre IS 'descartado' THEN 'no_lo_hare'
                WHEN b.comprada THEN 'otra_compra' END AS cerrado_por
    FROM compradas a
    LEFT JOIN compradas b ON b.usuario_id = a.usuario_id AND b.id = a.va_con AND b.comprada
),
detalle AS (  -- y en qué mes cuenta su plata: el de la última compra o, si no se va a hacer, el que tenía planeado. 'dia_compra'
              -- dice en qué factura va: lo que ya pasó y sigue pendiente se compraría hoy, y no en su fecha. Una semana que
              -- terminó sin compras ya no se va a comprar, y no tiene día
    SELECT *, (cerrado_por IS NOT NULL)                                         AS hecho,
              (cerrado_por IS NULL AND hasta < date('now', '-5 hours'))         AS sin_revisar,
              substr(iif(cerrado_por IS 'no_lo_hare', fecha, ultima), 1, 7)     AS cuenta_en,
              CASE WHEN cerrado_por IN ('compra', 'otra_compra') THEN date(ultima)
                   WHEN cerrado_por IS NULL AND NOT (semanal AND hasta < date('now', '-5 hours'))
                   THEN max(fecha, date('now', '-5 hours')) END                 AS dia_compra
    FROM cerradas
)"""


# En qué factura va cada compra. Estas funciones escriben pedazos de SQL, y son el único lugar con esa regla: la usan
# v_tarjeta, v_plan y las consultas de /tarjeta, más abajo. En todas, 'p' es el renglón de la persona en el paso «tarjetas»,
# y una factura se nombra por el día 1 del mes en que cierra ('cierra')

PASO_TARJETAS = """tarjetas AS (  -- los días de cada persona. Con corte 20 y pago 10, se paga al mes siguiente del corte
    SELECT telegram_id AS usuario_id, corte_tarjeta AS corte, pago_tarjeta AS pago, tarjeta_desde AS desde,
           (pago_tarjeta <= corte_tarjeta) AS al_otro_mes
    FROM usuarios
    WHERE corte_tarjeta IS NOT NULL AND pago_tarjeta IS NOT NULL
)"""


def _dia_del_mes(mes: str, dia: str) -> str:
    """Ese día de ese mes. Si no existe, el último: el 31 de febrero es el 28."""
    return f"min(date({mes}, '+' || ({dia} - 1) || ' days'), date({mes}, '+1 month', '-1 day'))"


def _cuando_cierra(dia: str) -> str:
    """La factura de lo que se compra ese día: hasta el corte, la que cierra ese mes. Desde el día después, la siguiente."""
    mes = f"date({dia}, 'start of month')"
    return f"iif({dia} <= {_dia_del_mes(mes, 'p.corte')}, {mes}, date({mes}, '+1 month'))"


def _la_que_se_paga(mes: str) -> str:
    """La factura que se paga ese mes, escrito como '2027-01'."""
    return f"date({mes} || '-01', '-' || p.al_otro_mes || ' months')"


def _fecha_pago(cierra: str) -> str:
    return _dia_del_mes(f"date({cierra}, '+' || p.al_otro_mes || ' months')", "p.pago")


PASO_FALTAN = f"""faltan AS (  -- lo que una factura no puede sumar bien: los gastos y lo pendiente del plan sin medio de pago, y las
              -- compras con tarjeta sin confirmar las cuotas. v_tarjeta los cuenta y /tarjeta los pregunta, con esta misma regla
    SELECT t.usuario_id, 'gasto' AS que, t.id, {_cuando_cierra('date(t.fecha)')} AS cierra,
           (t.medio_pago IS NULL) AS sin_medio, t.monto AS cuanto
    FROM tarjetas p
    JOIN transacciones t ON t.usuario_id = p.usuario_id AND t.fecha >= p.desde
    WHERE t.tipo = 'gasto' AND (t.medio_pago IS NULL OR (t.medio_pago = 'tarjeta' AND t.cuotas IS NULL))
    UNION ALL
    SELECT d.usuario_id, 'plan', d.id, {_cuando_cierra('d.dia_compra')}, 1, d.presupuesto - d.van
    FROM tarjetas p
    JOIN detalle d ON d.usuario_id = p.usuario_id
    WHERE NOT d.hecho AND d.medio_pago IS NULL AND d.dia_compra IS NOT NULL
)"""


DIAS_FACTURA = f"""{_fecha_pago('p.cierra')} AS fecha_pago,
       date({_dia_del_mes("date(p.cierra, '-1 month')", 'p.corte')}, '+1 day') AS corte_desde,
       {_dia_del_mes('p.cierra', 'p.corte')} AS corte_hasta"""

# plan_detalle la usa el bot. Las otras son para el dashboard, y el bot también lee v_plan_mes en /plan y v_tarjeta en /tarjeta.
VISTAS_PLAN = f"""
DROP VIEW IF EXISTS plan_detalle;
CREATE VIEW plan_detalle AS {PASOS_PLAN}
SELECT * FROM detalle;

DROP VIEW IF EXISTS v_plan;
CREATE VIEW v_plan AS {PASOS_PLAN},
{PASO_TARJETAS},
pagadas AS (  -- cómo se paga cada cosa: si ya está comprada, vale con lo que se pagó y no con lo planeado. El + hace que SQLite
              -- busque por plan_id. Sin él recorre todos los gastos de la persona, y con años de datos tarda 100 veces más
    SELECT d.*, CASE WHEN d.cerrado_por IN ('compra', 'otra_compra')
                     THEN (SELECT t.medio_pago FROM transacciones t
                           WHERE +t.usuario_id = d.usuario_id AND t.tipo = 'gasto'
                             AND t.plan_id = iif(d.cerrado_por = 'compra', d.id, d.va_con)
                           ORDER BY t.fecha DESC, t.id DESC LIMIT 1)
                     ELSE d.medio_pago END AS se_paga_con
    FROM detalle d
)
SELECT d.id,
       d.usuario_id,
       d.fecha,
       substr(d.fecha, 1, 7)                AS mes,
       d.concepto,
       d.categoria,
       COALESCE(c.nombre, d.categoria)      AS categoria_nombre,
       d.presupuesto,
       d.se_paga_con                        AS medio_pago,
       d.hecho,
       iif(d.hecho, d.van, NULL)            AS gastado,
       iif(d.hecho, d.presupuesto - d.van, NULL) AS diferencia,
       CASE WHEN NOT d.hecho THEN 'pendiente'
            WHEN d.presupuesto - d.van >= 1 THEN 'ahorrado'
            WHEN d.presupuesto - d.van > -1 THEN 'justo'
            ELSE 'deficit' END              AS estado,
       iif(d.se_paga_con = 'tarjeta', {_fecha_pago(_cuando_cierra('d.dia_compra'))}, NULL) AS se_paga_el,
       d.nota,
       iif(d.hecho, d.cuenta_en, NULL)      AS cuenta_en,
       d.cerrado_por,
       d.semanal,
       d.van,  -- a diferencia de 'gastado', también dice cuánto suma lo que va a medias
       d.sin_revisar
FROM pagadas d
LEFT JOIN categorias c ON c.clave = d.categoria
LEFT JOIN tarjetas p ON p.usuario_id = d.usuario_id;

DROP VIEW IF EXISTS v_plan_mes;
CREATE VIEW v_plan_mes AS {PASOS_PLAN},
excel AS (  -- de qué día a qué día va el plan. Con las fechas del Excel: mover algo en el bot no lo alarga
    SELECT usuario_id, MIN(fecha) AS primero, MAX(date(fecha, iif(semanal, '+6', '+0') || ' days')) AS ultimo
    FROM plan
    GROUP BY usuario_id
),
contados AS (  -- los meses en que se cuenta lo de fuera del plan. Con menos de 3 cosas es un recordatorio, no un plan
    SELECT p.usuario_id, substr(p.fecha, 1, 7) AS mes,
           max(e.primero, substr(p.fecha, 1, 7) || '-01')                            AS desde,
           min(e.ultimo, date(substr(p.fecha, 1, 7) || '-01', '+1 month', '-1 day')) AS hasta
    FROM plan p
    JOIN excel e ON e.usuario_id = p.usuario_id
    GROUP BY p.usuario_id, substr(p.fecha, 1, 7)
    HAVING COUNT(*) >= 3
),
partes AS (  -- lo de cada mes, en renglones que después se suman
    SELECT usuario_id, substr(fecha, 1, 7) AS mes, 1 AS planeados, hecho AS hechos, sin_revisar, 0 AS presupuesto,
           0 AS gastado, 0 AS descartado, 0 AS fuera, 0 AS fuera_cuantos, 0 AS en_curso_gastado, 0 AS en_curso_presupuesto
    FROM detalle
    UNION ALL
    SELECT usuario_id, cuenta_en, 0, 0, 0, iif(hecho, presupuesto, 0), iif(hecho, van, 0),
           iif(cerrado_por IS 'no_lo_hare', presupuesto, 0), 0, 0, iif(hecho, 0, van), iif(hecho, 0, presupuesto)
    FROM detalle
    WHERE cuenta_en IS NOT NULL
    UNION ALL
    SELECT m.usuario_id, m.mes, 0, 0, 0, 0, 0, 0, t.monto, 1, 0, 0
    FROM contados m
    JOIN transacciones t ON t.usuario_id = m.usuario_id AND date(t.fecha) BETWEEN m.desde AND m.hasta
    WHERE t.tipo = 'gasto' AND NOT EXISTS (SELECT 1 FROM plan p WHERE p.id = t.plan_id AND p.usuario_id = t.usuario_id)
)
SELECT s.usuario_id,
       s.mes,
       SUM(s.planeados)                                         AS planeados,
       SUM(s.hechos)                                            AS hechos,
       SUM(s.sin_revisar)                                       AS sin_revisar,
       SUM(s.presupuesto)                                       AS presupuesto,
       SUM(s.gastado)                                           AS gastado,
       SUM(s.descartado)                                        AS descartado,
       SUM(s.fuera)                                             AS fuera,
       SUM(s.fuera_cuantos)                                     AS fuera_cuantos,
       m.desde                                                  AS fuera_desde,
       m.hasta                                                  AS fuera_hasta,
       SUM(s.presupuesto) - SUM(s.gastado) - SUM(s.fuera)       AS ahorro,
       SUM(s.en_curso_gastado)                                  AS en_curso_gastado,
       SUM(s.en_curso_presupuesto)                              AS en_curso_presupuesto
FROM partes s
LEFT JOIN contados m ON m.usuario_id = s.usuario_id AND m.mes = s.mes
GROUP BY s.usuario_id, s.mes;

DROP VIEW IF EXISTS v_tarjeta;
CREATE VIEW v_tarjeta AS {PASOS_PLAN},
{PASO_TARJETAS},
abiertas AS (  -- en qué factura va lo que se compra hoy
    SELECT p.*, {_cuando_cierra("date('now', '-5 hours')")} AS abierta
    FROM tarjetas p
),
numeros(n) AS (  -- del 0 al 59, para repartir las compras: el bot recibe hasta 60 cuotas
    SELECT 0 UNION ALL SELECT n + 1 FROM numeros WHERE n < 59
),
creditos AS MATERIALIZED (  -- las compras con tarjeta. Sin confirmar las cuotas cuentan como 1, que no tiene intereses. La tasa
                            -- es la del mes de la compra o, si no hay, la última anterior. MATERIALIZED es para buscarla una
                            -- vez por compra, y no una por cuota
    SELECT t.usuario_id, t.monto, COALESCE(t.cuotas, 1) AS cuotas, {_cuando_cierra('date(t.fecha)')} AS cierra,
           iif(t.sin_interes OR COALESCE(t.cuotas, 1) = 1, 0,
               COALESCE((SELECT s.tasa_mes FROM tasas s
                         WHERE s.usuario_id = t.usuario_id AND s.mes <= substr(t.fecha, 1, 7)
                         ORDER BY s.mes DESC LIMIT 1), 0)) / 100 AS tasa
    FROM tarjetas p
    JOIN transacciones t ON t.usuario_id = p.usuario_id AND t.fecha >= p.desde
    WHERE t.tipo = 'gasto' AND t.medio_pago = 'tarjeta'
),
en_cuotas AS (  -- cada cuota, en su factura: siempre el mismo abono, más el interés de lo que falta por pagar
    SELECT c.usuario_id, date(c.cierra, '+' || k.n || ' months') AS cierra, k.n,
           c.monto / c.cuotas AS abono, c.monto / c.cuotas * (c.cuotas - k.n) * c.tasa AS interes
    FROM creditos c
    JOIN numeros k ON k.n < c.cuotas
),
{PASO_FALTAN},
partes AS (  -- lo de cada factura, en renglones que después se suman
    SELECT usuario_id, cierra, NULL AS saldo, iif(n > 0, abono + interes, 0) AS anteriores, iif(n = 0, abono + interes, 0) AS compras,
           0 AS pendientes, interes, 0 AS sin_medio, 0 AS sin_medio_monto, 0 AS sin_cuotas
    FROM en_cuotas
    UNION ALL
    SELECT p.usuario_id, {_la_que_se_paga('s.mes')}, s.saldo, 0, 0, 0, 0, 0, 0, 0
    FROM tarjetas p
    JOIN saldos_tarjeta s ON s.usuario_id = p.usuario_id
    UNION ALL
    SELECT p.usuario_id, {_cuando_cierra('d.dia_compra')}, NULL, 0, 0, d.presupuesto - d.van, 0, 0, 0, 0
    FROM tarjetas p
    JOIN detalle d ON d.usuario_id = p.usuario_id
    WHERE NOT d.hecho AND d.medio_pago = 'tarjeta' AND d.dia_compra IS NOT NULL
    UNION ALL
    SELECT usuario_id, cierra, NULL, 0, 0, 0, 0, sin_medio, iif(sin_medio, cuanto, 0), NOT sin_medio
    FROM faltan
    UNION ALL  -- la abierta y la anterior, por si no traen nada: el WHERE del final dice cuándo salen así
    SELECT p.usuario_id, date(p.abierta, '-' || k.n || ' months'), NULL, 0, 0, 0, 0, 0, 0, 0
    FROM abiertas p
    JOIN numeros k ON k.n < 2
),
facturas AS (  -- en pesos, sin centavos: así el total siempre da lo mismo que sumar a mano lo que se ve
    SELECT p.*, s.cierra,
           ROUND(SUM(s.saldo))            AS tu_saldo,  -- NULL si no lo ha escrito, que no es lo mismo que 0
           ROUND(SUM(s.anteriores))       AS cuotas_anteriores,
           ROUND(SUM(s.compras))          AS compras,
           ROUND(SUM(s.pendientes))       AS pendientes_plan,
           ROUND(SUM(s.interes))          AS intereses,
           SUM(s.sin_medio)               AS sin_medio,
           ROUND(SUM(s.sin_medio_monto))  AS sin_medio_monto,
           SUM(s.sin_cuotas)              AS sin_cuotas
    FROM partes s
    JOIN abiertas p ON p.usuario_id = s.usuario_id
    GROUP BY p.usuario_id, s.cierra
)
SELECT p.usuario_id,
       {DIAS_FACTURA},
       COALESCE(p.tu_saldo, 0) + p.cuotas_anteriores AS saldo_previo,
       p.compras,
       p.pendientes_plan,
       COALESCE(p.tu_saldo, 0) + p.cuotas_anteriores + p.compras + p.pendientes_plan AS total_estimado,
       p.intereses,  -- ya están dentro de los otros
       p.tu_saldo,
       p.cuotas_anteriores,
       p.sin_medio,  -- cuántas cosas no tienen medio de pago y, al lado, cuánto suman. No están en el total
       p.sin_medio_monto,
       p.sin_cuotas  -- estas sí están en el total, como si fueran a 1 cuota
FROM facturas p
-- Salen las que tienen algo y la abierta. También la que ya cerró, hasta el día en que se paga, si falta escribir su saldo:
-- con 0 no, porque la persona ya dijo que no trae nada más
WHERE COALESCE(p.tu_saldo, 0) + p.cuotas_anteriores + p.compras + p.pendientes_plan > 0
   OR p.cierra = p.abierta
   OR (p.cierra < p.abierta AND p.tu_saldo IS NULL AND {_fecha_pago('p.cierra')} >= date('now', '-5 hours'));
"""


# ----------------------------------------------------------------------------- conexión

@contextlib.contextmanager
def conectar(ruta: str | None = None):
    con = sqlite3.connect(ruta or ruta_base(), timeout=10)
    con.row_factory = sqlite3.Row
    try:
        yield con
        con.commit()
    except Exception:
        con.rollback()
        raise
    finally:
        con.close()


def version(con: sqlite3.Connection) -> int:
    return con.execute("PRAGMA user_version").fetchone()[0]


def tablas(con: sqlite3.Connection) -> set[str]:
    return {r[0] for r in con.execute("SELECT name FROM sqlite_master WHERE type = 'table'")}


def ejecutar_sql(con: sqlite3.Connection, script: str) -> None:
    """Corre varias sentencias una por una, sin cerrar la transacción abierta
    (executescript haría COMMIT antes de empezar)."""
    for sentencia in script.split(";"):
        if sentencia.strip():
            con.execute(sentencia)


def agregar_columnas(con: sqlite3.Connection) -> None:
    for tabla, columna, tipo in COLUMNAS_NUEVAS:
        if columna not in {c["name"] for c in con.execute(f"PRAGMA table_info({tabla})")}:
            con.execute(f"ALTER TABLE {tabla} ADD COLUMN {columna} {tipo}")


def crear_esquema(con: sqlite3.Connection) -> None:
    """Crea (o completa) las tablas, las categorías y las vistas."""
    ejecutar_sql(con, TABLAS)
    agregar_columnas(con)
    sincronizar_categorias(con)
    ejecutar_sql(con, VISTAS + VISTAS_PLAN)
    if version(con) < VERSION:  # nunca bajar el número: podría ser una base de una versión más nueva
        con.execute(f"PRAGMA user_version = {VERSION}")


def sincronizar_categorias(con: sqlite3.Connection) -> None:
    con.executemany(
        """INSERT INTO categorias (clave, nombre, tipo, orden, ayuda) VALUES (?, ?, ?, ?, ?)
           ON CONFLICT (clave) DO UPDATE SET nombre = excluded.nombre, tipo = excluded.tipo,
                                             orden = excluded.orden, ayuda = excluded.ayuda""",
        cats.todas(),
    )


def preparar(admin_id: int, admin_nombre: str = "Admin", ruta: str | None = None) -> None:
    """Al encender el bot: crea la base si no existe; si ya existe, la pone al día (tablas nuevas,
    categorías y vistas) sin tocar los datos. Todo o nada: si algo falla, la base queda como estaba."""
    with conectar(ruta) as con:
        if version(con) < VERSION and "transacciones" in tablas(con):
            raise RuntimeError("La base es de la versión 1 del bot (una sola cuenta) y esta versión no la puede "
                               "usar. Migra la base antes de encender el bot.")
        con.execute("PRAGMA journal_mode = WAL")  # el dashboard puede leer mientras el bot escribe
        con.execute("BEGIN IMMEDIATE")
        crear_esquema(con)
        asegurar_admin(con, admin_id, admin_nombre)


# ----------------------------------------------------------------------------- fechas

def mes_de(fecha: str | datetime.date) -> str:
    return str(fecha)[:7]


def mes_anterior(mes: str) -> str:
    anio, m = int(mes[:4]), int(mes[5:7])
    return f"{anio - 1}-12" if m == 1 else f"{anio}-{m - 1:02d}"


# ----------------------------------------------------------------------------- usuarios

def asegurar_admin(con: sqlite3.Connection, telegram_id: int, nombre: str) -> None:
    con.execute(
        """INSERT INTO usuarios (telegram_id, nombre, rol, estado) VALUES (?, ?, 'admin', 'activo')
           ON CONFLICT (telegram_id) DO UPDATE SET rol = 'admin', estado = 'activo'""",
        (telegram_id, nombre),
    )
    # Un solo admin, el del .env: si algún día cambia MI_TELEGRAM_ID, la cuenta vieja deja de serlo.
    con.execute("UPDATE usuarios SET rol = 'usuario' WHERE rol = 'admin' AND telegram_id <> ?", (telegram_id,))


def usuario(telegram_id: int) -> dict | None:
    with conectar() as con:
        fila = con.execute("SELECT * FROM usuarios WHERE telegram_id = ?", (telegram_id,)).fetchone()
    return dict(fila) if fila else None


def registrar_pendiente(telegram_id: int, nombre: str) -> bool:
    """Crea la solicitud de acceso. Devuelve False si la persona ya estaba registrada."""
    with conectar() as con:
        cur = con.execute(
            "INSERT OR IGNORE INTO usuarios (telegram_id, nombre, estado) VALUES (?, ?, 'pendiente')",
            (telegram_id, nombre),
        )
        return cur.rowcount == 1


def cambiar_estado(telegram_id: int, estado: str) -> dict | None:
    """Aprueba o rechaza una cuenta. También borra su código del dashboard: si la vuelves a aprobar, el viejo no revive."""
    with conectar() as con:
        con.execute("""UPDATE usuarios SET estado = ?, codigo = NULL, codigo_vence = NULL
                       WHERE telegram_id = ? AND rol <> 'admin'""", (estado, telegram_id))
    return usuario(telegram_id)


def nuevo_codigo(usuario_id: int) -> str | None:
    """Un código de 8 números para entrar al dashboard, que reemplaza al que la persona tuviera. En la base solo queda su
    SHA-256. Devuelve None si la cuenta no está aprobada."""
    with conectar() as con:
        con.execute("BEGIN IMMEDIATE")  # de a una persona a la vez: así dos no pueden quedar con el mismo código
        vigentes = {c["usuario_id"]: c["codigo"] for c in con.execute("SELECT usuario_id, codigo FROM v_cuentas")}
        if usuario_id not in vigentes:
            return None
        while True:
            codigo = f"{secrets.randbelow(10 ** 8):08d}"  # con sus ceros a la izquierda
            sha = hashlib.sha256(codigo.encode()).hexdigest()
            if sha not in vigentes.values():
                break
        con.execute("UPDATE usuarios SET codigo = ?, codigo_vence = datetime('now', ?) WHERE telegram_id = ?",
                    (sha, f"+{MINUTOS_CODIGO} minutes", usuario_id))
    return codigo


def actualizar_nombre(telegram_id: int, nombre: str) -> None:
    with conectar() as con:
        con.execute("UPDATE usuarios SET nombre = ? WHERE telegram_id = ? AND nombre <> ?",
                    (nombre, telegram_id, nombre))


def usuarios(estado: str | None = None) -> list[dict]:
    with conectar() as con:
        if estado:
            filas = con.execute("SELECT * FROM usuarios WHERE estado = ? ORDER BY creado", (estado,))
        else:
            filas = con.execute("SELECT * FROM usuarios ORDER BY creado")
        return [dict(f) for f in filas]


# ----------------------------------------------------------------------------- movimientos

def agregar_movimiento(usuario_id: int, fecha: str, tipo: str, categoria: str, monto: float,
                       descripcion: str, medio: str | None = None, cuotas: int | None = None,
                       sin_interes: bool = False, una_vez: str | None = None) -> int | None:
    """Guarda un movimiento y devuelve su ID. Con 'una_vez' (una clave para la tabla hechos) solo guarda la
    primera vez y después devuelve None: así, tocar dos veces un botón no repite el gasto. La clave y el
    movimiento van en la misma transacción: quedan los dos o no queda ninguno."""
    if medio not in MEDIOS:
        medio = None
    if medio != "tarjeta":  # las cuotas son solo de lo que se paga con crédito
        cuotas = None
    if medio in ("debito", "efectivo"):  # si no dijo el medio, la marca se queda esperando lo que responda
        sin_interes = False
    with conectar() as con:
        if una_vez and con.execute("INSERT OR IGNORE INTO hechos (clave) VALUES (?)", (una_vez,)).rowcount == 0:
            return None
        cur = con.execute(
            """INSERT INTO transacciones (fecha, tipo, subtipo, monto, descripcion, usuario_id, medio_pago,
                                          cuotas, sin_interes, creado)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, datetime('now'))""",
            (fecha, tipo, categoria, float(monto), descripcion, usuario_id, medio, cuotas, int(sin_interes)),
        )
        return cur.lastrowid


def movimiento(usuario_id: int, mov_id: int) -> dict | None:
    with conectar() as con:
        fila = con.execute("SELECT * FROM transacciones WHERE id = ? AND usuario_id = ?",
                           (mov_id, usuario_id)).fetchone()
    return dict(fila) if fila else None


def ultimos(usuario_id: int, n: int = 5) -> list[dict]:
    with conectar() as con:
        filas = con.execute(
            "SELECT * FROM transacciones WHERE usuario_id = ? ORDER BY id DESC LIMIT ?", (usuario_id, n))
        return [dict(f) for f in filas]


def borrar_movimiento(usuario_id: int, mov_id: int) -> dict | None:
    """Borra un movimiento propio y lo devuelve; None si no existe o es de otra persona."""
    with conectar() as con:
        fila = con.execute("SELECT * FROM transacciones WHERE id = ? AND usuario_id = ?",
                           (mov_id, usuario_id)).fetchone()
        if fila is None:
            return None
        _soltar(con, usuario_id, mov_id)
        con.execute("DELETE FROM transacciones WHERE id = ? AND usuario_id = ?", (mov_id, usuario_id))
        if fila["tipo"] == "gasto":
            _soltar_alertas(con, usuario_id, mes_de(fila["fecha"]), fila["subtipo"])
        return dict(fila)


def corregir_movimiento(usuario_id: int, mov_id: int, columna: str, valor: str | float,
                        si_dice: str | float | None = None) -> tuple[dict, dict] | None:
    """Cambia la 'fecha', el 'monto' o el 'subtipo' (la categoría) de un movimiento propio, y devuelve cómo estaba y cómo
    quedó. Lo demás no se toca: ni el ID, ni la unión con el plan, ni cómo se pagó. None si no existe, si es de otra persona
    o, con 'si_dice', si ya dice otra cosa: así «Deshacer» no se lleva por delante una corrección más nueva."""
    with conectar() as con:
        fila = con.execute("SELECT * FROM transacciones WHERE id = ? AND usuario_id = ?",
                           (mov_id, usuario_id)).fetchone()
        if fila is None:
            return None
        antes = dict(fila)
        if columna == "fecha":  # la de los movimientos de versiones viejas también trae la hora: se conserva
            hora = antes["fecha"][10:]
            valor, si_dice = valor + hora, si_dice and si_dice + hora
        if si_dice not in (None, antes[columna]):
            return None
        con.execute(f"UPDATE transacciones SET {columna} = ? WHERE id = ? AND usuario_id = ?", (valor, mov_id, usuario_id))
        if antes["tipo"] == "gasto":  # solo puede bajar lo gastado donde estaba
            _soltar_alertas(con, usuario_id, mes_de(antes["fecha"]), antes["subtipo"])
    return antes, {**antes, columna: valor}


def _soltar_alertas(con: sqlite3.Connection, usuario_id: int, mes: str, categoria: str) -> None:
    """Después de borrar o corregir un gasto: si ya no se pasa el tope (o no se llega al 80 %), esa alerta vuelve
    a quedar pendiente. Así un gasto mal escrito no deja la categoría sin avisos el resto del mes."""
    limite = con.execute("SELECT monto FROM presupuestos WHERE usuario_id = ? AND mes = ? AND categoria = ?",
                         (usuario_id, mes, categoria)).fetchone()
    if limite is None:
        return
    gasto = con.execute("""SELECT COALESCE(SUM(monto), 0) FROM transacciones
                           WHERE usuario_id = ? AND tipo = 'gasto' AND subtipo = ? AND substr(fecha, 1, 7) = ?""",
                        (usuario_id, categoria, mes)).fetchone()[0]
    for nivel, sigue in ((100, gasto > limite[0]), (80, gasto >= 0.8 * limite[0])):
        if not sigue:
            con.execute("DELETE FROM alertas WHERE usuario_id = ? AND mes = ? AND categoria = ? AND nivel = ?",
                        (usuario_id, mes, categoria, nivel))


def fijar_medio(usuario_id: int, mov_id: int, medio: str) -> bool:
    if medio not in MEDIOS:
        return False
    with conectar() as con:
        cur = con.execute("UPDATE transacciones SET medio_pago = ? WHERE id = ? AND usuario_id = ?",
                          (medio, mov_id, usuario_id))
        if medio != "tarjeta":  # si ya no es crédito, tampoco tiene cuotas
            con.execute("UPDATE transacciones SET cuotas = NULL, sin_interes = 0 WHERE id = ? AND usuario_id = ?",
                        (mov_id, usuario_id))
        return cur.rowcount == 1


def gasto(usuario_id: int, mov_id: int) -> dict | None:
    """Un gasto propio; None si no existe, es de otra persona o es un ingreso."""
    fila = movimiento(usuario_id, mov_id)
    return fila if fila and fila["tipo"] == "gasto" else None


def fijar_cuotas(usuario_id: int, mov_id: int, cuotas: int, sin_interes: bool | None = None) -> dict | None:
    """Dice a cuántas cuotas quedó un gasto propio, y lo devuelve; None si no lo encuentra. Si tenía otro medio de
    pago, pasa a crédito: solo con crédito hay cuotas. Con sin_interes en None conserva la marca que tenía: es lo
    que hacen los botones, porque ahí la persona solo dice el número."""
    with conectar() as con:
        con.execute("""UPDATE transacciones SET medio_pago = 'tarjeta', cuotas = ?,
                                                sin_interes = COALESCE(?, sin_interes)
                       WHERE id = ? AND usuario_id = ? AND tipo = 'gasto'""",
                    (cuotas, None if sin_interes is None else int(sin_interes), mov_id, usuario_id))
    return gasto(usuario_id, mov_id)


def quitar_cuotas(usuario_id: int, mov_id: int) -> dict | None:
    """Deja un gasto propio como recién registrado: sin cuotas y sin medio de pago, para volver a preguntarlo."""
    with conectar() as con:
        con.execute("""UPDATE transacciones SET medio_pago = NULL, cuotas = NULL, sin_interes = 0
                       WHERE id = ? AND usuario_id = ? AND tipo = 'gasto'""", (mov_id, usuario_id))
    return gasto(usuario_id, mov_id)


def total(usuario_id: int, mes: str, tipo: str = "gasto") -> float:
    with conectar() as con:
        valor = con.execute(
            "SELECT SUM(monto) FROM transacciones WHERE usuario_id = ? AND tipo = ? AND substr(fecha, 1, 7) = ?",
            (usuario_id, tipo, mes)).fetchone()[0]
    return float(valor or 0)


def por_categoria(usuario_id: int, mes: str, tipo: str = "gasto") -> list[tuple[str, float]]:
    with conectar() as con:
        filas = con.execute(
            """SELECT subtipo, SUM(monto) AS total FROM transacciones
               WHERE usuario_id = ? AND tipo = ? AND substr(fecha, 1, 7) = ?
               GROUP BY subtipo ORDER BY total DESC""",
            (usuario_id, tipo, mes))
        return [(f[0], float(f[1])) for f in filas]


def gastado(usuario_id: int, mes: str, categoria: str) -> float:
    with conectar() as con:
        valor = con.execute(
            """SELECT SUM(monto) FROM transacciones
               WHERE usuario_id = ? AND tipo = 'gasto' AND subtipo = ? AND substr(fecha, 1, 7) = ?""",
            (usuario_id, categoria, mes)).fetchone()[0]
    return float(valor or 0)


def para_exportar(usuario_id: int) -> list[dict]:
    with conectar() as con:
        filas = con.execute(
            """SELECT id AS "ID", fecha AS "Fecha", tipo AS "Tipo", categoria_nombre AS "Categoría",
                      monto AS "Monto", descripcion AS "Descripción", medio_pago AS "Medio de pago"
               FROM v_movimientos WHERE usuario_id = ? ORDER BY fecha DESC, id DESC""",
            (usuario_id,))
        return [dict(f) for f in filas]


# ----------------------------------------------------------------------------- topes (presupuestos)

def tope(usuario_id: int, mes: str, categoria: str) -> float | None:
    with conectar() as con:
        fila = con.execute("SELECT monto FROM presupuestos WHERE usuario_id = ? AND mes = ? AND categoria = ?",
                           (usuario_id, mes, categoria)).fetchone()
    return float(fila[0]) if fila else None


def fijar_tope(usuario_id: int, mes: str, categoria: str, monto: float) -> None:
    """Fija el tope de un mes. Con monto 0 lo quita. Reinicia las alertas de esa categoría."""
    with conectar() as con:
        if monto <= 0:
            con.execute("DELETE FROM presupuestos WHERE usuario_id = ? AND mes = ? AND categoria = ?",
                        (usuario_id, mes, categoria))
        else:
            con.execute(
                """INSERT INTO presupuestos (usuario_id, mes, categoria, monto) VALUES (?, ?, ?, ?)
                   ON CONFLICT (usuario_id, mes, categoria) DO UPDATE SET monto = excluded.monto""",
                (usuario_id, mes, categoria, float(monto)))
        con.execute("DELETE FROM alertas WHERE usuario_id = ? AND mes = ? AND categoria = ?",
                    (usuario_id, mes, categoria))


def topes(usuario_id: int, mes: str) -> list[dict]:
    """Topes del mes con lo gastado, en el orden de las categorías."""
    with conectar() as con:
        filas = con.execute(
            """SELECT v.categoria, v.categoria_nombre, v.presupuesto, v.gastado, v.pct
               FROM v_presupuesto_mes v LEFT JOIN categorias c ON c.clave = v.categoria
               WHERE v.usuario_id = ? AND v.mes = ? AND v.presupuesto > 0
               ORDER BY COALESCE(c.orden, 999)""",
            (usuario_id, mes))
        return [dict(f) for f in filas]


def tiene_topes(usuario_id: int, mes: str) -> bool:
    with conectar() as con:
        return con.execute("SELECT 1 FROM presupuestos WHERE usuario_id = ? AND mes = ? LIMIT 1",
                           (usuario_id, mes)).fetchone() is not None


def preparar_mes(usuario_id: int, mes: str) -> int:
    """La primera vez que se usa un mes, trae los topes del mes anterior si este no tiene.
    Queda anotado: si después quitas todos los topes de ese mes, no vuelven a aparecer."""
    clave = f"mes:{mes}:{usuario_id}"
    with conectar() as con:
        if con.execute("SELECT 1 FROM hechos WHERE clave = ?", (clave,)).fetchone():
            return 0
        copiados = 0
        if not con.execute("SELECT 1 FROM presupuestos WHERE usuario_id = ? AND mes = ? LIMIT 1",
                           (usuario_id, mes)).fetchone():
            origen = _mes_con_topes(con, usuario_id, mes)
            if origen:
                copiados = con.execute(
                    """INSERT INTO presupuestos (usuario_id, mes, categoria, monto)
                       SELECT usuario_id, ?, categoria, monto FROM presupuestos WHERE usuario_id = ? AND mes = ?""",
                    (mes, usuario_id, origen)).rowcount
        con.execute("INSERT OR IGNORE INTO hechos (clave) VALUES (?)", (clave,))
        return copiados


def topes_previstos(usuario_id: int, mes: str) -> dict[str, float]:
    """{categoría: tope} de un mes que quizá no ha empezado: si todavía no tiene topes, son los que le va a pasar el
    mes anterior. Solo mira: no prepara el mes ni cambia nada."""
    with conectar() as con:
        filas = con.execute("SELECT categoria, monto FROM presupuestos WHERE usuario_id = ? AND mes = ?",
                            (usuario_id, _mes_con_topes(con, usuario_id, mes)))
        return {f["categoria"]: f["monto"] for f in filas}


def _mes_con_topes(con: sqlite3.Connection, usuario_id: int, mes: str) -> str | None:
    """El mes más cercano que tiene topes: ese mismo o uno anterior. Salta los meses que nunca se prepararon (si no
    usaste el bot en febrero, marzo trae los de enero), pero se detiene en un mes que se preparó y
    quedó sin topes: eso fue a propósito."""
    origen = mes
    for _ in range(25):
        if con.execute("SELECT 1 FROM presupuestos WHERE usuario_id = ? AND mes = ? LIMIT 1",
                       (usuario_id, origen)).fetchone():
            return origen
        if con.execute("SELECT 1 FROM hechos WHERE clave = ?", (f"mes:{origen}:{usuario_id}",)).fetchone():
            return None
        origen = mes_anterior(origen)
    return None


# ----------------------------------------------------------------------------- plan de gastos

CAMPOS_PLAN = ("concepto", "presupuesto", "medio_pago", "categoria", "nota", "semanal")  # lo que puede cambiar en el Excel
CIERRES = ("completo", "abierto")  # lo que se contesta con «Ya está completo» y «Faltan compras»


def plan(usuario_id: int) -> list[dict]:
    """Todo lo que tiene planeado, por fecha, con lo que lleva gastado en cada cosa."""
    with conectar() as con:
        filas = con.execute("SELECT * FROM plan_detalle WHERE usuario_id = ? ORDER BY fecha, id", (usuario_id,))
        return [dict(f) for f in filas]


def plan_mes(usuario_id: int, mes: str) -> dict | None:
    """Cuánto ahorra en un mes del plan, con los mismos números que lee el dashboard. None si ese mes no hay nada."""
    with conectar() as con:
        fila = con.execute("SELECT * FROM v_plan_mes WHERE usuario_id = ? AND mes = ?", (usuario_id, mes)).fetchone()
    return dict(fila) if fila else None


def _del_plan(con: sqlite3.Connection, usuario_id: int, plan_id: int) -> dict | None:
    fila = con.execute("SELECT * FROM plan_detalle WHERE usuario_id = ? AND id = ?", (usuario_id, plan_id)).fetchone()
    return dict(fila) if fila else None


def unir(usuario_id: int, mov_id: int, plan_id: int) -> dict | None:
    """Une un gasto propio con algo de su plan, y devuelve cómo queda eso; None si alguno de los dos no es suyo. La unión
    se guarda solo en el gasto: por eso, al unirlo con otra cosa se suelta de la anterior."""
    with conectar() as con:
        gasto = con.execute("SELECT plan_id FROM transacciones WHERE id = ? AND usuario_id = ? AND tipo = 'gasto'",
                            (mov_id, usuario_id)).fetchone()
        planeado = _del_plan(con, usuario_id, plan_id)
        if gasto is None or planeado is None:
            return None
        if gasto["plan_id"] != plan_id:  # con un doble toque ya están unidos, y lo que contestó sigue valiendo
            _soltar(con, usuario_id, mov_id)
            _unir(con, usuario_id, [mov_id], planeado)
        return _del_plan(con, usuario_id, plan_id)


def _unir(con: sqlite3.Connection, usuario_id: int, gastos: list[int], planeado: dict) -> None:
    """Une unos gastos sueltos con algo del plan. Si son sus primeras compras, lo que se hubiera dicho antes ya no vale: que
    estaba completo, que no lo iba a hacer o que iba en otra compra."""
    if not planeado["compras"]:
        con.execute("UPDATE plan SET cierre = NULL, va_con = NULL WHERE id = ? AND usuario_id = ?",
                    (planeado["id"], usuario_id))
    con.executemany("UPDATE transacciones SET plan_id = ?, fuera_plan = 0 WHERE id = ? AND usuario_id = ?",
                    [(planeado["id"], mov_id, usuario_id) for mov_id in gastos])


def soltar(usuario_id: int, mov_id: int) -> None:
    """Deja un gasto propio por fuera del plan, y anota que la persona lo dijo: así no se le vuelve a ofrecer."""
    with conectar() as con:
        _soltar(con, usuario_id, mov_id)
        con.execute("UPDATE transacciones SET fuera_plan = 1 WHERE id = ? AND usuario_id = ?", (mov_id, usuario_id))


def _soltar(con: sqlite3.Connection, usuario_id: int, mov_id: int) -> None:
    """Quita un gasto de lo que tenía planeado. Si eso estaba completo vuelve a quedar abierto, aunque tenga más compras:
    la persona dijo «Ya está completo» contando con este gasto."""
    con.execute("""UPDATE plan SET cierre = NULL WHERE cierre = 'completo' AND usuario_id = ?
                   AND id = (SELECT plan_id FROM transacciones WHERE id = ? AND usuario_id = ?)""",
                (usuario_id, mov_id, usuario_id))
    con.execute("UPDATE transacciones SET plan_id = NULL WHERE id = ? AND usuario_id = ?", (mov_id, usuario_id))


def cerrar(usuario_id: int, mov_id: int, plan_id: int, cierre: str) -> dict | None:
    """Guarda si algo del plan ya está completo o le faltan compras, y devuelve cómo queda. None si ese gasto ya no está
    unido con eso: lo borró, lo soltó o lo unió con otra cosa."""
    with conectar() as con:
        cambio = con.execute(
            """UPDATE plan SET cierre = ? WHERE id = ? AND usuario_id = ?
               AND id = (SELECT plan_id FROM transacciones WHERE id = ? AND usuario_id = ?)""",
            (cierre, plan_id, usuario_id, mov_id, usuario_id))
        return _del_plan(con, usuario_id, plan_id) if cambio.rowcount else None


def gastos_sueltos(usuario_id: int) -> list[dict]:
    """Los gastos que todavía pueden ser de algo del plan: los que no están unidos, desde el primer día que trae el Excel. No
    van los que la persona ya dijo que no están en su plan."""
    with conectar() as con:
        filas = con.execute(
            """SELECT * FROM transacciones
               WHERE usuario_id = ? AND tipo = 'gasto' AND plan_id IS NULL AND NOT fuera_plan
                 AND fecha >= (SELECT MIN(fecha) FROM plan WHERE usuario_id = ?)
               ORDER BY fecha, id""", (usuario_id, usuario_id))
        return [dict(f) for f in filas]


def compras_unidas(usuario_id: int) -> list[dict]:
    """Los gastos unidos con algo del plan que ya está comprado, y cuánto costó eso de más ('sobra')."""
    with conectar() as con:
        filas = con.execute(
            """SELECT t.*, d.van - d.presupuesto AS sobra FROM transacciones t
               JOIN plan_detalle d ON d.usuario_id = t.usuario_id AND d.id = t.plan_id
               WHERE t.usuario_id = ? AND t.tipo = 'gasto' AND d.cerrado_por = 'compra'""", (usuario_id,))
        return [dict(f) for f in filas]


def unir_grupo(usuario_id: int, parejas: list[tuple[dict, list[dict]]], completas: bool = True) -> dict:
    """Une varias cosas del plan con sus gastos y, si van 'completas', las cierra aunque hayan costado menos; lo semanal no,
    porque se cierra solo. Si algo cambió desde que la persona vio la lista, esa pareja no se toca.

    Devuelve lo que cambió, {número del plan: (IDs de los gastos, cómo quedó, cómo estaba)}. Eso es lo que recibe
    deshacer()."""
    cambio = {}
    with conectar() as con:
        con.execute("BEGIN IMMEDIATE")
        for planeado, gastos in parejas:
            plan_id, ids = planeado["id"], [gasto["id"] for gasto in gastos]
            if not _siguen_igual(con, usuario_id, planeado, gastos):
                continue
            _unir(con, usuario_id, ids, planeado)
            if completas and not planeado["semanal"]:
                con.execute("UPDATE plan SET cierre = 'completo' WHERE id = ? AND usuario_id = ?", (plan_id, usuario_id))
            quedo, estaba = [{campo: como[campo] for campo in ("cierre", "va_con")}
                             for como in (_del_plan(con, usuario_id, plan_id), planeado)]
            cambio[plan_id] = (ids, quedo, estaba)
    return cambio


def corregir(usuario_id: int, cosas: list[dict], **nuevo) -> dict:
    """Cambia esas columnas en unas cosas del plan: cómo se cerró ('cierre'), en qué otra compra iba ('va_con'), su fecha
    ('fecha_bot') o cómo se va a pagar ('medio_bot'). La que haya cambiado desde que la persona la vio no se toca. Devuelve lo
    mismo que unir_grupo()."""
    cambio = {}
    with conectar() as con:
        con.execute("BEGIN IMMEDIATE")
        for planeado in cosas:
            plan_id = planeado["id"]
            if not _siguen_igual(con, usuario_id, planeado, []):
                continue
            estaba = con.execute(f"SELECT {', '.join(nuevo)} FROM plan WHERE id = ? AND usuario_id = ?",
                                 (plan_id, usuario_id)).fetchone()
            con.execute(f"UPDATE plan SET {', '.join(f'{campo} = ?' for campo in nuevo)} WHERE id = ? AND usuario_id = ?",
                        (*nuevo.values(), plan_id, usuario_id))
            cambio[plan_id] = ([], nuevo, dict(estaba))
    return cambio


def _siguen_igual(con: sqlite3.Connection, usuario_id: int, planeado: dict, gastos: list[dict]) -> bool:
    """Si algo del plan y esos gastos están como cuando la persona los vio."""
    ahora = _del_plan(con, usuario_id, planeado["id"])
    campos = ("fecha", "presupuesto", "compras", "cierre", "va_con")
    if ahora is None or any(ahora[campo] != planeado[campo] for campo in campos):
        return False
    filas = [con.execute("SELECT * FROM transacciones WHERE id = ? AND usuario_id = ?", (gasto["id"], usuario_id)).fetchone()
             for gasto in gastos]
    return all(fila and dict(fila) == gasto for fila, gasto in zip(filas, gastos, strict=True))


def deshacer(usuario_id: int, cambio: dict) -> set[int]:
    """Deja como estaban unas cosas del plan, y devuelve los números de las que volvieron. Lo que la persona haya cambiado
    después no se toca."""
    volvieron = set()
    with conectar() as con:
        for plan_id, (gastos, quedo, estaba) in cambio.items():
            sueltos = con.executemany(
                "UPDATE transacciones SET plan_id = NULL WHERE id = ? AND usuario_id = ? AND plan_id = ?",
                [(mov_id, usuario_id, plan_id) for mov_id in gastos]).rowcount
            if gastos and not sueltos:  # ya le había quitado todos esos gastos: si está completa, es por otros
                continue
            sigue_igual = con.execute(
                f"""UPDATE plan SET {', '.join(f'{campo} = ?' for campo in estaba)}
                    WHERE id = ? AND usuario_id = ? AND {' AND '.join(f'{campo} IS ?' for campo in quedo)}""",
                (*estaba.values(), plan_id, usuario_id, *quedo.values())).rowcount
            if sueltos or sigue_igual:
                volvieron.add(plan_id)
    return volvieron


def _identidad(gasto: dict) -> tuple[str, str]:
    """Con esto se reconoce un gasto planeado cuando el Excel vuelve a llegar: la fecha y el concepto que trae, sin que
    importen las tildes ni las mayúsculas."""
    return gasto["fecha"], cats.normalizar(gasto["concepto"])


def _comparar_plan(con: sqlite3.Connection, usuario_id: int, gastos: list[dict], sin_entender: list[dict]) -> dict:
    guardados = {_identidad(f): dict(f) for f in con.execute(
        """SELECT p.*, d.compras, d.cerrado_por
           FROM plan p JOIN plan_detalle d ON d.usuario_id = p.usuario_id AND d.id = p.id
           WHERE p.usuario_id = ? ORDER BY p.fecha, p.id""", (usuario_id,))}
    cambios = {"nuevos": [], "cambian": [], "iguales": [], "salen": [], "se_quedan": []}
    for gasto in gastos:
        antes = guardados.pop(_identidad(gasto), None)
        if antes is None:
            cambios["nuevos"].append(gasto)
        elif any(antes[campo] != gasto[campo] for campo in CAMPOS_PLAN):
            cambios["cambian"].append({**antes, **gasto, "antes": antes})
        else:
            cambios["iguales"].append(antes)
    # Los que quedan no vienen entre los gastos del Excel
    siguen = {_identidad(fila) for fila in sin_entender}  # están, pero esta vez no se entendieron: no se tocan
    for identidad, antes in guardados.items():
        destino = "iguales" if identidad in siguen else "se_quedan" if antes["compras"] or antes["cerrado_por"] else "salen"
        cambios[destino].append(antes)
    return cambios


def comparar_plan(usuario_id: int, gastos: list[dict], sin_entender: list[dict]) -> dict:
    """Qué cambiaría en el plan si se guarda lo que trae el Excel. Aquí no se cambia nada."""
    with conectar() as con:
        return _comparar_plan(con, usuario_id, gastos, sin_entender)


def guardar_plan(usuario_id: int, gastos: list[dict], sin_entender: list[dict]) -> None:
    """Deja el plan como viene en el Excel. Lo que ya no está en el Excel sale del plan, salvo que tenga compras unidas o
    que ya esté cerrado: sin eso, cambiaría la cuenta de los meses que pasaron. Lo corregido en el bot va en sus propias
    columnas, y aquí no se tocan. Todo o nada."""
    with conectar() as con:
        con.execute("BEGIN IMMEDIATE")
        cambios = _comparar_plan(con, usuario_id, gastos, sin_entender)
        con.executemany(
            """INSERT INTO plan (usuario_id, fecha, concepto, presupuesto, medio_pago, categoria, nota, semanal)
               VALUES (:usuario_id, :fecha, :concepto, :presupuesto, :medio_pago, :categoria, :nota, :semanal)""",
            [{**gasto, "usuario_id": usuario_id} for gasto in cambios["nuevos"]])
        con.executemany(
            """UPDATE plan SET concepto = :concepto, presupuesto = :presupuesto, medio_pago = :medio_pago,
                               categoria = :categoria, nota = :nota, semanal = :semanal
               WHERE id = :id AND usuario_id = :usuario_id""", cambios["cambian"])
        con.executemany("DELETE FROM plan WHERE id = :id AND usuario_id = :usuario_id", cambios["salen"])


# ----------------------------------------------------------------------------- tasa de la tarjeta

def fijar_tasa(usuario_id: int, mes: str, tasa_ea: float) -> None:
    """Guarda la tasa de la tarjeta en un mes, como la da el banco: efectiva anual (28 quiere decir 28 %).
    La de un mes no es 28 / 12, porque los intereses también suman intereses: hay que sacar una raíz. Se guarda
    ya calculada, porque no todos los SQLite saben sacarla."""
    tasa_mes = ((1 + tasa_ea / 100) ** (1 / 12) - 1) * 100
    with conectar() as con:
        con.execute(
            """INSERT INTO tasas (usuario_id, mes, tasa_ea, tasa_mes) VALUES (?, ?, ?, ?)
               ON CONFLICT (usuario_id, mes) DO UPDATE SET tasa_ea = excluded.tasa_ea, tasa_mes = excluded.tasa_mes""",
            (usuario_id, mes, tasa_ea, tasa_mes))


def tasa(usuario_id: int, mes: str) -> dict | None:
    """La tasa de lo que se compró ese mes: la suya o, si no tiene, la última anterior."""
    with conectar() as con:
        fila = con.execute("SELECT * FROM tasas WHERE usuario_id = ? AND mes <= ? ORDER BY mes DESC LIMIT 1",
                           (usuario_id, mes)).fetchone()
    return dict(fila) if fila else None


def tasas(usuario_id: int) -> list[dict]:
    """Todas las que ha tenido, de la más nueva a la más vieja."""
    with conectar() as con:
        filas = con.execute("SELECT * FROM tasas WHERE usuario_id = ? ORDER BY mes DESC", (usuario_id,))
        return [dict(f) for f in filas]


def repetir_tasa(usuario_id: int, mes: str) -> dict | None:
    """«Sigue igual»: ese mes queda con la última tasa anterior. Si ya tenía una propia, no se la cambia:
    pudieron escribirla después de la pregunta. Devuelve la que quedó."""
    with conectar() as con:
        con.execute(
            """INSERT OR IGNORE INTO tasas (usuario_id, mes, tasa_ea, tasa_mes)
               SELECT usuario_id, ?, tasa_ea, tasa_mes FROM tasas
               WHERE usuario_id = ? AND mes < ? ORDER BY mes DESC LIMIT 1""",
            (mes, usuario_id, mes))
    return tasa(usuario_id, mes)


def usa_credito(usuario_id: int) -> bool:
    """A quién preguntarle la tasa: a quien configuró su tarjeta, ya escribió una tasa o compró a cuotas."""
    with conectar() as con:
        return con.execute(
            """SELECT 1 FROM usuarios WHERE telegram_id = :uid AND corte_tarjeta IS NOT NULL
               UNION ALL SELECT 1 FROM tasas WHERE usuario_id = :uid
               UNION ALL SELECT 1 FROM transacciones
                         WHERE usuario_id = :uid AND medio_pago = 'tarjeta' AND cuotas > 1
               LIMIT 1""", {"uid": usuario_id}).fetchone() is not None


# ----------------------------------------------------------------------------- la factura de la tarjeta

def fijar_tarjeta(usuario_id: int, corte: int, pago: int, hoy: str) -> None:
    """Guarda qué día corta la tarjeta y qué día se paga. La primera vez también guarda desde cuándo se suman las compras: el
    primer día de la factura que hoy está abierta. Ese día ya no se mueve solo: si no, cada mes saldrían compras de la
    cuenta."""
    with conectar() as con:
        con.execute("UPDATE usuarios SET corte_tarjeta = ?, pago_tarjeta = ? WHERE telegram_id = ?", (corte, pago, usuario_id))
        con.execute("UPDATE usuarios SET tarjeta_desde = ? WHERE telegram_id = ? AND tarjeta_desde IS NULL",
                    (_dias_factura(con, usuario_id, dia=hoy)["corte_desde"], usuario_id))


def fijar_tarjeta_desde(usuario_id: int, dia: str) -> None:
    with conectar() as con:
        con.execute("UPDATE usuarios SET tarjeta_desde = ? WHERE telegram_id = ?", (dia, usuario_id))


def fijar_saldo(usuario_id: int, mes: str, saldo: float) -> None:
    """Lo que llega en la factura que se paga ese mes y no está en el bot. El 0 también se guarda: quiere decir que no trae
    nada más, y no que falta preguntarlo."""
    with conectar() as con:
        con.execute("""INSERT INTO saldos_tarjeta (usuario_id, mes, saldo) VALUES (?, ?, ?)
                       ON CONFLICT (usuario_id, mes) DO UPDATE SET saldo = excluded.saldo""", (usuario_id, mes, saldo))


def facturas(usuario_id: int) -> list[dict]:
    """Las facturas que trae v_tarjeta, por fecha, como las lee el dashboard."""
    with conectar() as con:
        filas = con.execute("SELECT * FROM v_tarjeta WHERE usuario_id = ? ORDER BY fecha_pago", (usuario_id,))
        return [dict(f) for f in filas]


def factura(usuario_id: int, mes: str | None = None, dia: str | None = None) -> dict | None:
    """Una factura, aunque todavía no tenga nada: la que se paga ese mes o, con 'dia', la de lo que se compra ese día. None si la
    persona no ha dicho cuándo corta su tarjeta. Las sumas son las de v_tarjeta. Lo que no puede sumar bien está en
    lo_que_falta(), que sirve también para las que no salen en la vista."""
    with conectar() as con:
        dias = _dias_factura(con, usuario_id, mes, dia)
        if dias is None:
            return None
        fila = con.execute("SELECT * FROM v_tarjeta WHERE usuario_id = ? AND fecha_pago = ?",
                           (usuario_id, dias["fecha_pago"])).fetchone()
        saldo = con.execute("SELECT saldo FROM saldos_tarjeta WHERE usuario_id = ? AND mes = ?",
                            (usuario_id, mes_de(dias["fecha_pago"]))).fetchone()
    sumas = ("saldo_previo", "compras", "pendientes_plan", "total_estimado", "intereses", "cuotas_anteriores")
    return {**dias, "tu_saldo": saldo and saldo["saldo"], **{suma: fila[suma] if fila else 0 for suma in sumas}}


def _dias_factura(con: sqlite3.Connection, usuario_id: int, mes: str | None = None, dia: str | None = None) -> dict | None:
    """Cuándo abre, cuándo cierra y cuándo se paga una factura."""
    cierra = _cuando_cierra(":dia") if dia else _la_que_se_paga(":mes")
    fila = con.execute(f"""WITH {PASO_TARJETAS},
                                una AS (SELECT p.*, {cierra} AS cierra FROM tarjetas p WHERE p.usuario_id = :uid)
                           SELECT {DIAS_FACTURA} FROM una p""", {"uid": usuario_id, "mes": mes, "dia": dia}).fetchone()
    return dict(fila) if fila else None


def lo_que_falta(usuario_id: int, hoy: str, mes: str | None = None) -> list[tuple[str, dict]]:
    """Lo que no se puede sumar bien, en el orden en que se pregunta: los gastos sin medio de pago o sin cuotas y, después, lo
    pendiente del plan sin medio de pago. Va desde el día en que la persona empezó a sumar hasta el corte que viene o, con
    'mes', solo lo de la factura que se paga ese mes. En cada cosa, 'cuanto' es lo que vale y 'sin_medio' dice qué le falta."""
    cuales = f"= {_la_que_se_paga(':mes')}" if mes else f"<= {_cuando_cierra(':hoy')}"
    faltan = []
    with conectar() as con:
        for que, tabla in (("gasto", "transacciones"), ("plan", "detalle")):
            filas = con.execute(f"""WITH detalle AS (SELECT * FROM plan_detalle), {PASO_TARJETAS}, {PASO_FALTAN}
                                    SELECT t.*, f.sin_medio, f.cuanto
                                    FROM faltan f
                                    JOIN tarjetas p ON p.usuario_id = f.usuario_id
                                    JOIN {tabla} t ON t.id = f.id
                                    WHERE f.usuario_id = :uid AND f.que = :que AND f.cierra {cuales}
                                    ORDER BY t.fecha, t.id""", {"uid": usuario_id, "que": que, "hoy": hoy, "mes": mes})
            faltan += [(que, dict(fila)) for fila in filas]
    return faltan


def meses_con_intereses(usuario_id: int, primera: dict, ultima: dict) -> list[str]:
    """En qué meses se hicieron las compras que cobran intereses en esas facturas, de la primera a la última."""
    cierra = _cuando_cierra("date(t.fecha)")
    with conectar() as con:
        filas = con.execute(
            f"""WITH {PASO_TARJETAS}
                SELECT DISTINCT substr(t.fecha, 1, 7) AS mes
                FROM tarjetas p
                JOIN transacciones t ON t.usuario_id = p.usuario_id AND t.fecha >= p.desde
                WHERE p.usuario_id = :uid AND t.tipo = 'gasto' AND t.medio_pago = 'tarjeta' AND t.cuotas > 1
                  AND NOT t.sin_interes AND {cierra} <= :ultima
                  AND date({cierra}, '+' || (t.cuotas - 1) || ' months') >= date(:primera, 'start of month')
                ORDER BY mes""",
            {"uid": usuario_id, "primera": primera["corte_hasta"], "ultima": ultima["corte_hasta"]})
        return [f["mes"] for f in filas]


# ----------------------------------------------------------------------------- tareas hechas

def hecho(clave: str) -> bool:
    with conectar() as con:
        return con.execute("SELECT 1 FROM hechos WHERE clave = ?", (clave,)).fetchone() is not None


def marcar_hecho(clave: str) -> None:
    with conectar() as con:
        con.execute("INSERT OR IGNORE INTO hechos (clave) VALUES (?)", (clave,))


def desmarcar_hecho(clave: str) -> None:
    with conectar() as con:
        con.execute("DELETE FROM hechos WHERE clave = ?", (clave,))


# ----------------------------------------------------------------------------- alertas de topes

def alerta_enviada(usuario_id: int, mes: str, categoria: str, nivel: int) -> bool:
    with conectar() as con:
        return con.execute(
            "SELECT 1 FROM alertas WHERE usuario_id = ? AND mes = ? AND categoria = ? AND nivel = ?",
            (usuario_id, mes, categoria, nivel)).fetchone() is not None


def marcar_alerta(usuario_id: int, mes: str, categoria: str, nivel: int) -> None:
    with conectar() as con:
        con.execute("INSERT OR IGNORE INTO alertas (usuario_id, mes, categoria, nivel) VALUES (?, ?, ?, ?)",
                    (usuario_id, mes, categoria, nivel))
