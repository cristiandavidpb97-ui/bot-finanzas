"""
db.py - Todo lo que el bot guarda y consulta en finanzas.db (varias cuentas).

Cada movimiento, tope y alerta lleva el telegram_id de su dueño (usuario_id),
así cada persona solo ve lo suyo. Las fechas se guardan como texto YYYY-MM-DD
y los meses como YYYY-MM.
"""
from __future__ import annotations

import contextlib
import datetime
import os
import sqlite3

import categorias as cats


def ruta_base() -> str:
    """La ruta de la base se lee en cada conexión, así DB_PATH sirve aunque el .env se cargue después."""
    return os.getenv("DB_PATH") or "finanzas.db"


VERSION = 2
MEDIOS = ("tarjeta", "debito", "efectivo")
NOMBRE_MEDIO = {"tarjeta": "Tarjeta", "debito": "Débito", "efectivo": "Efectivo"}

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

CREATE INDEX IF NOT EXISTS idx_mov_usuario_fecha ON transacciones (usuario_id, fecha);
"""

# Vistas que lee el dashboard (otro proyecto). Todas traen usuario_id: quien las lea debe filtrar
# siempre por la cuenta, o mezclaría los gastos de varias personas.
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


def crear_esquema(con: sqlite3.Connection) -> None:
    """Crea (o completa) las tablas, las categorías y las vistas."""
    ejecutar_sql(con, TABLAS)
    sincronizar_categorias(con)
    ejecutar_sql(con, VISTAS)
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
    with conectar() as con:
        con.execute("UPDATE usuarios SET estado = ? WHERE telegram_id = ? AND rol <> 'admin'",
                    (estado, telegram_id))
    return usuario(telegram_id)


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
                       descripcion: str, medio: str | None = None, una_vez: str | None = None) -> int | None:
    """Guarda un movimiento y devuelve su ID. Con 'una_vez' (una clave para la tabla hechos) solo guarda la
    primera vez y después devuelve None: así, tocar dos veces un botón no repite el gasto. La clave y el
    movimiento van en la misma transacción: quedan los dos o no queda ninguno."""
    if medio not in MEDIOS:
        medio = None
    with conectar() as con:
        if una_vez and con.execute("INSERT OR IGNORE INTO hechos (clave) VALUES (?)", (una_vez,)).rowcount == 0:
            return None
        cur = con.execute(
            """INSERT INTO transacciones (fecha, tipo, subtipo, monto, descripcion, usuario_id, medio_pago, creado)
               VALUES (?, ?, ?, ?, ?, ?, ?, datetime('now'))""",
            (fecha, tipo, categoria, float(monto), descripcion, usuario_id, medio),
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
        con.execute("DELETE FROM transacciones WHERE id = ? AND usuario_id = ?", (mov_id, usuario_id))
        if fila["tipo"] == "gasto":
            _soltar_alertas(con, usuario_id, mes_de(fila["fecha"]), fila["subtipo"])
        return dict(fila)


def _soltar_alertas(con: sqlite3.Connection, usuario_id: int, mes: str, categoria: str) -> None:
    """Después de borrar un gasto: si ya no se pasa el tope (o no se llega al 80 %), esa alerta vuelve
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
        return cur.rowcount == 1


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


def _mes_con_topes(con: sqlite3.Connection, usuario_id: int, mes: str) -> str | None:
    """El mes anterior más cercano que tiene topes. Salta los meses que nunca se prepararon (si no
    usaste el bot en febrero, marzo trae los de enero), pero se detiene en un mes que se preparó y
    quedó sin topes: eso fue a propósito."""
    origen = mes_anterior(mes)
    for _ in range(24):
        if con.execute("SELECT 1 FROM presupuestos WHERE usuario_id = ? AND mes = ? LIMIT 1",
                       (usuario_id, origen)).fetchone():
            return origen
        if con.execute("SELECT 1 FROM hechos WHERE clave = ?", (f"mes:{origen}:{usuario_id}",)).fetchone():
            return None
        origen = mes_anterior(origen)
    return None


# ----------------------------------------------------------------------------- tareas hechas

def hecho(clave: str) -> bool:
    with conectar() as con:
        return con.execute("SELECT 1 FROM hechos WHERE clave = ?", (clave,)).fetchone() is not None


def marcar_hecho(clave: str) -> None:
    with conectar() as con:
        con.execute("INSERT OR IGNORE INTO hechos (clave) VALUES (?)", (clave,))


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
