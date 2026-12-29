"""
categorias.py - Las categorías del bot de finanzas.

Es la única lista de categorías: al encender, el bot la copia a la tabla "categorias", y
ia_gemini.py la usa para explicarle a Gemini qué va en cada una. Si cambias o agregas una,
basta con reiniciar el bot.

Cada categoría: (clave, nombre que ves, qué entra en ella).
La clave es la que se guarda en la base y la que usas en /tope y /gasto.
Los datos personales (el nombre de tu mascota, tu aseguradora) no van aquí: van en PISTAS, en el .env.
"""
import unicodedata

GASTOS = [
    ("aportes_casa", "Aportes casa", "aporte mensual a la casa o la familia, arriendo y servicios públicos"),
    ("internet", "Internet y celular", "internet de la casa, plan o recargas de celular (Movistar, Claro, Tigo)"),
    ("suscripciones", "Suscripciones", "Netflix, Spotify, iCloud, Google, apps y otros servicios que se cobran cada mes"),
    ("seguros", "Seguros", "seguro de la tarjeta, seguros de vida o de deudor (el SOAT va en Moto)"),
    ("mascota", "Mascota", "comida para la mascota, veterinario, vacunas, peluquería y juguetes"),
    ("comida", "Comida y mercado", "almuerzos, comida fuera, domicilios, Rappi, mercado, café, dulces y snacks"),
    ("gasolina", "Gasolina y parqueadero", "tanqueo de la moto, gasolina, parqueaderos y peajes"),
    ("uber", "Uber / DiDi", "Uber, DiDi, taxi, bus, TransMilenio y transporte público"),
    ("moto", "Moto", "mantenimiento, repuestos, aceite, lavado, accesorios, SOAT, tecnomecánica e impuesto de la moto"),
    ("salidas", "Salidas, conciertos y eventos", "rumbas, salidas con amigos, cine, conciertos, festivales, boletas y bares"),
    ("compras", "Ropa, vinilos y compras", "ropa, zapatos, vinilos, música, tecnología y gustos personales"),
    ("regalos", "Regalos y celebraciones", "regalos, cumpleaños, flores, celebraciones y Navidad"),
    ("salud", "Salud y droguería", "citas médicas, medicamentos, droguería, vitaminas y exámenes"),
    ("formacion", "Formación", "cursos, libros, universidad y certificaciones"),
    ("otros", "Otros e imprevistos", "cosas de la casa, herramientas, aseo, corte de pelo, trámites, cuotas de préstamos "
                                     "y todo lo que no encaje en otra categoría"),
    ("viajes", "Viajes", "vuelos, hospedaje, paseos, vacaciones y gastos durante un viaje"),
    ("grado", "Grado", "derechos de grado, toga, ceremonia y celebración del grado"),
]

INGRESOS = [
    ("salario", "Salario", "sueldo, quincena o pago de nómina"),
    ("prima", "Prima", "prima de servicios (junio y diciembre)"),
    ("cesantias", "Cesantías", "cesantías e intereses de cesantías"),
    ("extra", "Ingresos extra", "trabajos extra, reuniones pagadas, bonificaciones y ventas"),
    ("otros_ingresos", "Otros ingresos", "devoluciones, regalos en dinero, intereses y cualquier otro ingreso"),
]

# Otras formas de llamarlas que también reconoce buscar(): por ejemplo, como vienen en el Excel del plan
OTROS_NOMBRES = {"comida esencial": "comida"}

CLAVES_GASTO = [c[0] for c in GASTOS]
CLAVES_INGRESO = [c[0] for c in INGRESOS]
NOMBRES = {c[0]: c[1] for c in GASTOS + INGRESOS}


def nombre(clave: str) -> str:
    """Nombre bonito de una categoría; si no existe, la clave tal cual."""
    return NOMBRES.get(clave, clave)


def normalizar(texto: str) -> str:
    """Minúsculas, sin tildes y con espacios en vez de "_": para comparar lo que escribe la gente."""
    t = unicodedata.normalize("NFKD", texto.lower().strip())
    return "".join(ch for ch in t if not unicodedata.combining(ch)).replace("_", " ")


def todas():
    """Filas para la tabla categorias: (clave, nombre, tipo, orden, ayuda)."""
    filas = []
    for orden, (clave, nom, ayuda) in enumerate(GASTOS, start=1):
        filas.append((clave, nom, "gasto", orden, ayuda))
    for orden, (clave, nom, ayuda) in enumerate(INGRESOS, start=1):
        filas.append((clave, nom, "ingreso", orden, ayuda))
    return filas


def buscar(texto: str, tipo: str = "gasto") -> str | None:
    """Encuentra una categoría por su clave o por parte del nombre: 'gasolina', 'uber', 'casa'."""
    lista = GASTOS if tipo == "gasto" else INGRESOS
    t = normalizar(texto)
    if not t:
        return None
    if tipo == "gasto" and t in OTROS_NOMBRES:
        return OTROS_NOMBRES[t]
    for clave, nom, _ in lista:
        if t == normalizar(clave) or t == normalizar(nom):
            return clave
    coincidencias = [clave for clave, nom, _ in lista if t in normalizar(clave) or t in normalizar(nom)]
    return coincidencias[0] if len(coincidencias) == 1 else None
