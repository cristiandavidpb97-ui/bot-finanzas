"""Pruebas de actualizar.sh en una Raspberry Pi de mentira. Córrelas si cambias ese script.

En una carpeta temporal arman un "GitHub", una "Pi" con el bot instalado y unos programas falsos que hacen
de sudo, systemctl y pip. El actualizar.sh que se prueba sí es el de verdad. No usan internet ni tocan tu
bot. Solo corren en Linux:

    python3 pruebas/pruebas_actualizar.py
"""
import atexit
import os
import shutil
import sqlite3
import stat
import subprocess
import sys
import tempfile
import traceback
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
TMP = Path(tempfile.mkdtemp(prefix="pruebas_actualizar_"))
atexit.register(shutil.rmtree, TMP, True)
FALLAS = []

# ------------------------------------------------------------------------------ programas falsos
# Cada uno mira la carpeta $ESTADO: si ahí está el archivo «sin_internet», por ejemplo, pip falla.

PROGRAMAS = {
    "id": "echo 1000",  # el script no corre como root
    "sleep": ":",       # para no esperar de verdad
    "journalctl": "echo 'lo que decía el registro'",
    "df": 'echo Avail; cat "$ESTADO/libres" 2>/dev/null || echo 5000',
    "sync": 'echo "código $(cat bot.py); versiones $(cat "$HOME/.actualizar.a_medias")" >> "$ESTADO/sync"',
    # El de verdad, menos si se llena la tarjeta: «al_copiar» deja los archivos a medias y «al_volver» no deja volver.
    "git": f'''
if [ -e "$ESTADO/al_copiar" ] && [[ " $* " == *" merge "* ]]; then
  echo -n "do" | tee bot.py > nuevo.py; echo "error: unable to write file bot.py" >&2; exit 1
fi
if [ -e "$ESTADO/al_volver" ] && [[ " $* " == *" reset "* ]]; then
  echo "fatal: No space left on device" >&2; exit 128
fi
exec {shutil.which("git")} "$@"''',
    # Como el de verdad: "permiso" es la regla de docs/instalacion.md, que deja reiniciar el bot sin clave, y
    # después de dar la clave queda abierto unos minutos.
    "sudo": '''
[ "$1" = "-k" ] && { rm -f "$ESTADO/sudo_abierto"; exit; }
preguntar=1
[ "$1" = "-n" ] && { preguntar=0; shift; }
if [ ! -e "$ESTADO/sudo_abierto" ] && ! { [ -e "$ESTADO/permiso" ] && [ "$*" = "systemctl restart botfinanzas" ]; }; then
  [ $preguntar = 0 ] && exit 1
  echo "con el código: $(cat bot.py)" >> "$ESTADO/pidio_la_clave"
  [ -e "$ESTADO/clave_mala" ] && exit 1
  touch "$ESTADO/sudo_abierto"
fi
SOY_ROOT=1 exec "$@"''',
    # El bot "prende" con el código que haya en la carpeta. Si ese código dice «no arranca», no avisa que está listo.
    "systemctl": '''
case "$1" in
  restart)
    [ -n "$SOY_ROOT" ] || exit 1
    cp bot.py "$ESTADO/corriendo"
    echo x >> "$ESTADO/reinicios"
    wc -l < "$ESTADO/reinicios" > "$ESTADO/pid"
    grep -q "no arranca" bot.py || cp "$ESTADO/pid" .listo ;;
  show) cat "$ESTADO/pid" ;;
  is-active) ! grep -q "no arranca" "$ESTADO/corriendo" ;;
esac''',
}

# El Python del bot. Las librerías "instaladas" son un archivo con la última lista que recibió pip.
PYTHON = f'''
if [ "$1 $2" != "-m pip" ]; then exec {sys.executable} "$@"; fi
sudo -n true && touch "$ESTADO/uso_sudo"
if [ "$3" = "freeze" ]; then cat "$ESTADO/librerias"; exit; fi
lista="${{@: -1}}"
if [ -e "$ESTADO/corte_de_luz" ]; then
  rm "$ESTADO/corte_de_luz"
  echo "a medias" > "$ESTADO/librerias"
  touch .git/index.lock
  kill -9 $PPID; exit 1
fi
[ -e "$ESTADO/ctrl_c" ] && {{ rm "$ESTADO/ctrl_c"; kill -INT $PPID; }}
if [ -e "$ESTADO/sin_internet" ] || grep -q "no existe" "$lista"; then exit 1; fi
echo "$(cat "$lista")" >> "$ESTADO/pip"
cp "$lista" "$ESTADO/librerias"'''

# Las pruebas que trae cada versión: fallan si el código dice «mala».
PRUEBAS = '''
import os, pathlib, subprocess, sys
if subprocess.run(["sudo", "-n", "true"]).returncode == 0:
    pathlib.Path(os.environ["ESTADO"], "uso_sudo").touch()
print("TODO BIEN" if "mala" not in pathlib.Path("bot.py").read_text() else "  FALLA algo")
sys.exit("mala" in pathlib.Path("bot.py").read_text())
'''


# ------------------------------------------------------------------------------ herramientas

def revisar(condicion, descripcion):
    print(("  ok  " if condicion else "  FALLA ") + descripcion)
    if not condicion:
        FALLAS.append(descripcion)


def programa(ruta, texto):
    ruta.write_text(f"#!/bin/bash\n{texto}\n")
    ruta.chmod(0o755)


class Pi:
    """Una Pi con la versión 1 del bot prendida, y un GitHub donde se publican las nuevas."""

    def __init__(self, *estado):
        self.casa = Path(tempfile.mkdtemp(dir=TMP))
        self.bot, self.estado, self.autor = self.casa / "bot_finanzas", self.casa / "estado", self.casa / "autor"
        programas = self.casa / "programas"
        for carpeta in (self.estado, programas):
            carpeta.mkdir()
        for nombre, texto in PROGRAMAS.items():
            programa(programas / nombre, texto)
        self.entorno = {"HOME": str(self.casa), "ESTADO": str(self.estado), "PATH": f"{programas}:{os.environ['PATH']}",
                        "LANG": "C.UTF-8", "TMPDIR": str(self.casa), "GIT_CONFIG_NOSYSTEM": "1",
                        "GIT_AUTHOR_NAME": "Prueba", "GIT_AUTHOR_EMAIL": "prueba@example.com",
                        "GIT_COMMITTER_NAME": "Prueba", "GIT_COMMITTER_EMAIL": "prueba@example.com"}
        self.git("init", "--quiet", "--bare", "--initial-branch=main", str(self.casa / "github"), en=self.casa)
        self.git("clone", "--quiet", str(self.casa / "github"), str(self.autor), en=self.casa)
        self.uno = self.publica("uno", **{"actualizar.sh": (RAIZ / "actualizar.sh").read_text(), ".env.ejemplo": "X=",
                                          "pruebas/pruebas_bot.py": PRUEBAS, "requirements.txt": "libreria==1",
                                          ".gitignore": (RAIZ / ".gitignore").read_text()})
        self.git("clone", "--quiet", str(self.casa / "github"), str(self.bot), en=self.casa)
        (self.bot / "venv/bin").mkdir(parents=True)
        programa(self.bot / "venv/bin/python", PYTHON)
        with sqlite3.connect(self.bot / "finanzas.db") as con:
            con.execute("CREATE TABLE t (x)")
        for nombre, texto in [("librerias", "libreria==1"), ("corriendo", "uno"), ("pid", "7"), *((e, "") for e in estado)]:
            (self.estado / nombre).write_text(texto)

    def git(self, *args, en=None):
        r = subprocess.run(["git", *args], cwd=en or self.bot, env=self.entorno, capture_output=True, text=True, check=True)
        return r.stdout.strip()

    def publica(self, codigo, **archivos):
        """Sube una versión a GitHub, con ese texto en bot.py. Devuelve su número de commit."""
        for nombre, texto in {"bot.py": codigo, **archivos}.items():
            (self.autor / nombre).parent.mkdir(parents=True, exist_ok=True)
            (self.autor / nombre).write_text(texto)
        self.git("add", "--force", ".", en=self.autor)
        self.git("commit", "--quiet", "-m", f"Versión {codigo}", en=self.autor)
        self.git("push", "--quiet", "origin", "main", en=self.autor)
        return self.git("rev-parse", "HEAD", en=self.autor)

    def actualiza(self):
        """Corre actualizar.sh. Devuelve (código de salida, lo que mostró)."""
        r = subprocess.run(["bash", "actualizar.sh"], cwd=self.bot, env=self.entorno, capture_output=True, timeout=60,
                           encoding="utf-8", errors="surrogateescape")
        return r.returncode, r.stdout + r.stderr

    def vuelve_la_luz(self):
        """La Pi borra los archivos temporales y prende el bot con el código que encuentre en la carpeta."""
        for temporal in self.casa.glob("tmp.*"):
            temporal.unlink()
        shutil.copy(self.bot / "bot.py", self.estado / "corriendo")

    def lee(self, nombre):
        ruta = self.estado / nombre
        return ruta.read_text().strip() if ruta.exists() else ""

    def esta_en(self, commit, codigo, librerias):
        """True si el código, las librerías y el bot prendido son de esa versión, y no quedó nada a medias."""
        return (self.git("rev-parse", "HEAD") == commit and not self.git("-c", "core.fileMode=false", "status", "--short")
                and (self.bot / "bot.py").read_text() == codigo == self.lee("corriendo")
                and self.lee("librerias") == librerias and not (self.casa / ".actualizar.a_medias").exists()
                and not list(self.casa.glob("tmp.*")))


# ------------------------------------------------------------------------------ pruebas

def prueba_normal():
    pi = Pi("permiso")
    dos = pi.publica("dos", **{"requirements.txt": "libreria==2"})
    codigo, dijo = pi.actualiza()
    revisar(codigo == 0 and "✅ Bot actualizado" in dijo and pi.esta_en(dos, "dos", "libreria==2"),
            "instala la versión nueva con sus librerías y reinicia el bot")
    copias = list((pi.casa / "respaldos_actualizar").iterdir())
    revisar(len(copias) == 1 and stat.S_IMODE(copias[0].stat().st_mode) == 0o600,
            "antes guarda una copia de la base, que solo puede leer su dueño")
    revisar(pi.lee("sync").splitlines() == [f"código uno; versiones {pi.uno} {dos}", f"código dos; versiones {pi.uno} {dos}"],
            "anota a qué versión volver antes de cambiar el código, y asegura las dos cosas en la tarjeta")
    revisar("✅ Bot actualizado" in (pi.casa / "actualizar.log").read_text(), "todo queda en ~/actualizar.log")
    codigo, dijo = pi.actualiza()
    revisar(codigo == 0 and "Ya tienes la última versión" in dijo and pi.lee("reinicios") == "x", "si no hay nada nuevo, no hace nada")


def prueba_version_danada():
    for codigo_nuevo, librerias, dice, reinicios in [("mala", "libreria==2", "Las pruebas fallaron", 0),
                                                     ("dos", "no existe", "Falló la instalación", 0),
                                                     ("no arranca", "libreria==2", "✅ El bot volvió a", 2)]:
        pi = Pi("permiso")
        pi.publica(codigo_nuevo, **{"requirements.txt": librerias, "nuevo.py": "x"})
        codigo, dijo = pi.actualiza()
        revisar(codigo == 1 and dice in dijo and "Volví a la versión anterior" in dijo and pi.esta_en(pi.uno, "uno", "libreria==1")
                and pi.lee("reinicios").count("x") == reinicios, f"«{dice}»: el bot sigue con la versión y las librerías de antes")
    pi = Pi("permiso", "ctrl_c")
    pi.publica("dos", **{"requirements.txt": "libreria==2"})
    codigo, dijo = pi.actualiza()
    revisar(codigo == 130 and pi.esta_en(pi.uno, "uno", "libreria==1"), "si lo interrumpes con Ctrl+C, también vuelve")


def prueba_corte_de_luz():
    pi = Pi("permiso", "corte_de_luz")
    dos = pi.publica("dos", **{"requirements.txt": "libreria==2"})
    pi.actualiza()
    revisar(pi.git("rev-parse", "HEAD") == dos and pi.lee("librerias") == "a medias" and not pi.lee("reinicios"),
            "(se fue la luz: quedó el código nuevo con las librerías a medias)")
    pi.vuelve_la_luz()
    (pi.estado / "sin_internet").touch()
    codigo, dijo = pi.actualiza()
    revisar(codigo == 1 and "se cortó antes de terminar" in dijo and dijo.count("No pude devolver las librerías") == 1
            and "Volví" not in dijo and "Buscando cambios" not in dijo, "al volver la luz, si no puede arreglarlo, lo dice y no sigue")
    (pi.estado / "sin_internet").unlink()
    codigo, dijo = pi.actualiza()
    revisar(codigo == 0 and pi.lee("pip").split() == ["libreria==1", "libreria==2"] and pi.esta_en(dos, "dos", "libreria==2"),
            "al correrlo otra vez, devuelve la versión anterior y termina la actualización")

    pi = Pi("permiso")
    dos = pi.publica("dos", **{"requirements.txt": "libreria==2", "nuevo.py": "nuevo", "docs/día.md": "nuevo"})
    (pi.casa / ".actualizar.a_medias").write_text(f"{pi.uno} {dos}\n")  # se fue la luz mientras git copiaba los archivos
    (pi.bot / "docs").mkdir()
    for archivo in ("bot.py", "nuevo.py", "docs/día.md"):
        (pi.bot / archivo).write_text("do")
    (pi.bot / ".git/index.lock").touch()
    pi.git("fetch", "--quiet")
    codigo, dijo = pi.actualiza()
    guardado = "".join(p.read_text() for p in (pi.casa / "respaldos_actualizar").glob("cambios_*.diff"))
    revisar(codigo == 0 and "+do" in guardado and pi.esta_en(dos, "dos", "libreria==2"),
            "si quedaron archivos cortados también los arregla, y guarda aparte lo que había")

    pi = Pi("permiso")
    mala = pi.publica("mala")
    pi.git("pull", "--quiet")  # se fue la luz mientras corrían las pruebas: el código nuevo ya estaba en la carpeta
    (pi.casa / ".actualizar.a_medias").write_text(f"{pi.uno} {mala}\n")
    pi.vuelve_la_luz()
    prendio = pi.lee("corriendo")
    codigo, dijo = pi.actualiza()
    revisar(prendio == "mala" and codigo == 1 and "Las pruebas fallaron" in dijo and pi.esta_en(pi.uno, "uno", "libreria==1"),
            "si la Pi prendió el bot con la versión nueva y está dañada, queda corriendo la de antes")

    pi = Pi("permiso", "corte_de_luz")
    pi.publica("dos", **{"requirements.txt": "libreria==2"})
    pi.actualiza()
    pi.vuelve_la_luz()
    (pi.casa / "github").rename(pi.casa / "sin_github")
    codigo, dijo = pi.actualiza()
    revisar(codigo == 1 and "No pude bajar los cambios" in dijo and pi.esta_en(pi.uno, "uno", "libreria==1"),
            "si después no puede bajar los cambios, ya quedó en la de antes y sin nada pendiente")

    pi = Pi("corte_de_luz", "clave_mala")
    pi.publica("mala", **{"requirements.txt": "libreria==2"})
    pi.actualiza()
    pi.vuelve_la_luz()
    codigo, dijo = pi.actualiza()
    revisar(codigo == 1 and "No pude reiniciar el bot" in dijo and "Buscando cambios" not in dijo and pi.lee("corriendo") == "mala",
            "si no lo puede reiniciar, lo dice y no sigue")
    (pi.estado / "clave_mala").unlink()
    codigo, dijo = pi.actualiza()
    revisar("Reiniciando el bot con esa versión" in dijo and pi.esta_en(pi.uno, "uno", "libreria==1"),
            "y lo reinicia la próxima vez")


def prueba_tarjeta_llena():
    pi = Pi("permiso")
    pi.publica("dos")
    (pi.estado / "libres").write_text(" 120")
    codigo, dijo = pi.actualiza()
    revisar(codigo == 1 and "120 MB libres" in dijo and pi.esta_en(pi.uno, "uno", "libreria==1"),
            "si queda poco espacio, no empieza")
    pi = Pi("permiso", "al_copiar")
    dos = pi.publica("dos", **{"nuevo.py": "nuevo"})
    codigo, dijo = pi.actualiza()
    revisar(codigo == 1 and "No pude aplicar" in dijo and "El bot sigue igual" in dijo and pi.esta_en(pi.uno, "uno", "libreria==1"),
            "si se llena mientras git copia los archivos, todo queda como antes")
    (pi.estado / "al_volver").touch()
    codigo, dijo = pi.actualiza()
    revisar(codigo == 1 and "No pude volver" in dijo and "Volví" not in dijo and "sigue igual" not in dijo,
            "si ni siquiera puede volver, no dice que volvió")
    for falla in ("al_copiar", "al_volver"):
        (pi.estado / falla).unlink()
    codigo, dijo = pi.actualiza()
    revisar(codigo == 0 and pi.esta_en(dos, "dos", "libreria==1"), "y lo arregla cuando ya hay espacio")


def prueba_sudo():
    pi = Pi("sudo_abierto")  # la persona acaba de usar sudo para otra cosa
    dos = pi.publica("dos", **{"requirements.txt": "libreria==2"})
    codigo, _ = pi.actualiza()
    revisar(not (pi.estado / "uso_sudo").exists(), "lo que se descarga corre sin poder usar sudo")
    revisar(codigo == 0 and pi.lee("pidio_la_clave") == "con el código: dos" and pi.esta_en(dos, "dos", "libreria==2"),
            "sin el permiso de docs/instalacion.md, pide la clave una sola vez, al reiniciar")
    pi = Pi("permiso")
    pi.publica("dos")
    codigo, _ = pi.actualiza()
    revisar(codigo == 0 and not pi.lee("pidio_la_clave"), "con el permiso, no pide nada")
    pi = Pi("clave_mala")
    pi.publica("dos")
    codigo, dijo = pi.actualiza()
    revisar(codigo == 1 and "No pude reiniciar" in dijo and pi.esta_en(pi.uno, "uno", "libreria==1"),
            "si la clave está mal, vuelve a la versión anterior")


def prueba_lo_que_no_toca():
    viejo = os.fsdecode("contraseña.pem".encode("latin-1"))  # la ñ, como la guardan algunos programas viejos
    for archivo in (".env", "docs/año.db", "copia/credenciales_día.json", viejo,
                    ".env/x", "credenciales.json/x", "finanzas.db/x"):  # estas son carpetas con el nombre de un archivo tuyo
        pi = Pi("permiso")
        if archivo.endswith(".json/x") or archivo == ".env/x":
            (pi.bot / archivo).parent.write_text("mío")
        pi.publica("dos", **{archivo: "x"})
        codigo, dijo = pi.actualiza()
        revisar(codigo == 1 and archivo in dijo and pi.esta_en(pi.uno, "uno", "libreria==1")
                and (not archivo.endswith("/x") or (pi.bot / archivo).parent.is_file()),
                f"si GitHub trae {ascii(archivo) if archivo is viejo else archivo}, no instala nada")
    pi = Pi("permiso")
    pi.publica("dos")
    (pi.bot / "bot.py").write_text("lo cambié a mano")
    codigo, dijo = pi.actualiza()
    revisar(codigo == 1 and "cambios hechos a mano" in dijo and (pi.bot / "bot.py").read_text() == "lo cambié a mano",
            "si cambiaste algo a mano en la Pi, no lo pisa")
    # El segundo lo ignora .gitignore, y git lo pisaría sin avisar. El tercero se llama como una carpeta nueva. Los de
    # «usb» son un enlace a una memoria que hoy no está conectada.
    for archivo, nuevo in [("nota.py", "nota.py"), ("mis notas.txt", "mis notas.txt"), ("notas", "notas/2027/día.md"),
                           ("usb", "usb"), ("usb", "usb/hoy.txt")]:
        pi = Pi("permiso")
        (pi.autor / nuevo).parent.mkdir(parents=True, exist_ok=True)
        (pi.autor / ".env.ejemplo").rename(pi.autor / nuevo)
        pi.publica("dos")
        tuyo, enlace = pi.bot / archivo, archivo == "usb"
        tuyo.symlink_to("/media/no_conectada") if enlace else tuyo.write_text("mía")
        codigo, dijo = pi.actualiza()
        revisar(codigo == 1 and f"     {archivo}\n" in dijo and (tuyo.is_symlink() if enlace else tuyo.read_text() == "mía")
                and (pi.bot / "bot.py").read_text() == "uno", f"ni pisa un archivo tuyo ({archivo}) si GitHub trae {nuevo}")
    pi = Pi("permiso")
    pi.publica("dos", guia="una página")
    pi.actualiza()
    pi.git("rm", "--quiet", "guia", en=pi.autor)
    tres = pi.publica("tres", **{"guia/inicio.md": "ahora es una carpeta"})
    codigo, _ = pi.actualiza()
    revisar(codigo == 0 and pi.esta_en(tres, "tres", "libreria==1"), "un archivo del bot sí se puede volver carpeta")


def correr():
    grupos = [("Actualización normal", prueba_normal), ("La versión nueva está dañada", prueba_version_danada),
              ("Se va la luz", prueba_corte_de_luz), ("Se llena la tarjeta", prueba_tarjeta_llena),
              ("La clave de sudo", prueba_sudo), ("Lo que no toca", prueba_lo_que_no_toca)]
    for titulo, prueba in grupos:
        print(titulo)
        try:
            prueba()
        except Exception:
            revisar(False, f"{titulo}: la prueba se interrumpió")
            traceback.print_exc()


if __name__ == "__main__":
    if not sys.platform.startswith("linux"):
        sys.exit("Estas pruebas solo corren en Linux, como la Raspberry Pi.")
    correr()
    print("\n" + ("TODO BIEN" if not FALLAS else f"{len(FALLAS)} FALLAS"))
    sys.exit(1 if FALLAS else 0)
