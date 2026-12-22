#!/usr/bin/env bash
# actualizar.sh - Trae la última versión del bot desde GitHub, la prueba y reinicia el bot.
#
# Uso, en la Pi y sin sudo:   ~/bot_finanzas/actualizar.sh
#
#   1. Si hay cambios hechos a mano en la Pi, no hace nada y te los muestra.
#   2. Si GitHub trae un archivo que nunca debería estar ahí (.env, una base de datos,
#      credenciales), se detiene sin tocar nada.
#   3. Guarda una copia de finanzas.db y baja los cambios.
#   4. Corre las pruebas. Si fallan, vuelve a la versión que tenías (el bot ni se entera).
#   5. Reinicia el bot y espera a que avise que arrancó. Si no avisa o se cae, vuelve solo
#      a la versión anterior (código y librerías) y lo prende otra vez.
#
# Si se cae la conexión SSH a mitad de camino, el script sigue solo y deja todo escrito en
# ~/actualizar.log. Tus datos (.env, credenciales.json, finanzas.db) no están en GitHub y
# este script no los toca.

set -uo pipefail

SERVICIO="botfinanzas"
RAMA="main"
ESPERA_LISTO=60   # segundos máximos para que el bot avise que arrancó
VIGILANCIA=20     # segundos que debe seguir prendido, con el mismo proceso, después de avisar
RESPALDOS="$HOME/respaldos_actualizar"
REGISTRO="$HOME/actualizar.log"
# Archivos que nunca deben venir de GitHub: pisarían o expondrían tus datos de la Pi.
PROHIBIDO='(^|/)(\.env([.~-].*)?|[^/]*\.(db|sqlite3?)([.-].*)?|(credenciales|credentials|client_secret|service_account|token)[^/]*\.json|presupuestos_[^/]*\.json|[^/]*\.(conf|pem|key)|deploy_key[^/]*|id_(rsa|ed25519|ecdsa)[^/]*)$'

cd "$(dirname "$(readlink -f "$0")")" || exit 1
PY="./venv/bin/python"
export GIT_TERMINAL_PROMPT=0   # si GitHub pide usuario y clave, fallar de una vez en lugar de quedarse esperando

if [ "$(id -u)" -eq 0 ]; then
  echo "❌ Corre este script sin sudo (él mismo pide la clave si la necesita)."
  exit 1
fi

exec 9>"$HOME/.actualizar.lock"
if ! flock -n 9; then
  echo "❌ Ya hay otra actualización corriendo. Espera a que termine; lo que va haciendo está en ~/actualizar.log"
  exit 1
fi

# Si se cae el SSH, seguir hasta el final; todo queda también en el registro.
# (El registrador ignora Ctrl+C, para que siga anotando mientras el script deshace lo que hizo.)
trap '' HUP PIPE
if [ -f "$REGISTRO" ]; then
  tail -n 2000 "$REGISTRO" > "$REGISTRO.tmp" 2>/dev/null && mv "$REGISTRO.tmp" "$REGISTRO"
fi
exec > >(trap '' HUP INT TERM; exec tee --output-error=warn -a "$REGISTRO") 2>&1
echo "===== $(date '+%Y-%m-%d %H:%M:%S') ====="

if ! git rev-parse --verify -q HEAD >/dev/null 2>&1; then
  echo "❌ Esta carpeta todavía no está conectada a GitHub (mira docs/instalacion.md)."
  exit 1
fi

if ! git -c core.fileMode=false diff --quiet || ! git -c core.fileMode=false diff --cached --quiet; then
  echo "❌ Hay cambios hechos a mano en la Pi y no quiero pisarlos:"
  git -c core.fileMode=false status --short --untracked-files=no
  echo "   Si no los necesitas: git checkout -- .   Luego vuelve a correr este script."
  exit 1
fi

echo "🔄 Buscando cambios en GitHub..."
if ! timeout 120 git fetch --quiet origin "$RAMA"; then
  echo "❌ No pude bajar los cambios. Revisa el internet de la Pi y que el repositorio siga siendo público."
  exit 1
fi
ANTES="$(git rev-parse HEAD)"
NUEVA="$(git rev-parse "origin/$RAMA")"
if [ "$ANTES" = "$NUEVA" ]; then
  echo "✅ Ya tienes la última versión: $(git log -1 --format='%h %s')"
  exit 0
fi
if ! git merge-base --is-ancestor "$ANTES" "$NUEVA"; then
  echo "❌ La copia de la Pi tiene cambios que GitHub no tiene. No sigo; revisa: git log --oneline -5"
  exit 1
fi

MALOS="$(git ls-tree -r --name-only "$NUEVA" | grep -vx '.env.ejemplo' | grep -Ei "$PROHIBIDO" || true)"
if [ -n "$MALOS" ]; then
  echo "❌ GitHub trae archivos que nunca deberían estar ahí, así que no instalo nada:"
  printf '     %s\n' "$MALOS"
  echo "   Bórralos del repositorio. Si alguno tenía una clave o un token, cámbialo: ya quedó en GitHub."
  exit 1
fi

if [ -f finanzas.db ]; then
  mkdir -p "$RESPALDOS"
  COPIA="$RESPALDOS/finanzas_$(date +%Y%m%d_%H%M%S)_${ANTES:0:7}.db"
  if ! (umask 077 && "$PY" -c 'import sqlite3, sys
origen, destino = sqlite3.connect(sys.argv[1], timeout=10), sqlite3.connect(sys.argv[2])
origen.backup(destino)
destino.close(); origen.close()' finanzas.db "$COPIA"); then
    rm -f "$COPIA"
    echo "❌ No pude hacer la copia de seguridad de finanzas.db, así que no sigo."
    exit 1
  fi
  # shellcheck disable=SC2012  # los nombres los pone este mismo script: fecha y versión, sin espacios
  ls -1t "$RESPALDOS"/finanzas_*.db 2>/dev/null | tail -n +11 | xargs -r rm -f   # deja las 10 más nuevas
  echo "💾 Copia de la base: $COPIA"
else
  echo "⚠️  No encontré finanzas.db en esta carpeta, así que no hice copia de la base."
fi

echo "🔑 Si te pide una clave, es la de tu usuario en la Pi (para reiniciar el bot)."
if ! sudo -v; then
  echo "❌ Sin la clave no puedo reiniciar el bot. No cambié nada."
  exit 1
fi

FASE=0        # 0: nada cambió · 1: código nuevo en la carpeta · 2: código nuevo corriendo
PIP_CAMBIO=0
CONGELADO="$(mktemp)"

volver() {
  git -c core.fileMode=false reset --quiet --hard "$ANTES"
  if [ "$PIP_CAMBIO" -eq 1 ]; then
    echo "📦 Devolviendo las librerías como estaban..."
    "$PY" -m pip install --quiet -r "$CONGELADO" \
      || echo "⚠️  No pude devolver todas las librerías. Revisa: $PY -m pip list"
  fi
}

# shellcheck disable=SC2329  # la llama el trap de más abajo
interrumpido() {
  trap '' INT TERM
  echo
  echo "⚠️  Me interrumpieron a mitad de camino."
  if [ "$FASE" -ge 1 ]; then
    volver
    echo "↩️  Volví a la versión anterior: $(git log -1 --format='%h %s')"
  fi
  if [ "$FASE" -ge 2 ]; then
    if sudo -n systemctl restart "$SERVICIO"; then
      echo "♻️  Reinicié el bot con la versión anterior."
    else
      echo "⚠️  No pude reiniciar el bot. Reinícialo tú: sudo systemctl restart $SERVICIO"
    fi
  fi
  rm -f "$CONGELADO"
  exit 130
}
trap interrumpido INT TERM

FASE=1
if ! git -c core.fileMode=false merge --ff-only --quiet "$NUEVA"; then
  FASE=0
  echo "❌ No pude aplicar los cambios de GitHub sin pisar algo de la Pi. Revisa: git status"
  rm -f "$CONGELADO"
  exit 1
fi
echo "Cambios nuevos:"
git log --format='  %h %s (%cr)' "$ANTES..HEAD"
chmod +x actualizar.sh servicios/backup_finanzas.sh 2>/dev/null || true   # por si el permiso se perdió en el camino

if ! git diff --quiet "$ANTES" HEAD -- requirements.txt; then
  echo "📦 Cambiaron las librerías; instalando..."
  "$PY" -m pip freeze > "$CONGELADO"
  PIP_CAMBIO=1
  if ! "$PY" -m pip install --quiet -r requirements.txt; then
    echo "❌ Falló la instalación de librerías."
    volver
    echo "↩️  Volví a la versión anterior; el bot sigue igual."
    rm -f "$CONGELADO"
    exit 1
  fi
fi

echo "🧪 Probando la versión nueva (tarda unos segundos)..."
SALIDA_PRUEBAS="$(mktemp)"
if ! timeout 300 "$PY" pruebas/pruebas_bot.py > "$SALIDA_PRUEBAS" 2>&1; then
  if grep -q "FALLA" "$SALIDA_PRUEBAS"; then
    grep "FALLA" "$SALIDA_PRUEBAS" | tail -n 15
  else
    tail -n 15 "$SALIDA_PRUEBAS"
  fi
  rm -f "$SALIDA_PRUEBAS"
  echo "❌ Las pruebas fallaron."
  volver
  echo "↩️  Volví a la versión anterior; el bot sigue igual."
  rm -f "$CONGELADO"
  exit 1
fi
rm -f "$SALIDA_PRUEBAS"
echo "   Pruebas OK."

echo "♻️  Reiniciando el bot..."
rm -f .listo
FASE=2
if ! sudo -n systemctl restart "$SERVICIO"; then
  FASE=1
  echo "❌ No pude reiniciar el bot."
  volver
  echo "↩️  Volví a la versión anterior; el bot sigue con ella."
  rm -f "$CONGELADO"
  exit 1
fi

# Sano = el bot avisa que arrancó (escribe .listo con su número de proceso) y sigue con ese
# mismo proceso un rato más. Si se cae, systemd lo relanza con otro número y se nota.
LISTO=0
PID=0
for _ in $(seq "$ESPERA_LISTO"); do
  sleep 1
  PID="$(systemctl show -p MainPID --value "$SERVICIO")"
  if [ -n "$PID" ] && [ "$PID" != "0" ] && [ "$(cat .listo 2>/dev/null)" = "$PID" ]; then
    LISTO=1
    break
  fi
done
SANO=0
if [ "$LISTO" -eq 1 ]; then
  echo "   El bot avisó que arrancó; lo vigilo $VIGILANCIA segundos más..."
  sleep "$VIGILANCIA"
  if [ "$(systemctl show -p MainPID --value "$SERVICIO")" = "$PID" ] && systemctl is-active --quiet "$SERVICIO"; then
    SANO=1
  fi
fi

if [ "$SANO" -eq 1 ]; then
  trap - INT TERM
  rm -f "$CONGELADO"
  echo "✅ Bot actualizado y prendido: $(git log -1 --format='%h %s')"
  if ! git diff --quiet "$ANTES" HEAD -- 'servicios/*.service' 'servicios/*.timer'; then
    echo "ℹ️  También cambiaron los servicios de systemd, y esos no se instalan solos."
    echo "   Repite la parte «Dejarlo como servicio» de docs/instalacion.md."
  fi
  exit 0
fi

trap '' INT TERM
echo "❌ El bot no arrancó bien con la versión nueva. Esto decía su registro:"
journalctl -u "$SERVICIO" -n 15 --no-pager 2>/dev/null || true
echo "↩️  Vuelvo a la versión anterior..."
volver
if ! sudo -n systemctl restart "$SERVICIO"; then
  echo "⚠️  El código ya volvió a la versión anterior, pero no pude reiniciar el bot."
  echo "   Reinícialo tú: sudo systemctl restart $SERVICIO"
else
  sleep 5
  if systemctl is-active --quiet "$SERVICIO"; then
    echo "✅ El bot volvió a $(git log -1 --format='%h %s') y está prendido."
  else
    echo "⚠️  Tampoco arrancó la versión anterior. Revisa: journalctl -u $SERVICIO -n 50 --no-pager"
  fi
fi
rm -f "$CONGELADO"
exit 1
