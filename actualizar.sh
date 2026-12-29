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
# ~/actualizar.log. Si se va la luz, córrelo otra vez: devuelve la versión que tenías y empieza
# de nuevo. Tus datos (.env, credenciales.json, finanzas.db) no están en GitHub y este script
# no los toca.
#
# Si le cambias algo, pruébalo antes en una Pi de mentira: python3 pruebas/pruebas_actualizar.py

set -uo pipefail

SERVICIO="botfinanzas"
RAMA="main"
ESPERA_LISTO=60   # segundos máximos para que el bot avise que arrancó
VIGILANCIA=20     # segundos que debe seguir prendido, con el mismo proceso, después de avisar
RESPALDOS="$HOME/respaldos_actualizar"
REGISTRO="$HOME/actualizar.log"
A_MEDIAS="$HOME/.actualizar.a_medias"   # existe mientras se actualiza: la versión de antes y la nueva
ESPACIO_MINIMO=300   # MB libres para empezar: si la tarjeta se llena, los archivos quedan cortados
# Archivos que nunca deben venir de GitHub: pisarían o expondrían tus datos de la Pi. Tampoco una carpeta con ese
# nombre, y por eso termina en (/|$): para poner una carpeta «.env», git borra tu archivo .env sin avisar.
PROHIBIDO='(^|/)(\.env([.~-].*)?|[^/]*\.(db|sqlite3?)([.-].*)?|(credenciales|credentials|client_secret|service_account|token)[^/]*\.json|presupuestos_[^/]*\.json|[^/]*\.(conf|pem|key)|deploy_key[^/]*|id_(rsa|ed25519|ecdsa)[^/]*)(/|$)'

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

LIBRES="$(df --output=avail -m . | tail -n 1 | tr -d ' ')"
if [ "$LIBRES" -lt "$ESPACIO_MINIMO" ]; then
  echo "❌ En la tarjeta quedan $LIBRES MB libres, y necesito $ESPACIO_MINIMO. No cambié nada."
  echo "   Libera espacio (df -h dice cuánto hay) y corre este script otra vez."
  exit 1
fi

FASE=0          # 0: nada cambió · 1: código nuevo en la carpeta · 2: código nuevo corriendo
PIP_CAMBIO=0
CONGELADO=""    # la lista de librerías que había

# Los archivos que la versión $NUEVA trae por primera vez.
nuevos() { git diff -z --no-renames --name-only --diff-filter=A "$ANTES" "$NUEVA"; }

# Los archivos tuyos que están donde va uno nuevo. Si GitHub trae «notas/hoy.txt», también estorba un archivo tuyo que
# se llame «notas»: para poner la carpeta, git lo borraría sin avisar. Con -L cuentan los enlaces, aunque lleven a una
# memoria que hoy no está conectada.
estorban() {
  nuevos | while IFS= read -r -d '' ruta; do
    if [ -e "$ruta" ] || [ -L "$ruta" ]; then echo "$ruta"; fi
    while [[ "$ruta" == */* ]]; do
      ruta="${ruta%/*}"
      if { [ -f "$ruta" ] || [ -L "$ruta" ]; } && ! git ls-files --error-unmatch -- "$ruta" >/dev/null 2>&1; then
        echo "$ruta"
      fi
    done
  done | sort -u
}

# Devuelve el código y las librerías a la versión $ANTES. Solo dice que volvió si de verdad pudo;
# si no, deja la marca para que este script lo termine la próxima vez.
volver() {
  if ! git -c core.fileMode=false reset --quiet --hard "$ANTES"; then
    echo "⚠️  No pude volver a la versión anterior. Corrige lo que dice arriba y corre este script otra vez."
    return 1
  fi
  nuevos | xargs -0 -r rm -f --   # si git no terminó de copiarlos, no los borra él mismo
  if [ "$PIP_CAMBIO" -eq 1 ]; then
    echo "📦 Devolviendo las librerías como estaban..."
    if ! "$PY" -m pip install --quiet -r "$CONGELADO"; then
      echo "⚠️  No pude devolver las librerías. Revisa el internet de la Pi y corre este script otra vez."
      return 1
    fi
  fi
  sync   # escribe en la tarjeta lo que siga en memoria: así un corte de luz no lo deja a medias
  rm -f "$A_MEDIAS"
  echo "↩️  Volví a la versión anterior: $(git log -1 --format='%h %s')"
}

if [ -s "$A_MEDIAS" ]; then
  echo "⚠️  La última actualización se cortó antes de terminar. Primero devuelvo la versión que tenías..."
  read -r ANTES NUEVA < "$A_MEDIAS"
  mkdir -p "$RESPALDOS"
  CAMBIOS="$RESPALDOS/cambios_$(date +%Y%m%d_%H%M%S).diff"
  git -c core.fileMode=false diff HEAD > "$CAMBIOS" 2>/dev/null
  if [ -s "$CAMBIOS" ]; then
    echo "   Si después del corte cambiaste algo a mano, quedó anotado en $CAMBIOS"
  else
    rm -f "$CAMBIOS"
  fi
  find .git -name '*.lock' -delete   # los candados que git no alcanzó a quitar
  PIP_CAMBIO=1
  CONGELADO=requirements.txt         # cuando se usa, ya es otra vez el de la versión anterior
  volver || exit 1
  PIP_CAMBIO=0
  # Cuando volvió la luz, la Pi prendió el bot con lo que había en la carpeta, que podía ser la versión nueva. Hasta que
  # no se reinicie sigue con ella, aunque el código ya sea el de antes.
  echo "$ANTES $NUEVA" > "$A_MEDIAS"   # si no se puede reiniciar, la próxima vez se intenta de nuevo
  echo "♻️  Reiniciando el bot con esa versión (si te pide una clave, es la de tu usuario en la Pi)..."
  if ! sudo systemctl restart "$SERVICIO"; then
    echo "❌ No pude reiniciar el bot, y puede que siga con la versión nueva. Corre este script otra vez."
    exit 1
  fi
  rm -f "$A_MEDIAS"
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

# Con -z, git no cambia los nombres que tienen ñ o tildes; con LC_ALL=C, grep los lee letra por letra.
MALOS="$(git ls-tree -r -z --name-only "$NUEVA" | tr '\0' '\n' | grep -avxF '.env.ejemplo' \
  | LC_ALL=C grep -aEi "$PROHIBIDO" || true)"
if [ -n "$MALOS" ]; then
  echo "❌ GitHub trae archivos que nunca deberían estar ahí, así que no instalo nada:"
  printf '     %s\n' "$MALOS"
  echo "   Bórralos del repositorio. Si alguno tenía una clave o un token, cámbialo: ya quedó en GitHub."
  exit 1
fi

MIOS="$(estorban)"
if [ -n "$MIOS" ]; then
  echo "❌ En la Pi ya hay archivos con el mismo nombre que unos nuevos de GitHub, y no quiero pisarlos:"
  printf '     %s\n' "$MIOS"
  echo "   Cámbiales el nombre y corre este script otra vez."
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

# Si usaste sudo hace poco, la Pi lo deja abierto unos minutos. Se cierra, y la clave se pide solo al
# final: así lo que se descarga corre en las pruebas sin poder usar sudo.
sudo -k
echo "🔑 Si al final te pide una clave, es la de tu usuario en la Pi (para reiniciar el bot)."

CONGELADO="$(mktemp)"

# shellcheck disable=SC2329  # la llama el trap de más abajo
interrumpido() {
  trap '' INT TERM
  echo
  echo "⚠️  Me interrumpieron a mitad de camino."
  if [ "$FASE" -ge 1 ] && ! volver; then
    rm -f "$CONGELADO"
    exit 130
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
if ! echo "$ANTES $NUEVA" > "$A_MEDIAS" || ! sync; then
  echo "❌ No pude escribir en $A_MEDIAS, así que no sigo. No cambié nada."
  rm -f "$CONGELADO" "$A_MEDIAS"
  exit 1
fi
if ! git -c core.fileMode=false merge --ff-only --quiet "$NUEVA"; then
  echo "❌ No pude aplicar los cambios de GitHub."
  volver && echo "   El bot sigue igual."
  rm -f "$CONGELADO"
  exit 1
fi
sync
echo "Cambios nuevos:"
git log --format='  %h %s (%cr)' "$ANTES..HEAD"
chmod +x actualizar.sh servicios/backup_finanzas.sh 2>/dev/null || true   # por si el permiso se perdió en el camino

if ! git diff --quiet "$ANTES" HEAD -- requirements.txt; then
  echo "📦 Cambiaron las librerías; instalando..."
  "$PY" -m pip freeze > "$CONGELADO"
  PIP_CAMBIO=1
  if ! "$PY" -m pip install --quiet -r requirements.txt; then
    echo "❌ Falló la instalación de librerías."
    volver && echo "   El bot sigue igual."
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
  volver && echo "   El bot sigue igual."
  rm -f "$CONGELADO"
  exit 1
fi
rm -f "$SALIDA_PRUEBAS"
echo "   Pruebas OK."

echo "♻️  Reiniciando el bot..."
rm -f .listo
FASE=2
if ! sudo systemctl restart "$SERVICIO"; then
  FASE=1
  echo "❌ No pude reiniciar el bot."
  volver && echo "   El bot sigue igual."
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
  rm -f "$CONGELADO" "$A_MEDIAS"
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
if ! volver; then
  rm -f "$CONGELADO"
  exit 1
fi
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
