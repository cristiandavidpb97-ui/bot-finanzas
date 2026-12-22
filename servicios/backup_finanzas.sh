#!/usr/bin/env bash
# =============================================================================
# backup_finanzas.sh  -  Respaldo diario del bot de finanzas a Google Drive
#
# Qué hace, en orden:
#   1. Copia finanzas.db con la API de respaldo de SQLite (es segura aunque el
#      bot esté escribiendo en ese momento; un "cp" no lo es).
#   2. Verifica la integridad de la copia y cuenta los movimientos.
#   3. Comprime la copia y la sube a Google Drive con rclone.
#   4. Empaqueta el código del bot (sin venv ni claves) y también lo sube.
#   5. Borra las copias viejas (en la Pi y en Drive).
#   6. Si algo falla, avisa por Telegram. Los domingos avisa que todo va bien.
#
# Córrelo con TU usuario, nunca con sudo:   ~/bot_finanzas/servicios/backup_finanzas.sh
# =============================================================================
set -Eeuo pipefail
umask 077   # las copias tienen tus finanzas: que solo tu usuario las pueda leer

# ============================ EDITA ESTA PARTE ===============================
BOT_DIR="$HOME/bot_finanzas"                   # carpeta donde está bot.py
DB="$BOT_DIR/finanzas.db"                      # base de datos del bot
TABLA="transacciones"                          # tabla principal
DESTINO_LOCAL="$HOME/respaldos/finanzas"       # copias que quedan en la Pi
REMOTO="gdrive:Respaldos/BotFinanzas"          # carpeta en Google Drive
DIAS_LOCAL=30                                  # días que se guardan en la Pi
DIAS_DRIVE=365                                 # días que se guardan en Drive
CONF="$HOME/.config/backup_finanzas.conf"      # token de Telegram (opcional)
UNIDAD_BOT="/etc/systemd/system/botfinanzas.service"  # se guarda con el código
# Lo que NO se guarda del código. "*.json" suele ser la llave de Google Sheets:
# quítalo de la lista solo si tienes otros .json propios que quieras respaldar.
EXCLUIR=(venv .venv env __pycache__ .git '*.db' '*.db-*' '*.db.*' '*.sqlite*'
         '.env*' '*.json' '*.log' '*.ogg' '*.oga' '*.mp3' '*.bak' '*.save' '*.swp' '*~'
         '*.xlsx' nohup.out .listo)
# ============================================================================

FECHA="$(date +%Y-%m-%d_%H%M%S)"   # con segundos: dos corridas seguidas no chocan
EQUIPO="$(hostname)"

# Valores opcionales que se leen de $CONF (ver backup_finanzas.conf.ejemplo)
TG_TOKEN=""
TG_CHAT_ID=""
HC_URL=""
if [ -f "$CONF" ]; then
  # shellcheck source=/dev/null
  source "$CONF"
fi

avisar() {
  # Manda un mensaje por Telegram si hay token y chat_id. Nunca hace fallar el script.
  if [ -n "$TG_TOKEN" ] && [ -n "$TG_CHAT_ID" ]; then
    # La URL lleva el token: va por la entrada estándar y no en la línea de comandos (así no sale en "ps").
    printf 'url = "https://api.telegram.org/bot%s/sendMessage"\n' "$TG_TOKEN" \
      | curl -sS -m 20 -o /dev/null -K - -d chat_id="$TG_CHAT_ID" --data-urlencode text="$1" || true
  fi
}

fallar() {
  trap - ERR
  echo "ERROR: $1" >&2
  rm -f "${COPIA:-/nada}"   # borra una copia a medio hacer, si quedó
  avisar "Falló el respaldo del bot de finanzas en $EQUIPO: $1. Revisa con: journalctl -u backup-finanzas -n 50"
  if [ -n "$HC_URL" ]; then
    curl -fsS -m 10 -o /dev/null "$HC_URL/fail" || true
  fi
  exit 1
}
trap 'fallar "un comando falló en la línea $LINENO"' ERR

# ---------- Revisiones previas ----------
if [ "$(id -u)" -eq 0 ]; then
  fallar "no lo corras con sudo; usa tu usuario normal"
fi
for programa in sqlite3 rclone gzip tar curl flock; do
  command -v "$programa" >/dev/null 2>&1 || fallar "falta el programa $programa"
done
[ -f "$DB" ] || fallar "no encuentro la base de datos en $DB"
mkdir -p "$DESTINO_LOCAL"

# Evita dos respaldos al mismo tiempo
exec 9>"$DESTINO_LOCAL/.respaldo.lock"
flock -n 9 || fallar "ya hay otro respaldo corriendo"

COPIA="$DESTINO_LOCAL/finanzas_$FECHA.db"
CODIGO="$DESTINO_LOCAL/codigo_$FECHA.tar.gz"

# ---------- 1. Copia segura de la base ----------
# .timeout espera hasta 10 s si el bot tiene la base ocupada.
sqlite3 -cmd ".timeout 10000" "$DB" ".backup '$COPIA'" \
  || fallar "no pude copiar la base (¿está bloqueada o dañada?)"

# ---------- 2. Verificación ----------
INTEGRIDAD="$(sqlite3 "$COPIA" "PRAGMA integrity_check;")" || fallar "no pude revisar la copia"
[ "$INTEGRIDAD" = "ok" ] || fallar "la copia no pasó la revisión de integridad ($INTEGRIDAD)"
FILAS="$(sqlite3 "$COPIA" "SELECT COUNT(*) FROM $TABLA;" 2>&1)" || fallar "no pude leer la tabla $TABLA ($FILAS)"
gzip -9 -f "$COPIA"   # -f: si ya existe una copia de este mismo segundo, la reemplaza

# ---------- 3. Subida de la base a Google Drive (lo más importante va primero) ----------
rclone copy "$COPIA.gz" "$REMOTO/db" --retries 3 --low-level-retries 10 \
  || fallar "no pude subir la base a Google Drive (revisa: rclone lsd gdrive:)"

# ---------- 4. Código del bot (si falla, solo avisa: la base ya quedó a salvo) ----------
OPCIONES_TAR=()
for patron in "${EXCLUIR[@]}"; do
  OPCIONES_TAR+=("--exclude=$patron")
done
EXTRA=()
if [ -f "$UNIDAD_BOT" ]; then
  EXTRA=(-C / "${UNIDAD_BOT#/}")
fi
AVISO_CODIGO=""
if tar -czf "$CODIGO" "${OPCIONES_TAR[@]}" \
     -C "$(dirname "$BOT_DIR")" "$(basename "$BOT_DIR")" "${EXTRA[@]}"; then
  rclone copy "$CODIGO" "$REMOTO/codigo" --retries 3 --low-level-retries 10 \
    || AVISO_CODIGO="no pude subir el código a Google Drive"
else
  AVISO_CODIGO="no pude empaquetar el código de $BOT_DIR"
  rm -f "$CODIGO"
fi

# ---------- 5. Limpieza de copias viejas ----------
# Si la limpieza falla, solo se anota: los respaldos de hoy ya quedaron arriba.
find "$DESTINO_LOCAL" -type f -name '*.gz' -mtime +"$DIAS_LOCAL" -delete \
  || echo "Aviso: no pude borrar las copias viejas de la Pi" >&2
rclone delete "$REMOTO" --min-age "${DIAS_DRIVE}d" --include '*.gz' \
  || echo "Aviso: no pude borrar las copias viejas de Google Drive" >&2

# ---------- 6. Resultado ----------
TAMANO="$(du -h "$COPIA.gz" | cut -f1)"
echo "Respaldo OK: $FILAS movimientos, base comprimida de $TAMANO, subida a $REMOTO"
if [ -n "$HC_URL" ]; then
  curl -fsS -m 10 -o /dev/null "$HC_URL" || true
fi
if [ -n "$AVISO_CODIGO" ]; then
  avisar "Respaldo de la base OK en $EQUIPO, pero $AVISO_CODIGO."
fi
if [ "$(date +%u)" = "7" ]; then
  avisar "Respaldo semanal OK en $EQUIPO: $FILAS movimientos guardados ($TAMANO). Última copia: $FECHA"
fi
