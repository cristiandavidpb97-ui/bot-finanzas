# Instalar el bot en una Raspberry Pi

Probado en una Raspberry Pi 4 con Raspberry Pi OS Lite de 64 bits (Debian Trixie) y Python 3.13. Sirve igual en cualquier Linux con systemd.

En todos los comandos, `USUARIO` es el dueño del repositorio en GitHub.

## 1. Consigue las claves

| Variable del `.env` | De dónde sale |
|---|---|
| `TELEGRAM_TOKEN` | En Telegram, [@BotFather](https://t.me/BotFather): `/newbot` |
| `MI_TELEGRAM_ID` | Tu número de usuario de Telegram; lo dice [@userinfobot](https://t.me/userinfobot) |
| `GEMINI_API_KEY` | [Google AI Studio](https://aistudio.google.com/apikey) |

Los turnos de trabajo son opcionales. Si los quieres, crea una cuenta de servicio en Google Cloud, guarda su llave como `credenciales.json` en la carpeta del bot (con `chmod 600 credenciales.json`, para que solo la lea tu usuario) y comparte tu hoja de cálculo con el correo de esa cuenta. La hoja debe tener una pestaña `Registro_Bot`, y su nombre va en `HOJA_NOMINA`.

El dashboard también es opcional, y es otro proyecto. Cuando lo tengas, pon su dirección en `DASHBOARD_URL` y reinicia el bot con `sudo systemctl restart botfinanzas`: ahí aparece `/dashboard`, que da un código para entrar.

## 2. Instala

```bash
sudo apt update && sudo apt install -y git python3-venv sqlite3 curl
git clone https://github.com/USUARIO/bot-finanzas.git ~/bot_finanzas
cd ~/bot_finanzas
python3 -m venv venv
./venv/bin/python -m pip install -r requirements.txt
cp .env.ejemplo .env && chmod 600 .env
nano .env
```

Comprueba que todo funciona antes de seguir. Las primeras pruebas no usan internet; las segundas le mandan unas veinte frases a Gemini y tardan unos dos minutos:

```bash
./venv/bin/python pruebas/pruebas_bot.py
./venv/bin/python probar_ia.py
```

## 3. Dejarlo como servicio

Así el bot prende solo con la Pi y se levanta si se cae:

```bash
cd ~/bot_finanzas
for f in botfinanzas.service backup-finanzas.service backup-finanzas.timer; do
  sed "s/TU_USUARIO/$USER/g" "servicios/$f" | sudo tee "/etc/systemd/system/$f" > /dev/null
done
sudo systemctl daemon-reload
sudo systemctl enable --now botfinanzas
systemctl status botfinanzas --no-pager
```

Debe decir `active (running)`. Escríbele `/start` al bot: eres el administrador.

## 4. Respaldo diario a Google Drive

1. Instala [rclone](https://rclone.org/install/) y crea con `rclone config` un acceso a Google Drive que se llame `gdrive`. Usa tu propio cliente de Google, como explica [su guía](https://rclone.org/drive/#making-your-own-client-id), y el alcance `drive.file`: así rclone solo puede tocar los archivos que él mismo cree.
2. Publica tu app en Google Cloud. Si la dejas en modo de prueba, el permiso vence a los 7 días y el respaldo deja de funcionar.
3. Para que avise por Telegram si falla, llena el token y tu ID en este archivo:

   ```bash
   mkdir -p ~/.config
   cp ~/bot_finanzas/servicios/backup_finanzas.conf.ejemplo ~/.config/backup_finanzas.conf
   chmod 600 ~/.config/backup_finanzas.conf
   nano ~/.config/backup_finanzas.conf
   ```

4. Haz un respaldo de prueba y déjalo programado:

   ```bash
   ~/bot_finanzas/servicios/backup_finanzas.sh
   sudo systemctl enable --now backup-finanzas.timer
   ```

   Debe terminar en «Respaldo OK». Corre todos los días a las 3:30 a. m., y los domingos confirma por Telegram que todo va bien.

El respaldo no incluye `.env` ni `credenciales.json`: guárdalos en un gestor de contraseñas.

## 5. Actualizar

```bash
~/bot_finanzas/actualizar.sh
```

Va sin `sudo`. Lo que pasó queda en `~/actualizar.log`, y las copias de la base que hace antes de cada actualización, en `~/respaldos_actualizar`.

- **Si se cae la conexión SSH,** el script sigue solo.
- **Si se va la luz,** córrelo otra vez cuando vuelva: devuelve la versión que tenías y empieza de nuevo.
- **Si quedan menos de 300 MB libres,** no empieza: con la tarjeta llena, los archivos quedarían cortados.

La clave de `sudo` solo la pide para reiniciar el bot: al final y, si se había ido la luz, también al empezar. Permite que tu usuario reinicie este servicio sin ella: así el script puede terminar, o volver atrás, aunque se haya caído la conexión:

```bash
echo "$USER ALL=(root) NOPASSWD: /usr/bin/systemctl restart botfinanzas" | sudo tee /etc/sudoers.d/botfinanzas > /dev/null
sudo chmod 440 /etc/sudoers.d/botfinanzas && sudo visudo -c
```

## 6. Recuperar un respaldo

Si se daña la tarjeta, repite los pasos 1 a 4 en una nueva y trae la última copia de la base. Cambia el nombre del archivo por el que muestre el segundo comando:

```bash
sudo systemctl stop botfinanzas
rclone lsf gdrive:Respaldos/BotFinanzas/db | sort | tail -3
rclone copy gdrive:Respaldos/BotFinanzas/db/finanzas_AAAA-MM-DD_HHMMSS.db.gz ~/
cd ~/bot_finanzas && rm -f finanzas.db finanzas.db-wal finanzas.db-shm
gunzip -c ~/finanzas_AAAA-MM-DD_HHMMSS.db.gz > finanzas.db
sqlite3 finanzas.db "PRAGMA integrity_check; SELECT COUNT(*), MAX(fecha) FROM transacciones;"
sudo systemctl start botfinanzas
```

Debe responder `ok` y la cantidad de movimientos. Si `rclone lsf` no muestra nada, descarga la copia desde la página de Google Drive: con el alcance `drive.file`, rclone solo ve los archivos que creó con ese mismo cliente.

## Si algo falla

| Síntoma | Qué revisar |
|---|---|
| El bot no responde | `journalctl -u botfinanzas -n 50 --no-pager` |
| Se fue la luz mientras se actualizaba | Corre otra vez `~/bot_finanzas/actualizar.sh` |
| «Telegram rechazó el token» | `TELEGRAM_TOKEN` en el `.env`; si lo cambiaste en @BotFather, pon el nuevo |
| «Otro programa está usando el mismo token» | Hay dos bots prendidos: `pgrep -af bot.py` debe mostrar uno |
| «La clave de Gemini no es válida» o «El modelo no está disponible» | `GEMINI_API_KEY` y `GEMINI_MODEL` en el `.env`; después, `probar_ia.py` |
| «No encontré la hoja…» | `HOJA_NOMINA`, la pestaña `Registro_Bot` y que la hoja esté compartida con la cuenta de servicio |
| El respaldo avisa que no pudo subir | `rclone lsd gdrive:`; si perdió el permiso, `rclone config reconnect gdrive:` |

El registro del bot tapa el token de Telegram. Aun así, antes de compartir una captura revisa que no salga ninguna línea con `api.telegram.org/bot`: las que escribieron versiones viejas sí lo traen.
