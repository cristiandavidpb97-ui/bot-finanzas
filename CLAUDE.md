# Reglas para trabajar en este repositorio

Bot de Telegram para finanzas personales. `README.md` explica qué hace y cómo está armado; `docs/instalacion.md`, cómo corre en la Raspberry Pi.

El plan de la etapa 2, ya aprobado, está en `docs/plan-etapa-2.md`: léelo antes de empezar una fase y anota ahí la que termines.

## Este repositorio es público

- Nada personal en el código, las pruebas, los documentos ni los mensajes de commit: nombres, ID de Telegram, gastos de verdad, usuario de la Pi, direcciones IP. Lo personal va en `.env` y su variable se documenta en `.env.ejemplo`.
- Nunca subas `.env`, `credenciales.json`, bases de datos, Excel ni audios. `.gitignore` es una lista de lo permitido: un archivo nuevo en la raíz hay que agregarlo ahí.
- No uses `git add -f`.

## Antes de cada commit

- `./venv/bin/python pruebas/pruebas_bot.py` debe terminar en «TODO BIEN».
- Cada error corregido lleva su prueba. Las pruebas no usan red y no dependen del `.env` ni del día en que se corren.
- Si cambian las instrucciones o el modelo de Gemini, corre también `probar_ia.py`, que sí consulta a Gemini.
- Si cambia `actualizar.sh`, corre también `pruebas/pruebas_actualizar.py`.

## Lo que llega a `main` se instala en la Pi

- Cambios grandes, en una rama. `main` siempre debe poder instalarse.
- `actualizar.sh` puede devolver el código, pero no los datos. Por eso los cambios de la base solo agregan (tablas, columnas, vistas), y la versión anterior del bot debe poder seguir usándola.
- Las librerías van con versión fija en `requirements.txt`.

## Cómo está escrito

- Español de Colombia y código sencillo, con comentarios que expliquen el porqué. Quien lo mantiene está aprendiendo Python y quiere entenderlo.
- Toda consulta de movimientos, topes o alertas filtra por `usuario_id`.
- Todo texto de una persona pasa por `esc()` antes de ir en un mensaje con formato HTML.
- Después de guardar, nada puede terminar en «no pude guardar»: usa `editar()` y `enviar()`, que no lanzan errores.
- Para contestar un botón usa `contestar()`: un toque viejo no puede tumbar la acción.
- Las categorías solo se cambian en `categorias.py`.
- El registro del servidor nunca lleva montos, descripciones ni transcripciones.
