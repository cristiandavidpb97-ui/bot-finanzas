# Plan de la etapa 2

**Estado:** aprobado. Fases 1 a 6 hechas, y también la entrada al dashboard y `/corregir`; sigue la 7. Al terminar cada una se anota aquí.

El bot va a conocer tus gastos planeados, unirlos con lo que registras y calcular la factura de la tarjeta. El dashboard, que es otro proyecto, lee el resultado en cuatro vistas. Los montos, fechas, días de corte y tasas de los ejemplos son inventados.

## Reglas para todas las fases

- Cada fase es un pull request que se instala solo y deja algo útil. Los commits llevan el autor del último commit de `main` y a Claude como coautor.
- **La unión se guarda solo en el gasto** (`plan_id`). «Hecho» y «gastado» se calculan de ahí: si borras el gasto, lo planeado vuelve a pendiente, incluso con la 1.3.
- **La base solo agrega:** en total, 4 tablas, 7 columnas y 5 vistas para el dashboard. Una prueba hace lo mismo que haría la 1.3 (rehace sus dos vistas, registra y borra) y revisa que todo siga funcionando.
- **Las vistas del dashboard leen solo tablas**, nunca otra vista. Así no se dañan si el código vuelve a una versión anterior.
- **`VERSION` de `db.py` sigue en 2.** Si sube, el bot cree que la base es de la versión 1 y no arranca.
- **«Hoy» es la fecha de Colombia**, también en las vistas: `date('now', '-5 hours')`. Las pruebas fijan el día. Un mensaje y un comando son del día en que se escribieron, aunque el bot los lea después.
- **Meses:** en `/plan` y `/tarjeta`, «1» es el enero más cercano. `/mes` y `/tasa` miran hacia atrás: en diciembre, `/mes 1` es el enero que ya pasó.

## Fase 1. Pagar la tarjeta no es un gasto

Hoy «pagué la tarjeta» puede guardarse en «otros»: se cuenta dos veces y gasta ese tope. El bot lo reconocerá y no lo guardará. También se corrige la ayuda de «otros», que hoy incluye «pagos de créditos».

```
💳 Pago de tarjeta · $770.000
No lo guardé como gasto: tus compras ya están una por una.
[Es un gasto normal, guárdalo]
```

Es un pago solo si el mensaje no nombra nada más, ni antes ni después de «tarjeta». Se aceptan montos (también en letras), fechas, bancos y con qué se pagó: «pagué la tarjeta de Bancolombia por Nequi». Con una palabra más manda lo que entendió Gemini: «pago tarjeta corte de pelo 25 mil» es una compra. En `/gasto` no hay Gemini que decida: solo mira lo que escribes en «otros», y ahí también conoce las tarjetas de almacén («pago tarjeta Falabella»).

**Base:** nada.

**Pruebas:** «pagué la tarjeta» no se guarda, diga lo que diga Gemini; «pagué con la tarjeta», «seguro de la tarjeta» y «cuota del préstamo» sí; `/gasto` también pregunta; tocar el botón dos veces guarda una sola vez.

**Riesgo:** que Gemini confunda esas frases. Cambian sus instrucciones, así que va con `probar_ia.py`.

## Fase 2. Crédito y cuotas

El botón «Tarjeta» pasa a decir «Crédito»; en la base sigue siendo `tarjeta`. Al tocarlo, el mismo mensaje pregunta las cuotas:

```
✨ Registrado (ID 45) · Compras · $300.000
💳 Crédito. ¿A cuántas cuotas?
[1] [2] [3] [6]
[12] [24] [36] [Otro]

(al tocar 3)
💳 3 cuotas de unos $104.000
Pagarás cerca de $12.471 de intereses (28 % E.A.)
```

- «A 3 cuotas» ya quiere decir crédito y no pregunta. «Con la tarjeta» pregunta solo las cuotas. Si la frase es dudosa («la chaqueta que compré ayer a 3 cuotas») y Gemini tampoco lo tiene claro, pregunta cómo pagaste.
- `/cuotas 45 3` lo corrige y `/cuotas 45 3 sin interes` sirve para las promociones. «Otro» te muestra cómo escribirlo.
- `/cuotas 45 0` quita las cuotas y vuelve a preguntar cómo lo pagaste, por si te equivocaste de gasto.
- «Sin interés», «0 %» o «cero intereses» también valen al registrar. Se guardan aunque no digas cuántas cuotas, y los botones los respetan. «A 12 cuotas de 100 mil» por algo de $1.200.000 es lo mismo, porque las cuentas dan el total. Si no dan, o el valor no se lee con seguridad («de 1 millón 200 mil», «de 100 mil más intereses»), lleva intereses.
- Pagar una cuota de algo que ya tenías («la cuota 5 del televisor que saqué a 12 cuotas», «cuota inicial», «aboné») no es comprar a crédito.
- Un mensaje que es solo un número no se guarda: puede ser las cuotas, la tasa o un gasto. El bot pregunta y te muestra cómo escribirlo.
- Si no contestas, cuenta como 1 cuota y `/tarjeta` avisa que falta confirmarla.
- Cada cuota es un abono igual a capital más el interés sobre lo que falta por pagar. A 1 cuota no hay interés.
- Los topes, `/mes` y `v_movimientos` siguen contando la compra completa el día que la hiciste. Las cuotas y los intereses solo cambian la factura.

**La tasa.** El día 1, después del resumen y de los topes, el bot pregunta:

```
💳 ¿Qué tasa tiene tu tarjeta este mes? La última fue 28 % E.A.
[Sigue igual] [Cambió]
```

- «Sigue igual» guarda la misma para este mes. «Cambió» te pide escribirla con `/tasa 29,1`, con coma o punto. No acepta 2,1 (esa es la mensual) ni 291 (falta la coma).
- `/tasa` muestra la actual y las anteriores. `/tasa 29,1 12` pone la de diciembre.
- Cada compra usa la tasa del mes en que la hiciste, hasta la última cuota. Si ese mes no tiene, usa la última anterior. Si no hay ninguna, te la pide.
- Pregunta una sola vez al mes. Si el bot estaba apagado o sin internet, lo intenta cada 15 minutos, del 1 al 3 y nunca de madrugada, como con el reporte y los topes.
- Solo les pregunta a quienes tienen la tarjeta configurada, ya escribieron una tasa o tienen compras a más de una cuota.

**Base:** columnas `cuotas` y `sin_interes` en `transacciones`, y tabla `tasas`, con una por persona y mes. Guarda también la tasa mensual ya calculada, porque no todos los SQLite saben sacar raíces.

**Pruebas:** $300.000 a 3 cuotas al 28 % dan $106.235, $104.157 y $102.078; dos compras de meses distintos con tasas distintas; un mes sin tasa; 1 cuota y «sin interes» no cobran intereses; «Sigue igual» no pregunta otra vez; nadie cambia las cuotas de otro.

**Riesgo:** que «pagué la cuota del celular» se entienda como compra a cuotas; aquí también cambian las instrucciones de Gemini, y esa frase entra en `probar_ia.py`. Además, el banco cuenta los días exactos: los intereses pueden variar un poco.

## Fase 3. Importar el plan y ver `/plan`

Mandas el Excel por Telegram, ves el resumen y solo se guarda si confirmas.

```
📥 Leí 40 gastos · $4.850.000 · del 1 dic al 31 ene
🔁 12 semanales · 🆕 40 nuevos
⚠️ No entendí la fila 23: no tiene fecha
🎯 Comida, enero: el plan suma $480.000 y el tope es $400.000
[✅ Guardar] [❌ Cancelar]
```

- Lee la hoja «Control», con títulos en la fila 9: Fecha, Concepto, Presupuesto, Medio de pago, Categoría y Nota. Busca cada columna por su título; las demás columnas y hojas no importan.
- «Comida esencial» es comida. Una categoría desconocida sale en «no entendí»; no cae en «otros».
- Una fila que no se entiende no entra, y el resumen dice cuál es y por qué. Si ese gasto ya estaba en tu plan, se queda como estaba. Con un medio de pago desconocido el gasto sí entra, pero sin medio, y el resumen también lo dice.
- **Semanal** es el concepto que termina en «(semana)», y cubre 7 días desde su fecha.
- **Topes:** no los cambia. Mira solo las categorías que el plan trae ese mes, y avisa solo si el plan pasa el tope. Un mes que no ha empezado se compara con los topes que va a heredar.
- **Importar otra vez** no duplica ni suelta nada: reconoce cada gasto por fecha y concepto. Lo que corregiste en el bot manda sobre el Excel. Lo que quitaste del Excel sale del plan, salvo que tenga gastos unidos.
- Si cancelas, no contestas o el bot se reinicia antes de confirmar, no se guarda nada.
- **El archivo:** solo `.xlsx`, de máximo 1 MB, 20 MB descomprimido y 1.000 gastos. Nunca se guarda en la Pi. Se abre en otro proceso, con un tope de 256 MB de memoria y 20 segundos, porque con 34 KB se puede armar un Excel que gasta 2 GB. Mientras tanto, el bot sigue contestando.
- `/plan` muestra por ahora solo lo pendiente, con su número, y un botón por cada uno de los otros meses. El ahorro llega en la fase 5: sin gastos unidos diría que todo está fuera del plan.
- Dos mensajes de hoy llaman «plan» a los topes. Pasan a decir «topes».

**Base:** tabla `plan` y una vista interna, `plan_detalle`. `v_plan` todavía no existe.

**Pruebas:** con un Excel inventado: importar dos veces, cancelar, categoría desconocida, archivo equivocado, topes sin cambios y que nadie vea el plan de otro.

**Riesgo:** si en el Excel le cambias la fecha o el nombre a algo, parecerá otro gasto: entra el nuevo y sale el de antes, o se queda si ya tiene compras. El resumen te lo muestra antes de guardar.

## Fase 4. Unir al registrar

```
✨ Registrado (ID 46) · Salud y droguería · $35.000
🔗 ¿Es de tu plan?
[12 · Droguería · 28 dic · $60.000]
[No está en el plan]

(al tocar Droguería)
🔗 12 · Droguería: van $35.000 de $60.000
[Ya está completo] [Faltan compras]
```

- **Orden de las preguntas**, en el mismo mensaje: plan, si está completo, medio de pago y cuotas. El plan va primero para que la del medio te recuerde con qué lo habías planeado. Lo que digas al registrar no se pregunta.
- Muestra máximo 3 opciones: las de la misma categoría y fecha cercana (en los semanales, sus 7 días), las de nombre parecido y las que dejaste en «Faltan compras». Si hay más, «Ver otros» muestra las que siguen.
- **Qué se parece:** lo de la misma categoría, hasta 7 días antes o después. Si es de otras fechas o de otra categoría, tienen que compartir una palabra que diga de qué es: «regalo» no alcanza, «mamá» sí. Si es de las dos, el nombre completo. Se compara la descripción que queda en el mensaje (📝), sin tildes y sin palabras como «de», «para» o «mi».
- **En qué orden sale:** primero lo que comparte más palabras, después el monto más parecido y al final la fecha más cercana. Si empatan en palabras, va antes lo de la misma categoría. A lo de otra no le suman las palabras que solo dicen la categoría del gasto (las de su nombre y su ayuda en `categorias.py`): «Almuerzo» ofrece antes el mercado de esa semana que «Almuerzo cumpleaños de la abuela», que es de Regalos. De lo que se repite cada mes, primero el pendiente de fecha más cercana. Lo que está en dos filas, una de contado y otra a cuotas, sale en las dos.
- Si no hay nada parecido, no pregunta. Si no contestas, el gasto queda guardado igual, sin unir. Si pagaste con otro medio, vale el real.
- «Ya está completo» o «Faltan compras» solo sale si no es semanal y llevas menos de lo planeado. Si no contestas, sigue abierto. Si después sueltas o borras una de sus compras, lo completo vuelve a quedar pendiente.
- Un semanal se cierra al llegar al presupuesto, al terminar sus 7 días con alguna compra, o si tocas «Ya está completo», que en los semanales sale con `/unir`. Si vuelves a comprar dentro de esos 7 días, te lo sigue ofreciendo: así se ve que te pasaste, en vez de quedar como gasto fuera del plan.
- `/unir 46 12` corrige una unión y `/unir 46 0` la suelta. El número del plan sale en ese mismo mensaje, porque lo que queda completo ya no está en `/plan`.
- «No está en el plan» y `/unir 46 0` quedan guardados, para que la fase 5 no vuelva a ofrecer ese gasto. Si después lo unes, esa respuesta ya no vale.
- `/plan` dice cuánto va en lo que ya empezaste, y suma solo lo que falta.

**Base:** columna `fuera_plan` en `transacciones`, con 1 si dijiste que no está en el plan. Empieza a usar `plan_id`, y en `cierre` guarda si faltan compras.

**Pruebas:** unir, corregir, soltar y borrar; una semana con varias compras; otra compra de una semana ya cerrada, dentro de sus 7 días; un viaje en dos compras; una compra en un día que ninguna semana cubre; no unir lo ajeno; y que una falla al buscar en el plan no diga «no pude guardar».

**Riesgo:** que pregunte de más. En el peor caso son 4 toques por gasto.

## Entrar al dashboard

Va antes de la fase 5. Cada persona aprobada le pide al bot un código con `/dashboard`:

```
🔑 Tu código para entrar al dashboard. Tócalo para copiarlo:

12345678

En la casa: http://mi-pi.local:8000 · Afuera: https://gastos.example.com

Dura 10 minutos y sirve una sola vez. Si pides otro, este deja de servir.
⚠️ No lo compartas: quien lo tenga ve tus gastos.
```

- El código sale de `secrets`. En la base queda solo su SHA-256, y en el registro del servidor no queda nada.
- Pedir otro cancela el anterior, y nunca hay dos vigentes iguales, aunque sean de personas distintas.
- Si rechazas a alguien, se borra su código. Si lo vuelves a aprobar, el viejo no revive.
- La dirección va en el `.env`, como `DASHBOARD_URL`, y sale tal como está escrita. Mientras no esté, `/dashboard` no sale en el menú ni en la ayuda, y a quien lo escriba le dice que todavía no está listo.

**Base:** columnas `codigo` y `codigo_vence` en `usuarios`, y la vista `v_cuentas`.

**Pruebas:** dos personas que lo piden a la vez, dos pedidos seguidos, uno vencido, alguien pendiente o rechazado, y que el código no aparezca en la base ni en el registro.

**Riesgo:** que alguien de afuera acierte un código probando muchos: el dashboard debe limitar los intentos. El SHA-256 esconde poco, porque probar los 100 millones toma menos de un minuto. No es grave: quien puede leer la base ya ve los gastos.

## Fase 5. Ponerse al día y ver el ahorro

Si algo del plan ya pasó y sigue pendiente, `/plan` trae el botón «Ponerse al día». El bot no lo manda solo, y nada se une ni se cierra sin que toques un botón. Primero va lo seguro, en grupo:

```
🔗 Encontré pareja para 8 cosas de tu plan:
1 · Mercado · sem. 14 dic: 3 compras (ID 32, 33 y 34) · $91.500 de $120.000
7 · Internet hogar · 16 dic: «Internet» (ID 35) · $79.900 de $80.000
…
[Unir las 8]
[Quitar alguna] [Ahora no]

(al unirlas)
✅ Uní 8 cosas de tu plan. Quedan 6 por revisar.
[Seguir] [↩️ Deshacer]
```

- **Pareja segura** es la que cumple todo esto. Si falla algo, es dudosa y no entra en el grupo:
  - El gasto está sin unir, no es de antes del primer día del plan, y no has dicho que no está en el plan (`fuera_plan`).
  - Es de la misma categoría, hasta 7 días antes o después. Si quedó en otra, debe traer el nombre completo.
  - Tiene casi el mismo nombre: comparten al menos la mitad de las palabras, sin contar números, meses ni las que no dicen nada, como «para» o «mi».
  - Costó entre la mitad y el doble de lo planeado.
  - Ningún otro gasto y ninguna otra cosa del plan se parecen igual. «Regalo sobrino 1» y «Regalo sobrino 2», del mismo valor, sí entran: da igual cuál va con cuál.
- **En lo semanal** entran todas las compras de su categoría en sus 7 días, sin mirar el nombre ni el valor.
  - Una sale de ahí si comparte más palabras con otra cosa que siga pendiente, hasta 7 días antes o después y aunque sea de otra categoría. «Almuerzo en el río» es de «Paseo al río», y no del mercado de esa semana. Si comparte las mismas o menos, sigue en lo semanal.
  - Esa otra cosa se pregunta con ese gasto como parecido, aunque ya tuviera pareja o vaya a medias. Si no, el gasto quedaría por fuera sin que lo supieras.
  - Si la otra cosa ya está hecha, o es «No lo haré», el gasto vuelve a su semana. También si la cierras mientras te pones al día: al final sale para unirlo. Y si esa semana ya tiene una pregunta, sale en ella.
  - Si lo otro es de otra categoría, no basta con palabras que solo dicen la del gasto: «Almuerzo» no sale de su semana por un almuerzo de cumpleaños que está en regalos.
- Entra solo lo que ya llegó a su fecha, y queda completo, para no preguntarte uno por uno. Una semana que no ha terminado sigue abierta.
- Cada renglón empieza por el número del plan y trae el ID del gasto. Con esos dos, `/unir` corrige lo que haya quedado mal.
- **«Deshacer»** deja todo como estaba, menos lo que hayas cambiado después. Sirve hasta que el bot se reinicie, porque la lista está solo en su memoria: si ya no sirve, no cambia nada y te dice cómo corregir.

**Los que sobran** van después. Las semanas que pasaron sin compras salen juntas en una sola pregunta, y lo demás de a uno, por fecha:

```
📅 Estas semanas pasaron sin compras:
2 · Transporte · sem. 14 dic · $45.000
4 · Transporte · sem. 21 dic · $45.000
[No gasté en ninguna]
[Quitar alguna] [Ahora no]

❓ 15 · Droguería · 28 dic · $60.000
Se parece «Droguería» (ID 42), pero costó $22.000: menos de la mitad.
[Ya lo pagué] [Moverlo]
[No lo haré] [Después]
```

- **«Ya lo pagué»** muestra los gastos sin unir desde el primer día del plan: primero los más parecidos, y «Ver otros» para los que siguen. Puedes escoger varios. Si costaron menos de lo planeado, pregunta `[Ya está completo] [Faltan compras]`. Si no está registrado, te muestra cómo escribirlo con su fecha.
- **«Iba en otra compra»** está ahí mismo, para cuando una sola compra cubrió dos cosas del plan. Escoges cuál era, y la segunda queda hecha con $0 gastados, en el mes de esa compra. Si después borras esa compra, las dos vuelven a pendientes. Si borras solo una parte y ya no alcanza, la primera queda a medias y la segunda, pendiente: «En curso» suma solo la primera.
- **«Moverlo»** ofrece en una semana, en dos o en un mes. Con `/mover 15 20/1` va a cualquier fecha. `/mover` también vuelve a abrir lo que cerraste sin compras, aunque le pongas la misma fecha.
- **«No lo haré»** cuenta como gastado $0 y ahorrado, en una línea aparte. Las semanas que cierras sin compras cuentan igual.
- Cada respuesta queda en su mensaje, y la pregunta que sigue sale en otro. Debajo queda «Deshacer», que sirve aunque el bot se reinicie: el botón lleva por dentro lo que cambió. Si después cambiaste algo de eso, no lo toca.

Desde aquí `/plan` dice si vas ahorrando o en déficit:

```
📋 Diciembre de 2026 · 13 hechos de 16
En lo planeado: ahorras $124.600 ($820.000 − $695.400)
«No lo haré»: ahorras $130.000
Fuera del plan: −$65.000 · 2 gastos desde el 14 dic
📈 Total: ahorras $189.600

En curso: $87.000 de $120.000

3 pendientes · $278.000
…
```

La cuenta la hace la vista `v_plan_mes`. `/plan` lee de ahí y el dashboard también, así nunca dicen números distintos:

- Cada cosa hecha aporta su diferencia (presupuesto − gastado) una sola vez, en el mes de su última compra. Las de «No lo haré», en el mes en que estaban planeadas.
- A eso se le restan los gastos que no estaban en el plan. Se cuentan desde el primer día del plan hasta el último, con las fechas del Excel: mover algo en el bot no los cambia. Si lo último es semanal, hasta el fin de sus 7 días.
- Solo se restan en los meses con 3 cosas o más en el Excel. Si no, un recordatorio suelto en enero volvería déficit todo lo que gastes ese mes.
- Lo que va a medias sale aparte, en «En curso», y no suma ni resta.
- Si algo ya pasó y sigue pendiente, avisa que la cuenta va a cambiar.

Al importar otro Excel, lo que ya está cerrado se queda aunque no venga: si saliera, cambiaría la cuenta de los meses que pasaron.

**Antes de instalarla:** el dashboard hoy hace otra cuenta. Se corrige en su repositorio, no aquí.

**Base:** columna `va_con` en `plan`, y aparecen `v_plan` y `v_plan_mes`. En `plan` empieza a usar `fecha_bot`, y en `cierre` guarda también lo que no vas a hacer.

**Pruebas:**

- `/plan` y `v_plan_mes` dan lo mismo que una cuenta hecha aparte, con planes y gastos al azar de dos personas.
- Un plan que empieza o termina a mitad de mes, y otro con 20 cosas en un mes y una sola en el siguiente.
- Los cuatro estados de `v_plan`; algo planeado para diciembre y comprado en enero cuenta solo en enero; «No lo haré» cuenta en su mes; lo que va a medias no cambia el total.
- Dos candidatos iguales quedan como dudosos; un gasto no se une dos veces; tocar dos veces no repite nada.
- Una cosa pagada con tres gastos, uno de ellos 11 días después; una compra que cubre dos cosas.
- Deshacer deja la base igual que antes, y un «Deshacer» viejo no cambia nada. También contestando y deshaciendo al azar.

**Riesgos:**

- El dashboard lee `v_plan` apenas instalas esta fase, así que ponte al día ese mismo día.
- Una semana cerrada sin compras ya no sale al registrar un gasto. Si después aparece uno de esos días, únelo con `/unir`.

## Fase 6. `/tarjeta`

Va después de unir: si no, una compra sin unir contaría como compra y como pendiente.

```
💳 Se paga el 10 de enero · ya cerró
Tu saldo: $350.000
Compras: $326.235
Total: $676.235 · de eso, $6.235 son intereses
Lo del 21 nov al 4 dic va en tu saldo, porque sumo desde el 5 dic. Si no lo incluiste: /tarjeta desde 21/11

💳 Se paga el 10 de febrero · compras del 21 dic al 20 ene
Tu saldo: $180.000
Cuotas de compras anteriores: $104.157
Compras: $212.000
Pendientes del plan: $638.000
Total: $1.134.157 · de eso, $4.157 son intereses

⚠️ Sin medio de pago, así que no suman: 2 gastos y 1 cosa del plan ($62.000).
2 compras sin confirmar cuotas cuentan como 1.
⏰ 1 cosa del plan con crédito ya pasó y sigue pendiente. Si ya la compraste, puede estar contada dos veces.

Otras facturas:
[10 de marzo]
[Completarlos (5)]
[🔗 Ponerse al día]
```

La cuenta la hace la vista `v_tarjeta`. `/tarjeta` lee de ahí y el dashboard también, así nunca dicen números distintos.

- `/tarjeta corte 20 pago 10`: los días de cada persona. Lo comprado hasta el corte se paga en el siguiente día de pago; lo del día después, un mes más tarde. Si un mes no tiene ese día, usa el último.
- `/tarjeta desde 5/12`: el primer día de compras que suma el bot. Todo lo anterior va en tus saldos. Si no lo escribes, es el día después del último corte. Queda guardado y no se mueve cada mes.
- Si ese día cae a mitad de una factura, ella dice qué días no suma y el comando para completarla. Pasa al corregir los días de la tarjeta, y la respuesta de `/tarjeta corte` también lo ofrece. Sin saldo escrito sale así: «⚠️ Falta lo del 18 al 20 dic, porque sumo desde el 21 dic. Para completarla: /tarjeta desde 18/12». Con saldo, dice que van ahí: el bot no puede saberlo, y sumarlos los contaría dos veces.
- `/tarjeta saldo 180000 2`: lo que llega en la factura de febrero y no está en el bot, como cuotas viejas y seguro. Hay un saldo por factura, y el 0 también es una respuesta: no trae nada más, por ejemplo porque ya la pagaste. Si tampoco tiene compras, no sale.
- Si falta el saldo de la primera factura que muestra, dice «Tu saldo: sin escribir», para que el total no parezca completo, y cómo escribirlo. El de las siguientes no lo pide.
- `/tarjeta 3` muestra solo la que se paga en marzo. Los botones de «Otras facturas» hacen lo mismo. Salen las 3 siguientes, y «Ver más» las cambia por las que siguen: una compra a 36 cuotas trae 35.
- **Pendientes del plan** es lo planeado con crédito, y se supone a 1 cuota. Lo que va a medias y lo semanal suman solo lo que les falta. Lo hecho, «No lo haré» y «Iba en otra compra» no suman, y una compra que cubrió dos cosas cuenta una sola vez.
- **Lo atrasado** se suma en la factura abierta, porque se compraría hoy: si ya cerró, los pendientes son 0. Una semana que terminó ya no se va a comprar, así que no suma en ninguna y solo cuenta en el aviso ⏰.
- Si la tasa es de un mes anterior, dice de cuál.

**Completarlos** pregunta lo que falta, uno por uno, desde la fecha de `/tarjeta desde` hasta el corte que viene:

```
2 de 5 · 26 dic · Helado · $8.000 (ID 45)
¿Cómo lo pagaste?
[💳 Crédito] [🏦 Débito] [💵 Efectivo]
[Después]
```

- Con «Crédito» pregunta también las cuotas. La respuesta queda en ese mensaje, con [Cambiar], y sale el siguiente. «Después» no guarda nada y lo salta.
- Incluye lo planeado sin medio, y de eso pregunta solo el medio. Si importas el Excel otra vez, manda lo que contestaste.
- Al final sale la factura otra vez.

El resumen del día 1 termina con los intereses de la próxima factura, si los tiene:

```
💳 En la factura del 10 de enero llegan $6.235 de intereses.
```

**Base:** tabla `saldos_tarjeta`, columna `tarjeta_desde` en `usuarios` y vista `v_tarjeta`. Se llenan `corte_tarjeta` y `pago_tarjeta`, y `se_paga_el` en `v_plan`.

**Pruebas:**

- El día del corte y el siguiente; cambio de año; cortes 29, 30 y 31 en febrero; corte 5 con pago 25; dos personas con días distintos.
- La vista trae las mismas facturas por pagar que muestra `/tarjeta`, también las que van en $0.
- Una factura cerrada; una compra a 3 cuotas repartida en 3 facturas; nada anterior a la fecha se suma.
- Corregir los días de la tarjeta: qué factura queda a medias, qué días le faltan, y que el comando que ofrece la complete.
- Lo atrasado pasa a la factura abierta, y una semana que terminó no suma en ninguna.
- `v_tarjeta` da lo mismo que una cuenta hecha aparte, día por día, con días de corte, compras, cuotas, tasas, saldos y planes al azar de dos personas en la misma base. También `se_paga_el` y las consultas que usa `/tarjeta`: si algo de una se mezcla con lo de la otra, se nota.
- «Otras facturas»: con «Ver más» se llega a todas, sin repetir ni saltarse ninguna.
- «Completarlos»: el recorrido entero, saltar, cambiar, doble toque, un gasto que borraste a mitad de camino y una falla de la base.

**Riesgos:**

- El banco puede anotar una compra un día después y pasarla a la otra factura. También cobra los intereses por días, así que pueden variar un poco.
- Lo que ya compraste y no has unido cuenta dos veces: como compra y como pendiente. `/tarjeta` dice cuántos atrasados hay.
- Supone que pagas cada factura completa. Si quedas debiendo, eso va en tu saldo, igual que los intereses de tus cuotas viejas.
- Si cambias los días de tu tarjeta, las facturas anteriores también se calculan con los nuevos.

## Corregir un movimiento

Va antes de la fase 7. Para arreglar un movimiento ya no toca borrarlo y escribirlo otra vez:

```
/corregir 45 fecha 21/12

✏️ Corregí «Chaqueta» (ID 45)
Fecha: 18 dic → 21 dic

💳 Su primera cuota pasó de la factura del 10 de enero a la del 10 de febrero.
[↩️ Deshacer]

/corregir 42 valor 45000

✏️ Corregí «Droguería» (ID 42)
Valor: $60.000 → $45.000

🎯 Salud y droguería en diciembre de 2026: llevas $45.000 de $100.000 (45 %).
🔗 15 · Droguería: van $45.000 de $60.000. Vuelve a estar pendiente
[Ya está completo] [Faltan compras]
[↩️ Deshacer]
```

- Arregla la fecha, el valor o la categoría de un gasto o de un ingreso. Conserva el ID, la unión con el plan, el medio de pago, las cuotas y si es sin intereses.
- La fecha se escribe como en `/mover` y no puede ser futura. El valor tiene que ser mayor que 0. La categoría tiene que ser del mismo tipo: un gasto no se vuelve ingreso.
- La respuesta dice qué había y qué quedó. Lo demás sale solo si cambió: el mes, los topes de antes y de ahora, la factura, las cuotas con sus intereses y lo que va del plan.
- Si algo del plan deja de estar completo, pregunta si eso era todo. Lo que ya diste por completo sigue completo.
- «Deshacer» lleva por dentro cómo quedó y cómo estaba. Por eso sirve aunque el bot se reinicie y, si el movimiento cambió después, no lo toca.
- Con el ID de otra persona responde igual que si no existiera.
- Si al registrar un gasto el monto parece muy bajo, el bot da la corrección lista para copiar, en vez de mandarte a borrarlo.

**Base:** nada.

**Pruebas:** los topes de los dos meses, `/plan`, la factura de antes y la de ahora, los intereses cuando cambia el mes de la tasa, algo del plan que deja de estar completo, «Deshacer» dos veces, y correcciones al azar de dos personas en la misma base, comparadas con una cuenta hecha aparte.

**Riesgos:**

- El reporte del día 1 que ya te llegó no cambia: para ver un mes con lo corregido, `/mes 11`.
- La alerta de un tope puede llegar otra vez: si con la corrección ya no te pasas y después vuelves a pasarte, avisa de nuevo.

## Fase 7. Fechas clave

```
📅 Hoy esperas: Sueldo · $2.000.000
[Ya llegó]

(al tocarlo)
¿Llegó igual?
[Sí, $2.000.000] [Fue otro valor]
```

- **`/fechas`** muestra tus ingresos y pagos de tarjeta, con su número. El mismo día, a las 8 a. m., te llega el aviso.
- «Ya llegó» registra el ingreso. Si ya lo habías escrito, lo une en vez de repetirlo. Otro valor se escribe así: `/fechas 3 1950000`.
- El pago de la tarjeta nunca se guarda como gasto: «pagué la tarjeta 770 mil» marca ese pago. Su «esperado» es el que calcula el bot.
- Lee la hoja «Fechas clave», con títulos en la fila 1: Fecha, Qué, Esperado, Real y Hecho. Hay que mandar el Excel otra vez.
- En «Qué», los ingresos empiezan por «Te pagan:» y los pagos por «Pagar factura de la tarjeta». Lo demás sale en «no entendí».
- La categoría del ingreso sale del texto (sueldo, prima, cesantías). Si no es clara, te la pregunta.

**Base:** tabla `fechas_clave` y vista `v_fechas_clave`.

**Pruebas:** ingresos, pagos y textos que no son ninguno de los dos, un ingreso sin categoría clara, llegó igual, llegó otro valor, ya estaba registrado, borrar el ingreso, importar otra vez sin perder lo real, el aviso no se repite, y un pago nunca aparece como gasto.

**Riesgo:** si el Excel no guardó el resultado de sus fórmulas, «Esperado» llega vacío. El bot te pide abrirlo, guardarlo y mandarlo otra vez.

## Los casos

| Caso | Cómo queda | Fase |
|---|---|---|
| a. Varias compras para un planeado | Los semanales se cierran solos; en los demás, el bot pregunta si está completo | 4 |
| b. No lo vas a hacer, o ya pasó | Queda atrasado hasta que decidas: pagado, moverlo o no hacerlo | 5 |
| c. Atrasados ya registrados | Lo seguro se une en grupo, y ves la lista antes; lo dudoso se pregunta de a uno | 5 |
| d. Sin medio de pago | «Completarlos», uno por uno, desde tu fecha | 6 |
| e. Pagaste con otro medio | Manda el real y la factura se recalcula sola | 4 y 6 |
| f. Te equivocas al unir, o borras | «Deshacer» o `/unir` lo corrigen; al borrar, vuelve a pendiente | 4 y 5 |
| g. Alguien sin plan ni tarjeta | Solo ve la pregunta de cuotas, si paga con crédito. `/plan`, `/tarjeta` y `/fechas` explican cómo empezar | Todas |
| h. Una compra cubre dos cosas del plan | «Iba en otra compra»: la segunda queda hecha con $0 | 5 |

## Lo que lee el dashboard

Todas las vistas llevan `usuario_id`. `v_movimientos` no cambia.

El dashboard abre la base solo para leer, y debe correr con el mismo usuario del bot. Aunque solo lea, SQLite crea dos archivos al lado de la base (`-wal` y `-shm`): si quedan a nombre de otro usuario, el bot no puede guardar.

- **`v_plan`**, una fila por cosa del plan: id, fecha, mes, concepto, categoria, categoria_nombre, presupuesto, medio_pago, hecho (1 o 0), gastado y diferencia (presupuesto − gastado), estado (pendiente, ahorrado, justo, deficit), se_paga_el (el día en que se paga su factura), nota, cuenta_en, cerrado_por, semanal (1 o 0), van y sin_revisar (1 o 0). Cuando está hecho, `medio_pago` y `se_paga_el` son los reales.
  - Mientras no esté hecho, gastado, diferencia, cuenta_en y cerrado_por van en NULL.
  - `se_paga_el` va en NULL si no es con tarjeta, si es «No lo haré», si es una semana que terminó sin compras, o si la persona no ha dicho los días de su tarjeta.
  - `cerrado_por` dice cómo se cerró: `compra`, `otra_compra` («Iba en otra compra») o `no_lo_hare`.
  - `cuenta_en` es el mes en que suma su plata: el de su última compra o, si es «No lo haré», el que tenía planeado.
  - `van` es cuánto suman sus compras, esté hecha o no. Sin compras, 0.
  - `sin_revisar` es 1 si ya pasó y sigue pendiente. Lo semanal pasa cuando terminan sus 7 días.
- **`v_plan_mes`**, una fila por persona y mes. Es la cuenta de `/plan`, ya hecha: el dashboard solo la muestra.
  - `planeados`, `hechos` y `sin_revisar`: las cosas del plan de ese mes, cuántas están hechas, y cuántas ya pasaron y siguen pendientes.
  - `presupuesto` y `gastado`: solo de lo hecho que cuenta en ese mes. `descartado` es la parte de ese presupuesto que es de «No lo haré».
  - `fuera`, `fuera_cuantos`, `fuera_desde` y `fuera_hasta`: los gastos que no estaban en el plan, cuántos son, y desde qué día y hasta cuál se cuentan. Si ese mes no se cuentan, los dos días van en NULL.
  - `ahorro`: presupuesto − gastado − fuera. Negativo es déficit.
  - `en_curso_gastado` y `en_curso_presupuesto`: lo que va a medias.
- **`v_tarjeta`**, una fila por factura, también las que ya se pagaron. Va en pesos enteros: el total da lo mismo que sumar lo que se ve.
  - Salen las que tienen algo que sumar y, aunque vayan en $0, las dos que muestra `/tarjeta`: la abierta y, hasta el día en que se paga, la que ya cerró sin saldo escrito.
  - `fecha_pago`, `corte_desde` y `corte_hasta`: cuándo se paga, y las compras de qué días trae.
  - `saldo_previo`: tu saldo más las cuotas siguientes de compras ya registradas. Las dos partes también van solas, en `tu_saldo` y `cuotas_anteriores`. Si `tu_saldo` es NULL, falta escribirlo; si es 0, no trae nada más.
  - `compras`: la primera cuota de lo comprado en ese corte. `pendientes_plan`: lo que falta por comprar del plan (0 si ya cerró).
  - `total_estimado`: la suma de los tres. Los `intereses` ya están dentro de esa suma.
  - `sin_medio`, `sin_medio_monto` y `sin_cuotas`: lo que avisa `/tarjeta`, en la factura de cada compra. Cuántos gastos y cosas del plan no tienen medio de pago, cuánto suman (eso no está en el total) y cuántas compras sin confirmar cuotas se contaron como 1. Sin mes, `/tarjeta` junta lo de todas, desde tu primer día.
- **`v_fechas_clave`:** id, fecha, tipo (ingreso, pago_tarjeta), descripcion, esperado, real (NULL mientras no pase), hecho (1 o 0).
- **`v_cuentas`**, una fila por cuenta aprobada: usuario_id, nombre, codigo (SHA-256 del código vigente, en hexadecimal), codigo_vence (`YYYY-MM-DD HH:MM:SS`, en UTC). Los dos últimos van en NULL si no hay código o si ya venció.
  - El SHA-256 es el de los 8 números como texto, con sus ceros a la izquierda, y va en minúsculas. El de `00000042` empieza por `9eb28d78`.
  - Dura siempre 10 minutos exactos: se pidió 10 minutos antes de `codigo_vence`.
  - El dashboard recuerda cuáles códigos ya se usaron, cada uno con su `codigo_vence`, porque el mismo número puede volver a salir otro día.
  - A quien rechazas sale de la vista. El dashboard debe mirarla en cada visita, y no solo al entrar.

## Probar Gemini sin tocar el bot

Las fases 1 y 2 cambian las instrucciones de Gemini. Antes de unir esos pull requests, en la Pi:

```bash
cd ~ && rm -rf ~/prueba_ia
git clone -b RAMA https://github.com/USUARIO/bot-finanzas.git ~/prueba_ia
ln -s ~/bot_finanzas/.env ~/prueba_ia/.env
cd ~/prueba_ia && ~/bot_finanzas/venv/bin/python probar_ia.py
cd ~ && rm -rf ~/prueba_ia
```

Usa las librerías y la clave del bot, pero no toca su carpeta ni su base. El `.env` va enlazado y no copiado, para que la clave no quede en dos partes. Tarda unos dos minutos y debe terminar en «Todo bien». Se puede repetir: empieza por borrar la prueba anterior. Cada pull request trae los comandos con su rama ya puesta.

## No entra en esta etapa

El resumen de los domingos y las gráficas.
