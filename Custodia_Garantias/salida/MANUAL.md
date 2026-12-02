# Manual — Control de Custodia de Garantías (versión 4.1)

> **La idea en una línea:** `CUSTODIA (foto del último arqueo) + movimientos del mes = GLOBAL de Contabilidad`.
> El día a día se anota en la hoja **MOVIMIENTOS** (formulario + bitácora). **CUSTODIA no se toca durante el mes**: se actualiza al hacer el arqueo y **CERRAR MES**.
> Todo se opera con los botones de la hoja **INICIO**. Las hojas están protegidas (clave `tesoreria`).

## 1. Día a día — hoja MOVIMIENTOS (botón «DÍA A DÍA · MOVIMIENTOS»)

Arriba está el **formulario** (lo que vas a ingresar) y abajo la **bitácora** (lo ya registrado, **solo lectura**: no se escribe a mano).

**Formulario, en tres pasos**
1. **¿Qué llegó?** Tipo, fecha del correo y N° de documento de Garantías.
2. **¿Cuál boleta?** El folio. Apenas lo escribes (o presionas **TRAER DATOS**) aparecen emisor, deudor, RUT, monto y si ya tiene un movimiento. Si el folio no existe, lo dice.
3. **¿Quién retira?** Fecha, nombre y RUT, solo si el documento ya sale de la caja.

Presiona **AGREGAR A LA BITÁCORA**: la planilla lo revisa y, si algo falta o no calza, **no agrega nada** y dice por qué. Si está bien, queda en la bitácora y el formulario **conserva Tipo, fecha y N°** para el siguiente folio del mismo correo.

| Tipo | Cuándo | Qué pasa |
|---|---|---|
| **INGRESO** | Llega una boleta (correo «INC N° …») | Queda *Ingresado*; entra a CUSTODIA al cerrar el mes |
| **DEVOLUCIÓN** | Garantías envía una devolución | *Pendiente de retiro*: **sigue en la caja** hasta que la retiran |
| **COBRO** | Garantías pide una boleta para cobro | Igual que la devolución |
| **PRÓRROGA** | «INCORPORACIÓN PRÓRROGA»: devolver X, incorpora Y | Folio = el **nuevo**, «Reemplaza a» = el **antiguo** (queda archivado adjunto) |
| **REINGRESO** | Vuelve una boleta que se había sacado | Anula la salida o la devuelve desde el historial |
| **OTRA SALIDA** | Cualquier otra salida | Motivo en Observación |

**Anotar el retiro de una devolución pendiente:** vuelve a escribir el folio con fecha, nombre y RUT de quien retira y agrega (la planilla anota el retiro en la fila que ya existía). Para varias boletas de una misma empresa usa **VENTANILLA**.

**Otros botones de la hoja**
- **VENTANILLA (entrega por RUT):** llega una empresa a buscar sus boletas → escribes su RUT y **BUSCAR**: aparecen sus boletas, primero las *pendientes de retiro*. Marcas «SÍ» en *Entregar* (o **MARCAR TODAS**), anotas **una sola vez** nombre, RUT y fecha de quien retira y **REGISTRAR ENTREGA**. Solo se entregan las que ya tienen devolución registrada.
- **PEGAR TABLA DEL CORREO:** copias la tabla del correo de Garantías (ingreso, devolución, prórroga o lista de folios), la pegas desde A9 y **PROCESAR LO PEGADO**: arma todas las filas (detecta el tipo por los títulos de columna). Lo que no se pudo agregar queda en esa hoja con el motivo. Si la tabla no trae el N° o la fecha, los anotas en D5 y F5; en una lista de folios sin títulos eliges el tipo en B5.
- **ANULAR FILA:** borra la fila **abierta** donde está el cursor (las cerradas no se tocan).
- **BUSCAR FOLIO:** desde esta hoja deja el folio en el formulario con sus datos; desde otra hoja busca en todas (CUSTODIA, bitácora, historial…).
- **RESUMEN DEL MES:** la cuenta (CUSTODIA + ingresos + reingresos − retiradas − adjuntos, frente a lo que Contabilidad debería informar).

**Frente a la GLOBAL** (columna de la bitácora): **OK** (Contabilidad ya lo refleja), **ESPERADO** (es posterior al corte), **REVISAR** (debería estar reflejado y no lo está).

## 2. Fin de mes — pasos de la hoja INICIO

1. **CARGAR GLOBAL DEL MES.** Elige el Excel de Contabilidad e indica el período. La GLOBAL nunca se modifica. Se cruza por folio contra CUSTODIA **y la bitácora**: en POR ARQUEAR y BAJAS queda solo lo que la bitácora **no** explica (las incidencias reales).
2. **ARQUEAR.** En POR ARQUEAR (botón IMPRIMIR LISTA para llevarla a las cajas) marca RESULTADO: ENCONTRADO / NO ENCONTRADO.
3. **CONSOLIDAR ARQUEO.** Los ENCONTRADOS pasan a CUSTODIA; los NO ENCONTRADOS quedan en INCIDENCIAS.
4. **REVISAR BAJAS.** Lo que está en CUSTODIA, Contabilidad ya no informa y la bitácora no explica: elige el motivo (COBRO, DEVOLUCIÓN, PRÓRROGA, CANJE, REFOLIADO u OTRO) y presiona PROCESAR BAJAS.
5. **CERRAR MES.** Aplica los movimientos de la bitácora que ya son firmes: los ingresos entran a CUSTODIA (con los datos de la GLOBAL), las retiradas y los antiguos de prórroga pasan a HISTORIAL BAJAS (con quién retiró y cuándo), los reingresos vuelven, y las **incidencias que ya llegaron quedan RESUELTAS**. Las filas aplicadas se archivan (quedan bloqueadas, con «Cerrado en»).
   - Queda **abierto para el mes siguiente**: lo *pendiente de retiro*, lo posterior al corte y lo que la GLOBAL aún no informa.

**Respaldos:** antes de cargar, consolidar, dar de baja o cerrar se guarda una copia en la carpeta `Respaldos`, junto al archivo (si el libro está en la nube, en `Documentos\Respaldos CUSTODIA`). Si el respaldo falla, **no se sigue**.

## 3. Vencimientos (sin avisos)

En CUSTODIA la columna **F.Término** se colorea sola: rojo vence en 30 días o menos · naranja 31 a 60 · amarillo 61 a 90 · gris ya vencida (informativo). Las boletas que entraron en los últimos 45 días se ven con la fila verde.

## 4. Si algo falla

Los mensajes de error indican el **paso** en que falló, el detalle y la ruta del respaldo para volver atrás. Si ocurre en Excel, envía el pantallazo del mensaje. Las pruebas están en `PRUEBAS_V4.md`. Para entender todo el proceso de un vistazo, mira `FLUJOGRAMA_PROCESO.pdf` (5 páginas): vista general, día a día, estados de una boleta, fin de mes paso a paso y mapa de hojas y botones.
