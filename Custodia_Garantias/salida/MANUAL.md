# Manual — Control de Custodia de Garantías (versión 3.0)

> **La idea en una línea:** `CUSTODIA (foto del último arqueo) + movimientos del mes = GLOBAL de Contabilidad`.
> El día a día se anota en la hoja **MOVIMIENTOS** (bitácora). **CUSTODIA no se toca durante el mes**: se actualiza al hacer el arqueo y **CERRAR MES**.
> Todo se opera con los botones de la hoja **INICIO**. Las hojas están protegidas (clave `tesoreria`).

## 1. Día a día — hoja MOVIMIENTOS (botón «DÍA A DÍA · MOVIMIENTOS»)

Cada correo de Garantías se anota con **una fila por folio**.

| Tipo | Cuándo | Qué completas | Qué pasa |
|---|---|---|---|
| **INGRESO** | Llega una boleta a custodia (correo «INC N° …») | Fecha, N° de documento, Folio | Queda *Ingresado*. Entra a CUSTODIA al cerrar el mes |
| **DEVOLUCIÓN** | Garantías envía una devolución (planilla + PDF) | Fecha, N°, Folio (y, si quieres, el **RUT del correo**) | *Pendiente de retiro*: **sigue en la caja** hasta que la retiran |
| **COBRO** | Garantías pide una boleta para cobro | Fecha, Folio | Igual que la devolución |
| **PRÓRROGA** | Correo «INCORPORACIÓN PRÓRROGA»: devolver X, incorpora Y | Fecha, N°, Folio = el **nuevo**, «Reemplaza a» = el **antiguo** | El nuevo entra vigente; el antiguo queda **archivado adjunto** al nuevo (va al historial con motivo PRÓRROGA) |
| **REINGRESO** | Vuelve una boleta que se había sacado (p. ej. no se cobró) | Fecha, Folio | Anula la salida y el folio sigue/vuelve a custodia |
| **OTRA SALIDA** | Cualquier otra salida | Fecha, Folio y el motivo en Observación | Como la devolución |

**Cuando el documento sale de la caja** (DEVOLUCIÓN, COBRO u OTRA SALIDA): en la misma fila anota **fecha de retiro, nombre y RUT de quien retira**. Con los tres datos queda *Retirada*. Sin ellos queda *Pendiente de retiro*; con solo algunos, la planilla avisa qué falta.

**Atajos:** escribe la primera fila completa; en las filas siguientes del mismo correo basta el **folio** (puedes pegar la columna de folios): Fecha, Tipo y N° se repiten solos. Presiona **REVISAR Y REGISTRAR** cuando termines.

**Qué revisa la planilla** (columna *Aviso*, en palabras simples): que no ingreses un folio que ya está, que no saques uno que no está ni lo saques dos veces, que existan Tipo, fecha y N°, que el RUT del correo coincida con el del folio, que el RUT de quien retira sea válido y que las fechas no estén en el futuro. Una fila con error **no afecta nada**: corrígela (o bórrala con Supr sobre A:J) y vuelve a revisar.

**Apenas escribes el folio**, la columna *Documento* muestra al instante emisor · deudor · RUT · monto (desde CUSTODIA; si no está ahí, desde la GLOBAL o el historial, o avisa que no existe), para ver que es la boleta correcta. **Al presionar REVISAR Y REGISTRAR** se completan *Estado*, *Aviso* y *Frente a la GLOBAL*: **OK** (Contabilidad ya lo refleja), **ESPERADO** (es posterior al corte de la GLOBAL), **REVISAR** (debería estar reflejado y no lo está).

**Botones de la hoja:** REVISAR Y REGISTRAR · BUSCAR FOLIO (mira en CUSTODIA, bitácora, historial y demás hojas) · **RESUMEN DEL MES** (la cuenta: CUSTODIA + ingresos + reingresos − retiradas − adjuntos, y lo que Contabilidad debería informar frente a lo que informa).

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

Los mensajes de error indican el **paso** en que falló, el detalle y la ruta del respaldo para volver atrás. Si ocurre en Excel, envía el pantallazo del mensaje. Las pruebas de la versión 3.0 están en `PRUEBAS_V3.md`.
