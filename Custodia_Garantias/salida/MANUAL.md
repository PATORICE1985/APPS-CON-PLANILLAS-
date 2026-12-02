# Manual — Control de Custodia de Garantías (versión 5.0)

> **La idea en una línea:** `CUSTODIA (foto del último arqueo) + movimientos del mes = GLOBAL de Contabilidad`.
> El día a día se registra en dos pantallas: **REGISTRAR** (llegó un correo de Garantías) y **ENTREGAR** (viene un cliente a retirar). **MOVIMIENTOS** es la bitácora (solo lectura). **CUSTODIA no se toca durante el mes**: se actualiza al hacer el arqueo y **CERRAR MES**.
> Todo se opera con los botones. Las hojas están protegidas (clave `tesoreria`). Para ver el proceso completo de un vistazo: `FLUJOGRAMA_PROCESO.pdf`.

## 1. Día a día

### REGISTRAR — llegó un correo de Garantías (botón «REGISTRAR» de INICIO)
1. **Tipo de correo** (lista), **N° del documento** de Garantías y **fecha del correo**: se anotan **una sola vez** arriba (vienen en el asunto del correo).
2. **Folios:** escribe o pega la columna FOLIO desde la fila 10 (columna A). Al lado aparecen emisor, deudor, RUT, monto y dónde está hoy la boleta.
3. **REVISAR** (no guarda nada): para cada folio dice **qué pasará** y el **Resultado**: **OK**, **AVISO** (se registra, pero revisa el aviso) o **ERROR** (con el motivo).
4. **REGISTRAR LOS OK:** pide confirmar y agrega a la bitácora, de una vez, las filas correctas. Las que tienen error **quedan en la hoja con su motivo** para corregirlas y volver a presionar. Si todas se registran, la hoja queda limpia para el próximo correo.

| Tipo | Cuándo | Qué pasa |
|---|---|---|
| **INGRESO** | Llega una boleta (correo «INC N° …») | Queda *Ingresado*; entra a CUSTODIA al cerrar el mes (sus datos vienen de la GLOBAL) |
| **DEVOLUCIÓN** | Garantías envía una devolución | *Pendiente de retiro*: **sigue en la caja** hasta que la retiren |
| **COBRO** | Garantías pide una boleta para cobro | Igual que la devolución |
| **PRÓRROGA** | «INCORPORACIÓN PRÓRROGA»: devolver X, incorpora Y | Folio = el **nuevo** (columna A), «Reemplaza a» = el **antiguo** (columna B, queda archivado adjunto) |
| **REINGRESO** | Vuelve una boleta que se había sacado | Anula la salida o la devuelve desde el historial |
| **OTRA SALIDA** | Cualquier otra salida | Motivo en Observación |

### ENTREGAR — viene un cliente a retirar (botón «ENTREGAR» de INICIO)
1. Escribe en la caja de búsqueda el **RUT de la empresa**, un **folio** o el **N° de documento** (de la devolución) y presiona Enter o **BUSCAR**. Aparecen sus boletas: primero las **pendientes de retiro, ya marcadas «SÍ»**; las demás, en gris, con el motivo («sin devolución registrada»).
2. Cambia a **NO** la que no se lleva. Anota **una sola vez** nombre y RUT de quien retira; la fecha propone «hoy».
3. **REGISTRAR ENTREGA:** pide confirmar y deja todas las marcadas como *Retiradas*. Solo se entregan las que ya tienen devolución (o cobro) registrado.
4. **VER TODAS LAS PENDIENTES:** lista todo lo que está esperando retiro (todas las empresas); marca «SÍ» las que salen.

### MOVIMIENTOS — la bitácora (solo lectura)
- Arriba, los **contadores del mes** (ingresos, pendientes de retiro, retiradas, prórrogas, reingresos, errores, y frente a la GLOBAL: OK / por revisar / esperados) y una línea de estado.
- **ANULAR FILA:** borra la fila **abierta** donde está el cursor (las cerradas no se tocan).
- **BUSCAR FOLIO:** busca el folio en todas las hojas (CUSTODIA, GLOBAL, bitácora, historial…).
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

Los mensajes de error indican el **paso** en que falló, el detalle y la ruta del respaldo para volver atrás. Si ocurre en Excel, envía el pantallazo del mensaje. Las pruebas están en `PRUEBAS_V5.md`. Para entender todo el proceso de un vistazo, mira `FLUJOGRAMA_PROCESO.pdf` (5 páginas): vista general, día a día, estados de una boleta, fin de mes paso a paso y mapa de hojas y botones.
