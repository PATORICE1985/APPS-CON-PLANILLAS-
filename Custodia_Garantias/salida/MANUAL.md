# Manual — Control de Custodia de Garantías (versión 6.5)

> **La idea en una línea:** cada boleta está en **un solo lugar**: `EN CUSTODIA` (cajas fuertes) · `PARA DEVOLUCIÓN` (fuera de custodia, en archivadores ordenados por RUT del deudor, esperando al cliente) · `HISTORIAL BAJAS` (ya salió: retirada, cobrada, etc.).
> Todo se opera con botones desde **INICIO**. Las hojas están protegidas (clave `tesoreria`) y no tienen fórmulas: todo lo hacen las macros.
> Para explicarlo a quienes lo usan: `FLUJO_UNA_HOJA.pdf` (una sola página, para tener a mano en el puesto) y, con más detalle, `FLUJO_SIMPLE_PARA_EL_EQUIPO.pdf`.

## 1. Las hojas (12), en el orden de las pestañas

| Hoja | Para qué sirve | Quién la escribe |
|---|---|---|
| **INICIO** | Portada: 7 tarjetas con las cifras, línea de cuadratura y dos zonas separadas: **DÍA A DÍA** y **ARQUEO Y CIERRE DE MES** (ver §1a) | La planilla (no tiene celdas de escritura) |
| **REGISTRAR** *(amarilla)* | Anotar un correo de Garantías (ingreso, devolución, cobro, prórroga, reingreso, otros) | Tú |
| **ENTREGAR** *(amarilla)* | Entregar al cliente lo que está PARA DEVOLUCIÓN y sacar el comprobante | Tú |
| **PARA DEVOLUCIÓN** | Las boletas ya fuera de custodia, ordenadas por RUT, con N° de devolución, tipo y fecha del correo | La planilla |
| **CUSTODIA** | Lo que hay en las cajas fuertes (con fecha y período de ingreso) | La planilla |
| **MOVIMIENTOS** *(azul)* | Bitácora de lo registrado (solo lectura) | La planilla |
| **INFORMES** | Cifras para informar (ver §4) | La planilla |
| **POR ARQUEAR · INCIDENCIAS · BAJAS · GLOBAL** | Cruce mensual con la base de Contabilidad. En **INCIDENCIAS** además se prepara el informe a Garantías (ver §3a) | La planilla (tú marcas RESULTADO / ACCIÓN; en INCIDENCIAS escribes G4 y, si quieres, la Solicitud y la Respuesta) |
| **HISTORIAL BAJAS** | Todo lo que salió de custodia: motivo, fecha, quién retiró y observación | La planilla |

**Colores:** amarillo = lo escribes tú (en REGISTRAR y ENTREGAR) · azul o blanco = lo llena la planilla · verde = OK · rojo = error o revisar · ámbar = pendiente.

## 1a. INICIO de un vistazo (v6.1)

| Zona | Qué hay | Para qué |
|---|---|---|
| **Cabecera** | Título y, a la derecha, el **período de la GLOBAL** cargada (y su corte) | Saber con qué mes se está trabajando |
| **7 tarjetas** | BASE GLOBAL · EN CUSTODIA · **PARA DEVOLUCIÓN** (boletas, monto y RUT) · **SALIDAS REGISTRADAS** (cobros y devoluciones ya retiradas que la GLOBAL aún informa) · POR ARQUEAR · INCIDENCIAS VIGENTES · ALERTAS DE BAJA | Ver la cuenta completa: **BASE GLOBAL = EN CUSTODIA + PARA DEVOLUCIÓN + SALIDAS REGISTRADAS + POR ARQUEAR + INCIDENCIAS** (la línea de abajo lo comprueba y dice **CUADRA**) |
| **SIGUIENTE PASO** | Una frase que se actualiza sola | Qué hacer ahora |
| **DÍA A DÍA** *(azul)* | Botones grandes **REGISTRAR · ENTREGAR · BITÁCORA**, el estado de la bitácora y los botones de **consulta** (PARA DEVOLUCIÓN, CUSTODIA, HISTORIAL BAJAS, INCIDENCIAS, GLOBAL, INFORMES, BUSCAR FOLIO) | Lo que se hace todos los días |
| **ARQUEO Y CIERRE DE MES** *(verde azulado)* | Los 5 pasos, cada uno con su botón, su explicación y su estado **LISTO · PENDIENTE · EN ESPERA** | Lo que se hace una vez al mes, cuando llega la GLOBAL |

> Las tarjetas se actualizan solas después de cada acción (cargar GLOBAL, registrar un correo, entregar, consolidar, dar de baja, cerrar el mes).

## 2. Día a día

### 2.1 Llegó un correo de Garantías → REGISTRAR
1. En **INICIO**, botón **REGISTRAR (llegó un correo)**.
2. Elige el **Tipo**, anota el **N° del documento** y la **fecha del correo** (una sola vez, vienen en el asunto).
3. Escribe o pega los **folios** (columna A, desde la fila 10). Al lado aparecen emisor, deudor, RUT, monto y dónde está hoy la boleta.
4. **REVISAR** (no guarda nada): cada fila dice **qué pasará** y su **Resultado**: OK · AVISO (se registra, revisa el aviso) · ERROR (con el motivo).
5. **REGISTRAR LOS OK:** pide confirmar, guarda un respaldo (si hay salidas; el primero del día, ver «Respaldos») y registra las correctas de una vez; **lo que sale de CUSTODIA se mueve en el acto** y las tarjetas de INICIO se actualizan. Las con error **quedan en la hoja con su motivo** para corregirlas. Si todas se registran, la hoja queda limpia.

| Tipo | Cuándo | Qué pasa **apenas lo registras** |
|---|---|---|
| **INCORPORACIÓN** | Llega una boleta (correo «INC N° …») | Queda anotado; **entra a CUSTODIA al CERRAR MES** (con los datos de la GLOBAL) |
| **DEVOLUCIÓN** | Garantías informa una devolución (con su N°) | **Sale de CUSTODIA y pasa a PARA DEVOLUCIÓN** (archivador por RUT) con su N° de devolución |
| **COBRO** | Garantías pide la boleta para cobro («enviada a cobro, punto») | **Sale de CUSTODIA → HISTORIAL BAJAS** (motivo COBRO). Si no se cobra y vuelve: REINGRESO |
| **PRÓRROGA** | «Incorporación prórroga»: devolver X, incorpora Y | Folio = el **nuevo** (col. A), «Reemplaza a» = el **antiguo** (col. B). El antiguo **sale ahora y queda PARA DEVOLUCIÓN** («Reemplazada por el folio Y»); el nuevo **entra a CUSTODIA al CERRAR MES** |
| **REINGRESO** | Vuelve una boleta que se había sacado | Vuelve a CUSTODIA (desde PARA DEVOLUCIÓN en el acto; desde el historial al CERRAR MES) |
| **OTROS** | Cualquier otra solicitud puntual | **Sale de CUSTODIA → HISTORIAL BAJAS** (motivo OTRO). **La Observación es obligatoria** |

> **Regla de oro:** una boleta sale de custodia **solo cuando llega el correo de Garantías** (devolución o cobro) y se registra aquí. La GLOBAL de Contabilidad manda: lo que ella informa y la planilla no explica aparece en el cruce mensual.

### 2.2 Entregar las boletas al cliente → ENTREGAR
1. En **INICIO**, botón **ENTREGAR**. En la caja amarilla de búsqueda escribe el **RUT** del deudor (o un folio o el N° de devolución) y presiona **BUSCAR**.
2. Aparece **todo** lo que ese RUT tiene PARA DEVOLUCIÓN, **ya marcado «SÍ»** (se entrega junto). Cambia a **NO** lo que no se lleva.
3. Anota **quién retira** (nombre, RUT), **en calidad de** (titular · representante legal · apoderado · otro) y la fecha (propone «hoy»).
4. **REGISTRAR ENTREGA:** pide confirmar, pasa las marcadas a **HISTORIAL BAJAS** (motivo DEVOLUCIÓN, con quién retiró, en calidad de, fecha y N° de devolución) y ofrece **imprimir el comprobante** (Carta vertical, con espacio para firmas; si no hay impresora, guarda un PDF en Documentos).
5. **REIMPRIMIR COMPROBANTE** repite el de la última entrega. **VER TODAS (PARA DEVOLUCIÓN)** lista todo lo que espera retiro. También se puede buscar por **N° de devolución**.

### 2.3 Otras consultas
- **BUSCAR FOLIO** (en cualquier hoja): dice en qué hoja está el folio y su estado.
- **MOVIMIENTOS → ANULAR FILA:** borra una fila **abierta** de la bitácora (por ejemplo una INCORPORACIÓN aún no cerrada). Las salidas ya aplicadas (devolución, cobro, otros) quedan marcadas «aplicado al registrar» y **no se anulan**: si te equivocaste, registra un **REINGRESO** del folio (desde PARA DEVOLUCIÓN vuelve a CUSTODIA en el acto). **RESUMEN DEL MES:** la cuenta del mes.
- **PARA DEVOLUCIÓN:** se mantiene ordenada por RUT del deudor (y por N° de devolución) para ubicar el archivador.

## 3. Fin de mes — zona «ARQUEO Y CIERRE DE MES» de INICIO (en orden)

1. **CARGAR GLOBAL DEL MES:** elige el Excel de Contabilidad e indica el período. La GLOBAL nunca se modifica. Se cruza por folio contra CUSTODIA, PARA DEVOLUCIÓN y la bitácora; en **POR ARQUEAR** y **BAJAS** queda solo lo que ninguna explica.
2. **ARQUEAR:** en POR ARQUEAR presiona **IMPRIMIR LISTA** y llévala a las cajas: sale **ordenada por folio** (como están las boletas) con Folio, **T**, Docto., Emisor, Deudor, F. término, Es, Alerta y espacio para anotar **E / NE** y la observación. Luego marca en la hoja la columna RESULTADO: ENCONTRADO / NO ENCONTRADO (la hoja también queda ordenada por folio).
   - **Las incidencias vigentes** (por ejemplo las 44 de octubre) **vuelven cada mes** a esta lista con la alerta «INCIDENCIA PREVIA»: se marcan igual que las demás. **ENCONTRADO** → entra a CUSTODIA y su incidencia queda RESUELTA. **NO ENCONTRADO** → **se actualiza la misma incidencia** (nuevo período revisado y tu observación se suma al detalle): **no se duplica**. Si la dejas sin marcar, sigue pendiente y su incidencia no se revisa este mes.
3. **CONSOLIDAR ARQUEO:** los ENCONTRADOS pasan a CUSTODIA; los NO ENCONTRADOS quedan en INCIDENCIAS.
4. **REVISAR BAJAS:** lo que está en CUSTODIA, Contabilidad ya no informa y no hay correo que lo explique: elige el motivo y **PROCESAR BAJAS**. Para revisarlas en papel, el botón **IMPRIMIR BAJAS** (a la derecha de BUSCAR FOLIO) saca una lista **ordenada por folio**, como la de arqueo: antecedente, espacio para anotar **E / NE** (encontrado en la caja o no) y el motivo (C Cobro · D Devolución · P Prórroga · CJ Canje · R Refoliado · O Otro). Lo que dice **REVISAR** sale resaltado. Respeta los filtros y no modifica la hoja.
5. **CERRAR MES:** entran a CUSTODIA las incorporaciones, reingresos desde historial y las prórrogas nuevas ya firmes; las incidencias que llegaron quedan RESUELTAS; las filas aplicadas se archivan en la bitácora y **se guarda la foto mensual de las cifras** (INFORMES).

**Respaldos:** antes de cargar la GLOBAL, consolidar, dar de baja o cerrar el mes se guarda **una copia cada vez** en la carpeta `Respaldos`, junto al archivo (si el libro está en la nube, en `Documentos\Respaldos CUSTODIA`). En el día a día —**registrar una salida o entregar**— se guarda **la primera copia del día** (desde que abres el libro) y esa misma sirve para los registros siguientes: copiar el libro entero (≈ 30 MB) tarda y, así, cada boleta se mueve en segundos. Si prefieres una copia en cada registro, se cambia `RESPALDO_CADA_REGISTRO` a `True` en el módulo `modCustodia`. Si el respaldo falla, **no se sigue**.

## 3a. Informar las incidencias a Garantías — hoja INCIDENCIAS (v6.5 · v6.5.1 · v6.5.2)
El informe es por **unidades (documentos en garantía, por folio)**: no suma ni muestra montos. En el informe se habla de «documentos en garantía» (hay varias tipologías T en la caja fuerte), no de «boletas». La BASE GLOBAL se atribuye a la **Sección Boleta de Garantía**.
Cada incidencia **vigente** se informa con su **fundamento** (solo hechos que el libro comprueba) y una **solicitud**. Se trabaja de izquierda a derecha con los 4 botones de la hoja:
1. **Escribe el correo de Garantías en la celda G4** (varios, separados por `;`). Si la dejas vacía, lo escribes en Outlook.
2. **ARMAR FUNDAMENTOS:** llena **Fundamento (V)** y **Solicitud (W)** de cada incidencia vigente. Lo que ya está escrito **no se pisa** (si preguntas «¿rearmar todo?», responde **No** para respetar lo que editaste; **Sí** después de CONSOLIDAR si cambió algún detalle). La Solicitud es una **propuesta**: puedes reescribirla fila por fila.
3. **REVISAR:** la columna **X** dice **LISTA** (verde) o **FALTA: …** (rojo) con el motivo. Una incidencia «SIN DETALLE INFORMADO» se informa como **«no ha ingresado a Tesorería»** (es el mismo caso) y queda LISTA sola; la columna R **no** se edita (la hoja está protegida). Ejemplos de FALTA: el Fundamento o la Solicitud están vacíos o tienen solo un «.» (presiona ARMAR FUNDAMENTOS); el folio ya apareció en CUSTODIA, PARA DEVOLUCIÓN o HISTORIAL BAJAS (probablemente corresponde cerrarla); la GLOBAL cargada ya no lo informa.
4. **PREPARAR CORREO A GARANTÍAS:** abre un **borrador en Outlook** con el informe (resumen · detalle por situación · respuesta) y un Excel adjunto con el fundamento de cada documento. **No envía nada:** lo revisas y lo envías tú. Incluye solo filas **visibles, VIGENTES, LISTAS y sin fecha de envío**; si filtras por un Emisor, sale solo ese. Si hay LISTAS de más de un arqueo, **pregunta de cuál es** (cada informe es de un solo arqueo: el asunto dice, por ejemplo, «arqueo de Octubre 2026»). Si Outlook no abre, deja el Excel guardado en *Documentos* y te dice la ruta.
5. **MARCAR COMO ENVIADA:** después de enviar, anota la fecha de hoy en **Enviada (Y)** de esas mismas filas (no vuelven a salir en el próximo informe; para reenviarlas, borra su fecha).
6. Cuando Garantías responda, anótalo en **Respuesta (Z)**. La incidencia se cierra sola cuando la boleta llega (ENCONTRADO o ingreso).
**Mientras se arquea el mes siguiente:** las incidencias de octubre siguen siendo del «arqueo de Octubre 2026» aunque ya esté cargada la GLOBAL de noviembre; las que se detecten en noviembre entran con período «Noviembre 2026» y salen en otro informe.

## 4. INFORMES (botón en INICIO)
Ocho bloques, con **ACTUALIZAR INFORMES** (recalcula con los datos de hoy) e **IMPRIMIR**:
1. **Situación hoy:** en custodia (boletas y monto), PARA DEVOLUCIÓN (y cuántos RUT), por ingresar con CERRAR MES, incidencias, bajas por confirmar, por arquear, GLOBAL cargada.
2. En custodia **por producto** (1 Boleta de garantía · 2 Depósito a plazo · 3 Garantía daños a terceros/resp. civil · 4 Vale vista · 5 Certificado de fianza · 6 Depósito a la vista · 8 Pagaré · 9 Póliza de cumplimiento).
3. **Vencimientos** en custodia (vencidas · ≤30 · 31–60 · 61–90 · 91–180 · >180 días · sin fecha), contados desde el corte de la GLOBAL.
4. **Salidas por motivo:** este mes y total histórico (devolución, cobro, prórroga, canje, refoliado, otro).
5. Los 10 **emisores** con más boletas en custodia.
6. Los 10 **deudores** con más boletas en custodia.
7. **PARA DEVOLUCIÓN:** los 10 RUT con más boletas.
8. **Histórico mensual:** la foto de las cifras, que se guarda sola cada vez que presionas **CERRAR MES**.

Los listados de trabajo siguen en sus hojas: **PARA DEVOLUCIÓN**, **HISTORIAL BAJAS** (cobros y devueltas, filtrando por motivo) e **INCIDENCIAS**.

## 5. Carga inicial (ya viene hecha)
El libro parte de octubre 2026 y de la planilla de Garantías ya cruzada: **CUSTODIA 19.897 · PARA DEVOLUCIÓN 231 · HISTORIAL BAJAS 86** (28 enviadas a cobro, 58 devoluciones ya retiradas) · **incidencias 44**. Cuadra con la GLOBAL de octubre: 19.897 + 231 + 86 + 44 = 20.258. Cada fila de la carga inicial dice en Observación de qué planilla y fila de Garantías viene. Las 28 «enviadas a cobro» y 19 de ellas **sin fecha** quedan con «Sin fecha registrada» (no se inventó ninguna).

## 6. Si algo falla
Los mensajes de error indican el **paso** en que falló, el detalle y la ruta del respaldo. En Excel, envía el pantallazo. Las pruebas están en `PRUEBAS_V6.md`.

## 7. Actualizar solo las macros en un libro que ya está en uso (sin perder datos)
Úsalo cuando ya cargaste la GLOBAL del mes o hiciste marcas y quieres incorporar una versión nueva del código **sin** cambiar de archivo. Los datos están en las hojas; las macros viven aparte, en el módulo `modCustodia`.
1. Cierra Excel y **haz una copia del libro de trabajo** (queda como respaldo).
2. Abre el libro (*Habilitar edición* y *Habilitar contenido*) y presiona `Alt + F11`.
3. En el panel izquierdo (*Proyecto*), **clic derecho sobre `modCustodia` → Quitar modCustodia…** → cuando pregunte «¿Desea exportar modCustodia antes de quitarlo?» responde **No**.
4. Menú **Archivo → Importar archivo…** → elige `src\modCustodia.bas` (la versión nueva). Debe aparecer `modCustodia` otra vez en *Módulos*.
5. Menú **Depurar → Compilar VBAProject**: no debe mostrar ningún error (si lo muestra, mándame el pantallazo y vuelve a la copia).
6. Cierra el editor y **guarda** el libro como `.xlsm`. Los botones, las hojas, las marcas y la GLOBAL cargada quedan como estaban; los mensajes de las macros mostrarán la versión nueva en el título.
**Desde la v6.5:** además, la hoja INCIDENCIAS necesita sus columnas V:Z y 4 botones. No hace falta reemplazar el libro: después de importar el módulo presiona `Alt + F8` → elige `InstalarIncidenciasGarantias` → *Ejecutar* (también se instalan solas la primera vez que se corre cualquiera de las 4 macros). No toca ninguna incidencia.
**Desde la v6.5.6:** el instalador de INCIDENCIAS ya no usa formatos condicionales por macro (en Excel en español daban el error 5): la columna X se pinta directo y, si Excel no acepta algún detalle de presentación, lo avisa y sigue. Si ves un error, el mensaje dice el paso exacto; **no guardes el libro** y avísame.
**Desde la v6.5.5:** si tu libro es anterior a la v6.5, al abrirlo se instalan solas las columnas V:Z y los botones de INCIDENCIAS (antes guarda una copia de seguridad y después comprueba que las incidencias quedaron iguales; ya no hace falta `InstalarIncidenciasGarantias`). Para recibir las macros ya puestas en tu libro, sin importar nada a mano, existe `herramientas/sin_excel/actualizar_macros.py`.
**Desde la v6.5.4:** la hoja BAJAS tiene el botón **IMPRIMIR BAJAS**; no hay que hacer nada más: al importar el módulo, **guarda, cierra y vuelve a abrir el libro** y el botón aparece solo (si no aparece, avísame).
**Desde la v6.5.3:** el tipo de correo «INGRESO» pasó a llamarse **INCORPORACIÓN**. No hay que hacer nada más: al importar el módulo, **guarda, cierra y vuelve a abrir el libro**; al abrir, la lista de *Tipo* de REGISTRAR y la tarjeta «Incorporaciones por aplicar» de MOVIMIENTOS se actualizan solas (no toca ningún dato; los movimientos antiguos que dicen INGRESO se entienden igual).
Vale para libros v6.1 o posteriores. No reemplaces el archivo de trabajo por el `.xlsm` entregado si ya cargaste datos del mes: ese parte desde la carga de octubre.
