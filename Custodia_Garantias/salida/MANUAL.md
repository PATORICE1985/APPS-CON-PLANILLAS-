# Manual — Control de Custodia de Garantías (uso diario y mensual)

> Todo se opera con los **botones**. Las hojas están protegidas: escribe solo en las **columnas amarillas**.
> Antes de cargar, consolidar, registrar movimientos o dar de baja, el sistema guarda solo un respaldo en la carpeta `Respaldos`, junto a este archivo.
> **CUSTODIA es la base viva**: lo que entra aparece ahí y lo que sale se va de ahí, siempre con su justificación.

## A. Movimientos del día (ingresos y salidas) — hoja MOVIMIENTOS

Botón **INGRESOS Y SALIDAS** en la portada (o la pestaña MOVIMIENTOS). Es un **libro de registro**: una fila por movimiento.

| Qué pasó | Qué escribes | Resultado |
|---|---|---|
| **Llega una boleta nueva** | **Tipo** = INGRESO · **Folio** · justificación (**N° de oficio/solicitud** y/o **Observación**; opcional quién entrega) · datos de la boleta (columnas **K a Z**; obligatorios: Docto., Emisor, R.U.T., Deudor, F.Término, Moneda y montos) | Entra a **CUSTODIA** con la fecha de hoy (fila verde, al final de la hoja). |
| **Es un canje** (una boleta reemplaza a otra) | Igual que un ingreso, y en **Reemplaza al folio** el folio de la boleta que sale | La nueva entra; la antigua sale a **HISTORIAL BAJAS** con motivo **CANJE**; ambas quedan enlazadas. |
| **Sale una boleta** (cobro, devolución…) | **Tipo** = SALIDA · **Folio** · **Motivo** (COBRO, DEVOLUCIÓN, CANJE, REFOLIADO u OTRO) · justificación (con OTRO o CANJE, la Observación es obligatoria) | Sale de **CUSTODIA** al instante y queda en **HISTORIAL BAJAS** con fecha y motivo. |

Presiona **REGISTRAR MOVIMIENTOS** (arriba en la hoja). La macro actualiza CUSTODIA y te **lleva a ver las boletas** que entraron. La fecha vacía = hoy.

- Las filas registradas quedan **arriba como libro** (en gris, bloqueadas). Las que tienen **errores** quedan abajo con el detalle en la columna **Registro**; corrígelas y vuelve a presionar el botón.
- La columna **Estado frente a la GLOBAL** se llena sola cada vez que cargas la GLOBAL, según la **fecha** del movimiento y la fecha de corte de Contabilidad:

| Estado | Significa |
|---|---|
| **OK** | Contabilidad ya lo refleja (el ingreso viene en la GLOBAL / la salida ya no viene). |
| **ESPERADO** | El movimiento es **posterior al corte** de la GLOBAL: es normal que Contabilidad aún no lo refleje. |
| **REVISAR** (rojo) | El movimiento es **anterior al corte** y Contabilidad no lo refleja: hay que revisarlo con ellos. |

La portada muestra una línea resumen (verificados · por revisar · esperados). **Así el arqueo sale limpio:** lo ya registrado no aparece como pendiente ni como baja.

## B. Ciclo mensual

| Paso | Botón | Qué haces | Qué pasa |
|---|---|---|---|
| **1** | **1 · CARGAR GLOBAL DEL MES** | Elige el Excel de Contabilidad y revisa el período. | Se reemplaza la GLOBAL y se arman **POR ARQUEAR** y **BAJAS**. El resumen incluye el estado de tus movimientos. INICIO debe decir **CUADRA**. |
| **2** | **2 · ARQUEAR** | En **POR ARQUEAR** elige **ENCONTRADO** o **NO ENCONTRADO** (por partes si quieres). **IMPRIMIR LISTA** saca la lista para las cajas. | Nada se mueve todavía. |
| **3** | **3 · CONSOLIDAR ARQUEO** | Confirma los conteos. | ENCONTRADOS → CUSTODIA · NO ENCONTRADOS → INCIDENCIAS. |
| **4** | **4 · REVISAR BAJAS** → **PROCESAR BAJAS** | En **BAJAS** elige en **ACCIÓN** el motivo (COBRO, DEVOLUCIÓN, CANJE, REFOLIADO u OTRO). | Salen de CUSTODIA y quedan en **HISTORIAL BAJAS**. |

## C. Vencimientos (sin avisos)
En **CUSTODIA** la columna **F.Término** se colorea sola según la fecha de hoy: **rojo** vence en 30 días o menos · **naranja** entre 31 y 60 · **amarillo** entre 61 y 90 · **gris** ya vencida (solo informativo). Usa el filtro de la columna para ver o ordenar las que van venciendo.

## D. Imprimir la lista de arqueo
En **POR ARQUEAR**, **IMPRIMIR LISTA**: vista previa en **Carta horizontal** con Folio, Docto., Emisor, Deudor, vencimiento, monto, alerta y espacio para anotar **Resultado** y **Observación**; pie "Arqueado por / Fecha". Imprime solo las filas **visibles** (si filtras, imprimes solo esa parte) y que aún **no tienen RESULTADO**. Requiere una impresora instalada (puede ser PDF).

## Si algo falla

| Síntoma | Qué hacer |
|---|---|
| **Un botón no responde** | 1) Franja amarilla: **Habilitar contenido**. 2) Archivo descargado o por correo: cierra Excel, clic derecho en el archivo → **Propiedades** → **Desbloquear** y ábrelo de nuevo. 3) Si sigue igual, guárdalo en una carpeta de confianza. |
| Mensaje **Error · v2.2** | Anota el **"Paso en que falló"** y la versión, y avisa. Los datos se recuperan con el **respaldo** que indica el mensaje. |
| No pudo guardar el respaldo | No se hizo ningún cambio. Guarda el libro en una carpeta con permiso de escritura y repite. |
| No puedo escribir en una celda | Es normal: solo las columnas amarillas son editables (y las filas ya registradas del libro están bloqueadas). |
| Me equivoqué en un movimiento ya registrado | Registra el movimiento contrario (por ejemplo, una SALIDA si ingresaste por error). El respaldo permite volver atrás. |
| Tengo abierto el Excel de Contabilidad | No hay problema: se usa tal cual y **no** se cierra. |
