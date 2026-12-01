# Manual — Control de Custodia de Garantías (uso mensual)

> Todo se opera con los **botones de la hoja INICIO**. Las hojas están protegidas: no escribas sobre ellas, salvo en las **columnas amarillas**.
> Antes de cargar, consolidar o dar de baja, el sistema guarda solo un respaldo en la carpeta `Respaldos`, junto a este archivo.

## Paso a paso

| Paso | Botón | Qué haces | Qué pasa |
|---|---|---|---|
| **1** | **1 · CARGAR GLOBAL DEL MES** | Elige el Excel que envía Contabilidad (`Vigentes_y_Sin_Certificar_…xlsx`). Revisa el período que propone (ej. *Noviembre 2026*) y corrígelo si no corresponde. | Se reemplaza la hoja GLOBAL, se arma **POR ARQUEAR** y **BAJAS** y aparece un resumen. INICIO debe decir **CUADRA**. |
| **2** | **2 · ARQUEAR** | En **POR ARQUEAR**, revisa cada documento en las cajas y elige en la columna amarilla **RESULTADO**: `ENCONTRADO` o `NO ENCONTRADO`. Puedes hacerlo por partes. | Nada se mueve todavía. Lo que no marques queda pendiente. |
| **3** | **3 · CONSOLIDAR ARQUEO** | Confirma el cuadro con los conteos. | ENCONTRADOS → CUSTODIA · NO ENCONTRADOS → INCIDENCIAS · el resto sigue en POR ARQUEAR. |
| **4** | **4 · REVISAR BAJAS** → **PROCESAR BAJAS** | En **BAJAS** (documentos en CUSTODIA que Contabilidad ya no informa), elige en **ACCIÓN** el motivo: `COBRO`, `DEVOLUCIÓN`, `REFOLIADO` u `OTRO` (con `OTRO` escribe además la *Observación*). Luego **PROCESAR BAJAS** y confirma. | Salen de CUSTODIA y quedan en **HISTORIAL BAJAS** con fecha, período y motivo. |

**Alertas que verás**
- **INCIDENCIA PREVIA (período: detalle)**: el documento no se encontró en un arqueo anterior.
- **POSIBLE REFOLIADO: en CUSTODIA con folio X**: el mismo N° de documento y RUT ya está en CUSTODIA con otro folio.
- En BAJAS: **REFOLIADO: en GLOBAL con folio X** y **VENCIDA** (F.Término igual o anterior a la fecha de corte de la GLOBAL).

**Buscar un folio**: botón **BUSCAR FOLIO** (en cualquier hoja). Dice en qué hojas está y te lleva a la fila.

## Si algo falla

| Síntoma | Qué hacer |
|---|---|
| **Un botón no responde** | 1) Arriba aparece una franja amarilla: presiona **Habilitar contenido**. 2) Si el archivo se descargó o vino por correo, Windows lo bloquea: cierra Excel, clic derecho sobre el archivo → **Propiedades** → marca **Desbloquear** → Aceptar, y ábrelo de nuevo. 3) Si sigue igual, guarda el archivo en una carpeta de confianza (Archivo → Opciones → Centro de confianza). |
| Aparece un mensaje de **Error · v2.0** | Anota el **“Paso en que falló”** y la versión, y avisa. Los datos se pueden recuperar: el mensaje indica el **respaldo** (carpeta `Respaldos`). |
| Dice que no pudo guardar el respaldo | No se hizo ningún cambio. Guarda el libro en una carpeta con permiso de escritura (por ejemplo `Documentos`) y repite. |
| No puedo escribir en una celda | Es normal: solo las columnas amarillas son editables (RESULTADO / Observación, ACCIÓN / Observación). |
| Elegí mal en RESULTADO o ACCIÓN | Antes de consolidar o procesar bajas, borra la celda y elige de nuevo. Después, el respaldo permite volver atrás. |
| Tengo abierto el Excel de Contabilidad | No hay problema: se usa tal cual y **no** se cierra. |
