# Manual — Control de Custodia de Garantías (uso diario y mensual)

> Todo se opera con los **botones**. Las hojas están protegidas: escribe solo en las **columnas amarillas**.
> Antes de cargar, consolidar, ingresar o dar de baja, el sistema guarda solo un respaldo en la carpeta `Respaldos`, junto a este archivo.

## A. Ciclo mensual

| Paso | Botón | Qué haces | Qué pasa |
|---|---|---|---|
| **1** | **1 · CARGAR GLOBAL DEL MES** | Elige el Excel de Contabilidad y revisa el período que propone. | Se reemplaza la GLOBAL y se arman **POR ARQUEAR** y **BAJAS**. INICIO debe decir **CUADRA**. |
| **2** | **2 · ARQUEAR** | En **POR ARQUEAR** elige en **RESULTADO**: `ENCONTRADO` o `NO ENCONTRADO` (puedes hacerlo por partes). En esa hoja, **IMPRIMIR LISTA** saca la lista para buscar en las cajas. | Nada se mueve todavía. |
| **3** | **3 · CONSOLIDAR ARQUEO** | Confirma los conteos. | ENCONTRADOS → CUSTODIA · NO ENCONTRADOS → INCIDENCIAS. |
| **4** | **4 · REVISAR BAJAS** → **PROCESAR BAJAS** | En **BAJAS** elige en **ACCIÓN** el motivo: `COBRO`, `DEVOLUCIÓN`, `CANJE`, `REFOLIADO` u `OTRO` (con `OTRO` o `CANJE` escribe el detalle en Observación). | Salen de CUSTODIA y quedan en **HISTORIAL BAJAS**. |

## B. Movimientos del día (sin esperar la GLOBAL)

| Qué pasó | Dónde | Cómo |
|---|---|---|
| **Llega una boleta nueva** (con folio) | botón **INGRESOS** (portada) | Una boleta por fila (o pega filas desde un Excel con las columnas de Contabilidad). Obligatorios: Folio, Docto., Emisor, R.U.T., Deudor, F.Término, Moneda y montos. Presiona **REGISTRAR INGRESOS**. Entra a CUSTODIA con la fecha de hoy. |
| **Es un canje** (una boleta reemplaza a otra) | hoja **INGRESOS** | Anota en **Reemplaza al folio (canje)** el folio de la boleta que sale. La antigua pasa sola al historial con motivo **CANJE**, enlazada a la nueva. |
| **Sale una boleta** (cobro, devolución, etc.) | botón **SALIDAS** (portada) | Escribe el folio, elige el motivo (fecha vacía = hoy) y presiona **REGISTRAR SALIDAS**. Sale de CUSTODIA al instante y queda en HISTORIAL BAJAS. |

- Las filas con errores **no se pierden**: quedan en la hoja con el detalle en la columna **Resultado del registro**. Corrígelas y vuelve a presionar el botón.
- Cuando llega la GLOBAL, lo ingresado a mano se reconoce y **completa los datos que faltaban** ("INGRESO VERIFICADO"). Lo que salió y Contabilidad aún informa **no se busca en las cajas** y la cuadratura lo cuenta como "salida registrada".

## C. Aviso de boletas vencidas
Al abrir el libro, si hay boletas **vencidas** en CUSTODIA (F.Término anterior a hoy), aparece un **aviso (una vez al día)** y la portada muestra una línea con el estado (rojo = hay vencidas). Botón **VENCIDAS**: filtra CUSTODIA para verlas (quita el filtro de la columna F.Término para volver). También avisa las que **vencen en los próximos 30 días**.

## D. Imprimir la lista de arqueo
En **POR ARQUEAR** presiona **IMPRIMIR LISTA**: se abre la vista previa en **Carta horizontal** con Folio, Docto., Emisor, Deudor, vencimiento, monto, alerta y espacio para anotar **Resultado** y **Observación**; título, período y pie "Arqueado por / Fecha". Imprime solo las filas **visibles** (si filtras por emisor o alerta, imprimes solo esa parte) y solo las que aún **no tienen RESULTADO**. Desde la vista previa presiona *Imprimir*. Requiere una impresora instalada (puede ser PDF).

## Si algo falla

| Síntoma | Qué hacer |
|---|---|
| **Un botón no responde** | 1) Franja amarilla: **Habilitar contenido**. 2) Archivo descargado o recibido por correo: cierra Excel, clic derecho en el archivo → **Propiedades** → **Desbloquear** y ábrelo de nuevo. 3) Si sigue igual, guárdalo en una carpeta de confianza. |
| Mensaje **Error · v2.1** | Anota el **"Paso en que falló"** y la versión, y avisa. Los datos se recuperan con el **respaldo** que indica el mensaje. |
| No pudo guardar el respaldo | No se hizo ningún cambio. Guarda el libro en una carpeta con permiso de escritura (por ejemplo `Documentos`) y repite. |
| No puedo escribir en una celda | Es normal: solo las columnas amarillas son editables. |
| Me equivoqué antes de procesar | Corrige la celda y vuelve a presionar el botón. Después de procesar, el respaldo permite volver atrás. |
| Tengo abierto el Excel de Contabilidad | No hay problema: se usa tal cual y **no** se cierra. |
