# CAMBIOS — respecto de la planilla original y del borrador `modCustodia.bas` v1.2

> `PRUEBAS.md` (pruebas en Excel real) aún no existe: `probar.ps1` corresponde a la v2.0 y no cubre los flujos nuevos.

## 0. Versión 2.1 (lo último que se agregó)

| Novedad | Qué hace | Decisiones tomadas (cámbialas si no sirven) |
|---|---|---|
| **IMPRIMIR LISTA** (botón en POR ARQUEAR, macro `ImprimirPorArquear`) | Hoja temporal "_IMPRESION" con formato de impresión (Carta horizontal, 1 página de ancho, títulos repetidos, encabezado con período/corte/pendientes, pie "Arqueado por / Fecha / Página X de Y"). No toca POR ARQUEAR. | Solo filas **visibles** (respeta filtros) y **sin RESULTADO**. Pide confirmar sobre 1.000 filas. Folio sale como primera columna. |
| **Hojas INGRESOS y SALIDAS** (botones en INICIO; macros `RegistrarIngresos`, `RegistrarSalidas`) | Ingreso y salida de boletas el mismo día, con validación fila por fila y detalle del error junto a cada fila. | Ingreso: obligatorios Folio, Docto., Emisor, R.U.T., Deudor, F.Término, Moneda y montos; el resto opcional (se completa con la GLOBAL). "Período ingreso" = mes de la fecha real + "(ingreso manual)". Salida: sale al instante (opción A). |
| **Motivo CANJE** | Nuevo motivo de baja (BAJAS, SALIDAS, HISTORIAL). Un ingreso con "Reemplaza al folio" saca la boleta antigua con motivo CANJE y deja ambas enlazadas. | OTRO y CANJE exigen detalle en Observación. |
| **Salidas registradas** | Un folio que ya salió (HISTORIAL BAJAS) y que Contabilidad aún informa: no aparece en POR ARQUEAR y la cuadratura lo suma como "(+ N salidas registradas)". | — |
| **Ingresos manuales** | En BAJAS llevan la alerta "INGRESO MANUAL reciente: aún no viene en GLOBAL". Cuando llega la GLOBAL se completan sus campos vacíos y la Observación pasa a "INGRESO VERIFICADO". | Solo se llenan campos vacíos; no se pisan los datos escritos a mano. |
| **Aviso de vencidas** | Al abrir el libro: línea de estado en INICIO (B11, se actualiza tras cada proceso) y aviso una vez al día; botón **VENCIDAS** filtra CUSTODIA. | Vencida = **F.Término anterior a hoy** (distinto de la alerta VENCIDA de BAJAS, que usa la fecha de corte). Por vencer = próximos **30 días**. |

Estructura: hojas **INGRESOS** y **SALIDAS** (al final del libro, mismo diseño y protección `tesoreria`), 4 estilos nuevos (celdas editables), 10 botones nuevos (33 en total), fila 11 de INICIO, nombres ocultos `FechaCorteGlobal` y `UltimoAvisoVencidas`. CUSTODIA, GLOBAL e INCIDENCIAS no se tocaron (idénticas byte a byte).

> **Estado:** armado y verificado **sin Excel** (estructura, código idéntico al .bas, lectura con `olevba` y LibreOffice, 33 botones). **No probado en Excel real**: el módulo (~1.000 líneas nuevas) nunca se ha compilado ni ejecutado.

## A. Decisiones aprobadas

| # | Decisión | Qué se implementó |
|---|---|---|
| 1 | Motivo de baja | Lista de ACCIÓN en BAJAS: `COBRO / DEVOLUCIÓN / REFOLIADO / OTRO` (elegir un motivo = dar de baja). `OTRO` exige Observación. HISTORIAL BAJAS: nueva columna **Motivo** (V); **Observación** pasa a W. Formato condicional de BAJAS!U: cualquier motivo se resalta. Textos de BAJAS A2 e INICIO H19 actualizados. |
| 2 | Refoliados | Solo alerta (sin `ACTUALIZAR FOLIO`). Flujo: ENCONTRADO el folio nuevo + baja del antiguo con motivo `REFOLIADO`. Si un mismo Docto+RUT tiene varios folios, la alerta lista hasta 3. |
| 3 | VENCIDA | Se compara con la **fecha de corte de la GLOBAL** (no la del día), con criterio **F.Término ≤ corte** (constante `VENCIDA_INCLUYE_CORTE` para cambiarlo a `<`). La fecha de corte se guarda en el nombre oculto `FechaCorteGlobal`; el estado inicial es 31-10-2026. Con noviembre: 286 vencidas (con `<` serían 138). |
| 4 | Clave | Se mantiene `tesoreria` (constante `CLAVE` en `modCustodia`). |
| 5 | Entorno | Opción A: construcción y pruebas en una sesión local con Excel (ver `LEEME_SESION_LOCAL.md`). |

## B. Estructura de la planilla (solo lo necesario; hojas, columnas A:Q, datos y botones se respetan)

- **HISTORIAL BAJAS** (vacía): columna V = *Motivo*, W = *Observación*.
- **BAJAS**: lista y formato condicional de ACCIÓN (U6:U100000).
- **INICIO**: textos H19 y B25 (versión 2.0).
- Libro: nombre oculto `FechaCorteGlobal` y objeto `ThisWorkbook` con `Workbook_Open`.
- Sin cambios: CUSTODIA (20.214), INCIDENCIAS (44), GLOBAL (20.258), indicadores de octubre, colores, anchos, validación de POR ARQUEAR.

## C. Correcciones al borrador v1.2 (y por qué)

| Hallazgo en v1.2 | Corrección en v2.0 |
|---|---|
| Glosas que empiezan con `=` (2 en noviembre: folios 820063 y 822043) se habrían escrito como fórmula; también al reescribir CUSTODIA. | `TextoSeguro`: antepone apóstrofo a textos que Excel convertiría (`= + - @ # %`, números, fechas, TRUE/FALSE). Se usa `Value2` (sin conversiones de fecha/moneda). |
| Respaldo silencioso: si la ruta era OneDrive/SharePoint o fallaba, seguía sin avisar; la copia se tomaba con las hojas desprotegidas. | El respaldo se hace **antes** de desproteger; se verifica que el archivo exista; si falla, **no se hace ningún cambio**. Si el libro está en la nube usa `Documentos\Respaldos CUSTODIA`. También se respalda antes de **cargar** la GLOBAL. |
| ConsolidarArqueo / ProcesarBajas no informaban paso ni versión; BuscarFolio sin manejador de errores. | Manejo de errores en todas las macros: paso en que falló, número y detalle, versión (`VERSION_MACRO`), y ruta del respaldo; se restablece Excel y se reprotegen las hojas. |
| BuscarFolio desprotegía las 6 hojas, borraba filtros y solo mostraba la primera coincidencia; "647.420" dependía de la configuración regional. | Búsqueda de solo lectura (sin desproteger ni quitar filtros), normaliza lo escrito, informa coincidencias y descubre filas ocultas por filtro. |
| Montos con `Format("#,##0")` dependían de la configuración regional del PC. | `FmtMiles` (separador "." siempre). |
| `Auto_Open` con `On Error Resume Next`. | `Workbook_Open` → `modCustodia.AlAbrir`. |
| Marcas pendientes de folios que ya no vienen en la nueva GLOBAL se perdían sin aviso. | Se avisa con el conteo y se pide confirmar antes de reemplazar. |
| Una fila de totales con un número en la columna Folio se habría cargado como documento. | Se exige Docto o RUT; se informa cuántas filas se ignoraron. El folio queda siempre numérico. |
| Alerta de refoliado mostraba solo el primer folio (38 Docto+RUT tienen varios folios en CUSTODIA). | Lista hasta 3 folios. |
| Texto de cuadratura: "+ 0 incidencias" junto a "44 vigentes" confundía. | Se agrega "(44 vigentes ya están en POR ARQUEAR)" cuando corresponde. |
| Si el archivo de Contabilidad ya estaba abierto, la macro lo cerraba sin guardar. | Si ya estaba abierto, se usa tal cual y **no** se cierra. Si se elige este mismo libro, se avisa. |
| Escrituras sin validar en ProcesarBajas. | Antes de escribir se verifica que los marcados coincidan con los que salen de CUSTODIA; tras bajas se regeneran las alertas de POR ARQUEAR. |

**Sin cambios de lógica:** cruce por folio normalizado, estructura A:Q, lectura de columnas por nombre de encabezado, escritura en tramos de 2.000 filas, `Scripting.Dictionary`, conservación de marcas por folio, indicadores y cuadratura (CUSTODIA → POR ARQUEAR → INCIDENCIA vigente).

## D. Herramientas nuevas (`herramientas\`)

`construir.ps1` (construye el .xlsm por COM, verifica los 23 botones) · `probar.ps1` (pruebas en Excel real → `PRUEBAS.md`) · `modPruebas.bas` (arnés; **no** va en el libro final) · `lint_vba.py` (verificación estática) · `oraculo_noviembre.py` y `auditar_planilla.py` (referencia independiente de Excel).
