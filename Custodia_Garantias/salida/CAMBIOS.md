# CAMBIOS — respecto de la planilla original y del borrador `modCustodia.bas` v1.2

> El protocolo de pruebas vigente es `PRUEBAS_V6.md`. Los anteriores (`PRUEBAS_V5.md`, `PRUEBAS_V4.md`) y `probar.ps1`/`modPruebas.bas` (v2.0) corresponden a versiones previas y no cubren los flujos de la v6.0/6.1.

## 0. Versión 6.5.6 (corrige el error (5) al instalar las columnas de INCIDENCIAS en Excel en español)

Origen: al abrir el libro v6.5.5, Excel mostró «No se pudo preparar la hoja INCIDENCIAS para Garantías · Paso en que falló: dando formato a V:Z · (5) Argumento o llamada a procedimiento no válida». La causa probable es de **idioma**: el instalador creaba, por macro, un formato condicional con una fórmula en inglés (`LEFT($X6,5)="FALTA"`) y Excel en español no la acepta. Es el mismo problema que ya se había corregido en IMPRIMIR LISTA (v4.0.1); se repitió porque ese instalador nunca se había ejecutado en un Excel real. (No se pudo reproducir aquí sin Excel: la causa es la más probable, no está confirmada; por eso el instalador ahora no depende de ella.)

| Qué | Cómo queda |
|---|---|
| Colores de la columna X | **Ninguna macro crea formatos condicionales con fórmula.** REVISAR y ARMAR FUNDAMENTOS pintan la columna X con **formato directo** (LISTA verde, FALTA rojo). Los libros armados con la v6.5 siguen trayendo además su formato condicional dentro del archivo. |
| Orden del instalador | Primero lo **esencial** (encabezados V5:Z5, destinatario G4, 4 botones) y recién después la **presentación** (formato de filas, filtro, texto de ayuda). Si Excel no acepta un detalle de presentación, se anota un aviso (con su error) y se sigue: ya no detiene la instalación. |
| «¿Ya está instalado?» | Antes bastaba con ver los encabezados V5 y Z5: si una instalación a medias se guardaba, los botones nunca se creaban. Ahora exige **encabezados Y los 4 botones**; lo que falte se completa solo (no duplica lo que ya existe). |
| Si algo falla | El mensaje indica el **paso exacto** (por ejemplo «creando el botón REVISAR») y pide **no guardar** el libro. La copia de seguridad previa queda en `Respaldos`. |
| Datos | Sin cambios: las incidencias (columnas A:U) no se tocan; `actualizar_macros.py` solo reemplaza `xl/vbaProject.bin`. |

- Verificación: `verificar_xlsm.py` agrega 4 comprobaciones (sin formatos condicionales por macro, «instalado» exige botones, orden esencial → presentación, pintado directo de X); lint 0 observaciones; oráculo 29 pruebas OK. **Pendiente: probar en Excel real** (PRUEBAS_V6 A05).

## 0. Versión 6.5.5 (las columnas y botones de INCIDENCIAS se instalan solos en libros anteriores; sin perder datos)

Origen: el libro de trabajo de noviembre seguía con las macros **v6.4.1**: la hoja INCIDENCIAS no tenía las columnas V:Z ni los botones para informar a Garantías (ARMAR FUNDAMENTOS · REVISAR · PREPARAR CORREO · MARCAR COMO ENVIADA), aunque las 44 incidencias estaban completas. La función existía desde la v6.5, pero en un libro anterior solo se instalaba ejecutando a mano `InstalarIncidenciasGarantias` (Alt + F8), un paso fácil de pasar por alto. **No se había perdido ningún dato.**

| Qué | Cómo queda |
|---|---|
| `InstalarIncidenciasAlAbrir` (desde `AlAbrir`) | Al abrir un libro que aún no tiene las columnas V:Z, las instala **una sola vez**: columnas V:Z, casilla del destinatario (G4) y los 4 botones. Si ya las tiene, no hace nada. |
| Copia de seguridad | **Antes** de tocar la hoja guarda una copia del libro entero (carpeta `Respaldos`). Si no puede guardarla, **no cambia nada** y avisa. |
| Comprobación | Después compara, **celda por celda**, las incidencias (columnas A:U) de antes y de después y lo informa: «las N incidencias quedaron exactamente iguales». Si encontrara una diferencia, avisa en rojo con la ruta de la copia. |
| `actualizar_macros.py` (herramientas/sin_excel) | Pone las macros nuevas en una **copia del libro en uso** sin Excel y sin tocar nada más: reemplaza solo `xl/vbaProject.bin`; las demás partes quedan byte a byte iguales (lo comprueba al terminar). Es el equivalente a MANUAL §7, pero ya hecho. |

- Verificación: `verificar_xlsm.py` agrega 1 comprobación (instalador con copia previa y comparación); lint 0 observaciones. **Pendiente: probar en Excel real** (PRUEBAS_V6 A05).

## 0. Versión 6.5.4 (botón IMPRIMIR BAJAS en la hoja BAJAS)

Origen: al revisar las 99 bajas de noviembre «una por una», Tesorería necesita una lista para imprimir, parecida a la de POR ARQUEAR, donde anotar a mano lo que se encuentra en la caja y lo que se decide.

| Qué | Cómo queda |
|---|---|
| Botón **IMPRIMIR BAJAS** (hoja BAJAS, a la derecha de BUSCAR FOLIO) | Vista previa de una lista **Carta horizontal, ordenada por folio**, sin montos, con el mismo formato de la lista de arqueo. Imprime las filas **visibles** (respeta los filtros). Sin impresora, guarda un PDF en Documentos. |
| Columnas | Folio · T · Docto. · Emisor · Deudor garantía · F. término · **Antecedente en planillas de Garantías** · **En caja E / NE** (a mano) · **Acción C·D·P·CJ·R·O** (si ya elegiste el motivo en la hoja, sale escrito; si no, queda para marcar a mano) · Observación (a mano). |
| «Antecedente» | Sale de la columna **Observación** de BAJAS; si está vacía, la **Alerta** del documento. Lo que dice **REVISAR** sale resaltado (amarillo). |
| Encabezado y pie | «LISTA DE REVISIÓN · BAJAS», período, corte, cantidad y «Orden: por folio»; pie con «Revisado por / Fecha», leyenda de motivos y página x de y. |
| Libros anteriores | Al importar el módulo y volver a abrir el libro, `AsegurarBotonImprimirBajas` (desde `AlAbrir`) agrega el botón solo, sin tocar datos; si ya está, no hace nada. |

- **No modifica BAJAS:** solo lee; trabaja en una hoja temporal que elimina al terminar. PROCESAR BAJAS **no cambió** (sigue mandando todas las bajas con motivo a HISTORIAL BAJAS; la Observación se copia al historial).
- **Precarga del antecedente (herramienta aparte, `herramientas/bajas/prellenar_bajas.py`):** escribe en la columna Observación de BAJAS un texto por folio (JSON folio → texto) sin tocar ACCIÓN, otras hojas ni los macros; respeta las observaciones que ya existan. La prueba usa un libro sintético (`prueba_prellenar_bajas.py`). El JSON y los libros con datos reales no se versionan.
- Verificación: `verificar_xlsm.py` agrega 5 comprobaciones (macro, solo lectura, instalador, 4 botones sin superponerse en BAJAS, 43 botones en total); lint 0 observaciones; `prueba_oraculo.py` 29/29. **Pendiente: probar en Excel real** (PRUEBAS_V6 A04).

## 0. Versión 6.5.3 (en la bitácora, el tipo «INGRESO» se llama «INCORPORACIÓN»)

Origen: observación de Tesorería: el correo de Garantías habla de **incorporación** («INC N° …»), así que al anotar el correo del día el tipo debe decir **INCORPORACIÓN** y no «ingreso».

| Dónde | Antes | Ahora |
|---|---|---|
| REGISTRAR → *Tipo de correo* (lista desplegable) | INGRESO · DEVOLUCIÓN · COBRO · PRÓRROGA · REINGRESO · OTROS | **INCORPORACIÓN** · DEVOLUCIÓN · COBRO · PRÓRROGA · REINGRESO · OTROS |
| MOVIMIENTOS (bitácora): columna *Tipo* y estado de la fila | «Ingreso» · «Ingresado» | «Incorporación» · «Incorporado» |
| MOVIMIENTOS: tarjeta de la fila 5 | «Ingresos por aplicar» | «Incorporaciones por aplicar» |
| Mensajes de las macros (REVISAR, REGISTRAR, CERRAR MES, avisos de error, ayuda del tipo) | «ingreso(s)» | «incorporación(es)» |

- **Libros anteriores:** al importar el módulo (MANUAL §7) y volver a abrir el libro, la macro `AsegurarTipoIncorporacion` (corre sola desde `AlAbrir`, se puede repetir sin riesgo) cambia la lista de *Tipo* de REGISTRAR y el título de la tarjeta de MOVIMIENTOS. No toca ningún dato.
- **Compatibilidad:** internamente el tipo sigue llamándose INGRESO (`TipoCanon` entiende **INCORPORACIÓN** e **INGRESO**), de modo que las filas antiguas de la bitácora se siguen entendiendo y no cambia ninguna lógica.
- **No cambia (a propósito):** el prefijo «INGRESO N° …» que se escribe en la *Observación* de CUSTODIA y el color verde de esas filas (dependen de ese texto), los títulos de INFORMES («Ingresos del mes», «Por ingresar con CERRAR MES»), la expresión «ingreso a Tesorería» (es el hecho físico, no el tipo de correo) y el tipo REINGRESO. Si se quieren cambiar también, es un cambio aparte.
- Verificación: `verificar_xlsm.py` agrega 4 comprobaciones (clave interna, `AsegurarTipoIncorporacion` llamada desde `AlAbrir`, mensaje de ayuda ≤ 255 caracteres y textos sin «ingreso» para el tipo); lint 0 observaciones; `prueba_oraculo.py` 29/29.

## 0. Versión 6.5.2 (en el informe a Garantías, «boletas» pasa a «documentos en garantía»)

Origen: observación de Tesorería: como en la caja fuerte hay **varias tipologías (T)** de documentos, en el informe es mejor hablar de **«documentos en garantía»** y así se unifica lo que hay en la caja fuerte. Cambio de **redacción solamente** (no cambia la lógica, los datos, las hojas ni las columnas):

| Dónde | Antes | Ahora |
|---|---|---|
| Asunto del correo | «… arqueo de octubre de 2026 · 44 boletas» | «… arqueo de octubre de 2026 · 44 documentos en garantía» |
| Introducción | «informamos las boletas con incidencia detectadas… En total son 44 boletas.» | «informamos los documentos en garantía con incidencia detectada… En total son 44 documentos en garantía.» (con 1: «En total es 1 documento en garantía») |
| Resumen | columna «Boletas» | columna «Documentos» |
| Títulos de sección | «2.1 … · 40 boletas» | «2.1 … · 40 documentos en garantía» |
| Verificación / Fundamento | «esta boleta no fue ubicada… la mantiene vigente… como boleta vigente» | «este documento no fue ubicado… lo mantiene vigente… como documento en garantía vigente» (singular/plural con concordancia en masculino) |
| Solicitudes | «esta boleta… el estado de la boleta… la clasificación de la boleta» | «este documento… el estado del documento… la clasificación del documento» |
| Mensajes de la macro | «Boletas en el informe» · lista de arqueos «(40 boletas)» | «Documentos en garantía en el informe» · «(40 documentos en garantía)» |

**No cambia:** el nombre propio «**Sección Boleta de Garantía**», los textos de incidencia ya registrados en el arqueo (se citan tal como están) ni el resto del libro (CUSTODIA, INICIO, etc.). Verificación: `verificar_xlsm.py` con 1 comprobación nueva · analizador del módulo en 0 observaciones · `prueba_oraculo.py` (29 pruebas, con la nueva redacción).

## 0. Versión 6.5.1 (informe a Garantías por unidades, sin montos, más sobrio; la «SIN DETALLE» ya no queda en rojo)

Origen: observaciones al probar el correo en Excel. Se mantiene el formato (Resumen · Detalle por situación · Respuesta), que gustó, con estos cambios:

| Qué cambia | Cómo queda |
|---|---|
| **Sin montos** | El arqueo es de **unidades de boleta por folio**: el informe **no suma ni muestra montos** (ni en el asunto, ni en el resumen, ni en los títulos, ni en las tablas, ni en el Excel adjunto). Solo cuenta boletas: «Informe de incidencias del arqueo de octubre de 2026 · 44 boletas» |
| **«Contabilidad» → «Sección Boleta de Garantía»** | En el informe, el fundamento y las solicitudes, la BASE GLOBAL se atribuye a la **Sección Boleta de Garantía** (Tesorería también es Contabilidad: «viene de conta» solo porque está arriba). Las demás hojas y mensajes del libro no se tocaron |
| **La boleta «SIN DETALLE INFORMADO»** | Es **el mismo caso que «no ha ingresado a Tesorería»** (así lo definió Tesorería): se informa en esa sección, con su fundamento y solicitud automáticos, sin citar un texto de incidencia que no existe («Incidencia registrada desde octubre de 2026»). **Ya no queda en rojo**, y se elimina el error del mensaje que mandaba a editar la columna R (protegida; la hoja sigue protegida). Con los datos reales: **44 LISTAS · 0 FALTA** |
| **Correo más sobrio** | Sin franja azul ni tablas oscuras: título simple con filete fino, saludo y una introducción en prosa («Junto con saludar, informamos…»), tablas con encabezado gris claro y bordes finos, «Verificación» y «Solicitud» como párrafos corridos (no viñetas), períodos en texto corrido («octubre de 2026»), singular/plural correcto y cierre «Agradeceremos responder por folio…» |
| **Sin «posible refoliado»** | Las 8 boletas que salían «con posible refoliado» eran **solo certificadas que aún no ingresan a Tesorería**: se tratan **igual que las demás «no ha ingresado»**. El informe ya no separa ni menciona el refoliado (ni en el resumen, ni en el fundamento, ni en la solicitud, ni en «Antecedentes»). Con los datos reales: **una sola sección «No ha ingresado a Tesorería» con 40 boletas** (antes 32 + 8). La alerta «POSIBLE REFOLIADO» de POR ARQUEAR **no se tocó** (es otra parte del libro). Además el cálculo ya no lee CUSTODIA completa, así que es más rápido |
| **«Antecedentes»** | La columna solo aparece en una sección si algún folio tiene algo que anotar (observaciones de arqueos o una solicitud específica); si no, no se muestra una columna llena de guiones |
| **Texto vacío** | Un Fundamento o Solicitud con menos de **15 letras** (por ejemplo un solo «.») cuenta como **vacío**: X no dice LISTA y ARMAR FUNDAMENTOS lo rellena sin preguntar |

Con los datos reales (oráculo en Python, sin Excel): 44 vigentes → 44 LISTAS; secciones: no ha ingresado a Tesorería (40) · endosada para devolución (2) · hecha efectiva (1) · mal clasificada en la GLOBAL (1). Verificación: `verificar_xlsm.py` con 3 comprobaciones nuevas (125 en total, todo OK) · analizador del módulo en 0 observaciones · `prueba_oraculo.py` (29 pruebas sintéticas). **No se ejecutó en Excel ni en Outlook.** Para aplicarlo a un libro en uso: importar el módulo (`MANUAL.md` §7) y presionar ARMAR FUNDAMENTOS respondiendo **Sí** (rearmar todo) para que los textos tomen las palabras nuevas.

## 0a. Versión 6.5 (INCIDENCIAS: informe listo para enviar a Garantías, cada una argumentada)

Origen: pedido de dejar la pestaña **INCIDENCIAS** lista para **enviar por correo a Garantías e informar las incidencias, cada una bien argumentada**, con aspecto de **informe pero simple de leer**. Aclaración posterior: lo que se manda ahora es el informe del **arqueo de octubre** (las incidencias detectadas en octubre); **noviembre se está arqueando** y no debe mezclarse.

| Qué | Cómo queda |
|---|---|
| **Hoja INCIDENCIAS** | Nuevas columnas **V** Fundamento · **W** Solicitud a Garantías · **X** ¿Lista para enviar? (LISTA en verde / «FALTA: …» en rojo) · **Y** Enviada a Garantías (fecha) · **Z** Respuesta de Garantías. Arriba, en **G4**, el correo de Garantías (varios separados por `;`). Las columnas A:U no cambian: **CONSOLIDAR / CERRAR MES siguen actualizando las incidencias en su lugar** y V:Z se conservan |
| **4 botones** | **ARMAR FUNDAMENTOS** (escribe V y W solo donde están vacíos; con «Sí» rearma todo) · **REVISAR** (llena X: qué falta) · **PREPARAR CORREO A GARANTÍAS** (deja el **borrador** en Outlook; **no envía**) · **MARCAR COMO ENVIADA** (anota la fecha en Y) |
| **Fundamento (V)** | Solo con **hechos que el libro puede comprobar**: la GLOBAL informa el folio como vigente; no figura en CUSTODIA, PARA DEVOLUCIÓN ni HISTORIAL BAJAS; el texto registrado en el arqueo (desde la v6.5.1 ya no habla de refoliado). **No inventa** motivos: solo hechos comprobables (la «SIN DETALLE» se trata como «no ha ingresado a Tesorería» desde la v6.5.1) |
| **Solicitud (W)** | Propuesta según el tipo de incidencia (no ingresó · endosada · hecha efectiva · mal clasificada). **Es una propuesta: se puede editar a mano** y no se pisa al volver a armar (salvo que respondas «Sí» a rearmar todo) |
| **El correo** | Con forma de **informe** (v6.5.1: sobrio y sin montos): título → saludo e introducción → **1. Resumen** (tabla: situación · boletas · qué se solicita) → **2. Detalle por situación** (verificación · solicitud · tabla folio/T/docto./emisor/deudor/F. término/antecedentes) → **3. Respuesta** y firma. Adjunta un Excel con el fundamento completo de **cada** boleta |
| **Qué incluye cada informe** | Filas **VIGENTES**, **LISTA**, **visibles** (si filtras por Emisor, sale solo eso), **sin fecha de envío** y **de un solo arqueo** (columna S «Período detectado»). Si hay LISTAS de más de un arqueo, **pregunta de cuál** (por defecto el más antiguo: **octubre**) y deja las otras fuera. El asunto y el título dicen el arqueo de las incidencias, **no** el mes cargado hoy: «Informe de incidencias del arqueo de octubre de 2026 · 44 boletas». La GLOBAL cargada (noviembre) se cita solo como verificación «al emitir este informe» |
| **Sin Outlook** | Si Outlook no abre (p. ej. «nuevo Outlook» o restricción de TI), **guarda el Excel** en Documentos y avisa la ruta para adjuntarlo a mano |
| **Libro en uso (noviembre)** | Importando solo el módulo (`MANUAL.md` §7) las macros **instalan solas** las columnas y botones la primera vez, o con la macro `InstalarIncidenciasGarantias` (Alt+F8). **No se toca ninguna incidencia ni dato** |

**El .xlsm de referencia viene con INCIDENCIAS ya armada** (Fundamento, Solicitud y «LISTA» de las 44 vigentes, calculados con la GLOBAL de octubre que ese libro trae cargada) mediante `herramientas/incidencias_garantias/prellenar_incidencias.py`: se puede probar PREPARAR CORREO sin pasos previos (solo falta escribir el correo en G4). Es el mismo cálculo de ARMAR FUNDAMENTOS + REVISAR.

**Con los datos reales (oráculo en Python, sin Excel):** 44 incidencias vigentes → en la v6.5 original, 43 LISTAS y 1 con FALTA (la «SIN DETALLE»); **desde la v6.5.1 son 44 LISTAS**, porque la «SIN DETALLE» y las 8 «con posible refoliado» se tratan como «no ha ingresado». Secciones del informe: no ha ingresado a Tesorería · endosada para devolución (2) · hecha efectiva (1) · mal clasificada en la GLOBAL (1).

**Verificación (sin Excel):** `verificar_xlsm.py` con 8 comprobaciones nuevas (120 en total, todo OK); analizador del módulo en 0 observaciones; `herramientas/incidencias_garantias/prueba_oraculo.py` (11 pruebas con datos sintéticos: orden de períodos, clases, textos, elección del arqueo). **No se ejecutó en Excel ni en Outlook:** ver `PRUEBAS_V6.md`, A03.

Cambios técnicos: `modCustodia.bas` 6.5 (bloque «INCIDENCIAS PARA GARANTÍAS», `AplicarFiltro` cubre A:Z en INCIDENCIAS); `armar_xlsm.py` agrega V:Z, fila 4, formato condicional de X y 4 botones; nuevo `herramientas/incidencias_garantias/` (oráculo y pruebas; los datos reales no se versionan).

## 0b. Versión 6.4 / 6.4.1 (arqueo de noviembre: lista por folio y más limpia)

Origen: los chicos buscan las boletas en las cajas **ordenadas por folio** y la lista impresa traía datos que sobran. Pedido: la base que se imprime para el arqueo debe estar **siempre ordenada por folio** y sin Glosa, Ref., Moneda ni Monto en pesos, «cuadrada para imprimir».

| Qué | Cómo queda |
|---|---|
| **Orden** | **IMPRIMIR LISTA** sale **siempre por folio, de menor a mayor**, sin importar el orden ni el filtro que tenga la hoja en ese momento. Los folios no numéricos (si algún día hubiera) van al final |
| **Columnas** | 10: **Folio · T · Docto. · Emisor · Deudor garantía · F. término · Es · Alerta · Resultado (E / NE) · Observación**. La **T** (tipo de documento, tal como viene en el GLOBAL) se imprime justo después del Folio: se agregó en la **v6.4.1** porque se usa en el arqueo y no venía en la lista. Ya no lleva **Monto en pesos** (Glosa, Ref. y Moneda nunca se imprimían en este botón). Anchos recalculados: la tabla ocupa todo el ancho de la Carta horizontal, con espacio para anotar a mano. El encabezado dice «Orden: por folio» |
| **Hoja POR ARQUEAR** | También queda **ordenada por folio** cada vez que se regenera (CARGAR GLOBAL, CONSOLIDAR ARQUEO, PROCESAR BAJAS): lo que anotan en la lista impresa se digita en el mismo orden |
| **Lo que NO cambia** | Las columnas A:Q de POR ARQUEAR siguen completas: CONSOLIDAR copia Glosa, Ref., Moneda y Monto en pesos a CUSTODIA, y las cifras de INICIO e INFORMES las usan. Solo cambia lo que **se imprime** |

**Incidencias vigentes en el arqueo (aclaración, sin cambio de lógica):** cada mes las incidencias vigentes que la GLOBAL vuelve a informar regresan a POR ARQUEAR con la alerta **«INCIDENCIA PREVIA (…)»**. Al **CONSOLIDAR**: **ENCONTRADO** → la boleta entra a CUSTODIA y su incidencia queda **RESUELTA**; **NO ENCONTRADO** → **se actualiza la misma incidencia** (Último período revisado = el mes del arqueo, sigue VIGENTE y la observación se suma al detalle): **no se crea otra fila**; **sin marcar** → sigue en POR ARQUEAR y su incidencia queda como estaba. Solo se crea una incidencia nueva si el folio no estaba antes en INCIDENCIAS. Con la GLOBAL de noviembre y la carga inicial, **las 44 incidencias vuelven a aparecer** (44 de 44) junto a 509 folios nuevos: 553 por arquear.

**Verificación (sin Excel):** `verificar_xlsm.py` con 5 comprobaciones nuevas (112 en total, todo OK) y analizador del módulo en 0 observaciones; la maqueta `maqueta_impresion.py` reproduce el orden de la macro (Shell sort) con las 553 filas reales de noviembre —de 20.762 a 824.709— y genera la hoja (28 páginas Carta horizontal). **Pendiente:** probarlo en Excel real (`PRUEBAS_V6.md`, A02).

**Cómo aplicarlo en un libro que ya está en uso** (por ejemplo el de noviembre, con la GLOBAL cargada y marcas hechas) **sin perder nada:** ver `MANUAL.md` §7. No reemplaces tu archivo de trabajo por el `.xlsm` nuevo: ese parte de la carga de octubre.

**Prototipo de app para el arqueo (aparte del Excel):** `app_arqueo/ARQUEO_APP.html` (ver `app_arqueo/LEEME.md`). Un solo archivo que corre en Chrome/Edge sin internet: lee el libro de control y la BASE GLOBAL, arma POR ARQUEAR con las mismas reglas del macro, imprime la lista por folio (con la T), permite marcar ENCONTRADO / NO ENCONTRADO con el teclado, muestra qué pasará al consolidar (incidencias que se resuelven, se actualizan o son nuevas) y exporta los resultados. **No escribe en el Excel**, que sigue siendo el registro oficial. Probada con los archivos reales de noviembre en un navegador sin pantalla (553 por arquear, 44 incidencias, marcas, consolidación, exportación e impresión de 548 filas); **falta probarla en el computador de la oficina**.

## 0a. Versión 6.3 (velocidad: sacar una boleta en segundos y apertura medida)

Origen: en Excel real el libro «se demora en extremo en abrir» y **sacar un documento en garantía es extremo lento**. Se pidió el máximo de velocidad aunque se pierda algo de gráfica (sin que quede feo).

| Dónde se iba el tiempo al sacar una boleta (REGISTRAR / ENTREGAR) | Qué se cambió |
|---|---|
| **Respaldo en cada registro:** copiar el libro entero (≈ 30 MB de XML) a la carpeta `Respaldos` tarda decenas de segundos | REGISTRAR y ENTREGAR guardan **un respaldo por día de trabajo** (el primero; los siguientes del día lo reutilizan). CARGAR GLOBAL, CONSOLIDAR, BAJAS y CERRAR MES guardan el suyo cada vez. Se vuelve al respaldo por registro cambiando `RESPALDO_CADA_REGISTRO = True` |
| **Reescribir toda CUSTODIA para sacar una boleta:** se leían las ~20.000 filas, se copiaban celda por celda, se borraba la zona y se volvían a escribir 400.000 celdas | Si salen **hasta 150** boletas se **borran solo esas filas** (verificando antes que cada fila sea la del folio esperado, y comprobando el total después) y solo se leen los folios más las filas que salen. Si salen más, se usa la reescritura completa de antes |
| Pantalla repintándose mientras se revisa, se escribe y se protege/desprotege | **Pantalla quieta** durante REVISAR, REGISTRAR, ENTREGAR, las búsquedas y los eventos de REGISTRAR/ENTREGAR; se enciende siempre al terminar y antes de cada pregunta |
| No había forma de saber qué etapa era la lenta | El mensaje de REGISTRAR termina con **«Tiempo: X s»**; si pasa de 8 s muestra lo que tardó cada etapa. Al abrir, la barra de estado dice cuánto tardaron las macros de apertura |

**Sin cambios de lógica ni de resultados:** las reglas de movimiento, la bitácora, la cuadratura y los mensajes son los mismos; el módulo sigue pasando el analizador (0 observaciones) y `verificar_xlsm.py` (ahora con 4 comprobaciones nuevas de velocidad). **Lo que no se puede asegurar desde aquí:** cuántos segundos ganará exactamente en tu Excel (no hay Excel en este entorno); por eso se agregaron los tiempos. Ver `PRUEBAS_V6.md`, A01.

**Apertura:** lo que tarda en abrir es leer **≈ 700.000 celdas con datos reales** (CUSTODIA 358.000 y GLOBAL 344.000, ≈ 28 MB de XML; ya eran así en la planilla original): no hay relleno que quitar. Las palancas que quedan están **fuera del código**: guardar una vez desde Excel como **Libro binario de Excel (.xlsb)**, que conserva las macros y suele abrir bastante más rápido y pesar menos (probar primero en una copia); no abrirlo desde OneDrive/SharePoint con Autoguardado ni desde un correo (Vista protegida); y la opción estructural de no guardar la GLOBAL completa dentro del libro, que **requiere tu decisión**.

## 0b. Versión 6.2 (el libro abre sin «Registros reparados» y con menos trabajo al abrir)

Origen: al abrir la v6.1 en Excel real salía **«[Reparado]»** con el aviso *«Registros reparados: Celdas con validación de datos de /xl/worksheets/sheet8.xml»* y el libro se ponía **extremadamente lento** al lanzarlo.

| Qué pasaba | Qué se cambió |
|---|---|
| **Causa cierta del aviso:** en REGISTRAR (`sheet8.xml`) el mensaje de ayuda de la celda **B5 (Tipo de correo)** medía **273 caracteres**; Excel acepta **255** como máximo y, si se pasa, «repara» el libro **descartando las validaciones de esa hoja** (se perdían la lista de tipos y la validación de fecha) y vuelve a procesar todo el archivo, que ya es grande | Mensaje acortado a 221 caracteres (mismo contenido: qué hace cada tipo). `armar_xlsm.py` ahora **se detiene** si cualquier validación pasa los límites de Excel (aviso y error ≤ 255, títulos ≤ 32, lista ≤ 255) y `verificar_xlsm.py` revisa las **12 hojas** con la misma regla |
| **Trabajo de más al abrir y desplazarse en CUSTODIA:** los dos formatos condicionales por fecha (vencimientos y fila verde de ingresos recientes) cubrían **100.000 filas × 20 columnas** y usan `TODAY()`, que Excel reevalúa; la planilla original no traía formato condicional en esa hoja | Ambos formatos se acotan a la **fila 40.000** (hoy hay 19.897 boletas: más del doble de margen). Se ven igual. Si algún día la custodia superara 39.995 boletas, se amplía `CF_FILA_FIN` en `armar_xlsm.py` |
| La macro de apertura (`AlAbrir`) protege las 12 hojas con la pantalla encendida | `ScreenUpdating = False` mientras protege y vuelve a encenderse al final (sin cambios de lógica) |

**Qué no se puede asegurar desde aquí:** la velocidad real de Excel no se puede medir sin Excel. Lo cierto es la causa del aviso de reparación. Lo demás son descargas de trabajo razonables. Hay un peso de base que **no cambió respecto de la planilla original**: las hojas **CUSTODIA** (≈ 20.000 filas) y **GLOBAL** (≈ 20.000 filas) son ≈ 28 MB de XML (≈ 700.000 celdas) y, abierto desde correo o descarga, Excel además lo revisa en *Vista protegida* (hay que pulsar *Habilitar edición*). Si después de esta versión sigue lento, la palanca que queda es estructural (por ejemplo, no guardar la GLOBAL completa dentro del libro) y **requiere tu decisión**.

## 0c. Versión 6.1 (portada INICIO rediseñada · REGISTRAR mueve la boleta en el acto)

Origen: revisión en Excel real de la v6.0 («funciona hasta ahora»): se pidió quitar «¿viene un cliente a retirar?» de INICIO, **cambiarle la cara** (se veía antigua), que las tarjetas **incluyan PARA DEVOLUCIÓN** (sin esa cifra la cuenta parecía descuadrada), **separar mejor lo del arqueo y lo del día a día** y que los **botones se lean**.

| Antes (v6.0) | Ahora (v6.1) |
|---|---|
| Portada con celdas de colores suaves y botones de formulario grises que cortaban el texto («BITÁCORA (ver lo regis…») | Portada nueva, plana y moderna (tipografía Segoe UI, paleta azul marino / azul / verde azulado): cabecera con el **período de la GLOBAL**, **7 tarjetas**, línea de cuadratura con sello **CUADRA** y **botones-forma grandes** con texto completo |
| Cifras: PERÍODO · BASE GLOBAL · EN CUSTODIA · POR ARQUEAR · INCIDENCIAS · BAJAS (no sumaban: faltaban 317) | Tarjetas **BASE GLOBAL · EN CUSTODIA · PARA DEVOLUCIÓN · SALIDAS REGISTRADAS · POR ARQUEAR · INCIDENCIAS VIGENTES · ALERTAS DE BAJA**: 19.897 + 231 + 86 + 0 + 44 = **20.258** (el período pasó a la cabecera) |
| Barra «¿VIENE UN CLIENTE A RETIRAR? Escribe su RUT» + botón BUSCAR en INICIO | **Eliminada.** Se entrega desde el botón **ENTREGAR** (ahí está la búsqueda por RUT, folio o N° de devolución). Se quitaron `InicioCambio`, `EntregarDesdeInicio` y el evento de la hoja |
| Día a día y fin de mes mezclados en la misma pantalla | **Dos zonas con banda de color**: **DÍA A DÍA** (azul: REGISTRAR · ENTREGAR · BITÁCORA, estado de la bitácora y 7 consultas) y **ARQUEO Y CIERRE DE MES** (verde azulado: los 5 pasos, cada uno con botón, explicación y estado LISTO · PENDIENTE · EN ESPERA) |
| 16 botones de formulario en INICIO | **15 botones-forma** (rectángulos redondeados con macro asignada). Las demás hojas conservan sus botones de formulario |
| *Corrección de un hueco de la v6.0:* **REGISTRAR LOS OK** dejaba las salidas anotadas en la bitácora, pero la boleta **solo se movía al CERRAR MES** (aunque el manual decía «en el acto») | `RegistrarLote` ahora **guarda un respaldo y aplica la salida al instante** (`AplicarInmediatas`: DEVOLUCIÓN y prórroga antigua → PARA DEVOLUCIÓN; COBRO y OTROS → HISTORIAL BAJAS; REINGRESO desde PARA DEVOLUCIÓN → CUSTODIA) y actualiza todas las tarjetas |
| INFORMES contaba «RUT distintos» por RUT + nombre escrito (99; algunos RUT con dos grafías) | Se agrupa **por RUT** (un archivador por RUT): **93 RUT** en INFORMES y en la tarjeta |

Cambios técnicos: nuevo `herramientas/sin_excel/inicio_diseno.py` (única fuente de la portada: estilos, hoja, formas y direcciones de celda); `armar_xlsm.py` arma INICIO desde cero y retira su VML y sus 9 `ctrlProp`; `verificar_xlsm.py` comprueba que las constantes `K_*` del VBA coincidan con las celdas de la portada y que las 5 tarjetas sumen la GLOBAL; `modCustodia.bas` 6.1 (tarjetas PARA DEVOLUCIÓN y SALIDAS, colores nuevos, `RegistrarLote` con respaldo y aplicación inmediata). **Pendiente de prueba en Excel:** que las formas ejecuten su macro (ver `PRUEBAS_V6.md`, A0); si alguna no lo hiciera, se cambia a control de formulario.

## 0d. Versión 6.0 (una planilla simple y cuadrada: CUSTODIA · PARA DEVOLUCIÓN · HISTORIAL)

Origen: el pedido de dejar la estructura **lo más simple posible** para revisar, devolver, entregar las boletas y emitir informes, con todo cuadrado y botones coherentes; más la información de Garantías (correos, N° de devolución, archivadores por RUT) y el folio 802265, endosado para devolución.

| Antes (v5.0) | Ahora (v6.0) |
|---|---|
| Devolución/cobro quedaban «pendientes» en la bitácora y la boleta seguía en CUSTODIA hasta CERRAR MES | **Cada boleta está en un solo lugar.** Devolución, cobro, otros y prórroga (la antigua) **mueven la boleta al registrar**; solo los ingresos y la prórroga nueva esperan a CERRAR MES (los trae la GLOBAL) |
| No existía el concepto de «lista para entregar» | Hoja **PARA DEVOLUCIÓN**: fuera de custodia, **ordenada por RUT del deudor** (archivadores), con N° de devolución, tipo y fecha del correo. Es el único nombre para esas boletas |
| ENTREGAR pedía registrar y luego entregar boleta por boleta | **Escribes el RUT** (en INICIO o en ENTREGAR): sale **todo lo PARA DEVOLUCIÓN de ese RUT ya marcado «SÍ»**, se entrega junto, con **comprobante** para firmar y «en calidad de» (titular / representante legal / apoderado / otro). También por folio o N° de devolución |
| Tipos: INGRESO · DEVOLUCIÓN · COBRO · PRÓRROGA · REINGRESO · OTRA SALIDA | Tipos: INGRESO · DEVOLUCIÓN · COBRO · PRÓRROGA · REINGRESO · **OTROS** (Observación obligatoria). Cobro y otros son **solicitudes puntuales** |
| Sin informes | Hoja **INFORMES** (8 bloques: situación, por producto, vencimientos, salidas por motivo, emisores, deudores, RUT PARA DEVOLUCIÓN, histórico mensual) con ACTUALIZAR e IMPRIMIR; foto mensual al CERRAR MES |
| HISTORIAL BAJAS sin N° de devolución ni «en calidad de» | HISTORIAL BAJAS: motivo, fecha, período, quién retiró, en calidad de y N° de devolución |
| 44 botones, INICIO con muchos caminos | **54 botones**, cada hoja con ← INICIO y solo los botones de su tarea; INICIO con la caja «¿viene un cliente? RUT» arriba, día a día (REGISTRAR · ENTREGAR · BITÁCORA), consultas (PARA DEVOLUCIÓN · INFORMES · CUSTODIA…) y los 5 pasos de fin de mes |

**Carga inicial** (hecha una vez, con la planilla de Garantías ya cruzada; cada fila dice su fuente): CUSTODIA 20.214 → **19.897** · **PARA DEVOLUCIÓN 231** (230 + el folio 802265, N° 2416, endosado) · **HISTORIAL BAJAS +86** (28 enviadas a cobro, motivo COBRO; 58 devoluciones ya retiradas, motivo DEVOLUCIÓN) · 16 boletas que Garantías da por devueltas pero la GLOBAL aún informa **se quedan en CUSTODIA** (la GLOBAL manda) · 2 por verificar, también en CUSTODIA. Cuadra con la GLOBAL de octubre: 19.897 + 231 + 86 + 44 incidencias = **20.258**; montos: 3.339.498.249.334 + 11.353.506.938 + 11.615.442.090 = 3.362.467.198.362. Cobros sin fecha en las planillas (19 de 28): «Sin fecha registrada», sin inventar datos.

Cambios técnicos: `modCustodia.bas` v6.0 (≈4.700 líneas): `AnalizarBitacora` + `AplicarInmediatas` (salidas al registrar), `InicioCambio` (RUT en INICIO), `EntregarDesdeInicio`, `RegistrarEntrega`/`ImprimirComprobante`/`ReimprimirComprobante`, `ActualizarInformes`/`GuardarHistorico`, `OrdenarPdev`. Hojas nuevas **PARA DEVOLUCIÓN** (Hoja11) e **INFORMES** (Hoja12); 12 hojas, 14 módulos; la carga inicial se hornea con `herramientas/sin_excel/carga_inicial.py` (no se versiona el JSON con datos de la planilla).

**Material para explicarlo al equipo:** `FLUJO_UNA_HOJA.pdf` (**una sola página A4**: dónde está cada boleta y qué la mueve, los tres momentos —llegó un correo, viene el cliente, llegó la GLOBAL— con sus decisiones SÍ/NO, lo que nunca se hace, semáforo de filas y qué hacer si uno se equivoca; se genera con `herramientas/flujo_simple/generar_una_hoja.py`) y `FLUJO_SIMPLE_PARA_EL_EQUIPO.pdf` (3 páginas A4: la idea de los tres lugares, el día a día en dos pantallas, fin de mes en cinco pasos; se regenera con `herramientas/flujo_simple/`). Los PDF `FLUJOGRAMA_PROCESO.pdf` (v5.0), `MAQUETA_flujo_diario_v5.pdf` y `ESTRUCTURA_FINAL_Y_FLUJO.pdf` (propuesta previa) corresponden a versiones anteriores: no los uses para capacitar.

> **Estado honesto:** armado y verificado **sin Excel**: análisis estático del VBA (0 observaciones), verificación estructural del archivo, conciliación **folio por folio** de la carga inicial (CUSTODIA + PARA DEVOLUCIÓN + HISTORIAL = CUSTODIA original; + incidencias = GLOBAL), apertura y vista previa en LibreOffice. Las macros **no se han ejecutado en Excel real**: prueba en una **copia** con `PRUEBAS_V6.md`. Lo registrado en una copia v5.x **no se traspasa** (cambió la estructura).

## 0e. Versión 5.0 (día a día rediseñado: REGISTRAR y ENTREGAR)

Origen: error de VENTANILLA (`Select` de Range) y el pedido de «un cambio radical» para ingresar y devolver de forma más simple (aprobado con la maqueta `MAQUETA_flujo_diario_v5.pdf`).

| Antes (v4.x) | Ahora (v5.0) |
|---|---|
| Formulario de 11 campos en MOVIMIENTOS, un folio por vez; PEGAR CORREO aparte; VENTANILLA por RUT | **REGISTRAR**: Tipo, N° y fecha **una vez** + los folios (escribir o pegar la columna FOLIO) · **ENTREGAR**: una caja (RUT, folio o N° de documento) |
| Cada AGREGAR releía toda la bitácora | **Un lote por vez**: se prueba todo contra la bitácora real *sin escribir nada*; recién entonces se agrega, de una vez |
| No veías qué pasaría hasta agregar | Columnas **Estado hoy · Qué pasará · Resultado** (OK / AVISO / ERROR) por folio; **REVISAR** no guarda nada |
| Si fallaba un folio, había que repetir | Se registran las correctas; las con error **quedan en la hoja con su motivo** |
| Ventanilla: BUSCAR por RUT, MARCAR TODAS, fecha a mano | Las pendientes vienen **marcadas «SÍ»**, la fecha propone «hoy», **VER TODAS LAS PENDIENTES** |
| MOVIMIENTOS = formulario + bitácora | MOVIMIENTOS = **solo bitácora** con contadores del mes (ingresos, pendientes, retiradas, prórrogas, reingresos, errores, GLOBAL OK/revisar/esperados) |
| `.Select` en las macros (error 1004 en VENTANILLA) | Eliminados: el cursor se mueve con `Foco`, que nunca falla |

Más: pestañas de color (amarillo = trabajo, azul = bitácora), INICIO con tres botones del día a día (REGISTRAR · ENTREGAR · BITÁCORA), flujograma actualizado, hojas **sin fórmulas** (solo macros y eventos).

Cambios técnicos: `modCustodia.bas` v5.0; `AnalizarBitacora` admite *filas de prueba* (`mExtra`/`mNE`) que suma al final sin escribirlas; `MOV_CAB=9`, `MOV_INI=10`; hojas REGISTRAR (Hoja8), ENTREGAR (Hoja9) y MOVIMIENTOS (Hoja10) con `Worksheet_Change` en las dos primeras; 44 botones.

> **Estado:** armado y verificado **sin Excel**. Las macros nuevas no se han ejecutado en Excel real: prueba con `PRUEBAS_V5.md`. Lo que ya habías anotado en una copia v4.x **no se traspasa** (la bitácora cambió de posición): vuelve a registrarlo.

## 0f. Versión 4.1 (impresión corregida y planilla más guiada) + flujograma

Origen: el pantallazo de error de IMPRIMIR LISTA («dando formato a la lista · (5) Invalid procedure call») y el pedido de un flujograma completo y de una planilla más intuitiva al llenar las hojas.

| Cambio | Qué hace |
|---|---|
| **IMPRIMIR LISTA corregida** | La causa era de **idioma**: Excel en español no acepta una fórmula en inglés dentro de un formato condicional creado por macro. Las bandas grises y las alertas ahora se pintan directo. Si no se puede abrir la vista previa (sin impresora), la lista se guarda en PDF en Documentos y se abre. |
| **Estado de cada paso en INICIO** | Bajo cada botón aparece LISTO / PENDIENTE / EN ESPERA con el dato que corresponde (cuántos por arquear, cuántos marcados, cuántas bajas, cuántos movimientos abiertos). |
| **SIGUIENTE PASO** | Una línea sobre la cuadratura dice qué hacer ahora (y «TODO AL DÍA» cuando el mes está cerrado). Se actualiza sola. |
| **Formulario que se adapta** | Al elegir el tipo se atenúan los campos que no aplican (retiro solo en salidas, «Reemplaza a» solo en prórroga, etc.) y aparece una pista de qué anotar. |
| **«QUÉ HACER AQUÍ» en las hojas** | POR ARQUEAR, BAJAS e INCIDENCIAS traen los pasos numerados y la leyenda de alertas; INICIO explica los colores. |
| **Flujograma** | `salida/FLUJOGRAMA_PROCESO.pdf` (5 páginas A3): vista general, día a día por tipo de correo, estados de una boleta, fin de mes paso a paso (con el origen de POR ARQUEAR y BAJAS) y mapa de hojas, botones y colores. Se regenera con `herramientas/flujograma/render.py`. |

> **Estado:** armado y verificado **sin Excel**; el error de impresión se corrigió por análisis del mensaje (no se pudo reproducir aquí).

## 0g. Versión 4.0 (formulario, ventanilla por RUT y pegado de correos)

Origen: las pruebas del usuario sobre la v3.0 («no me trae los datos», «que se diferencie lo que voy a ingresar», «por RUT pueden venir muchas boletas»). Lo aprobado sobre la maqueta: bitácora de solo lectura, ventanilla solo con devoluciones registradas y pegado de tablas incluido.

| Novedad | Qué hace | Decisión tomada |
|---|---|---|
| **Formulario arriba, bitácora abajo** (hoja MOVIMIENTOS, filas 4-9 / 12+) | Se llena en 3 pasos (qué llegó · cuál boleta · quién retira). **AGREGAR** valida con el mismo motor, deshace si hay error y deja el motivo en el formulario. Conserva Tipo, fecha y N° para el siguiente folio del mismo correo. | La bitácora es de **solo lectura** (nada se escribe a mano). Se quitó la herencia silenciosa de datos hacia abajo. |
| **Datos del folio al instante** | Panel bajo el formulario con emisor, deudor, RUT, monto y si ya tiene un movimiento. Por evento de hoja (`Worksheet_Change`) y por botón TRAER DATOS (por si los eventos están apagados). | Sin fórmulas en la hoja (Excel reparó las de la v3.0.1). |
| **Completar el retiro** | Repetir una devolución/cobro pendiente con fecha, nombre y RUT anota el retiro en la fila existente. | |
| **VENTANILLA** (hoja nueva) | RUT de la empresa → lista de sus boletas en custodia (primero las pendientes) → marcar «SÍ» → un solo nombre/RUT/fecha de retiro → REGISTRAR ENTREGA (todo o nada). MARCAR TODAS. | Solo se entregan boletas con devolución registrada (pendiente de retiro). |
| **PEGAR CORREO** (hoja nueva) | Pegas la tabla del correo de Garantías; detecta el tipo por los títulos (INCORP. N° → ingreso; DOC. N° + RUT → devolución; DEVOLVER/INCORPORA → prórroga; sin títulos → lista de folios con el tipo elegido). Lo que no se puede agregar queda con el motivo. | Se pega en una hoja de apoyo (no se lee el portapapeles: es más estable). |
| **ANULAR FILA** | Borra la fila abierta donde está el cursor. Las cerradas no se tocan. | |
| **BUSCAR FOLIO** | Desde MOVIMIENTOS deja el folio en el formulario. | |

Cambios técnicos: `modCustodia.bas` v4.0 (≈3.700 líneas), constantes `MOV_INI`/`FORM_*`/`V_*`/`P_*`, `UltimaFilaDatos` con fila inicial, `mSalFila` (folio → fila de su salida), 3 hojas nuevas (10 en total), 43 botones, evento en la hoja MOVIMIENTOS (`Hoja8`).

> **Estado:** armado y verificado **sin Excel**. **No ejecutado en Excel real**: protocolo en `PRUEBAS_V4.md`.

## 0h. Versión 3.0 (día a día y arqueo como un solo ciclo)

Origen: la reunión con Adasme y los correos reales de Garantías (ver `PRUEBAS_V4.md` y el análisis de la conversación). Los movimientos del día **ya no tocan CUSTODIA**: viven en una bitácora que el arqueo usa para explicar las diferencias, y se aplican al **CERRAR MES**.

| Novedad | Qué hace | Decisión tomada (cámbiala si no sirve) |
|---|---|---|
| **Bitácora MOVIMIENTOS** (A:O) | Una fila por folio con 6 tipos según los correos reales: INGRESO, DEVOLUCIÓN, COBRO, PRÓRROGA, REINGRESO, OTRA SALIDA. Datos del correo (fecha, N° de documento, folio) y del retiro (fecha, nombre, RUT). Se revisa completa cada vez (sin estados ocultos). | Fecha, tipo y N° se **repiten hacia abajo**; ingreso liviano (los datos de la boleta llegan con la GLOBAL). Errores en palabras simples; una fila con error no afecta nada. |
| **Salida en dos tiempos** | *Pendiente de retiro* (sigue en la caja) → *Retirada* (con fecha, nombre y RUT). | Las devoluciones «listas para retiro» ya no salen como baja por confirmar. |
| **Prórroga** | Entra el folio nuevo; el antiguo queda adjunto y va al historial con motivo PRÓRROGA. | Así CUSTODIA cuadra siempre con la GLOBAL. |
| **Reingreso** | Anula la salida (o devuelve la boleta desde el historial). Antes la planilla lo rechazaba. | Caso real: cobros que no se cobran. |
| **Cruce del arqueo** | POR ARQUEAR y BAJAS excluyen lo que la bitácora explica; la cuadratura suma «ingresos de la bitácora». | Los ingresos registrados no se buscan físicamente de nuevo; si Contabilidad no los informa salen REVISAR. |
| **CERRAR MES** (paso 5) | Aplica lo firme (fecha del documento ≤ corte y datos disponibles): ingresos a CUSTODIA con los datos de la GLOBAL, retiradas y antiguos de prórroga a HISTORIAL (quién y cuándo en la Observación), reingresos, y **resuelve incidencias**. Archiva las filas aplicadas. | Lo pendiente de retiro y lo posterior al corte queda abierto para el mes siguiente. Respaldo antes. |
| **RESUMEN DEL MES** | CUSTODIA + ingresos + reingresos − retiradas − adjuntos, frente a lo que Contabilidad debería informar. | Solo informa; no modifica. |
| **Datos del folio al escribirlo** | La columna *Documento* muestra emisor · deudor · RUT · monto apenas se escribe o pega el folio (CUSTODIA; si no está, GLOBAL o historial). Lo hace una macro de la hoja (`Worksheet_Change` → `FolioCambio`) y también se completa al presionar REVISAR Y REGISTRAR. | Pedido tras la primera prueba: «debería traer los datos». Una primera versión con fórmulas de hoja la reparó Excel (las quitó), por eso se hace con macro. |
| **Portada** | Bloque «DÍA A DÍA» arriba y 5 pasos de fin de mes (nuevo botón «5 · CERRAR MES»). | Se quitó el botón INGRESOS Y SALIDAS de la fila de consultas. |
| **Motivos de baja** | Se agrega PRÓRROGA a la lista de BAJAS. | |
| **RUT** | Si pegas el «RUT del correo» de una devolución, se compara con el del folio; el RUT de quien retira se valida (módulo 11, solo aviso). | Evita entregar una boleta equivocada. |

Cambios técnicos: `modCustodia.bas` v3.0 (≈2.900 líneas; se reemplazó el bloque de movimientos de la v2.2 por el motor `AnalizarBitacora`, `CerrarMes` y `ResumenMes`; `CruzarPorArquear`, `CruzarBajas` e indicadores consultan la bitácora), hoja MOVIMIENTOS con 15 columnas y 3 validaciones, 30 botones, filas 21-25 de INICIO desplazadas a 23-27, CF de CUSTODIA: la fila verde solo para ingresos de los últimos 45 días. `herramientas/oraculo_bitacora.py` reproduce las reglas con datos reales.

> **Estado:** armado y verificado **sin Excel**. **No compilado ni ejecutado en Excel real**: las pruebas están en `PRUEBAS_V4.md`.

## 0i. Versión 2.2 (rediseño de movimientos y vencimientos — reemplazada por la 3.0 en lo de movimientos)

Cambios pedidos tras probar la v2.1: trabajar sobre la misma base CUSTODIA, con control visible y justificación, y sin avisos de vencidas.

| Novedad | Qué hace | Decisiones tomadas (cámbialas si no sirven) |
|---|---|---|
| **Hoja única MOVIMIENTOS** (botón "INGRESOS Y SALIDAS"; macro `RegistrarMovimientos`) | Reemplaza a las hojas INGRESOS y SALIDAS de la v2.1. Libro de registro: una fila por ingreso o salida, con **justificación** (N° de oficio/solicitud, persona o empresa, observación). Al registrar, **CUSTODIA y HISTORIAL BAJAS se actualizan al instante** y la macro lleva a ver las boletas (fila verde en CUSTODIA). | Justificación obligatoria: oficio **o** observación. Ingreso: obligatorios Docto., Emisor, R.U.T., Deudor, F.Término, Moneda y montos. Registradas = bloqueadas y en gris; con error = abajo con el detalle. Una corrección se hace con el movimiento contrario. |
| **Estado frente a la GLOBAL** (columna J) | Cada movimiento queda **OK / ESPERADO / REVISAR** según su **fecha** y la fecha de corte de la GLOBAL cargada. Resumen en la portada (B11) y en el mensaje de CARGAR GLOBAL. | Anterior al corte y no reflejado = REVISAR; posterior al corte = ESPERADO (sin ruido). |
| **Match en el arqueo** | Salidas registradas (HISTORIAL) que Contabilidad aún informa: no se buscan en POR ARQUEAR y la cuadratura las suma ("+ N salidas registradas"). Ingresos manuales posteriores al corte: no aparecen en BAJAS; los anteriores al corte que Contabilidad no informa salen con "REVISAR". Al llegar la GLOBAL se completan los campos vacíos del ingreso manual ("INGRESO VERIFICADO"). | Solo se llenan campos vacíos; no se pisan los datos escritos a mano. |
| **Motivo CANJE** | Un ingreso con "Reemplaza al folio" saca la boleta antigua con motivo CANJE y deja ambas enlazadas (también disponible en SALIDA y en BAJAS). | OTRO y CANJE exigen detalle en Observación. |
| **Vencimientos sin avisos** | Se **quitaron** el aviso al abrir, la línea de portada y el botón VENCIDAS. En CUSTODIA, **F.Término se colorea sola por fecha** (formato condicional, sin macros): rojo ≤30 días · naranja 31-60 · amarillo 61-90 · gris ya vencida. | Hoy 11.167 de las 20.214 boletas tienen F.Término pasado, por eso las vencidas van en gris (informativo) y el color fuerte es para las que **van venciendo**. |
| **IMPRIMIR LISTA** (POR ARQUEAR, v2.1) | Vista previa en Carta horizontal, solo columnas útiles, filas visibles sin RESULTADO. | Folio primera columna; sin Glosa. |

Estructura: hoja **MOVIMIENTOS** (26 columnas A:Z, al final del libro, mismo diseño y clave `tesoreria`), 4 estilos de celda editable, 8 estilos de formato condicional, 28 botones en total, fila 11 de INICIO, nombre oculto `FechaCorteGlobal`. CUSTODIA: se agregó solo formato condicional y la descripción; **sus 20.214 registros, GLOBAL e INCIDENCIAS no se tocaron**.

> **Estado:** armado y verificado **sin Excel** (estructura, código idéntico al .bas, lectura con `olevba` y LibreOffice, colores de vencimiento). **No probado en Excel real**: el módulo nunca se ha compilado ni ejecutado.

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
