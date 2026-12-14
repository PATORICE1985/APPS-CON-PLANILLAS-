# Pruebas de la versión 6.1 — para hacer en Excel (en una COPIA del archivo)

> **Estado honesto:** la v6.1 se armó y revisó **sin Excel**: lectura estática del VBA con el analizador propio (0 observaciones), verificación estructural del archivo (12 hojas, 38 botones de formulario en las hojas de trabajo + **15 botones-forma nuevos en INICIO**, 14 módulos, filtros y nombres definidos), conciliación folio por folio de la carga inicial y vista previa en LibreOffice (que dibuja las formas de INICIO pero no los botones de formulario). Las **macros no se han ejecutado en Excel real**: esta guía es para hacerlo. Lo **más importante de probar en la v6.1** es A0 (que los botones-forma de INICIO ejecuten su macro) y B2 (que REGISTRAR mueva la boleta en el acto). Si algo falla, mándame el pantallazo (el mensaje dice el «paso en que falló»).

## 0. Antes de empezar
1. Trabaja en una **copia** del `.xlsm`; clic derecho → Propiedades → **Desbloquear** y luego **Habilitar contenido**.
2. Si al abrir aparece el cuadro de **reparación** o un error de compilación (`Alt+F11` → `Depurar > Compilar VBAProject`), mándame el pantallazo.
3. Debe abrir en **INICIO** (portada nueva) con la versión **6.1** al pie. Las hojas están protegidas (clave `tesoreria`).
4. Cuenta de partida (octubre 2026): **CUSTODIA 19.897 · PARA DEVOLUCIÓN 231 · HISTORIAL BAJAS 86 · incidencias 44 · GLOBAL 20.258**.

## A03. Incidencias para Garantías — prueba nueva de la v6.5 (hacer en una COPIA; no se envía ningún correo)

| N° | Qué hacer | Qué debe pasar |
|---|---|---|
| A03.1 | Abre **INCIDENCIAS** | Hay una fila 4 «Enviar a (correo de Garantías…)» con la celda **G4** amarilla; columnas **V a Z** (Fundamento · Solicitud · ¿Lista? · Enviada · Respuesta) y **6 botones** en una sola fila: ← INICIO · BUSCAR FOLIO · ARMAR FUNDAMENTOS · REVISAR · PREPARAR CORREO A GARANTÍAS · MARCAR COMO ENVIADA, sin superponerse |
| A03.2 | Escribe un correo tuyo en **G4** y presiona **ARMAR FUNDAMENTOS** | Mensaje con «Incidencias VIGENTES: 44 · Fundamentos escritos: 44 · LISTAS: 44 · Con algo por completar: 0». V y W se llenan (las filas se ensanchan para leerse). También se arma la del «SIN DETALLE INFORMADO» (se informa como «no ha ingresado a Tesorería») |
| A03.3 | Presiona **REVISAR** | X en verde «LISTA» en **las 44** (ninguna en rojo) |
| A03.4 | Edita a mano la **Solicitud (W)** de una fila y vuelve a presionar ARMAR FUNDAMENTOS respondiendo **No** | Tu texto se respeta |
| A03.5 | Presiona **PREPARAR CORREO A GARANTÍAS** y responde **Sí** a la pregunta | Se abre un **borrador** en Outlook (**no se envía**) con asunto «Informe de incidencias del arqueo de **octubre de 2026** · 44 documentos en garantía» (**sin montos**), para = lo de G4, un Excel adjunto y el cuerpo sobrio: título «Informe de incidencias del arqueo de octubre de 2026», saludo e introducción, 1. Resumen (4 filas + total, columnas Situación · Documentos · Qué se solicita), 2. Detalle por situación (2.1 a 2.4, con «Verificación» y «Solicitud» en párrafos), 3. Respuesta solicitada y firma. **No debe haber ningún monto ni la palabra «Contabilidad»** (dice «Sección Boleta de Garantía»). **Debe decir octubre aunque la GLOBAL cargada sea de noviembre** |
| A03.6 | Abre el Excel adjunto | 44 filas con Folio, T, Docto., Emisor, Deudor, F. término, Incidencia, **Fundamento** y **Solicitud** completos, **sin columna de monto**. Revisa que el fundamento de 3 documentos en garantía sea **verdad** (por ejemplo, busca su folio en CUSTODIA y en PARA DEVOLUCIÓN) |
| A03.7 | Filtra INCIDENCIAS por un Emisor y vuelve a presionar PREPARAR CORREO | El informe trae **solo** esas filas |
| A03.8 | Cierra Outlook (o ejecútalo desde un PC sin Outlook clásico) y repite A03.5 | Avisa «No pude abrir Outlook» y deja el Excel en *Documentos* con la ruta indicada |
| A03.9 | **Solo cuando realmente envíes el correo:** presiona **MARCAR COMO ENVIADA** | Pregunta «¿Marcar 43 incidencia(s) del arqueo de Octubre 2026…?». Al aceptar, **Y** muestra la fecha de hoy en esas 43; un nuevo PREPARAR CORREO dice que no hay LISTAS pendientes de envío |
| A03.10 | Después de **CONSOLIDAR ARQUEO** de noviembre (en la copia) | V:Z de las incidencias existentes siguen ahí; las incidencias nuevas (período «Noviembre 2026») quedan con V:Z editables. Al presionar PREPARAR CORREO con las de octubre y noviembre LISTAS, **pregunta de qué arqueo** (1 = Octubre 2026, 2 = Noviembre 2026) |
| A03.11 | En un libro **anterior a la v6.5** (importa solo el módulo, MANUAL §7): `Alt+F8` → `InstalarIncidenciasGarantias` | Agrega V:Z, la fila 4 con G4 y los 4 botones **sin tocar** las incidencias. Si algún paso falla, el mensaje dice cuál: mándame ese texto |
| A03.12 | Mira la boleta que antes salía en rojo (SIN DETALLE INFORMADO) | Sale **LISTA** y va dentro de la sección «No ha ingresado a Tesorería», con el mismo fundamento y solicitud que las demás; su fundamento termina en «Incidencia registrada desde octubre de 2026.» (sin citar un texto). No hace falta escribir nada ni tocar la columna R |
| A03.13 | En una fila cualquiera borra V y escribe solo un **.**; presiona **REVISAR** | X en rojo «FALTA: presiona ARMAR FUNDAMENTOS». Al presionar ARMAR FUNDAMENTOS (responde **No** si pregunta) el texto vuelve a armarse solo |
| A03.14 | Si en V o W de una fila escribes tu propio texto y vuelves a presionar PREPARAR CORREO | El informe usa **tu** texto en ese documento (la Solicitud distinta aparece en «Antecedentes» como «Solicitud específica: …») |

## A05. Libro anterior a la v6.5 con macros nuevas — prueba de la v6.5.5 / v6.5.6 (hacer en una COPIA)

| N° | Haz esto | Debe pasar |
|---|---|---|
| A05.1 | Abre el libro actualizado (*Habilitar edición* y *Habilitar contenido*) | Aparece un mensaje «La hoja INCIDENCIAS quedó lista para informar a Garantías»: columnas V:Z, G4 y 4 botones; «las N incidencias quedaron exactamente iguales»; indica la ruta de la copia de seguridad |
| A05.2 | Abre la carpeta `Respaldos` (junto al archivo) | Hay una copia con el sufijo `_antes_instalar_incidencias` |
| A05.3 | Ve a **INCIDENCIAS** | Mismas incidencias de antes (cantidad, folios, estado); a la derecha, columnas V:Z y, arriba, los 4 botones (más INICIO y BUSCAR FOLIO) |
| A05.4 | Cierra sin guardar y vuelve a abrir | Sin mensajes (ya está instalado); se instalan además la lista INCORPORACIÓN en REGISTRAR y el botón IMPRIMIR BAJAS en BAJAS, si faltaban |
| A05.5 | Escribe el correo de Garantías en **G4** y presiona **ARMAR FUNDAMENTOS** y luego **REVISAR** | Fundamento y Solicitud escritos en las incidencias VIGENTES; columna X «LISTA» o «FALTA …» |
| A05.6 | (v6.5.6, Excel en español) Tras A05.1 revisa que el mensaje **no** diga «Paso en que falló». Si dice «Algunos detalles de presentación no se pudieron aplicar», copia esa lista | Ningún error (5). Con REVISAR, la columna X queda **verde** (LISTA) o **roja** (FALTA …) con formato directo |
| A05.7 | (v6.5.6) Borra a mano uno de los 4 botones nuevos, guarda, cierra y abre | Al abrir se vuelve a crear solo el botón que falta, sin duplicar los demás |

## A04. Bajas: lista para imprimir — prueba nueva de la v6.5.4 (hacer en una COPIA)

| N° | Haz esto | Debe pasar |
|---|---|---|
| A04.1 | Abre el libro (con el módulo v6.5.4 importado si venía de uno anterior) y ve a **BAJAS** | Hay **4 botones** en la fila 3: INICIO · PROCESAR BAJAS · BUSCAR FOLIO · **IMPRIMIR BAJAS**, sin encimarse |
| A04.2 | Presiona **IMPRIMIR BAJAS** | Vista previa Carta horizontal con **10 columnas**: Folio · T · Docto. · Emisor · Deudor garantía · F. término · Antecedente · En caja E/NE · Acción · Observación. **Sin montos**. Encabezado «LISTA DE REVISIÓN · BAJAS» con el período, el corte y la cantidad |
| A04.3 | Recorre la lista de arriba abajo | Los folios van **de menor a mayor**; el pie dice «Revisado por … Fecha …», los motivos (C·D·P·CJ·R·O) y «Página x de y» |
| A04.4 | Con la columna **Observación** de BAJAS escrita (por ejemplo con el antecedente precargado) | La columna «Antecedente» muestra ese texto; los que dicen **REVISAR** salen **resaltados**. Con la Observación vacía sale la Alerta del documento |
| A04.5 | Elige una ACCIÓN en una fila (sin procesar) y vuelve a imprimir | Esa fila trae el motivo escrito en «Acción»; las demás quedan en blanco para marcar a mano |
| A04.6 | Filtra BAJAS por una Alerta y vuelve a imprimir | Imprime **solo lo visible**, igualmente por folio |
| A04.7 | Al terminar, revisa las hojas del libro | **No** quedó ninguna hoja «_IMPRESION» y BAJAS **no cambió** (mismas filas, ACCIÓN y Observación) |
| A04.8 | Sin impresora instalada | Guarda el PDF en *Documentos* («Lista de revisión BAJAS …pdf») y avisa |

## A02. Arqueo: lista por folio — prueba nueva de la v6.4 / v6.4.1

| N° | Haz esto | Debe pasar |
|---|---|---|
| A02.1 | En **POR ARQUEAR** presiona **IMPRIMIR LISTA** | La vista previa muestra **10 columnas**: Folio · **T** · Docto. · Emisor · Deudor garantía · F. término · Es · Alerta · Resultado E/NE · Observación. La **T** (tipo de documento del GLOBAL: 1, 2, 3, 4, 5, 8 o 9) aparece como segunda columna y coincide con la columna T de la hoja POR ARQUEAR. **No** aparecen Monto en pesos, Glosa, Ref. ni Moneda. La tabla ocupa todo el ancho de la hoja (Carta horizontal) y el encabezado dice «Orden: por folio» |
| A02.2 | Recorre la lista de arriba abajo (y entre páginas) | Los folios van **de menor a mayor**, sin saltos de orden. Con la GLOBAL de noviembre cargada sobre la carga de octubre, la lista parte en **20762** y termina en **824709** (553 documentos, unas 28 páginas) |
| A02.3 | Filtra POR ARQUEAR por un Emisor o por Alerta y vuelve a imprimir | Imprime solo lo visible, **igualmente por folio** |
| A02.4 | En una **copia**, marca dos «INCIDENCIA PREVIA»: una **ENCONTRADO** y otra **NO ENCONTRADO** con una observación; presiona **3 · CONSOLIDAR ARQUEO** | El mensaje final dice «Incidencias nuevas: 0» y «Incidencias anteriores resueltas: 1». En INCIDENCIAS: la ENCONTRADO queda **RESUELTA** (y su boleta está en CUSTODIA); la NO ENCONTRADO sigue **VIGENTE** con «Último período revisado» = Noviembre 2026 y tu observación agregada al detalle. **El total de filas de INCIDENCIAS no sube** |
| A02.5 | Revisa POR ARQUEAR después de consolidar | Lo que quedó pendiente sigue ordenado por folio |

## A01. Velocidad — prueba nueva de la v6.3

| N° | Haz esto | Debe pasar |
|---|---|---|
| A01.1 | Abre el archivo y mira la **barra de estado** (abajo a la izquierda) | Dice «Libro listo · las macros de apertura tardaron X s». Anota X **y cuántos segundos pasaron desde que hiciste doble clic hasta ver INICIO**: la diferencia es lo que tarda Excel en leer las ~700.000 celdas de CUSTODIA y GLOBAL |
| A01.2 | **REGISTRAR LOS OK** con **una** devolución (la primera del día: pasa por el respaldo) | El mensaje final termina con «Tiempo: X s». Si X es mayor que 8, trae entre paréntesis lo que tardó cada etapa (revisar · respaldo · bitácora · mover boletas · cifras): **mándame ese texto** |
| A01.3 | Otra devolución más, el mismo día | No guarda respaldo nuevo (usa el primero del día) y debería tardar unos pocos segundos |
| A01.4 | **ENTREGAR** una boleta | Igual: sin respaldo nuevo; entrega y deja la lista actualizada en pocos segundos |

## A00. Apertura del libro — prueba nueva de la v6.2

| N° | Haz esto | Debe pasar |
|---|---|---|
| A00.1 | Abre el archivo (clic en *Habilitar edición* y *Habilitar contenido* si aparecen) | **No** sale el título «[Reparado]» ni el aviso «Registros reparados». Abre en INICIO |
| A00.2 | Ve a **REGISTRAR** y pincha la celda **B5** (Tipo de correo) | Aparece la **lista desplegable** (INCORPORACIÓN · DEVOLUCIÓN · COBRO · PRÓRROGA · REINGRESO · OTROS) y el cuadro amarillo de ayuda, completo |
| A00.2b | *(solo si importaste el módulo v6.5.3 en un libro anterior)* Guarda, cierra y vuelve a abrir el libro; mira **REGISTRAR → B5** y la tarjeta de **MOVIMIENTOS** (fila 5) | La lista dice **INCORPORACIÓN** (ya no INGRESO) y la tarjeta dice **«Incorporaciones por aplicar»**; ningún dato cambió |
| A00.3 | Cuenta el tiempo desde que abres el archivo hasta que INICIO queda usable, y anótalo | Sirve para comparar. Si sigue siendo muy lento, dime **cuántos segundos** y si la demora es al abrir o al pulsar un botón |

## A0. Los botones de INICIO (formas con macro) — prueba nueva de la v6.1
Los botones de INICIO ya no son «botones de formulario» grises: son formas con color y letra grande a las que se les asignó la macro. Es lo único de la v6.1 que **no pude comprobar sin Excel**: pruébalo primero.

| # | Presiona | Resultado esperado |
|---|---|---|
| A0.1 | **REGISTRAR** · **ENTREGAR** · **BITÁCORA** (azules, grandes) | Abren REGISTRAR, ENTREGAR y MOVIMIENTOS (cada hoja tiene ← INICIO para volver) |
| A0.2 | Los 7 botones **CONSULTAR** (con borde azul) | PARA DEVOLUCIÓN · CUSTODIA · HISTORIAL BAJAS · INCIDENCIAS · GLOBAL · INFORMES abren su hoja; **BUSCAR FOLIO** pide el folio y dice dónde está |
| A0.3 | **2 · ARQUEAR** y **4 · REVISAR BAJAS** | Abren POR ARQUEAR y BAJAS |
| A0.4 | **1 · CARGAR GLOBAL**, **3 · CONSOLIDAR ARQUEO**, **5 · CERRAR MES** | Solo comprueba que abren su cuadro de diálogo (en una copia, y cancela con No/Cancelar) |
| A0.5 | Mira los textos de los botones | Se leen completos (ya no se cortan) y están alineados con las tarjetas |

> Si un botón **no reacciona** o Excel dice «no se puede ejecutar la macro…», dímelo con el pantallazo: ese botón se cambia a control de formulario (como en las otras hojas). Si Excel ofrece «reparar» al abrir, también.

## A. INICIO y cifras de partida
| # | Qué haces | Resultado esperado |
|---|---|---|
| A1 | Mira las tarjetas | BASE GLOBAL **20.258** ($ 3.362.638.830.483) · EN CUSTODIA **19.897** ($ 3.339.498.249.334) · PARA DEVOLUCIÓN **231** ($ 11.353.506.938 · 93 RUT) · SALIDAS REGISTRADAS **86** · POR ARQUEAR 0 · INCIDENCIAS 44 · ALERTAS DE BAJA 0 · período **Octubre 2026** arriba a la derecha. Suman: 19.897 + 231 + 86 + 0 + 44 = **20.258** |
| A2 | Línea de cuadratura | `20.258 = 19.897 en CUSTODIA + 231 para devolución + 0 por arquear + 44 incidencias (+ 86 salidas registradas)` y **CUADRA** en verde |
| A3 | Abre **PARA DEVOLUCIÓN** | 231 filas, ordenadas por RUT (primero 7.196.662, 7.239.753…); mira el folio **802265** (N° 2416, DUNAMIS SPA, observación «Endosada para devolución») |
| A4 | Abre **HISTORIAL BAJAS** | 86 filas nuevas al final: 28 con motivo **COBRO** (19 con «Sin fecha registrada») y 58 **DEVOLUCIÓN** |
| A5 | **BUSCAR FOLIO** → `802265` | Dice que está en **PARA DEVOLUCIÓN** |

## B. REGISTRAR — llegó un correo
Desde INICIO → **REGISTRAR**.

| # | Qué haces | Resultado esperado |
|---|---|---|
| B1 | Tipo **DEVOLUCIÓN** · N° **2999** · fecha de hoy · folio **647420** (de CUSTODIA) → **REVISAR** | Resultado **OK**; «Qué pasará»: pasa a PARA DEVOLUCIÓN. Nada se guardó (CUSTODIA sigue en 19.897) |
| B2 | **REGISTRAR LOS OK** → Confirmar | Se guarda un **respaldo** (`…_antes_registro` en la carpeta Respaldos; si ya registraste o entregaste algo hoy, se reutiliza el primero del día) y el mensaje final dice que la boleta ya salió a PARA DEVOLUCIÓN. CUSTODIA **19.896** · PARA DEVOLUCIÓN **232** (la fila nueva queda en su RUT 92.264.000-9, con N° 2999, tipo DEVOLUCIÓN). **Las tarjetas de INICIO cambian al instante** (EN CUSTODIA 19.896 · PARA DEVOLUCIÓN 232) y sigue en **CUADRA** (19.896 + 232 + 86 + 0 + 44) |
| B3 | Tipo **COBRO** · fecha de hoy · folio **647396** → registrar | CUSTODIA **19.895** · HISTORIAL BAJAS 87 (motivo **COBRO**, obs. «ENVIADA A COBRO…») · PARA DEVOLUCIÓN no cambia |
| B4 | Tipo **OTROS** · fecha de hoy · un folio de CUSTODIA **sin** Observación → REVISAR | **ERROR**: «En OTROS escribe la observación (qué se solicitó)». Escribe una y repite: OK (no lo registres, o anótalo en tu tabla de control) |
| B5 | Tipo **DEVOLUCIÓN** con **999999** (no existe) y el folio **647420** otra vez (ya está PARA DEVOLUCIÓN) | Ambos **ERROR**: «no está en CUSTODIA ni en el historial: revisa el número» y «ya está PARA DEVOLUCIÓN (fuera de custodia)»; quedan en la hoja con su motivo. También prueba el folio **647396** (ya salió por cobro): «ya salió de custodia… usa REINGRESO» |
| B6 | Tipo **PRÓRROGA** · N° y fecha · Folio nuevo **823715** en A y un folio antiguo de CUSTODIA (cualquiera) en «Reemplaza a» (B) | OK; el **antiguo** sale ahora a PARA DEVOLUCIÓN («Reemplazada por el folio 823715»): CUSTODIA **19.894** · PARA DEVOLUCIÓN **233**; el **nuevo** queda para entrar a CUSTODIA al CERRAR MES |
| B7 | Tipo **INCORPORACIÓN** · N° y fecha · folio **823714** | OK/AVISO (no es ERROR); queda *Incorporado*; CUSTODIA **no** cambia (19.894) hasta CERRAR MES |
| B8 | Tipo **REINGRESO** · folio **647420** | Vuelve a CUSTODIA en el acto y sale de PARA DEVOLUCIÓN: CUSTODIA **19.895** · PARA DEVOLUCIÓN **232** · HISTORIAL **87** |
| B9 | **MOVIMIENTOS** | Contadores del mes coherentes con lo anterior; filas aplicadas con «aplicado al registrar»; **ANULAR FILA** en una fila cerrada dice que no se puede |

## C. ENTREGAR — entregar las boletas al cliente
| # | Qué haces | Resultado esperado |
|---|---|---|
| C1 | En INICIO presiona **ENTREGAR**; en la caja amarilla de búsqueda escribe el RUT **7.239.753-3** y presiona **BUSCAR** | Lista **1 boleta** (folio 803765, N° 2558, JULIO LIZANA ALVAREZ) ya marcada **SÍ** |
| C2 | Anota nombre y RUT de quien retira, «en calidad de» **Apoderado**, fecha de hoy → **REGISTRAR ENTREGA** → Confirmar | Pide **imprimir comprobante** (Carta vertical, con firmas). La boleta **sale de PARA DEVOLUCIÓN** (232 → **231**) y aparece en HISTORIAL BAJAS (87 → **88**; motivo DEVOLUCIÓN, quién retiró, en calidad de, N° 2558) |
| C3 | **REIMPRIMIR COMPROBANTE** | Repite el comprobante de la entrega anterior |
| C4 | Escribe el RUT **96.722.460-K** (METROGAS S.A.) | **53 boletas**, todas **SÍ** (N° 2446). Cambia 2 a **NO** y registra: salen 51 (PARA DEVOLUCIÓN **180** · HISTORIAL **139**); las 2 quedan PARA DEVOLUCIÓN |
| C5 | Busca por el **N° 2416** y por el folio **785011** | Cada búsqueda trae lo que corresponde |
| C6 | Con la ENTREGAR vacía presiona **REGISTRAR ENTREGA** | Avisa que falta buscar/anotar quién retira; no registra nada |
| C7 | **VER TODAS (PARA DEVOLUCIÓN)** | Lista todo lo que espera retiro, con SÍ marcado |

## D. Informes
1. INICIO → **INFORMES**: los 8 bloques. De partida: en custodia por producto **19.897** en total (11.222 + 1.297 + 882 + 86 + 4.544 + 0 + 659 + 1.207); vencimientos (corte 31-10-2026): vencidas **10.786**, ≤30 d **167**, 31–60 **792**, 61–90 **415**, 91–180 **1.133**, >180 **6.604**; salidas históricas: DEVOLUCIÓN **58**, COBRO **28**.
2. **ACTUALIZAR INFORMES** tras las pruebas B y C: las cifras de «Situación hoy» deben coincidir con las tarjetas de INICIO.
3. **IMPRIMIR**: vista previa horizontal, o PDF en Documentos si no hay impresora.

## E. Fin de mes (noviembre real)
1. **1 · CARGAR GLOBAL DEL MES** con el Excel de noviembre (período «Noviembre 2026»). Referencia del cruce anterior: GLOBAL 20.351 = 19.798 + **553 por arquear**. En esta v6.1 los totales cambian según lo ya devuelto/cobrado: lo importante es que **CUADRA**.
2. **2 · ARQUEAR**, **3 · CONSOLIDAR**, **4 · REVISAR BAJAS** y **5 · CERRAR MES**: las incorporaciones registradas (B7) entran a CUSTODIA con los datos de la GLOBAL; INFORMES guarda la **foto mensual** (bloque 8).

## F. Qué no debe ocurrir
- Ningún «ERROR · v6.1» ni cuadro de reparación al abrir.
- Una boleta en **dos hojas a la vez** (usa BUSCAR FOLIO: siempre una sola).
- Que INICIO deje de decir **CUADRA** sin que haya incidencias o un cruce pendiente.
- Modificar la GLOBAL (nunca se toca) o escribir a mano en la bitácora.
- Un monto o una fecha que no vengan de las planillas (los cobros sin fecha dicen «Sin fecha registrada»).

> **Tabla de control si sigues B y C en este orden:** (CUSTODIA · PARA DEVOLUCIÓN · HISTORIAL) → inicio 19.897 · 231 · 86 → B2 19.896 · 232 · 86 → B3 19.895 · 232 · 87 → B6 19.894 · 233 · 87 → B8 19.895 · 232 · 87 → C2 19.895 · 231 · 88 → C4 19.895 · 180 · 139. Si cambias el orden, los valores se mueven igual: lo que **siempre** debe sumar lo mismo es CUSTODIA + PARA DEVOLUCIÓN + HISTORIAL BAJAS (= 20.214, la CUSTODIA original de octubre, más lo que ingreses con INGRESO).
