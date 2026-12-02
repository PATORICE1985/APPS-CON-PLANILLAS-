# Pruebas de la versión 4.1 — para hacer en Excel (en una COPIA del archivo)

> **Estado honesto:** la v4.0 se armó y se revisó **sin Excel** (estructura del archivo, código leído con 3 lectores independientes, revisión estática del VBA, detección de títulos de las tablas de tus correos y un oráculo en Python con tus datos de noviembre). **Nunca se ejecutó en Excel real.** Estas pruebas sirven para eso: si algo no da lo esperado, mándame el pantallazo del mensaje o de la hoja.

## 0. Antes de empezar
1. Trabaja en una **copia** del `.xlsm` y habilita las macros.
2. Si al abrir aparece el cuadro de **reparación** o un error de compilación (`Depurar > Compilar VBAProject`), mándame el pantallazo.

## A. Formulario de MOVIMIENTOS (5 minutos)
La hoja trae la GLOBAL de octubre (corte 31-10-2026) y CUSTODIA = 20.214. Botón «DÍA A DÍA · MOVIMIENTOS».

| # | Qué haces | Resultado esperado |
|---|---|---|
| 1 | Tipo INGRESO · fecha 30-11-2026 · N° 2608 · folio 823714 | Bajo el formulario: «folio nuevo: aún no está en CUSTODIA ni en la GLOBAL…» |
| 2 | **AGREGAR A LA BITÁCORA** | Aparece la fila abajo (*Ingresado*, frente a la GLOBAL *ESPERADO*). El formulario **conserva** Tipo, fecha y N° y limpia el folio |
| 3 | Escribe el mismo folio 823714 y agrega | **«NO se agregó: ya está registrado como ingreso…»** y no se crea otra fila |
| 4 | Tipo DEVOLUCIÓN · N° 2601 · folio 785011 | Apenas escribes el folio aparecen **emisor · deudor · RUT · monto** (si no, presiona **TRAER DATOS**) |
| 5 | Agrega sin datos de retiro | Fila *Pendiente de retiro* (sigue en la caja) |
| 6 | Mismo folio 785011 con fecha de retiro, nombre y RUT (12.345.678-5) y agrega | «se anotó el retiro de la salida que estaba pendiente»; la fila pasa a *Retirada* |
| 7 | Un folio inexistente (999999) como DEVOLUCIÓN | «NO se agregó: no está en CUSTODIA ni en el historial» |
| 8 | Haz clic en una fila abierta de la bitácora y **ANULAR FILA** | Pide confirmar y la borra |
| 9 | **BUSCAR FOLIO** (desde esta hoja) con 647420 | El folio pasa al formulario con sus datos (no abre ventanas de otras hojas) |
| 10 | Mira CUSTODIA | Sigue con **20.214**: nada cambia hasta CERRAR MES |

## B. VENTANILLA (entrega por RUT)
1. En MOVIMIENTOS registra una DEVOLUCIÓN *pendiente* del folio 785011 (como en A.4–A.5).
2. Botón **VENTANILLA**, escribe el RUT **76.189.308-4** y **BUSCAR**. Esperado: nombre de la empresa, cuántas boletas en custodia y cuántas pendientes; **primero** las pendientes (785011), luego las demás en gris «sin devolución registrada».
3. **MARCAR TODAS** (o escribe SÍ), anota nombre, RUT y fecha de quien retira y **REGISTRAR ENTREGA**. Esperado: confirma, y en MOVIMIENTOS la fila queda *Retirada* con esos datos.
4. Marca una boleta sin devolución registrada y registra: **no deja** («desmarca…»).

## C. PEGAR CORREO
1. Botón **PEGAR TABLA DEL CORREO**. Copia desde el correo «INC N° 2608» la tabla (FOLIO · TIPO DE GTIA · INCORP. N° · FECHA) y pégala desde la celda **A9**. **PROCESAR LO PEGADO**.
2. Esperado: «Pegado procesado (Ingreso): agregadas N» y N filas nuevas en la bitácora con el N° 2608 y la fecha del correo. Lo que no se pudo agregar (por ejemplo un folio que ya está en CUSTODIA) queda en la hoja con el motivo.
3. Prueba lo mismo con la **planilla de devolución** (se detecta sola por DOC. N° y RUT; el RUT del correo se compara con el del folio) y con la **tabla de prórroga** (DEVOLVER / INCORPORA; ahí anota el N° en D5 y la fecha en F5). Para una **lista de folios sin títulos** (cobro) elige COBRO en B5 y la fecha en F5.

## D. Noviembre con tus correos (el arqueo real)
Igual que en la v3: registra los correos (pegándolos), **Paso 1 · CARGAR GLOBAL**, y compara. Con los 8 correos de muestra, el oráculo (`herramientas/oraculo_bitacora.py`) da **POR ARQUEAR 553 → 526** y **BAJAS 416 → 371**; 2 cobros siguen informados por Contabilidad (REVISAR). **Paso 5 · CERRAR MES**: CUSTODIA = 20.214 + 27 − 34 = **20.207** si los 29 cobros están *Retirados*, y las devoluciones *Pendientes de retiro* se quedan abiertas.

## D2. Portada e impresión (v4.1)
1. En INICIO, bajo cada botón de paso, aparece LISTO / PENDIENTE / EN ESPERA y sobre la cuadratura una línea **SIGUIENTE PASO**; cambian solas al cargar la GLOBAL, marcar el arqueo o agregar movimientos.
2. Al elegir un Tipo en el formulario se atenúan los campos que no aplican y aparece una pista.
3. **IMPRIMIR LISTA** (hoja POR ARQUEAR): debe abrir la vista previa Carta horizontal con las filas de POR ARQUEAR. Si no hay impresora, guarda un PDF en Documentos y lo abre. El error anterior («dando formato a la lista · (5) Invalid procedure call») ya no debe aparecer.

## E. Qué no debe ocurrir
- Ningún «ERROR · v4.1» ni cuadro de reparación al abrir.
- CUSTODIA no cambia al agregar movimientos; solo en los pasos 3, 4 y 5.
- La bitácora (abajo) no se puede escribir a mano.
- La GLOBAL no se modifica nunca.
