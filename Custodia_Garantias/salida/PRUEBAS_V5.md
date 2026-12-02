# Pruebas de la versión 5.0 — para hacer en Excel (en una COPIA del archivo)

> **Estado honesto:** la v5.0 se armó y se revisó **sin Excel** (estructura del archivo, lectura estática del VBA con el analizador propio —0 observaciones—, verificación de las 10 hojas, 44 botones y 12 módulos). Las macros **no se han ejecutado en Excel real**: esta guía es para hacerlo. Si algo falla, mándame el pantallazo del mensaje (dice el «paso en que falló»).

## 0. Antes de empezar
1. Trabaja en una **copia** del `.xlsm` y habilita las macros.
2. Si al abrir aparece el cuadro de **reparación** o un error de compilación (`Depurar > Compilar VBAProject`), mándame el pantallazo.
3. La planilla trae la GLOBAL de octubre (corte 31-10-2026) y CUSTODIA = 20.214. Las pestañas amarillas (REGISTRAR, ENTREGAR) son las de trabajo; MOVIMIENTOS (azul) es la bitácora.

## A. REGISTRAR — llegó un correo (5 minutos)
Desde INICIO: botón **REGISTRAR (llegó un correo)**.

| # | Qué haces | Resultado esperado |
|---|---|---|
| 1 | Tipo **INGRESO** · N° 2608 · fecha 30-11-2026 · folio **823714** en la columna A | Aparece la pista del tipo. Los datos del folio aparecen solos (si no, **REVISAR**) |
| 2 | **REVISAR** | Resultado **OK**; «Qué pasará»: *Entra a CUSTODIA al cerrar el mes*. Nada se guardó (mira MOVIMIENTOS: sigue vacía) |
| 3 | **REGISTRAR LOS OK** → Confirmar | La fila desaparece de REGISTRAR (que queda limpia) y aparece en MOVIMIENTOS: *Ingresado*, frente a la GLOBAL *ESPERADO*. Los contadores del mes suben |
| 4 | Tipo **DEVOLUCIÓN** · N° 2601 · fecha 30-11-2026 · folios **785011**, **785011** (repetido), **999999** (no existe) y uno que ya esté en CUSTODIA | 1.ª fila OK; la repetida **ERROR · Repetido en esta lista**; 999999 **ERROR · no está en CUSTODIA ni en el historial** |
| 5 | **REGISTRAR LOS OK** → Confirmar | Se registra solo la correcta (*Pendiente de retiro*); las 2 con error quedan en la hoja con su motivo y el encabezado se conserva |
| 6 | Tipo **PRÓRROGA** · N° y fecha · Folio nuevo en A y folio antiguo (uno de CUSTODIA) en «Reemplaza a» (B) | OK; «Qué pasará»: *Entra el nuevo; el antiguo … queda adjunto* |
| 7 | Cambia el Tipo a COBRO | «Reemplaza a» y N° se ven en gris (no aplican) |
| 8 | Mira CUSTODIA | Sigue con **20.214**: nada cambia hasta CERRAR MES |

## B. ENTREGAR — viene un cliente
1. Con la devolución **pendiente** del folio 785011 de la prueba A.5.
2. Botón **ENTREGAR (viene un cliente)**. Escribe el RUT **76.189.308-4** y presiona Enter (o **BUSCAR**). Esperado: nombre de la empresa, cuántas boletas y cuántas pendientes; **primero** las pendientes, ya marcadas **SÍ**; las demás en «sin devolución registrada (aún no se puede entregar)».
3. Prueba lo mismo escribiendo solo el **folio 785011** (lista la empresa con ese folio primero) y con el **N° de documento 2601** (solo las pendientes de esa devolución).
4. Anota nombre, RUT y fecha (viene «hoy») de quien retira y **REGISTRAR ENTREGA** → Confirmar. Esperado: en MOVIMIENTOS la fila queda *Retirada* con esos datos; la lista de ENTREGAR se refresca.
5. Marca «SÍ» en una boleta sin devolución registrada y registra: **no deja**.
6. **VER TODAS LAS PENDIENTES**: lista todo lo que está esperando retiro (todas las empresas), sin marcas.

## C. Bitácora (MOVIMIENTOS)
1. Contadores del mes arriba (ingresos, pendientes, retiradas…) y línea de estado; no se puede escribir en ninguna celda.
2. Haz clic en una fila **abierta** y **ANULAR FILA** → pide confirmar y la borra. Las cerradas no se tocan.
3. **BUSCAR FOLIO** (en cualquier hoja) busca en todas, incluida la bitácora. **RESUMEN DEL MES** muestra la cuenta.

## D. Noviembre con tus correos (el arqueo real)
Registra los correos en REGISTRAR (pegando solo la columna FOLIO de cada tabla), **Paso 1 · CARGAR GLOBAL** y compara. Con los 8 correos de muestra, el oráculo (`herramientas/oraculo_bitacora.py`) da **POR ARQUEAR 553 → 526** y **BAJAS 416 → 371**.

## E. Portada e impresión
1. En INICIO, bajo cada paso: LISTO / PENDIENTE / EN ESPERA y arriba el **SIGUIENTE PASO**.
2. **IMPRIMIR LISTA** (POR ARQUEAR): vista previa Carta horizontal; sin impresora, guarda un PDF en Documentos.

## F. Qué no debe ocurrir
- Ningún «ERROR · v5.0» ni cuadro de reparación al abrir; ningún error de «Select» (se eliminaron).
- CUSTODIA no cambia al registrar ni al entregar; solo en los pasos 3, 4 y 5.
- La bitácora no se puede escribir a mano. La GLOBAL no se modifica nunca.
