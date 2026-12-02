# Pruebas de la versión 3.0 — para hacer en Excel (en una COPIA del archivo)

> **Estado honesto:** la v3.0 se armó y se revisó **sin Excel** (estructura del archivo, lectura del código con 3 lectores independientes, revisión estática del VBA y un oráculo en Python con tus datos de noviembre). **Nunca se compiló ni ejecutó en Excel real.** Estas pruebas sirven para eso: si algo no da lo esperado, mándame el pantallazo del mensaje o de la hoja.

## 0. Antes de empezar
1. Trabaja en una **copia** del `.xlsm` y habilita las macros.
2. Si al abrir aparece un error de compilación (ventana de VBA): `Depurar > Compilar VBAProject` y mándame el pantallazo.

## A. Bitácora (sin cambiar nada de CUSTODIA) — 5 minutos
El libro trae la GLOBAL de octubre (corte 31-10-2026) y CUSTODIA = 20.214. Presiona «DÍA A DÍA · MOVIMIENTOS» y escribe:

| # | Qué escribes (hoja MOVIMIENTOS) | Resultado esperado |
|---|---|---|
| 1 | Fila 1: fecha 30-11-2026 · INGRESO · N° 2608 · folio 823714. Fila 2: solo folio 823297. **REVISAR Y REGISTRAR** | Las dos quedan *Ingresado*; la fila 2 **repite** fecha, tipo y N°. Frente a la GLOBAL: *ESPERADO (posterior al corte)*. Mensaje: 2 correctas, 0 con error |
| 2 | Otra fila: INGRESO, 2608, folio 823714 (repetido) | **ERROR**: «ya está registrado como ingreso (fila …)» |
| 3 | INGRESO del folio 647420 (ya está en CUSTODIA) | **ERROR**: «ya está en CUSTODIA» |
| 4 | DEVOLUCIÓN · N° 2601 · folio 785011 · fecha 30-11-2026 | Apenas escribes el folio, la columna *Documento* muestra **emisor · deudor · RUT · monto** (sin presionar nada). Al revisar queda *Pendiente de retiro* |
| 5 | En esa fila: fecha de retiro 02-12-2026 · nombre «Prueba» · RUT 12.345.678-5. Revisar | *Retirada* |
| 6 | Misma fila: borra solo el RUT de retiro | **ERROR**: «falta: RUT…» |
| 7 | REINGRESO del folio 785011 (RUT de retiro puesto de nuevo en la fila 4) | *Reingresada*, y la fila 4 queda «Retirada · luego reingresó» |
| 8 | DEVOLUCIÓN del folio 999999 | **ERROR**: «no está en CUSTODIA ni en el historial» |
| 9 | Botón **RESUMEN DEL MES** | Muestra «En CUSTODIA 20.214» + ingresos 2 − retiradas 0 … y no da error |
| 10 | Mira CUSTODIA | Sigue con **20.214** filas: la bitácora no la toca |

## B. Noviembre con tus correos (el arqueo real)
1. En MOVIMIENTOS registra los correos de noviembre (puedes pegar las columnas de folios). Para comparar, el oráculo usó **solo 8 correos** (INC 2608 de 22 folios, 13 devoluciones, 29 cobros y 5 prórrogas):
2. **Paso 1 · CARGAR GLOBAL** (Noviembre 2026). Sin bitácora el cruce da **POR ARQUEAR 553 · BAJAS 416**. Con esos 8 correos debería dar **POR ARQUEAR 526** (27 explicados: 22 ingresos + 5 prórrogas) y **BAJAS 371** (45 explicadas: 13 devoluciones + 27 cobros + 5 antiguos). El mensaje muestra «Ingresos explicados por la bitácora» y «explicadas por la bitácora».
3. Estados esperados con la GLOBAL de noviembre: los ingresos del 30-11 → **OK**; las devoluciones → **OK**; **2 cobros siguen informados por Contabilidad** → **REVISAR** (es una diferencia real que hay que conversar con Garantías).
4. **Paso 5 · CERRAR MES.** Con los cobros registrados como *Retirada*: CUSTODIA = 20.214 + 27 − 34 = **20.207** y HISTORIAL BAJAS suma 34 filas (29 cobros + 5 antiguos de prórroga). Las 13 devoluciones *Pendientes de retiro* **no salen**: siguen en CUSTODIA y abiertas en la bitácora. (Si registras los cobros sin datos de retiro, quedan pendientes: CUSTODIA = 20.214 + 27 − 5 = 20.236.)
5. Las incidencias que correspondan a folios ingresados quedan **RESUELTAS** (INICIO baja «Incidencias vigentes»).
6. El respaldo previo queda en `Respaldos`.

## C. Qué no debe ocurrir
- Ningún mensaje de «ERROR · v3.0» en las pruebas A y B.
- CUSTODIA no cambia al revisar la bitácora; solo cambia en los pasos 3, 4 y 5.
- La GLOBAL no se modifica nunca.

Valores de referencia reproducibles con `herramientas/oraculo_bitacora.py` (usa tus archivos locales; no están en el repositorio).
