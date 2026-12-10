# App de arqueo (prototipo) — ARQUEO_APP.html

Módulo **solo del arqueo físico**: reemplaza la parte manual de «ordenar, imprimir, marcar y revisar qué pasará al consolidar».
**No reemplaza el Excel.** El libro `CONTROL_CUSTODIA_GARANTIAS.xlsm` sigue siendo el registro oficial; la app no escribe en él.

## Cómo se usa
1. Abre `ARQUEO_APP.html` con **Chrome o Edge** (doble clic). Funciona sin internet y **los datos no salen del computador**.
2. Elige los dos archivos: el **libro de control** (`.xlsm`) y la **BASE GLOBAL del mes** (`.xlsx`). El período se detecta por el nombre del archivo.
3. **Calcular POR ARQUEAR** (≈ 3 segundos con el libro real). Aplica las mismas reglas del macro: folios de la GLOBAL que no están en CUSTODIA / PARA DEVOLUCIÓN / bitácora abierta / HISTORIAL BAJAS, alertas **INCIDENCIA PREVIA** y **POSIBLE REFOLIADO**.
4. **Imprimir lista (pendientes)**: Carta horizontal, **ordenada por folio**, con Folio · **T** · Docto. · Emisor · Deudor · F. término · Es · Alerta · Resultado E/NE · Observación.
5. **Marcar**: escribe el folio en el cuadro rápido + Enter, y luego `E` (ENCONTRADO), `N` (NO ENCONTRADO) o `Supr` (quitar la marca). También con los botones **E / NE** de la tabla. Las marcas quedan guardadas en el navegador de ese computador (no se pierden al cerrar).
6. El panel **«Qué pasará al consolidar»** muestra, antes de tocar el Excel: cuántas boletas entran a CUSTODIA, cuántas incidencias previas se resuelven, cuántas se **actualizan** (no se duplican) y cuántas son nuevas.
7. **Exportar resultados (Excel)**: archivo con las hojas RESULTADOS (Folio, RESULTADO, Observación), EFECTO EN INCIDENCIAS y RESUMEN.

## Límites (conviene tenerlos presentes)
- Es un **prototipo**: probado con Chromium sin pantalla y con los archivos reales de noviembre, **no probado aún en el computador de la oficina**.
- No escribe en el Excel: el resultado se lleva a la hoja POR ARQUEAR (columnas RESULTADO y Observación) **por folio** — revisa el primer folio, el último y el total antes de pegar.
- La bitácora se interpreta de forma aproximada: filas de MOVIMIENTOS sin «Cerrado en» y sin ERROR se consideran explicadas.
- Durante un arqueo en curso, usa **una sola fuente de verdad** (el Excel). La app sirve para preparar la lista, marcar y ver el efecto; no marques en los dos lados.
- Las marcas se guardan por navegador y por período. Si cambias de computador, exporta antes.
- La app completa (REGISTRAR, ENTREGAR, cierre, informes, comprobantes) requiere decidir antes dónde viven los datos (local o SharePoint/Power Apps, con aprobación de TI), multiusuario y respaldos.

## Contenido técnico
Un solo archivo HTML (CSS y JS incluidos) con **SheetJS Community 0.18.5** incrustado (licencia Apache-2.0, <https://sheetjs.com>). Fuente editable en `herramientas/app_arqueo/` (`plantilla.html` + `construir.py`).
