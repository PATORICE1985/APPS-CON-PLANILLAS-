# Armado del .xlsm SIN Excel (experimental)

Genera `CONTROL_CUSTODIA_GARANTIAS.xlsm` (versión 6.1) desde la planilla original en cualquier sistema con Python 3
(`pip install olefile oletools openpyxl`; ejecutar sin `-I` si los paquetes están instalados para el usuario). No reemplaza la prueba en Excel real: sirve para entregar un candidato
cuando no hay Excel a mano y para regenerarlo tras corregir `modCustodia.bas`.

```
python3 -W ignore -I armar_xlsm.py  ORIGINAL.xlsx  ../../salida/src/modCustodia.bas  modelo_vbaProject.bin  SALIDA.xlsm  [carga_inicial.json]
python3 -W ignore -I verificar_xlsm.py ORIGINAL.xlsx ../../salida/src/modCustodia.bas SALIDA.xlsm  [carga_inicial.json]
```

- **carga_inicial.json** (opcional): la carga inicial ya cruzada con las planillas de Garantías (folios PARA DEVOLUCIÓN, ENVIADAS A COBRO, devoluciones ya retiradas, textos de fuente). `carga_inicial.py` la «hornea» una sola vez en CUSTODIA / PARA DEVOLUCIÓN / HISTORIAL BAJAS e INFORMES. **No se versiona** (contiene datos de la planilla); sin él se arma el libro con la estructura v6.1 pero sin carga inicial (PARA DEVOLUCIÓN vacía, CUSTODIA = 20.214 de la planilla original).
- `verificar_xlsm.py` revisa la estructura (12 hojas, 54 botones, 14 módulos, filtros, nombres definidos, orden de elementos del esquema) y, con el JSON, **concilia folio por folio**: CUSTODIA + PARA DEVOLUCIÓN + HISTORIAL = CUSTODIA original; + incidencias = GLOBAL; montos y cifras de INFORMES.
- Respeta el original: GLOBAL e INCIDENCIAS quedan idénticas byte a byte; CUSTODIA solo pierde las filas que salieron (y gana formato condicional de vencimientos).
- El proyecto VBA se construye según MS-OVBA, sin caché de compilación (Excel recompila al abrir), reutilizando la cabecera de un
  proyecto real creado por Excel: `modelo_vbaProject.bin` (de los ejemplos de XlsxWriter, licencia BSD-2).
- Verificado con lectores independientes (parser propio, `olevba` y LibreOffice). **Pendiente: abrirlo en Excel real** (ver `salida/PRUEBAS_V6.md`).

- **actualizar_macros.py** (v6.5.5): pone las macros nuevas en una **copia de un libro que ya está en uso** (con sus datos), sin Excel: reemplaza solo `xl/vbaProject.bin` y comprueba que todo lo demás quedó byte a byte igual. `python3 -W ignore -I actualizar_macros.py libro_en_uso.xlsm ../../salida/src/modCustodia.bas modelo_vbaProject.bin libro_actualizado.xlsm`
- **inicio_diseno.py** (v6.1): arma la portada INICIO desde cero (estilos, hoja, botones como formas con macro y las direcciones de celda `K_*` que usa el VBA). Para cambiar colores, textos o posiciones de la portada se edita ahí; `verificar_xlsm.py` comprueba que el VBA y la portada sigan alineados.
