# Armado del .xlsm SIN Excel (experimental)

Genera `CONTROL_CUSTODIA_GARANTIAS.xlsm` desde la planilla original en cualquier sistema con Python 3
(`pip install olefile oletools openpyxl`). No reemplaza la prueba en Excel real: sirve para entregar un candidato
cuando no hay Excel a mano y para regenerarlo tras corregir `modCustodia.bas`.

```
python3 -I armar_xlsm.py  ORIGINAL.xlsx  ../../salida/src/modCustodia.bas  modelo_vbaProject.bin  SALIDA.xlsm
python3 -I verificar_xlsm.py ORIGINAL.xlsx ../../salida/src/modCustodia.bas SALIDA.xlsm
```

- Respeta el original (solo cambian BAJAS, HISTORIAL BAJAS, textos compartidos y el workbook; CUSTODIA, GLOBAL, INCIDENCIAS e INICIO quedan idénticos byte a byte).
- El proyecto VBA se construye según MS-OVBA, sin caché de compilación (Excel recompila al abrir), reutilizando la cabecera de un
  proyecto real creado por Excel: `modelo_vbaProject.bin` (de los ejemplos de XlsxWriter, licencia BSD-2).
- Verificado con tres lectores independientes (parser propio, `olevba` y LibreOffice). **Pendiente: abrirlo en Excel real.**
