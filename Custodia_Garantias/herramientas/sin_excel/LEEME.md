# Armado del .xlsm SIN Excel (experimental)

Genera `CONTROL_CUSTODIA_GARANTIAS.xlsm` desde la planilla original en cualquier sistema con Python 3
(`pip install olefile oletools openpyxl`; ejecutar sin `-I` si los paquetes están instalados para el usuario). No reemplaza la prueba en Excel real: sirve para entregar un candidato
cuando no hay Excel a mano y para regenerarlo tras corregir `modCustodia.bas`.

```
python3 -I armar_xlsm.py  ORIGINAL.xlsx  ../../salida/src/modCustodia.bas  modelo_vbaProject.bin  SALIDA.xlsm
python3 -I verificar_xlsm.py ORIGINAL.xlsx ../../salida/src/modCustodia.bas SALIDA.xlsm
```

- Respeta el original: GLOBAL e INCIDENCIAS quedan idénticas byte a byte y los registros de CUSTODIA no cambian; se agrega la hoja MOVIMIENTOS (bitácora, v3.0), botones nuevos (30 en total), el bloque «día a día» y el paso 5 CERRAR MES en INICIO; CUSTODIA solo gana formato condicional (colores de vencimiento).
- El proyecto VBA se construye según MS-OVBA, sin caché de compilación (Excel recompila al abrir), reutilizando la cabecera de un
  proyecto real creado por Excel: `modelo_vbaProject.bin` (de los ejemplos de XlsxWriter, licencia BSD-2).
- Verificado con tres lectores independientes (parser propio, `olevba` y LibreOffice). **Pendiente: abrirlo en Excel real.**
