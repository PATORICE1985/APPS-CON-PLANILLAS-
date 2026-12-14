# Bajas — herramientas de apoyo (v6.5.4)

- `prellenar_bajas.py` — escribe en la columna **Observación** de la hoja BAJAS un texto por folio (por ejemplo el antecedente encontrado en las planillas de Garantías), sin Excel y sin tocar nada más (el resto del archivo queda byte a byte igual).
  `python3 -I -W ignore prellenar_bajas.py entrada.xlsm salida.xlsm observaciones.json [--sobrescribir]`
  El JSON es `{"folio": "texto"}`. Respeta las observaciones que ya existan (salvo `--sobrescribir`) y no toca ACCIÓN. Lo que dice «REVISAR» sale resaltado al imprimir con el botón **IMPRIMIR BAJAS**.
- `prueba_prellenar_bajas.py` — prueba con un libro sintético (folios inventados): no usa datos reales.

Los JSON y los libros con datos reales **no se versionan**: se entregan solo al usuario.
