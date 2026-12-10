# Incidencias para Garantías (v6.5.2) — herramientas de apoyo

El código que usa la planilla vive en `salida/src/modCustodia.bas` (bloque «INCIDENCIAS PARA GARANTÍAS»). Esta carpeta tiene su **réplica en Python**, para comprobar las reglas y ver el informe sin abrir Excel:

| Archivo | Para qué |
|---|---|
| `oraculo_incidencias.py` | Replica `CalcularIncidencias`, `FundamentoTexto`, `SolicitudBase`, la elección del arqueo y el informe HTML. Uso: `python3 -I -W ignore oraculo_incidencias.py libro.xlsm global_mes.xlsx carpeta_salida "Noviembre 2026" 30-11-2026` (el 4.º dato es la GLOBAL cargada hoy; el informe toma el arqueo de la columna S de las incidencias). Escribe `informe_garantias.html` y `resumen.json` **solo** en la carpeta indicada |
| `prellenar_incidencias.py` | Deja la hoja INCIDENCIAS de un .xlsm v6.5 ya armada (Fundamento V, Solicitud W, ¿Lista? X) con la GLOBAL que el mismo libro tiene cargada. `python3 -I -W ignore prellenar_incidencias.py entrada.xlsm salida.xlsm "Octubre 2026"`. Solo cambia esas celdas de la hoja `sheet4.xml` (el resto del archivo queda igual) |
| `prueba_oraculo.py` | 29 pruebas con datos **sintéticos** (orden cronológico de períodos, clases, textos, el informe de octubre no mezcla noviembre, la SIN DETALLE y los «posible refoliado» se informan como «no ha ingresado», sin montos, sin «Contabilidad» y un «.» cuenta como vacío). `python3 -I -W ignore prueba_oraculo.py` |

**Datos reales:** el informe, el resumen y las capturas contienen folios y deudores: **no se suben al repositorio** (solo se entregan al usuario).
