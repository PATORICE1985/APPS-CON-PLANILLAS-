# Cruce de las planillas de Garantías con CUSTODIA (solo lectura)

Scripts de la sesión del 3-dic-2026. **No modifican** ninguna planilla; los Excel que generan quedan en `salida/` y **no se versionan** (llevan RUT).

| Script | Qué hace |
|---|---|
| `cargar.py` | Lee las planillas de Garantías (2019, 2020-2021, 2022, 2025, 2026) y CUSTODIA/GLOBAL del libro → `datos.pkl` |
| `construir_excel.py` | Cruza por folio, valida con el N° de documento de la boleta y arma `ANTECEDENTES_FOLIOS_CUSTODIA.xlsx` |
| `estructura2.py` | Proyecta cómo quedan CUSTODIA, PARA DEVOLUCIÓN, cobro e HISTORIAL (la GLOBAL manda) y arma `ESTRUCTURA_FINAL_PREVISTA.xlsx` + `cifras2.json` |

Las rutas de entrada (`U`, `S`) están escritas para esa sesión: ajústalas antes de reutilizar. Planillas leídas: 2019, 2020-2021, 2022, 2023-2024, 2025 y 2026 (faltan las anteriores a 2017).
