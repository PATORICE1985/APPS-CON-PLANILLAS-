# Traspaso a la sesión local (con Excel) — Control de Custodia de Garantías

> **Actualización v5.0:** el día a día se registra en **REGISTRAR** (llegó un correo: Tipo/N°/fecha + folios) y **ENTREGAR** (viene un cliente: RUT, folio o N° de documento); MOVIMIENTOS es solo la bitácora. El `.xlsm` (10 hojas, 44 botones) se arma con `herramientas/sin_excel/armar_xlsm.py` y se comprueba con `verificar_xlsm.py`; pruebas en `salida/PRUEBAS_V5.md`; flujograma en `salida/FLUJOGRAMA_PROCESO.pdf` (se regenera con `herramientas/flujograma/render.py`).
>
> **Actualización v4.0:** el día a día se registra con un formulario en MOVIMIENTOS (más VENTANILLA por RUT y PEGAR CORREO) y el arqueo usa esa bitácora; el `.xlsm` (10 hojas, 43 botones) se arma con `herramientas/sin_excel/armar_xlsm.py` y se comprueba con `verificar_xlsm.py`. Protocolo de pruebas en Excel real: `salida/PRUEBAS_V4.md`; reglas reproducibles con `herramientas/oraculo_bitacora.py`. Lo de abajo sobre la v2.2 sigue valiendo para el armado.
>
> **Actualización v2.2:** el `.xlsm` ahora se arma **sin Excel** con `herramientas/sin_excel/armar_xlsm.py` (incluye la hoja MOVIMIENTOS, 28 botones, impresión y colores de vencimiento) y se comprueba con `verificar_xlsm.py`. Los scripts `construir.ps1`, `probar.ps1` y `modPruebas.bas` corresponden a la **v2.0** (no crean la hoja MOVIMIENTOS ni prueban los flujos nuevos): sirven de base, pero hay que actualizarlos antes de usarlos. Lo pendiente sigue siendo abrir el `.xlsm` en **Excel real**, compilar (`Depurar > Compilar VBAProject`) y probar los flujos nuevos (imprimir, movimientos de ingreso/salida/canje, estados OK/ESPERADO/REVISAR, colores de vencimiento).

**Estado:** el análisis, las decisiones y el código (VBA v2.0) están listos. **Falta lo que exige Excel real:** construir el `.xlsm`, compilar, probar y generar `PRUEBAS.md`. Esta parte debe correr en el PC de Patricio (Windows + Excel) porque la sesión en la nube no tiene Excel.

## 1. Qué hay en esta carpeta

| Ruta | Contenido |
|---|---|
| `salida/src/modCustodia.bas` | Módulo VBA v2.0 (Windows-1252, CRLF). Revisado con `lint_vba.py`: 0 observaciones. **No compilado en Excel todavía.** |
| `salida/src/ThisWorkbook.txt` | Código de `ThisWorkbook` (`Workbook_Open` → `modCustodia.AlAbrir`). |
| `salida/MANUAL.md`, `salida/CAMBIOS.md` | Entregables ya redactados (revisar tras las pruebas). |
| `herramientas/construir.ps1` | Construye `salida\CONTROL_CUSTODIA_GARANTIAS.xlsm` por COM. **Sin ejecutar todavía.** |
| `herramientas/probar.ps1` + `modPruebas.bas` | Pruebas en Excel real sobre una copia → `salida\PRUEBAS.md`. **Sin ejecutar todavía.** |
| `herramientas/oraculo_noviembre.py`, `auditar_planilla.py`, `lint_vba.py` | Referencias independientes de Excel (Python 3 + openpyxl). |

**Los datos NO están en el repositorio** (`.gitignore` bloquea `*.xlsx/*.xlsm`): son datos institucionales con RUT. Coloca en `Custodia_Garantias\` (junto a `herramientas\`) los tres archivos de siempre:
`CONTROL_CUSTODIA_GARANTIAS.xlsx`, `Vigentes_y_Sin_Certificar_Noviembre_2026.xlsx` (y, opcional, el `modCustodia.bas` v1.2 original para comparar).

## 2. Decisiones ya aprobadas por Patricio (no volver a preguntarlas)

1. **Motivo de baja:** ACCIÓN = `COBRO / DEVOLUCIÓN / REFOLIADO / OTRO` (elegir motivo = dar de baja; `OTRO` exige Observación). HISTORIAL BAJAS gana la columna *Motivo* (V); *Observación* pasa a W.
2. **Refoliados:** solo alerta (sin `ACTUALIZAR FOLIO`).
3. **VENCIDA:** fecha de corte de la GLOBAL, criterio **F.Término ≤ corte** (con noviembre: 286; con `<` serían 138).
4. **Clave:** se mantiene `tesoreria`.
5. **Entorno:** sesión local con Excel.

Reglas de trabajo de Patricio: español; código comentado en español; **no modificar el original**; no inventar datos; ante cambios relevantes (estructura de datos, lógica de negocio, flujo) **detenerse y consultar**; preferir tablas; resumen ejecutivo primero.

## 3. Pasos (PowerShell, desde `Custodia_Garantias\`)

```powershell
# 0) Una vez: Excel > Archivo > Opciones > Centro de confianza > Configuración del Centro de confianza >
#    Configuración de macros > "Confiar en el acceso al modelo de objetos de proyectos de VBA"  (lo activa el usuario)
# 1) Verificación estática (opcional, necesita Python)
python -I herramientas\lint_vba.py salida\src\modCustodia.bas herramientas\modPruebas.bas
# 2) Construir el entregable limpio (estado de octubre)
.\herramientas\construir.ps1
# 3) Pruebas en Excel real (copia de prueba) -> salida\PRUEBAS.md
.\herramientas\probar.ps1
```

Si algo falla, **corregir `modCustodia.bas` conservando Windows-1252 + CRLF** (p. ej. editar y reconvertir con `iconv -f UTF-8 -t CP1252` o desde el editor de VBA) y repetir. No "arreglar" pruebas para que pasen: investigar la causa.

## 4. Valores esperados (calculados de forma independiente; `oraculo_noviembre.py` los reproduce)

| Control | Esperado |
|---|---|
| Octubre limpio | CUSTODIA 20.214 · $ 3.362.467.198.362 · 0 repetidos · 44 incidencias vigentes · GLOBAL 20.258 · CUADRA |
| Noviembre (botón 1) | Período *Noviembre 2026* · corte 30-11-2026 · 20.351 docs (V 20.096 / S 255) · $ 3.484.711.788.895 |
| Cruce | ya en custodia 19.798 · POR ARQUEAR 553 (44 incidencias previas · 51 posibles refoliados) · BAJAS 416 (47 refoliados · 286 VENCIDA) · CUSTODIA sigue en 20.214 · CUADRA |
| Glosas con `=` | 2 (folios 820063 y 822043) deben quedar como **texto** |
| Tipos de *Docto.* | 2.478 texto / 17.873 número (se conservan) |

## 5. Puntos que el análisis estático NO puede confirmar (vigilar en Excel real)

1. **Compilación** (`Depurar > Compilar VBAProject`) y que el arreglo `Variant()` pase bien a los parámetros `As Variant` (`Escribir`, `EscribirBloques`).
2. **Rendimiento / memoria:** meta ≈ 25.000 filas en < 30 s sin "Out of memory"; reportar si Excel es de 32 o 64 bits (`PRUEBAS.md` lo trae).
3. `TextoSeguro` (apóstrofo en `Value2`): que las glosas con `=` queden como texto y que *Docto.* conserve su tipo.
4. Lista de validación de BAJAS!U: separador de listas de la configuración regional (`construir.ps1` verifica el XML guardado).
5. Inserción de la columna V en HISTORIAL BAJAS (autofiltro A5:W6, anchos, encabezado) y formato condicional de BAJAS!U.
6. `AutoFilter` en hojas con protección `UserInterfaceOnly` tras `Unprotect/Protect`.
7. Botones (Form Controls): que `OnAction` quede ligado tras guardar como .xlsm (23 en total).
8. `Respaldo`: `SaveCopyAs` sobre el libro abierto y carpeta `Respaldos\` (y el caso OneDrive).
9. Mensajes de `MsgBox` ≤ 1.024 caracteres (se trunca si exceden).

## 6. Prompt sugerido para iniciar la sesión local

> Estás en la carpeta del proyecto de Custodia de Garantías (Tesorería SERVIU Metropolitano) en mi PC con Excel. Lee `LEEME_SESION_LOCAL.md`, `salida/CAMBIOS.md` y `herramientas/*.ps1`. Las decisiones de la sección 2 ya están aprobadas. Ejecuta `construir.ps1`, corrige lo que falle en Excel real (conservando Windows-1252 + CRLF en el `.bas`), luego `probar.ps1`, y entrégame `PRUEBAS.md` con esperado vs obtenido, tiempos y 32/64 bits. No modifiques el original; si algo exige un cambio relevante de estructura o lógica, consúltame antes.
