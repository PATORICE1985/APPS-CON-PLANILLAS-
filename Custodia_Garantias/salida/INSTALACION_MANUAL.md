# Instalación manual (sin PowerShell) — unos 10 minutos

> **Importante (v2.1):** este método solo instala el **código**. La hoja **MOVIMIENTOS**, los colores de vencimiento y los botones nuevos (IMPRIMIR LISTA, INGRESOS Y SALIDAS) vienen únicamente en el `.xlsm` ya armado. Úsalo como respaldo solo si ese archivo no abre.

> **Opción rápida:** si recibiste ya armado `CONTROL_CUSTODIA_GARANTIAS.xlsm` (se generó sin Excel y **no se ha abierto aún en Excel real**), ábrelo directamente (clic derecho → Propiedades → *Desbloquear*; luego **Habilitar contenido**) y salta a la sección **C**. Si Excel dice que el archivo está dañado y ofrece repararlo, o los botones no responden, usa el método de abajo (A y B).

Necesitas: tu `CONTROL_CUSTODIA_GARANTIAS.xlsx` original, el archivo `modCustodia.bas` y las 3 líneas de código de más abajo.

## A. Crear el libro con macros
1. **Haz una copia** de `CONTROL_CUSTODIA_GARANTIAS.xlsx` (por seguridad) y trabaja con la copia.
2. Ábrela → **Archivo → Guardar como** → tipo **"Libro de Excel habilitado para macros (*.xlsm)"** → nombre `CONTROL_CUSTODIA_GARANTIAS.xlsm`.
3. Presiona **Alt + F11** (se abre el Editor de Visual Basic).
4. Menú **Archivo → Importar archivo…** → elige **`modCustodia.bas`**. Debe aparecer `modCustodia` en la carpeta *Módulos* (panel izquierdo).
5. En el panel izquierdo haz **doble clic en `ThisWorkbook`** (dentro de *Microsoft Excel Objetos*) y pega **exactamente** esto:

```vb
Private Sub Workbook_Open()
    modCustodia.AlAbrir
End Sub
```

6. Menú **Depurar → Compilar VBAProject**.
   - Si **no pasa nada**, está bien.
   - Si sale un **error** (ventana con mensaje y una línea marcada en amarillo), **tómale una foto o captura y envíamela**: lo corrijo y te reenvío el archivo.
7. Cierra el Editor (X de la ventana) y vuelve a Excel.

## B. Dos ajustes en las hojas (la clave de las hojas es `tesoreria`)
**HISTORIAL BAJAS** (para guardar el motivo de la baja)
1. Pestaña **Revisar → Desproteger hoja** → clave `tesoreria`.
2. Clic derecho en la letra de la columna **V** → **Insertar**. (La columna "Observación" pasa a W.)
3. En **V5** escribe `Motivo`. Para que se vea igual: copia **U5** y en V5 usa *Pegado especial → Formatos*.

**BAJAS** (lista de motivos)
1. **Revisar → Desproteger hoja** → clave `tesoreria`.
2. En el *Cuadro de nombres* (arriba a la izquierda, donde dice la celda) escribe `U6:U100000` y Enter.
3. **Datos → Validación de datos** → *Permitir:* **Lista** → *Origen:* `COBRO;DEVOLUCIÓN;REFOLIADO;OTRO` (si tu Excel usa comas en lugar de punto y coma, escríbelo con comas) → Aceptar.

## C. Guardar y probar
1. **Guarda** (Ctrl + G) y **cierra** el libro. Vuelve a abrirlo → **Habilitar contenido**.
2. Debe abrir en **INICIO**. Prueba el botón **BUSCAR FOLIO** con un folio conocido (por ejemplo el primero de CUSTODIA).
3. Si todo va bien, para noviembre usa el botón **1 · CARGAR GLOBAL DEL MES** y compara con el resumen esperado: 20.351 documentos · 19.798 ya en custodia · 553 por arquear (44 incidencias previas, 51 posibles refoliados) · 416 alertas de baja · **CUADRA**.

## Si un botón no responde
Clic derecho sobre el botón → **Asignar macro** → elige la que corresponde (por ejemplo `CargarGlobal` para "1 · CARGAR GLOBAL DEL MES"). Revisa también que Excel tenga las macros habilitadas (franja amarilla "Habilitar contenido") y que Windows no haya bloqueado el archivo (clic derecho → Propiedades → Desbloquear).

> **Importante:** este código aún no se ha probado en Excel real. Los pasos 6 (compilar) y C (prueba) son justamente para detectar cualquier error. Cualquier mensaje que aparezca, envíamelo tal cual.
