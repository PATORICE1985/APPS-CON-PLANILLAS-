Attribute VB_Name = "modCustodia"
Option Explicit
'==============================================================================
' CONTROL DE CUSTODIA DE GARANTÍAS · Tesorería SERVIU Metropolitano
' Versión 6.1
'------------------------------------------------------------------------------
' DÍA A DÍA (v6.0): REGISTRAR (llegó un correo de Garantías: incorporación, devolución, cobro, prórroga, reingreso, otros) mueve de inmediato lo que
'   SALE de custodia (DEVOLUCIÓN -> hoja PARA DEVOLUCIÓN; COBRO / OTROS -> HISTORIAL BAJAS) y deja para CERRAR MES lo que ENTRA.
'   ENTREGAR (viene un cliente): busca por RUT en PARA DEVOLUCIÓN, registra quién retira y pasa las boletas al HISTORIAL BAJAS (comprobante imprimible).
'   INFORMES: cifras de la custodia (por producto, vencimientos, salidas, mayores) e histórico mensual.
' FIN DE MES (botones de la portada):
'   1) CargarGlobal      : importa la BASE GLOBAL de Contabilidad y la cruza por folio contra CUSTODIA y la bitácora;
'                          arma POR ARQUEAR y BAJAS solo con lo que la bitácora NO explica.
'   2) Arqueo físico     : en POR ARQUEAR se marca la columna RESULTADO (ENCONTRADO / NO ENCONTRADO).
'   3) ConsolidarArqueo  : ENCONTRADO -> se agrega a CUSTODIA; NO ENCONTRADO -> queda en INCIDENCIAS.
'   4) ProcesarBajas     : en BAJAS se elige el motivo de lo que la bitácora no explica y pasa a HISTORIAL BAJAS.
'   5) CerrarMes         : aplica a CUSTODIA las incorporaciones, reingresos y prórrogas firmes de la bitácora, archiva sus filas y guarda el histórico mensual.
'   +) INCIDENCIAS PARA GARANTÍAS (v6.5): ArmarFundamentos · RevisarIncidencias · PrepararCorreoGarantias · MarcarEnviadaGarantias
'   +) ImprimirPorArquear: lista de arqueo físico lista para imprimir (Carta horizontal), SIEMPRE ordenada por folio.
'
' Reglas de oro
'   - La GLOBAL nunca se modifica: solo se usa para cruzar.
'   - El cruce es SIEMPRE por folio normalizado (647420 = "647420" = " 0647420 ").
'   - CUSTODIA = lo que hay en las cajas fuertes: sale al registrar el correo (devolución, cobro, otros, prórroga) y entra con CerrarMes o ConsolidarArqueo.
'   - Antes de cargar, consolidar o dar de baja se guarda un respaldo en la
'     carpeta "Respaldos" (junto al archivo). Si el respaldo falla, NO se sigue.
'
' Formato esperado de Contabilidad: una hoja cuyo nombre trae la fecha de corte
' (ej. 10_4959_20261130_063605), encabezados en la fila 1, columnas A:Q:
' C.F, T, Docto., Emisor, R.U.T., DV, Deudor Garantia, F.Inicio, F.Término,
' C.Costo, Glosa, Folio, Es, Ref., Moneda, Monto Origen, Monto en pesos.
' Las columnas se reconocen por NOMBRE de encabezado, no por posición.
'
' Compatible con Excel de 32 y 64 bits (no usa llamadas a la API de Windows).
' Requiere Windows (usa Scripting.Dictionary).
'==============================================================================

Public Const VERSION_MACRO As String = "6.5.6"
Private Const CLAVE As String = "tesoreria"        ' clave de protección de hojas
Private Const TIT As String = "Control de Custodia"

' --- Nombres de hojas
Private Const H_INICIO As String = "INICIO"
Private Const H_GLOBAL As String = "GLOBAL"
Private Const H_CUST As String = "CUSTODIA"
Private Const H_ARQ As String = "POR ARQUEAR"
Private Const H_INC As String = "INCIDENCIAS"
Private Const H_BAJ As String = "BAJAS"
Private Const H_HIST As String = "HISTORIAL BAJAS"
Private Const H_MOV As String = "MOVIMIENTOS"

' --- Estructura común de las hojas de datos
Private Const FILA_CAB As Long = 5                 ' fila de encabezados
Private Const FILA_INI As Long = 6                 ' primera fila de datos
Private Const NDAT As Long = 17                    ' columnas A:Q de Contabilidad
Private Const C_T As Long = 2                    ' T: tipo de documento (codificación del GLOBAL)
Private Const C_DOCTO As Long = 3
Private Const C_RUT As Long = 5
Private Const C_FTERM As Long = 9
Private Const C_FOLIO As Long = 12
Private Const C_ES As Long = 13
Private Const C_MONTO As Long = 17

' --- Columnas propias de cada hoja (después de A:Q)
Private Const C_CUST_FING As Long = 18             ' CUSTODIA: F. Ingreso Custodia
Private Const C_CUST_PER As Long = 19              '            Período ingreso
Private Const C_CUST_OBS As Long = 20              '            Observación
Private Const C_ARQ_ALERTA As Long = 18            ' POR ARQUEAR: Alerta
Private Const C_ARQ_RES As Long = 19               '              RESULTADO
Private Const C_ARQ_OBS As Long = 20               '              Observación
Private Const C_INC_DETALLE As Long = 18           ' INCIDENCIAS: Incidencia
Private Const C_INC_PERDET As Long = 19            '              Período detectado
Private Const C_INC_PERREV As Long = 20            '              Último período revisado
Private Const C_INC_ESTADO As Long = 21            '              Estado
Private Const C_BAJ_FING As Long = 18              ' BAJAS: F. Ingreso Custodia
Private Const C_BAJ_PER As Long = 19               '        Período ingreso
Private Const C_BAJ_ALERTA As Long = 20            '        Alerta
Private Const C_BAJ_ACCION As Long = 21            '        ACCIÓN (motivo)
Private Const C_BAJ_OBS As Long = 22               '        Observación
Private Const C_HIST_FBAJA As Long = 20            ' HISTORIAL BAJAS: Fecha baja
Private Const C_HIST_PERBAJA As Long = 21          '                  Período baja
Private Const C_HIST_MOTIVO As Long = 22           '                  Motivo
Private Const C_HIST_OBS As Long = 23              '                  Observación
Private Const M_FECHA As Long = 1                  ' MOVIMIENTOS: Fecha del documento (correo de Garantías)
Private Const M_TIPO As Long = 2                   '              Tipo (INCORPORACIÓN / DEVOLUCIÓN / COBRO / PRÓRROGA / REINGRESO / OTRA SALIDA)
Private Const M_NDOC As Long = 3                   '              N° de documento de Garantías
Private Const M_FOLIO As Long = 4                  '              Folio
Private Const M_REEMPLAZA As Long = 5              '              Reemplaza a (folio antiguo, solo PRÓRROGA)
Private Const M_RUTCORREO As Long = 6              '              RUT del correo (opcional: se compara con el del folio)
Private Const M_FRETIRO As Long = 7                '              Fecha de retiro
Private Const M_RETIRA As Long = 8                 '              Retira: nombre
Private Const M_RETIRARUT As Long = 9              '              Retira: RUT
Private Const M_OBS As Long = 10                   '              Observación
Private Const M_ESTADO As Long = 11                '              Estado (lo escribe la macro)
Private Const M_AVISO As Long = 12                 '              Aviso / error (lo escribe la macro)
Private Const M_DOC As Long = 13                   '              Documento: emisor · deudor · monto (lo escribe la macro)
Private Const M_GLOBAL As Long = 14                '              Frente a la GLOBAL (lo escribe la macro)
Private Const M_CIERRE As Long = 15                '              Cerrado en (lo escribe CerrarMes)

' --- Ancho (en columnas) de cada hoja
Private Const NC_CUST As Long = 20
Private Const NC_ARQ As Long = 20
Private Const NC_INC As Long = 21
Private Const NC_BAJ As Long = 22
Private Const NC_HIST As Long = 23
Private Const NC_MOV As Long = 15
Private Const C_INC_FUND As Long = 22              ' INCIDENCIAS: Fundamento (lo arma la macro; se puede editar)
Private Const C_INC_SOLIC As Long = 23             '              Solicitud a Garantías (propuesta; se puede editar)
Private Const C_INC_LISTA As Long = 24             '              ¿Lista para enviar? (LISTA / FALTA: ...)
Private Const C_INC_ENVIADA As Long = 25           '              Enviada a Garantías (fecha)
Private Const C_INC_RESP As Long = 26              '              Respuesta de Garantías (se escribe a mano)
Private Const NC_INC_EXT As Long = 26              ' INCIDENCIAS completa A:Z (Leer y Escribir siguen usando solo A:U)
Private Const MIN_TEXTO_INC As Long = 15           ' un Fundamento o una Solicitud escritos tienen al menos 15 letras (un "." o un "-" cuenta como vacío)
Private Const CELDA_PARA As String = "G4"          ' INCIDENCIAS: correo(s) de Garantías (separados por ;)
Private Const CORREO_SALUDO As String = "Estimados:"
Private Const CORREO_FIRMA As String = "Saludos cordiales,<br>Tesorería SERVIU Metropolitano"
Private gUltPeriodoInforme As String               ' arqueo del último correo preparado (MARCAR COMO ENVIADA lo reutiliza)
Private Const H_PDEV As String = "PARA DEVOLUCIÓN"   ' hoja: boletas fuera de custodia, esperando al cliente (archivadores por RUT)
Private Const H_INF As String = "INFORMES"          ' hoja: cifras e indicadores
Private Const NC_PDEV As Long = 24                  ' PARA DEVOLUCIÓN: A:T = igual que CUSTODIA · U N° devolución · V Tipo · W Fecha del correo · X Observación
Private Const C_PD_NDEV As Long = 21
Private Const C_PD_TIPO As Long = 22
Private Const C_PD_FECHA As Long = 23
Private Const C_PD_OBS As Long = 24
Private Const V_CALIDAD As String = "H6"           ' ENTREGAR: en calidad de (titular / representante / apoderado)
Private Const INF_HOY As Long = 7                   ' INFORMES: primera fila de cada tabla
Private Const INF_PROD As Long = 17
Private Const INF_VENC As Long = 29
Private Const INF_MOT As Long = 39
Private Const INF_EMI As Long = 48
Private Const INF_DEU As Long = 61
Private Const INF_RUT As Long = 74
Private Const INF_HIS As Long = 87
Private Const INF_HIS_N As Long = 24                ' filas del histórico mensual
Private Const MOV_CAB As Long = 9                   ' MOVIMIENTOS (bitácora de solo lectura): fila de encabezados
Private Const MOV_INI As Long = 10                  '              primera fila de la bitácora
Private Const MOV_CNT As Long = 6                   '              fila de los contadores del mes
Private Const MOV_LINEA As String = "A7"            '              línea de estado y mensajes
Private Const FILA_MAX_MOV As Long = 6000           '              última fila con validaciones
Private Const TXT_NOEXISTE As String = "No está en CUSTODIA, GLOBAL ni historial: revisa el número"
Private Const K_SIG As String = "B10"                ' INICIO: SIGUIENTE PASO
Private Const K_PASO1 As String = "H25"             '         estado del paso 1 (bajo su botón)
Private Const K_PASO2 As String = "H28"
Private Const K_PASO3 As String = "H31"
Private Const K_PASO4 As String = "H34"
Private Const K_PASO5 As String = "H37"
Private Const H_VENT As String = "ENTREGAR"
Private Const H_REG As String = "REGISTRAR"
Private Const R_TIPO As String = "B5"               ' REGISTRAR: tipo de correo
Private Const TIPOS_CORREO As String = "INCORPORACIÓN,DEVOLUCIÓN,COBRO,PRÓRROGA,REINGRESO,OTROS"   ' lista de REGISTRAR!B5 (v6.5.3: INGRESO pasó a INCORPORACIÓN)
Private Const R_NDOC As String = "D5"               '            N° del documento de Garantías
Private Const R_FECHA As String = "F5"              '            fecha del correo
Private Const R_AYUDA As String = "A6"              '            pista según el tipo
Private Const R_MSG As String = "A7"                '            mensaje
Private Const R_INI As Long = 10                    '            primera fila de folios (columnas A:C las escribe el usuario; D:J la planilla)
Private Const R_MAX As Long = 209                   '            última fila de folios
Private Const V_BUSCA As String = "B5"              ' ENTREGAR: RUT de la empresa, folio o N° de documento
Private Const V_NOM As String = "B6"                '           quien retira: nombre
Private Const V_RRUT As String = "D6"               '           quien retira: RUT
Private Const V_FECHA As String = "F6"              '           fecha de retiro
Private Const V_MSG As String = "C5"                '           mensaje
Private Const V_INI As Long = 9                     '           primera fila de la lista
Private Const V_MAX As Long = 308                   '           última fila de la lista

' --- Celdas de indicadores en INICIO
Private Const K_PERIODO As String = "Q2"
Private Const K_PERIODO_SUB As String = "Q3"
Private Const K_GLOBAL As String = "B6"
Private Const K_GLOBAL_SUB As String = "B7"
Private Const K_CUST As String = "E6"
Private Const K_CUST_SUB As String = "E7"
Private Const K_PDEV As String = "H6"
Private Const K_PDEV_SUB As String = "H7"
Private Const K_SAL As String = "K6"
Private Const K_SAL_SUB As String = "K7"
Private Const K_ARQ As String = "N6"
Private Const K_ARQ_SUB As String = "N7"
Private Const K_INC As String = "Q6"
Private Const K_INC_SUB As String = "Q7"
Private Const K_BAJ As String = "T6"
Private Const K_BAJ_SUB As String = "T7"
Private Const K_CUADRA As String = "B9"
Private Const K_CUADRA_OK As String = "T9"
Private Const K_MOV As String = "B17"             ' línea de estado de la bitácora (portada)

' --- Otras constantes
Private Const NOMBRE_CORTE As String = "FechaCorteGlobal"   ' nombre oculto del libro con la fecha de corte
Private Const VENCIDA_INCLUYE_CORTE As Boolean = True       ' True: F.Término <= corte es VENCIDA; False: solo <
Private Const MAX_FOLIOS_ALERTA As Long = 3                 ' folios que se listan en las alertas de refoliado
Private Const MAX_FILAS_BORRAR As Long = 150                ' si salen de CUSTODIA hasta estas boletas se borran solo sus filas; si salen más, se reescribe la hoja
Private Const RESPALDO_CADA_REGISTRO As Boolean = False     ' False: REGISTRAR y ENTREGAR guardan UN respaldo por día de trabajo (el libro pesa ~30 MB y copiarlo tarda). True: uno en cada registro
Private Const TRAMO As Long = 2000                          ' filas por tramo de escritura
Private Const HOJA_IMPRESION As String = "_IMPRESION"       ' hoja temporal de ImprimirPorArquear
Private Const FILAS_POR_HOJA As Long = 16                   ' estimación de filas por página impresa
Private Const FILAS_AVISO_IMPRESION As Long = 1000          ' sobre esta cantidad se pide confirmar antes de imprimir

' --- Bitácora: estados de un folio, textos y resultados del motor (AnalizarBitacora)
Private Const E_EN As String = "EN"                ' en CUSTODIA, sin movimientos
Private Const E_NUEVO As String = "NUEVO"          ' incorporado en la bitácora (aún no está en CUSTODIA)
Private Const E_PDEV As String = "PDEV"            ' PARA DEVOLUCIÓN: fuera de custodia, esperando al cliente
Private Const E_SALIO As String = "SALIO"          ' salió de custodia en esta lista (cobro u otros)
Private Const E_REING As String = "REING"          ' vuelve a custodia desde el historial
Private Const E_HIST As String = "HIST"            ' salió antes (está en HISTORIAL BAJAS)
Private Const E_NO As String = "NO"                ' no se conoce
Private Const ESTADO_PEND As String = "Para devolución"
Private Const ESTADO_RET As String = "Retirada"
Private mN As Long                                 ' filas leídas de MOVIMIENTOS
Private mA As Variant                              ' contenido de MOVIMIENTOS (A:O)
Private mRes() As Variant                          ' resultados que van a las columnas K:N
Private mAcc() As String                           ' qué hace la planilla con cada fila (ADD, READD, PRO al cerrar el mes; PDEV, COBR, OTRO, BACKP, PRL al registrar)
Private mFecha() As Double                         ' fecha del documento de cada fila
Private mFol() As String                           ' folio normalizado de cada fila
Private mAnt() As String                           ' folio antiguo (prórroga)
Private mTip() As String                           ' tipo normalizado de cada fila
Private mPar() As Long                             ' pareja (salida anulada <-> reingreso)
Private mCod() As Long                             ' resultado frente a la GLOBAL de cada fila (1 OK, 2 REVISAR, 3 ESPERADO)
Private mHer() As Boolean                          ' datos que la fila heredó de la de arriba (fecha, tipo, N°)
Private mEF As Object                              ' folio -> estado final dentro de la bitácora (solo filas válidas y abiertas)
Private mBase As Object                            ' folio -> estado inicial (EN / HIST / NO)
Private mFF As Object                              ' folio -> fecha del movimiento que lo dejó en su estado final
Private mdP As Object                              ' folios que están en la hoja PARA DEVOLUCIÓN
Private mSalFila As Object                         ' folio -> fila de la bitácora con su salida (pendiente, retirada o adjunta)
Private mNIng As Long, mNSal As Long, mNPro As Long, mNRei As Long, mNPend As Long, mNRet As Long
Private mNErr As Long, mNAb As Long, mNCerr As Long
Private mMovOk As Long, mMovRev As Long, mMovEsp As Long    ' resultado frente a la GLOBAL
Private mExplIng As Long, mExplSal As Long, mExplPd As Long   ' lo que la bitácora y PARA DEVOLUCIÓN explicaron en el último cruce
Private cN As Long, cRetira As String, cRRut As String, cCalidad As String, cFecha As Double   ' comprobante de la última entrega
Private cFolio() As String, cDoc() As String, cNdev() As String, cMonto() As Double
Private mNH As Long                                ' filas reales de MOVIMIENTOS que leyó el motor (sin las de prueba)
Private mExtra As Variant                          ' filas de prueba (A:J) que el motor suma al final sin escribirlas en la hoja
Private mNE As Long                                ' cuántas filas de prueba hay (el motor las usa una sola vez)
Private rN As Long                                 ' REGISTRAR: filas escritas en la hoja
Private rFilaH() As Long                           '            fila de la hoja de cada una
Private rFil() As Variant                          '            fila de bitácora (A:J) de cada una
Private rK() As String                             '            folio normalizado de cada una
Private rOut() As Variant                          '            D:J de cada una (emisor, deudor, RUT, monto, estado hoy, qué pasará, resultado)
Private rOk() As Long                              '            0 = con error, 1 = correcta, 2 = correcta con aviso
Private rTipo As String, rFecha As Double          '            tipo y fecha del encabezado

' --- Ganchos para el arnés de pruebas automáticas (en uso normal quedan inactivos)
Public gModoPrueba As Boolean          ' True: sin cuadros de diálogo (solo lo activa modPruebas)
Public gPruebaArchivo As String        ' archivo que "elige" el usuario
Public gPruebaPeriodo As String        ' período que "escribe" el usuario ("" = el propuesto)
Public gPruebaTexto As String          ' folio que "escribe" el usuario en BuscarFolio
Public gPruebaRespuesta As Long        ' respuesta a preguntas Sí/No (0 = Sí)
Public gUltimoMensaje As String        ' último mensaje mostrado (para las pruebas)
Public gUltimoRespaldo As String       ' ruta del último respaldo creado
Public gRespDia As Double             ' fecha (día) del último respaldo hecho por REGISTRAR o ENTREGAR
Private mTUlt As Double, mTSum As Double, mTEtapas As String   ' cronómetro por etapas (se muestra al terminar REGISTRAR)
Private avisosInstal As String                 ' v6.5.6: pasos de presentación que Excel no aceptó al instalar INCIDENCIAS (no detienen nada)
Public gPruebaPdf As String            ' si no está vacío, ImprimirPorArquear exporta a este PDF en vez de abrir la vista previa

'==============================================================================
' APERTURA DEL LIBRO (la llama ThisWorkbook.Workbook_Open)
'==============================================================================
Public Sub AlAbrir()
    Dim t0 As Double, t As Double
    On Error Resume Next
    t0 = Timer
    Application.ScreenUpdating = False             ' al abrir no hay nada que dibujar mientras se protegen las 12 hojas (sin repintar)
    BorrarHojaImpresion                            ' por si una impresión anterior quedó a medias
    ProtegerTodas                                  ' UserInterfaceOnly no se guarda en el archivo: se reaplica
    AsegurarTipoIncorporacion                      ' v6.5.3: la lista de Tipo de REGISTRAR dice INCORPORACIÓN (libros anteriores: se actualiza sola)
    AsegurarBotonImprimirBajas                     ' v6.5.4: botón IMPRIMIR BAJAS en la hoja BAJAS (libros anteriores: se agrega solo)
    InstalarIncidenciasAlAbrir                     ' v6.5.5/v6.5.6: columnas V:Z y botones de INCIDENCIAS en libros anteriores a la v6.5 (con copia de seguridad y comprobación)
    Application.EnableEvents = True                ' las hojas REGISTRAR y ENTREGAR usan un evento para mostrar los datos del folio
    Application.Goto Hoja(H_INICIO).Range("A1"), True
    Application.ScreenUpdating = True
    t = Timer - t0
    If t < 0 Then t = t + 86400
    Application.StatusBar = "Libro listo · las macros de apertura tardaron " & Format(t, "0.0") & " s"
End Sub

' v6.5.3: el tipo de correo que antes se llamaba INGRESO se llama INCORPORACIÓN (el correo de Garantías es «INC N° …»).
' En libros anteriores cambia la lista desplegable de REGISTRAR!B5 y el título de la tarjeta de MOVIMIENTOS. No toca ningún dato: los movimientos
' antiguos que dicen INGRESO se siguen entendiendo igual. Se ejecuta sola al abrir el libro y se puede repetir sin riesgo.
Private Sub AsegurarTipoIncorporacion()
    Dim ws As Worksheet, f As String, tipoAct As String
    On Error Resume Next
    Set ws = Nothing
    Set ws = Hoja(H_REG)
    If Not ws Is Nothing Then
        f = ""
        f = ws.Range(R_TIPO).Validation.Formula1
        Err.Clear
        If InStr(1, f, "INCORPORACI", vbTextCompare) = 0 Then
            Desproteger ws
            tipoAct = UCase$(Txt(ws.Range(R_TIPO).Value2))
            With ws.Range(R_TIPO).Validation
                .Delete
                .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=TIPOS_CORREO
                .IgnoreBlank = True
                .InCellDropdown = True
                .InputTitle = "Tipo de correo"
                .InputMessage = "INCORPORACIÓN: llega a custodia · DEVOLUCIÓN: sale, queda PARA DEVOLUCIÓN · COBRO: sale ENVIADA A COBRO · PRÓRROGA: entra el nuevo y sale el antiguo · REINGRESO: vuelve a custodia · OTROS: caso puntual (Observación obligatoria)"
                .ErrorTitle = "Tipo"
                .ErrorMessage = "Elige un tipo de la lista: INCORPORACIÓN, DEVOLUCIÓN, COBRO, PRÓRROGA, REINGRESO u OTROS."
            End With
            If tipoAct = "INGRESO" Then ws.Range(R_TIPO).Value2 = "INCORPORACIÓN"
            Proteger ws
        End If
    End If
    Err.Clear
    Set ws = Nothing
    Set ws = Hoja(H_MOV)
    If Not ws Is Nothing Then
        If Txt(ws.Range("A5").Value2) = "Ingresos por aplicar" Then
            Desproteger ws
            ws.Range("A5").Value2 = "Incorporaciones por aplicar"
            Proteger ws
        End If
    End If
End Sub

'==============================================================================
' PASO 1 - CARGAR BASE GLOBAL DEL MES Y CRUZAR POR FOLIO
'==============================================================================
Public Sub CargarGlobal()
    Dim archivo As String, periodo As String, sugerido As String, nombreArchivo As String, nombreHoja As String
    Dim corteAsumido As Boolean, yaAbierto As Boolean, wbX As Workbook
    Dim wbO As Workbook, wsO As Worksheet, wsF As Worksheet
    Dim filaCab As Long, ultF As Long, ultC As Long
    Dim mapa() As Long, faltan As String
    Dim colFolio As Variant, colDocto As Variant, colRut As Variant, col As Variant
    Dim sal() As Variant, idx() As Long
    Dim r As Long, j As Long, n As Long, nTot As Long, nDup As Long, nIgn As Long
    Dim k As String, vistos As Object
    Dim nV As Long, nS As Long, mTot As Double
    Dim corte As Double, ordenOK As Boolean
    Dim nArq As Long, nPrev As Long, nRef As Long, nOk As Long, nBaj As Long, nPierde As Long, nSal As Long
    Dim etapa As String, t0 As Double, rutaResp As String, msgErr As String, numErr As Long

    On Error GoTo Fallo
    etapa = "eligiendo el archivo"
    archivo = PedirArchivo()
    If archivo = "" Then Exit Sub

    nombreArchivo = Mid$(archivo, InStrRev(archivo, "\") + 1)
    sugerido = PeriodoDesdeNombre(nombreArchivo)
    If sugerido = "" Then sugerido = NombreMes(DateAdd("m", -1, Date))
    periodo = PedirPeriodo(sugerido)
    If periodo = "" Then Exit Sub

    t0 = Timer
    Acelerar True

    ' --- Abrir el archivo de Contabilidad (solo lectura) y ubicar la fila de encabezados
    etapa = "abriendo el archivo de Contabilidad"
    If LCase$(archivo) = LCase$(ThisWorkbook.FullName) Then
        Acelerar False
        Msj "Elegiste este mismo libro de control." & vbCrLf & _
            "Selecciona el archivo que envía Contabilidad (por ejemplo ""Vigentes_y_Sin_Certificar_...xlsx"").", vbExclamation, TIT
        Exit Sub
    End If
    For Each wbX In Workbooks                          ' si ya está abierto, se usa tal cual y NO se cierra al terminar
        If LCase$(wbX.FullName) = LCase$(archivo) Then
            Set wbO = wbX
            yaAbierto = True
            Exit For
        End If
    Next wbX
    If wbO Is Nothing Then Set wbO = Workbooks.Open(Filename:=archivo, UpdateLinks:=0, ReadOnly:=True, Local:=True)
    For Each wsO In wbO.Worksheets
        filaCab = BuscarCabecera(wsO)
        If filaCab > 0 Then
            Set wsF = wsO
            Exit For
        End If
    Next wsO
    If wsF Is Nothing Then
        CerrarOrigen wbO, yaAbierto
        Acelerar False
        Msj "No encontré una columna llamada 'Folio' en las primeras 30 filas del archivo." & vbCrLf & _
            "Revisa que sea la BASE GLOBAL de Contabilidad.", vbCritical, "Archivo no reconocido"
        Exit Sub
    End If
    nombreHoja = wsF.Name

    ' --- Mapear columnas por nombre de encabezado (no por posición)
    etapa = "leyendo los encabezados"
    ultC = wsF.Cells(filaCab, wsF.Columns.Count).End(xlToLeft).Column
    If ultC < 2 Then ultC = 2
    If ultC > 200 Then ultC = 200
    mapa = MapearColumnas(wsF, filaCab, ultC, faltan)
    corte = CorteDesdeNombre(nombreHoja)
    ordenOK = (filaCab = 1)
    For j = 1 To NDAT
        If mapa(j) <> j Then ordenOK = False
    Next j
    If mapa(C_FOLIO) = 0 Or mapa(C_DOCTO) = 0 Or mapa(C_RUT) = 0 Then
        CerrarOrigen wbO, yaAbierto
        Acelerar False
        Msj "Al archivo le faltan columnas obligatorias (Folio, Docto. y R.U.T.)." & vbCrLf & vbCrLf & _
            "Columnas no encontradas:" & vbCrLf & faltan, vbCritical, "Archivo incompleto"
        Exit Sub
    End If

    etapa = "buscando la última fila con folio"
    ultF = UltimaConDato(wsF, mapa(C_FOLIO))
    If ultF <= filaCab Then
        CerrarOrigen wbO, yaAbierto
        Acelerar False
        Msj "El archivo no tiene documentos bajo los encabezados.", vbCritical, "Archivo vacío"
        Exit Sub
    End If

    ' --- Folios válidos: numéricos, con Docto o RUT, sin repetidos (se ignoran totales o notas)
    etapa = "leyendo folios"
    colFolio = LeerColumna(wsF, mapa(C_FOLIO), filaCab + 1, ultF)
    colDocto = LeerColumna(wsF, mapa(C_DOCTO), filaCab + 1, ultF)
    colRut = LeerColumna(wsF, mapa(C_RUT), filaCab + 1, ultF)
    nTot = UBound(colFolio, 1)
    ReDim idx(1 To nTot)
    Set vistos = NuevoDic()
    For r = 1 To nTot
        k = KeyFolio(colFolio(r, 1))
        If Not EsFolioNumerico(k) Then
            If Txt(colFolio(r, 1)) <> "" Then nIgn = nIgn + 1         ' texto o nota (ej. "TOTAL")
        ElseIf Txt(colDocto(r, 1)) = "" And Txt(colRut(r, 1)) = "" Then
            nIgn = nIgn + 1                                            ' fila de totales con número en Folio
        ElseIf vistos.Exists(k) Then
            nDup = nDup + 1
        Else
            vistos.Add k, 1
            n = n + 1
            idx(n) = r
        End If
    Next r
    colFolio = Empty: colDocto = Empty: colRut = Empty
    If n = 0 Then
        CerrarOrigen wbO, yaAbierto
        Acelerar False
        Msj "No encontré folios numéricos en el archivo.", vbCritical, "Archivo vacío"
        Exit Sub
    End If

    ' --- Pasar a la estructura estándar (A:Q), leyendo columna por columna
    etapa = "copiando las columnas"
    ReDim sal(1 To n, 1 To NDAT)
    For j = 1 To NDAT
        If mapa(j) > 0 Then
            col = LeerColumna(wsF, mapa(j), filaCab + 1, ultF)
            For r = 1 To n
                sal(r, j) = col(idx(r), 1)
            Next r
            col = Empty
        End If
    Next j
    Erase idx
    CerrarOrigen wbO, yaAbierto
    Set wbO = Nothing

    For r = 1 To n
        sal(r, C_FOLIO) = Val(KeyFolio(sal(r, C_FOLIO)))               ' el folio queda siempre numérico
        Select Case UCase$(Txt(sal(r, C_ES)))
            Case "V": nV = nV + 1
            Case "S": nS = nS + 1
        End Select
        mTot = mTot + Num(sal(r, C_MONTO))
    Next r

    ' --- Marcas pendientes que no podrían conservarse con esta nueva base
    etapa = "revisando las marcas pendientes"
    nPierde = MarcasQueSePierden(vistos)
    If nPierde > 0 Then
        Acelerar False
        If Msj("Hay " & nPierde & " marca(s) pendiente(s) (RESULTADO / ACCIÓN / observaciones) de folios que" & vbCrLf & _
               "con la nueva base ya no corresponden (no vienen en la GLOBAL o cambiaron de situación)." & vbCrLf & vbCrLf & _
               "Esas marcas se perderán. ¿Quieres continuar con la carga?", vbQuestion + vbYesNo + vbDefaultButton2, _
               "Paso 1 · Marcas pendientes") = vbNo Then Exit Sub
        Acelerar True
    End If

    ' --- Respaldo antes de reemplazar la GLOBAL (si falla, no se sigue)
    etapa = "guardando el respaldo"
    If Not Respaldo("antes_cargar", rutaResp) Then
        Acelerar False
        Exit Sub
    End If

    ' --- Escribir GLOBAL, período y fecha de corte
    etapa = "escribiendo la hoja GLOBAL"
    Desproteger Hoja(H_GLOBAL)
    Escribir Hoja(H_GLOBAL), sal, n, NDAT
    Erase sal
    Proteger Hoja(H_GLOBAL)
    If corte = 0 Then                                  ' el nombre de la hoja no trae fecha: se usa la de hoy
        corte = CDbl(Date)
        corteAsumido = True
    End If
    GuardarFechaCorte corte
    Desproteger Hoja(H_INICIO)
    Hoja(H_INICIO).Range(K_PERIODO).Value = periodo
    Hoja(H_INICIO).Range(K_PERIODO_SUB).Value = "Corte " & Format(corte, "dd-mm-yyyy")
    Proteger Hoja(H_INICIO)

    ' --- Cruces
    etapa = "cruzando GLOBAL contra CUSTODIA"
    CruzarPorArquear nArq, nPrev, nRef, nOk, nSal
    etapa = "generando las alertas de BAJAS"
    CruzarBajas nBaj
    etapa = "actualizando los indicadores"
    ActualizarIndicadores
    Acelerar False

    Msj "BASE GLOBAL " & periodo & " (corte " & Format(corte, "dd-mm-yyyy") & ") cargada." & vbCrLf & _
        IIf(corteAsumido, "OJO: el nombre de la hoja no trae fecha; se usó la de hoy para la alerta VENCIDA." & vbCrLf, "") & _
        IIf(ordenOK, "Formato de Contabilidad reconocido (A:Q).", "Columnas en otro orden: se reconocieron por nombre.") & vbCrLf & vbCrLf & _
        "Control de la base recibida:" & vbCrLf & _
        "   • Documentos: " & FmtMiles(n) & "  (Vigentes V: " & FmtMiles(nV) & "  ·  Sin certificar S: " & FmtMiles(nS) & ")" & vbCrLf & _
        "   • Monto en pesos: $ " & FmtMiles(mTot) & vbCrLf & vbCrLf & _
        "Cruce por folio contra CUSTODIA:" & vbCrLf & _
        "   • Ya en custodia: " & FmtMiles(nOk) & vbCrLf & _
        IIf(mExplIng > 0, "   • Incorporaciones explicadas por la bitácora (no hay que buscarlas): " & mExplIng & vbCrLf, "") & _
        IIf(mExplPd > 0, "   • PARA DEVOLUCIÓN que Contabilidad aún informa (no hay que buscarlas): " & mExplPd & vbCrLf, "") & _
        IIf(nSal > 0, "   • Salidas ya registradas que Contabilidad aún informa: " & nSal & vbCrLf, "") & _
        "   • POR ARQUEAR: " & FmtMiles(nArq) & vbCrLf & _
        "        - incidencias de meses anteriores: " & FmtMiles(nPrev) & vbCrLf & _
        "        - posibles refoliados: " & FmtMiles(nRef) & vbCrLf & _
        "   • Alertas de BAJA (en custodia, ya no vienen en GLOBAL): " & FmtMiles(nBaj) & _
        IIf(mExplSal > 0, "  (+ " & mExplSal & " explicadas por la bitácora)", "") & _
        IIf(mMovOk + mMovRev + mMovEsp > 0, vbCrLf & vbCrLf & "Bitácora frente a esta GLOBAL: " & mMovOk & " OK · " & _
            mMovRev & " por revisar · " & mMovEsp & " esperados (posteriores al corte)", "") & _
        IIf(nDup > 0, vbCrLf & vbCrLf & "Atención: " & nDup & " folio(s) venían repetidos en el archivo (se cargó uno).", "") & _
        IIf(nIgn > 0, vbCrLf & "Se ignoraron " & nIgn & " fila(s) sin folio numérico (totales o notas).", "") & _
        IIf(faltan <> "", vbCrLf & vbCrLf & "Columnas no encontradas (quedan en blanco):" & vbCrLf & faltan, "") & _
        vbCrLf & vbCrLf & "Respaldo: " & Mid$(rutaResp, InStrRev(rutaResp, "\") + 1) & vbCrLf & _
        "Tiempo: " & Format(Timer - t0, "0.0") & " s", _
        vbInformation, "Paso 1 completado · v" & VERSION_MACRO
    Application.Goto Hoja(H_INICIO).Range("A1"), True
    Exit Sub

Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    If Not wbO Is Nothing Then CerrarOrigen wbO, yaAbierto
    Acelerar False
    ProtegerTodas
    Msj "No se pudo cargar la BASE GLOBAL." & vbCrLf & vbCrLf & _
        "Paso en que falló: " & etapa & vbCrLf & _
        "Detalle: (" & numErr & ") " & msgErr & vbCrLf & vbCrLf & _
        IIf(rutaResp <> "", "Respaldo previo: " & rutaResp & vbCrLf, "") & _
        "Sugerencia: cierra los demás libros de Excel abiertos y vuelve a intentarlo.", _
        vbCritical, "Error · v" & VERSION_MACRO
End Sub

'==============================================================================
' PASO 3 - CONSOLIDAR ARQUEO
'==============================================================================
Public Sub ConsolidarArqueo()
    Dim wsA As Worksheet, wsC As Worksheet, wsI As Worksheet
    Dim a As Variant, inc As Variant, periodo As String
    Dim nA As Long, nI As Long, r As Long, j As Long, idx As Long, k As String, obs As String
    Dim nEnc As Long, nNo As Long, nPend As Long, nOtros As Long
    Dim nAddC As Long, nNewI As Long, nRest As Long, nRes As Long, nBaj As Long
    Dim addC() As Variant, newI() As Variant, rest() As Variant
    Dim dC As Object, dInc As Object
    Dim etapa As String, rutaResp As String, t0 As Double, msgErr As String, numErr As Long

    On Error GoTo Fallo
    etapa = "revisando el período cargado"
    periodo = PeriodoActual()
    If periodo = "" Then
        Msj "Primero carga la BASE GLOBAL del mes (Paso 1).", vbExclamation, TIT
        Exit Sub
    End If

    Set wsA = Hoja(H_ARQ): Set wsC = Hoja(H_CUST): Set wsI = Hoja(H_INC)
    etapa = "leyendo las marcas de POR ARQUEAR"
    nA = NumFilas(wsA)
    If nA = 0 Then
        Msj "No hay documentos en POR ARQUEAR.", vbInformation, TIT
        Exit Sub
    End If
    a = Leer(wsA, NC_ARQ)
    For r = 1 To nA
        Select Case UCase$(Txt(a(r, C_ARQ_RES)))
            Case "ENCONTRADO": nEnc = nEnc + 1
            Case "NO ENCONTRADO": nNo = nNo + 1
            Case "": nPend = nPend + 1
            Case Else: nOtros = nOtros + 1
        End Select
    Next r
    If nEnc + nNo = 0 Then
        Msj "Aún no has marcado ningún documento." & vbCrLf & _
            "En la hoja POR ARQUEAR elige ENCONTRADO o NO ENCONTRADO en la columna RESULTADO.", vbExclamation, TIT
        Exit Sub
    End If

    If Msj("Se consolidará el arqueo de " & periodo & ":" & vbCrLf & vbCrLf & _
           "   • " & nEnc & " ENCONTRADO(S)  ->  se agregan a CUSTODIA" & vbCrLf & _
           "   • " & nNo & " NO ENCONTRADO(S)  ->  quedan en INCIDENCIAS" & vbCrLf & _
           "   • " & (nPend + nOtros) & " sin marcar  ->  siguen en POR ARQUEAR" & _
           IIf(nOtros > 0, vbCrLf & vbCrLf & "Atención: " & nOtros & " fila(s) tienen en RESULTADO un valor distinto de la lista; se dejarán sin marcar.", "") & _
           vbCrLf & vbCrLf & "¿Confirmas?", vbQuestion + vbYesNo, "Paso 3 · Consolidar arqueo") = vbNo Then Exit Sub

    t0 = Timer
    etapa = "guardando el respaldo"
    If Not Respaldo("antes_consolidar", rutaResp) Then Exit Sub
    Acelerar True

    ' --- Folios ya en CUSTODIA (evita duplicados)
    etapa = "leyendo CUSTODIA"
    Set dC = DicFolios(wsC)

    ' --- Incidencias existentes (folio -> fila dentro del arreglo)
    etapa = "leyendo INCIDENCIAS"
    nI = NumFilas(wsI)
    Set dInc = NuevoDic()
    If nI > 0 Then
        inc = Leer(wsI, NC_INC)
        For r = 1 To nI
            k = KeyFolio(inc(r, C_FOLIO))
            If k <> "" Then
                If Not dInc.Exists(k) Then dInc.Add k, r
            End If
        Next r
    End If

    ' --- Clasificar cada fila de POR ARQUEAR (todo en memoria; aún no se escribe nada)
    etapa = "clasificando los documentos marcados"
    ReDim addC(1 To nA, 1 To NC_CUST)
    ReDim newI(1 To nA, 1 To NC_INC)
    ReDim rest(1 To nA, 1 To NC_ARQ)
    For r = 1 To nA
        k = KeyFolio(a(r, C_FOLIO))
        obs = Txt(a(r, C_ARQ_OBS))
        Select Case UCase$(Txt(a(r, C_ARQ_RES)))
            Case "ENCONTRADO"
                If Not dC.Exists(k) Then
                    nAddC = nAddC + 1
                    For j = 1 To NDAT: addC(nAddC, j) = a(r, j): Next j
                    addC(nAddC, C_CUST_FING) = CDbl(Date)
                    addC(nAddC, C_CUST_PER) = periodo
                    addC(nAddC, C_CUST_OBS) = obs
                    dC.Add k, 0
                End If
                If dInc.Exists(k) Then                          ' incidencia anterior que apareció
                    idx = dInc(k)
                    If idx > 0 Then
                        If UCase$(Txt(inc(idx, C_INC_ESTADO))) <> "RESUELTA" Then nRes = nRes + 1
                        inc(idx, C_INC_PERREV) = periodo
                        inc(idx, C_INC_ESTADO) = "RESUELTA"
                    End If
                End If

            Case "NO ENCONTRADO"
                If dInc.Exists(k) Then                          ' ya era incidencia: se actualiza
                    idx = dInc(k)
                    If idx > 0 Then
                        inc(idx, C_INC_PERREV) = periodo
                        inc(idx, C_INC_ESTADO) = "VIGENTE"
                        If obs <> "" Then inc(idx, C_INC_DETALLE) = Txt(inc(idx, C_INC_DETALLE)) & " | " & periodo & ": " & obs
                    End If
                Else                                            ' incidencia nueva
                    nNewI = nNewI + 1
                    For j = 1 To NDAT: newI(nNewI, j) = a(r, j): Next j
                    newI(nNewI, C_INC_DETALLE) = IIf(obs = "", "NO ENCONTRADO EN ARQUEO", obs)
                    newI(nNewI, C_INC_PERDET) = periodo
                    newI(nNewI, C_INC_PERREV) = periodo
                    newI(nNewI, C_INC_ESTADO) = "VIGENTE"
                    dInc.Add k, 0
                End If

            Case Else                                           ' sin marcar: sigue pendiente
                nRest = nRest + 1
                For j = 1 To NC_ARQ: rest(nRest, j) = a(r, j): Next j
        End Select
    Next r

    ' --- Escribir resultados (CUSTODIA -> INCIDENCIAS -> POR ARQUEAR)
    etapa = "agregando los documentos a CUSTODIA"
    Desproteger wsC
    QuitarFiltros wsC
    If nAddC > 0 Then EscribirBloques wsC, UltimaFila(wsC) + 1, addC, nAddC, NC_CUST
    AplicarFiltro wsC, NC_CUST
    Proteger wsC

    etapa = "actualizando INCIDENCIAS"
    Desproteger wsI
    QuitarFiltros wsI
    If nI > 0 Then EscribirBloques wsI, FILA_INI, inc, nI, NC_INC
    If nNewI > 0 Then EscribirBloques wsI, UltimaFila(wsI) + 1, newI, nNewI, NC_INC
    AplicarFiltro wsI, NC_INC
    Proteger wsI

    etapa = "dejando pendientes en POR ARQUEAR"
    OrdenarMatrizPorFolio rest, nRest, NC_ARQ
    Desproteger wsA
    Escribir wsA, rest, nRest, NC_ARQ
    Proteger wsA

    etapa = "regenerando BAJAS"
    CruzarBajas nBaj
    etapa = "actualizando los indicadores"
    ActualizarIndicadores
    Acelerar False

    Msj "Arqueo consolidado:" & vbCrLf & vbCrLf & _
        "   • Agregados a CUSTODIA: " & nAddC & vbCrLf & _
        "   • Incidencias nuevas: " & nNewI & vbCrLf & _
        "   • Incidencias anteriores resueltas: " & nRes & vbCrLf & _
        "   • Pendientes en POR ARQUEAR: " & nRest & vbCrLf & vbCrLf & _
        "Respaldo: " & rutaResp & vbCrLf & "Tiempo: " & Format(Timer - t0, "0.0") & " s", _
        vbInformation, "Paso 3 completado · v" & VERSION_MACRO
    Application.Goto Hoja(H_INICIO).Range("A1"), True
    Exit Sub

Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    Acelerar False
    ProtegerTodas
    Msj "No se pudo consolidar el arqueo." & vbCrLf & vbCrLf & _
        "Paso en que falló: " & etapa & vbCrLf & _
        "Detalle: (" & numErr & ") " & msgErr & vbCrLf & vbCrLf & _
        IIf(rutaResp <> "", "Para volver atrás abre el respaldo:" & vbCrLf & rutaResp, "No se alcanzó a modificar nada."), _
        vbCritical, "Error · v" & VERSION_MACRO
End Sub

'==============================================================================
' PASO 4 - PROCESAR BAJAS (CUSTODIA -> HISTORIAL BAJAS)
'==============================================================================
Public Sub ProcesarBajas()
    Dim wsB As Worksheet, wsC As Worksheet, wsH As Worksheet
    Dim b As Variant, c As Variant, periodo As String, motivo As String
    Dim nB As Long, nC As Long, r As Long, j As Long, k As String
    Dim nMarc As Long, nKeep As Long, nHist As Long, nRestB As Long, nOtroSinObs As Long, nDesconocido As Long
    Dim nCobro As Long, nDevol As Long, nRefol As Long, nOtro As Long, nCanje As Long, nPror As Long
    Dim keep() As Variant, hist() As Variant, restB() As Variant, dBaja As Object
    Dim etapa As String, rutaResp As String, t0 As Double, msgErr As String, numErr As Long

    On Error GoTo Fallo
    etapa = "leyendo la hoja BAJAS"
    Set wsB = Hoja(H_BAJ): Set wsC = Hoja(H_CUST): Set wsH = Hoja(H_HIST)
    nB = NumFilas(wsB)
    If nB > 0 Then b = Leer(wsB, NC_BAJ)
    For r = 1 To nB
        motivo = MotivoCanonico(b(r, C_BAJ_ACCION))
        If motivo = "" Then
            If Txt(b(r, C_BAJ_ACCION)) <> "" Then nDesconocido = nDesconocido + 1
        Else
            nMarc = nMarc + 1
            Select Case motivo
                Case "COBRO": nCobro = nCobro + 1
                Case "DEVOLUCIÓN": nDevol = nDevol + 1
                Case "REFOLIADO": nRefol = nRefol + 1
                Case "PRÓRROGA": nPror = nPror + 1
                Case "CANJE"
                    nCanje = nCanje + 1
                    If Txt(b(r, C_BAJ_OBS)) = "" Then nOtroSinObs = nOtroSinObs + 1
                Case "OTRO"
                    nOtro = nOtro + 1
                    If Txt(b(r, C_BAJ_OBS)) = "" Then nOtroSinObs = nOtroSinObs + 1
            End Select
        End If
    Next r
    If nMarc = 0 Then
        Msj "No hay documentos con motivo de baja en la columna ACCIÓN de la hoja BAJAS." & vbCrLf & _
            "Elige COBRO, DEVOLUCIÓN, PRÓRROGA, CANJE, REFOLIADO u OTRO en los documentos que quieras dar de baja.", vbExclamation, TIT
        Exit Sub
    End If
    If nOtroSinObs > 0 Then
        Msj nOtroSinObs & " documento(s) tienen motivo OTRO o CANJE sin Observación." & vbCrLf & _
            "Escribe en la columna Observación el detalle (en un CANJE, el folio que la reemplaza) y vuelve a presionar PROCESAR BAJAS." & vbCrLf & _
            "No se movió ningún documento.", vbExclamation, TIT
        Exit Sub
    End If
    If Msj(nMarc & " documento(s) saldrán de CUSTODIA y quedarán en HISTORIAL BAJAS:" & vbCrLf & vbCrLf & _
           "   • COBRO: " & nCobro & vbCrLf & "   • DEVOLUCIÓN: " & nDevol & vbCrLf & _
           "   • CANJE: " & nCanje & vbCrLf & "   • PRÓRROGA: " & nPror & vbCrLf & "   • REFOLIADO: " & nRefol & vbCrLf & "   • OTRO: " & nOtro & _
           IIf(nDesconocido > 0, vbCrLf & vbCrLf & "Atención: " & nDesconocido & " fila(s) tienen en ACCIÓN un valor distinto de la lista; no se procesarán.", "") & _
           vbCrLf & vbCrLf & "Hazlo solo si confirmaste el motivo de cada documento." & vbCrLf & _
           "¿Confirmas?", vbQuestion + vbYesNo + vbDefaultButton2, "Paso 4 · Procesar bajas") = vbNo Then Exit Sub

    t0 = Timer
    etapa = "guardando el respaldo"
    If Not Respaldo("antes_bajas", rutaResp) Then Exit Sub
    Acelerar True
    periodo = PeriodoActual()

    ' --- Armar en memoria: historial, pendientes de BAJAS y CUSTODIA sin los dados de baja
    etapa = "preparando los movimientos"
    Set dBaja = NuevoDic()
    ReDim hist(1 To nB, 1 To NC_HIST)
    ReDim restB(1 To nB, 1 To NC_BAJ)
    For r = 1 To nB
        k = KeyFolio(b(r, C_FOLIO))
        motivo = MotivoCanonico(b(r, C_BAJ_ACCION))
        If motivo <> "" Then
            If Not dBaja.Exists(k) Then dBaja.Add k, r
            nHist = nHist + 1
            For j = 1 To NDAT: hist(nHist, j) = b(r, j): Next j
            hist(nHist, C_BAJ_FING) = b(r, C_BAJ_FING)
            hist(nHist, C_BAJ_PER) = b(r, C_BAJ_PER)
            hist(nHist, C_HIST_FBAJA) = CDbl(Date)
            hist(nHist, C_HIST_PERBAJA) = periodo
            hist(nHist, C_HIST_MOTIVO) = motivo
            hist(nHist, C_HIST_OBS) = b(r, C_BAJ_OBS)
        Else
            nRestB = nRestB + 1
            For j = 1 To NC_BAJ: restB(nRestB, j) = b(r, j): Next j
        End If
    Next r

    nC = NumFilas(wsC)
    If nC = 0 Then Err.Raise vbObjectError + 1, , "CUSTODIA está vacía."
    c = Leer(wsC, NC_CUST)
    ReDim keep(1 To nC, 1 To NC_CUST)
    For r = 1 To nC
        If Not dBaja.Exists(KeyFolio(c(r, C_FOLIO))) Then
            nKeep = nKeep + 1
            For j = 1 To NC_CUST: keep(nKeep, j) = c(r, j): Next j
        End If
    Next r
    If nC - nKeep <> nHist Then
        Err.Raise vbObjectError + 2, , "Los documentos marcados (" & nHist & ") no coinciden con los que salen de CUSTODIA (" & (nC - nKeep) & "). No se modificó nada."
    End If

    ' --- Escribir (HISTORIAL -> CUSTODIA -> BAJAS)
    etapa = "agregando al HISTORIAL BAJAS"
    Desproteger wsH
    QuitarFiltros wsH
    EscribirBloques wsH, UltimaFila(wsH) + 1, hist, nHist, NC_HIST
    AplicarFiltro wsH, NC_HIST
    Proteger wsH

    etapa = "quitando los documentos de CUSTODIA"
    Desproteger wsC
    Escribir wsC, keep, nKeep, NC_CUST
    Proteger wsC

    etapa = "dejando pendientes en BAJAS"
    Desproteger wsB
    Escribir wsB, restB, nRestB, NC_BAJ
    Proteger wsB

    etapa = "actualizando alertas de POR ARQUEAR"
    CruzarPorArquearSilencioso
    etapa = "actualizando los indicadores"
    ActualizarIndicadores
    Acelerar False

    Msj nHist & " documento(s) dados de baja y movidos a HISTORIAL BAJAS." & vbCrLf & _
        "CUSTODIA queda con " & FmtMiles(nKeep) & " documentos." & vbCrLf & vbCrLf & _
        "Respaldo: " & rutaResp & vbCrLf & "Tiempo: " & Format(Timer - t0, "0.0") & " s", _
        vbInformation, "Paso 4 completado · v" & VERSION_MACRO
    Application.Goto Hoja(H_INICIO).Range("A1"), True
    Exit Sub

Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    Acelerar False
    ProtegerTodas
    Msj "No se pudieron procesar las bajas." & vbCrLf & vbCrLf & _
        "Paso en que falló: " & etapa & vbCrLf & _
        "Detalle: (" & numErr & ") " & msgErr & vbCrLf & vbCrLf & _
        IIf(rutaResp <> "", "Para volver atrás abre el respaldo:" & vbCrLf & rutaResp, "No se alcanzó a modificar nada."), _
        vbCritical, "Error · v" & VERSION_MACRO
End Sub

'==============================================================================
' BUSCAR FOLIO EN TODO EL LIBRO (solo lectura: no desprotege ni borra filtros)
'==============================================================================
Public Sub BuscarFolio()
    Dim entrada As String, k As String, hojas As Variant, i As Long
    Dim ws As Worksheet, col As Variant, n As Long, r As Long, fila As Long, nCoin As Long
    Dim msg As String, primera As Range, etapa As String, msgErr As String, numErr As Long

    On Error GoTo Fallo
    etapa = "pidiendo el folio"
    entrada = PedirFolio()
    If entrada = "" Then Exit Sub
    k = KeyFolio(LimpiarFolio(entrada))
    If Not EsFolioNumerico(k) Then
        Msj "El folio debe ser un número (por ejemplo 647420).", vbExclamation, "Buscar folio"
        Exit Sub
    End If

    hojas = Array(H_CUST, H_PDEV, H_ARQ, H_INC, H_BAJ, H_GLOBAL, H_HIST)
    For i = 0 To UBound(hojas)
        etapa = "buscando en " & hojas(i)
        Set ws = Hoja(CStr(hojas(i)))
        n = NumFilas(ws)
        fila = 0: nCoin = 0
        If n > 0 Then
            col = LeerColumna(ws, C_FOLIO, FILA_INI, FILA_INI + n - 1)
            For r = 1 To n
                If KeyFolio(col(r, 1)) = k Then
                    nCoin = nCoin + 1
                    If fila = 0 Then fila = r + FILA_INI - 1
                End If
            Next r
        End If
        If fila > 0 Then
            msg = msg & "   • " & hojas(i) & "  (fila " & fila & ")" & Detalle(ws, fila) & _
                  IIf(nCoin > 1, "  [" & nCoin & " coincidencias]", "") & vbCrLf
            If primera Is Nothing Then Set primera = ws.Cells(fila, C_FOLIO)
        End If
    Next i

    etapa = "buscando en MOVIMIENTOS"                 ' bitácora: el folio va en la columna D (el antiguo de una prórroga, en la E)
    Set ws = Hoja(H_MOV)
    n = UltimaFilaDatos(ws, M_OBS, MOV_INI) - MOV_INI + 1
    If n > 0 Then
        col = ws.Cells(MOV_INI, 1).Resize(n, NC_MOV).Value2
        For r = 1 To n
            If KeyFolio(col(r, M_FOLIO)) = k Or KeyFolio(col(r, M_REEMPLAZA)) = k Then
                msg = msg & "   • MOVIMIENTOS  (fila " & (r + MOV_INI - 1) & ") - " & Txt(col(r, M_TIPO)) & " - " & Txt(col(r, M_ESTADO)) & _
                      IIf(Txt(col(r, M_CIERRE)) <> "", " - cerrado " & Txt(col(r, M_CIERRE)), " - abierto") & vbCrLf
                If primera Is Nothing Then Set primera = ws.Cells(r + MOV_INI - 1, M_FOLIO)
            End If
        Next r
    End If

    If primera Is Nothing Then
        Msj "El folio " & entrada & " no está en ninguna hoja del libro.", vbInformation, "Buscar folio"
    Else
        Msj "Folio " & entrada & " encontrado en:" & vbCrLf & vbCrLf & msg, vbInformation, "Buscar folio"
        etapa = "yendo a la fila"
        If primera.EntireRow.Hidden Then                 ' la fila está oculta por un filtro
            Desproteger primera.Worksheet
            QuitarFiltros primera.Worksheet
            Proteger primera.Worksheet
        End If
        Application.Goto primera, True
    End If
    Exit Sub

Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    ProtegerTodas
    Msj "No se pudo buscar el folio." & vbCrLf & vbCrLf & "Paso en que falló: " & etapa & vbCrLf & _
        "Detalle: (" & numErr & ") " & msgErr, vbCritical, "Error · v" & VERSION_MACRO
End Sub

Private Function Detalle(ws As Worksheet, ByVal fila As Long) As String
    Dim s As String
    s = " - " & Txt(ws.Cells(fila, 7).Value2)                     ' Deudor Garantía
    Select Case ws.Name
        Case H_CUST
            If Txt(ws.Cells(fila, C_CUST_PER).Value2) <> "" Then s = s & " - ingresó: " & Txt(ws.Cells(fila, C_CUST_PER).Value2)
        Case H_ARQ
            s = s & " - resultado: " & IIf(Txt(ws.Cells(fila, C_ARQ_RES).Value2) = "", "sin marcar", Txt(ws.Cells(fila, C_ARQ_RES).Value2))
            If Txt(ws.Cells(fila, C_ARQ_ALERTA).Value2) <> "" Then s = s & " - " & Left$(Txt(ws.Cells(fila, C_ARQ_ALERTA).Value2), 60)
        Case H_INC
            s = s & " - " & Txt(ws.Cells(fila, C_INC_ESTADO).Value2)
        Case H_BAJ
            s = s & " - acción: " & IIf(Txt(ws.Cells(fila, C_BAJ_ACCION).Value2) = "", "sin marcar", Txt(ws.Cells(fila, C_BAJ_ACCION).Value2))
        Case H_GLOBAL
            s = s & " - " & Txt(ws.Cells(fila, C_ES).Value2) & " - $ " & FmtMiles(Num(ws.Cells(fila, C_MONTO).Value2))
        Case H_HIST
            s = s & " - baja: " & Txt(ws.Cells(fila, C_HIST_PERBAJA).Value2) & " (" & Txt(ws.Cells(fila, C_HIST_MOTIVO).Value2) & ")"
    End Select
    Detalle = s
End Function

'==============================================================================
' IMPRIMIR LISTA DE ARQUEO (botón de la hoja POR ARQUEAR)
' Arma una hoja temporal "_IMPRESION" con el formato de impresión (Carta horizontal, solo las columnas
' útiles para buscar el documento físico, encabezado y pie de página), muestra la VISTA PREVIA (desde ahí
' se imprime) y la elimina. No modifica POR ARQUEAR: ni columnas, ni anchos, ni filtros.
' Imprime solo las filas VISIBLES (respeta los filtros) que aún no tienen RESULTADO.
' v6.4: la lista sale SIEMPRE ordenada por folio (de menor a mayor), como están las boletas en las cajas, sea cual sea el
' orden o el filtro de la hoja; y sin Glosa, Ref., Moneda ni Monto en pesos (no sirven para ubicar la boleta).
' Incluye la columna T (tipo de documento, codificación del GLOBAL) justo después del Folio, porque se usa en el arqueo.
'==============================================================================
Public Sub ImprimirPorArquear()
    Dim wsA As Worksheet, wsP As Worksheet, rv As Range, ar As Range
    Dim a As Variant, datos() As Variant, sel() As Long, cab As Variant, anchos As Variant
    Dim nTot As Long, n As Long, nMarc As Long, r As Long, i As Long, ri As Long, u As Long, j As Long
    Dim periodo As String, etapa As String, msgErr As String, numErr As Long, paginas As Long
    Dim v As Variant, rutaPdf As String, alertas() As Long, nAl As Long, clave() As String, ord() As Long

    On Error GoTo Fallo
    etapa = "leyendo POR ARQUEAR"
    Set wsA = Hoja(H_ARQ)
    nTot = NumFilas(wsA)
    If nTot = 0 Then
        Msj "No hay documentos en POR ARQUEAR para imprimir." & vbCrLf & "Primero carga la BASE GLOBAL del mes (Paso 1).", vbExclamation, TIT
        Exit Sub
    End If
    u = FILA_INI + nTot - 1
    a = Leer(wsA, NC_ARQ)

    ' --- Filas visibles (respeta los filtros) que aún no tienen RESULTADO
    etapa = "buscando las filas visibles"
    Set rv = Nothing
    On Error Resume Next
    Set rv = wsA.Range(wsA.Cells(FILA_INI, C_FOLIO), wsA.Cells(u, C_FOLIO)).SpecialCells(xlCellTypeVisible)
    On Error GoTo Fallo
    If rv Is Nothing Then
        Msj "El filtro actual no deja ninguna fila visible en POR ARQUEAR." & vbCrLf & "Quita el filtro y vuelve a intentarlo.", vbExclamation, TIT
        Exit Sub
    End If
    ReDim sel(1 To nTot)
    For Each ar In rv.Areas
        For r = ar.Row To ar.Row + ar.Rows.Count - 1
            ri = r - FILA_INI + 1
            If Txt(a(ri, C_ARQ_RES)) = "" Then
                n = n + 1
                sel(n) = ri
            Else
                nMarc = nMarc + 1
            End If
        Next r
    Next ar
    If n = 0 Then
        Msj "No hay documentos pendientes para imprimir." & vbCrLf & _
            "Todos los documentos visibles ya tienen RESULTADO (" & nMarc & " marcado(s)).", vbInformation, TIT
        Exit Sub
    End If
    If n > FILAS_AVISO_IMPRESION Then
        If Msj("Se prepararán " & FmtMiles(n) & " documentos para imprimir (unas " & FmtMiles(-Int(-n / FILAS_POR_HOJA)) & " hojas)." & vbCrLf & vbCrLf & _
               "Si quieres una lista más corta, cancela y filtra antes la hoja (por ejemplo por Emisor o por Alerta)." & vbCrLf & vbCrLf & _
               "¿Continuar?", vbQuestion + vbYesNo + vbDefaultButton2, "Imprimir lista de arqueo") = vbNo Then Exit Sub
    End If

    ' --- Orden: por folio, de menor a mayor (los folios no numéricos, si los hubiera, van al final)
    etapa = "ordenando por folio"
    ReDim clave(1 To n): ReDim ord(1 To n)
    For i = 1 To n
        clave(i) = ClaveOrdenFolio(a(sel(i), C_FOLIO))
        ord(i) = i
    Next i
    OrdenarIndices clave, ord, n
    Erase clave

    ' --- Datos de la lista: solo las columnas útiles para buscar el documento (sin Glosa, Ref., Moneda ni Monto en pesos)
    etapa = "preparando los datos"
    ReDim datos(1 To n, 1 To 10): ReDim alertas(1 To n)
    For i = 1 To n
        ri = sel(ord(i))
        datos(i, 1) = a(ri, C_FOLIO)
        datos(i, 2) = a(ri, C_T)                     ' T (tipo de documento, tal como viene en el GLOBAL)
        datos(i, 3) = a(ri, C_DOCTO)
        datos(i, 4) = a(ri, 4)                       ' Emisor
        datos(i, 5) = a(ri, 7)                       ' Deudor Garantía
        datos(i, 6) = a(ri, C_FTERM)
        datos(i, 7) = a(ri, C_ES)
        If Txt(a(ri, C_ARQ_ALERTA)) <> "" Then
            datos(i, 8) = a(ri, C_ARQ_ALERTA)
            nAl = nAl + 1: alertas(nAl) = i
        End If
        If Txt(a(ri, C_ARQ_OBS)) <> "" Then datos(i, 10) = a(ri, C_ARQ_OBS)
    Next i
    Erase sel, ord
    a = Empty

    ' --- Hoja temporal con el formato de impresión
    etapa = "creando la hoja de impresión"
    Acelerar True
    BorrarHojaImpresion
    Set wsP = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    wsP.Name = HOJA_IMPRESION
    cab = Array("Folio", "T", "Docto.", "Emisor", "Deudor garantía", "F. término", "Es", "Alerta", "Resultado" & vbLf & "E / NE", "Observación")
    anchos = Array(10, 4, 12, 21, 28, 11, 4, 29, 11, 20)
    For j = 0 To 9
        wsP.Cells(1, j + 1).Value2 = cab(j)
        wsP.Columns(j + 1).ColumnWidth = anchos(j)
    Next j
    EscribirBloques wsP, 2, datos, n, 10
    Erase datos
    wsP.Range("I2:I" & n + 1).Value2 = vbLf          ' fuerza altura de 2 líneas: espacio para anotar a mano (Resultado)

    etapa = "dando formato a la lista"
    With wsP.Range("A1:J" & n + 1)
        .Font.Name = "Calibri"
        .Font.Size = 9
        .VerticalAlignment = xlCenter
        .WrapText = True
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = RGB(128, 128, 128)
    End With
    With wsP.Range("A1:J1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 56, 100)
        .HorizontalAlignment = xlCenter
    End With
    wsP.Rows(1).RowHeight = 28
    wsP.Range("A2:A" & n + 1).Font.Bold = True
    wsP.Range("A2:C" & n + 1).HorizontalAlignment = xlCenter
    wsP.Range("F2:G" & n + 1).HorizontalAlignment = xlCenter
    wsP.Range("F2:F" & n + 1).NumberFormat = "dd-mm-yyyy"
    wsP.Range("H2:H" & n + 1).Font.Size = 8          ' Alerta
    ' Bandas y alertas con formato directo (un formato condicional con fórmula depende del idioma de Excel)
    For i = 1 To n
        If i Mod 2 = 0 Then wsP.Range(wsP.Cells(i + 1, 1), wsP.Cells(i + 1, 7)).Interior.Color = RGB(242, 242, 242)
    Next i
    For i = 1 To nAl
        With wsP.Cells(alertas(i) + 1, 8)
            .Font.Bold = True
            .Font.Color = RGB(156, 0, 6)
            .Interior.Color = RGB(255, 242, 204)
        End With
    Next i
    wsP.Rows("2:" & n + 1).AutoFit

    ' --- Página: Carta horizontal, todas las columnas en el ancho de una hoja, títulos repetidos
    etapa = "configurando la página"
    periodo = PeriodoActual()
    On Error Resume Next                              ' sin impresora instalada algunas propiedades fallan: se sigue igual
    Application.PrintCommunication = False
    With wsP.PageSetup
        .PaperSize = xlPaperLetter
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintTitleRows = "$1:$1"
        .LeftMargin = Application.InchesToPoints(0.4)
        .RightMargin = Application.InchesToPoints(0.4)
        .TopMargin = Application.InchesToPoints(0.95)
        .BottomMargin = Application.InchesToPoints(0.75)
        .HeaderMargin = Application.InchesToPoints(0.3)
        .FooterMargin = Application.InchesToPoints(0.3)
        .CenterHorizontally = True
        .LeftHeader = "&""Calibri,Bold""&13LISTA DE ARQUEO FÍSICO — POR ARQUEAR"
        .CenterHeader = "&9" & EscHF("Período: " & periodo & " · Corte " & Format(FechaCorte(), "dd-mm-yyyy") & " · Pendientes: " & FmtMiles(n) & " documentos · Orden: por folio")
        .RightHeader = "&9Impreso: " & Format(Now, "dd-mm-yyyy hh:nn")
        .LeftFooter = "&9Arqueado por: ______________________   Fecha: ____/____/______"
        .CenterFooter = "&8Tesorería SERVIU Metropolitano"
        .RightFooter = "&9Página &P de &N"
    End With
    Application.PrintCommunication = True
    paginas = wsP.PageSetup.Pages.Count
    Err.Clear
    On Error GoTo Fallo

    ' --- Vista previa (desde ahí se imprime) o, en pruebas, exportar a PDF
    Acelerar False
    If gModoPrueba Then
        gUltimoMensaje = "Impresión | filas=" & n & " | páginas=" & paginas
        If gPruebaPdf <> "" Then
            etapa = "exportando a PDF"
            wsP.ExportAsFixedFormat Type:=xlTypePDF, Filename:=gPruebaPdf, Quality:=xlQualityStandard, OpenAfterPublish:=False
        End If
    Else
        etapa = "mostrando la vista previa (¿hay una impresora instalada?)"
        On Error Resume Next
        wsP.PrintPreview
        If Err.Number <> 0 Then                       ' sin impresora o con la vista previa bloqueada: se guarda la lista en PDF
            Err.Clear
            On Error GoTo Fallo
            etapa = "guardando la lista en PDF"
            rutaPdf = RutaPdfArqueo()
            wsP.ExportAsFixedFormat Type:=xlTypePDF, Filename:=rutaPdf, Quality:=xlQualityStandard, OpenAfterPublish:=True
            Msj "No pude abrir la vista previa de impresión, así que guardé la lista en PDF (ábrela e imprime desde ahí):" & vbCrLf & vbCrLf & rutaPdf, vbInformation, TIT
        End If
        On Error GoTo Fallo
    End If

    etapa = "limpiando"
    BorrarHojaImpresion
    IrA H_ARQ
    Exit Sub

Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    Application.PrintCommunication = True
    Acelerar False
    BorrarHojaImpresion
    ProtegerTodas
    Msj "No se pudo preparar la impresión." & vbCrLf & vbCrLf & _
        "Paso en que falló: " & etapa & vbCrLf & "Detalle: (" & numErr & ") " & msgErr & vbCrLf & vbCrLf & _
        "Revisa que el equipo tenga una impresora instalada (puede ser PDF) y vuelve a intentarlo." & vbCrLf & _
        "POR ARQUEAR no se modificó.", vbCritical, "Error · v" & VERSION_MACRO
End Sub

' Elimina la hoja temporal de impresión si existe
Private Sub BorrarHojaImpresion()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(HOJA_IMPRESION)
    If Not ws Is Nothing Then
        Application.DisplayAlerts = False
        ws.Delete
        Application.DisplayAlerts = True
    End If
End Sub

' Ruta del PDF de la lista de arqueo (carpeta Documentos del usuario; si no existe, la temporal)
Private Function RutaPdfArqueo() As String
    Dim carpeta As String
    carpeta = Environ$("USERPROFILE") & "\Documents"
    If Dir(carpeta, vbDirectory) = "" Then carpeta = Environ$("TEMP")
    RutaPdfArqueo = carpeta & "\Lista de arqueo POR ARQUEAR " & Format(Now, "yyyy-mm-dd hhnn") & ".pdf"
End Function

' Texto para encabezado/pie de página: el "&" es un carácter especial y se duplica
Private Function EscHF(ByVal s As String) As String
    EscHF = Replace(s, "&", "&&")
End Function

'==============================================================================
' LISTA DE REVISIÓN DE BAJAS (v6.5.4) - botón IMPRIMIR BAJAS de la hoja BAJAS
' Imprime los documentos de BAJAS (las filas visibles: respeta los filtros) en el mismo formato de la lista de arqueo: hoja Carta horizontal,
' ordenada por folio (como están en las cajas), sin montos, con espacio para anotar a mano. En «Antecedente» sale lo escrito en la columna
' Observación de BAJAS (por ejemplo el antecedente de las planillas de Garantías) o, si está vacía, la alerta del documento. Las que dicen
' «REVISAR» salen resaltadas. No modifica BAJAS: ni datos, ni columnas, ni filtros. Se hace en una hoja temporal que se elimina al terminar.
'==============================================================================
Public Sub ImprimirBajas()
    Dim wsB As Worksheet, wsP As Worksheet, rv As Range, ar As Range
    Dim b As Variant, datos() As Variant, sel() As Long, cab As Variant, anchos As Variant
    Dim nTot As Long, n As Long, r As Long, i As Long, ri As Long, u As Long, j As Long
    Dim periodo As String, etapa As String, msgErr As String, numErr As Long, paginas As Long
    Dim rutaPdf As String, clave() As String, ord() As Long, ant As String
    Dim aRev() As Long, nRev As Long

    On Error GoTo Fallo
    etapa = "leyendo BAJAS"
    Set wsB = Hoja(H_BAJ)
    nTot = NumFilas(wsB)
    If nTot = 0 Then
        Msj "No hay documentos en BAJAS para imprimir.", vbInformation, TIT
        Exit Sub
    End If
    u = FILA_INI + nTot - 1
    b = Leer(wsB, NC_BAJ)

    ' --- Filas visibles (respeta los filtros)
    etapa = "buscando las filas visibles"
    Set rv = Nothing
    On Error Resume Next
    Set rv = wsB.Range(wsB.Cells(FILA_INI, C_FOLIO), wsB.Cells(u, C_FOLIO)).SpecialCells(xlCellTypeVisible)
    On Error GoTo Fallo
    If rv Is Nothing Then
        Msj "El filtro actual no deja ninguna fila visible en BAJAS." & vbCrLf & "Quita el filtro y vuelve a intentarlo.", vbExclamation, TIT
        Exit Sub
    End If
    ReDim sel(1 To nTot)
    For Each ar In rv.Areas
        For r = ar.Row To ar.Row + ar.Rows.Count - 1
            n = n + 1
            sel(n) = r - FILA_INI + 1
        Next r
    Next ar
    If n = 0 Then
        Msj "No hay documentos visibles en BAJAS para imprimir.", vbInformation, TIT
        Exit Sub
    End If

    ' --- Orden: por folio, de menor a mayor (los folios no numéricos, si los hubiera, van al final)
    etapa = "ordenando por folio"
    ReDim clave(1 To n): ReDim ord(1 To n)
    For i = 1 To n
        clave(i) = ClaveOrdenFolio(b(sel(i), C_FOLIO))
        ord(i) = i
    Next i
    OrdenarIndices clave, ord, n
    Erase clave

    ' --- Datos de la lista: Folio, T, Docto., Emisor, Deudor, F. término, Antecedente, En caja (a mano), Acción, Observación (a mano)
    etapa = "preparando los datos"
    ReDim datos(1 To n, 1 To 10): ReDim aRev(1 To n)
    For i = 1 To n
        ri = sel(ord(i))
        datos(i, 1) = b(ri, C_FOLIO)
        datos(i, 2) = b(ri, C_T)
        datos(i, 3) = b(ri, C_DOCTO)
        datos(i, 4) = b(ri, 4)                       ' Emisor
        datos(i, 5) = b(ri, 7)                       ' Deudor Garantía
        datos(i, 6) = b(ri, C_FTERM)
        ant = Txt(b(ri, C_BAJ_OBS))
        If ant = "" And Txt(b(ri, C_BAJ_ALERTA)) <> "" Then ant = "Alerta: " & Txt(b(ri, C_BAJ_ALERTA))
        datos(i, 7) = TextoSeguro(ant)
        If InStr(1, ant, "REVISAR", vbBinaryCompare) > 0 Then nRev = nRev + 1: aRev(nRev) = i      ' lo que dice REVISAR sale resaltado
        datos(i, 9) = Txt(b(ri, C_BAJ_ACCION))       ' el motivo ya elegido en la hoja, si lo hay
    Next i
    Erase sel, ord
    b = Empty

    ' --- Hoja temporal con el formato de impresión
    etapa = "creando la hoja de impresión"
    Acelerar True
    BorrarHojaImpresion
    Set wsP = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    wsP.Name = HOJA_IMPRESION
    cab = Array("Folio", "T", "Docto.", "Emisor", "Deudor garantía", "F. término", "Antecedente en planillas de Garantías", "En caja" & vbLf & "E / NE", "Acción" & vbLf & "C·D·P·CJ·R·O", "Observación")
    anchos = Array(10, 4, 14, 20, 25, 11, 40, 8, 11, 20)
    For j = 0 To 9
        wsP.Cells(1, j + 1).Value2 = cab(j)
        wsP.Columns(j + 1).ColumnWidth = anchos(j)
    Next j
    EscribirBloques wsP, 2, datos, n, 10
    Erase datos
    wsP.Range("H2:H" & n + 1).Value2 = vbLf          ' fuerza altura de 2 líneas: espacio para anotar a mano (En caja)

    etapa = "dando formato a la lista"
    With wsP.Range("A1:J" & n + 1)
        .Font.Name = "Calibri"
        .Font.Size = 9
        .VerticalAlignment = xlCenter
        .WrapText = True
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = RGB(128, 128, 128)
    End With
    With wsP.Range("A1:J1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 56, 100)
        .HorizontalAlignment = xlCenter
    End With
    wsP.Rows(1).RowHeight = 28
    wsP.Range("A2:A" & n + 1).Font.Bold = True
    wsP.Range("A2:C" & n + 1).HorizontalAlignment = xlCenter
    wsP.Range("F2:F" & n + 1).HorizontalAlignment = xlCenter
    wsP.Range("F2:F" & n + 1).NumberFormat = "dd-mm-yyyy"
    wsP.Range("H2:I" & n + 1).HorizontalAlignment = xlCenter
    wsP.Range("G2:G" & n + 1).Font.Size = 8          ' Antecedente
    wsP.Range("I2:I" & n + 1).Font.Size = 8          ' Acción ya elegida en la hoja
    wsP.Range("I2:I" & n + 1).Font.Bold = True
    ' Bandas y avisos con formato directo (un formato condicional con fórmula depende del idioma de Excel)
    For i = 1 To n
        If i Mod 2 = 0 Then wsP.Range(wsP.Cells(i + 1, 1), wsP.Cells(i + 1, 6)).Interior.Color = RGB(242, 242, 242)
    Next i
    For i = 1 To nRev
        With wsP.Cells(aRev(i) + 1, 7)
            .Font.Bold = True
            .Font.Color = RGB(156, 0, 6)
            .Interior.Color = RGB(255, 242, 204)
        End With
    Next i
    wsP.Rows("2:" & n + 1).AutoFit
    For i = 2 To n + 1
        If wsP.Rows(i).RowHeight < 27 Then wsP.Rows(i).RowHeight = 27     ' alto mínimo para anotar a mano
    Next i

    ' --- Página: Carta horizontal, todas las columnas en el ancho de una hoja, títulos repetidos
    etapa = "configurando la página"
    periodo = PeriodoActual()
    On Error Resume Next                              ' sin impresora instalada algunas propiedades fallan: se sigue igual
    Application.PrintCommunication = False
    With wsP.PageSetup
        .PaperSize = xlPaperLetter
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintTitleRows = "$1:$1"
        .LeftMargin = Application.InchesToPoints(0.4)
        .RightMargin = Application.InchesToPoints(0.4)
        .TopMargin = Application.InchesToPoints(0.95)
        .BottomMargin = Application.InchesToPoints(0.75)
        .HeaderMargin = Application.InchesToPoints(0.3)
        .FooterMargin = Application.InchesToPoints(0.3)
        .CenterHorizontally = True
        .LeftHeader = "&""Calibri,Bold""&13LISTA DE REVISIÓN · BAJAS"
        .CenterHeader = "&9" & EscHF("Período: " & periodo & " · Corte " & Format(FechaCorte(), "dd-mm-yyyy") & " · En custodia y fuera de la GLOBAL: " & FmtMiles(n) & " documentos · Orden: por folio")
        .RightHeader = "&9Impreso: " & Format(Now, "dd-mm-yyyy hh:nn")
        .LeftFooter = "&9Revisado por: ______________________   Fecha: ____/____/______"
        .CenterFooter = "&8C Cobro · D Devolución · P Prórroga · CJ Canje · R Refoliado · O Otro      |      Tesorería SERVIU Metropolitano"
        .RightFooter = "&9Página &P de &N"
    End With
    Application.PrintCommunication = True
    paginas = wsP.PageSetup.Pages.Count
    Err.Clear
    On Error GoTo Fallo

    ' --- Vista previa (desde ahí se imprime) o, en pruebas, exportar a PDF
    Acelerar False
    If gModoPrueba Then
        gUltimoMensaje = "Impresión bajas | filas=" & n & " | páginas=" & paginas
        If gPruebaPdf <> "" Then
            etapa = "exportando a PDF"
            wsP.ExportAsFixedFormat Type:=xlTypePDF, Filename:=gPruebaPdf, Quality:=xlQualityStandard, OpenAfterPublish:=False
        End If
    Else
        etapa = "mostrando la vista previa (¿hay una impresora instalada?)"
        On Error Resume Next
        wsP.PrintPreview
        If Err.Number <> 0 Then                       ' sin impresora o con la vista previa bloqueada: se guarda la lista en PDF
            Err.Clear
            On Error GoTo Fallo
            etapa = "guardando la lista en PDF"
            rutaPdf = RutaPdfBajas()
            wsP.ExportAsFixedFormat Type:=xlTypePDF, Filename:=rutaPdf, Quality:=xlQualityStandard, OpenAfterPublish:=True
            Msj "No pude abrir la vista previa de impresión, así que guardé la lista en PDF (ábrela e imprime desde ahí):" & vbCrLf & vbCrLf & rutaPdf, vbInformation, TIT
        End If
        On Error GoTo Fallo
    End If

    etapa = "limpiando"
    BorrarHojaImpresion
    IrA H_BAJ
    Exit Sub

Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    Application.PrintCommunication = True
    Acelerar False
    BorrarHojaImpresion
    ProtegerTodas
    Msj "No se pudo preparar la impresión de las bajas." & vbCrLf & vbCrLf & _
        "Paso en que falló: " & etapa & vbCrLf & "Detalle: (" & numErr & ") " & msgErr & vbCrLf & vbCrLf & _
        "Revisa que el equipo tenga una impresora instalada (puede ser PDF) y vuelve a intentarlo." & vbCrLf & _
        "BAJAS no se modificó.", vbCritical, "Error · v" & VERSION_MACRO
End Sub

' Ruta del PDF de la lista de revisión de bajas (carpeta Documentos del usuario; si no existe, la temporal)
Private Function RutaPdfBajas() As String
    Dim carpeta As String
    carpeta = Environ$("USERPROFILE") & "\Documents"
    If Dir(carpeta, vbDirectory) = "" Then carpeta = Environ$("TEMP")
    RutaPdfBajas = carpeta & "\Lista de revisión BAJAS " & Format(Now, "yyyy-mm-dd hhnn") & ".pdf"
End Function

' v6.5.4: agrega a la hoja BAJAS el botón IMPRIMIR BAJAS en los libros anteriores (los libros nuevos ya lo traen). No toca ningún dato.
' Se ejecuta sola al abrir el libro y se puede repetir sin riesgo: si el botón ya está, no hace nada.
Private Sub AsegurarBotonImprimirBajas()
    Dim ws As Worksheet, sh As Shape, hay As Boolean, xIzq As Double
    On Error Resume Next
    Set ws = Nothing
    Set ws = Hoja(H_BAJ)
    If ws Is Nothing Then Exit Sub
    xIzq = -1
    For Each sh In ws.Shapes
        If sh.Type = 8 Then                                           ' msoFormControl
            If InStr(1, sh.OnAction, "ImprimirBajas", vbTextCompare) > 0 Then hay = True
            If InStr(1, sh.OnAction, "BuscarFolio", vbTextCompare) > 0 Then xIzq = sh.Left + sh.Width + 6
        End If
    Next sh
    If hay Then Exit Sub
    If xIzq < 0 Then xIzq = ws.Cells(1, 3).Left + 400                ' por si no se encuentra el botón BUSCAR FOLIO
    Desproteger ws
    With ws.Buttons.Add(xIzq, ws.Rows(3).Top + 3, 124, ws.Rows(3).Height - 6)
        .OnAction = "ImprimirBajas"
        .Caption = "IMPRIMIR BAJAS"
        .Font.Bold = True
        .Name = "Btn_ImprimirBajas"
    End With
    Proteger ws
End Sub

' v6.5.5: en un libro anterior a la v6.5 (por ejemplo la v6.4.1) las columnas V:Z, el destinatario (G4) y los 4 botones de INCIDENCIAS no existían y
' había que instalarlos a mano. Ahora se instalan solos al abrir el libro, UNA sola vez, con estas garantías:
'   1) antes se guarda una copia de seguridad del libro entero (si no se puede guardar, NO se cambia nada);
'   2) solo se agregan columnas y botones: las incidencias (columnas A:U) no se modifican;
'   3) al terminar se comparan, celda por celda, las incidencias de antes y de después y se avisa el resultado.
' Si el libro ya los tiene (libros armados con la v6.5 o posterior), no hace nada.
Private Sub InstalarIncidenciasAlAbrir()
    Dim ws As Worksheet, nI As Long, antes As Variant, despues As Variant, r As Long, c As Long, difs As Long
    Dim ruta As String, msgErr As String, numErr As Long

    On Error GoTo Fallo
    Set ws = Hoja(H_INC)
    If IncidenciasInstaladas(ws) Then Exit Sub                                  ' ya está instalado (columnas V:Z y los 4 botones)
    nI = NumFilas(ws)
    If nI > 0 Then antes = ws.Range(ws.Cells(FILA_INI, 1), ws.Cells(FILA_INI + nI - 1, C_INC_ESTADO)).Value2
    If Not Respaldo("antes_instalar_incidencias", ruta) Then Exit Sub          ' sin copia de seguridad no se toca nada (Respaldo ya avisó)
    If Not AsegurarColumnasGarantias() Then Exit Sub                           ' si algo falla, avisa y no cambia ninguna incidencia

    If nI > 0 Then
        Set ws = Hoja(H_INC)
        despues = ws.Range(ws.Cells(FILA_INI, 1), ws.Cells(FILA_INI + nI - 1, C_INC_ESTADO)).Value2
        For r = 1 To nI
            For c = 1 To C_INC_ESTADO
                If Txt(antes(r, c)) <> Txt(despues(r, c)) Then difs = difs + 1
            Next c
        Next r
    End If
    Application.ScreenUpdating = True
    If difs = 0 Then
        Msj "La hoja INCIDENCIAS quedó lista para informar a Garantías:" & vbCrLf & vbCrLf & _
            "   • columnas nuevas V:Z (Fundamento, Solicitud, ¿Lista?, Enviada, Respuesta)" & vbCrLf & _
            "   • casilla del destinatario en G4" & vbCrLf & _
            "   • 4 botones: ARMAR FUNDAMENTOS · REVISAR · PREPARAR CORREO A GARANTÍAS · MARCAR COMO ENVIADA" & vbCrLf & vbCrLf & _
            "Comprobado: las " & nI & " incidencias quedaron exactamente iguales (no se modificó ningún dato)." & vbCrLf & _
            "Copia de seguridad previa: " & ruta & vbCrLf & vbCrLf & _
            "Siguiente paso: escribe el correo de Garantías en G4 y presiona ARMAR FUNDAMENTOS. Guarda el libro (Ctrl+G)." & TextoAvisosInstal(), vbInformation, "Incidencias para Garantías · v" & VERSION_MACRO
    Else
        Msj "ATENCIÓN: la hoja INCIDENCIAS quedó con las columnas y botones nuevos, pero la comprobación encontró " & difs & " celda(s) distintas en las incidencias." & vbCrLf & vbCrLf & _
            "No guardes el libro. Ciérralo sin guardar y abre la copia de seguridad:" & vbCrLf & ruta & vbCrLf & vbCrLf & "Avísame y lo reviso.", vbCritical, "Incidencias para Garantías · v" & VERSION_MACRO
    End If
    Exit Sub

Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    ProtegerTodas
    Msj "No se pudo preparar la hoja INCIDENCIAS al abrir el libro." & vbCrLf & vbCrLf & "Detalle: (" & numErr & ") " & msgErr & vbCrLf & vbCrLf & _
        "No se cambió ninguna incidencia. NO guardes el libro: ciérralo sin guardar." & IIf(ruta <> "", vbCrLf & "Copia de seguridad previa: " & ruta, ""), vbExclamation, "Incidencias para Garantías · v" & VERSION_MACRO
End Sub

'==============================================================================
' INCIDENCIAS PARA GARANTÍAS (v6.5): el informe de incidencias, argumentado y listo para enviar por correo
'   ARMAR FUNDAMENTOS   escribe, en las incidencias VIGENTES, el Fundamento (solo con lo que el libro puede comprobar) y una
'                       Solicitud a Garantías propuesta. Completa solo las celdas vacías: lo que edites a mano no se pisa.
'   REVISAR             marca en la columna X si cada incidencia está LISTA o qué FALTA (no inventa motivos).
'   PREPARAR CORREO     deja un borrador en Outlook con un INFORME (resumen, detalle por situación y respuesta) y un Excel adjunto
'                       con el fundamento de cada documento. NO envía nada solo.
'   MARCAR COMO ENVIADA anota la fecha de envío en las incidencias que iban en el correo.
' Trabajan sobre las filas VISIBLES de INCIDENCIAS: si filtras (por ejemplo por Emisor), solo salen esas.
'==============================================================================

' Clase de la incidencia según el texto del detalle (para elegir la solicitud). 0 = otro texto
'   1 no ha ingresado a Tesorería · 2 endosada para devolución · 3 hecha efectiva · 4 clasificación mal en la GLOBAL
'   5 sin detalle (CalcularIncidencias la trata como 1: no ha ingresado a Tesorería) · 6 no ubicado en el arqueo (sin motivo escrito)
Private Function ClaseIncidencia(ByVal baseTxt As String) As Long
    Dim s As String
    s = UCase$(Trim$(baseTxt))
    If s = "" Or InStr(1, s, "SIN DETALLE", vbBinaryCompare) > 0 Then
        ClaseIncidencia = 5
    ElseIf InStr(1, s, "NO HA INGRESADO", vbBinaryCompare) > 0 Then
        ClaseIncidencia = 1
    ElseIf InStr(1, s, "ENDOSAD", vbBinaryCompare) > 0 Then
        ClaseIncidencia = 2
    ElseIf InStr(1, s, "EFECTIV", vbBinaryCompare) > 0 And InStr(1, s, "HECH", vbBinaryCompare) > 0 Then
        ClaseIncidencia = 3
    ElseIf InStr(1, s, "GLOBAL", vbBinaryCompare) > 0 And InStr(1, s, "APARECE COMO", vbBinaryCompare) > 0 Then
        ClaseIncidencia = 4
    ElseIf s = "NO ENCONTRADO EN ARQUEO" Then
        ClaseIncidencia = 6
    Else
        ClaseIncidencia = 0
    End If
End Function

' Orden de las secciones del informe (primero lo más habitual)
Private Function RangoClase(ByVal clase As Long) As String
    Select Case clase
        Case 1: RangoClase = "1"
        Case 6: RangoClase = "2"
        Case 2: RangoClase = "3"
        Case 3: RangoClase = "4"
        Case 4: RangoClase = "5"
        Case Else: RangoClase = "6"
    End Select
End Function

' Texto de la incidencia en frase normal: "NO HA INGRESADO A TESORERIA" -> "No ha ingresado a tesorería"
Private Function FraseNormal(ByVal s As String) As String
    Dim i As Long
    s = Trim$(s)
    Do While Len(s) > 0
        If Right$(s, 1) = "-" Or Right$(s, 1) = " " Then s = Left$(s, Len(s) - 1) Else Exit Do
    Loop
    If s = "" Then                                       ' incidencia sin texto: se nombra igual que las "SIN DETALLE INFORMADO"
        FraseNormal = "Sin detalle informado"
        Exit Function
    End If
    s = UCase$(Left$(s, 1)) & LCase$(Mid$(s, 2))
    For i = 1 To Len(s) - 2
        If Mid$(s, i, 2) = ". " Then s = Left$(s, i + 1) & UCase$(Mid$(s, i + 2, 1)) & Mid$(s, i + 3)
    Next i
    s = Replace(s, "tesoreria", "Tesorería")
    s = Replace(s, "informacion", "información")
    s = Replace(s, "devolucion", "devolución")
    s = Replace(s, " global ", " GLOBAL ")
    If Right$(s, 7) = " global" Then s = Left$(s, Len(s) - 7) & " GLOBAL"
    FraseNormal = s
End Function

' Solicitud propuesta a Garantías (la persona la puede cambiar a mano en la columna W)
Private Function SolicitudBase(ByVal clase As Long) As String
    Select Case clase
        Case 1, 6
            SolicitudBase = "Confirmar si Garantías recibió este documento y, de ser así, indicar fecha y destino (entrega a Tesorería, devolución u otro). Si no fue recibido, regularizar su estado con la Sección Boleta de Garantía."
        Case 2
            SolicitudBase = "Regularizar con la Sección Boleta de Garantía el estado del documento en la BASE GLOBAL, de modo que coincida con el registro de Tesorería (endosada para devolución)."
        Case 3
            SolicitudBase = "Confirmar el cobro (fecha y documento de respaldo) y regularizar con la Sección Boleta de Garantía su baja en la BASE GLOBAL."
        Case 4
            SolicitudBase = "Corregir con la Sección Boleta de Garantía la clasificación del documento en la BASE GLOBAL, según el registro de Tesorería."
        Case Else
            SolicitudBase = "Revisar el caso e informar a Tesorería su estado, para regularizarlo."
    End Select
End Function

' "Octubre 2026" -> "octubre de 2026" (para los textos del informe; si no tiene esa forma, se deja igual)
Private Function PeriodoTexto(ByVal per As String) As String
    Dim p As Long
    per = Trim$(per)
    p = InStr(per, " ")
    If p > 1 Then
        If IsNumeric(Mid$(per, p + 1)) Then
            PeriodoTexto = LCase$(Left$(per, p - 1)) & " de " & Mid$(per, p + 1)
            Exit Function
        End If
    End If
    PeriodoTexto = per
End Function

' Fundamento de un documento en garantía: solo hechos que el libro puede comprobar (GLOBAL, CUSTODIA, PARA DEVOLUCIÓN, HISTORIAL BAJAS).
' sinDetalle = la incidencia se registró sin texto: se informa como «no ha ingresado» (es el mismo caso) sin citar un texto que no existe.
Private Function FundamentoTexto(ByVal folio As String, ByVal clase As Long, ByVal baseTxt As String, ByVal resto As String, _
                                 ByVal perGlobal As String, ByVal perDet As String, ByVal perRev As String, ByVal sinDetalle As Boolean) As String
    Dim s As String
    s = "A la fecha, la BASE GLOBAL de la Sección Boleta de Garantía" & IIf(perGlobal <> "", " (" & PeriodoTexto(perGlobal) & ")", "") & " informa el folio " & folio & " como documento en garantía vigente."
    If clase = 1 Or clase = 6 Then
        s = s & " En el arqueo físico" & IIf(perRev <> "", " de " & PeriodoTexto(perRev), "") & " no fue ubicado en las cajas de Tesorería."
    End If
    s = s & " Revisado en los controles de Tesorería, no figura en CUSTODIA, PARA DEVOLUCIÓN ni HISTORIAL BAJAS."
    If clase <> 6 And Not sinDetalle Then
        s = s & " Incidencia registrada" & IIf(perDet <> "", " desde " & PeriodoTexto(perDet), "") & ": «" & FraseNormal(baseTxt) & "»."
    ElseIf perDet <> "" Then
        s = s & " Incidencia registrada desde " & PeriodoTexto(perDet) & "."
    End If
    If resto <> "" Then s = s & " Observaciones de arqueos: " & resto & "."
    FundamentoTexto = s
End Function

' "Verificación" de una sección del informe: un párrafo corrido (HTML). n = cuántos documentos en garantía tiene la sección
Private Function VerificadoHtml(ByVal clase As Long, ByVal perGlobal As String, ByVal baseTxt As String, ByVal perArqueo As String, ByVal n As Long) As String
    Dim s As String, uno As Boolean
    uno = (n = 1)
    If clase = 1 Or clase = 6 Then
        s = "En el arqueo físico" & IIf(perArqueo <> "", " de " & HtmlEsc(PeriodoTexto(perArqueo)), "") & IIf(uno, " este documento no fue ubicado", " estos documentos no fueron ubicados") & " en las cajas de Tesorería. "
    End If
    s = s & "Al emitir este informe, la BASE GLOBAL de la Sección Boleta de Garantía" & IIf(perGlobal <> "", " (" & HtmlEsc(PeriodoTexto(perGlobal)) & ")", "") & _
        IIf(uno, " lo mantiene vigente", " los mantiene vigentes") & " y " & IIf(uno, "no figura", "no figuran") & " en CUSTODIA, PARA DEVOLUCIÓN ni HISTORIAL BAJAS de Tesorería."
    If clase <> 6 Then s = s & " Registro de Tesorería: «" & HtmlEsc(FraseNormal(baseTxt)) & "»."
    VerificadoHtml = s
End Function

' Calcula, para cada fila de INCIDENCIAS, su clase, fundamento y solicitud propuestos y si
' está LISTA o qué FALTA. Solo lee las hojas; no escribe nada. nI = 0 si no hay incidencias.
Private Sub CalcularIncidencias(ByRef inc As Variant, ByRef nI As Long, ByRef fund() As String, ByRef solic() As String, ByRef falta() As String, _
                                ByRef clase() As Long, ByRef resto() As String, ByRef baseT() As String)
    Dim wsC As Worksheet, r As Long, k As String, perGlobal As String, det As String, p As Long, sinDet As Boolean
    Dim dG As Object, dC As Object, dP As Object, dH As Object

    Set wsC = Hoja(H_CUST)
    nI = NumFilas(Hoja(H_INC))
    If nI <= 0 Then
        nI = 0
        Exit Sub
    End If
    inc = Leer(Hoja(H_INC), NC_INC)
    ReDim fund(1 To nI): ReDim solic(1 To nI): ReDim falta(1 To nI): ReDim clase(1 To nI)
    ReDim resto(1 To nI): ReDim baseT(1 To nI)
    perGlobal = PeriodoActual()
    Set dG = DicFolios(Hoja(H_GLOBAL)): Set dC = DicFolios(wsC): Set dP = DicFolios(Hoja(H_PDEV)): Set dH = DicFolios(Hoja(H_HIST))

    For r = 1 To nI
        If UCase$(Txt(inc(r, C_INC_ESTADO))) = "VIGENTE" Then
            k = KeyFolio(inc(r, C_FOLIO))
            det = Txt(inc(r, C_INC_DETALLE))
            p = InStr(1, det, " | ", vbBinaryCompare)                ' lo que viene después de " | " son observaciones de arqueos
            If p > 0 Then
                baseT(r) = Trim$(Left$(det, p - 1)): resto(r) = Trim$(Replace(Mid$(det, p + 3), " | ", "; "))
            Else
                baseT(r) = det: resto(r) = ""
            End If
            clase(r) = ClaseIncidencia(baseT(r))
            sinDet = (clase(r) = 5)
            If sinDet Then                                        ' SIN DETALLE: para Tesorería es el mismo caso que «no ha ingresado a Tesorería»
                clase(r) = 1
                baseT(r) = "NO HA INGRESADO A TESORERIA"
            End If
            fund(r) = FundamentoTexto(Txt(inc(r, C_FOLIO)), clase(r), baseT(r), resto(r), perGlobal, Txt(inc(r, C_INC_PERDET)), Txt(inc(r, C_INC_PERREV)), sinDet)
            solic(r) = SolicitudBase(clase(r))
            If k = "" Then
                falta(r) = "FALTA: la fila no tiene folio"
            ElseIf dC.Exists(k) Then
                falta(r) = "FALTA: el folio ya está en CUSTODIA (la incidencia debería quedar RESUELTA)"
            ElseIf dP.Exists(k) Then
                falta(r) = "FALTA: el folio ya está en PARA DEVOLUCIÓN (revisa si la incidencia queda RESUELTA)"
            ElseIf dH.Exists(k) Then
                falta(r) = "FALTA: el folio ya está en HISTORIAL BAJAS (revisa si la incidencia queda RESUELTA)"
            ElseIf Not dG.Exists(k) Then
                falta(r) = "FALTA: la GLOBAL cargada ya no informa este folio (revisa si se cierra la incidencia)"
            End If
        End If
    Next r
End Sub

' Marca vis(r) = True en las filas visibles (según los filtros) de INCIDENCIAS. Sin filtro, todas.
Private Sub FilasVisiblesInc(ByVal nI As Long, ByRef vis() As Boolean)
    Dim wsI As Worksheet, rv As Range, ar As Range, r As Long
    Set wsI = Hoja(H_INC)
    ReDim vis(1 To nI)
    On Error Resume Next
    Set rv = wsI.Range(wsI.Cells(FILA_INI, C_FOLIO), wsI.Cells(FILA_INI + nI - 1, C_FOLIO)).SpecialCells(xlCellTypeVisible)
    On Error GoTo 0
    If rv Is Nothing Then Exit Sub
    For Each ar In rv.Areas
        For r = ar.Row To ar.Row + ar.Rows.Count - 1
            vis(r - FILA_INI + 1) = True
        Next r
    Next ar
End Sub

' Un Fundamento o una Solicitud "vacíos": sin texto o con menos de MIN_TEXTO_INC letras (por ejemplo un solo ".")
Private Function TextoVacio(ByVal s As String) As Boolean
    TextoVacio = (Len(Trim$(s)) < MIN_TEXTO_INC)
End Function

' Escribe la columna X (LISTA / FALTA: ...) en las VIGENTES según lo calculado y lo que hay hoy en Fundamento y Solicitud
Private Sub AplicarRevision(ByRef inc As Variant, ByVal nI As Long, ByRef falta() As String, ByVal mostrar As Boolean, _
                            ByRef nListas As Long, ByRef nFalta As Long, ByRef detMotivos As String)
    Dim wsI As Worksheet, actual As Variant, vX() As Variant, r As Long, k As Long, motivo As String

    Set wsI = Hoja(H_INC)
    nListas = 0: nFalta = 0: detMotivos = ""
    actual = wsI.Cells(FILA_INI, C_INC_FUND).Resize(nI, 2).Value2     ' Fundamento y Solicitud tal como están hoy en la hoja
    ReDim vX(1 To nI, 1 To 1)
    For r = 1 To nI
        vX(r, 1) = ""
        If UCase$(Txt(inc(r, C_INC_ESTADO))) = "VIGENTE" Then
            motivo = falta(r)
            If motivo = "" Then
                If TextoVacio(Txt(actual(r, 1))) Then
                    motivo = "FALTA: presiona ARMAR FUNDAMENTOS"
                ElseIf TextoVacio(Txt(actual(r, 2))) Then
                    motivo = "FALTA: escribe la Solicitud a Garantías (columna W)"
                End If
            End If
            If motivo = "" Then
                vX(r, 1) = "LISTA"
                nListas = nListas + 1
            Else
                vX(r, 1) = motivo
                nFalta = nFalta + 1
                k = k + 1
                If k <= 6 Then detMotivos = detMotivos & "   • Folio " & Txt(inc(r, C_FOLIO)) & ": " & Mid$(motivo, 8) & vbCrLf
            End If
        End If
    Next r
    If k > 6 Then detMotivos = detMotivos & "   … y " & (k - 6) & " más (ver la columna X)." & vbCrLf
    If Right$(detMotivos, 2) = vbCrLf Then detMotivos = Left$(detMotivos, Len(detMotivos) - 2)
    Desproteger wsI
    wsI.Cells(FILA_INI, C_INC_LISTA).Resize(nI, 1).Value2 = vX
    PintarColumnaLista wsI, nI
    Proteger wsI
    If mostrar Then
        Msj "Revisión de INCIDENCIAS (vigentes: " & (nListas + nFalta) & ")" & vbCrLf & vbCrLf & _
            "   • LISTAS para enviar: " & nListas & vbCrLf & "   • Con algo por completar: " & nFalta & _
            IIf(detMotivos <> "", vbCrLf & vbCrLf & detMotivos, "") & vbCrLf & vbCrLf & _
            "El resultado quedó en la columna X de cada fila.", IIf(nFalta > 0, vbExclamation, vbInformation), "Incidencias para Garantías · v" & VERSION_MACRO
    End If
End Sub

' v6.5.6: colorea la columna X con FORMATO DIRECTO (verde = LISTA, rojo = FALTA). No usa formato condicional con fórmula: en Excel en español
' una fórmula en inglés (LEFT) escrita por macro da el error (5) "Argumento o llamada a procedimiento no válida" (lo mismo que pasó en la v4.0.1).
' Los libros armados con la v6.5 además traen el formato condicional dentro del archivo; los dos conviven sin problema.
Private Sub PintarColumnaLista(ws As Worksheet, ByVal nI As Long)
    Dim r As Long, celda As Range, s As String
    On Error Resume Next
    For r = 1 To nI
        Set celda = ws.Cells(FILA_INI + r - 1, C_INC_LISTA)
        s = Txt(celda.Value2)
        If s = "LISTA" Then
            celda.Interior.Color = RGB(198, 239, 206): celda.Font.Color = RGB(0, 97, 0): celda.Font.Bold = True
        ElseIf Left$(s, 5) = "FALTA" Then
            celda.Interior.Color = RGB(255, 199, 206): celda.Font.Color = RGB(156, 0, 6): celda.Font.Bold = True
        Else
            celda.Interior.Pattern = xlNone: celda.Font.ColorIndex = xlAutomatic: celda.Font.Bold = False
        End If
    Next r
End Sub

' v6.5.6: anota (sin detener nada) un paso de presentación que Excel no aceptó, con su error, y limpia el error
Private Sub AnotarAviso(ByVal paso As String)
    avisosInstal = avisosInstal & "   • " & paso & " (error " & Err.Number & ": " & Err.Description & ")" & vbCrLf
    Err.Clear
End Sub

' v6.5.6: texto con los avisos de presentación del instalador (vacío si todo se aplicó)
Private Function TextoAvisosInstal() As String
    If avisosInstal = "" Then Exit Function
    TextoAvisosInstal = vbCrLf & vbCrLf & "Algunos detalles de presentación no se pudieron aplicar (no afectan los datos, las columnas ni los botones):" & vbCrLf & avisosInstal
End Function

' v6.5.6: ¿el rango ya está combinado? (si el rango está combinado a medias, MergeCells devuelve Null)
Private Function EstaCombinada(rg As Range) As Boolean
    Dim v As Variant
    v = rg.MergeCells
    If IsNull(v) Then Exit Function
    EstaCombinada = CBool(v)
End Function

' v6.5.6: ¿INCIDENCIAS ya tiene las columnas V:Z Y los 4 botones? (en la v6.5.5 bastaba con ver los encabezados: si una instalación a medias se
' guardaba, nunca se terminaba de instalar). Es Verdadero solo si están los dos encabezados y está cada uno de los 4 botones.
Private Function IncidenciasInstaladas(ws As Worksheet) As Boolean
    Dim macros As Variant, i As Long, sh As Object, hay As Boolean
    If Txt(ws.Cells(5, C_INC_FUND).Value2) = "" Then Exit Function
    If Txt(ws.Cells(5, C_INC_RESP).Value2) = "" Then Exit Function
    macros = Array("ArmarFundamentos", "RevisarIncidencias", "PrepararCorreoGarantias", "MarcarEnviadaGarantias")
    For i = 0 To 3
        hay = False
        For Each sh In ws.Shapes
            If sh.Type = 8 Then
                If InStr(1, sh.OnAction, CStr(macros(i)), vbTextCompare) > 0 Then hay = True
            End If
        Next sh
        If Not hay Then Exit Function
    Next i
    IncidenciasInstaladas = True
End Function

' Formato de las columnas V:Z en las filas de datos (también en las incidencias nuevas que agrega CONSOLIDAR): se escriben V, W, Y y Z; X la llena la macro.
' Es solo presentación: si Excel no acepta una propiedad, se anota el aviso y se sigue con las demás (nunca detiene el proceso).
Private Sub FormatoColumnasGarantias(ByVal ws As Worksheet, ByVal nI As Long)
    Dim c As Long, rg As Range, fuente As String, tam As Double, col As String
    If nI < 1 Then Exit Sub
    On Error Resume Next
    fuente = ws.Cells(FILA_INI, C_INC_ESTADO).Font.Name: tam = ws.Cells(FILA_INI, C_INC_ESTADO).Font.Size
    If Err.Number <> 0 Or fuente = "" Or tam <= 0 Then
        Err.Clear
        fuente = ThisWorkbook.Styles("Normal").Font.Name: tam = ThisWorkbook.Styles("Normal").Font.Size
        If Err.Number <> 0 Or fuente = "" Or tam <= 0 Then Err.Clear: fuente = "Calibri": tam = 10
    End If
    For c = C_INC_FUND To C_INC_RESP
        col = Chr$(64 + c)
        Set rg = ws.Range(ws.Cells(FILA_INI, c), ws.Cells(FILA_INI + nI - 1, c))
        rg.Font.Name = fuente: rg.Font.Size = tam
        If Err.Number <> 0 Then AnotarAviso "tipo de letra de la columna " & col
        rg.Borders.LineStyle = xlContinuous
        If Err.Number <> 0 Then AnotarAviso "bordes de la columna " & col
        rg.Borders.Color = RGB(217, 217, 217)
        If Err.Number <> 0 Then AnotarAviso "color de los bordes de la columna " & col
        rg.WrapText = True: rg.VerticalAlignment = xlTop
        If Err.Number <> 0 Then AnotarAviso "ajuste de texto de la columna " & col
        If c = C_INC_LISTA Then
            rg.Interior.Pattern = xlNone: rg.Locked = True: rg.HorizontalAlignment = xlCenter
        Else
            rg.Interior.Color = RGB(255, 249, 230): rg.Locked = False
            rg.HorizontalAlignment = IIf(c = C_INC_ENVIADA, xlCenter, xlLeft)
        End If
        If Err.Number <> 0 Then AnotarAviso "relleno y bloqueo de la columna " & col
    Next c
    ws.Range(ws.Cells(FILA_INI, C_INC_ENVIADA), ws.Cells(FILA_INI + nI - 1, C_INC_ENVIADA)).NumberFormat = "dd-mm-yyyy"
    If Err.Number <> 0 Then AnotarAviso "formato de fecha de la columna Y"
End Sub

' Deja lista la hoja INCIDENCIAS de un libro anterior a la v6.5: columnas V:Z, destinatario en G4 y los 4 botones.
' Los libros armados con la v6.5 ya vienen así (no hace nada). Se puede repetir sin riesgo: lo que ya existe no se duplica.
' v6.5.6: lo ESENCIAL (encabezados, destinatario y botones) se hace primero y, si falla, avisa el paso exacto. Lo demás es presentación
' (formato de filas, filtro, texto de ayuda): si Excel no lo acepta se anota un aviso y se sigue. NO crea formatos condicionales con fórmula.
Private Function AsegurarColumnasGarantias() As Boolean
    Dim ws As Worksheet, cab As Variant, anch As Variant, i As Long, nI As Long, sh As Object, xIzq As Double, arriba As Double, alto As Double
    Dim macros As Variant, textos As Variant, anchos As Variant, hay As Boolean, etapa As String, numErr As Long, msgErr As String, ref As Range

    Set ws = Hoja(H_INC)
    avisosInstal = ""
    If IncidenciasInstaladas(ws) Then
        AsegurarColumnasGarantias = True
        Exit Function
    End If
    On Error GoTo Fallo
    etapa = "preparando la hoja INCIDENCIAS"
    Desproteger ws
    Application.DisplayAlerts = False
    cab = Array("Fundamento (automático; se puede editar)", "Solicitud a Garantías (propuesta; se puede editar)", "¿Lista para enviar?", "Enviada a Garantías (fecha)", "Respuesta de Garantías")
    anch = Array(80.7, 50.7, 24.7, 14.7, 40.7)
    Set ref = ws.Cells(5, C_INC_ESTADO)
    etapa = "escribiendo los encabezados V5:Z5"
    For i = 0 To 4
        With ws.Cells(5, C_INC_FUND + i)
            .Value2 = cab(i)
            .Font.Name = ref.Font.Name: .Font.Size = ref.Font.Size: .Font.Bold = True: .Font.Color = ref.Font.Color
            .Interior.Color = ref.Interior.Color
            .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter: .WrapText = True
            .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(255, 255, 255)
        End With
        ws.Columns(C_INC_FUND + i).ColumnWidth = anch(i)
    Next i

    etapa = "escribiendo la fila del destinatario (G4)"
    ws.Rows(4).RowHeight = 21
    With ws.Range("A4:F4")
        If Not EstaCombinada(ws.Range("A4:F4")) Then .Merge
        .Value2 = "Enviar a (correo de Garantías; si son varios, sepáralos con ;):"
        .Interior.Color = RGB(247, 249, 252): .Font.Color = RGB(31, 56, 100): .VerticalAlignment = xlCenter: .IndentLevel = 1
    End With
    With ws.Range(CELDA_PARA).Resize(1, 5)
        If Not EstaCombinada(ws.Range(CELDA_PARA).Resize(1, 5)) Then .Merge
        .Interior.Color = RGB(255, 249, 230): .Locked = False: .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(191, 191, 191)
    End With

    etapa = "creando los botones"
    macros = Array("ArmarFundamentos", "RevisarIncidencias", "PrepararCorreoGarantias", "MarcarEnviadaGarantias")
    textos = Array("ARMAR FUNDAMENTOS", "REVISAR", "PREPARAR CORREO A GARANTÍAS", "MARCAR COMO ENVIADA")
    anchos = Array(124, 71, 176, 131)
    xIzq = ws.Cells(1, 3).Left + 190                                  ' por si no se encuentra el botón BUSCAR FOLIO
    For Each sh In ws.Shapes
        If sh.Type = 8 Then                                           ' msoFormControl
            If InStr(1, sh.OnAction, "BuscarFolio", vbTextCompare) > 0 Then xIzq = sh.Left + sh.Width + 6
        End If
    Next sh
    arriba = ws.Rows(3).Top + 3: alto = ws.Rows(3).Height - 6
    For i = 0 To 3
        etapa = "creando el botón " & textos(i)
        hay = False
        For Each sh In ws.Shapes
            If sh.Type = 8 Then
                If InStr(1, sh.OnAction, CStr(macros(i)), vbTextCompare) > 0 Then hay = True
            End If
        Next sh
        If Not hay Then
            With ws.Buttons.Add(xIzq, arriba, anchos(i), alto)
                .OnAction = macros(i)
                .Caption = textos(i)
                .Font.Bold = True
                .Name = "Btn_" & macros(i)
            End With
        End If
        xIzq = xIzq + anchos(i) + 6
    Next i

    ' ---- Desde aquí es solo presentación: nada de esto detiene la instalación (las columnas y los botones ya quedaron listos) ----
    etapa = "dando formato a V:Z"
    On Error Resume Next
    nI = NumFilas(ws)
    If Err.Number <> 0 Then AnotarAviso "contar las incidencias": nI = 0
    On Error GoTo Fallo
    FormatoColumnasGarantias ws, nI                                   ' anota sus propios avisos
    AplicarFiltro ws, NC_INC_EXT                                      ' tiene su propio manejo de errores
    On Error Resume Next
    If InStr(1, Txt(ws.Range("A2").Value2), "PARA INFORMAR A GARANTÍAS", vbBinaryCompare) = 0 Then
        ws.Range("A2").Value2 = Txt(ws.Range("A2").Value2) & "  PARA INFORMAR A GARANTÍAS usa las columnas V:Z y los botones: ARMAR FUNDAMENTOS > REVISAR > PREPARAR CORREO (escribe antes su correo en G4) > MARCAR COMO ENVIADA."
    End If
    If Err.Number <> 0 Then AnotarAviso "texto de ayuda en A2"
    On Error GoTo Fallo
    Application.DisplayAlerts = True
    Proteger ws
    AsegurarColumnasGarantias = True
    Exit Function

Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    Application.DisplayAlerts = True
    Proteger ws
    Msj "No se pudo preparar la hoja INCIDENCIAS para Garantías." & vbCrLf & vbCrLf & "Paso en que falló: " & etapa & vbCrLf & _
        "Detalle: (" & numErr & ") " & msgErr & vbCrLf & vbCrLf & "No se cambió ninguna incidencia ni ningún dato (columnas A:U)." & vbCrLf & _
        "NO guardes el libro: ciérralo sin guardar y avísame con este mensaje.", vbCritical, "Error · v" & VERSION_MACRO
End Function

' Para libros anteriores a la v6.5: agrega a INCIDENCIAS las columnas V:Z, el destinatario (G4) y los 4 botones. Se puede repetir sin riesgo.
Public Sub InstalarIncidenciasGarantias()
    Dim yaEstaba As Boolean
    yaEstaba = IncidenciasInstaladas(Hoja(H_INC))
    If Not AsegurarColumnasGarantias() Then Exit Sub
    Msj IIf(yaEstaba, "La hoja INCIDENCIAS ya estaba lista para Garantías: no se cambió nada.", _
            "Listo: la hoja INCIDENCIAS ahora tiene las columnas V:Z, el destinatario en G4 y los 4 botones (ARMAR FUNDAMENTOS · REVISAR · PREPARAR CORREO A GARANTÍAS · MARCAR COMO ENVIADA)." & vbCrLf & vbCrLf & _
            "No se tocó ninguna incidencia. Siguiente paso: escribe el correo de Garantías en G4 y presiona ARMAR FUNDAMENTOS." & TextoAvisosInstal()), vbInformation, "Incidencias para Garantías · v" & VERSION_MACRO
End Sub

' BOTÓN 1 · ARMAR FUNDAMENTOS
Public Sub ArmarFundamentos()
    Dim wsI As Worksheet, inc As Variant, nI As Long, r As Long, nVig As Long, nPrev As Long, nEsc As Long, nListas As Long, nFalta As Long
    Dim fund() As String, solic() As String, falta() As String, clase() As Long, resto() As String, baseT() As String
    Dim actual As Variant, reemplazar As Boolean, etapa As String, numErr As Long, msgErr As String, detMotivos As String
    Dim vF() As Variant, vS() As Variant

    On Error GoTo Fallo
    If Not AsegurarColumnasGarantias() Then Exit Sub
    etapa = "revisando la BASE GLOBAL cargada"
    If PeriodoActual() = "" Or NumFilas(Hoja(H_GLOBAL)) = 0 Then
        Msj "Primero carga la BASE GLOBAL del mes (Paso 1): sin ella no se puede comprobar cada folio.", vbExclamation, TIT
        Exit Sub
    End If
    etapa = "leyendo INCIDENCIAS"
    Set wsI = Hoja(H_INC)
    CalcularIncidencias inc, nI, fund, solic, falta, clase, resto, baseT
    If nI = 0 Then
        Msj "No hay incidencias para armar.", vbInformation, TIT
        Exit Sub
    End If
    actual = wsI.Cells(FILA_INI, C_INC_FUND).Resize(nI, 2).Value2
    For r = 1 To nI
        If UCase$(Txt(inc(r, C_INC_ESTADO))) = "VIGENTE" Then
            nVig = nVig + 1
            If Not TextoVacio(Txt(actual(r, 1))) Or Not TextoVacio(Txt(actual(r, 2))) Then nPrev = nPrev + 1
        End If
    Next r
    If nVig = 0 Then
        Msj "No hay incidencias VIGENTES: todas están RESUELTAS.", vbInformation, TIT
        Exit Sub
    End If
    If nPrev > 0 Then
        reemplazar = (Msj("Ya hay " & nPrev & " incidencia(s) con Fundamento o Solicitud escritos." & vbCrLf & vbCrLf & _
                          "   SÍ  = rearmar TODOS (se pierden los cambios que hiciste a mano)." & vbCrLf & _
                          "   NO  = solo completar los vacíos y respetar lo que ya está." & vbCrLf & vbCrLf & _
                          "Usa SÍ cuando cambió el detalle de una incidencia (por ejemplo después de CONSOLIDAR ARQUEO).", _
                          vbQuestion + vbYesNo + vbDefaultButton2, "Armar fundamentos") = vbYes)
    Else
        reemplazar = True
    End If

    etapa = "escribiendo Fundamento y Solicitud"
    ReDim vF(1 To nI, 1 To 1): ReDim vS(1 To nI, 1 To 1)
    For r = 1 To nI
        vF(r, 1) = actual(r, 1): vS(r, 1) = actual(r, 2)
        If UCase$(Txt(inc(r, C_INC_ESTADO))) = "VIGENTE" Then
            If reemplazar Or TextoVacio(Txt(actual(r, 1))) Then       ' un texto de menos de 15 letras (por ejemplo un ".") cuenta como vacío
                If fund(r) <> "" Then vF(r, 1) = TextoSeguro(fund(r)): nEsc = nEsc + 1
            End If
            If reemplazar Or TextoVacio(Txt(actual(r, 2))) Then
                If solic(r) <> "" Then vS(r, 1) = TextoSeguro(solic(r))
            End If
        End If
    Next r
    Desproteger wsI
    FormatoColumnasGarantias wsI, nI
    wsI.Cells(FILA_INI, C_INC_FUND).Resize(nI, 1).Value2 = vF
    wsI.Cells(FILA_INI, C_INC_SOLIC).Resize(nI, 1).Value2 = vS
    wsI.Range(wsI.Cells(FILA_INI, C_INC_FUND), wsI.Cells(FILA_INI + nI - 1, C_INC_SOLIC)).WrapText = True
    wsI.Range(wsI.Cells(FILA_INI, 1), wsI.Cells(FILA_INI + nI - 1, C_INC_RESP)).EntireRow.AutoFit
    Proteger wsI

    etapa = "revisando qué falta"
    AplicarRevision inc, nI, falta, False, nListas, nFalta, detMotivos
    Msj "Fundamentos armados." & vbCrLf & vbCrLf & _
        "   • Incidencias VIGENTES: " & nVig & vbCrLf & _
        "   • Fundamentos escritos o actualizados: " & nEsc & vbCrLf & _
        "   • LISTAS para enviar: " & nListas & vbCrLf & _
        "   • Con algo por completar: " & nFalta & _
        IIf(detMotivos <> "", vbCrLf & vbCrLf & detMotivos, "") & vbCrLf & vbCrLf & _
        "Revisa la columna X. Cuando estén LISTAS, presiona PREPARAR CORREO.", vbInformation, "Incidencias para Garantías · v" & VERSION_MACRO
    Exit Sub

Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    ProtegerTodas
    Msj "No se pudieron armar los fundamentos." & vbCrLf & vbCrLf & "Paso en que falló: " & etapa & vbCrLf & _
        "Detalle: (" & numErr & ") " & msgErr & vbCrLf & vbCrLf & "No se envió nada.", vbCritical, "Error · v" & VERSION_MACRO
End Sub

' BOTÓN 2 · REVISAR (¿está todo listo?)
Public Sub RevisarIncidencias()
    Dim inc As Variant, nI As Long, nListas As Long, nFalta As Long, detMotivos As String
    Dim fund() As String, solic() As String, falta() As String, clase() As Long, resto() As String, baseT() As String
    On Error GoTo Fallo
    If Not AsegurarColumnasGarantias() Then Exit Sub
    If PeriodoActual() = "" Or NumFilas(Hoja(H_GLOBAL)) = 0 Then
        Msj "Primero carga la BASE GLOBAL del mes (Paso 1): sin ella no se puede comprobar cada folio.", vbExclamation, TIT
        Exit Sub
    End If
    CalcularIncidencias inc, nI, fund, solic, falta, clase, resto, baseT
    If nI = 0 Then
        Msj "No hay incidencias para revisar.", vbInformation, TIT
        Exit Sub
    End If
    AplicarRevision inc, nI, falta, True, nListas, nFalta, detMotivos
    Exit Sub
Fallo:
    On Error Resume Next
    ProtegerTodas
    Msj "No se pudo revisar INCIDENCIAS." & vbCrLf & "Detalle: (" & Err.Number & ") " & Err.Description, vbCritical, "Error · v" & VERSION_MACRO
End Sub

' Escapa un texto para HTML
Private Function HtmlEsc(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    HtmlEsc = s
End Function

' Ruta del Excel adjunto (carpeta Documentos del usuario; si no existe, la temporal)
Private Function RutaCorreoGarantias(ByVal periodo As String) As String
    Dim carpeta As String
    carpeta = Environ$("USERPROFILE") & "\Documents"
    If Dir(carpeta, vbDirectory) = "" Then carpeta = Environ$("TEMP")
    RutaCorreoGarantias = carpeta & "\Incidencias para Garantías " & Replace(periodo, "/", "-") & " " & Format(Now, "yyyy-mm-dd hhnn") & ".xlsx"
End Function

' Clave para ordenar períodos: "Octubre 2026" -> 202610 (0 si no se puede interpretar)
Private Function ClavePeriodo(ByVal per As String) As Long
    Dim meses As Variant, i As Long, p As Long, s As String
    meses = Split("ENERO|FEBRERO|MARZO|ABRIL|MAYO|JUNIO|JULIO|AGOSTO|SEPTIEMBRE|OCTUBRE|NOVIEMBRE|DICIEMBRE", "|")
    s = UCase$(per)
    For i = 0 To 11
        If InStr(1, s, meses(i), vbBinaryCompare) > 0 Then Exit For
    Next i
    If i > 11 Then Exit Function
    For p = 1 To Len(s) - 3
        If Mid$(s, p, 4) Like "20##" Then
            ClavePeriodo = CLng(Mid$(s, p, 4)) * 100 + i + 1
            Exit Function
        End If
    Next p
End Function

' Períodos de detección distintos (columna S) entre las filas cand(1..nC), del más antiguo al más nuevo. Devuelve cuántos hay.
Private Function PeriodosDistintos(ByRef inc As Variant, ByRef cand() As Long, ByVal nC As Long, ByRef per() As String, ByRef cnt() As Long) As Long
    Dim i As Long, j As Long, nP As Long, p As String, ts As String, tc As Long
    ReDim per(1 To nC): ReDim cnt(1 To nC)
    For i = 1 To nC
        p = Txt(inc(cand(i), C_INC_PERDET))
        For j = 1 To nP
            If per(j) = p Then Exit For
        Next j
        If j > nP Then
            nP = nP + 1
            per(nP) = p
        End If
        cnt(j) = cnt(j) + 1
    Next i
    For i = 2 To nP                                      ' orden cronológico (inserción; son muy pocos)
        ts = per(i): tc = cnt(i): j = i - 1
        Do While j >= 1
            If ClavePeriodo(per(j)) <= ClavePeriodo(ts) Then Exit Do
            per(j + 1) = per(j): cnt(j + 1) = cnt(j)
            j = j - 1
        Loop
        per(j + 1) = ts: cnt(j + 1) = tc
    Next i
    PeriodosDistintos = nP
End Function

' Elige las incidencias de UN informe: VIGENTES, LISTAS (col. X), visibles según los filtros y aún sin fecha de envío (col. Y).
' Cada informe es de un solo arqueo (col. S, "Período detectado"): si hay LISTAS de más de uno, pregunta de cuál (por defecto el más antiguo);
' con usarUltimo=True reutiliza el arqueo del último correo preparado. Devuelve False si el usuario cancela.
'   n = cuántas quedan en sel(1..n) · perInf = arqueo del informe · nFaltan = con algo por completar · nYa = ya enviadas (fuera) · nOtros = de otro arqueo (fuera)
Private Function ElegirParaInforme(ByRef inc As Variant, ByRef actual As Variant, ByRef vis() As Boolean, ByVal nI As Long, ByVal usarUltimo As Boolean, _
                                   ByRef sel() As Long, ByRef n As Long, ByRef perInf As String, ByRef nFaltan As Long, ByRef nYa As Long, ByRef nOtros As Long) As Boolean
    Dim cand() As Long, nC As Long, r As Long, i As Long, nP As Long, per() As String, cnt() As Long, k As Long, lista As String, v As Variant

    ReDim sel(1 To nI): ReDim cand(1 To nI)
    n = 0: nFaltan = 0: nYa = 0: nOtros = 0: perInf = ""
    For r = 1 To nI
        If vis(r) And UCase$(Txt(inc(r, C_INC_ESTADO))) = "VIGENTE" Then
            If Txt(actual(r, 3)) = "LISTA" Then
                If Txt(actual(r, 4)) <> "" Then
                    nYa = nYa + 1                                ' ya enviada: no va de nuevo (para reenviar, se borra su fecha en la columna Y)
                Else
                    nC = nC + 1: cand(nC) = r
                End If
            Else
                nFaltan = nFaltan + 1
            End If
        End If
    Next r
    ElegirParaInforme = True
    If nC = 0 Then Exit Function

    nP = PeriodosDistintos(inc, cand, nC, per, cnt)
    k = 1
    If nP > 1 Then
        If usarUltimo Then
            For i = 1 To nP
                If per(i) = gUltPeriodoInforme Then k = i
            Next i
        End If
        If Not (usarUltimo And per(k) = gUltPeriodoInforme) And Not gModoPrueba Then
            For i = 1 To nP
                lista = lista & "   " & i & " = " & IIf(per(i) = "", "(sin período)", per(i)) & "   (" & cnt(i) & IIf(cnt(i) = 1, " documento en garantía)", " documentos en garantía)") & vbCrLf
            Next i
            v = InputBox("Hay incidencias LISTAS de más de un arqueo:" & vbCrLf & vbCrLf & lista & vbCrLf & _
                         "Cada informe se prepara por arqueo. ¿De cuál es? Escribe el número.", "Incidencias para Garantías", "1")
            If Trim$(CStr(v)) = "" Then
                ElegirParaInforme = False
                Exit Function
            End If
            If Not IsNumeric(v) Then
                Msj "Escribe solo el número del arqueo (1 a " & nP & ").", vbExclamation, TIT
                ElegirParaInforme = False
                Exit Function
            End If
            k = CLng(v)
            If k < 1 Or k > nP Then
                Msj "Escribe un número entre 1 y " & nP & ".", vbExclamation, TIT
                ElegirParaInforme = False
                Exit Function
            End If
        End If
    End If
    perInf = per(k)
    For i = 1 To nC
        If Txt(inc(cand(i), C_INC_PERDET)) = perInf Then
            n = n + 1: sel(n) = cand(i)
        End If
    Next i
    nOtros = nC - n
End Function

' BOTÓN 3 · PREPARAR CORREO A GARANTÍAS (borrador en Outlook con el informe + Excel adjunto; no envía nada)
Public Sub PrepararCorreoGarantias()
    Dim wsI As Worksheet, inc As Variant, nI As Long, r As Long, i As Long, g As Long, n As Long, nFaltan As Long, nYa As Long
    Dim fund() As String, solic() As String, falta() As String, clase() As Long, resto() As String, baseT() As String
    Dim vis() As Boolean, actual As Variant, sel() As Long, clave() As String, ord() As Long, sit As String, perTxt As String, bd As String, td As String, cant As Long, hayAnt As Boolean, antS() As String
    Dim gIni() As Long, gFin() As Long, nG As Long, claveAnt As String, grp() As String
    Dim periodo As String, perInf As String, nOtros As Long, para As String, ruta As String, asunto As String, html As String, th As String, ant As String, ft As Double, ok As Boolean
    Dim etapa As String, numErr As Long, msgErr As String, nListas As Long, nFalta As Long, detMotivos As String, v As Variant, hayOutlook As Boolean
    Dim ol As Object, mi As Object, wbX As Workbook, wsX As Worksheet, datos() As Variant, cab As Variant, anchos As Variant, k As Long, nm As String

    On Error GoTo Fallo
    If Not AsegurarColumnasGarantias() Then Exit Sub
    etapa = "revisando la BASE GLOBAL cargada"
    periodo = PeriodoActual()
    If periodo = "" Or NumFilas(Hoja(H_GLOBAL)) = 0 Then
        Msj "Primero carga la BASE GLOBAL del mes (Paso 1): sin ella no se puede comprobar cada folio.", vbExclamation, TIT
        Exit Sub
    End If
    Set wsI = Hoja(H_INC)
    etapa = "revisando las incidencias"
    CalcularIncidencias inc, nI, fund, solic, falta, clase, resto, baseT
    If nI = 0 Then
        Msj "No hay incidencias.", vbInformation, TIT
        Exit Sub
    End If
    AplicarRevision inc, nI, falta, False, nListas, nFalta, detMotivos
    actual = wsI.Cells(FILA_INI, C_INC_FUND).Resize(nI, 5).Value2      ' V:Z como están en la hoja: Fundamento, Solicitud, Lista, Enviada, Respuesta
    FilasVisiblesInc nI, vis

    etapa = "eligiendo las incidencias"
    If Not ElegirParaInforme(inc, actual, vis, nI, False, sel, n, perInf, nFaltan, nYa, nOtros) Then Exit Sub
    If n = 0 Then
        Msj "No hay incidencias LISTAS para enviar entre las filas visibles." & vbCrLf & vbCrLf & _
            IIf(nFaltan > 0, "• Con algo por completar: " & nFaltan & " (presiona ARMAR FUNDAMENTOS y revisa la columna X)." & vbCrLf, "") & _
            IIf(nYa > 0, "• Ya enviadas antes: " & nYa & " (tienen fecha en la columna Y; para volver a incluirlas, borra esa fecha)." & vbCrLf, "") & _
            IIf(nFaltan = 0 And nYa = 0, "Quita los filtros si estás viendo solo una parte, o presiona ARMAR FUNDAMENTOS.", ""), vbExclamation, TIT
        Exit Sub
    End If
    gUltPeriodoInforme = perInf
    If nFaltan > 0 Or nOtros > 0 Then
        If Msj("El informe será del arqueo de " & IIf(perInf = "", "(sin período)", perInf) & " con " & n & " incidencia(s) LISTAS." & vbCrLf & vbCrLf & _
               IIf(nFaltan > 0, "• Con algo por completar (columna X): " & nFaltan & " — quedan FUERA." & vbCrLf, "") & _
               IIf(nOtros > 0, "• De otro arqueo: " & nOtros & " — quedan FUERA (se preparan en otro informe)." & vbCrLf, "") & vbCrLf & _
               "¿Preparar el correo así?", vbQuestion + vbYesNo + vbDefaultButton2, "Preparar correo a Garantías") = vbNo Then Exit Sub
    End If

    ' --- orden: por situación (clase y texto de la incidencia) y dentro de cada una por folio
    etapa = "ordenando"
    ReDim clave(1 To n): ReDim ord(1 To n): ReDim grp(1 To n)
    For i = 1 To n
        r = sel(i)
        grp(i) = RangoClase(clase(r)) & "|" & FraseNormal(baseT(r))
        clave(i) = grp(i) & "|" & ClaveOrdenFolio(inc(r, C_FOLIO))
        ord(i) = i
    Next i
    OrdenarIndices clave, ord, n

    ' --- grupos consecutivos (una sección del informe por situación)
    etapa = "armando las secciones"
    ReDim gIni(1 To n): ReDim gFin(1 To n): ReDim antS(1 To n)
    For i = 1 To n
        r = sel(ord(i))
        If grp(ord(i)) <> claveAnt Then
            nG = nG + 1: gIni(nG) = i: claveAnt = grp(ord(i))
        End If
        gFin(nG) = i
    Next i

    ' --- el informe es de unidades (documentos en garantía por folio): no suma ni muestra montos
    etapa = "armando el informe"
    para = Trim$(Txt(wsI.Range(CELDA_PARA).Value2))
    perTxt = PeriodoTexto(perInf)
    asunto = "Informe de incidencias del arqueo" & IIf(perInf <> "", " de " & perTxt, "") & " · " & n & IIf(n = 1, " documento en garantía", " documentos en garantía")
    bd = "border:1px solid #BFBFBF;padding:3px 6px;"
    th = "bgcolor=""#F2F2F2"" style=""background:#F2F2F2;color:#222222;font-weight:bold;" & bd & """"
    td = "style=""" & bd & """"
    html = "<div style=""font-family:Calibri,Arial,sans-serif;font-size:11pt;color:#222222"">" & _
           "<p style=""margin:0 0 2px;font-size:14pt;font-weight:bold;color:#1F3864"">Informe de incidencias del arqueo" & IIf(perInf <> "", " de " & HtmlEsc(perTxt), "") & "</p>" & _
           "<p style=""margin:0 0 12px;padding-bottom:6px;font-size:10pt;color:#595959;border-bottom:1px solid #1F3864"">Tesorería SERVIU Metropolitano · Emitido el " & Format(Date, "dd-mm-yyyy") & "</p>"
    html = html & "<p style=""margin:0 0 8px"">" & CORREO_SALUDO & "</p>" & _
           "<p style=""margin:0 0 8px"">Junto con saludar, informamos los documentos en garantía con incidencia detectada en el arqueo físico" & IIf(perInf <> "", " de " & HtmlEsc(perTxt), "") & _
           ", contrastado con la BASE GLOBAL de la Sección Boleta de Garantía" & IIf(FechaCorte() > 0, " (corte al " & Format(FechaCorte(), "dd-mm-yyyy") & ")", "") & ". " & _
           IIf(n = 1, "En total es 1 documento en garantía. ", "En total son " & n & " documentos en garantía. ") & _
           "A continuación se indica, por situación, qué se verificó y qué se solicita a Garantías.</p>"
    html = html & "<p style=""margin:10px 0 4px;font-weight:bold;color:#1F3864"">1. Resumen</p>" & _
           "<table cellpadding=""0"" cellspacing=""0"" width=""100%"" style=""border-collapse:collapse;font-size:10pt"">" & _
           "<tr><th " & th & " align=""left"">Situación</th><th " & th & " align=""center"">Documentos</th><th " & th & " align=""left"">Qué se solicita a Garantías</th></tr>"
    For g = 1 To nG
        r = sel(ord(gIni(g)))
        nm = FraseNormal(baseT(r))
        html = html & "<tr valign=""top""><td " & td & ">" & HtmlEsc(nm) & "</td><td " & td & " align=""center"">" & (gFin(g) - gIni(g) + 1) & "</td><td " & td & ">" & HtmlEsc(Txt(actual(r, 2))) & "</td></tr>"
    Next g
    html = html & "<tr><td " & td & "><b>Total</b></td><td " & td & " align=""center""><b>" & n & "</b></td><td " & td & "></td></tr></table>"
    html = html & "<p style=""margin:16px 0 4px;font-weight:bold;color:#1F3864"">2. Detalle por situación</p>"
    For g = 1 To nG
        r = sel(ord(gIni(g)))
        nm = FraseNormal(baseT(r))
        cant = gFin(g) - gIni(g) + 1
        hayAnt = False                                       ' la columna «Antecedentes» solo sale si algún folio de la sección tiene algo que anotar
        For i = gIni(g) To gFin(g)
            k = sel(ord(i))
            ant = ""
            If resto(k) <> "" Then ant = "Obs. de arqueos: " & resto(k) & "."
            If Txt(actual(k, 2)) <> Txt(actual(r, 2)) Then ant = ant & IIf(ant <> "", " ", "") & "Solicitud específica: " & Txt(actual(k, 2))
            antS(i) = ant
            If ant <> "" Then hayAnt = True
        Next i
        html = html & "<p style=""margin:10px 0 3px""><b>2." & g & "  " & HtmlEsc(nm) & "</b> · " & cant & IIf(cant = 1, " documento en garantía", " documentos en garantía") & "</p>" & _
               "<p style=""margin:0 0 3px""><i>Verificación:</i> " & VerificadoHtml(clase(r), periodo, baseT(r), perInf, cant) & "</p>" & _
               "<p style=""margin:0 0 6px""><i>Solicitud:</i> " & HtmlEsc(Txt(actual(r, 2))) & "</p>" & _
               "<table cellpadding=""0"" cellspacing=""0"" width=""100%"" style=""border-collapse:collapse;font-size:9pt"">" & _
               "<tr><th " & th & " align=""center"">N°</th><th " & th & " align=""center"">Folio</th><th " & th & " align=""center"">T</th><th " & th & " align=""left"">Docto.</th><th " & th & " align=""left"">Emisor</th>" & _
               "<th " & th & " align=""left"">Deudor garantía</th><th " & th & " align=""center"">F. término</th>" & IIf(hayAnt, "<th " & th & " align=""left"">Antecedentes</th>", "") & "</tr>"
        For i = gIni(g) To gFin(g)
            k = sel(ord(i))
            ft = AFecha(inc(k, C_FTERM), ok)
            html = html & "<tr valign=""top""><td " & td & " align=""center"">" & (i - gIni(g) + 1) & "</td><td " & td & " align=""center""><b>" & HtmlEsc(Txt(inc(k, C_FOLIO))) & "</b></td><td " & td & " align=""center"">" & HtmlEsc(Txt(inc(k, C_T))) & _
                   "</td><td " & td & ">" & HtmlEsc(Txt(inc(k, C_DOCTO))) & "</td><td " & td & ">" & HtmlEsc(Txt(inc(k, 4))) & "</td><td " & td & ">" & HtmlEsc(Txt(inc(k, 7))) & _
                   "</td><td " & td & " align=""center"" nowrap>" & IIf(ok, Format(ft, "dd-mm-yyyy"), "") & _
                   "</td>" & IIf(hayAnt, "<td " & td & ">" & IIf(antS(i) <> "", HtmlEsc(antS(i)), "—") & "</td>", "") & "</tr>"
        Next i
        html = html & "</table>"
    Next g
    html = html & "<p style=""margin:16px 0 4px;font-weight:bold;color:#1F3864"">3. Respuesta solicitada</p><p style=""margin:0 0 10px"">" & _
           "Agradeceremos responder por folio, indicando fecha y antecedente de respaldo. El detalle de cada documento, con su fundamento, va en el Excel adjunto.</p><p style=""margin:0"">" & CORREO_FIRMA & "</p></div>"

    ' --- Excel adjunto: un documento por fila, con su fundamento y solicitud completos (sin montos)
    etapa = "creando el Excel adjunto"
    ReDim datos(1 To n, 1 To 11)
    For i = 1 To n
        k = sel(ord(i))
        ft = AFecha(inc(k, C_FTERM), ok)
        datos(i, 1) = i
        datos(i, 2) = Txt(inc(k, C_FOLIO))
        datos(i, 3) = Txt(inc(k, C_T))
        datos(i, 4) = Txt(inc(k, C_DOCTO))
        datos(i, 5) = Txt(inc(k, 4))
        datos(i, 6) = Txt(inc(k, 7))
        datos(i, 7) = IIf(ok, Format(ft, "dd-mm-yyyy"), "")
        datos(i, 8) = FraseNormal(baseT(k))
        datos(i, 9) = Txt(actual(k, 1))
        datos(i, 10) = Txt(actual(k, 2))
        datos(i, 11) = ""
    Next i
    ruta = RutaCorreoGarantias(perInf)
    cab = Array("N°", "Folio", "T", "Docto.", "Emisor", "Deudor garantía", "F. término", "Incidencia", "Fundamento", "Solicitud a Garantías", "Respuesta de Garantías")
    anchos = Array(6, 9, 4, 13, 22, 30, 12, 26, 70, 48, 30)
    Acelerar True
    Set wbX = Workbooks.Add
    Set wsX = wbX.Worksheets(1)
    wsX.Name = "Incidencias"
    For i = 0 To 10
        wsX.Cells(1, i + 1).Value2 = cab(i)
        wsX.Columns(i + 1).ColumnWidth = anchos(i)
    Next i
    For r = 1 To n
        For i = 1 To 11
            v = datos(r, i)
            If VarType(v) = vbString Then v = TextoSeguro(CStr(v))
            wsX.Cells(r + 1, i).Value2 = v
        Next i
    Next r
    With wsX.Range(wsX.Cells(1, 1), wsX.Cells(n + 1, 11))
        .Font.Name = "Calibri": .Font.Size = 9: .WrapText = True: .VerticalAlignment = xlTop
        .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(191, 191, 191)
    End With
    With wsX.Range(wsX.Cells(1, 1), wsX.Cells(1, 11))
        .Font.Bold = True: .Font.Color = RGB(34, 34, 34): .Interior.Color = RGB(242, 242, 242): .HorizontalAlignment = xlCenter
    End With
    wsX.Range("A2:C" & n + 1).HorizontalAlignment = xlCenter
    wsX.Rows("2:" & n + 1).AutoFit
    Application.DisplayAlerts = False
    wbX.SaveAs Filename:=ruta, FileFormat:=51
    Application.DisplayAlerts = True
    wbX.Close SaveChanges:=False
    Set wbX = Nothing
    ThisWorkbook.Activate
    Acelerar False

    If gModoPrueba Then
        gUltimoMensaje = "Correo | n=" & n & " | arqueo=" & perInf & " | fuera=" & nFaltan & " | otros=" & nOtros & " | ya=" & nYa & " | secciones=" & nG & " | ruta=" & ruta & " | asunto=" & asunto
        Exit Sub
    End If

    ' --- borrador en Outlook (si no se puede, queda el Excel guardado)
    etapa = "abriendo Outlook"
    On Error Resume Next
    Set ol = CreateObject("Outlook.Application")
    If Err.Number = 0 Then
        Set mi = ol.CreateItem(0)
        mi.To = para
        mi.Subject = asunto
        mi.Attachments.Add ruta
        mi.Display
        If Err.Number = 0 Then
            hayOutlook = True
            mi.HTMLBody = html & mi.HTMLBody                   ' conserva la firma que Outlook pone sola
        End If
    End If
    Err.Clear
    On Error GoTo Fallo
    If hayOutlook Then
        Msj "Borrador listo en Outlook (NO se envió nada)." & vbCrLf & vbCrLf & _
            "   • Arqueo del informe: " & IIf(perInf = "", "(sin período)", perInf) & vbCrLf & _
            "   • Documentos en garantía en el informe: " & n & vbCrLf & _
            "   • Fuera por faltar algo: " & nFaltan & vbCrLf & _
            IIf(nYa > 0, "   • Ya enviadas antes (no se repiten): " & nYa & vbCrLf, "") & _
            IIf(nOtros > 0, "   • De otro arqueo (fuera de este informe): " & nOtros & vbCrLf, "") & _
            IIf(para = "", "   • Destinatario vacío: escríbelo en Outlook (o en la celda " & CELDA_PARA & " de INCIDENCIAS para la próxima vez)." & vbCrLf, "") & vbCrLf & _
            "Excel adjunto guardado en:" & vbCrLf & ruta & vbCrLf & vbCrLf & _
            "Revisa el borrador y envíalo tú. Después presiona MARCAR COMO ENVIADA.", vbInformation, "Incidencias para Garantías · v" & VERSION_MACRO
    Else
        Msj "No pude abrir Outlook, así que guardé el Excel con las " & n & " incidencias del arqueo de " & IIf(perInf = "", "(sin período)", perInf) & " (fundamento y solicitud incluidos):" & vbCrLf & vbCrLf & ruta & vbCrLf & vbCrLf & _
            "Adjúntalo a tu correo. Después presiona MARCAR COMO ENVIADA.", vbExclamation, "Incidencias para Garantías · v" & VERSION_MACRO
    End If
    Exit Sub

Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    Application.DisplayAlerts = True
    If Not wbX Is Nothing Then wbX.Close SaveChanges:=False
    Acelerar False
    ProtegerTodas
    Msj "No se pudo preparar el correo." & vbCrLf & vbCrLf & "Paso en que falló: " & etapa & vbCrLf & _
        "Detalle: (" & numErr & ") " & msgErr & vbCrLf & vbCrLf & "No se envió nada.", vbCritical, "Error · v" & VERSION_MACRO
End Sub

' BOTÓN 4 · MARCAR COMO ENVIADA: anota la fecha de hoy en las incidencias LISTAS y visibles (las que iban en el correo)
Public Sub MarcarEnviadaGarantias()
    Dim wsI As Worksheet, inc As Variant, nI As Long, r As Long, i As Long, n As Long, vis() As Boolean, actual As Variant, vY() As Variant, etapa As String
    Dim sel() As Long, perInf As String, nFaltan As Long, nYa As Long, nOtros As Long
    On Error GoTo Fallo
    If Not AsegurarColumnasGarantias() Then Exit Sub
    Set wsI = Hoja(H_INC)
    nI = NumFilas(wsI)
    If nI = 0 Then
        Msj "No hay incidencias.", vbInformation, TIT
        Exit Sub
    End If
    inc = Leer(wsI, NC_INC)
    actual = wsI.Cells(FILA_INI, C_INC_FUND).Resize(nI, 5).Value2
    FilasVisiblesInc nI, vis
    etapa = "eligiendo las incidencias"
    If Not ElegirParaInforme(inc, actual, vis, nI, True, sel, n, perInf, nFaltan, nYa, nOtros) Then Exit Sub
    If n = 0 Then
        Msj "No hay incidencias LISTAS pendientes de envío entre las filas visibles para marcar." & vbCrLf & vbCrLf & _
            IIf(nYa > 0, "Las " & nYa & " que están LISTAS ya tienen fecha de envío (columna Y).", "Presiona REVISAR para ver qué falta en cada una."), vbExclamation, TIT
        Exit Sub
    End If
    ReDim vY(1 To nI, 1 To 1)
    For r = 1 To nI
        vY(r, 1) = actual(r, 4)
    Next r
    For i = 1 To n
        vY(sel(i), 1) = CDbl(Date)
    Next i
    If Msj("¿Marcar " & n & " incidencia(s) del arqueo de " & IIf(perInf = "", "(sin período)", perInf) & " como ENVIADAS a Garantías con la fecha de hoy (" & Format(Date, "dd-mm-yyyy") & ")?" & vbCrLf & vbCrLf & _
           IIf(nOtros > 0, "(Quedan sin marcar " & nOtros & " de otro arqueo.)" & vbCrLf & vbCrLf, "") & _
           "Hazlo solo después de enviar el correo.", vbQuestion + vbYesNo + vbDefaultButton2, "Marcar como enviada") = vbNo Then Exit Sub
    etapa = "escribiendo la fecha de envío"
    Desproteger wsI
    wsI.Cells(FILA_INI, C_INC_ENVIADA).Resize(nI, 1).Value2 = vY
    wsI.Range(wsI.Cells(FILA_INI, C_INC_ENVIADA), wsI.Cells(FILA_INI + nI - 1, C_INC_ENVIADA)).NumberFormat = "dd-mm-yyyy"
    Proteger wsI
    Msj n & " incidencia(s) del arqueo de " & IIf(perInf = "", "(sin período)", perInf) & " marcadas como enviadas el " & Format(Date, "dd-mm-yyyy") & "." & vbCrLf & vbCrLf & _
        "Cuando Garantías responda, anota la respuesta en la columna Z de cada fila.", vbInformation, "Incidencias para Garantías · v" & VERSION_MACRO
    Exit Sub
Fallo:
    On Error Resume Next
    ProtegerTodas
    Msj "No se pudo marcar como enviada." & vbCrLf & "Paso en que falló: " & etapa & vbCrLf & "Detalle: (" & Err.Number & ") " & Err.Description, vbCritical, "Error · v" & VERSION_MACRO
End Sub

'==============================================================================
' DÍA A DÍA · BITÁCORA DE MOVIMIENTOS (hoja MOVIMIENTOS) · v6.0
' Cada correo de Garantías se anota en una fila: INCORPORACIÓN, DEVOLUCIÓN, COBRO, PRÓRROGA, REINGRESO u OTROS.
'   Lo que SALE de custodia se aplica de inmediato al registrar el correo:
'     DEVOLUCIÓN -> hoja PARA DEVOLUCIÓN (fuera de las cajas, esperando al cliente) · COBRO / OTROS -> HISTORIAL BAJAS
'     PRÓRROGA   -> el antiguo pasa a PARA DEVOLUCIÓN; el nuevo entra con CERRAR MES · REINGRESO desde PARA DEVOLUCIÓN -> vuelve a CUSTODIA
'   Lo que ENTRA (incorporaciones, prórroga nueva, reingreso desde el historial) espera a CERRAR MES: sus datos vienen de la GLOBAL.
' Así CUSTODIA es siempre lo que hay en las cajas fuertes. Las filas ya aplicadas quedan cerradas (bloqueadas) en la bitácora.
' La hoja se revisa completa cada vez (no guarda estados ocultos): corregir = editar o borrar una fila abierta.
'
' Estados de un folio dentro de la bitácora:
'   EN      en CUSTODIA, sin movimientos          NUEVO  incorporado en la bitácora (aún no está en CUSTODIA)
'   PDEV    PARA DEVOLUCIÓN (fuera de custodia)   SALIO  salió en esta lista (cobro / otros)
'   REING   vuelve a custodia desde el historial  HIST   salió antes (HISTORIAL BAJAS)
'   NO      no se conoce
'==============================================================================
Public Sub RegistrarMovimientos()
    Dim etapa As String, msgErr As String, numErr As Long, cuerpo As String, primeraErr As Long, r As Long
    On Error GoTo Fallo
    etapa = "revisando la hoja MOVIMIENTOS"
    AnalizarBitacora
    If mNAb = 0 Then
        Msj "No hay movimientos abiertos en la hoja MOVIMIENTOS." & vbCrLf & vbCrLf & _
            "Registra cada correo de Garantías en la hoja REGISTRAR.", vbInformation, TIT
        Exit Sub
    End If
    etapa = "escribiendo el resultado en la hoja"
    EscribirBitacora
    ActualizarLineaMov
    For r = 1 To mN
        If mRes(r, 1) = "ERROR" Then
            primeraErr = r + MOV_INI - 1
            Exit For
        End If
    Next r
    cuerpo = "Revisé " & mNAb & " fila(s) abiertas:" & vbCrLf & vbCrLf & _
          "   • Correctas: " & (mNAb - mNErr) & "  (incorporaciones " & mNIng & " · reingresos " & mNRei & " · prórrogas " & mNPro & ")" & vbCrLf & _
          "   • Con error: " & mNErr & IIf(mNErr > 0, "  (mira la columna Aviso: dice qué corregir)", "") & vbCrLf
    If mMovOk + mMovRev + mMovEsp > 0 Then
        cuerpo = cuerpo & vbCrLf & "Frente a la GLOBAL cargada: " & mMovOk & " OK · " & mMovRev & " por revisar · " & mMovEsp & " esperados (posteriores al corte)" & vbCrLf
    End If
    cuerpo = cuerpo & vbCrLf & "Las incorporaciones, reingresos y prórrogas entran a CUSTODIA con CERRAR MES. Las devoluciones, cobros y otros ya salieron al registrarlos."
    Msj cuerpo, IIf(mNErr > 0, vbExclamation, vbInformation), "Movimientos revisados · v" & VERSION_MACRO
    If primeraErr > 0 Then Application.Goto Hoja(H_MOV).Cells(primeraErr, M_FOLIO), True
    Exit Sub

Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    ProtegerTodas
    Msj "No se pudo revisar la hoja MOVIMIENTOS." & vbCrLf & vbCrLf & "Paso en que falló: " & etapa & vbCrLf & _
        "Detalle: (" & numErr & ") " & msgErr & vbCrLf & vbCrLf & "CUSTODIA no se modificó.", vbCritical, "Error · v" & VERSION_MACRO
End Sub

' Tipo de movimiento normalizado (sin tildes, mayúsculas): INGRESO (= INCORPORACIÓN), DEVOLUCION, COBRO, PRORROGA, REINGRESO u OTRA ("" si no se entiende)
Private Function TipoCanon(ByVal v As Variant) As String
    Dim s As String
    s = UCase$(Trim$(Txt(v)))
    s = Replace(s, "Ó", "O"): s = Replace(s, "Í", "I"): s = Replace(s, "Á", "A"): s = Replace(s, "É", "E"): s = Replace(s, "Ú", "U")
    Select Case s
        Case "INGRESO", "INCORPORACION": TipoCanon = "INGRESO"   ' INCORPORACIÓN es lo que se ve; INGRESO queda como clave interna (y por las filas antiguas)
        Case "DEVOLUCION": TipoCanon = "DEVOLUCION"
        Case "COBRO": TipoCanon = "COBRO"
        Case "PRORROGA": TipoCanon = "PRORROGA"
        Case "REINGRESO": TipoCanon = "REINGRESO"
        Case "OTROS", "OTRA SALIDA", "OTRA", "OTRO": TipoCanon = "OTRA"
    End Select
End Function

Private Function TipoTxt(ByVal t As String) As String
    Select Case t
        Case "INGRESO": TipoTxt = "Incorporación"
        Case "DEVOLUCION": TipoTxt = "Devolución"
        Case "COBRO": TipoTxt = "Cobro"
        Case "PRORROGA": TipoTxt = "Prórroga"
        Case "REINGRESO": TipoTxt = "Reingreso"
        Case Else: TipoTxt = "Otros"
    End Select
End Function

' Motivo con el que la salida queda en HISTORIAL BAJAS
Private Function MotivoDeTipo(ByVal t As String) As String
    Select Case t
        Case "DEVOLUCION": MotivoDeTipo = "DEVOLUCIÓN"
        Case "COBRO": MotivoDeTipo = "COBRO"
        Case "PRORROGA": MotivoDeTipo = "PRÓRROGA"
        Case Else: MotivoDeTipo = "OTRO"
    End Select
End Function

' RUT sin puntos, guion ni espacios, en mayúscula ("76.189.308-4" -> "761893084")
Private Function RutPlano(ByVal v As Variant) As String
    Dim s As String
    s = UCase$(Trim$(Txt(v)))
    s = Replace(s, ".", ""): s = Replace(s, "-", ""): s = Replace(s, " ", "")
    RutPlano = s
End Function

' True si el dígito verificador del RUT (módulo 11) es correcto
Private Function RutValido(ByVal plano As String) As Boolean
    Dim cuerpo As String, dv As String, i As Long, suma As Long, mult As Long, resto As Long, esperado As String
    If Len(plano) < 2 Then Exit Function
    cuerpo = Left$(plano, Len(plano) - 1)
    dv = Right$(plano, 1)
    If cuerpo Like "*[!0-9]*" Then Exit Function
    mult = 2
    For i = Len(cuerpo) To 1 Step -1
        suma = suma + CLng(Mid$(cuerpo, i, 1)) * mult
        mult = mult + 1
        If mult > 7 Then mult = 2
    Next i
    resto = 11 - (suma Mod 11)
    If resto = 11 Then
        esperado = "0"
    ElseIf resto = 10 Then
        esperado = "K"
    Else
        esperado = CStr(resto)
    End If
    RutValido = (dv = esperado)
End Function

' Fila de datos (dentro de la hoja) del folio: primero CUSTODIA, si no está la GLOBAL. 0 si no hay datos.
Private Function FilaDatos(ByVal k As String, dC As Object, dG As Object, wsC As Worksheet, wsG As Worksheet, ByRef ws As Worksheet) As Long
    If dC.Exists(k) Then
        Set ws = wsC
        FilaDatos = CLng(dC(k)) + FILA_INI - 1
    ElseIf dG.Exists(k) Then
        Set ws = wsG
        FilaDatos = CLng(dG(k)) + FILA_INI - 1
    End If
End Function

' RUT (plano) del titular del folio, según CUSTODIA o GLOBAL; "" si no hay datos
Private Function RutDeFolio(ByVal k As String, dC As Object, dG As Object, wsC As Worksheet, wsG As Worksheet) As String
    Dim ws As Worksheet, fila As Long
    fila = FilaDatos(k, dC, dG, wsC, wsG, ws)
    If fila > 0 Then RutDeFolio = RutPlano(Txt(ws.Cells(fila, C_RUT).Value2) & Txt(ws.Cells(fila, 6).Value2))
End Function

' Cuándo y por qué salió un folio que está en el historial (para los avisos)
Private Function TextoSalidaHist(ByVal k As String, dH As Object, wsH As Worksheet) As String
    Dim fila As Long
    If Not dH.Exists(k) Then Exit Function
    fila = CLng(dH(k)) + FILA_INI - 1
    If Num(wsH.Cells(fila, C_HIST_FBAJA).Value2) > 0 Then
        TextoSalidaHist = " (salió el " & Format(Num(wsH.Cells(fila, C_HIST_FBAJA).Value2), "dd-mm-yyyy") & ", motivo " & Txt(wsH.Cells(fila, C_HIST_MOTIVO).Value2) & ")"
    Else
        TextoSalidaHist = " (salió sin fecha registrada, motivo " & Txt(wsH.Cells(fila, C_HIST_MOTIVO).Value2) & ")"
    End If
End Function

' Folio nuevo por el que fue reemplazado el antiguo de una prórroga que ya está PARA DEVOLUCIÓN ("" si no corresponde)
Private Function PdevReemplazadoPor(ByVal kr As String) As String
    Dim obs As String, pre As String, p As Long, q As Long
    On Error GoTo Fin
    If Not mdP.Exists(kr) Then Exit Function
    obs = Txt(Hoja(H_PDEV).Cells(CLng(mdP(kr)) + FILA_INI - 1, C_PD_OBS).Value2)
    pre = "Reemplazada por el folio "
    If Left$(obs, Len(pre)) <> pre Then Exit Function
    p = Len(pre) + 1
    q = InStr(p, obs, " ")
    If q = 0 Then q = Len(obs) + 1
    PdevReemplazadoPor = Mid$(obs, p, q - p)
Fin:
End Function

' Estado del folio en este momento del recorrido de la bitácora
Private Function EstadoDe(ByVal k As String, dC As Object, dH As Object) As String
    If mEF.Exists(k) Then
        EstadoDe = CStr(mEF(k))
    ElseIf dC.Exists(k) Then
        EstadoDe = E_EN
    ElseIf mdP.Exists(k) Then
        EstadoDe = E_PDEV
    ElseIf dH.Exists(k) Then
        EstadoDe = E_HIST
    Else
        EstadoDe = E_NO
    End If
End Function

' Anota el estado inicial de un folio la primera vez que la bitácora lo toca
Private Sub Tocar(ByVal k As String, dC As Object, dH As Object)
    If mBase.Exists(k) Then Exit Sub
    If dC.Exists(k) Then
        mBase.Add k, E_EN
    ElseIf mdP.Exists(k) Then
        mBase.Add k, E_PDEV
    ElseIf dH.Exists(k) Then
        mBase.Add k, E_HIST
    Else
        mBase.Add k, E_NO
    End If
End Sub

' Estado de un movimiento frente a la GLOBAL: OK / REVISAR / ESPERADO. debeEstar = tras el movimiento Contabilidad debería informar el folio.
Private Function FrenteGlobal(ByVal hayG As Boolean, ByVal enGlobal As Boolean, ByVal debeEstar As Boolean, ByVal f As Double, _
        ByVal corte As Double, ByRef codigo As Long) As String
    Dim reflejado As Boolean
    codigo = 0
    If Not hayG Then
        FrenteGlobal = "Aún no hay GLOBAL cargada"
        Exit Function
    End If
    reflejado = (enGlobal = debeEstar)
    If f <= corte Then
        If reflejado Then
            codigo = 1
            FrenteGlobal = "OK · Contabilidad ya lo refleja"
        Else
            codigo = 2
            FrenteGlobal = "REVISAR · es anterior al corte y " & IIf(debeEstar, "Contabilidad no lo informa", "Contabilidad aún lo informa")
        End If
    Else
        If reflejado Then
            codigo = 2
            FrenteGlobal = "REVISAR · la fecha es posterior al corte pero Contabilidad ya lo refleja (¿fecha mal escrita?)"
        Else
            codigo = 3
            FrenteGlobal = "ESPERADO · posterior al corte (" & Format(corte, "dd-mm-yyyy") & "): se verá en la próxima GLOBAL"
        End If
    End If
End Function

' Qué tan grave es un resultado frente a la GLOBAL: REVISAR (2) > ESPERADO (3) > OK (1)
Private Function Gravedad(ByVal codigo As Long) As Long
    Select Case codigo
        Case 2: Gravedad = 3
        Case 3: Gravedad = 2
        Case 1: Gravedad = 1
    End Select
End Function

' Revisa TODA la hoja MOVIMIENTOS (sin modificar nada; si mNE > 0 suma esas filas de prueba al final): valida cada fila abierta en orden, sigue el estado de cada folio y deja
' los resultados en las variables mRes (columnas K:N), mAcc (qué haría CERRAR MES), mEF (estado final por folio), contadores, etc.
Private Sub AnalizarBitacora()
    Dim wsM As Worksheet, wsC As Worksheet, wsH As Worksheet, wsG As Worksheet
    Dim dC As Object, dH As Object, dG As Object, dSal As Object, dIng As Object
    Dim r As Long, j As Long, filaHoja As Long, idx As Long, nF As Long, c1 As Long, c2 As Long, codAnt As Long
    Dim k As String, kr As String, tipo As String, e As String, aviso As String, est As String, glo As String, falta As String
    Dim cur As String, cur2 As String, nuevoEst As String, accion As String, rutF As String, glo2 As String
    Dim f As Double, fr As Double, ok As Boolean, hoy As Double, corte As Double, hayG As Boolean
    Dim nE As Long, nH As Long, aux() As Variant, vH As Variant, rr As Long, cc As Long, yaFuera As Boolean

    nE = mNE: mNE = 0                                        ' las filas de prueba (REGISTRAR) se usan una sola vez
    Set mEF = NuevoDic(): Set mBase = NuevoDic(): Set mFF = NuevoDic()
    Set mdP = DicFolios(Hoja(H_PDEV))                        ' folios PARA DEVOLUCIÓN (fuera de custodia, esperando al cliente)
    Set dSal = NuevoDic(): Set dIng = NuevoDic()
    Set mSalFila = dSal                                      ' folio -> fila de la bitácora con su salida (la usan el formulario y la ventanilla)
    mNIng = 0: mNSal = 0: mNPro = 0: mNRei = 0: mNPend = 0: mNRet = 0: mNErr = 0: mNAb = 0: mNCerr = 0
    mMovOk = 0: mMovRev = 0: mMovEsp = 0
    Set wsM = Hoja(H_MOV): Set wsC = Hoja(H_CUST): Set wsH = Hoja(H_HIST): Set wsG = Hoja(H_GLOBAL)
    nH = UltimaFilaDatos(wsM, M_OBS, MOV_INI) - MOV_INI + 1
    If nH < 0 Then nH = 0
    mNH = nH                                                 ' filas reales de la hoja (sin las de prueba)
    mN = nH + nE
    If mN <= 0 Then
        mN = 0
        Exit Sub
    End If
    If nE = 0 Then
        mA = wsM.Cells(MOV_INI, 1).Resize(mN, NC_MOV).Value2
    Else                                                     ' filas de la hoja + filas de prueba al final (abiertas, sin escribirlas)
        ReDim aux(1 To mN, 1 To NC_MOV)
        If nH > 0 Then
            vH = wsM.Cells(MOV_INI, 1).Resize(nH, NC_MOV).Value2
            For rr = 1 To nH
                For cc = 1 To NC_MOV
                    aux(rr, cc) = vH(rr, cc)
                Next cc
            Next rr
        End If
        For rr = 1 To nE
            For cc = 1 To M_OBS
                aux(nH + rr, cc) = mExtra(rr, cc)
            Next cc
        Next rr
        mA = aux
    End If
    Set dC = DicFolios(wsC): Set dH = DicFolios(wsH): Set dG = DicFolios(wsG)
    hayG = (NumFilas(wsG) > 0)
    corte = FechaCorte()
    hoy = CDbl(Date)
    ReDim mRes(1 To mN, 1 To 4): ReDim mAcc(1 To mN): ReDim mFecha(1 To mN): ReDim mFol(1 To mN)
    ReDim mAnt(1 To mN): ReDim mTip(1 To mN): ReDim mPar(1 To mN): ReDim mHer(1 To mN, 1 To 3): ReDim mCod(1 To mN)

    For r = 1 To mN
        filaHoja = r + MOV_INI - 1
        If Txt(mA(r, M_CIERRE)) <> "" Then
            mNCerr = mNCerr + 1                                  ' fila ya cerrada: se conserva tal cual
            For j = 1 To 4: mRes(r, j) = mA(r, M_ESTADO + j - 1): Next j
        ElseIf FilaMovVacia(mA, r) Then
            ' fila en blanco: nada que revisar
        Else
            mNAb = mNAb + 1
            e = "": aviso = "": est = "": glo = "": nuevoEst = "": accion = ""

            ' --- Datos básicos
            tipo = TipoCanon(mA(r, M_TIPO))
            k = KeyFolio(mA(r, M_FOLIO))
            kr = ""
            If tipo = "" Then
                e = "Falta el Tipo o no es de la lista (INCORPORACIÓN, DEVOLUCIÓN, COBRO, PRÓRROGA, REINGRESO, OTROS)."
            ElseIf Not EsFolioNumerico(k) Then
                e = "Falta el Folio o no es un número."
            End If
            If e = "" Then
                f = AFecha(mA(r, M_FECHA), ok)
                If Not ok Then
                    e = "Falta la fecha del documento (o no es una fecha válida)."
                ElseIf f > hoy Then
                    e = "La fecha del documento está en el futuro: revísala."
                End If
            End If
            If e = "" Then
                If (tipo = "INGRESO" Or tipo = "DEVOLUCION" Or tipo = "PRORROGA") And Txt(mA(r, M_NDOC)) = "" Then
                    e = "Falta el N° de documento de Garantías (viene en el correo)."
                ElseIf tipo = "OTRA" And Txt(mA(r, M_OBS)) = "" Then
                    e = "En OTROS escribe la observación (qué se solicitó)."
                End If
            End If
            If e = "" And tipo = "PRORROGA" Then
                kr = KeyFolio(mA(r, M_REEMPLAZA))
                If Not EsFolioNumerico(kr) Then
                    e = "En PRÓRROGA anota en «Reemplaza a» el folio antiguo."
                ElseIf kr = k Then
                    e = "El folio antiguo no puede ser el mismo que el nuevo."
                End If
            End If
            mFol(r) = k: mAnt(r) = kr: mTip(r) = tipo: mFecha(r) = f

            ' --- Reglas de cada tipo de movimiento (primero se revisa todo; el estado del folio cambia solo si no hay error)
            If e = "" Then
                cur = EstadoDe(k, dC, dH)
                Select Case tipo
                Case "INGRESO"
                    Select Case cur
                        Case E_NO
                            nuevoEst = E_NUEVO: accion = "ADD": est = "Incorporado"
                        Case E_NUEVO, E_REING
                            e = "Este folio ya está registrado como incorporación (fila " & CStr(dIng(k)) & ")."
                        Case E_EN
                            e = "Este folio ya está en CUSTODIA."
                        Case E_PDEV
                            e = "Este folio está PARA DEVOLUCIÓN (fuera de custodia). Si volvió a las cajas, usa REINGRESO."
                        Case E_SALIO
                            e = "Este folio salió de custodia en esta misma lista."
                        Case Else
                            e = "Este folio ya salió de custodia" & TextoSalidaHist(k, dH, wsH) & ". Si volvió, usa REINGRESO."
                    End Select

                Case "DEVOLUCION", "COBRO", "OTRA"
                    Select Case cur
                        Case E_EN
                            Select Case tipo
                                Case "DEVOLUCION": nuevoEst = E_PDEV: accion = "PDEV": est = ESTADO_PEND
                                Case "COBRO": nuevoEst = E_SALIO: accion = "COBR": est = "Enviada a cobro"
                                Case Else: nuevoEst = E_SALIO: accion = "OTRO": est = "Sale de custodia (otros)"
                            End Select
                        Case E_NUEVO, E_REING
                            e = "Este folio aún no está en CUSTODIA (su incorporación se aplica con CERRAR MES): primero cierra el mes."
                        Case E_PDEV
                            e = "Este folio ya está PARA DEVOLUCIÓN (fuera de custodia)."
                        Case E_SALIO
                            e = "Este folio ya salió de custodia en esta misma lista."
                        Case E_NO
                            e = "Este folio no está en CUSTODIA ni en el historial: revisa el número."
                        Case Else
                            e = "Este folio ya salió de custodia" & TextoSalidaHist(k, dH, wsH) & ". Si volvió, usa REINGRESO."
                    End Select

                Case "PRORROGA"
                    cur2 = EstadoDe(kr, dC, dH)
                    yaFuera = False
                    If cur2 = E_PDEV And Not mEF.Exists(kr) Then yaFuera = (PdevReemplazadoPor(kr) = k)
                    If cur2 <> E_EN And Not yaFuera Then
                        e = "El folio antiguo " & kr & " no está EN CUSTODIA o ya tiene otro movimiento."
                    ElseIf cur = E_NO Then
                        nuevoEst = E_NUEVO: accion = "PRO": est = "Prórroga: el antiguo sale PARA DEVOLUCIÓN; el nuevo entra al cerrar el mes"
                    ElseIf cur = E_EN Or cur = E_NUEVO Then
                        nuevoEst = cur: accion = "PRL": est = "Prórroga: el antiguo sale PARA DEVOLUCIÓN"
                        aviso = "El folio nuevo ya estaba en custodia: solo sale el antiguo."
                    Else
                        e = "El folio nuevo ya tiene otro movimiento o salió de custodia" & TextoSalidaHist(k, dH, wsH) & "."
                    End If

                Case "REINGRESO"
                    Select Case cur
                        Case E_HIST
                            nuevoEst = E_REING: accion = "READD": est = "Reingreso (entra al cerrar el mes)"
                        Case E_PDEV
                            If mEF.Exists(k) Then
                                e = "Este folio ya tiene otro movimiento en esta lista."
                            Else
                                nuevoEst = E_EN: accion = "BACKP": est = "Vuelve de PARA DEVOLUCIÓN a CUSTODIA"
                            End If
                        Case E_SALIO
                            e = "Este folio salió de custodia en esta misma lista."
                        Case E_EN
                            e = "Este folio ya está EN CUSTODIA: no hay nada que reingresar."
                        Case E_NUEVO, E_REING
                            e = "Este folio ya está en custodia por una incorporación de la bitácora."
                        Case Else
                            e = "Este folio no existe en CUSTODIA, PARA DEVOLUCIÓN ni en el historial. Si es nuevo, usa INCORPORACIÓN."
                    End Select
                End Select
            End If

            ' --- Resultado de la fila
            If e <> "" Then
                mNErr = mNErr + 1
                mRes(r, 1) = "ERROR": mRes(r, 2) = e
            Else
                Tocar k, dC, dH
                If kr <> "" Then Tocar kr, dC, dH
                If nuevoEst <> "" Then
                    mEF(k) = nuevoEst: mFF(k) = f
                    If nuevoEst = E_PDEV Or nuevoEst = E_SALIO Then dSal(k) = filaHoja
                    If nuevoEst = E_NUEVO Or nuevoEst = E_REING Then dIng(k) = filaHoja
                End If
                If tipo = "PRORROGA" Then
                    mEF(kr) = E_PDEV: mFF(kr) = f: dSal(kr) = filaHoja
                End If
                mAcc(r) = accion
                Select Case tipo
                    Case "INGRESO": mNIng = mNIng + 1
                    Case "PRORROGA": mNPro = mNPro + 1
                    Case "REINGRESO": mNRei = mNRei + 1
                    Case Else: mNSal = mNSal + 1
                End Select
                If accion = "PDEV" Or accion = "PRO" Or accion = "PRL" Then mNPend = mNPend + 1
                If accion = "COBR" Or accion = "OTRO" Then mNRet = mNRet + 1
                mRes(r, 1) = est: mRes(r, 2) = aviso

                ' Estado frente a la GLOBAL (el folio nuevo debe estar informado; el que sale o queda adjunto, no)
                c1 = 0: c2 = 0
                Select Case tipo
                    Case "INGRESO", "REINGRESO"
                        glo = FrenteGlobal(hayG, dG.Exists(k), True, f, corte, c1)
                    Case "PRORROGA"
                        glo = FrenteGlobal(hayG, dG.Exists(k), True, f, corte, c1)
                        glo2 = FrenteGlobal(hayG, dG.Exists(kr), False, f, corte, c2)
                        If Gravedad(c2) > Gravedad(c1) Then
                            glo = glo2 & " (folio antiguo)": c1 = c2
                        End If
                    Case Else
                        glo = FrenteGlobal(hayG, dG.Exists(k), False, f, corte, c1)
                End Select
                mRes(r, 4) = glo
                mCod(r) = c1
                If c1 = 1 Then mMovOk = mMovOk + 1
                If c1 = 2 Then mMovRev = mMovRev + 1
                If c1 = 3 Then mMovEsp = mMovEsp + 1
            End If
        End If
    Next r
End Sub

' Fila sin nada que revisar: sin folio y sin datos del retiro, de la prórroga ni observación
' (Fecha, Tipo y N° solos no cuentan: son los datos que se repiten hacia abajo)
Private Function FilaMovVacia(a As Variant, ByVal r As Long) As Boolean
    Dim j As Long
    FilaMovVacia = False
    If Txt(a(r, M_FOLIO)) <> "" Then Exit Function
    For j = M_REEMPLAZA To M_OBS
        If Txt(a(r, j)) <> "" Then Exit Function
    Next j
    FilaMovVacia = True
End Function

' Escribe en la hoja el resultado de AnalizarBitacora: columnas Estado, Aviso, Documento y Frente a la GLOBAL, y los datos
' que la fila heredó de la de arriba (Tipo, fecha y N° de documento). La columna Documento (emisor · deudor · RUT · monto)
' solo se arma para las filas abiertas; las cerradas conservan lo que tenían.
Private Sub EscribirBitacora()
    Dim wsM As Worksheet, r As Long, fila As Long, k As String
    If mN = 0 Then Exit Sub
    Set wsM = Hoja(H_MOV)
    For r = 1 To mN
        If Txt(mA(r, M_CIERRE)) = "" Then
            k = KeyFolio(mA(r, M_FOLIO))
            If k = "" Then
                mRes(r, 3) = Empty
            Else
                mRes(r, 3) = DatosDeFolio(k) & IIf(mAnt(r) <> "", "   (antiguo: folio " & mAnt(r) & ")", "")
            End If
        End If
    Next r
    Desproteger wsM
    wsM.Cells(MOV_INI, M_ESTADO).Resize(mN, 4).Value2 = mRes
    For r = 1 To mN
        fila = MOV_INI + r - 1
        If mHer(r, 1) Then wsM.Cells(fila, M_FECHA).Value2 = mA(r, M_FECHA)
        If mHer(r, 2) Then wsM.Cells(fila, M_TIPO).Value2 = mA(r, M_TIPO)
        If mHer(r, 3) Then wsM.Cells(fila, M_NDOC).Value2 = mA(r, M_NDOC)
    Next r
    Proteger wsM
End Sub

' Texto "emisor · deudor (RUT) · monto" de una fila de datos (CUSTODIA, GLOBAL o HISTORIAL BAJAS)
Private Function TextoDoc(ws As Worksheet, ByVal fila As Long) As String
    TextoDoc = Left$(Txt(ws.Cells(fila, 4).Value2), 28) & " · " & Left$(Txt(ws.Cells(fila, 7).Value2), 34) & " (RUT " & _
               Txt(ws.Cells(fila, C_RUT).Value2) & "-" & Txt(ws.Cells(fila, 6).Value2) & ") · $ " & FmtMiles(Num(ws.Cells(fila, C_MONTO).Value2))
End Function

' Datos de un folio: lo busca en CUSTODIA, en la GLOBAL y en el historial (Application.Match: rápido aun con 20.000 filas)
Public Function DatosDeFolio(ByVal k As String) As String
    Dim hojas As Variant, sufijos As Variant, i As Long, v As Variant, ws As Worksheet, n As Long
    If Not EsFolioNumerico(k) Then
        DatosDeFolio = "El folio debe ser un número"
        Exit Function
    End If
    hojas = Array(H_CUST, H_PDEV, H_GLOBAL, H_HIST)
    sufijos = Array("", " · PARA DEVOLUCIÓN (fuera de custodia)", " · aún no está en CUSTODIA (datos de la GLOBAL)", " · ya salió de custodia")
    For i = 0 To 3
        Set ws = Hoja(CStr(hojas(i)))
        n = NumFilas(ws)
        If n > 0 Then
            v = Application.Match(CDbl(k), ws.Range(ws.Cells(FILA_INI, C_FOLIO), ws.Cells(FILA_INI + n - 1, C_FOLIO)), 0)
            If Not IsError(v) Then
                DatosDeFolio = TextoDoc(ws, CLng(v) + FILA_INI - 1) & sufijos(i)
                Exit Function
            End If
        End If
    Next i
    DatosDeFolio = TXT_NOEXISTE
End Function

' Línea de la portada y contadores de MOVIMIENTOS con el estado de la bitácora (se pintan según haya errores o por revisar)
Private Sub ActualizarLineaMov()
    Dim wsI As Worksheet, wsV As Worksheet, s As String, rf As Long, rt As Long, gf As Long, gt As Long, nP As Long, nC As Long
    On Error Resume Next
    Set wsI = Hoja(H_INICIO)
    Set wsV = Hoja(H_MOV)
    nC = NumFilas(Hoja(H_CUST)): nP = NumFilas(Hoja(H_PDEV))
    If mNAb = 0 Then
        s = "Al día: nada por aplicar.   EN CUSTODIA: " & FmtMiles(nC) & "   ·   PARA DEVOLUCIÓN: " & FmtMiles(nP)
    Else
        s = "Por aplicar con CERRAR MES: " & mNIng & " incorporación(es) · " & mNRei & " reingreso(s) · " & mNPro & " prórroga(s)" & _
            IIf(mNErr > 0, "   |   ATENCIÓN: " & mNErr & " con error", "") & _
            IIf(mMovOk + mMovRev + mMovEsp > 0, "   |   frente a la GLOBAL: " & mMovOk & " OK · " & mMovRev & " por revisar · " & mMovEsp & " esperados", "") & _
            "   |   EN CUSTODIA: " & FmtMiles(nC) & " · PARA DEVOLUCIÓN: " & FmtMiles(nP)
    End If
    If mNAb = 0 Then
        rf = RGB(247, 249, 252): rt = RGB(31, 56, 100)
    ElseIf mNErr > 0 Or mMovRev > 0 Then
        rf = RGB(252, 228, 228): rt = RGB(156, 0, 6)
    ElseIf mMovEsp > 0 Then
        rf = RGB(255, 242, 204): rt = RGB(156, 87, 0)
    Else
        rf = RGB(226, 239, 218): rt = RGB(55, 86, 35)
    End If
    Desproteger wsI
    With wsI.Range(K_MOV)
        .Value = s
        If mNAb = 0 Then
            .MergeArea.Interior.Color = RGB(241, 245, 249): .MergeArea.Font.Color = RGB(51, 65, 85)
        ElseIf mNErr > 0 Or mMovRev > 0 Then
            .MergeArea.Interior.Color = RGB(254, 226, 226): .MergeArea.Font.Color = RGB(153, 27, 27)
        ElseIf mMovEsp > 0 Then
            .MergeArea.Interior.Color = RGB(254, 243, 199): .MergeArea.Font.Color = RGB(146, 64, 14)
        Else
            .MergeArea.Interior.Color = RGB(220, 252, 231): .MergeArea.Font.Color = RGB(22, 101, 52)
        End If
    End With
    Proteger wsI
    Desproteger wsV                                      ' contadores y línea de estado de la bitácora
    wsV.Range("A" & MOV_CNT & ":J" & MOV_CNT).Value2 = Array(mNIng, mNRei, mNPro, mNErr, mMovOk, mMovRev, mMovEsp, mNAb, nP, nC)
    If mNErr > 0 Then
        gf = RGB(255, 199, 206): gt = RGB(156, 0, 6)
    Else
        gf = RGB(226, 239, 218): gt = RGB(55, 86, 35)
    End If
    wsV.Range("D" & MOV_CNT).Interior.Color = gf: wsV.Range("D" & MOV_CNT).Font.Color = gt
    If mMovRev > 0 Then
        gf = RGB(255, 199, 206): gt = RGB(156, 0, 6)
    Else
        gf = RGB(226, 239, 218): gt = RGB(55, 86, 35)
    End If
    wsV.Range("F" & MOV_CNT).Interior.Color = gf: wsV.Range("F" & MOV_CNT).Font.Color = gt
    With wsV.Range(MOV_LINEA)
        .Value = s
        .MergeArea.Interior.Color = rf
        .MergeArea.Font.Color = rt
    End With
    Proteger wsV
    ActualizarPasosDesdeHojas                          ' estados de los pasos y SIGUIENTE PASO
End Sub

Private Function UltimaFilaDatos(ws As Worksheet, ByVal nCols As Long, ByVal filaIni As Long) As Long
    Dim c As Long, u As Long, m As Long
    For c = 1 To nCols
        u = ws.Cells(ws.Rows.Count, c).End(xlUp).Row
        If u > m Then m = u
    Next c
    If m < filaIni Then m = filaIni - 1
    UltimaFilaDatos = m
End Function

' Fecha como número de serie (entera); ok=False si no es una fecha válida
Private Function AFecha(ByVal v As Variant, ByRef ok As Boolean) As Double
    ok = False
    If IsError(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbString Then
        If Trim$(CStr(v)) = "" Then Exit Function
        If IsDate(v) Then
            AFecha = Int(CDbl(CDate(v)))
            ok = True
        End If
    ElseIf IsNumeric(v) Then
        If CDbl(v) > 0 And CDbl(v) < 2958466 Then
            AFecha = Int(CDbl(v))
            ok = True
        End If
    End If
End Function

'==============================================================================
' RESUMEN (botón de la hoja MOVIMIENTOS): dónde está cada boleta hoy y cómo se compara con la GLOBAL, sin modificar nada
'==============================================================================
Public Sub ResumenMes()
    Dim etapa As String, msgErr As String, numErr As Long, s As String
    Dim wsG As Worksheet, g As Variant, nG As Long, nC As Long, nP As Long, nH As Long, r As Long, k As String, kv As Variant
    Dim dC As Object, dP As Object, dH As Object, dG As Object
    Dim enC As Long, enP As Long, enB As Long, enH As Long, sinC As Long, custSinG As Long, corte As Double, hayG As Boolean
    On Error GoTo Fallo
    etapa = "revisando la bitácora"
    AnalizarBitacora
    Set wsG = Hoja(H_GLOBAL): nG = NumFilas(wsG): hayG = (nG > 0): corte = FechaCorte()
    nC = NumFilas(Hoja(H_CUST)): nP = NumFilas(Hoja(H_PDEV)): nH = NumFilas(Hoja(H_HIST))
    s = "RESUMEN (hoy)" & vbCrLf & vbCrLf & _
        "   EN CUSTODIA (cajas fuertes):  " & FmtMiles(nC) & vbCrLf & _
        "   PARA DEVOLUCIÓN (archivadores, esperan al cliente):  " & FmtMiles(nP) & vbCrLf & _
        "   Por aplicar con CERRAR MES:  " & mNIng & " incorporación(es) · " & mNRei & " reingreso(s) · " & mNPro & " prórroga(s)" & vbCrLf & _
        "   HISTORIAL BAJAS (ya salieron):  " & FmtMiles(nH) & vbCrLf
    If hayG Then
        etapa = "comparando con la GLOBAL"
        Set dC = DicFolios(Hoja(H_CUST)): Set dP = DicFolios(Hoja(H_PDEV)): Set dH = DicFolios(Hoja(H_HIST)): Set dG = NuevoDic()
        g = LeerColumna(wsG, C_FOLIO, FILA_INI, FILA_INI + nG - 1)
        For r = 1 To nG
            k = KeyFolio(g(r, 1))
            If k <> "" Then
                If Not dG.Exists(k) Then dG.Add k, 1
                If dC.Exists(k) Then
                    enC = enC + 1
                ElseIf dP.Exists(k) Then
                    enP = enP + 1
                ElseIf mEF.Exists(k) Then
                    enB = enB + 1
                ElseIf dH.Exists(k) Then
                    enH = enH + 1
                Else
                    sinC = sinC + 1
                End If
            End If
        Next r
        For Each kv In dC.Keys
            If Not dG.Exists(CStr(kv)) Then custSinG = custSinG + 1
        Next kv
        s = s & vbCrLf & "Frente a la GLOBAL del corte " & Format(corte, "dd-mm-yyyy") & " (" & FmtMiles(nG) & " documentos):" & vbCrLf & _
            "   • están en CUSTODIA: " & FmtMiles(enC) & vbCrLf & _
            IIf(enP > 0, "   • PARA DEVOLUCIÓN que Contabilidad aún informa: " & FmtMiles(enP) & vbCrLf, "") & _
            IIf(enB > 0, "   • incorporaciones de la bitácora (entran con CERRAR MES): " & FmtMiles(enB) & vbCrLf, "") & _
            IIf(enH > 0, "   • salidas ya registradas que Contabilidad aún informa: " & FmtMiles(enH) & vbCrLf, "") & _
            "   • no están en CUSTODIA ni explicadas (se buscan en las cajas): " & FmtMiles(sinC) & vbCrLf & _
            "   EN CUSTODIA que Contabilidad no informa (alertas de BAJA): " & FmtMiles(custSinG) & vbCrLf
    Else
        s = s & vbCrLf & "Aún no hay GLOBAL cargada: la comparación con Contabilidad se hace en el paso 1."
    End If
    If mNErr > 0 Then s = s & vbCrLf & "ATENCIÓN: " & mNErr & " fila(s) con error en la bitácora."
    Msj s, vbInformation, "Resumen · v" & VERSION_MACRO
    Exit Sub

Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    ProtegerTodas
    Msj "No se pudo armar el resumen." & vbCrLf & vbCrLf & "Paso en que falló: " & etapa & vbCrLf & "Detalle: (" & numErr & ") " & msgErr, vbCritical, "Error · v" & VERSION_MACRO
End Sub

'==============================================================================
' PASO 5 - CERRAR MES: aplica los movimientos firmes a CUSTODIA / HISTORIAL BAJAS / INCIDENCIAS y archiva sus filas
'   Se aplica solo lo que ya es firme: fecha del documento <= corte de la GLOBAL y datos disponibles
'   (una incorporación necesita que la GLOBAL la informe, porque de ahí salen sus datos).
'   Queda abierto para el mes siguiente: lo pendiente de retiro, lo posterior al corte y lo que aún no se puede aplicar.
'==============================================================================
Public Sub CerrarMes()
    Dim nInm As Long, nIm1 As Long, nIm2 As Long, nIm3 As Long, nIm4 As Long
    Dim wsC As Worksheet, wsH As Worksheet, wsG As Worksheet, wsM As Worksheet, wsI As Worksheet
    Dim c As Variant, g As Variant, h As Variant, inc As Variant
    Dim dC As Object, dH As Object, dG As Object, dAddOk As Object, dNuevo As Object, dQuitar As Object, dInc As Object
    Dim aplicar() As Boolean, addC() As Variant, hist() As Variant, nuevo() As Variant, cierre() As Variant
    Dim nC As Long, nI As Long, r As Long, j As Long, idx As Long, si As Long, k As String, kr As String, ks As String, nBajas As Long
    Dim nAdd As Long, nHist As Long, nKeep As Long, nQuitC As Long, nQuitN As Long, nRes As Long
    Dim nIng As Long, nOut As Long, nPro As Long, nRea As Long, nNada As Long, nQuedan As Long, nAplica As Long
    Dim corte As Double, fb As Double, periodo As String, ok As Boolean, okNuevo As Boolean, okAnt As Boolean
    Dim etapa As String, rutaResp As String, msgErr As String, numErr As Long, t0 As Double, txtCierre As String

    On Error GoTo Fallo
    etapa = "revisando la bitácora"
    Set wsC = Hoja(H_CUST): Set wsH = Hoja(H_HIST): Set wsG = Hoja(H_GLOBAL): Set wsM = Hoja(H_MOV): Set wsI = Hoja(H_INC)
    If NumFilas(wsG) = 0 Then
        Msj "Primero carga la GLOBAL del mes (paso 1): el cierre necesita su fecha de corte y los datos de las incorporaciones.", vbExclamation, TIT
        Exit Sub
    End If
    AnalizarBitacora
    If mNAb = 0 Then
        Msj "No hay movimientos abiertos en la hoja MOVIMIENTOS: no hay nada que cerrar.", vbInformation, TIT
        Exit Sub
    End If
    If mNErr > 0 Then
        EscribirBitacora
        Msj "No se puede cerrar el mes: hay " & mNErr & " fila(s) con error en MOVIMIENTOS." & vbCrLf & _
            "Corrígelas (la columna Aviso dice qué hacer) y vuelve a presionar CERRAR MES.", vbExclamation, TIT
        Exit Sub
    End If

    ' --- Salidas que quedaron pendientes por una falla anterior (en el uso normal se aplican al registrar el correo)
    Set dC = DicFolios(Hoja(H_CUST))
    For r = 1 To mN
        If Txt(mA(r, M_CIERRE)) = "" Then
            Select Case mAcc(r)
                Case "PDEV", "COBR", "OTRO", "BACKP", "PRL": nInm = nInm + 1
                Case "PRO": If dC.Exists(mAnt(r)) Then nInm = nInm + 1
            End Select
        End If
    Next r
    If nInm > 0 Then
        etapa = "aplicando salidas pendientes"
        If Not Respaldo("antes_salidas", rutaResp) Then Exit Sub
        AplicarInmediatas nIm1, nIm2, nIm3, nIm4
        AnalizarBitacora
        If mNAb = 0 Then
            ActualizarIndicadores
            Msj "Se aplicaron " & nInm & " salida(s) que habían quedado pendientes. No hay más movimientos que cerrar.", vbInformation, TIT
            Exit Sub
        End If
    End If

    ' --- Qué se puede aplicar ahora
    corte = FechaCorte()
    periodo = PeriodoActual()
    If periodo = "" Then periodo = NombreMes(CDate(corte))
    Set dC = DicFolios(wsC): Set dH = DicFolios(wsH): Set dG = DicFolios(wsG)
    Set dAddOk = NuevoDic(): Set dNuevo = NuevoDic(): Set dQuitar = NuevoDic()
    ReDim aplicar(1 To mN)
    For r = 1 To mN                                       ' 1) lo que agrega boletas a CUSTODIA
        k = mFol(r)
        Select Case mAcc(r)
            Case "ADD"
                If mFecha(r) <= corte And dG.Exists(k) Then aplicar(r) = True: dAddOk.Add k, r
            Case "READD"
                If mFecha(r) <= corte And dH.Exists(k) Then aplicar(r) = True: dAddOk.Add k, r
        End Select
    Next r
    For r = 1 To mN                                       ' 2) lo demás
        k = mFol(r): kr = mAnt(r)
        Select Case mAcc(r)
            Case "PRO"                                    ' el antiguo ya salió al registrar; ahora entra el nuevo con los datos de la GLOBAL
                If mFecha(r) <= corte And dG.Exists(k) Then aplicar(r) = True
            Case "NADA", "ANULADA"
                If mFecha(r) <= corte Then aplicar(r) = True
        End Select
    Next r
    For r = 1 To mN                                       ' 3) la salida anulada y su reingreso se cierran juntas
        If mPar(r) > 0 Then
            If aplicar(r) <> aplicar(mPar(r)) Then
                aplicar(r) = False: aplicar(mPar(r)) = False
            End If
        End If
    Next r
    For r = 1 To mN
        If aplicar(r) Then
            nAplica = nAplica + 1
            Select Case mAcc(r)
                Case "ADD": nIng = nIng + 1
                Case "READD": nRea = nRea + 1
                Case "PRO": nPro = nPro + 1
                Case Else: nNada = nNada + 1
            End Select
        ElseIf mAcc(r) <> "" Or mRes(r, 1) = ESTADO_PEND Then
            nQuedan = nQuedan + 1
        End If
    Next r
    If nAplica = 0 Then
        EscribirBitacora
        Msj "Por ahora no hay movimientos firmes para cerrar." & vbCrLf & vbCrLf & _
            "Quedan abiertos: " & nQuedan & " (pendientes de retiro, posteriores al corte " & Format(corte, "dd-mm-yyyy") & _
            " o que la GLOBAL aún no informa).", vbInformation, TIT
        Exit Sub
    End If
    If Msj("CERRAR MES (corte " & Format(corte, "dd-mm-yyyy") & ")" & vbCrLf & vbCrLf & _
           "Se aplicarán " & nAplica & " movimiento(s):" & vbCrLf & _
           "   • Incorporaciones a CUSTODIA: " & nIng & vbCrLf & _
           "   • Reingresos desde el HISTORIAL BAJAS: " & nRea & vbCrLf & _
           "   • Prórrogas (entra el folio nuevo): " & nPro & vbCrLf & vbCrLf & _
           "Quedan abiertos para el mes siguiente: " & nQuedan & vbCrLf & vbCrLf & _
           "Antes se guarda un respaldo. ¿Confirmas?", vbQuestion + vbYesNo, "Cerrar mes") = vbNo Then Exit Sub

    t0 = Timer
    etapa = "guardando el respaldo"
    If Not Respaldo("antes_cierre", rutaResp) Then Exit Sub
    EscribirBitacora                                      ' deja el estado de cada fila escrito antes de cerrarla
    Acelerar True

    ' --- Armar en memoria
    etapa = "armando los cambios"
    nC = NumFilas(wsC)
    If nC > 0 Then c = Leer(wsC, NC_CUST)
    g = Leer(wsG, NDAT)
    If nRea > 0 Then h = Leer(wsH, NC_HIST)
    nI = NumFilas(wsI)
    Set dInc = NuevoDic()
    If nI > 0 Then
        inc = Leer(wsI, NC_INC)
        For r = 1 To nI
            k = KeyFolio(inc(r, C_FOLIO))
            If k <> "" Then
                If Not dInc.Exists(k) Then dInc.Add k, r
            End If
        Next r
    End If
    ReDim addC(1 To nAplica + 1, 1 To NC_CUST)
    ReDim hist(1 To 2 * nAplica + 1, 1 To NC_HIST)

    For r = 1 To mN                                       ' A) boletas que entran
        If aplicar(r) Then
            k = mFol(r)
            Select Case mAcc(r)
                Case "ADD", "PRO"
                    nAdd = nAdd + 1
                    idx = CLng(dG(k))
                    For j = 1 To NDAT: addC(nAdd, j) = g(idx, j): Next j
                    addC(nAdd, C_CUST_FING) = mFecha(r)
                    addC(nAdd, C_CUST_PER) = periodo
                    addC(nAdd, C_CUST_OBS) = ObsIngreso(r)
                    dNuevo.Add k, nAdd
                Case "READD"
                    nAdd = nAdd + 1
                    idx = CLng(dH(k))
                    For j = 1 To NDAT: addC(nAdd, j) = h(idx, j): Next j
                    addC(nAdd, C_CUST_FING) = mFecha(r)
                    addC(nAdd, C_CUST_PER) = periodo
                    addC(nAdd, C_CUST_OBS) = "REINGRESO " & Format(mFecha(r), "dd-mm-yyyy") & " · salida anterior: " & Txt(h(idx, C_HIST_MOTIVO)) & _
                        IIf(Txt(mA(r, M_OBS)) <> "", " · " & Txt(mA(r, M_OBS)), "")
                    dNuevo.Add k, nAdd
            End Select
            If dNuevo.Exists(k) Then
                If dInc.Exists(k) Then                    ' una incidencia vigente que ya llegó: queda resuelta
                    idx = CLng(dInc(k))
                    If UCase$(Txt(inc(idx, C_INC_ESTADO))) <> "RESUELTA" Then
                        nRes = nRes + 1
                        inc(idx, C_INC_PERREV) = periodo
                        inc(idx, C_INC_ESTADO) = "RESUELTA"
                    End If
                End If
            End If
        End If
    Next r

    For r = 1 To mN                                       ' B) boletas que salen al historial
        If aplicar(r) Then
            If mAcc(r) = "OUT" Then
                ks = mFol(r)
                nHist = nHist + 1
                If dNuevo.Exists(ks) Then                  ' entra y sale en este mismo cierre
                    si = CLng(dNuevo(ks))
                    For j = 1 To NDAT: hist(nHist, j) = addC(si, j): Next j
                    hist(nHist, C_BAJ_FING) = addC(si, C_CUST_FING)
                    hist(nHist, C_BAJ_PER) = addC(si, C_CUST_PER)
                    nQuitN = nQuitN + 1
                Else
                    si = CLng(dC(ks))
                    For j = 1 To NDAT: hist(nHist, j) = c(si, j): Next j
                    hist(nHist, C_BAJ_FING) = c(si, C_CUST_FING)
                    hist(nHist, C_BAJ_PER) = c(si, C_CUST_PER)
                    nQuitC = nQuitC + 1
                End If
                If Not dQuitar.Exists(ks) Then dQuitar.Add ks, 1
                fb = AFecha(mA(r, M_FRETIRO), ok)
                hist(nHist, C_HIST_FBAJA) = fb
                hist(nHist, C_HIST_PERBAJA) = NombreMes(CDate(fb))
                hist(nHist, C_HIST_MOTIVO) = MotivoDeTipo(mTip(r))
                hist(nHist, C_HIST_OBS) = ObsSalida(r)
            End If
        End If
    Next r

    ' --- CUSTODIA: se quitan las que salen y se agregan las que entran
    etapa = "actualizando CUSTODIA"
    Desproteger wsC
    QuitarFiltros wsC
    ReDim nuevo(1 To nC + nAdd + 1, 1 To NC_CUST)
    For r = 1 To nC
        If Not dQuitar.Exists(KeyFolio(c(r, C_FOLIO))) Then
            nKeep = nKeep + 1
            For j = 1 To NC_CUST: nuevo(nKeep, j) = c(r, j): Next j
        End If
    Next r
    If nC - nKeep <> nQuitC Then
        Err.Raise vbObjectError + 5, , "Las boletas que salen (" & nQuitC & ") no coinciden con las que se quitan de CUSTODIA (" & (nC - nKeep) & "). No se modificó nada."
    End If
    For r = 1 To nAdd
        If Not dQuitar.Exists(KeyFolio(addC(r, C_FOLIO))) Then
            nKeep = nKeep + 1
            For j = 1 To NC_CUST: nuevo(nKeep, j) = addC(r, j): Next j
        End If
    Next r
    Escribir wsC, nuevo, nKeep, NC_CUST
    Erase nuevo
    Proteger wsC

    If nHist > 0 Then
        etapa = "enviando las salidas al HISTORIAL BAJAS"
        Desproteger wsH
        QuitarFiltros wsH
        EscribirBloques wsH, UltimaFila(wsH) + 1, hist, nHist, NC_HIST
        AplicarFiltro wsH, NC_HIST
        Proteger wsH
    End If

    If nRes > 0 Then
        etapa = "resolviendo incidencias"
        Desproteger wsI
        Escribir wsI, inc, nI, NC_INC
        Proteger wsI
    End If

    ' --- MOVIMIENTOS: las filas aplicadas quedan cerradas (bloqueadas) con la fecha y el período del cierre
    etapa = "archivando las filas cerradas"
    txtCierre = Format(Date, "dd-mm-yyyy") & " · " & periodo
    ReDim cierre(1 To mN, 1 To 1)
    For r = 1 To mN
        If aplicar(r) Then cierre(r, 1) = txtCierre Else cierre(r, 1) = mA(r, M_CIERRE)
    Next r
    Desproteger wsM
    wsM.Cells(MOV_INI, M_CIERRE).Resize(mN, 1).Value2 = cierre
    For r = 1 To mN
        If aplicar(r) Then wsM.Range(wsM.Cells(MOV_INI + r - 1, 1), wsM.Cells(MOV_INI + r - 1, M_OBS)).Locked = True
    Next r
    Proteger wsM

    etapa = "actualizando alertas, cuadratura y estados"
    CruzarBajas nBajas
    CruzarPorArquearSilencioso
    GuardarHistorico periodo                              ' foto del mes en INFORMES
    ActualizarIndicadores
    Acelerar False

    Msj "Mes cerrado:" & vbCrLf & vbCrLf & _
        "   • Boletas agregadas a CUSTODIA: " & (nAdd - nQuitN) & vbCrLf & _
        "   • Incidencias resueltas: " & nRes & vbCrLf & _
        "   • Filas archivadas: " & nAplica & "   ·   siguen abiertas: " & nQuedan & vbCrLf & vbCrLf & _
        "Respaldo: " & Mid$(rutaResp, InStrRev(rutaResp, "\") + 1) & vbCrLf & "Tiempo: " & Format(Timer - t0, "0.0") & " s", _
        vbInformation, "Paso 5 completado · v" & VERSION_MACRO
    Application.Goto Hoja(H_INICIO).Range("A1"), True
    Exit Sub

Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    Acelerar False
    ProtegerTodas
    Msj "No se pudo cerrar el mes." & vbCrLf & vbCrLf & "Paso en que falló: " & etapa & vbCrLf & _
        "Detalle: (" & numErr & ") " & msgErr & vbCrLf & vbCrLf & _
        IIf(rutaResp <> "", "Para volver atrás abre el respaldo:" & vbCrLf & rutaResp, "No se alcanzó a modificar nada."), _
        vbCritical, "Error · v" & VERSION_MACRO
End Sub

' Observación con que una boleta entra a CUSTODIA (empieza con INGRESO: la fila se tiñe de verde un tiempo)
Private Function ObsIngreso(ByVal r As Long) As String
    Dim s As String
    If mAcc(r) = "PRO" Then
        s = "INGRESO por prórroga N° " & Txt(mA(r, M_NDOC)) & " · reemplaza al folio " & mAnt(r) & " (ese quedó PARA DEVOLUCIÓN)"
    Else
        s = "INGRESO N° " & Txt(mA(r, M_NDOC))
    End If
    If Txt(mA(r, M_OBS)) <> "" Then s = s & " · " & Txt(mA(r, M_OBS))
    ObsIngreso = s
End Function

' Observación de la salida en HISTORIAL BAJAS: documento, quién retiró, RUT y fecha
Private Function ObsSalida(ByVal r As Long) As String
    Dim s As String, ok As Boolean
    s = TipoTxt(mTip(r))
    If Txt(mA(r, M_NDOC)) <> "" Then s = s & " N° " & Txt(mA(r, M_NDOC))
    s = s & " · retiró " & Txt(mA(r, M_RETIRA)) & " (RUT " & Txt(mA(r, M_RETIRARUT)) & ") el " & Format(AFecha(mA(r, M_FRETIRO), ok), "dd-mm-yyyy")
    If Txt(mA(r, M_OBS)) <> "" Then s = s & " · " & Txt(mA(r, M_OBS))
    ObsSalida = s
End Function

'==============================================================================
' DÍA A DÍA (v5.0): dos pantallas de trabajo y una bitácora de solo lectura
'   REGISTRAR  (llegó un correo)    : Tipo, N° y fecha una sola vez + los folios; la planilla trae los datos y dice qué pasará.
'   ENTREGAR   (viene un cliente)   : una caja de búsqueda (RUT, folio o N° de documento) + quién retira.
'   MOVIMIENTOS (bitácora)          : solo lectura; REGISTRAR y ENTREGAR agregan filas, aquí se ven, se anulan y se resumen.
' El motor (AnalizarBitacora) valida todo igual que antes. Las macros de esta sección no usan .Select (solo Foco, que no falla).
'==============================================================================
Private Sub PonerTexto(ws As Worksheet, ByVal celda As String, ByVal texto As String, ByVal nivel As Long)
    On Error Resume Next
    Desproteger ws
    With ws.Range(celda)
        .Value = texto
        Select Case nivel
            Case 1
                .MergeArea.Interior.Color = RGB(226, 239, 218)
                .MergeArea.Font.Color = RGB(55, 86, 35)
            Case 2
                .MergeArea.Interior.Color = RGB(252, 228, 228)
                .MergeArea.Font.Color = RGB(156, 0, 6)
            Case Else
                .MergeArea.Interior.Color = RGB(247, 249, 252)
                .MergeArea.Font.Color = RGB(31, 56, 100)
        End Select
    End With
    Proteger ws
End Sub

Private Sub MensajeMov(ByVal texto As String, ByVal nivel As Long)
    PonerTexto Hoja(H_MOV), MOV_LINEA, texto, nivel
End Sub

Private Sub MensajeReg(ByVal texto As String, ByVal nivel As Long)
    PonerTexto Hoja(H_REG), R_MSG, texto, nivel
End Sub

Private Sub MensajeEnt(ByVal texto As String, ByVal nivel As Long)
    PonerTexto Hoja(H_VENT), V_MSG, texto, nivel
End Sub

' Deja el cursor en una celda SOLO si esa hoja está activa; nunca produce error (es solo cosmético)
Private Sub Foco(ws As Worksheet, ByVal celda As String)
    On Error Resume Next
    If ActiveSheet.Name = ws.Name Then ws.Range(celda).Select
End Sub

' Valor listo para escribir en una celda: el texto se protege para que Excel no lo convierta
Private Function ValCelda(ByVal v As Variant) As Variant
    If VarType(v) = vbString Then
        ValCelda = TextoSeguro(Trim$(CStr(v)))
    Else
        ValCelda = v
    End If
End Function

Private Function TipoDisplay(ByVal t As String) As String
    Select Case t
        Case "INGRESO": TipoDisplay = "INCORPORACIÓN"
        Case "DEVOLUCION": TipoDisplay = "DEVOLUCIÓN"
        Case "COBRO": TipoDisplay = "COBRO"
        Case "PRORROGA": TipoDisplay = "PRÓRROGA"
        Case "REINGRESO": TipoDisplay = "REINGRESO"
        Case Else: TipoDisplay = "OTROS"
    End Select
End Function

' Pista de ayuda según el tipo elegido en REGISTRAR
Private Function HintTipo(ByVal tipo As String) As String
    Select Case tipo
        Case "INGRESO"
            HintTipo = "INCORPORACIÓN: anota el N° del correo «INC N° …» y su fecha; escribe o pega los folios. Entran a CUSTODIA al cerrar el mes (sus datos llegan con la GLOBAL)."
        Case "DEVOLUCION"
            HintTipo = "DEVOLUCIÓN: anota el N° de la planilla y la fecha del correo; escribe o pega los folios. Salen de CUSTODIA y quedan PARA DEVOLUCIÓN (archivadores, ordenadas por RUT)."
        Case "COBRO"
            HintTipo = "COBRO: anota la fecha del correo y los folios. Salen de CUSTODIA como ENVIADA A COBRO (van al HISTORIAL BAJAS). Si no se cobran y vuelven: REINGRESO."
        Case "PRORROGA"
            HintTipo = "PRÓRROGA: anota el N° y la fecha del correo. En cada fila: Folio = el NUEVO y «Reemplaza a» = el ANTIGUO (el antiguo queda PARA DEVOLUCIÓN; el nuevo entra con CERRAR MES)."
        Case "REINGRESO"
            HintTipo = "REINGRESO: anota la fecha del correo y los folios que vuelven a custodia (por ejemplo, boletas enviadas a cobro que no se cobraron)."
        Case "OTRA"
            HintTipo = "OTROS: anota la fecha y los folios, y qué se solicitó en Observación de cada fila. Salen de CUSTODIA hacia el HISTORIAL BAJAS (motivo OTRO)."
        Case Else
            HintTipo = "Elige el Tipo de correo, anota N° y fecha, y escribe o pega los folios. Luego REVISAR (ver qué pasará) o directamente REGISTRAR LOS OK."
    End Select
End Function

' Datos de un folio por campos: primero CUSTODIA, luego GLOBAL, luego HISTORIAL BAJAS.
' Devuelve dónde lo encontró: 1 CUSTODIA, 2 GLOBAL, 3 HISTORIAL, 4 PARA DEVOLUCIÓN, 0 no existe.
Private Function CamposFolio(ByVal k As String, ByRef emisor As String, ByRef deudor As String, ByRef rut As String, ByRef monto As Double) As Long
    Dim hojas As Variant, codigos As Variant, i As Long, v As Variant, ws As Worksheet, n As Long, fila As Long
    emisor = "": deudor = "": rut = "": monto = 0
    If Not EsFolioNumerico(k) Then Exit Function
    hojas = Array(H_CUST, H_PDEV, H_GLOBAL, H_HIST)
    codigos = Array(1, 4, 2, 3)
    For i = 0 To 3
        Set ws = Hoja(CStr(hojas(i)))
        n = NumFilas(ws)
        If n > 0 Then
            v = Application.Match(CDbl(k), ws.Range(ws.Cells(FILA_INI, C_FOLIO), ws.Cells(FILA_INI + n - 1, C_FOLIO)), 0)
            If Not IsError(v) Then
                fila = CLng(v) + FILA_INI - 1
                emisor = Txt(ws.Cells(fila, 4).Value2)
                deudor = Txt(ws.Cells(fila, 7).Value2)
                rut = Txt(ws.Cells(fila, C_RUT).Value2) & "-" & Txt(ws.Cells(fila, 6).Value2)
                monto = Num(ws.Cells(fila, C_MONTO).Value2)
                CamposFolio = CLng(codigos(i))
                Exit Function
            End If
        End If
    Next i
End Function

' Dónde está hoy el folio (según CUSTODIA / GLOBAL / HISTORIAL / PARA DEVOLUCIÓN y, si ya se corrió el motor, según la bitácora)
Private Function EstadoHoyTexto(ByVal k As String, ByVal donde As Long, ByVal usarBitacora As Boolean) As String
    Dim s As String
    If usarBitacora Then
        If mEF.Exists(k) Then
            Select Case CStr(mEF(k))
                Case E_NUEVO, E_REING: s = "Incorporada este mes (falta CERRAR MES)"
            End Select
        End If
    End If
    If s = "" Then
        Select Case donde
            Case 1: s = "En CUSTODIA"
            Case 2: s = "Solo en la GLOBAL (aún no está en CUSTODIA)"
            Case 3: s = "Ya salió de custodia (HISTORIAL BAJAS)"
            Case 4: s = "PARA DEVOLUCIÓN (fuera de custodia)"
            Case Else: s = "No existe en CUSTODIA, GLOBAL ni historial"
        End Select
    End If
    EstadoHoyTexto = s
End Function

' Qué pasará con la fila cuando se registre
Private Function QuePasaTexto(ByVal tipo As String) As String
    Select Case tipo
        Case "INGRESO": QuePasaTexto = "Entra a CUSTODIA al cerrar el mes"
        Case "DEVOLUCION": QuePasaTexto = "Sale de CUSTODIA: queda PARA DEVOLUCIÓN"
        Case "COBRO": QuePasaTexto = "Sale de CUSTODIA: ENVIADA A COBRO (HISTORIAL)"
        Case "OTRA": QuePasaTexto = "Sale de CUSTODIA (otros): HISTORIAL"
        Case "PRORROGA": QuePasaTexto = "El antiguo queda PARA DEVOLUCIÓN; el nuevo entra al cerrar"
        Case "REINGRESO": QuePasaTexto = "Vuelve a CUSTODIA"
    End Select
End Function

'==============================================================================
' REGISTRAR: llegó un correo de Garantías
'   Encabezado (una sola vez): Tipo B5 · N° D5 · fecha F5. Filas desde la 10: A = Folio, B = Reemplaza a (solo prórroga), C = Observación.
'   La planilla llena D:J: emisor, deudor, RUT, monto, estado hoy, qué pasará y resultado.
'==============================================================================

' Lee el encabezado y las filas escritas. Devuelve "" si está todo bien o el motivo por el que no se puede seguir.
' Deja en rTipo, rFecha, rN, rFilaH(), rFil() y rK() lo leído.
Private Function LeerRegistro() As String
    Dim ws As Worksheet, v As Variant, u As Long, i As Long, n As Long, j As Long, k As String, kr As String
    Dim ndocRaw As Variant, fecha As Double, ok As Boolean
    Set ws = Hoja(H_REG)
    rN = 0
    rTipo = TipoCanon(ws.Range(R_TIPO).Value2)
    ndocRaw = ws.Range(R_NDOC).Value2
    fecha = AFecha(ws.Range(R_FECHA).Value2, ok)
    rFecha = fecha
    If rTipo = "" Then
        LeerRegistro = "Elige el Tipo de correo (celda " & R_TIPO & ", lista desplegable)."
        Exit Function
    End If
    If Not ok Then
        LeerRegistro = "Anota la fecha del correo (celda " & R_FECHA & ")."
        Exit Function
    End If
    If fecha > CDbl(Date) Then
        LeerRegistro = "La fecha del correo está en el futuro: revísala (celda " & R_FECHA & ")."
        Exit Function
    End If
    If (rTipo = "INGRESO" Or rTipo = "DEVOLUCION" Or rTipo = "PRORROGA") And Txt(ndocRaw) = "" Then
        LeerRegistro = "Anota el N° del documento de Garantías (celda " & R_NDOC & "): viene en el correo."
        Exit Function
    End If
    u = UltimaFilaDatos(ws, 3, R_INI)
    If u < R_INI Then
        LeerRegistro = "No hay folios: escríbelos o pégalos desde la fila " & R_INI & " (columna A)."
        Exit Function
    End If
    v = ws.Range(ws.Cells(R_INI, 1), ws.Cells(u, 3)).Value2
    n = u - R_INI + 1
    ReDim rFilaH(1 To n): ReDim rFil(1 To n, 1 To M_OBS): ReDim rK(1 To n)
    For i = 1 To n
        If Txt(v(i, 1)) <> "" Or Txt(v(i, 2)) <> "" Or Txt(v(i, 3)) <> "" Then
            rN = rN + 1
            rFilaH(rN) = R_INI + i - 1
            k = KeyFolio(v(i, 1))
            rK(rN) = k
            rFil(rN, M_FECHA) = fecha
            rFil(rN, M_TIPO) = TipoDisplay(rTipo)
            rFil(rN, M_NDOC) = ndocRaw
            If EsFolioNumerico(k) Then
                rFil(rN, M_FOLIO) = CDbl(k)
            Else
                rFil(rN, M_FOLIO) = Txt(v(i, 1))
            End If
            If rTipo = "PRORROGA" Then
                kr = KeyFolio(v(i, 2))
                If EsFolioNumerico(kr) Then
                    rFil(rN, M_REEMPLAZA) = CDbl(kr)
                Else
                    rFil(rN, M_REEMPLAZA) = Txt(v(i, 2))
                End If
            End If
            rFil(rN, M_OBS) = Txt(v(i, 3))
        End If
    Next i
    If rN = 0 Then LeerRegistro = "No hay folios: escríbelos o pégalos desde la fila " & R_INI & " (columna A)."
End Function

' Revisa la hoja REGISTRAR: trae los datos de cada folio, prueba cada fila contra la bitácora REAL (sin escribir nada en ella),
' deja el veredicto en las columnas D:J y en rOk() (0 error, 1 correcta, 2 correcta con aviso). Devuelve False si no se pudo revisar.
Private Function RevisarHoja(ByRef nOk As Long, ByRef nAv As Long, ByRef nEr As Long, ByRef etapa As String) As Boolean
    Dim ws As Worksheet, msg As String, i As Long, j As Long, q As Long, idx As Long, vuelta As Long, nAct As Long, nH As Long, u As Long
    Dim k As String, kr As String, emisor As String, deudor As String, rut As String, monto As Double, dr As Long
    Dim e2 As String, d2 As String, r2 As String, m2 As Double, estado As String, aviso As String
    Dim activa() As Boolean, motivo() As String, mapa() As Long, blk() As Variant, donde() As Long, salida() As Variant
    Dim hayErr As Boolean, dup As Object

    nOk = 0: nAv = 0: nEr = 0
    etapa = "leyendo la hoja REGISTRAR"
    Set ws = Hoja(H_REG)
    msg = LeerRegistro()
    If msg <> "" Then
        MensajeReg msg, 2
        Exit Function
    End If

    etapa = "buscando los datos de cada folio"
    AnalizarBitacora                                        ' estado de partida de la bitácora (sin las filas de prueba)
    nH = mNH
    ReDim activa(1 To rN): ReDim motivo(1 To rN): ReDim donde(1 To rN): ReDim rOk(1 To rN): ReDim rOut(1 To rN, 1 To 7)
    Set dup = NuevoDic()
    For i = 1 To rN
        k = rK(i)
        activa(i) = True
        donde(i) = CamposFolio(k, emisor, deudor, rut, monto)
        rOut(i, 1) = emisor: rOut(i, 2) = deudor
        If donde(i) > 0 Then rOut(i, 3) = rut
        If monto <> 0 Then rOut(i, 4) = monto
        rOut(i, 5) = EstadoHoyTexto(k, donde(i), True)
        If EsFolioNumerico(k) Then
            If dup.Exists(k) Then
                activa(i) = False
                motivo(i) = "Repetido en esta lista (ya está en la fila " & CStr(dup(k)) & " de la hoja)."
            Else
                dup.Add k, rFilaH(i)
            End If
        End If
    Next i

    etapa = "validando cada fila"
    Do
        nAct = 0
        For i = 1 To rN
            If activa(i) Then nAct = nAct + 1
        Next i
        If nAct = 0 Then Exit Do
        ReDim blk(1 To nAct, 1 To M_OBS): ReDim mapa(1 To nAct)
        q = 0
        For i = 1 To rN
            If activa(i) Then
                q = q + 1: mapa(q) = i
                For j = 1 To M_OBS: blk(q, j) = rFil(i, j): Next j
            End If
        Next i
        mExtra = blk: mNE = nAct
        AnalizarBitacora                                    ' suma las filas de prueba al final, sin escribirlas en la hoja
        hayErr = False
        For q = 1 To nAct
            idx = nH + q
            If CStr(mRes(idx, 1)) = "ERROR" Then
                activa(mapa(q)) = False: motivo(mapa(q)) = CStr(mRes(idx, 2)): hayErr = True
            End If
        Next q
        vuelta = vuelta + 1
    Loop While hayErr And vuelta < 10
    If hayErr Then                                          ' por seguridad: si no se estabiliza, no se registra nada
        nAct = 0
        For i = 1 To rN
            activa(i) = False
            If motivo(i) = "" Then motivo(i) = "no se pudo revisar: corrige las otras filas y vuelve a intentar"
        Next i
    End If

    etapa = "armando el resultado"
    For i = 1 To rN
        rOk(i) = 0
        rOut(i, 6) = Empty
        rOut(i, 7) = "ERROR · " & motivo(i)
    Next i
    For q = 1 To nAct
        i = mapa(q)
        idx = nH + q
        estado = CStr(mRes(idx, 1)): aviso = CStr(mRes(idx, 2))
        If mCod(idx) = 2 Then aviso = aviso & IIf(aviso = "", "", " ") & "Frente a la GLOBAL: " & CStr(mRes(idx, 4))
        rOut(i, 6) = QuePasaTexto(rTipo)
        If rTipo = "PRORROGA" Then
            kr = KeyFolio(rFil(i, M_REEMPLAZA))
            dr = CamposFolio(kr, e2, d2, r2, m2)
            rOut(i, 6) = "Entra el nuevo; el antiguo " & kr & IIf(dr > 0, " (" & Left$(d2, 30) & ")", "") & " queda adjunto"
        End If
        If aviso <> "" Then
            rOk(i) = 2
            rOut(i, 7) = "AVISO · " & aviso
        Else
            rOk(i) = 1
            rOut(i, 7) = "OK"
        End If
    Next q
    For i = 1 To rN
        If rOk(i) = 0 Then
            nEr = nEr + 1
        ElseIf rOk(i) = 1 Then
            nOk = nOk + 1
        Else
            nAv = nAv + 1
        End If
    Next i

    etapa = "mostrando el resultado en la hoja"
    u = rFilaH(rN)
    ReDim salida(1 To u - R_INI + 1, 1 To 7)
    For i = 1 To rN
        q = rFilaH(i) - R_INI + 1
        For j = 1 To 7
            salida(q, j) = ValCelda(rOut(i, j))
        Next j
    Next i
    Application.EnableEvents = False
    Desproteger ws
    ws.Range(ws.Cells(R_INI, 4), ws.Cells(R_MAX, 10)).ClearContents
    ws.Cells(R_INI, 4).Resize(u - R_INI + 1, 7).Value2 = salida
    On Error Resume Next
    ws.Rows(R_INI & ":" & u).AutoFit                         ' que los textos largos (motivos) se vean completos
    On Error GoTo 0
    Proteger ws
    Application.EnableEvents = True
    RevisarHoja = True
End Function

' Botón REVISAR: trae los datos y dice qué pasará con cada folio. No guarda nada.
Public Sub RevisarRegistro()
    On Error Resume Next
    Application.ScreenUpdating = False
    RevisarRegistroInt
    Application.ScreenUpdating = True
End Sub

Private Sub RevisarRegistroInt()
    Dim nOk As Long, nAv As Long, nEr As Long, etapa As String, msgErr As String, numErr As Long
    On Error GoTo Fallo
    If Not RevisarHoja(nOk, nAv, nEr, etapa) Then Exit Sub
    MensajeReg rN & " fila(s) revisadas: " & (nOk + nAv) & " correcta(s)" & IIf(nAv > 0, " (" & nAv & " con aviso)", "") & " · " & nEr & " con error." & _
        IIf(nOk + nAv > 0, "   Presiona REGISTRAR LOS OK para agregar las correctas a la bitácora.", "   Corrige las filas con error."), IIf(nEr > 0, 2, 1)
    Exit Sub
Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    Application.EnableEvents = True
    ProtegerTodas
    Msj "No se pudo revisar el correo." & vbCrLf & vbCrLf & "Paso en que falló: " & etapa & vbCrLf & "Detalle: (" & numErr & ") " & msgErr, vbCritical, "Error · v" & VERSION_MACRO
End Sub

' Botón REGISTRAR LOS OK: revisa, pide confirmar y agrega a la bitácora, de una sola vez, las filas correctas.
' Las filas con error se quedan en la hoja con su motivo.
Public Sub RegistrarLote()
    On Error Resume Next
    CronoIniciar
    Application.ScreenUpdating = False             ' pantalla quieta mientras se revisa y se mueven las boletas (es lo que más acelera)
    RegistrarLoteInt
    Application.ScreenUpdating = True
End Sub

Private Sub RegistrarLoteInt()
    Dim ws As Worksheet, wsM As Worksheet, nOk As Long, nAv As Long, nEr As Long, n As Long, i As Long, j As Long, q As Long, idx As Long, fila0 As Long
    Dim blk() As Variant, salida() As Variant, hayErr As Boolean, errTxt As String, resumen As String, ndocTxt As String
    Dim etapa As String, msgErr As String, numErr As Long
    Dim nIm1 As Long, nIm2 As Long, nIm3 As Long, nIm4 As Long, rutaResp As String

    On Error GoTo Fallo
    If Not RevisarHoja(nOk, nAv, nEr, etapa) Then Exit Sub
    CronoEtapa "revisar"
    Set ws = Hoja(H_REG): Set wsM = Hoja(H_MOV)
    n = nOk + nAv
    If n = 0 Then
        MensajeReg "No hay filas correctas para registrar: corrige las filas con error (columna Resultado).", 2
        Exit Sub
    End If
    ndocTxt = Txt(ws.Range(R_NDOC).Value2)
    Application.ScreenUpdating = True                       ' para que se vea la hoja REVISADA detrás de la pregunta
    If Msj("Se registrarán " & n & " fila(s):" & vbCrLf & vbCrLf & "   " & TipoTxt(rTipo) & IIf(ndocTxt <> "", " · N° " & ndocTxt, "") & " · fecha " & Format(rFecha, "dd-mm-yyyy") & vbCrLf & _
           IIf(nAv > 0, vbCrLf & "   " & nAv & " con aviso (revisa la columna Resultado).", "") & _
           IIf(nEr > 0, vbCrLf & "   " & nEr & " con error NO se registran: quedan en la hoja con su motivo.", "") & vbCrLf & vbCrLf & _
           IIf(rTipo = "INGRESO", "Las incorporaciones entran a CUSTODIA al CERRAR MES. ¿Confirmas?", "Lo que sale de CUSTODIA se aplica ahora (antes se guarda un respaldo); lo que entra queda para CERRAR MES. ¿Confirmas?"), vbQuestion + vbYesNo, "Registrar correo") = vbNo Then
        MensajeReg "No se registró nada. Revisa la hoja y vuelve a presionar REGISTRAR LOS OK.", 0
        Exit Sub
    End If

    Application.ScreenUpdating = False
    CronoSaltar                                             ' el tiempo que se tardó en contestar no cuenta
    If rTipo <> "INGRESO" Then
        etapa = "guardando el respaldo"
        If Not RespaldoDelDia("antes_registro", rutaResp) Then Exit Sub
    End If
    CronoEtapa "respaldo"
    etapa = "agregando a la bitácora"
    fila0 = UltimaFilaDatos(wsM, M_OBS, MOV_INI) + 1
    If fila0 + n - 1 > FILA_MAX_MOV Then Err.Raise vbObjectError + 6, , "La bitácora llegó a su límite de filas (" & (FILA_MAX_MOV - MOV_INI + 1) & "). Cierra el mes para liberar espacio."
    ReDim blk(1 To n, 1 To M_OBS)
    q = 0
    For i = 1 To rN
        If rOk(i) > 0 Then
            q = q + 1
            For j = 1 To M_OBS: blk(q, j) = ValCelda(rFil(i, j)): Next j
        End If
    Next i
    Application.EnableEvents = False
    Desproteger wsM
    wsM.Cells(fila0, 1).Resize(n, M_OBS).Value2 = blk
    Proteger wsM
    Application.EnableEvents = True

    etapa = "validando lo agregado"
    AnalizarBitacora
    CronoEtapa "bitácora"
    For q = 1 To n
        idx = fila0 - MOV_INI + q
        If CStr(mRes(idx, 1)) = "ERROR" Then
            hayErr = True
            errTxt = CStr(mRes(idx, 2))
            Exit For
        End If
    Next q
    If hayErr Then                                          ' por seguridad: se deshace y no queda nada a medias
        Application.EnableEvents = False
        Desproteger wsM
        wsM.Range(wsM.Cells(fila0, 1), wsM.Cells(fila0 + n - 1, NC_MOV)).ClearContents
        Proteger wsM
        Application.EnableEvents = True
        MensajeReg "NO se registró nada: " & errTxt, 2
        Exit Sub
    End If
    If rTipo <> "INGRESO" Then
        etapa = "aplicando a CUSTODIA lo que sale"
        AplicarInmediatas nIm1, nIm2, nIm3, nIm4
        CronoEtapa "mover boletas"
        AnalizarBitacora
    End If
    etapa = "mostrando el resultado"
    ActualizarIndicadores                                   ' cifras de la portada, estado de la bitácora y de los pasos
    CronoEtapa "cifras"

    ' La hoja queda solo con las filas que no se pudieron registrar (con su motivo); si no hubo ninguna, queda limpia para el próximo correo
    Application.EnableEvents = False
    Desproteger ws
    ws.Range(ws.Cells(R_INI, 1), ws.Cells(R_MAX, 10)).ClearContents
    If nEr > 0 Then
        ReDim salida(1 To nEr, 1 To 10)
        q = 0
        For i = 1 To rN
            If rOk(i) = 0 Then
                q = q + 1
                salida(q, 1) = ValCelda(rFil(i, M_FOLIO))
                salida(q, 2) = ValCelda(rFil(i, M_REEMPLAZA))
                salida(q, 3) = ValCelda(rFil(i, M_OBS))
                For j = 1 To 7: salida(q, 3 + j) = ValCelda(rOut(i, j)): Next j
            End If
        Next i
        ws.Cells(R_INI, 1).Resize(nEr, 10).Value2 = salida
    Else
        ws.Range(R_TIPO).ClearContents
        ws.Range(R_NDOC).ClearContents
        ws.Range(R_FECHA).ClearContents
    End If
    Proteger ws
    Application.EnableEvents = True
    If nEr = 0 Then PonerTexto ws, R_AYUDA, HintTipo(""), 0
    MensajeReg "Listo: se registraron " & n & " fila(s) (" & TipoTxt(rTipo) & IIf(ndocTxt <> "", " N° " & ndocTxt, "") & ")." & _
        IIf(nIm1 + nIm2 + nIm3 + nIm4 > 0, "   Ya salieron de CUSTODIA: " & nIm1 & " a PARA DEVOLUCIÓN · " & (nIm2 + nIm3) & " al HISTORIAL BAJAS" & IIf(nIm4 > 0, " · " & nIm4 & " volvieron a CUSTODIA", "") & ".", "") & _
        IIf(nEr > 0, "   " & nEr & " quedaron en la hoja con su motivo: corrígelas y vuelve a presionar REGISTRAR LOS OK.", "   Siguiente correo: elige el Tipo.") & CronoTxt, IIf(nEr > 0, 2, 1)
    Foco ws, IIf(nEr > 0, "A" & R_INI, R_TIPO)
    Exit Sub

Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    Application.EnableEvents = True
    ProtegerTodas
    Msj "No se pudo registrar el correo." & vbCrLf & vbCrLf & "Paso en que falló: " & etapa & vbCrLf & "Detalle: (" & numErr & ") " & msgErr & vbCrLf & vbCrLf & _
        IIf(rutaResp <> "", "Respaldo previo al registro:" & vbCrLf & rutaResp & vbCrLf & vbCrLf, "") & _
        "Revisa la bitácora (hoja MOVIMIENTOS): si quedó una fila a medias, anúlala con ANULAR FILA.", vbCritical, "Error · v" & VERSION_MACRO
End Sub

' Pinta como celdas de escritura (amarillo, desbloqueadas) un rango: se usa al limpiar, por si un pegado desde el correo cambió el formato
Private Sub FormatoEntrada(rng As Range)
    On Error Resume Next
    rng.Locked = False
    rng.Interior.Color = RGB(255, 249, 230)
End Sub

' Botón LIMPIAR de REGISTRAR
Public Sub LimpiarRegistro()
    Dim ws As Worksheet
    On Error GoTo Fallo
    Set ws = Hoja(H_REG)
    Application.EnableEvents = False
    Desproteger ws
    ws.Range(R_TIPO).ClearContents
    ws.Range(R_NDOC).ClearContents
    ws.Range(R_FECHA).ClearContents
    ws.Range(ws.Cells(R_INI, 1), ws.Cells(R_MAX, 10)).ClearContents
    FormatoEntrada ws.Range(ws.Cells(R_INI, 1), ws.Cells(R_MAX, 3))
    Proteger ws
    Application.EnableEvents = True
    PonerTexto ws, R_AYUDA, HintTipo(""), 0
    MensajeReg "Hoja limpia. Elige el Tipo de correo y escribe o pega los folios.", 0
    Foco ws, R_TIPO
    Exit Sub
Fallo:
    On Error Resume Next
    Application.EnableEvents = True
    ProtegerTodas
    Msj "No pude limpiar la hoja." & vbCrLf & "Detalle: " & Err.Description, vbExclamation, "Error · v" & VERSION_MACRO
End Sub

' La llama la hoja REGISTRAR (Worksheet_Change): al elegir el Tipo muestra su pista y al escribir o pegar folios trae sus datos al instante
' (solo los datos; el veredicto completo lo da REVISAR). Si los eventos de Excel están apagados, el botón REVISAR hace todo.
Public Sub RegistroCambio(ByVal Target As Range)
    Dim ws As Worksheet, rng As Range, c As Range, k As String, donde As Long, emisor As String, deudor As String, rut As String, monto As Double
    Dim fila As Long, vistos As Object
    On Error GoTo Salida
    Set ws = Hoja(H_REG)
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    If Not Application.Intersect(Target, ws.Range(R_TIPO)) Is Nothing Then
        PonerTexto ws, R_AYUDA, HintTipo(TipoCanon(ws.Range(R_TIPO).Value2)), 0
    End If
    Set rng = Application.Intersect(Target, ws.Range(ws.Cells(R_INI, 1), ws.Cells(R_MAX, 1)))
    If rng Is Nothing Then GoTo Salida
    Desproteger ws
    rng.Locked = False                                       ' un pegado desde el correo puede cambiar el bloqueo de la celda
    Set vistos = NuevoDic()
    For Each c In rng.Cells
        fila = c.Row
        If Not vistos.Exists(fila) Then
            vistos.Add fila, 1
            k = KeyFolio(ws.Cells(fila, 1).Value2)
            ws.Range(ws.Cells(fila, 4), ws.Cells(fila, 10)).ClearContents
            If k <> "" Then
                donde = CamposFolio(k, emisor, deudor, rut, monto)
                ws.Cells(fila, 4).Value2 = ValCelda(emisor)
                ws.Cells(fila, 5).Value2 = ValCelda(deudor)
                If donde > 0 Then ws.Cells(fila, 6).Value2 = ValCelda(rut)
                If monto <> 0 Then ws.Cells(fila, 7).Value2 = monto
                ws.Cells(fila, 8).Value2 = EstadoHoyTexto(k, donde, False)
            End If
        End If
    Next c
    Proteger ws
    MensajeReg "Datos traídos. Presiona REVISAR para ver qué pasará con cada folio, o directamente REGISTRAR LOS OK.", 0
Salida:
    On Error Resume Next
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

'==============================================================================
' BITÁCORA (hoja MOVIMIENTOS): solo se ve, se anula una fila abierta y se saca el resumen
'==============================================================================
' Botón ANULAR FILA: borra la fila ABIERTA de la bitácora donde está el cursor (las cerradas no se tocan)
Public Sub AnularFila()
    Dim ws As Worksheet, r As Long, etapa As String, msgErr As String, numErr As Long
    On Error GoTo Fallo
    etapa = "ubicando la fila"
    Set ws = Hoja(H_MOV)
    If ActiveSheet.Name <> H_MOV Then
        Msj "Ubícate en la hoja MOVIMIENTOS y haz clic en una celda de la fila que quieres anular.", vbInformation, TIT
        Exit Sub
    End If
    r = ActiveCell.Row
    If r < MOV_INI Or (Txt(ws.Cells(r, M_FOLIO).Value2) = "" And Txt(ws.Cells(r, M_TIPO).Value2) = "") Then
        Msj "Haz clic en una celda de la fila de la bitácora (abajo) que quieres anular.", vbInformation, TIT
        Exit Sub
    End If
    If Txt(ws.Cells(r, M_CIERRE).Value2) <> "" Then
        Msj "Esa fila ya está cerrada (" & Txt(ws.Cells(r, M_CIERRE).Value2) & ") y no se puede anular.", vbExclamation, TIT
        Exit Sub
    End If
    If Msj("¿Anular esta fila de la bitácora?" & vbCrLf & vbCrLf & "   " & Txt(ws.Cells(r, M_TIPO).Value2) & " · folio " & Txt(ws.Cells(r, M_FOLIO).Value2) & _
           " · " & Txt(ws.Cells(r, M_ESTADO).Value2) & vbCrLf & vbCrLf & "Si otras filas dependían de ella, quedarán con error para que las corrijas.", _
           vbQuestion + vbYesNo + vbDefaultButton2, "Anular fila") = vbNo Then Exit Sub
    etapa = "borrando la fila"
    Application.EnableEvents = False
    Desproteger ws
    ws.Range(ws.Cells(r, 1), ws.Cells(r, NC_MOV)).Delete Shift:=xlUp
    Proteger ws
    Application.EnableEvents = True
    etapa = "revisando la bitácora"
    AnalizarBitacora
    EscribirBitacora
    ActualizarLineaMov
    MensajeMov "Fila anulada.", 0
    Exit Sub
Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    Application.EnableEvents = True
    ProtegerTodas
    Msj "No se pudo anular la fila." & vbCrLf & vbCrLf & "Paso en que falló: " & etapa & vbCrLf & "Detalle: (" & numErr & ") " & msgErr, vbCritical, "Error · v" & VERSION_MACRO
End Sub

'==============================================================================
' NAVEGACIÓN del día a día (botones de la portada)
'==============================================================================
Public Sub IrRegistrar()
    IrA H_REG
End Sub

Public Sub IrEntregar()
    IrA H_VENT
End Sub

Public Sub IrMovimientos()
    IrA H_MOV
End Sub


'==============================================================================
' PORTADA: estado de cada paso y SIGUIENTE PASO (se actualiza solo cada vez que cambia algo)
'==============================================================================
Private Sub PonerPaso(wsI As Worksheet, ByVal celda As String, ByVal texto As String, ByVal nivel As Long)
    With wsI.Range(celda)
        Select Case nivel
            Case 1
                .Value = ChrW(10003) & "  " & texto         ' listo
                .Font.Color = RGB(21, 128, 61)
            Case 2
                .Value = ChrW(9679) & "  " & texto          ' pendiente
                .Font.Color = RGB(180, 83, 9)
            Case Else
                .Value = ChrW(9675) & "  " & texto          ' en espera
                .Font.Color = RGB(100, 116, 139)
        End Select
        .Font.Bold = True
    End With
End Sub

Private Sub ActualizarPasos(ByVal nG As Long, ByVal nA As Long, ByVal nMarcA As Long, ByVal nB As Long, ByVal nMarcB As Long)
    Dim wsI As Worksheet, sig As String, hayG As Boolean, sinMarcar As Long, nivelSig As Long
    On Error Resume Next
    Set wsI = Hoja(H_INICIO)
    Desproteger wsI
    hayG = (nG > 0)
    sinMarcar = nA - nMarcA

    If hayG Then
        PonerPaso wsI, K_PASO1, "LISTO · " & Txt(wsI.Range(K_PERIODO).Value) & " cargada (" & Txt(wsI.Range(K_PERIODO_SUB).Value) & "): " & FmtMiles(nG) & " documentos", 1
    Else
        PonerPaso wsI, K_PASO1, "PENDIENTE · todavía no hay GLOBAL cargada (llega por correo de Contabilidad el último día del mes)", 2
    End If

    If Not hayG Then
        PonerPaso wsI, K_PASO2, "EN ESPERA · se habilita al cargar la GLOBAL", 0
    ElseIf nA = 0 Then
        PonerPaso wsI, K_PASO2, "LISTO · no hay documentos por arquear", 1
    ElseIf sinMarcar > 0 Then
        PonerPaso wsI, K_PASO2, "PENDIENTE · " & FmtMiles(nA) & " por arquear, " & FmtMiles(nMarcA) & " ya marcados (faltan " & FmtMiles(sinMarcar) & "). IMPRIMIR LISTA sirve para llevarla a las cajas", 2
    Else
        PonerPaso wsI, K_PASO2, "LISTO · los " & FmtMiles(nA) & " están marcados: sigue con el paso 3", 1
    End If

    If Not hayG Then
        PonerPaso wsI, K_PASO3, "EN ESPERA · se habilita al cargar la GLOBAL", 0
    ElseIf nMarcA > 0 Then
        PonerPaso wsI, K_PASO3, "PENDIENTE · " & FmtMiles(nMarcA) & " documento(s) marcados esperan CONSOLIDAR ARQUEO", 2
    ElseIf nA = 0 Then
        PonerPaso wsI, K_PASO3, "LISTO · no hay nada que consolidar", 1
    Else
        PonerPaso wsI, K_PASO3, "EN ESPERA · primero marca el RESULTADO en POR ARQUEAR (paso 2)", 0
    End If

    If Not hayG Then
        PonerPaso wsI, K_PASO4, "EN ESPERA · se habilita al cargar la GLOBAL", 0
    ElseIf nB = 0 Then
        PonerPaso wsI, K_PASO4, "LISTO · no hay bajas por confirmar", 1
    ElseIf nMarcB > 0 Then
        PonerPaso wsI, K_PASO4, "PENDIENTE · " & FmtMiles(nMarcB) & " baja(s) con motivo elegido: en BAJAS presiona PROCESAR BAJAS (quedan " & FmtMiles(nB) & " en la lista)", 2
    Else
        PonerPaso wsI, K_PASO4, "PENDIENTE · " & FmtMiles(nB) & " baja(s) por confirmar: en BAJAS elige el motivo en la columna ACCIÓN", 2
    End If

    If mNAb = 0 Then
        PonerPaso wsI, K_PASO5, "LISTO · no hay movimientos abiertos en la bitácora", 1
    ElseIf mNErr > 0 Then
        PonerPaso wsI, K_PASO5, "PENDIENTE · hay " & mNErr & " fila(s) con error en MOVIMIENTOS: corrígelas (ANULAR FILA) antes de cerrar", 2
    Else
        PonerPaso wsI, K_PASO5, "PENDIENTE · " & FmtMiles(mNAb) & " incorporación(es), reingreso(s) o prórroga(s) por aplicar. Cierra cuando termines los pasos 1 a 4", 2
    End If

    nivelSig = 2
    If Not hayG Then
        sig = "SIGUIENTE PASO:  registra los correos en REGISTRAR. Cuando llegue la GLOBAL de Contabilidad, presiona «1 · CARGAR GLOBAL DEL MES»."
    ElseIf sinMarcar > 0 Then
        sig = "SIGUIENTE PASO:  paso 2 — busca en las cajas los " & FmtMiles(sinMarcar) & " documentos de POR ARQUEAR (IMPRIMIR LISTA) y marca ENCONTRADO o NO ENCONTRADO."
    ElseIf nMarcA > 0 Then
        sig = "SIGUIENTE PASO:  paso 3 — presiona «3 · CONSOLIDAR ARQUEO»."
    ElseIf nB > 0 Then
        sig = "SIGUIENTE PASO:  paso 4 — en BAJAS elige el motivo de cada una y presiona PROCESAR BAJAS."
    ElseIf mNAb > 0 Then
        sig = "SIGUIENTE PASO:  paso 5 — presiona «5 · CERRAR MES» para incorporar a CUSTODIA lo registrado este mes."
    Else
        sig = "TODO AL DÍA:  el arqueo del mes está cerrado y cuadra con la GLOBAL."
        nivelSig = 1
    End If
    With wsI.Range(K_SIG)
        .Value = sig
        .MergeArea.Font.Bold = True
        If nivelSig = 1 Then
            .MergeArea.Interior.Color = RGB(220, 252, 231)
            .MergeArea.Font.Color = RGB(22, 101, 52)
        Else
            .MergeArea.Interior.Color = RGB(254, 243, 199)
            .MergeArea.Font.Color = RGB(146, 64, 14)
        End If
    End With
    Proteger wsI
End Sub

' Lee los conteos de las hojas (rápido) y actualiza los estados de la portada
Private Sub ActualizarPasosDesdeHojas()
    Dim wsA As Worksheet, wsB As Worksheet, nG As Long, nA As Long, nMarcA As Long, nB As Long, nMarcB As Long, v As Variant, r As Long
    On Error Resume Next
    nG = NumFilas(Hoja(H_GLOBAL))
    Set wsA = Hoja(H_ARQ): nA = NumFilas(wsA)
    If nA > 0 Then
        v = LeerColumna(wsA, C_ARQ_RES, FILA_INI, FILA_INI + nA - 1)
        For r = 1 To nA
            If Txt(v(r, 1)) <> "" Then nMarcA = nMarcA + 1
        Next r
    End If
    Set wsB = Hoja(H_BAJ): nB = NumFilas(wsB)
    If nB > 0 Then
        v = LeerColumna(wsB, C_BAJ_ACCION, FILA_INI, FILA_INI + nB - 1)
        For r = 1 To nB
            If Txt(v(r, 1)) <> "" Then nMarcB = nMarcB + 1
        Next r
    End If
    ActualizarPasos nG, nA, nMarcA, nB, nMarcB
End Sub

'==============================================================================
' v6.0 · PARA DEVOLUCIÓN, ENTREGAR por RUT, comprobante, INFORMES
'   Lo que SALE de custodia se mueve de inmediato al registrar el correo (devolución -> hoja PARA DEVOLUCIÓN; cobro y otros -> HISTORIAL BAJAS;
'   el antiguo de una prórroga -> PARA DEVOLUCIÓN). Lo que ENTRA (incorporaciones, prórroga nueva, reingreso desde el historial) espera a CERRAR MES
'   porque sus datos vienen de la GLOBAL. Así CUSTODIA siempre es lo que hay en las cajas fuertes.
'==============================================================================

' Aplica de inmediato las salidas y el regreso desde PARA DEVOLUCIÓN que están en filas ABIERTAS ya validadas por AnalizarBitacora.
' Mueve las boletas entre CUSTODIA, PARA DEVOLUCIÓN e HISTORIAL BAJAS y cierra (bloquea) las filas que quedan completamente aplicadas.
Private Sub AplicarInmediatas(ByRef nPdev As Long, ByRef nCobro As Long, ByRef nOtro As Long, ByRef nVuelve As Long)
    Dim wsC As Worksheet, wsP As Worksheet, wsH As Worksheet, wsM As Worksheet
    Dim c As Variant, p As Variant, cv As Variant, rc As Variant, nC As Long, nP As Long, r As Long, j As Long, si As Long, ks As String
    Dim dC As Object, dP As Object, dQC As Object, dQP As Object
    Dim addP() As Variant, addH() As Variant, addC() As Variant, nuevoC() As Variant, nuevoP() As Variant
    Dim nAP As Long, nAH As Long, nAC As Long, nKC As Long, nKP As Long
    Dim cierra() As Boolean, cierre() As Variant, periodo As String, txtCierre As String, nCierra As Long, yaSalio As Boolean
    Dim rapido As Boolean, filas() As Long, nF As Long, kk As Variant

    nPdev = 0: nCobro = 0: nOtro = 0: nVuelve = 0
    If mN = 0 Then Exit Sub
    Set wsC = Hoja(H_CUST): Set wsP = Hoja(H_PDEV): Set wsH = Hoja(H_HIST): Set wsM = Hoja(H_MOV)
    nC = NumFilas(wsC): nP = NumFilas(wsP)
    ' CUSTODIA tiene ~20.000 filas: solo se lee la columna de folios; la fila completa se lee solo de las boletas que salen
    If nC > 0 Then cv = LeerColumna(wsC, C_FOLIO, FILA_INI, FILA_INI + nC - 1)
    If nP > 0 Then p = Leer(wsP, NC_PDEV)
    Set dC = NuevoDic(): Set dP = NuevoDic(): Set dQC = NuevoDic(): Set dQP = NuevoDic()
    For r = 1 To nC
        ks = KeyFolio(cv(r, 1))
        If ks <> "" Then
            If Not dC.Exists(ks) Then dC.Add ks, r
        End If
    Next r
    For r = 1 To nP
        ks = KeyFolio(p(r, C_FOLIO))
        If ks <> "" Then
            If Not dP.Exists(ks) Then dP.Add ks, r
        End If
    Next r
    periodo = PeriodoActual()
    If periodo = "" Then periodo = NombreMes(Date)
    ReDim addP(1 To mN + 1, 1 To NC_PDEV): ReDim addH(1 To mN + 1, 1 To NC_HIST): ReDim addC(1 To mN + 1, 1 To NC_CUST)
    ReDim cierra(1 To mN)

    For r = 1 To mN
        If Txt(mA(r, M_CIERRE)) = "" Then
            Select Case mAcc(r)
                Case "PDEV", "PRO", "PRL"
                    If mAcc(r) = "PDEV" Then ks = mFol(r) Else ks = mAnt(r)
                    yaSalio = False
                    If Not dC.Exists(ks) Then
                        If mAcc(r) <> "PDEV" And dP.Exists(ks) Then
                            yaSalio = True                      ' prórroga: el antiguo ya salió en un registro anterior
                        Else
                            Err.Raise vbObjectError + 21, , "No encontré el folio " & ks & " en CUSTODIA para pasarlo a PARA DEVOLUCIÓN."
                        End If
                    End If
                    If yaSalio Then
                        If mAcc(r) = "PRL" Then cierra(r) = True
                    Else
                        si = CLng(dC(ks))
                        rc = FilaDe(wsC, si, NC_CUST)
                        nAP = nAP + 1
                        For j = 1 To NC_CUST: addP(nAP, j) = rc(1, j): Next j
                        addP(nAP, C_PD_NDEV) = mA(r, M_NDOC)
                        addP(nAP, C_PD_FECHA) = mFecha(r)
                        If mAcc(r) = "PDEV" Then
                            addP(nAP, C_PD_TIPO) = "DEVOLUCIÓN"
                            addP(nAP, C_PD_OBS) = Txt(mA(r, M_OBS))
                        Else
                            addP(nAP, C_PD_TIPO) = "PRÓRROGA"
                            addP(nAP, C_PD_OBS) = "Reemplazada por el folio " & mFol(r) & " (prórroga N° " & Txt(mA(r, M_NDOC)) & ")" & IIf(Txt(mA(r, M_OBS)) <> "", " · " & Txt(mA(r, M_OBS)), "")
                        End If
                        If Not dQC.Exists(ks) Then dQC.Add ks, si
                        dC.Remove ks
                        nPdev = nPdev + 1
                        If mAcc(r) <> "PRO" Then cierra(r) = True   ' PRO: el antiguo sale ahora; la fila sigue abierta hasta que entre el nuevo
                    End If
                Case "COBR", "OTRO"
                    ks = mFol(r)
                    If Not dC.Exists(ks) Then Err.Raise vbObjectError + 22, , "No encontré el folio " & ks & " en CUSTODIA para enviarlo al HISTORIAL BAJAS."
                    si = CLng(dC(ks))
                    rc = FilaDe(wsC, si, NC_CUST)
                    nAH = nAH + 1
                    For j = 1 To NDAT: addH(nAH, j) = rc(1, j): Next j
                    addH(nAH, C_BAJ_FING) = rc(1, C_CUST_FING)
                    addH(nAH, C_BAJ_PER) = rc(1, C_CUST_PER)
                    addH(nAH, C_HIST_FBAJA) = mFecha(r)
                    addH(nAH, C_HIST_PERBAJA) = NombreMes(CDate(mFecha(r)))
                    If mAcc(r) = "COBR" Then
                        addH(nAH, C_HIST_MOTIVO) = "COBRO"
                        addH(nAH, C_HIST_OBS) = "ENVIADA A COBRO" & IIf(Txt(mA(r, M_NDOC)) <> "", " N° " & Txt(mA(r, M_NDOC)), "") & IIf(Txt(mA(r, M_OBS)) <> "", " · " & Txt(mA(r, M_OBS)), "")
                        nCobro = nCobro + 1
                    Else
                        addH(nAH, C_HIST_MOTIVO) = "OTRO"
                        addH(nAH, C_HIST_OBS) = "OTROS" & IIf(Txt(mA(r, M_NDOC)) <> "", " N° " & Txt(mA(r, M_NDOC)), "") & " · " & Txt(mA(r, M_OBS))
                        nOtro = nOtro + 1
                    End If
                    If Not dQC.Exists(ks) Then dQC.Add ks, si
                    dC.Remove ks
                    cierra(r) = True
                Case "BACKP"
                    ks = mFol(r)
                    If Not dP.Exists(ks) Then Err.Raise vbObjectError + 23, , "No encontré el folio " & ks & " en PARA DEVOLUCIÓN para devolverlo a CUSTODIA."
                    si = CLng(dP(ks))
                    nAC = nAC + 1
                    For j = 1 To NC_CUST: addC(nAC, j) = p(si, j): Next j
                    addC(nAC, C_CUST_FING) = mFecha(r)
                    addC(nAC, C_CUST_PER) = periodo
                    addC(nAC, C_CUST_OBS) = "REINGRESO " & Format(mFecha(r), "dd-mm-yyyy") & " · estaba PARA DEVOLUCIÓN (N° " & Txt(p(si, C_PD_NDEV)) & ")" & IIf(Txt(mA(r, M_OBS)) <> "", " · " & Txt(mA(r, M_OBS)), "")
                    If Not dQP.Exists(ks) Then dQP.Add ks, 1
                    dP.Remove ks
                    nVuelve = nVuelve + 1: cierra(r) = True
            End Select
        End If
    Next r
    If nAP + nAH + nAC = 0 Then Exit Sub

    ' --- Preparar los cambios en memoria y comprobar los conteos antes de escribir nada
    ' CUSTODIA: si salen pocas boletas se borran solo esas filas (segundos); si salen muchas, se reescribe la hoja entera como antes
    rapido = (dQC.Count <= MAX_FILAS_BORRAR)
    If rapido Then
        nF = 0
        ReDim filas(1 To dQC.Count + 1)
        For Each kk In dQC.Keys
            nF = nF + 1
            filas(nF) = FILA_INI + CLng(dQC(kk)) - 1
            If KeyFolio(wsC.Cells(filas(nF), C_FOLIO).Value2) <> CStr(kk) Then
                Err.Raise vbObjectError + 24, , "La fila " & filas(nF) & " de CUSTODIA no es la del folio " & CStr(kk) & ". No se modificó nada."
            End If
        Next kk
    Else
        If nC > 0 Then c = Leer(wsC, NC_CUST)
        ReDim nuevoC(1 To nC + nAC + 1, 1 To NC_CUST)
        For r = 1 To nC
            If Not dQC.Exists(KeyFolio(c(r, C_FOLIO))) Then
                nKC = nKC + 1
                For j = 1 To NC_CUST: nuevoC(nKC, j) = c(r, j): Next j
            End If
        Next r
        If nC - nKC <> dQC.Count Then Err.Raise vbObjectError + 24, , "Las boletas que salen de CUSTODIA (" & dQC.Count & ") no coinciden con las que se quitan (" & (nC - nKC) & "). No se modificó nada."
        For r = 1 To nAC
            nKC = nKC + 1
            For j = 1 To NC_CUST: nuevoC(nKC, j) = addC(r, j): Next j
        Next r
    End If
    ReDim nuevoP(1 To nP + nAP + 1, 1 To NC_PDEV)
    For r = 1 To nP
        If Not dQP.Exists(KeyFolio(p(r, C_FOLIO))) Then
            nKP = nKP + 1
            For j = 1 To NC_PDEV: nuevoP(nKP, j) = p(r, j): Next j
        End If
    Next r
    If nP - nKP <> dQP.Count Then Err.Raise vbObjectError + 25, , "Las boletas que salen de PARA DEVOLUCIÓN no coinciden con las que se quitan. No se modificó nada."
    For r = 1 To nAP
        nKP = nKP + 1
        For j = 1 To NC_PDEV: nuevoP(nKP, j) = addP(r, j): Next j
    Next r

    If nAP > 0 Then OrdenarPdev nuevoP, nKP            ' archivadores: por RUT del deudor, luego N° de devolución y folio
    ' --- Escribir (HISTORIAL -> PARA DEVOLUCIÓN -> CUSTODIA) y cerrar las filas de la bitácora ya aplicadas
    If nAH > 0 Then
        Desproteger wsH
        QuitarFiltros wsH
        EscribirBloques wsH, UltimaFila(wsH) + 1, addH, nAH, NC_HIST
        AplicarFiltro wsH, NC_HIST
        Proteger wsH
    End If
    If nAP > 0 Or dQP.Count > 0 Then
        Desproteger wsP
        Escribir wsP, nuevoP, nKP, NC_PDEV
        Proteger wsP
    End If
    Desproteger wsC
    If rapido Then
        QuitarFiltros wsC                                   ' sin filtros activos, para que las filas que se borran sean exactamente esas
        If nF > 0 Then BorrarFilasHoja wsC, filas, nF
        If nAC > 0 Then EscribirBloques wsC, UltimaFila(wsC) + 1, addC, nAC, NC_CUST
        AplicarFiltro wsC, NC_CUST
        If NumFilas(wsC) <> nC - dQC.Count + nAC Then
            Err.Raise vbObjectError + 26, , "Después de mover las boletas, CUSTODIA no quedó con las filas esperadas (" & (nC - dQC.Count + nAC) & "). Abre el respaldo para volver atrás."
        End If
    Else
        Escribir wsC, nuevoC, nKC, NC_CUST
    End If
    Proteger wsC
    Erase nuevoC: Erase nuevoP

    txtCierre = Format(Date, "dd-mm-yyyy") & " · aplicado al registrar"
    ReDim cierre(1 To mN, 1 To 1)
    For r = 1 To mN
        If cierra(r) Then
            cierre(r, 1) = txtCierre
            nCierra = nCierra + 1
        Else
            cierre(r, 1) = mA(r, M_CIERRE)
        End If
    Next r
    If nCierra > 0 Then
        Desproteger wsM
        wsM.Cells(MOV_INI, M_CIERRE).Resize(mN, 1).Value2 = cierre
        For r = 1 To mN
            If cierra(r) Then wsM.Range(wsM.Cells(MOV_INI + r - 1, 1), wsM.Cells(MOV_INI + r - 1, M_OBS)).Locked = True
        Next r
        Proteger wsM
    End If
End Sub

' Una fila de datos de la hoja como arreglo (1 To 1, 1 To nCols); idx = posición dentro de la zona de datos (1 = primera fila de datos)
Private Function FilaDe(ws As Worksheet, ByVal idx As Long, ByVal nCols As Long) As Variant
    FilaDe = ws.Cells(FILA_INI + idx - 1, 1).Resize(1, nCols).Value2
End Function

' Borra filas enteras de una hoja de datos (desprotegida y sin filtros): de abajo hacia arriba, en tramos de filas seguidas
Private Sub BorrarFilasHoja(ws As Worksheet, filas() As Long, ByVal n As Long)
    Dim i As Long, j As Long, tmp As Long, a As Long, b As Long
    For i = 2 To n                                          ' orden descendente (inserción)
        tmp = filas(i)
        j = i - 1
        Do While j >= 1
            If filas(j) >= tmp Then Exit Do
            filas(j + 1) = filas(j)
            j = j - 1
        Loop
        filas(j + 1) = tmp
    Next i
    i = 1
    Do While i <= n
        a = filas(i)
        b = a
        Do While i < n
            If filas(i + 1) <> b - 1 Then Exit Do
            b = filas(i + 1)
            i = i + 1
        Loop
        ws.Rows(b & ":" & a).Delete
        i = i + 1
    Loop
End Sub

' Ordena en memoria las filas de PARA DEVOLUCIÓN por RUT del deudor, N° de devolución y folio (el orden de los archivadores)
Private Sub OrdenarPdev(ByRef a() As Variant, ByVal n As Long)
    Dim clave() As String, orden() As Long, b() As Variant, tmp As Long, i As Long, j As Long, k As Long
    If n < 2 Then Exit Sub
    ReDim clave(1 To n): ReDim orden(1 To n): ReDim b(1 To n, 1 To NC_PDEV)
    For i = 1 To n
        clave(i) = Right$("000000000000" & Txt(a(i, C_RUT)), 12) & Right$("0000000000" & Txt(a(i, C_PD_NDEV)), 10) & Right$("0000000000" & KeyFolio(a(i, C_FOLIO)), 10)
        orden(i) = i
    Next i
    For i = 2 To n
        tmp = orden(i)
        j = i - 1
        Do While j >= 1
            If clave(orden(j)) <= clave(tmp) Then Exit Do
            orden(j + 1) = orden(j)
            j = j - 1
        Loop
        orden(j + 1) = tmp
    Next i
    For i = 1 To n
        For k = 1 To NC_PDEV: b(i, k) = a(orden(i), k): Next k
    Next i
    For i = 1 To n
        For k = 1 To NC_PDEV: a(i, k) = b(i, k): Next k
    Next i
End Sub

' Clave de orden por folio: primero los numéricos, de menor a mayor; luego los alfanuméricos, por texto; al final los sin folio
Private Function ClaveOrdenFolio(ByVal v As Variant) As String
    Dim k As String
    k = KeyFolio(v)
    If k = "" Then
        ClaveOrdenFolio = "2"
    ElseIf EsFolioNumerico(k) And Len(k) <= 18 Then
        ClaveOrdenFolio = "0" & Right$(String$(18, "0") & k, 18)
    Else
        ClaveOrdenFolio = "1" & k
    End If
End Function

' Ordena idx(1..n) según clave(idx(i)), de menor a mayor (Shell sort: rápido aun con miles de filas)
Private Sub OrdenarIndices(ByRef clave() As String, ByRef idx() As Long, ByVal n As Long)
    Dim gap As Long, i As Long, j As Long, tmp As Long
    If n < 2 Then Exit Sub
    gap = 1
    Do While gap < n \ 3
        gap = gap * 3 + 1
    Loop
    Do While gap >= 1
        For i = gap + 1 To n
            tmp = idx(i)
            j = i
            Do While j > gap
                If clave(idx(j - gap)) <= clave(tmp) Then Exit Do
                idx(j) = idx(j - gap)
                j = j - gap
            Loop
            idx(j) = tmp
        Next i
        gap = gap \ 3
    Loop
End Sub

' Ordena las filas 1..n de una matriz por el folio (columna C_FOLIO); nc = columnas de la matriz
Private Sub OrdenarMatrizPorFolio(ByRef m() As Variant, ByVal n As Long, ByVal nc As Long)
    Dim clave() As String, idx() As Long, b() As Variant, i As Long, j As Long
    If n < 2 Then Exit Sub
    ReDim clave(1 To n): ReDim idx(1 To n): ReDim b(1 To n, 1 To nc)
    For i = 1 To n
        clave(i) = ClaveOrdenFolio(m(i, C_FOLIO))
        idx(i) = i
    Next i
    OrdenarIndices clave, idx, n
    For i = 1 To n
        For j = 1 To nc: b(i, j) = m(idx(i), j): Next j
    Next i
    For i = 1 To n
        For j = 1 To nc: m(i, j) = b(i, j): Next j
    Next i
End Sub

'==============================================================================
' ENTREGAR (viene un cliente): trabaja sobre la hoja PARA DEVOLUCIÓN
'   Una caja de búsqueda (B5): RUT, folio o N° de documento. La lista trae TODO lo que está PARA DEVOLUCIÓN de ese RUT, ya marcado «SÍ».
'   Se anota UNA vez quién retira (nombre, RUT, en calidad de, fecha) y REGISTRAR ENTREGA lo pasa a HISTORIAL BAJAS (motivo DEVOLUCIÓN).
'==============================================================================
Private Sub ListarEntrega(ByVal modo As Long)
    Dim ws As Worksheet, wsP As Worksheet, p As Variant, nP As Long, entrada As String, s As String, cuerpo As String, enfoque As String
    Dim r As Long, n As Long, i As Long, j As Long, modoB As Long, nTot As Long, deudor1 As String, tmp As Long, ok As Boolean
    Dim fil(1 To 300) As Long, clave(1 To 300) As String, orden(1 To 300) As Long, sal(1 To 300, 1 To 8) As Variant
    Dim dP As Object, out() As Variant, ndev As String, etapa As String, msgErr As String, numErr As Long, fd As Double, okF As Boolean
    Dim rutK As String

    On Error GoTo Fallo
    etapa = "leyendo PARA DEVOLUCIÓN"
    Set ws = Hoja(H_VENT): Set wsP = Hoja(H_PDEV)
    nP = NumFilas(wsP)
    If nP > 0 Then p = Leer(wsP, NC_PDEV)

    If modo = 2 Then
        For r = 1 To nP
            nTot = nTot + 1
            If n < 300 Then
                n = n + 1
                fil(n) = r
            End If
        Next r
    Else
        entrada = Txt(ws.Range(V_BUSCA).Value2)
        If entrada = "" Then
            MensajeEnt "Escribe el RUT de la empresa, un folio o el N° de documento (celda " & V_BUSCA & ") y presiona BUSCAR.", 2
            Exit Sub
        End If
        s = RutPlano(entrada)
        If InStr(entrada, "-") > 0 Or Right$(s, 1) = "K" Then
            modoB = 1                                        ' RUT
        ElseIf Not (s Like "*[!0-9]*") And Len(s) > 0 Then
            Set dP = DicFolios(wsP)
            If dP.Exists(KeyFolio(s)) Then
                modoB = 2                                    ' folio
            ElseIf Len(s) >= 8 And RutValido(s) Then
                modoB = 1
            Else
                modoB = 3                                    ' N° de documento de devolución
            End If
        Else
            MensajeEnt "No entiendo «" & entrada & "»: escribe un RUT (por ejemplo 76.000.000-0), un folio o el N° de documento.", 2
            Exit Sub
        End If
        etapa = "buscando en PARA DEVOLUCIÓN"
        If modoB = 2 Then
            enfoque = KeyFolio(s)
            For r = 1 To nP
                If KeyFolio(p(r, C_FOLIO)) = enfoque Then
                    cuerpo = Txt(p(r, C_RUT))
                    Exit For
                End If
            Next r
        ElseIf modoB = 1 Then
            cuerpo = Left$(s, Len(s) - 1)
            If cuerpo Like "*[!0-9]*" Or Len(cuerpo) = 0 Then
                MensajeEnt "El RUT debe llevar solo números y el dígito verificador (por ejemplo 76.000.000-0).", 2
                Exit Sub
            End If
            cuerpo = CStr(CDbl(cuerpo))
        End If
        For r = 1 To nP
            If modoB = 3 Then
                ok = (UCase$(Txt(p(r, C_PD_NDEV))) = UCase$(entrada))
            Else
                ok = (Txt(p(r, C_RUT)) = cuerpo)
            End If
            If ok Then
                nTot = nTot + 1
                If n < 300 Then
                    n = n + 1
                    fil(n) = r
                End If
            End If
        Next r
    End If

    etapa = "armando la lista"
    For i = 1 To n
        r = fil(i)
        sal(i, 1) = Empty
        If modo <> 2 Then sal(i, 1) = "SÍ"
        If EsFolioNumerico(KeyFolio(p(r, C_FOLIO))) Then
            sal(i, 2) = CDbl(KeyFolio(p(r, C_FOLIO)))
        Else
            sal(i, 2) = Txt(p(r, C_FOLIO))
        End If
        sal(i, 3) = ValCelda(Txt(p(r, 4)))
        sal(i, 4) = ValCelda(Txt(p(r, 7)))
        sal(i, 5) = ValCelda(Txt(p(r, C_RUT)) & "-" & Txt(p(r, 6)))
        If Num(p(r, C_MONTO)) <> 0 Then sal(i, 6) = Num(p(r, C_MONTO))
        ndev = Txt(p(r, C_PD_NDEV))
        fd = AFecha(p(r, C_PD_FECHA), okF)
        sal(i, 7) = ValCelda("N° " & ndev & " · " & Txt(p(r, C_PD_TIPO)) & IIf(okF, " · " & Format(fd, "dd-mm-yyyy"), ""))
        sal(i, 8) = ESTADO_PEND & IIf(Txt(p(r, C_PD_OBS)) <> "", " · " & Txt(p(r, C_PD_OBS)), "")
        If deudor1 = "" Then deudor1 = Txt(p(r, 7))
        rutK = Right$("000000000000" & Txt(p(r, C_RUT)), 12)
        If modo = 2 Then
            clave(i) = rutK & Right$("0000000000" & ndev, 10) & Right$("0000000000" & KeyFolio(p(r, C_FOLIO)), 10)
        Else
            clave(i) = IIf(KeyFolio(p(r, C_FOLIO)) = enfoque, "0", "1") & Right$("0000000000" & ndev, 10) & Right$("0000000000" & KeyFolio(p(r, C_FOLIO)), 10)
        End If
        orden(i) = i
    Next i
    For i = 2 To n                                           ' lo buscado primero; luego por N° de devolución y folio (o por RUT en la lista general)
        tmp = orden(i)
        j = i - 1
        Do While j >= 1
            If clave(orden(j)) <= clave(tmp) Then Exit Do
            orden(j + 1) = orden(j)
            j = j - 1
        Loop
        orden(j + 1) = tmp
    Next i

    etapa = "mostrando la lista"
    Application.EnableEvents = False
    Desproteger ws
    ws.Range(ws.Cells(V_INI, 1), ws.Cells(V_MAX, 8)).ClearContents
    If n > 0 Then
        ReDim out(1 To n, 1 To 8)
        For i = 1 To n
            For j = 1 To 8: out(i, j) = sal(orden(i), j): Next j
        Next i
        ws.Cells(V_INI, 1).Resize(n, 8).Value2 = out
        On Error Resume Next
        ws.Rows(V_INI & ":" & (V_INI + n - 1)).AutoFit
        On Error GoTo Fallo
    End If
    If Txt(ws.Range(V_FECHA).Value2) = "" Then ws.Range(V_FECHA).Value2 = CDbl(Date)
    Proteger ws
    Application.EnableEvents = True

    If n = 0 Then
        If modo = 2 Then
            MensajeEnt "No hay boletas PARA DEVOLUCIÓN. Pasan aquí al registrar una DEVOLUCIÓN en REGISTRAR.", 0
        ElseIf modoB = 3 Then
            MensajeEnt "No hay boletas PARA DEVOLUCIÓN con el documento N° " & entrada & ". ¿Ya se retiraron o falta registrar el correo en REGISTRAR?", 2
        Else
            MensajeEnt "No hay boletas PARA DEVOLUCIÓN con el RUT " & Txt(ws.Range(V_BUSCA).Value2) & ". Si están EN CUSTODIA, primero registra el correo de devolución en REGISTRAR.", 2
        End If
    ElseIf modo = 2 Then
        MensajeEnt nTot & " boleta(s) PARA DEVOLUCIÓN en total" & IIf(nTot > 300, " (se muestran las primeras 300)", "") & "   |   Escribe «SÍ» en Entregar a las que salen, anota quién retira y presiona REGISTRAR ENTREGA.", 1
    Else
        MensajeEnt deudor1 & "  ·  " & n & " boleta(s) PARA DEVOLUCIÓN" & IIf(nTot > 300, "  (se muestran las primeras 300)", "") & _
                   "   |   Todas vienen marcadas «SÍ» (cambia a NO la que no se lleva). Anota quién retira y presiona REGISTRAR ENTREGA.", 1
        Foco ws, V_NOM
    End If
    Exit Sub

Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    Application.EnableEvents = True
    ProtegerTodas
    Msj "No se pudo buscar." & vbCrLf & vbCrLf & "Paso en que falló: " & etapa & vbCrLf & "Detalle: (" & numErr & ") " & msgErr, vbCritical, "Error · v" & VERSION_MACRO
End Sub

' Botón REGISTRAR ENTREGA: pasa a HISTORIAL BAJAS (motivo DEVOLUCIÓN) todas las boletas marcadas «SÍ», con quién retira, su RUT, en calidad de y la fecha
Public Sub RegistrarEntrega()
    On Error Resume Next
    Application.ScreenUpdating = False
    RegistrarEntregaInt
    Application.ScreenUpdating = True
End Sub

Private Sub RegistrarEntregaInt()
    Dim ws As Worksheet, wsP As Worksheet, wsH As Worksheet, wsM As Worksheet, v As Variant, u As Long, i As Long, j As Long, k As String, si As Long
    Dim nombre As String, rutRet As String, calidad As String, fecha As Double, ok As Boolean, hoy As Double, marca As String, malas As String
    Dim p As Variant, nP As Long, dP As Object, dQuitar As Object, hist() As Variant, keep() As Variant, bit() As Variant
    Dim nMarc As Long, nKeep As Long, filaM As Long, rutaResp As String, txtCierre As String, quien As String, obsP As String, kMarc() As String
    Dim etapa As String, msgErr As String, numErr As Long

    On Error GoTo Fallo
    etapa = "leyendo los datos de quien retira"
    Set ws = Hoja(H_VENT): Set wsP = Hoja(H_PDEV): Set wsH = Hoja(H_HIST): Set wsM = Hoja(H_MOV)
    nombre = Txt(ws.Range(V_NOM).Value2): rutRet = Txt(ws.Range(V_RRUT).Value2): calidad = Txt(ws.Range(V_CALIDAD).Value2)
    fecha = AFecha(ws.Range(V_FECHA).Value2, ok)
    hoy = CDbl(Date)
    If nombre = "" Or rutRet = "" Then
        MensajeEnt "Anota el nombre y el RUT de quien retira.", 2
        Exit Sub
    End If
    If Not ok Then
        MensajeEnt "La fecha de retiro no es válida.", 2
        Exit Sub
    End If
    If fecha > hoy Then
        MensajeEnt "La fecha de retiro está en el futuro: revísala.", 2
        Exit Sub
    End If
    u = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    If u < V_INI Then
        MensajeEnt "Primero busca las boletas (RUT, folio o N° de documento) o presiona VER TODO PARA DEVOLUCIÓN.", 2
        Exit Sub
    End If
    v = ws.Range(ws.Cells(V_INI, 1), ws.Cells(u, 8)).Value2

    etapa = "revisando las boletas marcadas"
    nP = NumFilas(wsP)
    If nP = 0 Then
        MensajeEnt "No hay boletas PARA DEVOLUCIÓN.", 2
        Exit Sub
    End If
    p = Leer(wsP, NC_PDEV)
    Set dP = NuevoDic(): Set dQuitar = NuevoDic()
    For i = 1 To nP
        k = KeyFolio(p(i, C_FOLIO))
        If k <> "" Then
            If Not dP.Exists(k) Then dP.Add k, i
        End If
    Next i
    ReDim hist(1 To u - V_INI + 1, 1 To NC_HIST): ReDim kMarc(1 To u - V_INI + 1)
    quien = nombre & " (RUT " & rutRet & IIf(calidad <> "", ", " & LCase$(calidad), "") & ")"
    For i = 1 To u - V_INI + 1
        marca = Norm(v(i, 1))
        If marca = "SI" Or marca = "S" Or marca = "X" Then
            k = KeyFolio(v(i, 2))
            If dP.Exists(k) And Not dQuitar.Exists(k) Then
                nMarc = nMarc + 1
                dQuitar.Add k, nMarc
                kMarc(nMarc) = k
                si = CLng(dP(k))
                For j = 1 To NDAT: hist(nMarc, j) = p(si, j): Next j
                hist(nMarc, C_BAJ_FING) = p(si, C_CUST_FING)
                hist(nMarc, C_BAJ_PER) = p(si, C_CUST_PER)
                hist(nMarc, C_HIST_FBAJA) = fecha
                hist(nMarc, C_HIST_PERBAJA) = NombreMes(CDate(fecha))
                If Txt(p(si, C_PD_TIPO)) = "PRÓRROGA" Then hist(nMarc, C_HIST_MOTIVO) = "PRÓRROGA" Else hist(nMarc, C_HIST_MOTIVO) = "DEVOLUCIÓN"
                obsP = "Devolución N° " & Txt(p(si, C_PD_NDEV)) & " · retiró " & quien & " el " & Format(fecha, "dd-mm-yyyy")
                If Txt(p(si, C_PD_OBS)) <> "" Then obsP = obsP & " · " & Txt(p(si, C_PD_OBS))
                hist(nMarc, C_HIST_OBS) = obsP
            Else
                malas = malas & " " & k
            End If
        End If
    Next i
    If malas <> "" Then
        MensajeEnt "Estos folios no están PARA DEVOLUCIÓN (o están repetidos). Cambia a NO o borra la marca de:" & malas, 2
        Exit Sub
    End If
    If nMarc = 0 Then
        MensajeEnt "No hay boletas marcadas. Escribe «SÍ» en la columna Entregar de las que salen.", 2
        Exit Sub
    End If
    Application.ScreenUpdating = True
    If Msj("Se entregarán " & nMarc & " boleta(s):" & vbCrLf & vbCrLf & "   Retira: " & quien & vbCrLf & _
           "   Fecha: " & Format(fecha, "dd-mm-yyyy") & vbCrLf & vbCrLf & "Quedarán RETIRADAS y pasarán a HISTORIAL BAJAS. ¿Confirmas?", vbQuestion + vbYesNo, "Registrar entrega") = vbNo Then Exit Sub
    Application.ScreenUpdating = False

    etapa = "guardando el respaldo"
    If Not RespaldoDelDia("antes_entrega", rutaResp) Then Exit Sub

    ' --- datos del comprobante (antes de mover las boletas)
    cN = nMarc: cRetira = nombre: cRRut = rutRet: cCalidad = calidad: cFecha = fecha
    ReDim cFolio(1 To nMarc): ReDim cDoc(1 To nMarc): ReDim cNdev(1 To nMarc): ReDim cMonto(1 To nMarc)
    ReDim bit(1 To nMarc, 1 To NC_MOV)
    txtCierre = Format(Date, "dd-mm-yyyy") & " · entrega a cliente"
    For i = 1 To nMarc
        k = kMarc(i)
        si = CLng(dP(k))
        cFolio(i) = k
        cNdev(i) = Txt(p(si, C_PD_NDEV))
        cMonto(i) = Num(p(si, C_MONTO))
        cDoc(i) = Txt(p(si, 4)) & " · " & Txt(p(si, C_DOCTO)) & " · " & Txt(p(si, 7))
        bit(i, M_FECHA) = fecha
        bit(i, M_TIPO) = "DEVOLUCIÓN"
        bit(i, M_NDOC) = p(si, C_PD_NDEV)
        bit(i, M_FOLIO) = IIf(EsFolioNumerico(k), CDbl(k), k)
        bit(i, M_FRETIRO) = fecha
        bit(i, M_RETIRA) = nombre
        bit(i, M_RETIRARUT) = rutRet
        bit(i, M_OBS) = IIf(calidad <> "", "En calidad de " & LCase$(calidad), "Entrega a cliente")
        bit(i, M_ESTADO) = ESTADO_RET
        bit(i, M_DOC) = TextoDocFila(p, si)
        bit(i, M_GLOBAL) = "Salida registrada"
        bit(i, M_CIERRE) = txtCierre
    Next i

    etapa = "pasando las boletas al HISTORIAL BAJAS"
    Application.EnableEvents = False
    Desproteger wsH
    QuitarFiltros wsH
    EscribirBloques wsH, UltimaFila(wsH) + 1, hist, nMarc, NC_HIST
    AplicarFiltro wsH, NC_HIST
    Proteger wsH

    etapa = "quitando las boletas de PARA DEVOLUCIÓN"
    ReDim keep(1 To nP, 1 To NC_PDEV)
    For i = 1 To nP
        If Not dQuitar.Exists(KeyFolio(p(i, C_FOLIO))) Then
            nKeep = nKeep + 1
            For j = 1 To NC_PDEV: keep(nKeep, j) = p(i, j): Next j
        End If
    Next i
    If nP - nKeep <> nMarc Then Err.Raise vbObjectError + 31, , "Las boletas entregadas (" & nMarc & ") no coinciden con las que se quitan de PARA DEVOLUCIÓN (" & (nP - nKeep) & ")."
    Desproteger wsP
    Escribir wsP, keep, nKeep, NC_PDEV
    Proteger wsP

    etapa = "anotando la entrega en la bitácora"
    filaM = UltimaFilaDatos(wsM, M_OBS, MOV_INI) + 1
    If filaM + nMarc - 1 > FILA_MAX_MOV Then Err.Raise vbObjectError + 32, , "La bitácora llegó a su límite de filas. Cierra el mes para liberar espacio."
    Desproteger wsM
    For i = 1 To nMarc
        For j = 1 To NC_MOV
            If VarType(bit(i, j)) = vbString Then bit(i, j) = TextoSeguro(CStr(bit(i, j)))
        Next j
    Next i
    wsM.Cells(filaM, 1).Resize(nMarc, NC_MOV).Value2 = bit
    wsM.Range(wsM.Cells(filaM, 1), wsM.Cells(filaM + nMarc - 1, M_OBS)).Locked = True
    Proteger wsM
    Application.EnableEvents = True

    etapa = "actualizando los indicadores"
    ActualizarIndicadores
    ListarEntrega IIf(Txt(ws.Range(V_BUSCA).Value2) = "", 2, 1)
    MensajeEnt "Listo: " & nMarc & " boleta(s) entregadas a " & quien & " el " & Format(fecha, "dd-mm-yyyy") & ". Quedaron RETIRADAS en el HISTORIAL BAJAS.", 1
    Application.ScreenUpdating = True
    If Msj("Entrega registrada (" & nMarc & " boletas)." & vbCrLf & vbCrLf & "¿Imprimir el comprobante para firmar?", vbQuestion + vbYesNo, "Comprobante de entrega") = vbYes Then ImprimirComprobante
    Exit Sub

Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    Application.EnableEvents = True
    ProtegerTodas
    Msj "No se pudo registrar la entrega." & vbCrLf & vbCrLf & "Paso en que falló: " & etapa & vbCrLf & "Detalle: (" & numErr & ") " & msgErr & vbCrLf & vbCrLf & _
        IIf(rutaResp <> "", "Para volver atrás abre el respaldo:" & vbCrLf & rutaResp, "No se alcanzó a modificar nada."), vbCritical, "Error · v" & VERSION_MACRO
End Sub

' Botón BUSCAR: lista las boletas PARA DEVOLUCIÓN del RUT, folio o N° de documento escrito
Public Sub BuscarEntrega()
    On Error Resume Next
    Application.ScreenUpdating = False
    ListarEntrega 1
    Application.ScreenUpdating = True
End Sub

' Botón VER TODO PARA DEVOLUCIÓN: todo lo que espera retiro, ordenado por RUT
Public Sub VerPendientes()
    On Error Resume Next
    Application.ScreenUpdating = False
    ListarEntrega 2
    Application.ScreenUpdating = True
End Sub

' Botón LIMPIAR de ENTREGAR
Public Sub LimpiarEntrega()
    Dim ws As Worksheet
    On Error GoTo Fallo
    Set ws = Hoja(H_VENT)
    Application.EnableEvents = False
    Desproteger ws
    ws.Range(V_BUSCA).ClearContents
    ws.Range(V_NOM).ClearContents
    ws.Range(V_RRUT).ClearContents
    ws.Range(V_FECHA).ClearContents
    ws.Range(V_CALIDAD).ClearContents
    ws.Range(ws.Cells(V_INI, 1), ws.Cells(V_MAX, 8)).ClearContents
    Proteger ws
    Application.EnableEvents = True
    MensajeEnt "Escribe el RUT de la empresa, un folio o el N° de documento y presiona BUSCAR (o VER TODO PARA DEVOLUCIÓN).", 0
    Foco ws, V_BUSCA
    Exit Sub
Fallo:
    On Error Resume Next
    Application.EnableEvents = True
    ProtegerTodas
    Msj "No pude limpiar la hoja." & vbCrLf & "Detalle: " & Err.Description, vbExclamation, "Error · v" & VERSION_MACRO
End Sub

' La llama la hoja ENTREGAR (Worksheet_Change): al escribir en la caja de búsqueda, lista las boletas sin presionar BUSCAR
Public Sub EntregaCambio(ByVal Target As Range)
    Dim ws As Worksheet
    On Error GoTo Salida
    Set ws = Hoja(H_VENT)
    If Application.Intersect(Target, ws.Range(V_BUSCA)) Is Nothing Then GoTo Salida
    If Txt(ws.Range(V_BUSCA).Value2) = "" Then GoTo Salida
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    ListarEntrega 1
Salida:
    On Error Resume Next
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

' Texto «emisor · deudor (RUT) · monto» de una fila de la hoja PARA DEVOLUCIÓN ya leída en memoria
Private Function TextoDocFila(a As Variant, ByVal i As Long) As String
    TextoDocFila = Left$(Txt(a(i, 4)), 28) & " · " & Left$(Txt(a(i, 7)), 34) & " (RUT " & Txt(a(i, C_RUT)) & "-" & Txt(a(i, 6)) & ") · $ " & FmtMiles(Num(a(i, C_MONTO)))
End Function

' Botón COMPROBANTE de ENTREGAR: vuelve a imprimir el de la última entrega
Public Sub ReimprimirComprobante()
    If cN = 0 Then
        Msj "Todavía no hay una entrega registrada en esta sesión." & vbCrLf & "El comprobante se ofrece al terminar REGISTRAR ENTREGA.", vbInformation, TIT
        Exit Sub
    End If
    ImprimirComprobante
End Sub

' Comprobante de entrega (Carta vertical) con las boletas entregadas, quién retira y espacio para las firmas
Private Sub ImprimirComprobante()
    Dim wsP As Worksheet, i As Long, f As Long, total As Double, rutaPdf As String, etapa As String, msgErr As String, numErr As Long
    On Error GoTo Fallo
    etapa = "creando la hoja de impresión"
    Acelerar True
    BorrarHojaImpresion
    Set wsP = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    wsP.Name = HOJA_IMPRESION
    wsP.Range("A1").Value = "COMPROBANTE DE ENTREGA DE DOCUMENTOS EN GARANTÍA"
    wsP.Range("A2").Value = "Tesorería SERVIU Metropolitano · Control de Custodia de Garantías"
    wsP.Range("A4").Value = "Fecha de entrega:": wsP.Range("C4").Value = Format(cFecha, "dd-mm-yyyy")
    wsP.Range("A5").Value = "Retira:": wsP.Range("C5").Value = cRetira
    wsP.Range("A6").Value = "RUT:": wsP.Range("C6").Value = "'" & cRRut
    wsP.Range("A7").Value = "En calidad de:": wsP.Range("C7").Value = IIf(cCalidad <> "", cCalidad, "(no indicado)")
    wsP.Range("A9").Value = "N° devolución": wsP.Range("B9").Value = "Folio": wsP.Range("C9").Value = "Documento (emisor · N° · deudor)": wsP.Range("D9").Value = "Monto en pesos"
    f = 10
    For i = 1 To cN
        wsP.Cells(f, 1).Value = "'" & cNdev(i)
        wsP.Cells(f, 2).Value = "'" & cFolio(i)
        wsP.Cells(f, 3).Value = "'" & cDoc(i)
        wsP.Cells(f, 4).Value = cMonto(i)
        total = total + cMonto(i)
        f = f + 1
    Next i
    wsP.Cells(f, 1).Value = "Total: " & cN & " documento(s)"
    wsP.Cells(f, 4).Value = total
    wsP.Cells(f + 1, 1).Value = "Declaro haber recibido conforme los documentos individualizados."
    wsP.Cells(f + 4, 1).Value = "______________________________"
    wsP.Cells(f + 4, 3).Value = "______________________________"
    wsP.Cells(f + 5, 1).Value = "Firma de quien retira"
    wsP.Cells(f + 5, 3).Value = "Tesorería (entrega)"
    wsP.Columns(1).ColumnWidth = 14: wsP.Columns(2).ColumnWidth = 11: wsP.Columns(3).ColumnWidth = 60: wsP.Columns(4).ColumnWidth = 16
    wsP.Range("A1").Font.Bold = True: wsP.Range("A1").Font.Size = 14
    wsP.Range("A2").Font.Italic = True
    wsP.Range("A4:A7").Font.Bold = True
    With wsP.Range(wsP.Cells(9, 1), wsP.Cells(9, 4))
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 56, 100)
    End With
    With wsP.Range(wsP.Cells(9, 1), wsP.Cells(f, 4))
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(128, 128, 128)
        .VerticalAlignment = xlCenter
    End With
    wsP.Range(wsP.Cells(10, 4), wsP.Cells(f, 4)).NumberFormat = "#,##0"
    wsP.Range(wsP.Cells(f, 1), wsP.Cells(f, 4)).Font.Bold = True
    On Error Resume Next
    With wsP.PageSetup
        .PaperSize = xlPaperLetter
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
    End With
    Err.Clear
    On Error GoTo Fallo
    Acelerar False
    If gModoPrueba Then
        gUltimoMensaje = "Comprobante | boletas=" & cN
    Else
        etapa = "mostrando la vista previa (¿hay una impresora instalada?)"
        On Error Resume Next
        wsP.PrintPreview
        If Err.Number <> 0 Then
            Err.Clear
            On Error GoTo Fallo
            rutaPdf = RutaPdfArqueo()
            rutaPdf = Replace(rutaPdf, "Lista de arqueo POR ARQUEAR", "Comprobante de entrega")
            wsP.ExportAsFixedFormat Type:=xlTypePDF, Filename:=rutaPdf, Quality:=xlQualityStandard, OpenAfterPublish:=True
            Msj "No pude abrir la vista previa, así que guardé el comprobante en PDF:" & vbCrLf & vbCrLf & rutaPdf, vbInformation, TIT
        End If
        On Error GoTo Fallo
    End If
    BorrarHojaImpresion
    Exit Sub
Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    Acelerar False
    BorrarHojaImpresion
    ProtegerTodas
    Msj "No se pudo preparar el comprobante." & vbCrLf & vbCrLf & "Paso en que falló: " & etapa & vbCrLf & "Detalle: (" & numErr & ") " & msgErr & vbCrLf & vbCrLf & _
        "La entrega SÍ quedó registrada.", vbExclamation, "Comprobante · v" & VERSION_MACRO
End Sub

'==============================================================================
' INFORMES: la hoja se llena con una macro (sin fórmulas). Histórico mensual: se guarda una fila al CERRAR MES.
'==============================================================================
Private Function NombreProducto(ByVal t As Long) As String
    Select Case t
        Case 1: NombreProducto = "1 · Boleta de garantía"
        Case 2: NombreProducto = "2 · Depósito a plazo"
        Case 3: NombreProducto = "3 · Garantía por daños a terceros / responsabilidad civil"
        Case 4: NombreProducto = "4 · Vale vista"
        Case 5: NombreProducto = "5 · Certificado de fianza"
        Case 6: NombreProducto = "6 · Depósito a la vista"
        Case 8: NombreProducto = "8 · Pagaré"
        Case 9: NombreProducto = "9 · Póliza de garantía (cumplimiento)"
        Case Else: NombreProducto = t & " · Otro código"
    End Select
End Function

' Pone en una tabla de «mejores N» las llaves de un diccionario clave -> Array(boletas, monto), de mayor a menor número de boletas
Private Sub PonerTop(ws As Worksheet, ByVal fila0 As Long, ByVal nFilas As Long, d As Object, ByVal conRut As Boolean)
    Dim ks As Variant, i As Long, j As Long, mejor As Long, kMejor As String, v As Variant, usadas As Object
    Set usadas = NuevoDic()
    ks = d.Keys
    ws.Range(ws.Cells(fila0, 1), ws.Cells(fila0 + nFilas - 1, 3)).ClearContents
    For i = 1 To nFilas
        mejor = 0: kMejor = ""
        For j = 0 To d.Count - 1
            If Not usadas.Exists(CStr(ks(j))) Then
                v = d(ks(j))
                If CLng(v(0)) > mejor Then mejor = CLng(v(0)): kMejor = CStr(ks(j))
            End If
        Next j
        If kMejor = "" Then Exit For
        usadas.Add kMejor, 1
        v = d(kMejor)
        ws.Cells(fila0 + i - 1, 1).Value2 = TextoSeguro(kMejor)
        ws.Cells(fila0 + i - 1, 2).Value2 = v(0)
        ws.Cells(fila0 + i - 1, 3).Value2 = v(1)
    Next i
End Sub

Private Sub SumarDic(d As Object, ByVal clave As String, ByVal monto As Double)
    Dim v As Variant
    If d.Exists(clave) Then
        v = d(clave)
        v(0) = v(0) + 1
        v(1) = v(1) + monto
        d(clave) = v
    Else
        d.Add clave, Array(1, monto)
    End If
End Sub

Public Sub ActualizarInformes()
    Dim ws As Worksheet, wsC As Worksheet, wsP As Worksheet, wsH As Worksheet, wsG As Worksheet, wsI As Worksheet, wsB As Worksheet, wsA As Worksheet
    Dim c As Variant, p As Variant, h As Variant, nC As Long, nP As Long, nH As Long, r As Long, t As Long, corte As Double, dias As Double, ok As Boolean
    Dim prodN(0 To 9) As Long, prodM(0 To 9) As Double, vN(1 To 7) As Long, vM(1 To 7) As Double, mN0 As Double, mP As Double
    Dim dEmi As Object, dDeu As Object, dRut As Object, dRutDeu As Object, k As String, mot As String, perMes As String, nVig As Long, nRutDist As Long
    Dim motMes(1 To 6) As Long, motTot(1 To 6) As Long, im As Long, etapa As String, msgErr As String, numErr As Long, mon As Double, tmp As Variant

    On Error GoTo Fallo
    etapa = "leyendo las hojas"
    Set ws = Hoja(H_INF): Set wsC = Hoja(H_CUST): Set wsP = Hoja(H_PDEV): Set wsH = Hoja(H_HIST): Set wsG = Hoja(H_GLOBAL): Set wsI = Hoja(H_INC)
    Set wsB = Hoja(H_BAJ): Set wsA = Hoja(H_ARQ)
    Acelerar True
    corte = FechaCorte()
    perMes = NombreMes(Date)
    nC = NumFilas(wsC): nP = NumFilas(wsP): nH = NumFilas(wsH)
    If nC > 0 Then c = Leer(wsC, NC_CUST)
    If nP > 0 Then p = Leer(wsP, NC_PDEV)
    If nH > 0 Then h = Leer(wsH, NC_HIST)
    Set dEmi = NuevoDic(): Set dDeu = NuevoDic(): Set dRut = NuevoDic(): Set dRutDeu = NuevoDic()

    etapa = "contando CUSTODIA"
    For r = 1 To nC
        mon = Num(c(r, C_MONTO))
        mN0 = mN0 + mon
        If IsNumeric(c(r, 2)) Then t = CLng(Num(c(r, 2))) Else t = 0
        If t < 0 Or t > 9 Then t = 0
        prodN(t) = prodN(t) + 1: prodM(t) = prodM(t) + mon
        SumarDic dEmi, Txt(c(r, 4)), mon
        SumarDic dDeu, Txt(c(r, 7)), mon
        dias = AFecha(c(r, C_FTERM), ok)
        If Not ok Then
            vN(7) = vN(7) + 1: vM(7) = vM(7) + mon
        Else
            dias = dias - corte
            If dias <= 0 Then
                t = 1
            ElseIf dias <= 30 Then
                t = 2
            ElseIf dias <= 60 Then
                t = 3
            ElseIf dias <= 90 Then
                t = 4
            ElseIf dias <= 180 Then
                t = 5
            Else
                t = 6
            End If
            vN(t) = vN(t) + 1: vM(t) = vM(t) + mon
        End If
    Next r
    etapa = "contando PARA DEVOLUCIÓN"
    For r = 1 To nP
        mon = Num(p(r, C_MONTO))
        mP = mP + mon
        k = Txt(p(r, C_RUT)) & "-" & Txt(p(r, 6))                       ' agrupa por RUT; el nombre es el primero que aparece
        If Not dRutDeu.Exists(k) Then dRutDeu.Add k, Txt(p(r, 7))
        SumarDic dRut, k & " · " & CStr(dRutDeu(k)), mon
    Next r
    etapa = "contando el HISTORIAL BAJAS"
    For r = 1 To nH
        mot = UCase$(Txt(h(r, C_HIST_MOTIVO)))
        Select Case mot
            Case "DEVOLUCIÓN", "DEVOLUCION": im = 1
            Case "COBRO": im = 2
            Case "PRÓRROGA", "PRORROGA": im = 3
            Case "CANJE": im = 4
            Case "REFOLIADO": im = 5
            Case Else: im = 6
        End Select
        motTot(im) = motTot(im) + 1
        If Txt(h(r, C_HIST_PERBAJA)) = perMes Then motMes(im) = motMes(im) + 1
    Next r
    nVig = 0
    If NumFilas(wsI) > 0 Then
        tmp = LeerColumna(wsI, C_INC_ESTADO, FILA_INI, FILA_INI + NumFilas(wsI) - 1)
        For r = 1 To NumFilas(wsI)
            If UCase$(Txt(tmp(r, 1))) = "VIGENTE" Then nVig = nVig + 1
        Next r
    End If
    AnalizarBitacora

    etapa = "escribiendo INFORMES"
    Application.EnableEvents = False
    Desproteger ws
    ws.Range("A2").Value = "Actualizado el " & Format(Now, "dd-mm-yyyy hh:nn") & " · corte de la GLOBAL: " & Format(corte, "dd-mm-yyyy") & " · mes en curso: " & perMes
    ws.Cells(INF_HOY, 2).Value2 = nC: ws.Cells(INF_HOY, 3).Value2 = mN0: ws.Cells(INF_HOY, 4).Value2 = "boletas en las cajas fuertes"
    ws.Cells(INF_HOY + 1, 2).Value2 = nP: ws.Cells(INF_HOY + 1, 3).Value2 = mP: ws.Cells(INF_HOY + 1, 4).Value2 = dRut.Count & " RUT distintos"
    ws.Cells(INF_HOY + 2, 2).Value2 = mNIng + mNRei + mNPro: ws.Cells(INF_HOY + 2, 3).Value2 = Empty: ws.Cells(INF_HOY + 2, 4).Value2 = "incorporaciones, reingresos y prórrogas nuevas que entran con CERRAR MES"
    ws.Cells(INF_HOY + 3, 2).Value2 = nVig: ws.Cells(INF_HOY + 3, 3).Value2 = Empty: ws.Cells(INF_HOY + 3, 4).Value2 = "no encontradas en el arqueo, siguen vigentes"
    ws.Cells(INF_HOY + 4, 2).Value2 = NumFilas(wsB): ws.Cells(INF_HOY + 4, 3).Value2 = Empty: ws.Cells(INF_HOY + 4, 4).Value2 = "salieron de la GLOBAL y falta su correo de devolución o cobro"
    ws.Cells(INF_HOY + 5, 2).Value2 = NumFilas(wsA): ws.Cells(INF_HOY + 5, 3).Value2 = Empty: ws.Cells(INF_HOY + 5, 4).Value2 = "están en la GLOBAL y no en CUSTODIA: se buscan en las cajas"
    ws.Cells(INF_HOY + 6, 2).Value2 = NumFilas(wsG): ws.Cells(INF_HOY + 6, 3).Value2 = Empty: ws.Cells(INF_HOY + 6, 4).Value2 = "GLOBAL de Contabilidad cargada (" & Txt(Hoja(H_INICIO).Range(K_PERIODO).Value2) & ")"
    t = 0
    For r = 0 To 7
        Select Case r
            Case 0: im = 1
            Case 1: im = 2
            Case 2: im = 3
            Case 3: im = 4
            Case 4: im = 5
            Case 5: im = 6
            Case 6: im = 8
            Case Else: im = 9
        End Select
        ws.Cells(INF_PROD + r, 1).Value2 = NombreProducto(im)
        ws.Cells(INF_PROD + r, 2).Value2 = prodN(im)
        ws.Cells(INF_PROD + r, 3).Value2 = prodM(im)
    Next r
    ws.Cells(INF_PROD + 8, 1).Value2 = "Total EN CUSTODIA"
    ws.Cells(INF_PROD + 8, 2).Value2 = nC: ws.Cells(INF_PROD + 8, 3).Value2 = mN0
    For r = 1 To 7
        ws.Cells(INF_VENC + r - 1, 2).Value2 = vN(r)
        ws.Cells(INF_VENC + r - 1, 3).Value2 = vM(r)
    Next r
    For r = 1 To 6
        ws.Cells(INF_MOT + r - 1, 2).Value2 = motMes(r)
        ws.Cells(INF_MOT + r - 1, 3).Value2 = motTot(r)
    Next r
    PonerTop ws, INF_EMI, 10, dEmi, False
    PonerTop ws, INF_DEU, 10, dDeu, False
    PonerTop ws, INF_RUT, 10, dRut, True
    Proteger ws
    Application.EnableEvents = True
    Acelerar False
    Msj "INFORMES actualizado." & vbCrLf & vbCrLf & "EN CUSTODIA: " & FmtMiles(nC) & " boletas · PARA DEVOLUCIÓN: " & FmtMiles(nP), vbInformation, "Informes · v" & VERSION_MACRO
    IrA H_INF
    Exit Sub
Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    Application.EnableEvents = True
    Acelerar False
    ProtegerTodas
    Msj "No se pudieron actualizar los informes." & vbCrLf & vbCrLf & "Paso en que falló: " & etapa & vbCrLf & "Detalle: (" & numErr & ") " & msgErr, vbCritical, "Error · v" & VERSION_MACRO
End Sub

' Botón IMPRIMIR de INFORMES
Public Sub ImprimirInformes()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Hoja(H_INF)
    With ws.PageSetup
        .PaperSize = xlPaperLetter
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterFooter = "&8Tesorería SERVIU Metropolitano · Página &P de &N"
    End With
    Err.Clear
    ws.PrintPreview
    If Err.Number <> 0 Then
        Err.Clear
        Msj "No pude abrir la vista previa de impresión (¿hay una impresora instalada?).", vbExclamation, TIT
    End If
End Sub

' Guarda (o actualiza) la fila del período en el histórico mensual de INFORMES. La llama CerrarMes.
Private Sub GuardarHistorico(ByVal periodo As String)
    Dim ws As Worksheet, wsC As Worksheet, wsP As Worksheet, wsH As Worksheet, wsI As Worksheet, v As Variant, f As Long, r As Long, mon As Double
    Dim nC As Long, nP As Long, nH As Long, nDev As Long, nCob As Long, nIng As Long, nVig As Long, mC As Double, q As Variant, fi As Double, ok As Boolean
    On Error GoTo Fin
    Set ws = Hoja(H_INF): Set wsC = Hoja(H_CUST): Set wsP = Hoja(H_PDEV): Set wsH = Hoja(H_HIST): Set wsI = Hoja(H_INC)
    nC = NumFilas(wsC): nP = NumFilas(wsP): nH = NumFilas(wsH)
    If nC > 0 Then
        v = Leer(wsC, NC_CUST)
        For r = 1 To nC
            mC = mC + Num(v(r, C_MONTO))
            If Txt(v(r, C_CUST_PER)) = periodo Then nIng = nIng + 1
        Next r
    End If
    If nH > 0 Then
        v = Leer(wsH, NC_HIST)
        For r = 1 To nH
            If Txt(v(r, C_HIST_PERBAJA)) = periodo Then
                If UCase$(Txt(v(r, C_HIST_MOTIVO))) = "COBRO" Then nCob = nCob + 1
                If UCase$(Txt(v(r, C_HIST_MOTIVO))) = "DEVOLUCIÓN" Then nDev = nDev + 1
            End If
        Next r
    End If
    If NumFilas(wsI) > 0 Then
        q = LeerColumna(wsI, C_INC_ESTADO, FILA_INI, FILA_INI + NumFilas(wsI) - 1)
        For r = 1 To NumFilas(wsI)
            If UCase$(Txt(q(r, 1))) = "VIGENTE" Then nVig = nVig + 1
        Next r
    End If
    f = 0
    For r = INF_HIS To INF_HIS + INF_HIS_N - 1
        If Txt(ws.Cells(r, 1).Value2) = periodo Then f = r: Exit For
        If f = 0 And Txt(ws.Cells(r, 1).Value2) = "" Then f = r: Exit For
    Next r
    If f = 0 Then f = INF_HIS + INF_HIS_N - 1                  ' sin espacio: se sobrescribe la última fila
    Desproteger ws
    ws.Cells(f, 1).Value2 = TextoSeguro(periodo)
    ws.Cells(f, 2).Value2 = nC
    ws.Cells(f, 3).Value2 = mC
    ws.Cells(f, 4).Value2 = nP
    ws.Cells(f, 5).Value2 = nDev
    ws.Cells(f, 6).Value2 = nCob
    ws.Cells(f, 7).Value2 = nIng
    ws.Cells(f, 8).Value2 = nVig
    Proteger ws
Fin:
    On Error Resume Next
    Proteger ws
End Sub

'==============================================================================
' NAVEGACIÓN v6.0 (botones de INICIO)
'==============================================================================
Public Sub IrParaDevolucion()
    IrA H_PDEV
End Sub
Public Sub IrInformes()
    IrA H_INF
End Sub

'==============================================================================
' NAVEGACIÓN (botones)
'==============================================================================
Public Sub IrInicio()
    IrA H_INICIO
End Sub
Public Sub IrGlobal()
    IrA H_GLOBAL
End Sub
Public Sub IrCustodia()
    IrA H_CUST
End Sub
Public Sub IrPorArquear()
    IrA H_ARQ
End Sub
Public Sub IrIncidencias()
    IrA H_INC
End Sub
Public Sub IrBajas()
    IrA H_BAJ
End Sub
Public Sub IrHistorial()
    IrA H_HIST
End Sub

Private Sub IrA(ByVal nombre As String)
    On Error GoTo Fallo
    Application.Goto Hoja(nombre).Range("A1"), True
    Select Case nombre
        Case H_ARQ: Foco Hoja(nombre), "S" & FILA_INI
        Case H_BAJ: Foco Hoja(nombre), "U" & FILA_INI
        Case H_REG: Foco Hoja(nombre), R_TIPO
        Case H_VENT: Foco Hoja(nombre), V_BUSCA
    End Select
    Exit Sub
Fallo:
    Msj "No pude abrir la hoja " & nombre & "." & vbCrLf & "Detalle: " & Err.Description, vbExclamation, "Error · v" & VERSION_MACRO
End Sub

'==============================================================================
' CRUCES
'==============================================================================
' GLOBAL - CUSTODIA (por folio) -> POR ARQUEAR. Conserva las marcas ya hechas.
Private Sub CruzarPorArquear(ByRef nArq As Long, ByRef nPrev As Long, ByRef nRef As Long, ByRef nOk As Long, ByRef nSal As Long)
    Dim wsG As Worksheet, wsC As Worksheet, wsA As Worksheet, wsI As Worksheet
    Dim g As Variant, c As Variant, inc As Variant, a0 As Variant, m As Variant
    Dim nG As Long, nC As Long, nI As Long, nA0 As Long, r As Long, j As Long
    Dim k As String, kd As String, alerta As String
    Dim dC As Object, dCDoc As Object, dCDocN As Object, dInc As Object, dMarca As Object, dH As Object
    Dim arq() As Variant

    Set wsG = Hoja(H_GLOBAL): Set wsC = Hoja(H_CUST): Set wsA = Hoja(H_ARQ): Set wsI = Hoja(H_INC)
    Set dC = NuevoDic(): Set dCDoc = NuevoDic(): Set dCDocN = NuevoDic(): Set dInc = NuevoDic(): Set dMarca = NuevoDic()
    Dim dP As Object
    nArq = 0: nPrev = 0: nRef = 0: nOk = 0: nSal = 0: mExplIng = 0: mExplPd = 0
    Set dP = DicFolios(Hoja(H_PDEV))               ' boletas PARA DEVOLUCIÓN (fuera de custodia; Contabilidad puede informarlas aún)
    Set dH = DicFolios(Hoja(H_HIST))               ' folios que ya salieron de custodia (aunque Contabilidad aún los informe)
    AnalizarBitacora                               ' lo que la bitácora explica no se busca en las cajas

    nC = NumFilas(wsC)
    If nC > 0 Then
        c = Leer(wsC, NDAT)
        For r = 1 To nC
            k = KeyFolio(c(r, C_FOLIO))
            If k <> "" Then
                If Not dC.Exists(k) Then dC.Add k, r
            End If
            kd = KeyDoc(c(r, C_DOCTO), c(r, C_RUT))
            If kd <> "" Then AgregarFolioDoc dCDoc, dCDocN, kd, Txt(c(r, C_FOLIO))
        Next r
        c = Empty
    End If

    nI = NumFilas(wsI)
    If nI > 0 Then
        inc = Leer(wsI, NC_INC)
        For r = 1 To nI
            If UCase$(Txt(inc(r, C_INC_ESTADO))) = "VIGENTE" Then
                k = KeyFolio(inc(r, C_FOLIO))
                If k <> "" Then
                    If Not dInc.Exists(k) Then dInc.Add k, Txt(inc(r, C_INC_PERDET)) & ": " & Txt(inc(r, C_INC_DETALLE))
                End If
            End If
        Next r
        inc = Empty
    End If

    nA0 = NumFilas(wsA)                                ' marcas existentes (se conservan por folio)
    If nA0 > 0 Then
        a0 = Leer(wsA, NC_ARQ)
        For r = 1 To nA0
            If Txt(a0(r, C_ARQ_RES)) <> "" Or Txt(a0(r, C_ARQ_OBS)) <> "" Then
                k = KeyFolio(a0(r, C_FOLIO))
                If k <> "" Then
                    If Not dMarca.Exists(k) Then dMarca.Add k, Array(a0(r, C_ARQ_RES), a0(r, C_ARQ_OBS))
                End If
            End If
        Next r
        a0 = Empty
    End If

    nG = NumFilas(wsG)
    If nG > 0 Then
        g = Leer(wsG, NDAT)
        ReDim arq(1 To nG, 1 To NC_ARQ)
    Else
        ReDim arq(1 To 1, 1 To NC_ARQ)
    End If

    For r = 1 To nG
        k = KeyFolio(g(r, C_FOLIO))
        If dC.Exists(k) Then
            nOk = nOk + 1
        ElseIf dP.Exists(k) Then
            mExplPd = mExplPd + 1                  ' PARA DEVOLUCIÓN: explicada, no hay que buscarla en las cajas
        ElseIf mEF.Exists(k) Then
            mExplIng = mExplIng + 1                ' incorporación o reingreso de la bitácora: se aplica con CERRAR MES
        ElseIf dH.Exists(k) Then
            nSal = nSal + 1                        ' salida registrada: no hay nada que buscar en las cajas
        Else
            nArq = nArq + 1
            For j = 1 To NDAT: arq(nArq, j) = g(r, j): Next j
            alerta = ""
            If dInc.Exists(k) Then
                alerta = "INCIDENCIA PREVIA (" & dInc(k) & ")"
                nPrev = nPrev + 1
            End If
            kd = KeyDoc(g(r, C_DOCTO), g(r, C_RUT))
            If kd <> "" Then
                If dCDoc.Exists(kd) Then
                    alerta = alerta & IIf(alerta = "", "", " | ") & "POSIBLE REFOLIADO: en CUSTODIA con " & TextoFolios(dCDoc(kd), dCDocN(kd))
                    nRef = nRef + 1
                End If
            End If
            arq(nArq, C_ARQ_ALERTA) = alerta
            If dMarca.Exists(k) Then
                m = dMarca(k)
                arq(nArq, C_ARQ_RES) = m(0)
                arq(nArq, C_ARQ_OBS) = m(1)
            End If
        End If
    Next r
    g = Empty

    OrdenarMatrizPorFolio arq, nArq, NC_ARQ          ' v6.4: POR ARQUEAR siempre por folio (como están las boletas en las cajas)
    Desproteger wsA
    Escribir wsA, arq, nArq, NC_ARQ
    Proteger wsA
End Sub

' Igual que CruzarPorArquear, pero sin devolver conteos (se usa tras procesar bajas)
Private Sub CruzarPorArquearSilencioso()
    Dim a As Long, b As Long, c As Long, d As Long, e As Long
    CruzarPorArquear a, b, c, d, e
End Sub

' CUSTODIA - GLOBAL (por folio) -> BAJAS. Conserva las marcas ya hechas.
Private Sub CruzarBajas(ByRef nBaj As Long)
    Dim wsG As Worksheet, wsC As Worksheet, wsB As Worksheet
    Dim g As Variant, c As Variant, b0 As Variant, m As Variant
    Dim nG As Long, nC As Long, nB0 As Long, r As Long, j As Long
    Dim k As String, kd As String, alerta As String, corte As Double, omitir As Boolean
    Dim dG As Object, dGDoc As Object, dGDocN As Object, dMarca As Object, baj() As Variant

    Set wsG = Hoja(H_GLOBAL): Set wsC = Hoja(H_CUST): Set wsB = Hoja(H_BAJ)
    Set dG = NuevoDic(): Set dGDoc = NuevoDic(): Set dGDocN = NuevoDic(): Set dMarca = NuevoDic()
    nBaj = 0: mExplSal = 0
    corte = FechaCorte()
    AnalizarBitacora                                   ' lo que la bitácora explica (retiros, pendientes, adjuntos) no es una baja por confirmar

    nG = NumFilas(wsG)
    If nG = 0 Then                                     ' sin GLOBAL no hay contra qué cruzar
        Desproteger wsB
        Escribir wsB, Empty, 0, NC_BAJ
        Proteger wsB
        Exit Sub
    End If
    g = Leer(wsG, NDAT)
    For r = 1 To nG
        k = KeyFolio(g(r, C_FOLIO))
        If k <> "" Then
            If Not dG.Exists(k) Then dG.Add k, r
        End If
        kd = KeyDoc(g(r, C_DOCTO), g(r, C_RUT))
        If kd <> "" Then AgregarFolioDoc dGDoc, dGDocN, kd, Txt(g(r, C_FOLIO))
    Next r
    g = Empty

    nB0 = NumFilas(wsB)
    If nB0 > 0 Then
        b0 = Leer(wsB, NC_BAJ)
        For r = 1 To nB0
            If Txt(b0(r, C_BAJ_ACCION)) <> "" Or Txt(b0(r, C_BAJ_OBS)) <> "" Then
                k = KeyFolio(b0(r, C_FOLIO))
                If k <> "" Then
                    If Not dMarca.Exists(k) Then dMarca.Add k, Array(b0(r, C_BAJ_ACCION), b0(r, C_BAJ_OBS))
                End If
            End If
        Next r
        b0 = Empty
    End If

    nC = NumFilas(wsC)
    If nC > 0 Then
        c = Leer(wsC, NC_CUST)
        ReDim baj(1 To nC, 1 To NC_BAJ)
    Else
        ReDim baj(1 To 1, 1 To NC_BAJ)
    End If
    For r = 1 To nC
        k = KeyFolio(c(r, C_FOLIO))
        omitir = False
        If Not dG.Exists(k) Then
            If mEF.Exists(k) Then
                omitir = True                                           ' explicada por la bitácora
                mExplSal = mExplSal + 1
            End If
        End If
        If Not dG.Exists(k) And Not omitir Then
            nBaj = nBaj + 1
            For j = 1 To NDAT: baj(nBaj, j) = c(r, j): Next j
            baj(nBaj, C_BAJ_FING) = c(r, C_CUST_FING)
            baj(nBaj, C_BAJ_PER) = c(r, C_CUST_PER)
            alerta = ""
            kd = KeyDoc(c(r, C_DOCTO), c(r, C_RUT))
            If kd <> "" Then
                If dGDoc.Exists(kd) Then alerta = alerta & IIf(alerta = "", "", " | ") & "REFOLIADO: en GLOBAL con " & TextoFolios(dGDoc(kd), dGDocN(kd))
            End If
            If EsVencida(c(r, C_FTERM), corte) Then alerta = alerta & IIf(alerta = "", "", " | ") & "VENCIDA"
            baj(nBaj, C_BAJ_ALERTA) = alerta
            If dMarca.Exists(k) Then
                m = dMarca(k)
                baj(nBaj, C_BAJ_ACCION) = m(0)
                baj(nBaj, C_BAJ_OBS) = m(1)
            End If
        End If
    Next r
    c = Empty

    Desproteger wsB
    Escribir wsB, baj, nBaj, NC_BAJ
    Proteger wsB
End Sub

' Cuenta las marcas pendientes (POR ARQUEAR y BAJAS) que la nueva base dejaría sin folio donde colgarse
Private Function MarcasQueSePierden(dNueva As Object) As Long
    Dim dC As Object, v As Variant, n As Long, r As Long, k As String, t As Long

    Set dC = DicFolios(Hoja(H_CUST))
    n = NumFilas(Hoja(H_ARQ))
    If n > 0 Then
        v = Leer(Hoja(H_ARQ), NC_ARQ)
        For r = 1 To n
            If Txt(v(r, C_ARQ_RES)) <> "" Or Txt(v(r, C_ARQ_OBS)) <> "" Then
                k = KeyFolio(v(r, C_FOLIO))
                If Not dNueva.Exists(k) Or dC.Exists(k) Then t = t + 1
            End If
        Next r
    End If
    n = NumFilas(Hoja(H_BAJ))
    If n > 0 Then
        v = Leer(Hoja(H_BAJ), NC_BAJ)
        For r = 1 To n
            If Txt(v(r, C_BAJ_ACCION)) <> "" Or Txt(v(r, C_BAJ_OBS)) <> "" Then
                k = KeyFolio(v(r, C_FOLIO))
                If Not dC.Exists(k) Or dNueva.Exists(k) Then t = t + 1
            End If
        Next r
    End If
    MarcasQueSePierden = t
End Function

' Acumula los folios de un mismo Docto+RUT (para listarlos en las alertas de refoliado)
Private Sub AgregarFolioDoc(d As Object, dn As Object, ByVal kd As String, ByVal folio As String)
    If Not d.Exists(kd) Then
        d.Add kd, folio
        dn.Add kd, 1
    Else
        dn(kd) = dn(kd) + 1
        If dn(kd) <= MAX_FOLIOS_ALERTA Then d(kd) = d(kd) & ", " & folio
    End If
End Sub

Private Function TextoFolios(ByVal lista As String, ByVal cuantos As Long) As String
    TextoFolios = IIf(cuantos = 1, "folio ", "folios ") & lista & IIf(cuantos > MAX_FOLIOS_ALERTA, ", ...", "")
End Function

' VENCIDA: F.Término contra la fecha de corte de la GLOBAL (no contra la fecha del día)
Private Function EsVencida(ByVal f As Variant, ByVal corte As Double) As Boolean
    Dim d As Double
    If IsEmpty(f) Or IsNull(f) Or IsError(f) Then Exit Function
    If VarType(f) = vbString Then
        If Not IsDate(f) Then Exit Function
        d = CDbl(CDate(f))
    ElseIf IsNumeric(f) Then
        d = CDbl(f)
    Else
        Exit Function
    End If
    d = Int(d)
    If VENCIDA_INCLUYE_CORTE Then
        EsVencida = (d <= corte)
    Else
        EsVencida = (d < corte)
    End If
End Function

'==============================================================================
' INDICADORES DE INICIO (sin fórmulas: los escribe la macro)
'==============================================================================
Private Sub ActualizarIndicadores()
    Dim ws As Worksheet, wsI As Worksheet, v As Variant, q As Variant
    Dim nG As Long, nC As Long, nA As Long, nB As Long, nI As Long, r As Long, k As String
    Dim mG As Double, mC As Double, nMarcA As Long, nVig As Long, nRes As Long, nMarcB As Long
    Dim dC As Object, dA As Object, dV As Object, dH As Object
    Dim enC As Long, enA As Long, enI As Long, enIenA As Long, enH As Long, sinC As Long, enB As Long, enP As Long, dP As Object
    Dim nPd As Long, mPd As Double, dRutP As Object, pv As Variant, pq As Variant

    Set dC = NuevoDic(): Set dA = NuevoDic(): Set dV = NuevoDic()
    Set dH = DicFolios(Hoja(H_HIST)): Set dP = DicFolios(Hoja(H_PDEV))
    AnalizarBitacora

    Set ws = Hoja(H_CUST): nC = NumFilas(ws)
    If nC > 0 Then
        v = LeerColumna(ws, C_FOLIO, FILA_INI, FILA_INI + nC - 1)
        q = LeerColumna(ws, C_MONTO, FILA_INI, FILA_INI + nC - 1)
        For r = 1 To nC
            mC = mC + Num(q(r, 1))
            k = KeyFolio(v(r, 1))
            If k <> "" Then
                If Not dC.Exists(k) Then dC.Add k, 1
            End If
        Next r
    End If

    Set ws = Hoja(H_PDEV): nPd = NumFilas(ws)                          ' PARA DEVOLUCIÓN: boletas, monto y RUT distintos
    Set dRutP = NuevoDic()
    If nPd > 0 Then
        pv = LeerColumna(ws, C_MONTO, FILA_INI, FILA_INI + nPd - 1)
        pq = LeerColumna(ws, C_RUT, FILA_INI, FILA_INI + nPd - 1)
        For r = 1 To nPd
            mPd = mPd + Num(pv(r, 1))
            k = Txt(pq(r, 1))
            If k <> "" Then
                If Not dRutP.Exists(k) Then dRutP.Add k, 1
            End If
        Next r
    End If

    Set ws = Hoja(H_ARQ): nA = NumFilas(ws)
    If nA > 0 Then
        v = LeerColumna(ws, C_FOLIO, FILA_INI, FILA_INI + nA - 1)
        q = LeerColumna(ws, C_ARQ_RES, FILA_INI, FILA_INI + nA - 1)
        For r = 1 To nA
            If Txt(q(r, 1)) <> "" Then nMarcA = nMarcA + 1
            k = KeyFolio(v(r, 1))
            If k <> "" Then
                If Not dA.Exists(k) Then dA.Add k, 1
            End If
        Next r
    End If

    Set ws = Hoja(H_INC): nI = NumFilas(ws)
    If nI > 0 Then
        v = LeerColumna(ws, C_FOLIO, FILA_INI, FILA_INI + nI - 1)
        q = LeerColumna(ws, C_INC_ESTADO, FILA_INI, FILA_INI + nI - 1)
        For r = 1 To nI
            If UCase$(Txt(q(r, 1))) = "VIGENTE" Then
                nVig = nVig + 1
                k = KeyFolio(v(r, 1))
                If k <> "" Then
                    If Not dV.Exists(k) Then dV.Add k, 1
                End If
            Else
                nRes = nRes + 1
            End If
        Next r
    End If

    Set ws = Hoja(H_BAJ): nB = NumFilas(ws)
    If nB > 0 Then
        q = LeerColumna(ws, C_BAJ_ACCION, FILA_INI, FILA_INI + nB - 1)
        For r = 1 To nB
            If Txt(q(r, 1)) <> "" Then nMarcB = nMarcB + 1
        Next r
    End If

    ' Cuadratura: cada folio de la GLOBAL debe estar en CUSTODIA, en POR ARQUEAR o en INCIDENCIAS vigentes
    Set ws = Hoja(H_GLOBAL): nG = NumFilas(ws)
    If nG > 0 Then
        v = LeerColumna(ws, C_FOLIO, FILA_INI, FILA_INI + nG - 1)
        q = LeerColumna(ws, C_MONTO, FILA_INI, FILA_INI + nG - 1)
        For r = 1 To nG
            mG = mG + Num(q(r, 1))
            k = KeyFolio(v(r, 1))
            If dC.Exists(k) Then
                enC = enC + 1
            ElseIf dP.Exists(k) Then
                enP = enP + 1                      ' PARA DEVOLUCIÓN (Contabilidad aún la informa)
            ElseIf dA.Exists(k) Then
                enA = enA + 1
                If dV.Exists(k) Then enIenA = enIenA + 1
            ElseIf mEF.Exists(k) Then
                enB = enB + 1                      ' explicado por la bitácora (incorporación o reingreso aún no cerrado)
            ElseIf dV.Exists(k) Then
                enI = enI + 1
            ElseIf dH.Exists(k) Then
                enH = enH + 1                      ' salida registrada (Contabilidad aún la informa)
            Else
                sinC = sinC + 1
            End If
        Next r
    End If

    Set wsI = Hoja(H_INICIO)
    Desproteger wsI
    With wsI
        .Range(K_GLOBAL).Value = nG
        .Range(K_GLOBAL_SUB).Value = "$ " & FmtMiles(mG)
        .Range(K_CUST).Value = nC
        .Range(K_CUST_SUB).Value = "$ " & FmtMiles(mC)
        .Range(K_PDEV).Value = nPd
        .Range(K_PDEV_SUB).Value = "$ " & FmtMiles(mPd) & " · " & dRutP.Count & " RUT"
        .Range(K_SAL).Value = enH
        .Range(K_SAL_SUB).Value = "aún figuran en la GLOBAL"
        .Range(K_ARQ).Value = nA - nMarcA
        .Range(K_ARQ_SUB).Value = nMarcA & " marcados sin consolidar"
        .Range(K_INC).Value = nVig
        .Range(K_INC_SUB).Value = nRes & " resueltas"
        .Range(K_BAJ).Value = nB
        .Range(K_BAJ_SUB).Value = nMarcB & " marcadas para baja"
        .Range(K_CUADRA).Value = "Cuadratura GLOBAL:  " & FmtMiles(nG) & "  =  " & _
            FmtMiles(enC) & " en CUSTODIA  +  " & IIf(enP > 0, FmtMiles(enP) & " para devolución  +  ", "") & IIf(enB > 0, FmtMiles(enB) & " incorporaciones de la bitácora  +  ", "") & FmtMiles(enA) & " por arquear  +  " & _
            FmtMiles(enI) & " incidencias" & _
            IIf(enIenA > 0, "   (" & enIenA & " vigentes ya están en POR ARQUEAR)", "") & _
            IIf(enH > 0, "   (+ " & enH & " salidas registradas)", "") & _
            IIf(sinC > 0, "   (" & sinC & " sin clasificar)", "")
        If sinC = 0 Then
            .Range(K_CUADRA_OK).Value = ChrW(10003) & "  CUADRA"
            .Range(K_CUADRA_OK).MergeArea.Interior.Color = RGB(22, 163, 74)
            .Range(K_CUADRA_OK).MergeArea.Font.Color = RGB(255, 255, 255)
        Else
            .Range(K_CUADRA_OK).Value = ChrW(9888) & "  REVISAR"
            .Range(K_CUADRA_OK).MergeArea.Interior.Color = RGB(220, 38, 38)
            .Range(K_CUADRA_OK).MergeArea.Font.Color = RGB(255, 255, 255)
        End If
    End With
    Proteger wsI
    EscribirBitacora
    ActualizarLineaMov
End Sub

'==============================================================================
' UTILIDADES · HOJAS Y PROTECCIÓN
'==============================================================================
' Cierra el archivo de Contabilidad sin guardar, salvo que el usuario ya lo tuviera abierto
Private Sub CerrarOrigen(wb As Workbook, ByVal yaAbierto As Boolean)
    On Error Resume Next
    If Not yaAbierto Then wb.Close SaveChanges:=False
End Sub

Private Function Hoja(ByVal nombre As String) As Worksheet
    Set Hoja = ThisWorkbook.Worksheets(nombre)
End Function

Private Function NuevoDic() As Object
    Set NuevoDic = CreateObject("Scripting.Dictionary")
End Function

' Protege con la clave, permitiendo que las macros escriban (UserInterfaceOnly) y que el usuario filtre
Private Sub Proteger(ws As Worksheet)
    On Error Resume Next
    ws.Unprotect Password:=CLAVE
    ws.Protect Password:=CLAVE, DrawingObjects:=True, Contents:=True, Scenarios:=True, _
               UserInterfaceOnly:=True, AllowFormattingColumns:=True, AllowFiltering:=True
End Sub

Private Sub Desproteger(ws As Worksheet)
    On Error Resume Next
    ws.Unprotect Password:=CLAVE
End Sub

Private Sub ProtegerTodas()
    Dim ws As Worksheet
    On Error Resume Next
    For Each ws In ThisWorkbook.Worksheets
        Proteger ws
    Next ws
End Sub

Private Sub QuitarFiltros(ws As Worksheet)
    On Error Resume Next
    If ws.FilterMode Then ws.ShowAllData
End Sub

Private Sub AplicarFiltro(ws As Worksheet, ByVal nCols As Long)
    Dim u As Long
    On Error Resume Next
    If ws.Name = H_INC And nCols < NC_INC_EXT Then nCols = NC_INC_EXT      ' v6.5: el filtro de INCIDENCIAS incluye las columnas para Garantías (V:Z)
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    u = UltimaFila(ws)
    If u < FILA_INI Then u = FILA_INI
    ws.Range(ws.Cells(FILA_CAB, 1), ws.Cells(u, nCols)).AutoFilter
End Sub

Private Function UltimaFila(ws As Worksheet) As Long
    Dim u As Long
    u = ws.Cells(ws.Rows.Count, C_FOLIO).End(xlUp).Row
    If u < FILA_INI Then u = FILA_INI - 1
    UltimaFila = u
End Function

Private Function NumFilas(ws As Worksheet) As Long
    NumFilas = UltimaFila(ws) - FILA_INI + 1
End Function

' Diccionario con los folios (normalizados) de una hoja de datos
Private Function DicFolios(ws As Worksheet) As Object
    Dim d As Object, v As Variant, n As Long, r As Long, k As String
    Set d = NuevoDic()
    n = NumFilas(ws)
    If n > 0 Then
        v = LeerColumna(ws, C_FOLIO, FILA_INI, FILA_INI + n - 1)
        For r = 1 To n
            k = KeyFolio(v(r, 1))
            If k <> "" Then
                If Not d.Exists(k) Then d.Add k, r
            End If
        Next r
    End If
    Set DicFolios = d
End Function

'==============================================================================
' UTILIDADES · LECTURA Y ESCRITURA (en tramos, sin fórmulas accidentales)
'==============================================================================
' Lee el bloque de datos como arreglo 2D (siempre 2D, aunque sea 1 fila); Value2: sin conversiones de fecha
Private Function Leer(ws As Worksheet, ByVal nCols As Long) As Variant
    Dim n As Long, t() As Variant
    n = NumFilas(ws)
    If n <= 0 Then
        Leer = Empty
    ElseIf n = 1 And nCols = 1 Then
        ReDim t(1 To 1, 1 To 1)
        t(1, 1) = ws.Cells(FILA_INI, 1).Value2
        Leer = t
    Else
        Leer = ws.Cells(FILA_INI, 1).Resize(n, nCols).Value2
    End If
End Function

' Lee una columna como arreglo 2D (n x 1), aunque sea una sola fila
Private Function LeerColumna(ws As Worksheet, ByVal col As Long, ByVal f1 As Long, ByVal f2 As Long) As Variant
    Dim t() As Variant
    If f2 < f1 Then
        LeerColumna = Empty
    ElseIf f2 = f1 Then
        ReDim t(1 To 1, 1 To 1)
        t(1, 1) = ws.Cells(f1, col).Value2
        LeerColumna = t
    Else
        LeerColumna = ws.Range(ws.Cells(f1, col), ws.Cells(f2, col)).Value2
    End If
End Function

' Limpia la zona de datos y escribe el arreglo (nFil puede ser 0). La hoja debe estar desprotegida.
Private Sub Escribir(ws As Worksheet, datos As Variant, ByVal nFil As Long, ByVal nCols As Long)
    Dim u As Long
    QuitarFiltros ws
    u = UltimaFila(ws)
    If u >= FILA_INI Then ws.Range(ws.Cells(FILA_INI, 1), ws.Cells(u, nCols)).ClearContents
    If nFil > 0 Then EscribirBloques ws, FILA_INI, datos, nFil, nCols
    AplicarFiltro ws, nCols
End Sub

' Escribe un arreglo en tramos de TRAMO filas (evita "Out of memory" en Excel de 32 bits)
Private Sub EscribirBloques(ws As Worksheet, ByVal filaDestino As Long, datos As Variant, ByVal nFil As Long, ByVal nCols As Long)
    Dim ini As Long, fin As Long, t() As Variant, r As Long, j As Long, v As Variant
    For ini = 1 To nFil Step TRAMO
        fin = ini + TRAMO - 1
        If fin > nFil Then fin = nFil
        ReDim t(1 To fin - ini + 1, 1 To nCols)
        For r = ini To fin
            For j = 1 To nCols
                v = datos(r, j)
                If VarType(v) = vbString Then v = TextoSeguro(CStr(v))
                t(r - ini + 1, j) = v
            Next j
        Next r
        ws.Cells(filaDestino + ini - 1, 1).Resize(fin - ini + 1, nCols).Value2 = t
    Next ini
    Erase t
End Sub

' Evita que Excel convierta un TEXTO en fórmula, número, fecha, booleano o error al escribirlo.
' (Ej.: glosas que empiezan con "=", Docto. "0123", Ref. "12-2024"). El apóstrofe no queda en el valor.
Private Function TextoSeguro(ByVal s As String) As String
    Dim p As String, u As String
    TextoSeguro = s
    If Len(s) = 0 Then Exit Function
    p = Left$(LTrim$(s), 1)
    Select Case p
        Case "=", "+", "-", "@", "'", "#", "%"
            TextoSeguro = "'" & s
            Exit Function
    End Select
    If Len(s) <= 24 Then
        u = UCase$(s)
        If u = "TRUE" Or u = "FALSE" Or Right$(s, 1) = "%" Then
            TextoSeguro = "'" & s
        ElseIf IsNumeric(s) Or IsDate(s) Then
            TextoSeguro = "'" & s
        End If
    End If
End Function

' Última fila con un valor visible en la columna (ignora formatos y fórmulas que devuelven "")
Private Function UltimaConDato(ws As Worksheet, ByVal col As Long) As Long
    Dim c As Range
    On Error Resume Next
    Set c = ws.Columns(col).Find(What:="*", After:=ws.Cells(1, col), LookIn:=xlValues, _
                                 LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If Not c Is Nothing Then UltimaConDato = c.Row
End Function

'==============================================================================
' UTILIDADES · TEXTO, CLAVES Y FORMATOS
'==============================================================================
Private Function Txt(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    Txt = Trim$(CStr(v))
End Function

Private Function Num(ByVal v As Variant) As Double
    If IsError(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If IsNumeric(v) Then Num = CDbl(v)
End Function

' Clave normalizada de folio: 647420, "647420" y " 0647420 " son el mismo folio
Private Function KeyFolio(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbDouble Then
        If v = Int(v) And Abs(v) < 2147483647# Then
            KeyFolio = CStr(CLng(v))
            Exit Function
        End If
    End If
    s = Txt(v)
    If s = "" Then Exit Function
    KeyFolio = UCase$(s)
    If IsNumeric(s) Then
        On Error Resume Next                       ' si no convierte, queda el texto
        KeyFolio = CStr(CDec(s))
        On Error GoTo 0
    End If
End Function

Private Function EsFolioNumerico(ByVal k As String) As Boolean
    EsFolioNumerico = (Len(k) > 0) And Not (k Like "*[!0-9]*")
End Function

' Clave para detectar refoliados: N° de documento + RUT del deudor
Private Function KeyDoc(ByVal docto As Variant, ByVal rut As Variant) As String
    Dim d As String, r As String
    d = KeyFolio(docto)
    r = KeyFolio(rut)
    If d = "" Or r = "" Then Exit Function
    KeyDoc = d & "|" & r
End Function

' Deja solo los dígitos de lo que escribió el usuario ("647.420" -> "647420"; " 0647420 " -> "0647420")
Private Function LimpiarFolio(ByVal s As String) As String
    Dim i As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            LimpiarFolio = LimpiarFolio & ch
        ElseIf ch <> "." And ch <> "," And ch <> " " Then
            LimpiarFolio = s                       ' trae letras u otros signos: se deja tal cual (se rechazará)
            Exit Function
        End If
    Next i
End Function

' Número con separador de miles "." sin depender de la configuración regional del PC
Private Function FmtMiles(ByVal x As Double) As String
    Dim s As String, i As Long, r As String
    s = Format(Abs(x), "0")
    For i = Len(s) To 1 Step -1
        r = Mid$(s, i, 1) & r
        If (Len(s) - i + 1) Mod 3 = 0 And i > 1 Then r = "." & r
    Next i
    If x < 0 Then r = "-" & r
    FmtMiles = r
End Function

Private Function PeriodoActual() As String
    PeriodoActual = Txt(Hoja(H_INICIO).Range(K_PERIODO).Value2)
    If PeriodoActual = "-" Then PeriodoActual = ""
End Function

' "Vigentes_y_Sin_Certificar_Noviembre_2026.xlsx" -> "Noviembre 2026"
Private Function PeriodoDesdeNombre(ByVal nombre As String) As String
    Dim meses As Variant, i As Long, p As Long, s As String, mes As String, anio As String
    meses = Split("Enero|Febrero|Marzo|Abril|Mayo|Junio|Julio|Agosto|Septiembre|Octubre|Noviembre|Diciembre", "|")
    s = UCase$(nombre)
    For i = 0 To 11
        If InStr(1, s, UCase$(meses(i)), vbBinaryCompare) > 0 Then
            mes = meses(i)
            Exit For
        End If
    Next i
    If mes = "" And InStr(1, s, "SETIEMBRE", vbBinaryCompare) > 0 Then mes = "Septiembre"
    If mes = "" Then Exit Function
    For p = 1 To Len(s) - 3
        If Mid$(s, p, 4) Like "20##" Then
            anio = Mid$(s, p, 4)
            Exit For
        End If
    Next p
    If anio <> "" Then PeriodoDesdeNombre = mes & " " & anio
End Function

' Nombre de hoja "10_4959_20261130_063605" -> fecha 30-11-2026 (número de serie; 0 si no hay una fecha válida)
Private Function CorteDesdeNombre(ByVal s As String) As Double
    Dim p As Long, t As String, a As Long, m As Long, d As Long
    For p = 1 To Len(s) - 7
        t = Mid$(s, p, 8)
        If t Like "20######" Then
            a = CLng(Left$(t, 4)): m = CLng(Mid$(t, 5, 2)): d = CLng(Right$(t, 2))
            If m >= 1 And m <= 12 And d >= 1 And d <= 31 Then
                If Day(DateSerial(a, m, d)) = d Then
                    CorteDesdeNombre = CDbl(DateSerial(a, m, d))
                    Exit Function
                End If
            End If
        End If
    Next p
End Function

Private Function NombreMes(ByVal d As Date) As String
    NombreMes = Split("Enero|Febrero|Marzo|Abril|Mayo|Junio|Julio|Agosto|Septiembre|Octubre|Noviembre|Diciembre", "|")(Month(d) - 1) & " " & Year(d)
End Function

' Fecha de corte de la GLOBAL cargada: se guarda en un nombre oculto del libro (no en una celda)
Private Function FechaCorte() As Double
    Dim s As String
    On Error Resume Next
    s = ThisWorkbook.Names(NOMBRE_CORTE).RefersTo      ' "=46356"
    On Error GoTo 0
    If Left$(s, 1) = "=" Then FechaCorte = Val(Mid$(s, 2))
    If FechaCorte = 0 Then FechaCorte = CDbl(Date)     ' sin fecha registrada: se usa la de hoy
End Function

Private Sub GuardarFechaCorte(ByVal d As Double)
    On Error Resume Next
    ThisWorkbook.Names(NOMBRE_CORTE).Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add Name:=NOMBRE_CORTE, RefersTo:="=" & CStr(CLng(d)), Visible:=False
End Sub

' Motivos de baja válidos (ignora tildes y mayúsculas); devuelve "" si no es uno de la lista
Private Function MotivoCanonico(ByVal v As Variant) As String
    Select Case Norm(v)
        Case "COBRO": MotivoCanonico = "COBRO"
        Case "CANJE": MotivoCanonico = "CANJE"
        Case "PRORROGA": MotivoCanonico = "PRÓRROGA"
        Case "DEVOLUCION": MotivoCanonico = "DEVOLUCIÓN"
        Case "REFOLIADO": MotivoCanonico = "REFOLIADO"
        Case "OTRO": MotivoCanonico = "OTRO"
    End Select
End Function

'==============================================================================
' UTILIDADES · DIÁLOGOS (con ganchos para las pruebas automáticas)
'==============================================================================
Private Function Msj(ByVal texto As String, ByVal estilo As Long, ByVal titulo As String) As Long
    gUltimoMensaje = titulo & " | " & texto
    If gModoPrueba Then
        If (estilo And 7) = vbYesNo Then
            If gPruebaRespuesta = 0 Then Msj = vbYes Else Msj = gPruebaRespuesta
        Else
            Msj = vbOK
        End If
    Else
        If Len(texto) > 1000 Then texto = Left$(texto, 997) & "..."     ' MsgBox admite ~1.024 caracteres
        Msj = MsgBox(texto, estilo, titulo)
    End If
End Function

Private Function PedirArchivo() As String
    Dim f As Variant
    If gModoPrueba Then
        PedirArchivo = gPruebaArchivo
        Exit Function
    End If
    f = Application.GetOpenFilename("Archivos Excel o CSV (*.xlsx;*.xlsm;*.xls;*.csv),*.xlsx;*.xlsm;*.xls;*.csv", , _
        "Paso 1 · Selecciona la BASE GLOBAL enviada por Contabilidad")
    If VarType(f) = vbBoolean Then Exit Function
    PedirArchivo = CStr(f)
End Function

Private Function PedirPeriodo(ByVal sugerido As String) As String
    If gModoPrueba Then
        If gPruebaPeriodo = "" Then PedirPeriodo = sugerido Else PedirPeriodo = gPruebaPeriodo
        Exit Function
    End If
    PedirPeriodo = Trim$(InputBox("¿A qué período corresponde esta BASE GLOBAL?" & vbCrLf & vbCrLf & _
        "Lo tomé del nombre del archivo; corrígelo si no corresponde.", "Período de la BASE GLOBAL", sugerido))
End Function

Private Function PedirFolio() As String
    If gModoPrueba Then
        PedirFolio = Trim$(gPruebaTexto)
        Exit Function
    End If
    PedirFolio = Trim$(InputBox("Ingresa el N° de folio:", "Buscar folio"))
End Function

Private Sub Acelerar(ByVal activar As Boolean)
    On Error Resume Next
    With Application
        .ScreenUpdating = Not activar
        .EnableEvents = Not activar
        If activar Then
            .Calculation = xlCalculationManual
            .StatusBar = "Procesando... espera un momento"
            .Cursor = xlWait
        Else
            .Calculation = xlCalculationAutomatic
            .StatusBar = False
            .Cursor = xlDefault
        End If
    End With
End Sub

'==============================================================================
' VELOCIDAD · cronómetro por etapas y respaldo del día
'==============================================================================
Private Sub CronoIniciar()
    mTUlt = Timer: mTSum = 0: mTEtapas = ""
End Sub

' Lo que sigue no cuenta el tiempo que tardó el usuario en contestar una pregunta
Private Sub CronoSaltar()
    mTUlt = Timer
End Sub

Private Sub CronoEtapa(ByVal nombre As String)
    Dim t As Double
    t = Timer - mTUlt
    If t < 0 Then t = t + 86400                              ' pasó la medianoche
    mTSum = mTSum + t
    mTEtapas = mTEtapas & IIf(mTEtapas = "", "", " · ") & nombre & " " & Format(t, "0.0")
    mTUlt = Timer
End Sub

' Texto para el final del mensaje: el tiempo total; si fue lento (más de 8 s), también cuánto tardó cada etapa (para saber qué ajustar)
Private Function CronoTxt() As String
    CronoTxt = "   Tiempo: " & Format(mTSum, "0.0") & " s" & IIf(mTSum > 8, " (" & mTEtapas & ")", "")
End Function

' Respaldo de REGISTRAR y ENTREGAR. Copiar el libro entero (~30 MB) tarda mucho: se guarda el primero de cada día de trabajo
' (desde que se abrió el libro) y ese mismo sirve para los registros siguientes del día. CARGAR GLOBAL, CONSOLIDAR, BAJAS y
' CERRAR MES siguen guardando el suyo cada vez. Para uno en cada registro: RESPALDO_CADA_REGISTRO = True.
Private Function RespaldoDelDia(ByVal motivo As String, ByRef destino As String) As Boolean
    If Not RESPALDO_CADA_REGISTRO And gRespDia = CDbl(Date) And gUltimoRespaldo <> "" Then
        If Dir(gUltimoRespaldo) <> "" Then
            destino = gUltimoRespaldo
            RespaldoDelDia = True
            Exit Function
        End If
    End If
    RespaldoDelDia = Respaldo(motivo, destino)
    If RespaldoDelDia Then gRespDia = CDbl(Date)
End Function

'==============================================================================
' RESPALDO (si no se puede guardar, NO se sigue)
'==============================================================================
Private Function Respaldo(ByVal motivo As String, ByRef destino As String) As Boolean
    Dim carpeta As String, ruta As String, nombre As String, ext As String, p As Long
    On Error GoTo Fallo
    destino = ""
    ruta = ThisWorkbook.Path
    If ruta = "" Or LCase$(Left$(ruta, 4)) = "http" Then
        ' libro sin guardar o en la nube (OneDrive/SharePoint): se usa una carpeta local
        carpeta = Environ$("USERPROFILE") & "\Documents\Respaldos CUSTODIA"
    Else
        carpeta = ruta & "\Respaldos"
    End If
    If Dir(carpeta, vbDirectory) = "" Then MkDir carpeta
    p = InStrRev(ThisWorkbook.Name, ".")
    If p > 0 Then
        nombre = Left$(ThisWorkbook.Name, p - 1)
        ext = Mid$(ThisWorkbook.Name, p)
    Else
        nombre = ThisWorkbook.Name
        ext = ".xlsm"
    End If
    destino = carpeta & "\" & nombre & "_" & Format(Now, "yyyymmdd_hhnnss") & "_" & motivo & ext
    ThisWorkbook.SaveCopyAs destino
    If Dir(destino) = "" Then Err.Raise vbObjectError + 513, , "La copia no quedó en la carpeta de respaldos."
    gUltimoRespaldo = destino
    Respaldo = True
    Exit Function
Fallo:
    Msj "No se pudo guardar el respaldo y por seguridad NO se hizo ningún cambio." & vbCrLf & vbCrLf & _
        "Carpeta: " & carpeta & vbCrLf & "Detalle: (" & Err.Number & ") " & Err.Description & vbCrLf & vbCrLf & _
        "Revisa que el libro esté guardado en una carpeta con permiso de escritura.", vbCritical, "Respaldo · v" & VERSION_MACRO
    destino = ""
End Function

'==============================================================================
' LECTURA DEL ARCHIVO DE CONTABILIDAD (columnas por NOMBRE de encabezado)
'==============================================================================
' Normaliza un encabezado: sin tildes, puntos ni espacios ("F.Término" -> "FTERMINO")
Private Function Norm(ByVal v As Variant) As String
    Dim s As String, i As Long, ch As String, r As String
    s = UCase$(Txt(v))
    s = Replace(s, "Á", "A"): s = Replace(s, "É", "E"): s = Replace(s, "Í", "I")
    s = Replace(s, "Ó", "O"): s = Replace(s, "Ú", "U"): s = Replace(s, "Ü", "U")
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If (ch >= "A" And ch <= "Z") Or (ch >= "0" And ch <= "9") Or ch = "Ñ" Then r = r & ch
    Next i
    Norm = r
End Function

Private Function BuscarCabecera(ws As Worksheet) As Long
    Dim v As Variant, r As Long, c As Long
    v = ws.Range("A1").Resize(30, 60).Value2
    For r = 1 To 30
        For c = 1 To 60
            If Norm(v(r, c)) = "FOLIO" Then
                BuscarCabecera = r
                Exit Function
            End If
        Next c
    Next r
End Function

Private Function MapearColumnas(ws As Worksheet, ByVal filaCab As Long, ByVal ultC As Long, ByRef faltan As String) As Long()
    Dim m() As Long, k As Long, c As Long, cab As Variant, h As String
    ReDim m(1 To NDAT)
    cab = ws.Cells(filaCab, 1).Resize(1, ultC).Value2
    For k = 1 To NDAT
        For c = 1 To ultC
            h = Norm(cab(1, c))
            If h <> "" Then
                If InStr(1, AliasCol(k), "|" & h & "|", vbBinaryCompare) > 0 Then
                    m(k) = c
                    Exit For
                End If
            End If
        Next c
        If m(k) = 0 Then faltan = faltan & "   - " & NombreCol(k) & vbCrLf
    Next k
    MapearColumnas = m
End Function

' Nombres aceptados para cada columna de la BASE GLOBAL (normalizados)
Private Function AliasCol(ByVal k As Long) As String
    Select Case k
        Case 1:  AliasCol = "|CF|CENTROFINANCIERO|"
        Case 2:  AliasCol = "|T|TIPO|TIPODOCUMENTO|TIPODOCTO|"
        Case 3:  AliasCol = "|DOCTO|DOCUMENTO|NDOCTO|NDOCUMENTO|NRODOCTO|NRODOCUMENTO|"
        Case 4:  AliasCol = "|EMISOR|"
        Case 5:  AliasCol = "|RUT|"
        Case 6:  AliasCol = "|DV|"
        Case 7:  AliasCol = "|DEUDORGARANTIA|DEUDOR|"
        Case 8:  AliasCol = "|FINICIO|FECHAINICIO|"
        Case 9:  AliasCol = "|FTERMINO|FECHATERMINO|FVENCIMIENTO|FECHAVENCIMIENTO|"
        Case 10: AliasCol = "|CCOSTO|CENTROCOSTO|CENTRODECOSTO|"
        Case 11: AliasCol = "|GLOSA|"
        Case 12: AliasCol = "|FOLIO|"
        Case 13: AliasCol = "|ES|"
        Case 14: AliasCol = "|REF|REFERENCIA|"
        Case 15: AliasCol = "|MONEDA|"
        Case 16: AliasCol = "|MONTOORIGEN|"
        Case 17: AliasCol = "|MONTOENPESOS|MONTOPESOS|"
    End Select
End Function

Private Function NombreCol(ByVal k As Long) As String
    NombreCol = Split("C.F|T|Docto.|Emisor|R.U.T.|DV|Deudor Garantía|F.Inicio|F.Término|C.Costo|Glosa|Folio|Es|Ref.|Moneda|Monto Origen|Monto en pesos", "|")(k - 1)
End Function
