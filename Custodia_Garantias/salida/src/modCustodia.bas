Attribute VB_Name = "modCustodia"
Option Explicit
'==============================================================================
' CONTROL DE CUSTODIA DE GARANTÍAS · Tesorería SERVIU Metropolitano
' Versión 4.1
'------------------------------------------------------------------------------
' DÍA A DÍA (hoja MOVIMIENTOS): cada correo de Garantías se anota en la bitácora (ingreso, devolución, cobro,
'   prórroga, reingreso). CUSTODIA NO se toca durante el mes: la bitácora registra, revisa y explica.
'   RegistrarMovimientos : revisa y valida la bitácora (botón REVISAR Y REGISTRAR). ResumenMes: la cuenta del mes.
' FIN DE MES (botones de la portada):
'   1) CargarGlobal      : importa la BASE GLOBAL de Contabilidad y la cruza por folio contra CUSTODIA y la bitácora;
'                          arma POR ARQUEAR y BAJAS solo con lo que la bitácora NO explica.
'   2) Arqueo físico     : en POR ARQUEAR se marca la columna RESULTADO (ENCONTRADO / NO ENCONTRADO).
'   3) ConsolidarArqueo  : ENCONTRADO -> se agrega a CUSTODIA; NO ENCONTRADO -> queda en INCIDENCIAS.
'   4) ProcesarBajas     : en BAJAS se elige el motivo de lo que la bitácora no explica y pasa a HISTORIAL BAJAS.
'   5) CerrarMes         : aplica a CUSTODIA / HISTORIAL BAJAS los movimientos firmes de la bitácora y archiva sus filas.
'   +) ImprimirPorArquear: lista de arqueo físico lista para imprimir (Carta horizontal).
'
' Reglas de oro
'   - La GLOBAL nunca se modifica: solo se usa para cruzar.
'   - El cruce es SIEMPRE por folio normalizado (647420 = "647420" = " 0647420 ").
'   - CUSTODIA solo cambia con ConsolidarArqueo, ProcesarBajas y CerrarMes (nunca al registrar un movimiento).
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

Public Const VERSION_MACRO As String = "4.1"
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
Private Const M_TIPO As Long = 2                   '              Tipo (INGRESO / DEVOLUCIÓN / COBRO / PRÓRROGA / REINGRESO / OTRA SALIDA)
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
Private Const MOV_CAB As Long = 12                  ' MOVIMIENTOS: fila de encabezados de la bitácora (el formulario está arriba)
Private Const MOV_INI As Long = 13                  '              primera fila de la bitácora
Private Const FORM_FILA As Long = 6                 '              fila de los campos del formulario
Private Const FORM_DATOS As Long = 7                '              datos de la boleta (se llena solo)
Private Const FORM_MSG As Long = 8                  '              mensaje del formulario
Private Const FILA_MAX_MOV As Long = 6000           '              última fila con validaciones
Private Const TXT_PANEL As String = "Escribe el folio y aquí aparecen los datos de la boleta (emisor, deudor, RUT, monto)."
Private Const TXT_NOEXISTE As String = "No está en CUSTODIA, GLOBAL ni historial: revisa el número"
Private Const K_SIG As String = "B9"                ' INICIO: SIGUIENTE PASO
Private Const K_PASO1 As String = "B14"             '         estado del paso 1 (bajo su botón)
Private Const K_PASO2 As String = "B16"
Private Const K_PASO3 As String = "B18"
Private Const K_PASO4 As String = "B20"
Private Const K_PASO5 As String = "B22"
Private Const H_VENT As String = "VENTANILLA"
Private Const H_PEGAR As String = "PEGAR CORREO"
Private Const V_RUT As String = "B5"                ' VENTANILLA: RUT de la empresa
Private Const V_NOM As String = "B6"                '             quien retira: nombre
Private Const V_RRUT As String = "D6"               '             quien retira: RUT
Private Const V_FECHA As String = "F6"              '             fecha de retiro
Private Const V_MSG As String = "C5"                '             mensaje
Private Const V_INI As Long = 9                     '             primera fila de la lista
Private Const V_MAX As Long = 308                   '             última fila de la lista
Private Const P_TIPO As String = "B5"               ' PEGAR CORREO: tipo (si no es evidente)
Private Const P_NDOC As String = "D5"               '               N° de documento (si la tabla no lo trae)
Private Const P_FECHA As String = "F5"              '               fecha del correo (si la tabla no la trae)
Private Const P_MSG As String = "A6"                '               mensaje
Private Const P_INI As Long = 9                     '               primera fila de la zona de pegado
Private Const P_MAX As Long = 208                   '               última fila de la zona de pegado

' --- Celdas de indicadores en INICIO
Private Const K_PERIODO As String = "B7"
Private Const K_PERIODO_SUB As String = "B8"
Private Const K_GLOBAL As String = "E7"
Private Const K_GLOBAL_SUB As String = "E8"
Private Const K_CUST As String = "H7"
Private Const K_CUST_SUB As String = "H8"
Private Const K_ARQ As String = "K7"
Private Const K_ARQ_SUB As String = "K8"
Private Const K_INC As String = "N7"
Private Const K_INC_SUB As String = "N8"
Private Const K_BAJ As String = "Q7"
Private Const K_BAJ_SUB As String = "Q8"
Private Const K_CUADRA As String = "B10"
Private Const K_CUADRA_OK As String = "Q10"
Private Const K_MOV As String = "H11"             ' línea de estado de la bitácora (portada)

' --- Otras constantes
Private Const NOMBRE_CORTE As String = "FechaCorteGlobal"   ' nombre oculto del libro con la fecha de corte
Private Const VENCIDA_INCLUYE_CORTE As Boolean = True       ' True: F.Término <= corte es VENCIDA; False: solo <
Private Const MAX_FOLIOS_ALERTA As Long = 3                 ' folios que se listan en las alertas de refoliado
Private Const TRAMO As Long = 2000                          ' filas por tramo de escritura
Private Const HOJA_IMPRESION As String = "_IMPRESION"       ' hoja temporal de ImprimirPorArquear
Private Const FILAS_POR_HOJA As Long = 16                   ' estimación de filas por página impresa
Private Const FILAS_AVISO_IMPRESION As Long = 1000          ' sobre esta cantidad se pide confirmar antes de imprimir

' --- Bitácora: estados de un folio, textos y resultados del motor (AnalizarBitacora)
Private Const E_EN As String = "EN"                ' en CUSTODIA, sin movimientos
Private Const E_NUEVO As String = "NUEVO"          ' ingresado en la bitácora (aún no está en CUSTODIA)
Private Const E_PEND As String = "PEND"            ' salida pedida: el documento sigue en la caja
Private Const E_FUERA As String = "FUERA"          ' retirado (con fecha, nombre y RUT)
Private Const E_ADJ As String = "ADJ"              ' antiguo de una prórroga: queda archivado adjunto al nuevo
Private Const E_REING As String = "REING"          ' vuelve a custodia desde el historial
Private Const E_HIST As String = "HIST"            ' salió antes (está en HISTORIAL BAJAS)
Private Const E_NO As String = "NO"                ' no se conoce
Private Const ESTADO_PEND As String = "Pendiente de retiro"
Private Const ESTADO_RET As String = "Retirada"
Private mN As Long                                 ' filas leídas de MOVIMIENTOS
Private mA As Variant                              ' contenido de MOVIMIENTOS (A:O)
Private mRes() As Variant                          ' resultados que van a las columnas K:N
Private mAcc() As String                           ' qué hará CERRAR MES con cada fila (ADD, OUT, PRO, PRL, READD, NADA, ANULADA)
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
Private mSalFila As Object                         ' folio -> fila de la bitácora con su salida (pendiente, retirada o adjunta)
Private mNIng As Long, mNSal As Long, mNPro As Long, mNRei As Long, mNPend As Long, mNRet As Long
Private mNErr As Long, mNAb As Long, mNCerr As Long
Private mMovOk As Long, mMovRev As Long, mMovEsp As Long    ' resultado frente a la GLOBAL
Private mExplIng As Long, mExplSal As Long         ' lo que la bitácora explicó en el último cruce (ingresos / salidas)

' --- Ganchos para el arnés de pruebas automáticas (en uso normal quedan inactivos)
Public gModoPrueba As Boolean          ' True: sin cuadros de diálogo (solo lo activa modPruebas)
Public gPruebaArchivo As String        ' archivo que "elige" el usuario
Public gPruebaPeriodo As String        ' período que "escribe" el usuario ("" = el propuesto)
Public gPruebaTexto As String          ' folio que "escribe" el usuario en BuscarFolio
Public gPruebaRespuesta As Long        ' respuesta a preguntas Sí/No (0 = Sí)
Public gUltimoMensaje As String        ' último mensaje mostrado (para las pruebas)
Public gUltimoRespaldo As String       ' ruta del último respaldo creado
Public gPruebaPdf As String            ' si no está vacío, ImprimirPorArquear exporta a este PDF en vez de abrir la vista previa

'==============================================================================
' APERTURA DEL LIBRO (la llama ThisWorkbook.Workbook_Open)
'==============================================================================
Public Sub AlAbrir()
    On Error Resume Next
    BorrarHojaImpresion                            ' por si una impresión anterior quedó a medias
    ProtegerTodas                                  ' UserInterfaceOnly no se guarda en el archivo: se reaplica
    Application.EnableEvents = True                ' la hoja MOVIMIENTOS usa un evento para mostrar los datos del folio
    Application.StatusBar = False
    Application.Goto Hoja(H_INICIO).Range("A1"), True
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
    Hoja(H_INICIO).Range(K_PERIODO_SUB).Value = "Corte " & Format(corte, "dd-mm-yyyy") & " · cargada " & Format(Now, "dd-mm-yyyy hh:nn")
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
        IIf(mExplIng > 0, "   • Ingresos explicados por la bitácora (no hay que buscarlos): " & mExplIng & vbCrLf, "") & _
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
    Dim entrada As String, k As String, hojas As Variant, i As Long, desdeMov As Boolean
    Dim ws As Worksheet, col As Variant, n As Long, r As Long, fila As Long, nCoin As Long
    Dim msg As String, primera As Range, etapa As String, msgErr As String, numErr As Long

    On Error GoTo Fallo
    etapa = "pidiendo el folio"
    desdeMov = (ActiveSheet.Name = H_MOV)
    entrada = PedirFolio()
    If entrada = "" Then Exit Sub
    k = KeyFolio(LimpiarFolio(entrada))
    If Not EsFolioNumerico(k) Then
        Msj "El folio debe ser un número (por ejemplo 647420).", vbExclamation, "Buscar folio"
        Exit Sub
    End If
    If desdeMov Then                                   ' desde MOVIMIENTOS: el folio pasa al formulario con sus datos
        LlevarAlFormulario k
        Exit Sub
    End If

    hojas = Array(H_CUST, H_ARQ, H_INC, H_BAJ, H_GLOBAL, H_HIST)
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
'==============================================================================
Public Sub ImprimirPorArquear()
    Dim wsA As Worksheet, wsP As Worksheet, rv As Range, ar As Range
    Dim a As Variant, datos() As Variant, sel() As Long, cab As Variant, anchos As Variant
    Dim nTot As Long, n As Long, nMarc As Long, r As Long, i As Long, ri As Long, u As Long, j As Long
    Dim periodo As String, etapa As String, msgErr As String, numErr As Long, paginas As Long
    Dim v As Variant, rutaPdf As String, alertas() As Long, nAl As Long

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

    ' --- Datos de la lista: solo las columnas útiles para buscar el documento
    etapa = "preparando los datos"
    ReDim datos(1 To n, 1 To 10): ReDim alertas(1 To n)
    For i = 1 To n
        ri = sel(i)
        datos(i, 1) = a(ri, C_FOLIO)
        datos(i, 2) = a(ri, C_DOCTO)
        datos(i, 3) = a(ri, 4)                       ' Emisor
        datos(i, 4) = a(ri, 7)                       ' Deudor Garantía
        datos(i, 5) = a(ri, C_FTERM)
        datos(i, 6) = a(ri, C_ES)
        datos(i, 7) = a(ri, C_MONTO)
        If Txt(a(ri, C_ARQ_ALERTA)) <> "" Then
            datos(i, 8) = a(ri, C_ARQ_ALERTA)
            nAl = nAl + 1: alertas(nAl) = i
        End If
        If Txt(a(ri, C_ARQ_OBS)) <> "" Then datos(i, 10) = a(ri, C_ARQ_OBS)
    Next i
    Erase sel
    a = Empty

    ' --- Hoja temporal con el formato de impresión
    etapa = "creando la hoja de impresión"
    Acelerar True
    BorrarHojaImpresion
    Set wsP = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    wsP.Name = HOJA_IMPRESION
    cab = Array("Folio", "Docto.", "Emisor", "Deudor garantía", "F. término", "Es", "Monto en pesos", "Alerta", "Resultado" & vbLf & "E / NE", "Observación")
    anchos = Array(9, 12, 19, 25, 10.5, 4, 14, 30, 10, 17)
    For j = 0 To 9
        wsP.Cells(1, j + 1).Value2 = cab(j)
        wsP.Columns(j + 1).ColumnWidth = anchos(j)
    Next j
    EscribirBloques wsP, 2, datos, n, 10
    Erase datos
    wsP.Range("I2:I" & n + 1).Value2 = vbLf          ' fuerza altura de 2 líneas: espacio para anotar a mano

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
    wsP.Range("A2:B" & n + 1).HorizontalAlignment = xlCenter
    wsP.Range("E2:F" & n + 1).HorizontalAlignment = xlCenter
    wsP.Range("G2:G" & n + 1).HorizontalAlignment = xlRight
    wsP.Range("E2:E" & n + 1).NumberFormat = "dd-mm-yyyy"
    wsP.Range("G2:G" & n + 1).NumberFormat = "#,##0"
    wsP.Range("H2:H" & n + 1).Font.Size = 8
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
        .CenterHeader = "&9" & EscHF("Período: " & periodo & " · Corte " & Format(FechaCorte(), "dd-mm-yyyy") & " · Pendientes: " & FmtMiles(n) & " documentos")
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
' DÍA A DÍA · BITÁCORA DE MOVIMIENTOS (hoja MOVIMIENTOS)
' Cada correo de Garantías se anota en una fila: INGRESO, DEVOLUCIÓN, COBRO, PRÓRROGA, REINGRESO u OTRA SALIDA.
' CUSTODIA NO se toca durante el mes: la bitácora solo registra, revisa y explica. CERRAR MES (paso 5 de la
' portada) aplica los movimientos firmes a CUSTODIA / HISTORIAL BAJAS y archiva las filas.
' La hoja se revisa completa cada vez (no guarda estados ocultos): corregir = editar o borrar la fila.
'
' Estados de un folio dentro de la bitácora:
'   EN      en CUSTODIA, sin movimientos          NUEVO  ingresado en la bitácora (aún no está en CUSTODIA)
'   PEND    salida pedida, sigue en la caja       FUERA  retirado (con fecha, nombre y RUT)
'   ADJ     antiguo de una prórroga (adjunto)     REING  vuelve a custodia desde el historial
'   HIST    salió antes (HISTORIAL BAJAS)         NO     no se conoce
'==============================================================================
Public Sub RegistrarMovimientos()
    Dim etapa As String, msgErr As String, numErr As Long, cuerpo As String, primeraErr As Long, r As Long
    On Error GoTo Fallo
    etapa = "revisando la hoja MOVIMIENTOS"
    AnalizarBitacora
    If mNAb = 0 Then
        Msj "No hay movimientos abiertos en la hoja MOVIMIENTOS." & vbCrLf & vbCrLf & _
            "Escribe una fila por cada documento que llega de Garantías (primero el Tipo, la fecha y el N° del correo; " & _
            "en las filas siguientes basta el folio) y vuelve a presionar REVISAR Y REGISTRAR.", vbInformation, TIT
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
          "   • Correctas: " & (mNAb - mNErr) & "  (ingresos " & mNIng & " · salidas " & mNSal & " · prórrogas " & mNPro & " · reingresos " & mNRei & ")" & vbCrLf & _
          "   • Con error: " & mNErr & IIf(mNErr > 0, "  (mira la columna Aviso: dice qué corregir)", "") & vbCrLf & _
          "   • Pendientes de retiro (siguen en la caja): " & mNPend & vbCrLf
    If mMovOk + mMovRev + mMovEsp > 0 Then
        cuerpo = cuerpo & vbCrLf & "Frente a la GLOBAL cargada: " & mMovOk & " OK · " & mMovRev & " por revisar · " & mMovEsp & " esperados (posteriores al corte)" & vbCrLf
    End If
    cuerpo = cuerpo & vbCrLf & "CUSTODIA no se modificó: los movimientos se aplican con CERRAR MES (paso 5)."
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

' Tipo de movimiento normalizado (sin tildes, mayúsculas): INGRESO, DEVOLUCION, COBRO, PRORROGA, REINGRESO u OTRA ("" si no se entiende)
Private Function TipoCanon(ByVal v As Variant) As String
    Dim s As String
    s = UCase$(Trim$(Txt(v)))
    s = Replace(s, "Ó", "O"): s = Replace(s, "Í", "I"): s = Replace(s, "Á", "A"): s = Replace(s, "É", "E"): s = Replace(s, "Ú", "U")
    Select Case s
        Case "INGRESO": TipoCanon = "INGRESO"
        Case "DEVOLUCION": TipoCanon = "DEVOLUCION"
        Case "COBRO": TipoCanon = "COBRO"
        Case "PRORROGA": TipoCanon = "PRORROGA"
        Case "REINGRESO": TipoCanon = "REINGRESO"
        Case "OTRA SALIDA", "OTRA", "OTRO": TipoCanon = "OTRA"
    End Select
End Function

Private Function TipoTxt(ByVal t As String) As String
    Select Case t
        Case "INGRESO": TipoTxt = "Ingreso"
        Case "DEVOLUCION": TipoTxt = "Devolución"
        Case "COBRO": TipoTxt = "Cobro"
        Case "PRORROGA": TipoTxt = "Prórroga"
        Case "REINGRESO": TipoTxt = "Reingreso"
        Case Else: TipoTxt = "Otra salida"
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
    TextoSalidaHist = " (salió el " & Format(Num(wsH.Cells(fila, C_HIST_FBAJA).Value2), "dd-mm-yyyy") & ", motivo " & Txt(wsH.Cells(fila, C_HIST_MOTIVO).Value2) & ")"
End Function

' Estado del folio en este momento del recorrido de la bitácora
Private Function EstadoDe(ByVal k As String, dC As Object, dH As Object) As String
    If mEF.Exists(k) Then
        EstadoDe = CStr(mEF(k))
    ElseIf dC.Exists(k) Then
        EstadoDe = E_EN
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

' Revisa TODA la hoja MOVIMIENTOS (sin modificar nada): valida cada fila abierta en orden, sigue el estado de cada folio y deja
' los resultados en las variables mRes (columnas K:N), mAcc (qué haría CERRAR MES), mEF (estado final por folio), contadores, etc.
Private Sub AnalizarBitacora()
    Dim wsM As Worksheet, wsC As Worksheet, wsH As Worksheet, wsG As Worksheet
    Dim dC As Object, dH As Object, dG As Object, dSal As Object, dIng As Object
    Dim r As Long, j As Long, filaHoja As Long, idx As Long, nF As Long, c1 As Long, c2 As Long, codAnt As Long
    Dim k As String, kr As String, tipo As String, e As String, aviso As String, est As String, glo As String, falta As String
    Dim cur As String, cur2 As String, nuevoEst As String, accion As String, rutF As String, glo2 As String
    Dim f As Double, fr As Double, ok As Boolean, hoy As Double, corte As Double, hayG As Boolean

    Set mEF = NuevoDic(): Set mBase = NuevoDic(): Set mFF = NuevoDic()
    Set dSal = NuevoDic(): Set dIng = NuevoDic()
    Set mSalFila = dSal                                      ' folio -> fila de la bitácora con su salida (la usan el formulario y la ventanilla)
    mNIng = 0: mNSal = 0: mNPro = 0: mNRei = 0: mNPend = 0: mNRet = 0: mNErr = 0: mNAb = 0: mNCerr = 0
    mMovOk = 0: mMovRev = 0: mMovEsp = 0
    Set wsM = Hoja(H_MOV): Set wsC = Hoja(H_CUST): Set wsH = Hoja(H_HIST): Set wsG = Hoja(H_GLOBAL)
    mN = UltimaFilaDatos(wsM, M_OBS, MOV_INI) - MOV_INI + 1
    If mN <= 0 Then
        mN = 0
        Exit Sub
    End If
    mA = wsM.Cells(MOV_INI, 1).Resize(mN, NC_MOV).Value2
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
                e = "Falta el Tipo o no es de la lista (INGRESO, DEVOLUCIÓN, COBRO, PRÓRROGA, REINGRESO, OTRA SALIDA)."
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
                    e = "En OTRA SALIDA escribe el motivo en Observación."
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
                            nuevoEst = E_NUEVO: accion = "ADD": est = "Ingresado"
                        Case E_NUEVO, E_REING
                            e = "Este folio ya está registrado como ingreso (fila " & CStr(dIng(k)) & ")."
                        Case E_EN, E_PEND
                            e = "Este folio ya está en CUSTODIA."
                        Case Else
                            e = "Este folio ya salió de custodia" & TextoSalidaHist(k, dH, wsH) & ". Si volvió, usa REINGRESO."
                    End Select

                Case "DEVOLUCION", "COBRO", "OTRA"
                    Select Case cur
                        Case E_EN, E_NUEVO, E_REING
                            nF = 0: falta = ""
                            If Txt(mA(r, M_FRETIRO)) <> "" Then nF = nF + 1 Else falta = "fecha"
                            If Txt(mA(r, M_RETIRA)) <> "" Then nF = nF + 1 Else falta = falta & IIf(falta = "", "", ", ") & "nombre"
                            If Txt(mA(r, M_RETIRARUT)) <> "" Then nF = nF + 1 Else falta = falta & IIf(falta = "", "", ", ") & "RUT"
                            If Txt(mA(r, M_RUTCORREO)) <> "" Then
                                rutF = RutDeFolio(k, dC, dG, wsC, wsG)
                                If rutF <> "" And RutPlano(mA(r, M_RUTCORREO)) <> rutF Then
                                    e = "El RUT del correo no coincide con el del folio (" & rutF & "): revisa que sea la boleta correcta. Si se entrega a otra persona (endoso), borra el RUT del correo y explícalo en Observación."
                                End If
                            End If
                            If e = "" Then
                                If nF = 0 Then
                                    nuevoEst = E_PEND: accion = "": est = ESTADO_PEND
                                ElseIf nF < 3 Then
                                    e = "Para marcarla retirada falta: " & falta & " (si aún no la retiran, deja los tres datos vacíos)."
                                Else
                                    fr = AFecha(mA(r, M_FRETIRO), ok)
                                    If Not ok Then
                                        e = "La fecha de retiro no es válida."
                                    ElseIf fr > hoy Then
                                        e = "La fecha de retiro está en el futuro: revísala."
                                    Else
                                        nuevoEst = E_FUERA: accion = "OUT": est = ESTADO_RET
                                        If fr < f Then aviso = "La fecha de retiro es anterior a la del documento: revísala."
                                        If Not RutValido(RutPlano(mA(r, M_RETIRARUT))) Then
                                            aviso = aviso & IIf(aviso = "", "", " ") & "El RUT de quien retira no tiene un dígito verificador válido: revísalo."
                                        End If
                                    End If
                                End If
                            End If
                        Case E_PEND
                            e = "Este folio ya tiene una salida registrada (fila " & CStr(dSal(k)) & ") que aún no se retira."
                        Case E_NO
                            e = "Este folio no está en CUSTODIA ni en el historial: revisa el número."
                        Case E_ADJ
                            e = "Este folio quedó adjunto a una prórroga (fila " & CStr(dSal(k)) & ")."
                        Case E_FUERA
                            e = "Este folio ya fue retirado (fila " & CStr(dSal(k)) & "). Si volvió, usa REINGRESO."
                        Case Else
                            e = "Este folio ya salió de custodia" & TextoSalidaHist(k, dH, wsH) & ". Si volvió, usa REINGRESO."
                    End Select

                Case "PRORROGA"
                    cur2 = EstadoDe(kr, dC, dH)
                    If cur2 <> E_EN And cur2 <> E_NUEVO Then
                        e = "El folio antiguo " & kr & " no está disponible en custodia o ya tiene otro movimiento."
                    ElseIf cur = E_NO Then
                        nuevoEst = E_NUEVO: accion = "PRO": est = "Prórroga: nuevo vigente, antiguo adjunto"
                    ElseIf cur = E_EN Or cur = E_NUEVO Then
                        nuevoEst = cur: accion = "PRL": est = "Prórroga: nuevo vigente, antiguo adjunto"
                        aviso = "El folio nuevo ya estaba en custodia: solo se enlaza el antiguo."
                    Else
                        e = "El folio nuevo ya tiene otro movimiento o salió de custodia" & TextoSalidaHist(k, dH, wsH) & "."
                    End If

                Case "REINGRESO"
                    Select Case cur
                        Case E_HIST
                            nuevoEst = E_REING: accion = "READD": est = "Reingresada"
                        Case E_FUERA
                            nuevoEst = E_EN: accion = "NADA": est = "Reingresada"
                            idx = CLng(dSal(k)) - MOV_INI + 1
                            mAcc(idx) = "ANULADA": mPar(idx) = r: mPar(r) = idx
                            mRes(idx, 1) = "Retirada · luego reingresó"
                            mRes(idx, 4) = "Sin efecto (la salida se anuló con el reingreso)"
                            codAnt = mCod(idx)
                            If codAnt = 1 Then mMovOk = mMovOk - 1
                            If codAnt = 2 Then mMovRev = mMovRev - 1
                            If codAnt = 3 Then mMovEsp = mMovEsp - 1
                            mCod(idx) = 0
                            mNRet = mNRet - 1
                        Case E_EN
                            nuevoEst = E_EN: accion = "NADA": est = "Reingresada"
                            aviso = "No había una salida registrada de este folio: se anota igual."
                        Case E_PEND
                            e = "Esa salida aún no se retira, así que no hay nada que reingresar (si ya no corresponde, borra esa fila)."
                        Case E_NUEVO, E_REING
                            e = "Este folio ya está en custodia por un ingreso de la bitácora."
                        Case E_ADJ
                            e = "Este folio quedó adjunto a una prórroga: no se reingresa."
                        Case Else
                            e = "Este folio no existe en CUSTODIA ni en el historial. Si es nuevo, usa INGRESO."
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
                    If nuevoEst = E_PEND Or nuevoEst = E_FUERA Then dSal(k) = filaHoja
                    If nuevoEst = E_NUEVO Or nuevoEst = E_REING Then dIng(k) = filaHoja
                End If
                If tipo = "PRORROGA" Then
                    mEF(kr) = E_ADJ: mFF(kr) = f: dSal(kr) = filaHoja
                End If
                mAcc(r) = accion
                Select Case tipo
                    Case "INGRESO": mNIng = mNIng + 1
                    Case "PRORROGA": mNPro = mNPro + 1
                    Case "REINGRESO": mNRei = mNRei + 1
                    Case Else: mNSal = mNSal + 1
                End Select
                If est = ESTADO_PEND Then mNPend = mNPend + 1
                If est = ESTADO_RET Then mNRet = mNRet + 1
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
    hojas = Array(H_CUST, H_GLOBAL, H_HIST)
    sufijos = Array("", " · aún no está en CUSTODIA (datos de la GLOBAL)", " · ya salió de custodia")
    For i = 0 To 2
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

' Línea de la portada con el estado de la bitácora (se pinta según haya errores, por revisar o esperados)
Private Sub ActualizarLineaMov()
    Dim wsI As Worksheet, s As String
    On Error Resume Next
    Set wsI = Hoja(H_INICIO)
    If mNAb = 0 Then
        s = "Aquí se registra el día a día: cada correo de Garantías (ingreso, devolución, cobro, prórroga, reingreso). " & _
            "Presiona el botón, llena el formulario y agrega. CUSTODIA no cambia hasta CERRAR MES (paso 5)."
    Else
        s = "Movimientos abiertos: " & mNIng & " ingreso(s) · " & mNSal & " salida(s) (" & mNPend & " pendientes de retiro) · " & _
            mNPro & " prórroga(s) · " & mNRei & " reingreso(s)" & IIf(mNErr > 0, "   |   ATENCIÓN: " & mNErr & " con error", "") & _
            IIf(mMovOk + mMovRev + mMovEsp > 0, "   |   frente a la GLOBAL: " & mMovOk & " OK · " & mMovRev & " por revisar · " & mMovEsp & " esperados", "")
    End If
    Desproteger wsI
    With wsI.Range(K_MOV)
        .Value = s
        If mNAb = 0 Then
            .MergeArea.Interior.Color = RGB(247, 249, 252)
            .MergeArea.Font.Color = RGB(31, 56, 100)
        ElseIf mNErr > 0 Or mMovRev > 0 Then
            .MergeArea.Interior.Color = RGB(252, 228, 228)
            .MergeArea.Font.Color = RGB(156, 0, 6)
        ElseIf mMovEsp > 0 Or mNPend > 0 Then
            .MergeArea.Interior.Color = RGB(255, 242, 204)
            .MergeArea.Font.Color = RGB(156, 87, 0)
        Else
            .MergeArea.Interior.Color = RGB(226, 239, 218)
            .MergeArea.Font.Color = RGB(55, 86, 35)
        End If
    End With
    Proteger wsI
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
' RESUMEN DEL MES (botón de la hoja MOVIMIENTOS): la cuenta completa, sin modificar nada
'   CUSTODIA (foto del último arqueo) + ingresos + reingresos - retiradas - adjuntos = lo que hay en la caja según la bitácora
'   y, con la GLOBAL cargada, lo que Contabilidad debería informar al corte frente a lo que informa.
'==============================================================================
Public Sub ResumenMes()
    Dim etapa As String, msgErr As String, numErr As Long, s As String
    Dim k As Variant, b0 As String, fin As String, f As Double, corte As Double, hayG As Boolean
    Dim s0 As Long, nIng As Long, nRei As Long, nRet As Long, nAdj As Long, nPend As Long
    Dim gx As Long, bx As Long, dif As Long, nG As Long, esperado As Long
    On Error GoTo Fallo
    etapa = "revisando la bitácora"
    AnalizarBitacora
    s0 = NumFilas(Hoja(H_CUST))
    nG = NumFilas(Hoja(H_GLOBAL))
    hayG = (nG > 0)
    corte = FechaCorte()
    For Each k In mEF.Keys
        b0 = CStr(mBase(k)): fin = CStr(mEF(k)): f = CDbl(mFF(k))
        If b0 = E_NO And fin = E_NUEVO Then nIng = nIng + 1
        If b0 = E_HIST And fin = E_REING Then nRei = nRei + 1
        If b0 = E_EN And fin = E_FUERA Then nRet = nRet + 1
        If b0 = E_EN And fin = E_ADJ Then nAdj = nAdj + 1
        If fin = E_PEND Then nPend = nPend + 1
        bx = IIf(b0 = E_EN, 1, 0)
        Select Case fin
            Case E_NUEVO, E_REING
                gx = IIf(f <= corte, 1, 0)
            Case E_PEND, E_FUERA, E_ADJ
                gx = IIf(f <= corte, 0, 1)
            Case Else
                gx = 1
        End Select
        dif = dif + gx - bx
    Next k
    esperado = s0 + dif
    s = "RESUMEN DEL MES (movimientos abiertos)" & vbCrLf & vbCrLf & _
        "   En CUSTODIA (foto del último arqueo):  " & FmtMiles(s0) & vbCrLf & _
        "   + Ingresos:  " & nIng & "      + Reingresos:  " & nRei & vbCrLf & _
        "   - Retiradas (devolución / cobro / otra):  " & nRet & vbCrLf & _
        "   - Prórrogas (el antiguo queda adjunto):  " & nAdj & vbCrLf & _
        "   = En la caja según la bitácora:  " & FmtMiles(s0 + nIng + nRei - nRet - nAdj) & "   (incluye " & nPend & " pendientes de retiro)" & vbCrLf
    If hayG Then
        s = s & vbCrLf & "Frente a la GLOBAL del corte " & Format(corte, "dd-mm-yyyy") & ":" & vbCrLf & _
            "   Contabilidad informa:  " & FmtMiles(nG) & vbCrLf & _
            "   Debería informar (CUSTODIA + bitácora):  " & FmtMiles(esperado) & vbCrLf & _
            "   Diferencia sin explicar:  " & FmtMiles(nG - esperado) & IIf(nG = esperado, "   (cuadra)", "   (son las incidencias reales)") & vbCrLf
    Else
        s = s & vbCrLf & "Aún no hay GLOBAL cargada: la comparación con Contabilidad se hace en el paso 1."
    End If
    If mNErr > 0 Then s = s & vbCrLf & "ATENCIÓN: " & mNErr & " fila(s) con error no entran en la cuenta."
    Msj s, vbInformation, "Resumen del mes · v" & VERSION_MACRO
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
'   (un ingreso necesita que la GLOBAL lo informe, porque de ahí salen sus datos).
'   Queda abierto para el mes siguiente: lo pendiente de retiro, lo posterior al corte y lo que aún no se puede aplicar.
'==============================================================================
Public Sub CerrarMes()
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
        Msj "Primero carga la GLOBAL del mes (paso 1): el cierre necesita su fecha de corte y los datos de los ingresos.", vbExclamation, TIT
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
            Case "OUT"
                If mFecha(r) <= corte And (dC.Exists(k) Or dAddOk.Exists(k)) Then aplicar(r) = True
            Case "PRO", "PRL"
                okNuevo = False
                If mAcc(r) = "PRO" Then
                    okNuevo = dG.Exists(k)
                Else
                    okNuevo = (dC.Exists(k) Or dAddOk.Exists(k))
                End If
                okAnt = (dC.Exists(kr) Or dAddOk.Exists(kr))
                If mFecha(r) <= corte And okNuevo And okAnt Then aplicar(r) = True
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
                Case "OUT": nOut = nOut + 1
                Case "PRO", "PRL": nPro = nPro + 1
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
           "   • Ingresos a CUSTODIA: " & nIng & IIf(nRea > 0, "  (+ " & nRea & " reingresos)", "") & vbCrLf & _
           "   • Retiradas al HISTORIAL BAJAS: " & nOut & vbCrLf & _
           "   • Prórrogas: " & nPro & vbCrLf & _
           "   • Sin efecto sobre CUSTODIA (reingresos que anulan una salida): " & nNada & vbCrLf & vbCrLf & _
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
            If mAcc(r) = "OUT" Or mAcc(r) = "PRO" Or mAcc(r) = "PRL" Then
                If mAcc(r) = "OUT" Then ks = mFol(r) Else ks = mAnt(r)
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
                If mAcc(r) = "OUT" Then
                    fb = AFecha(mA(r, M_FRETIRO), ok)
                    hist(nHist, C_HIST_FBAJA) = fb
                    hist(nHist, C_HIST_PERBAJA) = NombreMes(CDate(fb))
                    hist(nHist, C_HIST_MOTIVO) = MotivoDeTipo(mTip(r))
                    hist(nHist, C_HIST_OBS) = ObsSalida(r)
                Else
                    hist(nHist, C_HIST_FBAJA) = mFecha(r)
                    hist(nHist, C_HIST_PERBAJA) = NombreMes(CDate(mFecha(r)))
                    hist(nHist, C_HIST_MOTIVO) = "PRÓRROGA"
                    hist(nHist, C_HIST_OBS) = "Prórroga N° " & Txt(mA(r, M_NDOC)) & ": queda archivado adjunto al folio " & mFol(r) & _
                        IIf(Txt(mA(r, M_OBS)) <> "", " · " & Txt(mA(r, M_OBS)), "")
                End If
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
    ActualizarIndicadores
    Acelerar False

    Msj "Mes cerrado:" & vbCrLf & vbCrLf & _
        "   • Boletas agregadas a CUSTODIA: " & (nAdd - nQuitN) & vbCrLf & _
        "   • Boletas que salieron de CUSTODIA: " & nQuitC & vbCrLf & _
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
        s = "INGRESO por prórroga N° " & Txt(mA(r, M_NDOC)) & " · reemplaza al folio " & mAnt(r)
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
' FORMULARIO DE MOVIMIENTOS (arriba de la hoja MOVIMIENTOS)
' La bitácora (abajo) es solo de lectura: todo entra por el formulario, por PEGAR CORREO o por VENTANILLA.
' Cada movimiento se agrega a la bitácora y el motor lo revisa; si hay error se deshace y el motivo queda en el formulario.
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

' Mensaje del formulario (nivel 0 = neutro, 1 = bien, 2 = error)
Private Sub MensajeForm(ByVal texto As String, ByVal nivel As Long)
    PonerTexto Hoja(H_MOV), "A" & FORM_MSG, texto, nivel
End Sub

' Última fila de la bitácora donde aparece el folio (0 si no está)
Private Function FilaEnBitacora(ws As Worksheet, ByVal k As String) As Long
    Dim n As Long, v As Variant, r As Long
    n = UltimaFilaDatos(ws, M_OBS, MOV_INI) - MOV_INI + 1
    If n <= 0 Then Exit Function
    v = LeerColumna(ws, M_FOLIO, MOV_INI, MOV_INI + n - 1)
    For r = n To 1 Step -1
        If KeyFolio(v(r, 1)) = k Then
            FilaEnBitacora = MOV_INI + r - 1
            Exit Function
        End If
    Next r
End Function

' Muestra bajo el formulario los datos de la boleta (y del antiguo, si es prórroga) y si ya tiene un movimiento en la bitácora
Private Sub ActualizarPanelForm()
    Dim ws As Worksheet, k As String, kr As String, s As String, fila As Long, d As String
    Set ws = Hoja(H_MOV)
    k = KeyFolio(ws.Cells(FORM_FILA, M_FOLIO).Value2)
    kr = KeyFolio(ws.Cells(FORM_FILA, M_REEMPLAZA).Value2)
    If k = "" Then
        s = TXT_PANEL
    Else
        d = DatosDeFolio(k)
        If d = TXT_NOEXISTE And TipoCanon(ws.Cells(FORM_FILA, M_TIPO).Value2) = "INGRESO" Then
            d = "folio nuevo: aún no está en CUSTODIA ni en la GLOBAL (sus datos llegan con la GLOBAL)"
        End If
        s = "Boleta: " & d
        fila = FilaEnBitacora(ws, k)
        If fila > 0 Then
            s = s & "   |   YA TIENE UN MOVIMIENTO en la bitácora (fila " & fila & ": " & Txt(ws.Cells(fila, M_TIPO).Value2) & " - " & Txt(ws.Cells(fila, M_ESTADO).Value2) & ")"
        End If
        If kr <> "" Then s = s & "   |   Antiguo " & kr & ": " & DatosDeFolio(kr)
    End If
    PonerTexto ws, "A" & FORM_DATOS, s, 0
End Sub

' La llama la hoja MOVIMIENTOS (Worksheet_Change): al escribir o pegar el folio, muestra los datos al instante
Public Sub FolioCambio(ByVal Target As Range)
    Dim ws As Worksheet, rng As Range
    On Error GoTo Salida
    Set ws = Hoja(H_MOV)
    Set rng = Application.Intersect(Target, ws.Range(ws.Cells(FORM_FILA, M_TIPO), ws.Cells(FORM_FILA, M_REEMPLAZA)))
    If rng Is Nothing Then Exit Sub
    Application.EnableEvents = False
    ActualizarPanelForm
    If Not Application.Intersect(Target, ws.Cells(FORM_FILA, M_TIPO)) Is Nothing Then MensajeForm HintTipo(TipoCanon(ws.Cells(FORM_FILA, M_TIPO).Value2)), 0
Salida:
    On Error Resume Next
    Application.EnableEvents = True
End Sub

' Botón TRAER DATOS (por si los eventos de Excel están apagados): muestra los datos del folio escrito en el formulario
Public Sub TraerDatos()
    On Error GoTo Fallo
    ActualizarPanelForm
    Exit Sub
Fallo:
    Msj "No pude traer los datos." & vbCrLf & "Detalle: " & Err.Description, vbExclamation, "Error · v" & VERSION_MACRO
End Sub

' Deja el formulario en blanco
Public Sub LimpiarFormulario()
    Dim ws As Worksheet
    On Error GoTo Fallo
    Set ws = Hoja(H_MOV)
    Application.EnableEvents = False
    Desproteger ws
    ws.Range(ws.Cells(FORM_FILA, 1), ws.Cells(FORM_FILA, M_OBS)).ClearContents
    Proteger ws
    Application.EnableEvents = True
    PonerTexto ws, "A" & FORM_DATOS, TXT_PANEL, 0
    MensajeForm "Formulario limpio.", 0
    ws.Cells(FORM_FILA, M_TIPO).Select
    Exit Sub
Fallo:
    On Error Resume Next
    Application.EnableEvents = True
    ProtegerTodas
    Msj "No pude limpiar el formulario." & vbCrLf & "Detalle: " & Err.Description, vbExclamation, "Error · v" & VERSION_MACRO
End Sub

' Valor listo para escribir en una celda: el texto se protege para que Excel no lo convierta
Private Function ValCelda(ByVal v As Variant) As Variant
    If VarType(v) = vbString Then
        ValCelda = TextoSeguro(Trim$(CStr(v)))
    Else
        ValCelda = v
    End If
End Function

' Botón AGREGAR A LA BITÁCORA: pasa el formulario a la bitácora, lo revisa y, si hay error, lo deshace
Public Sub AgregarMovimiento()
    Dim ws As Worksheet, v As Variant, tipo As String, k As String, fila As Long, idx As Long, j As Long
    Dim viejo(1 To 4) As Variant, completar As Boolean, errTxt As String, aviso As String, estado As String
    Dim etapa As String, msgErr As String, numErr As Long

    On Error GoTo Fallo
    etapa = "leyendo el formulario"
    Set ws = Hoja(H_MOV)
    v = ws.Range(ws.Cells(FORM_FILA, 1), ws.Cells(FORM_FILA, M_OBS)).Value2
    tipo = TipoCanon(v(1, M_TIPO))
    k = KeyFolio(v(1, M_FOLIO))
    If tipo = "" Then
        MensajeForm "Falta el Tipo (elígelo de la lista).", 2
        Exit Sub
    End If
    If Not EsFolioNumerico(k) Then
        MensajeForm "Falta el Folio o no es un número.", 2
        Exit Sub
    End If

    etapa = "revisando la bitácora"
    AnalizarBitacora
    If tipo = "DEVOLUCION" Or tipo = "COBRO" Or tipo = "OTRA" Then      ' ¿ya estaba registrada y ahora se anota el retiro?
        If mEF.Exists(k) Then
            If CStr(mEF(k)) = E_PEND Then completar = True
        End If
    End If

    etapa = "agregando a la bitácora"
    Application.EnableEvents = False
    Desproteger ws
    If completar Then
        fila = CLng(mSalFila(k))
        For j = 1 To 4: viejo(j) = ws.Cells(fila, M_FRETIRO + j - 1).Value2: Next j
        ws.Cells(fila, M_FRETIRO).Value2 = ValCelda(v(1, M_FRETIRO))
        ws.Cells(fila, M_RETIRA).Value2 = ValCelda(v(1, M_RETIRA))
        ws.Cells(fila, M_RETIRARUT).Value2 = ValCelda(v(1, M_RETIRARUT))
        If Txt(v(1, M_OBS)) <> "" Then
            ws.Cells(fila, M_OBS).Value2 = TextoSeguro(Txt(viejo(4)) & IIf(Txt(viejo(4)) <> "", " · ", "") & Txt(v(1, M_OBS)))
        End If
    Else
        fila = UltimaFilaDatos(ws, M_OBS, MOV_INI) + 1
        If fila > FILA_MAX_MOV Then Err.Raise vbObjectError + 6, , "La bitácora llegó a su límite de filas (" & (FILA_MAX_MOV - MOV_INI + 1) & ")."
        For j = 1 To M_OBS
            ws.Cells(fila, j).Value2 = ValCelda(v(1, j))
        Next j
    End If

    etapa = "validando el movimiento"
    AnalizarBitacora
    idx = fila - MOV_INI + 1
    If CStr(mRes(idx, 1)) = "ERROR" Then
        errTxt = CStr(mRes(idx, 2))
        If completar Then
            For j = 1 To 4: ws.Cells(fila, M_FRETIRO + j - 1).Value2 = viejo(j): Next j
        Else
            ws.Range(ws.Cells(fila, 1), ws.Cells(fila, NC_MOV)).ClearContents
        End If
        Proteger ws
        Application.EnableEvents = True
        MensajeForm "NO se agregó: " & errTxt, 2
    Else
        estado = CStr(mRes(idx, 1)): aviso = CStr(mRes(idx, 2))
        etapa = "mostrando el resultado"
        EscribirBitacora
        ActualizarLineaMov
        Desproteger ws
        ws.Range(ws.Cells(FORM_FILA, M_FOLIO), ws.Cells(FORM_FILA, M_OBS)).ClearContents    ' se conservan Fecha, Tipo y N° para el siguiente folio del mismo correo
        Proteger ws
        Application.EnableEvents = True
        PonerTexto ws, "A" & FORM_DATOS, TXT_PANEL, 0
        MensajeForm "Listo: " & TipoTxt(tipo) & " · folio " & k & " · " & estado & IIf(completar, " (se anotó el retiro de la salida que estaba pendiente)", "") & _
                    IIf(aviso <> "", "   |   Aviso: " & aviso, "") & "   |   Siguiente folio del mismo correo: escríbelo y vuelve a agregar.", IIf(aviso <> "", 0, 1)
        ws.Cells(FORM_FILA, M_FOLIO).Select
    End If
    Exit Sub

Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    Application.EnableEvents = True
    ProtegerTodas
    Msj "No se pudo agregar el movimiento." & vbCrLf & vbCrLf & "Paso en que falló: " & etapa & vbCrLf & _
        "Detalle: (" & numErr & ") " & msgErr & vbCrLf & vbCrLf & "Revisa la bitácora: si quedó una fila a medias, anúlala con ANULAR FILA.", vbCritical, "Error · v" & VERSION_MACRO
End Sub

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
    MensajeForm "Fila anulada.", 0
    Exit Sub
Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    Application.EnableEvents = True
    ProtegerTodas
    Msj "No se pudo anular la fila." & vbCrLf & vbCrLf & "Paso en que falló: " & etapa & vbCrLf & "Detalle: (" & numErr & ") " & msgErr, vbCritical, "Error · v" & VERSION_MACRO
End Sub

' BUSCAR FOLIO desde MOVIMIENTOS: deja el folio en el formulario con sus datos
Private Sub LlevarAlFormulario(ByVal k As String)
    Dim ws As Worksheet
    Set ws = Hoja(H_MOV)
    Application.EnableEvents = False
    Desproteger ws
    ws.Cells(FORM_FILA, M_FOLIO).Value2 = CDbl(k)
    Proteger ws
    Application.EnableEvents = True
    ActualizarPanelForm
    MensajeForm "Folio " & k & " en el formulario: completa lo que falta y presiona AGREGAR A LA BITÁCORA.", 0
    ws.Cells(FORM_FILA, M_TIPO).Select
End Sub

' Botón de la portada: lleva al formulario de la hoja MOVIMIENTOS
Public Sub IrMovimientos()
    On Error GoTo Fallo
    Application.Goto Hoja(H_MOV).Range("A1"), True
    Hoja(H_MOV).Cells(FORM_FILA, M_TIPO).Select
    Exit Sub
Fallo:
    Msj "No pude abrir la hoja MOVIMIENTOS." & vbCrLf & "Detalle: " & Err.Description, vbExclamation, "Error · v" & VERSION_MACRO
End Sub

Public Sub IrVentanilla()
    IrA H_VENT
End Sub

Public Sub IrPegarCorreo()
    IrA H_PEGAR
End Sub


'==============================================================================
' PORTADA: estado de cada paso y SIGUIENTE PASO (se actualiza solo cada vez que cambia algo)
'==============================================================================
Private Sub PonerPaso(wsI As Worksheet, ByVal celda As String, ByVal texto As String, ByVal nivel As Long)
    With wsI.Range(celda)
        .Value = texto
        Select Case nivel
            Case 1
                .Font.Color = RGB(55, 86, 35)             ' listo
            Case 2
                .Font.Color = RGB(156, 87, 0)             ' pendiente
            Case Else
                .Font.Color = RGB(128, 128, 128)          ' en espera
        End Select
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
        PonerPaso wsI, K_PASO5, "PENDIENTE · " & FmtMiles(mNAb) & " movimiento(s) abiertos (los pendientes de retiro quedan abiertos). Cierra cuando termines los pasos 1 a 4", 2
    End If

    nivelSig = 2
    If Not hayG Then
        sig = "SIGUIENTE PASO:  registra los correos en DÍA A DÍA. Cuando llegue la GLOBAL de Contabilidad, presiona «1 · CARGAR GLOBAL DEL MES»."
    ElseIf sinMarcar > 0 Then
        sig = "SIGUIENTE PASO:  paso 2 — busca en las cajas los " & FmtMiles(sinMarcar) & " documentos de POR ARQUEAR (IMPRIMIR LISTA) y marca ENCONTRADO o NO ENCONTRADO."
    ElseIf nMarcA > 0 Then
        sig = "SIGUIENTE PASO:  paso 3 — presiona «3 · CONSOLIDAR ARQUEO»."
    ElseIf nB > 0 Then
        sig = "SIGUIENTE PASO:  paso 4 — en BAJAS elige el motivo de cada una y presiona PROCESAR BAJAS."
    ElseIf mNAb > 0 Then
        sig = "SIGUIENTE PASO:  paso 5 — presiona «5 · CERRAR MES» para aplicar los movimientos del mes."
    Else
        sig = "TODO AL DÍA:  el arqueo del mes está cerrado y cuadra con la GLOBAL."
        nivelSig = 1
    End If
    With wsI.Range(K_SIG)
        .Value = sig
        .MergeArea.Font.Bold = True
        If nivelSig = 1 Then
            .MergeArea.Interior.Color = RGB(226, 239, 218)
            .MergeArea.Font.Color = RGB(55, 86, 35)
        Else
            .MergeArea.Interior.Color = RGB(255, 242, 204)
            .MergeArea.Font.Color = RGB(156, 87, 0)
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

' Pista de ayuda según el tipo elegido en el formulario
Private Function HintTipo(ByVal tipo As String) As String
    Select Case tipo
        Case "INGRESO"
            HintTipo = "INGRESO: anota la fecha y el N° del correo «INC N° …» y el folio. El retiro no se usa."
        Case "DEVOLUCION"
            HintTipo = "DEVOLUCIÓN: fecha, N° de la planilla y folio. Si el cliente aún no retira, agrégala así (queda «Pendiente de retiro»); cuando retire, repite el folio con fecha, nombre y RUT de quien retira."
        Case "COBRO"
            HintTipo = "COBRO: fecha y folio. Cuando se entregue a Garantías, anota fecha, nombre y RUT de quien retira."
        Case "PRORROGA"
            HintTipo = "PRÓRROGA: Folio = el NUEVO; «Reemplaza a» = el ANTIGUO (queda adjunto al nuevo). El N° viene en el correo."
        Case "REINGRESO"
            HintTipo = "REINGRESO: fecha y folio de la boleta que vuelve a custodia (por ejemplo, una que no se cobró)."
        Case "OTRA"
            HintTipo = "OTRA SALIDA: fecha, folio y el motivo en Observación."
        Case Else
            HintTipo = "Llena el formulario y presiona AGREGAR A LA BITÁCORA. Si algo falta o no calza, el motivo aparece aquí."
    End Select
End Function

'==============================================================================
' VENTANILLA: entrega por RUT (llega un cliente a buscar sus boletas)
'   BUSCAR lista las boletas en CUSTODIA de ese RUT; se marcan en «Entregar» las que salen hoy (solo las que ya tienen
'   devolución registrada) y REGISTRAR ENTREGA anota una sola vez quién retira (nombre, RUT, fecha) en todas.
'==============================================================================
Private Sub MensajeVent(ByVal texto As String, ByVal nivel As Long)
    PonerTexto Hoja(H_VENT), V_MSG, texto, nivel
End Sub

Public Sub BuscarPorRut()
    Dim ws As Worksheet, wsC As Worksheet, wsM As Worksheet, plano As String, cuerpo As String, c As Variant
    Dim nC As Long, r As Long, n As Long, nPend As Long, pasada As Long, nOut As Long, nTot As Long, fila As Long
    Dim k As String, estado As String, ndoc As String, deudor As String
    Dim bFila(1 To 300) As Long, bEst(1 To 300) As String, bDoc(1 To 300) As String, salida() As Variant
    Dim etapa As String, msgErr As String, numErr As Long

    On Error GoTo Fallo
    etapa = "leyendo el RUT"
    Set ws = Hoja(H_VENT): Set wsC = Hoja(H_CUST): Set wsM = Hoja(H_MOV)
    plano = RutPlano(ws.Range(V_RUT).Value2)
    If Len(plano) < 2 Then
        MensajeVent "Escribe el RUT de la empresa (por ejemplo 76.000.000-0).", 2
        Exit Sub
    End If
    cuerpo = Left$(plano, Len(plano) - 1)
    If cuerpo Like "*[!0-9]*" Then
        MensajeVent "El RUT debe llevar solo números y el dígito verificador (por ejemplo 76.000.000-0).", 2
        Exit Sub
    End If
    cuerpo = CStr(CDbl(cuerpo))
    etapa = "revisando la bitácora"
    AnalizarBitacora
    etapa = "buscando en CUSTODIA"
    nC = NumFilas(wsC)
    If nC > 0 Then c = Leer(wsC, NC_CUST)
    For r = 1 To nC
        If Txt(c(r, C_RUT)) = cuerpo Then
            nTot = nTot + 1
            If n < 300 Then
                n = n + 1
                k = KeyFolio(c(r, C_FOLIO))
                bFila(n) = r
                bEst(n) = "En custodia · sin devolución registrada (no se puede entregar)"
                bDoc(n) = ""
                If mEF.Exists(k) Then
                    Select Case CStr(mEF(k))
                        Case E_PEND
                            bEst(n) = ESTADO_PEND
                            nPend = nPend + 1
                            fila = CLng(mSalFila(k))
                            bDoc(n) = Txt(wsM.Cells(fila, M_NDOC).Value2)
                        Case E_FUERA
                            bEst(n) = "Ya retirada (falta CERRAR MES)"
                        Case E_ADJ
                            bEst(n) = "Adjunta a una prórroga"
                        Case Else
                            bEst(n) = "Con otro movimiento en la bitácora"
                    End Select
                End If
                If deudor = "" Then deudor = Txt(c(r, 7))
            End If
        End If
    Next r

    etapa = "mostrando la lista"
    Desproteger ws
    ws.Range(ws.Cells(V_INI, 1), ws.Cells(V_MAX, 8)).ClearContents
    If n > 0 Then
        ReDim salida(1 To n, 1 To 8)
        For pasada = 1 To 2                                   ' primero las pendientes de retiro, luego las demás
            For r = 1 To n
                If (pasada = 1) = (bEst(r) = ESTADO_PEND) Then
                    nOut = nOut + 1
                    salida(nOut, 2) = c(bFila(r), C_FOLIO)
                    salida(nOut, 3) = TextoSeguro(Txt(c(bFila(r), 4)))
                    salida(nOut, 4) = TextoSeguro(Txt(c(bFila(r), 7)))
                    salida(nOut, 5) = c(bFila(r), C_MONTO)
                    salida(nOut, 6) = c(bFila(r), C_FTERM)
                    salida(nOut, 7) = TextoSeguro(bDoc(r))
                    salida(nOut, 8) = bEst(r)
                End If
            Next r
        Next pasada
        ws.Cells(V_INI, 1).Resize(n, 8).Value2 = salida
    End If
    If Txt(ws.Range(V_FECHA).Value2) = "" Then ws.Range(V_FECHA).Value2 = CDbl(Date)
    Proteger ws
    If nTot = 0 Then
        MensajeVent "No hay boletas en CUSTODIA con el RUT " & Txt(ws.Range(V_RUT).Value2) & ". Revisa el número.", 2
    Else
        MensajeVent deudor & "  ·  " & nTot & " boleta(s) en custodia  ·  " & nPend & " pendiente(s) de retiro" & IIf(nTot > 300, "  (se muestran las primeras 300)", "") & _
                    IIf(nPend > 0, "   |   Marca «SÍ» en Entregar (o MARCAR TODAS), anota quién retira y presiona REGISTRAR ENTREGA.", "   |   Ninguna tiene devolución registrada: primero regístrala en MOVIMIENTOS."), IIf(nPend > 0, 1, 0)
    End If
    Exit Sub

Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    ProtegerTodas
    Msj "No se pudo buscar por RUT." & vbCrLf & vbCrLf & "Paso en que falló: " & etapa & vbCrLf & "Detalle: (" & numErr & ") " & msgErr, vbCritical, "Error · v" & VERSION_MACRO
End Sub

' Marca «SÍ» en todas las boletas pendientes de retiro de la lista
Public Sub MarcarTodas()
    Dim ws As Worksheet, u As Long, r As Long, nMarc As Long
    On Error GoTo Fallo
    Set ws = Hoja(H_VENT)
    u = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    If u < V_INI Then
        MensajeVent "Primero busca el RUT de la empresa.", 2
        Exit Sub
    End If
    Desproteger ws
    For r = V_INI To u
        If Txt(ws.Cells(r, 8).Value2) = ESTADO_PEND Then
            ws.Cells(r, 1).Value2 = "SÍ"
            nMarc = nMarc + 1
        End If
    Next r
    Proteger ws
    MensajeVent nMarc & " boleta(s) marcadas. Anota quién retira y presiona REGISTRAR ENTREGA.", IIf(nMarc > 0, 1, 0)
    Exit Sub
Fallo:
    On Error Resume Next
    ProtegerTodas
    Msj "No pude marcar las boletas." & vbCrLf & "Detalle: " & Err.Description, vbExclamation, "Error · v" & VERSION_MACRO
End Sub

Public Sub LimpiarVentanilla()
    Dim ws As Worksheet
    On Error GoTo Fallo
    Set ws = Hoja(H_VENT)
    Desproteger ws
    ws.Range(V_RUT).ClearContents
    ws.Range(V_NOM).ClearContents
    ws.Range(V_RRUT).ClearContents
    ws.Range(V_FECHA).ClearContents
    ws.Range(ws.Cells(V_INI, 1), ws.Cells(V_MAX, 8)).ClearContents
    Proteger ws
    MensajeVent "Escribe el RUT de la empresa y presiona BUSCAR.", 0
    ws.Range(V_RUT).Select
    Exit Sub
Fallo:
    On Error Resume Next
    ProtegerTodas
    Msj "No pude limpiar la ventanilla." & vbCrLf & "Detalle: " & Err.Description, vbExclamation, "Error · v" & VERSION_MACRO
End Sub

' Botón REGISTRAR ENTREGA: anota fecha, nombre y RUT de quien retira en todas las boletas marcadas (solo las pendientes de retiro)
Public Sub RegistrarEntrega()
    Dim ws As Worksheet, wsM As Worksheet, v As Variant, u As Long, i As Long, j As Long, k As String, idx As Long, fila As Long
    Dim nombre As String, rutRet As String, fecha As Double, ok As Boolean, hoy As Double
    Dim nMarc As Long, malas As String, nEnt As Long, marca As String
    Dim folios() As String, filas() As Long, viejo() As Variant, errTxt As String
    Dim etapa As String, msgErr As String, numErr As Long

    On Error GoTo Fallo
    etapa = "leyendo los datos de quien retira"
    Set ws = Hoja(H_VENT): Set wsM = Hoja(H_MOV)
    nombre = Txt(ws.Range(V_NOM).Value2): rutRet = Txt(ws.Range(V_RRUT).Value2)
    fecha = AFecha(ws.Range(V_FECHA).Value2, ok)
    hoy = CDbl(Date)
    If nombre = "" Or rutRet = "" Then
        MensajeVent "Anota el nombre y el RUT de quien retira.", 2
        Exit Sub
    End If
    If Not ok Then
        MensajeVent "La fecha de retiro no es válida.", 2
        Exit Sub
    End If
    If fecha > hoy Then
        MensajeVent "La fecha de retiro está en el futuro: revísala.", 2
        Exit Sub
    End If
    u = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    If u < V_INI Then
        MensajeVent "Primero busca el RUT de la empresa.", 2
        Exit Sub
    End If
    v = ws.Range(ws.Cells(V_INI, 1), ws.Cells(u, 8)).Value2

    etapa = "revisando las boletas marcadas"
    AnalizarBitacora
    ReDim folios(1 To u - V_INI + 1): ReDim filas(1 To u - V_INI + 1)
    For i = 1 To u - V_INI + 1
        marca = Norm(v(i, 1))
        If marca = "SI" Or marca = "S" Or marca = "X" Then
            k = KeyFolio(v(i, 2))
            If mEF.Exists(k) Then
                If CStr(mEF(k)) = E_PEND Then
                    nMarc = nMarc + 1
                    folios(nMarc) = k
                    filas(nMarc) = CLng(mSalFila(k))
                Else
                    malas = malas & " " & k
                End If
            Else
                malas = malas & " " & k
            End If
        End If
    Next i
    If malas <> "" Then
        MensajeVent "No se puede entregar sin devolución registrada (pendiente de retiro). Desmarca:" & malas, 2
        Exit Sub
    End If
    If nMarc = 0 Then
        MensajeVent "No hay boletas marcadas. Marca «SÍ» en la columna Entregar (o usa MARCAR TODAS).", 2
        Exit Sub
    End If
    If Msj("Se registrará el retiro de " & nMarc & " boleta(s):" & vbCrLf & vbCrLf & "   Retira: " & nombre & "  (RUT " & rutRet & ")" & vbCrLf & _
           "   Fecha: " & Format(fecha, "dd-mm-yyyy") & vbCrLf & vbCrLf & "Quedarán como Retiradas en la bitácora. ¿Confirmas?", vbQuestion + vbYesNo, "Registrar entrega") = vbNo Then Exit Sub

    etapa = "anotando el retiro en la bitácora"
    ReDim viejo(1 To nMarc, 1 To 3)
    Application.EnableEvents = False
    Desproteger wsM
    For i = 1 To nMarc
        For j = 1 To 3: viejo(i, j) = wsM.Cells(filas(i), M_FRETIRO + j - 1).Value2: Next j
        wsM.Cells(filas(i), M_FRETIRO).Value2 = fecha
        wsM.Cells(filas(i), M_RETIRA).Value2 = TextoSeguro(nombre)
        wsM.Cells(filas(i), M_RETIRARUT).Value2 = TextoSeguro(rutRet)
    Next i
    etapa = "validando el retiro"
    AnalizarBitacora
    For i = 1 To nMarc
        idx = filas(i) - MOV_INI + 1
        If CStr(mRes(idx, 1)) = "ERROR" Then
            errTxt = "folio " & folios(i) & ": " & CStr(mRes(idx, 2))
            Exit For
        End If
    Next i
    If errTxt <> "" Then
        For i = 1 To nMarc
            For j = 1 To 3: wsM.Cells(filas(i), M_FRETIRO + j - 1).Value2 = viejo(i, j): Next j
        Next i
        Proteger wsM
        Application.EnableEvents = True
        MensajeVent "NO se registró nada: " & errTxt, 2
    Else
        Proteger wsM
        Application.EnableEvents = True
        etapa = "actualizando la bitácora"
        EscribirBitacora
        ActualizarLineaMov
        nEnt = nMarc
        BuscarPorRut
        MensajeVent "Listo: " & nEnt & " boleta(s) retiradas por " & nombre & " (RUT " & rutRet & ") el " & Format(fecha, "dd-mm-yyyy") & ". Quedaron en la bitácora; se aplican a CUSTODIA con CERRAR MES.", 1
    End If
    Exit Sub

Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    Application.EnableEvents = True
    ProtegerTodas
    Msj "No se pudo registrar la entrega." & vbCrLf & vbCrLf & "Paso en que falló: " & etapa & vbCrLf & "Detalle: (" & numErr & ") " & msgErr & vbCrLf & vbCrLf & _
        "Revisa la bitácora en la hoja MOVIMIENTOS.", vbCritical, "Error · v" & VERSION_MACRO
End Sub

'==============================================================================
' PEGAR CORREO: se pega la tabla del correo de Garantías (ingreso, devolución, prórroga o lista de folios) y la planilla arma las filas.
'   Detecta el tipo por los títulos de columna (FOLIO, INCORP. N°, DOC. N°, RUT, DEVOLVER / INCORPORA). Lo que no se puede agregar queda
'   en la hoja con el motivo.
'==============================================================================
Private Function TipoDisplay(ByVal t As String) As String
    Select Case t
        Case "INGRESO": TipoDisplay = "INGRESO"
        Case "DEVOLUCION": TipoDisplay = "DEVOLUCIÓN"
        Case "COBRO": TipoDisplay = "COBRO"
        Case "PRORROGA": TipoDisplay = "PRÓRROGA"
        Case "REINGRESO": TipoDisplay = "REINGRESO"
        Case Else: TipoDisplay = "OTRA SALIDA"
    End Select
End Function

Private Sub MensajePegar(ByVal texto As String, ByVal nivel As Long)
    PonerTexto Hoja(H_PEGAR), P_MSG, texto, nivel
End Sub

Public Sub LimpiarPegado()
    Dim ws As Worksheet
    On Error GoTo Fallo
    Set ws = Hoja(H_PEGAR)
    Desproteger ws
    ws.Range(ws.Cells(P_INI, 1), ws.Cells(P_MAX, 13)).ClearFormats
    ws.Range(ws.Cells(P_INI, 1), ws.Cells(P_MAX, 13)).ClearContents
    ws.Range(ws.Cells(P_INI, 1), ws.Cells(P_MAX, 12)).Locked = False
    Proteger ws
    MensajePegar "Hoja limpia. Pega la tabla del correo desde la celda A" & P_INI & " y presiona PROCESAR LO PEGADO.", 0
    ws.Cells(P_INI, 1).Select
    Exit Sub
Fallo:
    On Error Resume Next
    ProtegerTodas
    Msj "No pude limpiar la hoja." & vbCrLf & "Detalle: " & Err.Description, vbExclamation, "Error · v" & VERSION_MACRO
End Sub

Public Sub ProcesarPegado()
    Dim ws As Worksheet, wsM As Worksheet, v As Variant, u As Long, nF As Long
    Dim i As Long, c As Long, j As Long, hdr As Long, cFolio As Long, cDev As Long, cInc As Long, cNdoc As Long, cFecha As Long, cFecha2 As Long, cRut As Long
    Dim h As String, tipo As String, tipoSel As String, ndocIn As String, fechaIn As Variant, fIn As Double, ok As Boolean
    Dim k As String, kr As String, n As Long, nMax As Long, fil() As Variant, blk() As Variant, mapa() As Long
    Dim activa() As Boolean, motivo() As String, hayErr As Boolean, vuelta As Long, nAct As Long, q As Long, idx As Long, fila0 As Long
    Dim nBuenas As Long, nMalas As Long, ndoc As String, f As Double, rutC As String, fallas As String, filaF As Long
    Dim etapa As String, msgErr As String, numErr As Long

    On Error GoTo Fallo
    etapa = "leyendo lo pegado"
    Set ws = Hoja(H_PEGAR): Set wsM = Hoja(H_MOV)
    u = UltimaFilaDatos(ws, 12, P_INI)
    If u < P_INI Then
        MensajePegar "No hay nada pegado: copia la tabla del correo y pégala desde la celda A" & P_INI & ".", 2
        Exit Sub
    End If
    v = ws.Range(ws.Cells(P_INI, 1), ws.Cells(u, 12)).Value2
    nF = u - P_INI + 1
    tipoSel = TipoCanon(ws.Range(P_TIPO).Value2)
    ndocIn = Txt(ws.Range(P_NDOC).Value2)
    fechaIn = ws.Range(P_FECHA).Value2
    fIn = AFecha(fechaIn, ok)
    If Not ok Then fIn = 0

    ' --- Títulos de columna
    etapa = "reconociendo los títulos de columna"
    For i = 1 To nF
        If i > 15 Then Exit For
        For c = 1 To 12
            h = Norm(v(i, c))
            Select Case h
                Case "FOLIO"
                    If cFolio = 0 Then cFolio = c: hdr = i
                Case "DEVOLVER"
                    If cDev = 0 Then cDev = c: hdr = i
                Case "INCORPORA"
                    If cInc = 0 Then cInc = c: hdr = i
                Case "DOCN", "INCORPN", "NDOCTO", "NDOCUMENTO", "NDOC", "NUMERO"
                    If cNdoc = 0 Then cNdoc = c
                Case "FECHADOCTO"
                    If cFecha = 0 Then cFecha = c
                Case "FECHA"
                    If cFecha2 = 0 Then cFecha2 = c
                Case "RUT"
                    If cRut = 0 Then cRut = c
            End Select
        Next c
        If hdr > 0 Then Exit For
    Next i
    If cFecha = 0 Then cFecha = cFecha2

    ' --- Tipo de movimiento
    If cDev > 0 And cInc > 0 Then
        tipo = "PRORROGA"
    ElseIf tipoSel <> "" Then
        tipo = tipoSel
    ElseIf cFolio > 0 And cNdoc > 0 And cRut > 0 Then
        tipo = "DEVOLUCION"
    ElseIf cFolio > 0 And cNdoc > 0 Then
        tipo = "INGRESO"
    Else
        MensajePegar "No pude saber qué tipo de correo es. Elige el Tipo en la celda B5 (por ejemplo COBRO) y vuelve a procesar.", 2
        Exit Sub
    End If

    ' --- Armar las filas
    etapa = "armando las filas"
    nMax = nF * 2 + 1
    ReDim fil(1 To nMax, 1 To M_OBS)
    If tipo = "PRORROGA" Then
        For i = hdr + 1 To nF
            k = KeyFolio(v(i, cInc)): kr = KeyFolio(v(i, cDev))
            If EsFolioNumerico(k) And EsFolioNumerico(kr) Then
                n = n + 1
                fil(n, M_TIPO) = TipoDisplay(tipo): fil(n, M_NDOC) = ndocIn
                fil(n, M_FECHA) = IIf(fIn > 0, fIn, Empty)
                fil(n, M_FOLIO) = CDbl(k): fil(n, M_REEMPLAZA) = CDbl(kr)
            End If
        Next i
    ElseIf cFolio > 0 Then
        For i = hdr + 1 To nF
            k = KeyFolio(v(i, cFolio))
            If EsFolioNumerico(k) Then
                n = n + 1
                ndoc = ndocIn
                If cNdoc > 0 Then
                    If Txt(v(i, cNdoc)) <> "" Then ndoc = Txt(v(i, cNdoc))
                End If
                f = fIn
                If cFecha > 0 Then
                    f = AFecha(v(i, cFecha), ok)
                    If Not ok Then f = fIn
                End If
                rutC = ""
                If cRut > 0 And tipo = "DEVOLUCION" Then rutC = Txt(v(i, cRut))
                fil(n, M_TIPO) = TipoDisplay(tipo): fil(n, M_NDOC) = ndoc
                fil(n, M_FECHA) = IIf(f > 0, f, Empty)
                fil(n, M_FOLIO) = CDbl(k)
                If rutC <> "" Then fil(n, M_RUTCORREO) = rutC
            End If
        Next i
    Else                                                   ' sin títulos: se toman como folios los números de 4 a 9 dígitos
        For i = 1 To nF
            For c = 1 To 12
                k = Txt(v(i, c))
                If Len(k) >= 4 And Len(k) <= 9 Then
                    If EsFolioNumerico(k) Then
                        n = n + 1
                        fil(n, M_TIPO) = TipoDisplay(tipo): fil(n, M_NDOC) = ndocIn
                        fil(n, M_FECHA) = IIf(fIn > 0, fIn, Empty)
                        fil(n, M_FOLIO) = CDbl(k)
                    End If
                End If
            Next c
        Next i
    End If
    If n = 0 Then
        MensajePegar "No encontré folios en lo pegado.", 2
        Exit Sub
    End If
    For i = 1 To n
        If Txt(fil(i, M_FECHA)) = "" Then
            MensajePegar "Falta la fecha: la tabla no la trae. Anótala en la celda F5 (fecha del correo) y vuelve a procesar.", 2
            Exit Sub
        End If
        If (tipo = "INGRESO" Or tipo = "DEVOLUCION" Or tipo = "PRORROGA") And Txt(fil(i, M_NDOC)) = "" Then
            MensajePegar "Falta el N° de documento: la tabla no lo trae. Anótalo en la celda D5 y vuelve a procesar.", 2
            Exit Sub
        End If
        For j = 1 To M_OBS
            If VarType(fil(i, j)) = vbString Then fil(i, j) = TextoSeguro(CStr(fil(i, j)))
        Next j
    Next i

    ' --- Agregar a la bitácora, revisar y dejar fuera lo que no se puede
    etapa = "agregando a la bitácora"
    AnalizarBitacora
    fila0 = UltimaFilaDatos(wsM, M_OBS, MOV_INI) + 1
    If fila0 + n - 1 > FILA_MAX_MOV Then Err.Raise vbObjectError + 7, , "No caben " & n & " filas más en la bitácora."
    ReDim activa(1 To n): ReDim motivo(1 To n)
    For i = 1 To n: activa(i) = True: Next i
    Application.EnableEvents = False
    Do
        nAct = 0
        For i = 1 To n
            If activa(i) Then nAct = nAct + 1
        Next i
        Desproteger wsM
        wsM.Range(wsM.Cells(fila0, 1), wsM.Cells(fila0 + n - 1, NC_MOV)).ClearContents
        If nAct > 0 Then
            ReDim blk(1 To nAct, 1 To M_OBS): ReDim mapa(1 To nAct)
            q = 0
            For i = 1 To n
                If activa(i) Then
                    q = q + 1: mapa(q) = i
                    For j = 1 To M_OBS: blk(q, j) = fil(i, j): Next j
                End If
            Next i
            wsM.Cells(fila0, 1).Resize(nAct, M_OBS).Value2 = blk
        End If
        AnalizarBitacora
        hayErr = False
        For q = 1 To nAct
            idx = fila0 - MOV_INI + q
            If CStr(mRes(idx, 1)) = "ERROR" Then
                activa(mapa(q)) = False: motivo(mapa(q)) = CStr(mRes(idx, 2)): hayErr = True
            End If
        Next q
        vuelta = vuelta + 1
    Loop While hayErr And vuelta < 8
    If hayErr Then                                         ' por seguridad: no deja filas con error en la bitácora
        Desproteger wsM
        wsM.Range(wsM.Cells(fila0, 1), wsM.Cells(fila0 + n - 1, NC_MOV)).ClearContents
        nAct = 0
        For i = 1 To n
            activa(i) = False
            If motivo(i) = "" Then motivo(i) = "no se pudo revisar"
        Next i
        AnalizarBitacora
    End If
    Proteger wsM
    Application.EnableEvents = True
    etapa = "mostrando el resultado"
    EscribirBitacora
    ActualizarLineaMov
    For i = 1 To n
        If activa(i) Then nBuenas = nBuenas + 1 Else nMalas = nMalas + 1
    Next i

    ' --- La hoja queda limpia; las filas que no se pudieron agregar quedan con el motivo
    Desproteger ws
    ws.Range(ws.Cells(P_INI, 1), ws.Cells(P_MAX, 13)).ClearFormats
    ws.Range(ws.Cells(P_INI, 1), ws.Cells(P_MAX, 13)).ClearContents
    ws.Range(ws.Cells(P_INI, 1), ws.Cells(P_MAX, 12)).Locked = False
    filaF = P_INI
    For i = 1 To n
        If Not activa(i) Then
            ws.Cells(filaF, 1).Value2 = TextoSeguro("NO SE AGREGÓ")
            ws.Cells(filaF, 2).Value2 = fil(i, M_FOLIO)
            ws.Cells(filaF, 3).Value2 = TextoSeguro(CStr(fil(i, M_TIPO)))
            ws.Cells(filaF, 4).Value2 = TextoSeguro(motivo(i))
            filaF = filaF + 1
        End If
    Next i
    Proteger ws
    MensajePegar "Se agregaron " & nBuenas & " fila(s) a la bitácora (" & TipoTxt(tipo) & ")" & IIf(nMalas > 0, "; " & nMalas & " no se pudieron agregar y quedan abajo con el motivo.", "."), IIf(nMalas > 0, 2, 1)
    Msj "Pegado procesado (" & TipoTxt(tipo) & "):" & vbCrLf & vbCrLf & "   • Agregadas a la bitácora: " & nBuenas & vbCrLf & "   • No se pudieron agregar: " & nMalas & _
        IIf(nMalas > 0, vbCrLf & "     (quedan en esta hoja, desde la fila " & P_INI & ", con el motivo)", "") & vbCrLf & vbCrLf & _
        "CUSTODIA no se modificó: se aplica con CERRAR MES.", IIf(nMalas > 0, vbExclamation, vbInformation), "Pegar correo · v" & VERSION_MACRO
    Exit Sub

Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    Application.EnableEvents = True
    ProtegerTodas
    Msj "No se pudo procesar lo pegado." & vbCrLf & vbCrLf & "Paso en que falló: " & etapa & vbCrLf & "Detalle: (" & numErr & ") " & msgErr & vbCrLf & vbCrLf & _
        "Revisa la bitácora (hoja MOVIMIENTOS): si quedaron filas a medias, anúlalas con ANULAR FILA.", vbCritical, "Error · v" & VERSION_MACRO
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
    If nombre = H_ARQ Then Hoja(nombre).Range("S" & FILA_INI).Select
    If nombre = H_BAJ Then Hoja(nombre).Range("U" & FILA_INI).Select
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
    nArq = 0: nPrev = 0: nRef = 0: nOk = 0: nSal = 0: mExplIng = 0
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
        ElseIf mEF.Exists(k) Then
            mExplIng = mExplIng + 1                ' ingreso o reingreso de la bitácora: se aplica con CERRAR MES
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
    Dim enC As Long, enA As Long, enI As Long, enIenA As Long, enH As Long, sinC As Long, enB As Long

    Set dC = NuevoDic(): Set dA = NuevoDic(): Set dV = NuevoDic()
    Set dH = DicFolios(Hoja(H_HIST))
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
            ElseIf dA.Exists(k) Then
                enA = enA + 1
                If dV.Exists(k) Then enIenA = enIenA + 1
            ElseIf mEF.Exists(k) Then
                enB = enB + 1                      ' explicado por la bitácora (ingreso o reingreso aún no cerrado)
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
        .Range(K_ARQ).Value = nA - nMarcA
        .Range(K_ARQ_SUB).Value = nMarcA & " marcados sin consolidar"
        .Range(K_INC).Value = nVig
        .Range(K_INC_SUB).Value = nRes & " resueltas"
        .Range(K_BAJ).Value = nB
        .Range(K_BAJ_SUB).Value = nMarcB & " marcadas para baja"
        .Range(K_CUADRA).Value = "Cuadratura GLOBAL:  " & FmtMiles(nG) & "  =  " & _
            FmtMiles(enC) & " en CUSTODIA  +  " & IIf(enB > 0, FmtMiles(enB) & " ingresos de la bitácora  +  ", "") & FmtMiles(enA) & " por arquear  +  " & _
            FmtMiles(enI) & " incidencias" & _
            IIf(enIenA > 0, "   (" & enIenA & " vigentes ya están en POR ARQUEAR)", "") & _
            IIf(enH > 0, "   (+ " & enH & " salidas registradas)", "") & _
            IIf(sinC > 0, "   (" & sinC & " sin clasificar)", "")
        If sinC = 0 Then
            .Range(K_CUADRA_OK).Value = "CUADRA"
            .Range(K_CUADRA_OK).MergeArea.Interior.Color = RGB(226, 239, 218)
            .Range(K_CUADRA_OK).MergeArea.Font.Color = RGB(55, 86, 35)
        Else
            .Range(K_CUADRA_OK).Value = "REVISAR"
            .Range(K_CUADRA_OK).MergeArea.Interior.Color = RGB(252, 228, 228)
            .Range(K_CUADRA_OK).MergeArea.Font.Color = RGB(156, 0, 6)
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
