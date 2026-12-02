Attribute VB_Name = "modCustodia"
Option Explicit
'==============================================================================
' CONTROL DE CUSTODIA DE GARANTÍAS · Tesorería SERVIU Metropolitano
' Versión 2.1
'------------------------------------------------------------------------------
' Flujo mensual (todo con botones desde la hoja INICIO):
'   1) CargarGlobal      : importa la BASE GLOBAL de Contabilidad, la cruza por
'                          folio contra CUSTODIA y arma POR ARQUEAR y BAJAS.
'   2) Arqueo físico     : en POR ARQUEAR se marca la columna RESULTADO
'                          (ENCONTRADO / NO ENCONTRADO).
'   3) ConsolidarArqueo  : ENCONTRADO -> se agrega a CUSTODIA
'                          NO ENCONTRADO -> queda en INCIDENCIAS.
'   4) ProcesarBajas     : en BAJAS se elige el motivo (COBRO / DEVOLUCIÓN /
'                          REFOLIADO / OTRO) y el documento pasa a HISTORIAL BAJAS.
'   +) ImprimirPorArquear: lista de arqueo físico lista para imprimir (Carta horizontal).
'   +) RegistrarIngresos / RegistrarSalidas: movimientos del día (incluye CANJE) sin esperar la GLOBAL.
'   +) Aviso automático al abrir el libro de boletas VENCIDAS (y por vencer) en CUSTODIA; botón VENCIDAS.
'
' Reglas de oro
'   - La GLOBAL nunca se modifica: solo se usa para cruzar.
'   - El cruce es SIEMPRE por folio normalizado (647420 = "647420" = " 0647420 ").
'   - CUSTODIA solo crece con ConsolidarArqueo y solo baja con ProcesarBajas.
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

Public Const VERSION_MACRO As String = "2.1"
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
Private Const H_ING As String = "INGRESOS"
Private Const H_SAL As String = "SALIDAS"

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
Private Const C_ING_REEMPLAZA As Long = 18         ' INGRESOS: Reemplaza al folio
Private Const C_ING_OBS As Long = 19               '           Observación
Private Const C_ING_RES As Long = 20               '           Resultado del registro (lo escribe la macro)
Private Const NC_ING_DATOS As Long = 19            '           columnas que escribe el usuario (A:S)
Private Const S_FOLIO As Long = 1                  ' SALIDAS: Folio
Private Const S_MOTIVO As Long = 2                 '          Motivo
Private Const S_FECHA As Long = 3                  '          Fecha de salida
Private Const S_OBS As Long = 4                    '          Observación
Private Const S_RES As Long = 5                    '          Resultado del registro (lo escribe la macro)

' --- Ancho (en columnas) de cada hoja
Private Const NC_CUST As Long = 20
Private Const NC_ARQ As Long = 20
Private Const NC_INC As Long = 21
Private Const NC_BAJ As Long = 22
Private Const NC_HIST As Long = 23
Private Const NC_ING As Long = 20
Private Const NC_SAL As Long = 5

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
Private Const K_VENC As String = "B11"            ' línea de aviso de boletas vencidas

' --- Otras constantes
Private Const NOMBRE_CORTE As String = "FechaCorteGlobal"   ' nombre oculto del libro con la fecha de corte
Private Const VENCIDA_INCLUYE_CORTE As Boolean = True       ' True: F.Término <= corte es VENCIDA; False: solo <
Private Const MAX_FOLIOS_ALERTA As Long = 3                 ' folios que se listan en las alertas de refoliado
Private Const MARCA_MANUAL As String = "INGRESO MANUAL"     ' prefijo de la Observación de CUSTODIA para boletas ingresadas a mano
Private Const DIAS_POR_VENCER As Long = 30                  ' horizonte del aviso de boletas por vencer
Private Const NOMBRE_AVISO As String = "UltimoAvisoVencidas" ' nombre oculto con la fecha del último aviso
Private Const TRAMO As Long = 2000                          ' filas por tramo de escritura
Private Const HOJA_IMPRESION As String = "_IMPRESION"       ' hoja temporal de ImprimirPorArquear
Private Const FILAS_POR_HOJA As Long = 16                   ' estimación de filas por página impresa
Private Const FILAS_AVISO_IMPRESION As Long = 1000          ' sobre esta cantidad se pide confirmar antes de imprimir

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
    Dim guardado As Boolean
    On Error Resume Next
    guardado = ThisWorkbook.Saved
    BorrarHojaImpresion                            ' por si una impresión anterior quedó a medias
    ProtegerTodas                                  ' UserInterfaceOnly no se guarda en el archivo: se reaplica
    Application.StatusBar = False
    Application.Goto Hoja(H_INICIO).Range("A1"), True
    AvisarVencidas                                 ' boletas vencidas en CUSTODIA: línea en INICIO y aviso (una vez al día)
    ThisWorkbook.Saved = guardado                  ' abrir el libro no debe pedir "¿guardar cambios?" al cerrarlo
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
    Dim nArq As Long, nPrev As Long, nRef As Long, nOk As Long, nBaj As Long, nPierde As Long, nSal As Long, nComp As Long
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

    ' --- Ingresos manuales que Contabilidad ya informa: se completan sus datos con la GLOBAL
    etapa = "completando los ingresos manuales con la GLOBAL"
    CompletarIngresosManuales nComp, periodo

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
        IIf(nComp > 0, "        - ingresos manuales verificados con la GLOBAL: " & nComp & vbCrLf, "") & _
        IIf(nSal > 0, "   • Salidas ya registradas que Contabilidad aún informa: " & nSal & vbCrLf, "") & _
        "   • POR ARQUEAR: " & FmtMiles(nArq) & vbCrLf & _
        "        - incidencias de meses anteriores: " & FmtMiles(nPrev) & vbCrLf & _
        "        - posibles refoliados: " & FmtMiles(nRef) & vbCrLf & _
        "   • Alertas de BAJA (en custodia, ya no vienen en GLOBAL): " & FmtMiles(nBaj) & _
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
    Dim nCobro As Long, nDevol As Long, nRefol As Long, nOtro As Long, nCanje As Long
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
            "Elige COBRO, DEVOLUCIÓN, CANJE, REFOLIADO u OTRO en los documentos que quieras dar de baja.", vbExclamation, TIT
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
           "   • CANJE: " & nCanje & vbCrLf & "   • REFOLIADO: " & nRefol & vbCrLf & "   • OTRO: " & nOtro & _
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
    Dim v As Variant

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
    ReDim datos(1 To n, 1 To 10)
    For i = 1 To n
        ri = sel(i)
        datos(i, 1) = a(ri, C_FOLIO)
        datos(i, 2) = a(ri, C_DOCTO)
        datos(i, 3) = a(ri, 4)                       ' Emisor
        datos(i, 4) = a(ri, 7)                       ' Deudor Garantía
        datos(i, 5) = a(ri, C_FTERM)
        datos(i, 6) = a(ri, C_ES)
        datos(i, 7) = a(ri, C_MONTO)
        If Txt(a(ri, C_ARQ_ALERTA)) <> "" Then datos(i, 8) = a(ri, C_ARQ_ALERTA)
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
    With wsP.Range("H2:H" & n + 1).FormatConditions.Add(Type:=xlCellValue, Operator:=xlNotEqual, Formula1:="=""""")
        .Font.Bold = True
        .Font.Color = RGB(156, 0, 6)
        .Interior.Color = RGB(255, 242, 204)
    End With
    With wsP.Range("A2:G" & n + 1).FormatConditions.Add(Type:=xlExpression, Formula1:="=MOD(ROW(),2)=1")
        .Interior.Color = RGB(242, 242, 242)
    End With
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
        wsP.PrintPreview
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

' Texto para encabezado/pie de página: el "&" es un carácter especial y se duplica
Private Function EscHF(ByVal s As String) As String
    EscHF = Replace(s, "&", "&&")
End Function

'==============================================================================
' MOVIMIENTOS DEL DÍA · INGRESOS (hoja INGRESOS, botón REGISTRAR INGRESOS)
' La boleta llega CON folio: entra de inmediato a CUSTODIA (fecha real, "ingreso manual"). Si se llena
' "Reemplaza al folio" es un CANJE: la boleta antigua sale al HISTORIAL BAJAS con motivo CANJE (enlazadas).
' Las filas con errores quedan en la hoja con el detalle en "Resultado del registro".
'==============================================================================
Public Sub RegistrarIngresos()
    Dim wsI As Worksheet, wsC As Worksheet, wsH As Worksheet
    Dim a As Variant, c As Variant, nI As Long, nC As Long
    Dim r As Long, j As Long, k As String, kr As String, obs As String, idx As Long
    Dim dC As Object, dH As Object, dVistos As Object, dRepl As Object, dQuitar As Object
    Dim errores() As String, valida() As Boolean, res() As Variant
    Dim nOk As Long, nErr As Long, nCanje As Long
    Dim addC() As Variant, hist() As Variant, nuevo() As Variant, rest() As Variant
    Dim nAdd As Long, nHist As Long, nKeep As Long, nRest As Long, nBaj As Long
    Dim hoy As Double, perIng As String
    Dim etapa As String, rutaResp As String, t0 As Double, msgErr As String, numErr As Long

    On Error GoTo Fallo
    etapa = "leyendo la hoja INGRESOS"
    Set wsI = Hoja(H_ING): Set wsC = Hoja(H_CUST): Set wsH = Hoja(H_HIST)
    nI = UltimaFilaDatos(wsI, NC_ING_DATOS) - FILA_INI + 1
    If nI <= 0 Then
        Msj "No hay boletas para registrar en la hoja INGRESOS." & vbCrLf & _
            "Escribe (o pega) una boleta por fila y presiona REGISTRAR INGRESOS.", vbInformation, TIT
        Exit Sub
    End If
    a = wsI.Cells(FILA_INI, 1).Resize(nI, NC_ING).Value2

    ' --- CUSTODIA actual y salidas anteriores
    etapa = "leyendo CUSTODIA"
    nC = NumFilas(wsC)
    Set dC = NuevoDic()
    If nC > 0 Then
        c = Leer(wsC, NC_CUST)
        For r = 1 To nC
            k = KeyFolio(c(r, C_FOLIO))
            If k <> "" Then
                If Not dC.Exists(k) Then dC.Add k, r
            End If
        Next r
    End If
    Set dH = DicFolios(wsH)
    Set dVistos = NuevoDic(): Set dRepl = NuevoDic()

    ' --- Validar fila por fila
    etapa = "validando las filas"
    ReDim errores(1 To nI): ReDim valida(1 To nI)
    For r = 1 To nI
        If Not FilaVacia(a, r, NC_ING_DATOS) Then
            errores(r) = ValidarIngreso(a, r, dC, dH, dVistos, dRepl)
            If errores(r) = "" Then
                valida(r) = True
                nOk = nOk + 1
                If Txt(a(r, C_ING_REEMPLAZA)) <> "" Then nCanje = nCanje + 1
            Else
                nErr = nErr + 1
            End If
        End If
    Next r

    ' --- El detalle de cada error queda junto a su fila
    Desproteger wsI
    ReDim res(1 To nI, 1 To 1)
    For r = 1 To nI
        If errores(r) <> "" Then res(r, 1) = "ERROR: " & errores(r)
    Next r
    wsI.Cells(FILA_INI, C_ING_RES).Resize(nI, 1).Value2 = res
    Proteger wsI
    If nOk = 0 Then
        Msj "No se registró ninguna boleta: " & nErr & " fila(s) tienen errores." & vbCrLf & _
            "Mira la columna 'Resultado del registro' de cada fila, corrígelas y vuelve a presionar REGISTRAR INGRESOS.", vbExclamation, TIT
        Exit Sub
    End If

    If Msj("Se registrarán en CUSTODIA " & nOk & " boleta(s)." & _
           IIf(nCanje > 0, vbCrLf & nCanje & " es(son) CANJE: la(s) boleta(s) que reemplaza(n) saldrá(n) al HISTORIAL BAJAS con motivo CANJE.", "") & _
           IIf(nErr > 0, vbCrLf & vbCrLf & nErr & " fila(s) con errores quedarán en la hoja con el detalle.", "") & _
           vbCrLf & vbCrLf & "¿Confirmas?", vbQuestion + vbYesNo, "Registrar ingresos") = vbNo Then Exit Sub

    t0 = Timer
    etapa = "guardando el respaldo"
    If Not Respaldo("antes_ingresos", rutaResp) Then Exit Sub
    Acelerar True

    ' --- Armar en memoria las boletas nuevas y, si hay canjes, las salidas
    etapa = "armando los movimientos"
    hoy = CDbl(Date)
    perIng = NombreMes(Date) & " (ingreso manual)"
    ReDim addC(1 To nOk, 1 To NC_CUST)
    ReDim hist(1 To nOk, 1 To NC_HIST)
    Set dQuitar = NuevoDic()
    For r = 1 To nI
        If valida(r) Then
            nAdd = nAdd + 1
            For j = 1 To NDAT
                addC(nAdd, j) = ValorIngreso(a(r, j), j)
            Next j
            addC(nAdd, C_CUST_FING) = hoy
            addC(nAdd, C_CUST_PER) = perIng
            obs = MARCA_MANUAL
            kr = KeyFolio(a(r, C_ING_REEMPLAZA))
            If kr <> "" Then obs = obs & " · reemplaza folio " & kr
            If Txt(a(r, C_ING_OBS)) <> "" Then obs = obs & " · " & Txt(a(r, C_ING_OBS))
            addC(nAdd, C_CUST_OBS) = obs
            If kr <> "" Then
                idx = dC(kr)
                dQuitar.Add kr, 1
                nHist = nHist + 1
                For j = 1 To NDAT: hist(nHist, j) = c(idx, j): Next j
                hist(nHist, C_BAJ_FING) = c(idx, C_CUST_FING)
                hist(nHist, C_BAJ_PER) = c(idx, C_CUST_PER)
                hist(nHist, C_HIST_FBAJA) = hoy
                hist(nHist, C_HIST_PERBAJA) = NombreMes(Date)
                hist(nHist, C_HIST_MOTIVO) = "CANJE"
                hist(nHist, C_HIST_OBS) = "Reemplazada por folio " & Txt(addC(nAdd, C_FOLIO)) & IIf(Txt(a(r, C_ING_OBS)) <> "", " · " & Txt(a(r, C_ING_OBS)), "")
            End If
        End If
    Next r

    ' --- CUSTODIA: se agregan las boletas nuevas (y se quitan las reemplazadas)
    etapa = "agregando las boletas a CUSTODIA"
    Desproteger wsC
    QuitarFiltros wsC
    If nCanje = 0 Then
        EscribirBloques wsC, UltimaFila(wsC) + 1, addC, nAdd, NC_CUST
        AplicarFiltro wsC, NC_CUST
    Else
        ReDim nuevo(1 To nC + nAdd, 1 To NC_CUST)
        For r = 1 To nC
            If Not dQuitar.Exists(KeyFolio(c(r, C_FOLIO))) Then
                nKeep = nKeep + 1
                For j = 1 To NC_CUST: nuevo(nKeep, j) = c(r, j): Next j
            End If
        Next r
        For r = 1 To nAdd
            nKeep = nKeep + 1
            For j = 1 To NC_CUST: nuevo(nKeep, j) = addC(r, j): Next j
        Next r
        Escribir wsC, nuevo, nKeep, NC_CUST
        Erase nuevo
    End If
    Proteger wsC

    If nCanje > 0 Then
        etapa = "enviando las boletas reemplazadas al HISTORIAL BAJAS"
        Desproteger wsH
        QuitarFiltros wsH
        EscribirBloques wsH, UltimaFila(wsH) + 1, hist, nHist, NC_HIST
        AplicarFiltro wsH, NC_HIST
        Proteger wsH
    End If

    ' --- INGRESOS: solo quedan las filas con errores
    etapa = "dejando en INGRESOS solo las filas con errores"
    ReDim rest(1 To nErr + 1, 1 To NC_ING)
    For r = 1 To nI
        If errores(r) <> "" Then
            nRest = nRest + 1
            For j = 1 To NC_ING_DATOS: rest(nRest, j) = a(r, j): Next j
            rest(nRest, C_ING_RES) = "ERROR: " & errores(r)
        End If
    Next r
    Desproteger wsI
    wsI.Range(wsI.Cells(FILA_INI, 1), wsI.Cells(FILA_INI + nI - 1, NC_ING)).ClearContents
    If nRest > 0 Then EscribirDirecto wsI, FILA_INI, rest, nRest, NC_ING
    Proteger wsI

    etapa = "actualizando alertas, cuadratura e indicadores"
    CruzarBajas nBaj
    CruzarPorArquearSilencioso
    ActualizarIndicadores
    Acelerar False

    Msj "Ingresos registrados:" & vbCrLf & vbCrLf & _
        "   • Boletas agregadas a CUSTODIA: " & nAdd & vbCrLf & _
        "   • Canjes (boletas antiguas enviadas al historial): " & nCanje & vbCrLf & _
        "   • Filas con errores que siguen en INGRESOS: " & nRest & vbCrLf & vbCrLf & _
        "Respaldo: " & Mid$(rutaResp, InStrRev(rutaResp, "\") + 1) & vbCrLf & "Tiempo: " & Format(Timer - t0, "0.0") & " s", _
        vbInformation, "Ingresos registrados · v" & VERSION_MACRO
    Exit Sub

Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    Acelerar False
    ProtegerTodas
    Msj "No se pudieron registrar los ingresos." & vbCrLf & vbCrLf & _
        "Paso en que falló: " & etapa & vbCrLf & "Detalle: (" & numErr & ") " & msgErr & vbCrLf & vbCrLf & _
        IIf(rutaResp <> "", "Para volver atrás abre el respaldo:" & vbCrLf & rutaResp, "No se alcanzó a modificar nada."), _
        vbCritical, "Error · v" & VERSION_MACRO
End Sub

' Revisa una fila de INGRESOS. Devuelve "" si está bien o el motivo del error.
Private Function ValidarIngreso(a As Variant, ByVal r As Long, dC As Object, dH As Object, dVistos As Object, dRepl As Object) As String
    Dim k As String, kr As String, falta As String, ok As Boolean, d As Double, i As Long
    Dim cols As Variant, nombres As Variant, v As String

    k = KeyFolio(a(r, C_FOLIO))
    If Not EsFolioNumerico(k) Then
        ValidarIngreso = "Folio vacío o no numérico."
        Exit Function
    End If
    If dVistos.Exists(k) Then
        ValidarIngreso = "El folio " & k & " está repetido en esta hoja (fila " & (dVistos(k) + FILA_INI - 1) & ")."
        Exit Function
    End If
    dVistos.Add k, r
    If dC.Exists(k) Then
        ValidarIngreso = "El folio " & k & " ya está en CUSTODIA."
        Exit Function
    End If
    If dH.Exists(k) Then
        ValidarIngreso = "El folio " & k & " ya salió de custodia (figura en HISTORIAL BAJAS)."
        Exit Function
    End If

    cols = Array(3, 4, 5, 7, 9, 15, 16, 17)
    nombres = Array("Docto.", "Emisor", "R.U.T.", "Deudor Garantía", "F.Término", "Moneda", "Monto Origen", "Monto en pesos")
    For i = 0 To UBound(cols)
        If Txt(a(r, cols(i))) = "" Then falta = falta & IIf(falta = "", "", ", ") & nombres(i)
    Next i
    If falta <> "" Then
        ValidarIngreso = "Faltan datos obligatorios: " & falta & "."
        Exit Function
    End If
    d = AFecha(a(r, C_FTERM), ok)
    If Not ok Then
        ValidarIngreso = "F.Término no es una fecha válida."
        Exit Function
    End If
    If Txt(a(r, 8)) <> "" Then
        d = AFecha(a(r, 8), ok)
        If Not ok Then
            ValidarIngreso = "F.Inicio no es una fecha válida."
            Exit Function
        End If
    End If
    If Not IsNumeric(Txt(a(r, 16))) Then
        ValidarIngreso = "Monto Origen no es un número."
        Exit Function
    End If
    If Not IsNumeric(Txt(a(r, C_MONTO))) Then
        ValidarIngreso = "Monto en pesos no es un número."
        Exit Function
    End If
    If Num(a(r, C_MONTO)) <= 0 Then
        ValidarIngreso = "Monto en pesos debe ser mayor que 0."
        Exit Function
    End If
    v = UCase$(Txt(a(r, C_ES)))
    If v <> "" And v <> "V" And v <> "S" Then
        ValidarIngreso = "Es debe ser V (vigente) o S (sin certificar)."
        Exit Function
    End If

    If Txt(a(r, C_ING_REEMPLAZA)) <> "" Then
        kr = KeyFolio(a(r, C_ING_REEMPLAZA))
        If Not EsFolioNumerico(kr) Then
            ValidarIngreso = "'Reemplaza al folio' no es un número."
        ElseIf kr = k Then
            ValidarIngreso = "Una boleta no puede reemplazarse a sí misma."
        ElseIf Not dC.Exists(kr) Then
            ValidarIngreso = "El folio que reemplaza (" & kr & ") no está en CUSTODIA."
        ElseIf dRepl.Exists(kr) Then
            ValidarIngreso = "El folio " & kr & " ya lo reemplaza otra fila de esta hoja."
        Else
            dRepl.Add kr, r
        End If
    End If
End Function

' Deja cada dato como lo guarda Contabilidad: números como número, fechas como fecha, V/S en mayúscula
Private Function ValorIngreso(ByVal v As Variant, ByVal j As Long) As Variant
    Dim ok As Boolean, d As Double
    ValorIngreso = v
    If IsEmpty(v) Then Exit Function
    Select Case j
        Case 1, 2, 3, 5, 10, 14
            ValorIngreso = NumSiPuro(v)
        Case 6
            If VarType(v) = vbString Then
                If UCase$(Trim$(CStr(v))) = "K" Then ValorIngreso = "K" Else ValorIngreso = NumSiPuro(v)
            End If
        Case 8, 9
            d = AFecha(v, ok)
            If ok Then ValorIngreso = d
        Case C_FOLIO
            ValorIngreso = Val(KeyFolio(v))
        Case C_ES
            ValorIngreso = UCase$(Txt(v))
        Case 15
            ValorIngreso = UCase$(Txt(v))
        Case 16, 17
            If IsNumeric(Txt(v)) Then ValorIngreso = CDbl(Txt(v))
        Case Else
            If VarType(v) = vbString Then ValorIngreso = Trim$(CStr(v))
    End Select
End Function

'==============================================================================
' MOVIMIENTOS DEL DÍA · SALIDAS (hoja SALIDAS, botón REGISTRAR SALIDAS)
' La boleta sale de CUSTODIA el mismo día (cobro, devolución, canje, refoliado u otro) y queda en
' HISTORIAL BAJAS con su fecha y motivo. Si Contabilidad aún la informa, el cruce no la busca en las cajas
' y la cuadratura la cuenta como "salida registrada".
'==============================================================================
Public Sub RegistrarSalidas()
    Dim wsS As Worksheet, wsC As Worksheet, wsH As Worksheet
    Dim a As Variant, c As Variant, nS As Long, nC As Long
    Dim r As Long, j As Long, k As String, motivo As String, msg As String, idx As Long
    Dim dC As Object, dH As Object, dVistos As Object, dQuitar As Object
    Dim errores() As String, valida() As Boolean, motivos() As String, fechas() As Double, res() As Variant
    Dim nOk As Long, nErr As Long, nHist As Long, nKeep As Long, nRest As Long, nBaj As Long
    Dim nCobro As Long, nDevol As Long, nCanje As Long, nRefol As Long, nOtro As Long
    Dim hist() As Variant, keep() As Variant, rest() As Variant
    Dim hoy As Double, d As Double, ok As Boolean
    Dim etapa As String, rutaResp As String, t0 As Double, msgErr As String, numErr As Long

    On Error GoTo Fallo
    etapa = "leyendo la hoja SALIDAS"
    Set wsS = Hoja(H_SAL): Set wsC = Hoja(H_CUST): Set wsH = Hoja(H_HIST)
    nS = UltimaFilaDatos(wsS, S_OBS) - FILA_INI + 1
    If nS <= 0 Then
        Msj "No hay salidas para registrar en la hoja SALIDAS." & vbCrLf & _
            "Escribe el folio, elige el motivo y presiona REGISTRAR SALIDAS.", vbInformation, TIT
        Exit Sub
    End If
    a = wsS.Cells(FILA_INI, 1).Resize(nS, NC_SAL).Value2

    etapa = "leyendo CUSTODIA"
    nC = NumFilas(wsC)
    Set dC = NuevoDic()
    If nC > 0 Then
        c = Leer(wsC, NC_CUST)
        For r = 1 To nC
            k = KeyFolio(c(r, C_FOLIO))
            If k <> "" Then
                If Not dC.Exists(k) Then dC.Add k, r
            End If
        Next r
    End If
    Set dH = DicFolios(wsH)
    Set dVistos = NuevoDic()

    ' --- Validar fila por fila
    etapa = "validando las filas"
    hoy = CDbl(Date)
    ReDim errores(1 To nS): ReDim valida(1 To nS): ReDim motivos(1 To nS): ReDim fechas(1 To nS)
    For r = 1 To nS
        If Not FilaVacia(a, r, S_OBS) Then
            msg = ""
            motivo = ""
            d = hoy
            k = KeyFolio(a(r, S_FOLIO))
            If Not EsFolioNumerico(k) Then
                msg = "Folio vacío o no numérico."
            Else
                If dVistos.Exists(k) Then
                    msg = "El folio " & k & " está repetido en esta hoja."
                Else
                    dVistos.Add k, r
                End If
                If msg = "" And Not dC.Exists(k) Then
                    If dH.Exists(k) Then
                        msg = "Ese folio ya salió de custodia (figura en HISTORIAL BAJAS)."
                    Else
                        msg = "El folio " & k & " no está en CUSTODIA."
                    End If
                End If
            End If
            If msg = "" Then
                motivo = MotivoCanonico(a(r, S_MOTIVO))
                If motivo = "" Then msg = "Elige el motivo de la lista (COBRO, DEVOLUCIÓN, CANJE, REFOLIADO u OTRO)."
            End If
            If msg = "" And Txt(a(r, S_FECHA)) <> "" Then
                d = AFecha(a(r, S_FECHA), ok)
                If Not ok Then
                    msg = "La fecha de salida no es una fecha válida."
                ElseIf d > hoy Then
                    msg = "La fecha de salida no puede ser futura."
                End If
            End If
            If msg = "" And (motivo = "OTRO" Or motivo = "CANJE") And Txt(a(r, S_OBS)) = "" Then
                msg = "Con motivo " & motivo & " escribe en Observación el detalle (por ejemplo, el folio de la boleta que la reemplaza)."
            End If
            If msg = "" Then
                valida(r) = True
                motivos(r) = motivo
                fechas(r) = d
                nOk = nOk + 1
                Select Case motivo
                    Case "COBRO": nCobro = nCobro + 1
                    Case "DEVOLUCIÓN": nDevol = nDevol + 1
                    Case "CANJE": nCanje = nCanje + 1
                    Case "REFOLIADO": nRefol = nRefol + 1
                    Case "OTRO": nOtro = nOtro + 1
                End Select
            Else
                errores(r) = msg
                nErr = nErr + 1
            End If
        End If
    Next r

    Desproteger wsS
    ReDim res(1 To nS, 1 To 1)
    For r = 1 To nS
        If errores(r) <> "" Then res(r, 1) = "ERROR: " & errores(r)
    Next r
    wsS.Cells(FILA_INI, S_RES).Resize(nS, 1).Value2 = res
    Proteger wsS
    If nOk = 0 Then
        Msj "No se registró ninguna salida: " & nErr & " fila(s) tienen errores." & vbCrLf & _
            "Mira la columna 'Resultado del registro' de cada fila, corrígelas y vuelve a presionar REGISTRAR SALIDAS.", vbExclamation, TIT
        Exit Sub
    End If

    If Msj(nOk & " boleta(s) saldrán de CUSTODIA y quedarán en HISTORIAL BAJAS:" & vbCrLf & vbCrLf & _
           "   • COBRO: " & nCobro & vbCrLf & "   • DEVOLUCIÓN: " & nDevol & vbCrLf & "   • CANJE: " & nCanje & vbCrLf & _
           "   • REFOLIADO: " & nRefol & vbCrLf & "   • OTRO: " & nOtro & _
           IIf(nErr > 0, vbCrLf & vbCrLf & nErr & " fila(s) con errores quedarán en la hoja con el detalle.", "") & _
           vbCrLf & vbCrLf & "¿Confirmas?", vbQuestion + vbYesNo + vbDefaultButton2, "Registrar salidas") = vbNo Then Exit Sub

    t0 = Timer
    etapa = "guardando el respaldo"
    If Not Respaldo("antes_salidas", rutaResp) Then Exit Sub
    Acelerar True

    etapa = "armando los movimientos"
    ReDim hist(1 To nOk, 1 To NC_HIST)
    Set dQuitar = NuevoDic()
    For r = 1 To nS
        If valida(r) Then
            k = KeyFolio(a(r, S_FOLIO))
            idx = dC(k)
            dQuitar.Add k, 1
            nHist = nHist + 1
            For j = 1 To NDAT: hist(nHist, j) = c(idx, j): Next j
            hist(nHist, C_BAJ_FING) = c(idx, C_CUST_FING)
            hist(nHist, C_BAJ_PER) = c(idx, C_CUST_PER)
            hist(nHist, C_HIST_FBAJA) = fechas(r)
            hist(nHist, C_HIST_PERBAJA) = NombreMes(CDate(fechas(r)))
            hist(nHist, C_HIST_MOTIVO) = motivos(r)
            hist(nHist, C_HIST_OBS) = Txt(a(r, S_OBS))
        End If
    Next r
    ReDim keep(1 To nC, 1 To NC_CUST)
    For r = 1 To nC
        If Not dQuitar.Exists(KeyFolio(c(r, C_FOLIO))) Then
            nKeep = nKeep + 1
            For j = 1 To NC_CUST: keep(nKeep, j) = c(r, j): Next j
        End If
    Next r
    If nC - nKeep <> nHist Then
        Err.Raise vbObjectError + 3, , "Las salidas validadas (" & nHist & ") no coinciden con las que salen de CUSTODIA (" & (nC - nKeep) & "). No se modificó nada."
    End If

    etapa = "agregando al HISTORIAL BAJAS"
    Desproteger wsH
    QuitarFiltros wsH
    EscribirBloques wsH, UltimaFila(wsH) + 1, hist, nHist, NC_HIST
    AplicarFiltro wsH, NC_HIST
    Proteger wsH

    etapa = "quitando las boletas de CUSTODIA"
    Desproteger wsC
    Escribir wsC, keep, nKeep, NC_CUST
    Proteger wsC

    etapa = "dejando en SALIDAS solo las filas con errores"
    ReDim rest(1 To nErr + 1, 1 To NC_SAL)
    For r = 1 To nS
        If errores(r) <> "" Then
            nRest = nRest + 1
            For j = 1 To S_OBS: rest(nRest, j) = a(r, j): Next j
            rest(nRest, S_RES) = "ERROR: " & errores(r)
        End If
    Next r
    Desproteger wsS
    wsS.Range(wsS.Cells(FILA_INI, 1), wsS.Cells(FILA_INI + nS - 1, NC_SAL)).ClearContents
    If nRest > 0 Then EscribirDirecto wsS, FILA_INI, rest, nRest, NC_SAL
    Proteger wsS

    etapa = "actualizando alertas, cuadratura e indicadores"
    CruzarBajas nBaj
    CruzarPorArquearSilencioso
    ActualizarIndicadores
    Acelerar False

    Msj "Salidas registradas:" & vbCrLf & vbCrLf & _
        "   • Boletas que salieron de CUSTODIA: " & nHist & vbCrLf & _
        "   • CUSTODIA queda con " & FmtMiles(nKeep) & " documentos" & vbCrLf & _
        "   • Filas con errores que siguen en SALIDAS: " & nRest & vbCrLf & vbCrLf & _
        "Respaldo: " & Mid$(rutaResp, InStrRev(rutaResp, "\") + 1) & vbCrLf & "Tiempo: " & Format(Timer - t0, "0.0") & " s", _
        vbInformation, "Salidas registradas · v" & VERSION_MACRO
    Exit Sub

Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    Acelerar False
    ProtegerTodas
    Msj "No se pudieron registrar las salidas." & vbCrLf & vbCrLf & _
        "Paso en que falló: " & etapa & vbCrLf & "Detalle: (" & numErr & ") " & msgErr & vbCrLf & vbCrLf & _
        IIf(rutaResp <> "", "Para volver atrás abre el respaldo:" & vbCrLf & rutaResp, "No se alcanzó a modificar nada."), _
        vbCritical, "Error · v" & VERSION_MACRO
End Sub

' Cuando llega la GLOBAL: las boletas ingresadas a mano que Contabilidad ya informa se completan con sus datos
' (solo se llenan los campos vacíos) y su Observación pasa de "INGRESO MANUAL" a "INGRESO VERIFICADO".
Private Sub CompletarIngresosManuales(ByRef nComp As Long, ByVal periodo As String)
    Dim wsC As Worksheet, c As Variant, g As Variant, dG As Object, fila() As Variant
    Dim nC As Long, nG As Long, r As Long, j As Long, k As String, gr As Long, hay As Boolean
    nComp = 0
    Set wsC = Hoja(H_CUST)
    nC = NumFilas(wsC)
    nG = NumFilas(Hoja(H_GLOBAL))
    If nC = 0 Or nG = 0 Then Exit Sub
    c = Leer(wsC, NC_CUST)
    For r = 1 To nC
        If Left$(Txt(c(r, C_CUST_OBS)), Len(MARCA_MANUAL)) = MARCA_MANUAL Then
            hay = True
            Exit For
        End If
    Next r
    If Not hay Then Exit Sub
    g = Leer(Hoja(H_GLOBAL), NDAT)
    Set dG = NuevoDic()
    For r = 1 To nG
        k = KeyFolio(g(r, C_FOLIO))
        If k <> "" Then
            If Not dG.Exists(k) Then dG.Add k, r
        End If
    Next r
    Desproteger wsC
    For r = 1 To nC
        If Left$(Txt(c(r, C_CUST_OBS)), Len(MARCA_MANUAL)) = MARCA_MANUAL Then
            k = KeyFolio(c(r, C_FOLIO))
            If dG.Exists(k) Then
                gr = dG(k)
                For j = 1 To NDAT
                    If Txt(c(r, j)) = "" And Txt(g(gr, j)) <> "" Then c(r, j) = g(gr, j)
                Next j
                c(r, C_CUST_OBS) = "INGRESO VERIFICADO en GLOBAL " & periodo & Mid$(Txt(c(r, C_CUST_OBS)), Len(MARCA_MANUAL) + 1)
                ReDim fila(1 To 1, 1 To NC_CUST)
                For j = 1 To NC_CUST: fila(1, j) = c(r, j): Next j
                EscribirBloques wsC, FILA_INI + r - 1, fila, 1, NC_CUST
                nComp = nComp + 1
            End If
        End If
    Next r
    Proteger wsC
End Sub

'==============================================================================
' AVISO AUTOMÁTICO DE BOLETAS VENCIDAS EN CUSTODIA
' Vencida = F.Término anterior a HOY. Al abrir el libro: se actualiza la línea de INICIO y se avisa (una vez
' al día). Después de cada proceso la línea de INICIO se actualiza sola. El botón VENCIDAS las filtra.
'==============================================================================
Private Sub ContarVencimientos(ByRef nVenc As Long, ByRef nPorVencer As Long)
    Dim ws As Worksheet, n As Long, v As Variant, r As Long, d As Double, hoy As Double, ok As Boolean
    nVenc = 0: nPorVencer = 0
    Set ws = Hoja(H_CUST)
    n = NumFilas(ws)
    If n = 0 Then Exit Sub
    v = LeerColumna(ws, C_FTERM, FILA_INI, FILA_INI + n - 1)
    hoy = CDbl(Date)
    For r = 1 To n
        d = AFecha(v(r, 1), ok)
        If ok Then
            If d < hoy Then
                nVenc = nVenc + 1
            ElseIf d <= hoy + DIAS_POR_VENCER Then
                nPorVencer = nPorVencer + 1
            End If
        End If
    Next r
End Sub

Private Sub ActualizarLineaVencidas(ByVal nVenc As Long, ByVal nPorVencer As Long)
    Dim wsI As Worksheet
    On Error Resume Next
    Set wsI = Hoja(H_INICIO)
    Desproteger wsI
    With wsI.Range(K_VENC)
        If nVenc > 0 Then
            .Value = "ATENCIÓN: " & FmtMiles(nVenc) & " boleta(s) VENCIDA(S) en CUSTODIA" & _
                IIf(nPorVencer > 0, "   ·   " & FmtMiles(nPorVencer) & " vencen en los próximos " & DIAS_POR_VENCER & " días", "") & _
                "   (botón VENCIDAS para verlas)"
            .MergeArea.Interior.Color = RGB(252, 228, 228)
            .MergeArea.Font.Color = RGB(156, 0, 6)
        ElseIf nPorVencer > 0 Then
            .Value = "Sin boletas vencidas en CUSTODIA   ·   " & FmtMiles(nPorVencer) & " vencen en los próximos " & DIAS_POR_VENCER & " días"
            .MergeArea.Interior.Color = RGB(255, 242, 204)
            .MergeArea.Font.Color = RGB(156, 87, 0)
        Else
            .Value = "Sin boletas vencidas ni por vencer (próximos " & DIAS_POR_VENCER & " días) en CUSTODIA."
            .MergeArea.Interior.Color = RGB(226, 239, 218)
            .MergeArea.Font.Color = RGB(55, 86, 35)
        End If
        .MergeArea.Font.Bold = True
    End With
    Proteger wsI
End Sub

' Al abrir el libro: actualiza la línea de INICIO y, si hay vencidas (o por vencer), avisa una vez al día
Private Sub AvisarVencidas()
    Dim nVenc As Long, nPorVencer As Long, ultimo As Double, s As String, texto As String
    ContarVencimientos nVenc, nPorVencer
    ActualizarLineaVencidas nVenc, nPorVencer
    If nVenc = 0 And nPorVencer = 0 Then Exit Sub
    On Error Resume Next
    s = ThisWorkbook.Names(NOMBRE_AVISO).RefersTo
    On Error GoTo 0
    If Left$(s, 1) = "=" Then ultimo = Val(Mid$(s, 2))
    If ultimo = CDbl(Date) And Not gModoPrueba Then Exit Sub      ' ya se avisó hoy
    On Error Resume Next
    ThisWorkbook.Names(NOMBRE_AVISO).Delete
    ThisWorkbook.Names.Add Name:=NOMBRE_AVISO, RefersTo:="=" & CStr(CLng(Date)), Visible:=False
    On Error GoTo 0
    If nVenc > 0 Then
        texto = "Hay " & FmtMiles(nVenc) & " boleta(s) VENCIDA(S) en CUSTODIA (F.Término anterior a hoy)." & _
                IIf(nPorVencer > 0, vbCrLf & "Además, " & FmtMiles(nPorVencer) & " vencen en los próximos " & DIAS_POR_VENCER & " días.", "") & _
                vbCrLf & vbCrLf & "¿Quieres ver las vencidas ahora?" & vbCrLf & _
                "(Este aviso aparece una vez al día; el estado siempre está en la portada INICIO.)"
        If Msj(texto, vbExclamation + vbYesNo, "Aviso de vencimientos") = vbYes Then VerVencidas
    Else
        Msj "No hay boletas vencidas en CUSTODIA, pero " & FmtMiles(nPorVencer) & " vencen en los próximos " & DIAS_POR_VENCER & " días.", _
            vbInformation, "Aviso de vencimientos"
    End If
End Sub

' Botón VENCIDAS: filtra CUSTODIA por F.Término anterior a hoy
Public Sub VerVencidas()
    Dim ws As Worksheet, nVenc As Long, nPorVencer As Long, etapa As String, msgErr As String, numErr As Long
    On Error GoTo Fallo
    etapa = "contando las boletas vencidas"
    ContarVencimientos nVenc, nPorVencer
    If nVenc = 0 Then
        Msj "Hoy no hay boletas vencidas en CUSTODIA." & IIf(nPorVencer > 0, vbCrLf & FmtMiles(nPorVencer) & " vencen en los próximos " & DIAS_POR_VENCER & " días.", ""), vbInformation, TIT
        Exit Sub
    End If
    Set ws = Hoja(H_CUST)
    etapa = "aplicando el filtro en CUSTODIA"
    Desproteger ws
    QuitarFiltros ws
    If Not ws.AutoFilterMode Then AplicarFiltro ws, NC_CUST
    ws.Range(ws.Cells(FILA_CAB, 1), ws.Cells(UltimaFila(ws), NC_CUST)).AutoFilter Field:=C_FTERM, Criteria1:="<" & CStr(CLng(Date))
    Proteger ws
    Application.Goto ws.Range("A" & FILA_INI), True
    Msj "Se muestran las " & FmtMiles(nVenc) & " boleta(s) vencidas en CUSTODIA (F.Término anterior a hoy)." & vbCrLf & vbCrLf & _
        "Para volver a ver todas, quita el filtro de la columna F.Término.", vbInformation, "Boletas vencidas"
    Exit Sub
Fallo:
    numErr = Err.Number: msgErr = Err.Description
    On Error Resume Next
    ProtegerTodas
    Msj "No se pudo filtrar CUSTODIA." & vbCrLf & vbCrLf & "Paso en que falló: " & etapa & vbCrLf & _
        "Detalle: (" & numErr & ") " & msgErr, vbCritical, "Error · v" & VERSION_MACRO
End Sub

'==============================================================================
' AYUDAS DE LAS HOJAS DE MOVIMIENTOS
'==============================================================================
' Última fila con algún dato en las primeras nCols columnas (no depende de la columna Folio)
Private Function UltimaFilaDatos(ws As Worksheet, ByVal nCols As Long) As Long
    Dim c As Long, u As Long, m As Long
    For c = 1 To nCols
        u = ws.Cells(ws.Rows.Count, c).End(xlUp).Row
        If u > m Then m = u
    Next c
    If m < FILA_INI Then m = FILA_INI - 1
    UltimaFilaDatos = m
End Function

Private Function FilaVacia(a As Variant, ByVal r As Long, ByVal nCols As Long) As Boolean
    Dim j As Long
    FilaVacia = True
    For j = 1 To nCols
        If Txt(a(r, j)) <> "" Then
            FilaVacia = False
            Exit Function
        End If
    Next j
End Function

' Texto de solo dígitos (sin ceros a la izquierda) -> número, como lo entrega Contabilidad
Private Function NumSiPuro(ByVal v As Variant) As Variant
    Dim s As String
    NumSiPuro = v
    If VarType(v) <> vbString Then Exit Function
    s = Trim$(CStr(v))
    If Len(s) = 0 Or Len(s) > 15 Then Exit Function
    If s Like "*[!0-9]*" Then Exit Function
    If Left$(s, 1) = "0" And Len(s) > 1 Then Exit Function
    NumSiPuro = Val(s)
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

' Escribe un arreglo tal cual (sin apóstrofes): para hojas cuyas columnas de texto ya tienen formato Texto
Private Sub EscribirDirecto(ws As Worksheet, ByVal filaDestino As Long, datos As Variant, ByVal nFil As Long, ByVal nCols As Long)
    Dim t() As Variant, r As Long, j As Long
    ReDim t(1 To nFil, 1 To nCols)
    For r = 1 To nFil
        For j = 1 To nCols
            t(r, j) = datos(r, j)
        Next j
    Next r
    ws.Cells(filaDestino, 1).Resize(nFil, nCols).Value2 = t
End Sub

Public Sub IrIngresos()
    IrA H_ING
End Sub
Public Sub IrSalidas()
    IrA H_SAL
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
    If nombre = H_ING Or nombre = H_SAL Then Hoja(nombre).Range("A" & FILA_INI).Select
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
    nArq = 0: nPrev = 0: nRef = 0: nOk = 0: nSal = 0
    Set dH = DicFolios(Hoja(H_HIST))               ' folios que ya salieron de custodia (aunque Contabilidad aún los informe)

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
    Dim k As String, kd As String, alerta As String, corte As Double
    Dim dG As Object, dGDoc As Object, dGDocN As Object, dMarca As Object, baj() As Variant

    Set wsG = Hoja(H_GLOBAL): Set wsC = Hoja(H_CUST): Set wsB = Hoja(H_BAJ)
    Set dG = NuevoDic(): Set dGDoc = NuevoDic(): Set dGDocN = NuevoDic(): Set dMarca = NuevoDic()
    nBaj = 0
    corte = FechaCorte()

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
        If Not dG.Exists(k) Then
            nBaj = nBaj + 1
            For j = 1 To NDAT: baj(nBaj, j) = c(r, j): Next j
            baj(nBaj, C_BAJ_FING) = c(r, C_CUST_FING)
            baj(nBaj, C_BAJ_PER) = c(r, C_CUST_PER)
            alerta = ""
            If Left$(Txt(c(r, C_CUST_OBS)), Len(MARCA_MANUAL)) = MARCA_MANUAL Then alerta = "INGRESO MANUAL reciente: aún no viene en GLOBAL"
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
    Dim enC As Long, enA As Long, enI As Long, enIenA As Long, enH As Long, sinC As Long, nVenc As Long, nPorVenc As Long

    Set dC = NuevoDic(): Set dA = NuevoDic(): Set dV = NuevoDic()
    Set dH = DicFolios(Hoja(H_HIST))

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
            FmtMiles(enC) & " en CUSTODIA  +  " & FmtMiles(enA) & " por arquear  +  " & _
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
    ContarVencimientos nVenc, nPorVenc
    ActualizarLineaVencidas nVenc, nPorVenc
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
