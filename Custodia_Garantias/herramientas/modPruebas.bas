Attribute VB_Name = "modPruebas"
Option Explicit
'==============================================================================
' ARNÉS DE PRUEBAS AUTOMÁTICAS · Control de Custodia de Garantías
' SOLO para la COPIA DE PRUEBA. Este módulo NO va en el libro final.
'
' Ejecuta las macros reales (modCustodia) en "modo prueba" (sin cuadros de diálogo)
' y compara lo esperado contra lo obtenido. Deja un archivo TSV con los resultados:
'   id <TAB> descripción <TAB> esperado <TAB> obtenido <TAB> OK/FALLA <TAB> segundos
' Lo invoca probar.ps1:  Run "modPruebas.EjecutarPruebas", rutaArchivoNoviembre, rutaLog
'==============================================================================

Private mSal As String
Private mFallas As Long, mTotal As Long
Private mRutaNov As String, mRutaVariante As String
Private mFolioE(1 To 3) As Double, mFolioN(1 To 2) As Double, mFolioB(1 To 2) As Double
Private mMarcaA(1 To 2) As Double, mMarcaB As Double
Private mCust0 As Long

Public Function EjecutarPruebas(ByVal rutaNov As String, ByVal rutaLog As String) As String
    Dim i As Long, etapa As String, f As Integer

    If InStr(1, UCase$(ThisWorkbook.Name), "PRUEBA", vbBinaryCompare) = 0 Then
        EjecutarPruebas = "ABORTADO: por seguridad solo corro en un libro cuyo nombre contenga PRUEBA."
        Exit Function
    End If
    mSal = "": mFallas = 0: mTotal = 0: mRutaNov = rutaNov
    Meta "excel_version", Application.Version
    Meta "excel_build", CStr(Application.Build)
    Meta "bitness", Bitness()
    Meta "macro", modCustodia.VERSION_MACRO
    Meta "inicio", Format(Now, "yyyy-mm-dd hh:nn:ss")

    modCustodia.gModoPrueba = True
    modCustodia.gPruebaRespuesta = 0
    modCustodia.gPruebaPeriodo = ""
    mRutaVariante = Left$(rutaLog, InStrRev(rutaLog, "\")) & "Variante_columnas_desordenadas.xlsx"

    For i = 0 To 6
        etapa = "T" & i
        On Error Resume Next
        Err.Clear
        Select Case i
            Case 0: T0_EstadoInicial
            Case 1: T1_CargaNoviembre
            Case 2: T5_ArchivoVariante
            Case 3: T6_BuscarFolio
            Case 4: T2_Consolidar
            Case 5: T3_Bajas
            Case 6: T4_RecargaConservaMarcas
        End Select
        If Err.Number <> 0 Then
            Reg etapa & ".ERR", "La prueba se interrumpió por un error", "sin errores", "(" & Err.Number & ") " & Err.Description, False, 0
        End If
        On Error GoTo 0
    Next i
    On Error Resume Next
    T8_Respaldos
    modCustodia.gModoPrueba = False
    On Error GoTo 0

    Meta "fin", Format(Now, "yyyy-mm-dd hh:nn:ss")
    Meta "total_pruebas", CStr(mTotal)
    Meta "fallas", CStr(mFallas)
    f = FreeFile
    Open rutaLog For Output As #f
    Print #f, mSal;
    Close #f
    EjecutarPruebas = mTotal & " pruebas · " & mFallas & " falla(s)"
End Function

'------------------------------------------------------------------------------
' T0 · Estado inicial de octubre (sección 3 del prompt)
'------------------------------------------------------------------------------
Private Sub T0_EstadoInicial()
    Reg "T0.1", "CUSTODIA: filas", 20214, Filas("CUSTODIA")
    Reg "T0.2", "CUSTODIA: monto en pesos (col. Q)", "3362467198362", FmtEntero(SumaCol("CUSTODIA", 17))
    Reg "T0.3", "CUSTODIA: folios repetidos", 0, Repetidos("CUSTODIA")
    Reg "T0.4", "CUSTODIA: período 'Octubre 2026 (base inicial)'", 20214, ContarIgual("CUSTODIA", 19, "Octubre 2026 (base inicial)")
    Reg "T0.5", "CUSTODIA: F. Ingreso en blanco", 20214, ContarVacios("CUSTODIA", 18)
    Reg "T0.6", "INCIDENCIAS vigentes", 44, ContarIgual("INCIDENCIAS", 21, "VIGENTE")
    Reg "T0.7", "Incidencias que están en CUSTODIA", 0, Interseccion("INCIDENCIAS", "CUSTODIA")
    Reg "T0.8", "GLOBAL octubre: filas", 20258, Filas("GLOBAL")
    Reg "T0.9", "Cuadratura (INICIO Q10)", "CUADRA", CStr(Hoja("INICIO").Range("Q10").Value2)
    Reg "T0.10", "Hojas protegidas", 7, HojasProtegidas()
    Reg "T0.11", "Celdas con fórmula en hojas de datos", 0, CeldasConFormula("CUSTODIA") + CeldasConFormula("GLOBAL") + CeldasConFormula("INCIDENCIAS")
End Sub

'------------------------------------------------------------------------------
' T1 · Cargar noviembre con el botón 1 (valores calculados de forma independiente)
'------------------------------------------------------------------------------
Private Sub T1_CargaNoviembre()
    Dim t0 As Double, seg As Double, i As Long, v As Variant, nTxt As Long, nNum As Long, nEq As Long
    modCustodia.gPruebaArchivo = mRutaNov
    modCustodia.gPruebaPeriodo = ""
    t0 = Timer
    modCustodia.CargarGlobal
    seg = Timer - t0

    Reg "T1.1", "Período propuesto (INICIO B7)", "Noviembre 2026", CStr(Hoja("INICIO").Range("B7").Value2)
    Reg "T1.2", "Fecha de corte guardada", "30-11-2026", FechaCorteTxt()
    Reg "T1.3", "Documentos GLOBAL noviembre", 20351, Filas("GLOBAL")
    Reg "T1.4", "  Vigentes (V)", 20096, ContarIgual("GLOBAL", 13, "V")
    Reg "T1.5", "  Sin certificar (S)", 255, ContarIgual("GLOBAL", 13, "S")
    Reg "T1.6", "Monto en pesos GLOBAL", "3484711788895", FmtEntero(SumaCol("GLOBAL", 17))
    Reg "T1.7", "Ya en custodia (GLOBAL en CUSTODIA)", 19798, Interseccion("GLOBAL", "CUSTODIA")
    Reg "T1.8", "POR ARQUEAR", 553, Filas("POR ARQUEAR")
    Reg "T1.9", "  de ellos, incidencias previas", 44, ContarPrefijo("POR ARQUEAR", 18, "INCIDENCIA PREVIA")
    Reg "T1.10", "  de ellos, posibles refoliados", 51, ContarContiene("POR ARQUEAR", 18, "POSIBLE REFOLIADO")
    Reg "T1.11", "Alertas de BAJA", 416, Filas("BAJAS")
    Reg "T1.12", "  de ellas, refoliados", 47, ContarContiene("BAJAS", 20, "REFOLIADO")
    Reg "T1.13", "  de ellas, VENCIDA (F.Término <= corte)", 286, ContarContiene("BAJAS", 20, "VENCIDA")
    Reg "T1.14", "CUSTODIA no se modifica al cargar", 20214, Filas("CUSTODIA")
    Reg "T1.15", "Cuadratura (INICIO Q10)", "CUADRA", CStr(Hoja("INICIO").Range("Q10").Value2)
    Reg "T1.16", "Texto de cuadratura (INICIO B10)", _
        "Cuadratura GLOBAL:  20.351  =  19.798 en CUSTODIA  +  553 por arquear  +  0 incidencias   (44 vigentes ya están en POR ARQUEAR)", _
        CStr(Hoja("INICIO").Range("B10").Value2)
    Reg "T1.17", "Indicadores INICIO (E7 / H7 / K7 / N7 / Q7)", "20351/20214/553/44/416", _
        Hoja("INICIO").Range("E7").Value2 & "/" & Hoja("INICIO").Range("H7").Value2 & "/" & Hoja("INICIO").Range("K7").Value2 & "/" & _
        Hoja("INICIO").Range("N7").Value2 & "/" & Hoja("INICIO").Range("Q7").Value2
    Reg "T1.18", "El resumen informa 'Ya en custodia: 19.798'", "SÍ", IIf(InStr(1, modCustodia.gUltimoMensaje, "Ya en custodia: 19.798") > 0, "SÍ", "NO")
    Reg "T1.19", "Glosas que empiezan con '=' quedan como texto (no fórmula)", 2, GlosasIgual("GLOBAL")
    Reg "T1.20", "Celdas con fórmula en GLOBAL", 0, CeldasConFormula("GLOBAL")
    v = Columna("GLOBAL", 3)
    For i = 1 To UBound(v, 1)
        If VarType(v(i, 1)) = vbString Then nTxt = nTxt + 1 Else nNum = nNum + 1
    Next i
    Reg "T1.21", "Docto. conserva su tipo: texto / número", "2478/17873", nTxt & "/" & nNum
    Reg "T1.22", "Tiempo de carga y cruce (meta < 30 s)", "< 30", Format(seg, "0.0"), (seg < 30), seg
End Sub

'------------------------------------------------------------------------------
' T5 · Archivo con columnas en otro orden y una fila de totales al final
'------------------------------------------------------------------------------
Private Sub T5_ArchivoVariante()
    Dim t0 As Double, seg As Double
    CrearVariante mRutaNov, mRutaVariante
    modCustodia.gPruebaArchivo = mRutaVariante
    t0 = Timer
    modCustodia.CargarGlobal
    seg = Timer - t0
    Reg "T5.1", "Variante: reconoce columnas por nombre", "SÍ", IIf(InStr(1, modCustodia.gUltimoMensaje, "otro orden") > 0, "SÍ", "NO")
    Reg "T5.2", "Variante: ignora la fila de totales", "SÍ", IIf(InStr(1, modCustodia.gUltimoMensaje, "Se ignoraron 1 fila") > 0, "SÍ", "NO")
    Reg "T5.3", "Variante: documentos GLOBAL", 20351, Filas("GLOBAL")
    Reg "T5.4", "Variante: monto en pesos GLOBAL", "3484711788895", FmtEntero(SumaCol("GLOBAL", 17))
    Reg "T5.5", "Variante: POR ARQUEAR / BAJAS", "553/416", Filas("POR ARQUEAR") & "/" & Filas("BAJAS")
    Reg "T5.6", "Variante: cuadratura", "CUADRA", CStr(Hoja("INICIO").Range("Q10").Value2)
    Reg "T5.7", "Variante: tiempo (meta < 30 s)", "< 30", Format(seg, "0.0"), (seg < 30), seg
End Sub

Private Sub CrearVariante(ByVal origen As String, ByVal destino As String)
    Dim wbN As Workbook, wbV As Workbook, wsN As Worksheet, wsV As Worksheet
    Dim n As Long, j As Long, m As Double, mo As Double, r As Long, v As Variant
    Set wbN = Workbooks.Open(Filename:=origen, UpdateLinks:=0, ReadOnly:=True)
    Set wsN = wbN.Worksheets(1)
    n = wsN.Cells(wsN.Rows.Count, 12).End(xlUp).Row
    Set wbV = Workbooks.Add
    Set wsV = wbV.Worksheets(1)
    wsV.Name = wsN.Name
    For j = 1 To 17                                       ' columnas en orden inverso: Q..A
        wsN.Range(wsN.Cells(1, j), wsN.Cells(n, j)).Copy wsV.Cells(1, 18 - j)
    Next j
    Application.CutCopyMode = False
    v = wsN.Range(wsN.Cells(2, 17), wsN.Cells(n, 17)).Value2     ' Monto en pesos
    For r = 1 To UBound(v, 1)
        m = m + v(r, 1)
    Next r
    v = wsN.Range(wsN.Cells(2, 16), wsN.Cells(n, 16)).Value2     ' Monto Origen
    For r = 1 To UBound(v, 1)
        mo = mo + v(r, 1)
    Next r
    wsV.Cells(n + 1, 17).Value2 = "TOTAL"                 ' C.F (última columna en la variante)
    wsV.Cells(n + 1, 1).Value2 = m                        ' Monto en pesos
    wsV.Cells(n + 1, 2).Value2 = mo                       ' Monto Origen
    wsV.Cells(n + 1, 6).Value2 = n - 1                    ' Folio con un número: debe ignorarse (sin Docto ni RUT)
    Application.DisplayAlerts = False
    wbV.SaveAs Filename:=destino, FileFormat:=xlOpenXMLWorkbook
    Application.DisplayAlerts = True
    wbV.Close SaveChanges:=False
    wbN.Close SaveChanges:=False
    ThisWorkbook.Activate
End Sub

'------------------------------------------------------------------------------
' T6 · Buscar folio: en CUSTODIA, en POR ARQUEAR, con formato distinto e inexistente
'------------------------------------------------------------------------------
Private Sub T6_BuscarFolio()
    Dim fCust As String, fArq As String, v As Variant
    v = Columna("CUSTODIA", 12): fCust = CStr(CLng(v(1, 1)))
    v = Columna("POR ARQUEAR", 12): fArq = CStr(CLng(v(1, 1)))

    modCustodia.gPruebaTexto = fCust
    modCustodia.BuscarFolio
    Reg "T6.1", "Folio en CUSTODIA: lo encuentra y lo informa", "SÍ", IIf(InStr(1, modCustodia.gUltimoMensaje, "CUSTODIA") > 0, "SÍ", "NO")
    Reg "T6.2", "Folio en CUSTODIA: lleva a la hoja y la fila", "CUSTODIA/6", ActiveSheet.Name & "/" & ActiveCell.Row

    modCustodia.gPruebaTexto = fArq
    modCustodia.BuscarFolio
    Reg "T6.3", "Folio en POR ARQUEAR: lo encuentra y lo informa", "SÍ", IIf(InStr(1, modCustodia.gUltimoMensaje, "POR ARQUEAR") > 0, "SÍ", "NO")
    Reg "T6.4", "Folio en POR ARQUEAR: lleva a la hoja", "POR ARQUEAR", ActiveSheet.Name

    modCustodia.gPruebaTexto = "999999999"
    modCustodia.BuscarFolio
    Reg "T6.5", "Folio inexistente: avisa que no está", "SÍ", IIf(InStr(1, modCustodia.gUltimoMensaje, "no está en ninguna hoja") > 0, "SÍ", "NO")

    modCustodia.gPruebaTexto = " 0" & fCust & " "
    modCustodia.BuscarFolio
    Reg "T6.6", "Folio con espacios y cero a la izquierda", "SÍ", IIf(InStr(1, modCustodia.gUltimoMensaje, "CUSTODIA") > 0, "SÍ", "NO")

    modCustodia.gPruebaTexto = "abc"
    modCustodia.BuscarFolio
    Reg "T6.7", "Texto no numérico: lo rechaza con aviso", "SÍ", IIf(InStr(1, modCustodia.gUltimoMensaje, "debe ser un número") > 0, "SÍ", "NO")
    Reg "T6.8", "Buscar no deja hojas desprotegidas", 7, HojasProtegidas()
End Sub

'------------------------------------------------------------------------------
' T2 · Marcar 3 ENCONTRADO + 2 NO ENCONTRADO y consolidar
'------------------------------------------------------------------------------
Private Sub T2_Consolidar()
    Dim ws As Worksheet, fl(1 To 5) As Long, i As Long, k As Long
    Dim cust0 As Long, inc0 As Long, arq0 As Long, t0 As Double, seg As Double, v As Variant

    Set ws = Hoja("POR ARQUEAR")
    v = ws.Range("A6").Resize(Filas("POR ARQUEAR"), 20).Value2
    For i = 1 To UBound(v, 1)                              ' 5 documentos limpios: sin alerta ni marca
        If Trim$(CStr(v(i, 18))) = "" And Trim$(CStr(v(i, 19))) = "" Then
            k = k + 1
            fl(k) = i + 5
            If k = 5 Then Exit For
        End If
    Next i
    For i = 1 To 3
        mFolioE(i) = ws.Cells(fl(i), 12).Value2
        ws.Cells(fl(i), 19).Value = "ENCONTRADO"
    Next i
    For i = 1 To 2
        mFolioN(i) = ws.Cells(fl(3 + i), 12).Value2
        ws.Cells(fl(3 + i), 19).Value = "NO ENCONTRADO"
        ws.Cells(fl(3 + i), 20).Value = "Prueba: no estaba en la caja"
    Next i
    cust0 = Filas("CUSTODIA"): inc0 = Filas("INCIDENCIAS"): arq0 = Filas("POR ARQUEAR")
    mCust0 = cust0

    t0 = Timer
    modCustodia.ConsolidarArqueo
    seg = Timer - t0

    Reg "T2.1", "CUSTODIA +3", cust0 + 3, Filas("CUSTODIA")
    Reg "T2.2", "INCIDENCIAS +2", inc0 + 2, Filas("INCIDENCIAS")
    Reg "T2.3", "POR ARQUEAR -5 (pendientes)", arq0 - 5, Filas("POR ARQUEAR")
    Reg "T2.4", "Cuadratura sigue cuadrando", "CUADRA", CStr(Hoja("INICIO").Range("Q10").Value2)
    Reg "T2.5", "Los 3 ENCONTRADO están en CUSTODIA", 3, EnHoja(mFolioE, "CUSTODIA")
    Reg "T2.6", "Los 2 NO ENCONTRADO están en INCIDENCIAS", 2, EnHoja(mFolioN, "INCIDENCIAS")
    Reg "T2.7", "Ninguno de los 5 sigue en POR ARQUEAR", 0, EnHoja(mFolioE, "POR ARQUEAR") + EnHoja(mFolioN, "POR ARQUEAR")
    Reg "T2.8", "F. Ingreso = hoy y período en las 3 nuevas de CUSTODIA", 3, ContarIngresoHoy(mFolioE, CStr(Hoja("INICIO").Range("B7").Value2))
    Reg "T2.9", "Incidencias nuevas quedan VIGENTE", 46, ContarIgual("INCIDENCIAS", 21, "VIGENTE")
    Reg "T2.10", "Texto de cuadratura", _
        "Cuadratura GLOBAL:  20.351  =  19.801 en CUSTODIA  +  548 por arquear  +  2 incidencias   (44 vigentes ya están en POR ARQUEAR)", _
        CStr(Hoja("INICIO").Range("B10").Value2)
    Reg "T2.11", "Tiempo de consolidar", "-", Format(seg, "0.0"), True, seg
End Sub

'------------------------------------------------------------------------------
' T3 · Bajas: rechazo de OTRO sin observación; luego 2 bajas válidas
'------------------------------------------------------------------------------
Private Sub T3_Bajas()
    Dim ws As Worksheet, cust0 As Long, hist0 As Long, baj0 As Long, t0 As Double, seg As Double, v As Variant

    Set ws = Hoja("BAJAS")
    cust0 = Filas("CUSTODIA"): hist0 = Filas("HISTORIAL BAJAS"): baj0 = Filas("BAJAS")

    ws.Cells(8, 21).Value = "OTRO"                        ' tercera fila, sin observación
    modCustodia.ProcesarBajas
    Reg "T3.1", "OTRO sin Observación se rechaza", "SÍ", IIf(InStr(1, modCustodia.gUltimoMensaje, "OTRO sin Observación") > 0, "SÍ", "NO")
    Reg "T3.2", "...y no mueve nada", cust0 & "/" & hist0, Filas("CUSTODIA") & "/" & Filas("HISTORIAL BAJAS")
    ws.Cells(8, 21).Value = ""

    mFolioB(1) = ws.Cells(6, 12).Value2
    mFolioB(2) = ws.Cells(7, 12).Value2
    ws.Cells(6, 21).Value = "COBRO"
    ws.Cells(7, 21).Value = "DEVOLUCIÓN"
    ws.Cells(7, 22).Value = "Prueba: devuelta al banco"
    t0 = Timer
    modCustodia.ProcesarBajas
    seg = Timer - t0

    Reg "T3.3", "CUSTODIA -2", cust0 - 2, Filas("CUSTODIA")
    Reg "T3.4", "HISTORIAL BAJAS +2", hist0 + 2, Filas("HISTORIAL BAJAS")
    Reg "T3.5", "BAJAS pendientes -2", baj0 - 2, Filas("BAJAS")
    Reg "T3.6", "Los 2 folios ya no están en CUSTODIA", 0, EnHoja(mFolioB, "CUSTODIA")
    Reg "T3.7", "Motivos en HISTORIAL (col. V)", "COBRO/DEVOLUCIÓN", MotivosHist()
    Reg "T3.8", "Fecha de baja = hoy y período de baja", "SÍ", IIf(HistFechaOk(), "SÍ", "NO")
    Reg "T3.9", "Cuadratura sigue cuadrando", "CUADRA", CStr(Hoja("INICIO").Range("Q10").Value2)
    Reg "T3.10", "Tiempo de procesar bajas", "-", Format(seg, "0.0"), True, seg
End Sub

'------------------------------------------------------------------------------
' T4 · Volver a cargar el mismo archivo: las marcas pendientes se conservan
'------------------------------------------------------------------------------
Private Sub T4_RecargaConservaMarcas()
    Dim wsA As Worksheet, wsB As Worksheet, v As Variant, i As Long, k As Long, t0 As Double, seg As Double, fila As Long

    Set wsA = Hoja("POR ARQUEAR"): Set wsB = Hoja("BAJAS")
    v = wsA.Range("A6").Resize(Filas("POR ARQUEAR"), 20).Value2
    For i = 1 To UBound(v, 1)
        If Trim$(CStr(v(i, 19))) = "" Then
            k = k + 1
            mMarcaA(k) = v(i, 12)
            wsA.Cells(i + 5, 19).Value = "ENCONTRADO"
            wsA.Cells(i + 5, 20).Value = "marca " & k
            If k = 2 Then Exit For
        End If
    Next i
    mMarcaB = wsB.Cells(6, 12).Value2
    wsB.Cells(6, 21).Value = "REFOLIADO"
    wsB.Cells(6, 22).Value = "marca baja"

    modCustodia.gPruebaArchivo = mRutaNov
    t0 = Timer
    modCustodia.CargarGlobal
    seg = Timer - t0

    Reg "T4.1", "POR ARQUEAR tras recargar (GLOBAL - CUSTODIA)", 550, Filas("POR ARQUEAR")
    Reg "T4.2", "BAJAS tras recargar", 414, Filas("BAJAS")
    Reg "T4.3", "CUSTODIA no cambia al recargar (+3 consolidados, -2 bajas)", mCust0 + 1, Filas("CUSTODIA")
    k = 0
    For i = 1 To 2
        fila = FolioEnHoja(mMarcaA(i), "POR ARQUEAR")
        If fila > 0 Then
            If CStr(wsA.Cells(fila, 19).Value2) = "ENCONTRADO" And CStr(wsA.Cells(fila, 20).Value2) = "marca " & i Then k = k + 1
        End If
    Next i
    Reg "T4.4", "Marcas de POR ARQUEAR conservadas (RESULTADO + observación)", 2, k
    fila = FolioEnHoja(mMarcaB, "BAJAS")
    Reg "T4.5", "Marca de BAJAS conservada (ACCIÓN + observación)", "REFOLIADO/marca baja", _
        IIf(fila > 0, CStr(wsB.Cells(fila, 21).Value2) & "/" & CStr(wsB.Cells(fila, 22).Value2), "no está")
    Reg "T4.6", "Las 46 incidencias vigentes aparecen como INCIDENCIA PREVIA", 46, ContarPrefijo("POR ARQUEAR", 18, "INCIDENCIA PREVIA")
    Reg "T4.7", "Cuadratura", "CUADRA", CStr(Hoja("INICIO").Range("Q10").Value2)
    Reg "T4.8", "Tiempo de recarga (meta < 30 s)", "< 30", Format(seg, "0.0"), (seg < 30), seg
    Reg "T4.9", "Hojas protegidas al final", 7, HojasProtegidas()
End Sub

'------------------------------------------------------------------------------
' T8 · Respaldos automáticos
'------------------------------------------------------------------------------
Private Sub T8_Respaldos()
    Dim carpeta As String
    carpeta = ThisWorkbook.Path & "\Respaldos"
    Reg "T8.1", "Existe la carpeta Respaldos junto al archivo", "SÍ", IIf(Dir(carpeta, vbDirectory) <> "", "SÍ", "NO")
    Reg "T8.2", "Respaldo antes de cargar", "SÍ", IIf(Dir(carpeta & "\*_antes_cargar.xlsm") <> "", "SÍ", "NO")
    Reg "T8.3", "Respaldo antes de consolidar", "SÍ", IIf(Dir(carpeta & "\*_antes_consolidar.xlsm") <> "", "SÍ", "NO")
    Reg "T8.4", "Respaldo antes de procesar bajas", "SÍ", IIf(Dir(carpeta & "\*_antes_bajas.xlsm") <> "", "SÍ", "NO")
End Sub

'==============================================================================
' UTILIDADES PARA probar.ps1 (prueba de reapertura y de los botones)
'==============================================================================
Public Sub PruebaModo(ByVal activo As Boolean, ByVal respuestaSiNo As Long)
    modCustodia.gModoPrueba = activo
    modCustodia.gPruebaRespuesta = respuestaSiNo          ' 0 = Sí · 7 = No
    modCustodia.gPruebaArchivo = ""
    modCustodia.gPruebaTexto = ""
    modCustodia.gPruebaPeriodo = ""
End Sub

Public Function PruebaUltimoMensaje() As String
    PruebaUltimoMensaje = modCustodia.gUltimoMensaje
End Function

Public Function PruebaBitness() As String
    PruebaBitness = Bitness()
End Function

'==============================================================================
' AYUDAS DE LECTURA Y REGISTRO
'==============================================================================
Private Sub Meta(ByVal clave As String, ByVal valor As String)
    mSal = mSal & "META" & vbTab & clave & vbTab & valor & vbCrLf
End Sub

' Registra una prueba. 'ok' opcional: si no viene, compara esperado y obtenido como texto.
Private Sub Reg(ByVal id As String, ByVal desc As String, ByVal esperado As Variant, ByVal obtenido As Variant, _
                Optional ByVal ok As Variant, Optional ByVal seg As Double = 0)
    Dim bien As Boolean
    If IsMissing(ok) Then
        bien = (CStr(esperado) = CStr(obtenido))
    Else
        bien = CBool(ok)
    End If
    mTotal = mTotal + 1
    If Not bien Then mFallas = mFallas + 1
    mSal = mSal & id & vbTab & Limpia(desc) & vbTab & Limpia(CStr(esperado)) & vbTab & Limpia(CStr(obtenido)) & vbTab & _
           IIf(bien, "OK", "FALLA") & vbTab & IIf(seg > 0, Format(seg, "0.0"), "") & vbCrLf
End Sub

Private Function Limpia(ByVal s As String) As String
    Limpia = Replace(Replace(Replace(s, vbTab, " "), vbCrLf, " / "), vbLf, " / ")
End Function

Private Function Bitness() As String
#If Win64 Then
    Bitness = "64 bits"
#Else
    Bitness = "32 bits"
#End If
End Function

Private Function Hoja(ByVal nombre As String) As Worksheet
    Set Hoja = ThisWorkbook.Worksheets(nombre)
End Function

Private Function Filas(ByVal h As String) As Long
    Dim u As Long
    u = Hoja(h).Cells(Hoja(h).Rows.Count, 12).End(xlUp).Row
    If u >= 6 Then Filas = u - 5
End Function

' Columna de datos como arreglo 2D (n x 1); Empty si la hoja no tiene filas
Private Function Columna(ByVal h As String, ByVal c As Long) As Variant
    Dim n As Long, t() As Variant
    n = Filas(h)
    If n = 0 Then
        Columna = Empty
    ElseIf n = 1 Then
        ReDim t(1 To 1, 1 To 1)
        t(1, 1) = Hoja(h).Cells(6, c).Value2
        Columna = t
    Else
        Columna = Hoja(h).Range(Hoja(h).Cells(6, c), Hoja(h).Cells(5 + n, c)).Value2
    End If
End Function

Private Function SumaCol(ByVal h As String, ByVal c As Long) As Double
    Dim v As Variant, i As Long
    v = Columna(h, c)
    If IsEmpty(v) Then Exit Function
    For i = 1 To UBound(v, 1)
        If IsNumeric(v(i, 1)) Then SumaCol = SumaCol + CDbl(v(i, 1))
    Next i
End Function

Private Function FmtEntero(ByVal x As Double) As String
    FmtEntero = Format(x, "0")
End Function

Private Function ContarIgual(ByVal h As String, ByVal c As Long, ByVal valor As String) As Long
    Dim v As Variant, i As Long
    v = Columna(h, c)
    If IsEmpty(v) Then Exit Function
    For i = 1 To UBound(v, 1)
        If StrComp(Trim$(CStr(v(i, 1))), valor, vbTextCompare) = 0 Then ContarIgual = ContarIgual + 1
    Next i
End Function

Private Function ContarContiene(ByVal h As String, ByVal c As Long, ByVal parte As String) As Long
    Dim v As Variant, i As Long
    v = Columna(h, c)
    If IsEmpty(v) Then Exit Function
    For i = 1 To UBound(v, 1)
        If InStr(1, CStr(v(i, 1)), parte, vbTextCompare) > 0 Then ContarContiene = ContarContiene + 1
    Next i
End Function

Private Function ContarPrefijo(ByVal h As String, ByVal c As Long, ByVal pref As String) As Long
    Dim v As Variant, i As Long
    v = Columna(h, c)
    If IsEmpty(v) Then Exit Function
    For i = 1 To UBound(v, 1)
        If Left$(CStr(v(i, 1)), Len(pref)) = pref Then ContarPrefijo = ContarPrefijo + 1
    Next i
End Function

Private Function ContarVacios(ByVal h As String, ByVal c As Long) As Long
    Dim v As Variant, i As Long
    v = Columna(h, c)
    If IsEmpty(v) Then Exit Function
    For i = 1 To UBound(v, 1)
        If Trim$(CStr(v(i, 1))) = "" Then ContarVacios = ContarVacios + 1
    Next i
End Function

Private Function Repetidos(ByVal h As String) As Long
    Dim v As Variant, i As Long, d As Object
    Set d = CreateObject("Scripting.Dictionary")
    v = Columna(h, 12)
    If IsEmpty(v) Then Exit Function
    For i = 1 To UBound(v, 1)
        If d.Exists(CStr(v(i, 1))) Then Repetidos = Repetidos + 1 Else d.Add CStr(v(i, 1)), 1
    Next i
End Function

' Cuántos folios de la hoja h1 están también en la hoja h2
Private Function Interseccion(ByVal h1 As String, ByVal h2 As String) As Long
    Dim v As Variant, i As Long, d As Object
    Set d = CreateObject("Scripting.Dictionary")
    v = Columna(h2, 12)
    If IsEmpty(v) Then Exit Function
    For i = 1 To UBound(v, 1)
        d(CStr(v(i, 1))) = 1
    Next i
    v = Columna(h1, 12)
    If IsEmpty(v) Then Exit Function
    For i = 1 To UBound(v, 1)
        If d.Exists(CStr(v(i, 1))) Then Interseccion = Interseccion + 1
    Next i
End Function

' Fila (en la hoja) donde está el folio; 0 si no está
Private Function FolioEnHoja(ByVal folio As Double, ByVal h As String) As Long
    Dim v As Variant, i As Long
    v = Columna(h, 12)
    If IsEmpty(v) Then Exit Function
    For i = 1 To UBound(v, 1)
        If CDbl(v(i, 1)) = folio Then
            FolioEnHoja = i + 5
            Exit Function
        End If
    Next i
End Function

' Cuántos de los folios del arreglo están en la hoja
Private Function EnHoja(folios() As Double, ByVal h As String) As Long
    Dim i As Long
    For i = LBound(folios) To UBound(folios)
        If FolioEnHoja(folios(i), h) > 0 Then EnHoja = EnHoja + 1
    Next i
End Function

Private Function ContarIngresoHoy(folios() As Double, ByVal periodo As String) As Long
    Dim i As Long, f As Long, ws As Worksheet
    Set ws = Hoja("CUSTODIA")
    For i = LBound(folios) To UBound(folios)
        f = FolioEnHoja(folios(i), "CUSTODIA")
        If f > 0 Then
            If CLng(ws.Cells(f, 18).Value2) = CLng(Date) And CStr(ws.Cells(f, 19).Value2) = periodo Then ContarIngresoHoy = ContarIngresoHoy + 1
        End If
    Next i
End Function

Private Function MotivosHist() As String
    Dim v As Variant, i As Long
    v = Columna("HISTORIAL BAJAS", 22)
    If IsEmpty(v) Then Exit Function
    For i = 1 To UBound(v, 1)
        MotivosHist = MotivosHist & IIf(i > 1, "/", "") & CStr(v(i, 1))
    Next i
End Function

Private Function HistFechaOk() As Boolean
    Dim ws As Worksheet, per As String, i As Long, ok As Boolean
    Set ws = Hoja("HISTORIAL BAJAS")
    per = CStr(Hoja("INICIO").Range("B7").Value2)
    ok = (Filas("HISTORIAL BAJAS") >= 2)
    For i = 6 To 7
        If CLng(ws.Cells(i, 20).Value2) <> CLng(Date) Or CStr(ws.Cells(i, 21).Value2) <> per Then ok = False
    Next i
    HistFechaOk = ok
End Function

Private Function GlosasIgual(ByVal h As String) As Long
    Dim v As Variant, i As Long
    v = Columna(h, 11)
    If IsEmpty(v) Then Exit Function
    For i = 1 To UBound(v, 1)
        If VarType(v(i, 1)) = vbString Then
            If Left$(CStr(v(i, 1)), 1) = "=" Then GlosasIgual = GlosasIgual + 1
        End If
    Next i
End Function

Private Function CeldasConFormula(ByVal h As String) As Long
    Dim r As Range
    On Error Resume Next
    Set r = Hoja(h).UsedRange.SpecialCells(xlCellTypeFormulas)
    If Not r Is Nothing Then CeldasConFormula = r.Cells.Count
End Function

Private Function HojasProtegidas() As Long
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.ProtectContents Then HojasProtegidas = HojasProtegidas + 1
    Next ws
End Function

Private Function FechaCorteTxt() As String
    Dim s As String
    On Error Resume Next
    s = ThisWorkbook.Names("FechaCorteGlobal").RefersTo
    If Left$(s, 1) = "=" Then FechaCorteTxt = Format(Val(Mid$(s, 2)), "dd-mm-yyyy")
End Function
