# NOTA v2.1: este script corresponde a la v2.0 (no crea las hojas INGRESOS/SALIDAS ni los botones nuevos). Para armar el .xlsm usar herramientas/sin_excel/armar_xlsm.py.
<#
.SYNOPSIS
    Construye CONTROL_CUSTODIA_GARANTIAS.xlsm a partir de la planilla original (el original NO se modifica).

.DESCRIPTION
    Requiere Windows con Microsoft Excel instalado (se maneja por COM).
    Pasos:
      1. Copia el original a una carpeta de trabajo (nunca toca el original; se comprueba con SHA-256).
      2. Aplica los cambios de estructura aprobados (ver salida\CAMBIOS.md):
           - BAJAS: lista de ACCION = COBRO / DEVOLUCION / REFOLIADO / OTRO (+ formato condicional y textos).
           - HISTORIAL BAJAS: nueva columna "Motivo" (V); "Observacion" pasa a W (la hoja esta vacia).
           - Nombre oculto FechaCorteGlobal = 31-10-2026 (corte de la base inicial de octubre).
           - Textos de INICIO (version 2.0).
      3. Guarda como .xlsm, importa modCustodia.bas y el codigo de ThisWorkbook.
      4. Verifica que los 23 botones tengan su macro asignada.
      5. Comprueba que el original sigue identico.

    Si "Confiar en el acceso al modelo de objetos de proyectos de VBA" esta desactivado, el script SE DETIENE
    y te explica como activarlo (no intenta saltarselo).

.PARAMETER Original   Ruta de CONTROL_CUSTODIA_GARANTIAS.xlsx (por defecto: carpeta superior de /herramientas).
.PARAMETER Destino    Ruta del .xlsm a generar (por defecto: salida\CONTROL_CUSTODIA_GARANTIAS.xlsm).
.PARAMETER ConPruebas Importa tambien herramientas\modPruebas.bas (SOLO para la copia de prueba).

.EXAMPLE
    .\herramientas\construir.ps1
#>
[CmdletBinding()]
param(
    [string]$Original = '',
    [string]$Destino  = '',
    [switch]$ConPruebas
)

$ErrorActionPreference = 'Stop'
$CLAVE = 'tesoreria'
$raiz  = Split-Path $PSScriptRoot -Parent
if (-not $Original) { $Original = Join-Path $raiz 'CONTROL_CUSTODIA_GARANTIAS.xlsx' }
if (-not $Destino)  { $Destino  = Join-Path $raiz 'salida\CONTROL_CUSTODIA_GARANTIAS.xlsm' }
$modulo = Join-Path $raiz 'salida\src\modCustodia.bas'
$thisWb = Join-Path $raiz 'salida\src\ThisWorkbook.txt'
$mPrueb = Join-Path $PSScriptRoot 'modPruebas.bas'

function RGBc([int]$r, [int]$g, [int]$b) { return $r + 256 * $g + 65536 * $b }
function Soltar($o) { if ($o) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) } }
function Paso($t) { Write-Host ("`n== " + $t) -ForegroundColor Cyan }
function Ok($t)   { Write-Host ("   OK  " + $t) -ForegroundColor Green }
function Aviso($t){ Write-Host ("   !!  " + $t) -ForegroundColor Yellow }

foreach ($f in @($Original, $modulo, $thisWb)) {
    if (-not (Test-Path -LiteralPath $f)) { throw "No encuentro: $f" }
}
if ($ConPruebas -and -not (Test-Path -LiteralPath $mPrueb)) { throw "No encuentro: $mPrueb" }

$carpetaDestino = Split-Path $Destino -Parent
New-Item -ItemType Directory -Force -Path $carpetaDestino | Out-Null
Start-Transcript -Path (Join-Path $carpetaDestino 'construccion_log.txt') -Force | Out-Null

$hashAntes = (Get-FileHash -LiteralPath $Original -Algorithm SHA256).Hash
$trabajo   = Join-Path $carpetaDestino '_trabajo.xlsx'
$xl = $null; $wb = $null; $codigoSalida = 0

try {
    Paso 'Excel'
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $true                 # visible: si Excel muestra un cuadro de error de VBA, lo veras
    $xl.DisplayAlerts = $false
    $xl.AutomationSecurity = 1          # solo para ESTA instancia automatizada: permite ejecutar macros del libro que abre el script
    $bits = 'no determinado'
    try { $bits = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction Stop).Platform } catch { }
    Ok ("Excel {0} (build {1}) · plataforma Office: {2}" -f $xl.Version, $xl.Build, $bits)

    Paso 'Copia de trabajo (el original no se toca)'
    Copy-Item -LiteralPath $Original -Destination $trabajo -Force
    $wb = $xl.Workbooks.Open($trabajo)
    foreach ($ws in $wb.Worksheets) { [void]$ws.Unprotect($CLAVE) }
    Ok ("Hojas: " + (($wb.Worksheets | ForEach-Object { $_.Name }) -join ' | '))

    # --- BAJAS: lista de ACCION con motivos
    Paso 'BAJAS: motivos de baja'
    $b = $wb.Worksheets.Item('BAJAS')
    $sepLista = ','
    try { $sepLista = [string]$xl.International(5) } catch { }   # separador de listas de la configuracion regional
    if (-not $sepLista) { $sepLista = ',' }
    $lista = ('COBRO', 'DEVOLUCIÓN', 'REFOLIADO', 'OTRO') -join $sepLista
    $rng = $b.Range('U6:U100000')
    $rng.Validation.Delete()
    [void]$rng.Validation.Add(3, 1, 1, $lista)       # xlValidateList, xlValidAlertStop, xlBetween
    $rng.Validation.IgnoreBlank = $true
    $rng.Validation.InCellDropdown = $true
    $rng.Validation.InputTitle   = 'Motivo de la baja'
    $rng.Validation.InputMessage = 'Elige COBRO, DEVOLUCIÓN, REFOLIADO u OTRO solo si ya confirmaste el motivo. OTRO exige Observación.'
    $rng.Validation.ErrorTitle   = 'Valor no válido'
    $rng.Validation.ErrorMessage = 'Usa la lista: COBRO, DEVOLUCIÓN, REFOLIADO u OTRO (o deja vacío).'
    $rng.Validation.ShowInput = $true
    $rng.Validation.ShowError = $true
    # formato condicional: cualquier motivo se resalta como antes "DAR DE BAJA" (rojo suave)
    $rng.FormatConditions.Delete()
    $fc = $rng.FormatConditions.Add(1, 4, '=""')     # xlCellValue, xlNotEqual a vacio
    $fc.Font.Bold = $true
    $fc.Font.Color = (RGBc 156 0 6)
    $fc.Interior.Color = (RGBc 255 199 206)
    $b.Range('A2').Value2 = 'Contabilidad ya no informa estos documentos. Confirma el motivo (COBRO, DEVOLUCIÓN, REFOLIADO u OTRO), elígelo en la columna ACCIÓN y presiona PROCESAR BAJAS.'
    Ok 'Lista, formato condicional y texto actualizados'

    # --- HISTORIAL BAJAS: columna Motivo (V); Observacion pasa a W
    Paso 'HISTORIAL BAJAS: columna Motivo'
    $h = $wb.Worksheets.Item('HISTORIAL BAJAS')
    $filasHist = $h.Cells.Item($h.Rows.Count, 12).End(-4162).Row
    if ($filasHist -ge 6) { throw 'HISTORIAL BAJAS ya tiene datos: no inserto la columna sin consultar.' }
    [void]$h.Range('V:V').Insert()
    [void]$h.Range('U5').Copy()
    [void]$h.Range('V5').PasteSpecial(-4122)         # xlPasteFormats
    $xl.CutCopyMode = 0
    $h.Range('V5').Value2 = 'Motivo'
    $h.Columns.Item(22).ColumnWidth = 16.7
    if ($h.AutoFilterMode) { $h.AutoFilterMode = $false }
    [void]$h.Range('A5:W6').AutoFilter()
    $h.Range('A2').Value2 = 'Documentos que salieron de CUSTODIA, con fecha, período y motivo de la baja (COBRO, DEVOLUCIÓN, REFOLIADO u OTRO).'
    Ok ("Encabezados R5:W5 -> " + ((($h.Range('R5:W5').Value2) | ForEach-Object { $_ }) -join ' | '))

    # --- Nombre oculto con la fecha de corte de la base inicial (31-10-2026, segun B8 de INICIO)
    Paso 'Fecha de corte inicial'
    $serial = [int]([datetime]'2026-10-31').ToOADate()
    [void]$wb.Names.Add('FechaCorteGlobal', "=$serial", $false)
    Ok ("FechaCorteGlobal = $serial (31-10-2026)")

    # --- Textos de INICIO
    Paso 'INICIO: textos'
    $i = $wb.Worksheets.Item('INICIO')
    $i.Range('H19').Value2 = 'Documentos que están en CUSTODIA pero Contabilidad ya no informa. Elige el motivo en ACCIÓN (COBRO, DEVOLUCIÓN, REFOLIADO u OTRO) y presiona PROCESAR BAJAS dentro de la hoja.'
    $i.Range('B25').Value2 = 'Versión 2.0 · diciembre 2026 · Tesorería SERVIU RM'
    Ok 'H19 y B25 actualizados'

    # --- Guardar como .xlsm
    Paso 'Guardar como .xlsm'
    if (Test-Path -LiteralPath $Destino) { Remove-Item -LiteralPath $Destino -Force }
    $wb.SaveAs($Destino, 52)                          # xlOpenXMLWorkbookMacroEnabled
    Ok $Destino

    # --- VBA: comprobar acceso al modelo de objetos (NO se intenta saltar)
    Paso 'Acceso al proyecto VBA'
    try { $vbp = $wb.VBProject; [void]$vbp.VBComponents.Count }
    catch {
        Write-Host ''
        Write-Host 'Excel NO permite el acceso al modelo de objetos de proyectos de VBA.' -ForegroundColor Red
        Write-Host 'Actívalo así y vuelve a ejecutar este script:' -ForegroundColor Red
        Write-Host '  Excel > Archivo > Opciones > Centro de confianza > Configuración del Centro de confianza >' -ForegroundColor Red
        Write-Host '  Configuración de macros > marcar "Confiar en el acceso al modelo de objetos de proyectos de VBA".' -ForegroundColor Red
        $codigoSalida = 2
        throw 'VBA_NO_CONFIABLE'
    }
    Ok 'Acceso permitido'

    Paso 'Importar el código'
    [void]$vbp.VBComponents.Import($modulo)
    if ($ConPruebas) { [void]$vbp.VBComponents.Import($mPrueb) }
    $cm = $vbp.VBComponents.Item('ThisWorkbook').CodeModule
    if ($cm.CountOfLines -gt 0) { $cm.DeleteLines(1, $cm.CountOfLines) }
    $cm.AddFromString([IO.File]::ReadAllText($thisWb, [Text.Encoding]::UTF8))
    $nl = $vbp.VBComponents.Item('modCustodia').CodeModule.CountOfLines
    Ok ("modCustodia importado ({0} líneas)" -f $nl)
    if ($nl -lt 1000) { throw "modCustodia quedó con solo $nl líneas: la importación falló." }

    Paso 'Compilar el proyecto VBA'
    try {
        $c = $xl.VBE.CommandBars.FindControl(1, 578)   # "Compilar VBAProject"
        if ($c) { $c.Execute(); Ok 'Compilación ejecutada (si Excel mostró un error, corrígelo antes de seguir)' } else { Aviso 'No pude ubicar el comando Compilar; se compilará al primer uso.' }
    } catch { Aviso ('No pude ejecutar la compilación automática: ' + $_.Exception.Message) }

    # --- Botones: 23 en total, cada uno con su macro
    Paso 'Verificar los botones'
    $esperado = @{
        'INICIO'          = @('CargarGlobal', 'IrPorArquear', 'ConsolidarArqueo', 'IrBajas', 'BuscarFolio', 'IrCustodia', 'IrIncidencias', 'IrGlobal', 'IrHistorial')
        'POR ARQUEAR'     = @('IrInicio', 'ConsolidarArqueo', 'BuscarFolio')
        'CUSTODIA'        = @('IrInicio', 'BuscarFolio')
        'INCIDENCIAS'     = @('IrInicio', 'BuscarFolio')
        'BAJAS'           = @('IrInicio', 'ProcesarBajas', 'BuscarFolio')
        'GLOBAL'          = @('IrInicio', 'BuscarFolio')
        'HISTORIAL BAJAS' = @('IrInicio', 'BuscarFolio')
    }
    $totalBotones = 0; $malos = 0
    foreach ($ws in $wb.Worksheets) {
        $esp = $esperado[$ws.Name]
        foreach ($s in $ws.Shapes) {
            if ($s.Type -ne 8) { continue }
            $totalBotones++
            $n = [int]($s.Name -replace '\D', '')           # "Button 3" -> 3
            $macro = $esp[$n - 1]
            $cap = ''; try { $cap = $s.DrawingObject.Caption } catch { }
            $act = $s.OnAction
            if ($act -like "*$macro") { Ok ("{0,-16} {1,-34} -> {2}" -f $ws.Name, $cap, $act) }
            else {
                $malos++
                Aviso ("{0} / {1}: OnAction='{2}' (esperado {3}); lo reasigno" -f $ws.Name, $cap, $act, $macro)
                $s.OnAction = $macro
            }
        }
    }
    if ($totalBotones -ne 23) { Aviso "Se esperaban 23 botones y encontré $totalBotones." } else { Ok '23 botones encontrados' }

    Paso 'Guardar'
    $wb.Save()
    $wb.Close($false); Soltar $wb; $wb = $null

    # --- Verificar en el XML guardado que la lista de motivos quedó con comas (formato del archivo)
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead($Destino)
    try {
        $hallado = $false
        foreach ($e in $zip.Entries) {
            if ($e.FullName -like 'xl/worksheets/sheet*.xml') {
                $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8)
                $x = $sr.ReadToEnd(); $sr.Close()
                if ($x -match '<formula1>"COBRO,DEVOLUCI.N,REFOLIADO,OTRO"</formula1>') { $hallado = $true }
            }
        }
        if ($hallado) { Ok 'Lista de motivos guardada correctamente (COBRO,DEVOLUCIÓN,REFOLIADO,OTRO)' }
        else { Aviso 'La lista de motivos NO quedó como se esperaba en el archivo. Revisa la validación de BAJAS!U6.' }
    } finally { $zip.Dispose() }
}
catch {
    if ($_.Exception.Message -ne 'VBA_NO_CONFIABLE') {
        Write-Host ("ERROR: " + $_.Exception.Message) -ForegroundColor Red
        Write-Host $_.ScriptStackTrace
        $codigoSalida = 1
    }
}
finally {
    if ($wb) { try { $wb.Close($false) } catch { } ; Soltar $wb }
    if ($xl) { try { $xl.Quit() } catch { } ; Soltar $xl }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    if (Test-Path -LiteralPath $trabajo) { Remove-Item -LiteralPath $trabajo -Force -ErrorAction SilentlyContinue }
    $hashDespues = (Get-FileHash -LiteralPath $Original -Algorithm SHA256).Hash
    Paso 'El original'
    if ($hashAntes -eq $hashDespues) { Ok "Sigue idéntico (SHA-256 $hashAntes)" }
    else { Write-Host 'EL ORIGINAL CAMBIÓ. Restáuralo desde tu copia de seguridad.' -ForegroundColor Red; $codigoSalida = 1 }
    Stop-Transcript | Out-Null
}
exit $codigoSalida
