# NOTA v2.1: este script corresponde a la v2.0 (no crea las hojas INGRESOS/SALIDAS ni los botones nuevos). Para armar el .xlsm usar herramientas/sin_excel/armar_xlsm.py.
<#
.SYNOPSIS
    Ejecuta las pruebas obligatorias en Excel real sobre una COPIA DE PRUEBA y genera salida\PRUEBAS.md.

.DESCRIPTION
    Requiere Windows con Microsoft Excel y haber ejecutado antes herramientas\construir.ps1
    (para tener salida\CONTROL_CUSTODIA_GARANTIAS.xlsm limpio, en estado de octubre).

    1. Construye una copia de prueba (con modPruebas) en salida\prueba\.
    2. Ejecuta las pruebas T0..T6 y T8 dentro de Excel (modPruebas.EjecutarPruebas).
    3. Prueba T7: cierra y reabre la copia -> debe abrir en INICIO, hojas protegidas (UserInterfaceOnly)
       y los 23 botones deben responder.
    4. Comprueba que el ENTREGABLE sigue en estado limpio de octubre: los datos de CUSTODIA, GLOBAL e
       INCIDENCIAS (y los indicadores de INICIO) son identicos a los del original (hash SHA-256 de los valores).
    5. Escribe salida\PRUEBAS.md (esperado vs obtenido, tiempos, version y bitness de Excel).

    Las pruebas NUNCA se ejecutan sobre el entregable: el arnes se niega a correr en un libro cuyo nombre no contenga PRUEBA.

.PARAMETER Noviembre  Ruta de Vigentes_y_Sin_Certificar_Noviembre_2026.xlsx (por defecto: carpeta superior de /herramientas).
#>
[CmdletBinding()]
param(
    [string]$Noviembre = '',
    [string]$Original  = '',
    [string]$Entregable = ''
)

$ErrorActionPreference = 'Stop'
$raiz = Split-Path $PSScriptRoot -Parent
if (-not $Noviembre)  { $Noviembre  = Join-Path $raiz 'Vigentes_y_Sin_Certificar_Noviembre_2026.xlsx' }
if (-not $Original)   { $Original   = Join-Path $raiz 'CONTROL_CUSTODIA_GARANTIAS.xlsx' }
if (-not $Entregable) { $Entregable = Join-Path $raiz 'salida\CONTROL_CUSTODIA_GARANTIAS.xlsm' }
$carpetaPrueba = Join-Path $raiz 'salida\prueba'
$prueba = Join-Path $carpetaPrueba 'CONTROL_CUSTODIA_GARANTIAS_PRUEBA.xlsm'
$log    = Join-Path $carpetaPrueba 'resultados_pruebas.tsv'
$md     = Join-Path $raiz 'salida\PRUEBAS.md'

function Soltar($o) { if ($o) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) } }
function Paso($t) { Write-Host ("`n== " + $t) -ForegroundColor Cyan }

foreach ($f in @($Noviembre, $Original, $Entregable)) {
    if (-not (Test-Path -LiteralPath $f)) { throw "No encuentro: $f  (¿ejecutaste antes construir.ps1?)" }
}
$hashOriginal = (Get-FileHash -LiteralPath $Original -Algorithm SHA256).Hash

# ---------- 1. Copia de prueba (limpia cada vez)
Paso 'Construyendo la copia de prueba'
if (Test-Path -LiteralPath $carpetaPrueba) { Remove-Item -LiteralPath $carpetaPrueba -Recurse -Force }
New-Item -ItemType Directory -Force -Path $carpetaPrueba | Out-Null
& (Join-Path $PSScriptRoot 'construir.ps1') -Original $Original -Destino $prueba -ConPruebas
if ($LASTEXITCODE -ne 0) { throw "construir.ps1 terminó con código $LASTEXITCODE (ver salida\prueba\construccion_log.txt)" }

# ---------- Utilidades de comparación de datos
function Get-HashHoja($ws, [int]$nCols) {
    $u = $ws.Cells.Item($ws.Rows.Count, 12).End(-4162).Row     # xlUp
    if ($u -lt 6) { return 'VACIA' }
    $v = $ws.Range($ws.Cells.Item(6, 1), $ws.Cells.Item($u, $nCols)).Value2
    $sb = New-Object System.Text.StringBuilder
    foreach ($x in $v) { [void]$sb.Append([string]$x).Append([char]31) }
    $sha = [Security.Cryptography.SHA256]::Create()
    $h = $sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($sb.ToString()))
    return ('{0} filas · {1}' -f ($u - 5), (($h | ForEach-Object { $_.ToString('x2') }) -join '').Substring(0, 16))
}
function Get-HashInicio($ws) {
    $v = $ws.Range('B6:R10').Value2
    $sb = New-Object System.Text.StringBuilder
    foreach ($x in $v) { [void]$sb.Append([string]$x).Append([char]31) }
    $sha = [Security.Cryptography.SHA256]::Create()
    return (($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($sb.ToString())) | ForEach-Object { $_.ToString('x2') }) -join '').Substring(0, 16)
}

$resultados = New-Object System.Collections.Generic.List[object]
function Agregar($id, $desc, $esp, $obt, $ok, $seg = '') {
    $resultados.Add([pscustomobject]@{ Id = $id; Desc = $desc; Esperado = $esp; Obtenido = $obt; Ok = $ok; Seg = $seg })
}

$xl = $null; $wb = $null; $meta = @{}
try {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $true
    $xl.DisplayAlerts = $false
    $xl.AutomationSecurity = 1       # solo esta instancia automatizada (permite que corran las macros del libro de prueba)

    # ---------- 2. Pruebas dentro de Excel
    Paso 'Ejecutando las pruebas (puede tardar unos minutos)'
    $wb = $xl.Workbooks.Open($prueba)
    $nombre = $wb.Name
    $res = $xl.Run("'$nombre'!modPruebas.EjecutarPruebas", $Noviembre, $log)
    Write-Host "   -> $res"
    $wb.Save()
    $wb.Close($false); Soltar $wb; $wb = $null

    # ---------- 3. T7: cerrar y reabrir
    Paso 'T7: reapertura del libro y botones'
    $wb = $xl.Workbooks.Open($prueba)
    $nombre = $wb.Name
    Agregar 'T7.1' 'Al abrir queda en la hoja INICIO' 'INICIO' $xl.ActiveSheet.Name ($xl.ActiveSheet.Name -eq 'INICIO')
    $prot = 0; $uio = 0
    foreach ($ws in $wb.Worksheets) { if ($ws.ProtectContents) { $prot++ }; if ($ws.ProtectionMode) { $uio++ } }
    Agregar 'T7.2' 'Hojas protegidas al abrir' '7' "$prot" ($prot -eq 7)
    Agregar 'T7.3' 'Protección con UserInterfaceOnly (las macros pueden escribir)' '7' "$uio" ($uio -eq 7)

    [void]$xl.Run("'$nombre'!modPruebas.PruebaModo", $true, 7)       # modo prueba; las preguntas Sí/No se responden NO (no cambia datos)
    $destinoNav = @{ 'IrInicio' = 'INICIO'; 'IrPorArquear' = 'POR ARQUEAR'; 'IrBajas' = 'BAJAS'; 'IrCustodia' = 'CUSTODIA'
                     'IrIncidencias' = 'INCIDENCIAS'; 'IrGlobal' = 'GLOBAL'; 'IrHistorial' = 'HISTORIAL BAJAS' }
    $n = 0; $responden = 0
    foreach ($ws in $wb.Worksheets) {
        foreach ($s in $ws.Shapes) {
            if ($s.Type -ne 8) { continue }
            $n++
            $macro = ($s.OnAction -replace "^.*!", '')
            $cap = ''; try { $cap = $s.DrawingObject.Caption } catch { }
            $ok = $false; $obt = ''
            try {
                [void]$xl.Run("'$nombre'!modCustodia.$macro")
                if ($destinoNav.ContainsKey($macro)) {
                    $obt = "ahora en " + $xl.ActiveSheet.Name
                    $ok = ($xl.ActiveSheet.Name -eq $destinoNav[$macro])
                } else { $obt = 'respondió sin errores'; $ok = $true }
            } catch { $obt = 'ERROR: ' + $_.Exception.Message }
            if ($ok) { $responden++ }
            Agregar ('T7.B{0:00}' -f $n) ("Botón '{0}' ({1}) -> {2}" -f $cap, $ws.Name, $macro) 'responde' $obt $ok
        }
    }
    Agregar 'T7.4' 'Botones que responden' '23 de 23' "$responden de $n" (($responden -eq 23) -and ($n -eq 23))
    [void]$xl.Run("'$nombre'!modPruebas.PruebaModo", $false, 0)
    $wb.Close($false); Soltar $wb; $wb = $null

    # ---------- 4. El entregable sigue limpio (estado de octubre) y el original no cambió
    Paso 'T9: el entregable conserva los datos de octubre'
    $wo = $xl.Workbooks.Open($Original, 0, $true)           # solo lectura
    $we = $xl.Workbooks.Open($Entregable)
    foreach ($par in @(@('CUSTODIA', 20), @('GLOBAL', 17), @('INCIDENCIAS', 21), @('POR ARQUEAR', 20), @('BAJAS', 22), @('HISTORIAL BAJAS', 17))) {
        $hO = Get-HashHoja $wo.Worksheets.Item($par[0]) $par[1]
        $hE = Get-HashHoja $we.Worksheets.Item($par[0]) $par[1]
        Agregar ('T9.' + $par[0]) ("Datos de {0}: entregable = original" -f $par[0]) $hO $hE ($hO -eq $hE)
    }
    $iO = Get-HashInicio $wo.Worksheets.Item('INICIO'); $iE = Get-HashInicio $we.Worksheets.Item('INICIO')
    Agregar 'T9.INICIO' 'Indicadores de INICIO (B6:R10): entregable = original' $iO $iE ($iO -eq $iE)
    $c = $we.Worksheets.Item('CUSTODIA').Cells.Item($we.Worksheets.Item('CUSTODIA').Rows.Count, 12).End(-4162).Row - 5
    Agregar 'T9.CUST' 'CUSTODIA del entregable: filas' '20214' "$c" ($c -eq 20214)
    $inc = ($we.Worksheets.Item('INICIO').Range('Q10').Value2)
    Agregar 'T9.CUAD' 'Cuadratura del entregable (INICIO Q10)' 'CUADRA' "$inc" ($inc -eq 'CUADRA')
    $dir = Join-Path (Split-Path $Entregable -Parent) 'Respaldos'
    Agregar 'T9.RESP' 'El entregable no creó respaldos (nadie lo usó)' 'no existe Respaldos' ($(if (Test-Path $dir) { 'existe' } else { 'no existe Respaldos' })) (-not (Test-Path $dir))
    $wo.Close($false); $we.Close($false); Soltar $wo; Soltar $we
}
finally {
    if ($wb) { try { $wb.Close($false) } catch { } ; Soltar $wb }
    if ($xl) { try { $xl.Quit() } catch { } ; Soltar $xl }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

$hashFinal = (Get-FileHash -LiteralPath $Original -Algorithm SHA256).Hash
Agregar 'T9.ORIG' 'El archivo original sigue idéntico (SHA-256)' $hashOriginal $hashFinal ($hashOriginal -eq $hashFinal)

# ---------- 5. PRUEBAS.md
Paso 'Escribiendo PRUEBAS.md'
$cp1252 = [Text.Encoding]::GetEncoding(1252)
$lineas = [IO.File]::ReadAllLines($log, $cp1252)
$meta = @{}; $filas = New-Object System.Collections.Generic.List[object]
foreach ($l in $lineas) {
    if (-not $l) { continue }
    $p = $l -split "`t"
    if ($p[0] -eq 'META') { $meta[$p[1]] = $p[2]; continue }
    $filas.Add([pscustomobject]@{ Id = $p[0]; Desc = $p[1]; Esperado = $p[2]; Obtenido = $p[3]; Ok = ($p[4] -eq 'OK'); Seg = $p[5] })
}
foreach ($r in $resultados) { $filas.Add($r) }
$fallas = ($filas | Where-Object { -not $_.Ok }).Count

function Celda($s) { return ([string]$s).Replace('|', '\|') }
$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine('# PRUEBAS — Control de Custodia de Garantías')
[void]$sb.AppendLine('')
[void]$sb.AppendLine(('Ejecutado el {0}. Pruebas hechas en **Excel real** sobre una copia (`salida\prueba\`); el entregable no se usó para probar.' -f (Get-Date -Format 'dd-MM-yyyy HH:mm')))
[void]$sb.AppendLine('')
[void]$sb.AppendLine('| Dato | Valor |')
[void]$sb.AppendLine('|---|---|')
[void]$sb.AppendLine(('| Versión de Excel | {0} (build {1}) |' -f $meta['excel_version'], $meta['excel_build']))
[void]$sb.AppendLine(('| **Excel de 32 o 64 bits** | **{0}** |' -f $meta['bitness']))
[void]$sb.AppendLine(('| Versión de la macro | {0} |' -f $meta['macro']))
[void]$sb.AppendLine(('| Resultado | **{0} pruebas · {1} falla(s)** |' -f $filas.Count, $fallas))
[void]$sb.AppendLine('')
[void]$sb.AppendLine('| ID | Prueba | Esperado | Obtenido | Resultado | Tiempo (s) |')
[void]$sb.AppendLine('|---|---|---|---|---|---|')
foreach ($f in $filas) {
    $mark = if ($f.Ok) { 'OK' } else { '**FALLA**' }
    [void]$sb.AppendLine(('| {0} | {1} | {2} | {3} | {4} | {5} |' -f (Celda $f.Id), (Celda $f.Desc), (Celda $f.Esperado), (Celda $f.Obtenido), $mark, (Celda $f.Seg)))
}
[IO.File]::WriteAllText($md, $sb.ToString(), (New-Object Text.UTF8Encoding($true)))
Write-Host ("`nListo: {0}" -f $md) -ForegroundColor Green
Write-Host ("{0} pruebas · {1} falla(s)" -f $filas.Count, $fallas) -ForegroundColor $(if ($fallas -eq 0) { 'Green' } else { 'Red' })
exit $(if ($fallas -eq 0) { 0 } else { 1 })
