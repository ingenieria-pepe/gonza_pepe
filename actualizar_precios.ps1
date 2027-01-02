# ==========================================================================
# actualizar_precios.ps1
# Baja la serie semanal Cepea (Nanica primeira - produtor - Norte SC)
# y la inyecta en index_brasil.html y los demas paneles (entre /*__CEPEA_JSON__*/ y /*__END__*/).
# Ejecutar viernes (Cepea publica viernes a la tarde).
#
# Uso: doble clic, o desde PowerShell:
#   & "C:\Users\Usuario\Desktop\poronga\actualizar_precios.ps1"
# ==========================================================================

$ErrorActionPreference = "Stop"

# Evitar que Windows se suspenda durante la ejecucion del script.
# (Fix tras el 29/05/2026: el sistema entro en suspension a los ~18 min y mato el cron.)
try {
    Add-Type -Name PowerKeepAlive -Namespace Win32Helper -MemberDefinition @"
[System.Runtime.InteropServices.DllImport("kernel32.dll", SetLastError=true)]
public static extern uint SetThreadExecutionState(uint esFlags);
"@ -ErrorAction SilentlyContinue
    # ES_CONTINUOUS (0x80000000) | ES_SYSTEM_REQUIRED (0x00000001)
    [Win32Helper.PowerKeepAlive]::SetThreadExecutionState(0x80000001) | Out-Null
} catch {}

$base = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Definition }

# --- Lector de .xlsx SIN Excel (headless) ----------------------------------
# El servidor NO tiene Office instalado. Excel via COM obliga a Office + una
# sesion de escritorio abierta; ImportExcel (EPPlus) lee y escribe el xlsx directo.
# Instalar una sola vez si falta:  Install-Module ImportExcel -Scope CurrentUser
try {
    Import-Module ImportExcel -ErrorAction Stop
} catch {
    Write-Host "ERROR: falta el modulo ImportExcel (necesario para leer los .xlsx)." -ForegroundColor Red
    Write-Host "       Instalalo con:  Install-Module ImportExcel -Scope CurrentUser -Force" -ForegroundColor Red
    exit 1
}
$fuentes = Join-Path $base "fuentes"
# Lista de archivos HTML a actualizar (todos los que tengan los marcadores Cepea)
$htmlTargets = @(
    (Join-Path $base "index_brasil.html"),
    (Join-Path $base "index_paraguay_bolivia.html")
)
$xlsxPath = Join-Path $fuentes "precios_banana_SC_2023-2026.xlsx"
$jsonPath = Join-Path $fuentes "precios_cepea.json"
$waConfigPath = Join-Path $base "config\whatsapp.json"
$waStatePath  = Join-Path $fuentes "state_whatsapp.json"

# Año de cobertura: actual y 3 anteriores
$anoFinal = (Get-Date).Year
$anoInicial = $anoFinal - 3

# ==========================================================================
# Helpers Excel COM
# (17/09/2026: los lectores de xlsx pasaron a ImportExcel/EPPlus, ver mas arriba. Esto
#  queda solo para limpiar instancias huerfanas de Excel en la laptop; en el servidor no hay Excel.)
# --------------------------------------------------------------------------
# Motivo (02/09/2026): Quit() + ReleaseComObject solo sobre la Application NO
# mata el proceso EXCEL.EXE. Quedaban zombies acumulandose (uno del 19/08 vivio
# 14 dias) y cuando el script intentaba abrir Excel se colgaba esperandolos,
# hasta que el timeout de 1h de la tarea programada mataba la corrida.
# Paso el 02/09 12:00 (LastTaskResult 267014 = task terminated) y dejo el
# dashboard congelado desde el 24/07.
#
# Fix en 3 capas:
#   1. Al arrancar se matan los EXCEL huerfanos (sin ventana = instancias COM
#      abandonadas). Los que tienen ventana son del usuario y NO se tocan.
#   2. Al cerrar se sueltan hojas y workbook ANTES del Quit, con
#      FinalReleaseComObject y GC completo.
#   3. Red de seguridad: se recuerda el PID de NUESTRA instancia y si sobrevive
#      al Quit se lo mata. Surgical: nunca toca otro Excel.
# ==========================================================================

function Clear-ExcelHuerfanos {
    # Mata solo instancias COM abandonadas (MainWindowHandle = 0).
    # Un Excel abierto por el usuario SIEMPRE tiene ventana -> no se toca.
    $huerfanos = @(Get-Process EXCEL -ErrorAction SilentlyContinue |
                   Where-Object { $_.MainWindowHandle -eq 0 })
    foreach ($h in $huerfanos) {
        try {
            $edad = [int]((Get-Date) - $h.StartTime).TotalMinutes
            $h.Kill()
            Write-Host "    [excel] huerfano PID $($h.Id) eliminado (llevaba $edad min)" -ForegroundColor DarkYellow
        } catch {}
    }
    if ($huerfanos.Count -gt 0) { Start-Sleep -Milliseconds 400 }
    return $huerfanos.Count
}

function New-ExcelCOM {
    # Crea la instancia y se guarda su PID para poder matarla despues si hace falta.
    $antes = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    $app = New-Object -ComObject Excel.Application
    $app.Visible = $false
    $app.DisplayAlerts = $false
    $despues = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    $nuevoPid = @($despues | Where-Object { $antes -notcontains $_ }) | Select-Object -First 1
    return [PSCustomObject]@{ App = $app; ProcId = $nuevoPid }
}

function Close-ExcelCOM {
    param(
        $Handle,                 # lo que devolvio New-ExcelCOM
        $Workbook   = $null,
        [object[]]$Extra = @()   # hojas/rangos a soltar primero
    )
    foreach ($o in $Extra) {
        if ($null -ne $o) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) } catch {} }
    }
    if ($null -ne $Workbook) {
        try { $Workbook.Close($false) | Out-Null } catch {}
        try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Workbook) } catch {}
    }
    if ($null -ne $Handle -and $null -ne $Handle.App) {
        try { $Handle.App.Quit() | Out-Null } catch {}
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Handle.App) } catch {}
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect()

    # Red de seguridad: si NUESTRO proceso sobrevivio, matarlo.
    if ($null -ne $Handle -and $Handle.ProcId) {
        Start-Sleep -Milliseconds 400
        $p = Get-Process -Id $Handle.ProcId -ErrorAction SilentlyContinue
        if ($p) {
            try { $p.Kill(); Write-Host "    [excel] PID $($Handle.ProcId) no cerro solo, forzado" -ForegroundColor DarkYellow } catch {}
        }
    }
}

$nHuerfanos = Clear-ExcelHuerfanos
if ($nHuerfanos -gt 0) {
    Write-Host "[excel] $nHuerfanos instancia(s) huerfana(s) limpiada(s) antes de arrancar" -ForegroundColor Yellow
}

# Fingerprint de browser para sitios con proteccion anti-bot.
# hfbrasil.org.br empezo a devolver 403 al UA pelado "Mozilla/5.0" (detectado
# 03/09/2026 — hasta el 02/09 andaba). Necesita UA completo + Accept/Accept-Language.
# NO usar esto para las APIs (NASA POWER, Open-Meteo): ahi el UA simple va bien.
$UA_BROWSER = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36"
$HDR_BROWSER = @{
    'Accept'                    = 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8'
    'Accept-Language'           = 'pt-BR,pt;q=0.9,es;q=0.8,en;q=0.7'
    'Upgrade-Insecure-Requests' = '1'
}

# --------------------------------------------------------------------------
# REGISTRO DE FALLAS DEL PIPELINE  [agregado 04/09/2026]
#
# Antes, si el paso 1 fallaba el script hacia `exit 1` y moria ANTES del paso
# de WhatsApp — o sea fallaba justo de la forma que apaga el canal por el que
# te enterarias. Paso de verdad: Cepea empezo a dar 403 y la tarea murio con
# codigo 1 durante dias sin avisar a nadie.
# Ahora cada paso que falla se anota aca y el pipeline sigue con lo que pueda;
# al final se manda un WhatsApp de fallas. Solo se aborta si de verdad no hay
# nada con que seguir.
# --------------------------------------------------------------------------
$script:fallosPipeline = @()
function Add-Falla {
    param([string]$Paso, [string]$Detalle, [switch]$Fatal)
    $script:fallosPipeline += [PSCustomObject]@{ paso=$Paso; detalle=$Detalle; fatal=[bool]$Fatal }
    $col = if ($Fatal) { 'Red' } else { 'DarkYellow' }
    Write-Host "    [falla] $Paso : $Detalle" -ForegroundColor $col
}
# [04/11/2026] La edad de un cache se mide por la ULTIMA FECHA DEL DATO, no por el archivo: los xlsx/json de fuentes\ estan en git y
# el reset --hard del servidor les pone fecha de hoy ("sigo con el cache de hace 0 dias" con datos de semanas). Devuelve
# "datos del dd/MM (hace N dias)".
# [04/11/2026] Cepea desde dos lados (pedido del servidor): la laptop lo baja con el Edge y lo sube por git (fuentes\precios_banana_*.xlsx)
# y el servidor lo baja con su propio Edge a fuentes\cepea_servidor\ (sin git). Por region gana el xlsx con la fecha de DATO mas nueva.
function Get-CepeaUltimaFecha {
    param([string]$Path)
    $pk = $null
    try {
        $pk = Open-ExcelPackage -Path $Path; $wsC = $pk.Workbook.Worksheets | Select-Object -First 1; $ult = $null
        for ($rr = 2; $rr -le $wsC.Dimension.End.Row; $rr++) {
            if ($wsC.Cells[$rr, 1].Text -like 'Nanica primeira - produtor*') {
                $fx = '{0:0000}-{1:00}-{2:00}' -f [int]$wsC.Cells[$rr, 5].Text, [int]$wsC.Cells[$rr, 4].Text, [int]$wsC.Cells[$rr, 3].Text
                if (-not $ult -or $fx -gt $ult) { $ult = $fx }
            }
        }
        return $ult
    } catch { return $null } finally { if ($pk) { Close-ExcelPackage $pk -NoSave } }
}
function Select-CepeaMasNuevo {
    param([string]$Nombre)
    $cands = @()
    foreach ($c in @(@{ path = (Join-Path $fuentes $Nombre); origen = 'laptop' }, @{ path = (Join-Path $fuentes "cepea_servidor\$Nombre"); origen = 'servidor' })) {
        if (Test-Path $c.path) { $fu = Get-CepeaUltimaFecha -Path $c.path; if ($fu) { $cands += [PSCustomObject]@{ path = $c.path; origen = $c.origen; fecha = $fu } } }
    }
    if (-not $cands.Count) { return $null }
    return ($cands | Sort-Object @{ e = { $_.fecha }; Descending = $true }, @{ e = { $_.origen -eq 'laptop' }; Descending = $true } | Select-Object -First 1)
}
$script:AVISO_REINICIO = 'si el servidor se reinicio, hay que iniciar sesion en la PC de Ingenieria (usuario User)'
function Get-EdadDato {
    param($Fecha)
    try { $d = ([DateTime]$Fecha).Date; $n = [int][math]::Floor(((Get-Date).Date - $d).TotalDays); return "datos del $($d.ToString('dd/MM')) (hace $n dias)" }
    catch { return 'datos de fecha desconocida' }
}

# 1) Descargar la planilla de Cepea
Write-Host "[1/6] Descargando Cepea ($anoInicial-$anoFinal)..." -ForegroundColor Cyan
$url = "https://www.hfbrasil.org.br/br/estatistica/preco/exportar.aspx?produto=4&regiao%5B%5D=25&periodicidade=diario&ano_inicial=$anoInicial&ano_final=$anoFinal"
$cepeaDesactualizado = $false
try {
    $hdrCepea = $HDR_BROWSER.Clone()
    $hdrCepea['Referer'] = 'https://www.hfbrasil.org.br/'
    Invoke-WebRequest -Uri $url -OutFile $xlsxPath -UserAgent $UA_BROWSER -Headers $hdrCepea -TimeoutSec 60 -UseBasicParsing -ErrorAction Stop
    $tam = (Get-Item $xlsxPath).Length
    Write-Host "    OK ($tam bytes)" -ForegroundColor Green
} catch {
    $msg = $_.Exception.Message
    if ((Test-Path $xlsxPath) -or (Test-Path (Join-Path $fuentes "cepea_servidor\$(Split-Path $xlsxPath -Leaf)"))) {
        # Hay cache local: seguir con el xlsx viejo en vez de morir. Los datos
        # quedan desactualizados, y eso se avisa por WhatsApp y en el log.
        # [04/11/2026] la falla se anota despues de leer la serie, con la ultima fecha del dato (Get-EdadDato), no la del archivo
        $script:cepeaFallaMsg = $msg
        $cepeaDesactualizado = $true
        Write-Host "    (sigo con el cache, el pipeline continua)" -ForegroundColor DarkYellow
    } else {
        Add-Falla -Paso 'Cepea (descarga)' -Detalle "$msg — y no hay cache local" -Fatal
        Write-Host "    Sin cache: no hay nada con que seguir." -ForegroundColor Red
        exit 1
    }
}
# [04/11/2026] gana el xlsx con el dato mas nuevo entre la laptop (fuentes\) y el servidor (fuentes\cepea_servidor\)
$selSC = Select-CepeaMasNuevo (Split-Path $xlsxPath -Leaf)
if ($selSC) { $xlsxPath = $selSC.path; Write-Host "    Cepea SC: $($selSC.origen) $(([DateTime]$selSC.fecha).ToString('dd/MM'))" -ForegroundColor Green }

# 2) Extraer datos del Excel a objeto PSCustom
Write-Host "[2/6] Leyendo Excel Cepea y construyendo dataset..." -ForegroundColor Cyan
$nanica = @()
$promedioMes = [ordered]@{}
$pkg = $null
try {
    # Sin Excel COM: ImportExcel (EPPlus). La ultima fila del export de Cepea es el
    # pie "Fonte: Hortifruti/Cepea", por eso el loop llega hasta $total-1.
    $pkg = Open-ExcelPackage -Path $xlsxPath
    $ws  = $pkg.Workbook.Worksheets | Select-Object -First 1
    $total = $ws.Dimension.End.Row
    for ($r = 2; $r -lt $total; $r++) {
        $prod = $ws.Cells[$r,1].Text
        if ($prod -like "Nanica primeira - produtor*") {   # antes "Nanica*": entraba tambien "Nanica primeira - atacado" y duplicaba semanas (09/09/2026)
            $dia = [int]$ws.Cells[$r,3].Text
            $mes = [int]$ws.Cells[$r,4].Text
            $ano = [int]$ws.Cells[$r,5].Text
            $precio = [double]($ws.Cells[$r,8].Text -replace ',','.')
            $nanica += [PSCustomObject]@{
                fecha  = ("{0:0000}-{1:00}-{2:00}" -f $ano,$mes,$dia)
                anio   = $ano
                mes    = $mes
                precio = [math]::Round($precio,2)
            }
        }
    }
}
finally {
    if ($pkg) { Close-ExcelPackage $pkg -NoSave }
    $ws = $null; $pkg = $null
}
$nanica = @($nanica | Sort-Object fecha -Unique)   # -Unique: una sola fila por semana (09/09/2026)
# [04/11/2026] Gonzalo: "si" -> hfbrasil da 403 siempre y el Cepea llega por git desde la laptop (bajar_cepea_navegador.ps1): si el dato
# tiene 8 dias o menos no es falla (no se avisa ni se marca desactualizado); si es mas viejo, se avisa con la fecha del dato.
$script:CEPEA_DIAS_OK = 8
if ($script:cepeaFallaMsg) {
    $diasC = $(if ($nanica.Count) { [int][math]::Floor(((Get-Date).Date - ([DateTime]$nanica[-1].fecha).Date).TotalDays) } else { 999 })
    if ($diasC -le $script:CEPEA_DIAS_OK) { $cepeaDesactualizado = $false; Write-Host "    descarga bloqueada, pero el Cepea esta al dia ($(if ($selSC) { $selSC.origen + ', ' })$(Get-EdadDato $nanica[-1].fecha)): no es falla" -ForegroundColor DarkGray }
    else { Add-Falla -Paso 'Cepea (descarga)' -Detalle "$($script:cepeaFallaMsg) — sigo con $(if ($nanica.Count) { Get-EdadDato $nanica[-1].fecha } else { 'el cache (sin fecha legible)' }); $($script:AVISO_REINICIO)" }
}
Write-Host "    Semanas obtenidas: $($nanica.Count)" -ForegroundColor Green

# Promedios mensuales (todos los anios)
1..12 | ForEach-Object {
    $m = $_
    $vals = ($nanica | Where-Object { $_.mes -eq $m }).precio
    if ($vals.Count -gt 0) {
        $avg = ($vals | Measure-Object -Average).Average
        $promedioMes["$m"] = [math]::Round($avg, 2)
    }
}

$data = [PSCustomObject]@{
    fuente            = "Hortifruti/Cepea - hfbrasil.org.br"
    producto          = "Nanica primeira - produtor"
    region            = "Norte de Santa Catarina"
    unidad            = "R$/kg"
    actualizado       = (Get-Date -Format "yyyy-MM-dd HH:mm")
    ultima_semana     = $nanica[-1].fecha
    ultimo_precio     = $nanica[-1].precio
    promedio_mensual  = $promedioMes
    serie             = $nanica
}

# ==========================================================================
# 2b) Cepea en otras regiones productoras de Nanica  [agregado 09/09/2026]
#     Misma planilla del paso 1 con otro regiao[]. Sirve para ver donde esta
#     mas barata la banana cada semana y planificar cobertura anual.
#     Codigos Cepea (produto=4): 25 Norte SC (paso 1) - 52 Vale do Ribeira (SP)
#     - 24 Norte de Minas (MG) - 6 Bom Jesus da Lapa (BA). Las demas (53 Vale
#     do Sao Francisco, 107 Delfinopolis, 182 Linhares) solo publican Prata y
#     41 es Sao Paulo atacado: no sirven para comparar.
#     Fletes por caja hasta Montevideo: config\cepea_regiones.json (los carga
#     Gonzalo; si faltan, el dashboard compara solo precio en origen; si solo
#     esta el de SC, el resto se estima proporcional a los km).
#     Lee el xlsx directo del zip, sin Excel COM: es chico y el formato es fijo.
#     Nunca corta el pipeline: cada region que falla se anota con Add-Falla.
# ==========================================================================
Write-Host "[2b] Cepea otras regiones (Vale do Ribeira, Norte de Minas, Bom Jesus da Lapa)..." -ForegroundColor Cyan
function Read-CepeaXlsx {
    param([string]$Path, [string]$Producto = 'Nanica primeira - produtor')
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $z = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $ss = New-Object System.Collections.Generic.List[string]
        $e = $z.GetEntry('xl/sharedStrings.xml')
        if ($e) {
            $sr = New-Object IO.StreamReader($e.Open()); $x = $sr.ReadToEnd(); $sr.Close()
            foreach ($m in [regex]::Matches($x, '<si>(.*?)</si>', 'Singleline')) {
                $ss.Add((@([regex]::Matches($m.Groups[1].Value, '<t[^>]*>(.*?)</t>', 'Singleline') | ForEach-Object { $_.Groups[1].Value }) -join ''))
            }
        }
        $e = $z.GetEntry('xl/worksheets/sheet1.xml')
        if (-not $e) { throw 'el xlsx no tiene sheet1.xml' }
        $sr = New-Object IO.StreamReader($e.Open()); $x = $sr.ReadToEnd(); $sr.Close()
        $x = [regex]::Replace($x, '<row[^>]*/>', '')
        $out = New-Object System.Collections.Generic.List[object]
        foreach ($rm in [regex]::Matches($x, '<row[^>]*>(.*?)</row>', 'Singleline')) {
            $c = @{}
            foreach ($cm in [regex]::Matches($rm.Groups[1].Value, '<c ([^>]*?)(/>|>(.*?)</c>)', 'Singleline')) {
                $attrs = $cm.Groups[1].Value; $inner = $cm.Groups[3].Value
                $col = [regex]::Match($attrs, 'r="([A-Z]+)\d+"').Groups[1].Value
                $t = [regex]::Match($attrs, 't="([^"]+)"').Groups[1].Value
                $v = [regex]::Match($inner, '<v>(.*?)</v>').Groups[1].Value
                if ($t -eq 's' -and $v -ne '') { $v = $ss[[int]$v] }
                elseif ($t -eq 'inlineStr') { $v = [regex]::Match($inner, '<t[^>]*>(.*?)</t>').Groups[1].Value }
                $c[$col] = $v
            }
            if ("$($c['A'])".Trim() -ne $Producto) { continue }
            $p = 0.0
            if (-not [double]::TryParse("$($c['H'])", [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$p)) { continue }
            try { $f = "{0:0000}-{1:00}-{2:00}" -f [int]$c['E'], [int]$c['D'], [int]$c['C'] } catch { continue }
            $out.Add([PSCustomObject]@{ fecha = $f; precio = [math]::Round($p, 2) })
        }
        return @($out | Sort-Object fecha -Unique)
    } finally { $z.Dispose() }
}
try {
    $regCfgPath = Join-Path $base "config\cepea_regiones.json"
    $regDefault = @(
        [ordered]@{ id = 25; nombre = 'Norte de Santa Catarina'; corto = 'Norte SC';          uf = 'SC'; ciudad_ref = 'Corupa / Luiz Alves';    km_ruta_mvd = 1500; flete_camion_brl = $null; flete_caja_brl = $null; base = $true },
        [ordered]@{ id = 52; nombre = 'Vale do Ribeira';         corto = 'Vale do Ribeira';   uf = 'SP'; ciudad_ref = 'Registro / Sete Barras'; km_ruta_mvd = 1800; flete_camion_brl = $null; flete_caja_brl = $null; base = $false },
        [ordered]@{ id = 24; nombre = 'Norte de Minas Gerais';   corto = 'Norte de Minas';    uf = 'MG'; ciudad_ref = 'Janauba / Jaiba';        km_ruta_mvd = 3150; flete_camion_brl = $null; flete_caja_brl = $null; base = $false },
        [ordered]@{ id = 6;  nombre = 'Bom Jesus da Lapa';       corto = 'Bom Jesus da Lapa'; uf = 'BA'; ciudad_ref = 'Bom Jesus da Lapa';      km_ruta_mvd = 3600; flete_camion_brl = $null; flete_caja_brl = $null; base = $false }
    )
    $regCfg = $regDefault; $cfgObj = $null
    if (Test-Path $regCfgPath) {
        try {
            $cfgObj = Get-Content $regCfgPath -Raw -Encoding UTF8 | ConvertFrom-Json
            if ($cfgObj.regiones) { $regCfg = @($cfgObj.regiones) }
        } catch { Add-Falla -Paso 'Cepea regiones (config)' -Detalle "config\cepea_regiones.json ilegible: $($_.Exception.Message) - uso los defaults sin fletes" }
    } else {
        try {
            $cfgOut = [ordered]@{
                _nota = 'Fletes de camion completo hasta Montevideo, en reales. Carga flete_camion_brl (o flete_caja_brl) en la region que sepas; si solo cargas Norte SC, el script estima el resto proporcional a km_ruta_mvd (aproximado por ruta, corregilo si tenes el dato). Despues de editar, corre actualizar_precios.ps1.'
                cajas_por_camion = 1008
                regiones = $regDefault
            }
            ($cfgOut | ConvertTo-Json -Depth 5) | Out-File $regCfgPath -Encoding UTF8
            Write-Host "    config\cepea_regiones.json creado con fletes vacios: cargalos vos" -ForegroundColor DarkYellow
        } catch {}
    }
    $cajasCamion = 1008
    if ($cfgObj -and $cfgObj.cajas_por_camion) { $cajasCamion = [int]$cfgObj.cajas_por_camion }

    $regiones = New-Object System.Collections.Generic.List[object]
    foreach ($r in $regCfg) {
        $id = [int]$r.id
        $slug = switch ($id) { 25 { 'SC' } 52 { 'VRibeira' } 24 { 'NMinas' } 6 { 'BJLapa' } default { "R$id" } }
        $serieR = $null; $desact = $false; $edadR = 0; $faltaR = $null
        if ($id -eq 25) {
            $serieR = @($nanica | ForEach-Object { [PSCustomObject]@{ fecha = $_.fecha; precio = $_.precio } })
            $desact = [bool]$cepeaDesactualizado
        } else {
            $xr = Join-Path $fuentes "precios_banana_$slug.xlsx"
            $tmpR = "$xr.tmp"
            $urlR = "https://www.hfbrasil.org.br/br/estatistica/preco/exportar.aspx?produto=4&regiao%5B%5D=$id&periodicidade=diario&ano_inicial=$anoInicial&ano_final=$anoFinal"
            try {
                $hdrR = $HDR_BROWSER.Clone(); $hdrR['Referer'] = 'https://www.hfbrasil.org.br/'
                Invoke-WebRequest -Uri $urlR -OutFile $tmpR -UserAgent $UA_BROWSER -Headers $hdrR -TimeoutSec 60 -UseBasicParsing -ErrorAction Stop
                $b2 = [IO.File]::ReadAllBytes($tmpR)
                if ($b2.Length -lt 4 -or $b2[0] -ne 0x50 -or $b2[1] -ne 0x4B) { throw "la respuesta no es un xlsx ($($b2.Length) bytes)" }
                Move-Item -LiteralPath $tmpR -Destination $xr -Force
            } catch {
                if (Test-Path $tmpR) { Remove-Item -LiteralPath $tmpR -Force -ErrorAction SilentlyContinue }
                if ((Test-Path $xr) -or (Test-Path (Join-Path $fuentes "cepea_servidor\precios_banana_$slug.xlsx"))) {
                    $desact = $true
                    $faltaR = $_.Exception.Message   # [04/11/2026] se anota despues de leer la serie, con la ultima fecha del dato
                } else {
                    Add-Falla -Paso "Cepea region $($r.corto)" -Detalle "$($_.Exception.Message) - sin cache, la region queda afuera esta vez"
                    continue
                }
            }
            # [04/11/2026] gana el dato mas nuevo entre la laptop (fuentes\) y el servidor (fuentes\cepea_servidor\)
            $selR = Select-CepeaMasNuevo "precios_banana_$slug.xlsx"
            if ($selR) { $xr = $selR.path; Write-Host "    Cepea $($r.corto): $($selR.origen) $(([DateTime]$selR.fecha).ToString('dd/MM'))" -ForegroundColor Green }
            try { $serieR = Read-CepeaXlsx -Path $xr } catch { Add-Falla -Paso "Cepea region $($r.corto)" -Detalle "no pude leer el xlsx: $($_.Exception.Message)"; continue }
            if (-not $serieR -or $serieR.Count -eq 0) { Add-Falla -Paso "Cepea region $($r.corto)" -Detalle "el xlsx no trae 'Nanica primeira - produtor'"; continue }
            if ($faltaR) {
                $edadR = [int][math]::Floor(((Get-Date).Date - ([DateTime]$serieR[-1].fecha).Date).TotalDays)
                if ($edadR -le $script:CEPEA_DIAS_OK) { $desact = $false }   # [04/11/2026] al dia por git: no es falla
                else { Add-Falla -Paso "Cepea region $($r.corto)" -Detalle "$faltaR - sigo con $(Get-EdadDato $serieR[-1].fecha); $($script:AVISO_REINICIO)" }
            }
        }
        $fleteCaja = $null
        if ($null -ne $r.flete_caja_brl -and "$($r.flete_caja_brl)" -ne '') { $fleteCaja = [math]::Round([double]$r.flete_caja_brl, 2) }
        elseif ($null -ne $r.flete_camion_brl -and "$($r.flete_camion_brl)" -ne '') { $fleteCaja = [math]::Round([double]$r.flete_camion_brl / $cajasCamion, 2) }
        $pmR = [ordered]@{}
        foreach ($mm in 1..12) {
            $vals = @($serieR | Where-Object { [int]$_.fecha.Substring(5, 2) -eq $mm } | ForEach-Object { $_.precio })
            if ($vals.Count -gt 0) { $pmR["$mm"] = [math]::Round(($vals | Measure-Object -Average).Average, 2) }
        }
        $ultR = $serieR[-1]
        $regiones.Add([PSCustomObject]@{
            id = $id; nombre = "$($r.nombre)"; corto = "$($r.corto)"; uf = "$($r.uf)"; ciudad_ref = "$($r.ciudad_ref)"
            km_ruta_mvd = $(if ($r.km_ruta_mvd) { [int]$r.km_ruta_mvd } else { $null })
            base = [bool]$r.base
            producto = 'Nanica primeira - produtor'; unidad = 'R$/kg'
            n = $serieR.Count; desde = $serieR[0].fecha; ultima_semana = $ultR.fecha; ultimo_precio = $ultR.precio
            desactualizado = $desact; cache_dias = $edadR
            flete_caja_brl = $fleteCaja; flete_estimado = $false; flete_nota = "$($r.nota)"
            promedio_mensual = $pmR
            serie = $serieR
        })
    }
    # Fletes estimados por km a partir del de la region base (si esta cargado)
    $bR = @($regiones | Where-Object { $_.base }) | Select-Object -First 1
    if ($bR -and $null -ne $bR.flete_caja_brl -and $bR.km_ruta_mvd) {
        foreach ($rg in $regiones) {
            if ($null -eq $rg.flete_caja_brl -and $rg.km_ruta_mvd) {
                $rg.flete_caja_brl = [math]::Round($bR.flete_caja_brl * $rg.km_ruta_mvd / $bR.km_ruta_mvd, 2)
                $rg.flete_estimado = $true
            }
        }
    }
    $data | Add-Member -MemberType NoteProperty -Name 'regiones' -Value @($regiones.ToArray()) -Force
    $data | Add-Member -MemberType NoteProperty -Name 'regiones_cajas_camion' -Value $cajasCamion -Force
    Write-Host ("    " + (@($regiones | ForEach-Object { "$($_.corto) R$ $($_.ultimo_precio) ($($_.ultima_semana))" }) -join ' | ')) -ForegroundColor Green
} catch {
    Add-Falla -Paso 'Cepea regiones' -Detalle "$($_.Exception.Message) (linea $($_.InvocationInfo.ScriptLineNumber)) - sigo sin el bloque de regiones"
}

# ==========================================================================
# 3) Procesar cargas Almar (compras semanales por productor)
# ==========================================================================
Write-Host "[3/6] Procesando cargas Almar 2026..." -ForegroundColor Cyan
$cargasFile = Join-Path $fuentes "cargas 2026.xlsx"
$fichasFile = Join-Path $fuentes "productores.xlsx"   # fichas de productores (hoja 'productores'), la llena el user
$almarFichas  = @{}   # productor canonico en minusculas -> ficha (ordered)
$almarAliases = @{}   # alias / nombre en minusculas -> productor canonico (columna Alias, separada por ;)
$KG_CAJA_NETO   = 22   # banana adentro de la caja
$KG_CAJA_BRUTO  = 26   # caja + banana
$SERVICIOS_CAJA = 18   # R$/caja - envalado + paletizado + flete interno (a sumar al precio Cepea del cacho). Era 16; Gonzalo 27/09/2026: "estoy pagando 18 mas precio na roca"

# Alias de transportistas. La planilla de cargas dice "Nilton" y el Plan de Cargas dice "FG":
# es la MISMA empresa (confirmado por Gonzalo el 08/09/2026). Se unifica en el paso 3 (cargas 2026,
# fichas y agregados) y en el 5h (Plan de Cargas) con este unico mapa. Agregar aca otros apodos.
$TRANSP_ALIAS = @{ 'nilton' = 'FG (Nilton)'; 'fg' = 'FG (Nilton)'; 'f.g.' = 'FG (Nilton)'; 'f g' = 'FG (Nilton)' }
function Get-TransportistaCanon { param([string]$s)
    if ([string]::IsNullOrWhiteSpace($s)) { return $s }
    $lim = ([regex]::Replace($s, '\s+', ' ')).Trim()
    $k = $lim.ToLower()
    if ($TRANSP_ALIAS.ContainsKey($k)) { return $TRANSP_ALIAS[$k] }
    return $lim
}

$almarRecords = @()
if (Test-Path $cargasFile) {
    $YEAR_CARGAS = 2026
    $pkgC = $null
    $edAplicadasHasta = ''
    try {
        # ---- 3a) Ediciones hechas desde la ficha del dashboard: fuentes\productores_ediciones.json  [10/09/2026] ----
        #      El boton "Editar datos de la ficha" (index_brasil / index) escribe ese JSON via File System Access API.
        #      Aca se vuelca a productores.xlsx (misma fila del productor; columnas por encabezado) y el JSON se
        #      archiva en archivo\. Si el xlsx esta abierto en Excel, queda para la proxima corrida.
        #      state_ediciones.json guarda hasta que timestamp se aplico: el dashboard descarta lo anterior.
        $edPath = Join-Path $fuentes 'productores_ediciones.json'
        $edStatePath = Join-Path $fuentes 'state_ediciones.json'
        try { if (Test-Path $edStatePath) { $edAplicadasHasta = [string](Get-Content $edStatePath -Raw -Encoding UTF8 | ConvertFrom-Json).aplicadas_hasta } } catch {}
        if (Test-Path $edPath) {
            $pkgE = $null
            try {
                $edObj = Get-Content $edPath -Raw -Encoding UTF8 | ConvertFrom-Json
                $edItems = @($edObj.psobject.properties | ForEach-Object { $_.Value } | Where-Object { $_ -and $_.campos -and $_.productor })
                if ($edItems.Count -eq 0) { throw 'el archivo no trae ediciones' }
                if (Test-Path (Join-Path $fuentes '~$productores.xlsx')) { throw 'productores.xlsx esta abierto en Excel' }
                $pkgE = Open-ExcelPackage -Path $fichasFile
                $wsE = $pkgE.Workbook.Worksheets['productores']
                if ($null -eq $wsE -or $null -eq $wsE.Dimension) { throw 'productores.xlsx no tiene la hoja productores (o esta vacia)' }
                $ncE = $wsE.Dimension.End.Column; $nrE = $wsE.Dimension.End.Row
                $hdrE = @{}; for ($c = 1; $c -le $ncE; $c++) { $h = [string]$wsE.Cells[1, $c].Value; if ($h) { $hdrE[$h.Trim().ToLower()] = $c } }
                if (-not $hdrE.ContainsKey('productor')) { throw 'la hoja productores no tiene columna Productor' }
                $rowE = @{}; for ($r = 2; $r -le $nrE; $r++) { $n = ([string]$wsE.Cells[$r, $hdrE['productor']].Value).Trim().ToLower(); if ($n) { $rowE[$n] = $r } }
                $nAp = 0; $maxTs = $edAplicadasHasta; $detalle = @()
                foreach ($it in $edItems) {
                    $nom = ([string]$it.productor).Trim(); $key = $nom.ToLower()
                    if (-not $rowE.ContainsKey($key)) {
                        $nrE++; $wsE.Cells[$nrE, $hdrE['productor']].Value = $nom; $rowE[$key] = $nrE
                        Write-Host "    (ficha nueva) $nom agregado a productores.xlsx" -ForegroundColor DarkYellow
                    }
                    $r = $rowE[$key]; $cambios = @()
                    foreach ($prop in $it.campos.psobject.properties) {
                        $k = $prop.Name.ToLower(); $v = $prop.Value
                        if ($k -eq 'productor' -or $k -eq '_pendiente') { continue }
                        if (-not $hdrE.ContainsKey($k)) { $ncE++; $wsE.Cells[1, $ncE].Value = $prop.Name; $hdrE[$k] = $ncE }
                        $cel = $wsE.Cells[$r, $hdrE[$k]]
                        if ($k -eq 'notas') {
                            $prev = [string]$cel.Value; $sv = [string]$v
                            if ($sv -and $prev.IndexOf($sv) -lt 0) { $cel.Value = $(if ($prev) { "$prev | $sv" } else { $sv }); $cambios += 'notas' }
                        } elseif ($v -is [double] -or $v -is [int] -or $v -is [long] -or $v -is [decimal] -or $v -is [single]) {
                            $cel.Value = [double]$v; $cambios += $k
                        } else {
                            if ($k -eq 'contacto') { $cel.Style.Numberformat.Format = '@' }
                            $cel.Value = [string]$v; $cambios += $k
                        }
                    }
                    if ([string]$it.ts -gt $maxTs) { $maxTs = [string]$it.ts }
                    $nAp++; $detalle += "$nom ($($cambios -join ', '))"
                }
                Close-ExcelPackage $pkgE; $pkgE = $null   # Close-ExcelPackage sin -NoSave = guardar
                $edAplicadasHasta = $maxTs
                $arch = Join-Path $base ("archivo\productores_ediciones_" + (Get-Date -Format 'yyyyMMdd_HHmmss') + ".json")
                Move-Item -LiteralPath $edPath -Destination $arch -Force
                (@{ aplicadas_hasta = $edAplicadasHasta; ultima = (Get-Date -Format 'yyyy-MM-dd HH:mm'); n = $nAp } | ConvertTo-Json -Compress) | Out-File $edStatePath -Encoding UTF8
                Write-Host "    Ediciones desde el dashboard volcadas a productores.xlsx: $($detalle -join ' | ')" -ForegroundColor Green
            } catch {
                if ($pkgE) { try { Close-ExcelPackage $pkgE -NoSave } catch {}; $pkgE = $null }
                Add-Falla -Paso 'Fichas (ediciones desde el dashboard)' -Detalle "$($_.Exception.Message) - quedan en productores_ediciones.json para la proxima corrida"
            }
        }
        # ---- Fichas de productores: fuentes\productores.xlsx, hoja 'productores' (encabezados = claves) ----
        if (Test-Path $fichasFile) {
            $pkgF = $null
            try {
                $pkgF = Open-ExcelPackage -Path $fichasFile
                $wsF = $pkgF.Workbook.Worksheets['productores']
                if ($null -ne $wsF -and $null -ne $wsF.Dimension) {
                    $nR = $wsF.Dimension.End.Row; $nC = $wsF.Dimension.End.Column
                    $hdrF = @(); for ($c = 1; $c -le $nC; $c++) { $hdrF += (([string]$wsF.Cells[1,$c].Value).Trim().ToLower()) }
                    for ($r = 2; $r -le $nR; $r++) {
                        $ficha = [ordered]@{}
                        for ($c = 1; $c -le $nC; $c++) {
                            if (-not $hdrF[$c-1]) { continue }
                            $v = $wsF.Cells[$r,$c].Value
                            $ficha[$hdrF[$c-1]] = if ($null -eq $v) { '' } elseif ($v -is [double]) { $v } elseif ($v -is [DateTime]) { $v.ToString('yyyy-MM-dd') } else { ([string]$v).Trim() }
                        }
                        $canon = ([string]$ficha['productor']).Trim()
                        if (-not $canon) { continue }
                        $ficha.Remove('cargas_2026_ref')   # solo referencia visual, no es dato
                        $almarFichas[$canon.ToLower()] = $ficha
                        $almarAliases[$canon.ToLower()] = $canon
                        foreach ($al in (([string]$ficha['alias']) -split ';')) { $al = $al.Trim().ToLower(); if ($al) { $almarAliases[$al] = $canon } }
                    }
                }
                Write-Host "    Fichas de productores: $($almarFichas.Count) | alias reconocidos: $($almarAliases.Count)" -ForegroundColor Green
            } catch {
                Write-Host "    (aviso) no pude leer productores.xlsx: $($_.Exception.Message)" -ForegroundColor DarkYellow
            } finally {
                if ($pkgF) { try { Close-ExcelPackage $pkgF -NoSave } catch {} }; $pkgF = $null
            }
        } else {
            Write-Host "    (sin fichas) falta fuentes\productores.xlsx" -ForegroundColor DarkYellow
        }

        # ---- Reasignaciones: compras via COMPRADOR (Curuca) -> productor real  [26/09/2026] ----
        # La planilla cargas 2026 registra "Curuca" en 6 cargas, pero Curuca es un comprador que
        # revende fruta de otros: en el Plan de Cargas esos camiones van con el productor real.
        # Gonzalo: "Ranking de productores 2026, ordenado por camiones: por que esta Curuca?".
        # Hoja 'reasignaciones' de productores.xlsx: comprador + mes (hoja) + semana -> productor_real,
        # cargas. Al parsear la planilla se consume una fila por carga; lo que no tenga fila queda a
        # nombre del comprador. El registro guarda via = comprador para no perder el dato.
        $almarReasig = @()
        if (Test-Path $fichasFile) {
            $pkgR = $null
            try {
                $pkgR = Open-ExcelPackage -Path $fichasFile
                $wsR = $pkgR.Workbook.Worksheets['reasignaciones']
                if ($null -ne $wsR -and $null -ne $wsR.Dimension) {
                    $hdrR = @{}; for ($c = 1; $c -le $wsR.Dimension.End.Column; $c++) { $h = ([string]$wsR.Cells[1,$c].Value).Trim().ToLower(); if ($h) { $hdrR[$h] = $c } }
                    for ($r = 2; $r -le $wsR.Dimension.End.Row; $r++) {
                        $cmp = ([string]$wsR.Cells[$r,$hdrR['comprador']].Value).Trim().ToLower()
                        $pre = ([string]$wsR.Cells[$r,$hdrR['productor_real']].Value).Trim()
                        if (-not $cmp -or -not $pre) { continue }
                        $nCg = 1.0; try { $nCg = [double]$wsR.Cells[$r,$hdrR['cargas']].Value; if ($nCg -le 0) { $nCg = 1.0 } } catch { $nCg = 1.0 }
                        $almarReasig += [PSCustomObject]@{
                            comprador = $cmp; mes = ([string]$wsR.Cells[$r,$hdrR['mes']].Value).Trim().ToLower()
                            semana = [int]$wsR.Cells[$r,$hdrR['semana']].Value; productor_real = $pre; restante = $nCg
                        }
                    }
                }
            } catch {
                Write-Host "    (aviso) no pude leer la hoja reasignaciones: $($_.Exception.Message)" -ForegroundColor DarkYellow
            } finally {
                if ($pkgR) { try { Close-ExcelPackage $pkgR -NoSave } catch {} }; $pkgR = $null
            }
            if ($almarReasig.Count) { Write-Host "    Reasignaciones comprador -> productor: $($almarReasig.Count) filas" -ForegroundColor Green }
        }

        # ---- Fotos de packing: fuentes\fotos_packing\<productor>\*.jpg  [24/09/2026] ----
        # Una carpeta por productor, nombrada como en la planilla ("Paraguay HF"), como su
        # slug ("paraguay_hf") o como un alias ("HF"). Las rutas relativas van a ficha.fotos
        # y la ficha del dashboard (PY y BR) las muestra como galeria. No es columna de
        # productores.xlsx, asi que las ediciones desde el dashboard no la tocan ni la pisan.
        $fotosDir = Join-Path $fuentes 'fotos_packing'
        if (Test-Path $fotosDir) {
            $slugDe = { param($s) ((([string]$s).ToLower()) -replace '[^a-z0-9]+', '_').Trim('_') }
            $porSlug = @{}
            foreach ($k in @($almarFichas.Keys)) { $porSlug[(& $slugDe $k)] = $k }
            $nFotos = 0; $nCarp = 0
            foreach ($d in @(Get-ChildItem $fotosDir -Directory | Sort-Object Name)) {
                $sl = & $slugDe $d.Name
                $key = $null
                if ($porSlug.ContainsKey($sl)) { $key = $porSlug[$sl] }
                elseif ($almarAliases.ContainsKey($d.Name.Trim().ToLower())) { $key = ([string]$almarAliases[$d.Name.Trim().ToLower()]).ToLower() }
                if (-not $key -or -not $almarFichas.ContainsKey($key)) {
                    Write-Host "    (fotos) carpeta '$($d.Name)' no coincide con ningun productor de la planilla" -ForegroundColor DarkYellow
                    continue
                }
                # [24/09/2026] tambien videos (mp4/webm): van en la misma lista y la ficha los muestra con reproductor
                $fs = @(Get-ChildItem $d.FullName -File | Where-Object { $_.Extension -match '^\.(jpe?g|png|webp|mp4|webm)$' } | Sort-Object Name |
                        ForEach-Object { 'fuentes/fotos_packing/' + $d.Name + '/' + $_.Name })
                if ($fs.Count -eq 0) { continue }
                $almarFichas[$key]['fotos'] = $fs
                $nFotos += $fs.Count; $nCarp++
            }
            if ($nCarp) { Write-Host "    Fotos de packing: $nFotos foto(s) en $nCarp carpeta(s)" -ForegroundColor Green }
        }

        $pkgC = Open-ExcelPackage -Path $cargasFile
        $hojaIdx = 0
        foreach ($wsC in $pkgC.Workbook.Worksheets) {
          try {
            if ($wsC.Name -eq 'madre') { continue }
            $hojaIdx++
            if ($null -eq $wsC.Dimension) { continue }   # hoja vacia
            $rowsC = $wsC.Dimension.End.Row
            $semana = $null; $fechaFin = $null
            for ($r = 1; $r -le $rowsC; $r++) {
                $colB = ([string]$wsC.Cells[$r,2].Text).Trim()
                $colC = ([string]$wsC.Cells[$r,3].Text).Trim()
                $colD = ([string]$wsC.Cells[$r,4].Text).Trim()
                $colE = ([string]$wsC.Cells[$r,5].Text).Trim()
                $colF = ([string]$wsC.Cells[$r,6].Text).Trim()
                if ($colC -match '^Semana\s+(\d+)') { $semana = [int]$Matches[1]; continue }
                if ($colC -match '(\d{1,2})/(\d{1,2})\s*al\s*(\d{1,2})/(\d{1,2})') {
                    $dia = [int]$Matches[3]; $mes = [int]$Matches[4]
                    try { $fechaFin = Get-Date -Year $YEAR_CARGAS -Month $mes -Day $dia } catch { $fechaFin = $null }
                    continue
                }
                if ($colB -eq 'Productor' -or $colB -eq '') { continue }
                if ($colB -match '^(?i)total') { continue }
                # alias de productores.xlsx -> nombre canonico (typos, variantes)
                $kB = $colB.ToLower().Trim()
                if ($almarAliases.ContainsKey($kB)) { $colB = $almarAliases[$kB] }
                $precio = 0.0; $ok = $false
                try { $precio = [double]($colD -replace ',','.'); if ($precio -gt 0 -and $precio -lt 500) { $ok = $true } } catch {}
                if (-not $ok) { continue }
                $cargas = 1.0
                try { $cargas = [double]($colC -replace ',','.'); if ($cargas -le 0) { $cargas = 1.0 } } catch { $cargas = 1.0 }
                # [26/09/2026] comprador -> productor real (hoja reasignaciones); ver arriba
                $via = ''
                if ($almarReasig.Count) {
                    $kCmp = $colB.ToLower().Trim(); $kMes = $wsC.Name.ToLower()
                    $rs = $almarReasig | Where-Object { $_.comprador -eq $kCmp -and $_.mes -eq $kMes -and $_.semana -eq $semana -and $_.restante -gt 0 } | Select-Object -First 1
                    if ($rs) {
                        $rs.restante -= $cargas
                        $via = $colB; $colB = $rs.productor_real
                        $kB2 = $colB.ToLower().Trim(); if ($almarAliases.ContainsKey($kB2)) { $colB = $almarAliases[$kB2] }
                    }
                }
                $almarRecords += [PSCustomObject]@{
                    fecha         = if ($fechaFin) { $fechaFin.ToString('yyyy-MM-dd') } else { $null }
                    semana        = $semana
                    productor     = $colB
                    cargas        = $cargas
                    precio        = $precio
                    transportista = (Get-TransportistaCanon $colE)
                    despachante   = $colF
                    mes           = $wsC.Name
                    mes_orden     = $hojaIdx
                    via           = $via
                }
            }
          }
          finally {
            # EPPlus: no hay referencias COM que soltar por hoja.
          }
        }
    }
    finally {
        if ($pkgC) { Close-ExcelPackage $pkgC -NoSave }
        $pkgC = $null
    }
    Write-Host "    Operaciones parseadas: $($almarRecords.Count)" -ForegroundColor Green
} else {
    Write-Host "    No encontre $cargasFile - omito." -ForegroundColor Yellow
}

# Agregados semanales (avg ponderado por cargas)
$almarSemanas = @()
$almarRecords | Where-Object { $_.fecha -ne $null } | Group-Object fecha | Sort-Object Name | ForEach-Object {
    $sumCargas = ($_.Group | Measure-Object cargas -Sum).Sum
    $sumValor  = ($_.Group | ForEach-Object { $_.precio * $_.cargas } | Measure-Object -Sum).Sum
    $avgCaja   = if ($sumCargas -gt 0) { $sumValor / $sumCargas } else { 0 }
    $almarSemanas += [PSCustomObject]@{
        fecha            = $_.Name
        cargas           = [math]::Round($sumCargas, 1)
        precio_avg_caja  = [math]::Round($avgCaja, 2)
        precio_avg_kg    = [math]::Round($avgCaja / $KG_CAJA_NETO, 3)
    }
}

# Ultima fecha global y corte de 4 semanas (para marcar "activo" por productor)
$ultimaFechaAlmar = ($almarRecords | Where-Object { $_.fecha } | ForEach-Object { $_.fecha } | Sort-Object | Select-Object -Last 1)
$corte4sem = if ($ultimaFechaAlmar) { ([DateTime]::ParseExact($ultimaFechaAlmar, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)).AddDays(-27).ToString('yyyy-MM-dd') } else { $null }

# Agregados por productor (avg ponderado por cargas)
$almarProductores = @()
$almarRecords | Group-Object { ($_.productor).ToLower().Trim() } | ForEach-Object {
    $sumCargas = ($_.Group | Measure-Object cargas -Sum).Sum
    $sumValor  = ($_.Group | ForEach-Object { $_.precio * $_.cargas } | Measure-Object -Sum).Sum
    $avgPrecio = if ($sumCargas -gt 0) { $sumValor / $sumCargas } else { 0 }
    $minP = ($_.Group | Measure-Object precio -Minimum).Minimum
    $maxP = ($_.Group | Measure-Object precio -Maximum).Maximum
    $orig = $_.Group[0].productor
    $nombre = $orig.Substring(0,1).ToUpper() + $orig.Substring(1).ToLower()
    $fechasP = @($_.Group | Where-Object { $_.fecha } | ForEach-Object { $_.fecha } | Sort-Object)
    $ult4 = 0
    if ($corte4sem) { $ult4 = ($_.Group | Where-Object { $_.fecha -and $_.fecha -ge $corte4sem } | Measure-Object cargas -Sum).Sum; if (-not $ult4) { $ult4 = 0 } }
    # detalle para la ficha: camiones por mes, transportistas y despachantes usados
    $porMesP = @($_.Group | Where-Object { $_.mes } | Group-Object mes_orden | Sort-Object { [int]$_.Name } | ForEach-Object {
        $sc = ($_.Group | Measure-Object cargas -Sum).Sum
        $sv = ($_.Group | ForEach-Object { $_.precio * $_.cargas } | Measure-Object -Sum).Sum
        [PSCustomObject]@{ mes = $_.Group[0].mes; cargas = [math]::Round($sc, 1); precio_avg_caja = [math]::Round($(if ($sc -gt 0) { $sv / $sc } else { 0 }), 2) }
    })
    $transP = @($_.Group | Where-Object { $_.transportista } | Group-Object { ($_.transportista).ToLower().Trim() } | Sort-Object Count -Descending | ForEach-Object {
        [PSCustomObject]@{ nombre = $_.Group[0].transportista; cargas = [math]::Round(($_.Group | Measure-Object cargas -Sum).Sum, 1) }
    })
    $despP = @($_.Group | Where-Object { $_.despachante } | Group-Object { ($_.despachante).ToLower().Trim() } | Sort-Object Count -Descending | ForEach-Object {
        [PSCustomObject]@{ nombre = $_.Group[0].despachante; cargas = [math]::Round(($_.Group | Measure-Object cargas -Sum).Sum, 1) }
    })
    $fichaP = if ($almarFichas.ContainsKey($_.Name)) { $almarFichas[$_.Name] } else { $null }
    $almarProductores += [PSCustomObject]@{
        productor       = $nombre
        cargas          = [math]::Round($sumCargas, 1)
        precio_avg_caja = [math]::Round($avgPrecio, 2)
        precio_avg_kg   = [math]::Round($avgPrecio / $KG_CAJA_NETO, 3)
        precio_min      = $minP
        precio_max      = $maxP
        n_operaciones   = $_.Count
        primera_fecha   = if ($fechasP.Count) { $fechasP[0] } else { $null }
        ultima_fecha    = if ($fechasP.Count) { $fechasP[-1] } else { $null }
        cargas_ult4sem  = [math]::Round($ult4, 1)
        por_mes         = $porMesP
        transportistas  = $transP
        despachantes    = $despP
        ficha           = $fichaP
    }
}
$almarProductores = $almarProductores | Sort-Object cargas -Descending

# Agregados por mes (una hoja de la planilla = un mes; avg ponderado por cargas)
$almarMeses = @()
$almarRecords | Where-Object { $_.mes } | Group-Object mes_orden | Sort-Object { [int]$_.Name } | ForEach-Object {
    $sumCargas = ($_.Group | Measure-Object cargas -Sum).Sum
    $sumValor  = ($_.Group | ForEach-Object { $_.precio * $_.cargas } | Measure-Object -Sum).Sum
    $avgCaja   = if ($sumCargas -gt 0) { $sumValor / $sumCargas } else { 0 }
    $fechasM   = @($_.Group | Where-Object { $_.fecha } | ForEach-Object { $_.fecha } | Sort-Object)
    $almarMeses += [PSCustomObject]@{
        mes             = $_.Group[0].mes
        orden           = [int]$_.Name
        cargas          = [math]::Round($sumCargas, 1)
        precio_avg_caja = [math]::Round($avgCaja, 2)
        precio_avg_kg   = [math]::Round($avgCaja / $KG_CAJA_NETO, 3)
        n_operaciones   = $_.Count
        n_productores   = @($_.Group | ForEach-Object { ($_.productor).ToLower().Trim() } | Select-Object -Unique).Count
        primera_semana  = if ($fechasM.Count) { $fechasM[0] } else { $null }
        ultima_semana   = if ($fechasM.Count) { $fechasM[-1] } else { $null }
    }
}

# Agregados por despachante y transportista (columnas F y E de la planilla): cargas y participacion.
# Alimentan las tablas "Despachantes y transportistas" de index_brasil (antes estaban escritas a mano, foto de mayo/2026).
function Get-AlmarAgg { param([string]$prop)
    $out = @()
    $almarRecords | Where-Object { $_.$prop -and (([string]$_.$prop) -replace '\s','') -ne '' -and ([string]$_.$prop) -notmatch '^(0|xx|-)$' } |
        Group-Object { (([string]$_.$prop) -replace '\s+',' ').Trim().ToLower() } | ForEach-Object {
            $n = (([string]$_.Group[0].$prop) -replace '\s+',' ').Trim()
            if ($n.Length -gt 1 -and $n -ceq $n.ToUpper()) { $n = $n.Substring(0,1) + $n.Substring(1).ToLower() }
            $s = ($_.Group | Measure-Object cargas -Sum).Sum; if (-not $s) { $s = 0 }
            $out += [PSCustomObject]@{ nombre = $n; cargas = [math]::Round($s, 1); n_operaciones = $_.Count }
        }
    return @($out | Sort-Object cargas -Descending)
}
$almarDespachantes   = Get-AlmarAgg 'despachante'
$almarTransportistas = Get-AlmarAgg 'transportista'

$data | Add-Member -MemberType NoteProperty -Name 'almar' -Value ([PSCustomObject]@{
    variedad        = "Nanica/Cavendish"
    kg_caja_neto    = $KG_CAJA_NETO
    kg_caja_bruto   = $KG_CAJA_BRUTO
    servicios_caja  = $SERVICIOS_CAJA
    nota_servicios  = "R$/caja adicional sobre el precio Cepea del cacho: envalado, paletizado y flete interno hasta acopio."
    total_cargas    = [math]::Round(($almarSemanas | Measure-Object cargas -Sum).Sum, 1)
    n_productores   = $almarProductores.Count
    semanas         = $almarSemanas
    productores     = $almarProductores
    meses           = $almarMeses
    ultima_fecha    = $ultimaFechaAlmar
    n_operaciones   = @($almarRecords).Count
    despachantes    = $almarDespachantes
    transportistas  = $almarTransportistas
    n_fichas        = $almarFichas.Count
    fichas_archivo  = 'fuentes\productores.xlsx'
    ediciones_aplicadas_hasta = $edAplicadasHasta   # el dashboard descarta ediciones locales anteriores a esto (10/09/2026)
})

Write-Host "    Semanas con datos: $($almarSemanas.Count) | Productores: $($almarProductores.Count) | Cargas YTD: $($data.almar.total_cargas)" -ForegroundColor Green

# ==========================================================================
# 3b) Plan de Cargas desde Aloha (API del ERP)  [agregado 17/09/2026]
# --------------------------------------------------------------------------
# La planilla cargas 2026.xlsx tiene el PRECIO por carga pero se carga a mano
# y quedo vieja (el resumen del 16/09 decia "hace 6 sem sin cargas nuevas").
# El plan de cargas REAL (que camion viene, cuando, cuantas cajas, en que
# estado) vive en Aloha, asi que se lee de ahi: login con un usuario de solo
# lectura (config\aloha.json, NO va al repo) + GET /plan-cargas. Aloha no se
# toca: solo se le piden datos. La respuesta se cachea en
# fuentes\plan_cargas_aloha.json para que una caida de la API no deje el
# resumen sin el bloque. SIN precio: eso sigue saliendo de la planilla (3).
# ==========================================================================
Write-Host "[3b] Plan de Cargas (Aloha)..." -ForegroundColor Cyan
$alohaCfgPath  = Join-Path $base "config\aloha.json"
$planCachePath = Join-Path $fuentes "plan_cargas_aloha.json"
$planCargas    = $null     # { generado_en; origen='aloha'|'cache'; fuente; cargas=@() }
$alohaCfg      = $null
if (Test-Path $alohaCfgPath) {
    try { $alohaCfg = Get-Content $alohaCfgPath -Raw -Encoding UTF8 | ConvertFrom-Json }
    catch { Add-Falla -Paso 'Plan de Cargas (config)' -Detalle "config\aloha.json ilegible: $($_.Exception.Message)" }
}

function Test-XlsxAloha {
    # Devuelve '' si el archivo es un .xlsx con la hoja 'Plan de cargas'; si no,
    # el motivo. Read-XlsxHoja recien se define en 5g, asi que aca se mira el
    # zip a mano. [24/09/2026]
    param([string]$Path)
    try {
        $fi = Get-Item -LiteralPath $Path
        if ($fi.Length -lt 2048) { return "archivo de $($fi.Length) bytes (la API no devolvio un xlsx?)" }
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $zip = [IO.Compression.ZipFile]::OpenRead($Path)
        try {
            $wb = $zip.GetEntry('xl/workbook.xml')
            if ($null -eq $wb) { return 'no es un xlsx (falta xl/workbook.xml)' }
            $sr = New-Object IO.StreamReader($wb.Open()); $xml = $sr.ReadToEnd(); $sr.Close()
            if ($xml -notmatch 'Plan de cargas') { return "el xlsx no tiene la hoja 'Plan de cargas'" }
        } finally { $zip.Dispose() }
        return ''
    } catch { return $_.Exception.Message }
}

function Get-PlanCargasAloha {
    # Login -> token JWT -> lista del plan (JSON) -> exportes .xlsx -> logout.
    # La lista tira si algo falla (el que llama decide si cae al cache). Los
    # exportes NO tiran: cada uno vuelve con ok/detalle y, si falla, queda el
    # archivo anterior.
    # [24/09/2026] Exportes: GET /plan-cargas/export.xlsx?fuente=BR|OTROS es el
    # mismo boton "exportar" de la pantalla Plan de cargas (hoja 'Plan de cargas',
    # 26 columnas, fechas reales). Con eso 5h (tabla de camiones) y
    # plan_compras\generar_datos.ps1 (Bolivia = fuente OTROS, Pais = BO) dejan de
    # depender de que Gonzalo exporte a mano y la laptop lo suba por git.
    param($cfg, $exports = @())
    $apiBase = ([string]$cfg.url).TrimEnd('/')
    if ([string]::IsNullOrWhiteSpace($apiBase)) { throw "falta 'url' en config\aloha.json" }
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    # [22/10/2026] TOKEN DE INTEGRACION "poronga" (Uruguay; el servidor daba 401 con la clave vieja del usuario Admin): con "token" en
    # config\aloha.json, Bearer <token> a /integraciones/poronga/plan-cargas... (solo lectura, mismas respuestas), sin login ni logout.
    # Sin token, login con username/password como antes. 401 con token = token invalido o revocado; 429 = 60 s y UN reintento.
    $tokA = $(if ($cfg.PSObject.Properties.Name -contains 'token') { ([string]$cfg.token).Trim() } else { '' })
    $usaTok = -not [string]::IsNullOrWhiteSpace($tokA)
    $pref = $(if ($usaTok) { '/integraciones/poronga' } else { '' })
    $msg401 = 'token de Aloha invalido o revocado: crear otro en Aloha -> Configuracion -> Parametros -> Integraciones -> Servidor de reportes (poronga) y cargarlo con cargar_token_aloha.ps1'
    if ($usaTok) {
        $hdr = @{ Authorization = "Bearer $tokA" }
    } else {
        $loginJson  = @{ username = [string]$cfg.username; password = [string]$cfg.password } | ConvertTo-Json -Compress
        $loginBytes = [System.Text.Encoding]::UTF8.GetBytes($loginJson)
        $login = Invoke-RestMethod -Uri "$apiBase/auth/login" -Method Post -Body $loginBytes -ContentType 'application/json; charset=utf-8' -TimeoutSec 30 -UserAgent "poronga/1.0"
        if ($login.debe_cambiar_password) {
            throw "el usuario '$($cfg.username)' todavia tiene la clave inicial del admin: entrar una vez a Aloha con ese usuario y cambiarla"
        }
        if ([string]::IsNullOrWhiteSpace([string]$login.token)) { throw "login sin token (usuario/clave incorrectos?)" }
        $hdr = @{ Authorization = "Bearer $($login.token)" }
    }
    $getA = { param([string]$uri, [string]$outFile)
        for ($iA = 1; $iA -le 2; $iA++) {
            try {
                if ($outFile) { Invoke-WebRequest -Uri $uri -Headers $hdr -OutFile $outFile -UseBasicParsing -TimeoutSec 180 -UserAgent "poronga/1.0"; return $null }
                return (Invoke-WebRequest -Uri $uri -Headers $hdr -TimeoutSec 60 -UserAgent "poronga/1.0" -UseBasicParsing)
            } catch {
                $codA = $null; try { $codA = [int]$_.Exception.Response.StatusCode } catch {}
                if ($codA -eq 401 -and $usaTok) { throw $msg401 }
                if ($codA -eq 429 -and $iA -eq 1) { Start-Sleep -Seconds 60; continue }
                throw
            }
        } }
    $qs = @('limit=5000')
    if (-not [string]::IsNullOrWhiteSpace([string]$cfg.fuente)) { $qs += "fuente=$([uri]::EscapeDataString([string]$cfg.fuente))" }
    $resExports = @()
    try {
        # UTF-8 a mano [24/09/2026]: la API responde application/json sin charset y
        # PS 5.1 decodifica ISO-8859-1: "Corupa" con acento salio como "CorupÃ¡" en el
        # WhatsApp del 24/09. Se leen los bytes crudos y se decodifican como UTF-8.
        $wr = & $getA "$apiBase$pref/plan-cargas?$($qs -join '&')" ''
        $rows = [Text.Encoding]::UTF8.GetString($wr.RawContentStream.ToArray()) | ConvertFrom-Json
        foreach ($ex in @($exports)) {
            $tmp = [string]$ex.path + '.bajando'
            try {
                & $getA "$apiBase$pref/plan-cargas/export.xlsx?fuente=$([uri]::EscapeDataString([string]$ex.fuente))" $tmp | Out-Null
                $chk = Test-XlsxAloha -Path $tmp
                if ($chk) { throw $chk }
                $dirEx = Split-Path $ex.path -Parent
                if (-not (Test-Path -LiteralPath $dirEx)) { New-Item -ItemType Directory -Path $dirEx -Force | Out-Null }
                Move-Item -LiteralPath $tmp -Destination $ex.path -Force
                $resExports += [PSCustomObject]@{ fuente = $ex.fuente; path = $ex.path; ok = $true; detalle = "$([math]::Round((Get-Item -LiteralPath $ex.path).Length / 1KB)) KB" }
            } catch {
                if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
                $resExports += [PSCustomObject]@{ fuente = $ex.fuente; path = $ex.path; ok = $false; detalle = $_.Exception.Message }
            }
        }
    } finally {
        if (-not $usaTok) { try { Invoke-RestMethod -Uri "$apiBase/auth/logout" -Method Post -Headers $hdr -TimeoutSec 15 -UserAgent "poronga/1.0" | Out-Null } catch {} }
    }
    return [PSCustomObject]@{ rows = @($rows); exports = $resExports }
}

if ($null -eq $alohaCfg -or -not $alohaCfg.enabled) {
    Write-Host "    Plan de Cargas deshabilitado (config/aloha.json)" -ForegroundColor DarkYellow
} elseif ([string]::IsNullOrWhiteSpace([string]$alohaCfg.token) -and ([string]::IsNullOrWhiteSpace([string]$alohaCfg.username) -or [string]::IsNullOrWhiteSpace([string]$alohaCfg.password))) {
    Write-Host "    Falta token (o username/password) en config/aloha.json - completar para activar" -ForegroundColor DarkYellow
} else {
    try {
        # Exportes .xlsx que reemplazan las bajadas a mano [24/09/2026]. Nombre fijo:
        # se pisan en cada corrida y quedan como "el mas nuevo" de su carpeta, que es
        # lo que miran 5h y generar_datos. Estan en .gitignore y en $preservar de
        # correr_servidor.ps1: son del servidor, no viajan por git.
        $alohaExports = @(
            @{ fuente = 'BR';    path = (Join-Path $fuentes 'plan_cargas\Plan - Cargas (Aloha API).xlsx') },
            @{ fuente = 'OTROS'; path = (Join-Path $fuentes 'plan_cargas\otros\Plan - Cargas OTROS (Aloha API).xlsx') }
        )
        $resAloha  = Get-PlanCargasAloha -cfg $alohaCfg -exports $alohaExports
        $filasPlan = @($resAloha.rows)
        $planCargas = [PSCustomObject]@{
            generado_en = (Get-Date).ToString('yyyy-MM-dd HH:mm')
            origen      = 'aloha'
            fuente      = [string]$alohaCfg.fuente
            cargas      = $filasPlan
        }
        $planCargas | ConvertTo-Json -Depth 6 -Compress | Out-File -FilePath $planCachePath -Encoding UTF8
        Write-Host "    OK: $($filasPlan.Count) cargas del plan (fuente '$($alohaCfg.fuente)')" -ForegroundColor Green
        foreach ($ex in @($resAloha.exports)) {
            if ($ex.ok) { Write-Host "    export $($ex.fuente): $($ex.detalle) -> $(Split-Path $ex.path -Leaf)" -ForegroundColor Green }
            else {
                Add-Falla -Paso "Plan de Cargas (export $($ex.fuente))" -Detalle "$($ex.detalle) - 5h y plan de compras siguen con el xlsx anterior de la carpeta"
                Write-Host "    export $($ex.fuente) FALLO: $($ex.detalle)" -ForegroundColor Yellow
            }
        }
    } catch {
        $detPlan = $_.Exception.Message
        if (Test-Path $planCachePath) {
            try {
                $planCargas = Get-Content $planCachePath -Raw -Encoding UTF8 | ConvertFrom-Json
                $planCargas.origen = 'cache'
                $edadPlan = [math]::Round(((Get-Date) - [DateTime]::Parse($planCargas.generado_en)).TotalDays, 1)
                Add-Falla -Paso 'Plan de Cargas (Aloha)' -Detalle "$detPlan - sigo con el cache de hace $edadPlan dias"
                Write-Host "    FALLO ($detPlan) - uso cache de hace $edadPlan dias" -ForegroundColor Yellow
            } catch {
                $planCargas = $null
                Add-Falla -Paso 'Plan de Cargas (Aloha)' -Detalle "$detPlan - y el cache no se pudo leer"
            }
        } else {
            Add-Falla -Paso 'Plan de Cargas (Aloha)' -Detalle "$detPlan - y no hay cache local"
            Write-Host "    FALLO ($detPlan) - sin cache" -ForegroundColor Red
        }
    }
}

# Agregados del plan. Estados de Aloha:
#   Solicitado, Confirmado, Cargado, Mar, Puerto  -> todavia no llego a frontera
#   Frontera, Liberado                             -> en camino (llega en dias)
#   Arribado                                       -> en el deposito sin descargar
#   Descargado, Cancelado, Destruida               -> terminados
$PLAN_PENDIENTES = @('Solicitado','Confirmado','Cargado','Mar','Puerto','Frontera','Liberado','Arribado')
$PLAN_EN_CAMINO  = @('Frontera','Liberado')
$PLAN_POR_VENIR  = @('Solicitado','Confirmado','Cargado','Mar','Puerto')
# [02/10/2026] Cajas por CAMION (el 02/10 el resumen dijo "20 camiones · 44.036 cajas": cajas_mic de la API trae las cajas
# del documento aduanero entero, que agrupa varios camiones). Regla (otra sesion, con los exports de Aloha del 24/09):
#   1) "Cajas desc." si existe y no supera 1,3 x la tipica del origen;  2) pallets x cajas por pallet (BR/PY 36, BO 48, EC/CO 54);
#   3) cajas MIC dividido entre las filas que comparten el mismo MIC (misma carpeta + factura);  4) la tipica del origen.
# Caso inverso: un camion con DOS documentos (misma placa y fecha de carga, MICs que suman un camion) se cuenta una vez.
function Get-OrigenPlanRow { param($c) $p = ([string]$c.productor).Trim(); $k = ([string]$c.carpeta_import).Trim().ToUpper()
    if ($p -match '^Paraguay' -or $k -match '^PY') { return 'PY' }; if ($p -match 'Bolivia|Banexfrut|Befrut' -or $k -match '^BO') { return 'BO' }
    if ($k -match '^EC' -or $p -match 'Ecuador|Bonita|Interbanana|Noboa') { return 'EC' }; if ($k -match '^CO') { return 'CO' }; return 'BR' }
$PLAN_TIPICA = @{ BR = 1008; PY = 980; BO = 1050; EC = 1080; CO = 1080 }
$PLAN_CAJAS_PALLET = @{ BR = 36; PY = 35; BO = 48; EC = 54; CO = 54 }
function Get-CajasCamionPlan { param($c, $todos)
    $o = Get-OrigenPlanRow $c; $tip = $PLAN_TIPICA[$o]; if (-not $tip) { $tip = 1000 }
    $desc = 0; if ($c.cajas_desc) { try { $desc = [int]$c.cajas_desc } catch {} }
    if ($desc -gt 0 -and $desc -le 1.3 * $tip) { return $desc }
    $pal = 0; if ($c.cant_pallet) { try { $pal = [int]$c.cant_pallet } catch {} }
    if ($pal -gt 0 -and $pal -le 40) { $cpp = $PLAN_CAJAS_PALLET[$o]; if (-not $cpp) { $cpp = 36 }; return $pal * $cpp }
    $mic = 0; if ($c.cajas_mic) { try { $mic = [int]$c.cajas_mic } catch {} }
    if ($mic -gt 0) {
        if ($mic -le 1.3 * $tip) { return $mic }
        $kc = ([string]$c.carpeta_import).Trim() + '|' + ([string]$c.factura).Trim()
        $n = 1; if ($kc -ne '|' -and $todos) { $n = @($todos | Where-Object { (([string]$_.carpeta_import).Trim() + '|' + ([string]$_.factura).Trim()) -eq $kc }).Count; if ($n -lt 1) { $n = 1 } }
        $v = [int][math]::Round($mic / $n); if ($v -ge 0.5 * $tip -and $v -le 1.3 * $tip) { return $v }
    }
    return $tip
}
# agrupa las filas de un conjunto en camiones (misma placa + misma fecha de carga = un camion) y devuelve @{ camiones; cajas }
function Get-CamionesPlan { param($rows, $todos)
    try {
        $grupos = @{}; $orden = @()
        foreach ($c in $rows) {
            $pl = ([string]$c.placa_camion).Trim().ToUpper(); $fc = ([string]$c.fecha_carga).Trim()
            $k = if ($pl -and $fc) { "$pl|$fc" } else { [string][guid]::NewGuid() }
            if (-not $grupos.ContainsKey($k)) { $grupos[$k] = @(); $orden += $k }
            $grupos[$k] += $c
        }
        $nCam = 0; $cajas = 0
        foreach ($k in $orden) {
            $g = @($grupos[$k])
            if ($g.Count -gt 1) {
                $o = Get-OrigenPlanRow $g[0]; $tip = $PLAN_TIPICA[$o]; if (-not $tip) { $tip = 1000 }
                $sumMic = 0; foreach ($x in $g) { if ($x.cajas_mic) { try { $sumMic += [int]$x.cajas_mic } catch {} } }
                if ($sumMic -gt 0 -and $sumMic -le 1.3 * $tip) { $nCam++; $cajas += $(if ($sumMic -ge 0.5 * $tip) { $sumMic } else { $tip }); continue }   # un camion, dos documentos
            }
            foreach ($x in $g) { $nCam++; $cajas += (Get-CajasCamionPlan $x $todos) }
        }
        return @{ camiones = $nCam; cajas = [int]$cajas }
    } catch {
        Write-Host "    (Get-CamionesPlan fallo: $($_.Exception.Message); se usa cajas_mic)" -ForegroundColor DarkYellow
        return @{ camiones = @($rows).Count; cajas = [int](($rows | ForEach-Object { if ($_.cajas_mic) { [int]$_.cajas_mic } else { 0 } } | Measure-Object -Sum).Sum) }
    }
}
function Get-CajasPlan { param($rows) (Get-CamionesPlan $rows $cargasPlan).cajas }
function Get-ProductoresPlan { param($rows) @($rows | ForEach-Object { ([string]$_.productor).Trim() } | Where-Object { $_ } | Sort-Object -Unique) }
function Get-ConteoStatus { param($rows) $h = [ordered]@{}; foreach ($r in $rows) { $s = [string]$r.status; if (-not $h.Contains($s)) { $h[$s] = 0 }; $h[$s]++ }; $h }

$planSemanas = @(); $planResumen = $null
if ($null -ne $planCargas -and @($planCargas.cargas).Count -gt 0) {
    $cargasPlan = @($planCargas.cargas)
    # Por semana de la FECHA DE CARGA (lunes como clave). carga_semana es texto
    # libre de la planilla y no sirve para ordenar. Las canceladas/destruidas
    # no cuentan: nunca fueron ni van a ser un camion.
    $PLAN_ANULADAS = @('Cancelado','Destruida')
    $porSemana = @{}
    foreach ($c in $cargasPlan) {
        if ($PLAN_ANULADAS -contains [string]$c.status) { continue }
        if ([string]::IsNullOrWhiteSpace([string]$c.fecha_carga)) { continue }
        try { $fc = [DateTime]::Parse([string]$c.fecha_carga) } catch { continue }
        $lunes = $fc.Date.AddDays(-((([int]$fc.DayOfWeek) + 6) % 7))
        $k = $lunes.ToString('yyyy-MM-dd')
        if (-not $porSemana.ContainsKey($k)) { $porSemana[$k] = @() }
        $porSemana[$k] += $c
    }
    foreach ($k in ($porSemana.Keys | Sort-Object)) {
        $g = @($porSemana[$k])
        $cpSem = Get-CamionesPlan $g $cargasPlan
        $planSemanas += [PSCustomObject]@{
            semana_lunes = $k
            camiones     = $cpSem.camiones
            cajas        = $cpSem.cajas
            filas        = $g.Count
            cajas_desc   = [int](($g | ForEach-Object { if ($_.cajas_desc) { [int]$_.cajas_desc } else { 0 } } | Measure-Object -Sum).Sum)
            pallets      = [int](($g | ForEach-Object { if ($_.cant_pallet) { [int]$_.cant_pallet } else { 0 } } | Measure-Object -Sum).Sum)
            productores  = Get-ProductoresPlan $g
            por_status   = Get-ConteoStatus $g
            pendientes   = @($g | Where-Object { $PLAN_PENDIENTES -contains [string]$_.status }).Count
        }
    }
    $hoyPlan   = (Get-Date).Date
    $lunesHoy  = $hoyPlan.AddDays(-((([int]$hoyPlan.DayOfWeek) + 6) % 7)).ToString('yyyy-MM-dd')
    $enCamino  = @($cargasPlan | Where-Object { $PLAN_EN_CAMINO -contains [string]$_.status })
    $porVenir  = @($cargasPlan | Where-Object { $PLAN_POR_VENIR -contains [string]$_.status })
    $arribados = @($cargasPlan | Where-Object { [string]$_.status -eq 'Arribado' })
    $descargadas = @($cargasPlan | Where-Object { [string]$_.status -eq 'Descargado' -and -not [string]::IsNullOrWhiteSpace([string]$_.fecha_descarga) })
    $ultimaDesc = $null
    if ($descargadas.Count -gt 0) { $ultimaDesc = $descargadas | Sort-Object { [DateTime]::Parse([string]$_.fecha_descarga) } | Select-Object -Last 1 }
    $ultimaDescObj = $null
    if ($ultimaDesc) {
        $udCajas = 0
        if ($ultimaDesc.cajas_desc) { $udCajas = [int]$ultimaDesc.cajas_desc } elseif ($ultimaDesc.cajas_mic) { $udCajas = [int]$ultimaDesc.cajas_mic }
        $ultimaDescObj = [PSCustomObject]@{ fecha = [string]$ultimaDesc.fecha_descarga; productor = ([string]$ultimaDesc.productor).Trim(); cajas = $udCajas }
    }
    # Lista camion por camion para la tabla "Plan de Cargas" del resumen ejecutivo de
    # index_brasil.html [17/09/2026]: todo lo pendiente + lo cargado en los ultimos 60
    # dias (descargas recientes, y anuladas recientes tachadas). Tope 150 filas.
    function Get-FechaIsoPlan { param($v)
        if ($null -eq $v) { return $null }
        if ($v -is [DateTime]) { return $v.ToString('yyyy-MM-dd') }
        $sv = [string]$v
        if ($sv -match '^\d{4}-\d{2}-\d{2}') { return $sv.Substring(0, 10) }
        try { return ([DateTime]::Parse($sv)).ToString('yyyy-MM-dd') } catch { return $null }
    }
    $desdeLista = $hoyPlan.AddDays(-60)
    $planLista = @()
    foreach ($c in ($cargasPlan | Sort-Object { $fx = Get-FechaIsoPlan $_.fecha_carga; if ($fx) { $fx } else { '0000-00-00' } } -Descending)) {
        $stL = [string]$c.status
        $fcI = Get-FechaIsoPlan $c.fecha_carga
        $reciente = $false
        if ($fcI) { try { $reciente = ([DateTime]::Parse($fcI) -ge $desdeLista) } catch {} }
        if (-not ($PLAN_PENDIENTES -contains $stL) -and -not $reciente) { continue }
        $planLista += [PSCustomObject]@{
            id = $c.id; status = $stL; productor = ([string]$c.productor).Trim()
            carpeta = [string]$c.carpeta_import; factura = [string]$c.factura
            fecha_carga = $fcI; frontera = [string]$c.frontera
            fecha_frontera = (Get-FechaIsoPlan $c.fecha_frontera); fecha_descarga = (Get-FechaIsoPlan $c.fecha_descarga)
            cajas_mic = $(if ($c.cajas_mic) { [int]$c.cajas_mic } else { $null }); cajas_desc = $(if ($c.cajas_desc) { [int]$c.cajas_desc } else { $null })
            transportista = [string]$c.transportista; placa = [string]$c.placa_camion; placa_remolque = [string]$c.placa_remolque
            chofer = [string]$c.chofer; tt = $c.tt; semana = [string]$c.carga_semana
        }
        if ($planLista.Count -ge 150) { break }
    }
    $semActual = $planSemanas | Where-Object { $_.semana_lunes -eq $lunesHoy } | Select-Object -First 1
    $planResumen = [PSCustomObject]@{
        origen          = $planCargas.origen
        generado_en     = $planCargas.generado_en
        fuente          = $planCargas.fuente
        total           = $cargasPlan.Count
        por_status      = Get-ConteoStatus $cargasPlan
        semana_actual   = $semActual
        en_camino       = [PSCustomObject]@{ camiones = (Get-CamionesPlan $enCamino $cargasPlan).camiones;  cajas = (Get-CajasPlan $enCamino);  por_status = (Get-ConteoStatus $enCamino);  productores = (Get-ProductoresPlan $enCamino) }
        por_venir       = [PSCustomObject]@{ camiones = (Get-CamionesPlan $porVenir $cargasPlan).camiones;  cajas = (Get-CajasPlan $porVenir);  por_status = (Get-ConteoStatus $porVenir);  productores = (Get-ProductoresPlan $porVenir) }
        arribados       = [PSCustomObject]@{ camiones = (Get-CamionesPlan $arribados $cargasPlan).camiones; cajas = (Get-CajasPlan $arribados) }
        ultima_descarga = $ultimaDescObj
        semanas         = $planSemanas
        cargas          = $planLista
    }
    $data | Add-Member -MemberType NoteProperty -Name 'plan_cargas' -Value $planResumen
    Write-Host "    Plan: $($cargasPlan.Count) cargas | en camino $($enCamino.Count) | por venir $($porVenir.Count) | arribados $($arribados.Count) | semanas $($planSemanas.Count)" -ForegroundColor Green
}

# ==========================================================================
# 3.5) Bajar clima de zonas productoras (Open-Meteo, API gratuita sin key)
# ==========================================================================
Write-Host "[clima] Bajando clima de zonas productoras..." -ForegroundColor Cyan

$regionesClima = @(
    @{ id="br_luizalves";  pais="Brasil";   ciudad="Luiz Alves";          bandera="BR"; lat=-26.72; lon=-48.93 },
    @{ id="br_guaramirim"; pais="Brasil";   ciudad="Guaramirim";          bandera="BR"; lat=-26.47; lon=-49.00 },
    @{ id="py_tembiapora"; pais="Paraguay"; ciudad="Tembiapora";          bandera="PY"; lat=-24.92; lon=-55.98 },
    @{ id="py_paraguay_ms"; pais="Paraguay"; ciudad="Paraguay MS (Caaguazu)"; bandera="PY"; lat=-25.345; lon=-55.480 },   # bananal visitado el 11/09/2026, plus code 5866MG49+3V, 69 km de Tembiapora
    @{ id="py_toro_piru";   pais="Paraguay"; ciudad="Toro Piru (Alvarito, San Pedro)"; bandera="PY"; lat=-24.323; lon=-56.445 },   # finca de Alvaro Saldivar (Paraguay AS), plus code 5875MHG3+PQ dado por Gonzalo el 24/09/2026; depto. San Pedro, ~35 km al norte de Santani
    @{ id="bo_yapacani";   pais="Bolivia";  ciudad="Yapacani (default)";  bandera="BO"; lat=-17.40; lon=-63.85 }
)

$weatherCodeMap = @{
    0  = @{ desc="Despejado"; emoji="☀️" }
    1  = @{ desc="Mayormente despejado"; emoji="🌤️" }
    2  = @{ desc="Parcialmente nublado"; emoji="⛅" }
    3  = @{ desc="Nublado"; emoji="☁️" }
    45 = @{ desc="Niebla"; emoji="🌫️" }
    48 = @{ desc="Niebla con escarcha"; emoji="🌫️" }
    51 = @{ desc="Llovizna leve"; emoji="🌦️" }
    53 = @{ desc="Llovizna"; emoji="🌦️" }
    55 = @{ desc="Llovizna densa"; emoji="🌦️" }
    61 = @{ desc="Lluvia leve"; emoji="🌧️" }
    63 = @{ desc="Lluvia"; emoji="🌧️" }
    65 = @{ desc="Lluvia fuerte"; emoji="🌧️" }
    71 = @{ desc="Nieve leve"; emoji="❄️" }
    73 = @{ desc="Nieve"; emoji="❄️" }
    75 = @{ desc="Nieve fuerte"; emoji="❄️" }
    80 = @{ desc="Chubascos"; emoji="🌦️" }
    81 = @{ desc="Chubascos"; emoji="🌧️" }
    82 = @{ desc="Chubascos violentos"; emoji="⛈️" }
    95 = @{ desc="Tormenta"; emoji="⛈️" }
    96 = @{ desc="Tormenta con granizo"; emoji="⛈️" }
    99 = @{ desc="Tormenta violenta"; emoji="⛈️" }
}

function Get-WCode {
    param([int]$c)
    if ($weatherCodeMap.ContainsKey($c)) { return $weatherCodeMap[$c] }
    return @{ desc="Desconocido"; emoji="❓" }
}

$climaData = @()
foreach ($reg in $regionesClima) {
    $tag = "$($reg.bandera) $($reg.ciudad)"
    Write-Host "    $tag... " -NoNewline
    $url = "https://api.open-meteo.com/v1/forecast?latitude=$($reg.lat)&longitude=$($reg.lon)&current=temperature_2m,relative_humidity_2m,precipitation,wind_speed_10m,weather_code&daily=temperature_2m_max,temperature_2m_min,precipitation_sum,weather_code&past_days=92&forecast_days=7&timezone=auto"
    try {
        $r = Invoke-RestMethod -Uri $url -ErrorAction Stop -UserAgent "Mozilla/5.0"
    } catch {
        Write-Host "FALLO ($($_.Exception.Message))" -ForegroundColor Red
        continue
    }

    $codeNow = Get-WCode -c ([int]$r.current.weather_code)
    $diarios = @(); $forecast = @(); $pastWeek = @(); $alertas = @()
    $hoy = (Get-Date).Date

    for ($i=0; $i -lt $r.daily.time.Count; $i++) {
        $fecha = $r.daily.time[$i]
        # Saltar dias sin datos (Open-Meteo a veces devuelve vacios en los mas viejos)
        $rawMin = $r.daily.temperature_2m_min[$i]
        $rawMax = $r.daily.temperature_2m_max[$i]
        if ([string]::IsNullOrWhiteSpace([string]$rawMin) -or [string]::IsNullOrWhiteSpace([string]$rawMax)) { continue }
        $tmin = [double]$rawMin
        $tmax = [double]$rawMax
        $lluvia = [double]$r.daily.precipitation_sum[$i]
        $wcode = [int]$r.daily.weather_code[$i]
        $wm = Get-WCode -c $wcode
        $entry = [PSCustomObject]@{
            fecha = $fecha
            tmin  = [math]::Round($tmin,1)
            tmax  = [math]::Round($tmax,1)
            lluvia = [math]::Round($lluvia,1)
            emoji = $wm.emoji
            desc  = $wm.desc
        }
        $diarios += $entry
        $fechaDate = [DateTime]::Parse($fecha)
        if ($fechaDate -gt $hoy) {
            $forecast += $entry
            if ($tmax -ge 32) { $alertas += "🔥 $fecha max ${tmax}°C - estres por calor" }
            if ($tmin -le 14 -and $tmin -gt 2) { $alertas += "🥶 $fecha min ${tmin}°C - frena crecimiento" }
            if ($tmin -le 2)  { $alertas += "❄️ $fecha min ${tmin}°C - RIESGO HELADA" }
            if ($lluvia -ge 50) { $alertas += "🌧️ $fecha ${lluvia}mm - riesgo Sigatoka/anegamiento" }
        } elseif ($fechaDate -lt $hoy) {
            $pastWeek += $entry
        }
    }

    $pastWeekShort = $pastWeek | Select-Object -Last 7
    $semTmin = ($pastWeekShort | Measure-Object tmin -Minimum).Minimum
    $semTmax = ($pastWeekShort | Measure-Object tmax -Maximum).Maximum
    $semLluvia = ($pastWeekShort | Measure-Object lluvia -Sum).Sum

    # Agregado semanal (anclado a viernes para matchear Cepea)
    $historicoSemanal = @()
    $daysToFriday = (([int]$hoy.DayOfWeek - 5 + 7) % 7)
    if ($daysToFriday -eq 0 -and $hoy.DayOfWeek -ne [DayOfWeek]::Friday) { $daysToFriday = 7 }
    $lastFriday = $hoy.AddDays(-$daysToFriday)
    for ($w = 0; $w -lt 13; $w++) {
        $weekEnd = $lastFriday.AddDays(-$w * 7)
        $weekStart = $weekEnd.AddDays(-6)
        $weekData = $pastWeek | Where-Object {
            $d = [DateTime]::Parse($_.fecha).Date
            $d -ge $weekStart -and $d -le $weekEnd
        }
        if ($weekData.Count -eq 0) { continue }
        $historicoSemanal += [PSCustomObject]@{
            fecha = $weekEnd.ToString('yyyy-MM-dd')
            tmin_avg = [math]::Round(($weekData | Measure-Object tmin -Average).Average, 1)
            tmax_avg = [math]::Round(($weekData | Measure-Object tmax -Average).Average, 1)
            lluvia_total = [math]::Round(($weekData | Measure-Object lluvia -Sum).Sum, 1)
            n_dias = $weekData.Count
        }
    }
    $historicoSemanal = $historicoSemanal | Sort-Object fecha

    $climaData += [PSCustomObject]@{
        id = $reg.id
        pais = $reg.pais
        ciudad = $reg.ciudad
        bandera = $reg.bandera
        lat = $reg.lat
        lon = $reg.lon
        actual = [PSCustomObject]@{
            temp_c        = [math]::Round([double]$r.current.temperature_2m,1)
            humedad       = [int]$r.current.relative_humidity_2m
            lluvia_mm     = [math]::Round([double]$r.current.precipitation,1)
            viento_kmh    = [math]::Round([double]$r.current.wind_speed_10m,0)
            weather_desc  = $codeNow.desc
            weather_emoji = $codeNow.emoji
        }
        semana_pasada = [PSCustomObject]@{
            tmin_c          = [math]::Round([double]$semTmin,1)
            tmax_c          = [math]::Round([double]$semTmax,1)
            lluvia_total_mm = [math]::Round([double]$semLluvia,1)
            # [24/09/2026] dias de calor (>=32) y de frio (<=14) de esos 7 dias, para el resumen de WhatsApp
            dias_max32      = @($pastWeekShort | Where-Object { [double]$_.tmax -ge 32 }).Count
            dias_min14      = @($pastWeekShort | Where-Object { [double]$_.tmin -le 14 }).Count
        }
        forecast_7d = $forecast
        historico_semanal = $historicoSemanal
        alertas = $alertas
    }
    Write-Host "OK $($r.current.temperature_2m)°C $($codeNow.emoji)" -ForegroundColor Green
}

$data | Add-Member -MemberType NoteProperty -Name 'clima' -Value ([PSCustomObject]@{
    actualizado = (Get-Date -Format "yyyy-MM-dd HH:mm")
    fuente      = "Open-Meteo API"
    regiones    = $climaData
})

Write-Host "    Regiones de clima cargadas: $($climaData.Count)" -ForegroundColor Green

# ==========================================================================
# 3.6) Analisis estadistico PRO: correlacion lag clima BR ↔ precio Cepea
# ==========================================================================
Write-Host "[pro] Bajando archivo historico de clima BR y calculando correlaciones..." -ForegroundColor Cyan

function Get-Pearson { param($x, $y)
    $n = [Math]::Min($x.Count, $y.Count)
    if ($n -lt 3) { return 0.0 }
    $sumX = 0.0; $sumY = 0.0
    for ($i=0; $i -lt $n; $i++) { $sumX += $x[$i]; $sumY += $y[$i] }
    $mX = $sumX / $n; $mY = $sumY / $n
    $sXY = 0.0; $sX2 = 0.0; $sY2 = 0.0
    for ($i=0; $i -lt $n; $i++) {
        $dx = $x[$i] - $mX; $dy = $y[$i] - $mY
        $sXY += $dx * $dy; $sX2 += $dx * $dx; $sY2 += $dy * $dy
    }
    $den = [Math]::Sqrt($sX2 * $sY2)
    if ($den -le 0) { return 0.0 }
    return [math]::Round($sXY / $den, 3)
}

function Get-LinReg { param($x, $y)
    $n = [Math]::Min($x.Count, $y.Count)
    if ($n -lt 3) { return @{ slope=0.0; intercept=0.0; r2=0.0; rmse=0.0; n=$n } }
    $sumX = 0.0; $sumY = 0.0
    for ($i=0; $i -lt $n; $i++) { $sumX += $x[$i]; $sumY += $y[$i] }
    $mX = $sumX / $n; $mY = $sumY / $n
    $sXY = 0.0; $sX2 = 0.0; $sY2 = 0.0
    for ($i=0; $i -lt $n; $i++) {
        $dx = $x[$i] - $mX; $dy = $y[$i] - $mY
        $sXY += $dx * $dy; $sX2 += $dx * $dx; $sY2 += $dy * $dy
    }
    if ($sX2 -le 0) { return @{ slope=0.0; intercept=$mY; r2=0.0; rmse=0.0; n=$n } }
    $slope = $sXY / $sX2
    $intercept = $mY - $slope * $mX
    $r2 = if ($sY2 -gt 0) { ($sXY * $sXY) / ($sX2 * $sY2) } else { 0 }
    $sumE2 = 0.0
    for ($i=0; $i -lt $n; $i++) {
        $pred = $intercept + $slope * $x[$i]
        $err = $y[$i] - $pred
        $sumE2 += $err * $err
    }
    $rmse = [Math]::Sqrt($sumE2 / $n)
    return @{
        slope     = [math]::Round($slope, 5)
        intercept = [math]::Round($intercept, 5)
        r2        = [math]::Round($r2, 4)
        rmse      = [math]::Round($rmse, 4)
        n         = $n
    }
}

$brRegiones = $regionesClima | Where-Object { $_.bandera -eq 'BR' }
$correlData = @()
$startDate = $nanica[0].fecha
$endDate = (Get-Date).Date.ToString('yyyy-MM-dd')
$cacheDir = Join-Path $fuentes "clima_archive_cache"
if (-not (Test-Path $cacheDir)) { New-Item -ItemType Directory -Path $cacheDir | Out-Null }

# --------------------------------------------------------------------------
# ANCLAJE AL PRECIO ACTUAL  (agregado 03/09/2026)
#
# PROBLEMA: el forecast mezclaba prediccion climatica (peso r²) con el promedio
# historico del mes (peso 1-r²). Como r² ronda 0,12, el 88% del pronostico era el
# promedio historico — un numero que NO mira donde esta parado el mercado hoy.
# Caso real del 02/09/2026: ultimo Cepea 0,99 y pronostico 1,81 para la semana
# siguiente (+83% en 7 dias), porque el baseline de setiembre es 1,86.
#
# FIX: medir cuanto se desvia el mercado de su propia norma estacional y arrastrar
# ese desvio hacia adelante, decayendo hacia la norma con un phi estimado de los
# propios datos. No toca el modelo climatico: le aplica un factor de nivel a la
# prediccion final. Con desvio 1,0 el factor es 1 y el comportamiento es el viejo.
# --------------------------------------------------------------------------

# Serie de desvio: precio / promedio historico de SU mes. 1,0 = justo en la norma.
$devSerie = @()
$devVistas = @{}
foreach ($nD in $nanica) {
    if ($devVistas.ContainsKey($nD.fecha)) { continue }   # la serie trae fechas repetidas
    $devVistas[$nD.fecha] = $true
    $mesD = [int]([DateTime]::Parse($nD.fecha).Month)
    $blD  = if ($promedioMes.Contains("$mesD")) { [double]$promedioMes["$mesD"] } else { 0 }
    if ($blD -le 0) { continue }
    $devSerie += ([double]$nD.precio / $blD)
}

# phi = persistencia semanal del desvio, via AR(1) sobre (dev - 1).
# phi alto = los desvios duran; phi bajo = el precio vuelve rapido a la norma.
$phiDev = 0.85
$phiFuente = 'default (sin datos suficientes)'
if ($devSerie.Count -ge 30) {
    $xPrev = @(); $yNext = @()
    for ($i = 1; $i -lt $devSerie.Count; $i++) {
        $xPrev += ($devSerie[$i-1] - 1.0)
        $yNext += ($devSerie[$i]   - 1.0)
    }
    $regDev = Get-LinReg $xPrev $yNext
    $phiDev = [double]$regDev.slope
    $phiFuente = "AR(1) n=$($regDev.n) r2=$($regDev.r2)"
}
if ($phiDev -lt 0)    { $phiDev = 0 }      # sin persistencia -> vuelve directo a la norma
if ($phiDev -gt 0.98) { $phiDev = 0.98 }   # techo: nunca asumir desvio permanente

# Desvio actual: EWMA de las ultimas 3 semanas (alpha 0,6) para no colgarse de un
# solo dato ruidoso. Clampeado por si entra basura en la serie.
$devActual = 1.0
if ($devSerie.Count -ge 1) {
    $devUlt = @($devSerie[[Math]::Max(0, $devSerie.Count - 3)..($devSerie.Count - 1)])
    [array]::Reverse($devUlt)   # $devUlt[0] = el mas reciente
    $numD = 0.0; $denD = 0.0; $alphaD = 0.6
    for ($i = 0; $i -lt $devUlt.Count; $i++) {
        $pesoD = [Math]::Pow(1 - $alphaD, $i)
        $numD += $pesoD * $devUlt[$i]; $denD += $pesoD
    }
    if ($denD -gt 0) { $devActual = $numD / $denD }
}
if ($devActual -lt 0.35) { $devActual = 0.35 }
if ($devActual -gt 2.50) { $devActual = 2.50 }

Write-Host ("    Anclaje: mercado al {0:p0} de su norma estacional · phi {1:n3} [{2}]" -f $devActual, $phiDev, $phiFuente) -ForegroundColor DarkCyan

# Helper: fetch histórico diario con NASA POWER (primaria) + Open-Meteo (fallback) + cache
function Get-WeatherHistory {
    param([string]$regId, [double]$lat, [double]$lon, [string]$start, [string]$end)
    $cachePath = Join-Path $cacheDir "$regId.json"
    $startNoDash = $start.Replace('-','')
    $endNoDash   = $end.Replace('-','')

    # Intentar cache primero (si cubre el rango y es del día)
    $daily = @()
    $cacheValid = $false
    if (Test-Path $cachePath) {
        try {
            $cached = Get-Content $cachePath -Raw -Encoding UTF8 | ConvertFrom-Json
            if ($cached.daily -and $cached.daily.Count -gt 0) {
                $lastCacheDate = ($cached.daily | Select-Object -Last 1).fecha
                # cache válido si llega hasta hace ≤7 días
                if ([DateTime]::Parse($lastCacheDate) -ge (Get-Date).AddDays(-7)) {
                    $daily = $cached.daily
                    $cacheValid = $true
                    Write-Host "(cache " -NoNewline -ForegroundColor DarkCyan
                }
            }
        } catch {}
    }

    if (-not $cacheValid) {
        # NASA POWER (primario)
        $urlN = "https://power.larc.nasa.gov/api/temporal/daily/point?parameters=T2M_MIN,T2M_MAX,PRECTOTCORR&community=AG&longitude=$lon&latitude=$lat&start=$startNoDash&end=$endNoDash&format=JSON"
        try {
            $resp = Invoke-RestMethod -Uri $urlN -ErrorAction Stop -TimeoutSec 45 -UserAgent "Mozilla/5.0"
            $tminH = $resp.properties.parameter.T2M_MIN
            $tmaxH = $resp.properties.parameter.T2M_MAX
            $pcpH  = $resp.properties.parameter.PRECTOTCORR
            foreach ($prop in $tminH.PSObject.Properties) {
                $k = $prop.Name  # YYYYMMDD
                if ($k -notmatch '^\d{8}$') { continue }
                $tmin = [double]$prop.Value
                if ($tmin -le -900) { continue }  # NASA usa -999 para missing
                $tmax = [double]$tmaxH.$k
                $llu  = [double]$pcpH.$k
                if ($llu -le -900) { $llu = 0 }
                $fechaIso = "$($k.Substring(0,4))-$($k.Substring(4,2))-$($k.Substring(6,2))"
                $daily += [PSCustomObject]@{ fecha=$fechaIso; tmin=$tmin; tmax=$tmax; lluvia=$llu }
            }
            Write-Host "(NASA " -NoNewline -ForegroundColor DarkGreen
            # Guardar cache
            @{ source='NASA POWER'; updated=(Get-Date).ToString('yyyy-MM-dd HH:mm:ss'); daily=$daily } | ConvertTo-Json -Depth 5 | Out-File $cachePath -Encoding UTF8
        } catch {
            Write-Host "(NASA fallo, prueba Open-Meteo) " -NoNewline -ForegroundColor DarkYellow
            # Fallback Open-Meteo archive
            $urlA = "https://archive-api.open-meteo.com/v1/archive?latitude=$lat&longitude=$lon&start_date=$start&end_date=$end&daily=temperature_2m_max,temperature_2m_min,precipitation_sum&timezone=auto"
            try {
                $arch = Invoke-RestMethod -Uri $urlA -ErrorAction Stop -UserAgent "Mozilla/5.0" -TimeoutSec 30
                for ($i=0; $i -lt $arch.daily.time.Count; $i++) {
                    $rMax = $arch.daily.temperature_2m_max[$i]
                    if ([string]::IsNullOrWhiteSpace([string]$rMax)) { continue }
                    $daily += [PSCustomObject]@{
                        fecha  = $arch.daily.time[$i]
                        tmin   = [double]$arch.daily.temperature_2m_min[$i]
                        tmax   = [double]$arch.daily.temperature_2m_max[$i]
                        lluvia = [double]$arch.daily.precipitation_sum[$i]
                    }
                }
                Write-Host "(Open-Meteo " -NoNewline -ForegroundColor DarkCyan
                @{ source='Open-Meteo archive'; updated=(Get-Date).ToString('yyyy-MM-dd HH:mm:ss'); daily=$daily } | ConvertTo-Json -Depth 5 | Out-File $cachePath -Encoding UTF8
            } catch {
                # Ambas fallaron, intentar cache aunque sea viejo
                if (Test-Path $cachePath) {
                    try {
                        $cached = Get-Content $cachePath -Raw -Encoding UTF8 | ConvertFrom-Json
                        if ($cached.daily) {
                            $daily = $cached.daily
                            Write-Host "(cache viejo " -NoNewline -ForegroundColor DarkYellow
                        }
                    } catch {}
                }
            }
        }
    }
    return ,$daily
}

$dailyPorRegion = @{}   # serie diaria por zona: la reusa la tabla de invierno del comparativo (5c)
foreach ($br in $brRegiones) {
    Write-Host "    archive $($br.ciudad)... " -NoNewline
    $dailyData = Get-WeatherHistory -regId $br.id -lat $br.lat -lon $br.lon -start $startDate -end $endDate
    if (-not $dailyData -or $dailyData.Count -eq 0) {
        Write-Host "sin datos)" -ForegroundColor Red
        continue
    }
    $dailyPorRegion[$br.id] = $dailyData

    # Agrupar daily en bucket semanal Friday-anchored
    $weekBucket = @{}
    foreach ($row in $dailyData) {
        $d = [DateTime]::Parse($row.fecha)
        $daysToFri = (5 - [int]$d.DayOfWeek + 7) % 7
        $weekEnd = $d.AddDays($daysToFri).ToString('yyyy-MM-dd')
        if (-not $weekBucket.ContainsKey($weekEnd)) {
            $weekBucket[$weekEnd] = @{ tmax=@(); tmin=@(); lluvia=@() }
        }
        $weekBucket[$weekEnd].tmax += [double]$row.tmax
        $weekBucket[$weekEnd].tmin += [double]$row.tmin
        $weekBucket[$weekEnd].lluvia += [double]$row.lluvia
    }

    # Alinear con fechas de Cepea (mapeando cada fecha a su Viernes anchor)
    $alignTmax   = New-Object System.Collections.ArrayList
    $alignTmin   = New-Object System.Collections.ArrayList
    $alignLlu    = New-Object System.Collections.ArrayList
    $alignPrec   = New-Object System.Collections.ArrayList
    $alignFechas = New-Object System.Collections.ArrayList
    foreach ($n in $nanica) {
        $nDate = [DateTime]::Parse($n.fecha)
        $daysToFri = (5 - [int]$nDate.DayOfWeek + 7) % 7
        $weekKey = $nDate.AddDays($daysToFri).ToString('yyyy-MM-dd')
        if ($weekBucket.ContainsKey($weekKey)) {
            $b = $weekBucket[$weekKey]
            [void]$alignTmax.Add( (($b.tmax  | Measure-Object -Average).Average) )
            [void]$alignTmin.Add( (($b.tmin  | Measure-Object -Average).Average) )
            [void]$alignLlu.Add(  (($b.lluvia| Measure-Object -Sum).Sum) )
            [void]$alignPrec.Add( $n.precio )
            [void]$alignFechas.Add($n.fecha)
        }
    }
    $nAlign = $alignTmax.Count

    # Pearson en lags 0..4 (weather[t-lag] vs price[t])
    $corrTmax = @(); $corrTmin = @(); $corrLlu = @()
    for ($lag = 0; $lag -le 4; $lag++) {
        if ($nAlign -le ($lag + 3)) { $corrTmax += 0; $corrTmin += 0; $corrLlu += 0; continue }
        $wSliceMax = @($alignTmax[0..($nAlign - 1 - $lag)])
        $wSliceMin = @($alignTmin[0..($nAlign - 1 - $lag)])
        $wSliceLlu = @($alignLlu[0..($nAlign  - 1 - $lag)])
        $pSlice    = @($alignPrec[$lag..($nAlign - 1)])
        $corrTmax += (Get-Pearson $wSliceMax $pSlice)
        $corrTmin += (Get-Pearson $wSliceMin $pSlice)
        $corrLlu  += (Get-Pearson $wSliceLlu $pSlice)
    }

    # Mejor lag (mayor |r|)
    function Get-MejorLag { param($corrs)
        $bestLag = 0; $bestAbs = 0.0
        for ($i=0; $i -lt $corrs.Count; $i++) {
            if ([Math]::Abs($corrs[$i]) -gt $bestAbs) { $bestAbs = [Math]::Abs($corrs[$i]); $bestLag = $i }
        }
        return @{ lag = $bestLag; r = $corrs[$bestLag] }
    }
    $mejorTmax = Get-MejorLag $corrTmax
    $mejorTmin = Get-MejorLag $corrTmin
    $mejorLlu  = Get-MejorLag $corrLlu

    # Regresion lineal lag 4 (para forecast)
    $reg4 = @{ slope=0.0; intercept=0.0; r2=0.0; rmse=0.0; n=0 }
    if ($nAlign -gt 7) {
        $xLag4 = @($alignTmax[0..($nAlign - 1 - 4)])
        $yLag4 = @($alignPrec[4..($nAlign - 1)])
        $reg4 = Get-LinReg $xLag4 $yLag4
    }

    # Forecast: 4 semanas hacia adelante usando tmax observado los ultimos 4 alineados
    # Modelo combinado: prediccion climatica (r² weight) + baseline estacional (1-r² weight)
    $forecast4w = @()
    $lastCepeaDate = [DateTime]::Parse($nanica[-1].fecha)
    $w = [double]$reg4.r2
    if ($w -lt 0) { $w = 0 } elseif ($w -gt 1) { $w = 1 }
    for ($k = 1; $k -le 4; $k++) {
        $idx = $nAlign - 5 + $k
        if ($idx -lt 0 -or $idx -ge $nAlign) { continue }
        $tmaxIn   = [double]$alignTmax[$idx]
        $predClim = [double]$reg4.intercept + [double]$reg4.slope * $tmaxIn
        $fecForecast = $lastCepeaDate.AddDays($k * 7)
        $mesObj = $fecForecast.Month
        $baseline = if ($promedioMes.Contains("$mesObj")) { [double]$promedioMes["$mesObj"] } else { 1.36 }
        $predSinAncla = $predClim * $w + $baseline * (1 - $w)

        # Anclaje al nivel actual: arrastra el desvio de hoy respecto de la norma,
        # decayendo phi^k hacia esa norma a medida que se aleja el horizonte.
        # k=1 pega casi el desvio entero; k=4 ya volvio bastante a lo estacional.
        $factorAncla = 1 + ($devActual - 1) * [Math]::Pow($phiDev, $k)
        $predComb = $predSinAncla * $factorAncla

        $forecast4w += [PSCustomObject]@{
            semanas_adelante = $k
            fecha            = $fecForecast.ToString('yyyy-MM-dd')
            precio_pred      = [math]::Round([Math]::Max(0.1, $predComb), 3)
            precio_clim_puro = [math]::Round([Math]::Max(0.1, $predClim), 3)
            baseline_mes     = [math]::Round($baseline, 3)
            peso_clim        = [math]::Round($w, 3)
            pred_sin_ancla   = [math]::Round([Math]::Max(0.1, $predSinAncla), 3)
            factor_ancla     = [math]::Round($factorAncla, 3)
            desvio_actual    = [math]::Round($devActual, 3)
            phi_desvio       = [math]::Round($phiDev, 3)
            tmax_input       = [math]::Round($tmaxIn, 1)
            tmax_input_fecha = [string]$alignFechas[$idx]
            ci_low           = [math]::Round([Math]::Max(0.1, $predComb - [double]$reg4.rmse), 3)
            ci_high          = [math]::Round($predComb + [double]$reg4.rmse, 3)
        }
    }

    # Serie semanal alineada (para charts: precio vs fecha vs tmin/tmax)
    $serieSemanal = @()
    for ($i = 0; $i -lt $nAlign; $i++) {
        $serieSemanal += [PSCustomObject]@{
            fecha = [string]$alignFechas[$i]
            tmin  = [math]::Round([double]$alignTmin[$i], 1)
            tmax  = [math]::Round([double]$alignTmax[$i], 1)
            lluvia = [math]::Round([double]$alignLlu[$i], 1)
        }
    }

    $correlData += [PSCustomObject]@{
        id = $br.id
        ciudad = $br.ciudad
        n_semanas = $nAlign
        tmax = $corrTmax
        tmin = $corrTmin
        lluvia = $corrLlu
        mejor_tmax = $mejorTmax
        mejor_tmin = $mejorTmin
        mejor_lluvia = $mejorLlu
        regresion_lag4 = $reg4
        forecast_4w = $forecast4w
        serie_semanal = $serieSemanal
    }
    Write-Host "OK ($nAlign sem · mejor tmax: lag $($mejorTmax.lag) r=$($mejorTmax.r) · reg r²=$($reg4.r2) rmse=$($reg4.rmse))" -ForegroundColor Green
}

$data.clima | Add-Member -MemberType NoteProperty -Name 'correlacion' -Value ([PSCustomObject]@{
    metodologia = "Pearson semanal Friday-anchored, weather[t-lag] vs precio Cepea Nanica primeira[t]"
    nota        = "Solo regiones BR (Cepea es referencia BR). Lags 0-4 semanas. r >0,3 = correlacion debil; >0,5 = moderada; >0,7 = fuerte"
    regiones    = $correlData
}) -Force

# ==========================================================================
# 3.7) Precio Paraguay - Banana Carape Mercado Central Asuncion (SIMA)
#      Fuente: preciosdelagro.com (datos oficiales SIMA-MAG, frecuencia ~2-3 dias)
# ==========================================================================
Write-Host "[py] Bajando precio banana Carape PY (Mercado Asuncion)... " -NoNewline
$cachePyPath = Join-Path $fuentes "precios_py_cache.json"
$pyData = $null
try {
    $htmlPy = (Invoke-WebRequest -UseBasicParsing -Uri 'https://preciosdelagro.com/producto/39-banana-carape' -UserAgent 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36' -TimeoutSec 30 -ErrorAction Stop).Content

    # Precio actual (PYG)
    $precioPyActual = $null
    if ($htmlPy -match 'aria-label="Precio">([\d.,]+)\s*Gs') {
        $precioPyActual = [double](($matches[1] -replace '\.','').Trim())
    }
    # Fecha actualizado (dd/mm/yyyy -> yyyy-mm-dd)
    $fechaUpd = $null
    if ($htmlPy -match 'Actualizado el (\d{2})/(\d{2})/(\d{4})') {
        $fechaUpd = "$($matches[3])-$($matches[2])-$($matches[1])"
    }
    # Serie historica desde el chart ApexCharts
    $seriePy = @()
    if ($htmlPy -match '(?s)series\s*:\s*\[\s*\{[^}]*data\s*:\s*(\[[^\]]+\])') {
        try {
            $arr = $matches[1] | ConvertFrom-Json
            # Deduplicar por fecha (la web a veces repite la misma fecha)
            $byFecha = @{}
            foreach ($p in $arr) { $byFecha[$p.x] = [double]$p.y }
            foreach ($k in ($byFecha.Keys | Sort-Object)) {
                $seriePy += [PSCustomObject]@{ fecha = $k; precio_caja_pyg = $byFecha[$k] }
            }
        } catch {}
    }

    $pyData = [PSCustomObject]@{
        fuente            = 'SIMA / preciosdelagro.com'
        producto          = 'Banana Carape'
        mercado           = 'Mercado Central Abasto Asuncion (DAMA)'
        unidad            = 'PYG/caja 23-25 kg'
        kg_caja_aprox     = 24
        precio_caja_pyg   = $precioPyActual
        fecha_actualizado = $fechaUpd
        actualizado       = (Get-Date).ToString('yyyy-MM-dd HH:mm')
        serie             = $seriePy
    }

    # Guardar cache
    $pyData | ConvertTo-Json -Depth 5 | Out-File $cachePyPath -Encoding UTF8
    Write-Host "OK PYG $precioPyActual/caja (fecha $fechaUpd, $($seriePy.Count) puntos)" -ForegroundColor Green
} catch {
    Write-Host "FALLO ($($_.Exception.Message))" -ForegroundColor Red
    # Fallback cache
    $usoCache = $false
    if (Test-Path $cachePyPath) {
        try {
            $pyData = Get-Content $cachePyPath -Raw -Encoding UTF8 | ConvertFrom-Json
            Write-Host "    (usando cache local: $($pyData.fecha_actualizado))" -ForegroundColor DarkYellow
            $usoCache = $true
        } catch {}
    }
    $detPy = if ($usoCache) { "$($_.Exception.Message) — sigo con cache del $($pyData.fecha_actualizado)" } else { $_.Exception.Message }
    Add-Falla -Paso 'Paraguay (SIMA)' -Detalle $detPy
}
if ($null -ne $pyData) {
    $data | Add-Member -MemberType NoteProperty -Name 'paraguay' -Value $pyData -Force
}

# ==========================================================================
# 4) Guardar JSON sidecar (por si necesitas verlo)
# ==========================================================================
$json = $data | ConvertTo-Json -Depth 10 -Compress
# Reemplazar \$ por $ para JSON limpio en el sidecar
$jsonSidecar = $json -replace '\\\$','$'
$jsonSidecar | Out-File $jsonPath -Encoding UTF8 -NoNewline
Write-Host "[4/6] JSON sidecar guardado en $jsonPath" -ForegroundColor Cyan

# 5) Inyectar JSON en los HTMLs que tengan los marcadores Cepea
Write-Host "[5/6] Inyectando datos en archivos HTML..." -ForegroundColor Cyan

# Para el HTML embebido, usar JSON con keys string (los meses ya estan como string)
$jsonInline = $data | ConvertTo-Json -Depth 10 -Compress
$jsonInline = $jsonInline -replace '\\\$','$'

# Patron: /*__CEPEA_JSON__*/<lo-que-sea>/*__END__*/
$pattern = '/\*__CEPEA_JSON__\*/.*?/\*__END__\*/'
$replacement = "/*__CEPEA_JSON__*/$jsonInline/*__END__*/"

foreach ($targetHtml in $htmlTargets) {
    if (-not (Test-Path $targetHtml)) {
        Write-Host "    (skip) no existe: $targetHtml" -ForegroundColor DarkYellow
        continue
    }
    $html = Get-Content $targetHtml -Raw -Encoding UTF8
    if ($html -notmatch $pattern) {
        Write-Host "    (skip) sin marcadores Cepea: $(Split-Path $targetHtml -Leaf)" -ForegroundColor DarkYellow
        continue
    }
    $newHtml = [regex]::Replace($html, $pattern, { param($m) $replacement }, 'Singleline')
    Set-Content -Path $targetHtml -Value $newHtml -Encoding UTF8 -NoNewline
    Write-Host "    OK $(Split-Path $targetHtml -Leaf)" -ForegroundColor Green
}

# ==========================================================================
# 5c) Mercado UY multi-origen desde Penta  (index_mercado.html)
#     [agregado 04/09/2026]
#
# Lee TODOS los `detalle_UYimport_*.xlsx` de `penta\` y de
# `archivo\importaciones_uy\` (extractos de aduana con Importador y Fecha por
# fila; 2024, 2025 y 2026), los fusiona deduplicando, y arma:
#   - `fuentes\mercado_uy.json` -> index_mercado.html (multi-origen, ano en curso)
#   - `fuentes\mercado_br.json` -> index_brasil.html (Brasil solo, ano contra ano;
#     bloque 5c-BR mas abajo, agregado 08/09/2026)
#
# Por que existe: las secciones de mercado de index/brasil/PY-BO estaban
# hardcodeadas a mano con datos ene-11may/2026 y quedaron falsas (decian
# "Paraguay se contrajo a 1/4" cuando Paraguay se multiplico por 7 desde mayo).
# Estas paginas se regeneran solas y no se pueden desactualizar.
#
# ⚠️ Trampas conocidas de Penta, ya contempladas aca:
#   - TRAMPA 1: extractos que se solapan -> se deduplica por
#     fecha|origen|importador|kg|fob antes de agregar.
#   - TRAMPA 2 (Ecuador kgNeto == fob): REFUTADA el 04/09/2026. Es un falso
#     positivo — Ecuador se declara a 1,00 USD/kg, asi que el FOB coincide
#     numericamente con los kilos. NO corregir. Validar con kgNeto/kgBruto (~0,92).
#   - TRAMPA 3: el periodo de la hoja Parametros miente -> se usa el max(Fecha) real.
#   - El XML de xlsx SIEMPRE trae punto decimal: parsear con InvariantCulture.
#     NO pasar por CSV (la cultura es-UY escribe coma y al releer infla x100).
# ==========================================================================
Write-Host "[5c] Mercado UY multi-origen (Penta)..." -ForegroundColor Cyan

function Read-PentaDetalle {
    # Lee la hoja "Detalle" de un extracto Penta sin Excel COM.
    # Las columnas se ubican POR NOMBRE DE ENCABEZADO porque Penta exporta dos
    # layouts distintos (verificado 08/09/2026):
    #   - largo, 35 col. (archivo\importaciones_uy\, extractos de may/2026):
    #     DUA | Fecha | ... | U$S FOB | U$S VNA | ... | Kgs. Netos | Kgs. Brutos | Importador | ...
    #   - corto, 7 col. (penta\, extractos de sep/2026):
    #     Fecha | Pais de Origen | Kgs. Netos | Kgs. Brutos | Descripcion | Importador | U$S VNA
    # El valor es U$S VNA en los dos (en el largo FOB y VNA coinciden fila a fila).
    param([string]$Path)
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
    $ent = @{}
    foreach ($e in $zip.Entries) {
        $sr = New-Object System.IO.StreamReader($e.Open())
        $ent[$e.FullName] = $sr.ReadToEnd(); $sr.Close()
    }
    $zip.Dispose()
    $sst = New-Object System.Collections.Generic.List[string]
    if ($ent.ContainsKey('xl/sharedStrings.xml')) {
        foreach ($m in [regex]::Matches($ent['xl/sharedStrings.xml'],'(?s)<si>(.*?)</si>')) {
            $sst.Add([System.Net.WebUtility]::HtmlDecode((-join ([regex]::Matches($m.Groups[1].Value,'(?s)<t[^>]*>(.*?)</t>') | ForEach-Object { $_.Groups[1].Value }))))
        }
    }
    $tgt = $null
    foreach ($m in [regex]::Matches($ent['xl/workbook.xml'],'<sheet[^>]*name="([^"]+)"[^>]*r:id="(rId\d+)"')) {
        if ($m.Groups[1].Value -eq 'Detalle') {
            # el tag Relationship puede traer Target antes que Id (export de Aloha) o despues (Excel): se busca el tag y despues el Target
            $relTag = [regex]::Match($ent['xl/_rels/workbook.xml.rels'],'<Relationship\b[^>]*\bId="'+$m.Groups[2].Value+'"[^>]*>').Value
            $rm = [regex]::Match($relTag,'Target="([^"]+)"')
            $tgt = ($rm.Groups[1].Value -replace '^/?(xl/)?','')
        }
    }
    if (-not $tgt -or -not $ent.ContainsKey("xl/$tgt")) { return ,@() }
    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    $filas = New-Object System.Collections.Generic.List[object]
    $col = $null      # encabezado -> indice de columna; se arma con la primera fila
    $ixF = $null; $ixO = $null; $ixK = $null; $ixB = $null; $ixI = $null; $ixV = $null
    foreach ($fm in [regex]::Matches($ent["xl/$tgt"],'(?s)<row[^>]*>(.*?)</row>')) {
        $cel = @{}
        # (?:/>|>(.*?)</c>) : una celda vacia viene auto-cerrada (<c r="Q5" s="1"/>) y sin esto se tragaba la celda siguiente
        foreach ($cm in [regex]::Matches($fm.Groups[1].Value,'(?s)<c r="([A-Z]+)\d+"([^>]*?)(?:/>|>(.*?)</c>)')) {
            $ci = 0; foreach ($ch in $cm.Groups[1].Value.ToCharArray()) { $ci = $ci*26 + ([int][char]$ch - 64) }
            $at = $cm.Groups[2].Value; $inn = $cm.Groups[3].Value
            $vm = [regex]::Match($inn,'(?s)<v>(.*?)</v>')
            $val = if ($vm.Success) { $vm.Groups[1].Value } else { -join ([regex]::Matches($inn,'(?s)<t[^>]*>(.*?)</t>') | ForEach-Object { $_.Groups[1].Value }) }
            if ($at -match 't="s"' -and $val -match '^\d+$') { $val = $sst[[int]$val] }
            $cel[$ci] = [System.Net.WebUtility]::HtmlDecode($val)
        }
        if ($null -eq $col) {
            $col = @{}
            foreach ($k in $cel.Keys) { $col[(($cel[$k] -replace '\s+',' ').Trim())] = $k }
            $buscar = { param($rx) foreach ($h in $col.Keys) { if ($h -match $rx) { return $col[$h] } } return $null }
            $ixF = & $buscar '^Fecha$';        $ixO = & $buscar '^Pa.s de Origen$'
            $ixK = & $buscar '^Kgs\. Netos$';  $ixB = & $buscar '^Kgs\. Brutos$'
            $ixI = & $buscar '^Importador$';   $ixV = & $buscar '^U\$S VNA$'
            if ($null -eq $ixV) { $ixV = & $buscar '^U\$S FOB$' }
            if ($null -eq $ixF -or $null -eq $ixO -or $null -eq $ixK -or $null -eq $ixI -or $null -eq $ixV) {
                Write-Host "    (aviso) $(Split-Path $Path -Leaf): no reconozco las columnas (Fecha / Pais de Origen / Kgs. Netos / Importador / U`$S VNA). Encabezados: $($col.Keys -join ' | ')" -ForegroundColor DarkYellow
                return ,@()
            }
            continue
        }
        if (-not $cel.ContainsKey($ixF) -or [string]::IsNullOrWhiteSpace($cel[$ixF])) { continue }
        try {
            $fecha = [DateTime]::FromOADate([double]::Parse($cel[$ixF],$inv))
            $kgB = 0.0
            if ($null -ne $ixB -and $cel.ContainsKey($ixB)) { $kgB = [double]::Parse($cel[$ixB],$inv) }
            $filas.Add([PSCustomObject]@{
                fecha      = $fecha.ToString('yyyy-MM-dd')
                anio       = $fecha.Year
                mes        = $fecha.Month
                dia        = $fecha.Day
                origen     = (($cel[$ixO] -replace '\s+',' ').Trim())
                kg         = [double]::Parse($cel[$ixK],$inv)
                kgBruto    = $kgB
                importador = (($cel[$ixI] -replace '\s+',' ').Trim())
                fob        = [double]::Parse($cel[$ixV],$inv)
            })
        } catch { }
    }
    return ,$filas.ToArray()
}

$mercadoHtml = Join-Path $base "index_mercado.html"
# Los extractos viven en dos carpetas: penta\ (los nuevos, ene-ago/2026) y
# archivo\importaciones_uy\ (2024, 2025 y ene-11may/2026, todos con importador).
# Se leen TODOS y se deduplican por clave, asi que los solapados (mismo periodo
# bajado dos veces, o "solo Brasil" adentro de "PY+BR+BO") no suman de mas.
$pentaDirs = @((Join-Path $base "penta"), (Join-Path $base "archivo\importaciones_uy"))
$xlsxPenta = @()
foreach ($pDir in $pentaDirs) {
    if (Test-Path $pDir) { $xlsxPenta += @(Get-ChildItem $pDir -Filter "detalle_UYimport_*.xlsx" -ErrorAction SilentlyContinue) }
}

if ($xlsxPenta.Count -eq 0) {
    Write-Host "    (skip) no hay detalle_UYimport_*.xlsx en penta\" -ForegroundColor DarkYellow
} else {
    # TRAMPA 1 (extractos que se solapan): deduplicar por CONTEO, no por presencia.
    # Una operacion puede repetirse LEGITIMAMENTE dentro de un mismo extracto — dos
    # contenedores iguales el mismo dia, mismo importador, mismo peso y valor (pasa:
    # 5 casos en los extractos de ene-ago 2026). Deduplicar por presencia se los come.
    # Solucion: para cada clave se toma el MAXIMO de veces que aparece en UN archivo.
    # Asi un extracto solapado no suma de mas, y los repetidos genuinos se conservan.
    $archivos = @(); $porClave = @{}
    foreach ($x in $xlsxPenta) {
        $f = Read-PentaDetalle $x.FullName
        $cnt = @{}
        foreach ($r in $f) {
            $k = "$($r.fecha)|$($r.origen)|$($r.importador)|$($r.kg)|$($r.fob)"
            if (-not $cnt.ContainsKey($k)) { $cnt[$k] = @{ n = 0; row = $r } }
            $cnt[$k].n++
        }
        foreach ($k in $cnt.Keys) {
            if (-not $porClave.ContainsKey($k) -or $porClave[$k].n -lt $cnt[$k].n) { $porClave[$k] = $cnt[$k] }
        }
        $archivos += "$($x.Name) ($($f.Count) filas)"
    }
    $todo = @()
    foreach ($k in $porClave.Keys) {
        for ($i = 0; $i -lt $porClave[$k].n; $i++) { $todo += $porClave[$k].row }
    }
    if ($todo.Count -eq 0) {
        Write-Host "    (skip) los xlsx no tienen filas legibles" -ForegroundColor DarkYellow
    } else {
        $anioP  = ($todo | Measure-Object anio -Maximum).Maximum
        $delAnio = @($todo | Where-Object { $_.anio -eq $anioP })
        $corte  = ($delAnio | Sort-Object fecha | Select-Object -Last 1).fecha   # TRAMPA 3
        $ORIG   = @($delAnio | Group-Object origen | Sort-Object { -(($_.Group|Measure-Object kg -Sum).Sum) } | ForEach-Object { $_.Name })
        $mesMax = ($delAnio | Measure-Object mes -Maximum).Maximum
        $corteV = [int][Math]::Floor($mesMax / 2)          # mitad del periodo cubierto
        $V1 = 1..$corteV; $V2 = ($corteV+1)..$mesMax

        function T { param($sel) [math]::Round(((($sel | Measure-Object kg -Sum).Sum) / 1000), 1) }

        $mensual = [ordered]@{}
        foreach ($o in $ORIG) {
            $mensual[$o] = @(1..$mesMax | ForEach-Object { $m=$_; T (@($delAnio | Where-Object { $_.origen -eq $o -and $_.mes -eq $m })) })
        }

        $porOrigen = @()
        foreach ($o in $ORIG) {
            $a = (T (@($delAnio | Where-Object { $_.origen -eq $o -and $V1 -contains $_.mes }))) / $V1.Count
            $b = (T (@($delAnio | Where-Object { $_.origen -eq $o -and $V2 -contains $_.mes }))) / $V2.Count
            $fa = @($delAnio | Where-Object { $_.origen -eq $o -and $V1 -contains $_.mes })
            $fb = @($delAnio | Where-Object { $_.origen -eq $o -and $V2 -contains $_.mes })
            $porOrigen += [PSCustomObject]@{
                origen = $o
                v1 = [math]::Round($a,0); v2 = [math]::Round($b,0)
                fobV1 = if (($fa|Measure-Object kg -Sum).Sum) { [math]::Round((($fa|Measure-Object fob -Sum).Sum)/(($fa|Measure-Object kg -Sum).Sum),3) } else { 0 }
                fobV2 = if (($fb|Measure-Object kg -Sum).Sum) { [math]::Round((($fb|Measure-Object fob -Sum).Sum)/(($fb|Measure-Object kg -Sum).Sum),3) } else { 0 }
            }
        }

        $impNombres = @($delAnio | Group-Object importador | Sort-Object { -(($_.Group|Measure-Object kg -Sum).Sum) } | ForEach-Object { $_.Name })
        $importadores = @()
        foreach ($i in $impNombres) {
            $po = [ordered]@{}
            foreach ($o in $ORIG) {
                $po[$o] = @(
                    [math]::Round((T (@($delAnio | Where-Object { $_.importador -eq $i -and $_.origen -eq $o -and $V1 -contains $_.mes }))) / $V1.Count, 0),
                    [math]::Round((T (@($delAnio | Where-Object { $_.importador -eq $i -and $_.origen -eq $o -and $V2 -contains $_.mes }))) / $V2.Count, 0)
                )
            }
            $importadores += [PSCustomObject]@{
                nombre = $i
                v1 = [math]::Round((T (@($delAnio | Where-Object { $_.importador -eq $i -and $V1 -contains $_.mes }))) / $V1.Count, 0)
                v2 = [math]::Round((T (@($delAnio | Where-Object { $_.importador -eq $i -and $V2 -contains $_.mes }))) / $V2.Count, 0)
                porOrigen = $po
            }
        }

        # Interanual y estacional desde el agregado historico (uy_import_agg.json)
        $interanual = [ordered]@{}; $estacional = @()
        $aggPath = Join-Path $fuentes "uy_import_agg.json"
        if (Test-Path $aggPath) {
            try {
                $agg = Get-Content $aggPath -Raw -Encoding UTF8 | ConvertFrom-Json
                $aniosH = @($agg | Select-Object -ExpandProperty anio -Unique | Sort-Object | Where-Object { $_ -lt $anioP })
                foreach ($o in $ORIG) {
                    $serie = [ordered]@{}
                    foreach ($ah in $aniosH) {
                        $s = @($agg | Where-Object { $_.anio -eq $ah -and $_.origen -eq $o -and $V2 -contains $_.mes })
                        $serie["$ah"] = [math]::Round(((($s|Measure-Object kg -Sum).Sum)/1000)/$V2.Count, 0)
                    }
                    $serie["$anioP"] = ($porOrigen | Where-Object { $_.origen -eq $o }).v2
                    $interanual[$o] = $serie
                }
                foreach ($ah in $aniosH) {
                    $e1 = @($agg | Where-Object { $_.anio -eq $ah -and $V1 -contains $_.mes })
                    $e2 = @($agg | Where-Object { $_.anio -eq $ah -and $V2 -contains $_.mes })
                    $estacional += [PSCustomObject]@{ anio=$ah
                        v1=[math]::Round(((($e1|Measure-Object kg -Sum).Sum)/1000)/$V1.Count,0)
                        v2=[math]::Round(((($e2|Measure-Object kg -Sum).Sum)/1000)/$V2.Count,0) }
                }
                $estacional += [PSCustomObject]@{ anio=$anioP
                    v1=[math]::Round((($porOrigen|Measure-Object v1 -Sum).Sum),0)
                    v2=[math]::Round((($porOrigen|Measure-Object v2 -Sum).Sum),0) }
            } catch { }
        }

        $mercado = [ordered]@{
            generado   = (Get-Date).ToString('yyyy-MM-dd HH:mm')
            fuente     = 'Penta Transaction · NCM 0803.90 · importaciones Uruguay'
            archivos   = $archivos
            anio       = $anioP
            corte      = $corte
            registros  = $delAnio.Count
            meses      = $mesMax
            corteVentana = $corteV
            origenes   = $ORIG
            mensual    = $mensual
            porOrigen  = $porOrigen
            importadores = $importadores
            interanual = $interanual
            estacional = $estacional
        }
        $mercadoJson = $mercado | ConvertTo-Json -Depth 10 -Compress
        Set-Content -Path (Join-Path $fuentes "mercado_uy.json") -Value $mercadoJson -Encoding UTF8
        Write-Host "    sidecar: fuentes\mercado_uy.json ($($delAnio.Count) reg, $($ORIG.Count) origenes, corte $corte)" -ForegroundColor Green

        if (Test-Path $mercadoHtml) {
            $mTxt = Get-Content $mercadoHtml -Raw -Encoding UTF8
            $patM = '/\*__MERCADO_JSON__\*/.*?/\*__END_MERCADO__\*/'
            $nM = ([regex]::Matches($mTxt, $patM, 'Singleline')).Count
            if ($nM -ne 1) {
                Write-Host "    (skip) index_mercado.html: esperaba 1 par de marcadores, hay $nM" -ForegroundColor Red
            } else {
                $repM = '/*__MERCADO_JSON__*/' + $mercadoJson + '/*__END_MERCADO__*/'
                $mNuevo = [regex]::Replace($mTxt, $patM, { param($m) $repM }, 'Singleline')
                Set-Content -Path $mercadoHtml -Value $mNuevo -Encoding UTF8 -NoNewline
                Write-Host "    OK index_mercado.html" -ForegroundColor Green
            }
        } else {
            Write-Host "    (aviso) falta index_mercado.html — el sidecar quedo generado igual" -ForegroundColor DarkYellow
        }

        # ------------------------------------------------------------------
        # Build-MercadoOrigen: UN origen, ano contra ano  [08/09/2026]
        #
        # Toma el pool deduplicado de extractos, filtra a un origen y arma, por
        # ano, el total del mercado y cada importador, comparando cada ano en la
        # MISMA VENTANA que cubre el ano en curso (1/1 al dia de corte) — nunca
        # un ano entero contra 8 meses (TRAMPA 3). Cuota = toneladas netas sobre
        # el total del origen (no USD: el valor declarado es menos confiable que
        # el peso). Devuelve $null si el origen no tiene filas.
        # Lo usan 5c-BR (index_brasil.html) y 5c-PYBO (index_paraguay_bolivia.html).
        # ------------------------------------------------------------------
        function Build-MercadoOrigen {
            param($Filas, [string]$Origen, [string]$Corte, [int]$AnioP)
            $rows = @($Filas | Where-Object { $_.origen -eq $Origen })
            if ($rows.Count -eq 0) { return $null }
            $corteD = [DateTime]::ParseExact($Corte, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
            $cM = $corteD.Month; $cD = $corteD.Day
            $mesCompleto = ($cD -eq [DateTime]::DaysInMonth($corteD.Year, $cM))
            $anios = @($rows | ForEach-Object { $_.anio } | Sort-Object -Unique)

            # Un solo paso por las filas: acumuladores por "importador|anio" y "*|anio" (= total mercado del origen)
            $acc = @{}
            foreach ($r in $rows) {
                $enV = (($r.mes -lt $cM) -or ($r.mes -eq $cM -and $r.dia -le $cD))
                foreach ($key in @("$($r.importador)|$($r.anio)", "*|$($r.anio)")) {
                    if (-not $acc.ContainsKey($key)) {
                        $acc[$key] = @{ tKg=0.0; tUsd=0.0; tN=0; vKg=0.0; vUsd=0.0; vN=0; mKg=(New-Object double[] 13); mN=(New-Object int[] 13); ultimo='' }
                    }
                    $s = $acc[$key]
                    $s.tKg += $r.kg; $s.tUsd += $r.fob; $s.tN++
                    $s.mKg[$r.mes] += $r.kg; $s.mN[$r.mes]++
                    if ($enV) { $s.vKg += $r.kg; $s.vUsd += $r.fob; $s.vN++ }
                    if ($r.fecha -gt $s.ultimo) { $s.ultimo = $r.fecha }
                }
            }
            $pack = {
                # $s = acumulador del importador (o del mercado); $tot = acumulador del mercado del mismo ano (para la cuota)
                # Campos sin sufijo = todo lo que hay del ano; sufijo V = solo la ventana comparable.
                param($s, $tot)
                if ($null -eq $s) { $s = @{ tKg=0.0; tUsd=0.0; tN=0; vKg=0.0; vUsd=0.0; vN=0; mKg=(New-Object double[] 13); mN=(New-Object int[] 13); ultimo='' } }
                $o = [ordered]@{
                    t = [math]::Round($s.tKg/1000, 1); usd = [math]::Round($s.tUsd, 0); ops = $s.tN
                    usdKg = $null; kgOp = $null; cuota = $null
                    tV = [math]::Round($s.vKg/1000, 1); usdV = [math]::Round($s.vUsd, 0); opsV = $s.vN
                    usdKgV = $null; kgOpV = $null; cuotaV = $null
                    mensualT   = @(1..12 | ForEach-Object { [math]::Round($s.mKg[$_]/1000, 1) })
                    mensualOps = @(1..12 | ForEach-Object { $s.mN[$_] })
                }
                if ($s.tKg -gt 0) { $o.usdKg  = [math]::Round($s.tUsd/$s.tKg, 3) }
                if ($s.tN  -gt 0) { $o.kgOp   = [math]::Round($s.tKg/$s.tN, 0) }
                if ($s.vKg -gt 0) { $o.usdKgV = [math]::Round($s.vUsd/$s.vKg, 3) }
                if ($s.vN  -gt 0) { $o.kgOpV  = [math]::Round($s.vKg/$s.vN, 0) }
                if ($null -ne $tot) {
                    if ($tot.tKg -gt 0) { $o.cuota  = [math]::Round($s.tKg/$tot.tKg*100, 2) }
                    if ($tot.vKg -gt 0) { $o.cuotaV = [math]::Round($s.vKg/$tot.vKg*100, 2) }
                }
                return $o
            }
            $porAnio = [ordered]@{}
            foreach ($a in $anios) {
                $tot = $acc["*|$a"]
                $porAnio["$a"] = [ordered]@{
                    ultimoDato   = $tot.ultimo
                    completo     = (($a -lt $AnioP) -and ($tot.ultimo.Substring(5,2) -eq '12'))
                    cubreVentana = ($tot.ultimo.Substring(5) -ge $corteD.ToString('MM-dd'))
                    mercado      = (& $pack $tot $tot)
                }
            }
            $imps = @()
            foreach ($i in @($rows | ForEach-Object { $_.importador } | Sort-Object -Unique)) {
                $pa = [ordered]@{}
                foreach ($a in $anios) { $pa["$a"] = (& $pack $acc["$i|$a"] $acc["*|$a"]) }
                $imps += [PSCustomObject]@{ nombre = $i; porAnio = $pa }
            }
            # Ranking: toneladas de la ventana del ano en curso; desempate por el ano anterior
            $aPrev = $AnioP
            if ($anios.Count -ge 2) { $aPrev = $anios[$anios.Count-2] }
            $imps = @($imps | Sort-Object -Property @{ Expression = { -($_.porAnio["$AnioP"].tV) } }, @{ Expression = { -($_.porAnio["$aPrev"].tV) } })
            $almar = ($imps | Where-Object { $_.nombre -match 'ALMAR' } | Select-Object -First 1)
            $almarNombre = $null
            if ($almar) { $almarNombre = $almar.nombre }
            return [ordered]@{
                origen       = $Origen
                registros    = $rows.Count
                ventana      = [ordered]@{ mesHasta = $cM; diaHasta = $cD; mesCompleto = $mesCompleto }
                anios        = @($anios)
                almar        = $almarNombre
                porAnio      = $porAnio
                importadores = @($imps)
            }
        }

        # ------------------------------------------------------------------
        # 5c-BR) Brasil solo, ano contra ano, para index_brasil.html  [08/09/2026]
        #
        # Las secciones "Historico Almar BR", "Posicion en el mercado UY" y
        # "Competidores BR" de index_brasil.html estaban escritas a mano con
        # datos ene-11may/2026 y quedaron falsas. Ahora salen de aca, via
        # Build-MercadoOrigen. Sidecar fuentes\mercado_br.json, marcadores
        # propios /*__MERCADO_BR_JSON__*/ ... /*__END_MERCADO_BR__*/.
        # ------------------------------------------------------------------
        try {
            $brHtml    = Join-Path $base "index_brasil.html"
            $ORIGEN_BR = 'Brasil'
            $moBR = Build-MercadoOrigen -Filas $todo -Origen $ORIGEN_BR -Corte $corte -AnioP $anioP
            if ($null -eq $moBR) { throw "no hay filas de origen $ORIGEN_BR en los extractos" }
            $mercadoBR = [ordered]@{
                generado     = (Get-Date).ToString('yyyy-MM-dd HH:mm')
                fuente       = 'Penta Transaction · NCM 0803.90 · importaciones Uruguay · origen Brasil'
                origen       = $ORIGEN_BR
                archivos     = $archivos
                registros    = $moBR.registros
                anio         = $anioP
                corte        = $corte
                ventana      = $moBR.ventana
                anios        = $moBR.anios
                almar        = $moBR.almar
                porAnio      = $moBR.porAnio
                importadores = $moBR.importadores
            }
            $brJson = $mercadoBR | ConvertTo-Json -Depth 8 -Compress
            Set-Content -Path (Join-Path $fuentes "mercado_br.json") -Value $brJson -Encoding UTF8
            $almarTxt = 'sin Almar'
            if ($moBR.almar) {
                $almarBR = ($moBR.importadores | Where-Object { $_.nombre -eq $moBR.almar } | Select-Object -First 1)
                if ($almarBR) { $almarTxt = "Almar $($almarBR.porAnio["$anioP"].cuotaV)% de cuota $anioP" }
            }
            Write-Host "    sidecar: fuentes\mercado_br.json (Brasil: $($moBR.registros) reg, anios $($moBR.anios -join '/'), $($moBR.importadores.Count) importadores, $almarTxt)" -ForegroundColor Green
            if (Test-Path $brHtml) {
                $bTxt = Get-Content $brHtml -Raw -Encoding UTF8
                $patB = '/\*__MERCADO_BR_JSON__\*/.*?/\*__END_MERCADO_BR__\*/'
                $nB = ([regex]::Matches($bTxt, $patB, 'Singleline')).Count
                if ($nB -ne 1) {
                    Write-Host "    (skip) index_brasil.html: esperaba 1 par de marcadores MERCADO_BR, hay $nB" -ForegroundColor Red
                } else {
                    $repB = '/*__MERCADO_BR_JSON__*/' + $brJson + '/*__END_MERCADO_BR__*/'
                    Set-Content -Path $brHtml -Value ([regex]::Replace($bTxt, $patB, { param($m) $repB }, 'Singleline')) -Encoding UTF8 -NoNewline
                    Write-Host "    OK index_brasil.html (bloque mercado BR)" -ForegroundColor Green
                }
            } else {
                Write-Host "    (aviso) falta index_brasil.html — el sidecar quedo generado igual" -ForegroundColor DarkYellow
            }
        } catch {
            Add-Falla -Paso 'Mercado BR (Penta, index_brasil)' -Detalle $_.Exception.Message
        }

        # ------------------------------------------------------------------
        # 5c-PYBO) Paraguay y Bolivia (y el resto de los origenes para los
        # indicadores comparados), para index_paraguay_bolivia.html  [08/09/2026]
        #
        # La pagina tenia "Mercado UY multi-origen", "Indicadores estrategicos"
        # (scorecard, performance vs mercado, HHI) y el resumen escritos a mano
        # con datos ene-11may/2026: Paraguay figuraba "contraido a 1/4" cuando
        # se multiplico por 7 desde mayo, y el resumen traia los KPIs del plan
        # de Brasil. Ahora todo sale de aca: la misma agregacion por origen que
        # usa Brasil, para TODOS los origenes del pool (Paraguay y Bolivia son
        # los principales de la pagina; Brasil y Ecuador van al scorecard, la
        # performance vs mercado y el HHI comparado). Sidecar
        # fuentes\mercado_pybo.json, marcadores propios
        # /*__MERCADO_PYBO_JSON__*/ ... /*__END_MERCADO_PYBO__*/.
        # ------------------------------------------------------------------
        try {
            $pyboHtml    = Join-Path $base "index_paraguay_bolivia.html"
            $PRINCIPALES = @('Paraguay', 'Bolivia')
            $todosOrig   = @($todo | ForEach-Object { $_.origen } | Sort-Object -Unique)
            $ordenOrig   = @($PRINCIPALES | Where-Object { $todosOrig -contains $_ }) + @($todosOrig | Where-Object { $PRINCIPALES -notcontains $_ })
            $origenesMO  = [ordered]@{}
            $aniosU      = @()
            foreach ($o in $ordenOrig) {
                $moX = Build-MercadoOrigen -Filas $todo -Origen $o -Corte $corte -AnioP $anioP
                if ($null -eq $moX) { continue }
                $origenesMO[$o] = [ordered]@{
                    registros    = $moX.registros
                    anios        = $moX.anios
                    almar        = $moX.almar
                    porAnio      = $moX.porAnio
                    importadores = $moX.importadores
                }
                $aniosU += $moX.anios
            }
            $hayPrincipal = @($PRINCIPALES | Where-Object { $origenesMO.Contains($_) })
            if ($hayPrincipal.Count -eq 0) { throw "no hay filas de origen $($PRINCIPALES -join ' ni ') en los extractos" }
            $corteD2 = [DateTime]::ParseExact($corte, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
            $almarPYBO = $null
            foreach ($o in $ordenOrig) { if ($origenesMO.Contains($o) -and $origenesMO[$o].almar) { $almarPYBO = $origenesMO[$o].almar; break } }
            $mercadoPYBO = [ordered]@{
                generado    = (Get-Date).ToString('yyyy-MM-dd HH:mm')
                fuente      = 'Penta Transaction · NCM 0803.90 · importaciones Uruguay · por origen'
                archivos    = $archivos
                registros   = $todo.Count
                anio        = $anioP
                corte       = $corte
                ventana     = [ordered]@{ mesHasta = $corteD2.Month; diaHasta = $corteD2.Day; mesCompleto = ($corteD2.Day -eq [DateTime]::DaysInMonth($corteD2.Year, $corteD2.Month)) }
                anios       = @($aniosU | Sort-Object -Unique)
                almar       = $almarPYBO
                principales = @($hayPrincipal)
                origenes    = $origenesMO
            }
            $pyboJson = $mercadoPYBO | ConvertTo-Json -Depth 10 -Compress
            Set-Content -Path (Join-Path $fuentes "mercado_pybo.json") -Value $pyboJson -Encoding UTF8
            $pyboResumen = @()
            foreach ($o in $hayPrincipal) {
                $moX = $origenesMO[$o]; $txtX = "$o $($moX.registros) reg"
                if ($moX.almar) {
                    $impX = ($moX.importadores | Where-Object { $_.nombre -eq $moX.almar } | Select-Object -First 1)
                    if ($impX) { $txtX += ", Almar $($impX.porAnio["$anioP"].cuotaV)% de cuota $anioP" }
                }
                $pyboResumen += $txtX
            }
            Write-Host "    sidecar: fuentes\mercado_pybo.json (origenes $($origenesMO.Keys -join '/'); $($pyboResumen -join ' · '))" -ForegroundColor Green
            if (Test-Path $pyboHtml) {
                $pTxt2 = Get-Content $pyboHtml -Raw -Encoding UTF8
                $patPB = '/\*__MERCADO_PYBO_JSON__\*/.*?/\*__END_MERCADO_PYBO__\*/'
                $nPB = ([regex]::Matches($pTxt2, $patPB, 'Singleline')).Count
                if ($nPB -ne 1) {
                    Write-Host "    (skip) index_paraguay_bolivia.html: esperaba 1 par de marcadores MERCADO_PYBO, hay $nPB" -ForegroundColor Red
                } else {
                    $repPB = '/*__MERCADO_PYBO_JSON__*/' + $pyboJson + '/*__END_MERCADO_PYBO__*/'
                    Set-Content -Path $pyboHtml -Value ([regex]::Replace($pTxt2, $patPB, { param($m) $repPB }, 'Singleline')) -Encoding UTF8 -NoNewline
                    Write-Host "    OK index_paraguay_bolivia.html (resumen + mercado PY/BO + indicadores)" -ForegroundColor Green
                }
            } else {
                Write-Host "    (aviso) falta index_paraguay_bolivia.html — el sidecar quedo generado igual" -ForegroundColor DarkYellow
            }
        } catch {
            Add-Falla -Paso 'Mercado PY/BO (Penta, index_paraguay_bolivia)' -Detalle $_.Exception.Message
        }

        # ------------------------------------------------------------------
        # 5c-UY) Ano contra ano, misma ventana, TODOS los origenes, para
        # index_mercado.html  [08/09/2026]
        #
        # index_mercado.html comparaba solo ene-abr contra may-ago del ano en
        # curso (mas el interanual de esos 4 meses via uy_import_agg.json). Los
        # extractos de archivo\importaciones_uy\ traen 2024 y 2025 enteros con
        # importador, asi que la pagina recibe ademas la misma agregacion que
        # usan Brasil y PY/BO (Build-MercadoOrigen): por origen y para el total
        # del mercado, cada ano en la MISMA VENTANA (1/1 al dia de corte).
        # Va como clave `anual` dentro de mercado_uy.json (un solo sidecar, un
        # solo par de marcadores) y se vuelve a inyectar la pagina. Si algo
        # falla, la pagina queda con lo que ya tenia (sin bloque anual).
        # ------------------------------------------------------------------
        try {
            $todoStar = @($todo | ForEach-Object { $cs = $_.PSObject.Copy(); $cs.origen = '*'; $cs })
            $moTot = Build-MercadoOrigen -Filas $todoStar -Origen '*' -Corte $corte -AnioP $anioP
            if ($null -eq $moTot) { throw "sin filas para el total del mercado" }
            # Origenes del ano en curso (orden por volumen) + los que solo aparecen en anos previos
            $origAnualLista = @($ORIG) + @($todo | ForEach-Object { $_.origen } | Sort-Object -Unique | Where-Object { $ORIG -notcontains $_ })
            $origAnual = [ordered]@{}
            foreach ($oa in $origAnualLista) {
                $moO = Build-MercadoOrigen -Filas $todo -Origen $oa -Corte $corte -AnioP $anioP
                if ($null -eq $moO) { continue }
                $origAnual[$oa] = [ordered]@{
                    registros    = $moO.registros
                    anios        = $moO.anios
                    almar        = $moO.almar
                    porAnio      = $moO.porAnio
                    importadores = $moO.importadores
                }
            }
            $mercado['anual'] = [ordered]@{
                ventana   = $moTot.ventana
                anios     = $moTot.anios
                almar     = $moTot.almar
                registros = $moTot.registros
                total     = [ordered]@{ porAnio = $moTot.porAnio; importadores = $moTot.importadores }
                origenes  = $origAnual
            }
            $mercadoJson = $mercado | ConvertTo-Json -Depth 12 -Compress
            Set-Content -Path (Join-Path $fuentes "mercado_uy.json") -Value $mercadoJson -Encoding UTF8
            $almarTxtU = 'sin Almar'
            if ($moTot.almar) {
                $almarU = ($moTot.importadores | Where-Object { $_.nombre -eq $moTot.almar } | Select-Object -First 1)
                if ($almarU) { $almarTxtU = "Almar $($almarU.porAnio["$anioP"].cuotaV)% del mercado $anioP" }
            }
            Write-Host "    sidecar: fuentes\mercado_uy.json + anual (anios $($moTot.anios -join '/'); origenes $($origAnual.Keys -join '/'); $almarTxtU)" -ForegroundColor Green
            if (Test-Path $mercadoHtml) {
                $mTxtU = Get-Content $mercadoHtml -Raw -Encoding UTF8
                $patMU = '/\*__MERCADO_JSON__\*/.*?/\*__END_MERCADO__\*/'
                $nMU = ([regex]::Matches($mTxtU, $patMU, 'Singleline')).Count
                if ($nMU -ne 1) {
                    Write-Host "    (skip) index_mercado.html: esperaba 1 par de marcadores, hay $nMU" -ForegroundColor Red
                } else {
                    $repMU = '/*__MERCADO_JSON__*/' + $mercadoJson + '/*__END_MERCADO__*/'
                    Set-Content -Path $mercadoHtml -Value ([regex]::Replace($mTxtU, $patMU, { param($m) $repMU }, 'Singleline')) -Encoding UTF8 -NoNewline
                    Write-Host "    OK index_mercado.html (bloque anual)" -ForegroundColor Green
                }
            }
        } catch {
            Add-Falla -Paso 'Mercado UY anual (Penta, index_mercado)' -Detalle $_.Exception.Message
        }
    }
}

# ==========================================================================
# 5b) Comparativo anual (index_comparativo_anual.html)   [agregado 03/09/2026]
#
# Este HTML tenia los datos incrustados a mano y NINGUN paso del script lo
# actualizaba: mientras los otros tres se refrescaban cada viernes, este se
# quedaba viejo en silencio. Ademas venia corrupto — la inyeccion anterior uso
# un regex no-greedy que cruzo desde el marcador del tag de datos hasta el
# __END__ del segundo .replace() del JS, metiendo el payload dentro del propio
# codigo y rompiendo el JSON.parse. Por eso ahora:
#   - marcadores propios __COMPARATIVO_JSON__ / __END_COMPARATIVO__
#   - en el JS los marcadores estan escritos como regex escapados, asi que el
#     texto literal no aparece en el codigo y no se puede volver a matchear
#   - guardia de "exactamente 1 par" antes de tocar el archivo
# ==========================================================================
Write-Host "[5b] Generando comparativo anual..." -ForegroundColor Cyan

function Get-PromMesComp { param($serie, $anio, $mes)
    $v = @($serie | Where-Object { $_.anio -eq $anio -and $_.mes -eq $mes } | ForEach-Object { $_.precio })
    if ($v.Count -eq 0) { return $null }
    return [math]::Round((($v | Measure-Object -Average).Average), 2)
}

$compHtml = Join-Path $base "index_comparativo_anual.html"
if (-not (Test-Path $compHtml)) {
    Write-Host "    (skip) no existe index_comparativo_anual.html" -ForegroundColor DarkYellow
} else {
    # Serie deduplicada por fecha: la cruda trae fechas repetidas (2024-01-05,
    # 2026-06-26) y contarlas dos veces inflaba los conteos del invierno.
    $compSerie = @()
    foreach ($g in ($nanica | Group-Object fecha | Sort-Object Name)) {
        $d = [DateTime]::Parse($g.Name)
        $compSerie += [PSCustomObject]@{
            fecha  = $g.Name
            anio   = $d.Year
            mes    = $d.Month
            doy    = $d.DayOfYear
            precio = [math]::Round((($g.Group | Measure-Object precio -Average).Average), 3)
        }
    }
    $aniosComp = @($compSerie | Select-Object -ExpandProperty anio -Unique | Sort-Object)

    $porAnio = [ordered]@{}
    foreach ($a in $aniosComp) {
        $porAnio["$a"] = @($compSerie | Where-Object { $_.anio -eq $a } |
            ForEach-Object { [PSCustomObject]@{ doy=$_.doy; fecha=$_.fecha; precio=$_.precio } })
    }

    $mensual = @()
    foreach ($m in 1..12) {
        $row = [ordered]@{ mes = $m }
        foreach ($a in $aniosComp) { $row["$a"] = (Get-PromMesComp $compSerie $a $m) }
        $mensual += [PSCustomObject]$row
    }

    # Mes de referencia = el de la ultima semana Cepea; el "salto" es del mes anterior a ese mes y la
    # vista semana a semana es de ese mes. Antes estaba fijo julio -> agosto y la pagina quedaba
    # clavada en agosto todo el ano. [18/09/2026]
    $mesAct = ([DateTime]::Parse([string]$data.ultima_semana)).Month
    $mesPrev = if ($mesAct -eq 1) { 12 } else { $mesAct - 1 }
    $MESES_LARGO = @('','enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre')
    $salto = @()
    foreach ($a in $aniosComp) {
        $prevAnio = if ($mesAct -eq 1) { $a - 1 } else { $a }; $pv = Get-PromMesComp $compSerie $prevAnio $mesPrev
        $ac = Get-PromMesComp $compSerie $a $mesAct
        if ($null -eq $pv -or $null -eq $ac -or $pv -le 0) { continue }
        $salto += [PSCustomObject]@{ anio=$a; prev=$pv; act=$ac; pct=[math]::Round((($ac/$pv)-1)*100,1) }
    }

    $mesSem = [ordered]@{}
    foreach ($a in $aniosComp) {
        $v = @($compSerie | Where-Object { $_.anio -eq $a -and $_.mes -eq $mesAct } | Sort-Object fecha | ForEach-Object { $_.precio })
        if ($v.Count) { $mesSem["$a"] = $v }
    }

    $eneHasta = @(); $anual = @()
    foreach ($a in $aniosComp) {
        $v = @($compSerie | Where-Object { $_.anio -eq $a -and $_.mes -le $mesAct } | ForEach-Object { $_.precio })
        if ($v.Count) {
            $st = $v | Measure-Object -Average -Minimum -Maximum
            $eneHasta += [PSCustomObject]@{ anio=$a; prom=[math]::Round($st.Average,2); min=$st.Minimum; max=$st.Maximum; n=$v.Count }
        }
        # 'anual' solo para anios completos (los que llegaron a diciembre)
        $tieneDic = @($compSerie | Where-Object { $_.anio -eq $a -and $_.mes -eq 12 }).Count -gt 0
        $vf = @($compSerie | Where-Object { $_.anio -eq $a } | ForEach-Object { $_.precio })
        if ($tieneDic -and $vf.Count) {
            $sf = $vf | Measure-Object -Average -Minimum -Maximum
            $amp = if ($sf.Minimum -gt 0) { [math]::Round($sf.Maximum/$sf.Minimum,2) } else { 0 }
            $anual += [PSCustomObject]@{ anio=$a; prom=[math]::Round($sf.Average,2); min=$sf.Minimum; max=$sf.Maximum; amp=$amp }
        }
    }

    # Invierno = semanas (viernes ancla) cuyo viernes cae en jun-ago, 13 por anio,
    # calculadas sobre la serie DIARIA del cache historico y no sobre serie_semanal:
    # esa viene redondeada a 1 decimal y dos semanas de 2025 (11,99 y 11,96) quedaban
    # en 12,0 y no contaban como frias, lo que empataba 2025 con 2026 (20/09/2026).
    # 'frias'   = semanas con tmin promedio < 12 SIN redondear.
    # 'min_abs' = tmin diaria mas baja del invierno (con fecha) y 'dias5' = dias con
    #             tmin < 5: el "frio fuerte" que recuerda un productor es una helada
    #             de dos noches, y el promedio semanal no la ve.
    # Dos zonas: Luiz Alves (norte de SC, la del precio Cepea) y Caaguazu (PY). Con
    # invierno suave en PY hay sobreoferta, los compradores AR/UY se van para alla y
    # el norte de SC se queda sin demanda en agosto: por eso el precio no salta.
    # --- Get-InviernoStats ---
    function Get-InviernoStats {
        param($daily, $anios)
        $filas = @()
        foreach ($a in $anios) {
            $dias = @($daily | Where-Object {
                $dd = [DateTime]::Parse($_.fecha)
                $dd.Year -eq $a -and $dd.Month -ge 6 -and $dd.Month -le 8
            })
            if ($dias.Count -eq 0) { continue }
            $wk = @{}
            foreach ($r in $dias) {
                $dd = [DateTime]::Parse($r.fecha)
                $k = $dd.AddDays((5 - [int]$dd.DayOfWeek + 7) % 7).ToString('yyyy-MM-dd')
                if (-not $wk.ContainsKey($k)) { $wk[$k] = @() }
                $wk[$k] += [double]$r.tmin
            }
            $semanas = @($wk.Keys | Where-Object { $mk = [DateTime]::Parse($_).Month; $mk -ge 6 -and $mk -le 8 })
            $frias = @($semanas | Where-Object { (($wk[$_] | Measure-Object -Average).Average) -lt 12 }).Count
            $minDia = $dias | Sort-Object { [double]$_.tmin } | Select-Object -First 1
            $filas += [PSCustomObject]@{
                anio      = $a
                tmin      = [math]::Round((($dias | Measure-Object tmin -Average).Average), 1)
                tmax      = [math]::Round((($dias | Measure-Object tmax -Average).Average), 1)
                frias     = $frias
                n         = $semanas.Count
                min_abs   = [math]::Round([double]$minDia.tmin, 1)
                min_fecha = [string]$minDia.fecha
                dias5     = @($dias | Where-Object { [double]$_.tmin -lt 5 }).Count
                dias10    = @($dias | Where-Object { [double]$_.tmin -lt 10 }).Count
            }
        }
        # sin la coma: con ',$filas' y @() en el caller el array quedaba anidado ([[...]])
        return $filas
    }
    # --- fin Get-InviernoStats ---

    $zonasInv = @(
        @{ id='br_luizalves';   ciudad='Luiz Alves'; pais='Brasil';   bandera='BR'; rol='norte de Santa Catarina, la zona del precio Cepea' },
        @{ id='py_paraguay_ms'; ciudad='Caaguazú';   pais='Paraguay'; bandera='PY'; rol='zona productora paraguaya' }
    )
    $invierno = @()
    foreach ($z in $zonasInv) {
        $regZ = $regionesClima | Where-Object { $_.id -eq $z.id } | Select-Object -First 1
        if (-not $regZ) { continue }
        $dailyZ = @()
        if ($dailyPorRegion.ContainsKey($z.id)) {
            $dailyZ = $dailyPorRegion[$z.id]
        } else {
            # Solo las zonas BR se bajan en 3.6 (la correlacion es contra Cepea);
            # PY se baja aca, con el mismo helper y el mismo cache.
            Write-Host "    archive invierno $($regZ.ciudad)... " -NoNewline
            $dailyZ = Get-WeatherHistory -regId $z.id -lat $regZ.lat -lon $regZ.lon -start $startDate -end $endDate
            Write-Host "$(@($dailyZ).Count) dias)" -ForegroundColor Green
        }
        if (-not $dailyZ -or @($dailyZ).Count -eq 0) { continue }
        $filasZ = @(Get-InviernoStats $dailyZ $aniosComp)
        if ($filasZ.Count -eq 0) { continue }
        $invierno += [PSCustomObject]@{ id=$z.id; ciudad=$z.ciudad; pais=$z.pais; bandera=$z.bandera; rol=$z.rol; filas=$filasZ }
    }
    $ciudadClima = if ($invierno.Count -gt 0) { [string]$invierno[0].ciudad } else { 'Luiz Alves' }
    # r² de la regresion clima-precio (lag 4) para la aclaracion del comparativo
    $climaR2 = $null
    $regClima = $correlData | Where-Object { $_.id -eq 'br_luizalves' } | Select-Object -First 1
    if ($regClima -and $regClima.regresion_lag4) { $climaR2 = [double]$regClima.regresion_lag4.r2 }

    $comparativo = [ordered]@{
        generado      = (Get-Date).ToString('yyyy-MM-dd HH:mm')
        fuente        = $data.fuente
        producto      = $data.producto
        region        = $data.region
        ultima_semana = $data.ultima_semana
        ultimo_precio = $data.ultimo_precio
        porAnio       = $porAnio
        mensual       = $mensual
        salto         = $salto
        mes_actual    = $mesAct
        mes_actual_nombre = $MESES_LARGO[$mesAct]
        mes_prev      = $mesPrev
        mes_prev_nombre = $MESES_LARGO[$mesPrev]
        mesSem        = $mesSem
        eneHasta      = $eneHasta
        anual         = $anual
        invierno      = $invierno
        ciudad_clima  = $ciudadClima
        clima_r2      = $climaR2
    }
    $compJson = $comparativo | ConvertTo-Json -Depth 10 -Compress

    $compTxt = Get-Content $compHtml -Raw -Encoding UTF8
    $patComp = '/\*__COMPARATIVO_JSON__\*/.*?/\*__END_COMPARATIVO__\*/'
    $nComp = ([regex]::Matches($compTxt, $patComp, 'Singleline')).Count
    if ($nComp -ne 1) {
        Write-Host "    (skip) esperaba 1 par de marcadores, hay $nComp - NO se inyecta" -ForegroundColor Red
    } else {
        $repComp = '/*__COMPARATIVO_JSON__*/' + $compJson + '/*__END_COMPARATIVO__*/'
        $compNuevo = [regex]::Replace($compTxt, $patComp, { param($m) $repComp }, 'Singleline')
        Set-Content -Path $compHtml -Value $compNuevo -Encoding UTF8 -NoNewline
        Write-Host "    OK index_comparativo_anual.html ($($aniosComp.Count) anios, $($compSerie.Count) semanas)" -ForegroundColor Green
    }
}

# ==========================================================================
# 5d) Proyeccion hasta fin de anio (index_proyeccion.html)  [04/09/2026, reescrito 08/09/2026]
#
# Precio: mismo modelo de anclaje del forecast (baseline estacional del mes x
#   factor 1+(desvio-1)*phi^k), pero proyectado VIERNES a VIERNES hasta el 31/12
#   y promediado por mes. Los meses cerrados salen como 'real' (promedio de sus
#   semanas Cepea), el mes en curso como 'parcial' (semanas reales + proyectadas)
#   y el resto 'proyectado'. Se recalcula en CADA corrida: cuando Cepea publica,
#   el desvio se re-estima y la proyeccion se corrige sola.
#   ⚠️ El ancla decae: a >8 semanas el factor tiende a 1 y la proyeccion es
#   basicamente el promedio estacional. La pagina lo declara.
# Volumen: nivel de la ventana v2 (may-ago) de cada origen (mercado_uy.json) x el
#   factor estacional MES A MES de los anios previos (t del mes / promedio may-ago
#   del mismo anio), con la serie Penta fusionada 2024-2026 de mercado_pybo.json
#   (5c-PYBO). Rango = min/max de esos factores, no un intervalo estadistico.
#   Antes usaba uy_import_agg.json (agregado del 02/09 con 500 registros
#   'derivados' y 2026 cortado en abril): ya no.
# Almar: dos escenarios por origen. (a) mantiene la cuota que tiene hoy en cada
#   origen (Penta, ventana v2); (b) repite su PROPIA estacionalidad (sus t mes a
#   mes de anios previos como importador en Penta). Mas: el mes en curso ya
#   comprometido segun el Plan de Cargas (cargado + programado, sidecar del 5h),
#   y el spread real que Almar paga vs el equivalente Cepea (cargas 2026 vs serie
#   Cepea, ponderado por camion), que se aplica al costo proyectado.
# ==========================================================================
Write-Host "[5d] Proyeccion hasta fin de anio..." -ForegroundColor Cyan

$proyHtml = Join-Path $base "index_proyeccion.html"
$merPath  = Join-Path $fuentes "mercado_uy.json"
$pyboPath = Join-Path $fuentes "mercado_pybo.json"
$planPath = Join-Path $fuentes "plan_cargas.json"
$calPath  = Join-Path $fuentes "calidad.json"

if (-not (Test-Path $merPath) -or -not (Test-Path $pyboPath)) {
    Write-Host "    (skip) faltan mercado_uy.json o mercado_pybo.json (los genera el 5c)" -ForegroundColor DarkYellow
} else {
  try {
    $merJ  = Get-Content $merPath  -Raw -Encoding UTF8 | ConvertFrom-Json
    $pyboJ = Get-Content $pyboPath -Raw -Encoding UTF8 | ConvertFrom-Json
    $planJ = $null; if (Test-Path $planPath) { try { $planJ = Get-Content $planPath -Raw -Encoding UTF8 | ConvertFrom-Json } catch { $planJ = $null } }
    $calJ  = $null; if (Test-Path $calPath)  { try { $calJ  = Get-Content $calPath  -Raw -Encoding UTF8 | ConvertFrom-Json } catch { $calJ  = $null } }

    $TC_USD    = 5.20
    $KG_CAJA   = $(if ($KG_CAJA_NETO)   { [double]$KG_CAJA_NETO }   else { 22.0 })
    $SERV_CAJA = $(if ($SERVICIOS_CAJA) { [double]$SERVICIOS_CAJA } else { 18.0 })
    $pjInv = [System.Globalization.CultureInfo]::InvariantCulture
    function PJ-Fecha { param([string]$s) return [DateTime]::ParseExact($s.Substring(0,10), 'yyyy-MM-dd', $pjInv) }
    function PJ-Prom  { param($arr) $a2 = @($arr | Where-Object { $null -ne $_ }); if ($a2.Count -eq 0) { return $null }; return ($a2 | Measure-Object -Average).Average }

    $ultFecha = PJ-Fecha ([string]$data.ultima_semana)
    $anioP2   = $ultFecha.Year
    $hoyP     = Get-Date
    $mesCur   = $(if ($hoyP.Year -eq $anioP2) { $hoyP.Month } elseif ($hoyP.Year -gt $anioP2) { 12 } else { 1 })

    # ---------- Cepea: semanas por anio|mes (dedup por fecha: la serie repite 2024-01-05 y 2026-06-26) ----------
    $pjSem = @{}; $pjVistas = @{}; $pjCepeaFecha = @{}
    foreach ($w in @($nanica)) {
        $fk = [string]$w.fecha
        $pjCepeaFecha[$fk] = [double]$w.precio
        if ($pjVistas.ContainsKey($fk)) { continue }
        $pjVistas[$fk] = $true
        $key = "$([int]$w.anio)|$([int]$w.mes)"
        if (-not $pjSem.ContainsKey($key)) { $pjSem[$key] = New-Object System.Collections.Generic.List[double] }
        $pjSem[$key].Add([double]$w.precio)
    }
    $pjAniosHist = @($nanica | ForEach-Object { [int]$_.anio } | Sort-Object -Unique | Where-Object { $_ -lt $anioP2 })

    # ---------- Almar: precio real por mes (cargas 2026) y spread vs equivalente Cepea ----------
    $pjAlmarMes = @{}
    if ($data.almar -and $data.almar.meses) {
        foreach ($am in @($data.almar.meses)) {
            if ($am.orden -and [double]$am.cargas -gt 0) {
                $pjAlmarMes[[int]$am.orden] = @{ cargas=[double]$am.cargas; caja=[double]$am.precio_avg_caja; n=[int]$am.n_operaciones }
            }
        }
    }
    $spSumR = 0.0; $spSumBase = 0.0; $spSumCargas = 0.0; $spSemanas = 0
    if ($data.almar -and $data.almar.semanas) {
        foreach ($sa in @($data.almar.semanas)) {
            if (-not $sa.fecha -or -not ([double]$sa.cargas -gt 0) -or -not ([double]$sa.precio_avg_caja -gt 0)) { continue }
            $fSab = PJ-Fecha ([string]$sa.fecha)
            $cep = $null
            foreach ($dd in 0,-1,1,-2,2,-3,3) {   # la semana de cargas cierra sabado; Cepea es viernes
                $fk2 = $fSab.AddDays($dd).ToString('yyyy-MM-dd')
                if ($pjCepeaFecha.ContainsKey($fk2)) { $cep = $pjCepeaFecha[$fk2]; break }
            }
            if ($null -eq $cep) { continue }
            $eqCaja = $cep * $KG_CAJA + $SERV_CAJA
            $spSumR += ([double]$sa.precio_avg_caja - $eqCaja) * [double]$sa.cargas
            $spSumBase += $eqCaja * [double]$sa.cargas
            $spSumCargas += [double]$sa.cargas; $spSemanas++
        }
    }
    $spreadCaja = $(if ($spSumCargas -gt 0) { $spSumR / $spSumCargas } else { 0.0 })
    $spreadPct  = $(if ($spSumBase -gt 0)   { $spSumR / $spSumBase * 100 } else { 0.0 })

    # ---------- PRECIO: viernes a viernes hasta el 31/12, promediado por mes ----------
    $pjProySem = @{}
    $fv = $ultFecha.AddDays(7); $kk = 1
    while ($fv.Year -eq $anioP2) {
        $mmP = $fv.Month
        $blP = $(if ($promedioMes.Contains("$mmP")) { [double]$promedioMes["$mmP"] } else { 1.36 })
        $ffP = 1 + ($devActual - 1) * [Math]::Pow($phiDev, $kk)
        if (-not $pjProySem.ContainsKey($mmP)) { $pjProySem[$mmP] = New-Object System.Collections.Generic.List[object] }
        $pjProySem[$mmP].Add(@{ k=$kk; f=$ffP; val=$blP*$ffP })
        $fv = $fv.AddDays(7); $kk++
    }
    $precioProy = @()
    foreach ($m in 1..12) {
        $reales = @(); if ($pjSem.ContainsKey("$anioP2|$m")) { $reales = @($pjSem["$anioP2|$m"].ToArray()) }
        $bl = $(if ($promedioMes.Contains("$m")) { [double]$promedioMes["$m"] } else { 1.36 })
        $hist = [ordered]@{}
        foreach ($ah in $pjAniosHist) {
            if ($pjSem.ContainsKey("$ah|$m")) { $hist["$ah"] = [math]::Round((($pjSem["$ah|$m"] | Measure-Object -Average).Average), 2) }
        }
        # .ToArray(): en PS 5.1, @(List[object] de hashtables) tira "los tipos de argumentos no coinciden"
        $proyS = @(); if ($pjProySem.ContainsKey($m)) { $proyS = @($pjProySem[$m].ToArray()) }
        $almR = $null
        if ($pjAlmarMes.ContainsKey($m)) { $almR = [ordered]@{ cargas=$pjAlmarMes[$m].cargas; caja=[math]::Round($pjAlmarMes[$m].caja,2); n=$pjAlmarMes[$m].n } }
        $fac = $null; $kmed = 0
        if ($reales.Count -gt 0 -and $proyS.Count -eq 0) {
            $val = ($reales | Measure-Object -Average).Average; $estado = 'real'
        } elseif ($proyS.Count -gt 0) {
            $todos = @($reales) + @($proyS | ForEach-Object { $_.val })
            $val = ($todos | Measure-Object -Average).Average
            $estado = $(if ($reales.Count -gt 0) { 'parcial' } else { 'proyectado' })
            $fac = ($proyS | ForEach-Object { $_.f } | Measure-Object -Average).Average
            $kmed = [int][math]::Round((($proyS | ForEach-Object { $_.k } | Measure-Object -Average).Average), 0)
        } else {
            $val = $bl; $estado = 'proyectado'; $fac = 1.0
        }
        $caja = $val * $KG_CAJA + $SERV_CAJA
        $precioProy += [PSCustomObject]([ordered]@{
            mes=$m; estado=$estado; semReales=$reales.Count; semProy=$proyS.Count
            baseline=[math]::Round($bl,2); factor=$(if ($null -eq $fac) { $null } else { [math]::Round($fac,3) }); k=$kmed
            valor=[math]::Round($val,2); caja=[math]::Round($caja,0); usdCaja=[math]::Round($caja/$TC_USD,2)
            hist=$hist; almar=$almR
            almarProy=$(if ($estado -eq 'real') { $null } else { [ordered]@{ caja=[math]::Round($caja+$spreadCaja,0); usdCaja=[math]::Round(($caja+$spreadCaja)/$TC_USD,2) } })
        })
    }

    # ---------- VOLUMEN: mercado por origen, mes a mes, desde Penta fusionado (mercado_pybo.json) ----------
    $mesTope   = [int]$merJ.meses            # ultimo mes cerrado del anio en curso en Penta
    $corteV    = [int]$merJ.corteVentana
    $V2m = @(); if ($mesTope -gt $corteV) { $V2m = @(($corteV+1)..$mesTope) }
    $mesesProy = @(); if ($mesTope -lt 12) { $mesesProy = @(($mesTope+1)..12) }
    $ORIGP = @($merJ.origenes)
    $aniosPrev = @($pyboJ.anios | ForEach-Object { [int]$_ } | Where-Object { $_ -lt $anioP2 } | Sort-Object)
    $almarNombre = [string]$pyboJ.almar
    $almUY = $merJ.importadores | Where-Object { $_.nombre -match 'ALMAR' } | Select-Object -First 1

    function PJ-Mensual { param($o, $anio, [switch]$Almar)
        # 12 t mensuales del mercado (o de Almar como importador) para origen/anio, o $null
        if (-not $pyboJ.origenes) { return $null }
        $mo = $pyboJ.origenes.$o
        if ($null -eq $mo) { return $null }
        if ($Almar) {
            if (-not $almarNombre) { return $null }
            $imp = @($mo.importadores | Where-Object { $_.nombre -eq $almarNombre }) | Select-Object -First 1
            if ($null -eq $imp) { return $null }
            $pa = $imp.porAnio."$anio"
            if ($null -eq $pa -or $null -eq $pa.mensualT) { return $null }
            return @($pa.mensualT | ForEach-Object { [double]$_ })
        }
        $pa = $mo.porAnio."$anio"
        if ($null -eq $pa -or $null -eq $pa.mercado -or $null -eq $pa.mercado.mensualT) { return $null }
        return @($pa.mercado.mensualT | ForEach-Object { [double]$_ })
    }
    function PJ-Proyectar { param($o, [double]$actual, [switch]$Almar)
        # t/mes para cada mes de $mesesProy = $actual x factor estacional (t del mes / promedio V2 del mismo anio previo)
        $pjBases = @{}; $histP = [ordered]@{}
        foreach ($ah in $aniosPrev) {
            $arr = $(if ($Almar) { PJ-Mensual $o $ah -Almar } else { PJ-Mensual $o $ah })
            if ($null -eq $arr -or @($arr).Count -lt 12) { continue }
            if ($mesesProy.Count) { $histP["$ah"] = [math]::Round((PJ-Prom @($mesesProy | ForEach-Object { $arr[$_-1] })), 0) }
            $baseY = PJ-Prom @($V2m | ForEach-Object { $arr[$_-1] })
            if ($null -ne $baseY -and $baseY -gt 0) { $pjBases[$ah] = @{ arr=$arr; base=$baseY } }
        }
        $mesesR = @(); $sumC=0.0; $sumL=0.0; $sumH=0.0
        $aniosOk = @($pjBases.Keys | Sort-Object)
        if ($aniosOk.Count -gt 0 -and $actual -gt 0) {
            foreach ($m in $mesesProy) {
                $fsM = @($aniosOk | ForEach-Object { $pjBases[$_].arr[$m-1] / $pjBases[$_].base })
                $cM = $actual * (PJ-Prom $fsM)
                $lM = $actual * (($fsM | Measure-Object -Minimum).Minimum)
                $hM = $actual * (($fsM | Measure-Object -Maximum).Maximum)
                $mesesR += [ordered]@{ mes=$m; factores=@($fsM | ForEach-Object { [math]::Round($_,3) }); central=[math]::Round($cM,0); lo=[math]::Round($lM,0); hi=[math]::Round($hM,0) }
                $sumC += $cM; $sumL += $lM; $sumH += $hM
            }
            $modo = 'estacional'
            $nota = "nivel may-ago $anioP2 x factor estacional mes a mes de " + ($aniosOk -join '/')
        } else {
            # sin volumen may-ago en anios previos (origen nuevo en esa ventana): nivel de los mismos meses del anio pasado,
            # banda desde el nivel actual hasta +40 % de ese nivel
            $prev = $(if ($Almar) { PJ-Mensual $o ($anioP2-1) -Almar } else { PJ-Mensual $o ($anioP2-1) })
            foreach ($m in $mesesProy) {
                $cM = $(if ($prev -and @($prev).Count -ge 12) { [double]$prev[$m-1] } else { $actual })
                $lM = [math]::Min($cM*0.6, $actual); $hM = [math]::Max($cM*1.4, $actual)
                $mesesR += [ordered]@{ mes=$m; factores=@(); central=[math]::Round($cM,0); lo=[math]::Round($lM,0); hi=[math]::Round($hM,0) }
                $sumC += $cM; $sumL += $lM; $sumH += $hM
            }
            $modo = 'nivel_anio_pasado'
            $nota = "sin volumen may-ago en años previos: nivel de los mismos meses de $($anioP2-1), banda desde el nivel actual hasta +40 %"
        }
        $nmP = [math]::Max(1, $mesesProy.Count)
        return [ordered]@{ meses=$mesesR; central=[math]::Round($sumC/$nmP,0); lo=[math]::Round($sumL/$nmP,0); hi=[math]::Round($sumH/$nmP,0)
                           anios=@($aniosOk); hist=$histP; nota=$nota; modo=$modo }
    }

    $volOrig = @(); $totMesV = @{}; foreach ($m in $mesesProy) { $totMesV[$m] = @{ c=0.0; l=0.0; h=0.0 } }
    $totC=0.0; $totL=0.0; $totH=0.0; $totUsd=0.0; $totActual=0.0
    foreach ($o in $ORIGP) {
        $poV = $merJ.porOrigen | Where-Object { $_.origen -eq $o } | Select-Object -First 1
        $actual = $(if ($poV) { [double]$poV.v2 } else { 0.0 })
        $fob = $(if ($poV -and $poV.fobV2) { [double]$poV.fobV2 } else { 0.0 })
        $pjR = PJ-Proyectar $o $actual
        $realArr = PJ-Mensual $o $anioP2
        $realL = New-Object System.Collections.Generic.List[object]
        foreach ($m in 1..12) { if ($realArr -and $m -le $mesTope) { $realL.Add([math]::Round([double]$realArr[$m-1],0)) } else { $realL.Add($null) } }
        $shareO = 0.0
        if ($almUY -and $almUY.porOrigen -and $almUY.porOrigen.$o -and $actual -gt 0) { $shareO = [double](@($almUY.porOrigen.$o))[1] / $actual }
        foreach ($mm in $pjR.meses) { $totMesV[$mm.mes].c += $mm.central; $totMesV[$mm.mes].l += $mm.lo; $totMesV[$mm.mes].h += $mm.hi }
        $totC += $pjR.central; $totL += $pjR.lo; $totH += $pjR.hi; $totActual += $actual
        $usdMes = $pjR.central*1000*$fob; $totUsd += $usdMes
        $volOrig += [PSCustomObject]([ordered]@{ origen=$o; actual=[math]::Round($actual,0); fobKg=$fob; share=[math]::Round($shareO,4)
            real=@($realL.ToArray()); meses=$pjR.meses; central=$pjR.central; lo=$pjR.lo; hi=$pjR.hi; usdMes=[math]::Round($usdMes,0)
            anios=$pjR.anios; hist=$pjR.hist; nota=$pjR.nota; modo=$pjR.modo })
    }
    $volMeses = @(); foreach ($m in $mesesProy) { $volMeses += [ordered]@{ mes=$m; central=[math]::Round($totMesV[$m].c,0); lo=[math]::Round($totMesV[$m].l,0); hi=[math]::Round($totMesV[$m].h,0) } }
    $histTot = @()
    foreach ($ah in $aniosPrev) {
        $sumHT = 0.0; $okHT = $false
        foreach ($vo in $volOrig) { if ($vo.hist -and $vo.hist.Contains("$ah")) { $sumHT += [double]$vo.hist["$ah"]; $okHT = $true } }
        if ($okHT) { $histTot += [PSCustomObject]@{ anio=$ah; t=[math]::Round($sumHT,0) } }
    }
    $realTotL = New-Object System.Collections.Generic.List[object]
    foreach ($m in 1..12) { $sRT = 0.0; $anyRT = $false; foreach ($vo in $volOrig) { if ($null -ne $vo.real[$m-1]) { $sRT += $vo.real[$m-1]; $anyRT = $true } }; if ($anyRT) { $realTotL.Add([math]::Round($sRT,0)) } else { $realTotL.Add($null) } }

    # ---------- PLAN DE CARGAS: mes en curso ya comprometido por origen ----------
    # El mensual del 5h cuenta solo camiones DESCARGADOS (status Descargado); los en camino
    # (Cargado/Frontera/Puerto/...) y los programados (Solicitado) van aparte. Todo por fecha de carga.
    $comprom = @(); $cpcMap = @{}
    if ($planJ -and $planJ.porOrigen) {
        $mapOrig = @{ BR='Brasil'; PY='Paraguay'; BO='Bolivia'; EC='Ecuador' }
        foreach ($cod in @($planJ.porOrigen.PSObject.Properties.Name)) {
            $pox = $planJ.porOrigen.$cod
            $oN = $(if ($mapOrig.ContainsKey($cod)) { $mapOrig[$cod] } else { $cod })
            $paP = $pox.porAnio."$anioP2"
            $camMes = 0; $cajMes = 0.0; $cpc = 1000.0; $camReal = @()
            if ($paP) {
                if ($paP.mensualCamiones) { $camMes = [int]$paP.mensualCamiones[$mesCur-1]; $camReal = @($paP.mensualCamiones | ForEach-Object { [int]$_ }) }
                if ($paP.mensualCajas)    { $cajMes = [double]$paP.mensualCajas[$mesCur-1] }
                if ($paP.cajasPorCamion)  { $cpc = [double]$paP.cajasPorCamion }
            }
            $cpcMap[$oN] = $cpc
            $enC = @($pox.enCamino | Where-Object { $_.fecha -and (PJ-Fecha ([string]$_.fecha)).Year -eq $anioP2 -and (PJ-Fecha ([string]$_.fecha)).Month -eq $mesCur })
            $prog = @($pox.programados | Where-Object { $_.fecha -and (PJ-Fecha ([string]$_.fecha)).Year -eq $anioP2 -and (PJ-Fecha ([string]$_.fecha)).Month -eq $mesCur })
            $progCaj = 0.0; foreach ($pg in $prog) { $progCaj += [double]$pg.cajas }
            $enCCaj = 0.0;  foreach ($ec in $enC)  { $enCCaj  += [double]$ec.cajas }
            $comprom += [PSCustomObject]([ordered]@{ origen=$oN; codigo=$cod; mes=$mesCur
                descargados=$camMes; descargadosCajas=[math]::Round($cajMes,0)
                enCamino=$enC.Count; enCaminoCajas=[math]::Round($enCCaj,0)
                programados=$prog.Count; programadosCajas=[math]::Round($progCaj,0)
                total=($camMes + $enC.Count + $prog.Count); totalCajas=[math]::Round($cajMes+$enCCaj+$progCaj,0); totalT=[math]::Round(($cajMes+$enCCaj+$progCaj)*$KG_CAJA/1000,0)
                cajasPorCamion=[math]::Round($cpc,0); ultimaCarga=[string]$pox.ultima; camionesMes=$camReal })
        }
    }

    # ---------- ALMAR: cuota constante vs propia estacionalidad, por origen ----------
    $almOrig = @()
    $aCuota = @{ c=0.0; l=0.0; h=0.0 }; $aPropia = @{ c=0.0; l=0.0; h=0.0 }; $aActual = 0.0
    $aCuotaMes = @{}; $aPropiaMes = @{}
    foreach ($m in $mesesProy) { $aCuotaMes[$m] = @{ c=0.0; l=0.0; h=0.0 }; $aPropiaMes[$m] = @{ c=0.0; l=0.0; h=0.0 } }
    $propiaFallback = @()
    foreach ($vo in $volOrig) {
        $o = $vo.origen
        $actA = 0.0; if ($almUY -and $almUY.porOrigen -and $almUY.porOrigen.$o) { $actA = [double](@($almUY.porOrigen.$o))[1] }
        $aActual += $actA
        $cuotaM = @()
        foreach ($mm in $vo.meses) {
            $cc = $mm.central*$vo.share; $ll = $mm.lo*$vo.share; $hh = $mm.hi*$vo.share
            $cuotaM += [ordered]@{ mes=$mm.mes; central=[math]::Round($cc,0); lo=[math]::Round($ll,0); hi=[math]::Round($hh,0) }
            $aCuotaMes[$mm.mes].c += $cc; $aCuotaMes[$mm.mes].l += $ll; $aCuotaMes[$mm.mes].h += $hh
        }
        $cuota = [ordered]@{ central=[math]::Round($vo.central*$vo.share,0); lo=[math]::Round($vo.lo*$vo.share,0); hi=[math]::Round($vo.hi*$vo.share,0); meses=$cuotaM }
        $aCuota.c += $vo.central*$vo.share; $aCuota.l += $vo.lo*$vo.share; $aCuota.h += $vo.hi*$vo.share
        $propia = $null
        if ($actA -gt 0 -and $mesesProy.Count -gt 0) {
            $pp = PJ-Proyectar $o $actA -Almar
            if ($pp.modo -eq 'estacional') {
                $propia = [ordered]@{ central=$pp.central; lo=$pp.lo; hi=$pp.hi; meses=$pp.meses; anios=$pp.anios; hist=$pp.hist; nota=$pp.nota }
                foreach ($mm in $pp.meses) { $aPropiaMes[$mm.mes].c += $mm.central; $aPropiaMes[$mm.mes].l += $mm.lo; $aPropiaMes[$mm.mes].h += $mm.hi }
                $aPropia.c += $pp.central; $aPropia.l += $pp.lo; $aPropia.h += $pp.hi
            }
        }
        if ($null -eq $propia) {
            # sin historia propia en la ventana: el total 'propia' toma la cuota para este origen (declarado)
            $propiaFallback += $o
            foreach ($cm in $cuotaM) { $aPropiaMes[$cm.mes].c += $cm.central; $aPropiaMes[$cm.mes].l += $cm.lo; $aPropiaMes[$cm.mes].h += $cm.hi }
            $aPropia.c += $cuota.central; $aPropia.l += $cuota.lo; $aPropia.h += $cuota.hi
        }
        $realAArr = PJ-Mensual $o $anioP2 -Almar
        $realAL = New-Object System.Collections.Generic.List[object]
        foreach ($m in 1..12) { if ($realAArr -and $m -le $mesTope) { $realAL.Add([math]::Round([double]$realAArr[$m-1],0)) } else { $realAL.Add($null) } }
        $cpcO = $(if ($cpcMap.ContainsKey($o)) { [double]$cpcMap[$o] } else { $null })
        $camEq = $null
        if ($cpcO -and $cpcO -gt 0) {
            $camEq = [ordered]@{ cuota=[math]::Round($cuota.central*1000/$KG_CAJA/$cpcO,0)
                                 propia=$(if ($propia) { [math]::Round($propia.central*1000/$KG_CAJA/$cpcO,0) } else { $null })
                                 cajasPorCamion=[math]::Round($cpcO,0) }
        }
        $compO = $comprom | Where-Object { $_.origen -eq $o } | Select-Object -First 1
        $almOrig += [PSCustomObject]([ordered]@{ origen=$o; actual=[math]::Round($actA,0); share=$vo.share
            real=@($realAL.ToArray()); cuota=$cuota; propia=$propia; camionesEquiv=$camEq; comprometido=$compO })
    }
    $aCuotaMeses = @(); $aPropiaMeses = @()
    foreach ($m in $mesesProy) {
        $aCuotaMeses  += [ordered]@{ mes=$m; central=[math]::Round($aCuotaMes[$m].c,0);  lo=[math]::Round($aCuotaMes[$m].l,0);  hi=[math]::Round($aCuotaMes[$m].h,0) }
        $aPropiaMeses += [ordered]@{ mes=$m; central=[math]::Round($aPropiaMes[$m].c,0); lo=[math]::Round($aPropiaMes[$m].l,0); hi=[math]::Round($aPropiaMes[$m].h,0) }
    }
    $shareTot = $(if ($totActual -gt 0) { $aActual / $totActual } else { 0.0 })

    # ---------- COSTO BRASIL: cajas de cada escenario x (Cepea proyectado a caja + spread real de Almar) ----------
    $brAl = $almOrig | Where-Object { $_.origen -match 'Brasil' } | Select-Object -First 1
    $costo = @(); $cBrlLo = 0.0; $cBrlHi = 0.0
    if ($brAl) {
        foreach ($m in $mesesProy) {
            $pRow = $precioProy[$m-1]
            $mC = $brAl.cuota.meses | Where-Object { $_.mes -eq $m } | Select-Object -First 1
            if (-not $mC) { continue }
            $tC = [double]$mC.central; $tP = $tC
            if ($brAl.propia) { $mP = $brAl.propia.meses | Where-Object { $_.mes -eq $m } | Select-Object -First 1; if ($mP) { $tP = [double]$mP.central } }
            $cajasC = $tC*1000/$KG_CAJA; $cajasP = $tP*1000/$KG_CAJA
            $cajaA = [double]$pRow.caja + $spreadCaja
            $loC = $cajaA*[math]::Min($cajasC,$cajasP); $hiC = $cajaA*[math]::Max($cajasC,$cajasP)
            $costo += [PSCustomObject]([ordered]@{ mes=$m; estado=$pRow.estado; cajaCepea=$pRow.caja; cajaAlmar=[math]::Round($cajaA,0)
                cajasCuota=[math]::Round($cajasC,0); cajasPropia=[math]::Round($cajasP,0)
                brlLo=[math]::Round($loC,0); brlHi=[math]::Round($hiC,0); usdLo=[math]::Round($loC/$TC_USD,0); usdHi=[math]::Round($hiC/$TC_USD,0) })
            $cBrlLo += $loC; $cBrlHi += $hiC
        }
    }

    $fuentesInfo = [ordered]@{
        cepea   = "Cepea Norte SC (Nanica primeira), ultima semana $($data.ultima_semana)"
        penta   = "Penta Transaction, $([int]$pyboJ.registros) registros $(($pyboJ.anios | Sort-Object)[0])-$anioP2, corte $($pyboJ.corte), $(@($merJ.archivos).Count) extractos"
        plan    = $(if ($planJ) { "Plan de Cargas ($($planJ.archivo), bajado $($planJ.archivoFecha)), ultima carga BR $($planJ.porOrigen.BR.ultima)" } else { $null })
        cargas  = $(if ($data.almar) { "cargas 2026.xlsx, $([int]$data.almar.n_operaciones) camiones, ultima semana $($data.almar.ultima_fecha)" } else { $null })
        calidad = $(if ($calJ) { "calidad_lotes.xlsx: $([int]$calJ.n) lotes cargados, $([int]$calJ.nConResultado) con resultado" } else { $null })
    }

    $proyeccion = [ordered]@{
        generado    = (Get-Date).ToString('yyyy-MM-dd HH:mm')
        anio        = $anioP2
        base        = [ordered]@{ ultima_semana=$data.ultima_semana; ultimo_precio=$data.ultimo_precio
                                  desvio=[math]::Round($devActual,3); phi=[math]::Round($phiDev,3); mesCur=$mesCur; mesPenta=$mesTope; ventanaV2=@($V2m) }
        supuestos   = [ordered]@{ tc=$TC_USD; kgCaja=$KG_CAJA; servCaja=$SERV_CAJA
                                  spreadCaja=[math]::Round($spreadCaja,2); spreadPct=[math]::Round($spreadPct,1); spreadSemanas=$spSemanas; spreadCargas=[math]::Round($spSumCargas,0) }
        fuentes     = $fuentesInfo
        mesesVolumen= @($mesesProy)
        precio      = $precioProy
        volumen     = [ordered]@{ origenes=$volOrig; meses=$volMeses; realTotal=@($realTotL.ToArray())
                                  central=[math]::Round($totC,0); lo=[math]::Round($totL,0); hi=[math]::Round($totH,0); actual=[math]::Round($totActual,0)
                                  usdMes=[math]::Round($totUsd,0); hist=$histTot }
        almar       = [ordered]@{ nombre=$almarNombre; shareTotal=[math]::Round($shareTot,4); actual=[math]::Round($aActual,0)
                                  origenes=$almOrig
                                  cuota=[ordered]@{ central=[math]::Round($aCuota.c,0); lo=[math]::Round($aCuota.l,0); hi=[math]::Round($aCuota.h,0); meses=$aCuotaMeses }
                                  propia=[ordered]@{ central=[math]::Round($aPropia.c,0); lo=[math]::Round($aPropia.l,0); hi=[math]::Round($aPropia.h,0); meses=$aPropiaMeses; fallback=@($propiaFallback) }
                                  comprometido=$comprom
                                  costoBR=$costo
                                  costoTotal=[ordered]@{ brlLo=[math]::Round($cBrlLo,0); brlHi=[math]::Round($cBrlHi,0); usdLo=[math]::Round($cBrlLo/$TC_USD,0); usdHi=[math]::Round($cBrlHi/$TC_USD,0) } }
    }
    $proyJson = $proyeccion | ConvertTo-Json -Depth 12 -Compress
    Set-Content -Path (Join-Path $fuentes "proyeccion.json") -Value $proyJson -Encoding UTF8
    $nReal = @($precioProy | Where-Object { $_.estado -eq 'real' }).Count
    Write-Host "    sidecar: fuentes\proyeccion.json (precio: $nReal meses reales + $(12-$nReal) proyectados; volumen: $($mesesProy.Count) meses, $($ORIGP.Count) origenes; spread Almar $([math]::Round($spreadCaja,1)) R`$/caja en $spSemanas semanas)" -ForegroundColor Green

    if (Test-Path $proyHtml) {
        $pTxt = Get-Content $proyHtml -Raw -Encoding UTF8
        $patP = '/\*__PROYECCION_JSON__\*/.*?/\*__END_PROYECCION__\*/'
        $nP = ([regex]::Matches($pTxt, $patP, 'Singleline')).Count
        if ($nP -ne 1) {
            Write-Host "    (skip) index_proyeccion.html: esperaba 1 par de marcadores, hay $nP" -ForegroundColor Red
        } else {
            $repP = '/*__PROYECCION_JSON__*/' + $proyJson + '/*__END_PROYECCION__*/'
            Set-Content -Path $proyHtml -Value ([regex]::Replace($pTxt, $patP, { param($m) $repP }, 'Singleline')) -Encoding UTF8 -NoNewline
            Write-Host "    OK index_proyeccion.html" -ForegroundColor Green
        }
    } else {
        Write-Host "    (aviso) falta index_proyeccion.html — sidecar generado igual" -ForegroundColor DarkYellow
    }
  } catch {
    Write-Host "    ERROR en la proyeccion: $($_.Exception.Message) (linea $($_.InvocationInfo.ScriptLineNumber))" -ForegroundColor Red
    if (Get-Command Add-Falla -ErrorAction SilentlyContinue) { Add-Falla -Paso 'Proyeccion (5d)' -Detalle $_.Exception.Message }
  }
}

# ==========================================================================
# 5f) Ecuador — reconstruido sobre fuentes que funcionan  [04/09/2026]
#
# Tridge (la fuente original) esta bloqueada por Cloudflare desde ~24/07/2026 y
# no lo arreglan los headers. Revisadas el 04/09: MAG no responde, SIPA y AEBE
# no publican precio parseable, IndexMundi si pero con ~6 meses de atraso.
# Conclusion: NO hay reemplazo con la frescura de Tridge. Entonces se cambia el
# enfoque del panel:
#   - PRIMARIA: Penta (aduana). Es el USD/kg que Uruguay REALMENTE paga por
#     banana ecuatoriana. Mas relevante para Almar que el spot FOB de origen.
#   - REFERENCIA: IndexMundi (serie Banco Mundial, banana Centroamerica/Ecuador
#     FOB, USD/kg). Atrasada pero sirve para ver si Ecuador esta caro vs mundo.
#   - OPORTUNISTA: Tridge, si algun dia se destraba.
# ==========================================================================
Write-Host "[5f] Ecuador (Penta + referencia mundial)..." -ForegroundColor Cyan
$ecoPath = Join-Path $fuentes "ecuador.json"
$eco = [ordered]@{
    generado = (Get-Date).ToString('yyyy-MM-dd HH:mm')
    penta = $null; mundial = $null; tridge = $null
}

# --- primaria: Penta ---
$merP = Join-Path $fuentes "mercado_uy.json"
if (Test-Path $merP) {
    try {
        $mj = Get-Content $merP -Raw -Encoding UTF8 | ConvertFrom-Json
        $oEc = $mj.porOrigen | Where-Object { $_.origen -match 'Ecuador' }
        if ($oEc) {
            $otros = @($mj.porOrigen | Where-Object { $_.origen -notmatch 'Ecuador' } |
                       ForEach-Object { [PSCustomObject]@{ origen=$_.origen; usdKg=$_.fobV2; tMes=$_.v2 } })
            $eco.penta = [ordered]@{
                fuente='Penta Transaction · valor en aduana Uruguay'
                corte=$mj.corte; anio=$mj.anio
                usdKg=$oEc.fobV2; tMesV1=$oEc.v1; tMesV2=$oEc.v2
                mensual=$mj.mensual.Ecuador; meses=$mj.meses
                interanual=$mj.interanual.Ecuador
                comparativa=$otros
            }
        }
    } catch { Add-Falla -Paso 'Ecuador (Penta)' -Detalle $_.Exception.Message }
}

# --- referencia: Banco Mundial directo (Pink Sheet)  [04/11/2026] ---
# Pedido del servidor via Gonzalo: IndexMundi quedo trabado en 2026-03; el Banco Mundial publica la misma serie al dia
# (CMO-Historical-Data-Monthly.xlsx, hoja "Monthly Prices", columnas "Banana, US" y "Banana, Europe" en $/kg, meses "2026M10").
# El link cambia cada año: se saca de la pagina de commodity markets. Si falla, sigue IndexMundi (abajo) o el cache.
$cacheIM = Join-Path $fuentes "indexmundi_cache.json"   # nombre historico: guarda el bloque mundial, venga de donde venga
$okWB = $false
try {
    $pgWB = Invoke-WebRequest -UseBasicParsing -Uri 'https://www.worldbank.org/en/research/commodity-markets' -UserAgent $UA_BROWSER -TimeoutSec 60 -ErrorAction Stop
    $mWB = [regex]::Match($pgWB.Content, 'href="([^"]*CMO-Historical-Data-Monthly\.xlsx)"')
    $urlWB = $(if ($mWB.Success) { $mWB.Groups[1].Value } else { 'https://thedocs.worldbank.org/en/doc/74e8be41ceb20fa0da750cda2f6b9e4e-0050012026/related/CMO-Historical-Data-Monthly.xlsx' })
    if ($urlWB -notmatch '^https?://') { $urlWB = 'https://www.worldbank.org' + $urlWB }
    $tmpWB = Join-Path $env:TEMP 'poronga_cmo_monthly.xlsx'
    Invoke-WebRequest -UseBasicParsing -Uri $urlWB -OutFile $tmpWB -UserAgent $UA_BROWSER -TimeoutSec 180 -ErrorAction Stop
    Import-Module ImportExcel -ErrorAction Stop
    $pkWB = Open-ExcelPackage -Path $tmpWB
    $serieUS = @(); $serieEU = @()
    try {
        $wsWB = $pkWB.Workbook.Worksheets['Monthly Prices']; if (-not $wsWB) { throw "el xlsx no trae la hoja 'Monthly Prices'" }
        $hWB = $null; $colUS = $null; $colEU = $null
        for ($rw = 1; $rw -le 12 -and -not $hWB; $rw++) {
            for ($cc = 1; $cc -le $wsWB.Dimension.End.Column; $cc++) { $vv = [string]$wsWB.Cells[$rw, $cc].Value; if ($vv -match '^Banana,\s*US') { $hWB = $rw; $colUS = $cc } elseif ($vv -match '^Banana,\s*Europe') { $colEU = $cc } }
        }
        if (-not $colUS) { throw "no encontre la columna 'Banana, US'" }
        for ($rw = $hWB + 1; $rw -le $wsWB.Dimension.End.Row; $rw++) {
            $txWB = [string]$wsWB.Cells[$rw, 1].Value   # (aparte: PS 5.1 no acepta Cells[$rw, 1] dentro de los argumentos de un metodo)
            $mmWB = [regex]::Match($txWB, '^(\d{4})M(\d{2})$'); if (-not $mmWB.Success) { continue }
            $feWB = "$($mmWB.Groups[1].Value)-$($mmWB.Groups[2].Value)"
            $vu = $wsWB.Cells[$rw, $colUS].Value; if ($vu -is [double] -or $vu -is [int]) { $serieUS += [PSCustomObject]@{ fecha = $feWB; usdKg = [math]::Round([double]$vu, 3) } }
            if ($colEU) { $ve = $wsWB.Cells[$rw, $colEU].Value; if ($ve -is [double] -or $ve -is [int]) { $serieEU += [PSCustomObject]@{ fecha = $feWB; usdKg = [math]::Round([double]$ve, 3) } } }
        }
    } finally { Close-ExcelPackage $pkWB -NoSave }
    $serieUS = @($serieUS | Select-Object -Last 60); $serieEU = @($serieEU | Select-Object -Last 60)
    if ($serieUS.Count -lt 12) { throw "serie corta ($($serieUS.Count) meses)" }
    $eco.mundial = [ordered]@{
        fuente = 'Banco Mundial (Pink Sheet) · banana Centroamerica y Ecuador, FOB puertos EEUU'
        unidad = 'USD/kg'; puntos = $serieUS.Count
        ultimo = $serieUS[-1].fecha; ultimoValor = $serieUS[-1].usdKg
        serie = $serieUS
        europa = $(if ($serieEU.Count -ge 12) { [ordered]@{ fuente = 'Banco Mundial (Pink Sheet) · banana Europa'; ultimo = $serieEU[-1].fecha; ultimoValor = $serieEU[-1].usdKg; serie = $serieEU } } else { $null })
    }
    $eco | ConvertTo-Json -Depth 8 -Compress | Out-File $cacheIM -Encoding UTF8
    $okWB = $true
    Write-Host "    mundial (Banco Mundial): $($serieUS.Count) meses, ultimo $($serieUS[-1].fecha) = US $($serieUS[-1].usdKg) · Europa $(if ($serieEU.Count) { $serieEU[-1].usdKg } else { '-' }) USD/kg" -ForegroundColor Green
} catch { Add-Falla -Paso 'Ecuador (Banco Mundial)' -Detalle "$($_.Exception.Message) - sigo con IndexMundi o el cache" }

# --- respaldo: IndexMundi (solo si el Banco Mundial fallo) ---
if (-not $okWB) {
try {
    $rIM = Invoke-WebRequest -UseBasicParsing -Uri 'https://www.indexmundi.com/commodities/?commodity=bananas&months=60' `
             -UserAgent $UA_BROWSER -Headers $HDR_BROWSER -TimeoutSec 40 -ErrorAction Stop
    $serieIM = @()
    $mesesEn = @{Jan=1;Feb=2;Mar=3;Apr=4;May=5;Jun=6;Jul=7;Aug=8;Sep=9;Oct=10;Nov=11;Dec=12}
    foreach ($mm in [regex]::Matches($rIM.Content,'<td[^>]*>\s*([A-Z][a-z]{2})\s+(\d{4})\s*</td>\s*<td[^>]*>\s*([\d.,]+)\s*</td>')) {
        $mn = $mesesEn[$mm.Groups[1].Value]
        if (-not $mn) { continue }
        $serieIM += [PSCustomObject]@{
            fecha = ('{0}-{1:d2}' -f $mm.Groups[2].Value, $mn)
            usdKg = [double]::Parse(($mm.Groups[3].Value -replace ',',''), [System.Globalization.CultureInfo]::InvariantCulture)
        }
    }
    if ($serieIM.Count -gt 0) {
        $serieIM = @($serieIM | Sort-Object fecha)
        $eco.mundial = [ordered]@{
            fuente='IndexMundi / Banco Mundial · banana Centroamerica y Ecuador, FOB puertos EEUU'
            unidad='USD/kg'; puntos=$serieIM.Count
            ultimo=$serieIM[-1].fecha; ultimoValor=$serieIM[-1].usdKg
            serie=$serieIM
        }
        $eco | ConvertTo-Json -Depth 8 -Compress | Out-File $cacheIM -Encoding UTF8
        $lagIM = [math]::Round(((Get-Date) - [DateTime]::Parse($serieIM[-1].fecha + '-01')).TotalDays/30,0)
        Write-Host "    mundial: $($serieIM.Count) meses, ultimo $($serieIM[-1].fecha) = $($serieIM[-1].usdKg) USD/kg (atraso ~$lagIM meses)" -ForegroundColor Green
    }
} catch {
    Add-Falla -Paso 'Ecuador (IndexMundi)' -Detalle $_.Exception.Message
    if (Test-Path $cacheIM) {
        try { $eco.mundial = (Get-Content $cacheIM -Raw -Encoding UTF8 | ConvertFrom-Json).mundial } catch {}
    }
}
}

# --- oportunista: Tridge, si el sidecar viejo tiene algo ---
$ecOld = Join-Path $fuentes "precios_ecuador.json"
if (Test-Path $ecOld) {
    try {
        $eo = Get-Content $ecOld -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($eo.export -and (@($eo.export)).Count -gt 0) {
            $ue = @($eo.export)[-1]
            $eco.tridge = [ordered]@{
                fuente='Tridge (bloqueado desde ~24/07/2026)'
                ultimo=$ue.date; usdKg=$ue.usd_kg
                dias=[math]::Round(((Get-Date)-[DateTime]::Parse($ue.date)).TotalDays,0)
                puntos=(@($eo.export)).Count
            }
        }
    } catch {}
}

$ecoJson = $eco | ConvertTo-Json -Depth 8 -Compress
Set-Content -Path $ecoPath -Value $ecoJson -Encoding UTF8
Write-Host "    sidecar: fuentes\ecuador.json" -ForegroundColor Green

$ecHtml2 = Join-Path $base "index_ecuador.html"
if (Test-Path $ecHtml2) {
    $eTxt = Get-Content $ecHtml2 -Raw -Encoding UTF8
    $patE2 = '/\*__ECUADOR2_JSON__\*/.*?/\*__END_ECUADOR2__\*/'
    $nE2 = ([regex]::Matches($eTxt, $patE2, 'Singleline')).Count
    if ($nE2 -eq 1) {
        $repE2 = '/*__ECUADOR2_JSON__*/' + $ecoJson + '/*__END_ECUADOR2__*/'
        Set-Content -Path $ecHtml2 -Value ([regex]::Replace($eTxt, $patE2, { param($m) $repE2 }, 'Singleline')) -Encoding UTF8 -NoNewline
        Write-Host "    OK index_ecuador.html" -ForegroundColor Green
    } else {
        Write-Host "    (index_ecuador.html todavia usa el formato viejo de Tridge)" -ForegroundColor DarkYellow
    }
}

# ==========================================================================
# 5g) Calidad y vida verde por lote (index_calidad.html)  [04/09/2026]
#
# EL PUNTO DE TODO ESTO: el analisis de aduana mostro que Brasil perdio un
# tercio de su volumen por CALIDAD (el FOB no se movio). Pero Almar no podia
# medir calidad: las mediciones quedaban en FOTOS dentro de PDFs de descarga.
#
# La planilla `fuentes\calidad_lotes.xlsx` recibe esos mismos numeros escritos
# como numeros. La columna clave es `fecha_rompio`: sin el resultado observado
# no se puede ajustar ningun modelo, por muchos inputs que se junten.
#
# Este paso NO inventa un modelo de vida verde. Muestra lo que hay y dice
# cuantos casos faltan para que valga la pena regresionar. Cuando haya >=15
# lotes con fecha_rompio, recien ahi tiene sentido estimar coeficientes.
# ==========================================================================
# Lector generico de xlsx SIN Excel COM (parsea el XML del zip). Se usa para
# planillas que llena una persona. Ojo: devuelve los valores CRUDOS como los
# guarda Excel — las fechas vienen como serial numerico, no como texto.
function Read-XlsxHoja {
    param([string]$Path, [string]$Hoja)
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
    $ent = @{}
    foreach ($e in $zip.Entries) {
        $sr = New-Object System.IO.StreamReader($e.Open()); $ent[$e.FullName] = $sr.ReadToEnd(); $sr.Close()
    }
    $zip.Dispose()
    $sst = @()
    if ($ent.ContainsKey('xl/sharedStrings.xml')) {
        foreach ($m in [regex]::Matches($ent['xl/sharedStrings.xml'],'(?s)<si>(.*?)</si>')) {
            $sst += [System.Net.WebUtility]::HtmlDecode((-join ([regex]::Matches($m.Groups[1].Value,'(?s)<t[^>]*>(.*?)</t>') | ForEach-Object { $_.Groups[1].Value })))
        }
    }
    $tgt = $null
    foreach ($m in [regex]::Matches($ent['xl/workbook.xml'],'<sheet[^>]*name="([^"]+)"[^>]*r:id="(rId\d+)"')) {
        if (-not $Hoja -or $m.Groups[1].Value -eq $Hoja) {
            # el tag Relationship puede traer Target antes que Id (export de Aloha) o despues (Excel): se busca el tag y despues el Target
            $relTag = [regex]::Match($ent['xl/_rels/workbook.xml.rels'],'<Relationship\b[^>]*\bId="'+$m.Groups[2].Value+'"[^>]*>').Value
            $rm = [regex]::Match($relTag,'Target="([^"]+)"')
            $tgt = ($rm.Groups[1].Value -replace '^/?(xl/)?',''); if ($Hoja) { break }
        }
    }
    if (-not $tgt -or -not $ent.ContainsKey("xl/$tgt")) { return @() }
    $out = @()
    foreach ($fm in [regex]::Matches($ent["xl/$tgt"],'(?s)<row[^>]*>(.*?)</row>')) {
        $cel = @{}; $maxc = 0
        foreach ($cm in [regex]::Matches($fm.Groups[1].Value,'(?s)<c r="([A-Z]+)\d+"([^>]*)>(.*?)</c>')) {
            $ref = $cm.Groups[1].Value -replace '\d',''
            $ci = 0; foreach ($ch in $ref.ToCharArray()) { $ci = $ci*26 + ([int][char]$ch - 64) }
            $at = $cm.Groups[2].Value; $inn = $cm.Groups[3].Value
            $vm = [regex]::Match($inn,'(?s)<v>(.*?)</v>')
            $val = if ($vm.Success) { $vm.Groups[1].Value } else { -join ([regex]::Matches($inn,'(?s)<t[^>]*>(.*?)</t>') | ForEach-Object { $_.Groups[1].Value }) }
            if ($at -match 't="s"' -and $val -match '^\d+$') { $val = $sst[[int]$val] }
            $cel[$ci] = [System.Net.WebUtility]::HtmlDecode($val)
            if ($ci -gt $maxc) { $maxc = $ci }
        }
        $fila = @(); for ($i=1; $i -le $maxc; $i++) { $fila += $(if ($cel.ContainsKey($i)) { $cel[$i] } else { '' }) }
        $out += ,$fila
    }
    # `return ,$out` con la coma: sin ella, si la hoja tiene UNA sola fila
    # PowerShell desenrolla el array externo y devuelve las celdas sueltas.
    # Pasaba: con la planilla vacia (solo encabezado) contaba "15 lotes".
    return ,$out
}

Write-Host "[5g] Calidad y vida verde..." -ForegroundColor Cyan
$calXlsx = Join-Path $fuentes "calidad_lotes.xlsx"
$calHtml = Join-Path $base "index_calidad.html"
$MIN_LOTES_MODELO = 15

$cal = [ordered]@{
    generado = (Get-Date).ToString('yyyy-MM-dd HH:mm')
    minLotes = $MIN_LOTES_MODELO
    planilla = 'fuentes\calidad_lotes.xlsx'
    lotes = @(); n = 0; nConResultado = 0
    resumen = $null; porOrigen = @(); porProductor = @(); correl = @()
}

if (-not (Test-Path $calXlsx)) {
    Write-Host "    (skip) falta fuentes\calidad_lotes.xlsx" -ForegroundColor DarkYellow
} else {
  try {
    $filasCal = Read-XlsxHoja -Path $calXlsx -Hoja 'lotes'
    if ($filasCal.Count -lt 2) {
        Write-Host "    planilla vacia todavia — el panel va a explicar como llenarla" -ForegroundColor DarkYellow
    }
    $hdr = @($filasCal[0])
    $idx = @{}
    for ($i=0; $i -lt $hdr.Count; $i++) { if ($hdr[$i]) { $idx[[string]$hdr[$i]] = $i } }
    function Celda { param($fila,$col) if ($idx.ContainsKey($col) -and $idx[$col] -lt $fila.Count) { [string]$fila[$idx[$col]] } else { '' } }
    function NumCel { param($fila,$col)
        $v = Celda $fila $col
        if ([string]::IsNullOrWhiteSpace($v)) { return $null }
        $v = $v -replace '\s',''
        # la planilla la llena una persona: puede venir con coma decimal
        $v = $v -replace ',','.'
        $o = 0.0
        if ([double]::TryParse($v, [ref]$o)) { return $o }
        return $null
    }
    function FechaCel { param($fila,$col)
        $v = Celda $fila $col
        if ([string]::IsNullOrWhiteSpace($v)) { return $null }
        $o = 0.0
        if ([double]::TryParse($v, [ref]$o) -and $o -gt 20000 -and $o -lt 80000) { return [DateTime]::FromOADate($o) }
        foreach ($f in 'dd/MM/yyyy','d/M/yyyy','yyyy-MM-dd') {
            $d = [datetime]::MinValue
            if ([DateTime]::TryParseExact($v,$f,$null,[System.Globalization.DateTimeStyles]::None,[ref]$d)) { return $d }
        }
        $d2 = [datetime]::MinValue
        if ([DateTime]::TryParse($v,[ref]$d2)) { return $d2 }
        return $null
    }

    $lotes = @()
    for ($r=1; $r -lt $filasCal.Count; $r++) {
        $f = @($filasCal[$r])
        $cod = Celda $f 'codigo'
        if ([string]::IsNullOrWhiteSpace($cod)) { continue }
        $fRec = FechaCel $f 'fecha_recepcion'
        $fRom = FechaCel $f 'fecha_rompio'
        $fCor = FechaCel $f 'fecha_corte'
        $vidaVerde = $null
        if ($fRec -and $fRom) { $vidaVerde = [math]::Round(($fRom - $fRec).TotalDays,1) }
        $edadCorte = $null
        if ($fCor -and $fRec) { $edadCorte = [math]::Round(($fRec - $fCor).TotalDays,1) }
        $lotes += [PSCustomObject]@{
            codigo=$cod; origen=(Celda $f 'origen'); productor=(Celda $f 'productor')
            fechaRecepcion = if ($fRec) { $fRec.ToString('yyyy-MM-dd') } else { $null }
            cajas=(NumCel $f 'cajas'); tempPulpa=(NumCel $f 'temp_pulpa')
            calibre=(NumCel $f 'calibre_mm'); largo=(NumCel $f 'largo_cm')
            tempCorte=(NumCel $f 'temp_corte'); lluvia=(NumCel $f 'lluvia_sem_mm')
            corte=(NumCel $f 'corte_color')
            transito=$edadCorte
            fechaRompio = if ($fRom) { $fRom.ToString('yyyy-MM-dd') } else { $null }
            vidaVerde=$vidaVerde; destino=(Celda $f 'destino'); merma=(NumCel $f 'merma_pct')
            obs=(Celda $f 'obs')
        }
    }
    $cal.lotes = $lotes
    $cal.n = $lotes.Count
    $conRes = @($lotes | Where-Object { $null -ne $_.vidaVerde })
    $cal.nConResultado = $conRes.Count

    if ($conRes.Count -gt 0) {
        $st = $conRes | Measure-Object vidaVerde -Average -Minimum -Maximum
        $cal.resumen = [ordered]@{ prom=[math]::Round($st.Average,1); min=$st.Minimum; max=$st.Maximum }
        foreach ($g in ($conRes | Group-Object origen)) {
            $s2 = $g.Group | Measure-Object vidaVerde -Average -Minimum -Maximum
            $cal.porOrigen += [PSCustomObject]@{ origen=$g.Name; n=$g.Count
                prom=[math]::Round($s2.Average,1); min=$s2.Minimum; max=$s2.Maximum }
        }
        foreach ($g in ($conRes | Group-Object productor | Where-Object { $_.Count -ge 2 })) {
            $s3 = $g.Group | Measure-Object vidaVerde -Average
            $cal.porProductor += [PSCustomObject]@{ productor=$g.Name; n=$g.Count; prom=[math]::Round($s3.Average,1) }
        }
        # correlaciones simples input -> vida verde (solo si hay masa critica)
        if ($conRes.Count -ge $MIN_LOTES_MODELO) {
            foreach ($v in @('tempPulpa','calibre','largo','tempCorte','lluvia','transito','corte')) {
                $pares = @($conRes | Where-Object { $null -ne $_.$v })
                if ($pares.Count -lt $MIN_LOTES_MODELO) { continue }
                $xs = @($pares | ForEach-Object { [double]$_.$v })
                $ys = @($pares | ForEach-Object { [double]$_.vidaVerde })
                $mx2=($xs|Measure-Object -Average).Average; $my2=($ys|Measure-Object -Average).Average
                $sxy2=0.0;$sx22=0.0;$sy22=0.0
                for($i=0;$i -lt $xs.Count;$i++){ $dx=$xs[$i]-$mx2; $dy=$ys[$i]-$my2
                    $sxy2+=$dx*$dy; $sx22+=$dx*$dx; $sy22+=$dy*$dy }
                if ($sx22 -le 0 -or $sy22 -le 0) { continue }
                $cal.correl += [PSCustomObject]@{ variable=$v; n=$pares.Count
                    r=[math]::Round($sxy2/[math]::Sqrt($sx22*$sy22),3) }
            }
        }
    }
    $calJson = $cal | ConvertTo-Json -Depth 8 -Compress
    Set-Content -Path (Join-Path $fuentes "calidad.json") -Value $calJson -Encoding UTF8
    Write-Host "    $($cal.n) lotes cargados, $($cal.nConResultado) con fecha_rompio (hacen falta $MIN_LOTES_MODELO para modelar)" -ForegroundColor Green

    if (Test-Path $calHtml) {
        $cTxt = Get-Content $calHtml -Raw -Encoding UTF8
        $patC = '/\*__CALIDAD_JSON__\*/.*?/\*__END_CALIDAD__\*/'
        if (([regex]::Matches($cTxt,$patC,'Singleline')).Count -eq 1) {
            $repC = '/*__CALIDAD_JSON__*/' + $calJson + '/*__END_CALIDAD__*/'
            Set-Content -Path $calHtml -Value ([regex]::Replace($cTxt,$patC,{ param($m) $repC },'Singleline')) -Encoding UTF8 -NoNewline
            Write-Host "    OK index_calidad.html" -ForegroundColor Green
        }
    }
  } catch {
    Add-Falla -Paso 'Calidad (planilla)' -Detalle $_.Exception.Message
  }
}

# ==========================================================================
# 5h) Plan de cargas: camiones, transito y faltantes por origen  [08/09/2026]
#
# Fuente: la planilla maestra del Plan de Cargas (OneDrive, la que el ERP
# espeja), bajada A MANO a `fuentes\plan_cargas\*.xlsx`. Se toma la mas nueva.
# Un camion por fila desde ene/2024. Alimenta el bloque "Plan de cargas" de
# index_brasil.html (origen BR) e index_paraguay_bolivia.html (origen PY) via
# marcadores propios /*__CARGAS_JSON__*/ ... /*__END_CARGAS__*/.
# Sin Excel COM: usa Read-XlsxHoja (definida en 5g).
#
# Trampas de la planilla, ya contempladas aca (verificadas 08/09/2026):
#   - NO es solo banana. "Varios", "Bahia + Exoticos" y "Exoticos PY" son
#     sandia, uva, melon, mango, papaya. Sus "Cajas MIC" (24.000-25.000) son
#     KILOS y "Cajas Desc" trae otra cosa. Metidos en la cuenta daban una
#     "merma" de 87.000 cajas que NO existe. Se excluyen por PRODUCTOR.
#   - La carpeta (BRB/BRE/PYB/BRA/BRC) NO sirve para filtrar producto: BRA y
#     BRC son banana (Nordeste, Vitor) y hay banana en carpetas BRE.
#   - "Cajas Desc" a veces trae un numero de secuencia (3686, 6708...) en vez
#     de las cajas. Se acepta solo si esta entre 50% y 115% del MIC.
#   - "CANT. DE PALLET", "Exportador" y "Productos" traen seriales de fecha o
#     secuencias en 2024-2025. No se usan.
#   - Fecha Descarga solo esta desde may/2025; el eje de tiempo es Fecha de
#     Carga (99,9% llena). TT = dias carga->descarga; se descartan <1 o >30.
#   - Paraguay no registra transportista (todo "0").
#   - Origen: productor "Paraguay *" o "* PY" = PY; "Bolivia *" = BO; frontera
#     Salto = PY si el productor no lo dice; el resto = BR (Bahia incluida).
# ==========================================================================
Write-Host "[5h] Plan de cargas (camiones, transito, faltantes)..." -ForegroundColor Cyan
$pcDir    = Join-Path $fuentes "plan_cargas"
$pcHtmlBR = Join-Path $base "index_brasil.html"
$pcHtmlPY = Join-Path $base "index_paraguay_bolivia.html"
$PC_EXOTICOS     = @('varios','bahia + exoticos','exoticos py')   # claves normalizadas (sin acento, minuscula)
$PC_MAX_CAJAS    = 2500     # mas que esto no es un camion de banana
$PC_TT_MIN       = 1; $PC_TT_MAX = 30
$PC_DESC_MIN     = 0.5; $PC_DESC_MAX = 1.15
$PC_FALTANTE_MIN = 5        # cajas de menos para contar como "evento"

function PC-Norm { param([string]$s)
    if ([string]::IsNullOrWhiteSpace($s)) { return '' }
    $t = ([regex]::Replace($s, '\s+', ' ')).Trim()
    $d = $t.Normalize([Text.NormalizationForm]::FormD)
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $d.ToCharArray()) {
        if ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($ch) -ne [Globalization.UnicodeCategory]::NonSpacingMark) { [void]$sb.Append($ch) }
    }
    return $sb.ToString().ToLower()
}
function PC-Mediana { param($xs)
    $a = @($xs | Sort-Object); if ($a.Count -eq 0) { return $null }
    $m = [int][math]::Floor($a.Count / 2)
    if ($a.Count % 2 -eq 1) { return [double]$a[$m] } else { return [math]::Round(([double]$a[$m-1] + [double]$a[$m]) / 2, 1) }
}
function PC-P90 { param($xs)
    $a = @($xs | Sort-Object); if ($a.Count -eq 0) { return $null }
    $i = [int][math]::Ceiling(0.9 * $a.Count) - 1; if ($i -lt 0) { $i = 0 }
    return [double]$a[$i]
}
function PC-Sum { param($xs, [string]$p)
    $s = 0.0; foreach ($x in @($xs)) { $v = $x.$p; if ($null -ne $v) { $s += [double]$v } }; return $s
}
function PC-Viernes { param([datetime]$d)
    $lunes = $d.Date.AddDays(-((([int]$d.DayOfWeek + 6) % 7))); return $lunes.AddDays(4)
}

$pcXlsx = @()
if (Test-Path $pcDir) {
    $pcXlsx = @(Get-ChildItem $pcDir -Filter "*.xlsx" -ErrorAction SilentlyContinue | Where-Object { $_.Name -notlike '~$*' } | Sort-Object LastWriteTime -Descending)
}
if ($pcXlsx.Count -eq 0) {
    Write-Host "    (skip) no hay xlsx en fuentes\plan_cargas\ - tirar ahi la planilla del Plan de Cargas" -ForegroundColor DarkYellow
} else {
  try {
    $pcFile  = $pcXlsx[0]
    $pcFilas = Read-XlsxHoja -Path $pcFile.FullName -Hoja 'Cargas'
    # Exportacion de Aloha (desde 20/09/2026): misma informacion en la hoja 'Plan de cargas', encabezado 'Fecha carga' (sin 'de'),
    # sin columna Productos. Se acepta cualquiera de los dos formatos; manda el archivo mas nuevo de la carpeta.
    if ($pcFilas.Count -lt 2) { $pcFilas = Read-XlsxHoja -Path $pcFile.FullName -Hoja 'Plan de cargas' }
    if ($pcFilas.Count -lt 2) { throw "ni la hoja 'Cargas' (master) ni 'Plan de cargas' (export Aloha) de $($pcFile.Name) tienen datos" }
    $hdrIdx = -1
    for ($i = 0; $i -lt [math]::Min(15, $pcFilas.Count); $i++) {
        $j = (@($pcFilas[$i]) -join '|'); if ($j -match 'Status' -and $j -match 'Productor') { $hdrIdx = $i; break }
    }
    if ($hdrIdx -lt 0) { throw "no encontre la fila de encabezados (Status/Productor) en la hoja Cargas" }
    $hdr = @($pcFilas[$hdrIdx])
    function PC-Col { param($rx) for ($k = 0; $k -lt $hdr.Count; $k++) { if (([string]$hdr[$k]) -match $rx) { return $k } }; return -1 }
    $cSt = PC-Col '^\s*Status';        $cPr  = PC-Col '^\s*Productor';   $cFc  = PC-Col 'Fecha\s*(de\s*)?Carga'
    $cCa = PC-Col 'Carpeta';           $cTr  = PC-Col 'Transportista';   $cFr  = PC-Col '^\s*Frontera'
    $cFa = PC-Col '^\s*Factura';      $cPl = PC-Col '^\s*Placa'    # opcionales (17/09/2026): para la tabla camion por camion; si no estan, quedan vacios
    $cFd = PC-Col 'Fecha\s*Desc';      $cTT  = PC-Col '^\s*TT';          $cMic = PC-Col 'Cajas\s*MIC'
    $cDes = PC-Col 'Cajas\s*Desc';     $cOb  = PC-Col 'Observ';          $cProd = PC-Col '^\s*Productos'
    foreach ($need in @(@('Status',$cSt),@('Productor',$cPr),@('Fecha de Carga',$cFc),@('Cajas MIC',$cMic),@('Cajas Desc',$cDes),@('TT',$cTT))) {
        if ($need[1] -lt 0) { throw "falta la columna '$($need[0])' en la hoja Cargas" }
    }
    function PC-Cel { param($f, $c) if ($c -ge 0 -and $c -lt $f.Count) { return ([regex]::Replace([string]$f[$c], '\s+', ' ')).Trim() } else { return '' } }
    function PC-Num { param($s)
        $o = 0.0
        if ([double]::TryParse(([string]$s), [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$o)) { return $o }
        return $null
    }
    function PC-Fecha { param($s) $o = PC-Num $s; if ($null -ne $o -and $o -gt 40000 -and $o -lt 60000) { return [DateTime]::FromOADate($o) }; return $null }
    $PC_SIN = @('', '0', 'xx', '#n/a', '#ref!', '-')

    $ops = @()
    $exc = [ordered]@{ cancelados = 0; otrasFrutas = 0; sinFecha = 0; sinStatus = 0; noCamion = 0 }
    $nombreVariantes = @{}
    for ($r = $hdrIdx + 1; $r -lt $pcFilas.Count; $r++) {
        $f = @($pcFilas[$r])
        $st = PC-Cel $f $cSt; $prRaw = PC-Cel $f $cPr
        if (-not $st -and -not $prRaw) { continue }
        if (-not $st) { $exc.sinStatus++; continue }
        if ($st -match '^Cancelado') { $exc.cancelados++; continue }
        $key = PC-Norm $prRaw
        if (-not $key) { $exc.sinStatus++; continue }
        if ($PC_EXOTICOS -contains $key -or $key -match 'exotic') { $exc.otrasFrutas++; continue }
        $prodCol = PC-Cel $f $cProd
        if ($prodCol -match '(?i)palta|sand|uva|mel[oó]n|mango|papaya|morr|^mix') { $exc.otrasFrutas++; continue }
        $fc = PC-Fecha (PC-Cel $f $cFc)
        if (-not $fc) { $exc.sinFecha++; continue }
        $mic = PC-Num (PC-Cel $f $cMic)
        if ($null -ne $mic -and $mic -gt $PC_MAX_CAJAS) { $exc.noCamion++; continue }
        $des = PC-Num (PC-Cel $f $cDes)
        $descValido = ($null -ne $mic -and $mic -gt 0 -and $null -ne $des -and $des -ge $PC_DESC_MIN * $mic -and $des -le $PC_DESC_MAX * $mic)
        $tt = PC-Num (PC-Cel $f $cTT)
        $ttOk = ($st -match '^Descargado' -and $null -ne $tt -and $tt -ge $PC_TT_MIN -and $tt -le $PC_TT_MAX)
        $fr = PC-Cel $f $cFr; if ($PC_SIN -contains $fr.ToLower()) { $fr = 'sin dato' }; if ($fr -match '^Chui') { $fr = 'Chuy' }
        $tr = PC-Cel $f $cTr; if ($PC_SIN -contains $tr.ToLower()) { $tr = 'sin dato' } else { $tr = Get-TransportistaCanon $tr }
        $orig = 'BR'
        if ($key -match '^paraguay|\spy$') { $orig = 'PY' } elseif ($key -match '^bolivia') { $orig = 'BO' } elseif ($fr -eq 'Salto') { $orig = 'PY' }
        if (-not $nombreVariantes.ContainsKey($key)) { $nombreVariantes[$key] = @{} }
        if (-not $nombreVariantes[$key].ContainsKey($prRaw)) { $nombreVariantes[$key][$prRaw] = 0 }
        $nombreVariantes[$key][$prRaw]++
        $fd = PC-Fecha (PC-Cel $f $cFd)
        $ops += [PSCustomObject]@{
            status = $st; key = $key; origen = $orig
            fecha = $fc; anio = $fc.Year; mes = $fc.Month; doy = $fc.DayOfYear
            viernes = (PC-Viernes $fc).ToString('yyyy-MM-dd')
            carpeta = (PC-Cel $f $cCa); frontera = $fr; transportista = $tr; factura = (PC-Cel $f $cFa); placa = (PC-Cel $f $cPl)
            fechaDesc = $fd
            tt = $(if ($ttOk) { $tt } else { $null })
            mic = $mic
            desc = $(if ($descValido) { $des } else { $null })
            descInvalido = (-not $descValido -and $null -ne $des)
            faltante = $(if ($descValido) { $mic - $des } else { $null })
        }
    }
    # Nombre para mostrar: la variante mas frecuente; si venia todo en MAYUSCULAS, a Titulo.
    $nombre = @{}
    $ti = [Globalization.CultureInfo]::GetCultureInfo('es-UY').TextInfo
    foreach ($k in $nombreVariantes.Keys) {
        $best = ($nombreVariantes[$k].GetEnumerator() | Sort-Object @{Expression='Value';Descending=$true}, @{Expression='Key'} | Select-Object -First 1).Key
        if ($best.Length -gt 3 -and $best -ceq $best.ToUpper()) { $best = $ti.ToTitleCase($best.ToLower()) }
        $nombre[$k] = $best
    }

    # ---- Precio por camion desde cargas 2026.xlsx (paso 3, $almarRecords: productor + semana + R$/caja).
    #      Los nombres de esa planilla son apodos con typos ("Fisher", "Jony", "Agrocurupa"); se
    #      resuelven con alias explicitos + reglas genericas (token igual, prefijo, 1 letra de
    #      diferencia) y SOLO si el candidato es unico. Lo que no cruza se informa en el panel.
    #      OJO: no usar $matches como variable propia — es la automatica de -match y se pisa.
    $PC_ALIAS = @{
        'fisher'='fischer'; 'agrocurupa'='corupa'; 'agro curupa'='corupa'; 'curupa'='corupa'
        'jony'='jhony viera'; 'jhony'='jhony viera'; 'jony viera'='jhony viera'
        'ivo zimer'='ivo zimerman'; 'ivo'='ivo zimerman'
        'joao vinter'='joao claudio winter'; 'joao winter'='joao claudio winter'; 'winter'='joao claudio winter'; 'vinter'='joao claudio winter'
        'zapelini'='zapellini'; 'waguiner'='wagner schveitzer'; 'wagner'='wagner schveitzer'; 'furkani'='furlani'
        'stein'='osnildo stein'; 'marconi'='marconi kons'; 'marangoni'='jorge marangoni'; 'josemar'='josemar provesi'; 'cassio'='cassio hauck'
    }
    $PC_PRECIO_MAX = 150   # R$/caja: arriba de esto es un typo (hubo un 299 en Agrocurupa)
    function PC-Lev { param([string]$a, [string]$b)
        if ($a -eq $b) { return 0 }
        $la = $a.Length; $lb = $b.Length
        if ($la -eq 0) { return $lb }; if ($lb -eq 0) { return $la }
        $prev = @(0..$lb)
        for ($i = 1; $i -le $la; $i++) {
            $cur = @($i) + @(@(0) * $lb)
            for ($j = 1; $j -le $lb; $j++) {
                $cost = if ($a[$i-1] -eq $b[$j-1]) { 0 } else { 1 }
                $cur[$j] = [math]::Min([math]::Min($cur[$j-1] + 1, $prev[$j] + 1), $prev[$j-1] + $cost)
            }
            $prev = $cur
        }
        return $prev[$lb]
    }
    $planKeys = @($nombreVariantes.Keys)
    function PC-ResolverNombre { param([string]$raw)
        $k = PC-Norm $raw
        if (-not $k) { return $null }
        if ($planKeys -contains $k) { return @{ key = $k; regla = 'exacto' } }
        if ($PC_ALIAS.ContainsKey($k) -and ($planKeys -contains $PC_ALIAS[$k])) { return @{ key = $PC_ALIAS[$k]; regla = 'alias' } }
        $toks = @(($k -split ' ') | Where-Object { $_.Length -ge 4 })
        $cands = @()
        foreach ($pk in $planKeys) {
            $hit = $false
            foreach ($t in $toks) {
                foreach ($pt in @($pk -split ' ')) {
                    if ($pt -eq $t -or ($pt.StartsWith($t) -and $t.Length -ge 4) -or ($t.Length -ge 5 -and $pt.Length -ge 5 -and (PC-Lev $t $pt) -le 1)) { $hit = $true }
                }
            }
            if ($hit) { $cands += $pk }
        }
        $cands = @($cands | Select-Object -Unique)
        if ($cands.Count -eq 1) { return @{ key = $cands[0]; regla = 'parecido' } }
        if ($cands.Count -gt 1) { return @{ key = $null; regla = ('ambiguo entre ' + (($cands | ForEach-Object { $nombre[$_] }) -join ' / ')) } }
        return $null
    }
    $cepeaCaja = @{}   # viernes -> R$/caja equivalente (Cepea cacho x kg neto + servicios)
    if ($data.serie) { foreach ($s in $data.serie) { $cepeaCaja[[string]$s.fecha] = [double]$s.precio * $KG_CAJA_NETO + $SERVICIOS_CAJA } }
    $precioLookup = @{}   # "key|viernes" -> @{ suma; n }
    $pcMatches = [ordered]@{}; $pcSinMatch = [ordered]@{}; $pcPreciosRaros = 0
    foreach ($ar in @($almarRecords)) {
        if (-not $ar.fecha) { continue }
        if ($ar.precio -le 0 -or $ar.precio -gt $PC_PRECIO_MAX) { $pcPreciosRaros++; continue }
        $rawN = ([regex]::Replace([string]$ar.productor, '\s+', ' ')).Trim()
        $res = PC-ResolverNombre $rawN
        if (-not $res -or -not $res.key) {
            if (-not $pcSinMatch.Contains($rawN)) { $pcSinMatch[$rawN] = [ordered]@{ nombre = $rawN; cargas = 0.0; motivo = $(if ($res) { $res.regla } else { 'no figura en el Plan de Cargas' }) } }
            $pcSinMatch[$rawN].cargas += [double]$ar.cargas
            continue
        }
        if (-not $pcMatches.Contains($rawN)) { $pcMatches[$rawN] = [ordered]@{ cargas = $rawN; plan = $nombre[$res.key]; regla = $res.regla } }
        $v = PC-Viernes ([datetime]::ParseExact([string]$ar.fecha, 'yyyy-MM-dd', $null))
        $lk = $res.key + '|' + $v.ToString('yyyy-MM-dd')
        if (-not $precioLookup.ContainsKey($lk)) { $precioLookup[$lk] = @{ suma = 0.0; n = 0.0 } }
        $precioLookup[$lk].suma += [double]$ar.precio * [double]$ar.cargas
        $precioLookup[$lk].n += [double]$ar.cargas
    }
    # cada camion toma el precio de su productor en su semana de carga (o la vecina, +-1 semana)
    foreach ($op in $ops) {
        $p = $null
        $v0 = [datetime]::ParseExact($op.viernes, 'yyyy-MM-dd', $null)
        foreach ($dd in 0, -7, 7) {
            $lk = $op.key + '|' + $v0.AddDays($dd).ToString('yyyy-MM-dd')
            if ($precioLookup.ContainsKey($lk) -and $precioLookup[$lk].n -gt 0) { $p = [math]::Round($precioLookup[$lk].suma / $precioLookup[$lk].n, 2); break }
        }
        $cc = $null; if ($cepeaCaja.ContainsKey($op.viernes)) { $cc = [math]::Round($cepeaCaja[$op.viernes], 2) }
        $op | Add-Member -NotePropertyName precio -NotePropertyValue $p -Force
        $op | Add-Member -NotePropertyName cepeaCaja -NotePropertyValue $cc -Force
    }
    function PC-PrecioInfo { param($lista)
        $cp = @($lista | Where-Object { $null -ne $_.precio })
        if ($cp.Count -eq 0) { return $null }
        $sum = 0.0; $gasto = 0.0; $mn = [double]::MaxValue; $mx = 0.0; $spS = 0.0; $spN = 0
        foreach ($x in $cp) {
            $sum += $x.precio; if ($x.precio -lt $mn) { $mn = $x.precio }; if ($x.precio -gt $mx) { $mx = $x.precio }
            if ($x.mic) { $gasto += $x.precio * $x.mic }
            if ($null -ne $x.cepeaCaja -and $x.cepeaCaja -gt 0) { $spS += ($x.precio - $x.cepeaCaja) / $x.cepeaCaja * 100; $spN++ }
        }
        return [ordered]@{
            n = $cp.Count; anio = ((@($cp | ForEach-Object { $_.anio } | Sort-Object -Unique)) -join '/')
            prom = [math]::Round($sum / $cp.Count, 2); min = $mn; max = $mx
            spread = $(if ($spN) { [math]::Round($spS / $spN, 1) } else { $null })
            gasto = [math]::Round($gasto, 0)
        }
    }
    function PC-Resumen { param($lista)
        $desc = @($lista | Where-Object { $_.status -match '^Descargado' })
        # [07/10/2026] Ranking, totales por anio y YTD cuentan camiones CARGADOS: descargados + en camino
        # (Cargado/Frontera/Puerto/Liberado/Arribado/Confirmado) con fecha de carga hasta hoy. Antes solo
        # descargados, y el corte era la ultima descarga (PY 29/09 con Aloha al 07/10): Gonzalo lo leia como
        # "desactualizado". Los Solicitado (sin cargar) siguen afuera. Transito, faltantes, fronteras,
        # transportistas y la serie semanal siguen saliendo de los descargados (unicos con fecha de descarga).
        $hoyPC = (Get-Date).Date
        $cargados = @($lista | Where-Object { ($_.status -match '^Descargado') -or (($_.status -match '^(Cargado|Frontera|Puerto|Liberado|Arribado|Confirmado)') -and $_.fecha -le $hoyPC) })
        $ttv  = @($desc | Where-Object { $null -ne $_.tt } | ForEach-Object { $_.tt })
        $conDesc = @($desc | Where-Object { $null -ne $_.faltante })
        $micV = PC-Sum $conDesc 'mic'; $desV = PC-Sum $conDesc 'desc'
        $anios = @($cargados | Select-Object -ExpandProperty anio -Unique | Sort-Object)
        $porAnio = [ordered]@{}
        foreach ($a in $anios) {
            $da = @($cargados | Where-Object { $_.anio -eq $a }); $cd = @($da | Where-Object { $null -ne $_.faltante })
            $m = PC-Sum $cd 'mic'; $d = PC-Sum $cd 'desc'; $cajas = PC-Sum $da 'mic'
            $porAnio["$a"] = [ordered]@{
                camiones = $da.Count; cajas = [math]::Round($cajas, 0)
                cajasPorCamion = $(if ($da.Count) { [math]::Round($cajas / $da.Count, 0) } else { 0 })
                ttMediana = (PC-Mediana @($da | Where-Object { $null -ne $_.tt } | ForEach-Object { $_.tt }))
                faltante = [math]::Round($m - $d, 0); faltantePct = $(if ($m) { [math]::Round(($m - $d) / $m * 100, 2) } else { 0 })
                eventos = @($cd | Where-Object { $_.faltante -ge $PC_FALTANTE_MIN }).Count
                mensualCajas = @(1..12 | ForEach-Object { $mm = $_; [math]::Round((PC-Sum @($da | Where-Object { $_.mes -eq $mm }) 'mic'), 0) })
                mensualCamiones = @(1..12 | ForEach-Object { $mm = $_; @($da | Where-Object { $_.mes -eq $mm }).Count })
            }
        }
        $ytd = $null
        if ($anios.Count -ge 1) {
            $aMax = $anios[-1]
            $ult = ($cargados | Where-Object { $_.anio -eq $aMax } | Sort-Object fecha | Select-Object -Last 1)
            $cur = @($cargados | Where-Object { $_.anio -eq $aMax }); $prev = @($cargados | Where-Object { $_.anio -eq ($aMax - 1) -and $_.doy -le $hoyPC.DayOfYear })
            $curDesc = @($cur | Where-Object { $_.status -match '^Descargado' })
            # corte = hoy (el Plan viene de Aloha en vivo); ultimaCarga = ultima fecha de carga contada
            $ytd = [ordered]@{ anio = $aMax; corte = $hoyPC.ToString('yyyy-MM-dd'); camiones = $cur.Count; cajas = [math]::Round((PC-Sum $cur 'mic'), 0)
                               descargados = $curDesc.Count; enCamino = ($cur.Count - $curDesc.Count)
                               ultimaCarga = $(if ($ult) { $ult.fecha.ToString('yyyy-MM-dd') } else { $null })
                               anioPrev = ($aMax - 1); camionesPrev = $prev.Count; cajasPrev = [math]::Round((PC-Sum $prev 'mic'), 0) }
        }
        $semanal = @($desc | Group-Object viernes | Sort-Object Name | ForEach-Object {
            [ordered]@{ fecha = $_.Name; camiones = $_.Count; cajas = [math]::Round((PC-Sum $_.Group 'mic'), 0) } })
        # Ficha del productor (fuentes\productores.xlsx, hoja 'productores', leida en el paso 3 en $almarFichas /
        # $almarAliases): se cuelga de cada productor del Plan por nombre canonico o alias, para abrirla desde la
        # tabla de productores de index_paraguay_bolivia.html (los de Brasil ya la tienen en el ranking de cargas 2026). [15/09/2026]
        function PC-Ficha { param([string]$n)
            if (-not $n -or $null -eq $almarFichas) { return $null }
            $k = $n.ToLower().Trim()
            if ($null -ne $almarAliases -and $almarAliases.ContainsKey($k)) { $k = ([string]$almarAliases[$k]).ToLower().Trim() }
            if ($almarFichas.ContainsKey($k)) { return $almarFichas[$k] }
            return $null
        }
        $productores = @()
        foreach ($g in ($cargados | Group-Object key)) {
            $cd = @($g.Group | Where-Object { $null -ne $_.faltante })
            $m = PC-Sum $cd 'mic'; $d = PC-Sum $cd 'desc'; $cajas = PC-Sum $g.Group 'mic'
            $pa = [ordered]@{}; foreach ($a in $anios) { $pa["$a"] = @($g.Group | Where-Object { $_.anio -eq $a }).Count }
            $pm = [ordered]@{}; foreach ($a in $anios) { $pm["$a"] = @(1..12 | ForEach-Object { $mm = $_; @($g.Group | Where-Object { $_.anio -eq $a -and $_.mes -eq $mm }).Count }) }   # camiones por mes (09/09/2026, tabla productor x mes)
            $ordF = @($g.Group | Sort-Object fecha)
            $frP = ($g.Group | Group-Object frontera | Sort-Object Count -Descending | Select-Object -First 1).Name
            $trP = ($g.Group | Where-Object { $_.transportista -ne 'sin dato' } | Group-Object transportista | Sort-Object Count -Descending | Select-Object -First 1).Name
            $productores += [ordered]@{
                nombre = $nombre[$g.Name]; camiones = $g.Count; cajas = [math]::Round($cajas, 0)
                cajasPorCamion = [math]::Round($cajas / $g.Count, 0); porAnio = $pa; porMes = $pm
                ttMediana = (PC-Mediana @($g.Group | Where-Object { $null -ne $_.tt } | ForEach-Object { $_.tt }))
                faltante = [math]::Round($m - $d, 0); faltantePct = $(if ($m) { [math]::Round(($m - $d) / $m * 100, 2) } else { $null })
                eventos = @($cd | Where-Object { $_.faltante -ge $PC_FALTANTE_MIN }).Count; conDesc = $cd.Count
                primera = $ordF[0].fecha.ToString('yyyy-MM-dd'); ultima = $ordF[-1].fecha.ToString('yyyy-MM-dd')
                frontera = $frP; transportista = $(if ($trP) { $trP } else { 'sin dato' })
                precio = (PC-PrecioInfo $g.Group)
                ficha = (PC-Ficha $nombre[$g.Name])
                ult4sem = @($g.Group | Where-Object { $_.fecha -ge $hoyPC.AddDays(-28) }).Count   # camiones cargados en las ultimas 4 semanas contadas desde hoy (estado del ranking) [15/09/2026, hoy desde 07/10/2026]
            }
        }
        $productores = @($productores | Sort-Object @{Expression={ $_.camiones };Descending=$true}, @{Expression={ $_.nombre }})
        $fronteras = @()
        foreach ($g in ($desc | Group-Object frontera | Sort-Object Count -Descending)) {
            $t = @($g.Group | Where-Object { $null -ne $_.tt } | ForEach-Object { $_.tt })
            $pa = [ordered]@{}; foreach ($a in $anios) { $pa["$a"] = @($g.Group | Where-Object { $_.anio -eq $a }).Count }
            $fronteras += [ordered]@{ nombre = $g.Name; camiones = $g.Count; ttMediana = (PC-Mediana $t); ttP90 = (PC-P90 $t)
                                      ttProm = $(if ($t.Count) { [math]::Round(($t | Measure-Object -Average).Average, 1) } else { $null }); porAnio = $pa }
        }
        $transportistas = @()
        foreach ($g in ($desc | Group-Object transportista | Sort-Object Count -Descending)) {
            $cd = @($g.Group | Where-Object { $null -ne $_.faltante })
            $m = PC-Sum $cd 'mic'; $d = PC-Sum $cd 'desc'
            $t = @($g.Group | Where-Object { $null -ne $_.tt } | ForEach-Object { $_.tt })
            $transportistas += [ordered]@{ nombre = $g.Name; camiones = $g.Count; ttMediana = (PC-Mediana $t); ttP90 = (PC-P90 $t)
                faltante = [math]::Round($m - $d, 0); faltantePct = $(if ($m) { [math]::Round(($m - $d) / $m * 100, 2) } else { $null })
                eventos = @($cd | Where-Object { $_.faltante -ge $PC_FALTANTE_MIN }).Count
                ultima = (@($g.Group | Sort-Object fecha)[-1]).fecha.ToString('yyyy-MM-dd') }
        }
        $enCamino = @($lista | Where-Object { $_.status -match '^(Cargado|Frontera|Puerto|Liberado|Arribado|Confirmado)' } | Sort-Object fecha | ForEach-Object {
            [ordered]@{ status = $_.status; productor = $nombre[$_.key]; fecha = $_.fecha.ToString('yyyy-MM-dd'); cajas = $_.mic
                        transportista = $_.transportista; frontera = $_.frontera
                        descPrevista = $(if ($_.fechaDesc) { $_.fechaDesc.ToString('yyyy-MM-dd') } else { $null }) } })
        $programados = @($lista | Where-Object { $_.status -match '^Solicitado' } | Sort-Object fecha | ForEach-Object {
            [ordered]@{ productor = $nombre[$_.key]; fecha = $_.fecha.ToString('yyyy-MM-dd'); cajas = $_.mic } })
        # Lista camion por camion para la tabla "Plan de Cargas" del resumen ejecutivo de index_brasil.html
        # [17/09/2026]: todo lo pendiente + lo cargado en los ultimos 60 dias, tope 150. Si Aloha esta
        # configurado, el dashboard prefiere CEPEA_DATA.plan_cargas.cargas (paso 3b) y esto queda de respaldo.
        function PC-Limpio { param([string]$s) if ($null -eq $s -or $PC_SIN -contains $s.Trim().ToLower()) { return '' }; return $s.Trim() }   # 'xx', '-', '0', vacio -> ''
        $pcDesdeLista = (Get-Date).Date.AddDays(-60)
        $listaCamiones = @($lista | Where-Object { ($_.status -notmatch '^Descargado') -or ($_.fecha -ge $pcDesdeLista) } | Sort-Object fecha -Descending | Select-Object -First 150 | ForEach-Object {
            [ordered]@{ status = $_.status; productor = $nombre[$_.key]; carpeta = (PC-Limpio $_.carpeta); factura = (PC-Limpio $_.factura)
                        fecha = $_.fecha.ToString('yyyy-MM-dd'); frontera = $_.frontera
                        fechaDesc = $(if ($_.fechaDesc) { $_.fechaDesc.ToString('yyyy-MM-dd') } else { $null })
                        mic = $_.mic; desc = $_.desc; transportista = $_.transportista; placa = (PC-Limpio $_.placa) } })
        $conP = @($desc | Where-Object { $null -ne $_.precio })
        $anioP = $null; if ($conP.Count) { $anioP = ($conP | Measure-Object anio -Maximum).Maximum }
        $precioResumen = PC-PrecioInfo $desc
        if ($precioResumen) {
            $precioResumen['anioMax'] = $anioP
            $precioResumen['camionesAnio'] = @($desc | Where-Object { $_.anio -eq $anioP }).Count
            $precioResumen['conPrecio'] = $conP.Count
        }
        $ordD = @($desc | Sort-Object fecha)
        return [ordered]@{
            camiones = $desc.Count; cajas = [math]::Round((PC-Sum $desc 'mic'), 0)
            primera = $(if ($desc.Count) { $ordD[0].fecha.ToString('yyyy-MM-dd') } else { $null })
            ultima  = $(if ($desc.Count) { $ordD[-1].fecha.ToString('yyyy-MM-dd') } else { $null })
            ttMediana = (PC-Mediana $ttv); ttP90 = (PC-P90 $ttv); ttValidos = $ttv.Count
            faltante = [math]::Round($micV - $desV, 0); faltantePct = $(if ($micV) { [math]::Round(($micV - $desV) / $micV * 100, 2) } else { 0 })
            eventos = @($conDesc | Where-Object { $_.faltante -ge $PC_FALTANTE_MIN }).Count; conDesc = $conDesc.Count
            descInvalidos = @($desc | Where-Object { $_.descInvalido }).Count
            ttDescartados = @($desc | Where-Object { $null -eq $_.tt }).Count
            anios = @($anios | ForEach-Object { "$_" }); porAnio = $porAnio; ytd = $ytd; semanal = $semanal
            productores = $productores; fronteras = $fronteras; transportistas = $transportistas
            enCamino = $enCamino; programados = $programados; lista = $listaCamiones; precioResumen = $precioResumen
        }
    }

    $origenes  = @($ops | Select-Object -ExpandProperty origen -Unique | Sort-Object)
    $porOrigen = [ordered]@{}
    foreach ($o in $origenes) { $porOrigen[$o] = PC-Resumen @($ops | Where-Object { $_.origen -eq $o }) }
    $descTot = @($ops | Where-Object { $_.status -match '^Descargado' })
    $planCargas = [ordered]@{
        generado     = (Get-Date).ToString('yyyy-MM-dd HH:mm')
        archivo      = $pcFile.Name
        archivoFecha = $pcFile.LastWriteTime.ToString('yyyy-MM-dd HH:mm')
        archivoDias  = [int][math]::Round(((Get-Date) - $pcFile.LastWriteTime).TotalDays, 0)
        filas        = ($pcFilas.Count - $hdrIdx - 1)
        camionesBanana = $ops.Count; descargados = $descTot.Count
        fichasArchivo = 'fuentes\productores.xlsx'; nFichas = $(if ($almarFichas) { $almarFichas.Count } else { 0 })   # fichas colgadas por productor (PC-Ficha) [15/09/2026]
        excluidos    = $exc
        reglas       = @(
            'Un camion por fila. Solo banana: se excluyen por productor "Varios", "Bahia + Exoticos" y "Exoticos PY" (sandia, uva, melon, mango, papaya).',
            'Eje de tiempo = Fecha de Carga (la de descarga solo existe desde may/2025).',
            "Transito (TT) = dias de carga a descarga; se descartan valores fuera de $PC_TT_MIN-$PC_TT_MAX.",
            "Cajas descargadas validas solo entre $([int]($PC_DESC_MIN*100))% y $([int]($PC_DESC_MAX*100))% del MIC (la columna a veces trae un numero de secuencia).",
            "Faltante = MIC - descargadas. Un evento es un camion con $PC_FALTANTE_MIN o mas cajas de menos.",
            'Origen: productor "Paraguay *" o "* PY" = Paraguay; "Bolivia *" = Bolivia; frontera Salto = Paraguay; el resto Brasil (Bahia y Nordeste incluidos).'
        )
        origenes  = $origenes
        porOrigen = $porOrigen
        precios   = [ordered]@{ fuente = 'fuentes\cargas 2026.xlsx (paso 3)'; registros = @($almarRecords).Count; descartados = $pcPreciosRaros; maxValido = $PC_PRECIO_MAX; cruzados = @($pcMatches.Values); sinCruzar = @($pcSinMatch.Values) }
    }
    $pcJson = $planCargas | ConvertTo-Json -Depth 12 -Compress
    Set-Content -Path (Join-Path $fuentes "plan_cargas.json") -Value $pcJson -Encoding UTF8
    $resumenOr = ($origenes | ForEach-Object { "$_=$($porOrigen[$_].camiones)" }) -join ' '
    Write-Host "    sidecar: fuentes\plan_cargas.json ($($descTot.Count) camiones banana descargados: $resumenOr | excluidos: $($exc.cancelados) cancelados, $($exc.otrasFrutas) otras frutas, $($exc.noCamion) no-camion, $($exc.sinFecha) sin fecha)" -ForegroundColor Green
    Write-Host "    precios: $($pcMatches.Count) nombres cruzados con el Plan, $($pcSinMatch.Count) sin cruzar ($((@($pcSinMatch.Values) | ForEach-Object { $_.nombre }) -join ', ')), $pcPreciosRaros precios descartados (> R$ $PC_PRECIO_MAX)" -ForegroundColor Green
    foreach ($tgt in @($pcHtmlBR, $pcHtmlPY)) {
        if (-not (Test-Path $tgt)) { Write-Host "    (aviso) falta $(Split-Path $tgt -Leaf)" -ForegroundColor DarkYellow; continue }
        $hTxt = Get-Content $tgt -Raw -Encoding UTF8
        $patC = '/\*__CARGAS_JSON__\*/.*?/\*__END_CARGAS__\*/'
        $nC = ([regex]::Matches($hTxt, $patC, 'Singleline')).Count
        if ($nC -ne 1) { Write-Host "    (skip) $(Split-Path $tgt -Leaf): esperaba 1 par de marcadores CARGAS, hay $nC" -ForegroundColor Red; continue }
        $repC = '/*__CARGAS_JSON__*/' + $pcJson + '/*__END_CARGAS__*/'
        Set-Content -Path $tgt -Value ([regex]::Replace($hTxt, $patC, { param($m) $repC }, 'Singleline')) -Encoding UTF8 -NoNewline
        Write-Host "    OK $(Split-Path $tgt -Leaf)" -ForegroundColor Green
    }
  } catch {
    Add-Falla -Paso 'Plan de cargas (planilla)' -Detalle $_.Exception.Message
  }
}

# ==========================================================================
# 5h2) Historico de cargas 2019-2026 y semaforo de productores (index_brasil)  [12/10/2026]
#   plan_compras\historico_cargas.ps1 une el Excel historico de Gonzalo (copia sin choferes, cargas 2019-2023) con el
#   export de la API (2024 en adelante) y deja fuentes\historico_cargas.json: por año, referencia por semana de descarga,
#   trayectoria y semaforo por productor, lag y tasa de cancelacion por productor. Aca se inyecta en index_brasil.html
#   entre /*__PRODUCTORES_JSON__*/ y /*__END_PRODUCTORES__*/ (seccion "Productores 2019-2026"); generar_datos (5j) lo
#   lee para el plan (lag por productor, margen por cancelaciones) y los mensajes (referencia historica de la semana).
#   Gonzalo 12/10: "vamos por todas y ayudate con la otra ventana".
# ==========================================================================
Write-Host "[5h2] Historico de cargas 2019-2026 (productores, semaforo, referencia semanal)..." -ForegroundColor Cyan
try {
    $histScript = Join-Path $base 'plan_compras\historico_cargas.ps1'
    $histJson = Join-Path $fuentes 'historico_cargas.json'
    if (-not (Test-Path $histScript)) { throw "falta $histScript" }
    & $histScript
    if (-not (Test-Path $histJson)) { throw 'historico_cargas.ps1 no dejo fuentes\historico_cargas.json' }
    $hJ = [IO.File]::ReadAllText($histJson, [Text.Encoding]::UTF8).Trim()
    $tgtH = Join-Path $base 'index_brasil.html'
    $hTxt = Get-Content $tgtH -Raw -Encoding UTF8
    $patH = '/\*__PRODUCTORES_JSON__\*/.*?/\*__END_PRODUCTORES__\*/'
    $nH = ([regex]::Matches($hTxt, $patH, 'Singleline')).Count
    if ($nH -ne 1) { Write-Host "    (skip) index_brasil.html: esperaba 1 par de marcadores PRODUCTORES, hay $nH" -ForegroundColor Red }
    else {
        $repH = '/*__PRODUCTORES_JSON__*/' + $hJ + '/*__END_PRODUCTORES__*/'
        Set-Content -Path $tgtH -Value ([regex]::Replace($hTxt, $patH, { param($m) $repH }, 'Singleline')) -Encoding UTF8 -NoNewline
        Write-Host "    OK index_brasil.html (seccion Productores 2019-2026)" -ForegroundColor Green
    }
} catch { Add-Falla -Paso 'Historico de cargas (5h2)' -Detalle $_.Exception.Message; Write-Host "    5h2 FALLO: $($_.Exception.Message)" -ForegroundColor Red }
# ==========================================================================
# 5i) Saldo por dia y plan de cargas semanal (index_cargas.html)  [15/09/2026]
#
# Fuente: fuentes\plan_semanal\plan_semanal.xlsx, llenada A MANO con la foto
# diaria del plan de camaras de maduracion y el master del Plan de Cargas:
#   - parametros : ventas_semana (plan de ventas BR+PY+BO, lun-sab), cajas por
#                  camion, transitos por origen, dias descarga->gas, dias de
#                  camara (gas->venta), cubiculos gasificados por dia.
#   - camaras    : una fila por cubiculo de la foto (foto, cub, cam, origen,
#                  cantidad, dia_gas, dia_venta). Se usa SOLO la foto mas nueva.
#   - en_camino  : camiones llegados sin gas, en ruta, programados o
#                  solicitados (origen, cajas, estado, fecha_carga,
#                  fecha_llegada, confirmado). confirmado=0 se muestra aparte.
# + fuentes\stock\stock_diario.xlsx (Stock kg del ERP por origen y dia).
# Sin Excel COM: Read-XlsxHoja (definida en 5g).
#
# Calculo, por dia de venta (lunes a sabado, desde el dia de la foto):
#   venta plan = ventas_semana / dias_venta (el dia de la foto se descuenta la
#   parte ya vendida); oferta = gasificado (foto, por DIA SEM) + llegado sin
#   gas + en camino (cola de gasificacion a gas_por_dia cubiculos por dia,
#   venta = gas + camara); saldo acumulado; camiones a cargar = lo que falta
#   dividido cajas_camion; fecha de carga = venta - camara - desc_gas -
#   transito - aduana, por origen.
# Sidecar fuentes\plan_semanal.json; marcadores /*__PLAN_JSON__*/ ... /*__END_PLAN__*/.
# ==========================================================================
Write-Host "[5i] Saldo por dia y plan de cargas..." -ForegroundColor Cyan
$psXlsx  = Join-Path $fuentes "plan_semanal\plan_semanal.xlsx"
$psStock = Join-Path $fuentes "stock\stock_diario.xlsx"
$psHtml  = Join-Path $base "index_cargas.html"

if (-not (Test-Path $psXlsx)) {
    Write-Host "    (skip) falta fuentes\plan_semanal\plan_semanal.xlsx" -ForegroundColor DarkYellow
} else {
  try {
    $inv = [Globalization.CultureInfo]::InvariantCulture
    function PsFecha { param($v)
        if ($null -eq $v) { return $null }
        $s = ([string]$v).Trim(); if (-not $s) { return $null }
        $d = 0.0
        if ($s -match '^\d+(\.\d+)?$' -and [double]::TryParse($s, [Globalization.NumberStyles]::Float, $inv, [ref]$d)) { return [DateTime]::FromOADate($d).Date }
        foreach ($f in @('yyyy-MM-dd','dd/MM/yyyy','d/M/yyyy','dd-MM-yy','dd-MM-yyyy','yyyy-MM-dd HH:mm')) {
            $o = [DateTime]::MinValue
            if ([DateTime]::TryParseExact($s, $f, $inv, [Globalization.DateTimeStyles]::None, [ref]$o)) { return $o.Date }
        }
        return $null
    }
    function PsNum { param($v)
        $s = ([string]$v).Trim() -replace ',', '.'
        $d = 0.0
        if ($s -and [double]::TryParse($s, [Globalization.NumberStyles]::Float, $inv, [ref]$d)) { return $d }
        return $null
    }
    function PsTabla { param($filas)
        # filas crudas de Read-XlsxHoja -> hashtables por nombre de columna (encabezado en la fila 1)
        $out = @(); if (-not $filas -or $filas.Count -lt 2) { return $out }
        $h = @(@($filas[0]) | ForEach-Object { ([string]$_).Trim() })
        for ($i = 1; $i -lt $filas.Count; $i++) {
            $f = @($filas[$i]); $o = @{}; $vacia = $true
            for ($j = 0; $j -lt $h.Count; $j++) {
                if (-not $h[$j]) { continue }
                $v = if ($j -lt $f.Count) { [string]$f[$j] } else { '' }
                $o[$h[$j]] = $v; if ($v.Trim()) { $vacia = $false }
            }
            if (-not $vacia) { $out += ,$o }
        }
        return $out
    }
    function PsYmd { param($d) if ($d) { $d.ToString('yyyy-MM-dd') } else { $null } }
    function PsLlegada { param($v)
        # Excel convierte '05/09' en fecha: si viene serial, mostrar dd/MM; si es texto ('04/09 y 05/09'), dejarlo
        $s = ([string]$v).Trim(); if ($s -match '^\d+(\.\d+)?$') { $f = PsFecha $s; if ($f) { return $f.ToString('dd/MM') } }; return $s
    }

    # ---- parametros (con defaults por si falta alguno) ----
    $P = @{ ventas_semana=16000; dias_venta=6; cajas_camion=1250; tr_BR=3; tr_PY=4; tr_BO=6; ad_BR=2; ad_PY=1; ad_BO=1
            desc_gas=2; camara=5; gas_por_dia=2; foto_fraccion_vendida=0.5; horizonte_dias=21; mix_BR=0.65; mix_PY=0.30; mix_BO=0.05 }
    foreach ($row in @(PsTabla (Read-XlsxHoja -Path $psXlsx -Hoja 'parametros'))) {
        $k = ([string]$row['parametro']).Trim(); $v = PsNum $row['valor']
        if ($k -and $null -ne $v) { $P[$k] = $v }
    }
    if ($P.dias_venta -le 0) { $P.dias_venta = 6 }
    if ($P.gas_por_dia -lt 1) { $P.gas_por_dia = 1 }
    $ventaDia = $P.ventas_semana / $P.dias_venta

    # ---- camaras: solo la foto mas nueva ----
    $cam = @()
    foreach ($r in @(PsTabla (Read-XlsxHoja -Path $psXlsx -Hoja 'camaras'))) {
        $fo = PsFecha $r['foto']; $q = PsNum $r['cantidad']
        if (-not $fo -or $null -eq $q) { continue }
        $cam += [PSCustomObject]@{ foto=$fo; cub=([string]$r['cub']).Trim(); cam=([string]$r['cam']).Trim(); origen=([string]$r['origen']).Trim().ToUpper()
            cantidad=[int][math]::Round($q); gas=(PsFecha $r['dia_gas']); venta=(PsFecha $r['dia_venta']); llegada=(PsLlegada $r['llegada']); nota=([string]$r['nota']).Trim() }
    }
    if ($cam.Count -eq 0) { throw "la hoja 'camaras' no tiene filas con foto y cantidad" }
    $fotoFecha = ($cam | Sort-Object foto -Descending | Select-Object -First 1).foto
    $camHoy = @($cam | Where-Object { $_.foto -eq $fotoFecha })
    $fotosHist = @($cam | ForEach-Object { PsYmd $_.foto } | Sort-Object -Unique)

    # ---- cola de gasificacion: lo de la foto sin dia de venta + en_camino ----
    $cola = @()
    foreach ($c in $camHoy) {
        if ($c.venta) { continue }
        $cola += [PSCustomObject]@{ origen=$c.origen; cajas=$c.cantidad; estado='llegado'; disp=$fotoFecha.AddDays(1); carga=$null; llegada=$null; confirmado=1
            desc=("CUB " + $c.cub + " camion " + $c.cam + " (foto, sin gas)") }
    }
    $manualCola = @()
    foreach ($r in @(PsTabla (Read-XlsxHoja -Path $psXlsx -Hoja 'en_camino'))) {
        $q = PsNum $r['cajas']; if ($null -eq $q -or $q -le 0) { continue }
        $orig = ([string]$r['origen']).Trim().ToUpper()
        $est = ([string]$r['estado']).Trim().ToLower(); if (-not $est) { $est = 'en_camino' }
        $carga = PsFecha $r['fecha_carga']; $lleg = PsFecha $r['fecha_llegada']
        if (-not $lleg) {
            if ($carga) {
                $tr = $P["tr_$orig"]; $ad = $P["ad_$orig"]
                if ($null -eq $tr) { $tr = 3 }; if ($null -eq $ad) { $ad = 1 }
                $lleg = $carga.AddDays($tr + $ad)
            } else { $lleg = $fotoFecha }
        }
        $conf = PsNum $r['confirmado']; $conf = if ($null -eq $conf) { 1 } else { [int]$conf }
        $disp = $lleg.AddDays($P.desc_gas); if ($disp -lt $fotoFecha.AddDays(1)) { $disp = $fotoFecha.AddDays(1) }
        $manualCola += [PSCustomObject]@{ origen=$orig; cajas=[int][math]::Round($q); estado=$est; disp=$disp; carga=$carga; llegada=$lleg; confirmado=$conf; desc=([string]$r['nota']).Trim() }
    }
    # ---- en camino / programados: desde el Plan de Cargas (paso 5h, $ops) cuando existe. [18/09/2026]
    #      Antes salia todo de la hoja en_camino, copiada a mano del master: habia tres fuentes distintas de
    #      "que viene en camino" (esta hoja, el Plan de cargas de index_brasil y la tabla camion por camion).
    #      Ahora la hoja solo aporta lo que el plan no sabe: filas con estado 'llegado' (en deposito sin gas,
    #      fuera de la foto). Si el plan no se pudo leer en esta corrida, se usa la hoja entera como antes.
    $planCola = @()
    $opsPlan = @(); try { if (Get-Variable ops -ErrorAction SilentlyContinue) { $opsPlan = @($ops) } } catch {}
    $PS_PLAN_ESTADOS = [ordered]@{ 'Solicitado'='programado'; 'Confirmado'='programado'; 'Cargado'='en_camino'; 'Mar'='en_camino'; 'Puerto'='en_camino'; 'Frontera'='en_camino'; 'Liberado'='en_camino'; 'Arribado'='llegado' }
    $asOfPlan = $fotoFecha; try { if (Get-Variable pcFile -ErrorAction SilentlyContinue) { $asOfPlan = $pcFile.LastWriteTime.Date } } catch {}
    foreach ($o in $opsPlan) {
        $stP = ([string]$o.status).Trim(); $kP = $null
        foreach ($kk in $PS_PLAN_ESTADOS.Keys) { if ($stP -like "$kk*") { $kP = $kk; break } }
        if (-not $kP) { continue }
        $q = $o.mic; if ($null -eq $q -or $q -le 0) { continue }
        $orig = [string]$o.origen; $carga = $o.fecha
        $tr = $P["tr_$orig"]; $ad = $P["ad_$orig"]; if ($null -eq $tr) { $tr = 3 }; if ($null -eq $ad) { $ad = 1 }
        $lleg = if ($o.fechaDesc) { $o.fechaDesc } elseif ($kP -eq 'Arribado') { $fotoFecha } elseif ($carga) { $carga.AddDays($tr + $ad) } else { $fotoFecha }
        # si el plan (fechado el dia que se bajo la planilla) dice que todavia no llego, no pudo haber llegado antes de ese dia
        if ($kP -ne 'Arribado' -and $lleg -le $asOfPlan) { $lleg = $asOfPlan.AddDays(1) }
        $conf = if ($kP -eq 'Solicitado') { 0 } else { 1 }
        $disp = $lleg.AddDays($P.desc_gas); if ($disp -lt $fotoFecha.AddDays(1)) { $disp = $fotoFecha.AddDays(1) }
        $nomP = [string]$o.key; try { if ($nombre -and $nombre.ContainsKey($o.key)) { $nomP = [string]$nombre[$o.key] } } catch {}
        $planCola += [PSCustomObject]@{ origen=$orig; cajas=[int][math]::Round($q); estado=$PS_PLAN_ESTADOS[$kP]; disp=$disp; carga=$carga; llegada=$lleg; confirmado=$conf; desc=("$nomP - $stP (Plan de Cargas)") }
    }
    if ($planCola.Count -gt 0) {
        $cola += @($manualCola | Where-Object { $_.estado -eq 'llegado' })
        $cola += $planCola
        $pcNom = 'planilla'; try { if (Get-Variable pcFile -ErrorAction SilentlyContinue) { $pcNom = "$($pcFile.Name), bajada $($pcFile.LastWriteTime.ToString('dd/MM'))" } } catch {}
        $colaFuente = "Plan de Cargas ($pcNom): $($planCola.Count) camiones en camino o pedidos; de la hoja en_camino solo lo llegado sin gas ($(@($manualCola | Where-Object { $_.estado -eq 'llegado' }).Count))"
    } else {
        $cola += $manualCola
        $colaFuente = 'hoja en_camino de plan_semanal.xlsx (manual): el Plan de Cargas no estaba disponible en esta corrida'
    }
    function PsAsignar { param($items)
        # reparte los cubiculos en dias de gas (gas_por_dia por dia) en orden de disponibilidad; venta = gas + camara (domingo -> lunes)
        $cap = @{}; $out = @()
        foreach ($it in @($items | Sort-Object disp, origen)) {
            $d = $it.disp
            while ($true) {
                $k = $d.ToString('yyyy-MM-dd'); if (-not $cap.ContainsKey($k)) { $cap[$k] = 0 }
                if ($cap[$k] -lt $P.gas_por_dia) { $cap[$k]++; break }
                $d = $d.AddDays(1)
            }
            $v = $d.AddDays($P.camara); if ($v.DayOfWeek -eq 'Sunday') { $v = $v.AddDays(1) }
            $it | Add-Member -NotePropertyName gas -NotePropertyValue $d -Force
            $it | Add-Member -NotePropertyName venta -NotePropertyValue $v -Force
            $out += $it
        }
        return $out
    }
    $colaOk = @(PsAsignar @($cola | Where-Object { $_.confirmado -eq 1 }))
    $colaNo = @(PsAsignar @($cola | Where-Object { $_.confirmado -ne 1 }))

    # ---- saldo por dia ----
    # Regla: lo que sobra un dia pasa al siguiente (la fruta espera en camara);
    # lo que falta NO se acumula (venta perdida). Si todavia se llega a cargar
    # (fecha de carga >= hoy) se "cargan" camiones virtuales hasta cubrir el dia
    # y su sobra sigue; si la fecha ya paso, el dia queda descubierto.
    $dias = @(); $ofAcum = 0.0; $veAcum = 0.0; $carry = 0.0
    $hoyD = (Get-Date).Date
    $lagBR = $P.camara + $P.desc_gas + $P.tr_BR + $P.ad_BR
    $lagPY = $P.camara + $P.desc_gas + $P.tr_PY + $P.ad_PY
    $lagBO = $P.camara + $P.desc_gas + $P.tr_BO + $P.ad_BO
    $lagMin = [math]::Min($lagBR, $lagPY)
    $d = $fotoFecha; $fin = $fotoFecha.AddDays($P.horizonte_dias)
    while ($d -le $fin) {
        if ($d.DayOfWeek -eq 'Sunday') { $d = $d.AddDays(1); continue }
        $vp = $ventaDia; if ($d -eq $fotoFecha) { $vp = $ventaDia * (1 - $P.foto_fraccion_vendida) }
        $gasif = 0; $det = @()
        foreach ($c in $camHoy) {
            if (-not $c.venta) { continue }
            $vv = $c.venta; if ($vv.DayOfWeek -eq 'Sunday') { $vv = $vv.AddDays(1) }; if ($vv -lt $fotoFecha) { $vv = $fotoFecha }
            if ($vv -eq $d) { $gasif += $c.cantidad; $det += ("CUB " + $c.cub + " " + $c.origen + " " + $c.cantidad) }
        }
        $lleg = 0; $enc = 0; $noc = 0
        foreach ($it in $colaOk) {
            if ($it.venta -ne $d) { continue }
            if ($it.estado -eq 'llegado') { $lleg += $it.cajas } else { $enc += $it.cajas }
            $det += ($it.origen + " " + $it.cajas + " " + $it.estado + ", gas " + $it.gas.ToString('dd/MM'))
        }
        foreach ($it in $colaNo) { if ($it.venta -eq $d) { $noc += $it.cajas } }
        $of = $gasif + $lleg + $enc
        $ofAcum += $of; $veAcum += $vp
        $saldoAntes = $carry + $of - $vp
        $aCargar = 0; $planCajas = 0; $descub = 0; $saldo = $saldoAntes
        if ($saldoAntes -lt 0) {
            if ($d.AddDays(-$lagMin) -ge $hoyD) {
                $aCargar = [int][math]::Ceiling(-$saldoAntes / $P.cajas_camion)
                $planCajas = $aCargar * $P.cajas_camion
                $saldo = $saldoAntes + $planCajas
            } else {
                $descub = [int][math]::Round(-$saldoAntes); $saldo = 0
            }
        }
        $carry = $saldo
        $lun = $d.AddDays(-(([int]$d.DayOfWeek + 6) % 7))
        $dias += [PSCustomObject]@{ fecha=(PsYmd $d); dow=[int]$d.DayOfWeek; semana=(PsYmd $lun); ventaPlan=[int][math]::Round($vp)
            gasificado=$gasif; llegado=$lleg; enCamino=$enc; sinConfirmar=$noc; oferta=$of
            ofertaAcum=[int][math]::Round($ofAcum); ventaAcum=[int][math]::Round($veAcum)
            saldoAntes=[int][math]::Round($saldoAntes); saldo=[int][math]::Round($saldo)
            aCargar=$aCargar; planCajas=[int]$planCajas; descubierto=$descub
            cargaBR=(PsYmd $d.AddDays(-$lagBR)); cargaPY=(PsYmd $d.AddDays(-$lagPY)); cargaBO=(PsYmd $d.AddDays(-$lagBO))
            detalle=($det -join ' | ') }
        $d = $d.AddDays(1)
    }

    # ---- por semana de venta ----
    $semanas = @()
    foreach ($g in @($dias | Group-Object semana)) {
        $lunD = [DateTime]::ParseExact($g.Name, 'yyyy-MM-dd', $inv)
        $grp = @($g.Group); $ult = $grp[$grp.Count - 1]
        $semanas += [PSCustomObject]@{ lunes=$g.Name; etiqueta=($lunD.ToString('dd/MM') + ' al ' + $lunD.AddDays(5).ToString('dd/MM'))
            dias=$grp.Count; necesita=[int](($grp | Measure-Object ventaPlan -Sum).Sum)
            gasificado=[int](($grp | Measure-Object gasificado -Sum).Sum); llegado=[int](($grp | Measure-Object llegado -Sum).Sum)
            enCamino=[int](($grp | Measure-Object enCamino -Sum).Sum); sinConfirmar=[int](($grp | Measure-Object sinConfirmar -Sum).Sum)
            saldoFin=$ult.saldo; aCargar=[int](($grp | Measure-Object aCargar -Sum).Sum); descubierto=[int](($grp | Measure-Object descubierto -Sum).Sum) }
    }

    # ---- stock ERP (ultimo dia) ----
    $stock = $null
    if (Test-Path $psStock) {
        $stRows = @()
        foreach ($r in @(PsTabla (Read-XlsxHoja -Path $psStock -Hoja 'stock'))) {
            $f = PsFecha $r['fecha']; if (-not $f) { continue }
            $cj = PsNum $r['stock_cajas']
            if ($null -eq $cj) { $kg = PsNum $r['stock_kg']; $kc = PsNum $r['kg_caja']; if ($kg -and $kc) { $cj = $kg / $kc } }
            if ($null -eq $cj) { continue }
            $stRows += [PSCustomObject]@{ fecha=$f; origen=([string]$r['origen']).Trim(); kg=(PsNum $r['stock_kg']); cajas=[int][math]::Round($cj) }
        }
        if ($stRows.Count) {
            $fmax = ($stRows | Sort-Object fecha -Descending | Select-Object -First 1).fecha
            $ult = @($stRows | Where-Object { $_.fecha -eq $fmax })
            $tot = ($ult | Where-Object { $_.origen -notmatch '^Ecu' } | Measure-Object cajas -Sum).Sum
            if ($null -eq $tot) { $tot = 0 }
            $stock = [ordered]@{ fecha=(PsYmd $fmax); filas=@($ult | ForEach-Object { [ordered]@{ origen=$_.origen; kg=$_.kg; cajas=$_.cajas } })
                totalCamion=[int]$tot; dias=[math]::Round($tot / $ventaDia, 1) }
        }
    } else { Write-Host "    (aviso) falta fuentes\stock\stock_diario.xlsx" -ForegroundColor DarkYellow }

    # ---- ritmo de regimen ----
    $camSem = $P.ventas_semana / $P.cajas_camion
    $ritmo = [ordered]@{ camionesSemana=[math]::Round($camSem, 1); BR=[int][math]::Round($camSem * $P.mix_BR); PY=[int][math]::Round($camSem * $P.mix_PY)
        BOcajasSemana=[int][math]::Round($P.ventas_semana * $P.mix_BO); lagBR=$lagBR; lagPY=$lagPY; lagBO=$lagBO }

    function PsColaOut { param($lst)
        $o = @(); foreach ($x in @($lst)) { $o += [ordered]@{ origen=$x.origen; cajas=$x.cajas; estado=$x.estado; carga=(PsYmd $x.carga); llegada=(PsYmd $x.llegada); gas=(PsYmd $x.gas); venta=(PsYmd $x.venta); desc=$x.desc } }
        return $o
    }
    $camOut = @(); foreach ($x in @($camHoy | Sort-Object { if ($_.venta) { $_.venta } else { [DateTime]::MaxValue } }, cub)) { $camOut += [ordered]@{ cub=$x.cub; cam=$x.cam; origen=$x.origen; cantidad=$x.cantidad; gas=(PsYmd $x.gas); venta=(PsYmd $x.venta); llegada=$x.llegada; nota=$x.nota } }
    $plan = [ordered]@{
        generado   = (Get-Date).ToString('yyyy-MM-dd HH:mm')
        hoy        = (PsYmd $hoyD)
        planilla   = 'fuentes\plan_semanal\plan_semanal.xlsx'
        foto       = (PsYmd $fotoFecha)
        fotosHist  = @($fotosHist)
        params     = $P
        ventaDia   = [int][math]::Round($ventaDia)
        camaras    = @($camOut)
        cola       = @(PsColaOut $colaOk)
        sinConfirmar = @(PsColaOut $colaNo)
        dias       = @($dias)
        semanas    = @($semanas)
        stock      = $stock
        ritmo      = $ritmo
        colaFuente = $colaFuente
    }
    $psJson = $plan | ConvertTo-Json -Depth 8 -Compress
    # ConvertTo-Json (PS 5.1) escribe null donde hay un array vacio: la pagina espera listas
    foreach ($k in @('cola','sinConfirmar','fotosHist','camaras')) { $psJson = $psJson.Replace('"' + $k + '":null', '"' + $k + '":[]') }
    Set-Content -Path (Join-Path $fuentes "plan_semanal.json") -Value $psJson -Encoding UTF8
    $faltan = ($dias | Measure-Object aCargar -Sum).Sum
    $descT = ($dias | Measure-Object descubierto -Sum).Sum
    Write-Host ("    foto " + (PsYmd $fotoFecha) + ": " + $camHoy.Count + " filas de camaras (" + (($camHoy | Measure-Object cantidad -Sum).Sum) + " cajas), cola " + $colaOk.Count + " confirmados + " + $colaNo.Count + " sin confirmar; " + $dias.Count + " dias; a cargar " + $faltan + " camiones, descubierto " + $descT + " cajas") -ForegroundColor Green
    if (Test-Path $psHtml) {
        $hTxt = Get-Content $psHtml -Raw -Encoding UTF8
        $patP = '/\*__PLAN_JSON__\*/.*?/\*__END_PLAN__\*/'
        $nP = ([regex]::Matches($hTxt, $patP, 'Singleline')).Count
        if ($nP -ne 1) { Write-Host "    (skip) index_cargas.html: esperaba 1 par de marcadores PLAN, hay $nP" -ForegroundColor Red }
        else {
            $repP = '/*__PLAN_JSON__*/' + $psJson + '/*__END_PLAN__*/'
            Set-Content -Path $psHtml -Value ([regex]::Replace($hTxt, $patP, { param($m) $repP }, 'Singleline')) -Encoding UTF8 -NoNewline
            Write-Host "    OK index_cargas.html" -ForegroundColor Green
        }
    } else { Write-Host "    (aviso) falta index_cargas.html" -ForegroundColor DarkYellow }
  } catch {
    Add-Falla -Paso 'Plan semanal (saldo por dia)' -Detalle "$($_.Exception.Message) (linea $($_.InvocationInfo.ScriptLineNumber))"
  }
}

# ==========================================================================
# 5j) Plan de compras: plan_compras\generar_datos.ps1  [24/09/2026]
#     Gonzalo pidio que "todo vaya a Uruguay": el generador del simulador corria
#     a mano en la laptop. Ahora corre aca, al final de los paneles, y deja al
#     dia plan_compras\plan_compras.json y plan_compras\simulador.html. Sigue
#     POR FUERA del dashboard (sin boton ni tarjeta) hasta que Gonzalo diga.
#     Lee el .xlsx mas nuevo de fuentes\plan_cargas\ y \otros\ (los que baja 3b
#     desde Aloha, o los subidos por git) y plan_compras\plan_compras.xlsx
#     (conteo, cargas dictadas, ventas: eso sigue viajando por git).
# ==========================================================================
# ==========================================================================
# 5j0) Aloha datos: ventas, stock, camaras y pizarron  [11/10/2026]
#     Gonzalo: "mi cuenta llega a todos, asi que podes ver ventas y los cortes". Lector de SOLO LECTURA hecho por la
#     otra sesion (plan_compras\aloha_datos.ps1, misma config\aloha.json del paso 3b): escribe fuentes\aloha_ventas.json
#     (venta por semana lun-sab y origen), aloha_stock.json (stock actual), aloha_camaras.json (mapa de camaras ZAC+CR
#     por origen) y aloha_pizarron.json (lotes). Sin config sale sin tocar nada. generar_datos (5j) los usa: conteo de
#     camaras automatico y venta real por semana, en vez de las fotos del ERP.
# ==========================================================================
Write-Host "[5j0] Aloha datos (ventas, stock, camaras, pizarron)..." -ForegroundColor Cyan
$alohaDatos = Join-Path $base "plan_compras\aloha_datos.ps1"
if (-not (Test-Path $alohaDatos)) {
    Write-Host "    (skip) no hay plan_compras\aloha_datos.ps1" -ForegroundColor DarkYellow
} else {
    try {
        & $alohaDatos
        if (-not $?) { throw "aloha_datos.ps1 termino con error" }
    } catch {
        Add-Falla -Paso 'Aloha datos (ventas/stock/camaras)' -Detalle "$($_.Exception.Message)"
        Write-Host "    FALLO: $($_.Exception.Message)" -ForegroundColor Red
    }
}
# [12/10/2026] 5j0b) Ventas historicas de Aloha (solo desde el 30/06/2025, antes la API devuelve 0) y cruce venta vs descarga
#     por semana del año (otra ventana): plan_compras\aloha_ventas_historico.ps1 (incremental, solo GET, pide las semanas que
#     faltan + las ultimas 4) deja fuentes\aloha_ventas_historico.json; plan_compras\ventas_vs_descargas.ps1 lo cruza con las
#     cargas (misma lectura que historico_cargas.ps1) y deja fuentes\ventas_vs_descargas.json, que va a index_brasil entre
#     /*__VENTAS_DESC_JSON__*/ y /*__END_VENTAS_DESC__*/ (grafico "Venta vs descarga" de la seccion Productores 2019-2026).
Write-Host "[5j0b] Ventas historicas Aloha y cruce venta vs descarga..." -ForegroundColor Cyan
try {
    $vhScript = Join-Path $base 'plan_compras\aloha_ventas_historico.ps1'
    $vdScript = Join-Path $base 'plan_compras\ventas_vs_descargas.ps1'
    $vdJson = Join-Path $fuentes 'ventas_vs_descargas.json'
    if (Test-Path $vhScript) { & $vhScript; if (-not $?) { throw 'aloha_ventas_historico.ps1 termino con error' } } else { Write-Host "    (skip) no hay plan_compras\aloha_ventas_historico.ps1" -ForegroundColor DarkYellow }
    if (Test-Path $vdScript) { & $vdScript; if (-not $?) { throw 'ventas_vs_descargas.ps1 termino con error' } } else { Write-Host "    (skip) no hay plan_compras\ventas_vs_descargas.ps1" -ForegroundColor DarkYellow }
    if (Test-Path $vdJson) {
        $vJ = [IO.File]::ReadAllText($vdJson, [Text.Encoding]::UTF8).Trim()
        $tgtV = Join-Path $base 'index_brasil.html'
        $vTxt = Get-Content $tgtV -Raw -Encoding UTF8
        $patV = '/\*__VENTAS_DESC_JSON__\*/.*?/\*__END_VENTAS_DESC__\*/'
        $nV = ([regex]::Matches($vTxt, $patV, 'Singleline')).Count
        if ($nV -ne 1) { Write-Host "    (skip) index_brasil.html: esperaba 1 par de marcadores VENTAS_DESC, hay $nV" -ForegroundColor Red }
        else {
            $repV = '/*__VENTAS_DESC_JSON__*/' + $vJ + '/*__END_VENTAS_DESC__*/'
            Set-Content -Path $tgtV -Value ([regex]::Replace($vTxt, $patV, { param($m) $repV }, 'Singleline')) -Encoding UTF8 -NoNewline
            Write-Host "    OK index_brasil.html (grafico venta vs descarga)" -ForegroundColor Green
        }
    } else { Write-Host "    (aviso) sin fuentes\ventas_vs_descargas.json" -ForegroundColor DarkYellow }
    # [12/10/2026] cambios 5 y 6: descartes por semana (aloha_ventas_historico.json) y FIFO del pizarron (aloha_pizarron.json >
    # fifo) a index_brasil, bloques VENTAS_HIST y FIFO (tarjetas "Descartes por semana y origen" y "Pizarron - lotes con mas de
    # 14 dias de frio" de la seccion Productores 2019-2026).
    $inyecciones = @(
        @{ nombre = 'VENTAS_HIST'; json = (Join-Path $fuentes 'aloha_ventas_historico.json'); sub = $null }
        # [12/10/2026] la tarjeta FIFO del pizarron se saco a pedido de Gonzalo ('saca esto'); los datos siguen en aloha_pizarron.json > fifo
    )
    $tgtV = Join-Path $base 'index_brasil.html'
    foreach ($iy in $inyecciones) {
        if (-not (Test-Path $iy.json)) { Write-Host "    (aviso) sin $(Split-Path $iy.json -Leaf)" -ForegroundColor DarkYellow; continue }
        $raw = [IO.File]::ReadAllText($iy.json, [Text.Encoding]::UTF8).Trim()
        if ($iy.sub) {
            $obj = $raw | ConvertFrom-Json
            if (-not ($obj.PSObject.Properties.Name -contains $iy.sub)) { Write-Host "    (aviso) $(Split-Path $iy.json -Leaf) sin clave $($iy.sub)" -ForegroundColor DarkYellow; continue }
            $raw = ([ordered]@{ generado = [string]$obj.generado; ($iy.sub) = $obj.($iy.sub) } | ConvertTo-Json -Depth 10 -Compress)
        }
        $vTxt = Get-Content $tgtV -Raw -Encoding UTF8
        $patI = '/\*__' + $iy.nombre + '_JSON__\*/.*?/\*__END_' + $iy.nombre + '__\*/'
        $nI = ([regex]::Matches($vTxt, $patI, 'Singleline')).Count
        if ($nI -ne 1) { Write-Host "    (skip) index_brasil.html: esperaba 1 par de marcadores $($iy.nombre), hay $nI" -ForegroundColor Red; continue }
        $repI = '/*__' + $iy.nombre + '_JSON__*/' + $raw + '/*__END_' + $iy.nombre + '__*/'
        Set-Content -Path $tgtV -Value ([regex]::Replace($vTxt, $patI, { param($m) $repI }, 'Singleline')) -Encoding UTF8 -NoNewline
        Write-Host "    OK index_brasil.html (bloque $($iy.nombre))" -ForegroundColor Green
    }
} catch { Add-Falla -Paso 'Ventas historicas / venta vs descarga (5j0b)' -Detalle $_.Exception.Message; Write-Host "    5j0b FALLO: $($_.Exception.Message)" -ForegroundColor Red }Write-Host "[5j] Plan de compras (plan_compras\generar_datos.ps1)..." -ForegroundColor Cyan
$genPC = Join-Path $base "plan_compras\generar_datos.ps1"
if (-not (Test-Path $genPC)) {
    Write-Host "    (skip) no hay plan_compras\generar_datos.ps1" -ForegroundColor DarkYellow
} else {
    try {
        & $genPC
        if (-not $?) { throw "generar_datos.ps1 termino con error" }
    } catch {
        Add-Falla -Paso 'Plan de compras (generar_datos)' -Detalle "$($_.Exception.Message) (linea $($_.InvocationInfo.ScriptLineNumber))"
        Write-Host "    FALLO: $($_.Exception.Message)" -ForegroundColor Red
    }
}

# ==========================================================================
# 5e) Portada (inicio.html)  [04/09/2026]
#     Indice de todos los paneles con su estado de actualizacion. Las paginas
#     eran archivos sueltos que habia que abrir por nombre; esto las junta y
#     ademas marca en rojo la que quedo vieja (hoy: Ecuador, Tridge bloqueado).
# ==========================================================================
Write-Host "[5e] Portada..." -ForegroundColor Cyan
$inicioHtml = Join-Path $base "inicio.html"

$panelesDef = @(
    @{ f='index_brasil.html';           t='Brasil — detalle';            d='Semaforo de compra, Cepea, clima, plan de cargas con ranking y fichas, y Almar vs competencia en aduana.'; ico='🇧🇷' },
    @{ f='index_paraguay_bolivia.html'; t='Paraguay y Bolivia';          d='Precio mayorista Carape, plan de cargas Paraguay y aduana Penta: Almar, mercado y competidores en Paraguay y Bolivia, mas indicadores de los 4 origenes, y Almar vs competencia en aduana por origen.'; ico='🇵🇾' },
    @{ f='index_ecuador.html';          t='Ecuador FOB';                 d='Precio FOB de exportacion de Ecuador.'; ico='🇪🇨' },
    @{ f='index_mercado.html';          t='Mercado UY multi-origen';     d='Quien importa que, de donde y cuanto. Datos de aduana.'; ico='🌎' },
    @{ f='index_proyeccion.html';       t='Proyeccion a fin de ano';     d='Precio y volumen proyectados hasta diciembre.'; ico='🔭' },
    @{ f='index_comparativo_anual.html';t='Comparativo anual';           d='Ano contra ano: curvas, salto de un mes al siguiente, el mes en curso semana a semana e invierno.'; ico='📊' },
    @{ f='index_recepcion.html';        t='Ficha de recepcion';         d='Cargar un camion parado al lado: corte, mediciones. Arma el WhatsApp y la fila del Excel.'; ico='📝' },
    @{ f='index_calidad.html';          t='Calidad y vida verde';       d='Cuanto aguanta cada lote y que lo explica. Se llena a mano en fuentes\calidad_lotes.xlsx.'; ico='🌱' },
    @{ f='index_cargas.html';           t='Saldo por dia y cargas';      d='Cuanta fruta hay por dia de venta, que falta y cuando cargarla. Se llena con la foto del plan de camaras en fuentes\plan_semanal\plan_semanal.xlsx.'; ico='🚚' },
    @{ f='guia_corte\guia_corte_transversal_banana.html'; t='Guia de corte transversal'; d='Control de calidad del dedo al recibir. Imprimible.'; ico='🔪' },
    @{ f='guia_corte\calculadora_punto_optimo.html';      t='Punto optimo de recepcion'; d='Calculadora: llenado, azucar y si aguanta el flete.'; ico='🧮' },
    @{ f='guia_corte\atlas_cortes.html';                  t='Atlas de cortes';           d='Fotos de referencia de cortes sanos y con problemas.'; ico='🖼️' }
)
$paneles = @()
foreach ($pd in $panelesDef) {
    $fp = Join-Path $base $pd.f
    if (-not (Test-Path $fp)) { continue }
    $fi = Get-Item $fp
    $dias = [math]::Round(((Get-Date) - $fi.LastWriteTime).TotalDays, 1)
    # generada = el script LA DEBERIA tocar en cada corrida. index_ecuador va aca
    # aunque hoy falle (Tridge da 403): justamente por eso tiene que salir marcada
    # en rojo como atrasada, y no disfrazada de pagina estatica.
    $auto = $pd.f -in @('index_brasil.html','index_paraguay_bolivia.html',
                        'index_ecuador.html','index_mercado.html','index_proyeccion.html',
                        'index_comparativo_anual.html','index_calidad.html','index_cargas.html')
    $estado = if (-not $auto) { 'estatica' } elseif ($dias -le 8) { 'al dia' } else { 'atrasada' }
    $nota = $null
    # Calidad: hasta juntar los lotes minimos del modelo la pagina no muestra analisis; la portada lo dice. [18/09/2026]
    if ($pd.f -eq 'index_calidad.html' -and (Get-Variable cal -ErrorAction SilentlyContinue) -and $null -ne $cal -and [int]$cal.nConResultado -lt [int]$cal.minLotes) {
        $estado = 'sin datos'; $nota = "$([int]$cal.nConResultado) de $([int]$cal.minLotes) lotes con resultado"
    }
    $paneles += [PSCustomObject]@{
        archivo = ($pd.f -replace '\\','/'); titulo = $pd.t; desc = $pd.d; icono = $pd.ico
        actualizado = $fi.LastWriteTime.ToString('yyyy-MM-dd HH:mm'); dias = $dias
        auto = $auto; estado = $estado; nota = $nota
    }
}
$portada = [ordered]@{
    generado = (Get-Date).ToString('yyyy-MM-dd HH:mm')
    cepea    = [ordered]@{ ultima_semana=$data.ultima_semana; ultimo_precio=$data.ultimo_precio }
    paneles  = $paneles
}
$portadaJson = $portada | ConvertTo-Json -Depth 8 -Compress
Set-Content -Path (Join-Path $fuentes "portada.json") -Value $portadaJson -Encoding UTF8

if (Test-Path $inicioHtml) {
    $iTxt = Get-Content $inicioHtml -Raw -Encoding UTF8
    $patI = '/\*__PORTADA_JSON__\*/.*?/\*__END_PORTADA__\*/'
    $nI = ([regex]::Matches($iTxt, $patI, 'Singleline')).Count
    if ($nI -ne 1) {
        Write-Host "    (skip) inicio.html: esperaba 1 par de marcadores, hay $nI" -ForegroundColor Red
    } else {
        $repI = '/*__PORTADA_JSON__*/' + $portadaJson + '/*__END_PORTADA__*/'
        Set-Content -Path $inicioHtml -Value ([regex]::Replace($iTxt, $patI, { param($m) $repI }, 'Singleline')) -Encoding UTF8 -NoNewline
        Write-Host "    OK inicio.html ($($paneles.Count) paneles)" -ForegroundColor Green
    }
} else {
    Write-Host "    (aviso) falta inicio.html — sidecar generado igual" -ForegroundColor DarkYellow
}

# ---- Lista de productores para la ficha de recepcion (index_recepcion.html) [18/09/2026] ----
#      Antes estaba escrita fija en el HTML (con "Varios", "BAHIA", etc.). Ahora sale de las fichas de
#      productores.xlsx (paso 3a, $almarFichas), entre los marcadores __PRODUCTORES_JSON__ / __END_PRODUCTORES__.
try {
    $recHtml = Join-Path $base "index_recepcion.html"
    if ((Test-Path $recHtml) -and $almarFichas -and $almarFichas.Count -gt 0) {
        $nombresRec = @($almarFichas.Values | ForEach-Object { ([string]$_['productor']).Trim() } | Where-Object { $_ } | Sort-Object -Unique) + @('A Confirmar', 'Otro')
        $recJson = ConvertTo-Json -InputObject $nombresRec -Compress
        $recTxt = Get-Content $recHtml -Raw -Encoding UTF8
        $patRec = '/\*__PRODUCTORES_JSON__\*/.*?/\*__END_PRODUCTORES__\*/'
        if (([regex]::Matches($recTxt, $patRec, 'Singleline')).Count -eq 1) {
            $repRec = '/*__PRODUCTORES_JSON__*/' + $recJson + '/*__END_PRODUCTORES__*/'
            Set-Content -Path $recHtml -Value ([regex]::Replace($recTxt, $patRec, { param($m) $repRec }, 'Singleline')) -Encoding UTF8 -NoNewline
            Write-Host "    OK index_recepcion.html ($($nombresRec.Count - 2) productores desde productores.xlsx)" -ForegroundColor Green
        } else {
            Write-Host "    (skip) index_recepcion.html: sin marcadores __PRODUCTORES_JSON__" -ForegroundColor DarkYellow
        }
    }
} catch { Add-Falla -Paso 'Recepcion (productores)' -Detalle $_.Exception.Message }

# ==========================================================================
# [ec] Banana Ecuador FOB via Tridge (publico, sin login)
# ==========================================================================
Write-Host "[ec] Bajando precio FOB banana Ecuador (Tridge)... " -NoNewline -ForegroundColor Cyan

$ecJsonPath = Join-Path $fuentes "precios_ecuador.json"
$ecHtmlPath = Join-Path $base "index_ecuador.html"
$ecUrl      = "https://www.tridge.com/intelligences/cavendish-banana/EC/price"
$ecUA       = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Safari/537.36"
$ECU_KG_PER_BOX = 19.5
$ECU_PMS_2026   = 7.50

function Get-EcuadorFromTridge {
    param($url, $ua)
    try {
        $resp = Invoke-WebRequest -Uri $url -Headers @{ "User-Agent" = $ua } -UseBasicParsing -TimeoutSec 30
    } catch {
        return @{ error = "fetch failed: $($_.Exception.Message)" }
    }
    $h = $resp.Content
    $blocks = [regex]::Matches($h, '([A-Za-z ]+) unit prices by date in Ecuador: ([^<]{20,3000})')
    $res = @{}
    foreach ($mm in $blocks) {
        $tipoRaw = $mm.Groups[1].Value.Trim()
        $body = $mm.Groups[2].Value
        $key = if ($tipoRaw -match "import") { "import" }
               elseif ($tipoRaw -match "transaction") { "export" }
               else { ($tipoRaw -replace '\s+','_').ToLower() }
        $pairs = [regex]::Matches($body, '(\d{4}-\d{2}-\d{2}):\s*(\d+\.\d+)\s*USD')
        $list = @()
        foreach ($p in $pairs) {
            $list += [ordered]@{ date = $p.Groups[1].Value; usd_kg = [double]$p.Groups[2].Value }
        }
        if ($list.Count -gt 0) { $res[$key] = $list }
    }
    $lu = [regex]::Match($h, 'Last updated:\s*(\d{4}-\d{2}-\d{2})')
    $res["last_updated_tridge"] = if ($lu.Success) { $lu.Groups[1].Value } else { $null }
    return $res
}

function Merge-EcSeries {
    param($existingArr, $newArr, $kgBox)
    if (-not $existingArr) { $existingArr = @() }
    $keys = @{}
    foreach ($p in $existingArr) { $keys["$($p.date)|$($p.usd_kg)"] = $true }
    $added = 0
    $merged = @($existingArr)
    foreach ($nn in $newArr) {
        $k = "$($nn.date)|$($nn.usd_kg)"
        if (-not $keys.ContainsKey($k)) {
            $merged += [pscustomobject]@{
                date    = $nn.date
                usd_kg  = $nn.usd_kg
                usd_box = [math]::Round($nn.usd_kg * $kgBox, 2)
            }
            $keys[$k] = $true
            $added++
        }
    }
    return @{ merged = ($merged | Sort-Object date); added = $added }
}

# Cargar JSON existente o init
$ecData = $null
if (Test-Path $ecJsonPath) {
    try { $ecData = Get-Content $ecJsonPath -Raw | ConvertFrom-Json } catch { $ecData = $null }
}
if (-not $ecData) {
    $ecData = [pscustomobject]@{
        meta = [pscustomobject]@{
            source       = "Tridge (publico, sin login)"
            url          = $ecUrl
            kg_per_box   = $ECU_KG_PER_BOX
            pms_year     = 2026
            pms_usd_box  = $ECU_PMS_2026
            pms_usd_kg   = [math]::Round($ECU_PMS_2026 / $ECU_KG_PER_BOX, 4)
            notas        = "Spot FOB Ecuador. Conversion caja 43 lb = 19.5 kg."
        }
        fetched_at = $null
        last_updated_tridge = $null
        export = @()
        import = @()
    }
}

# Flags para alertas WhatsApp
$script:ecHasNewExport = $false
$script:ecLastPoint    = $null
$script:ecPrevLastPoint = $null

# [04/11/2026] Tridge da 403 a todo programa desde ~24/07/2026 y no se esquiva (nada de headless, headers ni proxies): no se consulta
# mas y no es falla del pipeline. El ultimo dato (06/10) queda como historico en el panel, con su fecha. Para volver a probarlo, poner
# $TRIDGE_ACTIVO = $true. La referencia mundial sale del Banco Mundial (paso 5f).
$TRIDGE_ACTIVO = $false
$ecParsed = $(if ($TRIDGE_ACTIVO) { Get-EcuadorFromTridge -url $ecUrl -ua $ecUA } else { @{ error = 'Tridge bloqueado (403) desde ~24/07/2026: no se consulta'; desactivado = $true } })
if ($ecParsed.desactivado) {
    Write-Host "omitido ($($ecParsed.error); queda el ultimo dato como historico)" -ForegroundColor DarkGray
} elseif ($ecParsed.error) {
    Write-Host "FAIL ($($ecParsed.error))" -ForegroundColor Red
    # [04/11/2026] edad por el dato (ultimo punto de export y ultima lectura buena), no por la fecha del archivo
    $ultEc = $null; if ($ecData -and $ecData.export) { $ultEc = (@($ecData.export) | Sort-Object date | Select-Object -Last 1).date }
    $detEc = if ($ultEc) { "$($ecParsed.error) — sigo con $(Get-EdadDato $ultEc)$(if ($ecData.fetched_at) { "; ultima lectura buena $(([DateTime]$ecData.fetched_at).ToString('dd/MM'))" })" } else { $ecParsed.error }
    Add-Falla -Paso 'Ecuador (Tridge)' -Detalle $detEc
} else {
    # snapshot del ultimo punto anterior para alertas
    if ($ecData.export -and (@($ecData.export)).Count -gt 0) {
        $script:ecPrevLastPoint = ($ecData.export | Sort-Object date | Select-Object -Last 1)
    }
    $ecData.fetched_at          = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ss")
    $ecData.last_updated_tridge = $ecParsed.last_updated_tridge
    $ecAddedExp = 0; $ecAddedImp = 0
    if ($ecParsed.export) {
        $m1 = Merge-EcSeries -existingArr $ecData.export -newArr $ecParsed.export -kgBox $ECU_KG_PER_BOX
        $ecData.export = $m1.merged
        $ecAddedExp = $m1.added
    }
    if ($ecParsed.import) {
        $m2 = Merge-EcSeries -existingArr $ecData.import -newArr $ecParsed.import -kgBox $ECU_KG_PER_BOX
        $ecData.import = $m2.merged
        $ecAddedImp = $m2.added
    }
    $ecData | ConvertTo-Json -Depth 8 | Out-File $ecJsonPath -Encoding utf8

    # Inyectar en HTML
    if (Test-Path $ecHtmlPath) {
        $htmlEC = Get-Content $ecHtmlPath -Raw -Encoding UTF8
        $jsonEC = $ecData | ConvertTo-Json -Depth 8
        $patEC = '/\*__ECUADOR_JSON__\*/.*?/\*__END__\*/'
        $repEC = '/*__ECUADOR_JSON__*/' + $jsonEC.Trim() + '/*__END__*/'
        $newH = [regex]::Replace($htmlEC, $patEC, { param($mm) $repEC }, 'Singleline')
        if ($newH -ne $htmlEC) { Set-Content -Path $ecHtmlPath -Value $newH -Encoding UTF8 -NoNewline }
    }

    if ($ecData.export -and (@($ecData.export)).Count -gt 0) {
        $script:ecLastPoint = ($ecData.export | Sort-Object date | Select-Object -Last 1)
    }
    $script:ecHasNewExport = ($ecAddedExp -gt 0)

    if ($script:ecLastPoint) {
        Write-Host ("OK (+{0} exp, +{1} imp, last {2}: USD {3:N2}/caja)" -f $ecAddedExp, $ecAddedImp, $script:ecLastPoint.date, $script:ecLastPoint.usd_box) -ForegroundColor Green
    } else {
        Write-Host "OK (sin datos)" -ForegroundColor Yellow
    }
}

# ==========================================================================
# 5) Sistema de alertas - zona estacional + movimientos fuertes
# ==========================================================================
# ==========================================================================
# 5k) Sellos de datos  [08/10/2026]
#
# Gonzalo: "tenes que poner que actualizo cuando hay cambios en cada planilla, no porque se genere la pagina". El sello
# "Actualizado" de cada seccion (bloque SELLO_ACTUALIZADO de los paneles) no puede salir de "generado", que cambia en
# cada corrida. Este paso recorre los bloques JSON embebidos (/*__X_JSON__*/ ... /*__END...__*/) de todos los paneles,
# calcula un hash del contenido SIN los campos volatiles (generado, generado_en, hoy, archivoFecha, archivoDias,
# datos_actualizado) y lo compara con fuentes\sellos.json. Si cambio (o es nuevo) escribe "datos_actualizado" = ahora
# dentro del bloque; si no, conserva la fecha anterior. El JS del sello lee datos_actualizado del bloque de su seccion.
# Se inserta como texto (no se reserializa el JSON: ConvertTo-Json cambiaria numeros y acentos).
# ==========================================================================
function Update-SellosDatos {
    param([string[]]$Paginas, [string]$Registro)
    # volatiles: claves que cambian en cada corrida sin que cambien los datos (vistas comparando dos corridas seguidas el 08/10)
    $volatiles = @('generado', 'generado_en', 'hoy', 'archivoFecha', 'archivoDias', 'datos_actualizado', 'actualizado')
    function Podar($o) {
        if ($null -eq $o) { return $null }
        if ($o -is [System.Collections.IList]) { return @($o | ForEach-Object { Podar $_ }) }
        if ($o -is [PSCustomObject]) {
            $h = [ordered]@{}
            foreach ($pr in $o.PSObject.Properties) { if ($volatiles -contains $pr.Name) { continue }; $h[$pr.Name] = Podar $pr.Value }
            return $h
        }
        # fechas con hora dentro de textos (p. ej. "fuentes.plan: ... 2026-10-08 17:38", "plan_cargas.fecha") son metadatos de corrida
        if ($o -is [string]) { return [regex]::Replace($o, '\d{4}-\d{2}-\d{2}[ T]\d{2}:\d{2}(:\d{2})?', '') }
        return $o
    }
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $reg = @{}
    if (Test-Path $Registro) { try { $rj = Get-Content $Registro -Raw -Encoding UTF8 | ConvertFrom-Json; foreach ($pr in $rj.PSObject.Properties) { $reg[$pr.Name] = @{ hash = [string]$pr.Value.hash; datos_actualizado = [string]$pr.Value.datos_actualizado } } } catch {} }
    $ahoraTxt = (Get-Date).ToString('yyyy-MM-dd HH:mm')
    $nCambios = 0; $nIgual = 0
    foreach ($pg in $Paginas) {
        if (-not (Test-Path $pg)) { continue }
        $html = Get-Content $pg -Raw -Encoding UTF8
        $orig = $html
        $ms = [regex]::Matches($html, '/\*__([A-Z0-9_]+)__\*/(.*?)/\*__END[A-Z0-9_]*__\*/', 'Singleline')
        foreach ($m in $ms) {
            $bloque = $m.Groups[1].Value; $json = $m.Groups[2].Value.Trim()
            if (-not $json.StartsWith('{')) { continue }
            $obj = $null; try { $obj = $json | ConvertFrom-Json } catch { continue }
            $canon = (Podar $obj) | ConvertTo-Json -Depth 60 -Compress
            $hash = ([System.BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($canon)))) -replace '-', ''
            $key = (Split-Path $pg -Leaf) + '|' + $bloque
            if ($reg.ContainsKey($key) -and $reg[$key].hash -eq $hash -and $reg[$key].datos_actualizado) { $fecha = $reg[$key].datos_actualizado; $nIgual++ }
            else { $fecha = $ahoraTxt; $reg[$key] = @{ hash = $hash; datos_actualizado = $fecha }; $nCambios++ }
            # escribir/actualizar "datos_actualizado" en el bloque, como texto
            if ($json -match '"datos_actualizado"\s*:\s*"[^"]*"') { $jsonNuevo = [regex]::Replace($json, '"datos_actualizado"\s*:\s*"[^"]*"', ('"datos_actualizado":"' + $fecha + '"'), 1) }
            else { $jsonNuevo = '{"datos_actualizado":"' + $fecha + '",' + $json.Substring(1) }
            if ($jsonNuevo -eq '{"datos_actualizado":"' + $fecha + '",}') { $jsonNuevo = '{"datos_actualizado":"' + $fecha + '"}' }
            $html = $html.Replace($m.Groups[2].Value, $jsonNuevo)
        }
        if ($html -ne $orig) { Set-Content -Path $pg -Value $html -Encoding UTF8 -NoNewline }
    }
    $out = [ordered]@{}; foreach ($k in ($reg.Keys | Sort-Object)) { $out[$k] = [ordered]@{ hash = $reg[$k].hash; datos_actualizado = $reg[$k].datos_actualizado } }
    $out | ConvertTo-Json -Depth 4 | Set-Content -Path $Registro -Encoding UTF8
    return @{ cambios = $nCambios; igual = $nIgual }
}
Write-Host "[5k] Sellos de datos (datos_actualizado por bloque)..." -ForegroundColor Cyan
try {
    $pagSellos = @((Join-Path $base 'inicio.html'), (Join-Path $base 'plan_compras\simulador.html')) + @(Get-ChildItem $base -Filter 'index_*.html' | ForEach-Object { $_.FullName })
    $resSellos = Update-SellosDatos -Paginas $pagSellos -Registro (Join-Path $fuentes 'sellos.json')
    Write-Host "    bloques con datos nuevos: $($resSellos.cambios) · sin cambios: $($resSellos.igual) (registro fuentes\sellos.json)" -ForegroundColor Green
} catch { Add-Falla -Paso 'Sellos de datos' -Detalle $_.Exception.Message; Write-Host "    sellos FALLO: $($_.Exception.Message)" -ForegroundColor Red }
Write-Host "[6/6] Evaluando alertas..." -ForegroundColor Cyan

$statePath = Join-Path $fuentes "state_alertas.json"
$logPath   = Join-Path $base "alertas.log"

function Get-Zone {
    param([double]$promMes)
    if     ($promMes -le 1.10) { return "BAJA" }
    elseif ($promMes -le 1.60) { return "MEDIA" }
    else                        { return "ALTA" }
}

# --------------------------------------------------------------------------
# Get-AccionZona (agregado 02/09/2026)
#
# PROBLEMA QUE RESUELVE: la zona sale del promedio historico del mes cruzando
# TODOS los anios (ver "Promedios mensuales (todos los anios)"). O sea es un
# calendario, no el mercado de hoy. La zona puede cambiar sola solo porque el
# ultimo dato paso de un mes al siguiente, sin que el precio haya hecho nada.
#
# Paso el 02/09/2026: salto MEDIA -> ALTA (agosto historico = R$ 1,72) y
# recomendo "reducir compras spot" mientras el precio real venia de 4 semanas
# en caida y estaba en R$ 0,99 — el mas bajo desde junio. Consejo al reves.
#
# FIX: la recomendacion ahora cruza el calendario con la posicion real del
# precio contra ese mismo promedio historico. Si divergen mas de 12%, avisa
# de la divergencia en lugar de repetir la accion del calendario.
# --------------------------------------------------------------------------
# Umbral de divergencia calendario-vs-precio real. Vive afuera de la funcion
# porque el resumen semanal tambien necesita saber si la zona sola alcanza o
# si esta mintiendo, y los dos tienen que cortar en el mismo numero.
$script:ZONA_DIVERGE_PCT = 12.0
# Precio minimo de sustentacion Ecuador (USD/caja). Lo usan la alerta EC y el resumen.
$script:EC_PMS_USD_CAJA = 7.50

function Get-PlanComprasLineas {
    # Lineas del bloque "Plan de compras" del resumen de WhatsApp [27/09/2026]: stock proyectado al cierre del
    # sabado de ESTA semana y de la SIGUIENTE contra el minimo, y cuantos camiones faltan. Misma cuenta que
    # plan_compras\simulador.html (paso 5j): stock = conteo + camiones que descargan en la semana - venta;
    # descarga = fecha real o carga + lag del origen (BR/PY 3, BO 6); el sabado cierra la semana, lo que llega
    # el lunes suma en la siguiente. Gonzalo: los pedidos a Brasil cierran los jueves y los de Paraguay los
    # miercoles, asi que el numero tiene que estar en el WhatsApp del miercoles 12:00.
    param([string]$Path)
    $PCJ = Get-Content $Path -Raw -Encoding UTF8 | ConvertFrom-Json
    if (-not $PCJ.camiones -or -not $PCJ.conteo -or -not $PCJ.grupos) { return @() }
    $fCon = [DateTime]$PCJ.conteo.fecha
    $hoyD = (Get-Date).Date
    if ($hoyD.DayOfWeek -eq [DayOfWeek]::Sunday) { $hoyD = $hoyD.AddDays(1) }   # el domingo ya se mira la semana que arranca
    # [01/10/2026] el domingo pertenece a la semana que ARRANCA (el sabado ya cerro): una descarga de domingo suma a la semana siguiente
    $lunesDe = { param($d) if ($d.DayOfWeek -eq [DayOfWeek]::Sunday) { $d.AddDays(1) } else { $d.AddDays(-((([int]$d.DayOfWeek) + 6) % 7)) } }
    $plan = @($PCJ.ventas_plan | Sort-Object semana_lunes)
    $lineas = @()
    foreach ($gp in @($PCJ.grupos.PSObject.Properties)) {
        $g = $gp.Name; $origs = @($gp.Value)
        $cam = @()
        foreach ($c in $PCJ.camiones) {
            if ($c.grupo -ne $g) { continue }
            $lag = 3; if ($PCJ.lags.($c.origen) -and $null -ne $PCJ.lags.($c.origen).descarga) { $lag = [int]$PCJ.lags.($c.origen).descarga }
            $desc = if ($c.descarga) { [DateTime]$c.descarga } else { ([DateTime]$c.carga).AddDays($lag) }
            if ($desc -le $fCon) { continue }
            $cam += [PSCustomObject]@{ desc = $desc; cajas = [int]$c.cajas; supuesto = ([string]$c.fuente -eq 'supuesto') }
        }
        $minCajas = 0; if ($PCJ.minimos -and $PCJ.minimos.$g) { $minCajas = [int]$PCJ.minimos.$g }
        $cxc = 1000; if ($PCJ.cajas_camion.$g) { $cxc = [int]$PCJ.cajas_camion.$g }
        $saldo = [int]$PCJ.conteo.$g
        $wIni = & $lunesDe $fCon; $wHoy = & $lunesDe $hoyD; $wFin = $wHoy.AddDays(7)
        $extra = 0; $pedidosAntes = 0
        for ($w = $wIni; $w -le $wFin; $w = $w.AddDays(7)) {
            $ll = @($cam | Where-Object { (& $lunesDe $_.desc) -eq $w })
            $cajas = 0; foreach ($x in $ll) { $cajas += $x.cajas }
            $nSup = @($ll | Where-Object { $_.supuesto }).Count
            # venta de la semana: fila de ventas_plan de esa semana (o la ultima anterior), sumando los origenes del grupo
            $k = $w.ToString('yyyy-MM-dd'); $fila = $null
            foreach ($p in $plan) { if ($p.semana_lunes -eq $k) { $fila = $p; break }; if ($p.semana_lunes -lt $k) { $fila = $p } }
            if (-not $fila -and $plan.Count) { $fila = $plan[-1] }
            $vp = 0; if ($fila) { foreach ($o in $origs) { $vp += [int]$fila.$o } }
            $v = $vp
            if ($w -eq $wIni) { $dias = [math]::Max(0, [math]::Min(6, [math]::Round(($w.AddDays(5) - $fCon).TotalDays))); $v = [math]::Round($v * $dias / 6) }
            $saldo += $cajas - $v
            if ($w -lt $wHoy) { continue }
            $min = if ($minCajas -gt 0) { $minCajas } else { [math]::Round($vp / 6 * 7) }
            $saldoSim = $saldo + $extra
            $sab = $w.AddDays(5)
            # [01/10/2026] solo se piden camiones si todavia se llega: el limite de carga es el sabado menos el lag del grupo
            # (3 dias = miercoles). Si ya paso, se dice que cierra bajo el minimo y NO se arrastran camiones imposibles.
            $lagG = 3; if ($PCJ.lags.$g -and $null -ne $PCJ.lags.$g.descarga) { $lagG = [int]$PCJ.lags.$g.descarga }
            $limite = $sab.AddDays(-$lagG)
            $faltan = 0; $tarde = $false
            if ($saldoSim -lt $min) { if ($limite -ge $hoyD) { $faltan = [int][math]::Ceiling(($min - $saldoSim) / $cxc); $extra += $faltan * $cxc } else { $tarde = $true } }
            # [03/10/2026] dos renglones por sabado (Gonzalo: "ordenar todos los parrafos como hicimos con las temperaturas"):
            # el primero con el cierre y el veredicto, el segundo con lo que entra y lo que se vende.
            # [03/10/2026] renglones cortos para el celular: "*Sab dd/MM:* N cajas → veredicto" y debajo "descargan X · vende Y"
            $txt = "*Sáb $($sab.ToString('dd/MM')):* $($saldoSim.ToString('N0'))" + $(if ($pedidosAntes -eq 1) { " (con el 1 de arriba)" } elseif ($pedidosAntes -gt 1) { " (con los $pedidosAntes de arriba)" } else { "" })
            if ($fCon -ge $sab) {
                # [03/10/2026] el conteo es de ese mismo sabado (o posterior): es el cierre real, no una proyeccion.
                # Sin el renglon "descargan 0 · vende 0" (Gonzalo conto el sabado 03/10 y el texto quedaba raro).
                $txt += $(if ($saldoSim -lt $min) { " → cerró *bajo el mínimo* (conteo)" } else { " → cerró ok (conteo)" })
            } else {
                if ($faltan -eq 1) { $txt += " → *falta 1 camión*" }
                elseif ($faltan -gt 1) { $txt += " → *faltan $faltan camiones*" }
                elseif ($tarde) { $txt += " → *bajo el mínimo*, ya cerrado" }
                else { $txt += " → ok" }
                $txt += "`n" + "descargan $($ll.Count)" + $(if ($nSup -gt 0) { " ($nSup sup.)" } else { "" }) + " · vende $($v.ToString('N0'))"
            }
            $pedidosAntes += $faltan
            $lineas += $txt
        }
    }
    return $lineas
}

function Get-AccionZona {
    param(
        [string]$zona,
        [double]$vsHistPct   # % del precio real vs el promedio historico del mes (+ arriba / - abajo)
    )
    $DIVERGE = $script:ZONA_DIVERGE_PCT
    $abs = [math]::Abs([math]::Round($vsHistPct))

    if ($zona -eq "ALTA") {
        if ($vsHistPct -le -$DIVERGE) {
            return "Ventana atípica: precio $abs% bajo el histórico del mes, evaluar compra."
        }
        return "Reducir compras spot."
    }
    elseif ($zona -eq "BAJA") {
        if ($vsHistPct -ge $DIVERGE) {
            return "Cautela: precio $abs% sobre el histórico del mes, no comprar fuerte a ciegas."
        }
        return "Comprar fuerte."
    }
    else {
        if ($vsHistPct -le -$DIVERGE) { return "Compras normales, con sesgo a comprar: precio $abs% bajo el historico del mes." }
        if ($vsHistPct -ge  $DIVERGE) { return "Compras normales, con cautela: precio $abs% sobre el historico del mes." }
        return "Compras normales."
    }
}

function Show-Toast {
    param([string]$title, [string]$message)
    try {
        Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
        Add-Type -AssemblyName System.Drawing -ErrorAction Stop
        $balloon = New-Object System.Windows.Forms.NotifyIcon
        $balloon.Icon = [System.Drawing.SystemIcons]::Information
        $balloon.BalloonTipIcon  = [System.Windows.Forms.ToolTipIcon]::Info
        $balloon.BalloonTipTitle = $title
        $balloon.BalloonTipText  = $message
        $balloon.Visible = $true
        $balloon.ShowBalloonTip(15000)
        Start-Sleep -Milliseconds 1200
        $balloon.Dispose()
    } catch {
        Write-Host "    (no pude mostrar toast: $($_.Exception.Message))" -ForegroundColor DarkYellow
    }
}

function Write-Alert {
    param([string]$titulo, [string]$mensaje, [string]$nivel="info")
    $ts = Get-Date -Format "yyyy-MM-dd HH:mm"
    $line = "[$ts] [$nivel] $titulo :: $mensaje"
    Add-Content -Path $logPath -Value $line -Encoding UTF8
    Write-Host "    >>> $line" -ForegroundColor Yellow
    Show-Toast -title "Cepea Alerta - $titulo" -message $mensaje
}

# Estado actual
$ultimoMes   = $nanica[-1].mes
$ultimoPrec  = $nanica[-1].precio
$ultimaFecha = $nanica[-1].fecha
$promMesAct  = $promedioMes["$ultimoMes"]
$zonaActual  = Get-Zone -promMes $promMesAct

# Contexto real del mes en curso (para no confundirlo con el promedio historico)
$MESES_NOM = @('','enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre')
$nombreMes  = $MESES_NOM[[int]$ultimoMes]
$anioUlt    = $nanica[-1].anio
$valsMesAct = @($nanica | Where-Object { $_.mes -eq $ultimoMes -and $_.anio -eq $anioUlt } | ForEach-Object { $_.precio })
$promMesReal = if ($valsMesAct.Count -gt 0) { [math]::Round((($valsMesAct | Measure-Object -Average).Average), 2) } else { $ultimoPrec }
$vsHistPct  = if ($promMesAct -gt 0) { (($ultimoPrec - $promMesAct) / $promMesAct) * 100 } else { 0 }

# Variacion semanal
$deltaSem = 0.0
if ($nanica.Count -ge 2) {
    $prev = $nanica[-2].precio
    $deltaSem = (($ultimoPrec - $prev) / $prev) * 100
}

# Minimo/maximo ultimos 6 meses
$umbralFecha = (Get-Date).AddMonths(-6).ToString("yyyy-MM-dd")
$mesUmbral6m = $MESES_NOM[[int](Get-Date).AddMonths(-6).Month]   # mes de hace 6 meses, para las alertas de extremo (antes decia "noviembre" fijo)
$ult6m = $nanica | Where-Object { $_.fecha -ge $umbralFecha }
$minimo6m = if ($ult6m) { ($ult6m | Measure-Object -Property precio -Minimum).Minimum } else { $null }
$maximo6m = if ($ult6m) { ($ult6m | Measure-Object -Property precio -Maximum).Maximum } else { $null }

# Cargar estado previo
$prevState = $null
if (Test-Path $statePath) {
    try { $prevState = Get-Content $statePath -Raw -Encoding UTF8 | ConvertFrom-Json } catch { $prevState = $null }
}

$nuevasAlertas = 0
$msgs = @()

if ($prevState -and $prevState.ultima_fecha -eq $ultimaFecha) {
    Write-Host "    Sin datos nuevos (misma semana $ultimaFecha) - no evaluo alertas." -ForegroundColor Gray
}
else {
    # 1) Cambio de zona
    if ($prevState -and $prevState.ultima_zona -and $prevState.ultima_zona -ne $zonaActual) {
        $emojiNueva = if ($zonaActual -eq "BAJA") {"GREEN"} elseif ($zonaActual -eq "MEDIA") {"AMBAR"} else {"RED"}
        $titulo = "Cambio de zona: $($prevState.ultima_zona) -> $zonaActual"
        $sgnVs  = if ($vsHistPct -ge 0) { "+" } else { "" }
        $msg  = "Precio R$ $ultimoPrec/kg ($ultimaFecha). "
        $msg += "Promedio HISTORICO de $nombreMes (todos los anios): R$ $promMesAct. "
        $msg += "Real $nombreMes/$($anioUlt): R$ $promMesReal. "
        $msg += "Precio vs historico: $sgnVs$([math]::Round($vsHistPct))%. "
        $msg += "ACCION: " + (Get-AccionZona -zona $zonaActual -vsHistPct $vsHistPct)
        Write-Alert -titulo $titulo -mensaje $msg -nivel "ZONA"
        $nuevasAlertas++
        $msgs += $titulo
    }
    # 2) Movimiento semanal fuerte (>=15%)
    if ([Math]::Abs($deltaSem) -ge 15) {
        $direccion = if ($deltaSem -lt 0) {"BAJA"} else {"SUBE"}
        $titulo = "Movimiento fuerte semanal $direccion"
        $msg = ("{0:F1}% en una semana: R$ {1} -> R$ {2} ({3})." -f $deltaSem, $nanica[-2].precio, $ultimoPrec, $ultimaFecha)
        Write-Alert -titulo $titulo -mensaje $msg -nivel "MOVIMIENTO"
        $nuevasAlertas++
        $msgs += $titulo
    }
    # 3) Nuevo minimo / maximo 6 meses
    if ($minimo6m -ne $null -and $ultimoPrec -le $minimo6m -and ($ult6m | Where-Object { $_.precio -eq $minimo6m } | Measure-Object).Count -eq 1) {
        $titulo = "Nuevo MINIMO de 6 meses"
        $msg = "Precio R$ $ultimoPrec/kg es el mas bajo desde $mesUmbral6m."
        Write-Alert -titulo $titulo -mensaje $msg -nivel "EXTREMO"
        $nuevasAlertas++
    }
    if ($maximo6m -ne $null -and $ultimoPrec -ge $maximo6m -and ($ult6m | Where-Object { $_.precio -eq $maximo6m } | Measure-Object).Count -eq 1) {
        $titulo = "Nuevo MAXIMO de 6 meses"
        $msg = "Precio R$ $ultimoPrec/kg es el mas alto desde $mesUmbral6m."
        Write-Alert -titulo $titulo -mensaje $msg -nivel "EXTREMO"
        $nuevasAlertas++
    }
    if ($nuevasAlertas -eq 0) {
        Write-Host "    Sin alertas. Zona estable: $zonaActual, variacion semanal $($deltaSem.ToString('F1'))%" -ForegroundColor Green
    }
}

# Guardar nuevo estado
$nuevoEstado = [PSCustomObject]@{
    ultima_fecha          = $ultimaFecha
    ultimo_precio         = $ultimoPrec
    ultima_zona           = $zonaActual
    promedio_mes_actual   = $promMesAct
    delta_semanal_pct     = [math]::Round($deltaSem, 2)
    actualizado           = (Get-Date -Format "yyyy-MM-dd HH:mm")
}
$nuevoEstado | ConvertTo-Json -Depth 5 | Out-File $statePath -Encoding UTF8

# ==========================================================================
# 7) Alertas WhatsApp via Whapi.cloud
# ==========================================================================
# Feriados de Brasil (frontera cerrada). La lee tambien plan_compras\aviso_diario.ps1 (regex sobre esta linea: no cambiar el formato).
$feriadosBR = @('2026-10-12', '2026-11-02', '2026-11-15', '2026-11-20', '2026-12-25', '2027-01-01')
function Get-UltimoDiaCarga {
    # [10/11/2026] Gonzalo: con feriado el viernes en Brasil, lo cargado el miercoles cruza recien el lunes siguiente y no llega
    # al sabado: el ultimo dia de carga que sirve para el sabado es el martes (mismo criterio que el aviso diario). Si no, miercoles.
    param([DateTime]$Lunes)
    # [13/12/2026] Gonzalo: "solo el lunes 21 puedo trabajar" (la frontera trabaja de verdad hasta el miercoles 23) y "es solo para las 2
    # semanas de ahora de la fiesta, Navidad y Ano Nuevo. Nada mas que para eso": en esas dos semanas el ultimo dia de carga es el lunes.
    if (@('2026-12-21', '2026-12-28') -contains $Lunes.ToString('yyyy-MM-dd')) { return $Lunes }
    if ($feriadosBR -contains $Lunes.AddDays(4).ToString('yyyy-MM-dd')) { return $Lunes.AddDays(1) }
    return $Lunes.AddDays(2)
}
function Get-DescargasSemanaTexto {
    # Mensaje "Descargas semana dd-dd/MM" por dia, numerado de corrido [06/10/2026]. Gonzalo: "las descargas por dia las
    # quiero tipo orden numerico 1 xxx 2 xxx", "yo pondria la semana entera, a pesar de lo que se pudo haber descargado",
    # y el pie "Objetivo: 25.000 de stock al cierre de los sabados"; 07/10: bandera del origen en vez de numero. Misma cuenta que Get-PlanComprasLineas y el simulador:
    # arranque = conteo + descargas de las semanas anteriores - ventas; descarga = fecha real o carga + lag del origen; lo
    # que llega domingo cuenta para la semana que arranca. Dia mostrado: lo que cae domingo o lunes se muestra el MARTES
    # (Gonzalo 06/10: "lunes no se descarga nada: la banana que se carga viernes y sabado cruza recien el lunes, se
    # descarga a partir del martes"). Nombres: campo 'nombre' del JSON (como los escribe Aloha; Gonzalo 06/10). Renglones <= 38.
    param([string]$Path, [DateTime]$Lunes, [DateTime]$Hoy)
    $J = Get-Content $Path -Raw -Encoding UTF8 | ConvertFrom-Json
    if (-not $J.camiones -or -not $J.conteo) { return $null }
    $fCon = [DateTime]$J.conteo.fecha
    $lunesDe = { param($d) if ($d.DayOfWeek -eq [DayOfWeek]::Sunday) { $d.AddDays(1) } else { $d.AddDays(-((([int]$d.DayOfWeek) + 6) % 7)) } }
    $sab = $Lunes.AddDays(5)
    $plan = @($J.ventas_plan | Sort-Object semana_lunes)
    $ventaDe = { param($w) $k = $w.ToString('yyyy-MM-dd'); $fila = $null; foreach ($pp in $plan) { if ($pp.semana_lunes -eq $k) { $fila = $pp; break }; if ($pp.semana_lunes -lt $k) { $fila = $pp } }; if (-not $fila -and $plan.Count) { $fila = $plan[-1] }; $v = 0; if ($fila) { foreach ($o in 'BR', 'PY', 'BO') { $v += [int]$fila.$o } }; $v }
    $fuenteDe = { param($w) $k = $w.ToString('yyyy-MM-dd'); $fila = $null; foreach ($pp in $plan) { if ($pp.semana_lunes -eq $k) { $fila = $pp; break }; if ($pp.semana_lunes -lt $k) { $fila = $pp } }; if (-not $fila -and $plan.Count) { $fila = $plan[-1] }; if ($fila) { [string]$fila.fuente } else { '' } }
    # [22/10/2026] base ERP (generar_datos, conteo.modo = 'erp'): en la semana del conteo la venta que falta = venta de la semana - venta real
    $erp = ([string]$J.conteo.modo -eq 'erp'); $lunC = & $lunesDe $fCon
    $prorrateo = { param($w, $v) if ($w -eq (& $lunesDe $fCon)) { if ($erp) { [math]::Max(0, $v - [int]$J.conteo.venta_real_semana) } else { $sh = @(0.239, 0.112, 0.155, 0.189, 0.215, 0.089); $f = 0.0; for ($k = 0; $k -lt 6; $k++) { if ($w.AddDays($k) -gt $fCon.Date) { $f += $sh[$k] } }; [math]::Round($v * $f) } } else { $v } }   # [16/10/2026] reparto real por dia (Gonzalo: 'viernes tarde no hay ventas, es solo sabado')
    $cam = @(); $nYa = 0; $ya = @()
    foreach ($c in $J.camiones) {
        $lag = 3; if ($J.lags.($c.origen) -and $null -ne $J.lags.($c.origen).descarga) { $lag = [int]$J.lags.($c.origen).descarga }
        if (($c.PSObject.Properties.Name -contains 'lag') -and $null -ne $c.lag) { $lag = [int]$c.lag }   # [12/10/2026] lag por productor (historico)
        $desc = if ($c.descarga) { [DateTime]$c.descarga } else { ([DateTime]$c.carga).AddDays($lag) }
        # [13/11/2026] Gonzalo: "por que figura lunes si sabes que no se descarga?" (Gilson, carga mar 17, salio el lun 23: lag 4 -> sab 21 ->
        # feriado -> dom -> lun). Semana con feriado BR el viernes: lo que carga el martes cruza el jueves y descarga el viernes, sea cual sea el lag.
        if (-not $c.descarga -and [string]$c.origen -eq 'BR') { $cgF = ([DateTime]$c.carga).Date; if ($cgF.DayOfWeek -eq [DayOfWeek]::Tuesday -and $feriadosBR -contains $cgF.AddDays(3).ToString('yyyy-MM-dd')) { $desc = $cgF.AddDays(3) } }
        $nm = if ($c.PSObject.Properties.Name -contains 'nombre' -and $c.nombre) { [string]$c.nombre } else { [string]$c.productor }
        $esParc = ($c.PSObject.Properties.Name -contains 'parcial' -and [bool]$c.parcial)
        $est = [string]$c.estado_aloha
        if ($erp) {
            # [22/10/2026] lo que Aloha dio por descargado ya esta en el stock del ERP: se muestra con ✔️ y no se suma. Lo demas falta,
            # aunque su fecha estimada haya pasado (cuenta para hoy). De semanas anteriores solo sigue lo que Aloha tiene en camino.
            if ($c.en_stock) { if ($desc -ge $Lunes -and $desc -le $sab) { $ya += [PSCustomObject]@{ desc = $desc; origen = [string]$c.origen; nombre = $nm; cajas = [int]$c.cajas; parcial = $esParc; marca = '✔️' } }; continue }
            if ($desc -lt $lunC -and $est -ne 'en_camino') { continue }
            if ($desc -lt $fCon.Date) { $desc = $fCon.Date }
        } else {
            # [21/10/2026] Gonzalo: "como me vas a decir que no hubo descargas": se cuentan las ya descargadas de la semana (estan en el conteo)
            if ($desc -le $fCon) { if ($desc -ge $Lunes -and -not $esParc) { $nYa++ }; continue }
        }
        # [22/10/2026] marca del cruce con Aloha: 🚛 cargado/en camino · ⏳ Aloha todavia en Solicitado y la carga ya paso · ❓ no figura · ❌ cancelado
        # [18/11/2026] Gonzalo: "tenes que basarte en lo que yo te digo" (Aloha tenia cancelados el Stein y el Jhony del sab 21 que el dicto):
        # una carga dictada ya no sale con ❌ aunque Aloha la tenga cancelada. Lo que el cancela se borra del plan y no llega aca.
        $marca = switch ($est) { 'en_camino' { '🚛' } 'no_figura' { '❓' } 'cancelado' { '' } 'solicitado' { $(if (([DateTime]$c.carga).Date -lt (Get-Date).Date) { '⏳' } else { '' }) } default { '' } }
        $cam += [PSCustomObject]@{ desc = $desc; sem = (& $lunesDe $desc); origen = [string]$c.origen; nombre = $nm; cajas = [int]$c.cajas; sup = ([string]$c.fuente -eq 'supuesto'); real = [bool]$c.descarga; parcial = $esParc; marca = $marca }
    }
    if ($erp) { $nYa = @($ya | Where-Object { -not $_.parcial }).Count }
    # arranque de la semana pedida
    $saldo = [int]$J.conteo.TODO
    for ($w = (& $lunesDe $fCon); $w -lt $Lunes; $w = $w.AddDays(7)) {
        $cajasW = 0; foreach ($x in @($cam | Where-Object { $_.sem -eq $w })) { $cajasW += $x.cajas }
        $saldo += $cajasW - (& $prorrateo $w (& $ventaDe $w))
    }
    $arranque = $saldo
    $ll = @($cam | Where-Object { $_.sem -eq $Lunes })
    $tot = 0; foreach ($x in $ll) { $tot += $x.cajas }
    $venta = & $prorrateo $Lunes (& $ventaDe $Lunes)
    $cierre = $arranque + $tot - $venta
    $min = 25000; if ($J.minimos -and $J.minimos.TODO) { $min = [int]$J.minimos.TODO }
    $cxc = 1000; if ($J.cajas_camion -and $J.cajas_camion.TODO) { $cxc = [int]$J.cajas_camion.TODO }
    # [07/10/2026] Gonzalo: "las descargas no son martes porque recien van a cruzar martes, asi que son miercoles en adelante"
    # (lunes 12 feriado en Brasil, frontera cerrada). Regla: domingo -> lunes; lunes -> martes (lo del viernes/sabado cruza el
    # lunes y descarga el martes); si el dia de cruce es feriado, un dia mas. Las fechas REALES de descarga no se tocan.
    # [22/10/2026] el 02/11 (Finados) SI corre el dia: Gonzalo, "feriado es el 2 y los camiones recien cruzan el martes 3 en el correr
    # del dia, llegan a destino miercoles 4" (lo cargado vie 30 y sab 31 descarga el miercoles 4).
    # (la lista $feriadosBR esta arriba de esta funcion, a nivel script: la usa tambien Get-AvisoComprasTexto) [10/11/2026]
    $diaDe = { param($d) $x = $d
        if ($x.DayOfWeek -eq [DayOfWeek]::Sunday) { $x = $x.AddDays(1) }
        if ($x.DayOfWeek -eq [DayOfWeek]::Monday) { $x = $x.AddDays(1) }
        if ($feriadosBR -contains $x.AddDays(-1).ToString('yyyy-MM-dd')) { $x = $x.AddDays(1) }
        # [11/11/2026] Gonzalo: "cruzan el jueves, descargan el viernes": el feriado de Brasil cierra la frontera, no la descarga en
        # Uruguay. Lo que descarga el mismo dia del feriado (cruzo antes) no se corre; solo cuenta el feriado en el dia de cruce (arriba).
        # 25/12 y 01/01 son feriado tambien en Uruguay (no se descarga): esos si se corren.
        # [13/11/2026] lunes nunca se descarga: si la cuenta cae en lunes (venia de domingo), pasa al martes.
        while ($x.DayOfWeek -eq [DayOfWeek]::Sunday -or $x.DayOfWeek -eq [DayOfWeek]::Monday -or $x.ToString('MM-dd') -in '12-25', '01-01') { $x = $x.AddDays(1) }
        $x }
    $DOW = @{ 1 = 'Lun'; 2 = 'Mar'; 3 = 'Mié'; 4 = 'Jue'; 5 = 'Vie'; 6 = 'Sáb'; 0 = 'Dom' }
    $ordenO = @{ BR = 0; PY = 1; BO = 2 }
    $L = @()
    $L += "*🚚 Descargas semana $($Lunes.ToString('dd'))–$($sab.ToString('dd/MM'))*"
    # [11/11/2026] Gonzalo: "avisa que no hay cargas el miercoles: el viernes esta cerrada la frontera y no cruza nada"
    $vieF = $Lunes.AddDays(4)
    if ($feriadosBR -contains $vieF.ToString('yyyy-MM-dd')) {
        $L += "📅 *Feriado en Brasil vie $($vieF.ToString('dd/MM')):* la frontera está cerrada y no cruza nada."
        if ((Get-UltimoDiaCarga -Lunes $Lunes) -eq $Lunes) { $L += "Se carga solo hasta el lun $($Lunes.ToString('dd/MM'))." }
        else { $L += "No hay cargas el mié $($Lunes.AddDays(2).ToString('dd/MM'))." }
    }
    $DOWm = @('dom', 'lun', 'mar', 'mié', 'jue', 'vie', 'sáb')
    $semConteo = ($Lunes -eq $lunC)
    if ($erp -and $semConteo) {
        # [22/10/2026] semana en curso con base ERP: de donde sale el stock de hoy (la misma cuenta que puede hacer Uruguay)
        $fCH = [DateTime]$J.conteo.contado_hasta; $bS = [DateTime]$J.conteo.base_sabado
        $L += "_Cierre sáb $($bS.ToString('dd')) (ERP): $(([int]$J.conteo.base_cajas).ToString('N0'))_"
        $L += "_+ descargado $(([int]$J.conteo.ingresos_semana).ToString('N0')) − vendido $(([int]$J.conteo.venta_real_semana - [int]$J.conteo.descartes_semana).ToString('N0')) (lun-$($DOWm[[int]$fCon.DayOfWeek]))_"
        $L += "_= stock $($DOWm[[int]$fCH.DayOfWeek]) $($fCH.ToString('dd HH:mm')): $($arranque.ToString('N0'))_"
    } else {
        $L += "_(arranque $($arranque.ToString('N0')) cajas)_"
        # [12/10/2026] que conteo se uso (cambio 2 de la lista conjunta): fecha y hora del conteo de Aloha y si fue de cierre o parcial
        if ($J.conteo.PSObject.Properties.Name -contains 'contado_hasta' -and $J.conteo.contado_hasta) {
            $fCH = [DateTime]$J.conteo.contado_hasta
            if ($erp) { $L += "_(base: stock ERP Aloha $($DOWm[[int]$fCH.DayOfWeek]) $($fCH.ToString('dd HH:mm')))_" }
            else { $L += "_(conteo Aloha $($DOWm[[int]$fCH.DayOfWeek]) $($fCH.ToString('dd HH:mm'))$(if ([string]$J.conteo.tipo -eq 'parcial') { ', parcial' }))_" }
        }
    }
    $n = 0
    $conDia = @($ll | ForEach-Object { [PSCustomObject]@{ dia = $(if ($_.real) { $_.desc } else { & $diaDe $_.desc }); o = $ordenO[$_.origen]; nombre = $_.nombre; origen = $_.origen; sup = $_.sup; parcial = $_.parcial; cajas = $_.cajas; marca = $_.marca } } | Sort-Object dia, o, nombre)
    # [22/10/2026] la semana entera: lo ya descargado tambien se lista, con ✔️ (Gonzalo 06/10: "yo pondria la semana entera")
    $conDiaYa = @($ya | ForEach-Object { [PSCustomObject]@{ dia = $_.desc; o = $ordenO[$_.origen]; nombre = $_.nombre; origen = $_.origen; sup = $false; parcial = $_.parcial; cajas = $_.cajas; marca = $_.marca } })
    foreach ($g in @(@($conDiaYa) + @($conDia) | Sort-Object dia, o, nombre | Group-Object { $_.dia.ToString('yyyy-MM-dd') })) {
        $d = [DateTime]$g.Name
        $L += ''; $L += "*$($DOW[[int]$d.DayOfWeek]) $($d.ToString('dd'))*"
        foreach ($x in $g.Group) {
            $n++
            # [07/10/2026] Gonzalo: "en vez de poner numeros antes de las cargas pone otra cosa": bandera del origen.
            $bandera = switch ($x.origen) { 'BR' { '🇧🇷' } 'PY' { '🇵🇾' } 'BO' { '🇧🇴' } 'EC' { '🇪🇨' } default { '•' } }
            $sup = if ($x.sup -and $x.nombre -notmatch '(?i)supuesto') { ' (supuesto)' } else { '' }
            $parc = if ($x.parcial) { ' (1/2 carga)' } else { '' }   # [09/10/2026] Gonzalo: "13 camiones + 1/2 carga"; 12 pallets en camion de exoticos
            $L += "$bandera $($x.nombre)$sup$parc$(if ($x.marca) { ' ' + $x.marca })"
        }
    }
    $L += ''
    $llT = @(@($ya) + @($ll)); $totT = 0; foreach ($x in $llT) { $totT += $x.cajas }
    $nParc = @($llT | Where-Object { $_.parcial }).Count
    $L += "*Total:* $($llT.Count - $nParc) camiones" + $(if ($nParc -eq 1) { ' + 1/2 carga' } elseif ($nParc -gt 1) { " + $nParc medias cargas" } else { '' }) + " · $($totT.ToString('N0')) cajas"
    if ($nParc -gt 0) { $L += '(carga exóticos con ' + (($llT | Where-Object { $_.parcial } | ForEach-Object { $_.nombre }) -join ', ') + ')' }   # [09/10/2026] formato de Gonzalo
    # [12/10/2026] cambio 1 de la lista conjunta: cuanto descarga al principio y al final de la semana (dias mostrados)
    $nLM = @($conDia | Where-Object { -not $_.parcial -and [int]$_.dia.DayOfWeek -ge 1 -and [int]$_.dia.DayOfWeek -le 3 }).Count
    $nJS = @($conDia | Where-Object { -not $_.parcial -and ([int]$_.dia.DayOfWeek -ge 4 -or [int]$_.dia.DayOfWeek -eq 0) }).Count
    if ($semConteo -and $nYa -gt 0) {
        # [21/10/2026] semana del conteo: lo ya descargado esta dentro del arranque; se muestra aparte de lo que falta
        $L += "Descargaron lun-$($DOWm[[int]$fCon.DayOfWeek]): $nYa $(if ($erp) { '✔️' } else { '(ya en cámara)' })"
        if ($nJS + $nLM -gt 0) { $L += "Faltan descargar: $($nLM + $nJS)" }
    } elseif (($nLM + $nJS) -gt 0) { $L += "Descargan lun-mié $nLM · jue-sáb $nJS" }
    # [22/10/2026] referencia de las marcas, solo las que aparecen
    $mUsadas = @($llT | ForEach-Object { $_.marca } | Where-Object { $_ } | Sort-Object -Unique)
    if ($mUsadas.Count) { $L += ((@(@('✔️', 'descargado'), @('🚛', 'en camino'), @('⏳', 'sin cargar en Aloha'), @('❓', 'no está en Aloha'), @('❌', 'cancelado')) | Where-Object { $mUsadas -contains $_[0] } | ForEach-Object { "$($_[0]) $($_[1])" }) -join ' · ') }
    if ($Lunes -ne (& $lunesDe $fCon)) { $L += "*Venta prevista:* $($venta.ToString('N0'))" }   # [21/10/2026] Gonzalo: 'saca eso que marea': en la semana del conteo la venta que falta (parcial) no se muestra
    if ($cierre -ge $min) {
        $L += "*Cierre sáb $($sab.ToString('dd')):* $($cierre.ToString('N0')) cajas ✅"
    } else {
        $L += "*Cierre sáb $($sab.ToString('dd')):* $($cierre.ToString('N0')) cajas ⚠️"
        $lagG = 3; if ($J.lags.TODO -and $null -ne $J.lags.TODO.descarga) { $lagG = [int]$J.lags.TODO.descarga }
        $faltan = [int][math]::Ceiling(($min - $cierre) / $cxc)
        if ($sab.AddDays(-$lagG) -ge $Hoy) {
            $L += $(if ($faltan -eq 1) { 'Falta 1 camión, cargado' } else { "Faltan $faltan camiones, cargados" })
            $ultC = Get-UltimoDiaCarga -Lunes $Lunes
            $L += $(if ($ultC -eq $Lunes) { "hasta el lun $($Lunes.ToString('dd'))" } else { "entre lun $($Lunes.ToString('dd')) y $(if ($ultC.DayOfWeek -eq [DayOfWeek]::Tuesday) { 'mar' } else { 'mié' }) $($ultC.ToString('dd'))" })
        } else { $L += 'Bajo el objetivo, ya cerrado' }
    }
    $L += "*Objetivo: $($min.ToString('N0')) de stock*"   # [14/10/2026] Gonzalo: en negrita, 'nuevo objetivo'. [19/12/2026] sin 'Nuevo': la palabra quedo fija dos meses
    $L += '*al cierre de los sábados*'
    return ($L -join "`n")
}
function Get-PlanSemanaCuenta {
    # Cuenta de UNA semana del plan [11/10/2026]: la misma de Get-DescargasSemanaTexto y el simulador (arranque = conteo +
    # descargas de las semanas anteriores - ventas; descarga = fecha real o carga + lag; lo que llega domingo cuenta para la
    # semana que arranca). Devuelve arranque, camiones (sin los parciales), cajas que descargan, venta prevista (y la fila
    # de ventas_plan, con los campos de la estimacion por dias si los hay) y cierre del sabado.
    param($J, [DateTime]$Lunes)
    $fCon = [DateTime]$J.conteo.fecha
    $lunesDe = { param($d) if ($d.DayOfWeek -eq [DayOfWeek]::Sunday) { $d.AddDays(1) } else { $d.AddDays(-((([int]$d.DayOfWeek) + 6) % 7)) } }
    $plan = @($J.ventas_plan | Sort-Object semana_lunes)
    $filaDe = { param($w) $k = $w.ToString('yyyy-MM-dd'); $fila = $null; foreach ($pp in $plan) { if ($pp.semana_lunes -eq $k) { $fila = $pp; break }; if ($pp.semana_lunes -lt $k) { $fila = $pp } }; if (-not $fila -and $plan.Count) { $fila = $plan[-1] }; $fila }
    $ventaDe = { param($w) $f = & $filaDe $w; $v = 0; if ($f) { foreach ($o in 'BR', 'PY', 'BO') { $v += [int]$f.$o } }; $v }
    $erp = ([string]$J.conteo.modo -eq 'erp'); $lunC = & $lunesDe $fCon   # [22/10/2026] base ERP: misma regla que Get-DescargasSemanaTexto
    $prorrateo = { param($w, $v) if ($w -eq (& $lunesDe $fCon)) { if ($erp) { [math]::Max(0, $v - [int]$J.conteo.venta_real_semana) } else { $sh = @(0.239, 0.112, 0.155, 0.189, 0.215, 0.089); $f = 0.0; for ($k = 0; $k -lt 6; $k++) { if ($w.AddDays($k) -gt $fCon.Date) { $f += $sh[$k] } }; [math]::Round($v * $f) } } else { $v } }   # [16/10/2026] reparto real por dia (Gonzalo: 'viernes tarde no hay ventas, es solo sabado')
    $cam = @()
    foreach ($c in $J.camiones) {
        $lag = 3; if ($J.lags.($c.origen) -and $null -ne $J.lags.($c.origen).descarga) { $lag = [int]$J.lags.($c.origen).descarga }
        if (($c.PSObject.Properties.Name -contains 'lag') -and $null -ne $c.lag) { $lag = [int]$c.lag }   # [12/10/2026] lag por productor (historico)
        $desc = if ($c.descarga) { [DateTime]$c.descarga } else { ([DateTime]$c.carga).AddDays($lag) }
        if ($erp) {
            if ($c.en_stock) { continue }
            if ($desc -lt $lunC -and [string]$c.estado_aloha -ne 'en_camino') { continue }
            if ($desc -lt $fCon.Date) { $desc = $fCon.Date }
        } elseif ($desc -le $fCon) { continue }
        $cam += [PSCustomObject]@{ sem = (& $lunesDe $desc); cajas = [int]$c.cajas; carga = ([DateTime]$c.carga).Date; parcial = ($c.PSObject.Properties.Name -contains 'parcial' -and [bool]$c.parcial) }
    }
    $saldo = [int]$J.conteo.TODO
    for ($w = (& $lunesDe $fCon); $w -lt $Lunes; $w = $w.AddDays(7)) { $cw = 0; foreach ($x in @($cam | Where-Object { $_.sem -eq $w })) { $cw += $x.cajas }; $saldo += $cw - (& $prorrateo $w (& $ventaDe $w)) }
    $ll = @($cam | Where-Object { $_.sem -eq $Lunes }); $tot = 0; foreach ($x in $ll) { $tot += $x.cajas }
    $venta = & $prorrateo $Lunes (& $ventaDe $Lunes)
    return [PSCustomObject]@{ lunes = $Lunes; arranque = $saldo; camiones = @($ll | Where-Object { -not $_.parcial }).Count; parciales = @($ll | Where-Object { $_.parcial }).Count; cajas = $tot; venta = $venta; fila = (& $filaDe $Lunes); cargas = @($ll | ForEach-Object { $_.carga } | Sort-Object -Unique); cierre = ($saldo + $tot - $venta) }
}
function Get-PlanVencido {
    # [22/10/2026] Gonzalo: "dale" (no mandar con datos viejos): $null si el plan se armo con Aloha leido hace menos de $Horas;
    # si no, el motivo. Con motivo el mensaje NO sale a la lista: solo va una linea al telefono de Gonzalo (...8111).
    param([string]$Path, [int]$Horas = 24)
    try { $Jv = Get-Content $Path -Raw -Encoding UTF8 | ConvertFrom-Json } catch { return 'plan_compras.json ilegible' }
    if (-not $Jv.aloha_leido) { return 'el plan no dice cuándo se leyó Aloha' }
    $tL = [DateTime]$Jv.aloha_leido
    if (((Get-Date) - $tL).TotalHours -gt $Horas) { return "Aloha sin datos desde $($tL.ToString('dd/MM HH:mm'))" }
    return $null
}
function Get-PlanDudas {
    # [30/10/2026] Gonzalo: "quedamos que se verificaba todo antes de mandar" (el 30/10 salio el arranque con el Aryste contado dos
    # veces). $null si no hay dudas; si no, el motivo: camiones dictados que ya cargaron (carga antes de hoy), no estan descargados y
    # Aloha los tiene cancelados, con descarga desde el lunes de esta semana. Con motivo el mensaje NO sale.
    # [11/11/2026] Gonzalo: "manda todo igual y listo, pones un ? a la de Shapo nada mas": lo que Aloha no tiene (no_figura) ya NO
    # frena el envio; sale igual con ❓ en el renglon del camion (Get-DescargasSemanaTexto). Solo frena lo cancelado en Aloha.
    param([string]$Path)
    try { $Jd = Get-Content $Path -Raw -Encoding UTF8 | ConvertFrom-Json } catch { return 'plan_compras.json ilegible' }
    # [18/11/2026] Gonzalo: "sacale el freno, si" (manda el dictado: Aloha tenia cancelados el Stein y el Jhony del sab 21 que el dicto).
    # Lo cancelado en Aloha ya NO frena el envio. Solo frena un plan_compras.json ilegible.
    return $null
    $hoyD = (Get-Date).Date; $lunD = $hoyD.AddDays(-((([int]$hoyD.DayOfWeek) + 6) % 7))
    $dud = @($Jd.camiones | Where-Object { -not $_.en_stock -and [string]$_.estado_aloha -eq 'cancelado' -and ([DateTime]$_.carga).Date -lt $hoyD -and ([DateTime]$_.carga).Date -ge $lunD.AddDays(-14) } | ForEach-Object {
        $nm = $(if ($_.nombre) { [string]$_.nombre } else { [string]$_.productor })
        "$nm (carga $(([DateTime]$_.carga).ToString('dd/MM')), $(if ($_.estado_aloha -eq 'cancelado') { 'cancelado en Aloha' } else { 'no está en Aloha' }))" })
    if ($dud.Count) { return ($dud -join '; ') }
    return $null
}
function Send-AvisoBloqueo {
    # [22/10/2026] una linea a Gonzalo (telefono que termina en 8111) cuando un mensaje del plan no sale por datos viejos
    param($Cfg, [string]$Que, [string]$Motivo)
    $tel = @(@($Cfg.phones) | ForEach-Object { ([string]$_) -replace '[^\d]', '' } | Where-Object { $_.EndsWith('8111') }) | Select-Object -First 1
    if (-not $tel -or [string]::IsNullOrWhiteSpace($Cfg.token)) { Write-Host "    (aviso) no se pudo avisar el bloqueo: sin telefono ...8111 o token" -ForegroundColor DarkYellow; return }
    $txtB = "⚠️ No salió el mensaje de $($Que): $Motivo. Revisemos Aloha antes de mandarlo."
    try { Invoke-RestMethod -Uri 'https://gate.whapi.cloud/messages/text' -Method Post -Headers @{ 'Authorization' = "Bearer $($Cfg.token)" } -Body ([System.Text.Encoding]::UTF8.GetBytes((@{ to = $tel; body = $txtB } | ConvertTo-Json -Compress))) -ContentType 'application/json; charset=utf-8' -TimeoutSec 90 | Out-Null; Write-Host "    aviso de bloqueo enviado a ...8111" -ForegroundColor Yellow }
    catch { Write-Host "    (aviso) no se pudo mandar el aviso de bloqueo: $($_.Exception.Message)" -ForegroundColor DarkYellow }
}
function Get-AvisoComprasTexto {
    # "Aviso de compras" del MIERCOLES 12:00 [11/10/2026]. Gonzalo: "sumas la venta de lunes, martes, miercoles, la multiplicas
    # por dos, y si la venta fue buena me mandas un mensaje el miercoles al mediodia avisando: la venta fue superior, se
    # vendio un camion mas en tres dias, asi que la siguiente semana tenes que descargar un camion mas". La venta de la
    # semana en curso la estima generar_datos con los dias reales (fila AUTO-dia: base = lo previsto, real_dias vs
    # prevista_dias). Todo en cajas y camiones (1 camion = cajas_camion.TODO). Devuelve $null si no hay nada que avisar
    # (venta en linea, menos de un camion de diferencia, y el sabado de la semana siguiente sobre el objetivo), salvo -Siempre.
    param([string]$Path, [DateTime]$Hoy, [switch]$Siempre)
    $J = Get-Content $Path -Raw -Encoding UTF8 | ConvertFrom-Json
    if (-not $J.camiones -or -not $J.conteo) { return $null }
    $lun0 = $(if ($Hoy.DayOfWeek -eq [DayOfWeek]::Sunday) { $Hoy.AddDays(1) } else { $Hoy.AddDays(-((([int]$Hoy.DayOfWeek) + 6) % 7)) })
    $lun1 = $lun0.AddDays(7)
    $s0 = Get-PlanSemanaCuenta -J $J -Lunes $lun0; $s1 = Get-PlanSemanaCuenta -J $J -Lunes $lun1
    $min = 25000; if ($J.minimos -and $J.minimos.TODO) { $min = [int]$J.minimos.TODO }
    $cxc = 1000; if ($J.cajas_camion -and $J.cajas_camion.TODO) { $cxc = [int]$J.cajas_camion.TODO }
    $f0 = $s0.fila
    $porDias = ($f0 -and ($f0.PSObject.Properties.Name -contains 'real_dias') -and [string]$f0.semana_lunes -eq $lun0.ToString('yyyy-MM-dd'))   # [15/10/2026] tambien si la venta la dicto Gonzalo
    $difCam = 0
    if ($porDias) { $difCam = [int][math]::Round(([int]$f0.real_dias - [int]$f0.prevista_dias) / $cxc) }
    $faltan = [int][math]::Ceiling([math]::Max(0, $min - $s1.cierre) / $cxc)
    if ($difCam -eq 0 -and $faltan -le 0 -and -not $Siempre) { return $null }
    $DOWc = @('dom', 'lun', 'mar', 'mié', 'jue', 'vie', 'sáb')
    $L = @()
    $L += "*📣 Aviso de compras · $($DOWc[[int]$Hoy.DayOfWeek]) $($Hoy.ToString('dd/MM'))*"
    $L += ''
    if ($porDias) {
        $nd = @(([string]$f0.dias_usados) -split '-').Count
        $L += "*Venta $($f0.dias_usados):* $(([int]$f0.real_dias).ToString('N0'))"
        # [14/10/2026] Gonzalo: 'sacalo': sin el renglon '(prevista N)'; la comparacion sigue por dentro (difCam)
        if ($difCam -gt 0) { $L += "Se vendió $difCam $(if ($difCam -eq 1) { 'camión' } else { 'camiones' }) más en $nd días" }
        elseif ($difCam -lt 0) { $L += "Se vendió $(-$difCam) $(if ($difCam -eq -1) { 'camión' } else { 'camiones' }) menos en $nd días" }
        else { $L += 'Venta en línea con lo previsto' }
        $L += ''
    }
    # [11/10/2026] Gonzalo: "tiene que ir solo una semana para adelante" (como el mensaje de cargas): nada de la semana en
    # curso (ni "semana estimada" ni cierre del sabado); la venta de los dias es el aviso y la semana siguiente, la consecuencia.
    $L += "*Semana del $($lun1.ToString('dd')) al $($lun1.AddDays(5).ToString('dd/MM'))*"
    # [11/10/2026] Gonzalo: "eso que dice dictado 4 cargas entrevera, busca algo mejor escrito": que descarga y de que cargas viene.
    $fc = { param($d) "$($DOWc[[int]$d.DayOfWeek]) $($d.ToString('dd'))" }
    if (($s1.camiones + $s1.parciales) -eq 0) { $L += 'Sin cargas dictadas todavía' }
    else {
        $L += "Descargan $($s1.camiones) $(if ($s1.camiones -eq 1) { 'camión' } else { 'camiones' })" + $(if ($s1.parciales -eq 1) { ' + 1/2 carga' } elseif ($s1.parciales -gt 1) { " + $($s1.parciales) medias cargas" } else { '' })
        $cg = @($s1.cargas)
        if ($cg.Count -eq 1) { $L += "(cargados el $(& $fc $cg[0]))" }
        elseif ($cg.Count -eq 2) { $L += "(cargados $(& $fc $cg[0]) y $(& $fc $cg[1]))" }
        elseif ($cg.Count -gt 2) { $L += "(cargados entre $(& $fc $cg[0]) y $(& $fc $cg[-1]))" }
    }
    $L += "Cierre estimado sáb $($lun1.AddDays(5).ToString('dd')): $($s1.cierre.ToString('N0'))" + $(if ($faltan -gt 0) { ' ⚠️' } else { ' ✅' })
    if ($faltan -gt 0) {
        $L += $(if ($faltan -eq 1) { 'Falta 1 camión, cargado' } else { "Faltan $faltan camiones, cargados" })
        $ultC = Get-UltimoDiaCarga -Lunes $lun1
        $L += $(if ($ultC -eq $lun1) { "hasta el lun $($lun1.ToString('dd'))" } else { "entre lun $($lun1.ToString('dd')) y $(if ($ultC.DayOfWeek -eq [DayOfWeek]::Tuesday) { 'mar' } else { 'mié' }) $($ultC.ToString('dd'))" })
    }
    $L += "*Objetivo: $($min.ToString('N0')) de stock*"   # [14/10/2026] Gonzalo: en negrita, 'nuevo objetivo'. [19/12/2026] sin 'Nuevo': la palabra quedo fija dos meses
    $L += '*al cierre de los sábados*'
    return ($L -join "`n")
}
Write-Host "[WA] Evaluando alertas WhatsApp..." -ForegroundColor Cyan

$waConfig = $null
if (Test-Path $waConfigPath) {
    try { $waConfig = Get-Content $waConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json } catch {}
}

$waPhones = @()
if ($null -ne $waConfig) {
    if ($waConfig.PSObject.Properties.Name -contains 'phones' -and $waConfig.phones) {
        $waPhones = @($waConfig.phones)
    } elseif ($waConfig.PSObject.Properties.Name -contains 'phone' -and -not [string]::IsNullOrWhiteSpace($waConfig.phone)) {
        $waPhones = @($waConfig.phone)
    }
}

# MODO PRUEBA [27/09/2026]: con la variable de entorno PORONGA_WA_PRUEBA=1 la corrida manda SOLO el resumen,
# aunque no sea miercoles/viernes y aunque config tenga enabled=false, con un encabezado "PRUEBA", sin banner
# de atraso y sin tocar el state (silencios, timestamps). Para que Gonzalo vea el mensaje entero como saldria.
# Con PORONGA_WA_PRUEBA=dry pasa lo mismo pero NO manda nada: imprime el resumen en la consola (para revisar
# el texto sin molestar a los tres celulares).
$waPrueba = ($env:PORONGA_WA_PRUEBA -eq '1' -or $env:PORONGA_WA_PRUEBA -eq 'dry')
$waDry    = ($env:PORONGA_WA_PRUEBA -eq 'dry')
if ($waPrueba) { Write-Host "    MODO PRUEBA WhatsApp: solo el resumen, con encabezado PRUEBA, sin tocar el state$(if ($waDry) { ' (dry: se imprime, no se manda)' })" -ForegroundColor Magenta }
# MODO DESCARGAS [06/10/2026]: con PORONGA_WA_DESCARGAS=1 la corrida manda SOLO los dos mensajes "Descargas semana"
# (semana en curso y la siguiente), armados desde plan_compras.json (paso 5j) con Get-DescargasSemanaTexto, a todos los
# telefonos de la lista phones_descargas (NO la del resumen), y NO manda el resumen ni evalua alertas ni toca el state. Con PORONGA_WA_PRUEBA=dry se imprimen y no se
# mandan; con PORONGA_WA_PRUEBA=1 se mandan aunque config tenga enabled=false (prueba desde la laptop). Pensado para
# una tarea aparte en el servidor: VIERNES 12:00 (Gonzalo 08/10/2026: "la hora es el viernes mediodia"; antes se penso martes).
$waSoloDescargas = ($env:PORONGA_WA_DESCARGAS -in '0', '1', '2')
if ($waSoloDescargas) {
    Write-Host "    MODO DESCARGAS: solo el mensaje de descargas por dia (PORONGA_WA_DESCARGAS=$($env:PORONGA_WA_DESCARGAS): 1 = semana siguiente, 0 = en curso, 2 = ambas)$(if ($waDry) { ' (dry: se imprimen, no se mandan)' })" -ForegroundColor Magenta
    $pcjDesc = Join-Path $base 'plan_compras\plan_compras.json'
    $hoyDesc = (Get-Date).Date; if ($hoyDesc.DayOfWeek -eq [DayOfWeek]::Sunday) { $hoyDesc = $hoyDesc.AddDays(1) }
    $lunDesc = $hoyDesc.AddDays(-((([int]$hoyDesc.DayOfWeek) + 6) % 7))
    $msgsDesc = @()
    # [08/10/2026] Gonzalo: "tiene que salir solo la semana del 12 al 17, asi no se entreveran": UN mensaje, la semana que
    # arranca el lunes siguiente (=1, el del viernes 12:00). PORONGA_WA_DESCARGAS=0 manda la semana en curso; =2 las dos.
    $semDesc = switch ($env:PORONGA_WA_DESCARGAS) { '0' { @(0) } '2' { @(0, 1) } default { @(1) } }
    foreach ($wD in $semDesc) {
        try { $txtD = Get-DescargasSemanaTexto -Path $pcjDesc -Lunes $lunDesc.AddDays(7 * $wD) -Hoy $hoyDesc; if ($txtD) { $msgsDesc += $txtD } }
        catch { Add-Falla -Paso 'WhatsApp descargas' -Detalle $_.Exception.Message; Write-Host "    descargas semana +$wD FALLO: $($_.Exception.Message)" -ForegroundColor Red }
    }
    foreach ($mD in $msgsDesc) { Write-Host "    ----- DESCARGAS$(if ($waDry) { ' (dry: no se manda)' }) -----"; Write-Host $mD; Write-Host "    ----- fin ($($mD.Length) caracteres) -----" }
    if ($waDry) { }
    elseif ($null -eq $waConfig -or (-not $waConfig.enabled -and -not $waPrueba)) { Write-Host "    WhatsApp deshabilitado (config/whatsapp.json): no se mandan" -ForegroundColor DarkYellow }
    elseif ([string]::IsNullOrWhiteSpace($waConfig.token)) { Write-Host "    Falta token en config/whatsapp.json" -ForegroundColor DarkYellow }
    elseif ($msgsDesc.Count -and ($vencD = Get-PlanVencido -Path $pcjDesc)) {
        Write-Host "    DESCARGAS NO SE MANDAN: $vencD" -ForegroundColor Red; Add-Falla -Paso 'WhatsApp descargas' -Detalle "no salio: $vencD"
        Send-AvisoBloqueo -Cfg $waConfig -Que 'descargas' -Motivo $vencD
    }
    elseif ($msgsDesc.Count -and ($dudaD = Get-PlanDudas -Path $pcjDesc)) {
        Write-Host "    DESCARGAS NO SE MANDAN (dudas): $dudaD" -ForegroundColor Red; Add-Falla -Paso 'WhatsApp descargas' -Detalle "no salio: $dudaD"
        Send-AvisoBloqueo -Cfg $waConfig -Que 'descargas' -Motivo $dudaD
    }
    else {
        # [09/10/2026] Gonzalo: "es otro mensaje, son mas numeros": el mensaje de cargas va a su PROPIA lista, clave
        # "phones_descargas" de config\whatsapp.json (no viaja por git: cargarla en el servidor y en la laptop). Si la clave
        # no existe o esta vacia, va a la lista phones (como la prueba que hizo el servidor el 09/10) y queda avisado en el log.
        $waPhonesDesc = @(); if ($waConfig.PSObject.Properties.Name -contains 'phones_descargas' -and $waConfig.phones_descargas) { $waPhonesDesc = @($waConfig.phones_descargas) }
        # [09/10/2026, mas tarde] el servidor ya mando una prueba con la lista "phones" y la tarea del viernes 12:00 existe:
        # si phones_descargas no esta, se usa phones (y se avisa en el log) para que el envio no se pierda.
        if ($waPhonesDesc.Count -eq 0) { $waPhonesDesc = $waPhones; Write-Host "    (aviso) sin phones_descargas en config/whatsapp.json: el mensaje de cargas va a la lista phones" -ForegroundColor DarkYellow }
        $hdrD = @{ 'Authorization' = "Bearer $($waConfig.token)" }
        foreach ($mD in $msgsDesc) {
            foreach ($pD in $waPhonesDesc) {
                $phD = ([string]$pD) -replace '[^\d]', ''; if (-not $phD) { continue }
                $bD = [System.Text.Encoding]::UTF8.GetBytes((@{ to = $phD; body = $mD } | ConvertTo-Json -Compress))
                $okD = $false
                for ($iD = 1; $iD -le 3 -and -not $okD; $iD++) {
                    try { $rD = Invoke-RestMethod -Uri 'https://gate.whapi.cloud/messages/text' -Method Post -Headers $hdrD -Body $bD -ContentType 'application/json; charset=utf-8' -TimeoutSec 90; $okD = $true; Write-Host ("      OK    ...{0} {1}" -f $phD.Substring([math]::Max(0, $phD.Length - 4)), $(if ($rD.message.id) { [string]$rD.message.id } else { '(sin id)' })) -ForegroundColor Green }
                    catch { Write-Host ("      retry ...{0} {1}/3: {2}" -f $phD.Substring([math]::Max(0, $phD.Length - 4)), $iD, $_.Exception.Message) -ForegroundColor DarkYellow; if ($iD -lt 3) { Start-Sleep -Seconds 3 } }
                }
                if (-not $okD) { Add-Falla -Paso 'WhatsApp descargas' -Detalle "sin envio a ...$($phD.Substring([math]::Max(0, $phD.Length - 4)))" }
            }
        }
    }
}
# AVISO DE COMPRAS del miercoles [11/10/2026] (Gonzalo: "la 7 me encanto", "mandas el mensaje a las 12 mediodia"): en la corrida
# normal de los MIERCOLES (la misma del resumen, servidor 12:00), si la venta de lun-mar-mie se desvio por lo menos un camion
# de lo previsto o el sabado de la semana siguiente queda bajo el objetivo, se manda un mensaje corto a la lista de cargas
# (phones_descargas, o phones si no esta). PORONGA_WA_AVISO=1 lo fuerza cualquier dia (con PORONGA_WA_PRUEBA=dry solo se
# imprime; sin dry se manda aunque config tenga enabled=false, como la prueba de descargas); PORONGA_WA_AVISO=siempre lo
# arma aunque no haya nada que avisar. No toca el state ni el resumen.
$avisoForzado = ($env:PORONGA_WA_AVISO -in '1', 'siempre')
$esMiercoles = ((Get-Date).DayOfWeek -eq [DayOfWeek]::Wednesday)
if (-not $waSoloDescargas -and ($avisoForzado -or ($esMiercoles -and -not $waPrueba))) {
    try {
        $pcjAv = Join-Path $base 'plan_compras\plan_compras.json'
        $txtAv = $null
        if (Test-Path $pcjAv) { $txtAv = Get-AvisoComprasTexto -Path $pcjAv -Hoy (Get-Date).Date -Siempre:($env:PORONGA_WA_AVISO -eq 'siempre') }
        if (-not $txtAv) { Write-Host "    aviso de compras: venta en linea y semana siguiente sobre el objetivo, no se manda" -ForegroundColor DarkGray }
        else {
            Write-Host "    ----- AVISO DE COMPRAS$(if ($waDry) { ' (dry: no se manda)' }) -----"; Write-Host $txtAv; Write-Host "    ----- fin ($($txtAv.Length) caracteres) -----"
            if ($waDry) { }
            elseif ($null -eq $waConfig -or (-not $waConfig.enabled -and -not $avisoForzado)) { Write-Host "    WhatsApp deshabilitado (config/whatsapp.json): el aviso no se manda" -ForegroundColor DarkYellow }
            elseif ([string]::IsNullOrWhiteSpace($waConfig.token)) { Write-Host "    Falta token en config/whatsapp.json" -ForegroundColor DarkYellow }
            elseif ($vencA = Get-PlanVencido -Path $pcjAv) {
                Write-Host "    AVISO DE COMPRAS NO SE MANDA: $vencA" -ForegroundColor Red; Add-Falla -Paso 'WhatsApp aviso de compras' -Detalle "no salio: $vencA"
                Send-AvisoBloqueo -Cfg $waConfig -Que 'compras del miércoles' -Motivo $vencA
            }
            elseif ($dudaA = Get-PlanDudas -Path $pcjAv) {
                Write-Host "    AVISO DE COMPRAS NO SE MANDA (dudas): $dudaA" -ForegroundColor Red; Add-Falla -Paso 'WhatsApp aviso de compras' -Detalle "no salio: $dudaA"
                Send-AvisoBloqueo -Cfg $waConfig -Que 'compras del miércoles' -Motivo $dudaA
            }
            else {
                $phAv = @(); if ($waConfig.PSObject.Properties.Name -contains 'phones_descargas' -and $waConfig.phones_descargas) { $phAv = @($waConfig.phones_descargas) }
                if ($phAv.Count -eq 0) { $phAv = $waPhones; Write-Host "    (aviso) sin phones_descargas en config/whatsapp.json: el aviso va a la lista phones" -ForegroundColor DarkYellow }
                $hdrAv = @{ 'Authorization' = "Bearer $($waConfig.token)" }
                foreach ($pA in $phAv) {
                    $phA = ([string]$pA) -replace '[^\d]', ''; if (-not $phA) { continue }
                    $bA = [System.Text.Encoding]::UTF8.GetBytes((@{ to = $phA; body = $txtAv } | ConvertTo-Json -Compress))
                    $okA = $false
                    for ($iA = 1; $iA -le 3 -and -not $okA; $iA++) {
                        try { $rA = Invoke-RestMethod -Uri 'https://gate.whapi.cloud/messages/text' -Method Post -Headers $hdrAv -Body $bA -ContentType 'application/json; charset=utf-8' -TimeoutSec 90; $okA = $true; Write-Host ("      OK    ...{0} {1}" -f $phA.Substring([math]::Max(0, $phA.Length - 4)), $(if ($rA.message.id) { [string]$rA.message.id } else { '(sin id)' })) -ForegroundColor Green }
                        catch { Write-Host ("      retry ...{0} {1}/3: {2}" -f $phA.Substring([math]::Max(0, $phA.Length - 4)), $iA, $_.Exception.Message) -ForegroundColor DarkYellow; if ($iA -lt 3) { Start-Sleep -Seconds 3 } }
                    }
                    if (-not $okA) { Add-Falla -Paso 'WhatsApp aviso de compras' -Detalle "sin envio a ...$($phA.Substring([math]::Max(0, $phA.Length - 4)))" }
                }
            }
        }
    } catch { Add-Falla -Paso 'WhatsApp aviso de compras' -Detalle $_.Exception.Message; Write-Host "    aviso de compras FALLO: $($_.Exception.Message)" -ForegroundColor Red }
}if ($waSoloDescargas) {
    Write-Host "    modo descargas: el resumen y las alertas no corren en esta corrida" -ForegroundColor Magenta
} elseif ($null -eq $waConfig -or (-not $waConfig.enabled -and -not $waPrueba)) {
    Write-Host "    WhatsApp deshabilitado (config/whatsapp.json)" -ForegroundColor DarkYellow} elseif ($waPhones.Count -eq 0 -or [string]::IsNullOrWhiteSpace($waConfig.token)) {
    Write-Host "    Falta phones o token en config/whatsapp.json - completar para activar" -ForegroundColor DarkYellow
} else {

    # Cargar state
    $waState = @{}
    if (Test-Path $waStatePath) {
        try {
            $obj = Get-Content $waStatePath -Raw -Encoding UTF8 | ConvertFrom-Json
            $obj.PSObject.Properties | ForEach-Object { $waState[$_.Name] = $_.Value }
        } catch {}
    }

    # Acumulador de numeros que fallaron en toda la corrida. Se persiste al final
    # en el state, porque la tarea corre desatendida y nadie lee la consola.
    $script:waFallos = @()

    function Send-WA { param([string]$msg)
        $headers = @{
            'Authorization' = "Bearer $($waConfig.token)"
        }
        $okList = @(); $failList = @()
        foreach ($p in $waPhones) {
            $phoneClean = ([string]$p) -replace '[^\d]',''
            if ([string]::IsNullOrWhiteSpace($phoneClean)) { continue }
            $body = @{ to = $phoneClean; body = $msg } | ConvertTo-Json -Compress
            # FIX encoding: PowerShell por defecto manda en Windows-1252 → mojibake
            # Forzamos UTF-8 bytes para que pasen emojis y acentos
            $bodyBytes = [System.Text.Encoding]::UTF8.GetBytes($body)
            $sent = $false; $ultimoError = ''
            for ($intento = 1; $intento -le 3 -and -not $sent; $intento++) {
                try {
                    $r = Invoke-RestMethod -Uri 'https://gate.whapi.cloud/messages/text' -Method Post -Headers $headers -Body $bodyBytes -ContentType 'application/json; charset=utf-8' -TimeoutSec 90
                    $sent = $true
                    $msgId = if ($r.message.id) { [string]$r.message.id } else { '(sin id)' }
                    Write-Host ("      OK    {0,-14} {1}" -f $phoneClean, $msgId) -ForegroundColor Green
                } catch {
                    $ultimoError = $_.Exception.Message
                    Write-Host ("      retry {0,-14} {1}/3: {2}" -f $phoneClean, $intento, $ultimoError) -ForegroundColor DarkYellow
                    if ($intento -lt 3) { Start-Sleep -Seconds 3 }
                }
            }
            if ($sent) {
                $okList += $phoneClean
            } else {
                $failList += $phoneClean
                $script:waFallos += $phoneClean
                Write-Host ("      FALLO {0,-14} sin envio tras 3 intentos: {1}" -f $phoneClean, $ultimoError) -ForegroundColor Red
            }
        }
        # 'ok' = al menos uno entregado. A proposito NO exigimos que entren todos:
        # si un numero queda muerto permanentemente, exigir 100% haria que la alerta
        # no marque ts_<tipo> y se re-dispare en cada corrida, spameando a los que si andan.
        # El detalle de quien fallo queda en 'fallidos' y en $script:waFallos.
        return [pscustomobject]@{
            ok       = ($okList.Count -gt 0)
            todos    = ($failList.Count -eq 0)
            enviados = $okList
            fallidos = $failList
            total    = ($okList.Count + $failList.Count)
        }
    }

    function Can-Send { param([string]$tipo)
        if (-not $waState.ContainsKey("ts_$tipo")) { return $true }
        try {
            $last = [DateTime]::Parse($waState["ts_$tipo"])
            return ((Get-Date) - $last).TotalHours -ge [double]$waConfig.min_silence_hours
        } catch { return $true }
    }

    # ---- Calcular Opportunity Score (SYNC con JS de index_brasil.html) ----
    $oppCepeaSig = 0; $oppZonaSig = 0; $oppSpreadSig = 0; $oppClimaSig = 0
    $pctChg1w = 0; $pctChg3w = 0; $pctChgEf = 0; $spreadAvg = 0
    $zonaAct = "MEDIA"
    $oppLast = if ($nanica.Count -ge 1) { [double]$nanica[-1].precio } else { 0 }

    # SEÑAL 1: Cepea - considera el peor entre 1-sem y 3-sem (capta rebotes recientes)
    if ($nanica.Count -ge 2) {
        $oppRef1 = [double]$nanica[-2].precio
        $pctChg1w = (($oppLast - $oppRef1) / $oppRef1) * 100
    }
    if ($nanica.Count -ge 4) {
        $oppRef3 = [double]$nanica[-4].precio
        $pctChg3w = (($oppLast - $oppRef3) / $oppRef3) * 100
    }
    # Tomar la lectura de mayor magnitud (la que más penaliza al comprador)
    $pctChgEf = if ([Math]::Abs($pctChg1w) -gt [Math]::Abs($pctChg3w)) { $pctChg1w } else { $pctChg3w }
    if ($pctChgEf -lt -15) { $oppCepeaSig = 2 }
    elseif ($pctChgEf -lt -5) { $oppCepeaSig = 1 }
    elseif ($pctChgEf -gt 15) { $oppCepeaSig = -2 }
    elseif ($pctChgEf -gt 5) { $oppCepeaSig = -1 }

    # SEÑAL 2: Zona estacional
    $oppMes = [int]([DateTime]::Parse($nanica[-1].fecha).Month)
    $oppPM = if ($promedioMes.Contains("$oppMes")) { [double]$promedioMes["$oppMes"] } else { 1.36 }
    if ($oppPM -le 1.10) { $oppZonaSig = 2; $zonaAct = "BAJA" }
    elseif ($oppPM -le 1.60) { $oppZonaSig = 0; $zonaAct = "MEDIA" }
    else { $oppZonaSig = -2; $zonaAct = "ALTA" }

    # FIX 24/09/2026 (Gonzalo: "no estoy de acuerdo" con el STOP COMPRA del 23/09).
    # El score dio -4 con Cepea -2 (subio 16% en la semana) y calendario -2
    # (septiembre historico R$ 1,68) mientras el precio real estaba 36% POR DEBAJO
    # de ese mismo promedio: un rebote desde el piso (R$ 0,93, el minimo desde
    # junio) contado como pico, y un calendario que el propio texto de abajo ya
    # decia que no aplicaba ("ventana atipica, evaluar compra"). Dos reglas, con
    # el mismo umbral que usa Get-AccionZona ($script:ZONA_DIVERGE_PCT):
    #   1) si el precio real se aparta del promedio historico del mes mas que el
    #      umbral, la senal calendario NO cuenta (0): calendario y mercado divergen.
    #   2) una SUBA del Cepea no penaliza si el precio sigue por debajo del
    #      historico del mes mas que el umbral: es rebote desde el piso, no pico.
    # SYNC con el JS de index_brasil.html (bloque ALERTA DE OPORTUNIDAD).
    $oppVsHist = if ($oppPM -ne 0) { (($oppLast - $oppPM) / $oppPM) * 100 } else { 0 }
    $oppZonaAnulada = $false; $oppCepeaRebote = $false
    if ([math]::Abs($oppVsHist) -ge $script:ZONA_DIVERGE_PCT) { $oppZonaSig = 0; $oppZonaAnulada = $true }
    if ($oppCepeaSig -lt 0 -and $oppVsHist -le -$script:ZONA_DIVERGE_PCT) { $oppCepeaSig = 0; $oppCepeaRebote = $true }

    # SEÑAL 3: Spread Almar vs Cepea
    # FIX 27/09/2026: las semanas Almar llevan fecha SABADO (cierre de la semana de cargas) y las Cepea
    # fecha VIERNES, asi que el cruce por fecha igual nunca encontraba nada y la senal daba siempre 0
    # (Spread:0,0 en todas las corridas). Ahora se busca la Cepea a +-3 dias, igual que hace el paso 5d,
    # y se toman las ultimas 4 semanas Almar CON precio (una semana cargada sin precios daria avg 0).
    # SYNC con el JS de index_brasil.html (Senal 3).
    if ($almarSemanas.Count -ge 3) {
        $ult4 = @($almarSemanas | Where-Object { [double]$_.precio_avg_caja -gt 0 } | Select-Object -Last 4)
        $diffs = @()
        foreach ($w in $ult4) {
            $c = $null
            $fSabW = [DateTime]::Parse($w.fecha)
            foreach ($dd in 0, -1, 1, -2, 2, -3, 3) {
                $fk = $fSabW.AddDays($dd).ToString('yyyy-MM-dd')
                $c = $nanica | Where-Object { $_.fecha -eq $fk } | Select-Object -First 1
                if ($c) { break }
            }
            if ($c) {
                $cepeaCaja = ([double]$c.precio) * $KG_CAJA_NETO + $SERVICIOS_CAJA
                $diffs += ([double]$w.precio_avg_caja - $cepeaCaja)
            }
        }
        if ($diffs.Count -gt 0) {
            $spreadAvg = ($diffs | Measure-Object -Average).Average
            if ($spreadAvg -gt 5) { $oppSpreadSig = 2 }
            elseif ($spreadAvg -gt 2) { $oppSpreadSig = 1 }
            elseif ($spreadAvg -lt -2) { $oppSpreadSig = -1 }
        }
    }

    # SEÑAL 4: Clima - frío reciente (tmin últimas 2 sem) tiene prioridad sobre tmax lag 4
    $brTmax4 = @(); $brTminReciente = @()
    foreach ($r in $climaData) {
        if ($r.bandera -ne 'BR') { continue }
        if ($r.historico_semanal.Count -ge 5) {
            $brTmax4 += [double]$r.historico_semanal[$r.historico_semanal.Count - 5].tmax_avg
        }
        $r.historico_semanal | Select-Object -Last 2 | ForEach-Object {
            if ($_.tmin_avg -ne $null) { $brTminReciente += [double]$_.tmin_avg }
        }
    }
    $tminAvgReciente = if ($brTminReciente.Count -gt 0) { ($brTminReciente | Measure-Object -Average).Average } else { $null }
    $tmaxAvg4 = if ($brTmax4.Count -gt 0) { ($brTmax4 | Measure-Object -Average).Average } else { $null }

    # Prioridad: frío reciente fuerte > frío moderado > tmax lag 4
    if ($null -ne $tminAvgReciente -and $tminAvgReciente -lt 13) {
        $oppClimaSig = -2
    } elseif ($null -ne $tminAvgReciente -and $tminAvgReciente -lt 15) {
        $oppClimaSig = -1
    } elseif ($null -ne $tmaxAvg4 -and $tmaxAvg4 -gt 28) {
        $oppClimaSig = 1
    } elseif ($null -ne $tmaxAvg4 -and $tmaxAvg4 -lt 20) {
        $oppClimaSig = -1
    }

    $oppScore = $oppCepeaSig + $oppZonaSig + $oppSpreadSig + $oppClimaSig

    $oppLevel = if ($oppScore -ge 4) { "🟢🟢 OPORTUNIDAD CLARA" }
                elseif ($oppScore -ge 2) { "🟢 BUENA VENTANA" }
                elseif ($oppScore -ge -1) { "🟡 NORMAL" }
                elseif ($oppScore -ge -3) { "🟠 CAUTELA" }
                else { "🔴 STOP COMPRA" }

    $tminTxt = if ($null -ne $tminAvgReciente) { $tminAvgReciente.ToString('F1') + '°C' } else { 'n/a' }
    Write-Host "    Score: $oppScore ($oppLevel) | Cepea[1w:$($pctChg1w.ToString('F1'))%/3w:$($pctChg3w.ToString('F1'))%→ef:$($pctChgEf.ToString('F1'))% sig=$oppCepeaSig rebote=$oppCepeaRebote] | Zona:$zonaAct(sig=$oppZonaSig vsHist:$($oppVsHist.ToString('F0'))% anulada=$oppZonaAnulada) | Spread:$($spreadAvg.ToString('F1'))(sig=$oppSpreadSig) | Clima[tmin2w:$tminTxt sig=$oppClimaSig]" -ForegroundColor Cyan

    # Cargar score/zona previos
    $prevScore = if ($waState.ContainsKey('ultimo_score')) { [int]$waState['ultimo_score'] } else { 0 }
    $prevZona  = if ($waState.ContainsKey('ultima_zona')) { [string]$waState['ultima_zona'] } else { "" }

    $alertasFire = @()

    # ---- Decidir el RESUMEN antes que las alertas de evento (17/09/2026) ----
    # El 16/09 llegaron 4 mensajes en la misma corrida: Forecast, Clima severo,
    # Ecuador y el Resumen, y los tres primeros ya estaban adentro del cuarto.
    # La tarea corre miercoles y viernes, y el resumen sale siempre esos dias,
    # asi que esas alertas NUNCA llegaban solas. Regla nueva: si en esta corrida
    # sale el resumen, forecast y clima no se mandan aparte (ya van completos
    # en el resumen) y lo que es realmente nuevo (Cepea +-15%, PY +-10%, punto
    # nuevo de Ecuador) va en una linea "Novedades" arriba del resumen. Si NO
    # sale el resumen (corrida extra fuera de dia), todo sigue como antes.
    # Criticas de compra y fallas del pipeline no cambian: son eventos raros.
    $sendResumen = $false
    if ($waConfig.alerts.resumen_semanal) {
        $hoyDow = (Get-Date).DayOfWeek
        if ($hoyDow -eq [DayOfWeek]::Friday -or $hoyDow -eq [DayOfWeek]::Wednesday) { $sendResumen = $true }
        elseif ($waState.ContainsKey('ts_resumen')) {
            try {
                $diasUltimoResumen = ((Get-Date) - [DateTime]::Parse($waState['ts_resumen'])).TotalDays
                if ($diasUltimoResumen -ge 3) { $sendResumen = $true }
            } catch { $sendResumen = $true }
        } else { $sendResumen = $true }
    }
    if ($waPrueba) { $sendResumen = $true }
    # [13/11/2026] Gonzalo: "no mandes el mensaje de wasap si no estan los datos nuevos. es al pedo seguir repitiendo los precios"
    # (el vie 13/11 19:00 salio "Precio hoy 0,64" con el Cepea del 06/11; el del 13/11 se publico a esa misma hora). Regla: el
    # resumen y los avisos de precio (criticas, cambio de zona, movimiento, forecast) solo salen si el Cepea trae una fecha que
    # todavia no se mando en un resumen (state 'cepea_fecha_enviada'). Clima severo, Paraguay y fallas del pipeline no cambian.
    $cepeaFechaWA   = $(if ($nanica.Count) { ([DateTime]$nanica[-1].fecha).ToString('yyyy-MM-dd') } else { '' })
    $cepeaYaEnviado = $(if ($waState.ContainsKey('cepea_fecha_enviada')) { [string]$waState['cepea_fecha_enviada'] } else { '' })
    $sinPrecioNuevo = (-not $waPrueba) -and ($cepeaFechaWA -eq '' -or $cepeaFechaWA -le $cepeaYaEnviado)
    if ($sinPrecioNuevo) {
        $sendResumen = $false
        Write-Host "    Cepea sin semana nueva (ultimo $cepeaFechaWA, ya enviado $cepeaYaEnviado): no sale el resumen ni los avisos de precio" -ForegroundColor DarkYellow
    }
    $novedades = @()   # lineas cortas que van arriba del resumen
    function Get-FechaCortaWA { param([string]$iso) try { ([DateTime]::Parse($iso)).ToString('dd/MM') } catch { $iso } }

    # ===== ALERTAS CRITICAS DE COMPRA =====
    if ($waConfig.alerts.criticas_compra -and -not $sinPrecioNuevo) {
        # Score crossing thresholds (+4 or -4)
        $wasGood = $prevScore -ge 4
        $isGood  = $oppScore  -ge 4
        $wasBad  = $prevScore -le -4
        $isBad   = $oppScore  -le -4
        if (($isGood -and -not $wasGood)) {
            # [19/12/2026] Gonzalo: "que se cumpla con la realidad". Fuera el cartel ("OPORTUNIDAD CLARA" / "STOP COMPRA") y la orden fija
            # ("Cerra contratos largos esta semana" / "Activa contratos previos / freno compras spot"): salian sin mirar stock ni cargas.
            # Queda el puntaje con sus 4 componentes y los datos. Lo mismo en Forecast y Cambio de zona (sin la linea de accion).
            $sg = { param($s) if ([int]$s -gt 0) { "+$([int]$s)" } else { "$([int]$s)" } }
            $compTxt = "Cepea $(& $sg $oppCepeaSig) · calendario $(& $sg $oppZonaSig) · Almar vs Cepea $(& $sg $oppSpreadSig) · clima $(& $sg $oppClimaSig)"
            $msg = "🍌 *ALMAR — Puntaje de compra alto*`nPuntaje $(& $sg $oppScore) = $compTxt`n`n"
            $msg += "Cepea cierre del $(Get-FechaCortaWA $nanica[-1].fecha): R$ $($oppLast.ToString('F2'))/kg ($($pctChg3w.ToString('F1'))% en 3 sem)`n"
            $msg += "Histórico de $($nombreMes): R$ $($oppPM.ToString('F2'))/kg`n"
            $msg += "`n_El puntaje es una cuenta del programa, no un dato de mercado._"
            $alertasFire += @{ tipo='criticas'; msg=$msg }
        }
        if ($isBad -and -not $wasBad) {
            $sg = { param($s) if ([int]$s -gt 0) { "+$([int]$s)" } else { "$([int]$s)" } }
            $compTxt = "Cepea $(& $sg $oppCepeaSig) · calendario $(& $sg $oppZonaSig) · Almar vs Cepea $(& $sg $oppSpreadSig) · clima $(& $sg $oppClimaSig)"
            $msg = "🍌 *ALMAR — Puntaje de compra bajo*`nPuntaje $(& $sg $oppScore) = $compTxt`n`n"
            $msg += "Cepea cierre del $(Get-FechaCortaWA $nanica[-1].fecha): R$ $($oppLast.ToString('F2'))/kg ($($pctChg3w.ToString('F1'))% en 3 sem)`n"
            $msg += "Histórico de $($nombreMes): R$ $($oppPM.ToString('F2'))/kg`n"
            $msg += "`n_El puntaje es una cuenta del programa, no un dato de mercado._"
            $alertasFire += @{ tipo='criticas'; msg=$msg }
        }
        # Cambio de zona
        if ($prevZona -ne "" -and $prevZona -ne $zonaAct) {
            $emoji = if ($zonaAct -eq "BAJA") {"🟢"} elseif ($zonaAct -eq "MEDIA") {"🟡"} else {"🔴"}
            $msg = "🍌 *ALMAR — Cambio de zona*`n$emoji $zonaAct activada (era $prevZona)`n`n"
            $vsHistWA = if ($oppPM -gt 0) { (($oppLast - $oppPM) / $oppPM) * 100 } else { 0 }
            $sgnWA    = if ($vsHistWA -ge 0) { "+" } else { "" }
            $msg += "Cierre del $(Get-FechaCortaWA $nanica[-1].fecha): R$ $($oppLast.ToString('F2'))/kg`n"   # [13/11/2026] antes "Precio hoy": el dato es del viernes de Cepea, no de hoy
            $msg += "Histórico de $nombreMes (todos los años): R$ $($oppPM.ToString('F2'))/kg`n"
            $msg += "Real $nombreMes/$($anioUlt): R$ $($promMesReal.ToString('F2'))/kg`n"
            $msg += "Precio vs histórico: *$sgnWA$([math]::Round($vsHistWA))%*"
            if ([math]::Abs($vsHistWA) -ge 12) {
                $msg += "`n`n⚠️ _La zona es calendario, no mercado. Este mes están divergiendo._"
            }
            $alertasFire += @{ tipo='zona'; msg=$msg }
        }
    }

    # ===== MOVIMIENTOS DE PRECIO =====
    if ($waConfig.alerts.movimientos_precio -and -not $sinPrecioNuevo) {
        # Cepea ±15% sem
        if ($nanica.Count -ge 2) {
            $deltaSem = (([double]$nanica[-1].precio - [double]$nanica[-2].precio) / [double]$nanica[-2].precio) * 100
            if ([Math]::Abs($deltaSem) -ge 15) {
                $dir = if ($deltaSem -lt 0) {"⚡ Cepea CAYÓ"} else {"⚡ Cepea SUBIÓ"}
                $msg = "🍌 *ALMAR — Movimiento*`n$dir $($deltaSem.ToString('F1'))% en una semana`n"
                $msg += "R$ $($nanica[-2].precio.ToString('F2')) → R$ $($nanica[-1].precio.ToString('F2'))/kg"
                if ($sendResumen) {
                    $novedades += "$dir $($deltaSem.ToString('F1'))% en una semana: R$ $($nanica[-2].precio.ToString('F2')) → R$ $($nanica[-1].precio.ToString('F2'))/kg"
                } else {
                    $alertasFire += @{ tipo='mov'; msg=$msg }
                }
            }
        }
        # Forecast cambio >20%
        if ($correlData -and $correlData.Count -gt 0) {
            $fc4Vals = @()
            foreach ($cd in $correlData) {
                if ($cd.forecast_4w -and $cd.forecast_4w.Count -ge 4) {
                    $fc4Vals += [double]$cd.forecast_4w[-1].precio_pred
                }
            }
            if ($fc4Vals.Count -gt 0) {
                $fc4Avg = ($fc4Vals | Measure-Object -Average).Average
                $hoyPrec = [double]$nanica[-1].precio
                $fcPct = (($fc4Avg - $hoyPrec) / $hoyPrec) * 100
                if ([Math]::Abs($fcPct) -ge 20) {
                    $tendencia = if ($fcPct -gt 0) {"📈 AL ALZA"} else {"📉 A LA BAJA"}
                    $fc4Date = $correlData[0].forecast_4w[-1].fecha
                    $msg = "🍌 *ALMAR — Forecast 4 sem*`n🔮 Proyección del modelo: $tendencia ($(if ($fcPct -gt 0) { '+' })$($fcPct.ToString('F1'))%)`n`n"
                    $msg += "Cierre del $(Get-FechaCortaWA $nanica[-1].fecha): R$ $($hoyPrec.ToString('F2'))/kg`n"   # [13/11/2026] antes "Hoy"
                    $msg += "$(Get-FechaCortaWA $fc4Date) proyectado: R$ $($fc4Avg.ToString('F2'))/kg`n`n"
                    $msg += "_Es una proyección del programa, no un precio publicado._"   # [19/12/2026] fuera la orden fija ("Cerra precio antes del repunte" / "Espera la baja")
                    # Con resumen en la misma corrida no se manda: el bloque "Modelo 4 sem" ya lo trae.
                    if (-not $sendResumen) { $alertasFire += @{ tipo='forecast'; msg=$msg } }
                }
            }
        }
    }

    # ===== CLIMA SEVERO (compactado por zona) =====
    if ($waConfig.alerts.clima_severo) {
        $climaPorZona = @()
        $totalAlertas = 0
        $tiposVistos = @{}
        foreach ($r in $climaData) {
            if ($r.alertas -and $r.alertas.Count -gt 0) {
                $bandFlag = if ($r.bandera -eq 'BR') {"🇧🇷"} elseif ($r.bandera -eq 'PY') {"🇵🇾"} elseif ($r.bandera -eq 'BO') {"🇧🇴"} else {""}
                # [19/12/2026] ARREGLO: este texto decia siempre "dia(s) de frio" y cerraba con la frase del frio, fuera cual fuera
                # la alerta. El 18/12 aviso "4 dias de frio" con maximas de 38 C (eran alertas de calor). Ahora cada alerta va con
                # su tipo (helada, frio, calor, lluvia), sus fechas y su valor extremo, y la frase de abajo sale solo de los tipos que hay.
                $porTipo = [ordered]@{ helada = @(); frio = @(); calor = @(); lluvia = @() }
                foreach ($a in $r.alertas) {
                    $tp = $null; $val = $null
                    if ($a -match 'max (-?[\d.]+)') { $tp = 'calor'; $val = [double]$Matches[1] }
                    elseif ($a -match 'min (-?[\d.]+).*HELADA') { $tp = 'helada'; $val = [double]$Matches[1] }
                    elseif ($a -match 'min (-?[\d.]+)') { $tp = 'frio'; $val = [double]$Matches[1] }
                    elseif ($a -match '([\d.]+)mm') { $tp = 'lluvia'; $val = [double]$Matches[1] }
                    if (-not $tp) { continue }
                    $fa = $null
                    if ($a -match '\d{4}-\d{2}-\d{2}') { $fa = [DateTime]::ParseExact($Matches[0], 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture) }
                    $porTipo[$tp] += [PSCustomObject]@{ f = $fa; v = $val }
                }
                $partes = @()
                foreach ($tp in @($porTipo.Keys)) {
                    $it = @($porTipo[$tp]); if (-not $it.Count) { continue }
                    $tiposVistos[$tp] = $true
                    $totalAlertas += $it.Count
                    $fs = @($it | Where-Object { $_.f } | ForEach-Object { $_.f } | Sort-Object -Unique)
                    $fechasStr = ''
                    if ($fs.Count -ge 3 -and ($fs[-1] - $fs[0]).Days -eq ($fs.Count - 1) -and $fs[0].Month -eq $fs[-1].Month) { $fechasStr = "$($fs[0].Day) al $($fs[-1].ToString('dd/MM'))" }
                    elseif ($fs.Count) { $fechasStr = (@($fs | ForEach-Object { $_.ToString('dd/MM') }) -join ', ') }
                    $vals = @($it | ForEach-Object { $_.v } | Sort-Object)
                    $ext = $(if ($tp -eq 'calor' -or $tp -eq 'lluvia') { $vals[-1] } else { $vals[0] })
                    $extTxt = ([double]$ext).ToString('0.#', [Globalization.CultureInfo]::GetCultureInfo('es-UY'))
                    $dd = $(if ($it.Count -eq 1) { 'día' } else { 'días' })
                    $txt = switch ($tp) {
                        'helada' { "❄️ $($it.Count) $dd con riesgo de helada ($fechasStr) · mín $extTxt°C" }
                        'frio'   { "🥶 $($it.Count) $dd de frío ($fechasStr) · mín $extTxt°C" }
                        'calor'  { "🔥 $($it.Count) $dd de calor ($fechasStr) · máx $extTxt°C" }
                        'lluvia' { "🌧️ $($it.Count) $dd de lluvia fuerte ($fechasStr) · hasta $extTxt mm" }
                    }
                    $partes += $txt
                }
                if ($partes.Count) { $climaPorZona += "$bandFlag *$($r.ciudad)*: $($partes -join '; ')" }
            }
        }
        if ($climaPorZona.Count -gt 0) {
            $msg = "🍌 *ALMAR · Clima severo*`n⚠️ $totalAlertas alerta(s) en $($climaPorZona.Count) zona(s) próx 7 días:`n`n"
            $msg += $climaPorZona -join "`n"
            $pie = @()
            if ($tiposVistos['helada']) { $pie += '_Helada (2°C o menos): riesgo de daño en la plantación._' }
            if ($tiposVistos['frio'])   { $pie += '_Frío bajo 15°C frena crecimiento de banana — esperar menor oferta en 4-6 semanas, presión al alza._' }
            if ($tiposVistos['calor'])  { $pie += '_Calor de 32°C o más: estrés por calor en la planta._' }
            if ($tiposVistos['lluvia']) { $pie += '_Lluvia de 50 mm o más en un día: riesgo de Sigatoka y anegamiento._' }
            if ($pie.Count) { $msg += "`n`n" + ($pie -join "`n") }
            # Con resumen en la misma corrida no se manda: el bloque "Clima prox 7d" ya lo trae.
            if (-not $sendResumen) { $alertasFire += @{ tipo='clima'; msg=$msg } }
        }
    }

    # ===== PRECIO PARAGUAY (movimiento ≥10% vs medición anterior) =====
    if ($waConfig.alerts.precio_py -and $null -ne $pyData -and $pyData.serie -and $pyData.serie.Count -ge 2) {
        $pySerieOrd = $pyData.serie | Sort-Object fecha
        $pyUlt = [double]$pySerieOrd[-1].precio_caja_pyg
        $pyAnt = [double]$pySerieOrd[-2].precio_caja_pyg
        if ($pyAnt -gt 0) {
            $pyDelta = (($pyUlt - $pyAnt) / $pyAnt) * 100
            $pyLastTs = $waState['py_last_precio']
            $cambioDesdeUltimaAlerta = $true
            if ($null -ne $pyLastTs) {
                try {
                    $pyAlertado = [double]$pyLastTs
                    if ([Math]::Abs($pyUlt - $pyAlertado) -lt 1) { $cambioDesdeUltimaAlerta = $false }
                } catch {}
            }
            if ([Math]::Abs($pyDelta) -ge 10 -and $cambioDesdeUltimaAlerta) {
                $dirPy = if ($pyDelta -gt 0) {'⚡ PY SUBIÓ'} else {'⬇️ PY BAJÓ'}
                $sgnPy = if ($pyDelta -gt 0) {'+'} else {''}
                $msg = "🍌 *ALMAR · 🇵🇾 Movimiento Paraguay*`n"
                $msg += "$dirPy $sgnPy$($pyDelta.ToString('F1'))% (mayorista Asunción)`n"
                $msg += "PYG $($pyAnt.ToString('N0')) → *PYG $($pyUlt.ToString('N0'))/caja*`n"
                # Comparativa con BR
                $kg = if ($pyData.kg_caja_aprox) { [double]$pyData.kg_caja_aprox } else { 24 }
                $pyUsdKg = ($pyUlt / 7500.0) / $kg
                $brUsdKg = ($oppLast + $SERVICIOS_CAJA / $KG_CAJA_NETO) / 5.2   # servicios por kg (antes 0,73 fijo = 16/22), TC 5,2
                $diffPct = if ($brUsdKg -gt 0) { (($pyUsdKg - $brUsdKg) / $brUsdKg) * 100 } else { 0 }
                $sgnVs = if ($diffPct -ge 0) {'+'} else {''}
                # [19/12/2026] la comparacion con Brasil usa tipos de cambio FIJOS (7.500 PYG y 5,2 R$ por USD): ahora lo dice. Fuera las
                # frases fijas ("sustitucion...", "Monitorear evolucion").
                $msg += "≈ USD $($pyUsdKg.ToString('F2'))/kg · $sgnVs$($diffPct.ToString('F0'))% vs BR`n"
                $msg += "_(cambio fijo del programa: 7.500 PYG y 5,2 R$ por USD, no el del día)_"
                if ($sendResumen) {
                    $novedades += "$dirPy $sgnPy$($pyDelta.ToString('F1'))% (mayorista Asunción): PYG $($pyAnt.ToString('N0')) → PYG $($pyUlt.ToString('N0'))/caja"
                } else {
                    $alertasFire += @{ tipo='py'; msg=$msg }
                }
                $waState['py_last_precio'] = $pyUlt.ToString()
            }
        }
    }

    # ===== ECUADOR (Tridge FOB) =====
    # [27/09/2026] Ecuador fuera del WhatsApp (Gonzalo: "no la tenemos en cuenta, va por otro canal de ventas");
    # sigue en index_ecuador.html. Para volver a mandarlo, $WA_ECUADOR = $true.
    $WA_ECUADOR = $false
    if ($WA_ECUADOR -and $waConfig.alerts.movimientos_precio -and $script:ecHasNewExport -and $script:ecLastPoint) {
        $ecP = [double]$script:ecLastPoint.usd_box
        $ecD = $script:ecLastPoint.date
        $ecPmsBox = $script:EC_PMS_USD_CAJA
        $spread = (($ecP - $ecPmsBox) / $ecPmsBox) * 100
        $sgnEc = if ($spread -ge 0) {"+"} else {""}
        $msgEc = "🍌 *ALMAR · 🇪🇨 Ecuador spot FOB*`n"
        $msgEc += "Nuevo punto $(Get-FechaCortaWA $ecD) : *USD $($ecP.ToString('F2'))/caja*`n"
        $novEc = "🇪🇨 Ecuador FOB: punto nuevo $(Get-FechaCortaWA $ecD), USD $($ecP.ToString('F2'))/caja"
        if ($script:ecPrevLastPoint) {
            $prevP = [double]$script:ecPrevLastPoint.usd_box
            $prevD = $script:ecPrevLastPoint.date
            if ($prevP -ne 0) { $delta = (($ecP - $prevP) / $prevP) * 100 } else { $delta = 0 }
            $sgnPrev = if ($delta -ge 0) {"+"} else {""}
            $msgEc += "vs $(Get-FechaCortaWA $prevD) : USD $($prevP.ToString('F2')) ($sgnPrev$($delta.ToString('F1'))%)`n"
            $novEc += " ($sgnPrev$($delta.ToString('F1'))% vs $(Get-FechaCortaWA $prevD))"
        }
        $msgEc += "vs PMS USD $($ecPmsBox.ToString('F2')) : *$sgnEc$($spread.ToString('F0'))%*`n`n"
        if ($spread -gt 50) {
            $msgEc += "_Demanda externa fuerte — productor cobra muy arriba del piso_"
        } elseif ($spread -lt -10) {
            $msgEc += "_Spot BAJO el PMS — sobreoferta o rechazo_"
        } else {
            $msgEc += "_Spot cerca del PMS — mercado equilibrado_"
        }
        if ($sendResumen) { $novedades += $novEc } else { $alertasFire += @{ tipo='ecuador'; msg=$msgEc } }
    }

    # ===== RESUMEN SEMANAL =====
    # Dispara: Miércoles (mid-week check) o Viernes (post-Cepea publish) o >=3 días sin resumen
    # $sendResumen se decide arriba, antes de las alertas de evento (17/09/2026).
    if ($waConfig.alerts.resumen_semanal) {
        if ($sendResumen) {
            # ------------------------------------------------------------------
            # Resumen semanal - reescrito 04/09/2026.
            #
            # Regla: cada linea lleva la FECHA del dato que muestra y ninguna
            # afirma algo que no salga de un numero calculado mas arriba. Si una
            # fuente quedo vieja, se nota por su propia fecha (Ecuador estuvo 42
            # dias sin actualizar y nadie se entero: esta es la proteccion, en vez
            # del bloque "Salud" que se saco). Las fallas del pipeline ya tienen su
            # propia alerta ('fallas'), asi que no se repiten aca. Sin footer.
            # ------------------------------------------------------------------
            function Get-FechaCorta { param([string]$iso) try { ([DateTime]::Parse($iso)).ToString('dd/MM') } catch { $iso } }
            function Get-PctTxt { param([double]$v, [int]$dec = 0) $s = if ($v -ge 0) {'+'} else {''}; "$s$($v.ToString('F' + $dec))%" }
            function Get-SigTxt { param([int]$s) if ($s -gt 0) { "+$s" } else { "$s" } }
            function Get-DiasTxt { param([int]$n) if ($n -eq 1) { "1 día" } else { "$n días" } }

            # Delta semanal para contexto
            $deltaSemPct = $null
            $precioSemAnt = $null
            if ($nanica.Count -ge 2) {
                $precioSemAnt = [double]$nanica[-2].precio
                $deltaSemPct = (($oppLast - $precioSemAnt) / $precioSemAnt) * 100
            }
            # vs promedio historico del mes (calendario)
            $vsProm = (($oppLast - $oppPM) / $oppPM) * 100

            $msg = "🍌 *ALMAR · Resumen semanal $((Get-Date).ToString('dd/MM'))*`n`n"

            # --- Novedades: lo que antes salia como mensaje aparte en la misma
            #     corrida (Cepea +-15%, PY +-10%, punto nuevo de Ecuador). Solo si hay.
            if ($novedades.Count -gt 0) {
                $msg += "*⚡ Novedades*`n" + ($novedades -join "`n") + "`n`n"
            }

            # --- Cepea: precio por kg y POR CAJA (x 22 kg; Gonzalo 27/09/2026: "1,18 x 22 kilos es el valor caja y
            #     comparamos con lo que compramos nosotros"), variacion semanal y 3 sem, y el calendario en la
            #     misma linea (antes era un bloque aparte; el resumen "muy cargado" se achico el 27/09).
            $cepCaja = $oppLast * $KG_CAJA_NETO
            # [02/10/2026] Gonzalo: "eso que es???? todo desordenado": una idea por linea. Kilo con sus variaciones; caja de
            # 22 kg y caja con servicios; el historico del mes (de donde sale el %); y Almar en su propio bloque con las
            # dos comparaciones (contra la caja Cepea y contra Cepea + servicios).
            # [03/10/2026] Gonzalo: "cuanto cerro el kilo por semana; cuanto pagamos nosotros na roca, mas servicios; me
            #     gustaria el valor del kilo de San Pablo tambien". Cepea en R$/kg: Santa Catarina y Sao Paulo (Vale do
            #     Ribeira, region 52 del paso 2b), cada uno con su variacion semanal. Almar: caja y kilo na roca, y con
            #     servicios. Sin caja Cepea, sin historico (eso queda en la Lectura) y sin comparaciones cruzadas.
            function Get-VarSemTxt { param($serie) $s = @($serie); if ($s.Count -lt 2 -or [double]$s[-2].precio -le 0) { return "" }; $d = (([double]$s[-1].precio - [double]$s[-2].precio) / [double]$s[-2].precio) * 100; $dR = [math]::Round($d, 1); if ($dR -gt 0) { return " · subió $($dR.ToString('0.#'))% en la semana" }; if ($dR -lt 0) { return " · bajó $([math]::Abs($dR).ToString('0.#'))% en la semana" }; return " · igual que la semana pasada" }
            $msg += "*💰 Cepea* 🇧🇷 R$/kg sem $(Get-FechaCorta $nanica[-1].fecha)`n"   # [07/10/2026] formato de Gonzalo
            $msg += "SC: *$($oppLast.ToString('F2'))*$(Get-VarSemTxt $nanica)`n"
            $spReg = $null; try { if ($regiones) { $spReg = @($regiones | Where-Object { [int]$_.id -eq 52 }) | Select-Object -First 1 } } catch {}
            if ($spReg -and $spReg.serie -and @($spReg.serie).Count -gt 0) {
                $spS = @($spReg.serie); $spUlt = $spS[-1]
                $spTag = if ([string]$spUlt.fecha -ne [string]$nanica[-1].fecha) { " (dato del $(Get-FechaCorta $spUlt.fecha))" } else { "" }
                $msg += "SP: *$(([double]$spUlt.precio).ToString('F2'))*$(Get-VarSemTxt $spS)$spTag`n"
            }
            $msg += "`n"
            # [07/10/2026] Carape va DESPUES de Cepea (Gonzalo pego el orden que quiere: Cepea, Carape, Almar, Clima, Plan de Cargas, Lectura)
            # --- Paraguay: fecha del dato SIMA, variacion vs medicion anterior y el
            #     tipo de cambio que se usa (fijo en el script) declarado en el texto.
            if ($null -ne $pyData -and $pyData.precio_caja_pyg -gt 0) {
                $pyKg = if ($pyData.kg_caja_aprox) { [double]$pyData.kg_caja_aprox } else { 24 }
                $PYG_USD = 7500.0
                $pyUsdKg = ([double]$pyData.precio_caja_pyg / $PYG_USD) / $pyKg
                $brUsdKg = ($oppLast + $SERVICIOS_CAJA / $KG_CAJA_NETO) / 5.2   # servicios por kg (antes 0,73 fijo = 16/22), TC 5,2
                $diffPct = (($pyUsdKg - $brUsdKg) / $brUsdKg) * 100
                $pyFecha = ''; $pyVar = ''
                if ($pyData.serie -and @($pyData.serie).Count -ge 1) {
                    $pyOrd = @($pyData.serie | Sort-Object fecha)
                    $pyFecha = " (SIMA $(Get-FechaCorta $pyOrd[-1].fecha))"
                    if ($pyOrd.Count -ge 2 -and [double]$pyOrd[-2].precio_caja_pyg -gt 0) {
                        $pyD = (([double]$pyOrd[-1].precio_caja_pyg - [double]$pyOrd[-2].precio_caja_pyg) / [double]$pyOrd[-2].precio_caja_pyg) * 100
                        $pyR = [math]::Round($pyD, 1)
                        $pyVar = " · " + $(if ($pyR -gt 0) { "subió $($pyR.ToString('0.#'))%" } elseif ($pyR -lt 0) { "bajó $([math]::Abs($pyR).ToString('0.#'))%" } else { "igual que" }) + " $(if ($pyR -ne 0) { 'vs ' })el $(Get-FechaCorta $pyOrd[-2].fecha)"
                    }
                }
                # [03/10/2026] tres renglones: fuente, caja en guaranies con su variacion, y el kilo en dolares contra Brasil
                $dR = [math]::Round($diffPct)
                $msg += "🇵🇾 *Carapé*$($pyFecha)`n"   # [07/10/2026] bandera adelante (formato de Gonzalo)
                $msg += "Caja: PYG $(([double]$pyData.precio_caja_pyg).ToString('N0'))$pyVar`n"
                $msg += "USD $($pyUsdKg.ToString('F2'))/kg · $([math]::Abs($dR))% $(if ($dR -lt 0) { 'más barato' } elseif ($dR -gt 0) { 'más caro' } else { 'igual' }) que Brasil`n`n"
            }
            # [03/10/2026] Gonzalo: "na roca esta mal: yo pague 20 reales y algunos 25, mas los 18 de servicios". El precio de la
            #     planilla cargas 2026.xlsx (36, 43, 40...) YA incluye los servicios: na roca = precio - 18. Se muestra derivado.
            # [05/12/2026] Gonzalo: "para que quiero esa informacion... los mensajes tienen que contener informacion util": si la ultima
            #     semana de la planilla tiene 2+ semanas, el bloque Almar NO sale (antes salia el precio viejo con el cartel "hace N sem sin cargas").
            $alViejo = $true
            if ($almarSemanas.Count -gt 0) { $alViejo = ([math]::Floor(((Get-Date) - [DateTime]::Parse($almarSemanas[-1].fecha)).TotalDays / 7) -ge 2) }
            if ($almarSemanas.Count -gt 0 -and -not $alViejo) {
                $alU = $almarSemanas[-1]; $alCaja = [double]$alU.precio_avg_caja
                $semSin = [math]::Floor(((Get-Date) - [DateTime]::Parse($alU.fecha)).TotalDays / 7)
                $alRoca = $alCaja - $SERVICIOS_CAJA; $alKg = $alCaja / $KG_CAJA_NETO; $alRocaKg = $alRoca / $KG_CAJA_NETO
                # [03/10/2026] renglones de <= 38 caracteres para que no se partan en el celular (captura de Gonzalo)
                # [05/12/2026] Gonzalo: "me gustaria colocar el precio que Almar paga esa semana" y "tiene que haber un comparativo de como esta
                #     Cepea y como paga Almar, ojo ahi". Misma base: Cepea SC (cacho na roca, R$/kg) x 22 kg + 18 de servicios contra la caja que
                #     paga Almar (el precio dictado ya es "todo incluido": na roca + servicios; Gonzalo 05/12 confirmo las dos cosas).
                $cepKgAl = $(if ($nanica.Count) { [double]$nanica[-1].precio } else { 0 })
                if ($cepKgAl -gt 0) {
                    $cepCajaAl = $cepKgAl * $KG_CAJA_NETO + $SERVICIOS_CAJA
                    $difAl = $alCaja - $cepCajaAl; $difAlPct = [math]::Round($difAl / $cepCajaAl * 100)
                    $msg += "*🚚 Almar vs Cepea* — sem $(Get-FechaCorta $alU.fecha)`n$($alU.cargas) cargas, R$/caja`n"
                    $msg += "Cepea + servicios: $($cepCajaAl.ToString('F2'))`n"
                    $msg += "Almar paga: *$($alCaja.ToString('F2'))* = $($alKg.ToString('F2'))/kg`n"
                    if ([math]::Abs($difAl) -lt 0.005) { $msg += "👉 Almar paga igual que Cepea`n" }
                    else { $msg += "👉 Almar paga $([math]::Abs($difAl).ToString('F2')) $(if ($difAl -lt 0) { 'menos' } else { 'más' }) ($(if ($difAlPct -gt 0) { '+' } elseif ($difAlPct -lt 0) { '−' })$([math]::Abs($difAlPct))%)`n" }
                    $msg += "Na roça: Cepea $($cepKgAl.ToString('F2')) · Almar $($alRocaKg.ToString('F2'))/kg`n`n"
                } else {
                    $msg += "*🚚 Almar* —`nsem $(Get-FechaCorta $alU.fecha), $($alU.cargas) cargas, R$/caja`n"
                    $msg += "Almar paga: *$($alCaja.ToString('F2'))* = $($alKg.ToString('F2'))/kg`n`n"
                }
            }

            # --- [27/09/2026] El bloque "Score: N · NIVEL" con su descomposicion salio del resumen (Gonzalo:
            #     "para que el score 1? que dato te da?"): el numero solo no dice nada; el score sigue
            #     calculandose (dispara las alertas Oportunidad/STOP y elige la frase de Sugerencia al final).
            #     Queda en la consola (Write-Host "Score: ...") y en index_brasil. Para volver a mostrarlo:
            #     $msg += "*🎯 Score: $oppScore · $oppLevel*`n" + "Cepea $(Get-SigTxt $oppCepeaSig) · calendario $(Get-SigTxt $oppZonaSig) · spread $(Get-SigTxt $oppSpreadSig) · clima $(Get-SigTxt $oppClimaSig)`n`n"

            # --- Clima. Primero la semana PASADA por zona (pedido de Gonzalo 24/09/2026:
            #     "hizo casi 35 grados toda la semana en Tembiapora y no figura"): max/min
            #     de los ultimos 7 dias segun Open-Meteo (modelo, no estacion), con dias
            #     >=32 y <=14. Despues los prox 7 dias, con los mismos umbrales que usan
            #     las alertas del script (frio <=14, helada <=2, calor >=32, lluvia >=50mm).
            #     [27/09/2026] version compacta ("lo veo muy cargado"): solo las zonas con algo que avisar, una
            #     linea para la semana pasada y otra para los 7 dias; nombres cortos (sin parentesis).
            #     [02/10/2026] Gonzalo: "el clima lo quiero por lineas, cada departamento y enter; esta todo junto, no se lee
            #     bien". Una linea por zona: bandera, nombre con tilde, max/min de la semana pasada (con 🔥/🥶/🌧️ si hubo
            #     dias >=32, <=14 o >=50 mm) y, en la misma linea, los avisos de los proximos 7 dias o "sin avisos".
            function Get-ZonaCorta { param([string]$s) $n = (($s -replace '\s*\(.*?\)', '') -replace '^Paraguay MS$', 'Caaguazú').Trim(); $tildes = @{ 'Tembiapora' = 'Tembiaporã'; 'Toro Piru' = 'Toro Pirú'; 'Yapacani' = 'Yapacaní'; 'Caaguazu' = 'Caaguazú' }; if ($tildes.ContainsKey($n)) { $tildes[$n] } else { $n } }
            $banderaEmoji = @{ BR = '🇧🇷'; PY = '🇵🇾'; BO = '🇧🇴' }
            # [03/10/2026] Gonzalo: "pones la bandera y la inicial del lugar, asi se acorta el renglon": siglas + leyenda en el titulo
            $siglaZona = @{ 'Luiz Alves' = 'LA'; 'Guaramirim' = 'G'; 'Tembiaporã' = 'T'; 'Caaguazú' = 'C'; 'Toro Pirú' = 'TP'; 'Yapacaní' = 'Y' }
            function Get-SiglaZona { param([string]$n) if ($siglaZona.ContainsKey($n)) { $siglaZona[$n] } else { (($n -split '\s+') | ForEach-Object { $_.Substring(0, 1).ToUpper() }) -join '' } }
            $leyenda = @(); foreach ($r in $climaData) { $nz = Get-ZonaCorta $r.ciudad; $leyenda += "$(Get-SiglaZona $nz) $nz" }
            # [03/10/2026] formato compacto para el celular (<= 38 caracteres por renglon): "🇧🇷 LA 30/14 🥶 69mm → 26/16 60mm 🌧️"
            #     = semana pasada max/min y lluvia, flecha, proximos 7 dias max/min y lluvia; los avisos van como emoji al final.
            $msg += "*🌡️ Clima* máx/mín °C y lluvia · pasada → próx 7d`n"   # [07/10/2026] sin la leyenda de siglas (formato de Gonzalo)
            foreach ($r in $climaData) {
                $flag = if ($banderaEmoji.ContainsKey([string]$r.bandera)) { $banderaEmoji[[string]$r.bandera] } else { [string]$r.bandera }
                $linea = "$flag $(Get-SiglaZona (Get-ZonaCorta $r.ciudad)) "
                $sp = $r.semana_pasada
                if ($null -ne $sp -and $null -ne $sp.tmax_c -and $null -ne $sp.tmin_c) {
                    $nHot = 0; $nCold = 0
                    if ($null -ne $sp.dias_max32) { $nHot = [int]$sp.dias_max32 }
                    if ($null -ne $sp.dias_min14) { $nCold = [int]$sp.dias_min14 }
                    $nCold = $(if ([double]$sp.tmin_c -le 10) { 1 } else { 0 })   # [04/11/2026] Gonzalo: "sticker de frio solo si figura de 10 grados para abajo" (antes 14)
                    $linea += $(if ($nHot -gt 0) { "🔥" } else { "" }) + ([double]$sp.tmax_c).ToString('F0') + "/" + ([double]$sp.tmin_c).ToString('F0') + $(if ($nCold -gt 0) { "🥶" } else { "" })
                    if ($null -ne $sp.lluvia_total_mm -and [double]$sp.lluvia_total_mm -ge 1) { $linea += " $(([double]$sp.lluvia_total_mm).ToString('F0'))mm" }
                } else { $linea += "s/d" }
                # proximos 7 dias: siempre los numeros (max de las maximas, min de las minimas, lluvia total) y, si corresponde,
                # los avisos. Gonzalo 02/10: "proximos sin aviso????": decir "sin avisos" solo no sirve.
                $fc = @($r.forecast_7d)
                $partes = @()
                if ($fc.Count -gt 0) {
                    $tmaxs = @($fc | Where-Object { $null -ne $_.tmax } | ForEach-Object { [double]$_.tmax }); $tmins = @($fc | Where-Object { $null -ne $_.tmin } | ForEach-Object { [double]$_.tmin })
                    $mmTot = ($fc | Where-Object { $null -ne $_.lluvia } | ForEach-Object { [double]$_.lluvia } | Measure-Object -Sum).Sum
                    $frios  = @($fc | Where-Object { $null -ne $_.tmin -and [double]$_.tmin -le 10 })   # [04/11/2026] 🥶 solo con 10 °C o menos (antes 14)
                    $helada = @($fc | Where-Object { $null -ne $_.tmin -and [double]$_.tmin -le 2 })
                    $calor  = @($fc | Where-Object { $null -ne $_.tmax -and [double]$_.tmax -ge 32 })
                    $lluvia = @($fc | Where-Object { $null -ne $_.lluvia -and [double]$_.lluvia -ge 50 })
                    # avisos como emoji pegados a los numeros: ❄️ helada, 🥶 dias <=14, 🔥 dias >=32, 🌧️ dia >=50 mm o semana >=100 mm
                    $avisoFc = ""
                    if ($helada.Count -gt 0) { $avisoFc += "❄️" }
                    if ($frios.Count -gt 0) { $avisoFc += "🥶" }
                    if ($calor.Count -gt 0) { $avisoFc += "🔥" }
                    if ($lluvia.Count -gt 0 -or [double]$mmTot -ge 100) { $avisoFc += "🌧️" }
                    $linea += " → $(($tmaxs | Measure-Object -Maximum).Maximum.ToString('F0'))/$(($tmins | Measure-Object -Minimum).Minimum.ToString('F0')) $(([double]$mmTot).ToString('F0'))mm" + $(if ($avisoFc) { " $avisoFc" } else { "" })
                } else { $linea += " → s/d" }
                $msg += $linea + "`n"
            }
            $msg += "`n"

            # --- (27/09/2026: el bloque "Modelo 4 sem" salio del resumen, era casi todo calendario; sigue en index_proyeccion)


            # --- (27/09/2026: Ecuador fuera del resumen, va por otro canal de ventas; sigue en index_ecuador)

            # --- Plan de Cargas (Aloha): SOLO lo que se pidio, sin detalle. Gonzalo,
            #     24/09/2026, sobre el primer resumen con el bloque: "las cargas no
            #     quiero detalles, tenes que decir lo que se pidio y listo". Camiones y
            #     cajas por semana de carga (esta semana y la que viene), y nada mas:
            #     sin productores, sin estados, sin en camino / deposito / ultima
            #     descarga. Eso queda en los paneles. Se lee de la API en el paso 3b;
            #     si fallo, se dice que es cache y de cuando.
            # [03/10/2026] Gonzalo: "Plan de Cargas es lo que yo te paso; Aloha no actualiza las cargas hasta el lunes, por eso
            #     no estan nunca". Entonces el bloque muestra LO DICTADO (plan_compras.xlsx via plan_compras.json) para esta
            #     semana y la que viene, por origen, y usa Aloha solo como control de la semana PASADA (que el lunes ya
            #     esta cargada): dictados vs registrados.
            function Get-CamTxt { param([int]$n) if ($n -eq 1) { "1 camión" } else { "$n camiones" } }
            $pcDictSem = @{}   # lunes de la semana de carga -> @{ BR; PY; BO; n }
            try {
                $pcjPath2 = Join-Path $base "plan_compras\plan_compras.json"
                if (Test-Path $pcjPath2) {
                    $pcj2 = Get-Content $pcjPath2 -Raw -Encoding UTF8 | ConvertFrom-Json
                    if ($pcj2.dictadas_por_semana) {
                        # lo dictado completo (antes de descontar lo que Aloha ya tiene): lo arma generar_datos.ps1
                        foreach ($pp in $pcj2.dictadas_por_semana.PSObject.Properties) { $pcDictSem[[string]$pp.Name] = @{ BR = [int]$pp.Value.BR; PY = [int]$pp.Value.PY; BO = [int]$pp.Value.BO; n = [int]$pp.Value.n } }
                    } else {
                        foreach ($c in $pcj2.camiones) {
                            if ([string]$c.fuente -ne 'plan_compras') { continue }
                            $lunC = [DateTime]$c.carga
                            $lunC = $(if ($lunC.DayOfWeek -eq [DayOfWeek]::Sunday) { $lunC.AddDays(1) } else { $lunC.AddDays(-((([int]$lunC.DayOfWeek) + 6) % 7)) })   # domingo = semana que arranca (PY carga domingo)
                            $kk = $lunC.ToString('yyyy-MM-dd')
                            if (-not $pcDictSem.ContainsKey($kk)) { $pcDictSem[$kk] = @{ BR = 0; PY = 0; BO = 0; n = 0 } }
                            $o = [string]$c.origen; if ($pcDictSem[$kk].ContainsKey($o)) { $pcDictSem[$kk][$o]++ }; $pcDictSem[$kk].n++
                        }
                    }
                }
            } catch {}
            if ($pcDictSem.Count -gt 0 -or $null -ne $planResumen) {
                $msg += "*🚛 Plan de Cargas* (lo dictado)`n"
                $lunesPc = (Get-Date).Date
                $lunesPc = $(if ($lunesPc.DayOfWeek -eq [DayOfWeek]::Sunday) { $lunesPc.AddDays(1) } else { $lunesPc.AddDays(-((([int]$lunesPc.DayOfWeek) + 6) % 7)) })
                foreach ($offPc in 0, 7) {
                    $kSem = $lunesPc.AddDays($offPc).ToString('yyyy-MM-dd')
                    if ($pcDictSem.ContainsKey($kSem)) {
                        $d = $pcDictSem[$kSem]
                        $porO = @(); foreach ($o in 'BR', 'PY', 'BO') { if ($d[$o] -gt 0) { $porO += "$o $($d[$o])" } }
                        $msg += "Sem $(Get-FechaCorta $kSem): $(Get-CamTxt $d.n) ($($porO -join ', '))`n"
                    } else { $msg += "Sem $(Get-FechaCorta $kSem): sin cargas dictadas`n" }
                }
                # control de la semana pasada contra Aloha: APAGADO el 07/10/2026 (Gonzalo: "semana 28 tenes que sacarlo, solo tiene
                # que ir dos semanas para adelante"). El codigo queda por si vuelve; para reactivarlo sacar el $false.
                if ($false -and $null -ne $planResumen) {
                    $kAnt = $lunesPc.AddDays(-7).ToString('yyyy-MM-dd')
                    $sw = @($planResumen.semanas | Where-Object { $_.semana_lunes -eq $kAnt }) | Select-Object -First 1
                    if ($sw) {
                        $dAnt = if ($pcDictSem.ContainsKey($kAnt)) { $pcDictSem[$kAnt].n } else { 0 }
                        $cajasTxt = ""
                        if ([int]$sw.camiones -gt 0) { $promCaj = [double]$sw.cajas / [int]$sw.camiones; if ($promCaj -ge 500 -and $promCaj -le 1300) { $cajasTxt = ", $(([int]$sw.cajas).ToString('N0')) cajas" } else { Write-Host "    Plan de Cargas: cajas de la semana $kAnt omitidas del WhatsApp (promedio $([math]::Round($promCaj)) por camion no es creible)" -ForegroundColor DarkYellow } }
                        $msg += "Sem $(Get-FechaCorta $kAnt) en Aloha: $(Get-CamTxt $sw.camiones)$cajasTxt`n(dictados: $dAnt)`n"
                        # diagnostico (solo consola/log): cajas por camion tal como vienen de la API
                        try { if ($porSemana -and $porSemana.ContainsKey($kAnt)) { foreach ($cpc in @($porSemana[$kAnt])) { Write-Host "      [diag plan $kAnt] $(([string]$cpc.productor).Trim()) carga=$($cpc.fecha_carga) status=$($cpc.status) mic=$($cpc.cajas_mic) desc=$($cpc.cajas_desc) pallets=$($cpc.cant_pallet) placa=$($cpc.placa_camion) carpeta=$($cpc.carpeta_import) factura=$($cpc.factura) -> usa $(Get-CajasCamionPlan $cpc $cargasPlan)" -ForegroundColor DarkGray } } } catch {}
                    }
                }
                $msg += "`n"
            }

            # --- [07/10/2026] El bloque "Plan de compras" (cierre del sabado, faltan N camiones) SALIO del resumen: Gonzalo pego el
            #     formato que quiere y no lo trae. Esa cuenta va en los dos mensajes "Descargas semana" del martes
            #     (PORONGA_WA_DESCARGAS=1, Get-DescargasSemanaTexto). Get-PlanComprasLineas queda definida por si vuelve.

            # --- (27/09/2026: el bloque "Almar" se junto con el de Cepea, arriba: mismo precio en dos lugares)

            # --- Lectura final. [27/09/2026] Antes era "Sugerencia": la frase del nivel del score ("Compras
            #     normales" / "Cautela - senales combinadas negativas" / ...) mas, si el calendario divergia del
            #     precio, la de Get-AccionZona ("Ventana atipica ... evaluar compra"). Gonzalo: "que es eso????":
            #     las dos frases se contradecian (el score daba Cautela por el spread y el frio, que no son
            #     razones para no comprar). Ahora es UNA oracion con datos, sin score: precio real contra el
            #     historico del mes y tendencia de 3 semanas, y como viene pagando Almar contra Cepea+servicios
            #     (ultimas 4 semanas, mismo $spreadAvg del score). El score sigue en las alertas Oportunidad/STOP.
            $ladoL = if ($vsProm -lt 0) { "bajo" } else { "sobre" }
            # [02/10/2026] el 02/10 salio "estable en 3 sem (+10%)" con el Cepea cayendo 13,6% en la semana: primero la semana,
            # despues las 3 semanas, y los umbrales sobre el valor redondeado (+9,7 se mostraba como +10 y decia "estable").
            $d1 = if ($null -ne $deltaSemPct) { [math]::Round($deltaSemPct) } else { 0 }
            $d3 = [math]::Round($pctChg3w)
            $tendL = if ([math]::Abs($d1) -ge 5) { "$(if ($d1 -gt 0) { 'subió' } else { 'bajó' }) $([math]::Abs($d1))% esta semana ($(Get-PctTxt $pctChg3w) en 3 sem)" }
                     elseif ($d3 -ge 10) { "subiendo ($(Get-PctTxt $pctChg3w) en 3 sem)" }
                     elseif ($d3 -le -10) { "bajando ($(Get-PctTxt $pctChg3w) en 3 sem)" }
                     else { "estable ($(Get-PctTxt $pctChg3w) en 3 sem)" }
            $msg += "*👉 Lectura*`nPrecio $([math]::Abs([math]::Round($vsProm)))% $ladoL el histórico de $nombreMes, $tendL."
            # [05/12/2026] Gonzalo: "que no se duplique la informacion": con el bloque "Almar vs Cepea" de la semana arriba, este renglon
            #     (lo mismo en promedio de 4 semanas, con otro numero) no sale.
            if ($spreadAvg -ne 0 -and $alViejo) {
                $absSp = [math]::Abs($spreadAvg).ToString('F1')
                # [19/12/2026] decia "(ultimas 4 sem)" con el dato de pagos viejo (esta linea solo sale si tiene 2+ semanas): ahora dice hasta cuando llega.
                $hastaSp = '4 sem con dato'
                try { $uSp = @($almarSemanas | Where-Object { [double]$_.precio_avg_caja -gt 0 } | Select-Object -Last 1); if ($uSp.Count) { $hastaSp = "4 sem con dato, hasta el $(([DateTime]::Parse($uSp[0].fecha)).ToString('dd/MM'))" } } catch {}
                $msg += "`n"
                if ($spreadAvg -le -2)   { $msg += "Almar pagó R$ $absSp/caja por debajo de Cepea+servicios ($hastaSp)." }
                elseif ($spreadAvg -ge 2) { $msg += "Almar pagó R$ $absSp/caja por encima de Cepea+servicios ($hastaSp)." }
                else                      { $msg += "Almar pagó en línea con Cepea+servicios ($hastaSp)." }
            }
            $alertasFire += @{ tipo='resumen'; msg=$msg }
        }
    }

    # ===== FALLAS DEL PIPELINE (alerta propia, no espera al resumen) =====
    # Antes una falla en el paso 1 mataba el script ANTES de WhatsApp: fallaba
    # justo de la forma que apaga el aviso. Esta alerta existe para que eso no
    # vuelva a pasar en silencio.
    # [01/01/2027] Gonzalo: "no me pueden llegar esos mensajes". El 403 de Cepea en el servidor es permanente (lo baja la
    # laptop con Edge): las fallas de descarga de Cepea quedan en el log y no van por WhatsApp.
    $fallasWA = @($script:fallosPipeline | Where-Object { [string]$_.paso -notlike 'Cepea*' })
    if ($fallasWA.Count -gt 0 -and $waConfig.alerts.fallas_pipeline -ne $false) {
        $ultFalla = $null
        if ($waState.ContainsKey('ts_fallas')) {
            try { $ultFalla = [DateTime]::Parse($waState['ts_fallas']) } catch {}
        }
        # firma de las fallas actuales: si es la misma de la ultima vez, no repetir
        # antes de 24h (sino spamea todas las corridas mientras el sitio este caido)
        $firma = (($fallasWA | ForEach-Object { $_.paso }) | Sort-Object) -join '|'
        $firmaPrev = if ($waState.ContainsKey('firma_fallas')) { [string]$waState['firma_fallas'] } else { '' }
        $mandar = $true
        if ($firma -eq $firmaPrev -and $null -ne $ultFalla -and ((Get-Date) - $ultFalla).TotalHours -lt 24) { $mandar = $false }
        if ($mandar) {
            # [01/01/2027] Gonzalo: "que avise que hay falla y yo verifico": aviso corto, sin el detalle tecnico (queda en el log)
            $mf = "🚨 *ALMAR · Hay una falla en la actualización*`n"
            foreach ($f in $fallasWA) {
                $mf += "$($f.paso)`n"
            }
            $mf += "_Para verificar._"
            $alertasFire += @{ tipo='fallas'; msg=$mf }
            $waState['firma_fallas'] = $firma
        }
    }

    # ===== CEPEA SIN PUBLICAR (solo viernes) =====
    # [01/01/2027] Gonzalo: "por que no avisa que Cepea no publico los valores en vez de mandar una falla" / "solo los viernes".
    # Si el viernes a la hora del resumen no hay semana nueva, sale un aviso corto a los mismos numeros del resumen, una vez por viernes.
    $hoyWA = (Get-Date).Date
    if ($sinPrecioNuevo -and $cepeaFechaWA -ne '' -and $hoyWA.DayOfWeek -eq [DayOfWeek]::Friday -and (Get-Date).Hour -ge 19) {
        $yaAvisado = $(if ($waState.ContainsKey('cepea_sin_publicar_dia')) { [string]$waState['cepea_sin_publicar_dia'] } else { '' })
        if ($yaAvisado -ne $hoyWA.ToString('yyyy-MM-dd')) {
            $pSP = ([double]$nanica[-1].precio).ToString('0.00', [Globalization.CultureInfo]::InvariantCulture).Replace('.', ',')
            $mSP = "📊 *Cepea no publicó valores esta semana.*`nÚltimo dato: $(([DateTime]$nanica[-1].fecha).ToString('dd/MM')) (Norte SC $pSP R`$/kg)."
            $alertasFire += @{ tipo='cepea_sin_publicar'; msg=$mSP }
            $waState['cepea_sin_publicar_dia'] = $hoyWA.ToString('yyyy-MM-dd')
        }
    }

    # ---- Deteccion de corrida atrasada ----
    # Slots del Task Scheduler: viernes 19:00 y miercoles 12:00. Si la PC estuvo
    # apagada el trigger de logon dispara la corrida horas (o dias) despues, y el
    # mensaje llega fuera de hora sin que se note. Lo marcamos en el propio mensaje.
    $slotsProgramados = @(
        @{ dow = [DayOfWeek]::Friday;    hora = 20; min = 30 },   # [13/11/2026] era 19:00: Cepea publica el viernes ~19:00
        @{ dow = [DayOfWeek]::Wednesday; hora = 12; min = 0 }
    )
    $ahora = Get-Date
    $slotPrevisto = $null
    foreach ($s in $slotsProgramados) {
        $d = $ahora.Date
        while ($d.DayOfWeek -ne $s.dow) { $d = $d.AddDays(-1) }
        $cand = $d.AddHours($s.hora).AddMinutes($s.min)
        if ($cand -gt $ahora) { $cand = $cand.AddDays(-7) }   # el slot de hoy todavia no llego
        if ($null -eq $slotPrevisto -or $cand -gt $slotPrevisto) { $slotPrevisto = $cand }
    }

    # Si una corrida previa ya cubrio este slot, no hay atraso: es una corrida extra
    # (logon o manual). Solo avisamos cuando el slot quedo sin servir.
    $slotYaServido = $false
    if ($waState.ContainsKey('ts_corrida')) {
        try { $slotYaServido = [DateTime]::Parse($waState['ts_corrida']) -ge $slotPrevisto } catch {}
    }

    $bannerAtraso = ''
    $horasAtraso = ($ahora - $slotPrevisto).TotalHours
    if ($horasAtraso -ge 2 -and -not $slotYaServido) {
        $etiqueta = if ($horasAtraso -ge 48) { "{0:N0} dias" -f ($horasAtraso / 24) }
                    elseif ($horasAtraso -ge 24) { "1 dia {0:N0}h" -f ($horasAtraso - 24) }
                    else { "{0:N0}h" -f $horasAtraso }
        $slotTxt = $slotPrevisto.ToString('dddd HH:mm')
        $bannerAtraso = "⚠️ *ATRASADO $etiqueta* — programado para $slotTxt, la PC estuvo apagada. Los datos son de este envio.`n`n"
        Write-Host "    ATRASO: $etiqueta respecto del slot $($slotPrevisto.ToString('yyyy-MM-dd HH:mm'))" -ForegroundColor Yellow
    }

    # Enviar respetando silencio (en modo prueba: solo el resumen, siempre, con encabezado PRUEBA)
    if ($waPrueba) { $bannerAtraso = "🧪 *PRUEBA — así saldría el resumen* (corrida manual del $((Get-Date).ToString('dd/MM HH:mm')); no es el envío del miércoles)`n`n" }
    foreach ($a in $alertasFire) {
        if ($waPrueba -and $a.tipo -ne 'resumen') { continue }
        if ($waPrueba -or (Can-Send $a.tipo)) {
            if ($waPrueba) {
                # en modo prueba el texto tambien va a la consola/log (dry: solo eso; 1: ademas se manda)
                Write-Host "    ----- RESUMEN ($(if ($waDry) { 'dry: no se manda' } else { 'prueba: se manda' })) -----" -ForegroundColor Magenta
                Write-Host ($bannerAtraso + $a.msg)
                Write-Host "    ----- fin del resumen ($(($bannerAtraso + $a.msg).Length) caracteres) -----" -ForegroundColor Magenta
                if ($waDry) { continue }
            }
            Write-Host "    WA -> $($a.tipo):"
            $envio = Send-WA ($bannerAtraso + $a.msg)
            if ($envio.ok) {
                $col = if ($envio.todos) { 'Green' } else { 'Yellow' }
                $det = if ($envio.todos) { '' } else { " - NO le llego a: $($envio.fallidos -join ', ')" }
                Write-Host ("      => {0}/{1} entregados{2}" -f $envio.enviados.Count, $envio.total, $det) -ForegroundColor $col
                $waState["ts_$($a.tipo)"] = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
                if ($a.tipo -eq 'resumen' -and -not $waPrueba) { $waState['cepea_fecha_enviada'] = $cepeaFechaWA }   # [13/11/2026] esta semana de Cepea ya se mando: no se repite
                Start-Sleep -Milliseconds 500  # Whapi acepta ~10 msg/s, margen amplio
            } else {
                Write-Host ("      => 0/{0} entregados - alerta '{1}' PERDIDA" -f $envio.total, $a.tipo) -ForegroundColor Red
            }
        } else {
            Write-Host "    (silenciada $($a.tipo) - dentro de ventana)" -ForegroundColor DarkYellow
        }
    }
    if ($alertasFire.Count -eq 0) {
        Write-Host "    Sin alertas para disparar" -ForegroundColor Gray
    }

    # Resumen de fallos de la corrida (lo que antes tapaba el $okAny)
    $waFallosUnicos = @($script:waFallos | Select-Object -Unique)
    if ($waFallosUnicos.Count -gt 0) {
        Write-Host ""
        Write-Host "    !! NUMEROS QUE FALLARON: $($waFallosUnicos -join ', ')" -ForegroundColor Red
        Write-Host "       Chequear que el numero exista en WhatsApp y el formato Whapi" -ForegroundColor Red
        Write-Host "       (Brasil: sin el 9 extra). Queda registrado en state_whatsapp.json." -ForegroundColor Red
    }

    # Actualizar score y zona en state
    # [13/11/2026] sin Cepea nuevo no se evaluaron los cruces de score ni el cambio de zona: se dejan como estaban para
    # que se evaluen en la corrida que traiga la semana nueva.
    if (-not $sinPrecioNuevo) {
        $waState['ultimo_score'] = $oppScore
        $waState['ultima_zona']  = $zonaAct
    }
    # Marca que este slot ya fue servido (aunque no haya salido ninguna alerta),
    # asi una corrida posterior por logon no se anuncia como atrasada.
    $waState['ts_corrida']   = $ahora.ToString('yyyy-MM-dd HH:mm:ss')
    # Numeros que fallaron en esta corrida ('' si entraron todos). Sin esto un numero
    # muerto es invisible: la consola no la lee nadie y $okAny lo tapaba.
    $waState['envio_fallidos'] = ($waFallosUnicos -join ',')
    if ($waPrueba) { Write-Host "    MODO PRUEBA: state_whatsapp.json no se toca" -ForegroundColor Magenta }
    else { $waState | ConvertTo-Json | Out-File $waStatePath -Encoding UTF8 }
}

Write-Host ""
Write-Host "============================================" -ForegroundColor Green
Write-Host "OK actualizado." -ForegroundColor Green
Write-Host "Ultima semana: $($nanica[-1].fecha)" -ForegroundColor Green
Write-Host "Ultimo precio: R$ $($nanica[-1].precio)/kg" -ForegroundColor Green
Write-Host "Zona actual:   $zonaActual" -ForegroundColor Green
Write-Host "Variacion sem: $($deltaSem.ToString('F1'))%" -ForegroundColor Green
Write-Host "Alertas nuevas: $nuevasAlertas" -ForegroundColor Green
Write-Host "Semanas totales: $($nanica.Count)" -ForegroundColor Green
Write-Host "============================================" -ForegroundColor Green
Write-Host ""
Write-Host "Abri inicio.html en el navegador para ver los cambios." -ForegroundColor Yellow
Write-Host "Log de alertas: $logPath" -ForegroundColor Yellow
