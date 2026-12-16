# ==========================================================================
#  bajar_cepea_navegador.ps1  -  SOLO LAPTOP  [04/11/2026]
#  hfbrasil (Cepea) devuelve 403 a todo programa (servidor y laptop), pero deja
#  bajar el Excel si se abre con el navegador de verdad. Este script abre en el
#  Edge de Gonzalo los 4 links de exportacion (SC, Vale do Ribeira, Norte de
#  Minas, Bom Jesus da Lapa), espera los 4 "<fecha>-precos-medios.xlsx" en
#  Descargas, reconoce la region por el contenido, y si traen una semana nueva
#  los copia a fuentes\ y los sube a GitHub (el servidor los toma por git).
#  Gonzalo: "las dos, deja automatico" (tarea Poronga_Cepea_Navegador, mie 10:30
#  y vie 19:45, antes de las corridas del servidor de mie 12:00 y vie 20:30; hasta el 13/11/2026 era vie 17:30 / 19:00,
#  antes de que Cepea publique (~19:00), y el resumen del viernes salia con la semana vieja).
#
#  -Servidor [04/11/2026, pedido del servidor]: en la PC de Ingenieria (sesion User). Guarda en fuentes\cepea_servidor\ con los
#  nombres de siempre, log ahi mismo, SIN git (el servidor no commitea; esa carpeta esta en $preservarDirs y en .gitignore).
#  actualizar_precios.ps1 usa, por region, el xlsx con la fecha de dato mas nueva entre fuentes\ (laptop) y fuentes\cepea_servidor\.
#
#  Uso: powershell -ExecutionPolicy Bypass -File bajar_cepea_navegador.ps1 [-SinSubir] [-Servidor]
# ==========================================================================
param([switch]$SinSubir, [switch]$Servidor, [switch]$SinAlerta)
$ErrorActionPreference = 'Stop'
$repo = $PSScriptRoot
$dl   = Join-Path $env:USERPROFILE 'Downloads'
$destDir = $(if ($Servidor) { Join-Path $repo 'fuentes\cepea_servidor' } else { Join-Path $repo 'fuentes' })
if (-not (Test-Path $destDir)) { New-Item -ItemType Directory -Path $destDir | Out-Null }
$log  = $(if ($Servidor) { Join-Path $destDir 'cepea_servidor.log' } else { Join-Path $repo 'fuentes\cepea_navegador.log' })
# [10/12/2026] Gonzalo: "si, quiero las dos alarmas, solo mi WhatsApp". Cada FALLA manda un WhatsApp solo al numero terminado en 8111
# (una sola alerta por corrida). Sirve en la laptop y con -Servidor (cada maquina usa su config\whatsapp.json). -SinAlerta para probar.
$script:alertada = $false
function Alerta($s) {
    if ($script:alertada -or $SinAlerta) { return }
    $script:alertada = $true
    try {
        $wa = Get-Content (Join-Path $repo 'config\whatsapp.json') -Raw -Encoding UTF8 | ConvertFrom-Json
        $ph = @($wa.phones | ForEach-Object { ([string]$_) -replace '[^\d]', '' } | Where-Object { $_.EndsWith('8111') }) | Select-Object -First 1
        if (-not $ph) { Log2 'alerta: no hay telefono terminado en 8111 en whatsapp.json'; return }
        $dias = @('dom', 'lun', 'mar', 'mié', 'jue', 'vie', 'sáb'); $ah = Get-Date
        $cuerpo = "⚠️ *Falló la bajada de Cepea*`n$(if ($Servidor) { 'Servidor' } else { 'Laptop' }) · $($dias[[int]$ah.DayOfWeek]) $($ah.ToString('dd/MM HH:mm'))`n$s`nSin la semana nueva de Cepea no sale el resumen de precios."
        $b = [Text.Encoding]::UTF8.GetBytes((@{ to = $ph; body = $cuerpo } | ConvertTo-Json -Compress))
        Invoke-RestMethod -Uri 'https://gate.whapi.cloud/messages/text' -Method Post -Headers @{ 'Authorization' = "Bearer $($wa.token)" } -Body $b -ContentType 'application/json; charset=utf-8' -TimeoutSec 90 | Out-Null
        Log2 'alerta por WhatsApp a ...8111: OK'
    } catch { Log2 "alerta por WhatsApp no salio: $($_.Exception.Message)" }
}
function Log2($s) { $l = "$((Get-Date).ToString('yyyy-MM-dd HH:mm:ss')) $s"; Write-Host $l; try { Add-Content -Path $log -Value $l -Encoding UTF8 } catch {} }
function Log($s) { Log2 $s; if ($s -like 'FALLA*') { Alerta ($s -replace '^FALLA:\s*', '') } }
Add-Type -AssemblyName System.IO.Compression.FileSystem

# lector de la serie: el mismo de actualizar_precios.ps1 (Nanica primeira - produtor)
$tt = [IO.File]::ReadAllText((Join-Path $repo 'actualizar_precios.ps1'), [Text.Encoding]::UTF8)
$fn = [regex]::Match($tt, '(?s)function Read-CepeaXlsx\s*\{.*?\r?\n\}').Value
if (-not $fn) { throw 'no encontre Read-CepeaXlsx en actualizar_precios.ps1' }
Invoke-Expression $fn

$regiones = @(
    @{ id = 25; destino = 'precios_banana_SC_2023-2026.xlsx'; clave = 'Santa Catarina' },
    @{ id = 52; destino = 'precios_banana_VRibeira.xlsx';     clave = 'Vale do Ribeira' },
    @{ id = 24; destino = 'precios_banana_NMinas.xlsx';       clave = 'Norte de Minas' },
    @{ id = 6;  destino = 'precios_banana_BJLapa.xlsx';       clave = 'Bom Jesus da Lapa' })
$anoF = (Get-Date).Year; $anoI = $anoF - 3

try {
    $t0 = (Get-Date).AddSeconds(-2)
    foreach ($r in $regiones) {
        Start-Process 'msedge' "https://www.hfbrasil.org.br/br/estatistica/preco/exportar.aspx?produto=4&regiao%5B%5D=$($r.id)&periodicidade=diario&ano_inicial=$anoI&ano_final=$anoF"
        Start-Sleep -Seconds 4
    }
    # esperar hasta 240 s los 4 archivos. [16/12/2026] eran 90 s: el 4.o (Santa Catarina, el primero que se abre, con Edge
    # arrancando en frio) llego a las 10:32:09 y la corrida ya habia dado FALLA "3 de 4" a las 10:31:48 (falsa alarma).
    $nuevos = @()
    for ($s = 0; $s -lt 240 -and $nuevos.Count -lt 4; $s += 5) {
        Start-Sleep -Seconds 5
        $nuevos = @(Get-ChildItem $dl -Filter '*-precos-medios*.xlsx' -File | Where-Object { $_.LastWriteTime -ge $t0 -and $_.Length -gt 2048 })
    }
    if ($nuevos.Count -lt 4) { Log "FALLA: bajaron $($nuevos.Count) de 4 archivos (el navegador no descargo, o pidio algo)"; exit 1 }

    $cambios = @()
    foreach ($x in $nuevos) {
        $z = [IO.Compression.ZipFile]::OpenRead($x.FullName); $ss = $z.GetEntry('xl/sharedStrings.xml'); $txt = ''
        if ($ss) { $sr = New-Object IO.StreamReader($ss.Open()); $txt = $sr.ReadToEnd(); $sr.Close() }; $z.Dispose()
        $r = $regiones | Where-Object { $txt -match [regex]::Escape($_.clave) } | Select-Object -First 1
        if (-not $r) { Log "FALLA: $($x.Name) no es de ninguna de las 4 regiones"; continue }
        $serie = Read-CepeaXlsx -Path $x.FullName
        if (-not $serie -or $serie.Count -lt 10) { Log "FALLA: $($x.Name) ($($r.clave)) sin serie legible"; continue }
        $dest = Join-Path $destDir $r.destino
        $ultViejo = $null; if (Test-Path $dest) { try { $ultViejo = (Read-CepeaXlsx -Path $dest)[-1].fecha } catch {} }
        $ultNuevo = $serie[-1].fecha
        if ($ultViejo -and $ultNuevo -le $ultViejo) { Log "$($r.clave): sin semana nueva (ultima $ultNuevo)"; continue }
        Copy-Item $x.FullName $dest -Force
        $cambios += "$($r.clave) $ultNuevo = $($serie[-1].precio)"
        Log "$($r.clave): actualizado $ultViejo -> $ultNuevo ($($serie[-1].precio) R$/kg)"
    }
    # los descargados quedan en una subcarpeta para no llenar Descargas
    $arch = Join-Path $dl 'cepea_bajados'; if (-not (Test-Path $arch)) { New-Item -ItemType Directory -Path $arch | Out-Null }
    foreach ($x in $nuevos) { try { Move-Item $x.FullName (Join-Path $arch $x.Name) -Force } catch {} }

    if (-not $cambios.Count) { Log 'nada nuevo: no se sube nada'; exit 0 }
    if ($Servidor) { Log "guardados en fuentes\cepea_servidor (sin git): $($cambios -join ' · ')"; exit 0 }
    if ($SinSubir) { Log "copiados sin subir (-SinSubir): $($cambios -join ' · ')"; exit 0 }
    Push-Location $repo
    try {
        # [05/12/2026] arreglo: el "pull --rebase" iba ANTES del commit y git lo rechazaba por los 4 xlsx recien copiados
        # ("cannot pull with rebase: You have unstaged changes"): fallo el 27/11 y el 04/12 y no se subio nada. Ahora: commit primero,
        # pull con --autostash (por si hay otros archivos tocados) y se revisa el resultado del push.
        $ErrorActionPreference = 'Continue'
        git add -- 'fuentes/precios_banana_SC_2023-2026.xlsx' 'fuentes/precios_banana_VRibeira.xlsx' 'fuentes/precios_banana_NMinas.xlsx' 'fuentes/precios_banana_BJLapa.xlsx'
        git commit -q -m "Cepea bajado con el navegador (laptop): $($cambios -join ' · ')" 2>&1 | Out-Null
        $salPull = (git pull --rebase --autostash -q 2>&1 | Out-String).Trim()
        if ($LASTEXITCODE -ne 0) { Log "FALLA: pull: $salPull"; exit 1 }
        $salPush = (git push -q 2>&1 | Out-String).Trim()
        if ($LASTEXITCODE -ne 0) { Log "FALLA: push: $salPush"; exit 1 }
        Log "subido: $(git rev-parse --short HEAD) · $($cambios -join ' · ')"
    } finally { Pop-Location }
} catch { Log "FALLA: $($_.Exception.Message)"; exit 1 }
