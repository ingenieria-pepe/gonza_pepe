# ==========================================================================
#  plan_compras\aviso_diario.ps1  -  "Venta al mediodia": WhatsApp diario a Gonzalo
# ==========================================================================
#  [19/10/2026] Gonzalo: "activa un mensaje de WhatsApp a mi numero terminado en 8111 todos los dias ... me tendria que llegar al
#  medio dia, asi me ordena cuando estoy en los bananales y no tengo que esperar a llegar de noche".
#  Lunes a sabado 12:00 (tarea programada de la laptop "Poronga_Aviso_Diario"). Lee Aloha (aloha_datos.ps1, solo GET), regenera el
#  plan (generar_datos.ps1) y manda: venta de ayer contra el mismo dia de la semana pasada, venta de la semana hasta ayer, semana
#  estimada con los dias reales (reparto por dia de 16 semanas), camara de hoy por origen, descargas de hoy segun el plan y cierre
#  estimado del sabado contra el objetivo. Solo cajas, sin precios.
#
#    powershell -ExecutionPolicy Bypass -File plan_compras\aviso_diario.ps1            (manda)
#    powershell -ExecutionPolicy Bypass -File plan_compras\aviso_diario.ps1 -Dry       (solo imprime)
#
#  Destinatario: config\whatsapp.json > phones_diario (lista) o, si no esta, el telefono de phones que termina en -Sufijo (8111).
# ==========================================================================
param([switch]$Dry, [string]$Sufijo = '8111', [switch]$SinActualizar, [string]$Fecha = '')
$ErrorActionPreference = 'Stop'
$aqui = $PSScriptRoot; $repo = Split-Path $aqui -Parent
$log = Join-Path $repo 'fuentes\aviso_diario.log'
function Log($s) { $l = "$((Get-Date).ToString('yyyy-MM-dd HH:mm:ss')) $s"; Write-Host $l; try { Add-Content -Path $log -Value $l -Encoding UTF8 } catch {} }
try {
    if (-not $SinActualizar) {
        & (Join-Path $aqui 'aloha_datos.ps1') *> $null
        & (Join-Path $aqui 'generar_datos.ps1') *> $null
    }
    $hoy = $(if ($Fecha) { ([DateTime]$Fecha).Date } else { (Get-Date).Date })
    $DOW = @('dom', 'lun', 'mar', 'mié', 'jue', 'vie', 'sáb')
    $SH = @{ 1 = 0.239; 2 = 0.112; 3 = 0.155; 4 = 0.189; 5 = 0.215; 6 = 0.089 }
    $fI = { param($n) ([int][math]::Round([double]$n)).ToString('N0', [Globalization.CultureInfo]'es-UY') }
    $av = Get-Content (Join-Path $repo 'fuentes\aloha_ventas.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    $lun = $hoy.AddDays(-((([int]$hoy.DayOfWeek) + 6) % 7)); $lunAnt = $lun.AddDays(-7)
    $semA = @($av.semanas | Where-Object { [string]$_.semana_lunes -eq $lun.ToString('yyyy-MM-dd') }) | Select-Object -First 1
    $semP = @($av.semanas | Where-Object { [string]$_.semana_lunes -eq $lunAnt.ToString('yyyy-MM-dd') }) | Select-Object -First 1
    $diasA = @(); if ($semA -and $semA.PSObject.Properties.Name -contains 'dias') { $diasA = @($semA.dias) }
    $diasP = @(); if ($semP -and $semP.PSObject.Properties.Name -contains 'dias') { $diasP = @($semP.dias) }
    $L = @("*🍌 Venta al mediodía · $($DOW[[int]$hoy.DayOfWeek]) $($hoy.ToString('dd/MM'))*", '')
    # [19/10/2026] Gonzalo: "lunes por un lado, martes por otro... hasta terminar la semana": un renglon por dia ya vendido de la
    # semana, cada uno contra el mismo dia de la semana pasada, y el acumulado. El lunes muestra la semana anterior entera (cierre).
    $todos = @($av.semanas | Where-Object { $_.PSObject.Properties.Name -contains 'dias' } | ForEach-Object { @($_.dias) })
    $hechos = @($diasA | Where-Object { ([DateTime]$_.fecha).Date -le $hoy -and [int]$_.madera_bo -gt 0 } | Sort-Object fecha)   # [19/10/2026] la UAM vende de 3 a 11: a las 12 el dia de hoy ya esta completo
    $esCierre = $false
    # [02/11/2026] Gonzalo: "si no hay venta para que quiero la informacion de la semana pasada? ... hoy venta 0, semana pasada tantas cajas,
    # mas las descargas ... mismo padron que siempre": un dia sin venta (feriado) va como un renglon en 0 contra el mismo dia de la semana
    # pasada, con el formato de siempre. Ya no se repite la semana cerrada.
    # [04/11/2026] todos los dias de la semana hasta hoy sin venta (el lunes feriado tambien, no solo hoy) van en 0 contra la semana pasada
    for ($dx = $lun; $dx -le $hoy; $dx = $dx.AddDays(1)) {
        if ($dx.DayOfWeek -eq [DayOfWeek]::Sunday) { continue }
        if (-not @($hechos | Where-Object { ([DateTime]$_.fecha).Date -eq $dx }).Count) {
            $hechos = @($hechos) + @([PSCustomObject]@{ fecha = $dx.ToString('yyyy-MM-dd'); madera_bo = 0; dow = [int]$dx.DayOfWeek; cero = $true })
        }
    }
    $hechos = @($hechos | Sort-Object fecha)
    $conFeriado = [bool]@($hechos | Where-Object { $_.cero }).Count   # semana con un dia sin venta: la "semana estimada" sale mal, no se muestra
    if ($hechos.Count) {
        $L += $(if ($esCierre) { "*Semana del $(([DateTime]$hechos[0].fecha).ToString('dd/MM')) (cerrada)*" } else { '*Venta por día*' })
        $suma = 0; $sumP = 0; $sumS = 0.0
        foreach ($d in $hechos) {
            $fd = ([DateTime]$d.fecha).Date; $p = @($todos | Where-Object { [string]$_.fecha -eq $fd.AddDays(-7).ToString('yyyy-MM-dd') }) | Select-Object -First 1
            $L += "$($DOW[[int]$fd.DayOfWeek]) $($fd.ToString('dd')): $(& $fI $d.madera_bo)" + $(if ($p) { "  (pasado $(& $fI $p.madera_bo))" } else { '' })
            $suma += [int]$d.madera_bo; if ($p) { $sumP += [int]$p.madera_bo }; if (-not $d.cero) { $sumS += $SH[[int]$d.dow] }   # el dia en 0 no entra en la estimacion de la semana
        }
        if ($hechos.Count -gt 1) { $L += "*Total: $(& $fI $suma)*" + $(if ($sumP) { "  (pasada $(& $fI $sumP))" } else { '' }) }   # con un solo dia el total repetia el numero
        # [24/12/2026] Gonzalo: "por que semana estimada en 22.000 si el viernes esta cerrado? y el sabado se vende muy poco": si de hoy al
        # sabado cae un 25/12 o un 1/1 (mercado cerrado) la estimacion proyecta dias normales que no van a existir: no se muestra.
        for ($dx = $hoy.AddDays(1); $dx -le $lun.AddDays(5); $dx = $dx.AddDays(1)) { if ($dx.ToString('MM-dd') -in '12-25', '01-01') { $conFeriado = $true } }
        if (-not $esCierre -and -not $conFeriado -and $sumS -gt 0 -and $sumS -lt 0.99) { $L += "*Semana estimada:* $(& $fI ([math]::Round(($suma / $sumS) / 100) * 100))" }
    }
    $hoyD = @($diasA | Where-Object { [string]$_.fecha -eq $hoy.ToString('yyyy-MM-dd') }) | Select-Object -First 1
    # (hoy ya va en la lista: la UAM cierra a las 11)
    $L += ''
    # camara
    $ac = Get-Content (Join-Path $repo 'fuentes\aloha_camaras.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    $fc = @(); foreach ($s in $ac.sedes.PSObject.Properties) { if ($s.Value.contado_hasta) { $fc += [DateTime]$s.Value.contado_hasta } }; $fcU = ($fc | Sort-Object | Select-Object -Last 1)
    $tot = [int]$ac.porOrigen.BR + [int]$ac.porOrigen.PY + [int]$ac.porOrigen.BO
    $L += "*Cámara* $(if ($fcU) { $DOW[[int]$fcU.DayOfWeek] + ' ' + $fcU.ToString('dd HH:mm') }): *$(& $fI $tot)*"
    $L += "🇧🇷 $(& $fI $ac.porOrigen.BR)"; $L += "🇵🇾 $(& $fI $ac.porOrigen.PY)"; $L += "🇧🇴 $(& $fI $ac.porOrigen.BO)"   # [20/10/2026] un origen por renglon (Gonzalo)
    # [20/10/2026] Gonzalo: "ya tenes mensajes los miercoles y los viernes, no se puede duplicar la info": el diario queda solo con la
    # venta por dia y la camara. Descargas y cierre del sabado van en el aviso del miercoles y el mensaje de cargas del viernes.
    # [20/10/2026] Gonzalo: "las descargas de manana? ... inclui-las": solo el proximo dia con descargas (manana, o el primero que tenga),
    # sin el cierre del sabado (ese va en los mensajes del miercoles y el viernes).
    $tt = [IO.File]::ReadAllText((Join-Path $repo 'actualizar_precios.ps1'), [Text.Encoding]::UTF8)
    # [16/11/2026] Get-DescargasSemanaTexto usa Get-UltimoDiaCarga (definida justo antes): el recorte arranca ahi, si no el aviso fallaba
    $i0 = $tt.IndexOf('function Get-UltimoDiaCarga {'); if ($i0 -lt 0) { $i0 = $tt.IndexOf('function Get-DescargasSemanaTexto {') }; $i1 = $tt.IndexOf('Write-Host "[WA] Evaluando alertas WhatsApp..."'); Invoke-Expression $tt.Substring($i0, $i1 - $i0)
    $NOMD = @{1='Lun';2='Mar';3='Mié';4='Jue';5='Vie';6='Sáb';0='Dom'}; $semMsgs = @{}
    for ($dd = 1; $dd -le 10; $dd++) {
        $dx = $hoy.AddDays($dd); if ($dx.DayOfWeek -eq [DayOfWeek]::Sunday) { continue }
        $lw = $dx.AddDays(-((([int]$dx.DayOfWeek) + 6) % 7)); $k = $lw.ToString('yyyy-MM-dd')
        if (-not $semMsgs.ContainsKey($k)) { $semMsgs[$k] = @((Get-DescargasSemanaTexto -Path (Join-Path $aqui 'plan_compras.json') -Lunes $lw -Hoy $hoy) -split "`n") }
        $ls = $semMsgs[$k]; $i = [array]::IndexOf($ls, "*$($NOMD[[int]$dx.DayOfWeek]) $($dx.ToString('dd'))*"); $px = @()
        if ($i -ge 0) { for ($q = $i + 1; $q -lt $ls.Count -and $ls[$q].Trim(); $q++) { $px += ($ls[$q] -replace '^\S+\s', '') } }
        if ($px.Count) { $L += ''; $L += "*Descargan $(if ($dd -eq 1) { 'mañana' } else { '' }) $($DOW[[int]$dx.DayOfWeek]) $($dx.ToString('dd')) ($($px.Count)):*".Replace('  ', ' ').Replace('* ', '*'); $L += $px; break }   # [22/10/2026] Gonzalo: un productor por renglon (antes iban seguidos con comas)
    }
    # [31/10/2026] Gonzalo: "preciso que me avises con tiempo lo del feriado 20 porque hay que recargar la semana anterior": desde 11 dias
    # antes de un feriado de Brasil de lunes a viernes (lista $feriadosBR de actualizar_precios.ps1, la misma de los mensajes) va un aviso.
    $mF = [regex]::Match($tt, '\$feriadosBR = @\(([^)]*)\)')
    $ferBR = @(); if ($mF.Success) { $ferBR = @([regex]::Matches($mF.Groups[1].Value, "'(\d{4}-\d{2}-\d{2})'") | ForEach-Object { [DateTime]$_.Groups[1].Value }) }
    $objF = 30000; try { $jF = Get-Content (Join-Path $aqui 'plan_compras.json') -Raw -Encoding UTF8 | ConvertFrom-Json; if ($jF.minimos.TODO) { $objF = [int]$jF.minimos.TODO } } catch {}
    $dd2 = { param($d) "$($DOW[[int]$d.DayOfWeek]) $($d.ToString('dd/MM'))" }
    foreach ($fF in ($ferBR | Sort-Object)) {
        $dF = ($fF - $hoy).TotalDays
        if ($dF -lt 1 -or $dF -gt 11 -or $fF.DayOfWeek -in [DayOfWeek]::Saturday, [DayOfWeek]::Sunday) { continue }
        $L += ''; $L += "📅 *Feriado en Brasil: $(& $dd2 $fF)*"
        if ($fF.DayOfWeek -eq [DayOfWeek]::Friday) {
            # [14/12/2026] Navidad y Ano Nuevo: Gonzalo 13/12, "solo el lunes 21 puedo trabajar" (Get-UltimoDiaCarga devuelve el lunes en esas dos semanas)
            $ultF = $fF.AddDays(-3); try { $ultF = Get-UltimoDiaCarga -Lunes $fF.AddDays(-4) } catch {}
            if ($ultF -eq $fF.AddDays(-4)) { $L += "Lo que cargue después del $(& $dd2 $ultF) no llega al $(& $dd2 $fF.AddDays(1))." }
            else { $L += "Lo que cargue el $(& $dd2 $fF.AddDays(-2)) no llega al $(& $dd2 $fF.AddDays(1)): cruza el $(& $dd2 $fF.AddDays(3)) y descarga el $(& $dd2 $fF.AddDays(4))." }
            # [19/12/2026] sacado "Para cerrar el sab en N, recarga antes: cargas hasta el X": salia siempre que habia feriado, faltara o
            # sobrara stock (el 19/12 lo decia con el cierre proyectado 6.000 arriba del objetivo). El renglon de arriba ya da el dato.
        } elseif ($fF.DayOfWeek -eq [DayOfWeek]::Monday) {
            $L += "Lo que cargue el $(& $dd2 $fF.AddDays(-3)) y el $(& $dd2 $fF.AddDays(-2)) cruza el $(& $dd2 $fF.AddDays(1)) y descarga el $(& $dd2 $fF.AddDays(2))."
        } else {
            $L += "La frontera no trabaja ese día: lo que llegue el $(& $dd2 $fF) cruza el $(& $dd2 $fF.AddDays(1))."
        }
    }
    # [28/12/2026] Gonzalo: "quiero un mensaje todos los mediodias con esta informacion" (pantalla de no conformidades de Aloha) y
    # "dale" al bloque dentro de este aviso, solo a su numero. Lee ..\privado\aloha_nc.json (lo escribe aloha_datos.ps1, FUERA del repo:
    # trae nombres de clientes y de empleados). Sin archivo o con dato que no es de hoy, el bloque no sale. Los comentarios solo de
    # "mal estado" y "mercaderia cambiada" quedan en el archivo; en el mensaje no van (ver abajo).
    try {
        $pNc = Join-Path (Split-Path $repo -Parent) 'privado\aloha_nc.json'
        if ((Test-Path $pNc) -and -not $Fecha) {
            $nc = Get-Content $pNc -Raw -Encoding UTF8 | ConvertFrom-Json
            if ([string]$nc.hoy.desde -eq $hoy.ToString('yyyy-MM-dd') -and ([string]$nc.generado).StartsWith($hoy.ToString('yyyy-MM-dd'))) {
                $c100 = { param($t, $p) if ([int]$p -gt 0) { " ($(([math]::Round(100.0 * [int]$t / [int]$p, 1)).ToString('0.0', [Globalization.CultureInfo]'es-UY')) c/100)" } else { '' } }
                $L += ''; $L += "⚠️ *No conformidades hoy: $([int]$nc.hoy.total)* en $(& $fI $nc.hoy.pedidos) pedidos$(& $c100 $nc.hoy.total $nc.hoy.pedidos)"
                $L += ''
                if ($hoy.DayOfWeek -ne [DayOfWeek]::Monday) { $L += "Semana hasta hoy: $([int]$nc.semana.total) en $(& $fI $nc.semana.pedidos)$(& $c100 $nc.semana.total $nc.semana.pedidos)" }
                $L += "Semana pasada: $([int]$nc.semana_pasada.total) en $(& $fI $nc.semana_pasada.pedidos)$(& $c100 $nc.semana_pasada.total $nc.semana_pasada.pedidos)"
                foreach ($m in @($nc.hoy.motivos | Sort-Object { -[int]$_.cantidad })) { $L += "$(([string]$m.motivo).Trim()) $([int]$m.cantidad)" }
                # [28/12/2026] Gonzalo, sobre el ejemplo: "asi lo quiero como resumen" -> sin comentarios ni quien las cargo: total, semana y motivos.
                # Resumen semanal ("tambien quiero un resumen de esto semanalmente"): los sabados, la semana por motivo y las 4 anteriores
                # del historico (..\privado\nc_historico.json). PORONGA_NC_SEMANAL=1 lo fuerza cualquier dia, para probar.
                if ($hoy.DayOfWeek -eq [DayOfWeek]::Saturday -or $env:PORONGA_NC_SEMANAL -eq '1') {
                    $dm = { param($x) ([DateTime]$x).ToString('dd/MM') }
                    $L += ''; $L += "📋 *No conformidades de la semana ($(& $dm $nc.semana.desde) al $(& $dm $nc.semana.hasta)): $([int]$nc.semana.total)* en $(& $fI $nc.semana.pedidos) pedidos$(& $c100 $nc.semana.total $nc.semana.pedidos)"
                    foreach ($m in @($nc.semana.motivos | Sort-Object { -[int]$_.cantidad })) { $L += "$(([string]$m.motivo).Trim()) $([int]$m.cantidad)" }
                    $pHh = Join-Path (Split-Path $repo -Parent) 'privado\nc_historico.json'
                    if (Test-Path $pHh) {
                        $ant = @((Get-Content $pHh -Raw -Encoding UTF8 | ConvertFrom-Json).semanas | Where-Object { [string]$_.lunes -lt [string]$nc.semana.desde } | Sort-Object { [string]$_.lunes } | Select-Object -Last 4)
                        if ($ant.Count) { $L += ''; $L += '*Semanas anteriores*'; foreach ($w in $ant) { $L += "$(& $dm $w.lunes): $([int]$w.total) en $(& $fI $w.pedidos)$(& $c100 $w.total $w.pedidos)" } }
                    }
                }
            }
        }
    } catch {}
    # [10/12/2026] Gonzalo: "si, quiero las dos alarmas, solo mi WhatsApp". Renglon de fallas desde el ultimo aviso que salio bien:
    # dias (lun-sab) sin aviso del mediodia y ultima FALLA de la bajada de Cepea que no se haya arreglado despues.
    try {
        $fallas = @()
        $lgA = @(); if (Test-Path $log) { $lgA = @(Get-Content $log -Encoding UTF8) }
        $okPrev = @($lgA | Where-Object { $_ -match '^\d{4}-\d\d-\d\d \d\d:\d\d:\d\d aviso diario a .*: OK' } | ForEach-Object { [DateTime]::ParseExact($_.Substring(0, 19), 'yyyy-MM-dd HH:mm:ss', $null) })
        $desdeF = (Get-Date).AddDays(-1); if ($okPrev.Count) { $desdeF = $okPrev[-1] }
        if ($env:PORONGA_FALLAS_DESDE) { $desdeF = [DateTime]$env:PORONGA_FALLAS_DESDE }
        if (((Get-Date) - $desdeF).TotalDays -gt 7) { $desdeF = (Get-Date).AddDays(-7) }
        $diasF = @('dom', 'lun', 'mar', 'mié', 'jue', 'vie', 'sáb')
        $sinAv = @(); $dF2 = $desdeF.Date.AddDays(1)
        while ($dF2 -lt (Get-Date).Date) { if ($dF2.DayOfWeek -ne [DayOfWeek]::Sunday) { $sinAv += "$($diasF[[int]$dF2.DayOfWeek]) $($dF2.ToString('dd/MM'))" }; $dF2 = $dF2.AddDays(1) }
        if ($sinAv.Count) { $fallas += "No salió el aviso del mediodía: $($sinAv -join ', ')" }
        $lgC = Join-Path $repo 'fuentes\cepea_navegador.log'
        if (Test-Path $lgC) {
            $ultC = @(Get-Content $lgC -Encoding UTF8 | Where-Object { $_ -match '^\d{4}-\d\d-\d\d \d\d:\d\d:\d\d (FALLA|subido|nada nuevo)' -and [DateTime]::ParseExact($_.Substring(0, 19), 'yyyy-MM-dd HH:mm:ss', $null) -gt $desdeF })
            if ($ultC.Count -and $ultC[-1].Substring(20) -like 'FALLA*') {
                $fC = [DateTime]::ParseExact($ultC[-1].Substring(0, 19), 'yyyy-MM-dd HH:mm:ss', $null)
                $dC = $ultC[-1].Substring(20) -replace '^FALLA:\s*', ''; if ($dC.Length -gt 90) { $dC = $dC.Substring(0, 90) + '…' }
                $fallas += "Falló la bajada de Cepea ($($diasF[[int]$fC.DayOfWeek]) $($fC.ToString('dd/MM HH:mm'))): $dC"
            }
        }
        if ($fallas.Count -and -not $Fecha) { $L += ''; $L += '⚠️ *Fallas desde el último aviso*'; $L += $fallas }
    } catch {}
    $txt = ($L -join "`n")
    # [22/10/2026] Gonzalo: "dale" (no mandar con datos viejos): si Aloha no se leyo en las ultimas 24 horas, en vez del aviso va una linea
    $vencX = Get-PlanVencido -Path (Join-Path $aqui 'plan_compras.json')
    if ($vencX -and -not $Fecha) { Log "aviso diario NO SALE: $vencX"; $txt = "⚠️ No salió el aviso del mediodía: $vencX. Revisemos Aloha." }
    Write-Host $txt
    if ($Dry) { Log 'aviso diario (dry): no se manda'; return }
    $wa = Get-Content (Join-Path $repo 'config\whatsapp.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    $phones = @(); if ($wa.PSObject.Properties.Name -contains 'phones_diario' -and $wa.phones_diario) { $phones = @($wa.phones_diario) } else { $phones = @($wa.phones | Where-Object { (([string]$_) -replace '[^\d]', '').EndsWith($Sufijo) }) }
    if (-not $phones.Count) { throw "sin destinatario (phones_diario ni telefono terminado en $Sufijo)" }
    $hdr = @{ 'Authorization' = "Bearer $($wa.token)" }
    foreach ($p in $phones) {
        $ph = ([string]$p) -replace '[^\d]', ''
        $b = [Text.Encoding]::UTF8.GetBytes((@{ to = $ph; body = $txt } | ConvertTo-Json -Compress))
        $ok = $false
        for ($i = 1; $i -le 3 -and -not $ok; $i++) { try { Invoke-RestMethod -Uri 'https://gate.whapi.cloud/messages/text' -Method Post -Headers $hdr -Body $b -ContentType 'application/json; charset=utf-8' -TimeoutSec 90 | Out-Null; $ok = $true } catch { if ($i -lt 3) { Start-Sleep -Seconds 5 } } }
        Log ("aviso diario a ...{0}: {1}" -f $ph.Substring($ph.Length - 4), $(if ($ok) { 'OK' } else { 'FALLO' }))
    }
} catch { Log "aviso diario FALLO: $($_.Exception.Message)"; throw }
