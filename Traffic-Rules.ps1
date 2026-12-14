<#
Traffic-Rules.ps1  v0.2
  v0.2: nueva regla SIN_TRAFICO; resumen por regla con numero de clientes; resumen_reglas_<fecha>.txt
Autor: Marcel Dias · github.com/madipit

Que hace:
  Lee los CSV "Ultimo mes" (TRAFFIC_<id>_<cliente>_mes.csv, paso 2 h) exportados de la herramienta de monitorizacion de red
  y aplica las reglas de aviso por cliente y sentido (In / Out). No envia nada: genera listas
  para revision humana.

Reglas (umbrales configurables):
  SEMANAL_SUBIDA / SEMANAL_BAJADA  P95 de la ultima semana completa (lunes-domingo) frente a la anterior, |var| >= 30 %
  CAIDA_A_CERO                     maximo de las ultimas 24 h <= 1 % del P95 de las 4 semanas anteriores
  BRUSCO_SUBIDA / BRUSCO_BAJADA    P95 de cada uno de los 2 ultimos dias completos frente al mismo dia de la semana anterior,
                                   ambos >= 30 % en el mismo sentido
  OCUPACION_ALTA                   maximo de la ultima semana >= 80 % de la capacidad (solo si hay capacidad en resumen_*.csv).
                                   Ojo: con medias de 2 h el pico real puede ser mayor.
  SIN_TRAFICO                      maximo de todo el periodo (In y Out) < 1 Mbps: enlace sin uso (cliente nuevo,
                                   carpeta sin datos o servicio activo sin trafico: cruzar con el CRM)
  DATOS_INSUFICIENTES              archivo con pocas filas o paso distinto de 2 h
  Clientes con P95 de referencia < 100 Mbps no generan avisos de variacion (evita ruido en enlaces casi vacios),
  salvo CAIDA_A_CERO, que exige referencia >= 100 Mbps.

Uso:
  .\Traffic-Rules.ps1 -Carpetas .\datos\20261028_1901
  .\Traffic-Rules.ps1 -Carpetas (Get-ChildItem .\datos -Directory).FullName      # todas las rondas
  .\Traffic-Rules.ps1 -Carpetas .\datos\20261028_1901 -Historico                 # todas las semanas (prueba retroactiva)

Salida (carpeta de la primera ronda, o -Salida):
  avisos_<fecha>.csv     una fila por aviso
  metricas_<fecha>.csv   P95 semanales y valores calculados por cliente y sentido
  historico_<fecha>.csv  (con -Historico) variacion de cada semana frente a la anterior
Solo lectura de archivos locales. Sin conexiones.
#>
param(
    [Parameter(Mandatory = $true)][string[]]$Carpetas,
    [double]$UmbralSemanal = 30,
    [double]$UmbralBrusco = 30,
    [double]$UmbralCeroPct = 1,
    [double]$MinimoMbps = 100,
    [double]$UmbralOcupacion = 80,
    [double]$SinTraficoMbps = 1,
    [switch]$Historico,
    [string]$Salida = ''
)

$ErrorActionPreference = 'Stop'
$Cult = [Globalization.CultureInfo]::InvariantCulture
$Version = 'Traffic-Rules v0.2'

# ---------- Importacion y validacion ----------

function Read-TrafficCsv([string]$Ruta) {
    $lin = @(Get-Content -LiteralPath $Ruta -Encoding UTF8 | Where-Object { $_ -ne '' })
    if ($lin.Count -lt 2 -or $lin[0] -notmatch '^Fecha;Trafico In;Trafico Out') {
        throw "Formato no reconocido (cabecera esperada 'Fecha;Trafico In;Trafico Out'): $Ruta"
    }
    $out = New-Object System.Collections.Generic.List[object]
    for ($i = 1; $i -lt $lin.Count; $i++) {
        $c = $lin[$i].Split(';')
        if ($c.Count -lt 3 -or $c[1] -eq 'NaN' -or $c[2] -eq 'NaN') { continue }
        $out.Add([pscustomobject]@{
            T   = [datetime]::ParseExact($c[0], 'dd/MM/yy HH:mm', $Cult)
            In  = [double]::Parse(($c[1] -replace ',', '.'), $Cult) / 1e6
            Out = [double]::Parse(($c[2] -replace ',', '.'), $Cult) / 1e6
        })
    }
    return $out
}

function Read-Resumenes([string[]]$Dirs) {
    # idCliente -> @{nombre; capacidad_mbps}
    $map = @{}
    foreach ($d in $Dirs) {
        foreach ($f in (Get-ChildItem -Path $d -Filter 'resumen*.csv' -File -ErrorAction SilentlyContinue)) {
            foreach ($r in (Import-Csv -LiteralPath $f.FullName -Delimiter ';' -Encoding UTF8)) {
                if (-not $r.idCliente) { continue }
                $cap = 0.0
                if ($r.capacidad_mbps) { [void][double]::TryParse(($r.capacidad_mbps -replace ',', '.'), [Globalization.NumberStyles]::Float, $Cult, [ref]$cap) }
                if (-not $map.ContainsKey($r.idCliente) -or $cap -gt 0) {
                    $map[$r.idCliente] = @{ nombre = $r.nombre; capacidad_mbps = $cap }
                }
            }
        }
    }
    return $map
}

# ---------- Motor ----------

function Get-P95([double[]]$v) {
    if (-not $v -or $v.Count -eq 0) { return $null }
    $s = [double[]]($v | Sort-Object)
    $k = [math]::Ceiling(0.95 * $s.Count) - 1
    if ($k -lt 0) { $k = 0 }
    return $s[$k]
}

function Get-Lunes([datetime]$d) {
    return $d.Date.AddDays( - (([int]$d.DayOfWeek + 6) % 7))
}

function Get-Var($act, $ref) {
    if ($null -eq $act -or $null -eq $ref -or $ref -le 0) { return $null }
    return [math]::Round(($act / $ref - 1) * 100, 1)
}

function Get-Valores($rows, [string]$Sentido, [datetime]$Desde, [datetime]$Hasta) {
    return [double[]]@($rows | Where-Object { $_.T -ge $Desde -and $_.T -lt $Hasta } | ForEach-Object { $_.$Sentido })
}

# ---------- Ejecucion ----------

$dirs = @()
foreach ($c in $Carpetas) {
    if (-not (Test-Path $c)) { throw "No existe la carpeta: $c" }
    $dirs += (Resolve-Path $c).Path
}
if (-not $Salida) { $Salida = $dirs[0] }
if (-not (Test-Path $Salida)) { New-Item -ItemType Directory -Path $Salida | Out-Null }
$hoy = Get-Date -Format 'yyyy-MM-dd_HHmm'
$meta = Read-Resumenes $dirs

# Un archivo por idCliente (si hay varias rondas, el mas reciente)
$archivos = @{}
foreach ($d in $dirs) {
    foreach ($f in (Get-ChildItem -Path $d -Filter 'TRAFFIC_*_mes.csv' -File)) {
        if ($f.Name -match '^TRAFFIC_(\d+)_(.*)_mes\.csv$') {
            $id = $Matches[1]
            if (-not $archivos.ContainsKey($id) -or $f.LastWriteTime -gt $archivos[$id].LastWriteTime) { $archivos[$id] = $f }
        }
    }
}
if ($archivos.Count -eq 0) { throw 'No hay archivos TRAFFIC_*_mes.csv en las carpetas indicadas.' }
Write-Host "$Version - archivos: $($archivos.Count)"

$avisos = New-Object System.Collections.Generic.List[object]
$metricas = New-Object System.Collections.Generic.List[object]
$hist = New-Object System.Collections.Generic.List[object]

function Add-Aviso($id, $cli, $regla, $sentido, $valor, $refv, $var, $periodo, $nota) {
    $avisos.Add([pscustomobject]@{
        idCliente = $id; cliente = $cli; regla = $regla; sentido = $sentido
        valor_mbps = if ($null -ne $valor) { [math]::Round($valor, 1) } else { '' }
        referencia_mbps = if ($null -ne $refv) { [math]::Round($refv, 1) } else { '' }
        variacion_pct = if ($null -ne $var) { $var } else { '' }
        periodo = $periodo; nota = $nota
    })
}

foreach ($id in ($archivos.Keys | Sort-Object)) {
    $f = $archivos[$id]
    $cli = if ($meta.ContainsKey($id) -and $meta[$id].nombre) { $meta[$id].nombre } else { ($f.Name -replace '^TRAFFIC_\d+_', '' -replace '_mes\.csv$', '' -replace '_', ' ') }
    $cap = if ($meta.ContainsKey($id)) { $meta[$id].capacidad_mbps } else { 0 }
    try {
        $rows = Read-TrafficCsv $f.FullName
    } catch {
        Add-Aviso $id $cli 'DATOS_INSUFICIENTES' '' $null $null $null '' $_.Exception.Message
        continue
    }
    if ($rows.Count -lt 100) {
        Add-Aviso $id $cli 'DATOS_INSUFICIENTES' '' $null $null $null '' "Solo $($rows.Count) filas validas"
        continue
    }
    $paso = ($rows[1].T - $rows[0].T).TotalMinutes
    if ($paso -ne 120) {
        Add-Aviso $id $cli 'DATOS_INSUFICIENTES' '' $null $null $null '' "Paso de $paso min (esperado 120)"
        continue
    }

    $maxIn = ($rows | Measure-Object -Property In -Maximum).Maximum
    $maxOut = ($rows | Measure-Object -Property Out -Maximum).Maximum
    if ($maxIn -lt $SinTraficoMbps -and $maxOut -lt $SinTraficoMbps) {
        $desde = ($rows | Measure-Object -Property T -Minimum).Minimum
        $hasta = ($rows | Measure-Object -Property T -Maximum).Maximum
        Add-Aviso $id $cli 'SIN_TRAFICO' 'In/Out' ([math]::Max($maxIn, $maxOut)) $null $null ("{0} a {1}" -f $desde.ToString('dd/MM'), $hasta.ToString('dd/MM')) 'Maximo del periodo < 1 Mbps: revisar contrato y monitorizacion'
        continue
    }

    $ultimo = ($rows | Measure-Object -Property T -Maximum).Maximum
    $lunesAct = Get-Lunes $ultimo                     # semana en curso (incompleta)
    $sem = @()                                        # sem[0] = ultima completa, sem[1] = anterior...
    for ($k = 1; $k -le 5; $k++) { $sem += $lunesAct.AddDays(-7 * $k) }
    $ayer = $ultimo.Date.AddDays(-1); $anteayer = $ultimo.Date.AddDays(-2)
    if ($ultimo.Hour -ge 22) { $ayer = $ultimo.Date; $anteayer = $ultimo.Date.AddDays(-1) }   # dia en curso ya completo

    foreach ($s in @('In', 'Out')) {
        $p95 = @()
        foreach ($l in $sem) {
            $v = Get-Valores $rows $s $l $l.AddDays(7)
            $p95 += if ($v.Count -ge 70) { Get-P95 $v } else { $null }   # 84 puntos en una semana completa
        }
        $refCero = Get-P95 (Get-Valores $rows $s $sem[3] $lunesAct)
        $u24 = Get-Valores $rows $s $ultimo.AddHours(-24).AddMinutes(1) $ultimo.AddMinutes(1)   # 12 puntos de 2 h
        $max24 = if ($u24.Count) { ($u24 | Measure-Object -Maximum).Maximum } else { $null }
        $maxSem = $null
        $vs = Get-Valores $rows $s $sem[0] $lunesAct
        if ($vs.Count) { $maxSem = ($vs | Measure-Object -Maximum).Maximum }

        $dias = @()
        foreach ($d in @($anteayer, $ayer)) {
            $a = Get-Valores $rows $s $d $d.AddDays(1)
            $b = Get-Valores $rows $s $d.AddDays(-7) $d.AddDays(-6)
            $pa = if ($a.Count -ge 10) { Get-P95 $a } else { $null }
            $pb = if ($b.Count -ge 10) { Get-P95 $b } else { $null }
            $dias += [pscustomobject]@{ Dia = $d; Act = $pa; Ref = $pb; Var = (Get-Var $pa $pb) }
        }

        $varSem = Get-Var $p95[0] $p95[1]
        $ocup = if ($cap -gt 0 -and $null -ne $maxSem) { [math]::Round($maxSem / $cap * 100, 1) } else { $null }

        $metricas.Add([pscustomobject]@{
            idCliente = $id; cliente = $cli; sentido = $s
            semana_ult = $sem[0].ToString('yyyy-MM-dd')
            p95_sem_ult = if ($null -ne $p95[0]) { [math]::Round($p95[0], 1) } else { '' }
            p95_sem_ant = if ($null -ne $p95[1]) { [math]::Round($p95[1], 1) } else { '' }
            var_semanal_pct = if ($null -ne $varSem) { $varSem } else { '' }
            p95_4sem = if ($null -ne $refCero) { [math]::Round($refCero, 1) } else { '' }
            max_24h = if ($null -ne $max24) { [math]::Round($max24, 1) } else { '' }
            var_dia1_pct = if ($null -ne $dias[0].Var) { $dias[0].Var } else { '' }
            var_dia2_pct = if ($null -ne $dias[1].Var) { $dias[1].Var } else { '' }
            capacidad_mbps = if ($cap -gt 0) { $cap } else { '' }
            ocupacion_max_pct = if ($null -ne $ocup) { $ocup } else { '' }
            ultimo_dato = $ultimo.ToString('yyyy-MM-dd HH:mm')
        })

        # Regla semanal
        if ($null -ne $varSem -and $p95[1] -ge $MinimoMbps -and [math]::Abs($varSem) -ge $UmbralSemanal) {
            $regla = if ($varSem -gt 0) { 'SEMANAL_SUBIDA' } else { 'SEMANAL_BAJADA' }
            Add-Aviso $id $cli $regla $s $p95[0] $p95[1] $varSem ("semana {0} vs {1}" -f $sem[0].ToString('dd/MM'), $sem[1].ToString('dd/MM')) 'P95 semanal (medias de 2 h)'
        }
        # Caida a cero
        if ($null -ne $refCero -and $refCero -ge $MinimoMbps -and $null -ne $max24 -and $max24 -le $refCero * $UmbralCeroPct / 100) {
            Add-Aviso $id $cli 'CAIDA_A_CERO' $s $max24 $refCero (Get-Var $max24 $refCero) ("ultimas 24 h hasta {0}" -f $ultimo.ToString('dd/MM HH:mm')) 'Maximo 24 h frente a P95 de 4 semanas'
        }
        # Cambio brusco (2 dias seguidos, mismo sentido, frente al mismo dia de la semana anterior)
        $d1 = $dias[0].Var; $d2 = $dias[1].Var
        if ($null -ne $d1 -and $null -ne $d2 -and $dias[0].Ref -ge $MinimoMbps -and $dias[1].Ref -ge $MinimoMbps) {
            if ($d1 -ge $UmbralBrusco -and $d2 -ge $UmbralBrusco) {
                Add-Aviso $id $cli 'BRUSCO_SUBIDA' $s $dias[1].Act $dias[1].Ref $d2 ("{0} y {1}" -f $anteayer.ToString('dd/MM'), $ayer.ToString('dd/MM')) "Dia anterior: $d1 %"
            } elseif ($d1 -le -$UmbralBrusco -and $d2 -le -$UmbralBrusco) {
                Add-Aviso $id $cli 'BRUSCO_BAJADA' $s $dias[1].Act $dias[1].Ref $d2 ("{0} y {1}" -f $anteayer.ToString('dd/MM'), $ayer.ToString('dd/MM')) "Dia anterior: $d1 %"
            }
        }
        # Ocupacion
        if ($null -ne $ocup -and $ocup -ge $UmbralOcupacion) {
            Add-Aviso $id $cli 'OCUPACION_ALTA' $s $maxSem $cap $ocup ("semana {0}" -f $sem[0].ToString('dd/MM')) 'Maximo de medias de 2 h; el pico real puede ser mayor'
        }
        # Historico (prueba retroactiva)
        if ($Historico) {
            for ($k = 0; $k -lt $sem.Count - 1; $k++) {
                $vh = Get-Var $p95[$k] $p95[$k + 1]
                $hist.Add([pscustomobject]@{
                    idCliente = $id; cliente = $cli; sentido = $s
                    semana = $sem[$k].ToString('yyyy-MM-dd'); semana_ref = $sem[$k + 1].ToString('yyyy-MM-dd')
                    p95_mbps = if ($null -ne $p95[$k]) { [math]::Round($p95[$k], 1) } else { '' }
                    p95_ref_mbps = if ($null -ne $p95[$k + 1]) { [math]::Round($p95[$k + 1], 1) } else { '' }
                    variacion_pct = if ($null -ne $vh) { $vh } else { '' }
                    aviso = if ($null -ne $vh -and $p95[$k + 1] -ge $MinimoMbps -and [math]::Abs($vh) -ge $UmbralSemanal) { 'SI' } else { '' }
                })
            }
        }
    }
}

# ---------- Exportacion ----------

$rA = Join-Path $Salida "avisos_$hoy.csv"
$rM = Join-Path $Salida "metricas_$hoy.csv"
$avisos | Select-Object idCliente, cliente, regla, sentido, valor_mbps, referencia_mbps, variacion_pct, periodo, nota |
    Export-Csv -LiteralPath $rA -NoTypeInformation -Delimiter ';' -Encoding UTF8
$metricas | Export-Csv -LiteralPath $rM -NoTypeInformation -Delimiter ';' -Encoding UTF8
Write-Host "AVISOS=$rA"
Write-Host "METRICAS=$rM"
if ($Historico) {
    $rH = Join-Path $Salida "historico_$hoy.csv"
    $hist | Export-Csv -LiteralPath $rH -NoTypeInformation -Delimiter ';' -Encoding UTF8
    Write-Host "HISTORICO=$rH"
}
Write-Host ''
Write-Host ("Clientes analizados: {0}  |  Avisos: {1}" -f $archivos.Count, $avisos.Count)
if ($avisos.Count) {
    $lineas = @("$Version - $(Get-Date -Format 'dd/MM/yyyy HH:mm')", "Clientes analizados: $($archivos.Count)", "Avisos: $($avisos.Count) en $(@($avisos | Select-Object -ExpandProperty idCliente -Unique).Count) clientes", '', 'Regla                avisos  clientes')
    $avisos | Group-Object regla | Sort-Object Name | ForEach-Object {
        $lineas += ("{0,-20} {1,6}  {2,8}" -f $_.Name, $_.Count, @($_.Group | Select-Object -ExpandProperty idCliente -Unique).Count)
    }
    $lineas | ForEach-Object { Write-Host "  $_" }
    $lineas | Set-Content -LiteralPath (Join-Path $Salida "resumen_reglas_$hoy.txt") -Encoding UTF8
    $avisos | Format-Table cliente, regla, sentido, valor_mbps, referencia_mbps, variacion_pct, periodo -AutoSize
}
