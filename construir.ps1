<#
  Genera almacen\index.html a partir de los Excel ALMACEN.xlsx y MODELOS.xlsx.
  Uso:
    powershell -ExecutionPolicy Bypass -File construir.ps1
    powershell -ExecutionPolicy Bypass -File construir.ps1 -Almacen "ruta\ALMACEN.xlsx" -Modelos "ruta\MODELOS.xlsx"
  Cada vez que cambies el Excel, vuelve a ejecutarlo.
#>
param(
  [string]$Almacen = "$env:USERPROFILE\OneDrive\Escritorio\ALMACEN.xlsx",
  [string]$Modelos = "$env:USERPROFILE\OneDrive\Escritorio\MODELOS.xlsx"
)
$ErrorActionPreference = "Stop"
$aqui = Split-Path -Parent $MyInvocation.MyCommand.Path

# Anaqueles tal como están dibujados en la hoja ALMACEN:
# id, columna del número de nivel, columna del contenido, fila inicial, fila final
$anaqueles = @(
  @{ id = "G"; num = "D"; txt = "E"; ini = 3;  fin = 11 },   # arriba al centro
  @{ id = "F"; num = "B"; txt = "C"; ini = 12; fin = 20 },   # izquierda
  @{ id = "E"; num = "H"; txt = "I"; ini = 12; fin = 20 },   # derecha
  @{ id = "D"; num = "D"; txt = "E"; ini = 21; fin = 29 },   # junto a las escaleras
  @{ id = "C"; num = "D"; txt = "E"; ini = 34; fin = 40 },   # tercera fila (3F)
  @{ id = "B"; num = "B"; txt = "C"; ini = 44; fin = 50 },   # Toyota, abajo a la izquierda
  @{ id = "A"; num = "H"; txt = "I"; ini = 44; fin = 50 }    # Toyota, abajo a la derecha
)

function Read-Hoja([string]$xlsx) {
  # Devuelve un diccionario "C12" -> texto de la primera hoja del libro
  $tmp = Join-Path $env:TEMP ("xl_" + [guid]::NewGuid().ToString("N"))
  New-Item -ItemType Directory $tmp | Out-Null
  try {
    Copy-Item $xlsx "$tmp\libro.zip"
    Expand-Archive "$tmp\libro.zip" "$tmp\x"
    $ss = @()
    $ssPath = "$tmp\x\xl\sharedStrings.xml"
    if (Test-Path $ssPath) {
      [xml]$s = [IO.File]::ReadAllText($ssPath, [Text.Encoding]::UTF8)
      foreach ($si in $s.sst.si) {
        $ss += ($si.SelectNodes(".//*[local-name()='t']") | ForEach-Object { $_.InnerText }) -join ""
      }
    }
    [xml]$x = [IO.File]::ReadAllText("$tmp\x\xl\worksheets\sheet1.xml", [Text.Encoding]::UTF8)
    $celdas = @{}
    foreach ($row in $x.worksheet.sheetData.row) {
      foreach ($c in $row.c) {
        if ($null -eq $c.v -and $null -eq $c.is) { continue }
        $v = if ($c.t -eq "s") { $ss[[int]$c.v] } elseif ($c.t -eq "inlineStr") { $c.is.InnerText } else { [string]$c.v }
        $celdas[$c.r] = $v
      }
    }
    return $celdas
  } finally { Remove-Item -Recurse -Force $tmp }
}

function J([string]$s) {
  if ($null -eq $s) { $s = "" }
  $s = ($s -replace '\s+', ' ').Trim()
  return '"' + ($s -replace '\\', '\\' -replace '"', '\"') + '"'
}

$a = Read-Hoja $Almacen
$m = Read-Hoja $Modelos

# ---- Anaqueles: [anaquel, nivel, texto] ----
$filas = New-Object System.Collections.Generic.List[string]
foreach ($q in $anaqueles) {
  for ($r = $q.ini; $r -le $q.fin; $r++) {
    $nivel = $r - $q.ini + 1
    $t = $a["$($q.txt)$r"]
    $filas.Add("[" + (J $q.id) + ",$nivel," + (J $t) + "]")
  }
}

# ---- Modelos: [vehiculo, filas, codigo, años, estado] (sin precios) ----
$mods = New-Object System.Collections.Generic.List[string]
$ultimo = 0
foreach ($k in $m.Keys) { if ($k -match '^[A-Z]+(\d+)$' -and [int]$Matches[1] -gt $ultimo) { $ultimo = [int]$Matches[1] } }
# Columnas por el nombre del encabezado (VEHICULO, FILAS, MODELO, AÑO, PRECIO): siguen funcionando si se mueven o se borran columnas
$col = @{}; $fila0 = 0
for ($r = 1; $r -le [Math]::Min(15, $ultimo) -and -not $fila0; $r++) {
  foreach ($k in @($m.Keys | Where-Object { $_ -match "^([A-Z]+)$r$" })) {
    $t = ([string]$m[$k]).Normalize([Text.NormalizationForm]::FormD) -replace '\p{Mn}', '' -replace '\s+', ' '
    $t = $t.Trim().ToUpper(); $letra = $k -replace '\d', ''
    if ($t -match '^VEHICULO') { $col.veh = $letra } elseif ($t -match '^FILAS?$') { $col.fil = $letra } elseif ($t -match '^(MODELO|CODIGO)') { $col.cod = $letra }
    elseif ($t -match '^A.?O') { $col.anio = $letra } elseif ($t -match '^(PRECIO|ESTADO)') { $col.est = $letra }
  }
  if ($col.veh) { $fila0 = $r }
}
$faltan = @('veh', 'fil', 'cod', 'anio', 'est') | Where-Object { -not $col[$_] }
if ($faltan) { throw "MODELOS.xlsx: no encuentro los encabezados VEHICULO, FILAS, MODELO, AÑO y PRECIO (faltan: $($faltan -join ', '))." }
for ($r = $fila0 + 1; $r -le $ultimo; $r++) {
  $veh = $m["$($col.veh)$r"]; if (-not $veh) { continue }
  $fil = [string]$m["$($col.fil)$r"]; $cod = [string]$m["$($col.cod)$r"]; $anio = [string]$m["$($col.anio)$r"]; $est = [string]$m["$($col.est)$r"]
  if ($fil -notmatch '^(2F|3F)$' -and $cod -notmatch '^CM-') { continue }   # solo pisos (no correlluvias ni pisaderas)
  if ($est -match '^[\d.,\s]+$') { $est = "" }
  $mods.Add("[" + (J $veh) + "," + (J $fil) + "," + (J $cod) + "," + (J $anio) + "," + (J $est) + "]")
}

$fecha = (Get-Date).ToString("dd/MM/yyyy HH:mm")
$datos = "{`"fecha`":" + (J $fecha) + ",`"anaqueles`":[" + ($filas -join ",") + "],`"modelos`":[" + ($mods -join ",") + "]}"

$plantilla = [IO.File]::ReadAllText("$aqui\plantilla.html", [Text.Encoding]::UTF8)
$logo = [IO.File]::ReadAllText("$aqui\..\shalom-form\img-logo.txt", [Text.Encoding]::UTF8).Trim()
$html = $plantilla.Replace("__DATOS__", $datos).Replace("__LOGO__", $logo)
[IO.File]::WriteAllText("$aqui\index.html", $html, (New-Object Text.UTF8Encoding($false)))
Write-Output ("Listo: {0} niveles y {1} modelos -> {2}\index.html ({3})" -f $filas.Count, $mods.Count, $aqui, $fecha)
