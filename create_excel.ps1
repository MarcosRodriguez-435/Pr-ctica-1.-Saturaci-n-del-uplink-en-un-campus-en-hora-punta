$workspace = Split-Path -Parent $MyInvocation.MyCommand.Definition
Set-Location $workspace
$tmp = Join-Path $workspace 'tmp_xlsx'
if (Test-Path $tmp) { Remove-Item $tmp -Recurse -Force }
New-Item -Path $tmp -ItemType Directory | Out-Null
New-Item -Path (Join-Path $tmp '_rels') -ItemType Directory | Out-Null
New-Item -Path (Join-Path $tmp 'xl') -ItemType Directory | Out-Null
New-Item -Path (Join-Path $tmp 'xl\_rels') -ItemType Directory | Out-Null
New-Item -Path (Join-Path $tmp 'xl\worksheets') -ItemType Directory | Out-Null

function EscapeXml([string]$text) {
    return $text -replace '&','&amp;' -replace '<','&lt;' -replace '>','&gt;' -replace '"','&quot;' -replace "'","&apos;"
}

function CreateSheet($headers, $rows) {
    $xml = "<?xml version='1.0' encoding='UTF-8'?>`n<worksheet xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'>`n  <sheetData>`n"
    $rowIndex = 1
    $xml += "    <row r='$rowIndex'>`n"
    for ($col = 0; $col -lt $headers.Count; $col++) {
        $colName = [char](65 + $col)
        $xml += "      <c r='${colName}${rowIndex}' t='inlineStr'><is><t>$(EscapeXml $headers[$col])</t></is></c>`n"
    }
    $xml += "    </row>`n"
    foreach ($row in $rows) {
        $rowIndex++
        $xml += "    <row r='$rowIndex'>`n"
        for ($col = 0; $col -lt $row.Count; $col++) {
            $colName = [char](65 + $col)
            $value = $row[$col]
            if ($null -eq $value) { $value = '' }
            if ($value -is [string]) {
                $xml += "      <c r='${colName}${rowIndex}' t='inlineStr'><is><t>$(EscapeXml $value)</t></is></c>`n"
            } else {
                $xml += "      <c r='${colName}${rowIndex}'><v>$value</v></c>`n"
            }
        }
        $xml += "    </row>`n"
    }
    $xml += "  </sheetData>`n</worksheet>"
    return $xml
}

$W = 3.84e6
$reuse = 0.65
$fading = 1.10
$interference = 1.15
$base_pc = 1.0
$degraded_pc = 1.25
$services = @(12.2, 32.0, 64.0)
$speeds = @(3.0, 15.0, 50.0)
$activities = @(0.4, 0.5, 0.6, 0.7)

function mobility_loss($speed) {
    if ($speed -le 3) { return 1.00 }
    if ($speed -le 15) { return 1.08 }
    return 1.18
}

function uplink_load($activity, $rate, $reuseFactor, $speed, $pcFactor) {
    $base = $activity * ($rate * 1000.0 / $W)
    return $base * $reuseFactor * $fading * $interference * $pcFactor * (mobility_loss $speed)
}

$loadRows = @()
foreach ($service in $services) {
    foreach ($speed in $speeds) {
        foreach ($activity in $activities) {
            $ideal = [math]::Round((uplink_load $activity $service $reuse $speed $base_pc), 8)
            $degrad = [math]::Round((uplink_load $activity $service $reuse $speed $degraded_pc), 8)
            $loadRows += ,@($service, $speed, $activity, $ideal, $degrad)
        }
    }
}

$threshold = 0.70
$maxRows = @()
foreach ($service in $services) {
    foreach ($speed in $speeds) {
        foreach ($activity in $activities) {
            $idealLoad = uplink_load $activity $service $reuse $speed $base_pc
            $degrLoad = uplink_load $activity $service $reuse $speed $degraded_pc
            $idealN = [math]::Floor($threshold / $idealLoad)
            $degrN = [math]::Floor($threshold / $degrLoad)
            $maxRows += ,@($service, $speed, $activity, $idealN, $degrN)
        }
    }
}

$pcRows = @()
foreach ($service in $services) {
    foreach ($speed in $speeds) {
        $idealLoad = uplink_load 0.5 $service $reuse $speed $base_pc
        $degrLoad = uplink_load 0.5 $service $reuse $speed $degraded_pc
        $idealN = [math]::Floor($threshold / $idealLoad)
        $degrN = [math]::Floor($threshold / $degrLoad)
        $rel = if ($idealN -eq 0) { 0 } else { [math]::Round((($idealN - $degrN) / $idealN) * 100, 2) }
        $pcRows += ,@($service, $speed, $idealN, $degrN, $rel)
    }
}

$admRows = @()
$service = 64.0; $speed = 50.0; $activity = 0.7; $intensiveShare = 0.4
$load = uplink_load $activity $service $reuse $speed $base_pc
$total = [math]::Floor($threshold / $load)
$heavy = [math]::Floor($total * $intensiveShare)
$light = $total - $heavy
$admRows += ,@($service, $speed, $activity, $total, $heavy, $light)

$paramRows = @(
    @('Parámetro','Valor'),
    @('Ancho de banda (Hz)', $W),
    @('Factor de reutilización', $reuse),
    @('Umbral de carga', $threshold),
    @('Margen fading', $fading),
    @('Margen interferencia', $interference),
    @('Control potencia ideal', $base_pc),
    @('Control potencia degradado', $degraded_pc),
    @('Velocidades (km/h)', '3, 15, 50'),
    @('Servicios (kb/s)', '12.2, 32, 64'),
    @('Actividad', '0.4, 0.5, 0.6, 0.7')
)

$sheet1 = CreateSheet @('Parámetro','Valor') $paramRows
$sheet2 = CreateSheet @('Servicio (kb/s)','Velocidad (km/h)','Actividad','Carga ideal','Carga degradada') $loadRows
$sheet3 = CreateSheet @('Servicio (kb/s)','Velocidad (km/h)','Actividad','Nmax ideal','Nmax degradado') $maxRows
$sheet4 = CreateSheet @('Servicio (kb/s)','Velocidad (km/h)','Nmax ideal','Nmax degradado','Pérdida relativa (%)') $pcRows
$sheet5 = CreateSheet @('Servicio (kb/s)','Velocidad (km/h)','Actividad','N_total','N_heavy','N_light') $admRows

Set-Content -Path (Join-Path $tmp 'xl\worksheets\sheet1.xml') -Value $sheet1 -Encoding UTF8
Set-Content -Path (Join-Path $tmp 'xl\worksheets\sheet2.xml') -Value $sheet2 -Encoding UTF8
Set-Content -Path (Join-Path $tmp 'xl\worksheets\sheet3.xml') -Value $sheet3 -Encoding UTF8
Set-Content -Path (Join-Path $tmp 'xl\worksheets\sheet4.xml') -Value $sheet4 -Encoding UTF8
Set-Content -Path (Join-Path $tmp 'xl\worksheets\sheet5.xml') -Value $sheet5 -Encoding UTF8

$ct = "<?xml version='1.0' encoding='UTF-8'?>`n<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'>`n  <Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/>`n  <Default Extension='xml' ContentType='application/xml'/>`n  <Override PartName='/xl/workbook.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'/>`n  <Override PartName='/xl/worksheets/sheet1.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'/>`n  <Override PartName='/xl/worksheets/sheet2.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'/>`n  <Override PartName='/xl/worksheets/sheet3.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'/>`n  <Override PartName='/xl/worksheets/sheet4.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'/>`n  <Override PartName='/xl/worksheets/sheet5.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'/>`n</Types>"
Set-Content -Path (Join-Path $tmp '[Content_Types].xml') -Value $ct -Encoding UTF8

$rels = "<?xml version='1.0' encoding='UTF-8'?>`n<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>`n  <Relationship Id='rId1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument' Target='xl/workbook.xml'/>`n</Relationships>"
Set-Content -Path (Join-Path $tmp '_rels\.rels') -Value $rels -Encoding UTF8

$wb = "<?xml version='1.0' encoding='UTF-8'?>`n<workbook xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'>`n  <sheets>`n    <sheet name='Parametros' sheetId='1' r:id='rId1'/>`n    <sheet name='CargaUsuario' sheetId='2' r:id='rId2'/>`n    <sheet name='Nmax' sheetId='3' r:id='rId3'/>`n    <sheet name='ControlPotencia' sheetId='4' r:id='rId4'/>`n    <sheet name='Admision' sheetId='5' r:id='rId5'/>`n  </sheets>`n</workbook>"
Set-Content -Path (Join-Path $tmp 'xl\workbook.xml') -Value $wb -Encoding UTF8

$wbrels = "<?xml version='1.0' encoding='UTF-8'?>`n<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>`n  <Relationship Id='rId1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet' Target='worksheets/sheet1.xml'/>`n  <Relationship Id='rId2' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet' Target='worksheets/sheet2.xml'/>`n  <Relationship Id='rId3' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet' Target='worksheets/sheet3.xml'/>`n  <Relationship Id='rId4' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet' Target='worksheets/sheet4.xml'/>`n  <Relationship Id='rId5' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet' Target='worksheets/sheet5.xml'/>`n</Relationships>"
Set-Content -Path (Join-Path $tmp 'xl\_rels\workbook.xml.rels') -Value $wbrels -Encoding UTF8

$xlsx = Join-Path $workspace 'Practica-1-Uplink.xlsx'
if (Test-Path $xlsx) { Remove-Item $xlsx -Force }
Compress-Archive -Path (Join-Path $tmp '*') -DestinationPath $xlsx -Force
Write-Host "Created $xlsx"
