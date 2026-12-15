$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
$csvPath = Join-Path $dir '게임설문_가상응답_50.csv'
$xlsxPath = Join-Path $dir '게임설문_결과.xlsx'
$rows = Import-Csv -Path $csvPath -Encoding UTF8
$N = $rows.Count
$headers = @($rows[0].PSObject.Properties.Name)

function ColName([int]$i) {
  $s = ''
  $i += 1
  while ($i -gt 0) {
    $m = ($i - 1) % 26
    $s = [char](65 + $m) + $s
    $i = [math]::Floor(($i - 1) / 26)
  }
  return $s
}
function Esc([string]$t) {
  return $t.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;').Replace('"', '&quot;')
}
# 시트 XML 생성: 각 행은 값 배열. 숫자는 그대로 숫자로 저장
function SheetXml($data, $widths) {
  $sb = New-Object System.Text.StringBuilder
  [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
  [void]$sb.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols>')
  for ($c = 0; $c -lt $widths.Count; $c++) {
    $w = $widths[$c]
    $n = $c + 1
    [void]$sb.Append("<col min=""$n"" max=""$n"" width=""$w"" customWidth=""1""/>")
  }
  [void]$sb.Append('</cols><sheetData>')
  for ($r = 0; $r -lt $data.Count; $r++) {
    $row = $data[$r]
    [void]$sb.Append("<row r=""$($r + 1)"">")
    for ($c = 0; $c -lt $row.Count; $c++) {
      $v = $row[$c]
      if ($null -eq $v -or "$v" -eq '') { continue }
      $ref = (ColName $c) + ($r + 1)
      if ($v -is [double] -or $v -is [int]) {
        [void]$sb.Append("<c r=""$ref""><v>$v</v></c>")
      } else {
        [void]$sb.Append("<c r=""$ref"" t=""inlineStr""><is><t xml:space=""preserve"">$(Esc ([string]$v))</t></is></c>")
      }
    }
    [void]$sb.Append('</row>')
  }
  [void]$sb.Append('</sheetData></worksheet>')
  return $sb.ToString()
}

# ── 시트 1: 응답 원본 ─────────────────────────
$responseData = @()
$responseData += ,$headers
foreach ($r in $rows) {
  $line = @()
  foreach ($h in $headers) { $line += [string]$r.$h }
  $responseData += ,$line
}
$responseWidths = @(10, 10, 14, 16, 60, 60, 44, 22, 16, 40, 50)
$sheet1 = SheetXml $responseData $responseWidths

# ── 시트 2: 문항별 요약 ───────────────────────
function SplitTally($col) {
  $all = @()
  foreach ($r in $rows) { if ($r.$col) { $all += ($r.$col -split '; ') } }
  return @($all | Group-Object | Sort-Object Count -Descending)
}
function SingleTally($col) {
  return @($rows | ForEach-Object { $_.$col } | Group-Object | Sort-Object Count -Descending)
}

$sum = New-Object System.Collections.ArrayList
[void]$sum.Add(@('게임 설문 결과 요약 (가상 응답 50건)'))
[void]$sum.Add(@('※ 실제 응답이 아닌 가상 데이터를 집계한 결과입니다.'))
[void]$sum.Add(@())

function AddBlock($title, $groups, $pctBase, $label) {
  [void]$sum.Add(@($title))
  [void]$sum.Add(@('선택지', '응답 수', $label))
  foreach ($g in $groups) {
    $pct = [math]::Round($g.Count / $pctBase, 3)
    [void]$sum.Add(@([string]$g.Name, [int]$g.Count, $pct))
  }
  [void]$sum.Add(@())
}

AddBlock '1. 연령대' (SingleTally '연령대') $N '비율'
AddBlock '2. 제주 방문 경험' (SingleTally '제주방문') $N '비율'
AddBlock '3. 드라이브 게임 즐기는 정도' (SingleTally '드라이브게임') $N '비율'
AddBlock '4. 가장 기대되는 점 (복수 선택)' (SplitTally '기대점') $N '응답자 중 비율'
AddBlock '5. 게임에 넣었으면 하는 관광지 (최대 3개, 복수 선택)' (SplitTally '관광지') $N '응답자 중 비율'
AddBlock '6. 그래픽 스타일' (SingleTally '그래픽') $N '비율'
AddBlock '7. 운전 시점' (SingleTally '시점') $N '비율'
AddBlock '8. 한 바퀴 주행 시간' (SingleTally '주행시간') $N '비율'
AddBlock '9. 플레이 방식' (SingleTally '플레이방식') $N '비율'

$commented = @($rows | Where-Object { $_.의견 -ne '' }).Count
[void]$sum.Add(@('10. 자유 의견'))
[void]$sum.Add(@('의견을 작성한 응답', [int]$commented, [math]::Round($commented / $N, 3)))

# 비율 칸은 소수(0.26)이므로 엑셀 서식이 없으면 소수로 보입니다. 백분율 표시는 엑셀에서 적용하세요.
$sheet2 = SheetXml $sum.ToArray() @(60, 12, 16)

# ── xlsx 패키지 ───────────────────────────────
$enc = New-Object System.Text.UTF8Encoding($false)
$parts = [ordered]@{
  '[Content_Types].xml' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'
  '_rels/.rels' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
  'xl/workbook.xml' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="요약" sheetId="2" r:id="rId2"/><sheet name="응답" sheetId="1" r:id="rId1"/></sheets></workbook>'
  'xl/_rels/workbook.xml.rels' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>'
  'xl/worksheets/sheet1.xml' = $sheet1
  'xl/worksheets/sheet2.xml' = $sheet2
}

if (Test-Path $xlsxPath) { Remove-Item $xlsxPath -Force }
$fs = [System.IO.File]::Open($xlsxPath, 'Create')
$zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
foreach ($k in $parts.Keys) {
  $entry = $zip.CreateEntry($k, [System.IO.Compression.CompressionLevel]::Optimal)
  $s = $entry.Open()
  $bytes = $enc.GetBytes([string]$parts[$k])
  $s.Write($bytes, 0, $bytes.Length)
  $s.Close()
}
$zip.Dispose()
$fs.Close()
Write-Output "XLSX: $xlsxPath"
