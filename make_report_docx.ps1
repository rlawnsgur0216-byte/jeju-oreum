$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$html = Get-Content -Raw -Encoding UTF8 (Join-Path $root 'report.html')
$m = [regex]::Match($html, '(?m)^const DATA = (.*);\s*$')
if (-not $m.Success) { throw 'report.html 에서 DATA를 찾지 못했습니다.' }
$D = $m.Groups[1].Value | ConvertFrom-Json
$out = Join-Path $root 'report.docx'
$TOTAL = [int]$D.total

function Esc([string]$s) { return [Security.SecurityElement]::Escape($s) }

function Run([string]$text, [int]$size = 20, [bool]$bold = $false, [string]$color = '3B3F45') {
  $b = ''; if ($bold) { $b = '<w:b/>' }
  return ('<w:r><w:rPr><w:rFonts w:ascii="Malgun Gothic" w:hAnsi="Malgun Gothic" w:eastAsia="Malgun Gothic"/>{0}<w:color w:val="{1}"/><w:sz w:val="{2}"/><w:szCs w:val="{2}"/></w:rPr><w:t xml:space="preserve">{3}</w:t></w:r>' -f $b, $color, $size, (Esc $text))
}
function Para([string]$text, [int]$size = 20, [bool]$bold = $false, [string]$color = '3B3F45', [int]$after = 120) {
  return ('<w:p><w:pPr><w:spacing w:before="60" w:after="{0}"/></w:pPr>{1}</w:p>' -f $after, (Run $text $size $bold $color))
}
function Heading([string]$text) {
  return ('<w:p><w:pPr><w:keepNext/><w:spacing w:before="360" w:after="140"/><w:pBdr><w:bottom w:val="single" w:sz="8" w:space="4" w:color="F28C28"/></w:pBdr></w:pPr>{0}</w:p>' -f (Run $text 30 $true '1F7A8C'))
}
function Cell([string]$text, [int]$width, [bool]$header = $false) {
  $shade = ''; $color = '3B3F45'
  if ($header) { $shade = '<w:shd w:val="clear" w:color="auto" w:fill="3B3F45"/>'; $color = 'FFFFFF' }
  return ('<w:tc><w:tcPr><w:tcW w:w="{0}" w:type="dxa"/>{1}</w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>{2}</w:p></w:tc>' -f $width, $shade, (Run $text 19 $header $color))
}
function Table([string[]]$headers, $rows, [int[]]$widths) {
  $sum = 0; foreach ($w in $widths) { $sum += $w }
  $grid = ''; foreach ($w in $widths) { $grid += ('<w:gridCol w:w="{0}"/>' -f $w) }
  $bd = '<w:top w:val="single" w:sz="4" w:color="BFBFBF"/><w:left w:val="single" w:sz="4" w:color="BFBFBF"/><w:bottom w:val="single" w:sz="4" w:color="BFBFBF"/><w:right w:val="single" w:sz="4" w:color="BFBFBF"/><w:insideH w:val="single" w:sz="4" w:color="BFBFBF"/><w:insideV w:val="single" w:sz="4" w:color="BFBFBF"/>'
  $x = ('<w:tbl><w:tblPr><w:tblW w:w="{0}" w:type="dxa"/><w:tblBorders>{1}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>{2}</w:tblGrid>' -f $sum, $bd, $grid)
  $x += '<w:tr><w:trPr><w:tblHeader/></w:trPr>'
  for ($c = 0; $c -lt $headers.Count; $c++) { $x += (Cell $headers[$c] $widths[$c] $true) }
  $x += '</w:tr>'
  foreach ($row in $rows) {
    $x += '<w:tr><w:trPr><w:cantSplit/></w:trPr>'
    for ($c = 0; $c -lt $row.Count; $c++) { $x += (Cell ([string]$row[$c]) $widths[$c] $false) }
    $x += '</w:tr>'
  }
  $x += '</w:tbl>'
  return $x + (Para '' 10 $false '3B3F45' 60)
}

# 페르소나: 대표 그룹 이름별로 설명을 붙입니다 (수치는 그룹 데이터에서 가져옵니다).
$PERSONA = @{
  '장기 체류형' = @{ name = '장기 체류 탐험가'; line = '며칠씩 머물며 시간표대로 움직이고 싶은 사람';
    needs = '여러 날 일정표, 영업시간 확인 시각, 실시간 버스 도착 정보' };
  '렌터카 운전형' = @{ name = '렌터카 운전 여행자'; line = '직접 운전해 여러 곳을 빠르게 돌고 싶은 사람';
    needs = '오프라인 지도, 주차 가능 여부와 요금, 영업 상태 확인' };
  '대중교통·택시형' = @{ name = '대중교통·택시 여행자'; line = '버스와 택시로 이동하며 기다리는 시간을 줄이고 싶은 사람';
    needs = '택시 호출 연계, 버스 도착 정보, 관광지 혼잡도' };
  '단기 편안형' = @{ name = '단기 편안 여행자'; line = '불편은 적지만 결제와 길 찾기 정보만큼은 확실했으면 하는 사람';
    needs = '결제 가능 여부 표시, 오프라인 지도 기본 제공' }
}

$b = New-Object System.Text.StringBuilder
[void]$b.Append((Para '제주 여행자 불편 설문 리포트' 44 $true '3B3F45' 60))
[void]$b.Append((Para ('응답 {0}건 · 주관식 {1}건' -f $TOTAL, $D.freeCount) 22 $false '1F7A8C' 60))
[void]$b.Append((Para $D.note 18 $false '7A7F86' 240))

# 1. 분석 결과
[void]$b.Append((Heading '1. 분석 결과 (문항별 집계)'))
[void]$b.Append((Para ('응답자 {0}명 기준. 복수 선택 문항은 응답자 중 해당 선택을 고른 비율입니다.' -f $TOTAL) 19 $false '7A7F86' 160))
foreach ($q in $D.questions) {
  [void]$b.Append((Para $q.title 22 $true '1F7A8C' 80))
  $rows = @()
  foreach ($it in @($q.items)) { $rows += ,@($it.label, [string]$it.count, ('{0}%' -f [math]::Round($it.count * 100 / $TOTAL))) }
  [void]$b.Append((Table @('선택지', '응답 수', '비율') $rows @(5638, 2000, 2000)))
  [void]$b.Append((Para ('분석: ' + $q.analysis) 19 $false '3B3F45' 200))
}

# 2. 인사이트
[void]$b.Append((Heading '2. 인사이트 5가지'))
$rows = @(); $i = 1
foreach ($x in @($D.insights)) { $rows += ,@([string]$i, $x.title, $x.evidence, $x.action); $i++ }
[void]$b.Append((Table @('#', '인사이트', '근거', '앱 반영') $rows @(500, 2500, 3300, 3338)))

# 3. 대표 그룹
[void]$b.Append((Heading '3. 대표 응답자 그룹'))
[void]$b.Append((Para '설문에 동행 문항은 없어 포함하지 않았습니다. 이동 수단은 이동 불편 응답으로 추정했습니다.' 19 $false '7A7F86' 160))
$rows = @()
foreach ($g in @($D.groups)) { $rows += ,@($g.name, ('{0}% ({1}명)' -f $g.share, $g.count), $g.age, $g.stay, $g.move, $g.pain, $g.feat) }
[void]$b.Append((Table @('그룹', '비율', '연령', '체류', '이동 수단', '가장 큰 불편', '가장 원하는 기능') $rows @(1250, 1000, 1400, 1250, 1450, 1900, 1388)))

# 4. 페르소나
[void]$b.Append((Heading '4. 페르소나 (대표 인물 4명)'))
[void]$b.Append((Para '아래 인물은 설문 집계를 바탕으로 만든 가상의 대표 인물입니다. 표본이 3명뿐인 단기 편안 여행자는 참고용으로만 보세요.' 19 $false '7A7F86' 200))
foreach ($g in @($D.groups)) {
  $p = $PERSONA[$g.name]
  if (-not $p) { continue }
  [void]$b.Append((Para $p.name 24 $true 'F28C28' 60))
  $rows = @(
    @('대표 그룹', ('{0} ({1}%, {2}명)' -f $g.name, $g.share, $g.count)),
    @('한 줄 소개', $p.line),
    @('상황', ('연령: {0} / 체류: {1} / 이동: {2}' -f $g.age, $g.stay, $g.move)),
    @('가장 큰 불편', $g.pain),
    @('가장 원하는 기능', $g.feat),
    @('앱에 필요한 것', $p.needs)
  )
  [void]$b.Append((Table @('항목', '내용') $rows @(2000, 7638)))
}

$body = $b.ToString()
$sect = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr>'
$docXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>' + $body + $sect + '</w:body></w:document>'
$contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
$rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'

# XML 검사
[void][xml]$docXml

Add-Type -AssemblyName System.IO.Compression
if (Test-Path -LiteralPath $out) { Remove-Item -LiteralPath $out -Force }
$utf8 = New-Object Text.UTF8Encoding($false)
$fs = [IO.File]::Open($out, [IO.FileMode]::CreateNew)
$zip = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Create)
foreach ($pair in @(@('[Content_Types].xml', $contentTypes), @('_rels/.rels', $rels), @('word/document.xml', $docXml))) {
  $entry = $zip.CreateEntry($pair[0])
  $s = $entry.Open()
  $bytes = $utf8.GetBytes($pair[1])
  $s.Write($bytes, 0, $bytes.Length)
  $s.Dispose()
}
$zip.Dispose()
$fs.Dispose()
Write-Output "DOCX: $out"
