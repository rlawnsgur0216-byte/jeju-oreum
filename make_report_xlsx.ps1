$ErrorActionPreference = 'Stop'
# 엑셀 프로그램 없이 xlsx 파일 구조를 직접 써서 report.xlsx 를 만듭니다.
# - 응답 시트에 원본 응답을 넣고, 문항 시트의 집계 표는 COUNTIF 수식으로 응답 시트를 읽습니다.
# - 차트는 집계 표의 셀을 가리키므로, 응답이나 표 숫자를 고치면 차트도 바뀝니다.
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$src = Join-Path $root 'docs\설문결과.xlsx'
$dst = Join-Path $root 'report.xlsx'
$inv = [Globalization.CultureInfo]::InvariantCulture

# ── 1. 원본 응답 읽기 ───────────────────────────────
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zin = [System.IO.Compression.ZipFile]::OpenRead($src)
function ReadEntry($name) {
  $e = $zin.GetEntry($name); $rd = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8)
  $t = $rd.ReadToEnd(); $rd.Close(); return $t
}
[xml]$ss = ReadEntry 'xl/sharedStrings.xml'
[xml]$sh = ReadEntry 'xl/worksheets/sheet1.xml'
$zin.Dispose()
$strs = @()
foreach ($si in $ss.sst.si) { $strs += ($si.t + (($si.r | ForEach-Object { $_.t }) -join '')) }
$grid = @()
foreach ($row in $sh.worksheet.sheetData.row) {
  $vals = @{}
  foreach ($c in $row.c) {
    $col = ($c.r -replace '\d', '')
    $v = $c.v
    if ($c.t -eq 's') { $v = $strs[[int]$v] }
    $vals[$col] = [string]$v
  }
  $grid += , $vals
}
$N = $grid.Count - 1          # 응답 수 (50)
$LAST = $N + 1                # 마지막 데이터 행 (51)
$COLS = @('A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K')

# ── 2. 문항 정의 ────────────────────────────────────
$QS = @(
  @{ sheet = 'Q1 연령대'; col = 'B'; title = '연령대'; kind = 'single'; chart = 'col';
     opts = @('10대', '20대', '30대', '40대', '50대', '60대 이상') },
  @{ sheet = 'Q2 체류 기간'; col = 'C'; title = '제주 체류 기간'; kind = 'single'; chart = 'pie';
     opts = @('당일치기', '1박 2일', '2박 3일', '3박 4일 이상') },
  @{ sheet = 'Q3 전반 불편도'; col = 'D'; title = '전반적 불편도'; kind = 'single'; chart = 'bar';
     opts = @('매우 불편했다', '약간 불편했다', '보통이다', '별로 불편하지 않았다', '전혀 불편하지 않았다') },
  @{ sheet = 'Q4 이동 불편'; col = 'E'; title = '이동 중 불편한 점 (복수 선택)'; kind = 'multi'; chart = 'bar';
     opts = @('대중교통 배차 간격이 길고 도착 시간을 알기 어려움', '렌터카 주차 공간 부족', '택시를 잡거나 호출하기 어려움', '도로가 복잡하고 내비게이션 안내가 부정확함', '버스 노선·환승 정보를 찾기 어려움', '특별히 불편한 점은 없었음') },
  @{ sheet = 'Q5 관광지 불편'; col = 'F'; title = '관광지 불편 (복수 선택)'; kind = 'multi'; chart = 'bar';
     opts = @('주차 공간 부족 또는 주차 요금 부담', '관광지가 너무 붐벼 관람이 어려움', '운영시간·휴무일 정보가 실제와 다름', '화장실 등 편의시설 부족', '입장권 구매 및 예약 절차가 번거로움', '특별히 불편한 점은 없었음') },
  @{ sheet = 'Q6 식당 불편'; col = 'G'; title = '식당·카페 불편 (복수 선택)'; kind = 'multi'; chart = 'bar';
     opts = @('대기 시간이 길고 웨이팅 상황을 미리 알 수 없음', '검색한 영업시간과 실제 영업시간이 다름', '메뉴 안내가 외국어로 되어 있지 않음', '카드·간편결제가 안 되는 곳이 있음', '특별히 불편한 점은 없었음') },
  @{ sheet = 'Q7 정보 검색'; col = 'H'; title = '여행 정보 검색의 어려움 (복수 선택)'; kind = 'multi'; chart = 'bar';
     opts = @('여러 사이트·앱에 정보가 흩어져 있어 한 번에 찾기 어려움', '정보가 오래되어 현재와 맞지 않음', '여행 일정과 이동 동선을 짜기 어려움', '날씨·기상 악화 정보를 실시간으로 받기 어려움', '특별히 어려웠던 점은 없었음') },
  @{ sheet = 'Q8 원하는 기능'; col = 'I'; title = '원하는 앱 기능 (복수 선택)'; kind = 'multi'; chart = 'bar';
     opts = @('버스·택시 실시간 도착 정보', '관광지·주차장 실시간 혼잡도', '식당 웨이팅 및 영업시간 확인', '외국어 안내 (다국어 지원)', '날씨·기상 특보 알림', '여행 일정·동선 자동 추천', '오프라인에서도 쓸 수 있는 지도') },
  @{ sheet = 'Q9 사용 의향'; col = 'J'; title = '앱 사용 의향'; kind = 'single'; chart = 'pie';
     opts = @('적극적으로 사용하고 싶다', '필요하면 사용하겠다', '잘 모르겠다', '사용하지 않겠다') }
)
$THEMES = @(
  @{ name = '예약·결제 절차'; kw = @('입장권', '예약') },
  @{ name = '정확한 영업·운영 정보'; kw = @('영업시간') },
  @{ name = '주차·혼잡'; kw = @('주차') },
  @{ name = '외국어 안내'; kw = @('외국어') },
  @{ name = '오프라인 지도·길 안내'; kw = @('오프라인') },
  @{ name = '실시간 교통·대기 정보'; kw = @('버스', '택시', '환승', '웨이팅') },
  @{ name = '일정·정보 통합'; kw = @('일정', '동선', '한곳') }
)

# ── 3. XML 조각 만드는 도구 ─────────────────────────
function X([string]$s) { return [Security.SecurityElement]::Escape($s) }
function StrC([string]$ref, [string]$text, [int]$style = 0) {
  return ('<c r="{0}" t="inlineStr" s="{1}"><is><t xml:space="preserve">{2}</t></is></c>' -f $ref, $style, (X $text))
}
function NumC([string]$ref, $n, [int]$style = 0) {
  return ('<c r="{0}" s="{1}"><v>{2}</v></c>' -f $ref, $style, ([double]$n).ToString($inv))
}
function FmlC([string]$ref, [string]$f, $v, [int]$style = 0) {
  return ('<c r="{0}" s="{1}"><f>{2}</f><v>{3}</v></c>' -f $ref, $style, (X $f), ([double]$v).ToString($inv))
}
$NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
$HDR = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'

function ChartXml([string]$sheet, [string]$title, [string]$type, [int]$r1, [int]$r2, $cats, $vals) {
  $q = "'" + $sheet + "'"
  $catPts = ''; $valPts = ''
  for ($i = 0; $i -lt $cats.Count; $i++) {
    $catPts += ('<c:pt idx="{0}"><c:v>{1}</c:v></c:pt>' -f $i, (X $cats[$i]))
    $valPts += ('<c:pt idx="{0}"><c:v>{1}</c:v></c:pt>' -f $i, ([double]$vals[$i]).ToString($inv))
  }
  $cnt = $cats.Count
  $ser = ('<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>{0}!$B$3</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>응답 수</c:v></c:pt></c:strCache></c:strRef></c:tx>' -f $q)
  $dl = '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>'
  $catXml = ('<c:cat><c:strRef><c:f>{0}!$A${1}:$A${2}</c:f><c:strCache><c:ptCount val="{3}"/>{4}</c:strCache></c:strRef></c:cat>' -f $q, $r1, $r2, $cnt, $catPts)
  $valXml = ('<c:val><c:numRef><c:f>{0}!$B${1}:$B${2}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="{3}"/>{4}</c:numCache></c:numRef></c:val></c:ser>' -f $q, $r1, $r2, $cnt, $valPts)
  if ($type -eq 'pie') {
    $plot = '<c:pieChart><c:varyColors val="1"/>' + $ser + $dl + $catXml + $valXml + '<c:firstSliceAng val="0"/></c:pieChart>'
    $legend = '<c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend>'
  } else {
    $dir = 'col'; $catPos = 'b'; $valPos = 'l'; $orient = 'minMax'
    if ($type -eq 'bar') { $dir = 'bar'; $catPos = 'l'; $valPos = 'b'; $orient = 'maxMin' }
    $plot = ('<c:barChart><c:barDir val="{0}"/><c:grouping val="clustered"/><c:varyColors val="0"/>' -f $dir) + $ser + $dl + $catXml + $valXml +
      '<c:gapWidth val="80"/><c:axId val="111"/><c:axId val="222"/></c:barChart>' +
      ('<c:catAx><c:axId val="111"/><c:scaling><c:orientation val="{0}"/></c:scaling><c:delete val="0"/><c:axPos val="{1}"/><c:numFmt formatCode="General" sourceLinked="0"/><c:tickLblPos val="nextTo"/><c:crossAx val="222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/></c:catAx>' -f $orient, $catPos) +
      ('<c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="{0}"/><c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="0"/><c:tickLblPos val="nextTo"/><c:crossAx val="111"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>' -f $valPos)
    $legend = ''
  }
  return ($HDR + '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:roundedCorners val="0"/><c:chart>' +
    ('<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:rPr lang="ko-KR" sz="1400" b="1"/><a:t>{0}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>' -f (X $title)) +
    '<c:plotArea><c:layout/>' + $plot + '</c:plotArea>' + $legend + '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>')
}
function DrawingXml() {
  return ($HDR + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
    '<xdr:twoCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>13</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>22</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
    '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>')
}
function Rels([string[]]$items) {
  return ($HDR + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + ($items -join '') + '</Relationships>')
}

# ── 4. 시트 만들기 ──────────────────────────────────
$files = [ordered]@{}
$sheetNames = @('응답')
$chartCount = 0

# 응답 시트
$rowsXml = ''
for ($r = 0; $r -lt $grid.Count; $r++) {
  $cells = ''
  foreach ($col in $COLS) {
    $v = $grid[$r][$col]
    if (-not $v) { continue }
    $ref = '{0}{1}' -f $col, ($r + 1)
    if ($r -eq 0) { $cells += (StrC $ref $v 2) }
    elseif ($col -eq 'A') { $cells += (NumC $ref $v 0) }
    else { $cells += (StrC $ref $v 0) }
  }
  $rowsXml += ('<row r="{0}">{1}</row>' -f ($r + 1), $cells)
}
$files['xl/worksheets/sheet1.xml'] = $HDR + '<worksheet ' + $NS + '><cols><col min="1" max="1" width="18" customWidth="1"/><col min="2" max="11" width="30" customWidth="1"/></cols><sheetData>' + $rowsXml + '</sheetData></worksheet>'

# 문항 시트
$idx = 1
foreach ($q in $QS) {
  $idx++
  $chartCount++
  $n = $q.opts.Count
  $r1 = 4; $r2 = 3 + $n; $tot = $n + 5
  $rows = ''
  $rows += '<row r="1">' + (StrC 'A1' ($q.title + ' 집계') 2) + '</row>'
  $rows += '<row r="3">' + (StrC 'A3' '선택지' 2) + (StrC 'B3' '응답 수' 2) + (StrC 'C3' '응답자 비율' 2) + '</row>'
  $cats = @(); $vals = @()
  for ($i = 0; $i -lt $n; $i++) {
    $r = 4 + $i
    $opt = $q.opts[$i]
    $cnt = 0
    foreach ($g in $grid[1..$N]) {
      $cell = $g[$q.col]
      if (-not $cell) { continue }
      if ($q.kind -eq 'multi') { if ($cell.Contains($opt)) { $cnt++ } } else { if ($cell -eq $opt) { $cnt++ } }
    }
    $cats += $opt; $vals += $cnt
    if ($q.kind -eq 'multi') { $f = ('COUNTIF(''응답''!${0}$2:${0}${1},"*"&A{2}&"*")' -f $q.col, $LAST, $r) }
    else { $f = ('COUNTIF(''응답''!${0}$2:${0}${1},A{2})' -f $q.col, $LAST, $r) }
    $rows += ('<row r="{0}">' -f $r) + (StrC ('A{0}' -f $r) $opt 0) + (FmlC ('B{0}' -f $r) $f $cnt 0) + (FmlC ('C{0}' -f $r) ('B{0}/$B${1}' -f $r, $tot) ($cnt / $N) 1) + '</row>'
  }
  $rows += ('<row r="{0}">' -f $tot) + (StrC ('A{0}' -f $tot) '응답자 수' 2) + (FmlC ('B{0}' -f $tot) ('COUNTA(''응답''!$A$2:$A${0})' -f $LAST) $N 0) + '</row>'
  $files[('xl/worksheets/sheet{0}.xml' -f $idx)] = $HDR + '<worksheet ' + $NS + '><cols><col min="1" max="1" width="52" customWidth="1"/><col min="2" max="3" width="13" customWidth="1"/></cols><sheetData>' + $rows + '</sheetData><drawing r:id="rId1"/></worksheet>'
  $files[('xl/worksheets/_rels/sheet{0}.xml.rels' -f $idx)] = Rels @(('<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing{0}.xml"/>' -f $chartCount))
  $files[('xl/drawings/drawing{0}.xml' -f $chartCount)] = DrawingXml
  $files[('xl/drawings/_rels/drawing{0}.xml.rels' -f $chartCount)] = Rels @(('<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart{0}.xml"/>' -f $chartCount))
  $files[('xl/charts/chart{0}.xml' -f $chartCount)] = ChartXml $q.sheet $q.title $q.chart $r1 $r2 $cats $vals
  $sheetNames += $q.sheet
}

# Q10 주관식 묶음 시트
$idx++
$chartCount++
$sheetName10 = 'Q10 주관식 묶음'
$n = $THEMES.Count
$r1 = 4; $r2 = 3 + $n; $tot = $n + 4
$rows = '<row r="1">' + (StrC 'A1' '주관식 답변 묶음 (키워드 포함 기준)' 2) + '</row>'
$rows += '<row r="3">' + (StrC 'A3' '주제' 2) + (StrC 'B3' '응답 수' 2) + '</row>'
$cats = @(); $vals = @(); $sum = 0
for ($i = 0; $i -lt $n; $i++) {
  $t = $THEMES[$i]; $r = 4 + $i
  $cnt = 0
  foreach ($g in $grid[1..$N]) {
    $cell = $g['K']
    if (-not $cell) { continue }
    foreach ($k in $t.kw) { if ($cell.Contains($k)) { $cnt++; break } }
  }
  $parts = @($t.kw | ForEach-Object { ('ISNUMBER(SEARCH("{0}",''응답''!$K$2:$K${1}))' -f $_, $LAST) })
  $f = 'SUMPRODUCT(--((0+' + ($parts -join '+') + ')>0))'
  $cats += $t.name; $vals += $cnt; $sum += $cnt
  $rows += ('<row r="{0}">' -f $r) + (StrC ('A{0}' -f $r) $t.name 0) + (FmlC ('B{0}' -f $r) $f $cnt 0) + '</row>'
}
$rows += ('<row r="{0}">' -f $tot) + (StrC ('A{0}' -f $tot) '합계 (주관식 응답 수)' 2) + (FmlC ('B{0}' -f $tot) ('SUM(B4:B{0})' -f $r2) $sum 0) + '</row>'
$files[('xl/worksheets/sheet{0}.xml' -f $idx)] = $HDR + '<worksheet ' + $NS + '><cols><col min="1" max="1" width="34" customWidth="1"/><col min="2" max="2" width="13" customWidth="1"/></cols><sheetData>' + $rows + '</sheetData><drawing r:id="rId1"/></worksheet>'
$files[('xl/worksheets/_rels/sheet{0}.xml.rels' -f $idx)] = Rels @(('<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing{0}.xml"/>' -f $chartCount))
$files[('xl/drawings/drawing{0}.xml' -f $chartCount)] = DrawingXml
$files[('xl/drawings/_rels/drawing{0}.xml.rels' -f $chartCount)] = Rels @(('<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart{0}.xml"/>' -f $chartCount))
$files[('xl/charts/chart{0}.xml' -f $chartCount)] = ChartXml $sheetName10 '주관식 주제별 응답 수' 'bar' $r1 $r2 $cats $vals
$sheetNames += $sheetName10

# ── 5. 통합 문서 공통 파일 ──────────────────────────
$sheetsXml = ''; $wbRels = @()
for ($i = 0; $i -lt $sheetNames.Count; $i++) {
  $sheetsXml += ('<sheet name="{0}" sheetId="{1}" r:id="rId{1}"/>' -f (X $sheetNames[$i]), ($i + 1))
  $wbRels += ('<Relationship Id="rId{0}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{0}.xml"/>' -f ($i + 1))
}
$wbRels += ('<Relationship Id="rId{0}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' -f ($sheetNames.Count + 1))
$files['xl/workbook.xml'] = $HDR + '<workbook ' + $NS + '><sheets>' + $sheetsXml + '</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>'
$files['xl/_rels/workbook.xml.rels'] = Rels $wbRels
$files['_rels/.rels'] = Rels @('<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>')
$files['xl/styles.xml'] = $HDR + '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Malgun Gothic"/></font><font><b/><sz val="11"/><name val="Malgun Gothic"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="9" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'

$ct = $HDR + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
for ($i = 1; $i -le $sheetNames.Count; $i++) { $ct += ('<Override PartName="/xl/worksheets/sheet{0}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' -f $i) }
for ($i = 1; $i -le $chartCount; $i++) {
  $ct += ('<Override PartName="/xl/drawings/drawing{0}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' -f $i)
  $ct += ('<Override PartName="/xl/charts/chart{0}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>' -f $i)
}
$ct += '</Types>'
$files['[Content_Types].xml'] = $ct

# ── 6. 검사하고 zip 으로 쓰기 ───────────────────────
foreach ($k in $files.Keys) { try { [void][xml]$files[$k] } catch { throw ("XML 오류: {0}: {1}" -f $k, $_.Exception.Message) } }
if (Test-Path -LiteralPath $dst) { Remove-Item -LiteralPath $dst -Force }
$utf8 = New-Object Text.UTF8Encoding($false)
$fs = [IO.File]::Open($dst, [IO.FileMode]::CreateNew)
$zip = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Create)
$order = @('[Content_Types].xml') + @($files.Keys | Where-Object { $_ -ne '[Content_Types].xml' })
foreach ($k in $order) {
  $entry = $zip.CreateEntry($k)
  $s = $entry.Open()
  $bytes = $utf8.GetBytes([string]$files[$k])
  $s.Write($bytes, 0, $bytes.Length)
  $s.Dispose()
}
$zip.Dispose(); $fs.Dispose()
Write-Output ("REPORT XLSX: {0} (시트 {1}개, 차트 {2}개)" -f $dst, $sheetNames.Count, $chartCount)
