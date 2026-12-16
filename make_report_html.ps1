$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$xlsx = Join-Path $root 'docs\설문결과.xlsx'
$out = Join-Path $root 'report.html'

# ── 1. 엑셀(xlsx)에서 응답 읽기 ─────────────────────
Add-Type -AssemblyName System.IO.Compression.FileSystem
$z = [System.IO.Compression.ZipFile]::OpenRead($xlsx)
function ReadEntry($name) {
  $e = $z.GetEntry($name); $r = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8)
  $t = $r.ReadToEnd(); $r.Close(); return $t
}
[xml]$ss = ReadEntry 'xl/sharedStrings.xml'
[xml]$sh = ReadEntry 'xl/worksheets/sheet1.xml'
$z.Dispose()

$strs = @()
foreach ($si in $ss.sst.si) { $strs += ($si.t + (($si.r | ForEach-Object { $_.t }) -join '')) }

$grid = @()
foreach ($r in $sh.worksheet.sheetData.row) {
  $vals = @{}
  foreach ($c in $r.c) {
    $col = ($c.r -replace '\d', '')
    $v = $c.v
    if ($c.t -eq 's') { $v = $strs[[int]$v] } elseif ($c.t -eq 'inlineStr') { $v = $c.is.t }
    $vals[$col] = [string]$v
  }
  $grid += , $vals
}
$head = $grid[0]
$rows = @()
for ($i = 1; $i -lt $grid.Count; $i++) {
  $o = @{}
  foreach ($k in $head.Keys) { $o[$head[$k]] = $grid[$i][$k] }
  $rows += , $o
}
$total = $rows.Count

# ── 2. 문항 정의 (설문지 순서, 선택지) ──────────────
$QS = @(
  @{ key = '연령대는 어떻게 되십니까?'; title = '연령대'; type = 'vbar'; kind = 'single'; order = @('10대','20대','30대','40대','50대','60대 이상');
     analysis = '10대(36%)와 20대(22%)가 58%로 절반을 넘습니다. 젊은 여행자의 사용 패턴을 먼저 고려해 기능을 설계하는 것이 좋습니다.' },
  @{ key = '이번 제주 여행은 얼마나 머무셨나요?'; title = '제주 체류 기간'; type = 'donut'; kind = 'single'; order = @('당일치기','1박 2일','2박 3일','3박 4일 이상');
     analysis = '당일치기가 42%로 가장 많고, 1박 이상은 58%입니다. 숙박 여행자는 이동 거리가 길어 교통과 일정 정보의 수요가 큽니다.' },
  @{ key = '제주 여행 중 전반적으로 얼마나 불편하셨나요?'; title = '전반적 불편도'; type = 'hbar'; kind = 'single'; order = @('매우 불편했다','약간 불편했다','보통이다','별로 불편하지 않았다','전혀 불편하지 않았다');
     analysis = '매우·약간 불편했다는 응답이 54%로 절반을 넘습니다. 불편 경험이 많아 앱의 필요성을 뒷받침합니다.' },
  @{ key = '이동할 때 가장 불편했던 점은 무엇입니까? (복수 선택 가능)'; title = '이동 중 불편한 점 (복수 선택)'; type = 'hbar'; kind = 'multi';
     analysis = '택시 호출(44%), 복잡한 도로·내비 안내(38%), 렌터카 주차(34%) 순입니다. 실시간 택시·버스 정보와 길 안내 기능이 핵심입니다.' },
  @{ key = '관광지에서 불편했던 점은 무엇입니까? (복수 선택 가능)'; title = '관광지 불편 (복수 선택)'; type = 'hbar'; kind = 'multi';
     analysis = '입장권 예약 절차(44%)와 주차 문제(44%)가 가장 많았고, 운영시간 정보 불일치(38%)가 뒤를 이었습니다.' },
  @{ key = '식당·카페를 이용할 때 불편했던 점은 무엇입니까? (복수 선택 가능)'; title = '식당·카페 불편 (복수 선택)'; type = 'hbar'; kind = 'multi';
     analysis = '영업시간 불일치(56%), 카드·간편결제 불가(52%), 웨이팅 정보 부족(44%) 순입니다. 영업 상태와 결제 가능 여부를 함께 보여 주는 것이 중요합니다.' },
  @{ key = '여행 정보를 찾을 때 가장 어려웠던 점은 무엇입니까? (복수 선택 가능)'; title = '여행 정보 검색의 어려움 (복수 선택)'; type = 'hbar'; kind = 'multi';
     analysis = '오래된 정보(50%)와 날씨 악화 정보의 실시간성 부족(48%)이 가장 큽니다. 최신 정보와 날씨 알림을 한 화면에서 제공하면 효과가 큽니다.' },
  @{ key = '제주 여행 앱에 있으면 좋겠다고 생각하는 기능은 무엇입니까? (복수 선택 가능)'; title = '원하는 앱 기능 (복수 선택)'; type = 'hbar'; kind = 'multi';
     analysis = '오프라인 지도(42%)가 가장 많고, 실시간 교통(30%)과 날씨 알림(28%)이 뒤를 잇습니다. 통신이 약한 산간 도로를 고려해 오프라인 지도를 우선 배치하세요.' },
  @{ key = '이런 기능을 담은 여행 앱이 있다면 사용해 보시겠습니까?'; title = '앱 사용 의향'; type = 'donut'; kind = 'single'; order = @('적극적으로 사용하고 싶다','필요하면 사용하겠다','잘 모르겠다','사용하지 않겠다');
     analysis = '적극 사용(54%)과 필요하면 사용(28%)을 합치면 82%가 긍정적입니다. 부정 응답은 8%에 그쳐 수요가 충분해 보입니다.' }
)

$questions = @()
foreach ($q in $QS) {
  $counts = @{}
  foreach ($r in $rows) {
    $v = $r[$q.key]
    if (-not $v) { continue }
    $parts = if ($q.kind -eq 'multi') { $v -split ', ' } else { @($v) }
    foreach ($p in $parts) { $counts[$p] = 1 + [int]$counts[$p] }
  }
  $opts = if ($q.order) { $q.order } else { @($counts.Keys) }
  $items = @()
  foreach ($o in $opts) { $items += [ordered]@{ label = $o; count = [int]$counts[$o] } }
  if ($q.kind -eq 'multi') { $items = @($items | Sort-Object { -$_.count }) }
  $questions += [ordered]@{ title = $q.title; type = $q.type; items = $items; analysis = $q.analysis }
}

# ── 3. 주관식: 비슷한 내용끼리 묶기 ─────────────────
$FREE = '제주 여행 중 겪은 불편 가운데 가장 기억에 남는 경험을 하나 적어 주시고, 그 불편을 줄이기 위해 앱이 어떤 도움을 주면 좋을지 자유롭게 적어 주세요.'
function Theme($t) {
  if ($t -match '입장권|예약') { return '예약·결제 절차' }
  if ($t -match '영업시간') { return '정확한 영업·운영 정보' }
  if ($t -match '주차') { return '주차·혼잡' }
  if ($t -match '외국어') { return '외국어 안내' }
  if ($t -match '오프라인') { return '오프라인 지도·길 안내' }
  if ($t -match '버스|택시|환승|웨이팅') { return '실시간 교통·대기 정보' }
  if ($t -match '일정|동선|한곳') { return '일정·정보 통합' }
  return '기타'
}
$texts = @($rows | ForEach-Object { $_[$FREE] } | Where-Object { $_ })
$themeGroups = $texts | Group-Object { Theme $_ } | Sort-Object Count -Descending
$themes = @()
foreach ($g in $themeGroups) {
  $quotes = @($g.Group | Group-Object | Sort-Object Count -Descending | ForEach-Object { [ordered]@{ text = $_.Name; count = $_.Count } })
  $themes += [ordered]@{ name = $g.Name; count = $g.Count; quotes = $quotes }
}
$freeAnalysis = '교통·대기 실시간 정보 요청이 34건 중 16건(47%)으로 가장 많습니다. 버스 시간표, 택시 호출, 식당 웨이팅을 한 화면에서 보여 주는 기능이 우선순위입니다.'

$insights = @(
  @{ title = '이동 불편은 택시 호출과 길 안내에 몰려 있습니다';
     evidence = '택시 호출 어려움 44%(22명), 도로·내비 안내 부정확 38%(19명). "이동 불편 없음"은 5명(10%)뿐입니다.';
     action = '택시·버스 실시간 도착 정보와 내비 안내를 한 화면의 "이동" 탭에 묶어 제공하세요.' },
  @{ title = '식당은 영업시간과 결제 정보를 믿을 수 없다고 느낍니다';
     evidence = '검색한 영업시간과 실제가 다름 56%(28명), 카드·간편결제 불가 52%(26명), 웨이팅 정보 부족 44%(22명).';
     action = '식당 상세에 "영업 중 확인 시각", "결제 가능 수단", "웨이팅 현황"을 함께 표시하세요.' },
  @{ title = '정보가 오래되었고, 날씨 변화를 실시간으로 알기 어렵습니다';
     evidence = '오래된 정보 50%(25명), 날씨 악화 정보의 실시간성 부족 48%(24명). 그런데 날씨 알림을 원하는 기능으로 고른 사람은 28%(14명)입니다.';
     action = '모든 정보에 갱신 시각을 붙이고, 날씨 특보는 기본 알림으로 켜 두세요. 기능 목록에서 고르게 하지 마세요.' },
  @{ title = '통신이 약한 곳을 위한 오프라인 지도가 가장 많이 원하는 기능입니다';
     evidence = '원하는 기능 1위가 오프라인 지도 42%(21명)이고, 주관식에서도 산간 도로에서 길을 잃었다는 의견이 1건 있었습니다.';
     action = '제주 주요 도로와 관광지 지도를 앱에 미리 내려받는 방식으로 1차 버전에 넣으세요.' },
  @{ title = '관광지는 예약 절차와 주차 정보가 가장 큰 불편입니다';
     evidence = '입장권 예약 절차 44%(22명), 주차 공간·요금 44%(22명), 운영시간 정보 불일치 38%(19명). 관광지 불편 중 상위 3개가 모두 이 세 가지입니다.';
     action = '관광지 상세에 예약 필요 여부, 주차 가능 여부와 요금, 운영시간 확인 시각을 나란히 보여 주세요.' }
)

# ── 4. 응답자 그룹 나누기 ───────────────────────────
# 설문에 동행·이동 수단 문항이 없어서, 이동 불편 응답으로 이동 수단을 추정합니다.
$KAGE = '연령대는 어떻게 되십니까?'
$KSTAY = '이번 제주 여행은 얼마나 머무셨나요?'
$KMOVE = '이동할 때 가장 불편했던 점은 무엇입니까? (복수 선택 가능)'
$KPAIN = @('이동할 때 가장 불편했던 점은 무엇입니까? (복수 선택 가능)', '관광지에서 불편했던 점은 무엇입니까? (복수 선택 가능)', '식당·카페를 이용할 때 불편했던 점은 무엇입니까? (복수 선택 가능)', '여행 정보를 찾을 때 가장 어려웠던 점은 무엇입니까? (복수 선택 가능)')
$KFEAT = '제주 여행 앱에 있으면 좋겠다고 생각하는 기능은 무엇입니까? (복수 선택 가능)'

function GroupOf($r) {
  if ($r[$KSTAY] -match '2박|3박') { return 'G1' }
  if ($r[$KMOVE] -match '렌터카|도로가') { return 'G2' }
  if ($r[$KMOVE] -match '택시|버스|배차|대중교통') { return 'G3' }
  return 'G4'
}
$GDEF = @(
  @{ id = 'G1'; name = '장기 체류형'; desc = '2박 이상 머무는 여행자'; move = '확인 불가 (이동 질문 기준 판단 어려움)' },
  @{ id = 'G2'; name = '렌터카 운전형'; desc = '당일·1박, 렌터카 주차나 도로·내비에 불편을 느낌'; move = '렌터카·자가 운전 (추정)' },
  @{ id = 'G3'; name = '대중교통·택시형'; desc = '당일·1박, 택시 호출이나 버스·배차에 불편을 느낌'; move = '택시·대중교통 (추정)' },
  @{ id = 'G4'; name = '단기 편안형'; desc = '당일·1박, 이동 불편을 거의 느끼지 않음'; move = '확인 불가 (이동 불편 없음)' }
)
$groups = @()
foreach ($g in $GDEF) {
  $mem = @($rows | Where-Object { (GroupOf $_) -eq $g.id })
  $n = $mem.Count
  if ($n -eq 0) { continue }
  $ageTop = $mem | Group-Object { $_[$KAGE] } | Sort-Object Count -Descending | Select-Object -First 1
  $stayTop = $mem | Group-Object { $_[$KSTAY] } | Sort-Object Count -Descending | Select-Object -First 1
  $pain = @{}
  foreach ($r in $mem) { foreach ($k in $KPAIN) { foreach ($p in (@($r[$k] -split ', ') | Where-Object { $_ -and $_ -notmatch '없었음' })) { $pain[$p] = 1 + [int]$pain[$p] } } }
  $painTop = $pain.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 1
  $feat = @{}
  foreach ($r in $mem) { foreach ($p in (@($r[$KFEAT] -split ', ') | Where-Object { $_ })) { $feat[$p] = 1 + [int]$feat[$p] } }
  $featTop = $feat.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 1
  $groups += [ordered]@{
    name = $g.name; desc = $g.desc; move = $g.move
    count = $n; share = [math]::Round($n * 100 / $total)
    age = ('{0} ({1}명, {2}%)' -f $ageTop.Name, $ageTop.Count, [math]::Round($ageTop.Count * 100 / $n))
    stay = ('{0} ({1}명)' -f $stayTop.Name, $stayTop.Count)
    pain = ('{0} ({1}명, 그룹의 {2}%)' -f $painTop.Key, $painTop.Value, [math]::Round($painTop.Value * 100 / $n))
    feat = ('{0} ({1}명, 그룹의 {2}%)' -f $featTop.Key, $featTop.Value, [math]::Round($featTop.Value * 100 / $n))
  }
}

$report = [ordered]@{
  total = $total
  groups = $groups
  freeCount = $texts.Count
  note = '이 페이지는 docs/설문결과.xlsx의 응답으로 만들었습니다. 응답이 가상 응답이라면 실제 여행자 의견으로 해석하지 마세요.'
  questions = $questions
  themes = $themes
  freeAnalysis = $freeAnalysis
  insights = $insights
}
$json = $report | ConvertTo-Json -Depth 8 -Compress

$template = @'
<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>제주 여행자 불편 설문 리포트</title>
<style>
  /* Airbnb DESIGN.md 적용: 흰 바탕, 먹색 글자(#222), 포인트는 Rausch(#ff385c) 하나 */
  :root { --basalt:#222222; --ocean:#222222; --sand:#f7f7f7; --tang:#ff385c; --green:#6a6a6a; --muted:#6a6a6a; --hairline:#dddddd; --hairline-soft:#ebebeb; }
  * { box-sizing: border-box; }
  body { margin:0; font-family: "Airbnb Cereal VF", Circular, -apple-system, system-ui, Roboto, "Helvetica Neue", "Malgun Gothic", "Apple SD Gothic Neo", sans-serif; background: #fff; color: var(--basalt); }
  header { background: #fff; color: var(--basalt); padding: 28px 20px 20px; border-bottom: 1px solid var(--hairline); }
  header h1 { margin:0 0 6px; font-size: 28px; font-weight: 700; }
  header p { margin:0; color: var(--muted); font-size: 14px; }
  .wrap { max-width: 900px; margin: 0 auto; padding: 16px; }
  .note { background: var(--sand); border-radius:14px; padding:14px 16px; font-size:14px; color:var(--muted); margin: 16px 0; line-height: 1.5; }
  .card { background:#fff; border-radius:14px; padding:24px; margin: 16px 0; box-shadow: rgba(0,0,0,0.02) 0 0 0 1px, rgba(0,0,0,0.04) 0 2px 6px 0, rgba(0,0,0,0.1) 0 4px 8px 0; }
  .card h2 { margin:0 0 4px; font-size:21px; font-weight: 700; }
  .card .sub { color: var(--muted); font-size:14px; margin: 0 0 16px; }
  .analysis { margin-top:16px; background: var(--sand); border-radius:8px; padding:12px 16px; font-size:14px; line-height:1.6; }
  .analysis b { color: var(--basalt); }
  .hbar { display:grid; grid-template-columns: 1fr; gap: 8px; }
  .hrow { display:grid; grid-template-columns: 170px 1fr 60px; gap: 10px; align-items:center; font-size:14px; }
  .hrow .lbl { text-align:right; }
  .track { background: var(--hairline-soft); border-radius:6px; height:16px; overflow:hidden; }
  .fill { background: var(--ocean); height:100%; border-radius:6px; }
  .hrow .val { font-weight:700; }
  .vbars { display:flex; align-items:flex-end; gap:10px; height:200px; padding-top:20px; }
  .vcol { flex:1; display:flex; flex-direction:column; align-items:center; justify-content:flex-end; height:100%; }
  .vcol .bar { width:100%; background: var(--ocean); border-radius:6px 6px 0 0; min-height:2px; position:relative; }
  .vcol .bar span { position:absolute; top:-20px; left:0; right:0; text-align:center; font-size:13px; font-weight:700; }
  .vcol .lbl { font-size:13px; margin-top:6px; text-align:center; }
  .donut-wrap { display:flex; gap:20px; align-items:center; flex-wrap:wrap; }
  .legend div { font-size:14px; margin: 6px 0; display:flex; align-items:center; gap:8px; }
  .legend i { width:12px; height:12px; border-radius:50%; display:inline-block; }
  .theme { border-top: 1px solid var(--hairline-soft); padding: 12px 0; }
  .theme:first-of-type { border-top:none; }
  .theme h3 { margin:0 0 6px; font-size:16px; font-weight: 600; display:flex; justify-content:space-between; }
  .theme h3 span { color: var(--tang); }
  .theme ul { margin:0; padding-left: 18px; font-size:14px; line-height:1.7; }
  .theme li b { color: var(--basalt); }
  .insight { border-top: 1px solid var(--hairline-soft); padding: 16px 0; }
  .insight:first-of-type { border-top: none; }
  .insight h3 { margin: 0 0 6px; font-size: 16px; font-weight: 600; }
  .insight .num { display:inline-block; background: var(--tang); color:#fff; border-radius: 50%; width: 24px; height: 24px; line-height: 24px; text-align:center; font-size: 13px; font-weight: 700; margin-right: 8px; }
  .insight .ev { font-size: 14px; color: var(--muted); margin: 4px 0; line-height: 1.6; }
  .insight .act { font-size: 14px; color: var(--basalt); background: var(--sand); border-radius: 8px; padding: 10px 14px; margin-top: 8px; }
  .insight .act b { color: var(--basalt); }
  .gridcards { display:grid; grid-template-columns: 1fr 1fr; gap: 16px; }
  .gcard { border:1px solid var(--hairline); border-radius:14px; padding:16px; }
  .gtop { display:flex; gap:10px; align-items:flex-start; }
  .gtop h3 { margin:0; font-size:16px; font-weight: 600; }
  .gdesc { font-size:13px; color: var(--muted); margin-top:2px; }
  .gshare { margin-left:auto; text-align:right; font-size:22px; font-weight:700; color: var(--basalt); }
  .gshare small { display:block; font-size:13px; color: var(--muted); font-weight:400; }
  .gcard dl { display:grid; grid-template-columns: 90px 1fr; gap:6px 10px; margin:12px 0 0; font-size:14px; }
  .gcard dt { color: var(--muted); }
  .gcard dd { margin:0; }
  @media (max-width:560px) { .gridcards { grid-template-columns: 1fr; } }
  .pdf-btn { display: inline-block; text-decoration: none; margin: 16px 8px 0 0; background: var(--tang); color: #fff; border: none; border-radius: 8px; padding: 13px 24px; font-size: 16px; font-weight: 500; cursor: pointer; font-family: inherit; }
  .pdf-btn + .pdf-btn { background: #fff; color: var(--basalt); box-shadow: inset 0 0 0 1px var(--basalt); }
  .pdf-btn:hover { filter: brightness(0.97); }
  @page { size: A4; margin: 12mm; }
  @media print {
    body { background: #fff; }
    header { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
    .no-print { display: none !important; }
    .wrap { max-width: none; padding: 0; }
    .card, .insight, .gcard, .theme, .note { break-inside: avoid; page-break-inside: avoid; box-shadow: none; }
    .card h2, .card .sub { break-after: avoid; page-break-after: avoid; }
    .vbars, .hbar, .donut-wrap { break-inside: avoid; page-break-inside: avoid; }
  }
  @media (max-width:560px) { .hrow { grid-template-columns: 110px 1fr 46px; font-size:13px; } }
</style>
</head>
<body>
<header>
  <h1>제주 여행자 불편 설문 리포트</h1>
  <p id="meta"></p>
  <button class="pdf-btn no-print" onclick="window.print()">PDF로 저장</button>
  <a class="pdf-btn no-print" href="report.docx" download>Word로 받기</a>
  <a class="pdf-btn no-print" href="report.xlsx" download>Excel로 받기</a>
</header>
<div class="wrap">
  <div class="note" id="note"></div>
  <div id="charts"></div>
  <div class="card">
    <h2>응답자 그룹 4개</h2>
    <p class="sub">체류 기간과 이동 불편 응답으로 나눈 그룹입니다. 동행 정보는 설문에 없어 포함하지 않았고, 이동 수단은 이동 불편 응답으로 추정했습니다.</p>
    <div id="groups" class="gridcards"></div>
  </div>
  <div class="card">
    <h2>인사이트 5가지</h2>
    <p class="sub">각 인사이트의 근거 숫자와, 앱에 반영하는 방법입니다.</p>
    <div id="insights"></div>
  </div>
  <div class="card">
    <h2>주관식 답변 묶음</h2>
    <p class="sub" id="freeSub"></p>
    <div id="themes"></div>
    <div class="analysis" id="freeAnalysis"></div>
  </div>
</div>
<script>
const DATA = __DATA__;
const COLORS = ['#222222','#ff385c','#6a6a6a','#929292','#c1c1c1'];

document.getElementById('meta').textContent = '응답 ' + DATA.total + '건 · 주관식 응답 ' + DATA.freeCount + '건';
document.getElementById('note').textContent = DATA.note;
document.getElementById('freeSub').textContent = '비슷한 내용끼리 묶고, 많이 나온 순서로 보여 줍니다.';
document.getElementById('freeAnalysis').innerHTML = '<b>분석</b> ' + DATA.freeAnalysis;

function pct(n, base) { return base ? Math.round(n * 100 / base) : 0; }

function hbar(items, base) {
  const max = Math.max(1, ...items.map(i => i.count));
  return '<div class="hbar">' + items.map(i =>
    '<div class="hrow"><div class="lbl">' + esc(i.label) + '</div>' +
    '<div class="track"><div class="fill" style="width:' + (i.count * 100 / max) + '%"></div></div>' +
    '<div class="val">' + pct(i.count, base) + '%</div></div>').join('') + '</div>';
}
function vbar(items, base) {
  const max = Math.max(1, ...items.map(i => i.count));
  return '<div class="vbars">' + items.map(i =>
    '<div class="vcol"><div class="bar" style="height:' + (i.count * 100 / max) + '%"><span>' + pct(i.count, base) + '%</span></div>' +
    '<div class="lbl">' + esc(i.label) + '</div></div>').join('') + '</div>';
}
function donut(items, base) {
  const R = 60, C = 2 * Math.PI * R; let off = 0;
  let segs = '';
  items.forEach((it, idx) => {
    const frac = base ? it.count / base : 0;
    const len = frac * C;
    segs += '<circle r="' + R + '" cx="80" cy="80" fill="none" stroke="' + COLORS[idx % COLORS.length] + '" stroke-width="34" stroke-dasharray="' + len + ' ' + (C - len) + '" stroke-dashoffset="' + (-off) + '" transform="rotate(-90 80 80)"></circle>';
    off += len;
  });
  const legend = items.map((it, idx) =>
    '<div><i style="background:' + COLORS[idx % COLORS.length] + '"></i>' + esc(it.label) + ' · ' + it.count + '명 (' + pct(it.count, base) + '%)</div>').join('');
  return '<div class="donut-wrap"><svg width="160" height="160" viewBox="0 0 160 160">' + segs + '</svg><div class="legend">' + legend + '</div></div>';
}
function esc(s) { return String(s).replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c])); }

const charts = document.getElementById('charts');
DATA.questions.forEach((q, i) => {
  const base = DATA.total;
  let body = q.type === 'vbar' ? vbar(q.items, base) : q.type === 'donut' ? donut(q.items, base) : hbar(q.items, base);
  const sub = q.type === 'hbar' && q.items.length && q.title.indexOf('복수') >= 0 ? '응답자 중 해당 응답 비율 (여러 개 선택 가능)' : '응답자 ' + base + '명 기준';
  charts.insertAdjacentHTML('beforeend',
    '<div class="card"><h2>' + (i + 1) + '. ' + esc(q.title) + '</h2><p class="sub">' + sub + '</p>' + body +
    '<div class="analysis"><b>분석</b> ' + esc(q.analysis) + '</div></div>');
});

const gr = document.getElementById('groups');
DATA.groups.forEach((g, i) => {
  gr.insertAdjacentHTML('beforeend',
    '<div class="gcard"><div class="gtop"><span class="num">' + String.fromCharCode(65 + i) + '</span><div><h3>' + esc(g.name) + '</h3>' +
    '<div class="gdesc">' + esc(g.desc) + '</div></div><div class="gshare">' + g.share + '%<small>' + g.count + '명</small></div></div>' +
    '<dl>' +
    '<dt>연령</dt><dd>' + esc(g.age) + '</dd>' +
    '<dt>체류</dt><dd>' + esc(g.stay) + '</dd>' +
    '<dt>동행</dt><dd>설문 문항 없음 (확인 불가)</dd>' +
    '<dt>이동 수단</dt><dd>' + esc(g.move) + '</dd>' +
    '<dt>가장 큰 불편</dt><dd>' + esc(g.pain) + '</dd>' +
    '<dt>가장 원하는 기능</dt><dd>' + esc(g.feat) + '</dd>' +
    '</dl></div>');
});

const ins = document.getElementById('insights');
DATA.insights.forEach((x, i) => {
  ins.insertAdjacentHTML('beforeend',
    '<div class="insight"><h3><span class="num">' + (i + 1) + '</span>' + esc(x.title) + '</h3>' +
    '<div class="ev"><b>근거</b> ' + esc(x.evidence) + '</div>' +
    '<div class="act"><b>앱 반영</b> ' + esc(x.action) + '</div></div>');
});

const th = document.getElementById('themes');
DATA.themes.forEach(t => {
  th.insertAdjacentHTML('beforeend',
    '<div class="theme"><h3><span>' + esc(t.name) + '</span><span>' + t.count + '건 (' + pct(t.count, DATA.freeCount) + '%)</span></h3><ul>' +
    t.quotes.map(q => '<li>' + esc(q.text) + ' <b>(' + q.count + '건)</b></li>').join('') + '</ul></div>');
});
</script>
</body>
</html>
'@

$html = $template.Replace('__DATA__', $json)
[IO.File]::WriteAllText($out, $html, (New-Object Text.UTF8Encoding($false)))
Write-Output "REPORT: $out"
