$ErrorActionPreference = 'Stop'
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
$csvPath = Join-Path $dir '게임설문_가상응답_50.csv'
$outPath = Join-Path $dir '게임설문_결과보고서.pptx'
$rows = Import-Csv -Path $csvPath -Encoding UTF8
$N = $rows.Count

function RGBc([int]$r, [int]$g, [int]$b) { return $r + ($g * 256) + ($b * 65536) }
$BASALT = RGBc 59 63 69
$OCEAN = RGBc 31 122 140
$SAND = RGBc 246 239 224
$TANG = RGBc 242 140 40
$GREEN = RGBc 90 143 91
$MUTED = RGBc 122 127 134
$WHITE = RGBc 255 255 255
$FONT = 'Malgun Gothic'

function Tally($col) { return @($rows | ForEach-Object { $_.$col } | Where-Object { $_ } | Group-Object | Sort-Object Count -Descending) }
function TallyMulti($col) {
  $all = @(); foreach ($r in $rows) { if ($r.$col) { $all += ($r.$col -split '; ') } }
  return @($all | Group-Object | Sort-Object Count -Descending)
}

$app = New-Object -ComObject PowerPoint.Application
$pres = $app.Presentations.Add(0)
$pres.PageSetup.SlideWidth = 960
$pres.PageSetup.SlideHeight = 540

function NewSlide {
  $s = $pres.Slides.Add($pres.Slides.Count + 1, 12)
  $s.FollowMasterBackground = 0
  $s.Background.Fill.Solid()
  $s.Background.Fill.ForeColor.RGB = $SAND
  return $s
}
function Text($s, $x, $y, $w, $h, $txt, $size, $color, $bold = $false, $align = 1) {
  $t = $s.Shapes.AddTextbox(1, $x, $y, $w, $h)
  $t.TextFrame.WordWrap = -1
  $t.TextFrame.TextRange.Text = $txt
  $f = $t.TextFrame.TextRange.Font
  $f.Name = $FONT; $f.Size = $size; $f.Color.RGB = $color; $f.Bold = [int]$bold
  $t.TextFrame.TextRange.ParagraphFormat.Alignment = $align
  return $t
}
function Rect($s, $x, $y, $w, $h, $color) {
  $r = $s.Shapes.AddShape(1, $x, $y, $w, $h)
  $r.Fill.Solid(); $r.Fill.ForeColor.RGB = $color; $r.Line.Visible = 0
  return $r
}
function Header($s, $title, $sub) {
  [void](Rect $s 0 0 960 8 $OCEAN)
  [void](Text $s 40 28 880 44 $title 28 $BASALT $true)
  if ($sub) { [void](Text $s 40 74 880 26 $sub 14 $MUTED) }
}
function Footer($s) {
  [void](Text $s 40 506 880 20 '※ 가상 응답 50건 기반 분석 · 실제 설문 결과 아님' 10 $MUTED)
}
function Insight($s, $txt) {
  [void](Rect $s 40 440 880 56 $WHITE)
  [void](Rect $s 40 440 6 56 $TANG)
  [void](Text $s 56 448 856 44 $txt 14 $BASALT $false)
}
# 가로 막대 그래프: items = @(@{n=..;v=..}) v는 비율(0~1)
function HBars($s, $x, $y, $w, $items, $color, $title, $rowH = 30) {
  [void](Text $s $x $y $w 22 $title 15 $BASALT $true)
  $labelW = 190
  $barMax = $w - $labelW - 70
  $maxV = ($items | ForEach-Object { $_.v } | Measure-Object -Maximum).Maximum
  if ($maxV -le 0) { $maxV = 1 }
  $top = $y + 30
  foreach ($it in $items) {
    [void](Text $s $x ($top - 2) $labelW $rowH $it.n 12 $BASALT $false 3)
    $bw = [math]::Max(4, $barMax * $it.v / $maxV)
    [void](Rect $s ($x + $labelW + 8) ($top + 6) $bw 16 $color)
    [void](Text $s ($x + $labelW + 12 + $bw) ($top - 2) 70 $rowH ([string]::Format('{0:0}%', $it.v * 100)) 12 $BASALT $true)
    $top += $rowH
  }
}
# 세로 막대 그래프
function VBars($s, $x, $y, $w, $h, $items, $color, $title) {
  [void](Text $s $x $y $w 22 $title 15 $BASALT $true)
  $n = $items.Count
  $slot = $w / $n
  $barW = $slot * 0.55
  $maxV = ($items | ForEach-Object { $_.v } | Measure-Object -Maximum).Maximum
  $baseY = $y + $h + 30
  $plotH = $h - 30
  for ($i = 0; $i -lt $n; $i++) {
    $it = $items[$i]
    $bh = [math]::Max(3, $plotH * $it.v / $maxV)
    $bx = $x + $i * $slot + ($slot - $barW) / 2
    [void](Rect $s $bx ($baseY - $bh) $barW $bh $color)
    [void](Text $s ($bx - 12) ($baseY - $bh - 22) ($barW + 24) 20 ([string]::Format('{0:0}%', $it.v * 100)) 12 $BASALT $true 2)
    [void](Text $s ($x + $i * $slot) ($baseY + 2) $slot 40 $it.n 11 $BASALT $false 2)
  }
}

function Pct($group, $n) { return [math]::Round($group.Count / $n, 3) }
function Items($groups, $n) {
  return @($groups | ForEach-Object { @{ n = $_.Name; v = (Pct $_ $n) } })
}

# ── 1. 표지 ──────────────────────────────────
$s = NewSlide
[void](Rect $s 0 0 960 540 $BASALT)
[void](Rect $s 0 390 960 150 $OCEAN)
[void](Text $s 60 150 840 60 '제주 드라이브 게임 설문 결과 보고서' 36 $WHITE $true)
[void](Text $s 60 220 840 40 '가상 응답 50건 분석과 프로젝트 적용 방안' 20 $SAND)
[void](Text $s 60 420 840 30 '제주 드라이브 게임 개발 계획서 기반 · 2026.12.15' 14 $WHITE)

# ── 2. 조사 개요 ──────────────────────────────
$s = NewSlide
Header $s '조사 개요' '왜 설문을 했는가, 어떻게 했는가'
$lines = @(
  '목적: 실사 전환 방향, 관광지 선정, 플레이 방식 결정의 근거 확보',
  '방법: 구글폼 10문항 (기본 정보 2 · 게임 관심도 3 · 플레이 방식 4 · 자유 의견 1)',
  '응답: 가상 응답 50건 (R001~R050). 설문 설계와 분석 흐름을 검증하기 위한 데이터',
  '대상 문항: 연령대, 제주 방문 경험, 드라이브 게임 경험, 기대 요소, 관광지 선호, 그래픽, 시점, 주행 시간, 플레이 방식',
  '기준 문서: 제주 드라이브 게임 개발 계획서 (방향 전환, 관광지 후보 12곳, 제작 방법)'
)
$y = 120
foreach ($l in $lines) {
  [void](Rect $s 40 ($y + 6) 10 10 $TANG)
  [void](Text $s 60 $y 860 50 $l 17 $BASALT)
  $y += 62
}
Footer $s

# ── 3. 응답자 프로필 ──────────────────────────
$s = NewSlide
Header $s '응답자 프로필' '연령대와 제주 방문 경험'
$age = Items (Tally '연령대') $N
$age = @($age | Sort-Object { [array]::IndexOf(@('10대','20대','30대','40대','50대','60대 이상'), $_.n) })
VBars $s 40 120 430 260 $age $OCEAN '연령대 (응답자 비율)'
$visit = Items (Tally '제주방문') $N
HBars $s 500 120 420 $visit $GREEN '제주 방문 경험'
$twenty = (@($rows | Where-Object { $_.연령대 -in @('20대','30대','40대') })).Count
Insight $s ('20~40대가 {0}%로 대부분입니다. 제주를 가 본 적 없는 응답자도 {1}%라서, 제주를 모르는 사용자도 재미를 느끼게 하는 장치가 필요합니다.' -f [math]::Round($twenty * 100 / $N), [math]::Round(((Tally '제주방문' | Where-Object Name -eq '방문한 적이 없다').Count) * 100 / $N))
Footer $s

# ── 4. 게임 관심도 ────────────────────────────
$s = NewSlide
Header $s '게임 관심도' '드라이브 게임 경험과 기대하는 점'
$drive = Items (Tally '드라이브게임') $N
HBars $s 40 120 400 $drive $OCEAN '드라이브 게임을 즐기는 정도'
$exp = Items (TallyMulti '기대점') $N
HBars $s 490 120 430 $exp $TANG '가장 기대되는 점 (복수 선택)'
Insight $s '기대 1위는 실제 도로를 달리는 느낌(72%)과 실제 크기 풍경(70%)입니다. 실사 현장감이 이 게임의 핵심 가치라는 근거입니다.'
Footer $s

# ── 5. 관광지 선호 ────────────────────────────
$s = NewSlide
Header $s '게임에 넣었으면 하는 관광지' '최대 3개 선택, 응답자 중 비율'
$sites = Items (TallyMulti '관광지') $N
HBars $s 40 104 880 $sites $OCEAN '관광지별 선택 비율' 24
Insight $s '월정리 해변(50%)과 성산일출봉(42%)이 가장 많이 꼽혔습니다. 계획서의 1차 제작 대상으로 우선 배치하는 것이 좋습니다.'
Footer $s

# ── 6. 그래픽·시점 ────────────────────────────
$s = NewSlide
Header $s '그래픽 스타일과 운전 시점' '계획서의 "실사 vs 반실사" 결정 근거'
$gr = Items (Tally '그래픽') $N
HBars $s 40 120 430 $gr $OCEAN '그래픽 스타일'
$vw = Items (Tally '시점') $N
HBars $s 500 120 420 $vw $GREEN '운전 시점'
Insight $s '실사(44%)와 적당한 실사(34%)를 합치면 78%입니다. 로우폴리는 8%에 그쳤습니다. 실사 방향을 유지하되, 사양 부담을 줄이는 반실사 옵션을 함께 준비하는 것이 좋습니다.'
Footer $s

# ── 7. 주행 시간·플레이 방식 ──────────────────
$s = NewSlide
Header $s '주행 시간과 플레이 방식' '한 바퀴 주행 시간, 선호하는 배포 형태'
$tm = Items (Tally '주행시간') $N
HBars $s 40 120 430 $tm $OCEAN '한 바퀴 주행 시간'
$pf = Items (Tally '플레이방식') $N
HBars $s 500 120 420 $pf $TANG '플레이 방식'
Insight $s '약 15분(38%)과 20~30분(30%)이 많았습니다. 한 바퀴 15~20분 설계가 적합합니다. Windows 다운로드를 54%가 선택해, 웹 버전은 우선순위가 낮습니다.'
Footer $s

# ── 8. 자유 의견 ──────────────────────────────
$s = NewSlide
$commentRows = @($rows | Where-Object { $_.의견 -ne '' })
Header $s '자유 의견' '작성 응답과 주요 요청'
[void](Rect $s 40 120 260 280 $WHITE)
[void](Text $s 60 150 220 80 ([string]::Format('{0}%', [math]::Round($commentRows.Count * 100 / $N))) 54 $OCEAN $true 2)
[void](Text $s 60 240 220 60 ("의견 작성: {0}건 / {1}건" -f $commentRows.Count, $N) 16 $BASALT $false 2)
[void](Text $s 60 290 220 90 '자유 의견 응답률이 높아, 설문 참여자의 관심이 큽니다.' 13 $MUTED $false 2)
$uniq = @($commentRows | ForEach-Object { $_.의견 } | Sort-Object -Unique | Select-Object -First 6)
[void](Text $s 330 120 580 22 '대표 의견 (가상 응답 예시)' 15 $BASALT $true)
$y = 152
foreach ($u in $uniq) {
  [void](Rect $s 330 ($y + 6) 6 22 $TANG)
  [void](Text $s 346 $y 560 34 ('"' + $u + '"') 14 $BASALT)
  $y += 40
}
Insight $s '요청 기능: 미니맵, 날씨 변화(비·안개), 야간 주행, 휴게소, 관광지 설명. 1차 범위에 미니맵과 관광지 설명을 넣고, 날씨와 야간은 2차로 검토합니다.'
Footer $s

# ── 9. 프로젝트 적용 ①: 그래픽·성능 ─────────────
$s = NewSlide
Header $s '프로젝트 적용 ① 그래픽과 배포 방식' '설문 근거 → 계획서 결정 사항'
$cards = @(
  @{ t = '그래픽'; b = "실사 유지 (HDRP)`n근거: 실사 + 적당 실사 78%`n조건: 12곳을 넣었을 때 프레임이 떨어지면 반실사로 조정" },
  @{ t = '배포'; b = "Windows 다운로드 우선`n근거: 54%가 1~2GB도 감수`n조치: 배포 파일 용량 안내 문구 추가" },
  @{ t = '웹(WebGL)'; b = "보류`n근거: 가벼운 방식 선호 30%, 큰 파일 감수 54%`n웹 대응은 실사 그래픽과 함께 별도 기술 검토 필요" }
)
$x = 40
foreach ($c in $cards) {
  [void](Rect $s $x 120 280 240 $WHITE)
  [void](Rect $s $x 120 280 6 $OCEAN)
  [void](Text $s ($x + 16) 140 250 30 $c.t 18 $BASALT $true)
  [void](Text $s ($x + 16) 180 250 230 $c.b 14 $BASALT)
  $x += 300
}
Insight $s '결정: 실사 방향을 유지하되, 성능 기준(프레임 목표)을 정해 12곳 전체에서 측정합니다. 웹 버전은 설문 근거가 약하므로 후순위로 둡니다.'
Footer $s

# ── 10. 프로젝트 적용 ②: 관광지 우선순위 ─────────
$s = NewSlide
Header $s '프로젝트 적용 ② 관광지 제작 우선순위' '선택 비율 기준으로 계획서 후보를 나눔'
$top5 = @($sites | Select-Object -First 5)
$rest = @($sites | Select-Object -Skip 5)
[void](Rect $s 40 116 430 300 $WHITE)
[void](Text $s 56 126 400 24 '1차 제작 (선택 비율 상위 5곳)' 16 $OCEAN $true)
$y = 160
$i = 1
foreach ($t in $top5) {
  [void](Text $s 56 $y 400 40 ([string]::Format('{0}. {1}  ({2:0}%)', $i, $t.n, $t.v * 100)) 16 $BASALT)
  $y += 40; $i++
}
[void](Rect $s 490 116 430 300 $WHITE)
[void](Text $s 506 126 400 24 '2차 제작 (나머지 후보)' 16 $GREEN $true)
$y = 160
foreach ($t in $rest) {
  [void](Text $s 506 $y 400 22 ([string]::Format('{0} ({1:0}%)', $t.n, $t.v * 100)) 14 $BASALT)
  $y += 22
}
Insight $s '1차 5곳은 선택 비율 상위 순서입니다. 나머지 7곳은 2차로 넘기고, 제작 전에 계획서의 후보 목록과 다시 맞춰 봅니다.'
Footer $s

# ── 11. 프로젝트 적용 ③: 게임 설계 기준 ─────────
$s = NewSlide
Header $s '프로젝트 적용 ③ 게임 설계 기준' '설문 수치를 설계 값으로 옮긴 표'
$rowsT = @(
  @('항목', '설문 근거', '설계 기준'),
  @('한 바퀴 시간', '약 15분 38%, 20~30분 30%', '15~20분 (도로 압축 비율 조정)'),
  @('운전 시점', '둘 다 44%, 차 뒤 28%, 1인칭 28%', '두 시점 모두 지원'),
  @('관광 방식', '도장 34%, 표지판 30%', '표지판 중심 + 도장은 보조 수집 요소'),
  @('도로 현실감', '실제 도로를 달리는 느낌 72%', '일주도로·5·16도로·1100도로 실제 경로 우선')
)
$ty = 120
foreach ($r in $rowsT) {
  $isHead = ($r[0] -eq '항목')
  $fill = $(if ($isHead) { $OCEAN } else { $WHITE })
  $fc = $(if ($isHead) { $WHITE } else { $BASALT })
  [void](Rect $s 40 $ty 880 54 $fill)
  [void](Text $s 56 ($ty + 14) 180 30 $r[0] 14 $fc $isHead)
  [void](Text $s 250 ($ty + 14) 330 30 $r[1] 14 $fc $isHead)
  [void](Text $s 600 ($ty + 14) 310 30 $r[2] 14 $fc $isHead)
  $ty += 60
}
Footer $s

# ── 12. 로드맵 ────────────────────────────────
$s = NewSlide
Header $s '다음 단계 제안' '계획서 7장 남은 작업과 설문 결과를 연결'
$steps = @(
  @('1단계', '실험 구간 품질 개선', '계획서 7장의 남은 작업 (실험 구간 품질 마무리)'),
  @('2단계', '성능 측정', '실험 구간 프레임 측정 → 12곳 전체 판단'),
  @('3단계', '1차 관광지 5곳 제작', '월정리, 성산일출봉, 애월, 산방산, 협재 (설문 상위)'),
  @('4단계', '실제 설문 재검증', '가상 데이터를 실제 응답 100명 이상으로 대체해 결정 재확인')
)
$x = 40
foreach ($st in $steps) {
  [void](Rect $s $x 120 205 300 $WHITE)
  [void](Rect $s $x 120 205 6 $TANG)
  [void](Text $s ($x + 12) 140 185 24 $st[0] 13 $TANG $true)
  [void](Text $s ($x + 12) 166 185 50 $st[1] 16 $BASALT $true)
  [void](Text $s ($x + 12) 226 185 180 $st[2] 13 $BASALT)
  $x += 220
}
Insight $s '설문 결과는 방향 판단용입니다. 큰 결정(웹 버전 포기, 1차 관광지 확정)은 실제 응답을 받은 뒤 확정하는 것이 안전합니다.'
Footer $s

# ── 13. 한계 ─────────────────────────────────
$s = NewSlide
Header $s '한계와 주의사항' '이 보고서를 읽을 때 꼭 확인할 점'
$lim = @(
  '가상 데이터입니다. 응답 분포는 설계자가 정한 가중치에서 무작위로 만든 값이라, 실제 사용자의 생각과 다를 수 있습니다.',
  '표본이 50건으로 작아, 비율 차이가 5~10%p 안쪽이면 의미 있는 차이로 보기 어렵습니다.',
  '구글폼은 아직 게시 전 상태입니다. 실제 응답을 받으려면 게시 후 최소 100명 이상의 응답이 필요합니다.',
  '관광지 선호는 설문 항목에 있는 12곳에만 해당합니다. 목록 밖의 곳은 조사되지 않았습니다.'
)
$y = 120
foreach ($l in $lim) {
  [void](Rect $s 40 ($y + 6) 10 10 $TANG)
  [void](Text $s 60 $y 860 60 $l 16 $BASALT)
  $y += 72
}
Footer $s

$pres.SaveAs($outPath, 24)
$pres.Close()
$app.Quit()
Write-Output "PPTX: $outPath"
