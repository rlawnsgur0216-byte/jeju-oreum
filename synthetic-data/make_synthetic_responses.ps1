# 가상 응답 50건 생성기 (게임 설문 기준)
# 주의: 실제 응답이 아닙니다. 설문 결과 분석/대시보드 테스트용 가상 데이터입니다.
# 실행: powershell -ExecutionPolicy Bypass -File make_synthetic_responses.ps1

$ErrorActionPreference = 'Stop'
$outDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$rng = New-Object System.Random 20261215
$N = 50

function Pick([string[]]$opts, [double[]]$w) {
  $total = ($w | Measure-Object -Sum).Sum
  $r = $rng.NextDouble() * $total
  for ($i = 0; $i -lt $opts.Count; $i++) {
    $r -= $w[$i]
    if ($r -le 0) { return $opts[$i] }
  }
  return $opts[-1]
}

function PickMulti([string[]]$opts, [double[]]$p, [int]$max) {
  $sel = @()
  for ($i = 0; $i -lt $opts.Count; $i++) {
    if ($rng.NextDouble() -lt $p[$i]) { $sel += $opts[$i] }
  }
  if ($sel.Count -eq 0) { $sel = @($opts[(Pick $opts $p)]) }
  if ($sel.Count -gt $max) { $sel = $sel | Sort-Object { $rng.Next() } | Select-Object -First $max }
  return ,@($sel)
}

# 선택지와 가중치 (현실적인 경향을 주기 위한 설정)
$Q = @{
  Age     = @('10대','20대','30대','40대','50대','60대 이상')
  AgeW    = @(0.10,0.30,0.22,0.18,0.12,0.08)
  Visit   = @('제주에 살고 있다','최근 1년 안에 방문했다','1년 이전에 방문한 적이 있다','방문한 적이 없다')
  VisitW  = @(0.14,0.26,0.30,0.30)
  Drive   = @('자주 한다','가끔 한다','거의 하지 않는다','해본 적이 없다')
  DriveW  = @(0.20,0.34,0.26,0.20)
  Expect  = @('실제 제주 도로를 달리는 느낌','실제 크기에 가까운 관광지 풍경','노을·바다 같은 풍경 감상','관광지에서 방문 도장 모으기','길가 표지판으로 제주 관광지 배우기')
  ExpectP = @(0.70,0.62,0.66,0.40,0.36)
  Sites   = @('이호테우 말등대','용두암','애월 해안도로','협재해변·비양도','신창 풍차해안','산방산·용머리해안','대포 주상절리','성산일출봉','월정리 해변','함덕해변·서우봉','5·16도로 숲터널','1100고지 습지')
  SitesP  = @(0.30,0.22,0.36,0.34,0.20,0.30,0.22,0.58,0.40,0.36,0.18,0.14)
  Graphic = @('최대한 실사에 가깝게 (파일이 커지고 사양이 높아도 괜찮음)','적당히 실사에 가깝게 (가볍게 즐길 수 있는 편)','로우폴리 스타일 (지금 완성본처럼 단순한 그래픽)','상관없음')
  GraphicW= @(0.36,0.34,0.18,0.12)
  View    = @('차 뒤에서 보는 시점','1인칭 운전석 시점','둘 다 있었으면 좋겠다')
  ViewW   = @(0.36,0.20,0.44)
  Time    = @('10분 이내','약 15분','20~30분','상관없음 (계속 달릴 수 있으면 좋겠다)')
  TimeW   = @(0.14,0.44,0.26,0.16)
  Platform= @('Windows 프로그램을 내려받아 플레이 (1~2GB 용량도 괜찮음)','용량이 작아 가볍게 실행되는 방식이 좋음','상관없음')
  PlatW   = @(0.52,0.28,0.20)
}

# 자유 의견 (가상 응답 예시 문장)
$Comments = @(
  '해안도로 풍경이 실제랑 비슷하면 좋겠어요.',
  '방문 도장 모으는 재미가 있으면 반복해서 하게 될 것 같아요.',
  '성산일출봉은 꼭 넣어 주세요. 일출 장면이 궁금해요.',
  '미니맵에 관광지 위치가 보였으면 좋겠습니다.',
  '차 소리가 실제처럼 들리면 몰입이 될 것 같아요.',
  '날씨 변화(비, 안개)도 있으면 좋겠어요.',
  '로우폴리도 귀엽지만 바다는 실사로 보고 싶어요.',
  '중간에 쉬어 갈 휴게소가 있으면 좋겠습니다.',
  '',
  '',
  '',
  '특별히 없습니다. 기대하고 있어요.',
  '야간 주행 모드가 있으면 좋겠어요.',
  '관광지 설명이 짧게라도 나오면 여행 준비에 도움이 될 것 같아요.'
)

$rows = @()
for ($i = 1; $i -le $N; $i++) {
  $id = 'R{0:D3}' -f $i
  $age = Pick $Q.Age $Q.AgeW
  $visit = Pick $Q.Visit $Q.VisitW
  $drive = Pick $Q.Drive $Q.DriveW
  $expect = PickMulti $Q.Expect $Q.ExpectP 5
  $sites = PickMulti $Q.Sites $Q.SitesP 3
  $graphic = Pick $Q.Graphic $Q.GraphicW
  $view = Pick $Q.View $Q.ViewW
  $time = Pick $Q.Time $Q.TimeW
  $platform = Pick $Q.Platform $Q.PlatW
  $comment = $Comments[$rng.Next($Comments.Count)]

  $rows += [pscustomobject]@{
    응답ID = $id
    연령대 = $age
    제주방문 = $visit
    드라이브게임 = $drive
    기대점 = ($expect -join '; ')
    관광지 = ($sites -join '; ')
    그래픽 = $graphic
    시점 = $view
    주행시간 = $time
    플레이방식 = $platform
    의견 = $comment
  }
}

# CSV 저장 (UTF-8 BOM: 엑셀에서 한글이 깨지지 않도록)
$csvPath = Join-Path $outDir '게임설문_가상응답_50.csv'
$rows | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8

# ── 결과 요약 ─────────────────────────────────
function Tally($values) {
  $vals = @($values | Where-Object { $_ -ne '' })
  $g = $vals | Group-Object | Sort-Object Count -Descending
  return ,$g
}
function SplitMulti($col) {
  $all = @()
  foreach ($r in $rows) {
    if ($r.$col) { $all += ($r.$col -split '; ') }
  }
  return ,(Tally $all)
}

$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine('# 게임 설문 결과 요약 (가상 응답 50건)')
[void]$sb.AppendLine('')
[void]$sb.AppendLine('> **주의:** 이 결과는 실제 응답자가 아니라 가상으로 만든 데이터(`게임설문_가상응답_50.csv`)를 집계한 것입니다. 실제 설문 결과로 사용하지 마세요.')
[void]$sb.AppendLine('')

function AddSingle($title, $col) {
  [void]$sb.AppendLine("## $title")
  [void]$sb.AppendLine('| 선택지 | 응답 수 | 비율 |')
  [void]$sb.AppendLine('|---|---:|---:|')
  foreach ($g in (Tally ($rows | ForEach-Object { $_.$col }))) {
    $pct = [math]::Round($g.Count * 100.0 / $N, 1)
    [void]$sb.AppendLine("| $($g.Name) | $($g.Count) | $pct% |")
  }
  [void]$sb.AppendLine('')
}
function AddMulti($title, $col) {
  [void]$sb.AppendLine("## $title (복수 선택)")
  [void]$sb.AppendLine('| 선택지 | 응답 수 | 응답자 중 비율 |')
  [void]$sb.AppendLine('|---|---:|---:|')
  foreach ($g in (SplitMulti $col)) {
    $pct = [math]::Round($g.Count * 100.0 / $N, 1)
    [void]$sb.AppendLine("| $($g.Name) | $($g.Count) | $pct% |")
  }
  [void]$sb.AppendLine('')
}

AddSingle '1. 연령대' '연령대'
AddSingle '2. 제주 방문 경험' '제주방문'
AddSingle '3. 드라이브 게임 즐기는 정도' '드라이브게임'
AddMulti '4. 가장 기대되는 점' '기대점'
AddMulti '5. 게임에 넣었으면 하는 관광지 (최대 3개)' '관광지'
AddSingle '6. 그래픽 스타일' '그래픽'
AddSingle '7. 운전 시점' '시점'
AddSingle '8. 한 바퀴 주행 시간' '주행시간'
AddSingle '9. 플레이 방식' '플레이방식'

$commented = ($rows | Where-Object { $_.의견 -ne '' }).Count
[void]$sb.AppendLine('## 10. 자유 의견')
[void]$sb.AppendLine("- 의견을 작성한 응답: $commented 건 / $N 건")
[void]$sb.AppendLine('')

$mdPath = Join-Path $outDir '게임설문_결과요약.md'
[System.IO.File]::WriteAllText($mdPath, $sb.ToString(), (New-Object System.Text.UTF8Encoding($true)))

Write-Output "CSV: $csvPath"
Write-Output "SUMMARY: $mdPath"
