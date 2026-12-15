// 엑셀(.xlsx) 또는 설문지.md 를 읽어 문항 목록으로 바꾸고, 열린 구글폼 탭의 content script로 보냅니다.

const fileInput = document.getElementById('file');
const runBtn = document.getElementById('run');
const templateBtn = document.getElementById('template');
const statusEl = document.getElementById('status');
const verEl = document.getElementById('ver');

let parsed = null;

verEl.textContent = 'v' + chrome.runtime.getManifest().version;

// 양식 다운로드: 예시 문항이 들어 있는 엑셀 파일을 만듭니다.
templateBtn.addEventListener('click', () => {
  const blob = buildTemplateXlsx(TEMPLATE_ROWS);
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = '설문_양식.xlsx';
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  setStatus('설문_양식.xlsx 를 내려받았습니다. 엑셀에서 수정한 뒤 올려 주세요.', 'ok');
});

fileInput.addEventListener('change', async () => {
  const file = fileInput.files[0];
  runBtn.disabled = true;
  parsed = null;
  if (!file) return;
  try {
    if (/\.xlsx$/i.test(file.name)) {
      parsed = parseSurveyRows(await readXlsxRows(await file.arrayBuffer()));
    } else {
      parsed = parseSurveyMarkdown(await file.text());
    }
    const qs = parsed.questions;
    const counts = { single: 0, multi: 0, text: 0 };
    qs.forEach(q => counts[q.type]++);
    setStatus(
      `문항 ${qs.length}개를 읽었습니다.\n` +
      `객관식 ${counts.single}개, 체크박스 ${counts.multi}개, 주관식 ${counts.text}개\n` +
      `제목: ${parsed.title || '(없음)'}` +
      (parsed.warnings.length ? '\n확인 필요: ' + parsed.warnings.join(', ') : ''),
      parsed.warnings.length ? 'err' : 'ok'
    );
    runBtn.disabled = qs.length === 0;
  } catch (e) {
    setStatus('파일을 읽지 못했습니다: ' + e.message, 'err');
  }
});

runBtn.addEventListener('click', async () => {
  if (!parsed) return;
  runBtn.disabled = true;
  setStatus('입력을 시작합니다. 구글폼 탭에서 진행 상황을 지켜봐 주세요.');
  try {
    const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
    if (!tab || !/^https:\/\/docs\.google\.com\/forms\//.test(tab.url || '')) {
      throw new Error('구글폼 편집 화면이 활성 탭이 아닙니다.');
    }
    const res = await chrome.tabs.sendMessage(tab.id, { type: 'FILL_FORM', data: parsed });
    if (res && res.ok) {
      setStatus(`완료: 문항 ${res.done}개 입력${res.errors.length ? '\n확인 필요: ' + res.errors.join(', ') : ''}`, res.errors.length ? 'err' : 'ok');
    } else {
      setStatus('입력 중 오류: ' + (res && res.error ? res.error : '응답이 없습니다.'), 'err');
    }
  } catch (e) {
    setStatus('실행 실패: ' + e.message + '\n구글폼 편집 탭을 새로고침한 뒤 다시 시도해 보세요.', 'err');
  } finally {
    runBtn.disabled = false;
  }
});

function setStatus(msg, cls) {
  statusEl.textContent = msg;
  statusEl.className = cls || '';
}

// ── 양식 예시 (다운로드 파일 내용) ─────────────────
const TEMPLATE_ROWS = [
  ['설문 제목', '제주 여행자 불편 설문'],
  [],
  ['유형', '질문', '필수', '선택지1', '선택지2', '선택지3', '선택지4', '선택지5', '선택지6', '선택지7'],
  ['객관식', '연령대는 어떻게 되십니까?', '예', '10대', '20대', '30대', '40대', '50대', '60대 이상'],
  ['객관식', '이번 제주 여행은 얼마나 머무셨나요?', '예', '당일치기', '1박 2일', '2박 3일', '3박 4일 이상'],
  ['객관식', '제주 여행 중 전반적으로 얼마나 불편하셨나요?', '예', '매우 불편했다', '약간 불편했다', '보통이다', '별로 불편하지 않았다', '전혀 불편하지 않았다'],
  ['체크박스', '이동할 때 가장 불편했던 점은 무엇입니까?', '예',
    '대중교통 배차 간격이 길고 도착 시간을 알기 어려움', '렌터카 주차 공간 부족', '택시를 잡거나 호출하기 어려움',
    '도로가 복잡하고 내비게이션 안내가 부정확함', '버스 노선·환승 정보를 찾기 어려움', '특별히 불편한 점은 없었음'],
  ['체크박스', '관광지에서 불편했던 점은 무엇입니까?', '예',
    '주차 공간 부족 또는 주차 요금 부담', '관광지가 너무 붐벼 관람이 어려움', '운영시간·휴무일 정보가 실제와 다름',
    '화장실 등 편의시설 부족', '입장권 구매 및 예약 절차가 번거로움', '특별히 불편한 점은 없었음'],
  ['체크박스', '식당·카페를 이용할 때 불편했던 점은 무엇입니까?', '예',
    '대기 시간이 길고 웨이팅 상황을 미리 알 수 없음', '검색한 영업시간과 실제 영업시간이 다름',
    '메뉴 안내가 외국어로 되어 있지 않음', '카드·간편결제가 안 되는 곳이 있음', '특별히 불편한 점은 없었음'],
  ['체크박스', '여행 정보를 찾을 때 가장 어려웠던 점은 무엇입니까?', '예',
    '여러 사이트·앱에 정보가 흩어져 있어 한 번에 찾기 어려움', '정보가 오래되어 현재와 맞지 않음',
    '여행 일정과 이동 동선을 짜기 어려움', '날씨·기상 악화 정보를 실시간으로 받기 어려움', '특별히 어려웠던 점은 없었음'],
  ['체크박스', '제주 여행 앱에 있으면 좋겠다고 생각하는 기능은 무엇입니까?', '예',
    '버스·택시 실시간 도착 정보', '관광지·주차장 실시간 혼잡도', '식당 웨이팅 및 영업시간 확인',
    '외국어 안내 (다국어 지원)', '날씨·기상 특보 알림', '여행 일정·동선 자동 추천', '오프라인에서도 쓸 수 있는 지도'],
  ['객관식', '이런 기능을 담은 여행 앱이 있다면 사용해 보시겠습니까?', '예',
    '적극적으로 사용하고 싶다', '필요하면 사용하겠다', '잘 모르겠다', '사용하지 않겠다'],
  ['주관식', '제주 여행 중 겪은 불편 가운데 가장 기억에 남는 경험을 하나 적어 주시고, 그 불편을 줄이기 위해 앱이 어떤 도움을 주면 좋을지 자유롭게 적어 주세요.', '아니오'],
];

// ── 엑셀 행 → 문항 ────────────────────────────────
// 1행 형식: [설문 제목, 값] / 헤더 행: [유형, 질문, 필수, 선택지1, ...] / 이후 한 행이 한 문항
function parseSurveyRows(rows) {
  const result = { title: '', questions: [], warnings: [] };
  const titleRow = rows.find(r => r[0] === '설문 제목');
  if (titleRow) result.title = titleRow[1] || '';

  const headerIdx = rows.findIndex(r => r[0] === '유형');
  if (headerIdx < 0) throw new Error('"유형" 머리글 행을 찾지 못했습니다. 양식을 그대로 사용해 주세요.');

  const typeMap = { '객관식': 'single', '체크박스': 'multi', '주관식': 'text' };
  rows.slice(headerIdx + 1).forEach((r, i) => {
    if (!r[1]) return; // 빈 행 건너뛰기
    const rowNo = headerIdx + 2 + i;
    const type = typeMap[r[0]];
    if (!type) {
      result.warnings.push(`${rowNo}행 유형 오류(${r[0] || '빈 값'})`);
      return;
    }
    const options = r.slice(3).filter(v => v);
    if (type !== 'text' && options.length === 0) {
      result.warnings.push(`${rowNo}행 선택지 없음`);
      return;
    }
    result.questions.push({
      title: r[1],
      type,
      options: type === 'text' ? [] : options,
      required: type === 'text' ? r[2] === '예' : r[2] !== '아니오'
    });
  });
  return result;
}

/**
 * 설문지.md 형식 (예비용):
 *   # 제목
 *   **1. 질문?**   → 질문 시작
 *   - ☐ 선택지     → 선택지
 *   '복수 선택 가능' 이 제목에 있으면 체크박스, 선택지가 없으면 주관식
 */
function parseSurveyMarkdown(text) {
  const lines = text.split(/\r?\n/);
  const result = { title: '', questions: [], warnings: [] };
  let current = null;

  for (const raw of lines) {
    const line = raw.trim();
    if (!result.title && /^#\s+/.test(line) && !/^##/.test(line)) {
      result.title = line.replace(/^#\s+/, '').trim();
      continue;
    }
    if (/^##\s+/.test(line)) { current = null; continue; }

    const q = line.match(/^\*\*\s*\d+\.\s*(.+?)\s*\*\*$/);
    if (q) {
      let title = q[1];
      let multi = false;
      const hint = title.match(/\(([^)]*복수 선택[^)]*)\)\s*$/);
      if (hint) {
        multi = true;
        title = title.replace(hint[0], '').trim();
      }
      current = { title, type: multi ? 'multi' : 'single', options: [], required: true };
      result.questions.push(current);
      continue;
    }

    const opt = line.match(/^-\s*☐\s*(.+)$/);
    if (opt && current) current.options.push(opt[1].trim());
  }

  for (const q of result.questions) {
    if (q.options.length === 0) {
      q.type = 'text';
      q.required = false;
    }
  }
  return result;
}
