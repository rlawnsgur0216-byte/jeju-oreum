// 설문지.md를 읽어 문항 목록으로 바꾸고, 열린 구글폼 탭의 content script로 보냅니다.

const fileInput = document.getElementById('file');
const runBtn = document.getElementById('run');
const statusEl = document.getElementById('status');

let parsed = null;

fileInput.addEventListener('change', async () => {
  const file = fileInput.files[0];
  runBtn.disabled = true;
  parsed = null;
  if (!file) return;
  try {
    const text = await file.text();
    parsed = parseSurveyMarkdown(text);
    const qs = parsed.questions;
    const counts = { single: 0, multi: 0, text: 0 };
    qs.forEach(q => counts[q.type]++);
    setStatus(
      `문항 ${qs.length}개를 읽었습니다.\n` +
      `객관식 ${counts.single}개, 체크박스 ${counts.multi}개, 주관식 ${counts.text}개\n` +
      `제목: ${parsed.title || '(없음)'}`,
      'ok'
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

/**
 * 설문지.md 형식:
 *   # 제목
 *   ## 섹션 (무시)
 *   **1. 질문?**           → 질문 시작
 *   - ☐ 선택지              → 선택지 (질문 안에 여러 개)
 *   > ...                   → 안내문 (선택지가 없는 질문이면 주관식)
 *   제목에 '복수 선택 가능' 이 있으면 체크박스 문항
 */
function parseSurveyMarkdown(text) {
  const lines = text.split(/\r?\n/);
  const result = { title: '', questions: [] };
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
      current = { title, type: 'single', options: [], required: true };
      if (multi) current.type = 'multi';
      result.questions.push(current);
      continue;
    }

    const opt = line.match(/^-\s*☐\s*(.+)$/);
    if (opt && current) {
      current.options.push(opt[1].trim());
      continue;
    }
  }

  // 선택지가 없는 질문은 주관식으로 처리
  for (const q of result.questions) {
    if (q.options.length === 0) {
      q.type = 'text';
      q.required = false;
    }
  }
  return result;
}
