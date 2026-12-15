// 열려 있는 구글폼 편집 화면(docs.google.com/forms/.../edit)에 문항을 입력합니다.
// 구글폼 화면은 aria-label로 요소를 찾습니다. 구글이 화면을 바꾸면 선택자를 고쳐야 합니다.

const sleep = (ms) => new Promise(r => setTimeout(r, ms));

async function waitFor(fn, timeout = 5000) {
  const start = Date.now();
  while (Date.now() - start < timeout) {
    const v = fn();
    if (v) return v;
    await sleep(150);
  }
  return null;
}

// React 등 프레임워크가 값 변경을 감지하도록 네이티브 setter로 값을 넣습니다.
function setValue(el, value) {
  el.focus();
  const proto = el.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
  Object.getOwnPropertyDescriptor(proto, 'value').set.call(el, value);
  el.dispatchEvent(new Event('input', { bubbles: true }));
  el.dispatchEvent(new Event('change', { bubbles: true }));
  el.blur();
}

function pressEnter(el) {
  el.focus();
  const opts = { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true };
  el.dispatchEvent(new KeyboardEvent('keydown', opts));
  el.dispatchEvent(new KeyboardEvent('keyup', opts));
}

function clickEl(el) {
  el.dispatchEvent(new MouseEvent('mousedown', { bubbles: true }));
  el.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
  el.click();
}

// 화면에 보이는 메뉴 항목 중 글자가 정확히 일치하는 것을 찾습니다.
function findMenuItem(label) {
  const nodes = Array.from(document.querySelectorAll('[role="option"], [role="menuitemradio"], [role="menuitem"], span, div'));
  return nodes.find(n => n.childElementCount === 0 && n.textContent.trim() === label && n.offsetParent !== null);
}

// 질문 카드: 질문 유형 드롭다운을 포함하는 가장 가까운 상위 요소
function findCard(el) {
  let node = el;
  for (let i = 0; i < 12 && node; i++) {
    if (node.querySelector && node.querySelector('[aria-label="질문 유형"]')) return node;
    node = node.parentElement;
  }
  return el.closest('div') || document.body;
}

async function setQuestionType(card, type) {
  const label = type === 'multi' ? '체크박스' : type === 'text' ? '장문형' : null;
  if (!label) return; // 객관식은 기본값
  const dropdown = card.querySelector('[aria-label="질문 유형"]');
  if (!dropdown) throw new Error('질문 유형 드롭다운을 찾지 못함');
  clickEl(dropdown);
  const item = await waitFor(() => findMenuItem(label));
  if (!item) throw new Error(`"${label}" 메뉴 항목을 찾지 못함`);
  clickEl(item);
  await sleep(500);
}

async function fillOptions(card, options) {
  const first = await waitFor(() => card.querySelector('[aria-label="옵션 값"]'));
  if (!first) throw new Error('선택지 입력칸을 찾지 못함');
  setValue(first, options[0]);
  await sleep(200);

  for (const opt of options.slice(1)) {
    const addBox = card.querySelector('[aria-label="옵션 추가"]');
    if (!addBox) throw new Error('"옵션 추가" 입력칸을 찾지 못함');
    addBox.focus();
    setValue(addBox, opt);
    pressEnter(addBox);
    await sleep(300);
  }
}

function setRequired(card, required) {
  const toggle = card.querySelector('[aria-label*="필수"][role="switch"], [aria-label*="필수"][role="checkbox"]');
  if (!toggle) return;
  const on = toggle.getAttribute('aria-checked') === 'true';
  if (on !== required) clickEl(toggle);
}

async function fillForm(data) {
  const errors = [];
  let done = 0;

  // 1) 설문 제목
  if (data.title) {
    const titleBox = document.querySelector('[aria-label="문서 제목"], [aria-label^="제목 없는 설문지"]');
    if (titleBox) setValue(titleBox, data.title);
  }

  // 2) 문항 입력
  for (let i = 0; i < data.questions.length; i++) {
    const q = data.questions[i];
    try {
      if (i > 0) {
        const addBtn = document.querySelector('[aria-label="질문 추가"]');
        if (!addBtn) throw new Error('"질문 추가" 버튼을 찾지 못함');
        clickEl(addBtn);
        await sleep(600);
      }

      const titleEl = await waitFor(() => document.querySelector('[aria-label="제목 없는 질문"]'));
      if (!titleEl) throw new Error('새 질문 제목 칸을 찾지 못함');
      setValue(titleEl, q.title);
      const card = findCard(titleEl);

      await setQuestionType(card, q.type);

      if (q.type !== 'text' && q.options.length) {
        await fillOptions(card, q.options);
      }
      setRequired(card, q.required);

      done++;
    } catch (e) {
      errors.push(`${i + 1}번(${e.message})`);
    }
  }
  return { ok: true, done, errors };
}

chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
  if (msg && msg.type === 'FILL_FORM') {
    fillForm(msg.data)
      .then(sendResponse)
      .catch(e => sendResponse({ ok: false, error: e.message }));
    return true; // 비동기 응답
  }
});
