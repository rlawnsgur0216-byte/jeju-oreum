/**
 * 제주 여행자 불편 설문 구글폼에 가상 응답 50건 제출 (Google Apps Script)
 * 대상 폼: 제주 여행자 불편 설문 (설문폼_생성.gs 로 만든 폼)
 *
 * ※ 가상 응답입니다. 실제 응답자가 아닙니다.
 *   결과 분석이나 시연용으로만 쓰고, 실제 설문 결과와 섞지 마세요.
 *
 * 실행 방법
 * 1. 이 파일 내용을 Apps Script 편집기에 붙여 넣습니다.
 * 2. 함수 submitVirtualResponses 를 고르고 [실행]을 누릅니다.
 * 3. 실행 로그에 제출 건수가 찍힙니다.
 */

const JEJU_FORM_ID = '1bmdbh2VlbRpVLFy-dCGE_tqpqONq4UNBNfkQW-AP0hA';
const VIRTUAL_COUNT = 50;
const SEED = 20261216;

const VIRTUAL_COMMENTS = [
  '버스 시간표를 실시간으로 볼 수 있으면 좋겠어요.',
  '성산일출봉 주차장이 오전부터 꽉 차 있어서 한참 헤맸습니다.',
  '식당 웨이팅을 앱에서 미리 걸어둘 수 있으면 편할 것 같아요.',
  '영업시간이 지도 앱과 달라서 헛걸음했어요.',
  '렌터카 반납 후 대중교통으로 이동할 때 환승 정보가 부족했습니다.',
  '외국어 메뉴가 없어서 주문이 어려웠어요. 다국어 메뉴판이 있으면 좋겠습니다.',
  '비가 갑자기 와서 일정을 바꿔야 했는데 날씨 알림이 늦게 왔어요.',
  '일정 짜는 게 제일 힘들었어요. 동선 자동 추천 기능이 있으면 좋겠습니다.',
  '관광지 입장권 예약 절차가 복잡해서 현장에서 포기했습니다.',
  '오프라인 지도가 있었으면 산간 도로에서 길을 잃지 않았을 것 같아요.',
  '택시 호출이 잘 안 돼서 버스만 기다렸어요.',
  '특별히 불편한 점은 없었지만 여행 정보를 한곳에서 보면 좋겠어요.'
];

/** 가상 응답 50건을 폼에 제출합니다. */
function submitVirtualResponses() {
  const form = FormApp.openById(JEJU_FORM_ID);
  const rnd = mulberry32(SEED);
  const items = form.getItems();
  let made = 0;

  for (let n = 0; n < VIRTUAL_COUNT; n++) {
    const resp = form.createResponse();
    items.forEach(function (item) {
      const type = item.getType();
      if (type === FormApp.ItemType.MULTIPLE_CHOICE) {
        const mc = item.asMultipleChoiceItem();
        const choices = mc.getChoices().map(function (c) { return c.getValue(); });
        resp.withItemResponse(mc.createResponse(weightedPick(choices, rnd)));
      } else if (type === FormApp.ItemType.CHECKBOX) {
        const cb = item.asCheckboxItem();
        const choices = cb.getChoices().map(function (c) { return c.getValue(); });
        resp.withItemResponse(cb.createResponse(pickCheckboxes(choices, rnd)));
      } else if (type === FormApp.ItemType.PARAGRAPH_TEXT) {
        if (rnd() < 0.7) {
          const text = VIRTUAL_COMMENTS[Math.floor(rnd() * VIRTUAL_COMMENTS.length)];
          resp.withItemResponse(item.asParagraphTextItem().createResponse(text));
        }
      }
    });
    resp.submit();
    made++;
  }

  Logger.log('가상 응답 제출: ' + made + '건');
  return made;
}

/** 앞에 있는 선택지일수록 조금 더 자주 고르는 객관식 선택 */
function weightedPick(options, rnd) {
  const weights = options.map(function (_, i) { return 1 / Math.pow(i + 1, 0.8); });
  const total = weights.reduce(function (a, b) { return a + b; }, 0);
  let r = rnd() * total;
  for (let i = 0; i < options.length; i++) {
    r -= weights[i];
    if (r <= 0) return options[i];
  }
  return options[options.length - 1];
}

/** 체크박스: 1~3개 고르고, '없었음' 선택지는 단독으로만 고릅니다. */
function pickCheckboxes(options, rnd) {
  const noneOpt = options.find(function (o) { return o.indexOf('없었음') >= 0; });
  const others = options.filter(function (o) { return o !== noneOpt; });
  if (noneOpt && rnd() < 0.12) return [noneOpt];

  const k = 1 + Math.floor(rnd() * Math.min(3, others.length));
  const pool = others.slice();
  const picks = [];
  for (let i = 0; i < k && pool.length > 0; i++) {
    const idx = Math.floor(rnd() * pool.length);
    picks.push(pool.splice(idx, 1)[0]);
  }
  return picks;
}

/** 같은 시드면 같은 결과가 나오는 난수 생성기 */
function mulberry32(seed) {
  let a = seed >>> 0;
  return function () {
    a = (a + 0x6D2B79F5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}
