/**
 * 제주 여행자 불편 설문 구글폼 자동 생성 (Google Apps Script)
 * 문항 출처: docs/설문지.md
 *
 * 실행 방법
 * 1. https://script.google.com 에서 [새 프로젝트]를 만듭니다.
 * 2. 기본 코드를 지우고 이 파일 내용을 붙여 넣습니다.
 * 3. 상단에서 함수 createSurveyForm 을 고르고 [실행]을 누릅니다.
 * 4. 처음 실행하면 권한 승인 창이 뜹니다. 본인 구글 계정으로 승인합니다.
 * 5. [실행 로그]에 편집 주소(editUrl)와 응답 주소(publishedUrl)가 찍힙니다.
 */
function createSurveyForm() {
  const form = FormApp.create('제주 여행자 불편 설문');

  form.setDescription(
    '제주를 여행하며 겪은 불편을 알아보기 위한 설문입니다. ' +
    '응답은 앱 기획에만 사용되며, 약 3분이 걸립니다.\n' +
    '별도 표시가 없는 문항은 하나만 선택해 주세요.'
  );
  form.setConfirmationMessage('응답해 주셔서 감사합니다. 좋은 여행이 되시길 바랍니다.');
  form.setProgressBar(true);
  form.setCollectEmail(false);
  form.setAllowResponseEdits(false);

  // ── 기본 정보 ──────────────────────────────
  form.addSectionHeaderItem().setTitle('기본 정보');

  addChoice(form, '연령대는 어떻게 되십니까?',
    ['10대', '20대', '30대', '40대', '50대', '60대 이상'], true);

  addChoice(form, '이번 제주 여행은 얼마나 머무셨나요?',
    ['당일치기', '1박 2일', '2박 3일', '3박 4일 이상'], true);

  // ── 여행 중 불편 실태 ──────────────────────
  form.addSectionHeaderItem().setTitle('여행 중 불편 실태');

  addChoice(form, '제주 여행 중 전반적으로 얼마나 불편하셨나요?',
    ['매우 불편했다', '약간 불편했다', '보통이다', '별로 불편하지 않았다', '전혀 불편하지 않았다'], true);

  addCheckbox(form, '이동할 때 가장 불편했던 점은 무엇입니까? (복수 선택 가능)', [
    '대중교통 배차 간격이 길고 도착 시간을 알기 어려움',
    '렌터카 주차 공간 부족',
    '택시를 잡거나 호출하기 어려움',
    '도로가 복잡하고 내비게이션 안내가 부정확함',
    '버스 노선·환승 정보를 찾기 어려움',
    '특별히 불편한 점은 없었음'
  ], true);

  addCheckbox(form, '관광지에서 불편했던 점은 무엇입니까? (복수 선택 가능)', [
    '주차 공간 부족 또는 주차 요금 부담',
    '관광지가 너무 붐벼 관람이 어려움',
    '운영시간·휴무일 정보가 실제와 다름',
    '화장실 등 편의시설 부족',
    '입장권 구매 및 예약 절차가 번거로움',
    '특별히 불편한 점은 없었음'
  ], true);

  addCheckbox(form, '식당·카페를 이용할 때 불편했던 점은 무엇입니까? (복수 선택 가능)', [
    '대기 시간이 길고 웨이팅 상황을 미리 알 수 없음',
    '검색한 영업시간과 실제 영업시간이 다름',
    '메뉴 안내가 외국어로 되어 있지 않음',
    '카드·간편결제가 안 되는 곳이 있음',
    '특별히 불편한 점은 없었음'
  ], true);

  addCheckbox(form, '여행 정보를 찾을 때 가장 어려웠던 점은 무엇입니까? (복수 선택 가능)', [
    '여러 사이트·앱에 정보가 흩어져 있어 한 번에 찾기 어려움',
    '정보가 오래되어 현재와 맞지 않음',
    '여행 일정과 이동 동선을 짜기 어려움',
    '날씨·기상 악화 정보를 실시간으로 받기 어려움',
    '특별히 어려웠던 점은 없었음'
  ], true);

  // ── 앱 니즈 확인 ───────────────────────────
  form.addSectionHeaderItem().setTitle('앱 니즈 확인');

  addCheckbox(form, '제주 여행 앱에 있으면 좋겠다고 생각하는 기능은 무엇입니까? (복수 선택 가능)', [
    '버스·택시 실시간 도착 정보',
    '관광지·주차장 실시간 혼잡도',
    '식당 웨이팅 및 영업시간 확인',
    '외국어 안내 (다국어 지원)',
    '날씨·기상 특보 알림',
    '여행 일정·동선 자동 추천',
    '오프라인에서도 쓸 수 있는 지도'
  ], true);

  addChoice(form, '이런 기능을 담은 여행 앱이 있다면 사용해 보시겠습니까?',
    ['적극적으로 사용하고 싶다', '필요하면 사용하겠다', '잘 모르겠다', '사용하지 않겠다'], true);

  // ── 자유 의견 ──────────────────────────────
  form.addSectionHeaderItem().setTitle('자유 의견');

  form.addParagraphTextItem()
    .setTitle('제주 여행 중 겪은 불편 가운데 가장 기억에 남는 경험을 하나 적어 주시고, ' +
      '그 불편을 줄이기 위해 앱이 어떤 도움을 주면 좋을지 자유롭게 적어 주세요.')
    .setHelpText('선택 사항입니다. 비워 두셔도 제출할 수 있어요.')
    .setRequired(false);

  Logger.log('편집 주소: ' + form.getEditUrl());
  Logger.log('응답 주소: ' + form.getPublishedUrl());
  return form.getPublishedUrl();
}

/** 하나만 고르는 객관식 문항 추가 */
function addChoice(form, title, options, required) {
  form.addMultipleChoiceItem()
    .setTitle(title)
    .setChoiceValues(options)
    .setRequired(required);
}

/** 여러 개 고를 수 있는 체크박스 문항 추가 */
function addCheckbox(form, title, options, required) {
  form.addCheckboxItem()
    .setTitle(title)
    .setChoiceValues(options)
    .setRequired(required);
}
