/**
 * 제주 드라이브 게임 설문 구글폼 자동 생성 (Google Apps Script)
 * 근거 문서: 제주 드라이브 게임 개발 계획서.docx (방향 전환, 관광지 후보, 제작 방법)
 *
 * 실행: 함수 createGameSurveyForm 을 실행하면 폼이 만들어지고,
 *       실행 로그에 편집 주소와 응답 주소가 찍힙니다.
 */
function createGameSurveyForm() {
  const form = FormApp.create('제주 드라이브 게임 설문');

  form.setDescription(
    '제주 해안도로를 달리는 드라이브 게임을 만들고 있습니다.\n' +
    '여러분의 의견은 게임의 그래픽, 관광지, 플레이 방식을 정하는 데 사용됩니다.\n' +
    '약 3분이 걸리며, 응답은 게임 개발에만 사용됩니다.'
  );
  form.setConfirmationMessage('설문에 참여해 주셔서 감사합니다. 개발 소식을 기대해 주세요!');
  form.setProgressBar(true);
  form.setCollectEmail(false);
  form.setAllowResponseEdits(false);

  // ── 기본 정보 ──────────────────────────────
  form.addSectionHeaderItem().setTitle('기본 정보');

  addChoice(form, '연령대는 어떻게 되십니까?',
    ['10대', '20대', '30대', '40대', '50대', '60대 이상'], true);

  addChoice(form, '제주에 방문한 경험이 있으신가요?',
    ['제주에 살고 있다', '최근 1년 안에 방문했다', '1년 이전에 방문한 적이 있다', '방문한 적이 없다'], true);

  // ── 게임 관심도 ────────────────────────────
  form.addSectionHeaderItem().setTitle('게임 관심도');

  addChoice(form, '평소 운전·드라이브 게임을 얼마나 즐기시나요?',
    ['자주 한다', '가끔 한다', '거의 하지 않는다', '해본 적이 없다'], true);

  addCheckbox(form, '이 게임에서 가장 기대되는 점은 무엇입니까? (복수 선택 가능)', [
    '실제 제주 도로를 달리는 느낌',
    '실제 크기에 가까운 관광지 풍경',
    '노을·바다 같은 풍경 감상',
    '관광지에서 방문 도장 모으기',
    '길가 표지판으로 제주 관광지 배우기'
  ], true);

  addCheckbox(form, '게임 속에 꼭 넣었으면 하는 관광지는 무엇입니까? (최대 3개 선택)', [
    '이호테우 말등대',
    '용두암',
    '애월 해안도로',
    '협재해변·비양도',
    '신창 풍차해안',
    '산방산·용머리해안',
    '대포 주상절리',
    '성산일출봉',
    '월정리 해변',
    '함덕해변·서우봉',
    '5·16도로 숲터널',
    '1100고지 습지'
  ], true);

  // ── 플레이 방식 ────────────────────────────
  form.addSectionHeaderItem().setTitle('플레이 방식');

  addChoice(form, '그래픽은 어떤 스타일을 원하시나요?',
    [
      '최대한 실사에 가깝게 (파일이 커지고 사양이 높아도 괜찮음)',
      '적당히 실사에 가깝게 (가볍게 즐길 수 있는 편)',
      '로우폴리 스타일 (지금 완성본처럼 단순한 그래픽)',
      '상관없음'
    ], true);

  addChoice(form, '운전 시점은 어떤 것을 원하시나요?',
    ['차 뒤에서 보는 시점', '1인칭 운전석 시점', '둘 다 있었으면 좋겠다'], true);

  addChoice(form, '제주 일주(한 바퀴) 주행 시간은 어느 정도가 적당하다고 생각하십니까?',
    ['10분 이내', '약 15분', '20~30분', '상관없음 (계속 달릴 수 있으면 좋겠다)'], true);

  addChoice(form, '어떤 방식으로 플레이하고 싶으신가요?',
    [
      'Windows 프로그램을 내려받아 플레이 (1~2GB 용량도 괜찮음)',
      '용량이 작아 가볍게 실행되는 방식이 좋음',
      '상관없음'
    ], true);

  // ── 자유 의견 ──────────────────────────────
  form.addSectionHeaderItem().setTitle('자유 의견');

  form.addParagraphTextItem()
    .setTitle('제주 드라이브 게임에 꼭 있었으면 하는 요소나 기대되는 관광지, 그 밖의 의견을 자유롭게 적어 주세요.')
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
