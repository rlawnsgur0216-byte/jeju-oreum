/* AI 연결 설정 견본.  config.js 로 복사해서 쓰세요: copy config.example.js config.js
   config.js 는 .gitignore 에 들어 있어 GitHub에 올라가지 않습니다.
   이 파일(config.example.js)은 올라가므로, 여기에는 절대 진짜 키를 적지 마세요. */
window.JEJU_CONFIG = {
  ai: {
    mode: 'off',        // 'off' = 연결 안 함(규칙 추천만 보여 줌) | 'proxy' = 아래 endpoint 로 보냄
    endpoint: '',       // 예: 'http://localhost:8787/recommend'  (키는 이 서버가 갖고 있어야 해요)
    timeoutMs: 15000,   // 이 시간 안에 답이 없으면 규칙 추천으로 대신 보여 줌
    model: '',          // 서버가 어떤 모델을 쓸지 알려 줄 때만 적기. 비워 두면 서버 기본값
  },
  share: {
    url: ''         // 친구에게 보내는 글 마지막 줄에 붙을 서비스 주소. 아직 공개한 주소가 없으면 비워 두세요
  }
};
