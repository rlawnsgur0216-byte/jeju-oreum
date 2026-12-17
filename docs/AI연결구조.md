# AI 추천 연결 구조

> 지금은 AI를 연결하지 않은 상태(`mode: 'off'`)라서, 결과 화면은 항상 규칙 추천을 보여 줍니다. AI 자리와 요청·답 형식만 먼저 만들어 두었습니다.

## 한눈에 보기

```
  [config.js]  ← 연결 안 함/함, 서버 주소, 제한 시간       (GitHub에 올리지 않음)
       │ 설정을 읽음
       ▼
┌─────────────────────────── 앱 (index.html) ───────────────────────────┐
│                                                                        │
│  취향 4가지 ──┬──▶ 규칙 추천  recommend()  ─────────────┐              │
│  (질문 화면)  │     └ 점수표: docs/추천규칙.md          │ 항상 계산해   │
│               │                                          ▼ 둡니다       │
│               └──▶ [AI에게 물어보기] 버튼 ──▶ askAI() ──▶ 결과 화면    │
│                        (mode가 'proxy'일 때만)            ▲   AI 답이   │
│                             │                             │   정상이면  │
│                             │ ① 고정 지시                 │   AI 결과,  │
│                             │ ② 취향 + 오름 데이터        │   아니면    │
└─────────────────────────────┼─────────────────────────────┼── 규칙 추천 ┘
                              ▼                             │
  prompts/system-prompt.md ──▶ { system, user } ──▶ [중간 서버] ──▶ AI
  (고정 지시, 매번 같음)         oreums.json 에서            ▲
                                만든 오름 목록              └ 키는 여기에만 둡니다
```

## 파일별 역할

| 파일 | 역할 | GitHub |
|---|---|---|
| [oreums.json](../oreums.json) | 오름 21곳의 데이터. 규칙 추천과 AI 요청에 같이 쓰는 유일한 데이터 | 올림 |
| [prompts/system-prompt.md](../prompts/system-prompt.md) | AI에게 매번 똑같이 보내는 고정 지시(역할, 고르는 범위와 확인 필요 값 다루기, 오름 추천만 하기, 비 오는 날과 안전, 말투, 답의 형식) | 올림 |
| [config.js](../config.js) | 내 컴퓨터의 AI 연결 설정. 지금은 `mode: 'off'` | **안 올림** (`.gitignore`) |
| [config.example.js](../config.example.js) | `config.js`의 견본. 진짜 값은 적지 않음 | 올림 |
| [index.html](../index.html) | 질문 화면, 규칙 추천(`recommend`), AI 요청(`askAI`), 결과 화면 | 올림 |
| [docs/추천규칙.md](추천규칙.md) | 규칙 추천 점수표와 점검 결과 | 올림 |
| [.gitignore](../.gitignore) | `config.js`, `.env`, `*.key` 등 비밀이 들어갈 수 있는 파일을 올리지 않게 함 | 올림 |

## 요청 형식 (앱 → 중간 서버)

`POST {endpoint}` 에 JSON 하나를 보냅니다. 앱은 시스템 프롬프트와 사용자 부분을 합치지 않고 따로 보냅니다.

```json
{
  "system": "(prompts/system-prompt.md 파일 전체 글)",
  "model": "(config.js 에 적었을 때만)",
  "user": {
    "lang": "ko",
    "answers": { "동행": "연인과", "컨디션": "보통이에요", "시간": "반나절", "풍경": "바다" },
    "oreums": [
      { "id": 10, "name": "지미봉", "region": "동", "height_m": 165, "climb_minutes": 25,
        "walk_time": "정상까지 왕복 약 40분 내외", "difficulty": "보통",
        "companions": ["커플", "친구", "혼자"], "mood_tags": ["바다 전망", "우도 전망", "일출"],
        "rain_ok": false, "recommended_season": ["봄", "가을"],
        "summary": "우도와 성산 일대가 한눈에 보이는 …", "needs_check": ["climb_minutes", "rain_ok"] }
    ]
  }
}
```

- `oreums`는 oreums.json 21곳 전부이고, `story`는 보내지 않습니다. `needs_check`에는 확인이 필요한 필드 이름만 담습니다.
- 중간 서버는 `system`과 `user`를 받아 AI에게 넘기고, AI의 답(JSON)을 그대로 돌려줍니다. 서버를 만드는 일은 이 구조에 아직 들어 있지 않습니다.

## 답 형식 (AI → 앱)

```json
{
  "recommendations": [
    { "id": 10, "title": "지미봉 · 우도 쪽 바다가 보이는 산책", "reason": "두 문장", "tip": "꿀팁 한 줄" },
    { "id": 1,  "title": "…", "reason": "…", "tip": "…" },
    { "id": 9,  "title": "…", "reason": "…", "tip": "…" }
  ],
  "course": "출발 · …\n오름 · …\n근처 · …"
}
```

추천마다 제목 한 줄, 이유 두 문장, 꿀팁 한 줄이고, 코스 설명은 출발, 오름, 근처 들를 곳 순서의 세 줄입니다. `title`과 `tip`은 없어도 화면이 깨지지 않습니다. 요청에는 선택 항목 `weather`("rain")를 더할 수 있지만, 화면에는 아직 날씨를 고르는 곳이 없습니다.

앱은 답을 받으면 먼저 확인하고(`aiValid`), 아래 중 하나라도 어긋나면 AI 답을 버립니다.

- 추천이 정확히 3곳이고 서로 다른 id인가
- 모든 id가 oreums.json 안에 있는가
- 각 곳에 이유가, 전체에 코스 설명이 있는가

## 답을 못 받을 때

| 상황 | 결과 화면 |
|---|---|
| `mode: 'off'` (지금) | 규칙 추천 + "AI는 연결되어 있지 않아요." |
| 서버 오류, 제한 시간(기본 15초) 초과, 연결 안 됨 | 규칙 추천 + "AI가 답하지 못했어요. 규칙으로 고른 결과를 대신 보여 드려요." |
| 시스템 프롬프트 파일을 못 읽음 | 위와 같음 |
| 답이 약속한 형식이 아님 | 위와 같음 |

## 키는 어디에 두나

- 브라우저에서 실행되는 파일(index.html, config.js)에 AI 키를 적으면 누구나 볼 수 있습니다. 그래서 `config.js`에는 서버 주소(`endpoint`)만 적고, 키는 **중간 서버의 환경 변수**에 둡니다.
- 그래도 `config.js`는 `.gitignore`에 넣었습니다. 주소나 실수로 적은 값이 GitHub에 올라가지 않게 하기 위해서입니다. 처음 받은 사람은 `config.example.js`를 `config.js`로 복사해서 씁니다.
- `prompts/system-prompt.md`는 `fetch`로 읽기 때문에, AI를 켤 때는 파일을 더블클릭해서 여는 대신 `http://localhost` 같은 주소로 열어야 합니다.
