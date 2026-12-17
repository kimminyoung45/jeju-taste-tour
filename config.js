// 제주콕 AI 연결 설정: AI와 관련된 설정은 이 파일 한 곳에만 둬요.
// 지금은 '연결 안 함'이라서, 결과 화면에는 규칙 추천(docs/추천규칙.md)이 나와요.
//
// 연결하는 방법
//   1) enabled 를 true 로 바꿔요.
//   2) endpoint 에 내 서버(프록시) 주소를 써요. 요청·답 형식은 docs/AI연결구조.md 에 있어요.
//
// 주의: API 키는 절대 여기에 쓰지 마세요.
//   이 파일은 웹 페이지와 함께 누구에게나 내려가요. 키는 내 서버 쪽에만 두고,
//   앱은 그 서버 주소로만 요청을 보내요.
window.AI_CONFIG = Object.freeze({
  enabled: false,                              // false: 연결 안 함 (규칙 추천만 보여요)
  endpoint: '',                                // 내 서버(프록시) 주소. 예: 'https://내-서버/jejukok/recommend'
  model: '',                                   // 서버가 쓸 모델 이름. 비워 두면 서버 기본값
  timeoutMs: 15000,                            // 이 시간 안에 답이 없으면 규칙 추천으로 바꿔요 (밀리초)
  systemPromptPath: 'prompts/system-prompt.md' // 매번 똑같이 보낼 고정 지시가 있는 파일
});
