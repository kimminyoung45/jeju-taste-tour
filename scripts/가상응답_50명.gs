/**
 * 제주 여행자 불편 조사 설문지 - 가상 여행자 50명 응답 자동 제출
 * 구글 폼의 ⋮ 메뉴 > Apps Script 에 붙여 넣고 submitFakeResponses 를 실행하세요.
 * 보기 번호(0부터 시작)로 고르기 때문에, 폼의 보기 글자가 바뀌어도 순서만 같으면 동작해요.
 */
function submitFakeResponses() {
  var form = FormApp.getActiveForm() || FormApp.openById('1NUGdvuFZcyqHNxGA-JA6XfSiswL9uoHJ4Zhq1rVZRwA');
  var items = form.getItems().filter(function (it) {
    var t = it.getType();
    return t == FormApp.ItemType.MULTIPLE_CHOICE || t == FormApp.ItemType.CHECKBOX || t == FormApp.ItemType.PARAGRAPH_TEXT;
  });
  if (items.length != 10) throw new Error('문항이 10개가 아니에요: ' + items.length + '개');

  // 보기 번호 안내
  // 3번 이동: 0렌터카 1버스 2택시 3투어버스 4자전거·도보
  // 4번 불편: 0이동 1맛집·카페 2날씨 3일정 4비용 5편의시설
  // 5번 정보: 0지도앱 1블로그 2SNS 3여행앱 4AI챗봇 5지인 6안내소
  // 6번 정보: 0영업여부 1대기 2버스시간 3날씨소식 4주차 5실내장소
  // 7번 날씨: 0여러번 1한번 2없다
  // 8번 기능: 0대기정보 1날씨추천 2이동도우미 3자동일정 4숨은장소 5특산물 6경비
  // 9번 의향: 0꼭 1아마씀 2모름 3아마안씀 4안씀
  var personas = [
    { name: '20대 커플', count: 8, age: [1], comp: [2], tr: [0, 0, 0, 1], q4: [1, 4, 0, 1], q5: [2, 0, 1, 4], q6: [1, 0, 4], q7: [1, 2, 0], q8: [0, 4, 6, 3], q9: [0, 0, 1],
      q10: ['인생샷 명소마다 줄이 너무 길었어요. 대기 시간을 미리 알았다면 좋았을 거예요.', '렌터카 반납 시간 맞추느라 마지막 날 일정이 급했어요.', '둘이 쓴 경비를 나누는 게 번거로웠어요.', '카페가 지도에는 영업 중인데 가 보니 쉬는 날이었어요.'] },
    { name: '아이 동반 가족', count: 7, age: [2, 3], comp: [3], tr: [0], q4: [5, 0, 1, 2], q5: [1, 0, 3], q6: [5, 4, 0], q7: [0, 1, 1], q8: [1, 3, 2, 0], q9: [0, 1, 1],
      q10: ['아이가 갑자기 화장실을 찾을 때 근처 화장실을 몰라서 당황했어요.', '비 오는 날 아이와 갈 실내 장소를 찾느라 한참 검색했어요.', '유모차로 다니기 편한 곳인지 미리 알고 싶었어요.', '아이 낮잠 시간에 맞춰 동선을 짜 주는 기능이 있으면 좋겠어요.'] },
    { name: '혼자 여행', count: 7, age: [1, 2], comp: [0], tr: [1, 1, 4, 0], q4: [0, 3, 2], q5: [0, 4, 1, 2], q6: [2, 0, 3], q7: [1, 2, 0], q8: [2, 3, 4], q9: [0, 1, 2],
      q10: ['버스가 한 시간에 한 대라 기다리다 일정이 다 꼬였어요.', '혼자 들어가기 편한 식당 정보가 있으면 좋겠어요.', '막차 시간을 몰라서 택시비가 많이 나왔어요.', '올레길 걷다가 쉴 곳이 어디 있는지 알고 싶었어요.'] },
    { name: '외국인 여행자', count: 6, age: [1, 2], comp: [0, 1, 2], tr: [1, 2, 3, 1], q4: [0, 3, 5, 'other'], q5: [0, 2, 4, 6], q6: [2, 0, 5], q7: [1, 2], q8: [2, 3, 0, 4], q9: [0, 1, 2],
      other4: '언어 (영어 안내가 부족함)',
      q10: ['It was hard to find menus and bus information in English.', 'I wanted a simple way to know which bus goes to the airport.', 'Many restaurants were closed even though the map said open.', 'Some places only accepted Korean payment apps, so I needed help.'] },
    { name: '부모님과 가족 여행', count: 5, age: [2, 3, 4], comp: [4], tr: [0], q4: [5, 2, 0], q5: [1, 5, 0], q6: [4, 5, 3], q7: [0, 1], q8: [1, 2, 3, 5], q9: [1, 1, 2],
      q10: ['부모님이 오래 걷기 힘드셔서 주차장과 가까운 곳 정보가 필요했어요.', '배편이 결항돼서 우도 일정을 통째로 바꿔야 했어요.', '어르신이 드시기 좋은 식당을 찾기 어려웠어요.'] },
    { name: '대학생 친구 여행', count: 6, age: [0, 1], comp: [1], tr: [1, 4, 0], q4: [4, 0, 1], q5: [2, 0, 4], q6: [2, 1, 0], q7: [1, 2, 2], q8: [0, 6, 4, 3], q9: [0, 1],
      q10: ['맛집이 갑자기 휴무라 헛걸음했어요.', '저렴한 맛집과 숙소 정보가 한곳에 모여 있으면 좋겠어요.', '친구들끼리 돈 정산하는 기능이 꼭 있었으면 해요.', '전동킥보드 빌릴 수 있는 곳을 몰라서 많이 걸었어요.'] },
    { name: '중장년 단체 여행', count: 4, age: [4, 5], comp: [5], tr: [3], q4: [5, 2, 1], q5: [5, 6, 1], q6: [3, 0, 5], q7: [0, 1], q8: [5, 1, 4], q9: [2, 3, 1, 4],
      q10: ['단체로 들어갈 수 있는 식당을 찾기 어려웠어요.', '한라산 입산 통제를 당일에야 알아서 아쉬웠어요.', '특산물을 어디서 사야 믿을 만한지 알고 싶었어요.'] },
    { name: '신혼부부', count: 4, age: [2], comp: [2], tr: [0], q4: [2, 1, 4], q5: [2, 3, 1], q6: [3, 1, 5], q7: [0, 0, 1], q8: [1, 4, 0], q9: [0, 1],
      q10: ['바람 때문에 예약한 요트 투어가 취소됐어요. 대신 갈 곳 추천이 있었으면 해요.', '분위기 좋은 저녁 식당을 고르기가 어려웠어요.'] },
    { name: '60대 부부', count: 3, age: [5], comp: [2], tr: [3, 2, 1], q4: [0, 5], q5: [5, 6, 0], q6: [2, 0, 3], q7: [1, 2], q8: [2, 5], q9: [1, 2, 3, 4],
      q10: ['글씨가 크고 쓰기 쉬운 앱이면 좋겠어요.', '버스 정류장에서 몇 분 뒤에 오는지 몰라 답답했어요.'] }
  ];

  function pick(arr) { return arr[Math.floor(Math.random() * arr.length)]; }
  function pickSome(pool, min, max) {
    var uniq = pool.filter(function (v, i) { return pool.indexOf(v) == i; });
    uniq.sort(function () { return Math.random() - 0.5; });
    var n = Math.min(uniq.length, min + Math.floor(Math.random() * (max - min + 1)));
    return uniq.slice(0, n);
  }
  function choices(item) {
    var c = item.getType() == FormApp.ItemType.CHECKBOX ? item.asCheckboxItem().getChoices() : item.asMultipleChoiceItem().getChoices();
    return c.map(function (x) { return x.getValue(); });
  }
  var C = items.map(function (it) { return it.getType() == FormApp.ItemType.PARAGRAPH_TEXT ? [] : choices(it); });

  function mc(i, idx) { return items[i].asMultipleChoiceItem().createResponse(C[i][idx]); }
  function cb(i, list, other) {
    var vals = list.map(function (v) { return v == 'other' ? other : C[i][v]; });
    return items[i].asCheckboxItem().createResponse(vals);
  }

  var total = 0;
  personas.forEach(function (p) {
    for (var k = 0; k < p.count; k++) {
      var r = form.createResponse();
      r.withItemResponse(mc(0, pick(p.age)));
      r.withItemResponse(mc(1, pick(p.comp)));
      r.withItemResponse(mc(2, pick(p.tr)));
      r.withItemResponse(cb(3, pickSome(p.q4, 1, 2), p.other4));
      r.withItemResponse(cb(4, pickSome(p.q5, 1, 3)));
      r.withItemResponse(cb(5, pickSome(p.q6, 1, 2)));
      r.withItemResponse(mc(6, pick(p.q7)));
      r.withItemResponse(cb(7, pickSome(p.q8, 1, 3)));
      r.withItemResponse(mc(8, pick(p.q9)));
      if (Math.random() < 0.75) r.withItemResponse(items[9].asParagraphTextItem().createResponse(pick(p.q10)));
      r.submit();
      total++;
      Utilities.sleep(200);
    }
    Logger.log(p.name + ' ' + p.count + '명 제출');
  });
  Logger.log('완료: 모두 ' + total + '명의 응답을 제출했어요.');
}
