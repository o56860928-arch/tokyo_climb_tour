/**
 * 도쿄 클라이밍 여행 일정 – 공동 편집용 저장소
 * 구글 시트 > 확장 프로그램 > Apps Script 에 이 코드를 통째로 붙여넣고
 * 배포 > 새 배포 > 웹 앱 (실행: 나 / 액세스: 모든 사용자) 로 배포하세요.
 * 처음 열릴 때 기본 일정이 시트에 자동으로 들어가요.
 */
const KINDS = ['events', 'flights', 'checks'];

function sheet_(kind) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(kind);
  if (!sh) { sh = ss.insertSheet(kind); sh.appendRow(['id', 'data', 'updated']); }
  return sh;
}

function ensureSeed_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('seeded')) return;
  KINDS.forEach(function (k) {
    const sh = sheet_(k);
    if (sh.getLastRow() <= 1 && SEED[k].length) {
      const rows = SEED[k].map(function (o) {
        const d = JSON.parse(JSON.stringify(o)); delete d.id;
        return [o.id, JSON.stringify(d), new Date()];
      });
      sh.getRange(2, 1, rows.length, 3).setValues(rows);
    }
  });
  props.setProperty('seeded', '1');
}

function readAll_() {
  const out = {};
  KINDS.forEach(function (k) {
    const sh = sheet_(k), n = sh.getLastRow() - 1;
    const vals = n > 0 ? sh.getRange(2, 1, n, 2).getValues() : [];
    out[k] = vals.filter(function (r) { return r[0]; }).map(function (r) {
      let d = {}; try { d = JSON.parse(r[1]); } catch (e) {}
      d.id = String(r[0]); return d;
    });
  });
  return out;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  ensureSeed_();
  return json_({ ok: true, data: readAll_() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    ensureSeed_();
    const b = JSON.parse(e.postData.contents);
    if (KINDS.indexOf(b.kind) < 0) throw new Error('kind');
    const id = String(b.id || '').slice(0, 64);
    if (!/^[A-Za-z0-9_-]+$/.test(id)) throw new Error('id');
    const sh = sheet_(b.kind), n = sh.getLastRow() - 1;
    const ids = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(function (r) { return String(r[0]); }) : [];
    const idx = ids.indexOf(id);
    if (b.action === 'delete') {
      if (idx >= 0) sh.deleteRow(idx + 2);
    } else if (b.action === 'set') {
      const s = JSON.stringify(b.data || {});
      if (s.length > 20000) throw new Error('too big');
      if (idx >= 0) sh.getRange(idx + 2, 2, 1, 2).setValues([[s, new Date()]]);
      else sh.appendRow([id, s, new Date()]);
    } else throw new Error('action');
    return json_({ ok: true, data: readAll_() });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

const SEED = {
 "events": [
  {
   "id": "e01",
   "date": "2027-01-14",
   "t": "15:30",
   "end": "",
   "kind": "fly",
   "title": "예솔 출국 → 나리타",
   "who": [
    "예솔"
   ],
   "place": "",
   "note": "나리타 도착은 18시 전후로 예상돼요. 정확한 도착 시각을 알려주세요.",
   "map": "",
   "n": 1
  },
  {
   "id": "e02",
   "date": "2027-01-14",
   "t": "17:15",
   "end": "",
   "kind": "fly",
   "title": "승훈 출국 → 나리타",
   "who": [
    "승훈"
   ],
   "place": "",
   "note": "나리타 도착은 19시 반 전후로 예상돼요.",
   "map": "",
   "n": 2
  },
  {
   "id": "e03",
   "date": "2027-01-14",
   "t": "20:40",
   "end": "22:50",
   "kind": "fly",
   "title": "예권·오수 출국 → 22:50 나리타 도착",
   "who": [
    "예권",
    "오수"
   ],
   "place": "",
   "note": "밤늦게 도착해서 시내로 가는 막차가 빠듯해요. 심야버스나 공항 근처 숙소도 함께 알아봐요.",
   "map": "",
   "n": 3
  },
  {
   "id": "e04",
   "date": "2027-01-14",
   "t": "밤",
   "end": "",
   "kind": "warn",
   "title": "1/14 밤 숙소 따로 필요",
   "who": [
    "예권",
    "오수",
    "예솔",
    "승훈"
   ],
   "place": "",
   "note": "숙소 B는 1/15 체크인부터예요. 14일에 도착하는 사람은 하룻밤 묵을 곳을 따로 잡아야 해요.",
   "map": "",
   "n": 4
  },
  {
   "id": "e05",
   "date": "2027-01-15",
   "t": "11:20",
   "end": "13:40",
   "kind": "fly",
   "title": "유수 출국 → 13:40 나리타 T2 도착",
   "who": [
    "유수"
   ],
   "place": "",
   "note": "",
   "map": "https://www.google.com/maps/search/?api=1&query=Narita+Airport+Terminal+2",
   "n": 5
  },
  {
   "id": "e06",
   "date": "2027-01-15",
   "t": "13:40",
   "end": "",
   "kind": "fly",
   "title": "우기 출국 → 나리타",
   "who": [
    "우기"
   ],
   "place": "",
   "note": "나리타 도착은 16시 전후 예상. 숙소엔 저녁쯤 합류해요.",
   "map": "",
   "n": 6
  },
  {
   "id": "e07",
   "date": "2027-01-15",
   "t": "오후",
   "end": "",
   "kind": "bag",
   "title": "숙소에 짐 넣기",
   "who": [
    "예권",
    "오수",
    "유수",
    "예솔",
    "승훈",
    "우기",
    "혁진"
   ],
   "place": "숙소 B · 고토구 스미요시",
   "note": "짐은 13시부터 맡길 수 있고(청소 중일 수 있음), 체크인은 16시부터예요. 나리타에서 숙소까지 1시간 반쯤 잡아요.",
   "map": "https://www.google.com/maps/dir/?api=1&origin=Narita+International+Airport&destination=Sumiyoshi+Station%2C+Koto+City%2C+Tokyo&travelmode=transit",
   "n": 7
  },
  {
   "id": "e08",
   "date": "2027-01-15",
   "t": "16:00",
   "end": "",
   "kind": "stay",
   "title": "체크인",
   "who": [
    "예권",
    "오수",
    "유수",
    "예솔",
    "승훈",
    "우기",
    "혁진"
   ],
   "place": "숙소 B · 고토구 스미요시",
   "note": "셀프 체크인. 스미요시역 B1 출구에서 걸어서 10분.",
   "map": "",
   "n": 8
  },
  {
   "id": "e09",
   "date": "2027-01-15",
   "t": "18:30",
   "end": "",
   "kind": "food",
   "title": "저녁",
   "who": [
    "예권",
    "오수",
    "유수",
    "예솔",
    "승훈",
    "우기",
    "혁진"
   ],
   "place": "",
   "note": "",
   "map": "",
   "n": 9
  },
  {
   "id": "e10",
   "date": "2027-01-15",
   "t": "20:00",
   "end": "23:00",
   "kind": "climb",
   "title": "1차 클라이밍",
   "who": [
    "예권",
    "오수",
    "유수",
    "예솔",
    "승훈",
    "우기",
    "혁진"
   ],
   "place": "NOBOROCK 아사쿠사",
   "note": "숙소에서 한조몬선 → 오시아게역, 아사쿠사선 한 정거장(혼조아즈마바시역) 후 걸어서 5분, 약 30분. 금요일 마감 시간은 미리 확인해요.",
   "map": "https://www.google.com/maps/dir/?api=1&origin=Sumiyoshi+Station%2C+Koto+City%2C+Tokyo&destination=NOBOROCK+Asakusa%2C+1-23-30+Azumabashi%2C+Sumida+City%2C+Tokyo&travelmode=transit",
   "n": 10
  },
  {
   "id": "e11",
   "date": "2027-01-15",
   "t": "23:00",
   "end": "",
   "kind": "move",
   "title": "편털 · 숙소로",
   "who": [
    "예권",
    "오수",
    "유수",
    "예솔",
    "승훈",
    "우기",
    "혁진"
   ],
   "place": "",
   "note": "혼조아즈마바시역 → 오시아게역 → 스미요시역. 막차 시간을 한번 봐 둬요.",
   "map": "",
   "n": 11
  },
  {
   "id": "e12",
   "date": "2027-01-16",
   "t": "13:00",
   "end": "",
   "kind": "food",
   "title": "암장 근처 집결 + 간단한 점심",
   "who": [
    "예권",
    "오수",
    "유수",
    "예솔",
    "승훈",
    "우기",
    "혁진"
   ],
   "place": "아키하바라·오차노미즈 근처",
   "note": "숙소에서 도에이 신주쿠선으로 오가와마치역까지 한 번에, 내려서 걸어서 10분, 약 35분.",
   "map": "https://www.google.com/maps/dir/?api=1&origin=Sumiyoshi+Station%2C+Koto+City%2C+Tokyo&destination=B-PUMP+TOKYO+Akihabara%2C+1-1-8+Yushima%2C+Bunkyo+City%2C+Tokyo&travelmode=transit",
   "n": 12
  },
  {
   "id": "e13",
   "date": "2027-01-16",
   "t": "14:00",
   "end": "18:00",
   "kind": "climb",
   "title": "2차 클라이밍",
   "who": [
    "예권",
    "오수",
    "유수",
    "예솔",
    "승훈",
    "우기",
    "혁진"
   ],
   "place": "B-PUMP TOKYO 아키하바라",
   "note": "토요일 영업 11시~21시. 처음 가면 등록비가 따로 있어요.",
   "map": "https://www.google.com/maps/search/?api=1&query=B-PUMP+TOKYO+Akihabara%2C+1-1-8+Yushima%2C+Bunkyo+City%2C+Tokyo",
   "n": 13
  },
  {
   "id": "e14",
   "date": "2027-01-16",
   "t": "18:30",
   "end": "",
   "kind": "food",
   "title": "저녁",
   "who": [
    "예권",
    "오수",
    "유수",
    "예솔",
    "승훈",
    "우기",
    "혁진"
   ],
   "place": "",
   "note": "",
   "map": "",
   "n": 14
  },
  {
   "id": "e15",
   "date": "2027-01-17",
   "t": "아침",
   "end": "",
   "kind": "warn",
   "title": "승훈은 아침 일찍 바로 나리타로",
   "who": [
    "승훈"
   ],
   "place": "",
   "note": "13:25 인천 도착이면 나리타 출발은 오전 11시 전후예요. 체크아웃 전에 7~8시쯤 숙소에서 바로 공항으로 가야 해요.",
   "map": "https://www.google.com/maps/dir/?api=1&origin=Sumiyoshi+Station%2C+Koto+City%2C+Tokyo&destination=Narita+International+Airport&travelmode=transit",
   "n": 15
  },
  {
   "id": "e16",
   "date": "2027-01-17",
   "t": "10:00",
   "end": "",
   "kind": "stay",
   "title": "체크아웃",
   "who": [
    "예권",
    "오수",
    "유수",
    "예솔",
    "승훈",
    "우기",
    "혁진"
   ],
   "place": "숙소 B · 고토구 스미요시",
   "note": "늦은 체크아웃이 안 되고, 체크아웃 후엔 숙소에 짐을 맡길 수 없어요.",
   "map": "",
   "n": 16
  },
  {
   "id": "e17",
   "date": "2027-01-17",
   "t": "10:00",
   "end": "",
   "kind": "move",
   "title": "우기는 체크아웃 후 바로 나리타로",
   "who": [
    "우기"
   ],
   "place": "",
   "note": "16:15 인천 도착이면 나리타 출발은 13시 반 전후예요. 짐 보관 없이 바로 공항으로 가요.",
   "map": "https://www.google.com/maps/dir/?api=1&origin=Sumiyoshi+Station%2C+Koto+City%2C+Tokyo&destination=Narita+International+Airport&travelmode=transit",
   "n": 17
  },
  {
   "id": "e18",
   "date": "2027-01-17",
   "t": "10:30",
   "end": "",
   "kind": "bag",
   "title": "스카이트리 사가와 짐 보관",
   "who": [
    "예권",
    "오수",
    "유수",
    "예솔"
   ],
   "place": "도쿄 스카이트리타운 · 소라마치 타워 1층",
   "note": "스미요시역에서 한조몬선으로 오시아게역까지 직통. 영업 10~21시, 1개 하루 800엔(세 변 합 100cm 이하)·1,000엔(160cm 이하)·1,300엔(161cm 이상).",
   "map": "https://www.google.com/maps/search/?api=1&query=Tokyo+Skytree+Town+Solamachi+Tower+1F+Sagawa+baggage+storage",
   "n": 18
  },
  {
   "id": "e19",
   "date": "2027-01-17",
   "t": "15:30",
   "end": "",
   "kind": "move",
   "title": "짐 찾고 나리타로",
   "who": [
    "예솔"
   ],
   "place": "",
   "note": "18:55 출발 기준. 오시아게역에서 나리타까지 갈아타지 않는 열차로 1시간 남짓.",
   "map": "https://www.google.com/maps/dir/?api=1&origin=Oshiage+Station%2C+Tokyo&destination=Narita+International+Airport&travelmode=transit",
   "n": 19
  },
  {
   "id": "e20",
   "date": "2027-01-17",
   "t": "16:00",
   "end": "",
   "kind": "move",
   "title": "짐 찾고 나리타로",
   "who": [
    "유수"
   ],
   "place": "",
   "note": "19:05 T1 출발 기준.",
   "map": "https://www.google.com/maps/dir/?api=1&origin=Oshiage+Station%2C+Tokyo&destination=Narita+Airport+Terminal+1&travelmode=transit",
   "n": 20
  },
  {
   "id": "e21",
   "date": "2027-01-17",
   "t": "18:55",
   "end": "",
   "kind": "fly",
   "title": "예솔 나리타 출발",
   "who": [
    "예솔"
   ],
   "place": "",
   "note": "",
   "map": "",
   "n": 21
  },
  {
   "id": "e22",
   "date": "2027-01-17",
   "t": "19:05",
   "end": "22:05",
   "kind": "fly",
   "title": "유수 나리타 T1 출발 → 22:05 인천 T2",
   "who": [
    "유수"
   ],
   "place": "",
   "note": "",
   "map": "https://www.google.com/maps/search/?api=1&query=Narita+Airport+Terminal+1",
   "n": 22
  },
  {
   "id": "e23",
   "date": "2027-01-17",
   "t": "21:00",
   "end": "",
   "kind": "warn",
   "title": "사가와 짐 보관 마감",
   "who": [
    "예권",
    "오수"
   ],
   "place": "",
   "note": "예권·오수는 새벽 출발이라 21시 전에 꼭 짐을 찾아요. 체크아웃부터 출발까지 머물 곳도 생각해 둬요.",
   "map": "",
   "n": 23
  },
  {
   "id": "e24",
   "date": "2027-01-18",
   "t": "02:00",
   "end": "04:50",
   "kind": "fly",
   "title": "예권·오수 출발 → 04:50 도착",
   "who": [
    "예권",
    "오수"
   ],
   "place": "",
   "note": "",
   "map": "",
   "n": 24
  },
  {
   "id": "e25",
   "date": "2027-01-18",
   "t": "확인",
   "end": "",
   "kind": "warn",
   "title": "02:00 출발 공항 다시 확인",
   "who": [
    "예권",
    "오수"
   ],
   "place": "",
   "note": "나리타는 밤 12시 이후엔 원칙적으로 비행기가 뜨고 내리지 않아요. 새벽 2시 출발이면 하네다편일 가능성이 커서, 항공권의 출발 공항을 꼭 다시 봐 주세요.",
   "map": "",
   "n": 25
  }
 ],
 "flights": [
  {
   "id": "p0",
   "go": "1/14 (목) 20:40 출발 → 22:50 나리타",
   "back": "1/18 (월) 02:00 출발 → 04:50 도착",
   "note": "02:00 출발은 나리타 운항 시간(밤 12시까지) 밖이라 공항을 다시 확인해 주세요.",
   "inStart": "2027-01-14T22:50",
   "inEnd": "2027-01-18T02:00",
   "est": false
  },
  {
   "id": "p1",
   "go": "1/14 (목) 20:40 출발 → 22:50 나리타",
   "back": "1/18 (월) 02:00 출발 → 04:50 도착",
   "note": "02:00 출발은 나리타 운항 시간(밤 12시까지) 밖이라 공항을 다시 확인해 주세요.",
   "inStart": "2027-01-14T22:50",
   "inEnd": "2027-01-18T02:00",
   "est": false
  },
  {
   "id": "p2",
   "go": "1/15 (금) 11:20 출발 → 13:40 나리타 T2",
   "back": "1/17 (일) 19:05 나리타 T1 → 22:05 인천 T2",
   "note": "",
   "inStart": "2027-01-15T13:40",
   "inEnd": "2027-01-17T19:05",
   "est": false
  },
  {
   "id": "p3",
   "go": "1/14 (목) 15:30 출발 → 나리타",
   "back": "1/17 (일) 18:55 나리타 출발",
   "note": "나리타 도착 시각 미기재",
   "inStart": "2027-01-14T15:30",
   "inEnd": "2027-01-17T18:55",
   "est": true
  },
  {
   "id": "p4",
   "go": "1/14 (목) 17:15 출발 → 나리타",
   "back": "1/17 (일) 13:25 인천 도착",
   "note": "나리타 도착·출발 시각 미기재",
   "inStart": "2027-01-14T17:15",
   "inEnd": "2027-01-17T13:25",
   "est": true
  },
  {
   "id": "p5",
   "go": "1/15 (금) 13:40 출발 → 나리타",
   "back": "1/17 (일) 16:15 인천 도착",
   "note": "나리타 도착·출발 시각 미기재",
   "inStart": "2027-01-15T13:40",
   "inEnd": "2027-01-17T16:15",
   "est": true
  },
  {
   "id": "p6",
   "go": "아직 몰라요",
   "back": "아직 몰라요",
   "note": "비행기 정보를 알려주세요",
   "inStart": "",
   "inEnd": "",
   "est": false
  }
 ],
 "checks": [
  {
   "id": "c1",
   "text": "1/8(금)까지 7명 여권 사진·정보 숙소에 제출 (체크인 1주일 전)",
   "done": false,
   "n": 0
  },
  {
   "id": "c2",
   "text": "1/14 밤 숙소 잡기 (예권·오수·예솔·승훈)",
   "done": false,
   "n": 1
  },
  {
   "id": "c3",
   "text": "1/17 체크아웃 후 1/18 02:00 출발까지 계획 (예권·오수)",
   "done": false,
   "n": 2
  },
  {
   "id": "c4",
   "text": "예솔·승훈·우기 나리타 도착·출발 시각 공유, 혁진 비행기 일정 공유",
   "done": false,
   "n": 3
  },
  {
   "id": "c7",
   "text": "예권·오수 1/18 02:00편 출발 공항 다시 확인 (나리타는 밤 12시까지 운항)",
   "done": false,
   "n": 4
  },
  {
   "id": "c5",
   "text": "NOBOROCK 아사쿠사 금요일 마감 시간 확인",
   "done": false,
   "n": 5
  },
  {
   "id": "c6",
   "text": "1/15 저녁, 1/16 점심·저녁 장소 정하기",
   "done": false,
   "n": 6
  }
 ]
};
