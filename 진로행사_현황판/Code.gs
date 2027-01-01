/**
 * 진로행사 담임용 현황판
 * - 학생: 행사별 구글폼으로 소감문 제출 (응답은 이 시트에 행사별 탭으로 쌓임)
 * - 담임: 웹페이지에서 접속코드를 넣고 자기 반만 조회 (보기 전용)
 * - 학번 5자리 = 학년(1) + 반(2) + 번호(2). 예) 10305 = 1학년 3반 5번
 */
var S = { ROSTER: '학생명단', EVENT: '행사', ATT: '참가현황', CODE: '담임코드' };
var HEAD = {
  '학생명단': ['학번', '이름', '비고'],
  '행사': ['행사명', '날짜', '대상학년', '참가방식', '마감일', '질문1', '질문2', '질문3', '질문4', '질문5',
    '학생용 폼 링크', '폼 편집 링크', '응답시트ID', '비고'],
  '참가현황': ['행사명', '학번', '참가상태', '비고'],
  '담임코드': ['학년', '반', '담임', '접속코드', '비고']
};
var DEFAULT_Q = [
  '이번 행사에서 가장 기억에 남는 내용은 무엇인가요?',
  '새롭게 알게 되거나 생각이 바뀐 점은 무엇인가요?',
  '나의 진로와 연결하여 앞으로 해 보고 싶은 일은 무엇인가요?'
];
var DEMO = '연습';
var MAX_FAIL = 7, LOCK_SEC = 15 * 60;

/* ───────── 메뉴 ───────── */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('진로행사')
    .addItem('① 처음 설정 (탭 만들기)', 'setup')
    .addItem('② 담임 접속코드 만들기', 'makeCodes')
    .addItem('③ 선택한 행사의 구글폼 만들기', 'makeForm')
    .addSeparator()
    .addItem('연습용 가상 자료 넣기', 'fillDemo')
    .addItem('연습용 가상 자료 지우기', 'clearDemo')
    .addToUi();
}

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(HEAD).forEach(function (name) {
    if (ss.getSheetByName(name)) return; // 이미 있으면 건드리지 않음
    var sh = ss.insertSheet(name), h = HEAD[name];
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#dbe8fb');
    sh.setFrozenRows(1);
    var text = function (col) { sh.getRange(2, h.indexOf(col) + 1, 999, 1).setNumberFormat('@'); };
    var pick = function (col, list) {
      sh.getRange(2, h.indexOf(col) + 1, 999, 1).setDataValidation(
        SpreadsheetApp.newDataValidation().requireValueInList(list, true).setAllowInvalid(false).build());
    };
    if (h.indexOf('학번') >= 0) text('학번');
    if (name === S.EVENT) { text('대상학년'); pick('참가방식', ['전원', '신청자만']); }
    if (name === S.ATT) pick('참가상태', ['참가', '결석', '미참가']);
    if (name === S.CODE) text('접속코드');
  });
  tell_('탭을 준비했습니다. [학생명단]에 학번과 이름을 붙여 넣어 주세요.');
}

/** 명단에 있는 반마다 코드 1개씩. 이미 있는 코드는 그대로 두고, 빈칸만 채운다. */
function makeCodes() {
  var n = makeCodes_('');
  tell_('접속코드를 ' + n + '개 만들었습니다. [담임코드] 탭에서 확인하세요.\n' +
    '코드를 바꾸려면 그 칸을 지우고 이 메뉴를 다시 누르면 됩니다.');
}

function makeCodes_(memo) {
  var sh = sheet_(S.CODE), t = table_(S.CODE), n = 0, have = {};
  var col = t.head.indexOf('접속코드') + 1;
  t.rows.forEach(function (r) {
    if (!str_(r['학년'])) return;
    have[str_(r['학년']) + '-' + str_(r['반'])] = true;
    if (!normCode_(r['접속코드'])) { sh.getRange(r._row, col).setNumberFormat('@').setValue(newCode_()); n++; }
  });
  var add = [];
  if (!Object.keys(have).some(function (k) { return k.indexOf('전체') === 0; })) add.push(['전체', '', '진로교사']);
  var seen = {};
  roster_().forEach(function (s) {
    var k = s.g + '-' + s.c;
    if (!have[k] && !seen[k]) { seen[k] = true; add.push([s.g, s.c, '']); }
  });
  add.forEach(function (a) {
    var o = { '학년': a[0], '반': a[1], '담임': a[2], '접속코드': newCode_(), '비고': memo };
    sh.appendRow(t.head.map(function (h) { return o[h] === undefined ? '' : o[h]; }));
    n++;
  });
  return n;
}

/** [행사] 탭에서 행 하나를 선택하고 실행 */
function makeForm() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getActiveSheet();
  if (sh.getName() !== S.EVENT) return tell_('[행사] 탭에서 폼을 만들 행사의 줄을 먼저 클릭해 주세요.');
  var row = sh.getActiveCell().getRow(), t = table_(S.EVENT);
  var r = t.rows.filter(function (x) { return x._row === row; })[0];
  if (!r || !str_(r['행사명'])) return tell_('행사명이 적힌 줄을 클릭해 주세요.');
  var name = str_(r['행사명']), grades = grades_(r['대상학년']);
  if (!grades.length) return tell_('대상학년을 적어 주세요. 예) 1 또는 1,2 또는 전체');
  if (str_(r['응답시트ID'])) return tell_('이미 구글폼이 있는 행사입니다.');
  if (['날짜', '마감일'].some(function (k) { return str_(r[k]) && !day_(r[k]); }))
    return tell_('날짜와 마감일은 2027-04-15 처럼 적어 주세요.');
  var dup = t.rows.some(function (x) {
    return x._row !== row && str_(x['행사명']) === name &&
      grades_(x['대상학년']).some(function (g) { return grades.indexOf(g) >= 0; });
  });
  if (dup) return tell_('같은 학년에 같은 이름의 행사가 있습니다. 행사명을 다르게 적어 주세요.');

  var qs = [1, 2, 3, 4, 5].map(function (i) { return str_(r['질문' + i]); }).filter(String);
  if (!qs.length) qs = DEFAULT_Q;

  var form = FormApp.create(name + ' 소감문');
  form.setDescription('학번 5자리와 이름을 정확히 적어 주세요. 다시 제출하면 마지막에 낸 것이 반영됩니다.\n' +
    '제출한 내용은 담임 선생님과 진로 선생님이 진로지도 자료로 봅니다.');
  form.addTextItem().setTitle('학번').setHelpText('예) 1학년 3반 5번 → 10305').setRequired(true)
    .setValidation(FormApp.createTextValidation().setHelpText('학번 5자리를 숫자로 적어 주세요.')
      .requireTextMatchesPattern('^[' + grades.join('') + '][0-9]{4}$').build());
  form.addTextItem().setTitle('이름').setRequired(true);
  qs.forEach(function (q) { form.addParagraphTextItem().setTitle(q).setRequired(true); });
  try { form.setRequireLogin(false); } catch (e) { /* 개인 구글계정에는 없는 설정 */ }

  var before = ss.getSheets().map(function (x) { return x.getSheetId(); });
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  var made = null;
  for (var i = 0; i < 10 && !made; i++) {
    SpreadsheetApp.flush();
    made = SpreadsheetApp.openById(ss.getId()).getSheets().filter(function (x) {
      return before.indexOf(x.getSheetId()) < 0;
    })[0];
    if (!made) Utilities.sleep(1000);
  }
  if (!made) return tell_('응답 탭을 찾지 못했습니다. 드라이브에서 방금 만든 폼을 지우고 다시 시도해 주세요.');

  var put = function (col, v) { sh.getRange(row, t.head.indexOf(col) + 1).setValue(v); };
  put('응답시트ID', made.getSheetId());
  put('폼 편집 링크', form.getEditUrl());
  put('학생용 폼 링크', form.getPublishedUrl());
  if (!str_(r['참가방식'])) put('참가방식', '전원');
  // 2026년부터 새 폼은 '게시'해야 응답을 받을 수 있다
  var warn = '';
  try { form.setPublished(true); } catch (e) {
    warn = '\n\n※ 폼을 자동으로 게시하지 못했습니다. 폼 편집 화면에서 [게시]를 눌러 주세요.';
  }
  tell_('구글폼을 만들었습니다. [학생용 폼 링크]를 학생들에게 안내해 주세요.\n' +
    '안내 전에 로그인하지 않은 창에서 한 번 열어 보세요.' + warn);
}

/* ───────── 웹페이지 ───────── */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('진로행사 현황판')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * 화면에서 부르는 유일한 함수. 담임 코드면 보낸 학년·반 값은 무시하고 자기 반만 준다.
 * 진로교사('전체') 코드면 학년 요약 또는 지정한 반을 준다.
 */
function getDashboard(code, grade, cls) {
  var me = login_(code);
  if (me.error) return me;
  if (!me.admin) {
    var d = loadGrade_(me.g);
    return { admin: false, view: classView_(d, me.g, me.c), teacher: me.name, now: now_() };
  }
  var all = roster_(), gs = uniq_(all.map(function (s) { return s.g; }));
  var g = gs.indexOf(Number(grade)) >= 0 ? Number(grade) : gs[0];
  if (!g) return { error: '학생명단이 비어 있습니다.' };
  var data = loadGrade_(g), c = Number(cls);
  var out = { admin: true, teacher: me.name, grades: gs, grade: g, now: now_() };
  if (c && data.classes.indexOf(c) >= 0) { out.view = classView_(data, g, c); return out; }
  out.overview = data.classes.map(function (k) {
    var v = classView_(data, g, k);
    return { c: k, students: v.students.length, events: v.events, missing: v.missing, done: v.done, due: v.due };
  });
  out.unknown = data.unknown;
  return out;
}

function login_(code) {
  var cache = CacheService.getScriptCache();
  var key = 'fail_' + (Session.getTemporaryActiveUserKey() || 'none');
  var fails = Number(cache.get(key) || 0);
  if (fails >= MAX_FAIL) return { error: '코드를 여러 번 잘못 입력했습니다. 15분 뒤에 다시 시도해 주세요.' };
  var c = normCode_(code);
  var hit = c.length >= 8 && table_(S.CODE).rows.filter(function (r) { return normCode_(r['접속코드']) === c; })[0];
  if (!hit) {
    cache.put(key, String(fails + 1), LOCK_SEC);
    return { error: '접속코드가 맞지 않습니다. 다시 확인해 주세요.' };
  }
  cache.remove(key);
  if (str_(hit['학년']) === '전체') return { admin: true, name: str_(hit['담임']) };
  var g = Number(hit['학년']), k = Number(hit['반']);
  if (!g || !k) return { error: '담임코드 탭의 학년·반을 확인해 주세요.' };
  return { admin: false, g: g, c: k, name: str_(hit['담임']) };
}

/** 한 학년의 명단·행사·참가·응답을 한 번에 읽는다. */
function loadGrade_(g) {
  var students = roster_().filter(function (s) { return s.g === g; });
  var byId = {};
  students.forEach(function (s) { byId[s.id] = s; });
  var att = {};
  table_(S.ATT).rows.forEach(function (r) {
    att[str_(r['행사명']) + '|' + str_(r['학번'])] = str_(r['참가상태']);
  });
  var sheets = {};
  SpreadsheetApp.getActiveSpreadsheet().getSheets().forEach(function (x) { sheets[x.getSheetId()] = x; });
  var unknown = [];
  var events = table_(S.EVENT).rows.filter(function (r) {
    return str_(r['행사명']) && grades_(r['대상학년']).indexOf(g) >= 0;
  }).map(function (r) {
    var e = {
      name: str_(r['행사명']), date: day_(r['날짜']), due: day_(r['마감일']),
      all: str_(r['참가방식']) !== '신청자만', form: false, res: {}
    };
    var sh = str_(r['응답시트ID']) && sheets[str_(r['응답시트ID'])];
    if (sh) { e.form = true; readResponses_(sh, e, g, byId, unknown); }
    return e;
  }).sort(function (a, b) { return (a.date || '9999') < (b.date || '9999') ? -1 : 1; });
  return {
    students: students, events: events, att: att, unknown: unknown,
    classes: uniq_(students.map(function (s) { return s.c; }))
  };
}

function readResponses_(sh, e, g, byId, unknown) {
  var v = sh.getDataRange().getValues(), h = v[0].map(str_);
  var iId = h.indexOf('학번'), iName = h.indexOf('이름');
  if (iId < 0 || iName < 0) return;
  var skip = { 0: 1 };
  skip[iId] = skip[iName] = 1;
  for (var i = 1; i < v.length; i++) {
    var id = str_(v[i][iId]), nm = str_(v[i][iName]);
    if (!id || Number(id.charAt(0)) !== g) continue;
    var s = byId[id];
    // 학번과 이름이 명단과 다르면 다른 학생 기록에 섞이지 않게 따로 모은다
    if (!s || s.name.replace(/\s/g, '') !== nm.replace(/\s/g, '')) {
      unknown.push({ id: id, name: nm, event: e.name, c: Number(id.substr(1, 2)) });
      continue;
    }
    var old = e.res[id];
    e.res[id] = {
      day: day_(v[i][0]), time: time_(v[i][0]), n: old ? old.n + 1 : 1,
      first: old ? old.first : day_(v[i][0]),
      qa: h.map(function (q, j) { return skip[j] || !q || /이메일/.test(q) ? null : [q, str_(v[i][j])]; }).filter(Boolean)
    };
  }
}

/**
 * 칸 하나의 상태. a=참가(참가/결석/미참가/예정), s=소감문(제출/늦은 제출/제출 전/미제출/'')
 * 참가현황에 적힌 것이 우선이고, 없으면 '전원' 행사는 참가, '신청자만' 행사는 미참가로 본다.
 */
function cell_(e, id, att, today) {
  var a = att[e.name + '|' + id] || (e.all ? '참가' : '미참가');
  if (a === '참가' && e.date && e.date > today) a = '예정';
  var r = e.res[id], s = '';
  if (r) s = e.due && r.first > e.due ? '늦은 제출' : '제출';
  else if (a === '참가' && e.form) s = e.due && today > e.due ? '미제출' : '제출 전';
  return { a: a, s: s, r: r ? { time: r.time, n: r.n, qa: r.qa } : null };
}

function classView_(d, g, c) {
  var today = day_(new Date()), done = 0, due = 0, missing = 0;
  var evs = d.events.map(function (e) {
    return { name: e.name, date: e.date, due: e.due, form: e.form, open: !(e.due && today > e.due), join: 0, done: 0, todo: [] };
  });
  var students = d.students.filter(function (s) { return s.c === c; }).map(function (s) {
    var cells = d.events.map(function (e, i) {
      var x = cell_(e, s.id, d.att, today);
      if (x.a === '참가') evs[i].join++;
      // 제출률 = 참가한 학생 중 낸 학생 (결석·미참가·예정은 계산에서 뺌)
      if (x.a === '참가' && e.form) {
        due++;
        if (x.r) { done++; evs[i].done++; } else { evs[i].todo.push(s.n + '번 ' + s.name); }
        if (x.s === '미제출') missing++;
      }
      return x;
    });
    return { n: s.n, name: s.name, cells: cells };
  });
  return {
    g: g, c: c, events: evs, students: students, done: done, due: due, missing: missing,
    unknown: d.unknown.filter(function (u) { return u.c === c; })
  };
}

/* ───────── 공통 ───────── */
function sheet_(name) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error('[' + name + '] 탭이 없습니다. 메뉴 진로행사 → ① 처음 설정을 먼저 눌러 주세요.');
  return sh;
}
function table_(name) {
  var v = sheet_(name).getDataRange().getValues(), h = v[0].map(str_);
  return {
    head: h, rows: v.slice(1).map(function (r, i) {
      var o = { _row: i + 2 };
      h.forEach(function (k, j) { if (k) o[k] = r[j]; });
      return o;
    })
  };
}
function roster_() {
  return table_(S.ROSTER).rows.map(function (r) {
    var id = str_(r['학번']);
    return { id: id, name: str_(r['이름']), g: Number(id.charAt(0)), c: Number(id.substr(1, 2)), n: Number(id.substr(3, 2)) };
  }).filter(function (s) { return /^[1-3]\d{4}$/.test(s.id) && s.name; })
    .sort(function (a, b) { return a.id < b.id ? -1 : 1; });
}
function grades_(v) {
  var t = str_(v);
  return t === '전체' ? [1, 2, 3] : uniq_((t.match(/[1-3]/g) || []).map(Number));
}
function str_(v) { return v === null || v === undefined ? '' : String(v).trim(); }
function uniq_(a) {
  return a.filter(function (x, i) { return a.indexOf(x) === i; }).sort(function (x, y) { return x - y; });
}
function isDate_(v) { return Object.prototype.toString.call(v) === '[object Date]'; }
function tz_() { return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(); }
function day_(v) {
  if (isDate_(v)) return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
  var m = str_(v).match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : '';
}
function time_(v) { return isDate_(v) ? Utilities.formatDate(v, tz_(), 'M월 d일 HH:mm') : str_(v); }
function now_() { return Utilities.formatDate(new Date(), tz_(), 'M월 d일 HH:mm'); }
function normCode_(v) { return str_(v).toUpperCase().replace(/[^A-Z0-9]/g, ''); }
/** 헷갈리는 글자(0,O,1,I)를 뺀 8자리 */
function newCode_() {
  var abc = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789', u = Utilities.getUuid().replace(/-/g, ''), out = '';
  [0, 2, 4, 6, 20, 22, 24, 26].forEach(function (p) { out += abc.charAt(parseInt(u.substr(p, 2), 16) % 32); });
  return out.substr(0, 4) + '-' + out.substr(4);
}
function tell_(msg) { SpreadsheetApp.getUi().alert(msg); }

/* ───────── 연습용 가상 자료 (실제 학생 아님) ───────── */
function fillDemo() {
  setupQuiet_();
  if (roster_().length) return tell_('학생명단에 이미 자료가 있어 넣지 않았습니다. 빈 시트에서만 쓸 수 있습니다.');
  fillDemo_();
  tell_('가상 학생 750명과 행사 자료를 넣었습니다. [담임코드] 탭의 코드로 웹페이지를 시험해 보세요.');
}
function setupQuiet_() {
  Object.keys(HEAD).forEach(sheet_); // 탭이 없으면 안내 오류
}
function fillDemo_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var seed = 7, rnd = function () { seed = (seed * 16807) % 2147483647; return seed / 2147483647; };
  var of = function (a) { return a[Math.floor(rnd() * a.length)]; };
  var L = '김이박최정강조윤장임한오서신권황안송류홍'.split('');
  var A = '가나다도라마보소시아예유주지채태하현'.split(''), B = '온별솔람슬빛결늘봄찬담율'.split('');
  var st = [];
  for (var g = 1; g <= 3; g++) for (var c = 1; c <= 10; c++) for (var n = 1; n <= 25; n++)
    st.push([String(g * 10000 + c * 100 + n), of(L) + of(A) + of(B), DEMO]);
  var put = function (name, rows) {
    if (!rows.length) return;
    var sh = sheet_(name), from = sh.getLastRow() + 1;
    sh.getRange(from, 1, rows.length, rows[0].length).setValues(rows);
  };
  put(S.ROSTER, st);

  var D = 86400000, now = new Date().getTime(), at = function (d) { return new Date(now + d * D); };
  // 이름, 행사일, 학년, 방식, 마감일, 제출 비율
  var ev = [
    ['직업인 특강', -40, '전체', '전원', -33, 0.93], ['전공 탐색의 날', -12, '1', '전원', -5, 0.84],
    ['대학 탐방', -10, '2', '신청자만', -3, 0.8], ['모의 면접 캠프', -9, '3', '신청자만', -2, 0.88],
    ['진로 체험의 날', -2, '전체', '전원', 5, 0.55], ['진로 독서 토론', 14, '1,2', '신청자만', 21, 0]
  ];
  var ans = [
    ['현직자가 하루 일과를 시간대별로 보여 준 부분이 기억에 남는다.', '같은 직업이라도 일하는 곳에 따라 하는 일이 다르다는 것을 알았다.', '관심 직업을 가진 분께 질문할 내용을 정리해 보고 싶다.'],
    ['조별로 문제를 풀어 보며 역할을 나눈 활동이 좋았다.', '전공 이름만 보고 생각했던 것과 실제로 배우는 내용이 달랐다.', '관련 과목의 교과서를 먼저 살펴보고 탐구 주제를 정하려고 한다.'],
    ['실패했던 경험을 솔직하게 들려준 이야기가 인상 깊었다.', '진로는 한 번에 정해지는 것이 아니라 바뀔 수 있다는 점을 알게 되었다.', '이번 학기에 관련 책을 한 권 읽고 기록을 남기고 싶다.']
  ];
  var att = [], evRows = [];
  ev.forEach(function (e, k) {
    var gs = grades_(e[2]), rows = [['타임스탬프', '학번', '이름'].concat(DEFAULT_Q)];
    st.forEach(function (s) {
      if (gs.indexOf(Number(s[0].charAt(0))) < 0) return;
      var x = rnd(), join = e[3] === '전원';
      if (join && x < 0.03) { att.push([e[0], s[0], '결석', DEMO]); join = false; }
      else if (!join && x < 0.35) { att.push([e[0], s[0], '참가', DEMO]); join = true; }
      if (!join || rnd() > e[5]) return;
      var t = rnd() < 0.05 ? e[4] + 1 : e[1] + rnd() * Math.min(6, -e[1]);
      rows.push([at(Math.min(t, -0.01)), s[0], s[1]].concat(of(ans)));
    });
    if (k === 1) rows.push([at(-8), '10399', st[55][1]].concat(ans[0])); // 학번을 잘못 적은 예
    var sh = ss.insertSheet(DEMO + '응답' + (k + 1));
    sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
    var o = { '행사명': e[0], '날짜': at(e[1]), '대상학년': e[2], '참가방식': e[3], '마감일': at(e[4]), '응답시트ID': sh.getSheetId(), '비고': DEMO };
    evRows.push(HEAD[S.EVENT].map(function (h) { return o[h] === undefined ? '' : o[h]; }));
  });
  put(S.EVENT, evRows);
  put(S.ATT, att);
  makeCodes_(DEMO);
}
/** 비고가 '연습'인 줄과 연습응답 탭만 지운다. 직접 넣은 자료는 남는다. */
function clearDemo() {
  var ui = SpreadsheetApp.getUi();
  if (ui.alert('비고가 "연습"인 가상 자료를 모두 지울까요?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  clearDemo_();
  tell_('연습용 자료를 지웠습니다.');
}
function clearDemo_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(HEAD).forEach(function (name) {
    var sh = sheet_(name), rows = table_(name).rows, i = rows.length - 1;
    while (i >= 0) { // 이어진 줄은 한 번에 삭제
      if (str_(rows[i]['비고']) !== DEMO) { i--; continue; }
      var end = i;
      while (i >= 0 && str_(rows[i]['비고']) === DEMO) i--;
      // 고정 행만 남기고 모두 지울 수는 없으므로 빈 줄을 먼저 하나 확보
      if (sh.getMaxRows() - (end - i) <= 1) sh.insertRowAfter(sh.getMaxRows());
      sh.deleteRows(rows[i + 1]._row, end - i);
    }
  });
  ss.getSheets().forEach(function (x) { if (/^연습응답\d+$/.test(x.getName())) ss.deleteSheet(x); });
}
