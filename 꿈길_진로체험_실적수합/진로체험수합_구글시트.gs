/**
 * @OnlyCurrentDoc
 */

/* =====================================================================
 *  진로체험 활동 실적 수합 시트 (꿈길 등록용) — Google Apps Script
 * ---------------------------------------------------------------------
 *  [처음 한 번만]
 *   1) 새 구글 시트 열기 (주소창에 sheets.new 입력)
 *   2) 메뉴 [확장 프로그램] → [Apps Script]
 *   3) 편집기 안의 기존 내용을 모두 지우고 이 코드 전체를 붙여넣기 → 저장(디스크 아이콘)
 *   4) 위쪽 함수 선택 칸이 'setupSheets'인지 확인 → [▶ 실행]
 *   5) 권한 요청 → 내 계정 선택 → [고급] → [... (안전하지 않음)으로 이동] → [허용]
 *   → 시트에 [안내문] [2025] [2026] 탭이 만들어집니다. (30초~1분)
 *
 *  [그다음부터] 시트 위쪽 메뉴 [📋 진로부 메뉴]
 *   · 꿈길 업로드용 탭 만들기 : 마감 후, 꿈길 대량등록 양식에 붙여넣을 표를 자동 정리
 *   · 입력된 줄 실수 방지 보호 : 이미 입력을 마친 줄에 '경고' 보호를 한꺼번에 걸기
 *   · 꿈길 최종보고 탭 만들기 : 꿈길에서 내려받은 '항목별 등록자료'를 [파일→가져오기]로 넣은 뒤
 *                              누르면 중복 확인·유형별 집계가 담긴 '○○○○ 최종보고' 탭 생성
 *   · 새 학년도 입력 탭 추가 : 내년(2027 …) 입력 탭 추가 + 안내문 학년도 변경
 *                              + 지난 학년도 탭 잠금
 * ===================================================================== */

// ===== 학교 설정: 필요하면 '' 안의 글자만 고치세요 =====
const CONFIG = {
  SCHOOL_NAME: '안산강서고등학교',
  CONTACT: '진로진학부 진로전담교사',
  YEAR: 2026,                             // 올해 수합할 학년도
  DEADLINE: '2026. 12. 11.(금)',          // 학교 안 입력 마감일 (안내문에 표시)
  OFFICIAL_DEADLINE: '2026. 12. 31.(목)', // 꿈길 실적보고 전송 기한 (교육지원청 공문)
  INPUT_ROWS: 300,                        // 입력 칸(줄) 수
};

// ===== 여기부터는 고치지 않아도 됩니다 =====
const GUIDE_NAME = '안내문';
const HEADER_ROW = 3;    // 머리글 줄 (꿈길 대량등록 양식과 같은 위치)
const FIRST_ROW = 4;     // 입력 시작 줄
const GG_COLS = 17;      // A~Q: 꿈길 대량등록 양식 열
const ALL_COLS = 23;     // A~W: + 학교 확인용 열
const COL_GGOOMGIL = 18; // R: 꿈길 신청 여부
const COL_CHECK = 23;    // W: 꿈길 등록 확인(진로부)
const GUARD_TAG = '입력 완료 줄'; // 실수 방지(경고) 보호 이름

// 꿈길 대량등록 양식(체험활동 결과등록, 고등학교용, 2025·2026 양식 동일)의 선택 목록과 같습니다.
const LISTS = {
  place: ['공공기관/공기업', '민간기업', '청소년/시민단체', '학교/대학교', '개인사업장'],
  type: ['현장직업체험형', '직업실무체험형', '현장견학형', '학과체험형', '캠프형', '강연형', '대화형'],
  term: ['학기중', '중간고사기간', '기말고사기간', '여름방학기간', '겨울방학기간'],
  inout: ['교내', '교외'],
  sat: ['매우만족', '만족', '보통', '불만족', '매우불만족'],
  safe: ['매우안전', '안전', '보통', '위험', '매우위험'],
  online: ['온라인 진로체험', '오프라인 진로체험', '혼합형 진로체험'],
  ggoomgil: ['꿈길 외', '꿈길 신청'],
};

const GGOOMGIL_HEADERS = ['학년도', '체험처명', '체험처유형', '체험프로그램명', '진로체험유형', '체험일',
  '체험인원', '체험활동시간', '사전ㆍ사후교육시간', '참여직업인수', '체험시기', '교내외 구분',
  '만족도', '안전도', '만족도내용', '지역', '온/오프라인'];

const COLOR = {
  navy: '#1F4E79', sky: '#DDEBF7', yellow: '#FFE699', paleYellow: '#FFF2CC', green: '#E2EFDA',
  grey: '#F3F3F3', line: '#BFBFBF', pink: '#F4CCCC', red: '#C00000', sub: '#666666', orange: '#C55A11',
};


/* ---------------------------------------------------------------------
 *  ① 처음 설치: [안내문] [2025] [2026] 탭 만들기
 * ------------------------------------------------------------------- */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const st = getSettings_();

  buildArchiveSheet_(ss, 2025, DATA_2025);

  let made = false;
  if (!ss.getSheetByName(String(st.year))) {
    buildInputSheet_(ss, st.year);
    made = true;
  }
  buildGuideSheet_(ss, st);
  removeBlankDefaultSheets_(ss);
  orderSheets_(ss);

  try {
    if (/^(제목 없는 스프레드시트|Untitled spreadsheet)$/.test(ss.getName())) {
      ss.rename('진로체험 활동 실적 수합 (꿈길 등록용)');
    }
  } catch (err) { /* 이름 바꾸기가 안 되어도 괜찮습니다 */ }

  ss.setActiveSheet(ss.getSheetByName(GUIDE_NAME));
  try { onOpen(); } catch (err) { /* 시트를 새로고침하면 메뉴가 나타납니다 */ }
  ss.toast(made
    ? `[${GUIDE_NAME}] [2025] [${st.year}] 탭을 만들었습니다.`
    : `[${st.year}] 탭은 이미 있어 그대로 두고, 안내문과 2025 탭만 다시 만들었습니다.`,
    '설치 완료', 10);
}


/* ---------------------------------------------------------------------
 *  시트를 열 때 메뉴 추가
 * ------------------------------------------------------------------- */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('📋 진로부 메뉴')
    .addItem('꿈길 업로드용 탭 만들기', 'prepareUpload')
    .addItem('입력된 줄 실수 방지 보호', 'protectFilledRows')
    .addItem('꿈길 최종보고 탭 만들기', 'buildFinalReport')
    .addSeparator()
    .addItem('새 학년도 입력 탭 추가', 'startNewYear')
    .addToUi();
}


/* ---------------------------------------------------------------------
 *  입력할 때마다: 학년도 자동 입력 + 붙여넣기로 지워진 입력 규칙 복구
 * ------------------------------------------------------------------- */
function onEdit(e) {
  if (!e || !e.range) return;
  const sh = e.range.getSheet();
  if (!isInputSheet_(sh)) return;

  const r0 = Math.max(e.range.getRow(), FIRST_ROW);
  const r1 = Math.min(e.range.getLastRow(), sh.getMaxRows());
  if (r1 < r0) return;
  const n = r1 - r0 + 1;
  const year = Number(sh.getName());
  const onlyColA = e.range.getColumn() === 1 && e.range.getLastColumn() === 1;

  // 1) 학년도(A열) 자동 입력 / 줄을 비우면 학년도도 지우기
  const vals = sh.getRange(r0, 1, n, ALL_COLS - 1).getValues(); // A~V
  let changed = false;
  const colA = vals.map(function (row) {
    const has = row.slice(1).some(function (v) { return v !== '' && v !== null; });
    if (has && row[0] === '') { changed = true; return [year]; }
    if (!has && row[0] !== '' && !onlyColA) { changed = true; return ['']; }
    return [row[0]];
  });
  if (changed) sh.getRange(r0, 1, n, 1).setValues(colA);

  // 2) 그냥 붙여넣기(Ctrl+V)로 ▼목록·숫자 규칙이 지워졌으면 다시 걸기
  const cols = colsFor_(year);
  const dvs = sh.getRange(r0, 1, n, ALL_COLS).getDataValidations();
  cols.forEach(function (c, i) {
    if (i + 1 === COL_CHECK || !hasRule_(c)) return;
    const broken = dvs.some(function (row) { return !row[i]; });
    if (!broken) return;
    try { sh.getRange(r0, i + 1, n, 1).setDataValidation(buildRule_(c, i + 1, r0, year)); } catch (err) { /* 잠긴 칸 */ }
  });
  try { sh.getRange(r0, 6, n, 5).setNumberFormat('0'); } catch (err) { /* 잠긴 칸 */ }

  // 3) 필수 칸을 다 채운 줄은 '경고' 보호 → 고치거나 지우려 하면 확인 창이 뜸
  try { guardRows_(sh, r0, n); } catch (err) { /* 보호를 못 걸어도 입력에는 문제 없음 */ }
}


/* ---------------------------------------------------------------------
 *  (진로부 메뉴) 이미 입력된 줄에 실수 방지 보호를 한꺼번에 걸기
 * ------------------------------------------------------------------- */
function protectFilledRows() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const active = ss.getActiveSheet();
  const year = isInputSheet_(active) ? Number(active.getName()) : getSettings_().year;
  const sh = ss.getSheetByName(String(year));
  if (!sh || !isInputSheet_(sh)) { notify_(`[${year}] 입력 탭을 찾을 수 없습니다.`); return; }
  const last = sh.getLastRow();
  if (last < FIRST_ROW) { notify_('아직 입력된 줄이 없습니다.'); return; }
  const res = guardRows_(sh, FIRST_ROW, last - FIRST_ROW + 1);
  notify_([
    `[${year}] 탭에서 필수 칸을 다 채운 ${res.total}줄이 보호되어 있습니다. (이번에 새로 ${res.added}줄)`,
    '',
    '• 보호된 줄을 고치거나 지우려 하면 누구에게나 확인 창이 뜹니다.',
    '• 자기가 입력한 줄이면 [확인]을 눌러 고칠 수 있습니다.',
    '• 앞으로 새로 다 채워지는 줄은 자동으로 보호됩니다.',
  ].join('\n'), '실수 방지 보호');
}

/** r0부터 rows줄을 살펴, 필수 칸이 다 찬 줄은 경고 보호를 걸고 비워진 줄은 보호를 풉니다 */
function guardRows_(sh, r0, rows) {
  const year = Number(sh.getName());
  const need = colsFor_(year).map(function (c, i) { return c.req && c.type !== 'year' ? i : -1; })
    .filter(function (i) { return i >= 0; });
  const width = ALL_COLS - 1; // A~V (W 꿈길 등록 확인 열은 이미 진로부 전용)
  const vals = sh.getRange(r0, 1, rows, width).getValues();
  const filled = function (v) { return v !== '' && v !== null; };
  const state = vals.map(function (row) {
    if (need.every(function (i) { return filled(row[i]); })) return 'done';
    return row.slice(1).some(filled) ? 'typing' : 'empty';
  });
  const res = { added: 0, removed: 0, total: 0 };
  if (!state.some(function (s) { return s !== 'typing'; })) return res;

  const guardByRow = {};
  sh.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(function (p) {
    if (p.getDescription().indexOf(GUARD_TAG) === 0) guardByRow[p.getRange().getRow()] = p;
  });
  state.forEach(function (s, i) {
    const r = r0 + i;
    if (s === 'done') {
      res.total++;
      if (!guardByRow[r]) {
        sh.getRange(r, 1, 1, width).protect()
          .setDescription(`${GUARD_TAG} (실수로 지우지 않도록 경고)`).setWarningOnly(true);
        res.added++;
      }
    } else if (s === 'empty' && guardByRow[r]) {
      try { guardByRow[r].remove(); res.removed++; } catch (err) { /* 그대로 둠 */ }
    }
  });
  return res;
}


/* ---------------------------------------------------------------------
 *  ② 마감 후: 꿈길 대량등록에 붙여넣을 '○○○○ 꿈길업로드' 탭 만들기
 * ------------------------------------------------------------------- */
function prepareUpload() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const active = ss.getActiveSheet();
  const year = isInputSheet_(active) ? Number(active.getName()) : getSettings_().year;
  const src = ss.getSheetByName(String(year));
  if (!src) { notify_(`[${year}] 탭을 찾을 수 없습니다.`); return; }

  const cols = colsFor_(year);
  const tz = ss.getSpreadsheetTimeZone();
  const width = Math.min(ALL_COLS, src.getMaxColumns());
  const lastRow = src.getLastRow();
  const raw = lastRow >= FIRST_ROW ? src.getRange(FIRST_ROW, 1, lastRow - FIRST_ROW + 1, width).getValues() : [];

  const upload = [];   // 꿈길 외 → 대량등록
  const matched = [];  // 꿈길 신청 → 꿈길에서 실시처리
  raw.forEach(function (row, i) {
    while (row.length < ALL_COLS) row.push('');
    const filled = row.slice(1, ALL_COLS - 1).some(function (v) { return v !== '' && v !== null; });
    if (!filled) return;
    const rec = row.slice(0, GG_COLS).map(function (v, c) { return normalize_(v, cols[c], tz); });
    rec[0] = year;
    if (String(row[COL_GGOOMGIL - 1]).trim() === '꿈길 신청') {
      matched.push([rec[5], rec[3], rec[6], row[18], row[19]]);
    } else {
      upload.push({ rec: rec, srcRow: FIRST_ROW + i });
    }
  });
  const byDate = function (a, b) { return (Number(a) || 0) - (Number(b) || 0); };
  upload.sort(function (a, b) { return byDate(a.rec[5], b.rec[5]) || a.srcRow - b.srcRow; });
  matched.sort(function (a, b) { return byDate(a[0], b[0]); });

  const name = `${year} 꿈길업로드`;
  const sh = recreateSheet_(ss, name);
  const nUp = upload.length;
  const nM = matched.length;
  const bodyRows = Math.max(nUp, nM, 1);
  fitGrid_(sh, HEADER_ROW + bodyRows, ALL_COLS);
  sh.getRange(1, 1, HEADER_ROW + bodyRows, ALL_COLS).setFontSize(10).setVerticalAlignment('middle');

  sh.getRange('A1').setValue(`체험활동 결과등록(고등학교용) — ${year}학년도 꿈길 대량등록 붙여넣기용`)
    .setFontSize(13).setFontWeight('bold').setFontColor(COLOR.navy);
  sh.getRange('A2').setValue(nUp
    ? `※ A${FIRST_ROW}:Q${FIRST_ROW + nUp - 1} 범위를 복사 → 꿈길 대량등록 엑셀 양식 4행(A4)에 '값만 붙여넣기'. 고칠 내용은 [${year}] 탭에서 고친 뒤 메뉴를 다시 실행하세요.`
    : '※ 꿈길 대량등록 대상(꿈길 외) 활동이 아직 없습니다.')
    .setFontSize(9).setFontColor(COLOR.red);
  sh.getRange(HEADER_ROW, 1, 1, GG_COLS).setValues([GGOOMGIL_HEADERS])
    .setFontWeight('bold').setBackground('#FFFF00').setHorizontalAlignment('center').setWrap(true);
  sh.setRowHeight(HEADER_ROW, 40);
  cols.slice(0, GG_COLS).forEach(function (c, i) { sh.setColumnWidth(i + 1, c.w); });

  let badRows = 0;
  if (nUp) {
    const values = [], bgs = [], notes = [];
    upload.forEach(function (u) {
      const bg = [], note = [];
      let bad = false;
      u.rec.forEach(function (v, c) {
        const p = c === 0 ? '' : problem_(v, cols[c], year);
        bg.push(p ? COLOR.pink : '#FFFFFF');
        note.push(p ? `${p}\n([${year}] 탭 ${u.srcRow}행)` : '');
        if (p) bad = true;
      });
      if (bad) badRows++;
      values.push(u.rec); bgs.push(bg); notes.push(note);
    });
    sh.getRange(FIRST_ROW, 1, nUp, GG_COLS).setValues(values).setBackgrounds(bgs).setNotes(notes);
    sh.getRange(FIRST_ROW, 6, nUp, 5).setNumberFormat('0');
    sh.getRange(HEADER_ROW, 1, nUp + 1, GG_COLS)
      .setBorder(true, true, true, true, true, true, COLOR.line, SpreadsheetApp.BorderStyle.SOLID);
  }

  // 오른쪽(S~W): 꿈길 신청(매칭) 건 목록
  sh.setColumnWidth(18, 30);
  [90, 220, 70, 100, 80].forEach(function (w, i) { sh.setColumnWidth(19 + i, w); });
  sh.getRange('S2').setValue(`꿈길 신청(매칭) ${nM}건 → 꿈길 [활동결과 관리]에서 실시처리·완료처리`)
    .setFontWeight('bold').setFontColor(COLOR.navy);
  sh.getRange(HEADER_ROW, 19, 1, 5).setValues([['체험일', '체험프로그램명', '체험인원', '담당 부서', '담당 교사']])
    .setFontWeight('bold').setBackground(COLOR.sky).setHorizontalAlignment('center');
  if (nM) {
    sh.getRange(FIRST_ROW, 19, nM, 5).setValues(matched);
    sh.getRange(FIRST_ROW, 19, nM, 1).setNumberFormat('0');
    sh.getRange(HEADER_ROW, 19, nM + 1, 5)
      .setBorder(true, true, true, true, true, true, COLOR.line, SpreadsheetApp.BorderStyle.SOLID);
  }

  sh.setFrozenRows(HEADER_ROW);
  sh.setTabColor('#6AA84F');
  orderSheets_(ss);
  ss.setActiveSheet(sh);

  notify_([
    `'${name}' 탭을 만들었습니다.`,
    '',
    `• 꿈길 대량등록 대상(꿈길 외): ${nUp}건` + (nUp ? `  → A${FIRST_ROW}:Q${FIRST_ROW + nUp - 1} 복사` : ''),
    `• 꿈길 신청(매칭): ${nM}건  → 꿈길에서 실시처리 (탭 오른쪽 목록)`,
    `• 확인이 필요한 줄: ${badRows}건` + (badRows ? '  → 분홍색 칸에 마우스를 올리면 이유가 보입니다' : ''),
  ].join('\n'), '꿈길 업로드용 정리 완료');
}


/* ---------------------------------------------------------------------
 *  ③ 매년: 새 학년도 입력 탭 추가
 * ------------------------------------------------------------------- */
function startNewYear() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const years = yearSheets_(ss).map(function (s) { return Number(s.getName()); });
  const suggest = (years.length ? Math.max.apply(null, years) : CONFIG.YEAR - 1) + 1;

  const r1 = ui.prompt('새 학년도 입력 탭 추가', `만들 학년도를 숫자 4자리로 입력하세요.\n(비워 두면 ${suggest})`, ui.ButtonSet.OK_CANCEL);
  if (r1.getSelectedButton() !== ui.Button.OK) return;
  const year = Number(r1.getResponseText().trim() || suggest);
  if (!(year >= 2000 && year <= 2100) || year !== Math.floor(year)) {
    ui.alert('학년도는 2027처럼 숫자 4자리로 입력하세요.');
    return;
  }
  if (ss.getSheetByName(String(year))) {
    ui.alert(`[${year}] 탭이 이미 있습니다.`);
    return;
  }

  const r2 = ui.prompt('학교 안 입력 마감일', `안내문에 표시할 마감일을 입력하세요.\n예) ${year}. 12. 11.(금)`, ui.ButtonSet.OK_CANCEL);
  if (r2.getSelectedButton() !== ui.Button.OK) return;
  const r3 = ui.prompt('꿈길 실적보고 기한 (공문)', '공문의 전송 기한을 알면 입력하세요. 모르면 비워 두세요.\n예) 2027. 12. 31.(금)', ui.ButtonSet.OK_CANCEL);
  if (r3.getSelectedButton() !== ui.Button.OK) return;

  const st = {
    year: year,
    deadline: r2.getResponseText().trim() || `${year}. 12. 중순`,
    official: r3.getResponseText().trim(),
  };
  saveSettings_(st);

  yearSheets_(ss).forEach(function (s) {
    if (Number(s.getName()) < year) lockSheet_(s, `${s.getName()}학년도 자료 (보기 전용)`);
  });
  buildInputSheet_(ss, year);
  buildGuideSheet_(ss, st);
  orderSheets_(ss);
  ss.setActiveSheet(ss.getSheetByName(GUIDE_NAME));

  ui.alert('새 학년도 준비 완료',
    `[${year}] 입력 탭을 만들고 안내문을 ${year}학년도로 바꿨습니다.\n지난 학년도 탭은 보기 전용으로 잠갔습니다.\n\n시트 공유 링크는 그대로이니 선생님들께 다시 안내만 하시면 됩니다.`,
    ui.ButtonSet.OK);
}


/* ---------------------------------------------------------------------
 *  ④ 꿈길 등록을 마친 뒤: 꿈길에서 내려받은 '항목별 등록자료'로 최종보고 탭 만들기
 *     (파일 → 가져오기 → 업로드 → '새 시트 삽입'으로 넣은 탭을 찾아 씁니다)
 * ------------------------------------------------------------------- */
const KG = {
  year: '보고년도', kind: '결과유형', place: '체험처명', placeType: '체험처유형', program: '체험프로그램명',
  type: '체험유형', date: '체험일', people: '체험결과인원', hours: '체험활동시간', prepost: '사전사후교육시간',
  total: '총체험시간', mentors: '참여직업인수', online: '온오프라인유형', inout: '교내외구분',
};

function buildFinalReport() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const src = findKkumgilSheet_(ss);
  if (!src) {
    notify_([
      '꿈길에서 내려받은 등록자료 탭을 찾지 못했습니다. 아래 순서로 넣은 뒤 다시 눌러 주세요.',
      '',
      '1. 꿈길 [진로교육 실적보고]에서 항목별 등록자료(엑셀)를 내려받기',
      '2. 이 시트 메뉴 [파일] → [가져오기] → [업로드]에서 그 파일 선택',
      "3. 가져오기 위치: '새 시트 삽입' → [데이터 가져오기]",
      '4. [진로부 메뉴] → [꿈길 최종보고 탭 만들기]',
    ].join('\n'), '꿈길 등록자료가 필요합니다');
    return;
  }

  const tz = ss.getSpreadsheetTimeZone();
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const values = src.getDataRange().getValues();
  const head = values[0].map(function (v) { return String(v).trim(); });
  const at = {};
  Object.keys(KG).forEach(function (k) { at[k] = head.indexOf(KG[k]); });
  const get = function (row, k) { return at[k] >= 0 ? row[at[k]] : ''; };
  const txt = function (v) { return v === null || v === undefined ? '' : String(v).trim(); };
  const num = function (v) {
    if (typeof v === 'number') return v;
    const s = txt(v).replace(/,/g, '');
    return s !== '' && !isNaN(Number(s)) ? Number(s) : 0;
  };

  const recs = values.slice(1)
    .filter(function (row) { return row.some(function (v) { return txt(v) !== ''; }); })
    .map(function (row) {
      const kind = txt(get(row, 'kind'));
      return {
        key: row.map(function (v) { return v instanceof Date ? v.getTime() : txt(v); }).join('\u0001'),
        year: Number(txt(get(row, 'year')).replace(/\D/g, '')) || 0,
        date: dateText_(get(row, 'date'), tz),
        type: txt(get(row, 'type')),
        kind: kind === '꿈길신청' ? '꿈길 신청' : (kind === '오프라인' ? '꿈길 외' : kind),
        inout: txt(get(row, 'inout')),
        people: num(get(row, 'people')), hours: num(get(row, 'hours')), prepost: num(get(row, 'prepost')),
        total: at.total >= 0 ? num(get(row, 'total')) : num(get(row, 'hours')) + num(get(row, 'prepost')),
        mentors: num(get(row, 'mentors')),
        program: txt(get(row, 'program')), place: txt(get(row, 'place')), placeType: txt(get(row, 'placeType')),
        online: txt(get(row, 'online')),
      };
    });
  if (!recs.length) { notify_(`[${src.getName()}] 탭에 등록 자료가 없습니다.`); return; }

  const yearCount = {};
  recs.forEach(function (r) { if (r.year) yearCount[r.year] = (yearCount[r.year] || 0) + 1; });
  const ys = Object.keys(yearCount).sort(function (a, b) { return yearCount[b] - yearCount[a]; });
  const year = ys.length ? Number(ys[0]) : getSettings_().year;

  recs.sort(function (a, b) {
    return a.date < b.date ? -1 : a.date > b.date ? 1 : a.program < b.program ? -1 : a.program > b.program ? 1 : 0;
  });
  const seen = {};
  let dup = 0, uniquePeople = 0;
  recs.forEach(function (r) {
    r.dup = !!seen[r.key];
    seen[r.key] = true;
    if (r.dup) dup++; else uniquePeople += r.people;
    r.note = r.date > today ? '아직 지나지 않은 날짜' : '';
  });

  // 원본 탭 정리: '○○○○ 꿈길자료(원본)'으로 이름을 바꾸고 잠금
  const rawName = `${year} 꿈길자료(원본)`;
  const oldRaw = ss.getSheetByName(rawName);
  if (oldRaw && oldRaw.getSheetId() !== src.getSheetId()) ss.deleteSheet(oldRaw);
  if (src.getName() !== rawName) src.setName(rawName);
  src.setTabColor('#999999');
  lockSheet_(src, `${year} 꿈길 등록자료 원본 (진로부 전용)`);

  // 다시 만들 때 직접 넣어 둔 학생 수는 그대로 옮깁니다
  const before = ss.getSheetByName(`${year} 최종보고`);
  const students = before && before.getMaxRows() >= FINAL_STUDENT_ROW ? before.getRange(FINAL_STUDENT_ROW, 4).getValue() : '';
  const sh = recreateSheet_(ss, `${year} 최종보고`);
  writeFinalReport_(sh, year, recs, dup, today, rawName, students);
  orderSheets_(ss);
  ss.setActiveSheet(sh);

  notify_([
    `'${year} 최종보고' 탭을 만들었습니다.`,
    '',
    `• 꿈길 등록자료: ${recs.length}줄`,
    dup ? `• 똑같은 내용이 두 번 이상 등록된 줄: ${dup}줄 → 빼고 계산하면 ${recs.length - dup}건` : '• 중복 등록된 줄은 없습니다.',
    `• 참여 학생 연인원${dup ? '(중복 제외)' : ''}: ${uniquePeople.toLocaleString()}명`,
    dup ? '\n※ 실적보고 전송 전에 꿈길 [활동결과 관리]에서 겹친 등록을 지우고, 다시 내려받아 이 메뉴를 한 번 더 누르세요.' : '',
  ].join('\n'), '최종보고 탭 완료');
}

/** 꿈길에서 내려받은 등록자료처럼 보이는 탭 찾기 (새로 가져온 탭을 먼저) */
function findKkumgilSheet_(ss) {
  const found = ss.getSheets().filter(function (s) {
    const name = s.getName();
    if (name === GUIDE_NAME || /^\d{4}$/.test(name) || / (최종보고|꿈길업로드)$/.test(name)) return false;
    if (s.getLastRow() < 2 || s.getLastColumn() < 3) return false;
    const head = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(function (v) { return String(v).trim(); });
    return head.indexOf(KG.program) >= 0 && head.indexOf(KG.date) >= 0 && head.indexOf(KG.people) >= 0;
  });
  const fresh = found.filter(function (s) { return !/꿈길자료\(원본\)$/.test(s.getName()); });
  return fresh[0] || found[0] || null;
}

function dateText_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  const d = String(v === null || v === undefined ? '' : v).replace(/\D/g, '');
  return d.length === 8 ? `${d.slice(0, 4)}-${d.slice(4, 6)}-${d.slice(6)}` : String(v || '').trim();
}

/** 최종보고 탭 그리기: 요약(수식) + 유형별 + 1인당 참여 횟수 + 활동 목록 */
const FINAL_STUDENT_ROW = 24; // 최종보고 탭의 '학교 학생 수' 줄 (D열에 입력)

function writeFinalReport_(sh, year, recs, dup, today, rawName, students) {
  const W = 16;
  const heads = ['연번', '체험일', '진로체험유형', '결과유형', '교내외', '체험인원', '체험활동\n시간', '사전·사후\n교육시간',
    '총체험\n시간', '참여\n직업인수', '체험프로그램명', '체험처명', '체험처유형', '온/오프라인', '꿈길 중복', '확인할 점'];
  const widths = [45, 95, 110, 85, 80, 80, 80, 80, 80, 80, 290, 190, 110, 125, 80, 150];
  const n = recs.length;
  const S = {};          // 줄 번호
  S.sec1 = 5; S.h1 = 6; S.r1 = 7;                 // 한눈에 보기 7~11
  S.sec2 = 13; S.h2 = 14; S.r2 = 15;              // 유형별 15~21
  S.sec3 = 23; S.b = FINAL_STUDENT_ROW; S.a = S.b + 1; S.ab = S.b + 2;     // 1인당 참여 횟수
  S.sec4 = 28; S.h4 = 29; S.first = 30; S.last = 30 + Math.max(n, 1) - 1;
  fitGrid_(sh, S.last + 1, W);
  sh.getRange(1, 1, S.last + 1, W).setFontSize(10).setVerticalAlignment('middle');
  widths.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  const solid = SpreadsheetApp.BorderStyle.SOLID;
  const box = function (rg) { return rg.setBorder(true, true, true, true, true, true, COLOR.line, solid); };
  const band = function (row, text) {
    sh.getRange(row, 1, 1, W).merge().setValue(' ' + text).setFontSize(12).setFontWeight('bold')
      .setFontColor(COLOR.navy).setBackground(COLOR.sky);
    sh.setRowHeight(row, 30);
  };
  const label = function (row, text, bold) {
    sh.getRange(row, 2, 1, 2).merge().setValue(text).setFontWeight(bold ? 'bold' : 'normal').setBackground(COLOR.grey);
  };

  // 제목·상태
  sh.getRange('A1').setValue(`${year}학년도 학생 진로체험 활동 실적 (꿈길 등록 최종)`)
    .setFontSize(15).setFontWeight('bold').setFontColor(COLOR.navy);
  sh.getRange('A2').setValue(`꿈길 '진로교육 실적보고 항목별 등록자료'로 만든 탭입니다 (원본: [${rawName}] 탭) · 만든 날 ${today} · 자료를 다시 내려받았으면 [진로부 메뉴 → 꿈길 최종보고 탭 만들기]를 다시 누르세요.`)
    .setFontSize(9).setFontColor(COLOR.sub);
  sh.setRowHeight(1, 34);
  const banner = sh.getRange(3, 1, 1, W).merge().setWrap(true).setFontWeight('bold');
  if (dup) {
    banner.setValue(`※ 꿈길에 똑같은 내용이 두 번 이상 등록된 줄이 ${dup}개 있습니다 (아래 목록의 '중복', 회색 취소선). 이 탭의 합계는 중복을 뺀 숫자입니다. 실적보고 전송 전에 꿈길 [활동결과 관리]에서 겹친 등록을 지우고, 다시 내려받아 이 탭을 새로 만드세요.`)
      .setBackground(COLOR.pink).setFontColor(COLOR.red);
    sh.setRowHeight(3, 46);
  } else {
    banner.setValue('꿈길 등록자료에 중복된 줄이 없습니다.').setBackground(COLOR.green).setFontColor('#2E7D32');
    sh.setRowHeight(3, 28);
  }

  // 목록 범위 (요약 수식이 참조)
  const R = function (col) { return `$${col}$${S.first}:$${col}$${S.last}`; };
  const notDup = `${R('O')},"<>중복"`;
  const cnt = function (cond) { return `COUNTIFS(${cond ? cond + ',' : ''}${notDup})`; };
  const ppl = function (cond) { return `SUMIFS(${R('F')},${cond ? cond + ',' : ''}${notDup})`; };

  // 1. 한눈에 보기
  band(S.sec1, `1. 한눈에 보기 (${dup ? '중복 제외' : '꿈길 등록 기준'})`);
  label(S.h1, '구분', true);
  sh.getRange(S.h1, 4, 1, 3).setValues([['건수', '참여 학생\n(연인원)', '연인원 비율']]);
  const sum1 = [
    ['전체', ''],
    ['꿈길 신청 (꿈길에서 매칭)', `${R('D')},"꿈길 신청"`],
    ['꿈길 외 (학교에서 등록)', `${R('D')},"꿈길 외"`],
    ['교내 활동', `${R('E')},"교내"`],
    ['교외 활동', `${R('E')},"교외"`],
  ];
  sum1.forEach(function (s, i) {
    const row = S.r1 + i;
    label(row, s[0], i === 0);
    sh.getRange(row, 4).setFormula('=' + cnt(s[1]));
    sh.getRange(row, 5).setFormula('=' + ppl(s[1]));
    sh.getRange(row, 6).setFormula(`=IF($E$${S.r1}=0,"",E${row}/$E$${S.r1})`);
  });
  const t1 = sh.getRange(S.h1, 2, sum1.length + 1, 5);

  // 2. 유형별 (교육청 제출 서식의 C~H)
  band(S.sec2, '2. 진로체험 유형별 (교육청 제출 서식 기준)');
  label(S.h2, '유형', true);
  sh.getRange(S.h2, 4, 1, 3).setValues([['건수', '참여 학생\n(연인원)', '연인원 비율']]);
  const types = [
    ['현장직업체험형 (C)', ['현장직업체험형']], ['직업실무체험형 (D)', ['직업실무체험형']],
    ['현장견학형 (E)', ['현장견학형']], ['학과체험형 (F)', ['학과체험형']],
    ['진로캠프형 (G)', ['캠프형'], "꿈길의 '캠프형'"], ['강연·대화형 (H)', ['강연형', '대화형'], "꿈길의 '강연형' + '대화형'"],
  ];
  types.forEach(function (t, i) {
    const row = S.r2 + i;
    label(row, t[0], false);
    if (t[2]) sh.getRange(row, 7).setValue('← ' + t[2]).setFontSize(9).setFontColor(COLOR.sub);
    sh.getRange(row, 4).setFormula('=' + t[1].map(function (v) { return cnt(`${R('C')},"${v}"`); }).join('+'));
    sh.getRange(row, 5).setFormula('=' + t[1].map(function (v) { return ppl(`${R('C')},"${v}"`); }).join('+'));
    sh.getRange(row, 6).setFormula(`=IF($E$${S.r2 + types.length}=0,"",E${row}/$E$${S.r2 + types.length})`);
  });
  const tot = S.r2 + types.length;
  label(tot, '합계 (A)', true);
  sh.getRange(tot, 4).setFormula(`=SUM(D${S.r2}:D${tot - 1})`);
  sh.getRange(tot, 5).setFormula(`=SUM(E${S.r2}:E${tot - 1})`);
  sh.getRange(tot, 6).setFormula(`=IF(E${tot}=0,"",1)`);
  sh.getRange(S.r2 + types.length + 0, 7).setFormula(
    `=IF(D${tot}<>D${S.r1},"← 위 '전체'와 건수가 다릅니다: 목록에 다른 이름의 체험유형이 있는지 확인","")`)
    .setFontColor(COLOR.red).setFontSize(9);
  const t2 = sh.getRange(S.h2, 2, types.length + 2, 5);

  // 3. 학생 1인당 참여 횟수 (참고)
  band(S.sec3, '3. 학생 1인당 진로체험 참여 횟수 (참고용 단순 계산)');
  label(S.b, '학교 학생 수 (B)', true);
  sh.getRange(S.b, 4).setValue(students === undefined ? '' : students).setBackground(COLOR.yellow).setNumberFormat('#,##0');
  sh.getRange(S.b, 5).setValue(`← 노란 칸에 ${year}. 4. 1. 기준 학생 수를 입력하세요 (교육기본통계)`).setFontSize(9).setFontColor(COLOR.sub);
  label(S.a, '참여 학생 연인원 (A)', true);
  sh.getRange(S.a, 4).setFormula(`=E${tot}`);
  label(S.ab, '1인당 참여 횟수 (A÷B)', true);
  sh.getRange(S.ab, 4).setFormula(`=IF(N(D${S.b})=0,"",ROUND(D${S.a}/D${S.b},2))`).setFontWeight('bold').setFontColor(COLOR.orange);
  sh.getRange(S.ab, 5).setValue('소수점 셋째 자리에서 반올림 · 공식 수치는 꿈길이 시스템 산식으로 계산하니 꿈길 실적보고 화면과 비교하세요.')
    .setFontSize(9).setFontColor(COLOR.sub);
  const t3 = sh.getRange(S.b, 2, 3, 3);

  [t1, t2, t3].forEach(function (t) { box(t); });
  sh.getRange(S.h1, 4, sum1.length + 1, 3).setHorizontalAlignment('right');
  sh.getRange(S.h2, 4, types.length + 2, 3).setHorizontalAlignment('right');
  sh.getRange(S.b, 4, 3, 1).setHorizontalAlignment('right');
  [S.h1, S.h2].forEach(function (r) {
    sh.getRange(r, 2, 1, 5).setFontWeight('bold').setBackground('#E7E6E6').setHorizontalAlignment('center').setWrap(true);
    sh.setRowHeight(r, 36);
  });
  sh.getRange(S.r1, 4, sum1.length, 2).setNumberFormat('#,##0');
  sh.getRange(S.r2, 4, types.length + 1, 2).setNumberFormat('#,##0');
  sh.getRange(S.r1, 6, sum1.length, 1).setNumberFormat('0.0%');
  sh.getRange(S.r2, 6, types.length + 1, 1).setNumberFormat('0.0%');
  sh.getRange(S.a, 4).setNumberFormat('#,##0');
  sh.getRange(S.ab, 4).setNumberFormat('0.00');
  sh.getRange(S.r1, 2, 1, 5).setFontWeight('bold');
  sh.getRange(tot, 2, 1, 5).setFontWeight('bold');

  // 4. 활동 목록
  band(S.sec4, `4. 꿈길 등록 활동 목록 (체험일 순 · ${n}줄${dup ? `, 그중 중복 ${dup}줄` : ''})`);
  sh.getRange(S.h4, 1, 1, W).setValues([heads]).setFontWeight('bold').setBackground(COLOR.yellow)
    .setHorizontalAlignment('center').setWrap(true);
  sh.setRowHeight(S.h4, 36);
  let no = 0;
  const rows = recs.map(function (r) {
    return [r.dup ? '' : ++no, r.date, r.type, r.kind, r.inout, r.people, r.hours, r.prepost, r.total, r.mentors,
      r.program, r.place, r.placeType, r.online, r.dup ? '중복' : '', r.note];
  });
  const body = sh.getRange(S.first, 1, n, W);
  body.setValues(rows).setWrap(true);
  box(sh.getRange(S.h4, 1, n + 1, W));
  [1, 2, 3, 4, 5, 15].forEach(function (c) { sh.getRange(S.first, c, n, 1).setHorizontalAlignment('center'); });
  sh.getRange(S.first, 6, n, 5).setNumberFormat('#,##0').setHorizontalAlignment('right');
  recs.forEach(function (r, i) {
    if (r.dup) {
      sh.getRange(S.first + i, 1, 1, W).setBackground('#FBE9E9').setFontColor('#9E9E9E').setFontLine('line-through');
      sh.getRange(S.first + i, 15).setFontLine('none').setFontColor(COLOR.red).setFontWeight('bold');
    }
    if (r.note) sh.getRange(S.first + i, 16).setFontColor(COLOR.orange).setFontWeight('bold');
  });

  sh.setTabColor('#674EA7');
  lockSheet_(sh, `${year} 최종보고 (진로부만 수정)`);
}


/* =====================================================================
 *  탭 만들기
 * ===================================================================== */

/** 열 정의 (A~Q는 꿈길 대량등록 양식과 같은 순서) */
function colsFor_(year) {
  const L = LISTS;
  const Y = CONFIG.SCHOOL_NAME;
  return [
    { name: '학년도', hint: '자동 입력', w: 60, type: 'year', req: true, align: 'center' },
    { name: '체험처명', hint: '예) ' + Y, w: 170, type: 'text', req: true },
    { name: '체험처유형', hint: '▼ 선택', w: 120, type: 'list', list: L.place, req: true, align: 'center' },
    { name: '체험프로그램명', hint: '예) 1학년 진로캠프', w: 230, type: 'text', req: true },
    { name: '진로체험유형', hint: '▼ 선택', w: 110, type: 'list', list: L.type, req: true, align: 'center',
      help: "[안내문] 탭 '4. 진로체험 유형 고르기'를 참고해 목록에서 선택하세요." },
    { name: '체험일', hint: `8자리 예) ${year}0315`, w: 100, type: 'date', req: true, align: 'center' },
    { name: '체험인원', hint: '학생 수(명)', w: 75, type: 'int', min: 1, req: true, align: 'center',
      help: '실제 참여한 학생 수를 숫자로만 입력하세요 (1 이상).' },
    { name: '체험활동시간', hint: '시간(숫자)', w: 80, type: 'int', min: 1, max: 100, req: true, align: 'center',
      help: '사전·사후 교육을 뺀 체험 시간을 숫자로만 입력하세요 (1~100 정수).' },
    { name: '사전·사후\n교육시간', hint: '0~2시간', w: 80, type: 'int', min: 0, max: 2, req: true, align: 'center',
      help: '사전·사후 교육시간은 최대 2시간까지 인정됩니다 (사전 1 + 사후 1). 없으면 0.' },
    { name: '참여직업인수', hint: '멘토·강사 수', w: 80, type: 'int', min: 0, max: 100, req: true, align: 'center',
      help: '강사·멘토·체험처 담당자 등 학생을 지도한 사람 수를 숫자로 입력하세요 (0~100).' },
    { name: '체험시기', hint: '▼ 선택', w: 105, type: 'list', list: L.term, req: true, align: 'center' },
    { name: '교내외 구분', hint: '▼ 선택', w: 75, type: 'list', list: L.inout, req: true, align: 'center' },
    { name: '만족도', hint: '▼ 선택', w: 85, type: 'list', list: L.sat, req: true, align: 'center' },
    { name: '안전도', hint: '▼ 선택', w: 85, type: 'list', list: L.safe, req: true, align: 'center' },
    { name: '만족도내용', hint: '(선택 입력)', w: 160, type: 'text', req: false, bg: COLOR.paleYellow },
    { name: '지역', hint: '예) 경기 안산', w: 110, type: 'text', req: true },
    { name: '온/오프라인', hint: '▼ 선택', w: 130, type: 'list', list: L.online, req: true, align: 'center' },
    // ↓ 학교 확인용 (꿈길에는 올리지 않음)
    { name: '꿈길 신청 여부', hint: '▼ 선택', w: 95, type: 'list', list: L.ggoomgil, req: true, align: 'center', bg: COLOR.sky,
      help: "꿈길 사이트에서 신청·매칭한 체험이면 '꿈길 신청', 그 밖에는 '꿈길 외'를 고르세요." },
    { name: '담당 부서', hint: '예) 교육과정부', w: 100, type: 'text', req: true, bg: COLOR.sky },
    { name: '담당 교사', hint: '성명', w: 80, type: 'text', req: true, align: 'center', bg: COLOR.sky },
    { name: '대상 학년', hint: '예) 1학년, 희망자', w: 100, type: 'text', req: false, bg: COLOR.sky },
    { name: '비고', hint: '자유 기재', w: 160, type: 'text', req: false, bg: COLOR.sky },
    { name: '꿈길 등록\n확인', hint: '진로부 체크', w: 75, type: 'check', req: false, align: 'center', bg: COLOR.green },
  ].map(function (c) { if (!c.bg) c.bg = COLOR.yellow; return c; });
}

/** 올해 입력 탭 (예: 2026) */
function buildInputSheet_(ss, year) {
  const sh = ss.insertSheet(String(year));
  const cols = colsFor_(year);
  const N = CONFIG.INPUT_ROWS;
  const last = FIRST_ROW + N - 1;
  fitGrid_(sh, last, ALL_COLS);
  sh.getRange(1, 1, last, ALL_COLS).setFontSize(10).setVerticalAlignment('middle');

  sh.getRange('A1').setValue(`${year}학년도 진로체험 활동 입력`)
    .setFontSize(14).setFontWeight('bold').setFontColor(COLOR.navy);
  sh.getRange('E1').setFormula(
    `="입력 "&COUNTA(D${FIRST_ROW}:D)&"건 (꿈길 외 "&COUNTIFS(D${FIRST_ROW}:D,"<>",R${FIRST_ROW}:R,"<>꿈길 신청")` +
    `&"건) · 참여 학생 연인원 "&TEXT(SUM(G${FIRST_ROW}:G),"#,##0")&"명"`)
    .setFontWeight('bold').setFontColor(COLOR.orange);
  sh.getRange('A2').setValue('노란 칸 = 꿈길 등록 항목 · 하늘색 칸 = 학교 확인용 · ▼ = 목록 선택')
    .setFontSize(9).setFontColor(COLOR.sub);
  sh.getRange('E2').setValue("한 줄 = 프로그램 1건 · 작성 요령은 [안내문] 탭 · 복사해 올 땐 '값만 붙여넣기(Ctrl+Shift+V)' · 학생 개인정보 입력 금지")
    .setFontSize(9).setFontColor(COLOR.sub);
  sh.setRowHeight(1, 32);
  sh.setRowHeight(2, 22);

  writeHeader_(sh, cols, true);
  cols.forEach(function (c, i) {
    sh.setColumnWidth(i + 1, c.w);
    sh.getRange(FIRST_ROW, i + 1, N, 1).setHorizontalAlignment(c.align || 'left');
  });
  sh.getRange(FIRST_ROW, 1, N, ALL_COLS).setWrap(true);
  sh.getRange(FIRST_ROW, 1, N, 1).setBackground(COLOR.grey).setFontColor('#777777');
  sh.getRange(HEADER_ROW, 1, N + 1, ALL_COLS)
    .setBorder(true, true, true, true, true, true, COLOR.line, SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(HEADER_ROW, GG_COLS, N + 1, 1)   // 꿈길 열 | 학교 확인용 열 구분선
    .setBorder(null, null, null, true, null, null, COLOR.navy, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  applyColumnRules_(sh, FIRST_ROW, N, year);

  // 입력 중인 줄의 빈 필수 칸 = 분홍색, 꿈길 신청 줄 = 회색
  const f = FIRST_ROW;
  const rowHasData = `COUNTA($B${f}:$V${f})>0`;
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(`=AND(${rowHasData},A${f}="")`)
      .setBackground(COLOR.pink).setRanges([sh.getRange(`A${f}:N${last}`)]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(`=AND(${rowHasData},P${f}="")`)
      .setBackground(COLOR.pink).setRanges([sh.getRange(`P${f}:T${last}`)]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(`=$R${f}="꿈길 신청"`)
      .setBackground('#EDEDED').setFontColor('#7F7F7F').setRanges([sh.getRange(`A${f}:W${last}`)]).build(),
  ]);

  sh.setFrozenRows(HEADER_ROW);
  sh.setFrozenColumns(4);
  sh.setTabColor('#F1C232');

  lockRange_(sh.getRange(1, 1, HEADER_ROW, ALL_COLS), `${year} 머리글 (진로부만 수정)`);
  lockRange_(sh.getRange(FIRST_ROW, COL_CHECK, N, 1), `${year} 꿈길 등록 확인 (진로부 전용)`);
  return sh;
}

/** 지난 학년도 꿈길 등록 자료 탭 (보기 전용) */
function buildArchiveSheet_(ss, year, data) {
  const sh = recreateSheet_(ss, String(year));
  const cols = colsFor_(year).slice(0, GG_COLS).map(function (c) {
    return Object.assign({}, c, { hint: '', bg: '#E7E6E6' });
  });
  const n = data.length;
  fitGrid_(sh, HEADER_ROW + Math.max(n, 1), GG_COLS);
  sh.getRange(1, 1, HEADER_ROW + Math.max(n, 1), GG_COLS).setFontSize(10).setVerticalAlignment('middle');

  sh.getRange('A1').setValue(`${year}학년도 꿈길 등록 자료 (참고용)`)
    .setFontSize(14).setFontWeight('bold').setFontColor('#595959');
  sh.getRange('E1').setFormula(`="총 "&COUNTA(D${FIRST_ROW}:D)&"건 · 참여 학생 연인원 "&TEXT(SUM(G${FIRST_ROW}:G),"#,##0")&"명"`)
    .setFontWeight('bold').setFontColor(COLOR.orange);
  sh.getRange('A2').setValue('꿈길에 일괄 등록했던 실제 자료입니다 · 보기 전용')
    .setFontSize(9).setFontColor(COLOR.sub);
  sh.getRange('E2').setValue('작성 예시로 참고하세요. 올해 활동은 올해 학년도 탭에 입력합니다.')
    .setFontSize(9).setFontColor(COLOR.sub);
  sh.setRowHeight(1, 32);
  sh.setRowHeight(2, 22);

  writeHeader_(sh, cols, false);
  cols.forEach(function (c, i) { sh.setColumnWidth(i + 1, c.w); });
  if (n) {
    sh.getRange(FIRST_ROW, 1, n, GG_COLS).setValues(data).setWrap(true);
    cols.forEach(function (c, i) { sh.getRange(FIRST_ROW, i + 1, n, 1).setHorizontalAlignment(c.align || 'left'); });
    sh.getRange(FIRST_ROW, 6, n, 5).setNumberFormat('0');
    sh.getRange(HEADER_ROW, 1, n + 1, GG_COLS)
      .setBorder(true, true, true, true, true, true, COLOR.line, SpreadsheetApp.BorderStyle.SOLID);
  }
  sh.setFrozenRows(HEADER_ROW);
  sh.setFrozenColumns(4);
  sh.setTabColor('#999999');
  lockSheet_(sh, `${year}학년도 자료 (보기 전용)`);
  return sh;
}

/** 맨 앞 [안내문] 탭 */
function buildGuideSheet_(ss, st) {
  const y = st.year;
  const sh = recreateSheet_(ss, GUIDE_NAME);
  const prev = yearSheets_(ss).map(function (s) { return s.getName(); })
    .filter(function (nm) { return Number(nm) < y; });
  const input = ss.getSheetByName(String(y));
  const g = guideWriter_(sh);

  g.title(`${y}학년도 학생 진로체험 활동 실적 수합 안내`);
  g.sub(`꿈길(진로체험망) 실적 보고용 · 모든 부서 공동 입력 · 문의: ${CONFIG.CONTACT}`);
  if (input) g.link(`▶ [${y}] 입력 탭으로 바로 가기`, input.getSheetId());

  g.section('1. 왜 입력하나요?');
  g.item('•', "교육부와 경기도교육청은 해마다 학교별 **'학생 1인당 진로체험 참여 횟수'**를 꿈길(진로체험망)로 집계합니다.");
  g.item('•', '꿈길로 신청한 체험뿐 아니라 **각 부서에서 직접 운영하거나 섭외한 진로 관련 체험**(특강, 캠프, 견학, 컨설팅, 국제교류, 학과체험 등)도 모두 실적에 들어갑니다.');
  g.item('•', '모은 자료는 꿈길 실적 보고와 함께 **학교 평가 자료**로도 활용됩니다.');
  g.item('•', '선생님께서 운영하신 활동이 빠지지 않도록 이 시트에 적어 주시면, 진로진학부에서 모아 꿈길에 한꺼번에 등록하겠습니다.');

  g.section('2. 한눈에 보기');
  g.kv('입력 대상', `${y}. 1. 1. ~ ${y}. 12. 31.에 학생이 참여한 **진로 관련 체험활동** (부서·학년 구분 없이 모두)`);
  g.kv('입력 위치', `이 파일 아래쪽의 **[${y}] 탭** — 한 줄에 프로그램 1건`);
  g.kv('입력 시기', `활동 후 **1주일 이내** 수시 입력 · 최종 마감 !!${st.deadline}까지!!`);
  g.kv('입력하실 분', '활동을 기획·운영(인솔)하신 담당 선생님');
  g.kv('참고 자료', prev.length
    ? `[${prev.join('], [')}] 탭 — 지난 학년도에 수합·등록한 활동 (보기 전용, 작성 예시로 활용)`
    : '없음');
  g.kv('문의', CONFIG.CONTACT);

  g.section('3. 입력 방법');
  g.item('①', `화면 맨 아래 탭 중 **[${y}] 탭**을 누릅니다.`);
  g.item('②', '비어 있는 **첫 줄부터** 한 줄에 한 프로그램씩 입력합니다. 다른 선생님이 입력한 줄은 고치거나 지우지 마세요.');
  g.item('③', '**▼ 표시 칸**은 목록에서 고르고, 숫자 칸에는 숫자만 입력합니다. 형식이 맞지 않으면 입력이 되지 않고 안내 문구가 나옵니다.');
  g.item('④', `'학년도' 칸은 다른 칸을 입력하면 자동으로 채워집니다. (채워지지 않으면 ${y} 입력)`);
  g.item('⑤', '입력 중인 줄에 **분홍색 칸**이 보이면 아직 비어 있는 필수 항목입니다. 모두 채워 주세요.');
  g.item('⑥', '다른 파일에서 복사해 올 때는 **값만 붙여넣기(Ctrl+Shift+V)**를 써 주세요.');
  g.item('⑦', '필수 칸을 다 채운 줄은 실수로 지워지지 않도록 **보호**됩니다. 그 줄을 고치려 하면 확인 창이 뜨니, **내가 입력한 줄이 맞을 때만 [확인]**을 눌러 주세요.');
  g.item('⑧', '저장 버튼은 없습니다. 입력하는 즉시 자동 저장됩니다.');

  g.section('4. 진로체험 유형 고르기');
  [
    ['현장직업체험형', '실제 일터(공공기관·기업·병원·연구소 등)에서 직업인의 일을 직접 해 보는 활동', '기관·기업 직무체험, 미래과학교육원 공유학교 프로그램'],
    ['직업실무체험형', '직업 현장처럼 꾸민 모의 일터·실습실에서 직업 실무를 익히는 활동', '바리스타 자격증반, 직업 실습 체험관'],
    ['현장견학형', '일터·기관·산업체·박물관 등을 방문해 둘러보고 설명을 듣는 활동', '서울 문화예술 기행, DMZ 투어, 인천 근대역사 기행'],
    ['학과체험형', '대학(학과)·특성화고의 실습·강의나 전공 분야를 탐색하는 체험', '지리데이, 오픈랩 과학교실, 스쿨 비짓 프로그램'],
    ['캠프형', '일정 기간 집중적으로 운영하는 진로 탐색·체험 프로그램', '진로캠프, 창업 허브 캠프, 국제교류학습, 과학 탐구 토론회'],
    ['강연형', '직업인·전문가·졸업생 등의 강연을 듣는 활동', '졸업생 특강, 대입 설명회, 한림원 석학과의 만남'],
    ['대화형', '소규모로 직업인·멘토와 대화·멘토링·상담하는 활동', '진로진학 컨설팅, 모의 면접, 멘토-멘티 활동, 독서토론'],
  ].forEach(function (t) { g.kv(t[0], `${t[1]}\n~~예) ${t[2]}~~`); });
  g.item('※', '어느 유형인지 애매하면 가장 가까운 것을 고르고 [비고]에 활동 내용을 적어 주세요.');

  g.section('5. 칸별 작성 요령');
  g.kv('체험처명', `체험을 운영한 기관 이름. 학교에서 직접 운영했으면 '${CONFIG.SCHOOL_NAME}'`);
  g.kv('체험처유형', "공공기관/공기업 · 민간기업 · 청소년/시민단체 · 학교/대학교 · 개인사업장 중 선택 (학교 자체 운영은 '학교/대학교')");
  g.kv('체험프로그램명', '알아보기 쉬운 활동 이름 (예: 2학년 진로진학 컨설팅, 1학년 자녀와 함께하는 대입 설명회)');
  g.kv('진로체험유형', "위 '4. 진로체험 유형 고르기' 참고");
  g.kv('체험일', `**8자리 숫자** (예: ${y}0315). 여러 날 운영했다면 아래 '6. 이럴 땐 이렇게' 참고`);
  g.kv('체험인원', '실제로 참여한 **학생 수**만 (교사·학부모 제외)');
  g.kv('체험활동시간', '사전·사후 교육을 **뺀** 순수 체험 시간 (시간 단위 정수)');
  g.kv('사전·사후교육시간', '사전교육(목적·안전 안내 등) 1시간 + 사후교육(소감 정리·발표 등) 1시간 → **최대 2시간**까지 인정, 없으면 0');
  g.kv('참여직업인수', '강사·멘토·체험처 담당자 등 학생을 직접 지도한 사람 수');
  g.kv('체험시기', '학기중 · 중간고사기간 · 기말고사기간 · 여름방학기간 · 겨울방학기간');
  g.kv('교내외 구분', '실제로 활동한 장소 기준');
  g.kv('만족도 · 안전도', '학생 반응과 운영 상황을 보고 선택 (만족도 조사 결과가 있으면 반영)');
  g.kv('만족도내용', '(선택) 학생 소감이나 운영 소감 한 줄');
  g.kv('지역', '활동 장소 (예: 경기 안산, 서울특별시, 일본 도쿠시마)');
  g.kv('온/오프라인', '오프라인 · 온라인 · 혼합형 진로체험 중 선택');
  g.kv('꿈길 신청 여부', "꿈길 사이트에서 신청·매칭한 체험이면 **'꿈길 신청'**, 그 밖에는 모두 **'꿈길 외'** (꿈길 신청 건은 꿈길에 이미 올라가 있어 중복 등록을 막기 위함)");
  g.kv('담당 부서 · 교사\n대상 학년 · 비고', '진로부 확인용 칸입니다 (꿈길에는 올라가지 않습니다)');
  g.kv('꿈길 등록 확인', '진로부가 꿈길 등록을 마치면 체크합니다 (선생님은 비워 두세요)');

  g.section('6. 이럴 땐 이렇게');
  g.item('•', '**같은 학생들이 여러 날 참여**한 활동(자격증반, 2~3일 캠프 등) → **한 줄**로 입력: 체험일은 첫날, 체험활동시간은 전체 합계');
  g.item('•', '**같은 프로그램에 날짜마다 다른 학생이 참여**(학년별·반별 순회 특강 등) → **날짜별로 줄을 나누어** 입력');
  g.item('•', "**꿈길 사이트로 신청한 체험**도 함께 적고 [꿈길 신청 여부]에서 '꿈길 신청'을 고릅니다.");
  g.item('•', '국제교류, 외부 기관 행사, 대회·학술제 참가도 **학생 진로와 관련 있으면** 입력합니다.');
  g.item('•', '진로 관련 활동인지 애매하면 일단 입력하고 [비고]에 내용을 적어 주세요. 진로부에서 판단하겠습니다.');
  g.item('•', '학생 이름·학번 등 **개인정보는 입력하지 않습니다.**');

  g.section('7. 진로부 업무 순서 (마감 후)');
  g.item('1', `시트 위쪽 메뉴 **[진로부 메뉴] → [꿈길 업로드용 탭 만들기]** → '${y} 꿈길업로드' 탭이 생깁니다 (꿈길 외 활동만, 체험일 순, 문제 있는 칸은 분홍색).`);
  g.item('2', '꿈길 로그인(학교운영자) → 마이페이지 → 진로체험 프로그램 관리 → 활동결과 관리 → **대량등록 → 양식 다운로드**');
  g.item('3', '업로드 탭의 A~Q열 자료를 복사 → 양식 **4행(A4)에 값만 붙여넣기** → 저장 → 대량등록에 첨부 → 등록 (양식의 항목·서식은 바꾸지 않기)');
  g.item('4', "'꿈길 신청' 건(업로드 탭 오른쪽 목록)은 활동결과 관리에서 **실시처리 → 완료처리**");
  g.item('5', '마이페이지 → 진로교육 실적보고 → 진로체험 프로그램 실적보고 → **실적 불러오기 → 내부결재 시행문 등록 → 전송** ' +
    (st.official ? `(기한: !!${st.official}!!)` : '(기한은 공문 확인)'));
  g.item('6', `등록이 끝난 줄은 [${y}] 탭의 **[꿈길 등록 확인]** 칸에 체크`);
  g.item('7', `꿈길 [진로교육 실적보고]에서 **항목별 등록자료(엑셀)**를 내려받아 이 시트에 **[파일 → 가져오기 → 업로드 → 새 시트 삽입]** → 메뉴 **[꿈길 최종보고 탭 만들기]** → '${y} 최종보고' 탭 (중복 등록 확인, 유형별 집계, 1인당 참여 횟수)`);
  g.item('8', '내년에는 메뉴 **[새 학년도 입력 탭 추가]** → 새 학년도 탭이 생기고, 이 안내문의 학년도·마감일이 바뀌며, 지난 탭은 보기 전용으로 잠깁니다.');
  g.item('참고', '꿈길 진로체험 실적보고 안내 동영상(2026년 공문 안내, 약 10분): <<https://www.ggoomgil.go.kr/front/bbs/bbsDetail.do?&bbs_seq=31729>>');

  g.finish();
  return sh;
}

/** 안내문을 위에서부터 한 줄씩 써 내려가는 도우미 (B열: 제목/번호, C열: 내용) */
function guideWriter_(sh) {
  let r = 1;
  const fixed = [];
  const fix = function (h) { fixed.push([r, h]); };
  const wide = function () { return sh.getRange(r, 2, 1, 2).merge(); };
  const border = SpreadsheetApp.BorderStyle.SOLID;
  sh.setColumnWidth(1, 24);
  sh.setColumnWidth(2, 140);
  sh.setColumnWidth(3, 760);
  fix(16); r++;

  return {
    title: function (t) {
      wide().setValue('  ' + t).setFontSize(17).setFontWeight('bold').setFontColor('#FFFFFF')
        .setBackground(COLOR.navy).setVerticalAlignment('middle');
      fix(50); r++;
    },
    sub: function (t) {
      wide().setValue('  ' + t).setFontSize(10).setFontColor(COLOR.sub).setVerticalAlignment('middle');
      fix(26); r++;
    },
    link: function (t, gid) {
      wide().setFormula(`=HYPERLINK("#gid=${gid}","${t}")`).setFontSize(11).setFontWeight('bold')
        .setBackground(COLOR.paleYellow).setHorizontalAlignment('center').setVerticalAlignment('middle');
      fix(34); r++;
    },
    section: function (t) {
      fix(14); r++;
      wide().setValue(' ' + t).setFontSize(12).setFontWeight('bold').setFontColor(COLOR.navy)
        .setBackground(COLOR.sky).setVerticalAlignment('middle');
      fix(30); r++;
    },
    item: function (mark, t) {
      sh.getRange(r, 2).setValue(mark).setFontSize(11).setFontWeight('bold').setFontColor(COLOR.navy)
        .setHorizontalAlignment('right').setVerticalAlignment('top');
      sh.getRange(r, 3).setRichTextValue(rich_(t)).setFontSize(11).setWrap(true).setVerticalAlignment('top');
      r++;
    },
    kv: function (k, t) {
      sh.getRange(r, 2).setValue(k).setFontSize(10).setFontWeight('bold').setBackground(COLOR.grey)
        .setHorizontalAlignment('center').setWrap(true);
      sh.getRange(r, 3).setRichTextValue(rich_(t)).setFontSize(11).setWrap(true);
      sh.getRange(r, 2, 1, 2).setVerticalAlignment('middle')
        .setBorder(true, true, true, true, true, true, COLOR.line, border);
      r++;
    },
    finish: function () {
      const last = r - 1;
      fitGrid_(sh, last + 2, 3);
      sh.autoResizeRows(1, last);
      fixed.forEach(function (f) { sh.setRowHeight(f[0], f[1]); });
      sh.setHiddenGridlines(true);
      sh.setTabColor(COLOR.navy);
      lockSheet_(sh, '안내문 (진로부만 수정)');
    },
  };
}

/** 3행 머리글 (항목 이름은 굵게, 작은 회색 도움말은 아래 줄) */
function writeHeader_(sh, cols, withHint) {
  const nameStyle = SpreadsheetApp.newTextStyle().setBold(true).setFontSize(10).setForegroundColor('#000000').build();
  const hintStyle = SpreadsheetApp.newTextStyle().setBold(false).setFontSize(8).setForegroundColor(COLOR.sub).build();
  const rich = cols.map(function (c) {
    const text = withHint && c.hint ? `${c.name}\n${c.hint}` : c.name;
    const b = SpreadsheetApp.newRichTextValue().setText(text).setTextStyle(0, c.name.length, nameStyle);
    if (text.length > c.name.length) b.setTextStyle(c.name.length + 1, text.length, hintStyle);
    return b.build();
  });
  sh.getRange(HEADER_ROW, 1, 1, cols.length).setRichTextValues([rich])
    .setBackgrounds([cols.map(function (c) { return c.bg; })])
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  sh.setRowHeight(HEADER_ROW, withHint ? 58 : 44);
}


/* =====================================================================
 *  입력 규칙(데이터 확인)
 * ===================================================================== */

function hasRule_(c) {
  return ['year', 'list', 'date', 'int', 'check'].indexOf(c.type) >= 0;
}

function applyColumnRules_(sh, r0, rows, year) {
  colsFor_(year).forEach(function (c, i) {
    if (!hasRule_(c)) return;
    sh.getRange(r0, i + 1, rows, 1).setDataValidation(buildRule_(c, i + 1, r0, year));
  });
  sh.getRange(r0, 6, rows, 5).setNumberFormat('0');
}

/** r0 = 규칙을 거는 첫 줄 (수식의 기준 칸) */
function buildRule_(c, col, r0, year) {
  const a = colLetter_(col) + r0;
  const b = SpreadsheetApp.newDataValidation().setAllowInvalid(false);
  switch (c.type) {
    case 'check':
      return SpreadsheetApp.newDataValidation().requireCheckbox().build();
    case 'year':
      return b.requireNumberEqualTo(year)
        .setHelpText(`학년도는 다른 칸을 입력하면 자동으로 채워집니다. 직접 입력할 때는 ${year}`).build();
    case 'list':
      return b.requireValueInList(c.list, true)
        .setHelpText(c.help || `목록(▼)에서 선택하세요: ${c.list.join(', ')}`).build();
    case 'date':
      return b.requireFormulaSatisfied(
        `=AND(ISNUMBER(${a}),${a}=INT(${a}),${a}>=${year}0101,${a}<=${year}1231,` +
        `MOD(INT(${a}/100),100)>=1,MOD(INT(${a}/100),100)<=12,MOD(${a},100)>=1,MOD(${a},100)<=31)`)
        .setHelpText(`체험일은 8자리 숫자로 입력하세요. 예) ${year}0315 (${year}년 날짜만 가능)`).build();
    case 'int': {
      const max = c.max === undefined ? '' : `,${a}<=${c.max}`;
      return b.requireFormulaSatisfied(`=AND(ISNUMBER(${a}),${a}=INT(${a}),${a}>=${c.min}${max})`)
        .setHelpText(c.help || '숫자로만 입력하세요.').build();
    }
  }
  return null;
}


/* =====================================================================
 *  꿈길 업로드용 정리 도우미
 * ===================================================================== */

function normalize_(v, c, tz) {
  if (v === null || v === undefined) return '';
  if (c.type === 'date') {
    if (v instanceof Date) return Number(Utilities.formatDate(v, tz, 'yyyyMMdd'));
    const digits = String(v).replace(/\D/g, '');
    return digits.length === 8 ? Number(digits) : v;
  }
  if (c.type === 'int' && typeof v !== 'number') {
    const s = String(v).trim();
    return s !== '' && !isNaN(Number(s)) ? Number(s) : s;
  }
  return typeof v === 'string' ? v.trim() : v;
}

/** 꿈길에 올리기 전에 확인할 문제 (없으면 '') */
function problem_(v, c, year) {
  if (v === '' || v === null) return c.req ? '필수 항목이 비어 있습니다' : '';
  if (c.type === 'list' && c.list.indexOf(String(v)) < 0) return `목록에 없는 값입니다 (${c.list.join(', ')})`;
  if (c.type === 'date' && !validDate_(v, year)) return `체험일은 ${year}년 날짜 8자리 숫자로 (예: ${year}0315)`;
  if (c.type === 'int') {
    const ok = typeof v === 'number' && v === Math.floor(v) && v >= c.min && (c.max === undefined || v <= c.max);
    if (!ok) return c.max === undefined ? `${c.min} 이상의 정수로 입력하세요` : `${c.min}~${c.max} 사이 정수로 입력하세요`;
  }
  return '';
}

function validDate_(v, year) {
  if (typeof v !== 'number' || v !== Math.floor(v)) return false;
  const y = Math.floor(v / 10000), m = Math.floor(v / 100) % 100, d = v % 100;
  if (y !== year || m < 1 || m > 12 || d < 1) return false;
  return d <= new Date(y, m, 0).getDate();
}


/* =====================================================================
 *  공통 도우미
 * ===================================================================== */

function getSettings_() {
  const p = PropertiesService.getDocumentProperties().getProperties();
  return {
    year: Number(p.year) || CONFIG.YEAR,
    deadline: p.deadline || CONFIG.DEADLINE,
    official: p.official !== undefined ? p.official : CONFIG.OFFICIAL_DEADLINE,
  };
}

function saveSettings_(st) {
  PropertiesService.getDocumentProperties().setProperties({
    year: String(st.year), deadline: st.deadline, official: st.official || '',
  });
}

function isInputSheet_(sh) {
  return /^\d{4}$/.test(sh.getName()) && sh.getMaxColumns() >= ALL_COLS;
}

function yearSheets_(ss) {
  return ss.getSheets().filter(function (s) { return /^\d{4}$/.test(s.getName()); });
}

/** 같은 이름의 탭이 있으면 지우고 새로 만듭니다 */
function recreateSheet_(ss, name) {
  const old = ss.getSheetByName(name);
  const sh = ss.insertSheet(`${name}_새로만듦_${Date.now()}`);
  if (old) ss.deleteSheet(old);
  sh.setName(name);
  return sh;
}

/** 탭 순서: 안내문 → 학년도(오름차순) → 나머지 */
function orderSheets_(ss) {
  const sheets = ss.getSheets();
  const isYear = function (s) { return /^\d{4}$/.test(s.getName()); };
  const guide = sheets.filter(function (s) { return s.getName() === GUIDE_NAME; });
  const years = sheets.filter(isYear).sort(function (a, b) { return Number(a.getName()) - Number(b.getName()); });
  const rest = sheets.filter(function (s) { return s.getName() !== GUIDE_NAME && !isYear(s); });
  const rank = function (s) { return / 최종보고$/.test(s.getName()) ? 0 : /\(원본\)$/.test(s.getName()) ? 2 : 1; };
  rest.sort(function (a, b) { return rank(a) - rank(b) || a.getIndex() - b.getIndex(); });
  guide.concat(years, rest).forEach(function (s, i) {
    if (s.getIndex() !== i + 1) {
      ss.setActiveSheet(s);
      ss.moveActiveSheet(i + 1);
    }
  });
}

/** 새 파일에 있던 빈 '시트1' 지우기 */
function removeBlankDefaultSheets_(ss) {
  ss.getSheets().forEach(function (s) {
    if (/^(시트\d+|Sheet\d+)$/.test(s.getName()) && s.getLastRow() === 0 && s.getLastColumn() === 0 &&
        ss.getSheets().length > 1) {
      ss.deleteSheet(s);
    }
  });
}

/** 탭의 행·열 개수를 딱 맞게 */
function fitGrid_(sh, rows, cols) {
  const mr = sh.getMaxRows(), mc = sh.getMaxColumns();
  if (mr > rows) sh.deleteRows(rows + 1, mr - rows);
  else if (mr < rows) sh.insertRowsAfter(mr, rows - mr);
  if (mc > cols) sh.deleteColumns(cols + 1, mc - cols);
  else if (mc < cols) sh.insertColumnsAfter(mc, cols - mc);
}

/** 시트 주인(진로부)만 고칠 수 있게 잠그기 */
function lockSheet_(sh, desc) { return ownerOnly_(sh.protect(), desc); }
function lockRange_(rg, desc) { return ownerOnly_(rg.protect(), desc); }
function ownerOnly_(p, desc) {
  p.setDescription(desc);
  try {
    p.removeEditors(p.getEditors()); // 시트 주인과 실행한 사람은 지워지지 않습니다
    if (p.canDomainEdit()) p.setDomainEdit(false);
  } catch (err) {
    try { p.setWarningOnly(true); } catch (e2) { /* 경고만 표시 */ }
  }
  return p;
}

function colLetter_(n) {
  let s = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/** **굵게**  !!빨간 굵게!!  ~~회색~~  <<링크 주소>> 를 서식 있는 글자로 */
function rich_(text) {
  const re = /(\*\*|!!|~~)([\s\S]+?)\1|<<([\s\S]+?)>>/g;
  const marks = [];
  let plain = '', last = 0, m;
  while ((m = re.exec(text)) !== null) {
    plain += text.slice(last, m.index);
    const start = plain.length;
    const isLink = m[3] !== undefined;
    plain += isLink ? m[3] : m[2];
    marks.push({ start: start, end: plain.length, kind: isLink ? 'link' : m[1] });
    last = re.lastIndex;
  }
  plain += text.slice(last);
  const b = SpreadsheetApp.newRichTextValue().setText(plain);
  marks.forEach(function (k) {
    if (k.kind === 'link') { b.setLinkUrl(k.start, k.end, plain.slice(k.start, k.end)); return; }
    const s = SpreadsheetApp.newTextStyle();
    if (k.kind === '**') s.setBold(true);
    if (k.kind === '!!') s.setBold(true).setForegroundColor(COLOR.red);
    if (k.kind === '~~') s.setForegroundColor('#7F7F7F');
    b.setTextStyle(k.start, k.end, s.build());
  });
  return b.build();
}

function notify_(msg, title) {
  try {
    const ui = SpreadsheetApp.getUi();
    ui.alert(title || '알림', msg, ui.ButtonSet.OK);
  } catch (err) {
    SpreadsheetApp.getActiveSpreadsheet().toast(msg, title || '알림', 15);
  }
}


/* =====================================================================
 *  2025학년도 꿈길 등록 자료 (2025_진로_체험활동.xls, 63건)
 *  순서: 학년도, 체험처명, 체험처유형, 체험프로그램명, 진로체험유형, 체험일, 체험인원,
 *        체험활동시간, 사전ㆍ사후교육시간, 참여직업인수, 체험시기, 교내외 구분,
 *        만족도, 안전도, 만족도내용, 지역, 온/오프라인
 * ===================================================================== */
const DATA_2025 = [
  [2025, "안산강서고등학교", "학교/대학교", "일본 (도쿠시마) 국제교류학습", "캠프형", 20250301, 10, 72, 6, 2, "학기중", "교외", "매우만족", "안전", "", "일본 도쿠시마", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "통(通), 인문학옴니버스", "학과체험형", 20250314, 30, 40, 12, 6, "학기중", "교내", "매우만족", "매우안전", "", "안산시", "혼합형 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "3학년 진로진학 컨설팅", "대화형", 20250327, 48, 3, 1, 16, "학기중", "교내", "매우만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "2학년 진로진학 컨설팅", "대화형", 20250331, 78, 3, 1, 26, "학기중", "교내", "매우만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "서연아트홀", "민간기업", "서울 문화예술 기행(비누향기)", "현장견학형", 20250411, 18, 5, 2, 3, "학기중", "교외", "매우만족", "안전", "", "서울특별시", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "월간 과학", "대화형", 20250424, 10, 2, 0, 1, "학기중", "교내", "매우만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "과학 중점반 멘토-멘티 활동", "대화형", 20250428, 80, 5, 2, 19, "학기중", "교내", "매우만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "과학 탐구 토론회", "캠프형", 20250430, 38, 10, 2, 1, "학기중", "교내", "매우만족", "매우안전", "", "경기 안산", "혼합형 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "리더의 인문학", "강연형", 20250502, 53, 2, 2, 1, "학기중", "교내", "매우만족", "매우안전", "", "안산시 단원구", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "의약계열 입시 설명회", "강연형", 20250502, 50, 2, 0, 1, "학기중", "교내", "매우만족", "매우안전", "", "안산시 단원구", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "아침 과학 세미나", "대화형", 20250512, 20, 5, 2, 1, "학기중", "교내", "매우만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "5월 지리데이", "학과체험형", 20250516, 185, 40, 1, 3, "학기중", "교내", "만족", "매우안전", "", "안산시", "혼합형 진로체험"],
  [2025, "경기도교육청 미래과학교육원", "공공기관/공기업", "미과원 공유학교 프로그램", "현장직업체험형", 20250517, 1, 12, 0, 1, "학기중", "교외", "매우만족", "매우안전", "", "경기 수원", "혼합형 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "기초실험, 응용실험", "강연형", 20250520, 120, 2, 0, 8, "학기중", "교내", "매우만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "상록청소년수련관", "청소년/시민단체", "안산 인벤션", "캠프형", 20250521, 5, 40, 0, 2, "학기중", "교외", "매우만족", "매우안전", "", "경기 안산", "혼합형 진로체험"],
  [2025, "마이아트 뮤지엄", "민간기업", "서울 문화예술 기행(알폰소 무하전)", "현장견학형", 20250523, 18, 5, 2, 3, "학기중", "교외", "매우만족", "안전", "", "서울특별시", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "일본 도쿠시마 학생 본교 방문 교류 활동(1학기)", "대화형", 20250523, 60, 7, 2, 2, "학기중", "교내", "매우만족", "매우안전", "", "경기도 안산시", "오프라인 진로체험"],
  [2025, "윤동주 문학관", "민간기업", "인문학 탐험", "현장견학형", 20250524, 67, 10, 2, 8, "학기중", "교외", "매우만족", "안전", "", "서울특별시", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "바리스타자격증반(2025.05.~2025.11.)", "직업실무체험형", 20250528, 17, 22, 4, 1, "학기중", "교내", "매우만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "자매교 공동연구", "학과체험형", 20250602, 5, 2, 2, 2, "학기중", "교내", "매우만족", "매우안전", "", "경기 안산", "혼합형 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "2학년 자녀와 함께하는 대입 설명회", "강연형", 20250604, 52, 2, 0, 1, "학기중", "교내", "매우만족", "매우안전", "", "안산시 단원구", "오프라인 진로체험"],
  [2025, "경기도안산교육지원청", "공공기관/공기업", "안산 환경한마당", "캠프형", 20250607, 5, 8, 4, 2, "학기중", "교외", "매우만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "세종과학교실", "민간기업", "물리화학의생명 체험캠프", "강연형", 20250612, 60, 3, 1, 3, "학기중", "교내", "매우만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "스쿨 비짓 프로그램", "학과체험형", 20250624, 72, 4, 1, 3, "학기중", "교외", "매우만족", "매우안전", "", "안산시", "오프라인 진로체험"],
  [2025, "달꿈, 오픈스카이에듀", "민간기업", "진로캠프", "캠프형", 20250708, 818, 6, 2, 62, "학기중", "교내", "매우만족", "안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "졸업생 특강(직업인)", "강연형", 20250709, 55, 2, 2, 4, "학기중", "교내", "매우만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "민간기업", "창의 융합 체험교실 (4차 산업혁명 진로탐색 및 직업체험)", "강연형", 20250709, 73, 2, 0, 5, "학기중", "교내", "만족", "안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "민간기업", "창의 융합 체험교실 (4차 산업혁명 진로탐색 및 직업체험)", "강연형", 20250710, 72, 2, 0, 5, "학기중", "교내", "만족", "안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "민간기업", "창의 융합 체험교실 (4차 산업혁명 진로탐색 및 직업체험)", "강연형", 20250711, 86, 2, 0, 7, "학기중", "교내", "만족", "안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "한국과학기술한림원", "민간기업", "한림원 석학과의 만남", "강연형", 20250711, 95, 3, 0, 1, "학기중", "교내", "매우만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "학생강사 미니특강", "강연형", 20250715, 40, 6, 8, 1, "학기중", "교내", "매우만족", "매우안전", "", "안산시 단원구", "오프라인 진로체험"],
  [2025, "창업창직교육원", "민간기업", "비즈업 캠프", "대화형", 20250718, 16, 6, 2, 6, "학기중", "교외", "매우만족", "안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "개인사업장", "비즈업 캠프", "강연형", 20250719, 16, 4, 2, 3, "여름방학기간", "교외", "매우만족", "안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "경기도평생교육진흥원 경기미래교육 양평캠퍼스", "공공기관/공기업", "숙박형 영어문화체험학습", "캠프형", 20250722, 40, 12, 2, 3, "여름방학기간", "교외", "매우만족", "매우안전", "", "양평군", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "일본 모리오카CHUO 국제교육포럼 참가 국제교류학습", "캠프형", 20250822, 2, 80, 10, 1, "학기중", "교외", "매우만족", "안전", "", "일본 모리오카", "혼합형 진로체험"],
  [2025, "인천 개항장 일대 박물관", "민간기업", "인천 근대역사 기행", "현장견학형", 20250822, 16, 5, 2, 2, "학기중", "교외", "매우만족", "안전", "", "인천광역시", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "1학년 자녀와 함께하는 대입 설명회", "강연형", 20250827, 68, 2, 0, 1, "학기중", "교내", "매우만족", "매우안전", "", "안산시 단원구", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "STEAM 융합탐구 프로젝트", "캠프형", 20250829, 30, 15, 6, 12, "학기중", "교내", "매우만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "일본 도쿠시마 학생 본교 방문 교류 활동(2학기)", "대화형", 20250912, 60, 7, 2, 3, "학기중", "교내", "매우만족", "매우안전", "", "경기도 안산시", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "3학년 모의 면접 컨설팅", "대화형", 20250924, 60, 2, 1, 20, "학기중", "교내", "매우만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "한글제자원리특강", "강연형", 20251015, 26, 2, 1, 1, "학기중", "교내", "매우만족", "안전", "", "안산시", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "3학년 이공계 모의 면접 컨설팅", "대화형", 20251016, 20, 2, 1, 10, "학기중", "교내", "매우만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "독서토론 한마당", "대화형", 20251018, 25, 6, 4, 4, "학기중", "교내", "매우만족", "매우안전", "", "안산시 단원구", "오프라인 진로체험"],
  [2025, "창업창직교육원", "민간기업", "창업 허브 캠프", "캠프형", 20251020, 252, 6, 1, 12, "학기중", "교내", "매우만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "예비학자 기획연구", "대화형", 20251021, 28, 10, 10, 1, "학기중", "교내", "만족", "매우안전", "", "안산시 단원구", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "10월 지리데이, 독도주간 독도의 날", "학과체험형", 20251024, 287, 40, 1, 3, "학기중", "교내", "만족", "매우안전", "", "안산시", "혼합형 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "오픈랩 과학교실", "학과체험형", 20251024, 19, 3, 3, 3, "학기중", "교내", "매우만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "융합 주제 탐구 캠프", "캠프형", 20251027, 40, 6, 0, 2, "학기중", "교내", "매우만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "1학년 진로진학 컨설팅", "대화형", 20251029, 42, 3, 1, 14, "학기중", "교내", "매우만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "사제동행 와글와글 독서클럽", "대화형", 20251030, 87, 8, 2, 20, "학기중", "교내", "만족", "안전", "", "안산시 단원구", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "개인사업장", "전각도장만들기 체험 프로그램", "강연형", 20251031, 40, 2, 1, 1, "학기중", "교내", "매우만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "한글사랑특강", "강연형", 20251031, 534, 24, 1, 1, "학기중", "교내", "매우만족", "안전", "", "안산시", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "책식당", "대화형", 20251031, 80, 10, 2, 1, "학기중", "교내", "만족", "매우안전", "", "안산시 단원구", "오프라인 진로체험"],
  [2025, "경기도안산교육지원청", "공공기관/공기업", "안산 사이언스밸리", "학과체험형", 20251101, 5, 18, 10, 2, "학기중", "교외", "매우만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "수원 화성, 융건릉", "공공기관/공기업", "개혁군주 정조의 발자취를 찾아서", "현장견학형", 20251108, 20, 8, 2, 4, "학기중", "교외", "매우만족", "안전", "", "수원시, 화성시", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "졸업생 특강(대학생)", "강연형", 20251114, 534, 2, 0, 25, "학기중", "교내", "만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "DMZ투어(캠프그리브스)", "공공기관/공기업", "DMZ투어, 평화와 생명을 찾아서", "현장견학형", 20251115, 32, 11, 2, 3, "학기중", "교외", "매우만족", "안전", "", "파주시", "오프라인 진로체험"],
  [2025, "창업창직교육원", "민간기업", "진로창업역량강화(컬러 에듀)", "대화형", 20251117, 6, 2, 0, 1, "학기중", "교내", "만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "창업창직교육원", "민간기업", "진로창업역량강화(창업마켓후속활동)", "대화형", 20251121, 11, 2, 1, 1, "학기중", "교내", "만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "진로창업역량강화(청소년노동인권)", "대화형", 20251121, 20, 2, 0, 1, "학기중", "교내", "만족", "매우안전", "", "경기 안산", "오프라인 진로체험"],
  [2025, "경기도교육청 융합교육과", "공공기관/공기업", "경기학생과학학술제", "현장견학형", 20251220, 2, 3, 20, 1, "학기중", "교내", "매우만족", "매우안전", "", "경기 안산", "혼합형 진로체험"],
  [2025, "안중근기념관, 대학로", "민간기업", "서울 역사문화 기행", "현장견학형", 20251220, 20, 8, 2, 1, "학기중", "교외", "매우만족", "안전", "", "서울특별시", "오프라인 진로체험"],
  [2025, "안산강서고등학교", "학교/대학교", "대만 국제교류학습", "캠프형", 20251229, 12, 48, 8, 2, "학기중", "교외", "매우만족", "안전", "", "대만 신베이, 타이베이", "오프라인 진로체험"],
];
