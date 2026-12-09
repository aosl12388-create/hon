function runNewBatchNow(){
  const ss=SpreadsheetApp.openById(SHEET_ID);
  // 1) 본문에서 '4년 연속' 표현 제거
  const bs=ss.getSheetByName('콜드메일 본문'); const bv=bs.getDataRange().getValues();
  const bi=bv.findIndex(r=>String(r[0]).trim()==='본문 (1차)');
  let body=String(bv[bi][1]); const before=body;
  body=body.replace('고용노동부 미래내일일경험 사업을 4년 연속 운영해 온 유디임팩트 홍성훈 PM입니다.','유디임팩트 홍성훈 PM입니다.')
           .replace('- 고용노동부 미래내일일경험 4년 연속 운영기관\n','');
  if(body!==before) bs.getRange(bi+1,2).setValue(body);
  console.log('BODY changed='+(body!==before)+' still4='+(body.indexOf('4년')>=0));
  // 2) 인턴 탭에서 메일 가져오기
  const it=ss.getSheetByName('인턴 수요 기업').getDataRange().getValues();
  const em=n=>{const r=it.find(x=>String(x[1]).indexOf(n)>=0); if(!r) return ''; const m=String(r[10]).match(/[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/); return m?m[0]:'';};
  const list=[
    ['캐논코리아','일반기업','사무기기·영상솔루션','recruit@kr.canon','채용 공고의 HR팀 문의 메일','12월 신입 인턴전형(채용연계형) ~12/15'],
    ['헨켈코리아','일반기업(외국계)','화학·접착제','korea.rpo@henkel.com','인턴 공고문 문의 메일','2027 상반기 체험형 인턴 ~12/22'],
    ['덕산홀딩스(덕산그룹)','일반기업','소재·부품','recruting@oneduksan.com','인턴 공고 전형 문의 메일','채용연계형 동계 인턴십 ~12/14'],
    ['동물자유연대','비영리(사단법인)','동물권','apply@animals.or.kr','채용 공식 메일','활동가 신입·경력 채용'],
    ['(주)엘리스그룹','일반기업','에듀테크',em('엘리스'),'인턴 수요 기업 탭 연락처','교육운영 매니저 채용'],
    ['(주)이공이공','일반기업','로컬·문화',em('이공이공'),'인턴 수요 기업 탭 연락처','경영지원·문화사업 채용']];
  const t=ss.getSheetByName(TRACK_TAB); const tv=t.getDataRange().getValues();
  const have=new Set(tv.slice(1).map(r=>normName_(r[2])));
  const pre=tv.slice(1).filter(r=>String(r[11])==='미발송'&&/@/.test(String(r[9]))).map(r=>r[2]);
  console.log('PRE_READY '+JSON.stringify(pre));
  let no=tv.slice(1).reduce((a,r)=>Math.max(a,Number(r[0])||0),0); const added=[];
  list.forEach(x=>{ if(!x[3]||have.has(normName_(x[0]))){console.log('SKIP '+x[0]+' '+x[3]);return;}
    no++; t.appendRow([no,'',x[0],x[1],x[2],'','10인 이상','',x[5],x[3],x[4],'미발송','','12/9 신규 발굴(인턴·신입 공고)']); added.push(x[0]+' <'+x[3]+'>'); });
  setupTracking(); SpreadsheetApp.flush();
  const nv=t.getDataRange().getDisplayValues();
  const ready=nv.slice(1).filter(r=>r[11]==='미발송'&&/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(r[9].trim())&&r[16]).map(r=>r[2]+' <'+r[9]+'> '+r[16]);
  console.log('ADDED '+JSON.stringify(added)); console.log('READY '+JSON.stringify(ready));
  if(pre.length===0&&ready.length===added.length&&ready.length>0){
    let at=new Date('2026-12-09T16:40:00+09:00'); if(Date.now()>at.getTime()-60000) at=new Date(Date.now()+120000);
    scheduleColdMails(at.toISOString()); console.log('SCHEDULED '+Utilities.formatDate(at,'Asia/Seoul','HH:mm'));
  } else console.log('NOT_SCHEDULED');
}
/**
 * 2027 미래내일일경험 인턴형 사전 수요조사 — 응답 저장용 Apps Script
 * 사용법: script.google.com 새 프로젝트에 이 코드를 붙여 넣고 (응답 시트는 SHEET_ID로 연결)
 *        배포 > 새 배포 > 유형: 웹 앱 / 실행 사용자: 나 / 액세스 권한: 모든 사용자 로 배포
 */

// ===== 설정 =====
const SHEET_ID = '1U0VEdNMrTF1usSbdnCX_Q4b4R-2LxvEdJ14UZlFzDGQ'; // shhong@udimpact.ai 소유 응답 시트
const SHEET_NAME = '수요조사 응답';           // 응답이 쌓일 탭 이름 (없으면 자동 생성)
const NOTIFY_EMAIL = 'shhong@udimpact.ai';     // 새 응답 알림 받을 메일 ('' 로 비우면 알림 끔)

const HEADERS = [
  '접수 일시', '기업명', '사업자등록번호', '기업 유형', '고용보험 피보험자 수',
  '희망 직무', '희망 인원', '희망 시기', '근무지',
  '담당자 성함', '연락처', '이메일', '궁금한 점',
  '개인정보 동의', '참여의향서 발송', '참여의향서 회신', '비고'
];

// 사이트에서 보낸 응답 받기
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    // 콜드메일 링크 추적 (방문·버튼 클릭)
    if (d.kind === 'track') return track_(d);

    // 관리자 페이지(/admin) 요청
    if (d.kind === 'admin') return json_(admin_(d));

    // 스팸 방지: 사람에게 안 보이는 칸이 채워져 있으면 무시
    if (d.website) return json_({ ok: true });

    // 필수 항목 확인
    const need = ['company', 'staff', 'jobs', 'count', 'name', 'phone', 'email'];
    const miss = need.filter(k => !String(d[k] || '').trim());
    if (miss.length) return json_({ ok: false, error: 'missing', fields: miss });

    const sh = sheet_();
    const ts = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
    sh.appendRow([
      ts,
      clean_(d.company), clean_(d.bizno), clean_(d.type), clean_(d.staff),
      clean_(d.jobs), clean_(d.count), clean_(d.when), clean_(d.place),
      clean_(d.name), clean_(d.phone), clean_(d.email), clean_(d.memo),
      d.agree ? '동의' : '미동의', '미발송', '대기', ''
    ]);

    // 응답한 담당자에게 접수 확인 메일 자동 발송
    let ackNote = '';
    try { ackNote = sendAck_(d, ts); } catch (err) { ackNote = '접수 확인 메일 오류: ' + err; }

    // 궁금한 점이 있으면 Q&A로 자동답변하고 「궁금한 점 모음」에 기록
    let qaNote = '';
    try { qaNote = autoReply_(d); } catch (err) { qaNote = '자동답변 오류: ' + err; }

    if (NOTIFY_EMAIL) {
      MailApp.sendEmail({
        to: NOTIFY_EMAIL,
        subject: `[수요조사] 새 응답 — ${clean_(d.company)} (${clean_(d.count)}명)`,
        body:
          `기업명: ${clean_(d.company)}\n기업 유형: ${clean_(d.type)}\n` +
          `희망 직무: ${clean_(d.jobs)}\n희망 인원: ${clean_(d.count)}명 / ${clean_(d.when)}\n` +
          `담당자: ${clean_(d.name)} / ${clean_(d.phone)} / ${clean_(d.email)}\n` +
          `궁금한 점: ${clean_(d.memo) || '-'}${qaNote ? ' → ' + qaNote : ''}\n접수 확인 메일: ${ackNote || '-'}\n\n시트: ${SpreadsheetApp.openById(SHEET_ID).getUrl()}`
      });
    }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// 배포 주소를 브라우저에서 열었을 때 연결 확인용
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.mode && p.key === OPS_KEY) {
    try { return json_(ops_(p.mode, p.data ? JSON.parse(p.data) : null)); }
    catch (err) { return json_({ ok: false, error: String(err) }); }
  }
  return json_({ ok: true, message: '수요조사 접수 중입니다.' });
}

// ===== 데일리 자동 작업용 (키 필요) =====
const OPS_KEY = 'itn7Kq2Wv9Lm4Xr';
function normName_(s) { return String(s || '').replace(/\(주\)|㈜|주식회사|\(사\)|사단법인|재단법인|\(재\)|사회적협동조합|협동조합|\s/g, '').toLowerCase(); }
function ops_(mode, data) {
  const ss = SpreadsheetApp.openById(SHEET_ID), sh = ss.getSheetByName('인턴 수요 기업');
  const v = sh.getDataRange().getValues(); const rows = v.slice(1);
  const cm = ss.getSheetByName('콜드메일 발송 대상'); const cv = cm ? cm.getDataRange().getValues().slice(1) : [];
  if (mode === 'list') {
    return { ok: true,
      names: rows.map(r => String(r[1])).concat(cv.map(r => String(r[2]))),
      needContact: rows.map((r, i) => ({ no: r[0], name: r[1], url: r[7] })).filter((x, i) => !String(rows[i][10]).trim()).slice(0, 40) };
  }
  if (mode === 'add') {
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try {
      const have = new Set(rows.map(r => normName_(r[1])).concat(cv.map(r => normName_(r[2]))));
      let no = Math.max(0, ...rows.map(r => Number(r[0]) || 0)); const added = [], skipped = [];
      (data || []).forEach(d => {
        const k = normName_(d.name); if (!k || have.has(k)) { skipped.push(d.name); return; }
        have.add(k); no++;
        sh.appendRow([no, clean_(d.name), clean_(d.field), clean_(d.basis), clean_(d.job), clean_(d.count), clean_(d.deadline), clean_(d.url),
          clean_(d.judge), '', clean_(d.contact), '데일리 자동 수집 ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'MM-dd') + (d.memo ? ' · ' + clean_(d.memo) : ''), '']);
        added.push(d.name);
      });
      return { ok: true, added: added, skipped: skipped };
    } finally { lock.releaseLock(); }
  }
  if (mode === 'contact') {
    let n = 0;
    (data || []).forEach(d => {
      const i = rows.findIndex(r => normName_(r[1]) === normName_(d.name));
      if (i >= 0 && !String(rows[i][10]).trim() && d.contact) { sh.getRange(i + 2, 11).setValue(clean_(d.contact)); n++; }
    });
    return { ok: true, updated: n };
  }
  if (mode === 'stats') {
    buildDailyStats();
    const st = ss.getSheetByName('일자별 현황').getDataRange().getValues().slice(1);
    const sent = cv.filter(r => String(r[11]).indexOf('발송 완료') >= 0).length;
    return { ok: true, days: st.slice(-3), coldSent: sent, internListed: rows.length,
      internWithContact: rows.filter(r => String(r[10]).trim()).length };
  }
  return { ok: false, error: 'unknown mode' };
}

// 처음 한 번 실행: 탭과 제목 줄을 만들고 권한을 승인받음
function setup() {
  sheet_();
  if (NOTIFY_EMAIL) MailApp.getRemainingDailyQuota();
}

// ===== 내부 함수 =====
function sheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.getRange(1, 1, 1, HEADERS.length)
      .setFontWeight('bold').setBackground('#1f2a5c').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm');
    // 참여의향서 진행 상태는 드롭다운으로 관리
    const n = 1000;
    sh.getRange(2, 15, n, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['미발송', '발송 완료'], true).build());
    sh.getRange(2, 16, n, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['대기', '회신 완료', '미회신'], true).build());
    sh.setColumnWidths(1, HEADERS.length, 130);
    sh.setColumnWidth(13, 260);
  }
  return sh;
}

// 수식 주입 방지 + 길이 제한
function clean_(v) {
  let s = String(v == null ? '' : v).trim().slice(0, 1000);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}


// ===== 안내 탭 + 대시보드 탭 만들기 (한 번만 실행) =====
function buildGuideAndDashboard() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const R = "'" + SHEET_NAME + "'!";
  const EX = R + 'B2:B,"<>[테스트]*"';           // 테스트 응답 제외 조건
  const NAVY = '#1f2a5c', BLUE = '#4f7dff', SOFT = '#eef2ff';

  /* ---------- 안내 탭 ---------- */
  let g = ss.getSheetByName('안내') || ss.getSheetByName('시트1') || ss.getSheetByName('Sheet1') || ss.insertSheet('안내');
  g.setName('안내'); g.clear();
  const guide = [
    ['2027 미래내일일경험 인턴형 사전 수요조사 — 응답 시트 안내'],
    [''],
    ['■ 이 파일은'],
    ['수요조사 사이트(https://udimpact-intern2027.pages.dev)에서 기업이 제출한 응답이 자동으로 쌓이는 시트입니다.'],
    ['응답은 「수요조사 응답」 탭에 한 줄씩 추가됩니다. 응답 칸은 직접 고치지 말고, 진행 관리 칸(O~Q열)만 입력하세요.'],
    ['「대시보드」 탭은 응답이 들어올 때마다 자동으로 다시 계산됩니다.'],
    [''],
    ['■ 탭 구성'],
    ['안내: 지금 보고 계신 탭'],
    ['수요조사 응답: 제출된 응답 원본 (한 기업당 한 줄)'],
    ['대시보드: 기업 유형별, 희망 직무별, 희망 시기별 집계와 참여의향서 진행 현황'],
    [''],
    ['■ 「수요조사 응답」 칸 설명'],
    ['A 접수 일시: 응답이 들어온 시각 (한국 시간)'],
    ['B~E 기업명, 사업자등록번호, 기업 유형, 고용보험 피보험자 수'],
    ['F 희망 직무: 여러 개를 고른 경우 쉼표로 이어서 저장됩니다'],
    ['G~I 희망 인원, 희망 시기, 근무지'],
    ['J~L 담당자 성함, 연락처, 이메일: 참여의향서를 보낼 담당자'],
    ['M 궁금한 점: 기업이 남긴 질문'],
    ['N 개인정보 동의: 수요조사 안내 목적의 개인정보 수집 동의 여부'],
    ['O 참여의향서 발송: 양식을 메일로 보낸 뒤 「발송 완료」로 바꿉니다'],
    ['P 참여의향서 회신: 회신을 받으면 「회신 완료」, 기한이 지나면 「미회신」'],
    ['Q 비고: 통화 내용 등 자유 메모'],
    [''],
    ['■ 운영 메모'],
    ['새 응답이 오면 shhong@udimpact.ai로 알림 메일이 발송됩니다.'],
    ['연결 코드: Apps Script 「2027 인턴형 수요조사 응답 저장」 (shhong@udimpact.ai 소유)'],
    ['「수요조사 응답」 탭 이름과 1행 제목을 바꾸면 저장이 멈출 수 있으니 바꾸지 마세요.'],
    ['기업명이 [테스트]로 시작하는 행은 대시보드 집계에서 빠집니다.'],
    ['담당: 홍성훈 PM'],
    ['최종 수정: ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd')]
  ];
  g.getRange(1, 1, guide.length, 1).setValues(guide).setFontSize(11).setVerticalAlignment('middle');
  g.setColumnWidth(1, 820);
  g.getRange('A1').setFontSize(16).setFontWeight('bold').setFontColor(NAVY);
  guide.forEach((r, i) => { if (String(r[0]).startsWith('■')) g.getRange(i + 1, 1).setFontWeight('bold').setFontColor(BLUE).setFontSize(12); });
  g.setRowHeights(1, guide.length, 24); g.setRowHeight(1, 36);
  g.setHiddenGridlines(true);
  ss.setActiveSheet(g); ss.moveActiveSheet(1);

  /* ---------- 대시보드 탭 ---------- */
  let d = ss.getSheetByName('대시보드') || ss.insertSheet('대시보드');
  d.clear(); d.setHiddenGridlines(true);
  const bar = (cell, rng) => `=IF(${cell}=0,"",SPARKLINE(${cell},{"charttype","bar";"max",MAX(${rng},1);"color1","${BLUE}"}))`;

  d.getRange('A1').setValue('2027 인턴형 사전 수요조사 대시보드').setFontSize(16).setFontWeight('bold').setFontColor(NAVY);
  d.getRange('A2').setValue('응답이 들어올 때마다 자동으로 갱신됩니다. 기업명이 [테스트]로 시작하는 행은 제외합니다.').setFontColor('#6b7280');

  // 핵심 숫자
  const kpi = [
    ['응답 기업', `=COUNTIFS(${R}B2:B,"<>",${EX})`, '곳'],
    ['희망 인원 합계', `=SUMIFS(${R}G2:G,${EX})`, '명'],
    ['사회적경제 기업', `=COUNTIFS(${R}D2:D,"사회적기업",${EX})+COUNTIFS(${R}D2:D,"예비사회적기업",${EX})+COUNTIFS(${R}D2:D,"소셜벤처",${EX})`, '곳'],
    ['참여의향서 발송 완료', `=COUNTIFS(${R}O2:O,"발송 완료",${EX})`, '곳'],
    ['참여의향서 회신 완료', `=COUNTIFS(${R}P2:P,"회신 완료",${EX})`, '곳']
  ];
  d.getRange(4, 1, 1, 5).setValues([kpi.map(k => k[0])]).setFontColor('#ffffff').setBackground(NAVY).setFontWeight('bold').setHorizontalAlignment('center');
  d.getRange(5, 1, 1, 5).setFormulas([kpi.map(k => k[1])]).setFontSize(22).setFontWeight('bold').setHorizontalAlignment('center').setBackground(SOFT).setFontColor(NAVY);
  d.getRange(6, 1, 1, 5).setValues([kpi.map(k => k[2])]).setHorizontalAlignment('center').setBackground(SOFT).setFontColor('#6b7280');
  d.setRowHeight(5, 46);

  // 표 그리기 도우미
  function table(row, col, title, head, labels, f1, f2) {
    d.getRange(row, col).setValue(title).setFontWeight('bold').setFontSize(12).setFontColor(BLUE);
    d.getRange(row + 1, col, 1, head.length).setValues([head]).setFontWeight('bold').setBackground(SOFT).setFontColor(NAVY);
    const first = row + 2, last = first + labels.length - 1;
    labels.forEach((lab, i) => {
      const r = first + i;
      d.getRange(r, col).setValue(lab);
      d.getRange(r, col + 1).setFormula(f1(`${colL(col)}${r}`));
      if (f2) d.getRange(r, col + 2).setFormula(f2(`${colL(col)}${r}`));
      d.getRange(r, col + head.length - 1).setFormula(bar(`${colL(col + 1)}${r}`, `${colL(col + 1)}${first}:${colL(col + 1)}${last}`));
    });
    d.getRange(last + 1, col).setValue('합계').setFontWeight('bold');
    d.getRange(last + 1, col + 1).setFormula(`=SUM(${colL(col + 1)}${first}:${colL(col + 1)}${last})`).setFontWeight('bold');
    if (f2) d.getRange(last + 1, col + 2).setFormula(`=SUM(${colL(col + 2)}${first}:${colL(col + 2)}${last})`).setFontWeight('bold');
    d.getRange(row + 1, col, labels.length + 2, head.length).setBorder(true, true, true, true, false, true, '#d9def0', SpreadsheetApp.BorderStyle.SOLID);
  }
  function colL(n) { return String.fromCharCode(64 + n); }

  const TYPES = ['일반 기업', '사회적기업', '예비사회적기업', '소셜벤처', '벤처기업', '이노비즈 또는 메인비즈', '공공기관 또는 비영리'];
  const JOBS = ['경영 사무', '광고 마케팅', '콘텐츠 기획', '디자인', 'IT와 데이터', 'ESG와 임팩트'];
  const WHEN = ['2027 상반기', '2027 하반기', '시기 무관'];

  table(8, 1, '기업 유형별', ['기업 유형', '기업 수', '희망 인원', '그래프'], TYPES,
    a => `=COUNTIFS(${R}D2:D,${a},${EX})`, a => `=SUMIFS(${R}G2:G,${R}D2:D,${a},${EX})`);
  table(20, 1, '희망 직무별 (여러 개 선택 가능)', ['희망 직무', '기업 수', '그래프'], JOBS,
    a => `=COUNTIFS(${R}F2:F,"*"&${a}&"*",${EX})`, null);
  table(31, 1, '희망 시기별', ['희망 시기', '기업 수', '희망 인원', '그래프'], WHEN,
    a => `=COUNTIFS(${R}H2:H,${a},${EX})`, a => `=SUMIFS(${R}G2:G,${R}H2:H,${a},${EX})`);

  // 최근 응답 5건
  d.getRange('G8').setValue('최근 응답 5건').setFontWeight('bold').setFontSize(12).setFontColor(BLUE);
  d.getRange('G9').setFormula(`=IFERROR(QUERY(${R}A2:P,"select A,B,D,F,G,H,O,P where B is not null and not B starts with '[테스트]' order by A desc limit 5 label A '접수 일시', B '기업명', D '유형', F '희망 직무', G '인원', H '시기', O '발송', P '회신'",0),"아직 응답이 없습니다")`);
  d.getRange('G9:N9').setFontWeight('bold').setBackground(SOFT).setFontColor(NAVY);

  // 열 너비
  d.setColumnWidth(1, 170); d.setColumnWidths(2, 2, 90); d.setColumnWidth(4, 160); d.setColumnWidth(5, 150); d.setColumnWidth(6, 30);
  d.setColumnWidth(7, 140); d.setColumnWidth(8, 160); d.setColumnWidth(9, 120); d.setColumnWidth(10, 220); d.setColumnWidths(11, 2, 90); d.setColumnWidths(13, 2, 80);
  d.getRange('A4:E6').setBorder(true, true, true, true, true, true, '#ffffff', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  ss.setActiveSheet(d); ss.moveActiveSheet(2);
}


// ===== 인턴형 콜드메일 대상 시트 만들기 (한 번만 실행) =====
function buildColdMailSheet() {
  const NAVY = '#1f2a5c', SOFT = '#eef2ff';
  const ss = SpreadsheetApp.create('2027 인턴형 사전 수요조사 콜드메일 대상');
  const sh = ss.getSheets()[0]; sh.setName('발송 대상');
  const head = ['번호','우선순위','기업명','유형','분야','지역','규모(확인값)','추천 직무','이메일','연락 경로·비고','선정 이유','발송 상태','발송일','회신·메모'];
  const R = [
    ['A','베어베터','인증 사회적기업·장애인표준사업장','인쇄·커피·화훼 B2B','서울 성동구','충족','인증 사회적기업(인원 무관) + 종업원 349명. 디자인·사무 직무 상시 운영','브랜드 디자인, 콘텐츠, 경영지원','bearcruit@bearbetter.net','채용 공고에 공개된 메일'],
    ['A','동구밭','사회적기업·장애인표준사업장','친환경 고체 화장품','경기 하남(본사)·서울 성수','충족','국민연금 가입자 141명(2026.5)으로 10인 이상. 자사몰·OEM 확장 중','콘텐츠 마케팅, 이커머스 운영, 디자인','','홈페이지 문의 메일 확인 필요'],
    ['A','웹와치','인증 사회적기업·벤처·이노비즈','웹·모바일 접근성 진단·인증','서울 영등포구','충족','사회적기업·벤처·이노비즈 모두 인원과 무관하게 참여 가능. 서울시 사회적경제 우수기업','IT(접근성 진단), 경영지원','','홈페이지 문의 메일 확인 필요'],
    ['A','의식주의','인증 사회적기업(창의·혁신형)','자원순환 소재·클린뷰티·환경교육 키트','서울 강남구','충족','고용노동부 인증 사회적기업(인원 무관). 2026 서울시 사회적경제 우수기업','브랜드 마케팅, 콘텐츠, ESG 교육 기획','','홈페이지 문의 메일 확인 필요'],
    ['A','코이로','인증 사회적기업(지역사회공헌형)','판촉물·굿즈 기획, 사회적기업 협업 클러스터','서울 강동구','충족','강동구 고용노동부 인증 사회적기업 목록 등재(인원 무관). 서울시 우수기업','상품 기획(MD), 디자인, 영업지원','','강동구청 사회적기업 현황의 대표번호 02-442-7785'],
    ['A','노란들판','인증 사회적기업','실사출력·인쇄디자인','서울 성북구','충족','사회적기업(인원 무관). 서울시 우수기업(2013~)','디자인, 경영지원','','홈페이지·대표번호 확인 필요'],
    ['A','닷(Dot)','B Corp·소셜벤처','점자 디스플레이','서울','충족','임직원 55명(2026.5)으로 10인 이상','해외 마케팅 지원, 콘텐츠, IT','','홈페이지 문의 메일 확인 필요'],
    ['A','아로마티카','B Corp(상장사)','스킨·스칼프케어','서울','충족','상장사로 10인 이상 명확. 정확한 인원은 수요조사에서 확인','광고 마케팅, 콘텐츠, 해외영업 지원','','IR·고객센터 메일 확인 필요'],
    ['A','테스트웍스','사회적기업','AI 데이터·SW 테스트','서울 송파구','충족 유력','언론상 사회적기업, 규모 큰 편. 인증 유지 여부만 확인','IT와 데이터, 경영지원','','홈페이지 문의 메일 확인 필요'],
    ['A','루트에너지','소셜벤처·B Corp','재생에너지 주민참여','서울 성수동','충족 유력','28명(2023 기준). 최신 인원 10인 이상 유지 확인','ESG와 임팩트, 콘텐츠 기획','','홈페이지 문의 메일 확인 필요'],
    ['A','소소한소통','사회적경제기업(서울시 우수)','발달장애인용 쉬운 정보 콘텐츠','서울 금천구','확인 필요','예비사회적기업 이력. 인증 사회적기업 전환 여부 또는 10인 이상인지 확인','콘텐츠 기획, 디자인','','홈페이지 문의 메일 확인 필요'],
    ['B','웰로','소셜벤처','공공정책·지원사업 추천','세종(본사)','충족(경계)','18명(2026.6)이나 최근 감소 추세. 근무지(서울 사무소 여부) 확인','콘텐츠 기획, 데이터','','홈페이지 문의 메일 확인 필요'],
    ['B','오후두시랩','B Corp','AI 탄소회계 솔루션','경기 성남','충족(경계)','11명(2026.6). 10인 유지 또는 벤처기업 인증 여부 확인','ESG와 임팩트, 마케팅','','홈페이지 문의 메일 확인 필요'],
    ['B','기후솔루션','비영리 사단법인','기후 정책 연구·법률','서울 성수동','충족','비영리법인은 참여 대상','리서치, 콘텐츠','','홈페이지 문의 메일 확인 필요'],
    ['B','사회적협동조합 도우누리','사회적협동조합(비영리법인)','돌봄 사회서비스','서울 광진구','충족','사회적협동조합은 비영리법인으로 참여 대상. 사무 직무가 있는지 확인','경영 사무, 콘텐츠','','홈페이지·대표번호 확인 필요'],
    ['B','째깍악어(커넥팅더닷츠)','소셜벤처','아이돌봄 매칭 플랫폼','서울','확인 필요','직영 센터 6곳 운영 등 규모 큰 편. 인원 수치 확인','광고 마케팅, 운영','','홈페이지 문의 메일 확인 필요'],
    ['B','퓨처스콜레','소셜벤처','지식 비즈니스 플랫폼','서울 성수동','확인 필요','인원 10인 이상 또는 벤처기업 인증 여부 확인','광고 마케팅, IT와 데이터','','홈페이지 문의 메일 확인 필요'],
    ['B','식스티헤르츠','소셜벤처','재생에너지 IT 서비스','서울 성수동','확인 필요','인원 10인 이상 또는 벤처기업 인증 여부 확인','IT와 데이터, ESG','','홈페이지 문의 메일 확인 필요'],
    ['B','이큐포올','B Corp·소셜벤처','AI 수어 번역','서울','확인 필요','인원 10인 이상 또는 벤처기업 인증 여부 확인','콘텐츠 기획, IT','','홈페이지 문의 메일 확인 필요'],
    ['B','리하베스트','B Corp','푸드 업사이클링','서울','확인 필요','인원 10인 이상 또는 벤처기업 인증 여부 확인','광고 마케팅, 경영지원','','홈페이지 문의 메일 확인 필요'],
    ['B','토도웍스','B Corp·소셜벤처','휠체어 전동화 키트','서울','확인 필요','인원 10인 이상 또는 벤처기업 인증 여부 확인','디자인, 마케팅','','홈페이지 문의 메일 확인 필요'],
    ['B','트래블러스맵','사회적기업(과거 인증 목록)','공정여행','서울','확인 필요','서울시 혁신형 사회적기업 목록의 인증기업. 현재 인증 유지 여부 확인','여행 콘텐츠, 마케팅','','홈페이지 문의 메일 확인 필요'],
    ['B','터치포굿','사회적기업(과거 인증 목록)','업사이클링·환경교육','서울 마포구','확인 필요','서울시 혁신형 사회적기업 목록의 인증기업. 현재 인증 유지 여부 확인','디자인, 환경교육 기획','','홈페이지 문의 메일 확인 필요'],
    ['B','놀이나무','사회적경제기업(서울시 우수)','교육 콘텐츠·체험 설계','서울 성북구','확인 필요','인증 사회적기업인지 또는 10인 이상인지 확인','교육 콘텐츠 기획, 디자인','','홈페이지 문의 메일 확인 필요'],
    ['B','공감만세','사회적경제기업(서울시 우수)','지속가능 관광·고향사랑기부제','서울 마포구','확인 필요','인증 사회적기업인지 또는 10인 이상인지 확인','콘텐츠 기획, 마케팅','','홈페이지 문의 메일 확인 필요'],
    ['B','맘스커리어','사회적경제기업(서울시 우수)','언론·육아교실','서울 영등포구','확인 필요','인증 사회적기업인지 또는 10인 이상인지 확인','콘텐츠 기획, 마케팅','','홈페이지 문의 메일 확인 필요'],
    ['B','아워스토리','사회적경제기업(서울시 우수)','HRD·AI 교육 기획','서울 구로구','확인 필요','인증 사회적기업인지 또는 10인 이상인지 확인','교육 기획·운영','','홈페이지 문의 메일 확인 필요'],
    ['B','에이티소프트','사회적경제기업(서울시 우수)','시각장애인 전자점자 솔루션','서울 금천구','확인 필요','인증 사회적기업·벤처 여부 또는 10인 이상인지 확인','IT, 경영지원','','홈페이지 문의 메일 확인 필요'],
    ['B','282북스','사회적경제기업(서울시 우수)','예술 치유 프로그램·출판','서울 성동구','확인 필요','인증 사회적기업인지 또는 10인 이상인지 확인','콘텐츠·출판 기획','','홈페이지 문의 메일 확인 필요'],
    ['B','더그린제너레이션','사회적경제기업(서울시 우수)','친환경 소재 패션 브랜드','서울 성북구','확인 필요','인증 사회적기업인지 또는 10인 이상인지 확인','브랜드 마케팅, 디자인','','홈페이지 문의 메일 확인 필요']
  ];
  const rows = R.map((r, i) => [i + 1].concat(r).concat(['미발송', '', '']));
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground(NAVY).setFontColor('#ffffff').setVerticalAlignment('middle');
  sh.getRange(2, 1, rows.length, head.length).setValues(rows).setVerticalAlignment('middle').setWrap(true);
  sh.setFrozenRows(1); sh.setFrozenColumns(3); sh.setRowHeight(1, 32);
  [44, 70, 170, 190, 170, 150, 170, 200, 210, 260, 260, 110, 100, 220].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.getRange(2, 12, 300, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['미발송','발송 완료','리마인드 발송','회신','수요조사 응답','거절·수신거부'], true).build());
  sh.getRange(2, 13, 300, 1).setNumberFormat('yyyy-mm-dd');
  const rules = sh.getConditionalFormatRules();
  const col = sh.getRange('A2:N400');
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$L2="수요조사 응답"').setBackground('#e5f7ef').setRanges([col]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$L2="거절·수신거부"').setBackground('#f3f4f6').setFontColor('#9ca3af').setRanges([col]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$B2="A"').setBold(true).setRanges([sh.getRange('C2:C400')]).build());
  sh.setConditionalFormatRules(rules);

  /* 메일 본문 탭 */
  const m = ss.insertSheet('메일 본문');
  const body = [
    ['구분','내용'],
    ['제목 (1차)','(광고) [유디임팩트] 2027 미래내일일경험 인턴형, 인턴 수당 부담 없이 청년 인턴과 함께할 기업을 찾습니다'],
    ['본문 (1차)', [
      '안녕하세요, {기업명} 담당자님.',
      '고용노동부 미래내일일경험 사업을 4년 연속 운영해 온 유디임팩트 홍성훈 PM입니다.',
      '',
      '2027년 미래내일일경험 인턴형 사업을 앞두고, 함께하실 기업의 인턴 수요를 미리 여쭙고자 연락드렸습니다.',
      '',
      '■ 인턴형 사업은',
      '- 만 15~34세 미취업 청년이 8주간 기업에서 실무를 경험하는 고용노동부 사업입니다.',
      '- 인턴 수당은 정부 예산에서 지급되어, 기업 부담은 0원입니다.',
      '- 기업에는 인턴 1명당 기업 지원금 40만원, 멘토 1명당 멘토 수당 30만원이 지원됩니다. (2026년 기준)',
      '- 모집, 서류 정리, 사전 직무교육, 출결, 정산은 운영기관인 유디임팩트가 함께 맡습니다.',
      '',
      '■ 이런 기업에 잘 맞습니다',
      '- 마케팅, 콘텐츠, 디자인, 경영지원, ESG 등 실무를 함께할 청년이 필요한 곳',
      '- 사회적 가치를 함께 나눌 청년 인재를 미리 만나 보고 싶은 곳',
      '',
      '■ 사전 수요조사 (3분)',
      'https://udimpact-intern2027.pages.dev',
      '정식 신청이 아니며, 참여 여부는 공고 확정 후 결정하시면 됩니다.',
      '',
      '■ 유디임팩트는',
      '- 미래내일일경험 4년 연속 운영기관, 정부지원사업 전문 운영기관',
      '- B Corp 인증, 2026 사회적기업의 날 고용노동부 장관 표창',
      '',
      '궁금하신 점은 이 메일에 회신하시거나 hanauniv@udimpact.ai로 연락 주세요.',
      '감사합니다.',
      '',
      '홍성훈 드림',
      '유디임팩트 PM | hanauniv@udimpact.ai',
      '',
      '※ 본 메일은 {기업명} 홈페이지 등에 공개된 연락처로 발송되었습니다. 더 이상 받지 않으시려면 "수신거부"라고 회신해 주세요.'
    ].join('\n')],
    ['제목 (리마인드)','(광고) [유디임팩트] 2027 인턴형 사전 수요조사, 3분이면 충분합니다'],
    ['본문 (리마인드)', [
      '안녕하세요, {기업명} 담당자님. 유디임팩트 홍성훈 PM입니다.',
      '',
      '지난번 안내드린 2027 미래내일일경험 인턴형 사전 수요조사를 다시 한번 전해 드립니다.',
      '인턴 수당은 정부가 지급하고, 회사는 인턴 1명당 기업 지원금 40만원과 멘토 수당을 받는 구조입니다. (2026년 기준)',
      '',
      '사전 수요조사: https://udimpact-intern2027.pages.dev',
      '정식 신청이 아니며, 응답해 주시면 참여의향서 양식이 나오는 대로 먼저 보내 드리겠습니다.',
      '',
      '감사합니다.',
      '홍성훈 드림 | 유디임팩트 PM | hanauniv@udimpact.ai',
      '',
      '※ 더 이상 받지 않으시려면 "수신거부"라고 회신해 주세요.'
    ].join('\n')],
    ['발송 전 확인', [
      '- {기업명}은 실제 기업명으로 바꿔서 보냅니다.',
      '- 받는 사람이 여러 곳이면 숨은참조(BCC)로 보내거나 한 곳씩 보냅니다.',
      '- 제목의 (광고) 표시와 맨 아래 수신거부 안내는 지우지 않습니다.',
      '- 수신거부 회신이 오면 「발송 대상」 탭 상태를 「거절·수신거부」로 바꾸고 다시 보내지 않습니다.',
      '- 참여 조건(2026년 기준): 고용보험 피보험자 10인 이상 기업, 공공기관, 비영리법인 등. 일부 인증 기업은 예외가 있어 수요조사에서 확인합니다.'
    ].join('\n')]
  ];
  m.getRange(1, 1, body.length, 2).setValues(body).setVerticalAlignment('top').setWrap(true);
  m.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground(NAVY).setFontColor('#ffffff');
  m.getRange(2, 1, body.length - 1, 1).setFontWeight('bold').setBackground(SOFT);
  m.setColumnWidth(1, 140); m.setColumnWidth(2, 760); m.setFrozenRows(1);

  /* 안내 탭 */
  const g = ss.insertSheet('안내', 0);
  const guide = [
    ['2027 미래내일일경험 인턴형 사전 수요조사 — 콜드메일 대상 시트'],[''],
    ['■ 탭 구성'],
    ['발송 대상: 메일을 보낼 기업 목록과 발송 상태 관리 (우선순위 A부터 발송 권장)'],
    ['메일 본문: 1차 메일과 리마인드 메일 제목·본문, 발송 전 확인 사항'],[''],
    ['■ 사용 방법'],
    ['1. 「이메일」 칸이 비어 있는 기업은 홈페이지 하단·채용 페이지에서 공개 메일을 확인해 채웁니다.'],
    ['2. 메일을 보낸 뒤 「발송 상태」를 「발송 완료」로 바꾸고 발송일을 적습니다.'],
    ['3. 1주 뒤 회신이 없으면 리마인드 메일을 보내고 상태를 「리마인드 발송」으로 바꿉니다.'],
    ['4. 수요조사 응답이 들어오면 「수요조사 응답」으로 바꿉니다. 행이 초록색으로 표시됩니다.'],[''],
    ['■ 참고'],
    ['- 목록은 공개 자료(언론 보도, 서울시 사회적경제 우수기업 명단, B Corp 인증 보도, 헤이그라운드 입주사 소개)를 바탕으로 1차 정리한 것입니다.'],
    ['- 규모(고용보험 피보험자 10인 이상)는 「규모(확인값)」 칸에 근거가 있는 곳만 적었고, 나머지는 발송 전 확인이 필요합니다.'],
    ['- 수요조사 응답 시트: 2027 인턴형 사전 수요조사 응답 (shhong@udimpact.ai)'],
    ['- 담당: 홍성훈 PM | 작성: ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd')]
  ];
  g.getRange(1, 1, guide.length, 1).setValues(guide).setFontSize(11);
  g.setColumnWidth(1, 900); g.getRange('A1').setFontSize(16).setFontWeight('bold').setFontColor(NAVY);
  guide.forEach((r, i) => { if (String(r[0]).startsWith('■')) g.getRange(i + 1, 1).setFontWeight('bold').setFontColor('#4f7dff'); });
  g.setHiddenGridlines(true);
  Logger.log('만든 시트: ' + ss.getUrl());
  return ss.getUrl();
}


// ===== 콜드메일 시트를 수요조사 응답 시트로 합치기 (한 번만 실행) =====
function mergeColdMailIntoSurvey() {
  const SRC_ID = '1UeH0Zme5sI1zrGogfrIK0RRtOgyr57PQBF3_zHH3sF4';
  const src = SpreadsheetApp.openById(SRC_ID), dst = SpreadsheetApp.openById(SHEET_ID);
  const pairs = [['발송 대상', '콜드메일 발송 대상'], ['메일 본문', '콜드메일 본문']];
  pairs.forEach(([from, to]) => {
    const old = dst.getSheetByName(to); if (old) dst.deleteSheet(old);
    const s = src.getSheetByName(from).copyTo(dst); s.setName(to);
  });
  // 수요조사 응답 여부 자동 표시 (기업명이 응답 탭에 있으면 "응답")
  const t = dst.getSheetByName('콜드메일 발송 대상');
  t.getRange('O1').setValue('수요조사 응답(자동)').setFontWeight('bold').setBackground('#1f2a5c').setFontColor('#ffffff');
  t.getRange('O2').setFormula("=ARRAYFORMULA(IF(C2:C=\"\",\"\",IF(COUNTIF('수요조사 응답'!B2:B,\"*\"&C2:C&\"*\")>0,\"응답\",\"\")))");
  t.setColumnWidth(15, 130);
  const rules = t.getConditionalFormatRules();
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('응답').setBackground('#e5f7ef').setFontColor('#16a06b').setBold(true).setRanges([t.getRange('O2:O400')]).build());
  t.setConditionalFormatRules(rules);
  // 탭 순서: 안내, 대시보드, 수요조사 응답, 콜드메일 발송 대상, 콜드메일 본문
  ['안내', '대시보드', '수요조사 응답', '콜드메일 발송 대상', '콜드메일 본문'].forEach((n, i) => { const s = dst.getSheetByName(n); if (s) { dst.setActiveSheet(s); dst.moveActiveSheet(i + 1); } });
  // 안내 탭에 설명 추가
  const g = dst.getSheetByName('안내');
  if (g && g.createTextFinder('콜드메일 발송 대상:').findNext() == null) {
    const cell = g.createTextFinder('대시보드: 기업 유형별').findNext();
    const at = cell ? cell.getRow() + 1 : g.getLastRow() + 1;
    g.insertRowsAfter(at - 1, 2);
    g.getRange(at, 1, 2, 1).setValues([
      ['콜드메일 발송 대상: 수요조사 안내 메일을 보낼 기업 목록과 발송 상태. 마지막 칸은 응답이 들어오면 자동으로 「응답」 표시'],
      ['콜드메일 본문: 1차·리마인드 메일 제목과 본문, 발송 전 확인 사항']
    ]).setFontWeight('normal').setFontColor('#000000').setFontSize(11);
  }
  dst.setActiveSheet(dst.getSheetByName('콜드메일 발송 대상'));
  Logger.log('합친 시트: ' + dst.getUrl());
}


// ===== 콜드메일 링크 추적: 홈페이지 방문·버튼 클릭 기록 =====
const TRACK_TAB = '콜드메일 발송 대상';
const LOG_TAB = '방문 기록';
const SITE_URL = 'https://udimpact-intern2027.pages.dev';
const TRACK_EVENTS = { visit: '홈페이지 방문', cta: '수요조사 참여 버튼 클릭', submit: '수요조사 제출' };

function track_(d) {
  const code = String(d.code || '').toLowerCase();
  if (!/^[a-z0-9]{4,12}$/.test(code) || !TRACK_EVENTS[d.ev]) return json_({ ok: false });
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const t = ss.getSheetByName(TRACK_TAB);
  const hit = t.getRange('P2:P').createTextFinder(code).matchEntireCell(true).findNext();
  if (!hit) return json_({ ok: false });            // 모르는 코드는 기록하지 않음
  const company = t.getRange(hit.getRow(), 3).getValue();
  const log = ss.getSheetByName(LOG_TAB);
  log.appendRow([new Date(), code, company, TRACK_EVENTS[d.ev], clean_(d.where).slice(0, 40), clean_(d.dev).slice(0, 20)]);
  return json_({ ok: true });
}

function newCode_(used) {
  const abc = 'abcdefghjkmnpqrstuvwxyz23456789';
  let c;
  do { c = ''; for (let i = 0; i < 6; i++) c += abc[Math.floor(Math.random() * abc.length)]; } while (used.has(c));
  used.add(c);
  return c;
}

// 처음 한 번 실행: 추적 칸·방문 기록 탭을 만들고, 기업마다 추적코드를 붙임
// 다시 실행해도 기존 코드·기록은 그대로 두고, 새로 추가된 기업에만 코드를 붙임
function setupTracking() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const t = ss.getSheetByName(TRACK_TAB);
  const NAVY = '#1f2a5c';

  // 1) 방문 기록 탭
  let log = ss.getSheetByName(LOG_TAB);
  if (!log) {
    log = ss.insertSheet(LOG_TAB);
    log.getRange(1, 1, 1, 6).setValues([['시각', '추적코드', '기업명', '행동', '누른 위치', '기기']])
      .setFontWeight('bold').setBackground(NAVY).setFontColor('#ffffff');
    log.setFrozenRows(1);
    log.getRange('A2:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');
    [150, 90, 180, 170, 120, 80].forEach((w, i) => log.setColumnWidth(i + 1, w));
  }

  // 2) 발송 대상 탭 추적 칸 (P~W)
  const head = ['추적코드', '개인 링크 (메일에 넣을 주소)', '방문 횟수', '첫 방문', '마지막 방문', '참여 버튼 클릭', '첫 클릭', '링크로 제출'];
  t.getRange(1, 16, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#4f7dff').setFontColor('#ffffff').setWrap(true).setVerticalAlignment('middle');

  const last = t.getLastRow();
  const names = t.getRange(2, 3, last - 1, 1).getValues();
  const codeR = t.getRange(2, 16, last - 1, 1);
  const codes = codeR.getValues();
  const used = new Set(codes.flat().filter(String));
  codes.forEach((r, i) => { if (!r[0] && names[i][0]) r[0] = newCode_(used); });
  codeR.setValues(codes);

  const L = `'${LOG_TAB}'`;
  t.getRange('Q2').setFormula(`=MAP(P2:P,LAMBDA(c,IF(c="","","${SITE_URL}/?c="&c)))`);
  t.getRange('R2').setFormula(`=MAP(P2:P,LAMBDA(c,IF(c="","",COUNTIFS(${L}!B:B,c,${L}!D:D,"${TRACK_EVENTS.visit}"))))`);
  t.getRange('S2').setFormula(`=MAP(P2:P,LAMBDA(c,IF(c="","",IFERROR(1/(1/MINIFS(${L}!A:A,${L}!B:B,c,${L}!D:D,"${TRACK_EVENTS.visit}")),""))))`);
  t.getRange('T2').setFormula(`=MAP(P2:P,LAMBDA(c,IF(c="","",IFERROR(1/(1/MAXIFS(${L}!A:A,${L}!B:B,c,${L}!D:D,"${TRACK_EVENTS.visit}")),""))))`);
  t.getRange('U2').setFormula(`=MAP(P2:P,LAMBDA(c,IF(c="","",COUNTIFS(${L}!B:B,c,${L}!D:D,"${TRACK_EVENTS.cta}"))))`);
  t.getRange('V2').setFormula(`=MAP(P2:P,LAMBDA(c,IF(c="","",IFERROR(1/(1/MINIFS(${L}!A:A,${L}!B:B,c,${L}!D:D,"${TRACK_EVENTS.cta}")),""))))`);
  t.getRange('W2').setFormula(`=MAP(P2:P,LAMBDA(c,IF(c="","",IF(COUNTIFS(${L}!B:B,c,${L}!D:D,"${TRACK_EVENTS.submit}")>0,"제출",""))))`);
  t.getRange('S2:T400').setNumberFormat('mm/dd hh:mm');
  t.getRange('V2:V400').setNumberFormat('mm/dd hh:mm');
  t.getRange('P2:W400').setVerticalAlignment('middle');
  t.setColumnWidth(16, 80); t.setColumnWidth(17, 300);
  [18, 19, 20, 21, 22, 23].forEach(c => t.setColumnWidth(c, 95));

  // 방문·클릭·제출 칸 색
  const rules = t.getConditionalFormatRules().filter(r => {
    const a = r.getRanges()[0].getA1Notation(); return !/^[RUW]2/.test(a);
  });
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND(ISNUMBER($R2),$R2>0)').setBackground('#e3ecff').setFontColor('#1f3fa8').setBold(true).setRanges([t.getRange('R2:T400')]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND(ISNUMBER($U2),$U2>0)').setBackground('#fff1d6').setFontColor('#8a5a00').setBold(true).setRanges([t.getRange('U2:V400')]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('제출').setBackground('#d9f5e3').setFontColor('#137a3c').setBold(true).setRanges([t.getRange('W2:W400')]).build());
  t.setConditionalFormatRules(rules);

  // 3) 메일 본문: 공용 주소를 개인 링크로
  const m = ss.getSheetByName('콜드메일 본문');
  const mv = m.getDataRange().getValues();
  mv.forEach((r, i) => {
    let s = String(r[1]);
    const o = s;
    s = s.replace(`■ 사전 수요조사 (3분)\n${SITE_URL}`, `■ 사전 수요조사 (3분)\n▶ 수요조사 페이지 바로가기: {개인 링크}`);
    s = s.replace(`사전 수요조사: ${SITE_URL}`, `▶ 사전 수요조사 바로가기: {개인 링크}`);
    if (r[0] === '발송 전 확인' && s.indexOf('{개인 링크}') < 0) {
      s = s.replace('- {기업명}은 실제 기업명으로 바꿔서 보냅니다.',
        '- {기업명}은 실제 기업명으로 바꿔서 보냅니다.\n- {개인 링크}는 「콜드메일 발송 대상」 탭 Q칸의 그 회사 주소로 바꿔 넣습니다. 다른 회사 주소를 넣으면 방문 기록이 그 회사로 잡힙니다.\n- 한 메일에 여러 회사를 함께 넣지 않습니다. 개인 링크가 회사마다 달라서 한 곳씩 보내야 합니다.');
    }
    if (s !== o) m.getRange(i + 1, 2).setValue(s);
  });

  // 4) 안내 탭 설명
  const g = ss.getSheetByName('안내');
  const gv = g.getRange('A1:A80').getValues().flat();
  if (gv.indexOf('■ 콜드메일 링크 추적') < 0) {
    const end = g.getLastRow() + 2;
    const add = [
      ['■ 콜드메일 링크 추적'],
      ['콜드메일에는 회사마다 다른 개인 링크(「콜드메일 발송 대상」 Q칸)를 넣습니다.'],
      ['그 링크로 홈페이지에 들어오면 R~T칸(방문 횟수·첫 방문·마지막 방문)이, 페이지 안의 「수요조사 참여」 버튼을 누르면 U~V칸이, 제출까지 하면 W칸이 자동으로 채워집니다.'],
      ['자세한 기록(언제, 어느 버튼, 휴대폰/PC)은 「방문 기록」 탭에 한 줄씩 쌓입니다. 같은 사람이 같은 창에서 새로 고침한 것은 한 번으로 셉니다.'],
      ['메일 보안 프로그램이 링크를 미리 열어 보는 경우는 기록되지 않도록 화면이 실제로 열렸을 때만 셉니다.'],
      ['새 기업을 추가했다면 Apps Script에서 setupTracking을 한 번 더 실행하면 새 기업에만 코드가 붙습니다.']
    ];
    g.getRange(end, 1, add.length, 1).setValues(add).setFontSize(11).setWrap(true);
    g.getRange(end, 1).setFontWeight('bold').setFontColor('#4f7dff');
  }

  // 탭 순서: 방문 기록은 맨 끝
  ss.setActiveSheet(log); ss.moveActiveSheet(ss.getSheets().length);
  ss.setActiveSheet(t);
  Logger.log('추적 설정 완료: ' + ss.getUrl());
}


// ===== 발송 대상을 인턴형 참여기업 기준(2026 시행지침)으로 다시 정리 =====
// 기존 이메일·발송 상태·발송일·메모는 기업명이 같으면 그대로 옮김
function rebuildTargets() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const t = ss.getSheetByName('콜드메일 발송 대상');
  const NAVY = '#1f2a5c';

  // 기존 값 보관 (기업명 기준)
  const old = {};
  const ov = t.getRange(2, 1, Math.max(t.getLastRow() - 1, 1), 14).getValues();
  ov.forEach(r => { const n = String(r[2]).trim(); if (n) old[n] = { email: r[8], st: r[11], dt: r[12], memo: r[13] }; });

  // [우선순위, 기업명, 유형, 분야, 지역, 판정, 판정 근거·메모, 추천 직무, 이메일, 연락 경로]
  const R = [
    ['A','베어베터','인증 사회적기업·장애인표준사업장','인쇄·커피·화훼 B2B','서울 성동구','충족','인증 사회적기업(인원 무관) + 종업원 349명. 디자인·사무 직무 상시 운영','브랜드 디자인, 콘텐츠, 경영지원','bearcruit@bearbetter.net','채용 공고에 공개된 메일'],
    ['A','동구밭','사회적기업·장애인표준사업장','친환경 고체 화장품','경기 하남(본사)·서울 성수','충족','국민연금 가입자 141명(2026.5)으로 10인 이상. 자사몰·OEM 확장 중','콘텐츠 마케팅, 이커머스 운영, 디자인','','홈페이지 문의 메일 확인 필요'],
    ['A','웹와치','인증 사회적기업·벤처·이노비즈','웹·모바일 접근성 진단·인증','서울 영등포구','충족','사회적기업·벤처·이노비즈 모두 인원과 무관하게 참여 가능. 서울시 사회적경제 우수기업','IT(접근성 진단), 경영지원','','홈페이지 문의 메일 확인 필요'],
    ['A','의식주의','인증 사회적기업(창의·혁신형)','자원순환 소재·클린뷰티·환경교육 키트','서울 강남구','충족','고용노동부 인증 사회적기업(인원 무관). 2026 서울시 사회적경제 우수기업','브랜드 마케팅, 콘텐츠, ESG 교육 기획','','홈페이지 문의 메일 확인 필요'],
    ['A','코이로','인증 사회적기업(지역사회공헌형)','판촉물·굿즈 기획, 사회적기업 협업 클러스터','서울 강동구','충족','강동구 고용노동부 인증 사회적기업 목록 등재(인원 무관). 서울시 우수기업','상품 기획(MD), 디자인, 영업지원','','강동구청 사회적기업 현황의 대표번호 02-442-7785'],
    ['A','노란들판','인증 사회적기업','실사출력·인쇄디자인','서울 성북구','충족','사회적기업(인원 무관). 서울시 우수기업(2013~)','디자인, 경영지원','','홈페이지·대표번호 확인 필요'],
    ['A','닷(Dot)','B Corp·소셜벤처','점자 디스플레이','서울','충족','임직원 55명(2026.5)으로 10인 이상','해외 마케팅 지원, 콘텐츠, IT','','홈페이지 문의 메일 확인 필요'],
    ['A','아로마티카','B Corp(상장사)','스킨·스칼프케어','서울','충족','상장사로 10인 이상 명확. 정확한 인원은 수요조사에서 확인','광고 마케팅, 콘텐츠, 해외영업 지원','','IR·고객센터 메일 확인 필요'],
    ['A','테스트웍스','사회적기업','AI 데이터·SW 테스트','서울 송파구','충족 유력','언론상 사회적기업, 규모 큰 편. 인증 유지 여부만 확인','IT와 데이터, 경영지원','','홈페이지 문의 메일 확인 필요'],
    ['A','루트에너지','소셜벤처·B Corp','재생에너지 주민참여','서울 성수동','충족 유력','28명(2023 기준). 최신 인원 10인 이상 유지 확인','ESG와 임팩트, 콘텐츠 기획','','홈페이지 문의 메일 확인 필요'],
    ['A','소소한소통','사회적경제기업(서울시 우수)','발달장애인용 쉬운 정보 콘텐츠','서울 금천구','확인 필요','예비사회적기업 이력. 인증 사회적기업 전환 여부 또는 10인 이상인지 확인','콘텐츠 기획, 디자인','','홈페이지 문의 메일 확인 필요'],
    ['B','웰로','소셜벤처','공공정책·지원사업 추천','세종(본사)','충족(경계)','18명(2026.6)이나 최근 감소 추세. 근무지(서울 사무소 여부) 확인','콘텐츠 기획, 데이터','','홈페이지 문의 메일 확인 필요'],
    ['B','오후두시랩','B Corp','AI 탄소회계 솔루션','경기 성남','충족(경계)','11명(2026.6). 10인 유지 또는 벤처기업 인증 여부 확인','ESG와 임팩트, 마케팅','','홈페이지 문의 메일 확인 필요'],
    ['B','기후솔루션','비영리 사단법인','기후 정책 연구·법률','서울 성수동','충족','비영리법인은 참여 대상','리서치, 콘텐츠','','홈페이지 문의 메일 확인 필요'],
    ['B','사회적협동조합 도우누리','사회적협동조합(비영리법인)','돌봄 사회서비스','서울 광진구','충족','사회적협동조합은 비영리법인으로 참여 대상. 사무 직무가 있는지 확인','경영 사무, 콘텐츠','','홈페이지·대표번호 확인 필요'],
    ['B','째깍악어(커넥팅더닷츠)','소셜벤처','아이돌봄 매칭 플랫폼','서울','확인 필요','직영 센터 6곳 운영 등 규모 큰 편. 인원 수치 확인','광고 마케팅, 운영','','홈페이지 문의 메일 확인 필요'],
    ['B','퓨처스콜레','소셜벤처','지식 비즈니스 플랫폼','서울 성수동','확인 필요','인원 10인 이상 또는 벤처기업 인증 여부 확인','광고 마케팅, IT와 데이터','','홈페이지 문의 메일 확인 필요'],
    ['B','식스티헤르츠','소셜벤처','재생에너지 IT 서비스','서울 성수동','확인 필요','인원 10인 이상 또는 벤처기업 인증 여부 확인','IT와 데이터, ESG','','홈페이지 문의 메일 확인 필요'],
    ['B','이큐포올','B Corp·소셜벤처','AI 수어 번역','서울','확인 필요','인원 10인 이상 또는 벤처기업 인증 여부 확인','콘텐츠 기획, IT','','홈페이지 문의 메일 확인 필요'],
    ['B','리하베스트','B Corp','푸드 업사이클링','서울','확인 필요','인원 10인 이상 또는 벤처기업 인증 여부 확인','광고 마케팅, 경영지원','','홈페이지 문의 메일 확인 필요'],
    ['B','토도웍스','B Corp·소셜벤처','휠체어 전동화 키트','서울','확인 필요','인원 10인 이상 또는 벤처기업 인증 여부 확인','디자인, 마케팅','','홈페이지 문의 메일 확인 필요'],
    ['B','트래블러스맵','사회적기업(과거 인증 목록)','공정여행','서울','확인 필요','서울시 혁신형 사회적기업 목록의 인증기업. 현재 인증 유지 여부 확인','여행 콘텐츠, 마케팅','','홈페이지 문의 메일 확인 필요'],
    ['B','터치포굿','사회적기업(과거 인증 목록)','업사이클링·환경교육','서울 마포구','확인 필요','서울시 혁신형 사회적기업 목록의 인증기업. 현재 인증 유지 여부 확인','디자인, 환경교육 기획','','홈페이지 문의 메일 확인 필요'],
    ['B','놀이나무','사회적경제기업(서울시 우수)','교육 콘텐츠·체험 설계','서울 성북구','확인 필요','인증 사회적기업인지 또는 10인 이상인지 확인','교육 콘텐츠 기획, 디자인','','홈페이지 문의 메일 확인 필요'],
    ['B','공감만세','사회적경제기업(서울시 우수)','지속가능 관광·고향사랑기부제','서울 마포구','확인 필요','인증 사회적기업인지 또는 10인 이상인지 확인','콘텐츠 기획, 마케팅','','홈페이지 문의 메일 확인 필요'],
    ['B','맘스커리어','사회적경제기업(서울시 우수)','언론·육아교실','서울 영등포구','확인 필요','인증 사회적기업인지 또는 10인 이상인지 확인','콘텐츠 기획, 마케팅','','홈페이지 문의 메일 확인 필요'],
    ['B','아워스토리','사회적경제기업(서울시 우수)','HRD·AI 교육 기획','서울 구로구','확인 필요','인증 사회적기업인지 또는 10인 이상인지 확인','교육 기획·운영','','홈페이지 문의 메일 확인 필요'],
    ['B','에이티소프트','사회적경제기업(서울시 우수)','시각장애인 전자점자 솔루션','서울 금천구','확인 필요','인증 사회적기업·벤처 여부 또는 10인 이상인지 확인','IT, 경영지원','','홈페이지 문의 메일 확인 필요'],
    ['B','282북스','사회적경제기업(서울시 우수)','예술 치유 프로그램·출판','서울 성동구','확인 필요','인증 사회적기업인지 또는 10인 이상인지 확인','콘텐츠·출판 기획','','홈페이지 문의 메일 확인 필요'],
    ['B','더그린제너레이션','사회적경제기업(서울시 우수)','친환경 소재 패션 브랜드','서울 성북구','확인 필요','인증 사회적기업인지 또는 10인 이상인지 확인','브랜드 마케팅, 디자인','','홈페이지 문의 메일 확인 필요']
  ];

  const head = ['번호','우선순위','기업명','유형','분야','지역','참여 기준 판정','판정 근거·메모','추천 직무','이메일','연락 경로','발송 상태','발송일','회신·메모'];
  const rows = R.map((r, i) => {
    const o = old[r[1]] || old[r[1].replace(/\(.*\)/, '')] || {};
    return [i + 1, r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], o.email || r[8], r[9], o.st || '미발송', o.dt || '', o.memo || ''];
  });

  t.getRange('A2:N400').clearContent().clearDataValidations();
  t.getRange(1, 1, 1, 14).setValues([head]).setFontWeight('bold').setBackground(NAVY).setFontColor('#ffffff').setWrap(true).setVerticalAlignment('middle');
  t.getRange(2, 1, rows.length, 14).setValues(rows).setVerticalAlignment('middle').setWrap(true);
  t.getRange(2, 12, 300, 1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['미발송','발송 완료','리마인드 발송','회신','수요조사 응답','거절·수신거부','발송 제외'], true).build());
  t.getRange(2, 7, 300, 1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['충족','충족 유력','충족(경계)','확인 필요','부적합'], true).build());
  t.getRange(2, 13, 300, 1).setNumberFormat('yyyy-mm-dd');
  [45, 60, 170, 190, 190, 140, 90, 330, 190, 200, 200, 95, 90, 180].forEach((w, i) => t.setColumnWidth(i + 1, w));

  const keep = t.getConditionalFormatRules().filter(r => !/^G2/.test(r.getRanges()[0].getA1Notation()));
  const G = t.getRange('G2:G400');
  keep.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('충족').setBackground('#d9f5e3').setFontColor('#137a3c').setBold(true).setRanges([G]).build());
  keep.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('충족 유력').setBackground('#e8f5d9').setFontColor('#3d7a13').setRanges([G]).build());
  keep.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('충족(경계)').setBackground('#fff1d6').setFontColor('#8a5a00').setRanges([G]).build());
  keep.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('확인 필요').setBackground('#fdf6c8').setFontColor('#7a6a00').setRanges([G]).build());
  keep.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('부적합').setBackground('#fde2e2').setFontColor('#a32020').setRanges([G]).build());
  t.setConditionalFormatRules(keep);

  // 참여 기준 탭
  let c = ss.getSheetByName('참여 기준');
  if (!c) c = ss.insertSheet('참여 기준'); else c.clear();
  const C = [
    ['2027 인턴형 참여기업 기준 (2026년 청년 일경험 지원사업 시행지침 기준, 2027 지침 나오면 다시 확인)'],
    [''],
    ['■ 참여할 수 있는 곳'],
    ['고용보험 피보험자 10인 이상 기업, 공공기관, 지방공기업, 비영리단체, 비영리법인 등'],
    ['피보험자 수는 참여 신청 직전 월말 기준. 본사가 지점을 묶어 신청하면 청년이 실제 일하는 사업장이 10인 이상이어야 함'],
    ['10인 미만이어도 참여 가능: 벤처기업, 이노비즈·메인비즈 인증 기업, 인증 사회적기업(사회적기업 육성법)'],
    ['예비사회적기업, 일반 협동조합, B Corp, 소셜벤처라는 이름만으로는 예외가 아님 → 10인 이상이거나 위 인증이 있어야 함'],
    ['사회적협동조합은 비영리법인이라 참여 대상'],
    [''],
    ['■ 참여할 수 없는 곳'],
    ['1. 유흥·사행 관련 업종(주점, 갬블링, 무도장, 노래연습장 등). 호텔업·휴양콘도는 가능'],
    ['2. 근로자 파견업, 임시·일용 인력 공급업 등 근로자를 직접 쓰지 않는 사업주'],
    ['3. 체불사업주 명단 공개 중인 곳, 상습체불사업주'],
    ['4. 중대재해 명단 공표 사업장(공표일부터 1년, 심의위원회 결정으로 예외 가능)'],
    ['5. 초·중·고, 대학 등 학교'],
    ['6. 2024~2025년 직장 내 성희롱·괴롭힘으로 과태료 처분을 받은 사업주'],
    ['7. 그 밖에 중대한 사회적 문제를 일으켜 고용노동부가 부적절하다고 판단한 곳'],
    [''],
    ['■ 기업이 받는 것 (일반 인턴형, 2026년 기준)'],
    ['기업 지원금: 청년 1인당 주 5만원 (8주 40만원) / 멘토 수당: 멘토 1인당 주 3.75만원 (8주 30만원)'],
    ['청년 지원금 주 37.5만원은 정부가 지급. 출석률에 따라 차등 지급, 주 25시간 한도'],
    ['같은 시기·같은 직무에 여러 프로그램으로 받는 인원 합계가 상시근로자의 약 10%를 넘지 않게 배정(통합지원센터 협의 시 초과 가능)'],
    [''],
    ['■ 멘토 조건'],
    ['참여기업 재직 실무자, 같은 부서 또는 같은 직무, 관련 경력 1년 이상. 임원급(사외이사 포함)은 불가'],
    ['멘토 1명당 청년 최대 5명. 주 1회 이상 면담하고 면담일지 작성, 종료 후 결과보고서 제출'],
    [''],
    ['■ 발송 대상 판정 방법 (「콜드메일 발송 대상」 G칸)'],
    ['충족: 인증 사회적기업·벤처·이노비즈·비영리법인이거나, 공개 자료상 10인 이상이 확인된 곳'],
    ['충족 유력: 기준을 충족할 가능성이 높지만 최신 인원이나 인증 유지 여부를 한 번 더 봐야 하는 곳'],
    ['충족(경계): 10~19명 수준이라 신청 직전 월말에 10인 아래로 내려갈 수 있는 곳'],
    ['확인 필요: 인증 여부나 인원을 공개 자료로 확인하지 못한 곳. 메일은 보내되 수요조사의 사업자번호·피보험자 수로 최종 판정'],
    ['인원은 THE VC(국민연금 가입자 기준) 등 공개 자료로 본 추정치라 고용보험 피보험자 수와 다를 수 있음'],
    [''],
    ['■ 함께 알아둘 것'],
    ['2026년부터 한국사회적기업진흥원이 운영하는 「사회적가치형 일경험」이 (예비)사회적기업 대상으로 따로 있음. 사회적기업에 연락할 때 이미 그 사업에 참여 중인지 물어보면 좋음'],
    ['청년은 참여기업 대표의 배우자·직계가족·형제자매이면 참여 불가']
  ];
  c.getRange(1, 1, C.length, 1).setValues(C).setFontSize(11).setWrap(true).setVerticalAlignment('top');
  c.setColumnWidth(1, 900);
  c.getRange('A1').setFontSize(15).setFontWeight('bold').setFontColor(NAVY);
  C.forEach((r, i) => { if (String(r[0]).startsWith('■')) c.getRange(i + 1, 1).setFontWeight('bold').setFontColor('#4f7dff'); });
  c.setHiddenGridlines(true);

  // 메일 본문: 참여 조건 문구를 지침대로
  const m = ss.getSheetByName('콜드메일 본문');
  const mv = m.getDataRange().getValues();
  mv.forEach((r, i) => {
    let s = String(r[1]); const o = s;
    if (r[0] === '본문 (1차)' && s.indexOf('10인 미만이라도') < 0) {
      s = s.replace('- 모집, 서류 정리, 사전 직무교육, 출결, 정산은 운영기관인 유디임팩트가 함께 맡습니다.',
        '- 모집, 서류 정리, 사전 직무교육, 출결, 정산은 운영기관인 유디임팩트가 함께 맡습니다.\n- 참여 조건: 고용보험 피보험자 10인 이상 기업·비영리법인 등. 10인 미만이라도 인증 사회적기업, 벤처기업, 이노비즈·메인비즈 기업은 참여할 수 있습니다. (2026년 지침 기준)');
    }
    if (r[0] === '발송 전 확인') {
      s = s.replace(/- 참여 조건\(2026년 기준\):[^\n]*/,
        '- 참여 조건(2026년 지침): 피보험자 10인 이상 기업·공공기관·비영리법인 등. 10인 미만은 인증 사회적기업·벤처·이노비즈·메인비즈만 가능. 자세한 내용은 「참여 기준」 탭.\n- 「콜드메일 발송 대상」 G칸이 「부적합」인 곳은 보내지 않습니다.');
    }
    if (s !== o) m.getRange(i + 1, 2).setValue(s);
  });

  // 안내 탭에 한 줄 추가
  const g = ss.getSheetByName('안내');
  const gv = g.getRange('A1:A80').getValues().flat();
  if (gv.indexOf('참여 기준: 2026 시행지침 기준 인턴형 참여기업 요건, 제외 대상, 발송 대상 판정 방법') < 0) {
    const at = gv.findIndex(v => String(v).indexOf('콜드메일 본문:') === 0);
    if (at >= 0) { g.insertRowAfter(at + 1); g.getRange(at + 2, 1).setValue('참여 기준: 2026 시행지침 기준 인턴형 참여기업 요건, 제외 대상, 발송 대상 판정 방법').setFontWeight('normal').setFontColor('#000000'); }
  }

  // 탭 순서: 참여 기준은 콜드메일 발송 대상 바로 앞
  ss.setActiveSheet(c); ss.moveActiveSheet(t.getIndex());
  ss.setActiveSheet(t);
  Logger.log('발송 대상 ' + rows.length + '곳 정리 완료: ' + ss.getUrl());
}


// ===== 인턴 수요 기업(웹 공개 자료 수집) 탭 만들기 =====
const DEMAND_TAB = '인턴 수요 기업';
const DEMAND_DATA = [["주식회사 글로랑", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 큐엠아이티", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "서비스·운영", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["인터엑스", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "엔지니어링·설계", 3, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 로민", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "AI·개발·데이터, 디자인", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 바잉스퀘어", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD, AI·개발·데이터", 4, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["카탈로닉스", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "AI·개발·데이터", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 곰앤컴퍼니", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)이랜서", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "영업·판매", 3, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 상상력집단", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "영업·판매, 서비스·운영", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)테이슨", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "AI·개발·데이터, 디자인", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)부동산플래닛", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 하이스트레인저", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "연구개발(R&D)", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 타날리시스", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD, 영업·판매", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 넥스브이", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "인사·총무(경영지원), 디자인", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 콘스탄트", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD, 디자인", 3, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["차봇 모빌리티", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "인사·총무(경영지원), 홍보·마케팅·MD", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 상화", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "디자인", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 테이아", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 지엔", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["피아스페이스(주)", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "인사·총무(경영지원)", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 하우그로우", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기획·전략·사업개발, 홍보·마케팅·MD, 영업·판매", 5, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)리마커블소프트", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "AI·개발·데이터", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)더슬립팩토리", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "인사·총무(경영지원), 홍보·마케팅·MD, 영업·판매, 연구개발(R&D)", 4, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["빅테크플러스(주)", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "AI·개발·데이터", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["오지큐 주식회사", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기획·전략·사업개발", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["코넥티브 주식회사", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "인사·총무(경영지원)", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 엘핀", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "AI·개발·데이터", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["투케이텍", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "AI·개발·데이터", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 리스트", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "AI·개발·데이터", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["아이오크롭스 주식회사", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 이앤에프어드바이저", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "AI·개발·데이터", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 케이티피", "AI", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기획·전략·사업개발, 홍보·마케팅·MD, AI·개발·데이터", 4, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["어썸엔터테인먼트 주식회사", "문화·콘텐츠", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기타", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)이든앤앨리스마케팅", "문화·콘텐츠", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD", 5, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 히든몬스터", "문화·콘텐츠", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD, 서비스·운영", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["오디오가이(주)", "문화·콘텐츠", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기타", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)중앙아이씨에스", "문화·콘텐츠", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기타", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["더나은인재들주식회사", "문화·콘텐츠", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD, 디자인", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)엣나우", "문화·콘텐츠", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)와이오엘오", "문화·콘텐츠", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD, 서비스·운영", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)트리플하이엠", "문화·콘텐츠", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD, 디자인", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["패스트뷰", "문화·콘텐츠", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "서비스·운영, 기타", 4, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 올림플래닛", "문화·콘텐츠", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기획·전략·사업개발", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)스토리타코", "문화·콘텐츠", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기획·전략·사업개발, 홍보·마케팅·MD", 3, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 팬딩", "문화·콘텐츠", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기타", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)엠비제트컴퍼니", "문화·콘텐츠", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "서비스·운영", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사로지브라더스", "문화·콘텐츠", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["S&A 엔터테인먼트", "문화·콘텐츠", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기획·전략·사업개발, 홍보·마케팅·MD", 3, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 앰비션플랜", "문화·콘텐츠", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "디자인", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 더씨앤엠", "문화·콘텐츠", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD", 3, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 파운드", "문화·콘텐츠", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "디자인", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 휴비즈", "문화·콘텐츠", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)크리에이팁", "문화·콘텐츠", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "인사·총무(경영지원), 홍보·마케팅·MD", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["플레이리스트주식회사", "문화·콘텐츠", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기타", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 휴이노", "바이오·헬스케어", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "영업·판매, 엔지니어링·설계, 서비스·운영", 3, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)엑솔런스", "바이오·헬스케어", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "연구개발(R&D)", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 보이노시스", "바이오·헬스케어", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "AI·개발·데이터", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["바이오커넥트", "바이오·헬스케어", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기획·전략·사업개발", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)일렉셀", "바이오·헬스케어", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "인사·총무(경영지원), 엔지니어링·설계", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 그라스메디", "바이오·헬스케어", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 유일바이오텍", "바이오·헬스케어", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD, 영업·판매", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["비컨힐컴퍼니 주식회사", "바이오·헬스케어", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "서비스·운영", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["윤앤코", "제로웨이스트", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "디자인", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["기독교환경교육센터 살림", "제로웨이스트", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기획·전략·사업개발, 홍보·마케팅·MD", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "충족(비영리법인)", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["로터스이앤티", "제로웨이스트", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD, AI·개발·데이터", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)엘씨벤쳐스", "제로웨이스트", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "디자인", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)더그린제너레이션", "제로웨이스트", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기획·전략·사업개발", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 트래쉬버스터즈", "제로웨이스트", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기획·전략·사업개발, 홍보·마케팅·MD", 3, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["에코피스아시아", "제로웨이스트", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD, 서비스·운영", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 칼렛바이오", "제로웨이스트", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["사단법인 생태지평", "제로웨이스트", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD, 서비스·운영", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "충족(비영리법인)", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["서스테이너블랩", "제로웨이스트", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "AI·개발·데이터", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["재단법인 기후변화센터", "제로웨이스트", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기획·전략·사업개발", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "충족(비영리법인)", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["에코샵홀씨", "제로웨이스트", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)써큘러랩스", "제로웨이스트", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기획·전략·사업개발", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["환경정의", "제로웨이스트", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기획·전략·사업개발", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "충족(비영리법인)", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 라피끄", "제로웨이스트", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "연구개발(R&D)", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)나눔비타민", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["알브이핀", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "디자인", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["윤회 주식회사", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD, 연구개발(R&D)", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["공익활동가 사회적협동조합 동행", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "인사·총무(경영지원)", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "충족(비영리법인)", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["하티웍스", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치) / 임팩트커리어 공고", "홍보·마케팅·MD / 경영지원 매니저 / 서울시 인턴 2명", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)오마이컴퍼니", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 레디앤스타트", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD, 서비스·운영", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 디스에이블드", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "인사·총무(경영지원), 디자인", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 아워스토리", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기타", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["파라스타엔터테인먼트", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)아이들랩", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)스쿨버스", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "인사·총무(경영지원)", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["해피쿱투어협동조합", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "서비스·운영", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["펀데이코리아네트웍스 주식회사", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사공공도시", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "인사·총무(경영지원)", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)피플즈", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "서비스·운영", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)리필리", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["한국사회혁신금융(주)", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "인사·총무(경영지원)", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 프리웨일", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "생산·품질관리", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)오픈갤러리", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 빅워크", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기획·전략·사업개발", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["피치마켓", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기획·전략·사업개발", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["날으는자동차", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기획·전략·사업개발", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["주식회사 공감만세", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "홍보·마케팅·MD, 디자인", 2, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["(주)네오누리콤", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "디자인", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["스프링샤인 사회적협동조합", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "서비스·운영", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "충족(비영리법인)", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["디에이랩 주식회사", "소셜벤처", "서울시 미래 청년 일자리 2차(2026.9~12월 인턴 배치)", "기획·전략·사업개발", 1, "2026.9~12월 근무", "https://youth.seoul.go.kr/youthConts.do?key=2310100011&tabKind=103&sc_pbancSeCd=003", "확인 필요", "서울시 사업 종료(12월) 후 2027년 인턴 수요 가능성"], ["홍우주사회적협동조합", "문화예술기획 · 마포구", "서울시 미래 청년 일자리 소셜벤처 분야(1차)", "기획·MD", 1, "2026년", "https://se-youth.co.kr/", "충족(비영리법인)", ""], ["핸드스피크(주)", "문화예술기획 · 마포구", "서울시 미래 청년 일자리 소셜벤처 분야(1차)", "미디어·문화", 2, "2026년", "https://se-youth.co.kr/", "확인 필요", ""], ["주차장만드는사람들(주)", "정보통신업 · 영등포구", "서울시 미래 청년 일자리 소셜벤처 분야(1차)", "영업·판매", 1, "2026년", "https://se-youth.co.kr/", "확인 필요", ""], ["(주)필더필", "문화예술기획 · 중구", "서울시 미래 청년 일자리 소셜벤처 분야(1차)", "홍보·마케팅, 디자인", 2, "2026년", "https://se-youth.co.kr/", "확인 필요", ""], ["(주)퍼센트", "교육서비스 · 서초구", "서울시 미래 청년 일자리 소셜벤처 분야(1차)", "디자인", 1, "2026년", "https://se-youth.co.kr/", "확인 필요", ""], ["(주)초블레스", "제조업 · 송파구", "서울시 미래 청년 일자리 소셜벤처 분야(1차)", "홍보·마케팅, 연구개발·설계", 2, "2026년", "https://se-youth.co.kr/", "확인 필요", ""], ["(주)청밀", "도매 및 소매업 · 송파구", "서울시 미래 청년 일자리 소셜벤처 분야(1차)", "영업·판매", 2, "2026년", "https://se-youth.co.kr/", "확인 필요", ""], ["(주)좋은운동장", "교육서비스 · 성동구", "서울시 미래 청년 일자리 소셜벤처 분야(1차)", "연구개발·설계, 영업·판매", 3, "2026년", "https://se-youth.co.kr/", "확인 필요", ""], ["(주)엘에이알", "제조업 · 성동구", "서울시 미래 청년 일자리 소셜벤처 분야(1차)", "디자인", "", "2026년", "https://se-youth.co.kr/", "확인 필요", ""], ["(사)여성이 만드는 일과 미래", "비영리", "서울시 미래 청년 일자리 소셜벤처 분야(1차)", "", "", "2026년", "https://se-youth.co.kr/", "충족(비영리법인)", ""], ["사단법인 점프", "교육·청소년", "임팩트커리어 공고", "기간형 인턴(6개월)", "", "2026.11.23", "https://impact.career/impactcareer/grantors/careers?type=Impactcareer%3A%3AGrantors%3A%3ARecruitmentCareer", "충족(비영리법인)", "정규직 전환형 신입도 동시 모집"], ["씨드앤", "환경·에너지", "임팩트커리어 공고", "R&D 인턴", "", "성사시 마감", "https://impact.career/impactcareer/grantors/careers?type=Impactcareer%3A%3AGrantors%3A%3ARecruitmentCareer", "확인 필요", ""], ["한국청년주택협회", "청년·주거", "임팩트커리어 공고", "인턴(정규직 전환 가능)", "", "2026.10.31", "https://impact.career/impactcareer/grantors/careers?type=Impactcareer%3A%3AGrantors%3A%3ARecruitmentCareer", "확인 필요(협회=비영리 여부)", ""], ["크레비스파트너스(신시어리)", "임팩트 투자·컨설팅", "임팩트커리어 공고", "고객경험팀 세일즈 신입/전환형 인턴", "", "2026.11.29", "https://impact.career/impactcareer/grantors/careers?type=Impactcareer%3A%3AGrantors%3A%3ARecruitmentCareer", "확인 필요", "디자인 인턴(인스파이어디)도 2026.9 모집"], ["사회적협동조합 멘토리", "청년·지역", "임팩트커리어 공고", "식품사막화 문제해결 프로젝트 인턴", "", "2026.11.15", "https://impact.career/impactcareer/grantors/careers?type=Impactcareer%3A%3AGrantors%3A%3ARecruitmentCareer", "충족(비영리법인)", ""], ["아산나눔재단", "청년·기업가정신", "임팩트커리어 공고", "대학생 인턴(정기 모집)", "", "2026.01.06", "https://impact.career/impactcareer/grantors/careers/jRuMAd", "충족(비영리법인)", "매년 상·하반기 대학생 인턴 운영"], ["플랜1.5", "기후 시민단체", "임팩트커리어 공고", "정책활동가(신입)", "", "2026.12.18", "https://impact.career/impactcareer/grantors/careers?type=Impactcareer%3A%3AGrantors%3A%3ARecruitmentCareer", "확인 필요(비영리 여부)", "신입 채용 중"], ["아름다운가게", "비영리·자원순환", "임팩트커리어 공고", "2027 상반기 활동가(신입)", "", "2026.11.22", "https://impact.career/impactcareer/grantors/careers?type=Impactcareer%3A%3AGrantors%3A%3ARecruitmentCareer", "충족(비영리법인)", "신입 채용 중"], ["제리백", "소셜브랜드", "임팩트커리어 공고", "매장 운영 매니저(신입)", "", "성사시 마감", "https://impact.career/impactcareer/grantors/careers?type=Impactcareer%3A%3AGrantors%3A%3ARecruitmentCareer", "확인 필요", "신입 채용 중"], ["신용카드사회공헌재단", "사회공헌 재단", "채용 공고", "대학(원)생 체험형 인턴(정기)", "", "2026.02.18", "https://www.ssgsag.kr/posters/25719", "충족(비영리법인)", "매년 체험형 인턴 운영"], ["(재)한국암웨이미래재단", "사회공헌 재단", "채용 공고", "사회공헌 운영 인턴(전환 검토)", "", "2026.02.20", "https://www.jobkorea.co.kr/Recruit/GI_Read/48404957", "충족(비영리법인)", ""], ["재단법인 자유기업원", "정책 연구", "채용 공고", "겨울방학 인턴(정기)", "", "2025.12.19", "https://linkareer.com/activity/284964", "충족(비영리법인)", "매년 겨울방학 인턴 운영"], ["반기문재단", "국제·지속가능발전", "채용 공고", "재단 인턴(정기)", "", "2026.07.26", "https://bf4bf.or.kr/", "충족(비영리법인)", ""], ["(주)한국ESG연구소", "ESG 평가·리서치", "채용 공고", "거버넌스 부문 인턴", "", "2026.01.21", "https://kesgresearch.com/?pages=news&sub=news4013", "확인 필요(대신파이낸셜 계열)", ""], ["임팩트온", "ESG 전문 미디어", "채용 공고", "ESG 인턴 에디터(채용연계형)", "", "-", "https://linkareer.com/channel/임팩트온-24615", "확인 필요", ""], ["해든앰앤씨", "사회적기업 MD", "채용 공고", "영업 MD 신입·경력(사회적기업)", "", "2026 하반기", "https://www.jobkorea.co.kr/Search/?stext=%EC%82%AC%ED%9A%8C%EC%A0%81%EA%B8%B0%EC%97%85%EC%B1%84%EC%9A%A9", "충족 유력(사회적기업 표기)", "신입 채용 중"], ["(주)이티랩", "AI 디지털 교육", "채용 공고", "교육연수 기획·운영(신입 가능)", "", "-", "https://www.jobkorea.co.kr/Search/?stext=%EC%82%AC%ED%9A%8C%EC%A0%81%EA%B8%B0%EC%97%85%EC%B1%84%EC%9A%A9", "확인 필요", "사회적기업 채용 검색에 노출"], ["사랑의연탄나눔운동", "비영리", "임팩트커리어 공고", "나눔사업팀 인턴간사(정기)", "", "2025.08.12", "https://impact.career/impactcareer/grantors/careers/LyujJl", "충족(비영리법인)", "매년 인턴간사 운영"], ["열매나눔재단", "비영리 재단", "임팩트커리어 공고", "임팩트사업팀 직원", "", "2026.12.11", "https://impact.career/impactcareer/grantors/careers?type=Impactcareer%3A%3AGrantors%3A%3ARecruitmentCareer", "충족(비영리법인)", "채용 진행 중(경력)"], ["함께일하는재단", "비영리 재단", "임팩트커리어 공고", "일자리지원팀 직원(신입)", "", "2026.11.12", "https://impact.career/impactcareer/grantors/careers?type=Impactcareer%3A%3AGrantors%3A%3ARecruitmentCareer", "충족(비영리법인)", "신입 채용"]];

function writeDemandList() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(DEMAND_TAB);
  if (!sh) sh = ss.insertSheet(DEMAND_TAB);
  const old = {};
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 13).getValues().forEach(r => { old[demandNorm_(r[1])] = { contact: r[10], memo2: r[11] }; });
  sh.clear();
  const head = ['번호', '기업명', '분야·업종', '인턴 수요 근거', '직무·공고', '인원', '시기·마감', '출처 링크', '참여 기준 판정', '발송 대상 등록', '연락 창구(공식)', '메모', '발송 대상으로 옮기기'];
  const tgt = new Set(ss.getSheetByName('콜드메일 발송 대상').getRange('C2:C').getValues().flat().filter(String).map(demandNorm_));
  const rows = DEMAND_DATA.map((d, i) => {
    const k = demandNorm_(d[0]); const o = old[k] || {};
    const reg = [...tgt].some(t => t && (t.indexOf(k) >= 0 || k.indexOf(t) >= 0)) ? '등록됨' : '';
    return [i + 1, d[0], d[1], d[2], d[3], d[4], d[5], d[6], d[7], reg, o.contact || '', (d[8] || '') + (o.memo2 && o.memo2 !== d[8] ? ' / ' + o.memo2 : ''), false];
  });
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#1f2a5c').setFontColor('#ffffff').setWrap(true).setVerticalAlignment('middle');
  sh.getRange(2, 1, rows.length, head.length).setValues(rows).setVerticalAlignment('middle').setWrap(true);
  sh.getRange(2, 13, rows.length, 1).insertCheckboxes();
  sh.setFrozenRows(1); sh.setFrozenColumns(2);
  [45, 190, 130, 220, 220, 50, 120, 150, 130, 80, 200, 260, 90].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.getRange(2, 8, rows.length, 1).setWrap(false);
  const I = sh.getRange('I2:I400');
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('충족').setBackground('#d9f5e3').setFontColor('#137a3c').setRanges([I]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('확인 필요').setBackground('#fdf6c8').setFontColor('#7a6a00').setRanges([I]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('등록됨').setBackground('#e3ecff').setFontColor('#1f3fa8').setBold(true).setRanges([sh.getRange('J2:J400')]).build()
  ]);
  sh.getRange('B1').setNote('2026-12-02 공개 웹 자료(서울시 청년몽땅정보통·미래 청년 일자리, 임팩트커리어, 채용 공고)로 수집. 담당자 개인 연락처는 수집하지 않음.');
  // 탭 위치: 콜드메일 발송 대상 바로 뒤
  const t = ss.getSheetByName('콜드메일 발송 대상');
  ss.setActiveSheet(sh); ss.moveActiveSheet(t.getIndex() + 1);
  // 안내 탭 한 줄
  const g = ss.getSheetByName('안내');
  const gv = g.getRange('A1:A120').getValues().flat();
  if (gv.indexOf('■ 인턴 수요 기업') < 0) {
    const end = g.getLastRow() + 2;
    const add = [['■ 인턴 수요 기업'],
      ['최근 인턴을 뽑았거나 뽑고 있는 회사 목록입니다. 서울시 「미래 청년 일자리」 2차 참여기업(2026년 9~12월 청년 배치), 임팩트커리어 인턴·신입 공고, 재단·사회적기업 인턴 공고에서 모았습니다.'],
      ['서울시 사업은 12월에 끝나서 2027년 인턴 수요가 다시 생길 가능성이 높은 곳들입니다. 참여 기준 판정은 대부분 「확인 필요」이고, 수요조사에서 피보험자 수·인증 여부로 최종 판정합니다.'],
      ['보낼 회사는 맨 오른쪽 칸을 체크하고 Apps Script에서 moveDemandToTargets를 실행하면 「콜드메일 발송 대상」에 추가되고 개인 링크가 붙습니다.']];
    g.getRange(end, 1, add.length, 1).setValues(add).setFontSize(11).setWrap(true);
    g.getRange(end, 1).setFontWeight('bold').setFontColor('#4f7dff');
  }
  Logger.log('인턴 수요 기업 ' + rows.length + '곳 작성');
}

function demandNorm_(s) { return String(s || '').replace(/\(주\)|㈜|주식회사|\(사\)|사단법인|재단법인|\(재\)|\(.*?\)|\s/g, '').toLowerCase(); }

// 「인턴 수요 기업」에서 체크한 회사를 콜드메일 발송 대상에 추가 + 개인 링크 부여
function moveDemandToTargets() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sh = ss.getSheetByName(DEMAND_TAB);
  const t = ss.getSheetByName('콜드메일 발송 대상');
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 13).getValues();
  const names = t.getRange('C2:C').getValues().flat().filter(String);
  const have = new Set(names.map(demandNorm_));
  let n = names.length; const add = [];
  v.forEach((r, i) => {
    if (r[12] !== true || have.has(demandNorm_(r[1]))) return;
    n++;
    add.push([n, 'B', r[1], r[2], r[4], '', r[8].indexOf('충족') === 0 ? '충족' : '확인 필요',
      '인턴 수요 확인: ' + r[3] + (r[11] ? '. ' + r[11] : ''), r[4], '', r[10] || '홈페이지 공식 문의처 확인 필요', '미발송', '', '']);
    sh.getRange(i + 2, 10).setValue('등록됨'); sh.getRange(i + 2, 13).setValue(false);
  });
  if (!add.length) { Logger.log('옮길 회사 없음'); return; }
  t.getRange(names.length + 2, 1, add.length, 14).setValues(add);
  setupTracking();
  Logger.log(add.length + '곳을 발송 대상에 추가');
}


// ===== 수요조사 '궁금한 점' 모음 + Q&A 자동답변 =====
const QA_TAB = 'Q&A';                 // 자주 묻는 질문과 답변 (직접 고치면 자동답변에 바로 반영)
const ASK_TAB = '궁금한 점 모음';       // 응답에 들어온 질문을 한곳에 모음
const AUTO_REPLY = true;              // false로 바꾸면 자동답변 메일을 보내지 않음

const QA_SEED = [
  ['참여 자격', '고용보험 인원이 10명이 안 되는데 참여할 수 있나요?',
   '고용보험 피보험자 10인 이상이 기본 조건입니다. 다만 10인 미만이어도 벤처기업, 이노비즈·메인비즈 인증 기업, 인증 사회적기업은 참여할 수 있습니다. 비영리법인과 사회적협동조합도 참여 대상입니다. 인원은 참여 신청 직전 월말 기준으로 봅니다.',
   '10인,10명,미만,자격,조건,참여 대상,참여 가능,소규모,피보험자,인원 기준'],
  ['비용', '기업이 청년에게 수당이나 인건비를 줘야 하나요?',
   '청년 지원금(2026년 기준 주 최대 37.5만원)은 정부가 직접 지급합니다. 기업이 따로 수당을 부담하지 않아도 되고, 오히려 기업 지원금(청년 1인당 주 5만원)과 멘토 수당(멘토 1인당 주 3.75만원)을 받습니다.',
   '비용,부담,수당,인건비,급여,월급,지원금,임금,돈,예산'],
  ['기간·시기', '인턴 기간과 시작 시기는 언제인가요?',
   '2026년 기준 지원금은 8주를 기준으로 안내되었습니다. 2027년의 정확한 기간과 시작 일정은 고용노동부 지침이 확정되면 바로 알려드리겠습니다. 수요조사에 적어 주신 희망 시기를 최대한 반영해 일정을 잡겠습니다.',
   '기간,몇 주,몇주,언제,시기,일정,시작,개월'],
  ['근무 시간', '청년은 일주일에 몇 시간 근무하나요?',
   '청년 지원금은 주 25시간 한도로 지급됩니다(2026년 기준). 구체적인 근무 요일과 시간은 기업과 협의해 정합니다.',
   '근무시간,근무 시간,몇 시간,주당,출근,요일,재택'],
  ['멘토', '멘토는 누가 맡아야 하나요?',
   '참여기업에 재직 중인 실무자로, 청년과 같은 부서나 같은 직무에서 관련 경력 1년 이상인 분이 맡습니다. 임원급(사외이사 포함)은 멘토가 될 수 없습니다. 멘토 1명이 청년 최대 5명까지 맡고, 주 1회 이상 면담 후 면담일지를 작성합니다.',
   '멘토,지도,사수,담당 직원,면담'],
  ['인원', '청년을 몇 명까지 받을 수 있나요?',
   '같은 시기에 받는 인원이 상시근로자의 약 10%를 넘지 않도록 배정하는 것이 원칙이고, 통합지원센터와 협의하면 늘릴 수 있습니다. 멘토 1명당 청년은 최대 5명입니다.',
   '몇 명,몇명,최대,인원 제한,여러 명,여러명,많이'],
  ['참여 제한', '참여할 수 없는 기업도 있나요?',
   '유흥·사행 업종, 근로자 파견·인력 공급업, 체불사업주 명단 공개 중인 곳, 중대재해 명단 공표 사업장(공표일부터 1년), 학교, 최근 직장 내 성희롱·괴롭힘으로 과태료 처분을 받은 곳은 참여할 수 없습니다.',
   '업종,제외,불가,안 되는,안되는,제한,참여 못'],
  ['다른 사업', '사회적가치형 일경험 등 다른 사업과 함께 할 수 있나요?',
   '같은 시기·같은 직무에 여러 일경험 사업으로 청년을 받는 경우 인원 합계를 함께 봅니다. 한국사회적기업진흥원의 사회적가치형 일경험에 이미 참여 중이시면 알려 주세요. 겹치지 않게 일정과 직무를 맞춰 드리겠습니다.',
   '사회적가치형,중복,다른 사업,진흥원,동시에,같이 참여'],
  ['청년 선발', '청년은 어떻게 뽑고 연결해 주나요?',
   '운영기관인 유디임팩트가 청년을 모집해 적어 주신 희망 직무에 맞춰 연결해 드립니다. 구체적인 선발·매칭 절차는 2027년 운영기관 선정 후 안내드리겠습니다.',
   '선발,매칭,면접,모집,어떻게 뽑,추천,청년 연결'],
  ['참여 제한', '대표의 가족도 인턴으로 참여할 수 있나요?',
   '참여기업 대표의 배우자, 직계가족, 형제자매는 해당 기업에 참여할 수 없습니다.',
   '가족,자녀,아들,딸,배우자,친척,형제'],
  ['진행 절차', '수요조사 다음에는 어떻게 진행되나요?',
   '수요조사를 바탕으로 참여의향서 양식을 메일로 보내드립니다. 이후 2027년 지침이 확정되면 참여 신청 절차와 일정을 안내드리겠습니다.',
   '절차,다음,신청 방법,의향서,어떻게 진행,진행 과정,이후'],
  ['진행 절차', '수요조사에 응답하면 꼭 참여해야 하나요?',
   '아니요. 수요조사는 참여 의향을 미리 듣기 위한 것이라 응답만으로 참여가 확정되거나 의무가 생기지 않습니다.',
   '확정,취소,의무,구속,꼭 참여,철회,변경']
];

// 처음 한 번 실행: Q&A 탭과 궁금한 점 모음 탭을 만들고, 지금까지 들어온 질문을 모음
function setupQA() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const NAVY = '#1f2a5c';
  let qa = ss.getSheetByName(QA_TAB);
  if (!qa) {
    qa = ss.insertSheet(QA_TAB);
    const head = ['사용', '분류', '질문', '답변', '키워드 (쉼표로 구분, 질문에 이 단어가 있으면 이 답을 보냄)'];
    qa.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground(NAVY).setFontColor('#ffffff').setWrap(true);
    qa.getRange(2, 1, QA_SEED.length, 5).setValues(QA_SEED.map(r => [true].concat(r)));
    qa.getRange(2, 1, QA_SEED.length, 1).insertCheckboxes();
    qa.setFrozenRows(1);
    [50, 90, 260, 520, 280].forEach((w, i) => qa.setColumnWidth(i + 1, w));
    qa.getRange(2, 1, QA_SEED.length, 5).setWrap(true).setVerticalAlignment('top');
  }
  let ask = ss.getSheetByName(ASK_TAB);
  if (!ask) {
    ask = ss.insertSheet(ASK_TAB);
    const head = ['접수 일시', '기업명', '담당자', '이메일', '궁금한 점', '자동답변에 쓴 Q&A', '자동답변 메일', '담당자 답변 필요', '담당자 메모'];
    ask.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground(NAVY).setFontColor('#ffffff').setWrap(true);
    ask.setFrozenRows(1);
    [140, 150, 80, 190, 360, 220, 100, 110, 220].forEach((w, i) => ask.setColumnWidth(i + 1, w));
    ask.getRange('H2:H').insertCheckboxes();
  }
  // 지금까지 들어온 질문 모으기 (이미 모은 건 건너뜀, [테스트] 응답 제외, 메일은 보내지 않음)
  const r = ss.getSheetByName(SHEET_NAME).getDataRange().getDisplayValues().slice(1);
  const seen = new Set(ask.getRange('A2:B').getDisplayValues().map(x => x[0] + '|' + x[1]));
  let n = 0;
  r.forEach(x => {
    if (!String(x[12]).trim() || String(x[1]).indexOf('[테스트]') === 0 || seen.has(x[0] + '|' + x[1])) return;
    const hit = qaMatch_(x[12]);
    ask.appendRow([x[0], x[1], x[9], x[11], x[12], hit.map(h => h.q).join(' / '), '기존 응답(미발송)', hit.length === 0, '']);
    n++;
  });
  ss.setActiveSheet(qa); ss.moveActiveSheet(ss.getSheets().length);
  ss.setActiveSheet(ask); ss.moveActiveSheet(ss.getSheets().length);
  Logger.log('Q&A ' + (qa.getLastRow() - 1) + '개, 기존 질문 ' + n + '건 모음');
}

// 질문과 맞는 Q&A 찾기 (키워드가 많이 겹치는 순서로 최대 3개)
function qaMatch_(text) {
  const qa = SpreadsheetApp.openById(SHEET_ID).getSheetByName(QA_TAB);
  if (!qa || qa.getLastRow() < 2) return [];
  const s = String(text || '').replace(/\s+/g, ' ').toLowerCase();
  return qa.getRange(2, 1, qa.getLastRow() - 1, 5).getValues()
    .filter(r => r[0] === true && r[3])
    .map(r => ({ q: String(r[2]), a: String(r[3]),
      score: String(r[4]).split(',').map(k => k.trim().toLowerCase()).filter(k => k && s.indexOf(k) >= 0).length }))
    .filter(x => x.score > 0)
    .sort((a, b) => b.score - a.score)
    .slice(0, 3);
}

// 새 응답에 궁금한 점이 있으면: 모음 탭에 기록하고, 맞는 Q&A로 답장
function autoReply_(d) {
  const memo = clean_(d.memo);
  if (!memo) return '';
  const company = clean_(d.company), name = clean_(d.name), email = clean_(d.email);
  const hit = qaMatch_(memo);
  const valid = /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);
  let status = '보내지 않음';
  if (AUTO_REPLY && valid) {
    const lines = [
      `${name}님, 안녕하세요. 유디임팩트 홍성훈 PM입니다.`,
      `2027 미래내일일경험 인턴형 사전 수요조사에 응답해 주셔서 감사합니다.`,
      '', '■ 남겨 주신 질문', `"${memo}"`, ''
    ];
    if (hit.length) {
      lines.push('■ 관련 안내');
      hit.forEach((h, i) => lines.push(`Q${i + 1}. ${h.q}`, `A. ${h.a}`));
      lines.push('', '■ 참고');
      lines.push('- 위 내용은 2026년 청년 일경험 지원사업 시행지침 기준이며, 2027년 지침이 확정되면 달라질 수 있습니다.');
      lines.push('- 답이 충분하지 않았다면 이 메일에 회신해 주세요. 담당자가 직접 답변드리겠습니다.');
    } else {
      lines.push('내용을 확인해 담당자가 2~3일 안에 직접 답변드리겠습니다.');
    }
    lines.push('', '유디임팩트 홍성훈 PM', NOTIFY_EMAIL);
    MailApp.sendEmail({
      to: email, replyTo: NOTIFY_EMAIL, name: '유디임팩트 홍성훈',
      subject: `[유디임팩트] 인턴형 수요조사 문의 답변 — ${company}`,
      body: lines.join('\n'),
      htmlBody: mailHtml_(lines.join('\n'))
    });
    status = hit.length ? '자동답변 발송' : '접수 안내 발송';
  }
  const ask = SpreadsheetApp.openById(SHEET_ID).getSheetByName(ASK_TAB);
  if (ask) {
    ask.appendRow([Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'),
      company, name, email, memo, hit.map(h => h.q).join(' / '), status, hit.length === 0, '']);
    ask.getRange(ask.getLastRow(), 8).insertCheckboxes().setValue(hit.length === 0);
  }
  return hit.length ? `자동답변 ${hit.length}개 발송` : (status === '보내지 않음' ? '메일 미발송' : '답변 필요 (접수 안내만 발송)');
}


// ===== 콜드메일 예약 발송 =====
// 「콜드메일 발송 대상」에서 이메일이 있고 발송 상태가 '미발송'인 회사에 1차 메일을 한 곳씩 보냄
function sendColdMails() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const t = ss.getSheetByName('콜드메일 발송 대상');
  const m = ss.getSheetByName('콜드메일 본문').getDataRange().getValues();
  const get = k => { const r = m.find(x => String(x[0]).trim() === k); return r ? String(r[1]) : ''; };
  const subj = get('제목 (1차)'), body = get('본문 (1차)');
  if (!subj || !body) throw new Error('콜드메일 본문 탭에서 1차 제목·본문을 찾지 못함');
  const last = t.getLastRow();
  const v = t.getRange(2, 1, last - 1, 17).getValues();
  const ok = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  const sent = [], skipped = [];
  v.forEach((r, i) => {
    const name = String(r[2]).trim(), email = String(r[9]).trim(), status = String(r[11]).trim(), link = String(r[16]).trim();
    if (!name || status !== '미발송') return;
    if (!ok.test(email) || !link) { skipped.push(name); return; }
    const co = name.replace(/^㈜|^\(주\)|^주식회사\s*/, '');
    const fill = s => s.split('{기업명}').join(co).split('{개인 링크}').join(link);
    MailApp.sendEmail({ to: email, subject: fill(subj), body: fill(body), htmlBody: mailHtml_(fill(body)), name: '유디임팩트 홍성훈', replyTo: NOTIFY_EMAIL });
    t.getRange(i + 2, 12, 1, 2).setValues([['발송 완료', Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm')]]);
    sent.push(name + ' <' + email + '>');
    Utilities.sleep(1500);
  });
  MailApp.sendEmail({
    to: NOTIFY_EMAIL,
    subject: `[콜드메일] 예약 발송 결과 — ${sent.length}곳 발송`,
    body: `발송 ${sent.length}곳\n${sent.join('\n') || '-'}\n\n이메일이 없어 건너뜀 ${skipped.length}곳\n${skipped.join(', ') || '-'}\n\n시트: ${ss.getUrl()}`
  });
  ScriptApp.getProjectTriggers().filter(g => g.getHandlerFunction() === 'sendColdMails').forEach(g => ScriptApp.deleteTrigger(g));
  Logger.log('발송 ' + sent.length + ' / 건너뜀 ' + skipped.length);
}

// 예약: 원하는 시각(한국 시간)에 sendColdMails를 한 번 실행
function scheduleColdMails(iso) {
  ScriptApp.getProjectTriggers().filter(g => g.getHandlerFunction() === 'sendColdMails').forEach(g => ScriptApp.deleteTrigger(g));
  const at = new Date(iso || '2026-12-04T10:30:00+09:00');
  ScriptApp.newTrigger('sendColdMails').timeBased().at(at).create();
  Logger.log('예약 완료: ' + Utilities.formatDate(at, 'Asia/Seoul', 'yyyy-MM-dd HH:mm'));
}


// ===== 메일을 읽기 좋은 HTML로 바꾸기 =====
// 시트의 일반 텍스트 본문을 그대로 쓰되, 받는 쪽에서는 제목·목록·버튼이 정리돼 보이도록 변환
// ■ 로 시작하는 줄 = 소제목, - 로 시작하는 줄 = 목록, ▶ 로 시작하고 주소가 있는 줄 = 버튼
// Q1. 로 시작하는 줄 = 질문(굵게), A. 로 시작하는 줄 = 답변, " 로 감싼 줄 = 인용
function mailHtml_(text) {
  const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const link = s => esc(s).replace(/(https?:\/\/[^\s<]+|[\w.+-]+@[\w-]+\.[\w.-]+)/g, m =>
    m.indexOf('@') > 0 && m.indexOf('http') !== 0
      ? `<a href="mailto:${m}" style="color:#3a5cff">${m}</a>`
      : `<a href="${m}" style="color:#3a5cff">${m}</a>`);
  const P = 'margin:0 0 14px;';
  const out = [];
  let para = [], list = [];
  const flushPara = () => { if (para.length) { out.push(`<p style="${P}">${para.join('<br>')}</p>`); para = []; } };
  const flushList = () => {
    if (list.length) {
      out.push('<ul style="margin:0 0 16px;padding-left:20px">' +
        list.map(x => `<li style="margin:0 0 6px;padding-left:2px">${x}</li>`).join('') + '</ul>');
      list = [];
    }
  };
  String(text).split('\n').forEach(raw => {
    const line = raw.trim();
    if (!line) { flushPara(); flushList(); return; }
    let m;
    if (line.indexOf('■') === 0) {
      flushPara(); flushList();
      out.push(`<h3 style="margin:26px 0 10px;padding-left:10px;border-left:4px solid #3a5cff;font-size:16px;line-height:1.4;color:#111">${esc(line.replace(/^■\s*/, ''))}</h3>`);
    } else if (line.indexOf('- ') === 0) {
      flushPara(); list.push(link(line.slice(2)));
    } else if ((m = line.match(/^▶\uFE0F?\s*(.*?)[:：]?\s*(https?:\/\/\S+)$/))) {
      flushPara(); flushList();
      out.push(`<p style="margin:6px 0 16px"><a href="${m[2]}" style="display:inline-block;background:#3a5cff;color:#ffffff;text-decoration:none;font-weight:700;padding:12px 22px;border-radius:8px">${esc(m[1] || '바로가기')}</a></p>`);
    } else if (/^Q\d+\./.test(line)) {
      flushPara(); flushList();
      out.push(`<p style="margin:18px 0 6px;font-weight:700;color:#111">${esc(line)}</p>`);
    } else if (line.indexOf('A. ') === 0) {
      flushPara(); flushList();
      out.push(`<p style="margin:0 0 14px;padding:12px 14px;background:#f4f6fb;border-radius:8px">${link(line.slice(3))}</p>`);
    } else if (/^".*"$/.test(line)) {
      flushPara(); flushList();
      out.push(`<p style="margin:0 0 16px;padding:10px 14px;border-left:3px solid #c9d2e8;color:#444">${esc(line.slice(1, -1))}</p>`);
    } else {
      flushList(); para.push(link(line));
    }
  });
  flushPara(); flushList();
  return `<div style="max-width:620px;font-family:'Apple SD Gothic Neo','Malgun Gothic',Arial,sans-serif;font-size:15px;line-height:1.75;color:#222;word-break:keep-all">${out.join('')}</div>`;
}

// 콜드메일 1차 본문을 내 메일로 미리 받아 보기
function sendColdMailPreview() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const m = ss.getSheetByName('콜드메일 본문').getDataRange().getValues();
  const get = k => { const r = m.find(x => String(x[0]).trim() === k); return r ? String(r[1]) : ''; };
  const fill = s => s.split('{기업명}').join('테스트기업').split('{개인 링크}').join(SITE_URL + '/?c=test00');
  MailApp.sendEmail({ to: NOTIFY_EMAIL, subject: '[미리보기] ' + fill(get('제목 (1차)')), body: fill(get('본문 (1차)')),
    htmlBody: mailHtml_(fill(get('본문 (1차)'))), name: '유디임팩트 홍성훈' });
}
function buildDailyStats(){
  const ss=SpreadsheetApp.openById(SHEET_ID), tz='Asia/Seoul';
  const firstDate=r=>r.find(c=>c instanceof Date);
  const day=d=>Utilities.formatDate(d,tz,'yyyy-MM-dd');
  const agg={};
  const vs=ss.getSheetByName('방문 기록'); let vh=[];
  if(vs&&vs.getLastRow()>1){
    const a=vs.getDataRange().getValues(); vh=a[0];
    let ci=vh.findIndex(h=>/코드|기업|회사/.test(String(h)));
    a.slice(1).forEach(r=>{const d=firstDate(r); if(!d)return; const k=day(d); agg[k]=agg[k]||{v:0,c:new Set(),n:0}; agg[k].v++; if(ci>=0&&r[ci])agg[k].c.add(String(r[ci]));});
  }
  const rs=ss.getSheetByName('수요조사 응답');
  if(rs&&rs.getLastRow()>1){
    rs.getDataRange().getValues().slice(1).forEach(r=>{const d=firstDate(r); if(!d)return; const k=day(d); agg[k]=agg[k]||{v:0,c:new Set(),n:0}; agg[k].n++;});
  }
  const keys=Object.keys(agg).sort(); let cum=0;
  const out=[['날짜','방문 수','방문 기업 수','신규 응답','누적 응답']].concat(keys.map(k=>{cum+=agg[k].n; return [k,agg[k].v,agg[k].c.size,agg[k].n,cum];}));
  let t=ss.getSheetByName('일자별 현황')||ss.insertSheet('일자별 현황');
  t.clear(); t.getRange(1,1,out.length,5).setValues(out);
  t.getRange(1,1,1,5).setFontWeight('bold').setBackground('#eef2f7'); t.setFrozenRows(1); t.autoResizeColumns(1,5);
  t.getRange(1,7).setValue('매일 오전 8시 자동 갱신 · 마지막 갱신 '+Utilities.formatDate(new Date(),tz,'MM-dd HH:mm'));
  console.log('STATS',JSON.stringify(out.slice(-5)),'visitHead',JSON.stringify(vh));
}

// ===== 리마인드(2차) 발송 =====
// 지정한 날짜에 1차 메일을 받은 곳 중 아직 응답·제출이 없고 수신거부하지 않은 곳에 '리마인드' 제목·본문을 한 번 더 보냄
const REMIND_FOR_DATE = '2026-12-04';
function sendReminders() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const t = ss.getSheetByName('콜드메일 발송 대상');
  const m = ss.getSheetByName('콜드메일 본문').getDataRange().getValues();
  const get = k => { const r = m.find(x => String(x[0]).trim() === k); return r ? String(r[1]) : ''; };
  const subj = get('제목 (리마인드)'), body = get('본문 (리마인드)');
  if (!subj || !body) throw new Error('콜드메일 본문 탭에서 리마인드 제목·본문을 찾지 못함');
  const v = t.getRange(2, 1, t.getLastRow() - 1, 23).getValues();
  const ok = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  const sent = [], skipped = [];
  v.forEach((r, i) => {
    const name = String(r[2]).trim(), email = String(r[9]).trim(), status = String(r[11]).trim();
    const d = r[12] instanceof Date ? Utilities.formatDate(r[12], 'Asia/Seoul', 'yyyy-MM-dd') : String(r[12]);
    const memo = String(r[13]), resp = String(r[14]).trim(), link = String(r[16]).trim(), sub = String(r[22]).trim();
    if (!name || status !== '발송 완료' || d.indexOf(REMIND_FOR_DATE) !== 0) return;
    if (resp || sub || /수신거부|리마인드 발송/.test(memo)) { skipped.push(name); return; }
    if (!ok.test(email) || !link) { skipped.push(name); return; }
    const co = name.replace(/^㈜|^\(주\)|^주식회사\s*/, '');
    const fill = s => s.split('{기업명}').join(co).split('{개인 링크}').join(link);
    MailApp.sendEmail({ to: email, subject: fill(subj), body: fill(body), htmlBody: mailHtml_(fill(body)), name: '유디임팩트 홍성훈', replyTo: NOTIFY_EMAIL });
    const stamp = '리마인드 발송 ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'MM-dd HH:mm');
    t.getRange(i + 2, 14).setValue(memo ? memo + ' / ' + stamp : stamp);
    sent.push(name + ' <' + email + '>');
    Utilities.sleep(1500);
  });
  MailApp.sendEmail({
    to: NOTIFY_EMAIL,
    subject: `[콜드메일] 리마인드 발송 결과 — ${sent.length}곳 발송`,
    body: `리마인드 발송 ${sent.length}곳\n${sent.join('\n') || '-'}\n\n제외(응답·수신거부·연락처 없음) ${skipped.length}곳\n${skipped.join(', ') || '-'}\n\n시트: ${ss.getUrl()}`
  });
  ScriptApp.getProjectTriggers().filter(g => g.getHandlerFunction() === 'sendReminders').forEach(g => ScriptApp.deleteTrigger(g));
  Logger.log('리마인드 발송 ' + sent.length + ' / 제외 ' + skipped.length);
}
function scheduleReminders(iso) {
  ScriptApp.getProjectTriggers().filter(g => g.getHandlerFunction() === 'sendReminders').forEach(g => ScriptApp.deleteTrigger(g));
  const at = new Date(iso || '2026-12-08T11:00:00+09:00');
  ScriptApp.newTrigger('sendReminders').timeBased().at(at).create();
  PropertiesService.getScriptProperties().setProperty('REMIND_AT', Utilities.formatDate(at, 'Asia/Seoul', 'yyyy-MM-dd HH:mm'));
  Logger.log('리마인드 예약 완료: ' + Utilities.formatDate(at, 'Asia/Seoul', 'yyyy-MM-dd HH:mm'));
}

// ===== 수요조사 접수 확인 메일 =====
// 제목·본문은 「콜드메일 본문」 탭의 '제목 (접수 확인)'·'본문 (접수 확인)'에서 읽음(없으면 아래 기본값)
const ACK_SUBJECT = '[유디임팩트] 2027 미래내일일경험 인턴형 사전 수요조사 응답이 접수되었습니다';
const ACK_BODY = [
  '안녕하세요, {담당자명} 님.',
  '유디임팩트 홍성훈 PM입니다.',
  '',
  '{기업명}의 2027 미래내일일경험 인턴형 사전 수요조사 응답이 잘 접수되었습니다.',
  '바쁘신 중에 시간 내어 주셔서 감사합니다.',
  '',
  '■ 접수 내용',
  '- 기업명: {기업명}',
  '- 희망 직무: {희망 직무}',
  '- 희망 인원: {희망 인원}명',
  '- 희망 시기: {희망 시기}',
  '- 접수 일시: {접수 일시}',
  '',
  '■ 앞으로 진행',
  '- 2027년 사업 공고와 참여의향서 양식이 확정되는 대로 가장 먼저 연락드리겠습니다.',
  '- 이번 응답은 정식 신청이 아니며, 참여 여부는 공고 내용을 확인하신 뒤 결정하시면 됩니다.',
  '- 접수 내용에 바꿀 부분이 있으면 이 메일에 회신으로 알려 주세요.',
  '',
  '궁금하신 점도 언제든 이 메일에 회신하시거나 hanauniv@udimpact.ai로 연락 주세요.',
  '감사합니다.',
  '',
  '홍성훈 드림',
  '유디임팩트 PM | hanauniv@udimpact.ai',
  '유디임팩트 주식회사 | https://udimpact.ai'
].join('\n');
function ackTemplate_() {
  let subj = ACK_SUBJECT, body = ACK_BODY;
  try {
    const m = SpreadsheetApp.openById(SHEET_ID).getSheetByName('콜드메일 본문').getDataRange().getValues();
    const get = k => { const r = m.find(x => String(x[0]).trim() === k); return r ? String(r[1]).trim() : ''; };
    subj = get('제목 (접수 확인)') || subj; body = get('본문 (접수 확인)') || body;
  } catch (e) {}
  return { subj, body };
}
function sendAck_(d, ts) {
  const email = clean_(d.email);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return '이메일 형식 오류로 미발송';
  const t = ackTemplate_();
  const map = { '{담당자명}': clean_(d.name), '{기업명}': clean_(d.company), '{희망 직무}': clean_(d.jobs) || '-',
    '{희망 인원}': clean_(d.count) || '-', '{희망 시기}': clean_(d.when) || '-', '{접수 일시}': String(ts).slice(0, 16) };
  const fill = s => Object.keys(map).reduce((a, k) => a.split(k).join(map[k]), s);
  MailApp.sendEmail({ to: email, subject: fill(t.subj), body: fill(t.body), htmlBody: mailHtml_(fill(t.body)),
    name: '유디임팩트 홍성훈', replyTo: NOTIFY_EMAIL, bcc: NOTIFY_EMAIL });
  return '발송 완료(' + email + ')';
}

// ===== 관리자 페이지(/admin) API =====
// 비밀번호는 처음 접속 때 설정 코드(ADMIN_SETUP_CODE, 스크립트 속성)로 한 번만 정함. 비밀번호 원문은 저장하지 않고 해시만 보관
function adminHash_(pw, salt) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8));
}
function admin_(d) {
  const P = PropertiesService.getScriptProperties(), C = CacheService.getScriptCache();
  const op = String(d.op || '');
  if (op === 'state') return { ok: true, hasPw: !!P.getProperty('ADMIN_PW_HASH') };
  if (op === 'setup') {
    if (P.getProperty('ADMIN_PW_HASH')) return { ok: false, error: '이미 비밀번호가 설정되어 있습니다.' };
    const code = P.getProperty('ADMIN_SETUP_CODE');
    if (!code || String(d.code || '').trim() !== code) return { ok: false, error: '설정 코드가 맞지 않습니다.' };
    if (String(d.pw || '').length < 8) return { ok: false, error: '비밀번호는 8자 이상으로 정해 주세요.' };
    const salt = Utilities.getUuid();
    P.setProperties({ ADMIN_PW_SALT: salt, ADMIN_PW_HASH: adminHash_(String(d.pw), salt) });
    P.deleteProperty('ADMIN_SETUP_CODE');
    return adminLogin_(P, C, String(d.pw));
  }
  if (op === 'login') return adminLogin_(P, C, String(d.pw || ''));
  const tok = String(d.token || '');
  if (!tok || !C.get('adm_' + tok)) return { ok: false, error: 'auth' };
  C.put('adm_' + tok, '1', 21600);
  if (op === 'overview') return adminOverview_();
  if (op === 'reply') return adminReply_(d);
  if (op === 'replyTest') return adminReplyTest_(d);
  if (op === 'addQuestion') return adminAddQuestion_(d);
  if (op === 'respStatus') return adminRespStatus_(d);
  if (op === 'markDone') return adminMarkDone_(d);
  if (op === 'logout') { C.remove('adm_' + tok); return { ok: true }; }
  return { ok: false, error: 'unknown op' };
}
function adminLogin_(P, C, pw) {
  const fails = Number(C.get('adm_fail') || 0);
  if (fails >= 10) return { ok: false, error: '로그인 시도가 너무 많습니다. 10분 뒤에 다시 시도해 주세요.' };
  const h = P.getProperty('ADMIN_PW_HASH'), salt = P.getProperty('ADMIN_PW_SALT');
  if (!h || adminHash_(pw, salt) !== h) { C.put('adm_fail', String(fails + 1), 600); return { ok: false, error: '비밀번호가 맞지 않습니다.' }; }
  const tok = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  C.put('adm_' + tok, '1', 21600);
  return { ok: true, token: tok };
}
function adminFmt_(v) { return v instanceof Date ? Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd HH:mm') : String(v == null ? '' : v); }
function adminAskSheet_() {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(ASK_TAB);
  if (sh.getRange(1, 10).getValue() !== '답변 내용') sh.getRange(1, 10, 1, 2).setValues([['답변 내용', '답변 일시']]).setFontWeight('bold').setBackground('#1f2a5c').setFontColor('#ffffff');
  return sh;
}
function adminOverview_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  // 응답
  const rv = ss.getSheetByName(SHEET_NAME).getDataRange().getValues();
  const responses = rv.slice(1).map((r, i) => ({ row: i + 2, at: adminFmt_(r[0]), company: String(r[1]), bizno: String(r[2]), type: String(r[3]), staff: String(r[4]),
    jobs: String(r[5]), count: String(r[6]), when: String(r[7]), place: String(r[8]), name: String(r[9]), phone: String(r[10]), email: String(r[11]),
    memo: String(r[12]), lois: String(r[14]), loir: String(r[15]), note: String(r[16]) })).filter(x => x.company && x.company.indexOf('[테스트]') !== 0);
  // 문의
  const ask = adminAskSheet_(); const av = ask.getDataRange().getValues();
  const questions = av.slice(1).map((r, i) => ({ row: i + 2, at: adminFmt_(r[0]), company: String(r[1]), name: String(r[2]), email: String(r[3]), q: String(r[4]),
    qa: String(r[5]), auto: String(r[6]), need: r[7] === true, memo: String(r[8]), answer: String(r[9] || ''), answeredAt: adminFmt_(r[10]) })).filter(x => x.q || x.company);
  // 콜드메일
  const cv = ss.getSheetByName('콜드메일 발송 대상').getDataRange().getValues();
  const cold = cv.slice(1).filter(r => String(r[2]).trim()).map((r, i) => ({ company: String(r[2]), type: String(r[3]), email: String(r[9]), status: String(r[11]),
    sentAt: adminFmt_(r[12]), memo: String(r[13]), resp: String(r[14]), visits: Number(r[17]) || 0, lastVisit: adminFmt_(r[19]), clicks: Number(r[20]) || 0, submitted: String(r[22] || '') }));
  // 일자별 현황(바로 다시 계산)
  try { buildDailyStats(); } catch (e) {}
  const ds = ss.getSheetByName('일자별 현황'); const daily = ds ? ds.getRange(2, 1, Math.max(ds.getLastRow() - 1, 1), 5).getDisplayValues().filter(r => r[0]) : [];
  // Q&A
  const qs = ss.getSheetByName(QA_TAB); const qa = qs ? qs.getDataRange().getDisplayValues().slice(1).filter(r => r[2]).map(r => ({ on: r[0] === 'TRUE', cat: r[1], q: r[2], a: r[3] })) : [];
  const trig = ScriptApp.getProjectTriggers().filter(g => g.getEventType() === ScriptApp.EventType.CLOCK).map(g => g.getHandlerFunction());
  // 최근 활동(방문 기록 최근 40건)
  const ls = ss.getSheetByName(LOG_TAB);
  const activity = ls && ls.getLastRow() > 1 ? ls.getRange(Math.max(2, ls.getLastRow() - 39), 1, Math.min(40, ls.getLastRow() - 1), 6).getValues()
    .reverse().map(r => ({ at: adminFmt_(r[0]), company: String(r[2]), action: String(r[3]), dev: String(r[5]) })) : [];
  // 예약된 리마인드 대상 수
  let remindTargets = 0;
  if (trig.indexOf('sendReminders') >= 0) cv.slice(1).forEach(r => {
    const dd = r[12] instanceof Date ? Utilities.formatDate(r[12], 'Asia/Seoul', 'yyyy-MM-dd') : String(r[12]);
    if (String(r[11]) === '발송 완료' && dd.indexOf(REMIND_FOR_DATE) === 0 && !String(r[14]).trim() && !String(r[22]).trim() && !/수신거부|리마인드 발송/.test(String(r[13]))) remindTargets++;
  });
  const schedule = { remind: trig.indexOf('sendReminders') >= 0 ? { at: PropertiesService.getScriptProperties().getProperty('REMIND_AT') || '', forDate: REMIND_FOR_DATE, targets: remindTargets } : null,
    coldmail: trig.indexOf('sendColdMails') >= 0, dailyStats: trig.indexOf('buildDailyStats') >= 0 };
  return { ok: true, now: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'), responses, questions, cold, daily, qa, triggers: trig, activity, schedule,
    quota: MailApp.getRemainingDailyQuota(), sheetUrl: ss.getUrl() };
}
function adminReply_(d) {
  const ask = adminAskSheet_(); const row = Number(d.row);
  if (!(row >= 2)) return { ok: false, error: '행 번호 오류' };
  const r = ask.getRange(row, 1, 1, 11).getValues()[0];
  const to = String(d.to || r[3]).trim();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(to)) return { ok: false, error: '받는 사람 이메일이 올바르지 않습니다.' };
  const subject = String(d.subject || '').trim(), body = String(d.body || '').trim();
  if (!subject || !body) return { ok: false, error: '제목과 본문을 입력해 주세요.' };
  MailApp.sendEmail({ to, subject, body, htmlBody: mailHtml_(body), name: '유디임팩트 홍성훈', replyTo: NOTIFY_EMAIL, bcc: NOTIFY_EMAIL });
  const at = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
  ask.getRange(row, 8).setValue(false);
  ask.getRange(row, 10, 1, 2).setValues([[body, at]]);
  if (d.addQA && d.addQA.q && d.addQA.a) {
    const qs = SpreadsheetApp.openById(SHEET_ID).getSheetByName(QA_TAB);
    qs.appendRow([true, d.addQA.cat || '기타', d.addQA.q, d.addQA.a, d.addQA.kw || '']);
    qs.getRange(qs.getLastRow(), 1).insertCheckboxes().setValue(true);
  }
  return { ok: true, at };
}
function adminAddQuestion_(d) {
  const ask = adminAskSheet_();
  const company = String(d.company || '').trim(), q = String(d.q || '').trim();
  if (!company || !q) return { ok: false, error: '기업명과 문의 내용을 입력해 주세요.' };
  ask.appendRow([Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'), company, String(d.name || ''), String(d.email || ''), q, '', '직접 등록(' + (d.channel || '메일') + ')', true, '']);
  ask.getRange(ask.getLastRow(), 8).insertCheckboxes().setValue(true);
  return { ok: true };
}
function adminMarkDone_(d) {
  const ask = adminAskSheet_(); const row = Number(d.row);
  if (!(row >= 2)) return { ok: false, error: '행 번호 오류' };
  ask.getRange(row, 8).setValue(false);
  if (d.memo != null) ask.getRange(row, 9).setValue(String(d.memo));
  ask.getRange(row, 11).setValue(Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'));
  return { ok: true };
}
function adminRespStatus_(d) {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(SHEET_NAME); const row = Number(d.row);
  if (!(row >= 2)) return { ok: false, error: '행 번호 오류' };
  const col = { lois: 15, loir: 16, note: 17 }[d.field];
  if (!col) return { ok: false, error: '항목 오류' };
  sh.getRange(row, col).setValue(String(d.value || ''));
  return { ok: true };
}
function adminReplyTest_(d) {
  const subject = String(d.subject || '').trim(), body = String(d.body || '').trim();
  if (!subject || !body) return { ok: false, error: '제목과 본문을 입력해 주세요.' };
  MailApp.sendEmail({ to: NOTIFY_EMAIL, subject: '[테스트] ' + subject, body, htmlBody: mailHtml_(body), name: '유디임팩트 홍성훈' });
  return { ok: true, to: NOTIFY_EMAIL };
}
