function runSetupNow() { setupDailyInternFetch(); }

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

    // 스팸 방지: 사람에게 안 보이는 칸이 채워져 있으면 무시
    if (d.website) return json_({ ok: true });

    // 필수 항목 확인
    const need = ['company', 'staff', 'jobs', 'count', 'name', 'phone', 'email'];
    const miss = need.filter(k => !String(d[k] || '').trim());
    if (miss.length) return json_({ ok: false, error: 'missing', fields: miss });

    const sh = sheet_();
    sh.appendRow([
      Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'),
      clean_(d.company), clean_(d.bizno), clean_(d.type), clean_(d.staff),
      clean_(d.jobs), clean_(d.count), clean_(d.when), clean_(d.place),
      clean_(d.name), clean_(d.phone), clean_(d.email), clean_(d.memo),
      d.agree ? '동의' : '미동의', '미발송', '대기', ''
    ]);

    if (NOTIFY_EMAIL) {
      MailApp.sendEmail({
        to: NOTIFY_EMAIL,
        subject: `[수요조사] 새 응답 — ${clean_(d.company)} (${clean_(d.count)}명)`,
        body:
          `기업명: ${clean_(d.company)}\n기업 유형: ${clean_(d.type)}\n` +
          `희망 직무: ${clean_(d.jobs)}\n희망 인원: ${clean_(d.count)}명 / ${clean_(d.when)}\n` +
          `담당자: ${clean_(d.name)} / ${clean_(d.phone)} / ${clean_(d.email)}\n` +
          `궁금한 점: ${clean_(d.memo) || '-'}\n\n시트: ${SpreadsheetApp.openById(SHEET_ID).getUrl()}`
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
function doGet() {
  return json_({ ok: true, message: '수요조사 접수 중입니다.' });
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
    ['수요조사 사이트(https://udimpact-intern2027.netlify.app)에서 기업이 제출한 응답이 자동으로 쌓이는 시트입니다.'],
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
    ['A','베어베터','사회적기업·장애인표준사업장','인쇄·화훼·커피 등 B2B','서울 성동구','종업원 349명(국민연금 기준)','브랜드 디자인, 콘텐츠, 경영지원','bearcruit@bearbetter.net','채용 공고에 공개된 입사지원 메일 — 인사 담당 회신 가능성 높음','대규모 사회적기업, 사무·디자인 직무 상시 운영'],
    ['A','동구밭','사회적기업·소셜벤처·장애인표준사업장','친환경 고체 화장품 제조','서울 성수동','51~200명','콘텐츠 마케팅, 이커머스 운영, 디자인','','홈페이지 고객센터·채용 메일 확인 필요','자사몰·OEM 사업 확장, 마케팅 실무 수요'],
    ['A','테스트웍스','사회적기업','AI 데이터·SW 테스트','서울 송파구','확인 필요(사회적기업 중 규모 큰 편)','IT와 데이터, 경영지원','','홈페이지 문의 메일 확인 필요','포용 고용 IT 사회적기업, 데이터 직무 인턴 적합'],
    ['A','엠와이소셜컴퍼니(MYSC)','B Corp·임팩트 투자·컨설팅','임팩트 액셀러레이팅','서울 강남구','51~200명','ESG와 임팩트, 리서치, 콘텐츠','','홈페이지 문의 메일 확인 필요','B Corp, 임팩트 업무 이해도 높은 청년 선호'],
    ['A','루트에너지','사회적기업·B Corp','재생에너지 주민참여','서울 성수동(헤이그라운드)','28명(2023)','ESG와 임팩트, 콘텐츠 기획','','홈페이지 문의 메일 확인 필요','B Corp 재인증, 에너지 전환 실무'],
    ['A','에누마','소셜벤처','AI 기초교육 소프트웨어','서울 성수동(헤이그라운드)','확인 필요','콘텐츠 기획, 디자인, IT','','홈페이지 문의 메일 확인 필요','글로벌 에듀테크, 헤이그라운드 대표 입주사'],
    ['A','아로마티카','B Corp(국내 상장사 첫 인증)','스칼프·스킨케어','서울','확인 필요(상장사)','광고 마케팅, 콘텐츠, 해외영업 지원','','IR·고객센터 메일 확인 필요','2026년 B Corp 인증, 해외 유통 확대 중'],
    ['A','퓨처스콜레','소셜벤처','지식 비즈니스 플랫폼(라이브클래스)','서울 성수동(헤이그라운드)','확인 필요','광고 마케팅, IT와 데이터','','홈페이지 문의 메일 확인 필요','플랫폼 성장기, 마케팅·운영 실무 수요'],
    ['A','식스티헤르츠','소셜벤처','재생에너지 IT 서비스','서울 성수동(헤이그라운드)','확인 필요','IT와 데이터, ESG','','홈페이지 문의 메일 확인 필요','기후테크, 데이터 직무 적합'],
    ['B','오후두시랩','B Corp','AI 탄소회계 솔루션','서울','확인 필요','ESG와 임팩트, 마케팅','','홈페이지 문의 메일 확인 필요','B Corp, 탄소회계 실무'],
    ['B','이큐포올','B Corp·소셜벤처','AI 수어 번역','서울','확인 필요','콘텐츠 기획, IT','','홈페이지 문의 메일 확인 필요','접근성 기술 소셜벤처'],
    ['B','리하베스트','B Corp','푸드 업사이클링','서울','확인 필요','광고 마케팅, 경영지원','','홈페이지 문의 메일 확인 필요','B Corp, 순환경제 브랜드'],
    ['B','토도웍스','B Corp·소셜벤처','휠체어 전동화 키트','서울','확인 필요','디자인, 마케팅','','홈페이지 문의 메일 확인 필요','B Corp, 이동권 기술'],
    ['B','트리플래닛','B Corp·소셜벤처','숲 조성 캠페인','서울','확인 필요','콘텐츠 기획, 광고 마케팅','','홈페이지 문의 메일 확인 필요','B Corp, 캠페인 콘텐츠 실무'],
    ['B','닷(Dot)','B Corp·소셜벤처','점자 디스플레이','서울','확인 필요','IT, 해외 마케팅 지원','','홈페이지 문의 메일 확인 필요','B Corp, 접근성 하드웨어'],
    ['B','째깍악어','소셜벤처','아이돌봄 매칭 플랫폼','서울','확인 필요','광고 마케팅, 운영','','홈페이지 문의 메일 확인 필요','플랫폼 운영·마케팅 수요'],
    ['B','웰로','소셜벤처','맞춤형 공공정책 추천','서울','확인 필요','콘텐츠 기획, 데이터','','홈페이지 문의 메일 확인 필요','공공정책 데이터 실무'],
    ['B','노란들판','사회적기업(서울시 사회적경제 우수기업)','실사출력·인쇄디자인','서울 성북구','확인 필요','디자인, 경영지원','','홈페이지·대표번호 확인 필요','2026 서울시 우수기업'],
    ['B','사회적협동조합 도우누리','사회적협동조합(서울시 우수기업)','돌봄 사회서비스','서울 광진구','확인 필요','경영 사무, 콘텐츠','','홈페이지·대표번호 확인 필요','2026 서울시 우수기업, 비영리 성격'],
    ['B','맘스커리어','사회적기업(서울시 우수기업)','언론·육아교실','서울 영등포구','확인 필요','콘텐츠 기획, 마케팅','','홈페이지 문의 메일 확인 필요','2026 서울시 우수기업, 콘텐츠 직무'],
    ['B','아워스토리','사회적경제기업(서울시 우수기업)','HRD·AI 교육 기획','서울 구로구','확인 필요','콘텐츠 기획, 교육 운영','','홈페이지 문의 메일 확인 필요','2026 서울시 우수기업, 교육 기획 실무'],
    ['B','에이티소프트','사회적경제기업(서울시 우수기업)','시각장애인 전자점자 솔루션','서울 금천구','확인 필요','IT, 경영지원','','홈페이지 문의 메일 확인 필요','2026 서울시 우수기업, 접근성 IT'],
    ['B','루트임팩트(헤이그라운드)','비영리 사단법인','임팩트 커뮤니티 오피스','서울 성수동','확인 필요','콘텐츠, 커뮤니티 운영','membership@heyground.com','입주 문의 메일(공개) — 담당 부서 전달 요청','입주사 124곳 네트워크, 공동 안내 협업 가능성'],
    ['B','기후솔루션','비영리 사단법인','기후 정책 연구·법률','서울 성수동(헤이그라운드)','확인 필요','리서치, 콘텐츠','','홈페이지 문의 메일 확인 필요','비영리도 참여 대상, 리서치 직무']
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
      'https://udimpact-intern2027.netlify.app',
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
      '사전 수요조사: https://udimpact-intern2027.netlify.app',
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
const SITE_URL = 'https://udimpact-intern2027.netlify.app';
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
    ['A','엠와이소셜컴퍼니(MYSC)','임팩트 액셀러레이터·B Corp','임팩트 투자·컨설팅','서울','충족','임직원 73명(2026.8)으로 10인 이상','ESG와 임팩트 리서치, 콘텐츠','','홈페이지 문의 메일 확인 필요'],
    ['A','닷(Dot)','B Corp·소셜벤처','점자 디스플레이','서울','충족','임직원 55명(2026.5)으로 10인 이상','해외 마케팅 지원, 콘텐츠, IT','','홈페이지 문의 메일 확인 필요'],
    ['A','임팩트스퀘어','임팩트 액셀러레이터','소셜벤처 액셀러레이팅·ESG 컨설팅','서울','충족','임직원 53명(2026.6)으로 10인 이상','ESG와 임팩트 리서치, 경영지원','','홈페이지 문의 메일 확인 필요'],
    ['A','아로마티카','B Corp(상장사)','스킨·스칼프케어','서울','충족','상장사로 10인 이상 명확. 정확한 인원은 수요조사에서 확인','광고 마케팅, 콘텐츠, 해외영업 지원','','IR·고객센터 메일 확인 필요'],
    ['A','테스트웍스','사회적기업','AI 데이터·SW 테스트','서울 송파구','충족 유력','언론상 사회적기업, 규모 큰 편. 인증 유지 여부만 확인','IT와 데이터, 경영지원','','홈페이지 문의 메일 확인 필요'],
    ['A','루트에너지','소셜벤처·B Corp','재생에너지 주민참여','서울 성수동','충족 유력','28명(2023 기준). 최신 인원 10인 이상 유지 확인','ESG와 임팩트, 콘텐츠 기획','','홈페이지 문의 메일 확인 필요'],
    ['A','소소한소통','사회적경제기업(서울시 우수)','발달장애인용 쉬운 정보 콘텐츠','서울 금천구','확인 필요','예비사회적기업 이력. 인증 사회적기업 전환 여부 또는 10인 이상인지 확인','콘텐츠 기획, 디자인','','홈페이지 문의 메일 확인 필요'],
    ['A','루트임팩트(헤이그라운드)','비영리 사단법인','임팩트 커뮤니티 오피스','서울 성수동','충족','비영리법인은 참여 대상. 입주사 네트워크로 공동 안내 협업 가능','콘텐츠, 커뮤니티 운영','membership@heyground.com','입주 문의 메일(공개). 담당 부서 전달 요청'],
    ['B','트리플래닛','B Corp·소셜벤처','나무 심기 캠페인','서울','충족(경계)','14명(2026.6). 신청 직전 월말에 10인 이상인지 확인','콘텐츠 기획, 캠페인 마케팅','','홈페이지 문의 메일 확인 필요'],
    ['B','웰로','소셜벤처','공공정책·지원사업 추천','세종(본사)','충족(경계)','18명(2026.6)이나 최근 감소 추세. 근무지(서울 사무소 여부) 확인','콘텐츠 기획, 데이터','','홈페이지 문의 메일 확인 필요'],
    ['B','오후두시랩','B Corp','AI 탄소회계 솔루션','경기 성남','충족(경계)','11명(2026.6). 10인 유지 또는 벤처기업 인증 여부 확인','ESG와 임팩트, 마케팅','','홈페이지 문의 메일 확인 필요'],
    ['B','기후솔루션','비영리 사단법인','기후 정책 연구·법률','서울 성수동','충족','비영리법인은 참여 대상','리서치, 콘텐츠','','홈페이지 문의 메일 확인 필요'],
    ['B','사회적협동조합 도우누리','사회적협동조합(비영리법인)','돌봄 사회서비스','서울 광진구','충족','사회적협동조합은 비영리법인으로 참여 대상. 사무 직무가 있는지 확인','경영 사무, 콘텐츠','','홈페이지·대표번호 확인 필요'],
    ['B','째깍악어(커넥팅더닷츠)','소셜벤처','아이돌봄 매칭 플랫폼','서울','확인 필요','직영 센터 6곳 운영 등 규모 큰 편. 인원 수치 확인','광고 마케팅, 운영','','홈페이지 문의 메일 확인 필요'],
    ['B','에누마','소셜벤처','AI 기초교육 소프트웨어','서울 성수동','확인 필요','글로벌 에듀테크로 10인 이상 유력. 국내 법인 인원 확인','콘텐츠 기획, 디자인, IT','','홈페이지 문의 메일 확인 필요'],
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


// ===== 인턴 공고 기업 수집 (고용24·사람인 정식 API) =====
// 인증키는 Apps Script 왼쪽 톱니(프로젝트 설정) > 스크립트 속성에 넣음
//   WORK24_KEY   : 고용24 OPEN-API 채용정보 인증키
//   SARAMIN_KEY  : 사람인 API access-key (없으면 사람인은 건너뜀)
const INTERN_TAB = '인턴 공고 기업';
const INTERN_HEAD = ['회사명', '사업자등록번호', '업종', '규모(고용24)', '참여 기준 판정', '진행 중 공고 수', '최근 공고 제목', '공고 링크', '근무지역', '가장 늦은 마감일', '출처', '처음 발견', '마지막 확인', '발송 대상 등록', '연락 창구(공식)', '메모', '발송 대상으로 옮기기'];
const INTERN_KEYWORDS = ['인턴', '체험형'];
const INTERN_MAX_PAGES = 5;            // 키워드당 최대 페이지 (고용24 100건, 사람인 110건씩)
const EXCLUDE_IND = /파견|인력\s*공급|인력공급|초등학교|중학교|고등학교|대학교|유흥|주점|갬블링|사행/;

function normCo_(s) {
  return String(s || '').replace(/\(주\)|㈜|주식회사|\(유\)|유한회사|\(사\)|사단법인|재단법인|\s/g, '').toLowerCase();
}

function work24Call_(params) {
  const key = PropertiesService.getScriptProperties().getProperty('WORK24_KEY');
  const q = Object.assign({ authKey: key, callTp: 'L', returnType: 'XML', display: 100, empTpGb: 1, regDate: 'M-1', sortOrderBy: 'DESC' }, params);
  const url = 'https://www.work24.go.kr/cm/openApi/call/wk/callOpenApiSvcInfo210L01.do?' +
    Object.keys(q).map(k => k + '=' + encodeURIComponent(q[k])).join('&');
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('고용24 응답 ' + res.getResponseCode());
  const root = XmlService.parse(res.getContentText()).getRootElement();
  const err = root.getChildText('message') || root.getChildText('error');
  if (root.getName() !== 'wantedRoot') throw new Error('고용24 오류: ' + (err || res.getContentText().slice(0, 200)));
  const total = Number(root.getChildText('total') || 0);
  const list = root.getChildren('wanted').map(w => ({
    id: 'W' + w.getChildText('wantedAuthNo'),
    company: w.getChildText('company'), busino: w.getChildText('busino') || '',
    ind: w.getChildText('indTpNm') || '', title: w.getChildText('title') || '',
    region: w.getChildText('region') || '', close: w.getChildText('closeDt') || '',
    url: w.getChildText('wantedInfoUrl') || '', src: '고용24'
  }));
  return { total, list };
}

function work24Collect_() {
  const key = PropertiesService.getScriptProperties().getProperty('WORK24_KEY');
  if (!key) return { posts: [], big: new Set(), small: new Set(), note: '고용24 키 없음' };
  const posts = [], big = new Set(), small = new Set();
  INTERN_KEYWORDS.forEach(kw => {
    for (let p = 1; p <= INTERN_MAX_PAGES; p++) {
      const r = work24Call_({ keyword: kw, startPage: p });
      posts.push(...r.list.filter(x => /인턴|체험형/.test(x.title)));
      if (p * 100 >= r.total) break;
    }
    // 규모 구분: 10인 이상 / 10인 미만
    for (let p = 1; p <= INTERN_MAX_PAGES; p++) {
      const r = work24Call_({ keyword: kw, startPage: p, workerCnt: 'W10|W30|W50|W100' });
      r.list.forEach(x => big.add(x.id));
      if (p * 100 >= r.total) break;
    }
    for (let p = 1; p <= 2; p++) {
      const r = work24Call_({ keyword: kw, startPage: p, workerCnt: 'W5|W9' });
      r.list.forEach(x => small.add(x.id));
      if (p * 100 >= r.total) break;
    }
  });
  return { posts, big, small, note: '' };
}

function saraminCollect_() {
  const key = PropertiesService.getScriptProperties().getProperty('SARAMIN_KEY');
  if (!key) return { posts: [], note: '사람인 키 없음' };
  const since = Math.floor(Date.now() / 1000) - 30 * 86400;
  const posts = [];
  INTERN_KEYWORDS.forEach(kw => {
    for (let s = 0; s < INTERN_MAX_PAGES; s++) {
      const url = 'https://oapi.saramin.co.kr/job-search?access-key=' + encodeURIComponent(key) +
        '&keywords=' + encodeURIComponent(kw) + '&sr=directhire&published_min=' + since +
        '&count=110&start=' + s + '&sort=pd&fields=expiration-date';
      const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { Accept: 'application/json' } });
      const j = JSON.parse(res.getContentText() || '{}');
      if (j.result) throw new Error('사람인 오류 ' + j.result.code + ': ' + j.result.message);
      const jobs = (j.jobs && j.jobs.job) || [];
      jobs.forEach(x => {
        const pos = x.position || {};
        const type = (pos['job-type'] && pos['job-type'].name) || '';
        const title = pos.title || '';
        if (!/인턴|체험형/.test(type + ' ' + title)) return;
        if (String(x.active) === '0') return;
        posts.push({
          id: 'S' + x.id,
          company: (x.company && x.company.detail && x.company.detail.name) || '',
          busino: '', ind: (pos.industry && pos.industry.name) || '', title,
          region: ((pos.location && pos.location.name) || '').replace(/&gt;/g, '>'),
          close: x['expiration-date'] ? String(x['expiration-date']).slice(0, 10) : '',
          url: x.url || '', src: '사람인'
        });
      });
      if ((s + 1) * 110 >= Number((j.jobs && j.jobs.total) || 0)) break;
    }
  });
  return { posts, note: '' };
}

// 매일 실행: 인턴 공고 낸 기업을 모아 「인턴 공고 기업」 탭에 회사 단위로 정리
function fetchInternJobs() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sh = internSheet_(ss);
  const today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');

  const w = work24Collect_();
  const s = saraminCollect_();
  if (!w.posts.length && !s.posts.length && w.note && s.note) throw new Error('인증키가 없습니다. 스크립트 속성에 WORK24_KEY 또는 SARAMIN_KEY를 넣어 주세요.');

  // 회사 단위로 묶기
  const co = {};
  [...w.posts, ...s.posts].forEach(p => {
    if (!p.company || EXCLUDE_IND.test(p.ind)) return;
    const k = normCo_(p.company);
    const c = co[k] || (co[k] = { name: p.company, busino: '', ind: '', size: '', posts: [], src: new Set() });
    if (p.busino && !c.busino) c.busino = p.busino;
    if (p.ind && !c.ind) c.ind = p.ind;
    if (w.big.has(p.id)) c.size = '10인 이상';
    else if (w.small.has(p.id) && !c.size) c.size = '10인 미만';
    if (!c.posts.some(x => x.id === p.id)) c.posts.push(p);
    c.src.add(p.src);
  });

  // 발송 대상 탭에 이미 있는 회사
  const tgt = ss.getSheetByName('콜드메일 발송 대상');
  const tgtNames = new Set(tgt.getRange('C2:C').getValues().flat().filter(String).map(normCo_));

  // 기존 행: 수기 입력 칸(연락 창구·메모·처음 발견)을 보존
  const last = sh.getLastRow();
  const old = {};
  if (last > 1) sh.getRange(2, 1, last - 1, INTERN_HEAD.length).getValues().forEach(r => {
    old[normCo_(r[0])] = { first: r[11], contact: r[14], memo: r[15], move: r[16], row: r };
  });

  const rows = [];
  Object.keys(co).forEach(k => {
    const c = co[k];
    c.posts.sort((a, b) => String(b.close).localeCompare(String(a.close)));
    const o = old[k] || {};
    const judge = c.size === '10인 이상' ? '충족 유력' : c.size === '10인 미만' ? '확인 필요(인증 여부)' : '확인 필요';
    rows.push([c.name, c.busino, c.ind, c.size || '미상', judge, c.posts.length, c.posts[0].title, c.posts[0].url,
      c.posts[0].region, c.posts[0].close, [...c.src].join('·'), o.first || today, today,
      tgtNames.has(k) ? '등록됨' : '', o.contact || '', o.memo || '', o.move === true]);
    delete old[k];
  });
  // 이번에 안 보인 회사는 지우지 않고 「공고 마감」으로 남김
  Object.keys(old).forEach(k => {
    const r = old[k].row.slice();
    if (!String(r[15]).startsWith('공고 마감')) r[15] = ('공고 마감(' + today + ' 확인) ' + (r[15] || '')).trim();
    r[5] = 0; r[13] = tgtNames.has(k) ? '등록됨' : r[13];
    rows.push(r);
  });

  rows.sort((a, b) => (b[5] > 0) - (a[5] > 0) || String(a[4]).localeCompare(String(b[4])) || b[5] - a[5]);
  if (last > 1) sh.getRange(2, 1, last - 1, INTERN_HEAD.length).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, INTERN_HEAD.length).setValues(rows);
  sh.getRange(2, 17, Math.max(rows.length, 1), 1).insertCheckboxes();
  sh.getRange('B1').setNote('마지막 수집: ' + today + ' / 고용24 ' + w.posts.length + '건' + (w.note ? '(' + w.note + ')' : '') +
    ', 사람인 ' + s.posts.length + '건' + (s.note ? '(' + s.note + ')' : ''));
  Logger.log('인턴 공고 기업 ' + Object.keys(co).length + '곳 (고용24 ' + w.posts.length + '건, 사람인 ' + s.posts.length + '건)');
}

function internSheet_(ss) {
  let sh = ss.getSheetByName(INTERN_TAB);
  if (sh) return sh;
  sh = ss.insertSheet(INTERN_TAB);
  sh.getRange(1, 1, 1, INTERN_HEAD.length).setValues([INTERN_HEAD]).setFontWeight('bold')
    .setBackground('#1f2a5c').setFontColor('#ffffff').setWrap(true).setVerticalAlignment('middle');
  sh.setFrozenRows(1); sh.setFrozenColumns(1);
  [180, 110, 160, 85, 120, 70, 260, 200, 130, 95, 80, 90, 90, 80, 200, 200, 90].forEach((wd, i) => sh.setColumnWidth(i + 1, wd));
  const E = sh.getRange('E2:E1000');
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('충족 유력').setBackground('#e8f5d9').setFontColor('#3d7a13').setRanges([E]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('확인 필요').setBackground('#fdf6c8').setFontColor('#7a6a00').setRanges([E]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('등록됨').setBackground('#d9f5e3').setFontColor('#137a3c').setRanges([sh.getRange('N2:N1000')]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$F2=0').setFontColor('#9aa0a6').setRanges([sh.getRange('A2:P1000')]).build()
  ]);
  return sh;
}

// 「발송 대상으로 옮기기」에 체크한 회사를 콜드메일 발송 대상 맨 아래에 추가하고 추적 링크까지 붙임
function moveCheckedToTargets() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sh = ss.getSheetByName(INTERN_TAB);
  const t = ss.getSheetByName('콜드메일 발송 대상');
  const v = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), INTERN_HEAD.length).getValues();
  const have = new Set(t.getRange('C2:C').getValues().flat().filter(String).map(normCo_));
  let n = t.getRange('C2:C').getValues().flat().filter(String).length;
  const add = [];
  v.forEach((r, i) => {
    if (r[16] !== true || have.has(normCo_(r[0]))) return;
    n++;
    add.push([n, 'B', r[0], '인턴 공고 기업', r[2], r[8], r[3] === '10인 이상' ? '충족 유력' : '확인 필요',
      '인턴 공고 진행 중(' + r[10] + ', ' + r[6] + '). 규모 ' + r[3] + (r[1] ? ', 사업자번호 ' + r[1] : ''),
      '', '', r[14] || '홈페이지 공식 문의처 확인 필요', '미발송', '', '']);
    sh.getRange(i + 2, 14).setValue('등록됨');
    sh.getRange(i + 2, 17).setValue(false);
  });
  if (!add.length) { Logger.log('옮길 회사 없음'); return; }
  t.getRange(n - add.length + 2, 1, add.length, 14).setValues(add);
  setupTracking();   // 새 회사에 추적코드·개인 링크 부여
  Logger.log(add.length + '곳을 발송 대상에 추가');
}

// 한 번만 실행: 매일 아침 8시에 자동 수집
function setupDailyInternFetch() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'fetchInternJobs').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('fetchInternJobs').timeBased().everyDays(1).atHour(8).inTimezone('Asia/Seoul').create();
  const ss = SpreadsheetApp.openById(SHEET_ID);
  internSheet_(ss);
  const g = ss.getSheetByName('안내');
  const gv = g.getRange('A1:A120').getValues().flat();
  if (gv.indexOf('■ 인턴 공고 기업 (자동 수집)') < 0) {
    const end = g.getLastRow() + 2;
    const add = [
      ['■ 인턴 공고 기업 (자동 수집)'],
      ['매일 아침 8시에 고용24·사람인 정식 API로 최근 한 달 안에 「인턴」「체험형」 공고를 올린 회사를 모아 「인턴 공고 기업」 탭에 회사 단위로 정리합니다.'],
      ['파견·인력공급업, 학교, 유흥·사행 업종은 인턴형 참여 제외 대상이라 자동으로 뺍니다. 규모는 고용24에 표시된 사원수 기준입니다.'],
      ['연락 창구는 회사 홈페이지의 공식 문의처만 적습니다. 공고에 적힌 채용 담당자 개인 연락처는 수집하지 않습니다.'],
      ['보낼 회사는 맨 오른쪽 칸을 체크한 뒤 Apps Script에서 moveCheckedToTargets를 실행하면 「콜드메일 발송 대상」에 추가되고 개인 링크도 붙습니다.']
    ];
    g.getRange(end, 1, add.length, 1).setValues(add).setFontSize(11).setWrap(true);
    g.getRange(end, 1).setFontWeight('bold').setFontColor('#4f7dff');
  }
  Logger.log('매일 08시 자동 수집 설정 완료');
}
