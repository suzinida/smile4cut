/**
 * 📸 스마일네컷 — 셀프 사진 부스 (구글 시트 템플릿)
 * ---------------------------------------------------------
 * 이 코드는 고칠 필요가 없어요.
 * 문구·색상·카운트다운 등은 시트의 [설정] 탭에서 바꾸세요.
 * ---------------------------------------------------------
 */

const SHEET_SETTINGS = '설정';
const SHEET_LOG = '기록';

const DEFAULT_SETTINGS = [
  ['앱 이름', '스마일네컷', '대기 화면 제목, 사진 아래쪽 큰 제목'],
  ['하단 문구', '2026 유가중 스마일마켓', '사진 아래쪽에 들어가는 문구'],
  ['저장 폴더 주소', '', '사진을 저장할 구글 드라이브 폴더 주소를 붙여넣기 (비워 두면 아래 이름으로 새 폴더를 자동으로 만듦)'],
  ['저장 폴더 이름', '스마일네컷 사진', '폴더 주소가 비어 있을 때 내 드라이브에 자동으로 만들어질 폴더 이름'],
  ['카운트다운(초)', 5, '한 컷 찍기 전에 기다리는 시간 (2~10)'],
  ['다시 찍기 횟수', 1, '한 팀이 다시 찍을 수 있는 횟수 (0이면 다시 찍기 없음)'],
  ['여분 컷 수', 2, '"N장 찍고 고르기"에서 더 찍는 장수 (예: 네컷+2 → 6장 찍고 4장 고르기)'],
  ['포즈 미션 사용', '예', '예 / 아니오'],
  ['포즈 미션 목록', '하트 만들기, 놀란 표정, 브이 두 개, 옆 사람 볼 콕, 손가락 하트, 윙크, 꽃받침, 엄지 척, 머리 위 하트, 볼 빵빵', '쉼표(,)로 구분해서 자유롭게 추가'],
  ['QR 공유 사용', '예', '예: 사진을 "링크가 있는 사람 보기"로 바꾸고 QR 표시 / 아니오: 저장만'],
  ['관리자 PIN', '1234', '화면 오른쪽 위 모서리를 2초 누르면 나오는 관리자 화면 비밀번호'],
];

/* ---------- 시트 메뉴 ---------- */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('📸 스마일네컷')
    .addItem('초기 설정 하기', 'setup')
    .addToUi();
}

/* ---------- 초기 설정 (처음 한 번 실행) ---------- */
function setup() {
  ensureSetup_();
  const folder = getFolder_();
  const msg = '초기 설정 완료!\n\n· [설정] 탭에서 문구를 바꿀 수 있어요.\n· 사진은 드라이브 "' + folder.getName() + '" 폴더에 저장돼요.\n\n이제 [배포 → 새 배포]로 웹 앱을 배포하세요.';
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); }
}

function ensureSetup_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let s = ss.getSheetByName(SHEET_SETTINGS);
  if (!s) {
    s = ss.insertSheet(SHEET_SETTINGS, 0);
    s.getRange(1, 1, 1, 3).setValues([['항목', '값', '설명']])
      .setFontWeight('bold').setBackground('#ffe2c6');
    s.getRange(2, 1, DEFAULT_SETTINGS.length, 3).setValues(DEFAULT_SETTINGS);
    s.getRange(2, 2, DEFAULT_SETTINGS.length, 1).setBackground('#fffbe6').setNumberFormat('@');
    s.getRange(2, 2, DEFAULT_SETTINGS.length, 1).setValues(DEFAULT_SETTINGS.map(r => [String(r[1])]));
    s.getRange(2, 3, DEFAULT_SETTINGS.length, 1).setFontColor('#888888');
    s.setColumnWidth(1, 150); s.setColumnWidth(2, 380); s.setColumnWidth(3, 460);
    s.setFrozenRows(1);
  }

  let l = ss.getSheetByName(SHEET_LOG);
  if (!l) {
    l = ss.insertSheet(SHEET_LOG);
    l.getRange(1, 1, 1, 5).setValues([['번호', '저장 시각', '프레임', '파일 이름', '사진 링크']])
      .setFontWeight('bold').setBackground('#ffe2c6');
    l.setColumnWidth(2, 160); l.setColumnWidth(4, 220); l.setColumnWidth(5, 380);
    l.setFrozenRows(1);
  }
}

/* ---------- 설정 읽기 ---------- */
function getSettings_() {
  ensureSetup_();
  const rows = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName(SHEET_SETTINGS).getDataRange().getValues();
  const m = {};
  rows.slice(1).forEach(r => { if (r[0] !== '') m[String(r[0]).trim()] = r[1]; });

  const yes = v => String(v).trim() === '예';
  const num = (v, min, max, def) => {
    const n = Number(v);
    return isNaN(n) ? def : Math.min(max, Math.max(min, Math.round(n)));
  };

  return {
    appName: String(m['앱 이름'] || '스마일네컷'),
    footer: String(m['하단 문구'] || ''),
    folderUrl: String(m['저장 폴더 주소'] || '').trim(),
    folderName: String(m['저장 폴더 이름'] || '스마일네컷 사진'),
    countdown: num(m['카운트다운(초)'], 2, 10, 5),
    retakes: num(m['다시 찍기 횟수'], 0, 5, 1),
    extra: num(m['여분 컷 수'] === undefined ? 2 : m['여분 컷 수'], 0, 4, 2),
    poseOn: yes(m['포즈 미션 사용']),
    poses: String(m['포즈 미션 목록'] || '').split(',').map(t => t.trim()).filter(Boolean),
    qrOn: yes(m['QR 공유 사용']),
    pin: String(m['관리자 PIN'] || '1234').trim(),
  };
}

/* 화면(앱)에 보낼 설정 — PIN 같은 건 빼고 보냄 */
function getConfig() {
  const c = getSettings_();
  delete c.pin;
  delete c.folderName;
  delete c.folderUrl;
  try { c.appUrl = ScriptApp.getService().getUrl() || ''; } catch (e) { c.appUrl = ''; } // 대기 화면 접속 QR용
  return c;
}

/* ---------- 저장 폴더 ---------- */
function getFolder_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = getSettings_();

  // ① 설정 탭에 폴더 주소를 넣었으면 그 폴더에 저장
  if (cfg.folderUrl) {
    const m = cfg.folderUrl.match(/folders\/([\w-]{10,})/) || cfg.folderUrl.match(/[?&]id=([\w-]{10,})/) || cfg.folderUrl.match(/^([\w-]{10,})$/);
    if (!m) throw new Error('설정 탭의 "저장 폴더 주소"가 올바른 구글 드라이브 폴더 주소가 아니에요.');
    try {
      const f = DriveApp.getFolderById(m[1]);
      f.getName();
      return f;
    } catch (e) {
      throw new Error('"저장 폴더 주소"의 폴더를 열 수 없어요. 주소가 맞는지, 이 시트 주인 계정에 편집 권한이 있는지 확인해 주세요.');
    }
  }

  // ② 비어 있으면 내 드라이브에 폴더를 자동으로 만들어 계속 사용
  const key = 'FOLDER_ID_' + ss.getId();   // 시트를 복사하면 새 폴더가 따로 생김
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty(key);
  if (id) {
    try {
      const f = DriveApp.getFolderById(id);
      if (!f.isTrashed()) return f;
    } catch (e) { /* 폴더가 없거나 권한 없음 → 새로 만듦 */ }
  }
  const folder = DriveApp.createFolder(cfg.folderName);
  props.setProperty(key, folder.getId());
  return folder;
}

/* ---------- GitHub Pages 화면이 부르는 API ---------- */
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (req.action === 'config') return json_(getConfig());
    if (req.action === 'save') return json_(savePhoto(req.b64, req.layout));
    if (req.action === 'admin') return json_(adminStats(req.pin));
    return json_({ ok: false, error: '알 수 없는 요청이에요.' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

/* ---------- 웹 앱 화면 (Apps Script 주소로 열 때) ---------- */
function doGet(e) {
  if (e && e.parameter && e.parameter.api === 'config') return json_(getConfig());
  const cfg = getSettings_();
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle(cfg.appName)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------- 사진 저장 ---------- */
function savePhoto(base64, layout) {
  const cfg = getSettings_();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const log = ss.getSheetByName(SHEET_LOG);
    const tz = ss.getSpreadsheetTimeZone();
    const no = Math.max(1, log.getLastRow());
    const now = new Date();
    const name = Utilities.formatDate(now, tz, 'yyyyMMdd_HHmmss') + '_' + ('000' + no).slice(-3) + '.jpg';

    const blob = Utilities.newBlob(Utilities.base64Decode(base64), 'image/jpeg', name);
    const file = getFolder_().createFile(blob);

    let shared = false;
    if (cfg.qrOn) {
      try {
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        shared = true;
      } catch (e) {
        shared = false; // 학교 계정에서 외부 공유가 막혀 있으면 여기로 옴
      }
    }

    const url = 'https://drive.google.com/file/d/' + file.getId() + '/view';
    log.appendRow([no, now, String(layout || ''), name, url]);
    return { ok: true, no: no, url: url, shared: shared, qrOn: cfg.qrOn };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 관리자 화면 ---------- */
function adminStats(pin) {
  const cfg = getSettings_();
  if (String(pin).trim() !== cfg.pin) return { ok: false };
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const log = ss.getSheetByName(SHEET_LOG);
  const tz = ss.getSpreadsheetTimeZone();
  const n = Math.max(0, log.getLastRow() - 1);
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  let todayCount = 0;
  if (n > 0) {
    log.getRange(2, 2, n, 1).getValues().forEach(r => {
      if (r[0] instanceof Date && Utilities.formatDate(r[0], tz, 'yyyy-MM-dd') === today) todayCount++;
    });
  }
  return { ok: true, total: n, today: todayCount };
}