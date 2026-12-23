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
  ['테마 폴더 주소', '', '"프레임 더보기"에 나올 테마 그림(PNG·JPG)을 넣는 구글 드라이브 폴더 주소 (비워 두면 내 드라이브에 "스마일네컷 테마" 폴더를 자동으로 만듦)'],
  ['카운트다운(초)', 5, '한 컷 찍기 전에 기다리는 시간 (2~10)'],
  ['다시 찍기 횟수', 1, '한 팀이 다시 찍을 수 있는 횟수 (0이면 다시 찍기 없음)'],
  ['여분 컷 수', 2, '"N장 찍고 고르기"에서 더 찍는 장수 (예: 네컷+2 → 6장 찍고 4장 고르기)'],
  ['포즈 미션 사용', '예', '예 / 아니오'],
  ['날짜 넣기', '예', '사진 아래쪽에 날짜를 넣을지 처음 상태 (예 / 아니오) — 촬영 전 화면에서 손님이 바꿀 수 있음'],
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
  } else {
    // 나중에 생긴 설정 항목이 시트에 없으면 맨 아래에 채워 넣기
    const keys = s.getRange(1, 1, Math.max(1, s.getLastRow()), 1).getValues().map(r => String(r[0]).trim());
    DEFAULT_SETTINGS.filter(r => keys.indexOf(r[0]) < 0).forEach(r => {
      s.appendRow([r[0], String(r[1]), r[2]]);
      const row = s.getLastRow();
      s.getRange(row, 2).setNumberFormat('@').setBackground('#fffbe6');
      s.getRange(row, 3).setFontColor('#888888');
    });
  }

  let l = ss.getSheetByName(SHEET_LOG);
  if (!l) {
    l = ss.insertSheet(SHEET_LOG);
    l.getRange(1, 1, 1, 5).setValues([['번호', '저장 시각', '프레임', '파일 이름', '사진 링크']])
      .setFontWeight('bold').setBackground('#ffe2c6');
    l.setColumnWidth(2, 160); l.setColumnWidth(4, 220); l.setColumnWidth(5, 380);
    l.setFrozenRows(1);
  }
  if (l.getRange(1, 6).getValue() === '') {
    l.getRange(1, 6).setValue('영상 링크').setFontWeight('bold').setBackground('#ffe2c6');
    l.setColumnWidth(6, 380);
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
    themeFolderUrl: String(m['테마 폴더 주소'] || '').trim(),
    countdown: num(m['카운트다운(초)'], 2, 10, 5),
    retakes: num(m['다시 찍기 횟수'], 0, 5, 1),
    extra: num(m['여분 컷 수'] === undefined ? 2 : m['여분 컷 수'], 0, 4, 2),
    poseOn: yes(m['포즈 미션 사용']),
    dateOn: m['날짜 넣기'] === undefined ? true : yes(m['날짜 넣기']),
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
  delete c.themeFolderUrl;
  try { c.appUrl = ScriptApp.getService().getUrl() || ''; } catch (e) { c.appUrl = ''; } // 대기 화면 접속 QR용
  return c;
}

/* ---------- 저장 폴더 · 테마 폴더 ---------- */
function getFolder_() {
  const cfg = getSettings_();
  return folderOf_(cfg.folderUrl, '저장 폴더 주소', 'FOLDER_ID_', cfg.folderName);
}

// 저장 폴더 안의 "사진" / "영상" 폴더 (없으면 처음 저장할 때 자동으로 만듦)
function subFolder_(name) {
  const parent = getFolder_();
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function getThemeFolder_() {
  const cfg = getSettings_();
  return folderOf_(cfg.themeFolderUrl, '테마 폴더 주소', 'THEME_FOLDER_ID_', '스마일네컷 테마');
}

function folderOf_(url, label, propPrefix, autoName) {
  // ① 설정 탭에 폴더 주소를 넣었으면 그 폴더 사용
  if (url) {
    const m = url.match(/folders\/([\w-]{10,})/) || url.match(/[?&]id=([\w-]{10,})/) || url.match(/^([\w-]{10,})$/);
    if (!m) throw new Error('설정 탭의 "' + label + '"가 올바른 구글 드라이브 폴더 주소가 아니에요.');
    try {
      const f = DriveApp.getFolderById(m[1]);
      f.getName();
      return f;
    } catch (e) {
      throw new Error('"' + label + '"의 폴더를 열 수 없어요. 주소가 맞는지, 이 시트 주인 계정에 권한이 있는지 확인해 주세요.');
    }
  }

  // ② 비어 있으면 내 드라이브에 폴더를 자동으로 만들어 계속 사용
  const key = propPrefix + SpreadsheetApp.getActiveSpreadsheet().getId();   // 시트를 복사하면 새 폴더가 따로 생김
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty(key);
  if (id) {
    try {
      const f = DriveApp.getFolderById(id);
      if (!f.isTrashed()) return f;
    } catch (e) { /* 폴더가 없거나 권한 없음 → 새로 만듦 */ }
  }
  const folder = DriveApp.createFolder(autoName);
  props.setProperty(key, folder.getId());
  return folder;
}

/* ---------- 프레임 더보기 (드라이브 테마) ---------- */
const THEME_TYPES = /^image\/(png|jpeg|webp|gif)$/;

// 파일 이름 "테마이름_모양.jpg" (예: 크리스마스_기본네컷.jpg) → 모양이 같은 것만 골라서 돌려줌
const normLayout_ = s => String(s || '').replace(/\s/g, '').replace(/×/g, 'x').toLowerCase();

function listThemes(layout) {
  const want = normLayout_(layout);
  const it = getThemeFolder_().getFiles();
  const out = [];
  while (it.hasNext() && out.length < 100) {
    const f = it.next();
    if (!THEME_TYPES.test(f.getMimeType())) continue;
    const base = f.getName().replace(/\.[^.]+$/, ''), k = base.lastIndexOf('_');
    const name = k > 0 ? base.slice(0, k) : base, lay = k > 0 ? normLayout_(base.slice(k + 1)) : '';
    if (want && lay && lay !== want) continue; // 다른 모양용 그림은 건너뜀 (모양 표시가 없는 그림은 모든 모양에 보여 줌)
    let thumb = '';
    try {
      const t = f.getThumbnail();
      if (t) thumb = 'data:' + (t.getContentType() || 'image/png') + ';base64,' + Utilities.base64Encode(t.getBytes());
    } catch (e) { /* 미리보기 그림이 없으면 이름만 보여 줌 */ }
    out.push({ id: f.getId(), name: name, layout: lay, thumb: thumb });
  }
  out.sort((a, b) => a.name.localeCompare(b.name, 'ko'));
  return { ok: true, themes: out };
}

function getTheme(id) {
  const folderId = getThemeFolder_().getId();
  let f;
  try { f = DriveApp.getFileById(String(id)); } catch (e) { throw new Error('테마 그림을 찾을 수 없어요.'); }
  // 누구나 부를 수 있는 API라서, 테마 폴더 안의 그림만 돌려줌
  let inside = false;
  const ps = f.getParents();
  while (ps.hasNext()) if (ps.next().getId() === folderId) { inside = true; break; }
  if (!inside || !THEME_TYPES.test(f.getMimeType())) throw new Error('테마 폴더에 있는 그림이 아니에요.');
  if (f.getSize() > 8 * 1024 * 1024) throw new Error('테마 그림이 너무 커요. 8MB 이하로 올려 주세요.');
  return { ok: true, data: 'data:' + f.getMimeType() + ';base64,' + Utilities.base64Encode(f.getBlob().getBytes()) };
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
    if (req.action === 'themes') return json_(listThemes(req.layout));
    if (req.action === 'theme') return json_(getTheme(req.id));
    if (req.action === 'video') return json_(saveVideo(req.b64, req.name, req.row));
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
    const file = subFolder_('사진').createFile(blob);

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
    return { ok: true, no: no, url: url, shared: shared, qrOn: cfg.qrOn, name: name.replace(/\.jpg$/, ''), row: log.getLastRow() };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 촬영 과정 영상 (3배속 MP4, 드라이브에만 보관 · 공유 안 함) ---------- */
function saveVideo(base64, name, row) {
  name = String(name || '');
  row = Number(row);
  // 방금 저장한 사진 이름(예: 20261221_204512_007)과 같은 이름으로만 저장
  if (!/^\d{8}_\d{6}_\d{3,}$/.test(name)) throw new Error('영상 이름이 올바르지 않아요.');
  if (String(base64 || '').length > 40 * 1024 * 1024) throw new Error('영상이 너무 커요.');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const log = ss.getSheetByName(SHEET_LOG);
  if (!(row >= 2 && row <= log.getLastRow()) || String(log.getRange(row, 4).getValue()) !== name + '.jpg') {
    throw new Error('기록 시트에서 사진을 찾을 수 없어요.');
  }
  const blob = Utilities.newBlob(Utilities.base64Decode(base64), 'video/mp4', name + '.mp4');
  // 부스 여러 대가 동시에 처음 저장할 때 "영상" 폴더가 두 개 생기지 않게 잠금
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let folder;
  try { folder = subFolder_('영상'); } finally { lock.releaseLock(); }
  const file = folder.createFile(blob);
  const url = 'https://drive.google.com/file/d/' + file.getId() + '/view';
  log.getRange(row, 6).setValue(url);
  return { ok: true, url: url };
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