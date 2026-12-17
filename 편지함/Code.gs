/**
 * 편지 가랜드 — Google Apps Script 서버 코드
 * 구글 스프레드시트 > 확장 프로그램 > Apps Script 에 붙여 넣어 사용합니다.
 * '방' 시트에 선생님이 만든 방이, '편지함' 시트에 학생들의 편지가 쌓입니다.
 */

// ===== 여기만 바꾸세요 =====
const CONFIG = {
  password: '1234',   // 방 관리·편지 읽기 비밀번호 — 꼭 바꾸세요
  minLength: 10,      // 편지 최소 글자 수
  maxLength: 1500     // 편지 최대 글자 수
};
// ===========================

const SH_ROOMS = '방';
const SH_LETTERS = '편지함';
const SHAPES = ['envelope', 'heart', 'star', 'ball', 'card'];
const COLORS = ['#ff6b5a', '#ff9fb2', '#ffd166', '#9ee493', '#7cc6fe', '#b8a1ff', '#ffffff', '#f6a04d'];
const PATTERNS = ['none', 'dots', 'stripe', 'check'];
const STICKERS = ['none', 'heart', 'star', 'snow', 'flower', 'smile'];
const THEMES = ['plum', 'pine', 'brick'];

function doGet(e) {
  const p = (e && e.parameter) || {};
  const t = HtmlService.createTemplateFromFile('index');
  t.room = String(p.room || '').replace(/[^A-Za-z0-9]/g, '').slice(0, 12);
  t.view = t.room ? 'room' : (p.view === 'admin' ? 'admin' : 'home');
  t.base = ScriptApp.getService().getUrl();
  return t.evaluate()
    .setTitle('편지 가랜드')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function sheet_(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.appendRow(head);
    s.setFrozenRows(1);
  }
  return s;
}
function rooms_() { return sheet_(SH_ROOMS, ['ID', '만든 시각', '방 이름', '받는 분', '안내 문구', '내용 공개', '배경', '삭제']); }
function letters_() { return sheet_(SH_LETTERS, ['보낸 시각', '방 ID', '보내는 사람', '모양', '색', '무늬', '스티커', '내용', 'ID']); }

// 시트에서 수식으로 해석되지 않도록
function txt_(s) { s = String(s == null ? '' : s); return /^[=+\-@]/.test(s) ? "'" + s : s; }
function pick_(v, list) { return list.indexOf(v) >= 0 ? v : list[0]; }
function pwOk_(pw) { return String(pw || '') === String(CONFIG.password); }
function needPw_(pw) { if (!pwOk_(pw)) throw new Error('비밀번호가 맞지 않아요.'); }
function ms_(d) { return d instanceof Date ? d.getTime() : 0; }

function roomList_() {
  const v = rooms_().getDataRange().getValues();
  const out = [];
  for (let i = 1; i < v.length; i++) {
    const r = v[i];
    if (!r[0] || r[7] === 'Y') continue;
    out.push({ id: String(r[0]), time: ms_(r[1]), title: String(r[2]), to: String(r[3]), note: String(r[4]),
      open: r[5] === 'Y', theme: pick_(r[6], THEMES), row: i + 1 });
  }
  return out;
}
function findRoom_(id) { return roomList_().filter(function (r) { return r.id === String(id); })[0] || null; }

function letterList_() {
  const v = letters_().getDataRange().getValues();
  const out = [];
  for (let i = 1; i < v.length; i++) {
    const r = v[i];
    if (!r[1] || !r[7]) continue;
    out.push({ time: ms_(r[0]), room: String(r[1]), author: String(r[2]), shape: pick_(r[3], SHAPES),
      color: pick_(r[4], COLORS), pattern: pick_(r[5], PATTERNS), sticker: pick_(r[6], STICKERS),
      body: String(r[7]), id: String(r[8] || ('row' + i)) });
  }
  return out;
}

/** 방 화면: 편지 모양은 누구나, 내용은 공개 방이거나 비밀번호가 맞을 때만 */
function getRoom(id, pw) {
  const room = findRoom_(id);
  if (!room) throw new Error('방을 찾을 수 없어요. 링크를 다시 확인해 주세요.');
  const teacher = pwOk_(pw);
  const canRead = room.open || teacher;
  const letters = letterList_().filter(function (l) { return l.room === room.id; }).map(function (l) {
    delete l.room;
    if (!canRead) delete l.body;
    return l;
  });
  delete room.row;
  return { room: room, letters: letters, canRead: canRead, teacher: teacher };
}

function addLetter(id, d) {
  d = d || {};
  const room = findRoom_(id);
  if (!room) throw new Error('방을 찾을 수 없어요.');
  const author = String(d.author || '').trim().slice(0, 20);
  if (!author) throw new Error('보내는 사람 이름을 써 주세요.');
  const body = String(d.body || '').trim();
  if (body.length < CONFIG.minLength) throw new Error('편지를 ' + CONFIG.minLength + '자 이상 써 주세요.');
  if (body.length > CONFIG.maxLength) throw new Error('편지는 ' + CONFIG.maxLength + '자까지 쓸 수 있어요.');
  const lid = Utilities.getUuid();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    letters_().appendRow([new Date(), room.id, txt_(author), pick_(d.shape, SHAPES), pick_(d.color, COLORS),
      pick_(d.pattern, PATTERNS), pick_(d.sticker, STICKERS), txt_(body), lid]);
  } finally {
    lock.releaseLock();
  }
  return lid;
}

/** 선생님: 방 목록 */
function adminRooms(pw) {
  needPw_(pw);
  const count = {};
  letterList_().forEach(function (l) { count[l.room] = (count[l.room] || 0) + 1; });
  return roomList_().map(function (r) { delete r.row; r.count = count[r.id] || 0; return r; }).reverse();
}

function createRoom(pw, d) {
  needPw_(pw);
  d = d || {};
  const title = String(d.title || '').trim().slice(0, 40);
  const to = String(d.to || '').trim().slice(0, 30);
  if (!title) throw new Error('방 이름을 써 주세요.');
  if (!to) throw new Error('받는 분을 써 주세요.');
  const id = Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    rooms_().appendRow([id, new Date(), txt_(title), txt_(to), txt_(String(d.note || '').trim().slice(0, 120)),
      d.open ? 'Y' : 'N', pick_(d.theme, THEMES), '']);
  } finally {
    lock.releaseLock();
  }
  return id;
}

function deleteRoom(pw, id) {
  needPw_(pw);
  const room = findRoom_(id);
  if (room) rooms_().getRange(room.row, 8).setValue('Y');   // 편지는 시트에 그대로 남아요
  return true;
}
