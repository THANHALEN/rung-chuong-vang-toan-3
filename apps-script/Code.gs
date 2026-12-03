// Rung chuông vàng – Toán lớp 3. Backend: Apps Script Web App gắn với Google Sheet.
var SH = {
  Questions: ['ID', 'Level', 'Question', 'A', 'B', 'C', 'D', 'Correct', 'Explain'],
  Rooms: ['PIN', 'Level', 'Status', 'QIndex', 'QuestionIds', 'StartTime', 'Created', 'Updated'],
  Players: ['PIN', 'Name', 'Score', 'LastQ', 'LastChoice', 'LastPoints', 'LastCorrect', 'Joined'],
  Answers: ['PIN', 'Name', 'QIndex', 'QID', 'Choice', 'Correct', 'Points', 'ElapsedMs', 'Time'],
  Leaderboard: ['PIN', 'Rank', 'Name', 'Score', 'Updated']
};
var BASE = { 'Dễ': 500, 'Trung bình': 1000, 'Khó': 1500 };
var SECS = { 'Dễ': 20, 'Trung bình': 30, 'Khó': 45 };
var MIX = { 'Dễ': 4, 'Trung bình': 3, 'Khó': 3 };

function ss_() { return SpreadsheetApp.getActive(); }

function ensureSheets_() {
  var ss = ss_();
  Object.keys(SH).forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, SH[name].length).setValues([SH[name]]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });
  var q = ss.getSheetByName('Questions');
  if (q.getLastRow() < 2) q.getRange(2, 1, QUESTION_SEED.length, QUESTION_HEADER.length).setValues(QUESTION_SEED);
  var def = ss.getSheetByName('Sheet1') || ss.getSheetByName('Trang tính1');
  if (def && ss.getSheets().length > 1 && def.getLastRow() === 0) ss.deleteSheet(def);
}

function rows_(name) {
  var sh = ss_().getSheetByName(name);
  var n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, SH[name].length).getValues();
}
function pinStr_(v) { return ('0000' + String(v)).slice(-4); }

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function questions_() {
  var cache = CacheService.getScriptCache(), c = cache.get('questions');
  if (c) return JSON.parse(c);
  var out = {};
  rows_('Questions').forEach(function (r) {
    if (r[0] === '' || r[2] === '') return;
    out[r[0]] = { id: r[0], level: String(r[1]), text: String(r[2]), opts: [String(r[3]), String(r[4]), String(r[5]), String(r[6])], correct: String(r[7]).trim().toUpperCase(), explain: String(r[8]) };
  });
  cache.put('questions', JSON.stringify(out), 300);
  return out;
}

function roomRow_(pin) {
  var rs = rows_('Rooms');
  for (var i = 0; i < rs.length; i++) {
    if (pinStr_(rs[i][0]) === pin) {
      var r = rs[i];
      return { row: i + 2, pin: pin, level: r[1], status: r[2], qIndex: Number(r[3]), ids: JSON.parse(r[4]), start: Number(r[5]) };
    }
  }
  return null;
}

// Bundle of raw data, cached briefly and invalidated on every write.
function bundle_(pin) {
  var cache = CacheService.getScriptCache(), key = 'b_' + pin, c = cache.get(key);
  if (c) return JSON.parse(c);
  var room = roomRow_(pin);
  if (!room) return null;
  var players = rows_('Players').filter(function (r) { return pinStr_(r[0]) === pin; }).map(function (r) {
    return { name: String(r[1]), score: Number(r[2]), lastQ: r[3] === '' ? -1 : Number(r[3]), lastChoice: String(r[4]), lastPoints: Number(r[5]) || 0, lastCorrect: r[6] === true || r[6] === 'TRUE' };
  });
  var b = { room: room, players: players };
  try { cache.put(key, JSON.stringify(b), 20); } catch (e) { console.warn('cache put failed: ' + e); }
  return b;
}
function invalidate_(pin) { CacheService.getScriptCache().remove('b_' + pin); }

function phase_(room, now) {
  if (room.status === 'lobby' || room.status === 'ended') return room.status;
  var q = questions_()[room.ids[room.qIndex]];
  var end = room.start + SECS[q.level] * 1000;
  if (room.status === 'reveal') return 'reveal';
  return now >= end ? 'reveal' : 'question';
}

function ranked_(players) {
  var arr = players.slice().sort(function (a, b) { return b.score - a.score || a.name.localeCompare(b.name); });
  var rank = 0, prev = null;
  arr.forEach(function (p, i) { if (p.score !== prev) { rank = i + 1; prev = p.score; } p.rank = rank; });
  return arr;
}

function state_(pin, name) {
  var now = Date.now(), b = bundle_(pin);
  if (!b) return { ok: false, error: 'Không tìm thấy phòng' };
  var room = b.room, Q = questions_(), ph = phase_(room, now);
  var ranking = ranked_(b.players);
  var out = {
    ok: true, now: now, pin: pin, level: room.level, status: ph, qIndex: room.qIndex, total: room.ids.length,
    players: ranking.map(function (p) { return { name: p.name, score: p.score, rank: p.rank }; })
  };
  if (room.qIndex >= 0 && ph !== 'lobby' && ph !== 'ended') {
    var q = Q[room.ids[room.qIndex]];
    out.question = { level: q.level, text: q.text, opts: q.opts, secs: SECS[q.level], start: room.start, base: BASE[q.level] };
    out.answeredCount = b.players.filter(function (p) { return p.lastQ === room.qIndex; }).length;
    if (ph === 'reveal') {
      out.question.correct = q.correct; out.question.explain = q.explain;
      var cnt = { A: 0, B: 0, C: 0, D: 0 };
      b.players.forEach(function (p) { if (p.lastQ === room.qIndex && cnt[p.lastChoice] !== undefined) cnt[p.lastChoice]++; });
      out.counts = cnt;
    }
  }
  if (ph === 'ended') out.top = ranking.slice(0, 10).map(function (p) { return { name: p.name, score: p.score, rank: p.rank }; });
  if (name) {
    var me = ranking.filter(function (p) { return p.name.toLowerCase() === String(name).toLowerCase(); })[0];
    if (me) {
      var ans = me.lastQ === room.qIndex && room.qIndex >= 0;
      out.me = { name: me.name, score: me.score, rank: me.rank, answered: ans, choice: ans ? me.lastChoice : '', correct: ans ? me.lastCorrect : false, points: ans ? me.lastPoints : 0 };
    }
  }
  return out;
}

function doGet(e) {
  try {
    ensureSheets_();
    var p = e.parameter || {};
    if (p.ping) return json_({ ok: true, now: Date.now() });
    return json_(state_(pinStr_(p.pin || ''), p.name || ''));
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
  } catch (err) { return json_({ ok: false, error: 'Máy chủ đang bận, thử lại' }); }
  try {
    ensureSheets_();
    var d = JSON.parse(e.postData.contents);
    var fn = { setup: setup_, rooms: rooms_, create: create_, start: start_, next: next_, end: end_, reset: reset_, dump: dump_, join: join_, answer: answer_ }[d.action];
    if (!fn) return json_({ ok: false, error: 'Lệnh không hợp lệ' });
    return json_(fn(d));
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// ---- admin
function props_() { return PropertiesService.getScriptProperties(); }
function isAdmin_(d) { var c = props_().getProperty('ADMIN_CODE'); return !!c && String(d.admin) === c; }
function deny_() { return { ok: false, error: 'Mã quản trị không đúng' }; }

// First call generates the code (only if none exists yet) and returns it once.
function setup_() {
  if (props_().getProperty('ADMIN_CODE')) return { ok: false, error: 'Đã thiết lập' };
  var code = String(100000 + Math.floor(Math.random() * 900000));
  props_().setProperty('ADMIN_CODE', code);
  return { ok: true, admin: code, sheetUrl: ss_().getUrl() };
}

function rooms_(d) {
  if (!isAdmin_(d)) return deny_();
  var rs = rows_('Rooms').map(function (r) { return { pin: pinStr_(r[0]), level: r[1], status: r[2], created: Number(r[6]) }; });
  rs.sort(function (a, b) { return b.created - a.created; });
  return { ok: true, rooms: rs.slice(0, 5), sheetUrl: ss_().getUrl() };
}

function pickIds_(level) {
  var all = Object.keys(questions_()).map(function (k) { return questions_()[k]; });
  function of(l, n) { return all.filter(function (q) { return q.level === l; }).slice(0, n).map(function (q) { return q.id; }); }
  if (level === 'Tổng hợp') return of('Dễ', MIX['Dễ']).concat(of('Trung bình', MIX['Trung bình']), of('Khó', MIX['Khó']));
  if (!BASE[level]) throw new Error('Cấp độ không hợp lệ');
  return of(level, 10);
}

function create_(d) {
  if (!isAdmin_(d)) return deny_();
  var ids = pickIds_(d.level);
  if (!ids.length) throw new Error('Chưa có câu hỏi');
  var used = {}; rows_('Rooms').forEach(function (r) { used[pinStr_(r[0])] = 1; });
  var pin; do { pin = pinStr_(1000 + Math.floor(Math.random() * 9000)); } while (used[pin]);
  var now = Date.now();
  var sh = ss_().getSheetByName('Rooms');
  sh.getRange(sh.getLastRow() + 1, 1, 1, 1).setNumberFormat('@');
  sh.appendRow([pin, d.level, 'lobby', -1, JSON.stringify(ids), 0, now, now]);
  return { ok: true, pin: pin, state: state_(pin) };
}

function saveRoom_(room) {
  var sh = ss_().getSheetByName('Rooms');
  sh.getRange(room.row, 3, 1, 4).setValues([[room.status, room.qIndex, JSON.stringify(room.ids), room.start]]);
  sh.getRange(room.row, 8).setValue(Date.now());
  invalidate_(room.pin);
}

function writeLeaderboard_(pin) {
  var sh = ss_().getSheetByName('Leaderboard');
  var n = sh.getLastRow();
  if (n >= 2) {
    var vals = sh.getRange(2, 1, n - 1, 1).getValues();
    for (var i = vals.length - 1; i >= 0; i--) if (pinStr_(vals[i][0]) === pin) sh.deleteRow(i + 2);
  }
  invalidate_(pin);
  var b = bundle_(pin); if (!b) return;
  var now = Date.now();
  var rows = ranked_(b.players).map(function (p) { return [pin, p.rank, p.name, p.score, now]; });
  if (rows.length) {
    var start = sh.getLastRow() + 1;
    sh.getRange(start, 1, rows.length, 1).setNumberFormat('@');
    sh.getRange(start, 1, rows.length, 5).setValues(rows);
  }
}

function start_(d) {
  if (!isAdmin_(d)) return deny_();
  var room = roomRow_(pinStr_(d.pin)); if (!room) return { ok: false, error: 'Không tìm thấy phòng' };
  if (room.status !== 'lobby') return { ok: false, error: 'Phòng đã bắt đầu' };
  room.status = 'question'; room.qIndex = 0; room.start = Date.now();
  saveRoom_(room);
  return { ok: true, state: state_(room.pin) };
}

function next_(d) {
  if (!isAdmin_(d)) return deny_();
  var pin = pinStr_(d.pin), room = roomRow_(pin); if (!room) return { ok: false, error: 'Không tìm thấy phòng' };
  var now = Date.now(), ph = phase_(room, now);
  if (ph === 'question') {            // close the question early -> show answers
    room.status = 'reveal'; saveRoom_(room); writeLeaderboard_(pin);
  } else if (ph === 'reveal') {
    if (room.qIndex + 1 >= room.ids.length) { room.status = 'ended'; saveRoom_(room); writeLeaderboard_(pin); }
    else { room.qIndex++; room.status = 'question'; room.start = now; saveRoom_(room); writeLeaderboard_(pin); }
  } else return { ok: false, error: 'Không thể chuyển câu lúc này' };
  return { ok: true, state: state_(pin) };
}

function end_(d) {
  if (!isAdmin_(d)) return deny_();
  var pin = pinStr_(d.pin), room = roomRow_(pin); if (!room) return { ok: false, error: 'Không tìm thấy phòng' };
  room.status = 'ended'; saveRoom_(room); writeLeaderboard_(pin);
  return { ok: true, state: state_(pin) };
}

function deleteByPin_(name, pin) {
  var sh = ss_().getSheetByName(name), n = sh.getLastRow();
  if (n < 2) return;
  var vals = sh.getRange(2, 1, n - 1, 1).getValues();
  for (var i = vals.length - 1; i >= 0; i--) if (pin === 'ALL' || pinStr_(vals[i][0]) === pin) sh.deleteRow(i + 2);
}

// Clears play data for one room (pin) or everything (pin = "ALL").
function reset_(d) {
  if (!isAdmin_(d)) return deny_();
  var pin = d.pin === 'ALL' ? 'ALL' : pinStr_(d.pin);
  ['Rooms', 'Players', 'Answers', 'Leaderboard'].forEach(function (n) { deleteByPin_(n, pin); });
  CacheService.getScriptCache().removeAll(['b_' + pin]);
  return { ok: true };
}

// Read-only: returns first rows of a tab (admin only), used for self-checks.
function dump_(d) {
  if (!isAdmin_(d)) return deny_();
  if (!SH[d.sheet]) return { ok: false, error: 'Tab không hợp lệ' };
  return { ok: true, rows: rows_(d.sheet).slice(0, 50) };
}

// ---- students
function join_(d) {
  var pin = pinStr_(d.pin), name = String(d.name || '').trim().replace(/\s+/g, ' ').slice(0, 20);
  if (!name) return { ok: false, error: 'Hãy nhập tên gọi' };
  var room = roomRow_(pin); if (!room) return { ok: false, error: 'Mã PIN không đúng' };
  var sh = ss_().getSheetByName('Players'), rs = rows_('Players');
  var found = false;
  for (var i = 0; i < rs.length; i++) {
    if (pinStr_(rs[i][0]) === pin && String(rs[i][1]).toLowerCase() === name.toLowerCase()) { name = String(rs[i][1]); found = true; break; }
  }
  if (!found) {
    if (room.status === 'ended') return { ok: false, error: 'Phòng đã kết thúc' };
    var r = sh.getLastRow() + 1;
    sh.getRange(r, 1, 1, 2).setNumberFormat('@');
    sh.getRange(r, 1, 1, 8).setValues([[pin, name, 0, '', '', 0, false, Date.now()]]);
    invalidate_(pin);
  }
  return { ok: true, name: name, rejoined: found, state: state_(pin, name) };
}

function answer_(d) {
  var pin = pinStr_(d.pin), name = String(d.name || ''), choice = String(d.choice || '').toUpperCase();
  if ('ABCD'.indexOf(choice) < 0 || choice.length !== 1) return { ok: false, error: 'Đáp án không hợp lệ' };
  var now = Date.now(), room = roomRow_(pin);
  if (!room) return { ok: false, error: 'Không tìm thấy phòng' };
  if (phase_(room, now) !== 'question') return { ok: false, error: 'Đã hết giờ' };
  var sh = ss_().getSheetByName('Players'), rs = rows_('Players'), idx = -1;
  for (var i = 0; i < rs.length; i++) if (pinStr_(rs[i][0]) === pin && String(rs[i][1]).toLowerCase() === name.toLowerCase()) { idx = i; break; }
  if (idx < 0) return { ok: false, error: 'Bạn chưa vào phòng' };
  if (rs[idx][3] !== '' && Number(rs[idx][3]) === room.qIndex) return { ok: false, error: 'Bạn đã trả lời câu này rồi' };
  var q = questions_()[room.ids[room.qIndex]], total = SECS[q.level] * 1000;
  var elapsed = Math.max(0, now - room.start), ok = choice === q.correct, pts = 0;
  if (ok) pts = Math.round(BASE[q.level] * (1 + 0.5 * Math.max(0, 1 - elapsed / total)));
  var score = Number(rs[idx][2]) + pts;
  sh.getRange(idx + 2, 3, 1, 5).setValues([[score, room.qIndex, choice, pts, ok]]);
  ss_().getSheetByName('Answers').appendRow([pin, rs[idx][1], room.qIndex, q.id, choice, ok, pts, elapsed, now]);
  invalidate_(pin);
  return { ok: true, correct: ok, points: pts, score: score, state: state_(pin, name) };
}
