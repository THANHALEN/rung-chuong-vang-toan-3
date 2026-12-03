// Rung chuông vàng – Toán lớp 3. Backend: Apps Script Web App gắn với Google Sheet.
var SH = {
  Questions: ['ID', 'Level', 'Question', 'A', 'B', 'C', 'D', 'Correct', 'Explain'],
  Rooms: ['PIN', 'Level', 'Status', 'QIndex', 'QuestionIds', 'StartTime', 'Created', 'Updated', 'LbQ'],
  Players: ['PIN', 'Name', 'Score', 'LastQ', 'LastChoice', 'LastPoints', 'LastCorrect', 'Joined'],
  Answers: ['PIN', 'Name', 'QIndex', 'QID', 'Choice', 'Correct', 'Points', 'ElapsedMs', 'Time'],
  Leaderboard: ['PIN', 'Rank', 'Name', 'Score', 'Updated'],
  Practice: ['Name', 'Level', 'QuestionIds', 'QIndex', 'QStart', 'Score', 'Status', 'Choice', 'Points', 'Correct', 'Updated']
};
var REVEAL = 12;            // seconds the answer/explanation/leaderboard stays up between questions
var DEFAULT_ADMIN = '000000';
var BASE = { 'Dễ': 500, 'Trung bình': 1000, 'Khó': 1500 };
var SECS = { 'Dễ': 20, 'Trung bình': 30, 'Khó': 45 };
var MIX = { 'Dễ': 4, 'Trung bình': 3, 'Khó': 3 };

function ss_() { return SpreadsheetApp.getActive(); }

function ensureSheets_() {
  var cache = CacheService.getScriptCache();
  if (cache.get('init2')) return;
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
  ss.getSheetByName('Rooms').getRange(1, 1, 1, SH.Rooms.length).setValues([SH.Rooms]);
  cache.put('init2', '1', 21600);
}

function rows_(name) {
  var sh = ss_().getSheetByName(name);
  var n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, SH[name].length).getValues();
}
function pinStr_(v) { v = String(v); return /^\d*$/.test(v) ? ('0000' + v).slice(-4) : v; }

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
      return { row: i + 2, pin: pin, level: r[1], status: r[2], qIndex: Number(r[3]), ids: JSON.parse(r[4]), start: Number(r[5]), lbq: Number(r[8]) || 0 };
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

// Live room runs on a fixed timeline from room.start: [question secs][REVEAL secs] per question.
function timeline_(room, now) {
  if (room.status === 'lobby') return { phase: 'lobby', qIndex: -1 };
  if (room.status === 'ended') return { phase: 'ended', qIndex: room.ids.length };
  var Q = questions_(), t = room.start;
  for (var i = 0; i < room.ids.length; i++) {
    var qEnd = t + SECS[Q[room.ids[i]].level] * 1000, rEnd = qEnd + REVEAL * 1000;
    if (now < qEnd) return { phase: 'question', qIndex: i, qStart: t, phaseEnd: qEnd };
    if (now < rEnd) return { phase: 'reveal', qIndex: i, qStart: t, phaseEnd: rEnd };
    t = rEnd;
  }
  return { phase: 'ended', qIndex: room.ids.length };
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
  var room = b.room, Q = questions_(), tl = timeline_(room, now), ph = tl.phase, qi = tl.qIndex;
  var ranking = ranked_(b.players);
  var out = {
    ok: true, now: now, pin: pin, level: room.level, status: ph, qIndex: qi, total: room.ids.length, phaseEnd: tl.phaseEnd || 0, revealSecs: REVEAL,
    players: ranking.map(function (p) { return { name: p.name, score: p.score, rank: p.rank }; })
  };
  if (ph === 'question' || ph === 'reveal') {
    var q = Q[room.ids[qi]];
    out.question = { level: q.level, text: q.text, opts: q.opts, secs: SECS[q.level], start: tl.qStart, base: BASE[q.level] };
    out.answeredCount = b.players.filter(function (p) { return p.lastQ === qi; }).length;
    if (ph === 'reveal') {
      out.question.correct = q.correct; out.question.explain = q.explain;
      var cnt = { A: 0, B: 0, C: 0, D: 0 };
      b.players.forEach(function (p) { if (p.lastQ === qi && cnt[p.lastChoice] !== undefined) cnt[p.lastChoice]++; });
      out.counts = cnt;
    }
  }
  if (ph === 'ended') out.top = ranking.slice(0, 10).map(function (p) { return { name: p.name, score: p.score, rank: p.rank }; });
  if (name) {
    var me = ranking.filter(function (p) { return p.name.toLowerCase() === String(name).toLowerCase(); })[0];
    if (me) {
      var ans = me.lastQ === qi && qi >= 0;
      out.me = { name: me.name, score: me.score, rank: me.rank, answered: ans, choice: ans ? me.lastChoice : '', correct: ans ? me.lastCorrect : false, points: ans ? me.lastPoints : 0 };
    }
  }
  return out;
}

// Reads never wait: Leaderboard tab is brought up to date lazily when a reveal/ended phase is first seen.
function maybeFinalize_(pin) {
  var b = bundle_(pin); if (!b || b.room.status === 'lobby') return;
  var tl = timeline_(b.room, Date.now());
  var need = tl.phase === 'ended' ? b.room.ids.length : tl.phase === 'reveal' ? tl.qIndex + 1 : 0;
  if (need <= b.room.lbq) return;
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(3000)) return;
  try {
    var room = roomRow_(pin);
    if (room && room.lbq < need) {
      writeLeaderboard_(pin);
      var sh = ss_().getSheetByName('Rooms');
      sh.getRange(room.row, 9).setValue(need);
      if (need >= room.ids.length) sh.getRange(room.row, 3).setValue('ended');
      invalidate_(pin);
    }
  } finally { lock.releaseLock(); }
}

function doGet(e) {
  try {
    ensureSheets_();
    var p = e.parameter || {};
    if (p.ping) return json_({ ok: true, now: Date.now() });
    if (p.hall) return json_({ ok: true, level: p.level, hall: hall_(String(p.level)) });
    if (p.solo) {
      var rec = soloFind_(p.name || '', p.level || '', false);
      return json_(rec ? soloView_(rec, Date.now()) : { ok: true, none: true });
    }
    var pin = pinStr_(p.pin || '');
    maybeFinalize_(pin);
    return json_(state_(pin, p.name || ''));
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
    var fn = {
      rooms: rooms_, create: create_, start: start_, next: next_, end: end_, reset: reset_, dump: dump_, setadmin: setadmin_,
      join: join_, answer: answer_, solo_start: soloStart_, solo_answer: soloAnswer_, solo_next: soloNext_
    }[d.action];
    if (!fn) return json_({ ok: false, error: 'Lệnh không hợp lệ' });
    return json_(fn(d));
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// ---- admin (default code 000000 unless changed with setadmin)
function props_() { return PropertiesService.getScriptProperties(); }
function adminCode_() { return props_().getProperty('ADMIN_CODE') || DEFAULT_ADMIN; }
function isAdmin_(d) { return String(d.admin) === adminCode_(); }
function deny_() { return { ok: false, error: 'Mã quản trị không đúng' }; }

function setadmin_(d) {
  if (!isAdmin_(d)) return deny_();
  if (!/^\d{6}$/.test(String(d.newCode))) return { ok: false, error: 'Mã mới phải gồm 6 chữ số' };
  props_().setProperty('ADMIN_CODE', String(d.newCode));
  return { ok: true };
}

function rooms_(d) {
  if (!isAdmin_(d)) return deny_();
  var rs = rows_('Rooms').map(function (r) { return { pin: pinStr_(r[0]), level: r[1], status: r[2], created: Number(r[6]) }; });
  rs.sort(function (a, b) { return b.created - a.created; });
  return { ok: true, rooms: rs.slice(0, 5), sheetUrl: ss_().getUrl() };
}

function shuffle_(a) {
  for (var i = a.length - 1; i > 0; i--) { var j = Math.floor(Math.random() * (i + 1)), t = a[i]; a[i] = a[j]; a[j] = t; }
  return a;
}
// Live room: fixed order (easy -> hard). Practice: random pick within each level.
function pickIds_(level, rnd) {
  var Q = questions_(), all = Object.keys(Q).map(function (k) { return Q[k]; });
  function of(l, n) {
    var pool = all.filter(function (q) { return q.level === l; }).map(function (q) { return q.id; });
    return (rnd ? shuffle_(pool) : pool).slice(0, n);
  }
  if (level === 'Tổng hợp') return of('Dễ', MIX['Dễ']).concat(of('Trung bình', MIX['Trung bình']), of('Khó', MIX['Khó']));
  if (!BASE[level]) throw new Error('Cấp độ không hợp lệ');
  return of(level, 10);
}

function create_(d) {
  if (!isAdmin_(d)) return deny_();
  var ids = pickIds_(d.level, false);
  if (!ids.length) throw new Error('Chưa có câu hỏi');
  var used = {}; rows_('Rooms').forEach(function (r) { used[pinStr_(r[0])] = 1; });
  var pin; do { pin = pinStr_(1000 + Math.floor(Math.random() * 9000)); } while (used[pin]);
  var now = Date.now();
  var sh = ss_().getSheetByName('Rooms');
  sh.getRange(sh.getLastRow() + 1, 1, 1, 1).setNumberFormat('@');
  sh.appendRow([pin, d.level, 'lobby', -1, JSON.stringify(ids), 0, now, now, 0]);
  return { ok: true, pin: pin, state: state_(pin) };
}

function saveRoom_(room) {
  var sh = ss_().getSheetByName('Rooms');
  sh.getRange(room.row, 3, 1, 4).setValues([[room.status, room.qIndex, JSON.stringify(room.ids), room.start]]);
  sh.getRange(room.row, 8).setValue(Date.now());
  invalidate_(room.pin);
}

function groupRows_(group) { return rows_('Leaderboard').filter(function (r) { return pinStr_(r[0]) === group; }); }

function writeGroup_(group, entries) {   // entries: [{name, score}] -> replaces the group's rows, ranked
  var sh = ss_().getSheetByName('Leaderboard'), n = sh.getLastRow();
  if (n >= 2) {
    var vals = sh.getRange(2, 1, n - 1, 1).getValues();
    for (var i = vals.length - 1; i >= 0; i--) if (pinStr_(vals[i][0]) === group) sh.deleteRow(i + 2);
  }
  var now = Date.now();
  var rows = ranked_(entries).map(function (p) { return [group, p.rank, p.name, p.score, now]; });
  if (rows.length) {
    var start = sh.getLastRow() + 1;
    sh.getRange(start, 1, rows.length, 1).setNumberFormat('@');
    sh.getRange(start, 1, rows.length, 5).setValues(rows);
  }
}

function writeLeaderboard_(pin) {
  invalidate_(pin);
  var b = bundle_(pin); if (!b) return;
  writeGroup_(pin, b.players.map(function (p) { return { name: p.name, score: p.score }; }));
}

function start_(d) {
  if (!isAdmin_(d)) return deny_();
  var room = roomRow_(pinStr_(d.pin)); if (!room) return { ok: false, error: 'Không tìm thấy phòng' };
  if (room.status !== 'lobby') return { ok: false, error: 'Phòng đã bắt đầu' };
  room.status = 'running'; room.qIndex = 0; room.start = Date.now();
  saveRoom_(room);
  return { ok: true, state: state_(room.pin) };
}

// Skip ahead: finish the current question (-> answers) or the current answer screen (-> next question).
function next_(d) {
  if (!isAdmin_(d)) return deny_();
  var pin = pinStr_(d.pin), room = roomRow_(pin); if (!room) return { ok: false, error: 'Không tìm thấy phòng' };
  var now = Date.now(), tl = timeline_(room, now);
  if (tl.phase !== 'question' && tl.phase !== 'reveal') return { ok: false, error: 'Không thể chuyển câu lúc này' };
  room.start -= (tl.phaseEnd - now);
  saveRoom_(room);
  maybeFinalizeLocked_(pin);
  return { ok: true, state: state_(pin) };
}

function maybeFinalizeLocked_(pin) {      // caller already holds the lock
  var room = roomRow_(pin); if (!room) return;
  var tl = timeline_(room, Date.now());
  var need = tl.phase === 'ended' ? room.ids.length : tl.phase === 'reveal' ? tl.qIndex + 1 : 0;
  if (need > room.lbq) {
    writeLeaderboard_(pin);
    var sh = ss_().getSheetByName('Rooms');
    sh.getRange(room.row, 9).setValue(need);
    if (need >= room.ids.length) sh.getRange(room.row, 3).setValue('ended');
    invalidate_(pin);
  }
}

function end_(d) {
  if (!isAdmin_(d)) return deny_();
  var pin = pinStr_(d.pin), room = roomRow_(pin); if (!room) return { ok: false, error: 'Không tìm thấy phòng' };
  room.status = 'ended'; saveRoom_(room); writeLeaderboard_(pin);
  ss_().getSheetByName('Rooms').getRange(room.row, 9).setValue(room.ids.length);
  invalidate_(pin);
  return { ok: true, state: state_(pin) };
}

function deleteByPin_(name, pin) {
  var sh = ss_().getSheetByName(name), n = sh.getLastRow();
  if (n < 2) return;
  var vals = sh.getRange(2, 1, n - 1, 1).getValues();
  for (var i = vals.length - 1; i >= 0; i--) if (pin === 'ALL' || pinStr_(vals[i][0]) === pin) sh.deleteRow(i + 2);
}

// Clears play data for one room (pin) or everything incl. practice (pin = "ALL", used only for test cleanup).
function reset_(d) {
  if (!isAdmin_(d)) return deny_();
  var pin = d.pin === 'ALL' ? 'ALL' : pinStr_(d.pin);
  ['Rooms', 'Players', 'Answers', 'Leaderboard'].forEach(function (n) { deleteByPin_(n, pin); });
  if (pin === 'ALL') { var pr = ss_().getSheetByName('Practice'); if (pr.getLastRow() > 1) pr.deleteRows(2, pr.getLastRow() - 1); }
  invalidate_(pin);
  return { ok: true };
}

// Read-only: returns first rows of a tab (admin only), used for self-checks.
function dump_(d) {
  if (!isAdmin_(d)) return deny_();
  if (!SH[d.sheet]) return { ok: false, error: 'Tab không hợp lệ' };
  return { ok: true, rows: rows_(d.sheet).slice(0, 50) };
}

// ---- students: live room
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
    if (timeline_(room, Date.now()).phase === 'ended') return { ok: false, error: 'Phòng đã kết thúc' };
    var r = sh.getLastRow() + 1;
    sh.getRange(r, 1, 1, 2).setNumberFormat('@');
    sh.getRange(r, 1, 1, 8).setValues([[pin, name, 0, '', '', 0, false, Date.now()]]);
    invalidate_(pin);
  }
  return { ok: true, name: name, rejoined: found, state: state_(pin, name) };
}

function points_(q, elapsedMs) {
  return Math.round(BASE[q.level] * (1 + 0.5 * Math.max(0, 1 - elapsedMs / (SECS[q.level] * 1000))));
}

function answer_(d) {
  var pin = pinStr_(d.pin), name = String(d.name || ''), choice = String(d.choice || '').toUpperCase();
  if ('ABCD'.indexOf(choice) < 0 || choice.length !== 1) return { ok: false, error: 'Đáp án không hợp lệ' };
  var now = Date.now(), room = roomRow_(pin);
  if (!room) return { ok: false, error: 'Không tìm thấy phòng' };
  var tl = timeline_(room, now);
  if (tl.phase !== 'question') return { ok: false, error: 'Đã hết giờ' };
  var sh = ss_().getSheetByName('Players'), rs = rows_('Players'), idx = -1;
  for (var i = 0; i < rs.length; i++) if (pinStr_(rs[i][0]) === pin && String(rs[i][1]).toLowerCase() === name.toLowerCase()) { idx = i; break; }
  if (idx < 0) return { ok: false, error: 'Bạn chưa vào phòng' };
  if (rs[idx][3] !== '' && Number(rs[idx][3]) === tl.qIndex) return { ok: false, error: 'Bạn đã trả lời câu này rồi' };
  var q = questions_()[room.ids[tl.qIndex]];
  var elapsed = Math.max(0, now - tl.qStart), ok = choice === q.correct, pts = ok ? points_(q, elapsed) : 0;
  var score = Number(rs[idx][2]) + pts;
  sh.getRange(idx + 2, 3, 1, 5).setValues([[score, tl.qIndex, choice, pts, ok]]);
  ss_().getSheetByName('Answers').appendRow([pin, rs[idx][1], tl.qIndex, q.id, choice, ok, pts, elapsed, now]);
  invalidate_(pin);
  return { ok: true, correct: ok, points: pts, score: score, state: state_(pin, name) };
}

// ---- students: free practice (no room, own pace, best score kept forever per level)
function cleanName_(n) { return String(n || '').trim().replace(/\s+/g, ' ').slice(0, 20); }
function validLevel_(l) { return l === 'Tổng hợp' || !!BASE[l]; }

function soloFind_(name, level, playingOnly) {
  name = cleanName_(name).toLowerCase();
  var rs = rows_('Practice');
  for (var i = rs.length - 1; i >= 0; i--) {
    if (String(rs[i][0]).toLowerCase() === name && String(rs[i][1]) === level && (!playingOnly || rs[i][6] === 'playing')) return { row: i + 2, r: rs[i] };
  }
  return null;
}

function hall_(level) {
  return groupRows_('FREE-' + level).map(function (r) { return { rank: Number(r[1]), name: String(r[2]), score: Number(r[3]) }; })
    .sort(function (a, b) { return a.rank - b.rank; }).slice(0, 10);
}

function soloView_(rec, now) {
  var r = rec.r, ids = JSON.parse(r[2]), qi = Number(r[3]), Q = questions_();
  var out = { ok: true, solo: true, now: now, name: String(r[0]), level: String(r[1]), status: r[6], qIndex: qi, total: ids.length, score: Number(r[5]) };
  if (r[6] === 'playing') {
    var q = Q[ids[qi]], start = Number(r[4]), end = start + SECS[q.level] * 1000, answered = r[7] !== '';
    out.question = { level: q.level, text: q.text, opts: q.opts, secs: SECS[q.level], start: start, base: BASE[q.level] };
    out.answered = answered; out.timeUp = now >= end;
    if (answered) { out.choice = String(r[7]); out.points = Number(r[8]); out.isCorrect = r[9] === true || r[9] === 'TRUE'; }
    if (answered || out.timeUp) { out.question.correct = q.correct; out.question.explain = q.explain; }
  } else out.hall = hall_(String(r[1]));
  return out;
}

function soloStart_(d) {
  var name = cleanName_(d.name), level = String(d.level);
  if (!name) return { ok: false, error: 'Hãy nhập tên gọi' };
  if (!validLevel_(level)) return { ok: false, error: 'Cấp độ không hợp lệ' };
  var rec = d.fresh ? null : soloFind_(name, level, true);
  if (!rec) {
    var now = Date.now(), sh = ss_().getSheetByName('Practice'), row = sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, 2).setNumberFormat('@');
    sh.getRange(row, 1, 1, 11).setValues([[name, level, JSON.stringify(pickIds_(level, true)), 0, now, 0, 'playing', '', 0, '', now]]);
    rec = soloFind_(name, level, true);
  }
  return soloView_(rec, Date.now());
}

function soloAnswer_(d) {
  var level = String(d.level), choice = String(d.choice || '').toUpperCase();
  var rec = soloFind_(d.name, level, true);
  if (!rec) return { ok: false, error: 'Chưa có lượt chơi' };
  if ('ABCD'.indexOf(choice) < 0 || choice.length !== 1) return { ok: false, error: 'Đáp án không hợp lệ' };
  var r = rec.r, ids = JSON.parse(r[2]), q = questions_()[ids[Number(r[3])]], now = Date.now(), start = Number(r[4]);
  if (r[7] !== '') return { ok: false, error: 'Em đã trả lời câu này rồi' };
  if (now >= start + SECS[q.level] * 1000) return { ok: false, error: 'Đã hết giờ' };
  var ok = choice === q.correct, pts = ok ? points_(q, now - start) : 0, sh = ss_().getSheetByName('Practice');
  sh.getRange(rec.row, 6).setValue(Number(r[5]) + pts);
  sh.getRange(rec.row, 8, 1, 3).setValues([[choice, pts, ok]]);
  sh.getRange(rec.row, 11).setValue(now);
  return { ok: true, correct: ok, points: pts, state: soloView_(soloFind_(d.name, level, true), Date.now()) };
}

function soloNext_(d) {
  var level = String(d.level), rec = soloFind_(d.name, level, true);
  if (!rec) return { ok: false, error: 'Chưa có lượt chơi' };
  var r = rec.r, ids = JSON.parse(r[2]), q = questions_()[ids[Number(r[3])]], now = Date.now(), sh = ss_().getSheetByName('Practice');
  if (r[7] === '' && now < Number(r[4]) + SECS[q.level] * 1000) return { ok: false, error: 'Chưa hết giờ câu này' };
  if (Number(r[3]) + 1 >= ids.length) {
    sh.getRange(rec.row, 7).setValue('done'); sh.getRange(rec.row, 11).setValue(now);
    var group = 'FREE-' + level, entries = groupRows_(group).map(function (x) { return { name: String(x[2]), score: Number(x[3]) }; });
    var mine = entries.filter(function (x) { return x.name.toLowerCase() === String(r[0]).toLowerCase(); })[0];
    if (!mine) entries.push({ name: String(r[0]), score: Number(r[5]) });
    else if (Number(r[5]) > mine.score) mine.score = Number(r[5]);
    writeGroup_(group, entries);
  } else {
    sh.getRange(rec.row, 4, 1, 2).setValues([[Number(r[3]) + 1, now]]);
    sh.getRange(rec.row, 8, 1, 3).setValues([['', 0, '']]);
    sh.getRange(rec.row, 11).setValue(now);
  }
  var after = soloFind_(d.name, level, false);
  return { ok: true, state: soloView_(after, Date.now()) };
}
