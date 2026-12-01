/**
 * 애플카인드 출고 체크 시스템 — 서버(Google Apps Script)
 *
 * 이 코드는 "애플카인드 일일 출고 보고" 구글시트에 붙어서 돌아갑니다.
 * 화면(GitHub Pages)이 이 웹앱 주소로 요청을 보내면, '출고 데이터' 탭을 읽고 씁니다.
 *
 * 처음 한 번 할 일
 *  1) 시트 메뉴 [확장 프로그램] > [Apps Script] 에 이 코드를 붙여넣고 저장
 *  2) 위쪽 함수 목록에서 setup 을 골라 [실행] → 권한 승인 → 실행 로그에 사무실용·물류팀용 키가 나옵니다
 *  3) [배포] > [새 배포] > 유형: 웹 앱 / 실행 사용자: 나 / 액세스 권한: 모든 사용자 → 배포 → 웹 앱 URL 복사
 *
 * '출고 데이터' 탭 열 구성 (순서를 바꾸지 마세요)
 *  A 날짜 | B 구분 | C 상품명 | D 비고 | E 주문 | F 출고 | G 이월 | H 미출고(수식) | I 상태(수식)
 *  J 이월일 | K 완료시각 | L 기록시각 | M 원래 출고일 | N 이월분 출고 기록 | O 이월분 출고 완료일
 *  P ID | Q 순서 | R 원래 ID
 */

var SHEET_NAME = '출고 데이터';
var TZ = 'Asia/Seoul';
var NCOL = 18;
var CARRY_GROUP = '전날 미출고';
// 열 번호 (1부터)
var COL = { date: 1, group: 2, name: 3, note: 4, qty: 5, packed: 6, carried: 7, carriedTo: 10, doneAt: 11, syncedAt: 12,
            from: 13, carryLog: 14, carryDone: 15, id: 16, order: 17, originId: 18 };

/* ───────── 처음 한 번: 키 만들기 ───────── */
function setup() {
  var p = PropertiesService.getScriptProperties();
  if (!p.getProperty('KEY_OFFICE')) p.setProperty('KEY_OFFICE', 'o' + Utilities.getUuid().replace(/-/g, '').slice(0, 16));
  if (!p.getProperty('KEY_LOGI')) p.setProperty('KEY_LOGI', 'l' + Utilities.getUuid().replace(/-/g, '').slice(0, 16));
  Logger.log('사무실용 키(상판부 업로드 가능): ' + p.getProperty('KEY_OFFICE'));
  Logger.log('물류팀용 키(체크만 가능): ' + p.getProperty('KEY_LOGI'));
}

/* 키가 새어 나갔을 때: 이 함수를 실행하면 새 키로 바뀌고 예전 링크는 더 이상 안 열립니다 */
function resetKeys() {
  var p = PropertiesService.getScriptProperties();
  p.deleteProperty('KEY_OFFICE');
  p.deleteProperty('KEY_LOGI');
  setup();
}

/* ───────── 웹앱 입구 ───────── */
function doGet(e) { return handle_((e && e.parameter) || {}); }
function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents); } catch (x) {}
  return handle_(body);
}

function handle_(p) {
  try {
    var role = roleOf_(p.k);
    if (!role) return out_({ ok: false, error: '링크가 올바르지 않아요. 받은 링크로 다시 열어 주세요.' });
    var a = p.action || 'list';
    var res;
    if (a === 'list') res = list_(checkDate_(p.date));
    else if (a === 'pack') res = withLock_(function () { return pack_(checkDate_(p.date), String(p.id || ''), Number(p.packed)); });
    else if (a === 'carry') res = withLock_(function () { return carry_(checkDate_(p.date), checkDate_(p.to)); });
    else if (a === 'upload') {
      if (role !== 'office') throw new Error('상판부 업로드는 사무실용 링크에서만 할 수 있어요.');
      res = withLock_(function () { return upload_(checkDate_(p.date), p.items || [], !!p.dryRun); });
    }
    else throw new Error('알 수 없는 요청이에요.');
    res.ok = true;
    res.role = role;
    // 보고 시트 주소는 공개 저장소의 화면 파일에 두지 않고, 사무실용 키에만 알려 준다
    if (role === 'office') res.sheetUrl = SpreadsheetApp.getActive().getUrl();
    return out_(res);
  } catch (err) {
    return out_({ ok: false, error: String((err && err.message) || err) });
  }
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function roleOf_(k) {
  if (!k) return null;
  var p = PropertiesService.getScriptProperties();
  if (k === p.getProperty('KEY_OFFICE')) return 'office';
  if (k === p.getProperty('KEY_LOGI')) return 'logi';
  return null;
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('다른 사람이 저장 중이에요. 잠시 후 다시 눌러 주세요.');
  try { return fn(); } finally { lock.releaseLock(); }
}

function checkDate_(s) {
  s = String(s || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) throw new Error('날짜 형식이 올바르지 않아요: ' + s);
  return s;
}

/* ───────── 시트 읽기/쓰기 도우미 ───────── */
function sheet_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sh) throw new Error("'" + SHEET_NAME + "' 탭을 찾을 수 없어요.");
  return sh;
}

function ymd_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  // 칸 서식이 '숫자'로 바뀌어 날짜가 일련번호(예: 46353)로 읽히는 경우
  if (typeof v === 'number' && v > 30000 && v < 80000) return Utilities.formatDate(new Date(Math.round((v - 25569) * 86400000)), 'UTC', 'yyyy-MM-dd');
  return String(v || '').slice(0, 10);
}
function toDate_(s) { return Utilities.parseDate(s + ' 12:00', TZ, 'yyyy-MM-dd HH:mm'); }
function md_(s) { return s ? Number(s.slice(5, 7)) + '/' + Number(s.slice(8, 10)) : ''; }
function num_(v) { var n = Number(v); return isFinite(n) ? n : 0; }
function compact_(s) { return s.replace(/-/g, ''); }

function md5_(s) {
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, s, Utilities.Charset.UTF_8);
  return b.map(function (x) { return ((x + 256) % 256).toString(16).replace(/^(.)$/, '0$1'); }).join('');
}
function itemId_(date, name, note) { return compact_(date) + '-p-' + md5_(name + '|' + note).slice(0, 10); }

// 데이터가 있는 마지막 행 (H·I 열 배열수식 때문에 getLastRow 대신 A열 기준)
function lastRow_(sh) {
  var n = sh.getLastRow();
  if (n < 2) return 1;
  var a = sh.getRange(2, 1, n - 1, 1).getValues();
  for (var i = a.length - 1; i >= 0; i--) if (a[i][0] !== '' && a[i][0] !== null) return i + 2;
  return 1;
}

function readAll_() {
  var sh = sheet_();
  var last = lastRow_(sh);
  if (last < 2) return [];
  var v = sh.getRange(2, 1, last - 1, NCOL).getValues();
  var out = [];
  for (var i = 0; i < v.length; i++) {
    var r = v[i];
    if (r[0] === '' || r[0] === null) continue;
    out.push({
      row: i + 2,
      date: ymd_(r[0]), group: String(r[1] || ''), name: String(r[2] || ''), note: String(r[3] || ''),
      qty: num_(r[4]), packed: num_(r[5]), carried: num_(r[6]),
      carriedTo: ymd_(r[9]), doneAt: r[10] instanceof Date ? r[10].getTime() : null,
      from: ymd_(r[12]), carryLog: String(r[13] || ''), carryDone: ymd_(r[14]),
      id: String(r[15] || ''), order: num_(r[16]), originId: String(r[17] || '')
    });
  }
  return out;
}

function setCell_(row, col, val) { sheet_().getRange(row, col).setValue(val); }

// H·I(수식 열)를 건드리지 않고 한 행 전체를 쓴다
function writeRow_(row, it) {
  var sh = sheet_();
  sh.getRange(row, 1, 1, 7).setValues([[toDate_(it.date), it.group, it.name, it.note, it.qty, it.packed || 0, it.carried || 0]]);
  sh.getRange(row, 10, 1, 9).setValues([[
    it.carriedTo ? toDate_(it.carriedTo) : '', it.doneAt ? new Date(it.doneAt) : '', new Date(),
    it.from ? toDate_(it.from) : '', it.carryLog || '', it.carryDone ? toDate_(it.carryDone) : '',
    it.id, it.order, it.originId || ''
  ]]);
}

function publicItem_(x) {
  return { id: x.id, group: x.group, name: x.name, note: x.note, qty: x.qty, packed: x.packed, carried: x.carried,
           carriedTo: x.carriedTo, doneAt: x.doneAt, from: x.from, carryLog: x.carryLog, carryDone: x.carryDone, order: x.order };
}

/* ───────── 조회 ───────── */
function list_(date) {
  var items = readAll_().filter(function (x) { return x.date === date; });
  items.sort(function (a, b) { return a.order - b.order; });
  return { date: date, items: items.map(publicItem_), at: Date.now() };
}

/* ───────── 상판부 업로드 (같은 날 여러 번 올려도 안전) ─────────
 * items: [{group, name, note, qty}] — 화면에서 상판부를 상품명+비고별로 합산한 결과
 * 새 품목은 추가, 수량·순서가 바뀐 품목은 수정, 상판부에서 빠진 품목은 삭제
 * 단, 물류팀이 이미 체크(출고·이월)한 품목은 지우지 않고, 전날 이월분 줄은 건드리지 않는다
 */
function upload_(date, items, dryRun) {
  var want = [], seen = {};
  items.forEach(function (it, i) {
    var name = String(it.name || '').trim(), note = String(it.note || '').trim(), qty = num_(it.qty);
    if (!name || qty <= 0) return;
    var id = itemId_(date, name, note);
    if (seen[id]) { seen[id].qty += qty; return; }
    var w = { id: id, date: date, group: String(it.group || '생과'), name: name, note: note, qty: qty, order: want.length + 1 };
    seen[id] = w;
    want.push(w);
  });
  if (!want.length) throw new Error('올릴 품목이 없어요. 상판부 파일을 확인해 주세요.');

  var all = readAll_();
  var ex = {};
  // 그날 상판부에서 온 줄만 (전날 이월분 줄은 ID가 'YYYYMMDD-c-'로 시작해서 제외)
  var pfx = compact_(date) + '-p-';
  all.forEach(function (x) { if (x.date === date && x.id.indexOf(pfx) === 0) ex[x.id] = x; });

  var rep = { added: [], changed: [], removed: [], kept: [], warn: [], items: want.length, boxes: 0 };
  var updates = [], deletes = [], appends = [];
  want.forEach(function (w) {
    rep.boxes += w.qty;
    var o = ex[w.id];
    if (!o) { appends.push(w); rep.added.push(w.name + (w.note ? ' (' + w.note + ')' : '') + ' ' + w.qty); return; }
    if (o.qty !== w.qty) {
      rep.changed.push(w.name + (w.note ? ' (' + w.note + ')' : '') + ' ' + o.qty + '→' + w.qty);
      if (w.qty < o.packed + o.carried) rep.warn.push(w.name + ': 이미 ' + (o.packed + o.carried) + '개가 체크돼 있는데 주문이 ' + w.qty + '개로 줄었어요.');
    }
    if (o.qty !== w.qty || o.order !== w.order || o.group !== w.group) updates.push({ o: o, w: w });
  });
  Object.keys(ex).forEach(function (id) {
    if (seen[id]) return;
    var o = ex[id];
    if (o.packed > 0 || o.carried > 0) rep.kept.push(o.name + (o.note ? ' (' + o.note + ')' : ''));
    else { deletes.push(o.row); rep.removed.push(o.name + (o.note ? ' (' + o.note + ')' : '') + ' ' + o.qty); }
  });
  if (dryRun) return rep;

  var sh = sheet_();
  updates.forEach(function (u) {
    sh.getRange(u.o.row, COL.group).setValue(u.w.group);
    sh.getRange(u.o.row, COL.qty).setValue(u.w.qty);
    sh.getRange(u.o.row, COL.order).setValue(u.w.order);
    sh.getRange(u.o.row, COL.syncedAt).setValue(new Date());
  });
  deletes.sort(function (a, b) { return b - a; }).forEach(function (r) { sh.deleteRow(r); });
  var row = lastRow_(sh) + 1;
  appends.forEach(function (w) { writeRow_(row++, w); });
  return rep;
}

/* ───────── 나간 수량 체크 ───────── */
function pack_(date, id, packed) {
  var all = readAll_();
  var it = find_(all, date, id);
  var q = it.qty;
  var p = Math.max(0, Math.min(q, Math.round(packed || 0)));
  var sh = sheet_();
  sh.getRange(it.row, COL.packed).setValue(p);
  sh.getRange(it.row, COL.doneAt).setValue(p >= q ? new Date() : '');
  var msg = '';
  // 이월한 뒤에 나간 수량을 늘려서 '나간 수량 + 이월'이 주문을 넘으면, 넘친 만큼 이월과 다음 날 이월분을 줄인다
  if (it.carried > 0 && p + it.carried > q) {
    var newC = Math.max(0, q - p);
    var cut = it.carried - newC;
    sh.getRange(it.row, COL.carried).setValue(newC);
    if (newC === 0) sh.getRange(it.row, COL.carriedTo).setValue('');
    shrinkChildren_(it.id, cut);
    msg = cut + '개를 이월에서 뺐어요. ' + md_(it.carriedTo) + ' 리스트의 이월분도 ' + (newC ? newC + '개로 줄였어요.' : '지웠어요.');
  }
  refreshUp_(it.id);
  var res = list_(date);
  res.message = msg;
  return res;
}

function find_(all, date, id) {
  for (var i = 0; i < all.length; i++) if (all[i].id === id && all[i].date === date) return all[i];
  throw new Error('품목을 찾을 수 없어요. 화면을 새로고침해 주세요.');
}

// 이 품목에서 이월된 줄(자식)들을 늦은 날짜부터 cut 개만큼 줄이거나 지운다
function shrinkChildren_(parentId, cut) {
  var sh = sheet_();
  var kids = readAll_().filter(function (x) { return x.originId === parentId; });
  kids.sort(function (a, b) { return a.date < b.date ? 1 : -1; });
  var dels = [];
  kids.forEach(function (k) {
    if (cut <= 0) return;
    var take = Math.min(k.qty, cut);
    cut -= take;
    var nq = k.qty - take;
    if (nq === 0) { dels.push(k.row); return; }
    sh.getRange(k.row, COL.qty).setValue(nq);
    if (k.packed > nq) sh.getRange(k.row, COL.packed).setValue(nq);
  });
  dels.sort(function (a, b) { return b - a; }).forEach(function (r) { sh.deleteRow(r); });
}

/* ───────── 남은 수량 다음 출고일로 넘기기 ───────── */
function carry_(from, to) {
  if (to <= from) throw new Error('넘길 날짜는 ' + md_(from) + ' 이후로 골라 주세요.');
  var all = readAll_();
  var open = all.filter(function (x) { return x.date === from && x.qty - x.packed - x.carried > 0; });
  if (!open.length) throw new Error('넘길 남은 수량이 없어요.');
  var sh = sheet_();
  var row = lastRow_(sh) + 1, moved = 0;
  open.forEach(function (it) {
    var n = it.qty - it.packed - it.carried;
    var cid = compact_(to) + '-c-' + it.id;
    var ex = null;
    for (var i = 0; i < all.length; i++) if (all[i].id === cid && all[i].date === to) ex = all[i];
    if (ex) sh.getRange(ex.row, COL.qty).setValue(ex.qty + n);
    else writeRow_(row++, { date: to, group: CARRY_GROUP, name: it.name, note: it.note, qty: n, packed: 0, carried: 0,
                            from: from, id: cid, order: -1000 + it.order, originId: it.id });
    sh.getRange(it.row, COL.carried).setValue(it.carried + n);
    sh.getRange(it.row, COL.carriedTo).setValue(toDate_(to));
    moved += n;
  });
  open.forEach(function (it) { refreshUp_(it.id); });
  var res = list_(from);
  res.message = open.length + '개 품목 ' + moved + '박스를 ' + md_(to) + ' 출고 리스트로 넘겼어요.';
  return res;
}

/* ───────── 이월분 출고 기록 갱신 ─────────
 * 원래 날짜 줄의 N(이월분 출고 기록)·O(이월분 출고 완료일)을, 이월된 줄들(여러 번 넘어간 것까지)의 실제 출고로 다시 적는다
 */
function refreshUp_(id) {
  var guard = 0;
  while (id && guard++ < 30) {
    var all = readAll_();
    var me = null;
    for (var i = 0; i < all.length; i++) if (all[i].id === id) { me = all[i]; break; }
    if (!me) return;
    refreshLog_(me, all);
    id = me.originId;
  }
}

function refreshLog_(me, all) {
  var sh = sheet_();
  if (!me.carried) {
    if (me.carryLog || me.carryDone) { sh.getRange(me.row, COL.carryLog).setValue(''); sh.getRange(me.row, COL.carryDone).setValue(''); }
    return;
  }
  var ships = {};
  (function walk(pid) {
    all.forEach(function (x) {
      if (x.originId !== pid) return;
      if (x.packed > 0) ships[x.date] = (ships[x.date] || 0) + x.packed;
      walk(x.id);
    });
  })(me.id);
  var dates = Object.keys(ships).sort();
  var shipped = dates.reduce(function (s, d) { return s + ships[d]; }, 0);
  var parts = dates.map(function (d) { return md_(d) + ' ' + ships[d] + '박스 출고'; });
  var left = me.carried - shipped;
  if (!dates.length) parts.push('아직 안 나감 (' + md_(me.carriedTo) + ' 리스트)');
  else if (left > 0) parts.push('남은 ' + left + '박스 대기');
  sh.getRange(me.row, COL.carryLog).setValue(parts.join(', '));
  sh.getRange(me.row, COL.carryDone).setValue(left <= 0 && dates.length ? toDate_(dates[dates.length - 1]) : '');
}
