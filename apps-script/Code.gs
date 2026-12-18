/**
 * 💰 Pan Money — API สำหรับแอปจดรายรับรายจ่าย (หน้าแอปอยู่บน GitHub Pages)
 * ข้อมูลอยู่ใน "💰2026 Financial Planner" ไฟล์นี้ (ชีต M1–M12)
 *
 * ติดตั้งครั้งแรก:
 *  1) วางไฟล์นี้ทับ Code.gs ทั้งหมด แล้วลบไฟล์ Index ทิ้งได้
 *  2) เลือกฟังก์ชัน setupKey แล้วกด Run → ดูรหัสลับใน Execution log
 *  3) Deploy → New deployment → Web app → Execute as: Me, Who has access: Anyone
 *
 * ทุกคำขอต้องมีรหัสลับถูกต้อง ลิงก์ /exec เปิดเฉยๆ จะไม่เห็นข้อมูลใด ๆ
 * หลักการเขียน: เขียนเฉพาะช่อง 🖊 Date/Type/Amount/Note ในแถวว่างแถวแรกของ Transaction Tracker
 */

/* ---------- รหัสลับ ---------- */
/** กด Run ครั้งเดียว (หรือเมื่ออยากเปลี่ยนรหัส) แล้วคัดลอกรหัสจาก Execution log */
function setupKey() {
  var key = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty('API_KEY', key);
  Logger.log('รหัสลับ: ' + key);
  Logger.log('ลิงก์ตั้งค่า (แทน WEB_APP_URL ด้วยลิงก์ที่ลงท้าย /exec): https://pannythekids-pixel.github.io/pan-money/#u=WEB_APP_URL&k=' + key);
}

function doGet() {
  return ContentService.createTextOutput('Pan Money API');
}

var API_ = {
  getState: function (iso) { return state_(iso); },
  addEntry: function (e) { return addEntry_(e); },
  removeEntry: function (x) { return removeEntry_(x); },
  copyTypesFromPrev: function (iso) { return copyTypesFromPrev_(iso); }
};

function doPost(ev) {
  var out;
  try {
    var req = JSON.parse(ev.postData.contents);
    var key = PropertiesService.getScriptProperties().getProperty('API_KEY');
    if (!key || req.key !== key) throw new Error('รหัสลับไม่ถูกต้อง');
    if (!Object.prototype.hasOwnProperty.call(API_, req.fn)) throw new Error('ไม่รู้จักคำสั่ง');
    out = { ok: true, result: API_[req.fn].apply(null, req.args || []) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- helpers ---------- */
function ss_() { return SpreadsheetApp.getActive(); }
function tz_() { return ss_().getSpreadsheetTimeZone(); }
function str_(v) { return v === null || v === undefined ? '' : String(v); }
function starts_(v, p) { return str_(v).trim().indexOf(p) === 0; }
function label_(v) { return str_(v).replace(/\s+/g, ' ').trim(); }
function blank_(v) { return v === '' || v === null || v === undefined; }
function num_(v) { var n = Number(v); return isFinite(n) ? n : 0; }
function iso_(d) { return Utilities.formatDate(d, tz_(), 'yyyy-MM-dd'); }
function monthOf_(iso) { return Number(String(iso).slice(5, 7)); }
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function read_(m) {
  var sh = ss_().getSheetByName('M' + m);
  if (!sh) throw new Error('ไม่พบชีต M' + m);
  // อ่านเฉพาะคอลัมน์ A:AV (ส่วนที่แอปใช้) ไม่อ่านตารางช่วยคำนวณด้านขวา
  var v = sh.getRange(1, 1, sh.getLastRow(), Math.min(48, sh.getLastColumn())).getValues();
  return { sh: sh, v: v, L: layout_(v) };
}

/** ความถี่การใช้แต่ละประเภทของเดือนก่อน (เก็บ cache 6 ชม. ไม่ต้องอ่านชีตเดือนก่อนทุกครั้ง) */
function prevFreq_(m) {
  if (m < 2) return {};
  var cache = CacheService.getScriptCache(), key = 'freq_M' + (m - 1);
  var hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  var freq = {};
  try {
    var P = read_(m - 1);
    entries_(P.v, P.L).forEach(function (e) { freq[e.label] = (freq[e.label] || 0) + 1; });
  } catch (err) {}
  cache.put(key, JSON.stringify(freq), 21600);
  return freq;
}

var WK_ROWS_ = 6;
var EXP_CODES_ = ['DE', 'WK', 'SD', 'IV'];

/** หาตำแหน่งตารางต่าง ๆ จากหัวตาราง (ไม่ fix แถว เผื่อแต่ละเดือนไม่เท่ากัน) */
function layout_(v) {
  var trk = -1, r, c;
  for (r = 0; r < v.length; r++) if (starts_(v[r][1], '🖊Date')) { trk = r; break; }
  if (trk < 0) throw new Error('หาตาราง Transaction Tracker ไม่เจอ');
  var H = v[trk];
  function col(p, n) {
    var k = 0;
    for (var c = 0; c < H.length; c++) if (starts_(H[c], p)) { if (k === n) return c; k++; }
    return -1;
  }
  function blk(n) {
    return { date: col('🖊Date', n), type: col('🖊Type', n), group: col('Group', n),
             amt: col('🖊Amount', n), note: col('🖊Note', n) };
  }

  // ตารางประเภทด้านล่าง: Daily / Subs-Debt / Investment / Savings
  var cat = -1;
  for (r = trk - 1; r >= 0; r--) if (starts_(v[r][3], '🖊Type')) { cat = r; break; }
  if (cat < 0) throw new Error('หาตารางประเภทค่าใช้จ่ายไม่เจอ');
  var stop = trk;
  for (r = cat + 1; r < trk; r++) if (starts_(v[r][3], 'Actual')) { stop = r; break; }

  // ตารางรายได้ด้านบน
  var inc = null;
  for (r = 0; r < cat && !inc; r++) {
    for (c = 0; c < v[r].length; c++) if (starts_(v[r][c], '🖊Type')) { inc = { r: r, c: c }; break; }
  }
  var incStop = cat;
  if (inc) for (r = inc.r + 1; r < cat; r++) if (starts_(v[r][inc.c], 'เป้าหมาย')) { incStop = r; break; }

  var blocks = [], codes = ['DE', 'SD', 'IV', 'SV'], k = 0;
  for (c = 0; c < v[cat].length && k < 4; c++) {
    if (starts_(v[cat][c], '🖊Type')) blocks.push(block_(v, codes[k++], cat, c, stop));
  }
  // ตารางรายสัปดาห์ (ใต้ตารางประจำวัน หัวตารางเขียนว่า "🖊 Type" มีเว้นวรรค) มี 6 แถว
  for (r = stop + 1; r < trk; r++) {
    if (/^🖊\s+Type/.test(str_(v[r][3]).trim())) {
      blocks.splice(1, 0, block_(v, 'WK', r, 3, Math.min(r + 2 + WK_ROWS_, trk)));
      break;
    }
  }
  if (inc) blocks.push(block_(v, 'IN', inc.r, inc.c, incStop));
  return { trk: trk, inc: blk(0), exp: blk(1), blocks: blocks };
}

function block_(v, code, hdr, c, stop) {
  var row = v[hdr];
  function next(from, test) {
    if (from < 0) return -1;
    for (var x = from; x < row.length; x++) if (test(str_(row[x]).trim())) return x;
    return -1;
  }
  var b = next(c + 1, function (t) { return t.indexOf('🖊Budget') === 0 || t.indexOf('🖊Target') === 0; });
  var a = next(b + 1, function (t) { return t.indexOf('Actual') === 0; });
  var d = next(a + 1, function (t) { return t.indexOf('Remaining') === 0 || t.indexOf('Diff') === 0; });
  var types = [];
  for (var r = hdr + 2; r < stop; r++) {
    var t = v[r][c];
    if (!blank_(t) && label_(t)) {
      types.push({ v: str_(t), label: label_(t), code: code,
                   budget: b < 0 ? 0 : num_(v[r][b]), left: d < 0 ? 0 : num_(v[r][d]) });
    }
  }
  return { code: code, hdr: hdr, col: c, bcol: b, stop: stop, types: types,
           totalBudget: b < 0 ? 0 : num_(v[hdr + 1][b]), totalLeft: d < 0 ? 0 : num_(v[hdr + 1][d]) };
}

/** รายการที่บันทึกแล้ว (แถวที่ไม่ได้ลงวันที่ จะใช้วันที่ของแถวก่อนหน้า) */
function entries_(v, L) {
  var out = [];
  [['in', L.inc], ['ex', L.exp]].forEach(function (p) {
    var k = p[0], b = p[1], last = null;
    for (var r = L.trk + 1; r < v.length; r++) {
      var d = v[r][b.date];
      if (d instanceof Date) last = d;
      var t = v[r][b.type], a = v[r][b.amt];
      if (blank_(t) || blank_(a) || !num_(a)) continue;
      out.push({ k: k, row: r + 1, date: last ? iso_(last) : '', type: str_(t),
                 label: label_(t), amt: num_(a), note: label_(v[r][b.note]) });
    }
  });
  return out;
}

function checkYear_(v, iso) {
  var f = v[0][5]; // F1 = วันที่ 1 ของเดือนในชีต
  if (f instanceof Date) {
    var y = Utilities.formatDate(f, tz_(), 'yyyy');
    if (y !== String(iso).slice(0, 4)) throw new Error('ไฟล์นี้เป็น planner ปี ' + y + ' แต่วันที่ที่เลือกเป็นปี ' + String(iso).slice(0, 4));
  }
}

function state_(iso) {
  var m = monthOf_(iso), R = read_(m);
  checkYear_(R.v, iso);
  var ents = entries_(R.v, R.L);
  var codeOf = {};
  R.L.blocks.forEach(function (b) { b.types.forEach(function (t) { codeOf[t.v] = b.code; }); });
  ents.forEach(function (e) { e.kind = e.k === 'ex' ? 'expense' : (codeOf[e.type] === 'SV' ? 'save' : 'income'); });

  // ความถี่ที่ใช้ (เดือนนี้ + เดือนก่อน) เพื่อเรียงปุ่มที่ใช้บ่อยขึ้นก่อน
  var freq = prevFreq_(m);
  ents.forEach(function (e) { freq[e.label] = (freq[e.label] || 0) + 1; });

  function types(codes) {
    var out = [];
    R.L.blocks.forEach(function (b) {
      if (codes.indexOf(b.code) >= 0) b.types.forEach(function (t) { t.freq = freq[t.label] || 0; out.push(t); });
    });
    return out;
  }
  function sum(f) { return ents.filter(f).reduce(function (s, e) { return s + e.amt; }, 0); }
  var de = R.L.blocks.filter(function (b) { return b.code === 'DE'; })[0];
  var recent = ents.slice().sort(function (a, b) {
    return (b.date || '').localeCompare(a.date || '') || b.row - a.row;
  }).slice(0, 15);
  var notes = {};
  ents.forEach(function (e) { if (e.note) notes[e.note] = 1; });

  return {
    month: m, sheet: 'M' + m,
    prevSheet: m > 1 && ss_().getSheetByName('M' + (m - 1)) ? 'M' + (m - 1) : null,
    url: ss_().getUrl() + '#gid=' + R.sh.getSheetId(),
    types: { expense: types(EXP_CODES_), income: types(['IN']), save: types(['SV']) },
    stats: {
      day: sum(function (e) { return e.kind === 'expense' && e.date === iso; }),
      month: sum(function (e) { return e.kind === 'expense'; }),
      income: sum(function (e) { return e.kind === 'income'; }),
      save: sum(function (e) { return e.kind === 'save'; }),
      dailyBudget: de ? de.totalBudget : 0,
      dailyLeft: de ? de.totalLeft : 0
    },
    recent: recent,
    notes: Object.keys(notes).slice(-50)
  };
}

/* ---------- เขียน / ลบ / คัดลอกประเภท ---------- */

/** e = { kind: 'expense'|'income'|'save', type, amount, note, date: 'yyyy-mm-dd' } */
function addEntry_(e) {
  return withLock_(function () {
    var m = monthOf_(e.date), R = read_(m), L = R.L;
    checkYear_(R.v, e.date);
    var codes = e.kind === 'expense' ? EXP_CODES_ : e.kind === 'save' ? ['SV'] : ['IN'];
    var ok = L.blocks.some(function (b) {
      return codes.indexOf(b.code) >= 0 && b.types.some(function (t) { return t.v === e.type; });
    });
    if (!ok) throw new Error('ไม่พบประเภท "' + label_(e.type) + '" ในชีต M' + m);
    var amt = Math.round(Number(e.amount) * 100) / 100;
    if (!(amt > 0)) throw new Error('จำนวนเงินไม่ถูกต้อง');

    var b = e.kind === 'expense' ? L.exp : L.inc, row = -1;
    for (var r = L.trk + 1; r < R.v.length; r++) {
      var x = R.v[r];
      if (blank_(x[b.group])) continue; // ไม่ใช่แถวของตาราง
      if (blank_(x[b.date]) && blank_(x[b.type]) && blank_(x[b.amt]) && blank_(x[b.note])) { row = r + 1; break; }
    }
    if (row < 0) throw new Error('ตารางในชีต M' + m + ' เต็มแล้ว ต้องเพิ่มแถวในชีตก่อน');

    var sh = R.sh, note = str_(e.note).trim().slice(0, 200);
    if (/^[=+\-@]/.test(note)) note = "'" + note;
    sh.getRange(row, b.date + 1).setValue(Utilities.parseDate(e.date, tz_(), 'yyyy-MM-dd'));
    sh.getRange(row, b.type + 1).setValue(e.type);
    sh.getRange(row, b.amt + 1).setValue(amt);
    if (note) sh.getRange(row, b.note + 1).setValue(note);
    // ไม่รอสูตรคำนวณ / ไม่อ่านชีตซ้ำ — หน้าเว็บอัปเดตตัวเลขเองทันที แล้วค่อยดึงยอดจริงทีหลัง
    return { entry: { month: m, row: row, k: e.kind === 'expense' ? 'ex' : 'in', type: e.type, amt: amt } };
  });
}

/** ลบรายการ (ล้างเฉพาะช่อง 🖊 ของแถวนั้น) — x = { month, row, k, type, amt } */
function removeEntry_(x) {
  return withLock_(function () {
    var R = read_(x.month), b = x.k === 'ex' ? R.L.exp : R.L.inc, r = x.row - 1, row = R.v[r];
    if (!row || str_(row[b.type]) !== x.type || num_(row[b.amt]) !== Number(x.amt)) {
      throw new Error('รายการในชีตเปลี่ยนไปแล้ว ลองรีเฟรชหน้า');
    }
    // ถ้าแถวถัดไปไม่ได้ลงวันที่ (อาศัยวันที่ของแถวนี้) ให้ย้ายวันที่ลงไปก่อน
    var nxt = R.v[r + 1];
    if (row[b.date] instanceof Date && nxt && blank_(nxt[b.date]) && !blank_(nxt[b.type])) {
      R.sh.getRange(r + 2, b.date + 1).setValue(row[b.date]);
    }
    [b.date, b.type, b.amt, b.note].forEach(function (c) { R.sh.getRange(x.row, c + 1).clearContent(); });
    return true; // หน้าเว็บเอารายการออกเองแล้ว ไม่ต้องรอสูตรคำนวณ/อ่านชีตซ้ำ
  });
}

/** คัดลอกประเภท + งบ จากเดือนก่อน (เฉพาะตารางที่เดือนนี้ยังว่าง) */
function copyTypesFromPrev_(iso) {
  return withLock_(function () {
    var m = monthOf_(iso);
    if (m < 2) throw new Error('ไม่มีเดือนก่อนหน้าในไฟล์นี้');
    var T = read_(m), P = read_(m - 1), n = 0;
    T.L.blocks.forEach(function (tb) {
      var pb = P.L.blocks.filter(function (b) { return b.code === tb.code; })[0];
      if (!pb || tb.types.length || !pb.types.length) return;
      var rows = Math.min(tb.stop - tb.hdr - 2, pb.stop - pb.hdr - 2);
      if (rows <= 0) return;
      var types = [], budgets = [];
      for (var i = 0; i < rows; i++) {
        types.push([P.v[pb.hdr + 2 + i][pb.col]]);
        budgets.push([pb.bcol >= 0 ? P.v[pb.hdr + 2 + i][pb.bcol] : '']);
      }
      T.sh.getRange(tb.hdr + 3, tb.col + 1, rows, 1).setValues(types);
      if (tb.bcol >= 0) T.sh.getRange(tb.hdr + 3, tb.bcol + 1, rows, 1).setValues(budgets);
      n += pb.types.length;
    });
    if (!n) throw new Error('ไม่มีอะไรให้คัดลอก (เดือนนี้ตั้งประเภทไว้แล้ว หรือเดือนก่อนว่าง)');
    SpreadsheetApp.flush();
    return state_(iso);
  });
}
