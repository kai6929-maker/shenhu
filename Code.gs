/** @OnlyCurrentDoc */
// 腎護日記的雲端存檔。綁在試算表上，只碰得到這一份試算表。
var HEAD = ['日期', '時間', '項目', '內容', '編號', '更新', '原始資料'];
var KINDS = { med: '吃藥', water: '喝水', urine: '尿量', wt: '體重', bp: '血壓' };

var URL_ = ''; // 部署後填上 /exec 網址，再執行一次 setup，連接碼就會寫進試算表

function setup() { // 第一次在編輯器執行
  sheet_('紀錄'); sheet_('設定'); sheet_('飲水機紀錄'); sheet_('飲水機設定');
  var p = PropertiesService.getScriptProperties();
  if (!p.getProperty('WKEY')) p.setProperty('WKEY', (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''));
  if (!p.getProperty('KEY')) p.setProperty('KEY', (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''));
  if (URL_) {
    var id = URL_.split('/')[5], site = 'https://kai6929-maker.github.io/';
    sheet_('連接碼').getRange(1, 1, 8, 1).setValues([['連接碼（整段複製，貼到 App 的「設定」。不要傳給別人）'], [URL_ + '#' + p.getProperty('KEY')], [''],
      ['腎護日記 專用連結（用 Safari 打開，加到桌面。不要傳給別人）'], [site + 'shenhu/#c=' + id + '.' + p.getProperty('KEY')], [''],
      ['飲水機濾芯 專用連結（用 Safari 打開，加到桌面）'], [site + 'water-filter/#c=' + id + '.' + p.getProperty('WKEY')]]);
  }
}
function sheet_(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.getRange(1, 1, s.getMaxRows(), HEAD.length).setNumberFormat('@');
    if (/紀錄$/.test(name)) { s.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold'); s.setFrozenRows(1); }
  }
  return s;
}
function doGet() { return ContentService.createTextOutput('ok'); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doPost(e) {
  var q, ps = PropertiesService.getScriptProperties(), key = ps.getProperty('KEY'), wkey = ps.getProperty('WKEY'), W;
  try { q = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, err: 'bad' }); }
  W = !!(wkey && q && q.key === wkey); // 飲水機
  if (!W && (!key || !q || q.key !== key)) return out_({ ok: false, err: 'key' });
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return out_({ ok: false, err: 'busy' });
  try {
    var s = sheet_(W ? '飲水機紀錄' : '紀錄'), n = s.getLastRow() - 1, now = Date.now(), at = {};
    var rows = n > 0 ? s.getRange(2, 1, n, HEAD.length).getValues() : [], fresh = rows.length;
    rows.forEach(function (r, i) { at[r[4]] = i; });
    (q.ops || []).slice(0, 500).forEach(function (o) {
      var id = String(o.id || ''); if (!/^[\w-]{1,80}$/.test(id)) return;
      var i = at[id], v = o.e ? (W ? water_ : clean_)(id, o.e) : null, row;
      if (v && W) row = [v.date, '', '更換', v.items.join('、'), id, String(now), JSON.stringify(v)];
      else if (W && !o.e && i == null) row = [(/\d{4}-\d\d-\d\d/.exec(id) || [''])[0], '', '（已刪除）', '', id, String(now), ''];
      else if (v) row = [v.d, v.t, KINDS[v.k], text_(v), id, String(now), JSON.stringify(v)];
      else if (!o.e && i != null) row = [rows[i][0], rows[i][1], '（已刪除）', rows[i][3], id, String(now), ''];
      else return;
      if (i == null) { at[id] = rows.length; rows.push(row); }
      else { rows[i] = row; if (i < fresh) s.getRange(i + 2, 1, 1, HEAD.length).setValues([row]); }
    });
    if (rows.length > fresh) {
      if (s.getMaxRows() < rows.length + 1) s.insertRowsAfter(s.getMaxRows(), rows.length + 500 - s.getMaxRows());
      s.getRange(fresh + 2, 1, rows.length - fresh, HEAD.length).setNumberFormat('@').setValues(rows.slice(fresh));
    }
    var c = sheet_(W ? '飲水機設定' : '設定'), set = String(c.getRange(1, 2).getValue() || '');
    if (q.set && (W ? q.set.stock : Array.isArray(q.set.plans) && q.set.plans.length)) {
      set = JSON.stringify(q.set); if (set.length > 45000) throw new Error('settings too long');
      c.getRange(1, 1, 1, 2).setNumberFormat('@').setValues([['App 自動寫入，請不要改', set]]);
    }
    SpreadsheetApp.flush();
    var since = Number(q.since) || 0;
    return out_({ ok: true, now: now, set: set ? JSON.parse(set) : null, rows: rows.filter(function (r) { return Number(r[5]) >= since; }).map(function (r) {
      return { id: r[4], e: r[6] ? JSON.parse(r[6]) : null };
    }) });
  } catch (x) { return out_({ ok: false, err: 'server' }); }
  finally { lock.releaseLock(); }
}
function water_(id, e) {
  if (!/^\d{4}-\d\d-\d\d$/.test(e.date) || !Array.isArray(e.items) || !e.items.length) return null;
  return { date: e.date, items: e.items.slice(0, 9).map(function (x) { return String(x).replace(/^[=+\-@]+/, '').slice(0, 20); }) };
}
function clean_(id, e) { // 只收認得的欄位
  if (!KINDS[e.k] || !/^\d{4}-\d\d-\d\d$/.test(e.d) || !/^\d\d:\d\d$/.test(e.t)) return null;
  var o = { id: id, k: e.k, d: e.d, t: e.t };
  ['slot', 'name', 'unit', 'plan'].forEach(function (f) { if (e[f] != null) o[f] = String(e[f]).slice(0, 60); });
  ['v', 'lo', 'hr', 'dose'].forEach(function (f) { if (isFinite(e[f]) && e[f] !== null) o[f] = Number(e[f]); });
  return o;
}
function text_(e) {
  var t = e.k === 'med' ? e.name + ' ' + e.dose + ' ' + e.unit : e.k === 'bp' ? e.v + '/' + e.lo + (e.hr ? '，心跳 ' + e.hr : '') : e.v + (e.k === 'wt' ? ' kg' : ' cc');
  return /^[=+\-@]/.test(t) ? ' ' + t : t;
}
