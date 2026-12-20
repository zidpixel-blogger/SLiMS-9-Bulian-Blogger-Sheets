/*******************************************************
 * Cendekia Pustaka — Google Apps Script API v2
 * Logika mengacu SLiMS 9: sirkulasi, denda, reservasi,
 * tipe anggota, kunjungan, laporan, TKA.
 *
 * CARA PAKAI:
 * 1. Hapus semua tab lama di Spreadsheet (biblio, members, dst) agar header baru bersih.
 * 2. Tempel kode ini, jalankan setupSheets() sekali, lalu seedDemo() (opsional).
 * 3. Login admin awal: admin / admin123  (SEGERA GANTI di menu Pengguna).
 * 4. Deploy > Web app > Execute as: Me, Access: Anyone. Salin URL ke GAS_URL di XML.
 *******************************************************/

const SPREADSHEET_ID = ''; // kosongkan jika script bound ke Spreadsheet
const TZ = 'Asia/Jakarta';
const TOKEN_TTL = 21600; // 6 jam (maks CacheService)

const H = {
  biblio: ['id','title','author','subject','isbn','publisher','year','callnumber','cover','gmd','coll_type','language','location','edition','place','abstract','attachment','loan_count','created_at','updated_at'],
  items: ['item_code','biblio_id','coll_type','location','no_loan','created_at'],
  members: ['member_id','name','class','gender','member_type_id','email','phone','address','photo','password','expire_date','is_pending','created_at','last_login'],
  member_types: ['id','name','loan_limit','loan_periode','reserve_limit','reborrow_limit','fine_each_day','grace_periode','member_periode'],
  loans: ['loan_id','item_code','member_id','loan_date','due_date','renewed','return_date','is_return','created_at'],
  reserves: ['reserve_id','member_id','biblio_id','item_code','reserve_date'],
  fines: ['fines_id','fines_date','member_id','debet','credit','description'],
  visitors: ['visitor_id','member_id','member_name','institution','checkin_date'],
  librarians: ['id','name','position','email','photo','social'],
  users: ['username','password','realname','role','created_at','group_id'],
  groups: ['group_id','name','perms'],
  masters: ['id','type','name'],
  files: ['id','biblio_id','title','url','mime','created_at'],
  serials: ['id','biblio_id','period','date_start','date_end','notes'],
  stock_take: ['id','name','start_date','end_date','status','created_by'],
  stock_take_item: ['id','st_id','item_code','status','checked_at'],
  settings: ['key','value'],
  tka_questions: ['id','category','question','opt_a','opt_b','opt_c','opt_d','answer','explanation'],
  tka_results: ['id','member_id','name','category','score','total','date']
};

const SETTING_DEFAULTS = {
  library_name: 'Cendekia Pustaka',
  holiday_days: '0',          // hari libur mingguan: 0=Minggu ... 6=Sabtu (pisah koma)
  holidays: '',               // tanggal libur khusus yyyy-MM-dd (pisah koma)
  ignore_holiday_fine: '1',   // 1 = hari libur tidak dihitung denda
  visit_interval_min: '60',   // jeda minimal check-in ulang (menit)
  tka_count: '10',
  notify_days: '2',           // pengingat email H-n sebelum jatuh tempo
  admin_email: ''             // penerima rekap harian (selain email pustakawan)
};

/* ========================= SETUP ========================= */
function setupSheets() {
  var ss = getSS();
  Object.keys(H).forEach(function (name) {
    var s = ss.getSheetByName(name) || ss.insertSheet(name);
    var n = H[name].length;
    if (s.getMaxColumns() < n) s.insertColumnsAfter(s.getMaxColumns(), n - s.getMaxColumns());
    s.getRange(1, 1, s.getMaxRows(), n).setNumberFormat('@');
    s.getRange(1, 1, 1, n).setValues([H[name]]).setFontWeight('bold').setBackground('#e9ecef');
    s.setFrozenRows(1);
  });
  var users = rows('users');
  if (!users.length) {
    insert('users', { username: 'admin', password: hash('admin123'), realname: 'Administrator', role: 'admin', created_at: nowStr() });
  }
  if (!rows('groups').length) {
    insert('groups', { group_id: 1, name: 'Pustakawan', perms: JSON.stringify({ bibliography: 'w', membership: 'w', circulation: 'w', masters: 'w', reporting: 'w', tka: 'w', stocktake: 'w', system: '' }) });
    insert('groups', { group_id: 2, name: 'Petugas Sirkulasi', perms: JSON.stringify({ bibliography: 'r', membership: 'r', circulation: 'w', masters: '', reporting: 'r', tka: '', stocktake: '', system: '' }) });
  }
  if (!rows('member_types').length) {
    insert('member_types', { id: 1, name: 'Siswa', loan_limit: 3, loan_periode: 7, reserve_limit: 2, reborrow_limit: 1, fine_each_day: 500, grace_periode: 0, member_periode: 365 });
    insert('member_types', { id: 2, name: 'Guru', loan_limit: 5, loan_periode: 14, reserve_limit: 3, reborrow_limit: 2, fine_each_day: 500, grace_periode: 1, member_periode: 365 });
  }
  var st = rows('settings').map(function (r) { return r.key; });
  Object.keys(SETTING_DEFAULTS).forEach(function (k) {
    if (st.indexOf(k) < 0) insert('settings', { key: k, value: SETTING_DEFAULTS[k] });
  });
  return 'Sheets siap. Login awal admin / admin123';
}

function seedDemo() {
  var t = nowStr();
  if (!rows('biblio').length) {
    var b = [
      ['Laskar Pelangi', 'Andrea Hirata', 'Novel; Pendidikan', '9789793062792', 'Bentang Pustaka', 2005, '899.221 HIR l', 'Fiksi', 'id', 'Sastra'],
      ['Bumi Manusia', 'Pramoedya Ananta Toer', 'Novel; Sejarah', '9789799731234', 'Hasta Mitra', 1980, '899.221 PRA b', 'Fiksi', 'id', 'Sastra'],
      ['Pemrograman Web Dasar', 'Budi Raharjo', 'Komputer; Web', '9786020000011', 'Informatika', 2020, '005.2 RAH p', 'Buku Pelajaran', 'id', 'Ilmu Komputer'],
      ['Matematika Kelas X', 'Tim Kemendikbud', 'Matematika', '9786020000022', 'Kemendikbud', 2022, '510 TIM m', 'Buku Pelajaran', 'id', 'Ilmu Murni'],
      ['English Grammar in Use', 'Raymond Murphy', 'Bahasa Inggris', '9780521189064', 'Cambridge', 2012, '425 MUR e', 'Referensi', 'en', 'Bahasa']
    ];
    b.forEach(function (x, i) {
      var id = i + 1;
      insert('biblio', { id: id, title: x[0], author: x[1], subject: x[2], isbn: x[3], publisher: x[4], year: x[5], callnumber: x[6], cover: '', gmd: 'Text', coll_type: x[7], language: x[8], location: 'Perpustakaan', edition: '', place: '', abstract: '', attachment: '', loan_count: 0, created_at: t, updated_at: t });
      insert('items', { item_code: 'B' + ('000' + id).slice(-4) + '-1', biblio_id: id, coll_type: x[7], location: 'Perpustakaan', no_loan: 0, created_at: t });
      insert('items', { item_code: 'B' + ('000' + id).slice(-4) + '-2', biblio_id: id, coll_type: x[7], location: 'Perpustakaan', no_loan: 0, created_at: t });
    });
  }
  if (!rows('members').length) {
    insert('members', { member_id: 'M001', name: 'Contoh Siswa', class: 'XI RPL 1', gender: 'L', member_type_id: 1, email: '', phone: '', address: '', photo: '', password: hash('M001'), expire_date: addDays(today(), 365), is_pending: 0, created_at: t, last_login: '' });
  }
  if (!rows('librarians').length) {
    insert('librarians', { id: 1, name: 'Kepala Perpustakaan', position: 'Kepala Perpustakaan', email: 'perpus@sekolah.sch.id', photo: '', social: '' });
  }
  if (!rows('tka_questions').length) {
    [['Matematika', '2 + 3 x 4 = ...', '20', '14', '24', '9', 'B', 'Perkalian dikerjakan lebih dulu: 3x4=12, lalu 2+12=14.'],
     ['Matematika', 'Akar kuadrat dari 144 adalah ...', '10', '11', '12', '14', 'C', '12 x 12 = 144.'],
     ['Bahasa Indonesia', 'Antonim kata "rajin" adalah ...', 'Tekun', 'Malas', 'Giat', 'Ulet', 'B', 'Lawan kata rajin adalah malas.'],
     ['Bahasa Inggris', 'She ___ to school every day.', 'go', 'going', 'goes', 'gone', 'C', 'Subjek tunggal orang ketiga memakai goes.']
    ].forEach(function (q, i) {
      insert('tka_questions', { id: i + 1, category: q[0], question: q[1], opt_a: q[2], opt_b: q[3], opt_c: q[4], opt_d: q[5], answer: q[6], explanation: q[7] });
    });
  }
  return 'Data contoh dibuat. Anggota contoh: M001 / sandi M001';
}

/* ========================= ENTRY ========================= */
function doGet(e) { return handleRequest(e, false); }
function doPost(e) { return handleRequest(e, true); }

const POST_ONLY = ['login_admin', 'login_member', 'logout', 'visit', 'tka_submit'];
const WRITE = ['login_admin', 'login_member', 'visit', 'tka_submit', 'm_extend', 'm_reserve', 'm_cancel_reserve', 'm_password',
  'a_save', 'a_delete', 'a_checkout', 'a_return', 'a_extend', 'a_payfine', 'a_settings_save', 'a_password',
  'a_import', 'a_upload', 'a_masters_sync', 'a_notify', 'a_st_start', 'a_st_scan', 'a_st_finish'];

function handleRequest(e, isPost) {
  var lock = null;
  try {
    var p = {};
    var q = (e && e.parameter) || {};
    Object.keys(q).forEach(function (k) { p[k] = q[k]; });
    if (e && e.postData && e.postData.contents) {
      try { var b = JSON.parse(e.postData.contents); Object.keys(b).forEach(function (k) { p[k] = b[k]; }); } catch (x) {}
    }
    var action = String(p.action || '').toLowerCase();
    var needPost = POST_ONLY.indexOf(action) >= 0 || action.indexOf('a_') === 0 || action.indexOf('m_') === 0;
    if (needPost && !isPost) throw new Error('Aksi ini hanya lewat POST');
    if (WRITE.indexOf(action) >= 0) { lock = LockService.getScriptLock(); lock.waitLock(20000); }
    return json(route(action, p));
  } catch (err) {
    var msg = String(err && err.message || err);
    return json({ error: msg, auth: msg === 'AUTH' });
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (z) {} }
  }
}

function route(a, p) {
  switch (a) {
    case 'ping': return { ok: true, time: nowStr() };
    case 'biblio': return handleBiblio(p);
    case 'meta': return getMeta();
    case 'member': return { items: topReaders(8) };
    case 'librarian': return { items: rows('librarians').map(strip) };
    case 'settings': var s = getSettings(); return { settings: { library_name: s.library_name } };
    case 'stats': return publicStats();
    case 'visit': return doVisit(p);
    case 'tka_questions': return tkaQuestions(p);
    case 'tka_submit': return tkaSubmit(p);
    case 'tka_top': return tkaTop();
    case 'login_admin': return loginAdmin(p);
    case 'login_member': return loginMember(p);
    case 'logout': CacheService.getScriptCache().remove('s_' + p.token); return { ok: true };
    // member
    case 'm_profile': return memberProfile(need(p, 'member').id);
    case 'm_extend': var sm = need(p, 'member'); var ln = findOne('loans', 'loan_id', p.loan_id); if (!ln || ln.member_id !== sm.id) throw new Error('Data pinjaman tidak ditemukan'); return doExtend(p.loan_id);
    case 'm_reserve': return doReserve(need(p, 'member').id, p.biblio_id);
    case 'm_cancel_reserve': var sr = need(p, 'member'); var rv = findOne('reserves', 'reserve_id', p.reserve_id); if (!rv || rv.member_id !== sr.id) throw new Error('Reservasi tidak ditemukan'); remove('reserves', rv._row); return { ok: true };
    case 'm_password': return changePassword('members', 'member_id', need(p, 'member').id, p);
    // admin (hak akses per modul)
    case 'a_dashboard': auth(p, 'reporting', 'r'); return dashboard();
    case 'a_list': return adminList(p);
    case 'a_save': return adminSave(p);
    case 'a_delete': return adminDelete(p);
    case 'a_member_status': auth(p, 'circulation', 'r'); return memberStatus(p.member_id);
    case 'a_checkout': auth(p, 'circulation', 'w'); return doCheckout(p.member_id, p.codes || []);
    case 'a_return': auth(p, 'circulation', 'w'); return doReturn(p.item_code);
    case 'a_extend': auth(p, 'circulation', 'w'); return doExtend(p.loan_id);
    case 'a_payfine': auth(p, 'circulation', 'w'); return payFine(p);
    case 'a_overdue': auth(p, 'circulation', 'r'); return { items: overdueList() };
    case 'a_notify': auth(p, 'circulation', 'w'); return sendNotices(p.mode);
    case 'a_settings': auth(p, 'system', 'r'); return { settings: getSettings() };
    case 'a_settings_save': auth(p, 'system', 'w'); return saveSettings(p.settings || {});
    case 'a_password': var sa = need(p, 'admin'); return changePassword('users', 'username', sa.id, p);
    case 'a_export': return exportCsv(p);
    case 'a_import': return importRows(p);
    case 'a_bulk': return bulkRows(p);
    case 'a_upload': return uploadFile(p);
    case 'a_masters': need(p, 'admin'); return mastersMap();
    case 'a_masters_sync': auth(p, 'masters', 'w'); return syncMasters();
    case 'a_report': return report(p);
    case 'a_st_status': return stStatus(p);
    case 'a_st_start': return stStart(p);
    case 'a_st_scan': return stScan(p);
    case 'a_st_finish': return stFinish(p);
    default: throw new Error('Aksi tidak dikenal: ' + a);
  }
}

/* ========================= DB LAYER ========================= */
var _cache = {};
var _ss = null;
function getSS() {
  if (_ss) return _ss;
  _ss = SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  if (!_ss) throw new Error('SPREADSHEET_ID kosong dan script tidak terikat ke Spreadsheet.');
  return _ss;
}
function sheetOf(name) {
  var s = getSS().getSheetByName(name);
  if (!s) throw new Error('Sheet "' + name + '" belum ada. Jalankan setupSheets().');
  return s;
}
function rows(name) {
  if (_cache[name]) return _cache[name];
  var s = sheetOf(name), h = H[name], n = s.getLastRow(), out = [];
  if (n >= 2) {
    var v = s.getRange(2, 1, n - 1, h.length).getValues();
    v.forEach(function (r, i) {
      if (r.join('') === '') return;
      var o = { _row: i + 2 };
      h.forEach(function (k, c) {
        var x = r[c];
        if (x instanceof Date) x = Utilities.formatDate(x, TZ, 'yyyy-MM-dd');
        o[k] = (x === null || x === undefined) ? '' : String(x);
      });
      out.push(o);
    });
  }
  _cache[name] = out;
  return out;
}
function insert(name, obj) { insertMany(name, [obj]); }
function insertMany(name, objs) {
  if (!objs.length) return;
  var s = sheetOf(name), h = H[name], start = s.getLastRow() + 1;
  var vals = objs.map(function (o) { return h.map(function (k) { return o[k] === undefined ? '' : o[k]; }); });
  var end = start + vals.length - 1;
  if (s.getMaxRows() < end) s.insertRowsAfter(s.getMaxRows(), end - s.getMaxRows());
  var rg = s.getRange(start, 1, vals.length, h.length);
  rg.setNumberFormat('@'); rg.setValues(vals);
  delete _cache[name];
}
function updateRow(name, row, obj) {
  var h = H[name];
  sheetOf(name).getRange(row, 1, 1, h.length).setValues([h.map(function (k) { return obj[k] === undefined ? '' : obj[k]; })]);
  delete _cache[name];
}
function remove(name, row) { sheetOf(name).deleteRow(row); delete _cache[name]; }
function findOne(name, key, val) {
  val = String(val);
  var r = rows(name);
  for (var i = 0; i < r.length; i++) if (String(r[i][key]) === val) return r[i];
  return null;
}
function nextId(name, key) {
  var m = 0;
  rows(name).forEach(function (r) { var n = Number(r[key]); if (n > m) m = n; });
  return m + 1;
}
function strip(o) { var c = {}; Object.keys(o).forEach(function (k) { if (k !== '_row' && k !== 'password') c[k] = o[k]; }); return c; }
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ========================= UTIL ========================= */
function today() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function nowStr() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function utc(d) { var p = String(d).substr(0, 10).split('-'); return Date.UTC(+p[0], +p[1] - 1, +p[2]); }
function addDays(d, n) { return new Date(utc(d) + n * 86400000).toISOString().slice(0, 10); }
function diffDays(a, b) { return Math.round((utc(a) - utc(b)) / 86400000); }
function dow(d) { return new Date(utc(d)).getUTCDay(); }
function num(x, def) { var n = Number(x); return isNaN(n) ? (def || 0) : n; }

function getSettings() {
  if (_cache._settings) return _cache._settings;
  var s = {};
  Object.keys(SETTING_DEFAULTS).forEach(function (k) { s[k] = SETTING_DEFAULTS[k]; });
  rows('settings').forEach(function (r) { s[r.key] = r.value; });
  _cache._settings = s;
  return s;
}
function saveSettings(obj) {
  Object.keys(SETTING_DEFAULTS).forEach(function (k) {
    if (obj[k] === undefined) return;
    var r = findOne('settings', 'key', k);
    if (r) updateRow('settings', r._row, { key: k, value: String(obj[k]) });
    else insert('settings', { key: k, value: String(obj[k]) });
  });
  delete _cache._settings;
  return { ok: true, settings: getSettings() };
}
function isHoliday(d) {
  var s = getSettings();
  var days = String(s.holiday_days).split(',').map(function (x) { return x.trim(); }).filter(String);
  if (days.indexOf(String(dow(d))) >= 0) return true;
  var hs = String(s.holidays).split(',').map(function (x) { return x.trim(); });
  return hs.indexOf(d) >= 0;
}
function nextWorkday(d) { var n = 0; while (isHoliday(d) && n++ < 60) d = addDays(d, 1); return d; }
function countHolidays(from, to) {
  var c = 0, d = addDays(from, 1), n = 0;
  while (d <= to && n++ < 400) { if (isHoliday(d)) c++; d = addDays(d, 1); }
  return c;
}

/* ========================= AUTH ========================= */
function salt() {
  var pr = PropertiesService.getScriptProperties(), s = pr.getProperty('SALT');
  if (!s) { s = Utilities.getUuid(); pr.setProperty('SALT', s); }
  return s;
}
function hash(pw) {
  var d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt() + String(pw), Utilities.Charset.UTF_8);
  return d.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}
function newSession(data) {
  var t = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  CacheService.getScriptCache().put('s_' + t, JSON.stringify(data), TOKEN_TTL);
  return t;
}
function getSession(t) {
  if (!t) return null;
  var v = CacheService.getScriptCache().get('s_' + t);
  return v ? JSON.parse(v) : null;
}
function need(p, type) {
  var s = getSession(p.token);
  if (!s || (type && s.type !== type)) throw new Error('AUTH');
  return s;
}
function adminOnly(s) { if (s.role !== 'admin') throw new Error('Hanya admin yang boleh melakukan ini'); }
function throttle(key) {
  var c = CacheService.getScriptCache(), k = 'f_' + key, n = Number(c.get(k) || 0);
  if (n >= 5) throw new Error('Terlalu banyak percobaan. Coba lagi 10 menit lagi.');
  return function fail() { c.put(k, String(n + 1), 600); };
}
function loginAdmin(p) {
  var u = String(p.username || '').trim();
  var fail = throttle('a_' + u);
  var r = findOne('users', 'username', u);
  if (!r || r.password !== hash(p.password || '')) { fail(); throw new Error('Nama pengguna atau kata sandi salah'); }
  var sess = { type: 'admin', id: r.username, role: r.role, name: r.realname, group: r.group_id };
  return { token: newSession(sess), name: r.realname, role: r.role, perms: permsOf(sess) };
}
function loginMember(p) {
  var id = String(p.member_id || '').trim();
  var fail = throttle('m_' + id);
  var m = findOne('members', 'member_id', id);
  if (!m || !m.password || m.password !== hash(p.password || '')) { fail(); throw new Error('ID anggota atau kata sandi salah'); }
  m.last_login = nowStr(); updateRow('members', m._row, m);
  return { token: newSession({ type: 'member', id: m.member_id, name: m.name }), name: m.name };
}
function changePassword(sheet, key, id, p) {
  var r = findOne(sheet, key, id);
  if (!r || r.password !== hash(p.old_password || '')) throw new Error('Kata sandi lama salah');
  if (String(p.new_password || '').length < 6) throw new Error('Kata sandi baru minimal 6 karakter');
  r.password = hash(p.new_password); updateRow(sheet, r._row, r);
  return { ok: true };
}

/* ========================= KATALOG ========================= */
function loanState() {
  var onloan = {};
  rows('loans').forEach(function (l) { if (l.is_return !== '1') onloan[l.item_code] = l; });
  return onloan;
}
function biblioIndex() {
  var onloan = loanState(), st = {};
  rows('items').forEach(function (it) {
    var s = st[it.biblio_id] || (st[it.biblio_id] = { total: 0, onloan: 0, avail: 0 });
    s.total++;
    if (onloan[it.item_code]) s.onloan++;
    else if (it.no_loan !== '1') s.avail++;
  });
  return st;
}
function decorate(b, st) {
  var s = st[b.id] || { total: 0, onloan: 0, avail: 0 };
  var o = strip(b);
  o.stock = s.total; o.available_count = s.avail;
  o.availability = s.avail > 0 ? 'available' : 'onloan';
  return o;
}
function handleBiblio(p) {
  var mode = String(p.mode || 'search').toLowerCase();
  var st = biblioIndex(), all = rows('biblio');
  if (mode === 'detail') {
    var b = findOne('biblio', 'id', p.id);
    if (!b) return { item: null };
    var onloan = loanState();
    var d = decorate(b, st);
    d.items = rows('items').filter(function (i) { return i.biblio_id === b.id; }).map(function (i) {
      var ln = onloan[i.item_code];
      return { item_code: i.item_code, location: i.location, coll_type: i.coll_type, status: i.no_loan === '1' ? 'Tidak dipinjamkan' : (ln ? 'Dipinjam (kembali ' + ln.due_date + ')' : 'Tersedia') };
    });
    d.files = rows('files').filter(function (f) { return f.biblio_id === b.id; }).map(strip);
    d.serials = rows('serials').filter(function (f) { return f.biblio_id === b.id; }).map(strip);
    return { item: d };
  }
  if (mode === 'popular') {
    var pop = all.slice().sort(function (a, b) { return num(b.loan_count) - num(a.loan_count); }).slice(0, 8);
    return { items: pop.map(function (x) { return decorate(x, st); }) };
  }
  if (mode === 'latest') {
    var lat = all.slice().sort(function (a, b) { return String(b.updated_at || b.created_at).localeCompare(String(a.updated_at || a.created_at)); }).slice(0, 8);
    return { items: lat.map(function (x) { return decorate(x, st); }) };
  }
  // search
  var q = String(p.q || '').toLowerCase().trim();
  var list = all.filter(function (r) {
    if (q) {
      var hay = [r.title, r.author, r.subject, r.isbn, r.publisher, r.callnumber, r.gmd, r.coll_type].join(' ').toLowerCase();
      if (q.split(/\s+/).some(function (w) { return hay.indexOf(w) < 0; })) return false;
    }
    var y = num(r.year);
    if (p.year_from && y && y < num(p.year_from)) return false;
    if (p.year_to && y && y > num(p.year_to)) return false;
    if (p.availability === '1' && !(st[r.id] && st[r.id].avail > 0)) return false;
    if (!inList(p.colltype, r.coll_type) || !inList(p.location, r.location) || !inList(p.lang, r.language)) return false;
    if (p.attachment) {
      var att = String(r.attachment).toLowerCase();
      if (!String(p.attachment).split(',').some(function (a) { return att.indexOf(a) >= 0; })) return false;
    }
    return true;
  });
  var sort = String(p.sort || 'most-relevant');
  var cmp = {
    'recently-added': function (a, b) { return String(b.created_at).localeCompare(String(a.created_at)); },
    'last-update': function (a, b) { return String(b.updated_at).localeCompare(String(a.updated_at)); },
    'most-loaned': function (a, b) { return num(b.loan_count) - num(a.loan_count); },
    'publish-year-newest': function (a, b) { return num(b.year) - num(a.year); },
    'publish-year-oldest': function (a, b) { return num(a.year) - num(b.year); },
    'title-asc': function (a, b) { return a.title.localeCompare(b.title); },
    'title-desc': function (a, b) { return b.title.localeCompare(a.title); }
  }[sort];
  if (cmp) list.sort(cmp);
  else if (q) list.sort(function (a, b) { return rel(b, q) - rel(a, q); });
  var per = Math.min(num(p.per_page, 12) || 12, 48), page = Math.max(1, num(p.page, 1));
  var total = list.length;
  return { items: list.slice((page - 1) * per, page * per).map(function (x) { return decorate(x, st); }), total: total, page: page, pages: Math.max(1, Math.ceil(total / per)) };
}
function inList(csv, v) { if (!csv) return true; return String(csv).split(',').indexOf(String(v)) >= 0; }
function rel(r, q) { var t = r.title.toLowerCase(); return (t === q ? 100 : 0) + (t.indexOf(q) >= 0 ? 10 : 0) + (String(r.author).toLowerCase().indexOf(q) >= 0 ? 3 : 0); }
function getMeta() {
  var u = function (k) { var m = {}; rows('biblio').forEach(function (r) { if (r[k]) m[r[k]] = 1; }); return Object.keys(m).sort(); };
  var ys = rows('biblio').map(function (r) { return num(r.year); }).filter(Boolean);
  return { coll_types: u('coll_type'), locations: u('location'), languages: u('language'),
    year_min: ys.length ? Math.min.apply(null, ys) : 1990, year_max: ys.length ? Math.max.apply(null, ys) : new Date().getFullYear() };
}
function topReaders(limit) {
  var yr = today().slice(0, 4), cnt = {};
  rows('loans').forEach(function (l) { if (String(l.loan_date).slice(0, 4) === yr) cnt[l.member_id] = (cnt[l.member_id] || 0) + 1; });
  return Object.keys(cnt).map(function (id) {
    var m = findOne('members', 'member_id', id);
    return m ? { id: id, name: m.name, class: m.class, photo: m.photo, points: cnt[id] } : null;
  }).filter(Boolean).sort(function (a, b) { return b.points - a.points; }).slice(0, limit);
}
function publicStats() {
  return { titles: rows('biblio').length, items: rows('items').length, members: rows('members').length, loans: rows('loans').length };
}

/* ========================= SIRKULASI ========================= */
function typeOf(m) {
  return findOne('member_types', 'id', m.member_type_id) || { name: '-', loan_limit: 2, loan_periode: 7, reserve_limit: 0, reborrow_limit: 0, fine_each_day: 0, grace_periode: 0, member_periode: 365 };
}
function activeLoansOf(id) { return rows('loans').filter(function (l) { return l.member_id === id && l.is_return !== '1'; }); }
function dueFor(m, mt) {
  var due = nextWorkday(addDays(today(), num(mt.loan_periode, 7)));
  if (m.expire_date && due > m.expire_date) due = m.expire_date;
  return due;
}
function checkMember(m) {
  if (!m) throw new Error('Anggota tidak ditemukan');
  if (m.expire_date && m.expire_date < today()) throw new Error('Keanggotaan sudah kedaluwarsa (' + m.expire_date + ')');
  if (m.is_pending === '1') throw new Error('Keanggotaan sedang ditangguhkan');
}
function fineBalance(id) {
  var d = 0, c = 0;
  rows('fines').forEach(function (f) { if (f.member_id === id) { d += num(f.debet); c += num(f.credit); } });
  return d - c;
}
function memberStatus(id) {
  var m = findOne('members', 'member_id', String(id || '').trim());
  if (!m) throw new Error('Anggota tidak ditemukan');
  var mt = typeOf(m), t = today();
  var expired = !!(m.expire_date && m.expire_date < t);
  return { member: strip(m), type: mt, expired: expired, pending: m.is_pending === '1',
    loans: activeLoansOf(m.member_id).map(decorateLoan), balance: fineBalance(m.member_id) };
}
function decorateLoan(l) {
  var it = findOne('items', 'item_code', l.item_code), b = it ? findOne('biblio', 'id', it.biblio_id) : null;
  var m = findOne('members', 'member_id', l.member_id), o = strip(l);
  o.title = b ? b.title : '(dihapus)'; o.biblio_id = it ? it.biblio_id : '';
  o.member_name = m ? m.name : '(dihapus)';
  var end = l.is_return === '1' ? l.return_date : today();
  o.overdue_days = Math.max(0, diffDays(end, l.due_date));
  if (m && o.overdue_days > 0 && l.is_return !== '1') o.est_fine = calcFine(l, typeOf(m), today()).value;
  return o;
}
function calcFine(loan, mt, ret) {
  var od = diffDays(ret, loan.due_date);
  if (od < 1) return { days: 0, value: 0 };
  var days = od;
  if (getSettings().ignore_holiday_fine === '1') days -= countHolidays(loan.due_date, ret);
  if (days < 1) return { days: 0, value: 0 };
  var g = num(mt.grace_periode);
  if (g && ret <= addDays(loan.due_date, g)) return { days: od, value: 0, grace: true };
  return { days: days, value: days * num(mt.fine_each_day) };
}
function reservedByOther(itemCode, memberId) {
  var rs = rows('reserves').filter(function (r) { return r.item_code === itemCode; })
    .sort(function (a, b) { return String(a.reserve_date).localeCompare(String(b.reserve_date)); });
  return rs.length && rs[0].member_id !== memberId ? rs[0] : null;
}
function doCheckout(memberId, codes) {
  if (typeof codes === 'string') codes = codes.split(/[\s,]+/);
  var m = findOne('members', 'member_id', String(memberId || '').trim());
  checkMember(m);
  var mt = typeOf(m), count = activeLoansOf(m.member_id).length, results = [];
  codes.forEach(function (c) {
    c = String(c).trim(); if (!c) return;
    try {
      var it = findOne('items', 'item_code', c);
      if (!it) throw new Error('Eksemplar tidak ditemukan');
      if (it.no_loan === '1') throw new Error('Eksemplar tidak boleh dipinjamkan');
      if (loanState()[c]) throw new Error('Eksemplar sedang dipinjam');
      if (reservedByOther(c, m.member_id)) throw new Error('Eksemplar dipesan anggota lain');
      if (count >= num(mt.loan_limit)) throw new Error('Batas pinjam tercapai (' + mt.loan_limit + ')');
      var b = findOne('biblio', 'id', it.biblio_id);
      var due = dueFor(m, mt);
      insert('loans', { loan_id: nextId('loans', 'loan_id'), item_code: c, member_id: m.member_id, loan_date: today(), due_date: due, renewed: 0, return_date: '', is_return: 0, created_at: nowStr() });
      delete _cache.loans;
      if (b) { b.loan_count = num(b.loan_count) + 1; updateRow('biblio', b._row, b); }
      var rv = rows('reserves').filter(function (r) { return r.member_id === m.member_id && (r.item_code === c || r.biblio_id === it.biblio_id); })[0];
      if (rv) remove('reserves', rv._row);
      count++;
      results.push({ item_code: c, ok: true, title: b ? b.title : '', due_date: due });
    } catch (e) { results.push({ item_code: c, ok: false, msg: e.message }); }
  });
  return { results: results, member: m.name };
}
function doReturn(code) {
  code = String(code || '').trim();
  var l = rows('loans').filter(function (x) { return x.item_code === code && x.is_return !== '1'; })[0];
  if (!l) throw new Error('Tidak ada pinjaman aktif untuk eksemplar ini');
  var m = findOne('members', 'member_id', l.member_id), mt = m ? typeOf(m) : typeOf({});
  var f = calcFine(l, mt, today());
  if (f.value > 0) insert('fines', { fines_id: nextId('fines', 'fines_id'), fines_date: today(), member_id: l.member_id, debet: f.value, credit: 0, description: 'Denda keterlambatan ' + code + ' (' + f.days + ' hari)' });
  l.is_return = 1; l.return_date = today(); updateRow('loans', l._row, l);
  var it = findOne('items', 'item_code', code), b = it ? findOne('biblio', 'id', it.biblio_id) : null;
  var rv = rows('reserves').filter(function (r) { return r.item_code === code && r.member_id !== l.member_id; })[0];
  return { ok: true, item_code: code, title: b ? b.title : '', member: m ? m.name : l.member_id, fine: f.value, overdue_days: f.days, grace: !!f.grace, reserved_by: rv ? rv.member_id : null };
}
function doExtend(loanId) {
  var l = findOne('loans', 'loan_id', loanId);
  if (!l || l.is_return === '1') throw new Error('Pinjaman aktif tidak ditemukan');
  var m = findOne('members', 'member_id', l.member_id);
  checkMember(m);
  var mt = typeOf(m);
  if (num(l.renewed) >= num(mt.reborrow_limit)) throw new Error('Batas perpanjangan tercapai (' + mt.reborrow_limit + 'x)');
  if (reservedByOther(l.item_code, m.member_id)) throw new Error('Eksemplar dipesan anggota lain, tidak bisa diperpanjang');
  var f = calcFine(l, mt, today());
  if (f.value > 0) insert('fines', { fines_id: nextId('fines', 'fines_id'), fines_date: today(), member_id: m.member_id, debet: f.value, credit: 0, description: 'Denda keterlambatan ' + l.item_code + ' (' + f.days + ' hari)' });
  l.due_date = dueFor(m, mt); l.renewed = num(l.renewed) + 1;
  updateRow('loans', l._row, l);
  return { ok: true, due_date: l.due_date, renewed: l.renewed, fine: f.value };
}
function doReserve(memberId, biblioId) {
  var m = findOne('members', 'member_id', memberId); checkMember(m);
  var mt = typeOf(m);
  if (num(mt.reserve_limit) < 1) throw new Error('Tipe keanggotaan Anda tidak boleh reservasi');
  var mine = rows('reserves').filter(function (r) { return r.member_id === memberId; });
  if (mine.length >= num(mt.reserve_limit)) throw new Error('Batas reservasi tercapai (' + mt.reserve_limit + ')');
  if (mine.some(function (r) { return r.biblio_id === String(biblioId); })) throw new Error('Anda sudah mereservasi buku ini');
  var items = rows('items').filter(function (i) { return i.biblio_id === String(biblioId); });
  if (!items.length) throw new Error('Buku belum punya eksemplar');
  var onloan = loanState();
  if (items.some(function (i) { return i.no_loan !== '1' && !onloan[i.item_code]; })) throw new Error('Eksemplar tersedia di rak, silakan pinjam langsung');
  if (activeLoansOf(memberId).some(function (l) { var it = findOne('items', 'item_code', l.item_code); return it && it.biblio_id === String(biblioId); })) throw new Error('Anda sedang meminjam buku ini');
  var target = items.filter(function (i) { return onloan[i.item_code]; }).sort(function (a, b) { return onloan[a.item_code].due_date.localeCompare(onloan[b.item_code].due_date); })[0];
  if (!target) throw new Error('Tidak ada eksemplar yang bisa direservasi');
  insert('reserves', { reserve_id: nextId('reserves', 'reserve_id'), member_id: memberId, biblio_id: biblioId, item_code: target.item_code, reserve_date: nowStr() });
  return { ok: true, item_code: target.item_code, due_date: onloan[target.item_code].due_date };
}
function payFine(p) {
  var m = findOne('members', 'member_id', p.member_id); if (!m) throw new Error('Anggota tidak ditemukan');
  var amt = num(p.amount); if (amt <= 0) throw new Error('Jumlah tidak valid');
  insert('fines', { fines_id: nextId('fines', 'fines_id'), fines_date: today(), member_id: m.member_id, debet: 0, credit: amt, description: p.description || 'Pembayaran denda' });
  return { ok: true, balance: fineBalance(m.member_id) };
}
function overdueList() {
  var t = today();
  return rows('loans').filter(function (l) { return l.is_return !== '1' && l.due_date < t; }).map(decorateLoan)
    .sort(function (a, b) { return b.overdue_days - a.overdue_days; });
}
function memberProfile(id) {
  var m = findOne('members', 'member_id', id); if (!m) throw new Error('AUTH');
  var mt = typeOf(m), loans = rows('loans').filter(function (l) { return l.member_id === id; }).map(decorateLoan);
  var res = rows('reserves').filter(function (r) { return r.member_id === id; }).map(function (r) {
    var b = findOne('biblio', 'id', r.biblio_id); var o = strip(r); o.title = b ? b.title : ''; return o;
  });
  return { member: strip(m), type: mt, expired: !!(m.expire_date && m.expire_date < today()),
    active: loans.filter(function (l) { return l.is_return !== '1'; }),
    history: loans.filter(function (l) { return l.is_return === '1'; }).reverse().slice(0, 50),
    reserves: res, balance: fineBalance(id),
    fines: rows('fines').filter(function (f) { return f.member_id === id; }).reverse().slice(0, 30).map(strip),
    tka: rows('tka_results').filter(function (r) { return r.member_id === id; }).reverse().slice(0, 10).map(strip) };
}

/* ========================= KUNJUNGAN ========================= */
function doVisit(p) {
  var id = String(p.member_id || '').trim(), name, inst = String(p.institution || '').trim().slice(0, 100);
  if (id) {
    var m = findOne('members', 'member_id', id);
    if (!m) throw new Error('ID anggota tidak ditemukan');
    if (m.expire_date && m.expire_date < today()) throw new Error('Keanggotaan sudah kedaluwarsa');
    name = m.name; inst = m.class;
  } else {
    name = String(p.name || '').trim().slice(0, 100);
    if (!name) throw new Error('Isi ID anggota atau nama');
    id = '';
  }
  var lim = Date.now() - num(getSettings().visit_interval_min, 60) * 60000;
  var dup = rows('visitors').some(function (v) { return v.member_name === name && v.member_id === id && new Date(String(v.checkin_date).replace(' ', 'T') + '+07:00').getTime() > lim; });
  if (dup) return { ok: true, name: name, repeated: true };
  insert('visitors', { visitor_id: nextId('visitors', 'visitor_id'), member_id: id, member_name: name, institution: inst, checkin_date: nowStr() });
  return { ok: true, name: name };
}

/* ========================= TKA ========================= */
function shuffle(a) { for (var i = a.length - 1; i > 0; i--) { var j = Math.floor(Math.random() * (i + 1)); var t = a[i]; a[i] = a[j]; a[j] = t; } return a; }
function tkaQuestions(p) {
  var all = rows('tka_questions');
  var cats = {}; all.forEach(function (q) { cats[q.category] = 1; });
  var list = all.filter(function (q) { return !p.category || q.category === p.category; });
  var n = Math.min(num(p.count, num(getSettings().tka_count, 10)), list.length);
  var qs = shuffle(list.slice()).slice(0, n).map(function (q) { return { id: q.id, category: q.category, question: q.question, options: { A: q.opt_a, B: q.opt_b, C: q.opt_c, D: q.opt_d } }; });
  return { categories: Object.keys(cats), questions: qs };
}
function tkaSubmit(p) {
  var ans = p.answers || {}, ids = Object.keys(ans), correct = 0, review = [];
  if (!ids.length) throw new Error('Belum ada jawaban');
  ids.forEach(function (id) {
    var q = findOne('tka_questions', 'id', id); if (!q) return;
    var ok = String(ans[id]).toUpperCase() === q.answer.toUpperCase();
    if (ok) correct++;
    review.push({ id: id, question: q.question, your: ans[id], answer: q.answer, ok: ok, explanation: q.explanation });
  });
  var total = review.length, score = total ? Math.round(correct / total * 100) : 0;
  var s = getSession(p.token), mid = '', name = String(p.name || 'Tamu').slice(0, 60);
  if (s && s.type === 'member') { mid = s.id; name = s.name; }
  insert('tka_results', { id: nextId('tka_results', 'id'), member_id: mid, name: name, category: p.category || 'Semua', score: score, total: total, date: nowStr() });
  return { score: score, correct: correct, total: total, review: review };
}
function tkaTop() {
  var best = {};
  rows('tka_results').forEach(function (r) {
    var k = r.member_id || ('g:' + r.name);
    if (!best[k] || num(r.score) > num(best[k].score)) best[k] = r;
  });
  return { items: Object.keys(best).map(function (k) { var r = best[k]; return { name: r.name, score: num(r.score), category: r.category, date: r.date }; })
    .sort(function (a, b) { return b.score - a.score; }).slice(0, 10) };
}

/* ========================= ADMIN: DASHBOARD ========================= */
function dashboard() {
  var t = today(), loans = rows('loans'), vis = rows('visitors'), days = [];
  for (var i = 6; i >= 0; i--) {
    var d = addDays(t, -i);
    days.push({ date: d,
      loans: loans.filter(function (l) { return l.loan_date === d; }).length,
      returns: loans.filter(function (l) { return l.return_date === d; }).length,
      visitors: vis.filter(function (v) { return String(v.checkin_date).slice(0, 10) === d; }).length });
  }
  var active = loans.filter(function (l) { return l.is_return !== '1'; });
  var f = 0; rows('fines').forEach(function (x) { f += num(x.debet) - num(x.credit); });
  var top = rows('biblio').slice().sort(function (a, b) { return num(b.loan_count) - num(a.loan_count); }).slice(0, 5)
    .map(function (b) { return { title: b.title, loan_count: num(b.loan_count) }; });
  return { totals: { titles: rows('biblio').length, items: rows('items').length, members: rows('members').length,
      active_loans: active.length, overdue: active.filter(function (l) { return l.due_date < t; }).length,
      loans_today: days[6].loans, returns_today: days[6].returns, visitors_today: days[6].visitors,
      fines_outstanding: f, reserves: rows('reserves').length },
    days: days, top_titles: top, recent: loans.slice(-8).reverse().map(decorateLoan) };
}

/* ========================= HAK AKSES PER MODUL ========================= */
const MODS = ['bibliography', 'membership', 'circulation', 'masters', 'reporting', 'tka', 'stocktake', 'system'];
function permsOf(s) {
  if (s.role === 'admin') { var o = {}; MODS.forEach(function (m) { o[m] = 'w'; }); return o; }
  var g = findOne('groups', 'group_id', s.group || '');
  try { return g ? JSON.parse(g.perms || '{}') : {}; } catch (e) { return {}; }
}
function auth(p, mod, lvl) {
  var s = need(p, 'admin');
  if (!mod) return s;
  var l = permsOf(s)[mod];
  if (l === 'w' || (lvl !== 'w' && l === 'r')) return s;
  throw new Error('Anda tidak punya akses ' + (lvl === 'w' ? 'ubah' : 'baca') + ' ke modul "' + mod + '"');
}
function anyWrite(s) { var pm = permsOf(s); return MODS.some(function (m) { return pm[m] === 'w'; }); }

/* ========================= MASTER FILE ========================= */
const MASTER_TYPES = { author: 'Pengarang', publisher: 'Penerbit', subject: 'Subjek', gmd: 'GMD', coll_type: 'Jenis Koleksi', location: 'Lokasi', language: 'Bahasa', place: 'Tempat Terbit' };
function mastersMap() {
  var m = {}; Object.keys(MASTER_TYPES).forEach(function (k) { m[k] = []; });
  rows('masters').forEach(function (r) { if (m[r.type]) m[r.type].push(r.name); });
  Object.keys(m).forEach(function (k) { m[k].sort(); });
  return { masters: m, types: MASTER_TYPES };
}
function biblioMasterValues(b) {
  var out = [];
  String(b.author || '').split(';').forEach(function (x) { out.push(['author', x]); });
  String(b.subject || '').split(';').forEach(function (x) { out.push(['subject', x]); });
  ['publisher', 'gmd', 'coll_type', 'location', 'language', 'place'].forEach(function (k) { out.push([k, b[k]]); });
  return out;
}
function syncMasters() {
  var have = {}; rows('masters').forEach(function (r) { have[r.type + '|' + r.name.toLowerCase()] = 1; });
  var add = [], id = nextId('masters', 'id');
  rows('biblio').forEach(function (b) {
    biblioMasterValues(b).forEach(function (kv) {
      var n = String(kv[1] || '').trim(); if (!n) return;
      var key = kv[0] + '|' + n.toLowerCase();
      if (!have[key]) { have[key] = 1; add.push({ id: id++, type: kv[0], name: n }); }
    });
  });
  insertMany('masters', add);
  return { added: add.length };
}

/* ========================= ADMIN: CRUD GENERIK ========================= */
const TABLES = {
  biblio:        { mod: 'bibliography', key: 'id', auto: true, req: ['title'], search: ['title', 'author', 'isbn', 'subject'], rev: true, ts: true },
  items:         { mod: 'bibliography', key: 'item_code', req: ['item_code', 'biblio_id'], search: ['item_code', 'biblio_id', 'location'] },
  serials:       { mod: 'bibliography', key: 'id', auto: true, req: ['biblio_id', 'period'], search: ['period', 'biblio_id'], rev: true },
  files:         { mod: 'bibliography', key: 'id', auto: true, req: ['biblio_id', 'url'], search: ['title', 'biblio_id'], rev: true },
  members:       { mod: 'membership', key: 'member_id', req: ['member_id', 'name'], search: ['member_id', 'name', 'class'], hash: true },
  member_types:  { mod: 'membership', key: 'id', auto: true, req: ['name'], search: ['name'] },
  librarians:    { mod: 'masters', key: 'id', auto: true, req: ['name'], search: ['name'] },
  masters:       { mod: 'masters', key: 'id', auto: true, req: ['type', 'name'], search: ['name', 'type'] },
  tka_questions: { mod: 'tka', key: 'id', auto: true, req: ['question', 'opt_a', 'opt_b', 'answer'], search: ['question', 'category'] },
  users:         { mod: 'system', key: 'username', req: ['username', 'realname'], search: ['username'], hash: true },
  groups:        { mod: 'system', key: 'group_id', auto: true, req: ['name'], search: ['name'] },
  loans:         { mod: 'circulation', key: 'loan_id', readonly: true, rev: true, search: ['item_code', 'member_id'], decorate: true },
  reserves:      { mod: 'circulation', key: 'reserve_id', search: ['member_id', 'item_code'], rev: true, noSave: true },
  fines:         { mod: 'circulation', key: 'fines_id', search: ['member_id', 'description'], rev: true, noSave: true },
  visitors:      { mod: 'reporting', key: 'visitor_id', search: ['member_name', 'institution'], rev: true, noSave: true },
  tka_results:   { mod: 'reporting', key: 'id', search: ['name', 'category'], rev: true, noSave: true }
};
function tcfg(p, lvl) {
  var c = TABLES[p.table]; if (!c) throw new Error('Tabel tidak dikenal');
  return { c: c, s: auth(p, c.mod, lvl) };
}
function adminList(p) {
  var c = tcfg(p, 'r').c, name = p.table, q = String(p.q || '').toLowerCase().trim();
  var list = rows(name).slice();
  if (name === 'loans') {
    var t = today();
    if (p.filter === 'active') list = list.filter(function (l) { return l.is_return !== '1'; });
    if (p.filter === 'overdue') list = list.filter(function (l) { return l.is_return !== '1' && l.due_date < t; });
    if (p.filter === 'returned') list = list.filter(function (l) { return l.is_return === '1'; });
  }
  if (name === 'masters' && p.filter) list = list.filter(function (r) { return r.type === p.filter; });
  if (q) list = list.filter(function (r) { return c.search.some(function (k) { return String(r[k]).toLowerCase().indexOf(q) >= 0; }); });
  if (c.rev) list.reverse();
  var per = 15, page = Math.max(1, num(p.page, 1)), total = list.length;
  var st = name === 'biblio' ? biblioIndex() : null, ol = name === 'items' ? loanState() : null;
  var out = list.slice((page - 1) * per, page * per).map(function (r) {
    if (c.decorate) return decorateLoan(r);
    var o = strip(r);
    if (st) { var s = st[r.id] || { total: 0, avail: 0 }; o.stock = s.total; o.avail = s.avail; }
    if (name === 'items') { var b = findOne('biblio', 'id', r.biblio_id); o.title = b ? b.title : '(dihapus)'; o.on_loan = ol[r.item_code] ? 1 : 0; }
    if (name === 'members') { var mt = findOne('member_types', 'id', r.member_type_id); o.type_name = mt ? mt.name : '-'; o.balance = fineBalance(r.member_id); }
    if (name === 'reserves') { var bb = findOne('biblio', 'id', r.biblio_id); o.title = bb ? bb.title : ''; }
    if (name === 'serials' || name === 'files') { var b2 = findOne('biblio', 'id', r.biblio_id); o.title_biblio = b2 ? b2.title : '(dihapus)'; }
    return o;
  });
  return { items: out, total: total, page: page, pages: Math.max(1, Math.ceil(total / per)) };
}
function adminSave(p) {
  var tc = tcfg(p, 'w'), c = tc.c, s = tc.s, name = p.table, d = p.data || {};
  if (c.readonly || c.noSave) throw new Error('Tabel ini tidak bisa diubah manual');
  var isNew = !!p.is_new, rec = {};
  (c.req || []).forEach(function (k) { if (c.auto && k === c.key) return; if (!String(d[k] === undefined ? '' : d[k]).trim()) throw new Error('Kolom "' + k + '" wajib diisi'); });
  H[name].forEach(function (k) { if (d[k] !== undefined) rec[k] = String(d[k]).trim(); });
  var ex = null;
  if (isNew) {
    if (c.auto) rec[c.key] = nextId(name, c.key);
    else if (findOne(name, c.key, rec[c.key])) throw new Error('Kunci "' + rec[c.key] + '" sudah dipakai');
  } else {
    ex = findOne(name, c.key, d[c.key]); if (!ex) throw new Error('Data tidak ditemukan');
    rec[c.key] = ex[c.key];
  }
  if (name === 'items') {
    if (!findOne('biblio', 'id', rec.biblio_id)) throw new Error('ID bibliografi tidak ada');
    if (!rec.coll_type || !rec.location) { var bb = findOne('biblio', 'id', rec.biblio_id); rec.coll_type = rec.coll_type || bb.coll_type; rec.location = rec.location || bb.location; }
    rec.no_loan = rec.no_loan === '1' ? 1 : 0;
  }
  if (name === 'serials' || name === 'files') {
    if (!findOne('biblio', 'id', rec.biblio_id)) throw new Error('ID bibliografi tidak ada');
  }
  if (name === 'files' && isNew) {
    var bf = findOne('biblio', 'id', rec.biblio_id), mm = String(rec.mime || ''), tp = /pdf/.test(mm) ? 'pdf' : /^audio/.test(mm) ? 'audio' : /^video/.test(mm) ? 'video' : '';
    if (tp) { var at = String(bf.attachment || '').split(',').map(function (x) { return x.trim(); }).filter(String); if (at.indexOf(tp) < 0) { at.push(tp); bf.attachment = at.join(','); updateRow('biblio', bf._row, bf); } }
  }
  if (name === 'masters') {
    if (!MASTER_TYPES[rec.type]) throw new Error('Tipe master tidak valid');
    var dup = rows('masters').some(function (r) { return r.type === rec.type && r.name.toLowerCase() === rec.name.toLowerCase() && String(r.id) !== String(rec.id); });
    if (dup) throw new Error('Data sudah ada');
  }
  if (name === 'members') {
    if (!rec.member_type_id || !findOne('member_types', 'id', rec.member_type_id)) throw new Error('Tipe anggota tidak ada');
    if (!rec.expire_date) rec.expire_date = addDays(today(), num(findOne('member_types', 'id', rec.member_type_id).member_periode, 365));
    rec.is_pending = rec.is_pending === '1' ? 1 : 0;
  }
  if (name === 'users') {
    if (s.role !== 'admin' && rec.role === 'admin') throw new Error('Hanya Super Admin yang boleh membuat Super Admin');
    if (['admin', 'staff'].indexOf(rec.role) < 0) rec.role = 'staff';
    if (rec.role === 'staff' && !findOne('groups', 'group_id', rec.group_id || '')) throw new Error('Staf wajib punya ID grup akses yang valid');
    if (rec.role === 'admin') rec.group_id = '';
  }
  if (name === 'groups') {
    var pm = {}, raw = {}; try { raw = JSON.parse(d.perms || '{}'); } catch (e) {}
    MODS.forEach(function (m) { pm[m] = (raw[m] === 'r' || raw[m] === 'w') ? raw[m] : ''; });
    rec.perms = JSON.stringify(pm);
  }
  if (name === 'tka_questions') { rec.answer = String(rec.answer || '').toUpperCase(); if (rec.answer.length !== 1 || 'ABCD'.indexOf(rec.answer) < 0) throw new Error('Jawaban harus A/B/C/D'); }
  if (c.hash) {
    var pw = String(d.password || '');
    if (pw) { if (pw.length < 6) throw new Error('Kata sandi minimal 6 karakter'); rec.password = hash(pw); }
    else if (ex) rec.password = ex.password;
    else if (name === 'members') rec.password = hash(rec.member_id);
    else throw new Error('Kata sandi wajib diisi');
  }
  var t = nowStr();
  if (isNew) { rec.created_at = t; if (c.ts) { rec.updated_at = t; rec.loan_count = 0; } insert(name, rec); }
  else {
    var merged = {}; H[name].forEach(function (k) { merged[k] = rec[k] !== undefined ? rec[k] : ex[k]; });
    if (c.ts) merged.updated_at = t;
    updateRow(name, ex._row, merged);
  }
  if (name === 'biblio') { var cur = findOne('biblio', 'id', rec[c.key]); biblioMasterValues(cur).forEach(function (kv) { ensureMaster(kv[0], kv[1]); }); }
  return { ok: true, key: rec[c.key] };
}
function ensureMaster(type, name) {
  name = String(name || '').trim(); if (!name) return;
  if (!rows('masters').some(function (r) { return r.type === type && r.name.toLowerCase() === name.toLowerCase(); })) insert('masters', { id: nextId('masters', 'id'), type: type, name: name });
}
function adminDelete(p) {
  var tc = tcfg(p, 'w'), c = tc.c, s = tc.s, name = p.table, r = findOne(name, c.key, p.key);
  if (!r) throw new Error('Data tidak ditemukan');
  if (c.readonly) throw new Error('Riwayat tidak dapat dihapus');
  if (name === 'biblio' && rows('items').some(function (i) { return i.biblio_id === r.id; })) throw new Error('Hapus dulu semua eksemplar buku ini');
  if (name === 'items' && loanState()[r.item_code]) throw new Error('Eksemplar sedang dipinjam');
  if (name === 'members' && activeLoansOf(r.member_id).length) throw new Error('Anggota masih punya pinjaman aktif');
  if (name === 'member_types' && rows('members').some(function (m) { return m.member_type_id === r.id; })) throw new Error('Tipe masih dipakai anggota');
  if (name === 'groups' && rows('users').some(function (u) { return u.group_id === r.group_id; })) throw new Error('Grup masih dipakai pengguna');
  if (name === 'users' && r.username === s.id) throw new Error('Tidak bisa menghapus akun sendiri');
  if (name === 'users' && r.role === 'admin' && s.role !== 'admin') throw new Error('Hanya Super Admin yang boleh menghapus Super Admin');
  remove(name, r._row);
  return { ok: true };
}

/* ========================= IMPOR / EKSPOR CSV ========================= */
const IMPORTABLE = { biblio: 1, items: 1, members: 1, tka_questions: 1, masters: 1, librarians: 1 };
function exportCsv(p) {
  var c = tcfg(p, 'r').c, name = p.table;
  var head = H[name].filter(function (k) { return k !== 'password'; });
  var data = rows(name).map(function (r) { return head.map(function (k) { return r[k]; }); });
  return { header: head, rows: data };
}
function importRows(p) {
  var name = p.table;
  if (!IMPORTABLE[name]) throw new Error('Tabel ini tidak mendukung impor');
  var c = tcfg(p, 'w').c, list = p.rows || [];
  if (list.length > 300) throw new Error('Maksimal 300 baris per permintaan');
  var t = nowStr(), out = [], extra = [], skipped = [], seen = {}, exist = {};
  rows(name).forEach(function (r) { exist[String(r[c.key])] = 1; });
  var nid = c.auto ? nextId(name, c.key) : 0;
  var bibIds = {}; if (name === 'items') rows('biblio').forEach(function (b) { bibIds[b.id] = b; });
  var types = {}; if (name === 'members') rows('member_types').forEach(function (m) { types[m.id] = m; });
  var defType = name === 'members' ? (rows('member_types')[0] || {}).id : '';
  var masterSeen = {}; if (name === 'masters') rows('masters').forEach(function (r) { masterSeen[r.type + '|' + r.name.toLowerCase()] = 1; });
  list.forEach(function (d, i) {
    try {
      var rec = {};
      H[name].forEach(function (k) { if (d[k] !== undefined && k !== 'password') rec[k] = String(d[k]).trim(); });
      (c.req || []).forEach(function (k) { if (c.auto && k === c.key) return; if (!rec[k]) throw new Error('kolom "' + k + '" kosong'); });
      if (c.auto) rec[c.key] = nid++;
      else { var kv = rec[c.key]; if (exist[kv] || seen[kv]) throw new Error('kunci duplikat ' + kv); seen[kv] = 1; }
      if (name === 'biblio') {
        rec.created_at = t; rec.updated_at = t; rec.loan_count = 0;
        var n = Math.min(num(d.copies), 50);
        for (var k = 1; k <= n; k++) extra.push({ item_code: 'B' + ('0000' + rec.id).slice(-4) + '-' + k, biblio_id: rec.id, coll_type: rec.coll_type || '', location: rec.location || '', no_loan: 0, created_at: t });
      }
      if (name === 'items') {
        var b = bibIds[rec.biblio_id]; if (!b) throw new Error('biblio_id ' + rec.biblio_id + ' tidak ada');
        rec.coll_type = rec.coll_type || b.coll_type; rec.location = rec.location || b.location;
        rec.no_loan = rec.no_loan === '1' ? 1 : 0; rec.created_at = t;
      }
      if (name === 'members') {
        if (!types[rec.member_type_id]) rec.member_type_id = defType;
        var mt = types[rec.member_type_id] || {};
        if (!rec.expire_date) rec.expire_date = addDays(today(), num(mt.member_periode, 365));
        rec.password = hash(d.password ? String(d.password) : rec.member_id);
        rec.is_pending = 0; rec.created_at = t;
      }
      if (name === 'tka_questions') { rec.answer = String(rec.answer).toUpperCase(); if ('ABCD'.indexOf(rec.answer) < 0 || rec.answer.length !== 1) throw new Error('kunci harus A/B/C/D'); }
      if (name === 'masters') {
        if (!MASTER_TYPES[rec.type]) throw new Error('type tidak valid');
        var mk = rec.type + '|' + rec.name.toLowerCase(); if (masterSeen[mk]) throw new Error('sudah ada'); masterSeen[mk] = 1;
      }
      out.push(rec);
    } catch (e) { skipped.push({ line: i + 2, msg: e.message }); }
  });
  insertMany(name, out);
  if (extra.length) insertMany('items', extra);
  if (name === 'biblio' && out.length) syncMasters();
  return { inserted: out.length, items_created: extra.length, skipped: skipped };
}
function bulkRows(p) {
  var name = p.table;
  if (['members', 'items'].indexOf(name) < 0) throw new Error('Tabel tidak didukung');
  var c = tcfg(p, 'r').c, keys = p.keys || [], list = rows(name);
  if (keys.length) { var set = {}; keys.forEach(function (k) { set[String(k).trim()] = 1; }); list = list.filter(function (r) { return set[r[c.key]]; }); }
  list = list.slice(0, 500);
  var lib = getSettings().library_name;
  return { library: lib, items: list.map(function (r) {
    var o = strip(r);
    if (name === 'items') { var b = findOne('biblio', 'id', r.biblio_id); o.title = b ? b.title : ''; o.callnumber = b ? b.callnumber : ''; }
    return o;
  }) };
}

/* ========================= UPLOAD (Google Drive) ========================= */
function driveFolder() {
  var it = DriveApp.getFoldersByName('CendekiaPustaka');
  return it.hasNext() ? it.next() : DriveApp.createFolder('CendekiaPustaka');
}
function uploadFile(p) {
  var s = need(p, 'admin');
  if (!anyWrite(s)) throw new Error('Anda tidak punya akses upload');
  var data = String(p.data || ''); if (!data) throw new Error('File kosong');
  if (data.length * 0.75 > 8 * 1024 * 1024) throw new Error('Ukuran file maksimal 8 MB');
  var mime = String(p.mime || 'application/octet-stream'), name = String(p.name || 'file').replace(/[^\w.\-]+/g, '_').slice(0, 80);
  var blob = Utilities.newBlob(Utilities.base64Decode(data), mime, Date.now() + '_' + name);
  var f = driveFolder().createFile(blob);
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  var id = f.getId();
  return { id: id, mime: mime, url: /^image\//.test(mime) ? 'https://lh3.googleusercontent.com/d/' + id : 'https://drive.google.com/file/d/' + id + '/view' };
}

/* ========================= LAPORAN ========================= */
function rep(title, cols, data) { return { title: title, cols: cols, rows: data }; }
function report(p) {
  auth(p, 'reporting', 'r');
  var type = p.type, from = p.from || '0000-00-00', to = p.to || '9999-12-31';
  var loans = rows('loans'), inR = function (d) { d = String(d).slice(0, 10); return d >= from && d <= to; };
  var cnt = function (arr, fn) { var m = {}; arr.forEach(function (x) { var k = fn(x); m[k] = (m[k] || 0) + 1; }); return m; };
  var titleOfItem = function (code) { var it = findOne('items', 'item_code', code), b = it ? findOne('biblio', 'id', it.biblio_id) : null; return b ? b.title : '(dihapus)'; };
  if (type === 'collection') {
    var st = biblioIndex(), out = [];
    ['coll_type', 'gmd', 'language', 'location'].forEach(function (k) {
      var g = {};
      rows('biblio').forEach(function (b) { var v = b[k] || '(kosong)'; var o = g[v] || (g[v] = { t: 0, i: 0 }); o.t++; o.i += (st[b.id] || { total: 0 }).total; });
      Object.keys(g).sort().forEach(function (v) { out.push([{ coll_type: 'Jenis Koleksi', gmd: 'GMD', language: 'Bahasa', location: 'Lokasi' }[k], v, g[v].t, g[v].i]); });
    });
    return rep('Statistik Koleksi', ['Kategori', 'Nilai', 'Judul', 'Eksemplar'], out);
  }
  if (type === 'loans_month') {
    var months = {}; loans.forEach(function (l) { var m = String(l.loan_date).slice(0, 7); (months[m] = months[m] || { l: 0, r: 0, u: {} }).l++; months[m].u[l.member_id] = 1; });
    loans.forEach(function (l) { if (l.return_date) { var m2 = String(l.return_date).slice(0, 7); (months[m2] = months[m2] || { l: 0, r: 0, u: {} }).r++; } });
    return rep('Peminjaman per Bulan', ['Bulan', 'Dipinjam', 'Dikembalikan', 'Peminjam unik'], Object.keys(months).sort().reverse().slice(0, 24).map(function (m) { return [m, months[m].l, months[m].r, Object.keys(months[m].u).length]; }));
  }
  if (type === 'loans_period') return rep('Transaksi Peminjaman ' + from + ' s/d ' + to, ['ID', 'Kode', 'Judul', 'ID Anggota', 'Anggota', 'Pinjam', 'Tempo', 'Kembali'],
    loans.filter(function (l) { return inR(l.loan_date); }).map(decorateLoan).map(function (l) { return [l.loan_id, l.item_code, l.title, l.member_id, l.member_name, l.loan_date, l.due_date, l.return_date]; }));
  if (type === 'top_borrowers') {
    var c1 = cnt(loans.filter(function (l) { return inR(l.loan_date); }), function (l) { return l.member_id; });
    return rep('Peminjam Terbanyak', ['ID', 'Nama', 'Kelas', 'Jumlah pinjam'], Object.keys(c1).sort(function (a, b) { return c1[b] - c1[a]; }).slice(0, 50).map(function (id) { var m = findOne('members', 'member_id', id) || {}; return [id, m.name || '', m.class || '', c1[id]]; }));
  }
  if (type === 'top_titles') {
    var c2 = cnt(loans.filter(function (l) { return inR(l.loan_date); }), function (l) { return titleOfItem(l.item_code); });
    return rep('Judul Terpopuler', ['Judul', 'Jumlah pinjam'], Object.keys(c2).sort(function (a, b) { return c2[b] - c2[a]; }).slice(0, 50).map(function (t) { return [t, c2[t]]; }));
  }
  if (type === 'member_history') {
    if (!p.member_id) throw new Error('Isi ID anggota');
    return rep('Riwayat Anggota ' + p.member_id, ['Judul', 'Kode', 'Pinjam', 'Tempo', 'Kembali', 'Perpanjang'], loans.filter(function (l) { return l.member_id === String(p.member_id).trim(); }).map(decorateLoan).map(function (l) { return [l.title, l.item_code, l.loan_date, l.due_date, l.return_date, l.renewed]; }));
  }
  if (type === 'fines') return rep('Denda ' + from + ' s/d ' + to, ['Tanggal', 'Anggota', 'Debet', 'Kredit', 'Keterangan'], rows('fines').filter(function (f) { return inR(f.fines_date); }).map(function (f) { return [f.fines_date, f.member_id, f.debet, f.credit, f.description]; }));
  if (type === 'never_borrowed') return rep('Koleksi Belum Pernah Dipinjam', ['ID', 'Judul', 'Pengarang', 'Tahun'], rows('biblio').filter(function (b) { return num(b.loan_count) === 0; }).map(function (b) { return [b.id, b.title, b.author, b.year]; }));
  if (type === 'visitors_day') { var c3 = cnt(rows('visitors').filter(function (v) { return inR(v.checkin_date); }), function (v) { return String(v.checkin_date).slice(0, 10); }); return rep('Pengunjung per Hari', ['Tanggal', 'Jumlah'], Object.keys(c3).sort().reverse().map(function (d) { return [d, c3[d]]; })); }
  throw new Error('Jenis laporan tidak dikenal');
}

/* ========================= EMAIL PENGINGAT ========================= */
function sendNotices(mode) {
  mode = mode === 'overdue' ? 'overdue' : 'due';
  var t = today(), nd = num(getSettings().notify_days, 2), lib = getSettings().library_name, per = {};
  rows('loans').forEach(function (l) {
    if (l.is_return === '1') return;
    var od = diffDays(t, l.due_date);
    if (mode === 'overdue' ? od > 0 : (od <= 0 && od >= -nd)) (per[l.member_id] = per[l.member_id] || []).push(l);
  });
  var sent = 0, noMail = 0, failed = 0;
  Object.keys(per).forEach(function (id) {
    var m = findOne('members', 'member_id', id);
    if (!m || !m.email) { noMail++; return; }
    var lines = per[id].map(function (l) { var d = decorateLoan(l); return '- ' + d.title + ' (tempo ' + l.due_date + (d.overdue_days ? ', telat ' + d.overdue_days + ' hari' : '') + ')'; }).join('\n');
    try {
      MailApp.sendEmail(m.email, '[' + lib + '] ' + (mode === 'overdue' ? 'Pengembalian buku terlambat' : 'Pengingat jatuh tempo'),
        'Halo ' + m.name + ',\n\n' + (mode === 'overdue' ? 'Buku berikut sudah melewati batas pengembalian:' : 'Buku berikut akan segera jatuh tempo:') + '\n' + lines + '\n\nMohon segera dikembalikan ke perpustakaan.\n\nTerima kasih,\n' + lib);
      sent++;
    } catch (e) { failed++; }
  });
  return { sent: sent, members: Object.keys(per).length, no_email: noMail, failed: failed };
}
function dailyNotify() {
  sendNotices('due'); sendNotices('overdue');
  var list = overdueList();
  if (!list.length) return;
  var to = [getSettings().admin_email];
  rows('librarians').forEach(function (l) { to.push(l.email); });
  to = to.filter(function (x, i) { return x && to.indexOf(x) === i; });
  var body = 'Rekap keterlambatan ' + today() + ' (' + list.length + ' pinjaman):\n\n' + list.map(function (l) { return '- ' + l.member_name + ' | ' + l.title + ' | tempo ' + l.due_date + ' | telat ' + l.overdue_days + ' hari'; }).join('\n');
  to.forEach(function (e) { try { MailApp.sendEmail(e, '[' + getSettings().library_name + '] Rekap keterlambatan', body); } catch (x) {} });
}
function installTrigger() { ScriptApp.newTrigger('dailyNotify').timeBased().everyDays(1).atHour(7).create(); return 'Trigger harian jam 07.00 terpasang'; }

/* ========================= STOCK TAKE ========================= */
function stCurrent() { return rows('stock_take').filter(function (x) { return x.status === 'open'; })[0] || null; }
function stStatus(p) {
  auth(p, 'stocktake', 'r');
  var list = rows('stock_take').slice().reverse(), sel = p.st_id ? findOne('stock_take', 'id', p.st_id) : (stCurrent() || list[0] || null);
  if (!sel) return { list: [], st: null };
  var its = rows('stock_take_item').filter(function (x) { return x.st_id === sel.id; });
  var found = its.filter(function (x) { return x.status === 'found'; });
  var out = { list: list.map(strip), st: strip(sel), total: rows('items').length, found: found.length,
    recent: found.slice(-10).reverse().map(function (x) { return { item_code: x.item_code, checked_at: x.checked_at }; }) };
  if (sel.status === 'done') out.missing = its.filter(function (x) { return x.status !== 'found'; }).map(function (x) {
    var it = findOne('items', 'item_code', x.item_code), b = it ? findOne('biblio', 'id', it.biblio_id) : null;
    return { item_code: x.item_code, status: x.status, title: b ? b.title : '' };
  });
  return out;
}
function stStart(p) {
  var s = auth(p, 'stocktake', 'w');
  if (stCurrent()) throw new Error('Masih ada stock take yang berjalan');
  var name = String(p.name || '').trim() || ('Stock take ' + today());
  var id = nextId('stock_take', 'id');
  insert('stock_take', { id: id, name: name, start_date: nowStr(), end_date: '', status: 'open', created_by: s.id });
  return { ok: true, id: id };
}
function stScan(p) {
  auth(p, 'stocktake', 'w');
  var st = stCurrent(); if (!st) throw new Error('Tidak ada stock take yang berjalan');
  var code = String(p.code || '').trim(), it = findOne('items', 'item_code', code);
  if (!it) throw new Error('Kode "' + code + '" tidak terdaftar');
  var b = findOne('biblio', 'id', it.biblio_id), loaned = !!loanState()[code];
  if (rows('stock_take_item').some(function (x) { return x.st_id === st.id && x.item_code === code; })) return { dup: true, item_code: code, title: b ? b.title : '' };
  insert('stock_take_item', { id: nextId('stock_take_item', 'id'), st_id: st.id, item_code: code, status: 'found', checked_at: nowStr() });
  return { ok: true, item_code: code, title: b ? b.title : '', loaned: loaned };
}
function stFinish(p) {
  auth(p, 'stocktake', 'w');
  var st = stCurrent(); if (!st) throw new Error('Tidak ada stock take yang berjalan');
  var done = {}; rows('stock_take_item').forEach(function (x) { if (x.st_id === st.id) done[x.item_code] = 1; });
  var ol = loanState(), id = nextId('stock_take_item', 'id'), t = nowStr(), add = [];
  rows('items').forEach(function (it) { if (!done[it.item_code]) add.push({ id: id++, st_id: st.id, item_code: it.item_code, status: ol[it.item_code] ? 'loaned' : 'missing', checked_at: t }); });
  insertMany('stock_take_item', add);
  st.status = 'done'; st.end_date = t; updateRow('stock_take', st._row, st);
  return { ok: true, missing: add.filter(function (x) { return x.status === 'missing'; }).length, loaned: add.filter(function (x) { return x.status === 'loaned'; }).length };
}
