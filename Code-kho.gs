/** Máy chủ chấm công kho. Dữ liệu nằm trong Google Sheet chứa script này. */
const TZ = 'Asia/Ho_Chi_Minh';
/* TELEGRAM cho quản lý (không bắt buộc): dán mã bot và mã chat giống app kinh doanh. Để trống thì không gửi. */
const TG_TOKEN = '';
const TG_CHAT = '';
const CA_KHO = { S: ['Sáng', '07:00', '12:00'], C: ['Chiều', '12:00', '18:00'], T: ['Tối', '18:00', '23:00'] };
const SEED = {
 "anhngoc": {
  "active": true,
  "code": "",
  "name": "Ánh Ngọc",
  "pin": "2088"
 },
 "anhthuy": {
  "active": true,
  "code": "",
  "name": "Ánh Thùy",
  "pin": "5238"
 },
 "anhtuyet": {
  "active": true,
  "code": "",
  "name": "Ánh Tuyết",
  "pin": "2032"
 },
 "camtu": {
  "active": true,
  "code": "",
  "name": "Cẩm Tú",
  "pin": "7378"
 },
 "haiyen": {
  "active": true,
  "code": "",
  "name": "Hải Yến",
  "pin": "9697"
 },
 "hoangduong": {
  "active": true,
  "code": "Quản lý",
  "manager": true,
  "name": "Hoàng Dương",
  "pin": "150283"
 },
 "hoangtrang": {
  "active": true,
  "code": "",
  "name": "Hoàng Trang",
  "pin": "1399"
 },
 "huonggiang": {
  "active": true,
  "code": "",
  "name": "Hương Giang",
  "pin": "8099"
 },
 "khanhbang": {
  "active": true,
  "code": "",
  "name": "Khánh Băng",
  "pin": "0584"
 },
 "lengoc": {
  "active": true,
  "code": "",
  "name": "Lê Ngọc",
  "pin": "2485"
 },
 "minhthu": {
  "active": true,
  "code": "",
  "name": "Minh Thu",
  "pin": "2123"
 },
 "ngocnhung": {
  "active": true,
  "code": "",
  "name": "Ngọc Nhung",
  "pin": "9886"
 },
 "nguyenlan": {
  "active": true,
  "code": "",
  "name": "Nguyễn Lan",
  "pin": "6528"
 },
 "nguyenxuan": {
  "active": true,
  "code": "",
  "name": "Nguyễn Xuân",
  "pin": "5964"
 },
 "thanhlam": {
  "active": true,
  "code": "",
  "name": "Thanh Lam",
  "pin": "9318"
 },
 "thanhvy": {
  "active": true,
  "code": "",
  "name": "Thanh Vy",
  "pin": "6290"
 },
 "thaoanh": {
  "active": true,
  "code": "",
  "name": "Thảo Anh",
  "pin": "3754"
 },
 "thaovan": {
  "active": true,
  "code": "",
  "name": "Thảo Vân",
  "pin": "8045"
 },
 "tramy": {
  "active": true,
  "code": "",
  "name": "Trà My",
  "pin": "2201"
 }
};

/** Chạy MỘT lần sau khi dán code. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  const data = ss.getSheetByName('DuLieu') || ss.insertSheet('DuLieu');
  if (data.getLastRow() === 0) {
    data.getRange('A:C').setNumberFormat('@');
    data.appendRow(['key', 'json', 'ver']);
    Object.keys(SEED).forEach(id => data.appendRow(['emps/' + id, JSON.stringify(SEED[id]), '1']));
  }
  const log = ss.getSheetByName('NhatKy') || ss.insertSheet('NhatKy');
  if (log.getLastRow() === 0) log.appendRow(['Thời gian', 'Nhân viên', 'Thao tác', 'Cách kho (m)', 'Sai số GPS (m)', 'Kho']);
}

function doGet() { return out({ ok: true, msg: 'Máy chủ chấm công kho đang chạy', phienban: '16-12-2026-nhac' }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  let res;
  try {
    lock.waitLock(20000);
    res = Object.assign({ ok: true }, handle(JSON.parse(e.postData.contents)));
  } catch (err) {
    res = { ok: false, error: String((err && err.message) || err) };
  } finally {
    lock.releaseLock();
  }
  return out(res);
}
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const fail = m => { throw new Error(m); };

function db() {
  const sh = SpreadsheetApp.getActive().getSheetByName('DuLieu') || fail('Chưa chạy hàm setup.');
  const rows = sh.getDataRange().getValues(), map = {};
  for (let i = 1; i < rows.length; i++) map[rows[i][0]] = { row: i + 1, doc: JSON.parse(rows[i][1]), ver: Number(rows[i][2]) };
  return {
    map,
    get: k => map[k] && map[k].doc,
    put(k, doc) {
      const cur = map[k];
      if (doc === null) {
        if (cur) {
          sh.deleteRow(cur.row);
          delete map[k];
          Object.keys(map).forEach(x => { if (map[x].row > cur.row) map[x].row--; });
        }
        return 0;
      }
      const ver = cur ? cur.ver + 1 : 1, row = cur ? cur.row : sh.getLastRow() + 1;
      sh.getRange(row, 1, 1, 3).setNumberFormat('@').setValues([[k, JSON.stringify(doc), String(ver)]]);
      map[k] = { row, doc, ver };
      return ver;
    }
  };
}

function snapshot(d, id) {
  const boss = !!d.get('emps/' + id).manager;
  const S = { emps: {}, att: {}, adj: {}, cfg: {}, req: {}, dk: {}, tb: {} }, ver = {};
  Object.keys(d.map).forEach(key => {
    const col = key.split('/')[0], k = key.slice(col.length + 1);
    let doc = d.map[key].doc;
    if (!boss) {
      if (col === 'emps') {
        if (k !== id) return;
        doc = { name: doc.name, active: doc.active, start: doc.start };
      }
      // chỉ dữ liệu của chính mình, kể cả phiếu lương (adj)
      if ((col === 'att' || col === 'req' || col === 'adj' || col === 'dk' || col === 'tb') && doc.emp !== id) return;
    }
    S[col][k] = doc;
    ver[key] = d.map[key].ver;
  });
  return { S, ver, me: id, boss };
}

function session(q, d) {
  const id = CacheService.getScriptCache().get('t_' + q.token);
  const e = id && d.get('emps/' + id);
  if (!e || e.active === false) fail('HET_PHIEN');
  return [id, e];
}

function handle(q) {
  const d = db(), cache = CacheService.getScriptCache();
  if (q.action === 'names') {
    const emps = {};
    Object.keys(d.map).filter(k => k.indexOf('emps/') === 0 && d.map[k].doc.active !== false)
      .forEach(k => emps[k.slice(5)] = { name: d.map[k].doc.name });
    return { emps };
  }
  if (q.action === 'login') {
    const id = String(q.id), e = d.get('emps/' + id), fails = Number(cache.get('f_' + id) || 0);
    if (fails >= 5) fail('Sai PIN quá nhiều lần. Đợi 10 phút.');
    if (!e || e.active === false || !e.pin || String(q.pin) !== String(e.pin)) {
      cache.put('f_' + id, String(fails + 1), 600);
      fail('Sai mã PIN.');
    }
    if (!e.manager) {
      // mỗi người tối đa 3 mã máy (Safari, biểu tượng ngoài màn hình, trình duyệt Zalo… trên cùng điện thoại);
      // một mã máy chỉ thuộc một người để không chấm hộ được
      const dev = String(q.device || '');
      if (!dev) fail('Không nhận được mã máy.');
      const devsOf = x => [].concat(x.devices || [], x.device ? [x.device] : []);
      const other = Object.keys(d.map).some(k => k.indexOf('emps/') === 0 && k !== 'emps/' + id && devsOf(d.map[k].doc).indexOf(dev) >= 0);
      if (other) fail('Điện thoại này đã gắn với người khác.');
      const list = devsOf(e).filter((x, i, a) => a.indexOf(x) === i);
      if (list.indexOf(dev) < 0) {
        const first = !list.length;
        list.push(dev);
        while (list.length > 3) list.shift();
        const ne = Object.assign({}, e, { devices: list }); delete ne.device;
        d.put('emps/' + id, ne);
        if (!first) mayMoi(d, id, e);
      }
    }
    cache.remove('f_' + id);
    const token = Utilities.getUuid();
    cache.put('t_' + token, id, 21600);
    return Object.assign({ token }, snapshot(d, id));
  }

  const [id, me] = session(q, d);
  if (q.action === 'data') return snapshot(d, id);

  if (q.action === 'pin') {
    const f = Number(cache.get('p_' + id) || 0);
    if (f >= 5) fail('Nhập sai PIN cũ quá nhiều lần. Đợi 10 phút.');
    if (String(q.oldPin) !== String(me.pin)) { cache.put('p_' + id, String(f + 1), 600); fail('Mã PIN cũ không đúng.'); }
    const np = String(q.newPin || '');
    if (!/^\d{4,8}$/.test(np)) fail('Mã PIN mới gồm 4 đến 8 chữ số.');
    if (/^(\d)\1+$/.test(np) || '01234567890'.indexOf(np) >= 0 || '09876543210'.indexOf(np) >= 0) fail('Mã PIN quá dễ đoán, hãy chọn mã khác.');
    if (np === String(me.pin)) fail('Mã PIN mới phải khác mã cũ.');
    cache.remove('p_' + id);
    d.put('emps/' + id, Object.assign({}, me, { pin: np }));
    return snapshot(d, id);
  }

  if (q.action === 'punch') {
    const c = d.get('cfg/main') || {};
    const khos = (c.khos || (c.kho ? [Object.assign({ name: 'Kho' }, c.kho)] : []))
      .filter(k => isFinite(Number(k.lat)) && isFinite(Number(k.lng)));
    if (!khos.length) fail('Quản lý chưa đặt vị trí kho.');
    const lat = Number(q.lat), lng = Number(q.lng), acc = Number(q.acc);
    if (![lat, lng, acc].every(isFinite)) fail('Không lấy được vị trí.');
    if (acc > 150) fail('GPS chưa chính xác (sai số ' + Math.round(acc) + 'm). Bật vị trí chính xác, ra chỗ thoáng rồi thử lại.');
    // so với từng kho, lấy kho gần nhất mà nhân viên đang đứng trong bán kính
    const near = khos.map(k => ({ k, dist: meters(lat, lng, Number(k.lat), Number(k.lng)) })).sort((a, b) => a.dist - b.dist);
    const hit = near.filter(x => x.dist <= Number(x.k.radius || 100) + Math.min(acc, 50))[0];
    if (!hit) fail('Bạn đang cách ' + (near[0].k.name || 'kho') + ' khoảng ' + Math.round(near[0].dist) + 'm nên chưa chấm được.');
    const dist = hit.dist, khoName = hit.k.name || 'Kho';
    const now = new Date();
    const date = Utilities.formatDate(now, TZ, 'yyyy-MM-dd'), time = Utilities.formatDate(now, TZ, 'HH:mm');
    const prev = Utilities.formatDate(new Date(now.getTime() - 86400000), TZ, 'yyyy-MM-dd');
    const open = day => d.get('att/' + id + '_' + day.slice(0, 7)) &&
      ((d.get('att/' + id + '_' + day.slice(0, 7)).days[Number(day.slice(8))] || {}).segs || []).some(s => s.in && !s.out);
    let target = date;
    if (q.type === 'out') target = open(date) ? date : open(prev) ? prev : fail('Bạn chưa chấm vào.');
    else if (open(date)) fail('Bạn đang trong ca, hãy chấm ra trước.');
    const key = 'att/' + id + '_' + target.slice(0, 7), n = Number(target.slice(8));
    const doc = d.get(key) || { emp: id, month: target.slice(0, 7), days: {} };
    const day = doc.days[n] || { segs: [] };
    let ca = 0, nodk = false;
    if (q.type === 'out') day.segs.filter(s => s.in && !s.out)[0].out = time;
    else {
      if (day.segs.length >= 2) fail('Mỗi ngày tối đa 2 ca. Nếu chấm nhầm, hãy gửi Đơn xin sửa công.');
      ca = day.segs.length ? 2 : 1;                       // lượt thứ hai trong ngày luôn là ca 2
      day.segs.push({ ca, in: time, out: '' });
      if (!/[SCT]/.test(dkOf(d, id, date)) && !day.nodk && !day.dkOk) { day.nodk = true; nodk = true; }   // đi làm mà chưa đăng ký ca: 1 lỗi
    }
    doc.days[n] = day;
    d.put(key, doc);
    const log = SpreadsheetApp.getActive().getSheetByName('NhatKy');
    if (!log.getRange('F1').getValue()) log.getRange('F1').setValue('Kho');
    log.appendRow([
      Utilities.formatDate(now, TZ, 'dd/MM/yyyy HH:mm:ss'), me.name,
      q.type === 'out' ? 'Ra' : 'Vào ca ' + ca + (nodk ? ' (chưa đăng ký ca)' : ''), Math.round(dist), Math.round(acc), khoName]);
    if (nodk) {
      const msg = 'Vào ca lúc ' + time + ' ngày ' + ngay(date) + ' nhưng chưa đăng ký ca. Đã tính 1 lỗi không đăng ký ca.';
      d.put('tb/' + id + '_' + date + '_nodk', { emp: id, date, kind: 'nodk', part: '', msg, at: now.toISOString(), seen: false });
      baoTelegram('⚠️ ' + me.name + ': ' + msg);
    }
    return Object.assign({ time, kho: khoName, ca, nodk }, snapshot(d, id));
  }

  if (q.action === 'dk') {
    // đăng ký ca: từ ngày mai đến 7 ngày tới, tối đa 2 ca/ngày; code '' = bỏ đăng ký
    const now = new Date(), day = String(q.date || ''), code = String(q.code || '');
    const lo = Utilities.formatDate(new Date(now.getTime() + 86400000), TZ, 'yyyy-MM-dd');
    const hi = Utilities.formatDate(new Date(now.getTime() + 7 * 86400000), TZ, 'yyyy-MM-dd');
    if (!/^\d{4}-\d\d-\d\d$/.test(day) || day < lo || day > hi) fail('Chỉ đăng ký cho ngày mai đến 7 ngày tới. Ca hôm nay không đổi được nữa.');
    if (code && code !== 'N' && !/^(S|C|T)(\+(S|C|T))?$/.test(code)) fail('Mỗi ngày chọn tối đa 2 ca.');
    const ly = String(q.reason || '').trim().slice(0, 150);
    if (code === 'N' && !ly) fail('Đăng ký nghỉ cần ghi lý do.');
    const key = 'dk/' + id + '_' + day.slice(0, 7), doc = d.get(key) || { emp: id, month: day.slice(0, 7), days: {} };
    const n = Number(day.slice(8));
    doc.ly = doc.ly || {};
    if (code) doc.days[n] = code; else delete doc.days[n];
    if (code === 'N') doc.ly[n] = ly; else delete doc.ly[n];
    d.put(key, doc);
    try { veDangKy(d); } catch (e) { Logger.log('Không cập nhật được sheet DangKyCa: ' + e); }
    return snapshot(d, id);
  }

  if (q.action === 'req') {
    const r = q.req || {}, T = /^([01]\d|2[0-3]):[0-5]\d$/;
    if (!/^\d{4}-\d\d-\d\d$/.test(r.date) || !['add', 'edit', 'del'].includes(r.type)) fail('Đơn không hợp lệ.');
    if (r.type !== 'del' && !(T.test(r.in) && T.test(r.out))) fail('Nhập đủ giờ vào và giờ ra.');
    const seg = s => ({ ca: Number(s.ca) === 2 ? 2 : 1, in: T.test(s.in) ? s.in : '', out: T.test(s.out) ? s.out : '' });
    const doc = Object.assign({ emp: id, date: r.date, type: r.type, reason: String(r.reason || '').slice(0, 200),
      status: 'cho', at: new Date().toISOString() }, seg(r), r.old ? { old: seg(r.old) } : {});
    d.put('req/' + id + '_' + Date.now(), doc);
    return snapshot(d, id);
  }


  if (q.action === 'chot') {
    if (!me.manager) fail('Chỉ quản lý được chốt lương.');
    if (!/^\d{4}-\d\d$/.test(q.month || '')) fail('Tháng không hợp lệ.');
    // lưu cố định phiếu lương từng người vào adj; slip = null là bỏ chốt
    Object.keys(q.slips || {}).forEach(emp => {
      if (!/^[\w-]+$/.test(emp)) return;
      const k = 'adj/' + emp + '_' + q.month, cur = d.get(k);
      const doc = Object.assign({ emp, month: q.month }, cur || {});
      if (q.slips[emp]) doc.slip = q.slips[emp]; else if (cur) delete doc.slip; else return;
      d.put(k, doc);
    });
    return snapshot(d, id);
  }

  if (q.action === 'put') {
    if (!me.manager) fail('Chỉ quản lý được sửa.');
    if (!['emps', 'att', 'adj', 'cfg', 'req', 'dk', 'tb'].includes(q.col) || !/^[\w-]+$/.test(q.id)) fail('Yêu cầu không hợp lệ.');
    const key = q.col + '/' + q.id;
    if ((d.map[key] ? d.map[key].ver : 0) !== q.ver) fail('DA_DOI');
    return { ver: d.put(key, q.doc) };
  }
  fail('Yêu cầu không hợp lệ.');
}

function meters(a, b, c, e) {
  const r = x => x * Math.PI / 180;
  const h = Math.pow(Math.sin(r(c - a) / 2), 2) + Math.cos(r(a)) * Math.cos(r(c)) * Math.pow(Math.sin(r(e - b) / 2), 2);
  return 12742000 * Math.asin(Math.sqrt(h));
}

/* ghi lại khi nhân viên đăng nhập trên một máy mới để quản lý biết */
function mayMoi(d, id, e) {
  const now = new Date(), day = Utilities.formatDate(now, TZ, 'yyyy-MM-dd'), t = Utilities.formatDate(now, TZ, 'HH:mm');
  const sh = SpreadsheetApp.getActive().getSheetByName('NhatKy');
  if (sh) sh.appendRow([Utilities.formatDate(now, TZ, 'dd/MM/yyyy HH:mm:ss'), e.name, 'Đăng nhập trên máy mới', '', '']);
  const msg = 'Đăng nhập trên một máy (hoặc trình duyệt) mới lúc ' + t + ' ngày ' + ngay(day) + '.';
  d.put('tb/' + id + '_' + day + '_maymoi_' + now.getTime(), { emp: id, date: day, kind: 'maymoi', part: '', msg, at: now.toISOString(), seen: false });
  baoTelegram('📱 ' + e.name + ': ' + msg);
}

/* ===== SAO LƯU TỰ ĐỘNG =====
   Chạy hàm batSaoLuu MỘT lần (bấm Chạy, cho phép quyền Google Drive và hẹn giờ).
   Mỗi ngày khoảng 23h tạo một bản sao của Google Sheet này vào thư mục "Sao lưu chấm công" trên Drive,
   giữ 30 bản gần nhất. Muốn tắt thì chạy tatSaoLuu. Muốn sao lưu ngay thì chạy saoLuu. */
const SL_THU_MUC = 'Sao lưu chấm công', SL_GIU = 30;
function batSaoLuu() {
  tatSaoLuu();
  ScriptApp.newTrigger('saoLuu').timeBased().everyDays(1).atHour(23).create();
  saoLuu();
  Logger.log('Đã bật sao lưu tự động mỗi ngày lúc khoảng 23h.');
}
function tatSaoLuu() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'saoLuu').forEach(t => ScriptApp.deleteTrigger(t));
}
function saoLuu() {
  const ss = SpreadsheetApp.getActive(), prefix = ss.getName() + ' - sao lưu ';
  const it = DriveApp.getFoldersByName(SL_THU_MUC), folder = it.hasNext() ? it.next() : DriveApp.createFolder(SL_THU_MUC);
  const name = prefix + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH-mm');
  DriveApp.getFileById(ss.getId()).makeCopy(name, folder);
  const list = [], f = folder.getFiles();
  while (f.hasNext()) { const x = f.next(); if (x.getName().indexOf(prefix) === 0) list.push(x); }
  list.sort((a, b) => b.getDateCreated() - a.getDateCreated());
  list.slice(SL_GIU).forEach(x => x.setTrashed(true));
  Logger.log('Đã sao lưu: ' + name + ' (đang giữ ' + Math.min(list.length, SL_GIU) + ' bản).');
}

/* ===== ĐĂNG KÝ CA (KHO) ===== */
function dkOf(d, id, day) {
  return (((d.get('dk/' + id + '_' + day.slice(0, 7)) || {}).days || {})[Number(day.slice(8))]) || '';
}
/** Ghi bảng ca đăng ký ra sheet "DangKyCa" (tuần này và tuần sau) để quản lý theo dõi. Chạy tay được bất cứ lúc nào. */
function veDangKy(d) {
  d = d || db();
  const ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName('DangKyCa') || ss.insertSheet('DangKyCa');
  const now = new Date(), t0 = new Date(Utilities.formatDate(now, TZ, 'yyyy-MM-dd') + 'T12:00:00Z');
  const w = (t0.getUTCDay() + 6) % 7, days = [];                                    // w: 0 = thứ 2
  for (let i = 0; i < 14; i++) days.push(new Date(t0.getTime() + (i - w) * 86400000).toISOString().slice(0, 10));
  const DOW = ['T2', 'T3', 'T4', 'T5', 'T6', 'T7', 'CN'];
  const head = ['Nhân viên'].concat(days.map((x, i) => DOW[i % 7] + ' ' + x.slice(8) + '/' + x.slice(5, 7)));
  const emps = Object.keys(d.map).filter(k => k.indexOf('emps/') === 0).map(k => ({ id: k.slice(5), e: d.map[k].doc }))
    .filter(x => x.e.active !== false && !x.e.manager).sort((a, b) => a.e.name.localeCompare(b.e.name, 'vi'));
  const txt = code => code ? code.split('+').map(k => CA_KHO[k] ? CA_KHO[k][0] + ' ' + CA_KHO[k][1].slice(0, 2) + '–' + CA_KHO[k][2].slice(0, 2) + 'h' : k).join(' + ') : '';
  const lyOf = (id, day) => ((((d.get('dk/' + id + '_' + day.slice(0, 7)) || {}).ly) || {})[Number(day.slice(8))]) || '';
  const cell = (id, day) => { const c = dkOf(d, id, day); return c === 'N' ? 'Nghỉ: ' + lyOf(id, day) : txt(c); };
  const rows = emps.map(x => [x.e.name].concat(days.map(day => cell(x.id, day))));
  rows.push(['Số người đi làm'].concat(days.map((day, j) => String(rows.filter(r => r[j + 1] && r[j + 1].indexOf('Nghỉ') !== 0).length))));
  sh.clearContents();
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  if (rows.length) sh.getRange(2, 1, rows.length, head.length).setValues(rows);
  sh.getRange(1, 1, 1, 1).setNote('Tự cập nhật khi nhân viên đăng ký ca. Cập nhật lúc ' + Utilities.formatDate(now, TZ, 'HH:mm dd/MM/yyyy'));
  sh.setFrozenRows(1); sh.setFrozenColumns(1);
}
/* Telegram cho quản lý */
function baoTelegram(text) {
  if (!TG_TOKEN || !TG_CHAT) return;
  try {
    UrlFetchApp.fetch('https://api.telegram.org/bot' + TG_TOKEN + '/sendMessage', { method: 'post', contentType: 'application/json',
      payload: JSON.stringify({ chat_id: TG_CHAT, text }), muteHttpExceptions: true });
  } catch (e) { Logger.log('Không gửi được Telegram: ' + e); }
}

/* ===== NHẮC NHỞ TỰ ĐỘNG (KHO) =====
   Chạy hàm batNhacNho MỘT lần. Cứ 15 phút máy chủ kiểm tra: ai đã đăng ký ca mà quá giờ chưa chấm vào,
   ai quên chấm ra. Ghi vào tab Nhắc nhở trong app và gửi Telegram nhóm kho. Muốn tắt thì chạy tatNhacNho. */
const DEF_NHAC = { S: '07:30', C: '12:30', T: '18:30' };   // giờ nhắc nếu chưa chấm vào
const hhmm = t => { const m = /^(\d\d):(\d\d)/.exec(t || ''); return m ? Number(m[1]) * 60 + Number(m[2]) : null; };
const ngay = s => s.split('-').reverse().join('/');
function batNhacNho() {
  tatNhacNho();
  ScriptApp.newTrigger('kiemTraCa').timeBased().everyMinutes(15).create();
  kiemTraCa();
  Logger.log('Đã bật nhắc nhở kho, kiểm tra mỗi 15 phút.');
}
function tatNhacNho() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'kiemTraCa').forEach(t => ScriptApp.deleteTrigger(t));
}
function kiemTraCa() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  const news = [];
  try {
    const d = db(), c = d.get('cfg/main') || {}, gOut = Number(c.nhacRa) || 30;
    const now = new Date(), today = Utilities.formatDate(now, TZ, 'yyyy-MM-dd');
    const yday = Utilities.formatDate(new Date(now.getTime() - 86400000), TZ, 'yyyy-MM-dd');
    const nowMin = hhmm(Utilities.formatDate(now, TZ, 'HH:mm'));
    Object.keys(d.map).filter(k => k.indexOf('emps/') === 0).forEach(k => {
      const id = k.slice(5), e = d.map[k].doc;
      if (e.active === false || e.manager) return;
      const segsOf = day => ((((d.get('att/' + id + '_' + day.slice(0, 7)) || {}).days || {})[Number(day.slice(8))]) || {}).segs || [];
      const add = (kind, part, msg, day) => {
        const key = 'tb/' + id + '_' + day + '_' + kind + (part ? '_' + part : '');
        if (d.get(key)) return;                        // mỗi việc chỉ nhắc một lần
        const doc = { emp: id, date: day, kind, part: part || '', msg, at: now.toISOString(), seen: false };
        d.put(key, doc); news.push({ e, doc });
      };
      const segs = segsOf(today), parts = dkOf(d, id, today).split('+').filter(p => CA_KHO[p]);
      // đã đăng ký ca mà quá giờ chưa chấm vào
      parts.forEach(p => {
        const a = hhmm(CA_KHO[p][1]), b = hhmm(CA_KHO[p][2]);
        const nh = hhmm(((c.nhacGio || {})[p]) || DEF_NHAC[p]);
        if (nh === null || nowMin < nh) return;
        const hit = segs.some(x => { const i = hhmm(x.in), o = x.out ? hhmm(x.out) : 1e9; return i !== null && i <= b && (o >= a || o < i); });
        if (!hit) add('vang', p, 'Đăng ký ca ' + CA_KHO[p][0] + ' (' + CA_KHO[p][1] + '–' + CA_KHO[p][2] + ') ngày ' + ngay(today) + ' nhưng chưa chấm vào.', today);
      });
      // quên chấm ra
      const open = segs.filter(x => x.in && !x.out)[0];
      if (open) {
        const lastEnd = Math.max.apply(null, [-1].concat(parts.map(p => hhmm(CA_KHO[p][2]))));
        const lim = (lastEnd >= 0 ? lastEnd : hhmm(open.in) + 480) + gOut;
        if (nowMin >= lim) add('quenra', '', 'Vào lúc ' + open.in + ' ngày ' + ngay(today) + ' nhưng chưa chấm ra.', today);
      }
      const yopen = segsOf(yday).filter(x => x.in && !x.out)[0];
      if (yopen) add('quenra', '', 'Vào lúc ' + yopen.in + ' ngày ' + ngay(yday) + ' nhưng chưa chấm ra.', yday);
    });
    try { veDangKy(d); } catch (err) { Logger.log('Không cập nhật được sheet DangKyCa: ' + err); }   // giữ sheet đăng ký luôn mới
  } finally {
    lock.releaseLock();
  }
  if (news.length) baoTelegram('⏰ NHẮC CHẤM CÔNG KHO (' + news.length + ')\n' + news.map(x => '• ' + x.e.name + ': ' + x.doc.msg).join('\n') +
    '\n\nNhân viên đã thấy lời nhắc khi mở app. Xem và sửa ở tab Nhắc nhở.');
}
