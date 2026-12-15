/** Máy chủ chấm công khối kinh doanh. Dữ liệu nằm trong Google Sheet chứa script này. */
const TZ = 'Asia/Ho_Chi_Minh';
/* Nhân viên ban đầu. loc: 'store' = làm tại cửa hàng (phải chấm trong bán kính cửa hàng), 'home' = làm tại nhà (không cần GPS). */
const SEED = {
  quanly:     { name: 'Hoàng Dương', code: 'Quản lý', manager: true, active: true, pin: '034810', loc: 'home', base: 0, pc: 0, dl: 0 },
  trangho:    { name: 'Trang Hồ',    code: 'Cửa hàng', active: true, pin: '5388', loc: 'store', base: 8000000, pc: 700000, dl: 200000 },
  nguyenthao: { name: 'Nguyễn Thảo', code: 'Cửa hàng', active: true, pin: '8088', loc: 'store', base: 7000000, pc: 500000, dl: 200000 },
  hoangdieu:  { name: 'Hoàng Điều',  code: 'Cửa hàng', active: true, pin: '0328', loc: 'store', base: 7000000, pc: 500000, dl: 200000 }
};
const COLS = ['emps', 'att', 'adj', 'cfg', 'req', 'lich'];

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
  if (log.getLastRow() === 0) log.appendRow(['Thời gian', 'Nhân viên', 'Thao tác', 'Nơi chấm', 'Cách cửa hàng (m)', 'Sai số GPS (m)']);
}

function doGet() { return out({ ok: true, msg: 'Máy chủ chấm công kinh doanh đang chạy', phienban: '15-12-2026-ca2' }); }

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

/* Nhân viên thường chỉ nhận dữ liệu của chính mình: không thấy lương, doanh số, PIN của người khác. */
function snapshot(d, id) {
  const boss = !!d.get('emps/' + id).manager;
  const S = { emps: {}, att: {}, adj: {}, cfg: {}, req: {}, lich: {} }, ver = {};
  Object.keys(d.map).forEach(key => {
    const col = key.split('/')[0], k = key.slice(col.length + 1);
    if (!S[col]) return;
    let doc = d.map[key].doc;
    if (!boss) {
      if (col === 'emps') {
        if (k !== id) return;
        doc = { name: doc.name, active: doc.active, loc: doc.loc, base: doc.base, pc: doc.pc, dl: doc.dl };
      }
      // chỉ dữ liệu của chính mình, kể cả phiếu lương (adj)
      if ((col === 'att' || col === 'req' || col === 'lich' || col === 'adj') && doc.emp !== id) return;
    }
    S[col][k] = doc;
    ver[key] = d.map[key].ver;
  });
  if (!boss) {
    // thứ hạng doanh số của chính mình từng tháng (để tính thưởng TOP) mà không lộ doanh số người khác
    const by = {};
    Object.keys(d.map).forEach(key => {
      if (key.indexOf('adj/') !== 0) return;
      const a = d.map[key].doc, ds = Number(a.ds) || 0;
      if (ds > 0 && a.month) (by[a.month] = by[a.month] || []).push([a.emp, ds]);
    });
    S.rank = {};
    Object.keys(by).forEach(m => {
      const i = by[m].sort((x, y) => y[1] - x[1]).map(x => x[0]).indexOf(id);
      if (i >= 0) S.rank[m] = i;
    });
  }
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
      const dev = String(q.device || '');
      if (!dev) fail('Không nhận được mã máy.');
      if (e.device && e.device !== dev) fail('Tên này đã gắn với điện thoại khác. Nhờ quản lý bấm "Đổi máy".');
      const other = Object.keys(d.map).some(k => k.indexOf('emps/') === 0 && k !== 'emps/' + id && d.map[k].doc.device === dev);
      if (other) fail('Điện thoại này đã gắn với người khác.');
      if (!e.device) d.put('emps/' + id, Object.assign({}, e, { device: dev }));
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
    if (q.type !== 'out') {
      const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
      if (!planOf(d, id, today)) fail('Hôm nay bạn không có ca được phân nên chưa chấm công được. Hãy gửi Đăng ký ca làm thêm để quản lý duyệt.');
    }
    let where = 'Tại nhà', dist = '', acc = '';
    if (me.loc !== 'home') {
      // nhân viên cửa hàng: phải đứng trong bán kính một cửa hàng
      const c = d.get('cfg/main') || {};
      const khos = (c.khos || []).filter(k => isFinite(Number(k.lat)) && isFinite(Number(k.lng)));
      if (!khos.length) fail('Quản lý chưa đặt vị trí cửa hàng.');
      const lat = Number(q.lat), lng = Number(q.lng);
      acc = Number(q.acc);
      if (![lat, lng, acc].every(isFinite)) fail('Không lấy được vị trí.');
      if (acc > 150) fail('GPS chưa chính xác (sai số ' + Math.round(acc) + 'm). Bật vị trí chính xác, ra chỗ thoáng rồi thử lại.');
      const near = khos.map(k => ({ k, dist: meters(lat, lng, Number(k.lat), Number(k.lng)) })).sort((a, b) => a.dist - b.dist);
      const hit = near.filter(x => x.dist <= Number(x.k.radius || 100) + Math.min(acc, 50))[0];
      if (!hit) fail('Bạn đang cách ' + (near[0].k.name || 'cửa hàng') + ' khoảng ' + Math.round(near[0].dist) + 'm nên chưa chấm được.');
      where = hit.k.name || 'Cửa hàng'; dist = Math.round(hit.dist); acc = Math.round(acc);
    }
    const now = new Date();
    const date = Utilities.formatDate(now, TZ, 'yyyy-MM-dd'), time = Utilities.formatDate(now, TZ, 'HH:mm');
    const prev = Utilities.formatDate(new Date(now.getTime() - 86400000), TZ, 'yyyy-MM-dd');
    const dayOf = day => ((d.get('att/' + id + '_' + day.slice(0, 7)) || { days: {} }).days[Number(day.slice(8))] || {}).segs || [];
    const open = day => dayOf(day).some(s => s.in && !s.out);
    let target = date;
    if (q.type === 'out') target = open(date) ? date : open(prev) ? prev : fail('Bạn chưa chấm vào.');
    else if (open(date)) fail('Bạn đang trong ca, hãy chấm ra trước.');
    else if (dayOf(date).length >= 2) fail('Mỗi ngày tối đa 2 lượt chấm công.');
    const key = 'att/' + id + '_' + target.slice(0, 7), n = Number(target.slice(8));
    const doc = d.get(key) || { emp: id, month: target.slice(0, 7), days: {} };
    const day = doc.days[n] || { segs: [] };
    let what;
    if (q.type === 'out') { day.segs.filter(s => s.in && !s.out)[0].out = time; what = 'Ra'; }
    else { const ca = day.segs.length ? 2 : 1; day.segs.push({ ca, in: time, out: '' }); what = ca === 1 ? 'Vào ca' : 'Vào làm thêm'; }
    doc.days[n] = day;
    d.put(key, doc);
    SpreadsheetApp.getActive().getSheetByName('NhatKy').appendRow([
      Utilities.formatDate(now, TZ, 'dd/MM/yyyy HH:mm:ss'), me.name, what, where, dist, acc]);
    return Object.assign({ time, where }, snapshot(d, id));
  }

  if (q.action === 'req' && (q.req || {}).type === 'ca') {
    const r = q.req, today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
    if (!/^\d{4}-\d\d-\d\d$/.test(r.date) || r.date < today) fail('Chỉ đăng ký cho hôm nay hoặc những ngày tới.');
    if (!/^(S|C|T|HC)(\+(S|C|T|HC))*$/.test(String(r.code))) fail('Ca đăng ký không hợp lệ.');
    if (!String(r.reason || '').trim()) fail('Hãy ghi lý do.');
    // không cần duyệt: thêm ca vào lịch ngay, đồng thời báo cho quản lý (status 'moi')
    const dt = new Date(r.date + 'T12:00:00Z'), w = (dt.getUTCDay() + 6) % 7;
    const monday = Utilities.formatDate(new Date(dt.getTime() - w * 86400000), 'UTC', 'yyyy-MM-dd');
    const lk = 'lich/' + id + '_' + monday, lich = d.get(lk) || { emp: id, week: monday, days: {} };
    const set = {};
    String(lich.days[w] || '').split('+').concat(String(r.code).split('+')).forEach(k => { if (k) set[k] = 1; });
    lich.days[w] = ['HC', 'S', 'C', 'T'].filter(k => set[k]).join('+');
    d.put(lk, lich);
    d.put('req/' + id + '_' + Date.now(), { emp: id, date: r.date, type: 'ca', code: String(r.code),
      reason: String(r.reason).slice(0, 200), status: 'moi', at: new Date().toISOString() });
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


  if (q.action === 'lich') {
    if (!me.manager) fail('Chỉ quản lý được xếp lịch.');
    // ghi đè lịch nhiều người / nhiều tuần trong một lần (từ file Excel)
    Object.keys(q.docs || {}).forEach(k => {
      if (!/^[\w-]+_\d{4}-\d\d-\d\d$/.test(k)) return;
      const doc = q.docs[k] || {};
      d.put('lich/' + k, Object.keys(doc.days || {}).length ? { emp: String(doc.emp), week: String(doc.week), days: doc.days } : null);
    });
    return snapshot(d, id);
  }

  if (q.action === 'put') {
    if (!me.manager) fail('Chỉ quản lý được sửa.');
    if (!COLS.includes(q.col) || !/^[\w-]+$/.test(q.id)) fail('Yêu cầu không hợp lệ.');
    const key = q.col + '/' + q.id;
    if ((d.map[key] ? d.map[key].ver : 0) !== q.ver) fail('DA_DOI');
    return { ver: d.put(key, q.doc) };
  }
  fail('Yêu cầu không hợp lệ.');
}

/* ca được phân của một người trong một ngày (theo lịch tuần, thứ 2 là ngày đầu tuần) */
function planOf(d, id, day) {
  const dt = new Date(day + 'T12:00:00Z'), w = (dt.getUTCDay() + 6) % 7;
  const monday = Utilities.formatDate(new Date(dt.getTime() - w * 86400000), 'UTC', 'yyyy-MM-dd');
  return ((d.get('lich/' + id + '_' + monday) || {}).days || {})[w] || '';
}

function meters(a, b, c, e) {
  const r = x => x * Math.PI / 180;
  const h = Math.pow(Math.sin(r(c - a) / 2), 2) + Math.cos(r(a)) * Math.cos(r(c)) * Math.pow(Math.sin(r(e - b) / 2), 2);
  return 12742000 * Math.asin(Math.sqrt(h));
}


/** Chạy MỘT lần: đổi tên quản lý thành Hoàng Dương và thêm nhóm làm tại nhà. Chạy lại cũng không bị trùng. */
function themNhanVien() {
  const d = db();
  const ql = d.get('emps/quanly');
  if (ql) d.put('emps/quanly', Object.assign({}, ql, { name: 'Hoàng Dương' }));
  const list = [
    ['quynhtram', 'Quỳnh Trâm', '5171'],
    ['linhchi', 'Linh Chi', '4324'],
    ['maithuydung', 'Mai Thùy Dung', '4846'],
    ['tavan', 'Tạ Vân', '7171'],
    ['nguyennhi', 'Nguyễn Nhi', '6847'],
    ['doanhongvinh', 'Đoàn Hồng Vinh', '2899'],
    ['nguyenthuyvan', 'Nguyễn Thùy Vân', '2947'],
    ['nguyenmaianh', 'Nguyễn Mai Anh', '4081'],
    ['phamnhung', 'Phạm Nhung', '5570'],
    ['quachhang', 'Quách Hắng', '8649'],
    ['nguyenthuy', 'Nguyễn Thúy', '3555'],
    ['nguyenphuonganh', 'Nguyễn Phương Anh', '3920']
  ];
  let n = 0;
  list.forEach(([id, name, pin]) => {
    if (d.get('emps/' + id)) return;
    d.put('emps/' + id, { name, code: 'Tại nhà', active: true, pin, loc: 'home', base: 0, pc: 0, dl: 0 });
    n++;
  });
  Logger.log('Đã thêm ' + n + ' nhân viên.');
}
