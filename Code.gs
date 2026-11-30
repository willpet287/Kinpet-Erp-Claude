/** KIN PET v3 - Backend (ERP SaaS Edition). Dữ liệu lưu trong Google Sheet gắn với script. Chạy setup() một lần. */
const TZ = 'Asia/Ho_Chi_Minh';
const PS = 'PhienTruyCap', NK = 'NhatKyThaoTac';
const S = { QL: 'QuanLy', NV: 'NVThang', GD: 'GiaoDich', XC: 'XepCa', CK: 'CongKhai', CH: 'CauHinh' };

const PAL = [
  ['#FFDEE7', '#FEBCCF', '#FFDFDF', '#FFBEBE', '#FFE0D7', '#FFC0AE', '#FEDDF0', '#F7BDE0'],
  ['#FFE1CF', '#FBC3A0', '#FBE4C8', '#F2C997', '#F3E7C6', '#E5CF94', '#EAEBC9', '#D6D698'],
  ['#E0EECE', '#C4DBA2', '#D7F0D5', '#B2DFB0', '#CEF2DF', '#A1E2C1', '#C8F2E9', '#95E3D3'],
  ['#C6F2F3', '#90E2E4', '#C7F0FB', '#92DFF3', '#CFEDFF', '#9CDAFE', '#D8EAFF', '#B0D5FF'],
  ['#DFE7FF', '#BFD0FF', '#E6E5FF', '#CECAFF', '#EFE1FF', '#DEC4FB', '#F8DEF9', '#ECC0EF']
];
const COLORS = [];
for (let c = 0; c < 8; c++) for (let f = 0; f < 5; f++) COLORS.push(PAL[f][c]);

function nextColor_(used) {
  const u = used.map(x => String(x).toLowerCase());
  return COLORS.find(c => u.indexOf(c.toLowerCase()) < 0) || COLORS[used.length % COLORS.length];
}
const db = n => SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n);
const vals = n => db(n).getDataRange().getValues().slice(1);
const ym = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM') : String(v);

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mk = (n, h, txtCol) => {
    const s = ss.getSheetByName(n) || ss.insertSheet(n);
    if (s.getLastRow() === 0) s.appendRow(h);
    s.setFrozenRows(1);
    if (txtCol) s.getRange(txtCol + ':' + txtCol).setNumberFormat('@');
  };
  mk(S.QL, ['Ma', 'Ten', 'PinHash', 'VaiTro', 'HoatDong']);
  mk(S.NV, ['Thang', 'Ten', 'ThoTia', 'Mau', 'HeSo', 'Ung'], 'A');
  mk(S.GD, ['ID', 'ThoiGian', 'NguoiNhap', 'Thang', 'Ngay', 'Khach', 'DichVu', 'ThoTia', 'ThamGia', 'Tien', 'TyLe', 'Chia'], 'D');
  mk(S.XC, ['Thang', 'Json'], 'A');
  mk(S.CK, ['Key', 'CongKhai', 'Token'], 'A');
  mk(S.CH, ['Khoa', 'GiaTri']);
  if (db(S.CH).getLastRow() < 2) db(S.CH).appendRow(['TyLeTia', 0.7]);
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('SALT')) p.setProperty('SALT', Utilities.getUuid());
  if (db(S.QL).getLastRow() < 2) db(S.QL).appendRow(['admin', 'Chủ cửa hàng', hash_('admin', '1234'), 'chu', true]);
  Logger.log('Xong. Đăng nhập admin / 1234 rồi đổi PIN ngay.');
}

function doGet(e) {
  const p = (e && e.parameter) || {}, meta = ['viewport', 'width=device-width, initial-scale=1'];
  if (p.loai === 'xc') {
    const tp = HtmlService.createTemplateFromFile('Public');
    tp.k = /^[a-f0-9]{32}$/.test(p.k || '') ? p.k : '';
    return tp.evaluate().setTitle('Lịch làm việc Kin Pet').addMetaTag(...meta);
  }
  if (p.k) return HtmlService.createHtmlOutput(publicPage_(p)).setTitle('Kin Pet').addMetaTag(...meta);
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('Kin Pet ERP').addMetaTag(...meta);
}

/* ---------- Đăng nhập & Phân quyền ---------- */
function hash_(ma, pin) {
  const salt = PropertiesService.getScriptProperties().getProperty('SALT');
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, ma + ':' + pin + ':' + salt)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
function login(ma, pin) {
  ma = String(ma).trim().toLowerCase(); pin = String(pin).trim();
  const c = CacheService.getScriptCache(), k = 'f_' + ma;
  if ((+c.get(k) || 0) >= 5) throw new Error('Nhập sai quá nhiều lần, thử lại sau 10 phút.');
  const r = vals(S.QL).find(x => String(x[0]).toLowerCase() === ma && x[2] === hash_(ma, pin) && x[4] === true);
  if (!r) { c.put(k, String((+c.get(k) || 0) + 1), 600); throw new Error('Sai tài khoản hoặc mã PIN.'); }
  c.remove(k);
  const authVer = PropertiesService.getScriptProperties().getProperty('AUTH_VER_' + r[0]) || '0';
  const user = { ma: r[0], ten: r[1], role: r[3], perm: permOf_(r[3], r[5]), authVer }, token = Utilities.getUuid(), sid = Utilities.getUuid(), now = new Date();
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try { const ps = psSh_(); ps.appendRow([sid, r[0], r[1], r[3], now, now]); user.row = ps.getLastRow(); } finally { lock.releaseLock(); }
  user.sid = sid;
  c.put('ss_' + token, JSON.stringify(user), 21600); c.put('perm_' + r[0], JSON.stringify(user.perm), 21600);
  logAct_(user, 'Phiên', 'Đăng nhập');
  return { token, user };
}
function auth_(t, owner) {
  const token = String(t || '');
  if (!/^[a-f0-9-]{36}$/i.test(token)) throw new Error('HET_PHIEN');
  const cache = CacheService.getScriptCache(), key = 'ss_' + token, v = cache.get(key);
  if (!v) throw new Error('HET_PHIEN');
  const u = JSON.parse(v);
  const account = vals(S.QL).find(r => String(r[0]).toLowerCase() === String(u.ma).toLowerCase());
  if (!account || account[4] !== true) {
    cache.remove(key);
    throw new Error('HET_PHIEN');
  }
  const authVer = PropertiesService.getScriptProperties().getProperty('AUTH_VER_' + account[0]) || '0';
  if (String(u.authVer || '0') !== authVer) {
    cache.remove(key);
    throw new Error('HET_PHIEN');
  }
  // Always use the current account role and permissions, never stale values from an old session.
  u.ma = account[0]; u.ten = account[1]; u.role = account[3];
  u.perm = permOf_(account[3], account[5]); u.authVer = authVer;
  cache.put(key, JSON.stringify(u), 21600);
  touch_(u);
  if (owner && u.role !== 'chu') throw new Error('Chỉ chủ cửa hàng được thực hiện thao tác này.');
  return u;
}
function getRate_() { const r = vals(S.CH).find(x => x[0] === 'TyLeTia'); return r ? +r[1] : 0.7; }

const MOBILE_NAV_DEFAULT_ = ['db','crm','nhap','ban','hh','xc','nv','fn','bc','io','ql'];
function getMobileNavPrefs(t) {
  const u = auth_(t), key = 'MOBILE_NAV_' + String(u.ma).toLowerCase();
  const raw = PropertiesService.getScriptProperties().getProperty(key);
  if (!raw) return { order: MOBILE_NAV_DEFAULT_.slice(), primary: ['db','ban','hh','bc'], saved: false };
  try {
    const p = JSON.parse(raw);
    const allowed = MOBILE_NAV_DEFAULT_;
    const order = Array.isArray(p.order) ? p.order.filter((x,i,a) => allowed.indexOf(x)>=0 && a.indexOf(x)===i) : [];
    allowed.forEach(x => { if (order.indexOf(x)<0) order.push(x); });
    const primary = Array.isArray(p.primary) ? p.primary.filter((x,i,a) => order.indexOf(x)>=0 && a.indexOf(x)===i).slice(0,4) : ['db','ban','hh','bc'];
    return { order, primary, saved: true };
  } catch (e) {
    return { order: MOBILE_NAV_DEFAULT_.slice(), primary: ['db','ban','hh','bc'], saved: false };
  }
}
function saveMobileNavPrefs(t, prefs) {
  const u = auth_(t);
  if (!prefs || typeof prefs !== 'object') throw new Error('Cấu hình menu không hợp lệ.');
  const allowed = MOBILE_NAV_DEFAULT_;
  const order = Array.isArray(prefs.order) ? prefs.order.filter((x,i,a) => allowed.indexOf(x)>=0 && a.indexOf(x)===i) : [];
  allowed.forEach(x => { if (order.indexOf(x)<0) order.push(x); });
  const primary = Array.isArray(prefs.primary) ? prefs.primary.filter((x,i,a) => order.indexOf(x)>=0 && a.indexOf(x)===i).slice(0,4) : [];
  const value = JSON.stringify({ order, primary });
  PropertiesService.getScriptProperties().setProperty('MOBILE_NAV_' + String(u.ma).toLowerCase(), value);
  return { order, primary, saved: true };
}

function boot(t) { return { user: auth_(t) }; }

/* ---------- Dữ liệu Dashboard, CRM & Finance tổng hợp từ dữ liệu thực ---------- */
function getDashboard(t, thang) {
  const u = authP_(t, 'db'), can = tab => u.role === 'chu' || (u.perm || []).indexOf(tab) >= 0;
  const showCrm = can('crm');
  const showService = can('nhap') || can('bc') || can('fn');
  const showSales = can('ban') || can('fn');
  const readService = showService || showCrm, readSales = showSales || showCrm;
  const showStock = can('hh');
  const gdRows = readService ? rows_(thang) : [];
  const banRows = readSales ? banSh_().getDataRange().getValues().slice(1).filter(r => ym(r[3]) === thang) : [];
  const banInfo = showSales ? ban_(thang) : { soDon: 0, tong: 0, tra: 0, con: 0, pt: {}, no: [], sp: [] };
  // 1. Doanh số dịch vụ (từ sheet GiaoDich)
  let dvRev = 0, dvCompleted = 0;
  const dvByType = { 'Tắm': 0, 'Cạo': 0, 'Tỉa': 0 };
  gdRows.forEach(r => {
    const val = +r.tien || 0;
    dvRev += val;
    if (Object.keys(r.chia).length) dvCompleted++;
    if (r.dv && (r.dv in dvByType)) dvByType[r.dv] += val;
  });

  // 2. Doanh số bán hàng & Công nợ (từ sheet BanHang)
  // 3. Tồn kho hiện tại (chỉ đọc khi có quyền kho)
  const hhRows = showStock ? hhSh_().getDataRange().getValues().slice(1).filter(r => r[1]) : [];
  let invValue = 0, invRetailValue = 0, invTotalQty = 0;
  const lowStock = [], outStock = [];
  hhRows.forEach(r => {
    const ten = String(r[1]), loai = String(r[2] || 'Chưa phân loại'), nhap = +r[3] || 0, ban = +r[4] || 0, ton = +r[5] || 0, sku = String(r[6] || '');
    invValue += nhap * Math.max(0, ton);
    invRetailValue += ban * Math.max(0, ton);
    invTotalQty += Math.max(0, ton);
    if (ton <= 0) outStock.push({ ten, loai, ton, sku });
    else if (ton <= 5) lowStock.push({ ten, loai, ton, sku });
  });
  lowStock.sort((a, b) => a.ton - b.ton);
  outStock.sort((a, b) => a.ton - b.ton);

  // 4. Tổng hợp CRM khách hàng phát sinh giao dịch trong tháng (từ cả Dịch vụ & Bán hàng)
  const custMap = {};
  const addCust = (rawName, rawSdt, type, amount, paid, day) => {
    const name = String(rawName || '').trim();
    const sdt = String(rawSdt || '').replace(/\D/g, '');
    if (!name && !sdt) return; // Bỏ qua khách vãng lai không ghi tên/SĐT
    const key = sdt ? 's:' + sdt : 'n:' + name.toLowerCase();
    if (!custMap[key]) {
      custMap[key] = { ten: name || ('Khách ' + sdt), sdt: sdt, dvCount: 0, banCount: 0, totalSpent: 0, debt: 0, lastDay: 0 };
    }
    const c = custMap[key];
    if (name && c.ten.startsWith('Khách ')) c.ten = name;
    if (sdt && !c.sdt) c.sdt = sdt;
    if (type === 'dv') c.dvCount++;
    else c.banCount++;
    c.totalSpent += amount;
    c.debt += Math.max(0, amount - paid);
    if (day > c.lastDay) c.lastDay = day;
  };

  if (showCrm) gdRows.forEach(r => {
    const val = +r.tien || 0;
    addCust(r.khach, '', 'dv', val, val, r.ngay);
  });
  if (showCrm) banRows.forEach(r => {
    let tt = 0;
    itemsOf_(r).forEach(x => { tt += (+x.sl || 0) * (+x.dg || 0); });
    const kt = +r[10] || 0;
    addCust(r[5], r[12], 'ban', tt, kt, +r[4] || 0);
  });
  const customers = Object.values(custMap).sort((a, b) => b.totalSpent - a.totalSpent);

  // 5. Giao dịch gần đây trong tháng (hợp nhất Dịch vụ + Bán hàng)
  const recent = [];
  if (showService) gdRows.forEach(r => {
    if (!r.dv && !r.tien) return;
    recent.push({
      loai: 'Dịch vụ',
      ngay: r.ngay,
      tg: r.tg || 0,
      khach: r.khach || 'Khách lẻ',
      mota: r.dv || 'Dịch vụ',
      tien: +r.tien || 0,
      daThu: +r.tien || 0,
      trangThai: Object.keys(r.chia).length ? 'Hoàn thành' : 'Thiếu thông tin'
    });
  });
  if (showSales) banRows.forEach(r => {
    const items = itemsOf_(r);
    let tt = 0;
    items.forEach(x => { tt += (+x.sl || 0) * (+x.dg || 0); });
    const kt = +r[10] || 0;
    const mota = items.length > 1 ? (items[0].sp + ' (+' + (items.length - 1) + ' SP)') : (items[0] ? items[0].sp : 'Đơn hàng');
    recent.push({
      loai: 'Bán hàng',
      ngay: +r[4] || 1,
      tg: r[1] instanceof Date ? r[1].getTime() : 0,
      khach: r[5] || 'Khách lẻ',
      mota: mota,
      tien: tt,
      daThu: kt,
      trangThai: tt <= 0 ? 'Trống' : (kt >= tt ? 'Hoàn thành' : (kt > 0 ? 'Thanh toán 1 phần' : 'Còn nợ'))
    });
  });
  recent.sort((a, b) => b.ngay - a.ngay || b.tg - a.tg);

  return {
    kpi: {
      totalRevenue: (showService ? dvRev : 0) + (showSales ? banInfo.tong : 0),
      serviceRevenue: showService ? dvRev : 0,
      salesRevenue: showSales ? banInfo.tong : 0,
      totalCollected: (showService ? dvRev : 0) + (showSales ? banInfo.tra : 0),
      salesCollected: showSales ? banInfo.tra : 0,
      salesDebt: showSales ? banInfo.con : 0,
      inventoryValue: showStock ? invValue : 0,
      inventoryRetailValue: showStock ? invRetailValue : 0,
      totalProducts: showStock ? hhRows.length : 0,
      totalStockQty: showStock ? invTotalQty : 0,
      serviceOrders: showService ? gdRows.filter(r => r.dv || r.tien).length : 0,
      salesOrders: showSales ? banInfo.soDon : 0
    },
    breakdown: {
      dvByType: showService ? dvByType : {},
      salesByMethod: showSales ? banInfo.pt : {},
      topProducts: showSales ? banInfo.sp.slice(0, 5) : []
    },
    inventory: {
      totalSku: showStock ? hhRows.length : 0,
      totalQty: showStock ? invTotalQty : 0,
      outCount: showStock ? outStock.length : 0,
      lowCount: showStock ? lowStock.length : 0,
      alerts: showStock ? outStock.concat(lowStock).slice(0, 8) : []
    },
    crm: {
      totalCustomers: showCrm ? customers.length : 0,
      repeatCustomers: showCrm ? customers.filter(c => (c.dvCount + c.banCount) > 1).length : 0,
      debtCustomers: showCrm ? customers.filter(c => c.debt > 0).length : 0,
      list: showCrm ? customers : []
    },
    finance: {
      ban: showSales ? banInfo : { soDon: 0, tong: 0, tra: 0, con: 0, pt: {}, no: [], sp: [] }
    },
    recent: recent.slice(0, 10)
  };
}

/* ---------- Dữ liệu một tháng ---------- */
function getMonth(t, thang) {
  const u = auth_(t), can = tab => u.role === 'chu' || (u.perm || []).indexOf(tab) >= 0;
  const canStaff = can('nv') || can('nhap') || can('xc');
  let st = canStaff ? vals(S.NV).filter(r => ym(r[0]) === thang) : [];
  if (!st.length && (can('nv') || can('nhap'))) {
    const all = vals(S.NV), prev = all.map(r => ym(r[0])).filter(x => x < thang).sort().pop();
    if (prev) {
      st = all.filter(r => ym(r[0]) === prev).map(r => [thang, r[1], r[2], r[3], r[4], 0]);
      const sh = db(S.NV); sh.getRange(sh.getLastRow() + 1, 1, st.length, 6).setValues(st);
    }
  }
  return {
    staff: canStaff ? st.map(r => ({ ten: r[1], tia: r[2] === true, mau: r[3], heso: can('nv') ? (+r[4] || 0) : 0, ung: can('nv') ? (+r[5] || 0) : 0 })) : [],
    rows: can('nhap') ? rows_(thang) : [],
    xc: can('xc') ? xc_(thang) : { ca: [], gan: {} },
    rate: can('nhap') ? getRate_() : 0
  };
}
function rows_(thang) {
  return vals(S.GD).filter(r => ym(r[3]) === thang).map(r => ({
    id: r[0], tg: r[1] instanceof Date ? r[1].getTime() : 0, nguoiNhap: r[2], ngay: +r[4], khach: r[5], dv: r[6], tia: r[7],
    ts: String(r[8]), tien: r[9], chia: JSON.parse(r[11] || '{}') }));
}

/* ---------- Nhân viên theo tháng ---------- */
function saveStaff(t, thang, s) {
  const u = authP_(t, 'nv');
  const ten = String(s.ten).trim();
  if (!ten || /[,"<>]/.test(ten)) throw new Error('Tên không hợp lệ (không dùng dấu phẩy, nháy, < >).');
  const sh = db(S.NV), d = sh.getDataRange().getValues();
  const i = d.findIndex((r, n) => n > 0 && ym(r[0]) === thang && r[1] === ten);
  const row = [thang, ten, !!s.tia, s.mau || (i >= 0 ? d[i][3] : nextColor_(d.filter((r, n) => n > 0 && ym(r[0]) === thang).map(r => r[3]))), +s.heso || 0, +s.ung || 0];
  if (i < 0) sh.getRange(sh.getLastRow() + 1, 1, 1, 6).setValues([row]); else sh.getRange(i + 1, 1, 1, 6).setValues([row]);
  logAct_(u, i < 0 ? 'Thêm nhân viên' : 'Sửa nhân viên', '[T' + thang + '] ' + ten + (row[2] ? ' · thợ tỉa' : '') + ' · lương/giờ ' + fm_(row[4]));
  return true;
}
function renameStaff(t, thang, oldN, newN) {
  const u = authP_(t, 'nv'); newN = String(newN).trim();
  if (!newN || /[,"<>]/.test(newN)) throw new Error('Tên không hợp lệ (không dùng dấu phẩy, nháy, < >).');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const nv = db(S.NV), d = nv.getDataRange().getValues();
    const i = d.findIndex((r, n) => n > 0 && ym(r[0]) === thang && r[1] === oldN);
    if (i < 0) throw new Error('Không tìm thấy nhân viên.');
    if (d.some((r, n) => n > 0 && ym(r[0]) === thang && r[1] !== oldN && String(r[1]).toLowerCase() === newN.toLowerCase())) throw new Error('Tháng này đã có nhân viên tên "' + newN + '".');
    nv.getRange(i + 1, 2).setValue(newN);
    const gd = db(S.GD), g = gd.getDataRange().getValues();
    if (g.length > 1) {
      const hi = [], l = [];
      for (let k = 1; k < g.length; k++) {
        let a = g[k][7], b = g[k][8], c = g[k][11];
        if (ym(g[k][3]) === thang) {
          if (a === oldN) a = newN;
          b = String(b).split(',').map(x => x === oldN ? newN : x).join(',');
          try { const o = JSON.parse(c || '{}'); if (oldN in o) { o[newN] = o[oldN]; delete o[oldN]; c = JSON.stringify(o); } } catch (e) {}
        }
        hi.push([a, b]); l.push([c]);
      }
      gd.getRange(2, 8, g.length - 1, 2).setValues(hi); gd.getRange(2, 12, g.length - 1, 1).setValues(l);
    }
    const xs = xcSh_(), xd = xs.getDataRange().getValues(), xi = xd.findIndex((r, n) => n > 0 && ym(r[0]) === thang);
    if (xi >= 0) {
      const x = JSON.parse(xd[xi][1] || '{}');
      Object.keys(x.gan || {}).forEach(dd => Object.keys(x.gan[dd]).forEach(id => x.gan[dd][id] = x.gan[dd][id].map(nm => nm === oldN ? newN : nm)));
      xs.getRange(xi + 1, 2).setValue(JSON.stringify(x));
    }
    logAct_(u, 'Sửa nhân viên', '[T' + thang + '] Đổi tên ' + oldN + ' → ' + newN);
    return true;
  } finally { lock.releaseLock(); }
}
function delStaff(t, thang, ten) { const r = delStaff0_(t, thang, ten); bump_(auth_(t)); return r; }
function delStaff0_(t, thang, ten) {
  logAct_(authP_(t, 'nv'), 'Xóa nhân viên', '[T' + thang + '] ' + ten);
  [S.NV].forEach(n => {
    const sh = db(n), d = sh.getDataRange().getValues();
    for (let i = d.length - 1; i > 0; i--) if (ym(d[i][0]) === thang && d[i][1] === ten) sh.deleteRow(i + 1);
  });
  return true;
}

/* ---------- Đơn hàng dịch vụ ---------- */
function split_(dv, tien, tia, ts, rate) {
  const r = {}; ts = ts.filter(m => m !== tia);
  if (dv === 'Tỉa') {
    if (!ts.length) r[tia] = tien;
    else { r[tia] = tien * rate; ts.forEach(m => r[m] = (r[m] || 0) + tien * (1 - rate) / ts.length); }
  } else ts.forEach(m => r[m] = tien / ts.length);
  return r;
}
function prep_(e, rate) {
  const tien = Number(e.tien), ts = (e.ts || []).filter((m, i, a) => a.indexOf(m) === i);
  let ngay = Math.round(+e.ngay); if (!(ngay >= 1 && ngay <= 31)) ngay = 1;
  const dv = ['Tắm', 'Cạo', 'Tỉa'].indexOf(e.dv) >= 0 ? e.dv : '', tia = dv === 'Tỉa' ? String(e.tia || '') : '', t = tien > 0 ? tien : '';
  const ok = dv && t && (dv === 'Tỉa' ? !!tia : ts.length > 0);
  const chia = ok ? split_(dv, t, tia, ts, rate) : {};
  return { chia, body: [ngay, String(e.khach || ''), dv, tia, ts.join(','), t, rate, JSON.stringify(chia)] };
}
function saveRows(t, thang, list) {
  const u = authP_(t, 'nhap'), rate = getRate_(), lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const gd = db(S.GD), d = gd.getDataRange().getValues(), idx = {}, out = [], news = [], addL = [], updL = [];
    d.forEach((r, n) => { if (n > 0) idx[r[0]] = n + 1; });
    list.forEach(e => {
      try {
        const p = prep_(e, rate);
        if (e.id && idx[e.id]) {
          if (ym(d[idx[e.id] - 1][3]) !== thang) throw new Error('Không thể sửa đơn ngoài tháng đang chọn.');
          gd.getRange(idx[e.id], 4, 1, 9).setValues([[thang].concat(p.body)]); out.push({ id: e.id, chia: p.chia }); updL.push(dsc_(e));
        }
        else { const id = Utilities.getUuid(); news.push([id, new Date(), u.ma, thang].concat(p.body)); out.push({ id, chia: p.chia }); addL.push(dsc_(e)); }
      } catch (x) { out.push({ error: x.message }); }
    });
    if (news.length) gd.getRange(gd.getLastRow() + 1, 1, news.length, 12).setValues(news);
    logBatch_(u, 'Thêm đơn', addL, thang); logBatch_(u, 'Sửa đơn', updL, thang);
    return out;
  } finally { lock.releaseLock(); }
}
function importRows(t, thang, data, replace) { const r = importRows0_(t, thang, data, replace); bump_(auth_(t)); return r; }
function importRows0_(t, thang, data, replace) {
  logAct_(authP_(t, 'io'), 'Nhập file', 'Nhập ' + data.rows.length + ' đơn vào tháng ' + thang + (replace ? ' (xóa đơn cũ của tháng)' : ''));
  const sh = db(S.NV), d0 = sh.getDataRange().getValues(), have = {}, flag = {};
  d0.forEach((r, n) => { if (n > 0 && ym(r[0]) === thang) { have[r[1]] = n + 1; flag[r[1]] = r[2] === true; } });
  const usedC = d0.filter((r, n) => n > 0 && ym(r[0]) === thang).map(r => r[3]);
  const names = data.cols.slice(); data.rows.forEach(r => r.marked.forEach(m => names.push(m)));
  names.forEach(m => { if (!(m in have)) { const col = nextColor_(usedC); usedC.push(col); sh.appendRow([thang, m, false, col, 25000, 0]); have[m] = sh.getLastRow(); flag[m] = false; } });
  if (replace) {
    const gd = db(S.GD), d = gd.getDataRange().getValues();
    for (let i = d.length - 1; i > 0; i--) if (ym(d[i][3]) === thang) gd.deleteRow(i + 1);
  }
  const entries = data.rows.map(r => {
    let tia = r.tia || '';
    if (r.dv === 'Tỉa' && !tia) {
      tia = r.marked.filter(m => flag[m])[0] || r.marked[0] || '';
      if (tia && !flag[tia]) { flag[tia] = true; sh.getRange(have[tia], 3).setValue(true); }
    }
    return { ngay: r.ngay, khach: r.khach, dv: r.dv, tia, ts: r.marked.filter(m => m !== tia), tien: r.tien };
  });
  const res = saveRows(t, thang, entries), errors = [];
  res.forEach((o, i) => { if (o.error) errors.push('Dòng ' + data.rows[i].n + ': ' + o.error); });
  return { ok: res.length - errors.length, errors: errors.slice(0, 20), thieu: res.filter(o => o.chia && !Object.keys(o.chia).length).length };
}
function reorder(t, thang, names) { const r = reorder0_(t, thang, names); bump_(auth_(t)); return r; }
function reorder0_(t, thang, names) {
  logAct_(authP_(t, 'nv'), 'Đổi vị trí nhân viên', '[T' + thang + '] ' + names.join(' → '));
  const sh = db(S.NV), d = sh.getDataRange().getValues(), slots = [], cur = {};
  d.forEach((r, n) => { if (n > 0 && ym(r[0]) === thang) { slots.push(n + 1); cur[r[1]] = r; } });
  const order = names.filter(n => cur[n]).concat(Object.keys(cur).filter(n => names.indexOf(n) < 0));
  order.forEach((n, i) => sh.getRange(slots[i], 1, 1, 6).setValues([cur[n]]));
  return true;
}

/* ---------- Xuất dữ liệu ---------- */
function exportTable_(thang) {
  const names = vals(S.NV).filter(r => ym(r[0]) === thang).map(r => String(r[1])), n = names.length;
  const rows = rows_(thang).sort((a, b) => a.ngay - b.ngay || a.tg - b.tg);
  const W = 7 + 2 * n, blankRow = () => new Array(W).fill('');
  const cT = 4 + n, cD = 5 + n, cX = 5 + 2 * n, cS = 6 + 2 * n;
  const head = ['Ngày', 'Khách', 'Dịch vụ'].concat(names, ['x', 'Tiền khách trả'], names, ['x', 'Tổng (đối chiếu)']);
  const tot = blankRow(), sums = new Array(n).fill(0); let tong = 0;
  rows.forEach(r => names.forEach((m, i) => { const v = r.chia[m] || 0; sums[i] += v; tong += v; }));
  tot[cT] = rows.reduce((a, r) => a + (+r.tien || 0), 0); sums.forEach((v, i) => tot[cD + i] = Math.round(v)); tot[cS] = Math.round(tong);
  const [y, m] = thang.split('-'), t1 = blankRow(), t2 = blankRow(); t1[0] = ' Bảng doanh số Kin Pet'; t2[0] = 'Tháng ' + (+m) + '/' + y;
  const aoa = [t1, t2, tot, head]; let prev = null;
  rows.forEach(r => {
    if (prev !== null && r.ngay !== prev) aoa.push(blankRow());
    const row = blankRow(), marked = String(r.ts).split(',').filter(Boolean).concat(r.tia ? [r.tia] : []);
    row[0] = r.ngay !== prev ? r.ngay : ''; row[1] = r.khach; row[2] = r.dv;
    names.forEach((nm, i) => { if (marked.indexOf(nm) >= 0) row[3 + i] = 'x'; row[cD + i] = Math.round(r.chia[nm] || 0); });
    row[cT] = r.tien; row[cS] = Math.round(Object.keys(r.chia).reduce((a, k) => a + r.chia[k], 0));
    aoa.push(row); prev = r.ngay;
  });
  return { aoa, n, cT, cD, cS };
}
function exportData(t, thang) { logAct_(authP_(t, 'io'), 'Xuất file', 'Xuất .xlsx tháng ' + thang); return exportTable_(thang).aoa; }
function exportSheet(t, thang) {
  logAct_(authP_(t, 'io'), 'Xuất file', 'Xuất ra Google Sheet mới, tháng ' + thang);
  const x = exportTable_(thang), ss = SpreadsheetApp.create('Kin Pet - Doanh số ' + thang), sh = ss.getSheets()[0];
  sh.setName('Tháng ' + (+thang.split('-')[1]));
  sh.getRange(1, 1, x.aoa.length, x.aoa[0].length).setValues(x.aoa);
  sh.getRange(1, 1).setFontWeight('bold').setFontSize(14);
  sh.getRange(4, 1, 1, x.aoa[0].length).setFontWeight('bold').setBackground('#4f46e5').setFontColor('#ffffff').setHorizontalAlignment('center');
  sh.getRange(3, 1, 1, x.aoa[0].length).setFontWeight('bold').setBackground('#eef2ff');
  const money = '#,##0 "đ"';
  sh.getRange(3, x.cT + 1, x.aoa.length - 2, 1).setNumberFormat(money);
  sh.getRange(3, x.cD + 1, x.aoa.length - 2, x.n).setNumberFormat(money);
  sh.getRange(3, x.cS + 1, x.aoa.length - 2, 1).setNumberFormat(money);
  sh.getRange(5, 4, x.aoa.length - 4, x.n).setHorizontalAlignment('center');
  sh.setFrozenRows(4); sh.setFrozenColumns(3);
  return ss.getUrl();
}
function deleteEntry(t, id, thang) { const r = deleteEntry0_(t, id, thang); bump_(auth_(t)); return r; }
function deleteEntry0_(t, id, thang) {
  const u = authP_(t, 'nhap');
  if (!/^\d{4}-\d{2}$/.test(String(thang || ''))) throw new Error('Tháng không hợp lệ.');
  const gd = db(S.GD), d = gd.getDataRange().getValues();
  for (let i = 1; i < d.length; i++) if (d[i][0] === id) {
    if (ym(d[i][3]) !== thang) throw new Error('Không thể xóa đơn ngoài tháng đang chọn.');
    logAct_(u, 'Xóa đơn', '[T' + ym(d[i][3]) + '] Ngày ' + d[i][4] + ' · ' + d[i][6] + ' · ' + fm_(d[i][9]) + (d[i][5] ? ' · khách: ' + d[i][5] : ''));
    gd.deleteRow(i + 1); return true;
  }
  throw new Error('Không tìm thấy đơn.');
}

/* ---------- Xếp ca làm ---------- */
function xcSh_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(S.XC);
  if (!sh) { sh = ss.insertSheet(S.XC); sh.appendRow(['Thang', 'Json']); sh.getRange('A:A').setNumberFormat('@'); }
  return sh;
}
function xc_(thang) {
  const r = xcSh_().getDataRange().getValues().slice(1).find(x => ym(x[0]) === thang);
  return r ? JSON.parse(r[1] || 'null') : null;
}
function saveXC(t, thang, xc) { const r = saveXC0_(t, thang, xc); bump_(auth_(t)); return r; }
function saveXC0_(t, thang, xc) {
  const u = authP_(t, 'xc'), cc = CacheService.getScriptCache();
  if (!cc.get('xl_' + u.sid)) { cc.put('xl_' + u.sid, '1', 120); logAct_(u, 'Xếp ca', 'Cập nhật bảng xếp ca tháng ' + thang); }
  const sh = xcSh_(), d = sh.getDataRange().getValues(), i = d.findIndex((r, n) => n > 0 && ym(r[0]) === thang), row = [thang, JSON.stringify(xc)];
  if (i < 0) sh.getRange(sh.getLastRow() + 1, 1, 1, 2).setValues([row]); else sh.getRange(i + 1, 1, 1, 2).setValues([row]);
  return true;
}
function cfgGet_(k) { const r = vals(S.CH).find(x => x[0] === k); return r ? r[1] : ''; }
function cfgSet_(k, v) {
  const sh = db(S.CH), i = sh.getDataRange().getValues().findIndex(x => x[0] === k);
  if (i < 0) sh.appendRow([k, v]); else sh.getRange(i + 1, 2).setValue(v);
}
function getXCPublic(t) {
  auth_(t);
  const tok = String(cfgGet_('XCToken') || '');
  return { on: cfgGet_('XCPublic') === true, url: tok ? ScriptApp.getService().getUrl() + '?loai=xc&k=' + tok : '' };
}
function setXCPublic(t, on) {
  logAct_(auth_(t, true), 'Công khai', (on ? 'Bật' : 'Tắt') + ' công khai bảng xếp ca');
  const wasOn = cfgGet_('XCPublic') === true;
  if (on && (!wasOn || !cfgGet_('XCToken'))) cfgSet_('XCToken', Utilities.getUuid().replace(/-/g, ''));
  if (!on) cfgSet_('XCToken', '');
  cfgSet_('XCPublic', !!on);
  return getXCPublic(t);
}
function getPublicXC(k) {
  const tok = String(cfgGet_('XCToken') || '');
  if (cfgGet_('XCPublic') !== true || !tok || String(k) !== tok) throw new Error('Liên kết không hợp lệ hoặc bảng xếp ca đã tắt công khai.');
  const thang = Utilities.formatDate(new Date(), TZ, 'yyyy-MM');
  const staff = vals(S.NV).filter(r => ym(r[0]) === thang).map(r => ({ ten: r[1], mau: r[3] }));
  return { thang, staff, xc: xc_(thang) || { ca: [{ id: 'a1', co: 'Cửa hàng 1', s: '08:00', e: '12:00' }, { id: 'a2', co: 'Cửa hàng 1', s: '13:00', e: '18:00' }, { id: 'a3', co: 'Cửa hàng 1', s: '18:00', e: '22:00' }], gan: {} } };
}

/* ---------- Báo cáo & công khai ---------- */
function bc_(thang) {
  const agg = {}; let total = 0; const rs = rows_(thang);
  rs.forEach(r => Object.keys(r.chia).forEach(m => {
    agg[m] = agg[m] || { ten: m, soDon: 0, ds: 0 }; agg[m].soDon++; agg[m].ds += r.chia[m]; total += r.chia[m];
  }));
  return { soDon: rs.filter(r => Object.keys(r.chia).length).length, total, rows: Object.keys(agg).map(k => agg[k]).sort((a, b) => b.ds - a.ds) };
}
function pub_(key) {
  const r = vals(S.CK).find(x => String(x[0]) === key);
  return { on: !!(r && r[1] === true), token: r ? r[2] : '' };
}
const link_ = (loai, thang, tok) => ScriptApp.getService().getUrl() + '?loai=' + loai + '&thang=' + thang + '&k=' + tok;
function pubOut_(loai, thang) { const p = pub_(loai + ':' + thang); return { on: p.on, url: p.token ? link_(loai, thang, p.token) : '' }; }
function report(t, thang) {
  const u = authP_(t, 'bc|fn');
  const can = tab => u.role === 'chu' || (u.perm || []).indexOf(tab) >= 0;
  const emptyBan = { soDon: 0, tong: 0, tra: 0, con: 0, pt: {}, no: [], sp: [] };
  return { bc: bc_(thang), ban: (can('ban') || can('fn')) ? ban_(thang) : emptyBan, pub: { bc: pubOut_('bc', thang) } };
}
function setPublish(t, loai, thang, on, renew) {
  logAct_(auth_(t, true), 'Công khai', (on ? (renew ? 'Tạo link mới ' : 'Bật ') : 'Tắt ') + 'công khai báo cáo doanh số tháng ' + thang);
  const key = loai + ':' + thang, s = db(S.CK), d = s.getDataRange().getValues();
  let i = d.findIndex((r, n) => n > 0 && String(r[0]) === key);
  const wasOn = i >= 0 && d[i][1] === true;
  let tok = i >= 0 ? String(d[i][2] || '') : '';
  if (!on) tok = '';
  else if (!tok || renew || !wasOn) tok = Utilities.getUuid().replace(/-/g, '');
  if (i < 0) { i = d.length; s.getRange(i + 1, 1).setNumberFormat('@'); }
  s.getRange(i + 1, 1, 1, 3).setValues([[key, !!on, tok]]);
  return true;
}
function publicPage_(p) {
  const thang = String(p.thang), loai = 'bc', pb = pub_(loai + ':' + thang);
  const esc = x => String(x).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const money = n => String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.') + ' đ';
  let body;
  if (!pb.on || pb.token !== p.k) body = '<p>Bảng này không công khai hoặc liên kết đã hết hạn.</p>';
  else {
    const r = bc_(thang);
    body = '<h2>Doanh số tháng ' + esc(thang) + '</h2><p>Chỉ xem · ' + r.soDon + ' đơn · Tổng: <b>' + money(r.total) + '</b></p><table><tr><th>Nhân viên</th><th>Số đơn</th><th>Doanh số</th></tr>' +
      r.rows.map(x => '<tr><td>' + esc(x.ten) + '</td><td>' + x.soDon + '</td><td>' + money(x.ds) + '</td></tr>').join('') + '</table>';
  }
  return '<!DOCTYPE html><html><head><meta charset="utf-8"><style>body{font-family:Inter,Arial,sans-serif;max-width:760px;margin:20px auto;padding:0 12px}table{border-collapse:collapse;width:100%}td,th{border:1px solid #e2e8f0;padding:10px;text-align:right}td:first-child,th:first-child{text-align:left}th{background:#4f46e5;color:#fff}</style></head><body>' + body + '</body></html>';
}

/* ---------- Chủ cửa hàng: quản lý tài khoản ---------- */
function listManagers(t) {
  auth_(t, true);
  return { rate: getRate_(), list: vals(S.QL).map(x => ({ ma: x[0], ten: x[1], role: x[3], active: x[4] === true, perm: permOf_(x[3], x[5]) })) };
}
function saveManager(t, s) {
  logAct_(auth_(t, true), 'Tài khoản', 'Lưu tài khoản ' + s.ma + ' (' + (s.role === 'chu' ? 'chủ' : s.role === 'nhanvien' ? 'nhân viên' : 'quản lý') + (Array.isArray(s.perm) ? ', cập nhật phân quyền' : '') + (s.active === false ? ', khóa' : '') + (s.pin ? ', đổi PIN' : '') + ')');
  const ma = String(s.ma).trim().toLowerCase(), ten = String(s.ten).trim(), pin = String(s.pin || '').trim();
  if (!/^[a-z0-9_.]{2,20}$/.test(ma)) throw new Error('Mã gồm chữ không dấu, số, 2-20 ký tự.');
  if (!ten) throw new Error('Nhập tên.');
  if (pin && !/^\d{4,8}$/.test(pin)) throw new Error('PIN gồm 4-8 chữ số.');
  const sh = db(S.QL), d = sh.getDataRange().getValues(), i = d.findIndex((x, n) => n > 0 && String(x[0]).toLowerCase() === ma);
  const role = ['chu', 'nhanvien'].indexOf(s.role) >= 0 ? s.role : 'quanly';
  if (sh.getLastColumn() < 6) sh.getRange(1, 6).setValue('Quyen');
  const perm = Array.isArray(s.perm) ? s.perm.filter(x => ALL_TABS.indexOf(x) >= 0) : null;
  if (i < 0) {
    if (!pin) throw new Error('Tài khoản mới cần có mã PIN.');
    sh.appendRow([ma, ten, hash_(ma, pin), role, s.active !== false, JSON.stringify(perm || permOf_(role, ''))]);
  } else {
    sh.getRange(i + 1, 2).setValue(ten);
    if (pin) sh.getRange(i + 1, 3).setValue(hash_(ma, pin));
    sh.getRange(i + 1, 4, 1, 2).setValues([[role, s.active !== false]]);
    if (perm) sh.getRange(i + 1, 6).setValue(JSON.stringify(perm));
  }
  const raw = perm ? JSON.stringify(perm) : (i >= 0 ? d[i][5] : '');
  const props = PropertiesService.getScriptProperties();
  props.setProperty('AUTH_VER_' + ma, String((+props.getProperty('AUTH_VER_' + ma) || 0) + 1));
  CacheService.getScriptCache().remove('perm_' + ma);
  return true;
}
function setRate(t, rate) {
  logAct_(auth_(t, true), 'Cấu hình', 'Đổi tỷ lệ thợ tỉa thành ' + rate); rate = Number(rate);
  if (!(rate >= 0 && rate <= 1)) throw new Error('Tỷ lệ phải từ 0 đến 1.');
  const i = vals(S.CH).findIndex(x => x[0] === 'TyLeTia');
  db(S.CH).getRange(i + 2, 2).setValue(rate);
  return true;
}

/* ---------- Nhật ký phiên truy cập ---------- */
function shEnsure_(name, head, txt) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(head); sh.setFrozenRows(1); if (txt) sh.getRange(txt + ':' + txt).setNumberFormat('@'); }
  return sh;
}
const psSh_ = () => shEnsure_(PS, ['SessionID', 'Ma', 'Ten', 'VaiTro', 'BatDau', 'CuoiCung']);
const nkSh_ = () => shEnsure_(NK, ['SessionID', 'ThoiGian', 'Loai', 'MoTa']);
const fm_ = n => String(Math.round(+n || 0)).replace(/\B(?=(\d{3})+(?!\d))/g, '.') + 'đ';
const dsc_ = e => 'Ngày ' + e.ngay + ' · ' + e.dv + ' · ' + fm_(e.tien) + (e.dv === 'Tỉa' && e.tia ? ' · tỉa: ' + e.tia : '') + ((e.ts || []).length ? ' · ' + e.ts.join(', ') : '') + (e.khach ? ' · khách: ' + e.khach : '');
function touch_(u) {
  if (!u || !u.row) return;
  const c = CacheService.getScriptCache(), k = 'lt_' + u.sid;
  if (c.get(k)) return;
  c.put(k, '1', 60);
  try { psSh_().getRange(u.row, 6).setValue(new Date()); } catch (e) {}
}
function logAct_(u, loai, mo) {
  if (['Truy cập thẻ', 'Phiên', 'Xuất file', 'Công khai', 'Cấu hình', 'Tài khoản'].indexOf(loai) < 0) bump_(u);
  if (!u || !u.sid) return;
  try { nkSh_().appendRow([u.sid, new Date(), loai, mo]); touch_(u); } catch (e) {}
}
function logBatch_(u, loai, list, thang) {
  if (!list.length) return;
  if (list.length <= 5) list.forEach(d => logAct_(u, loai, '[T' + thang + '] ' + d));
  else logAct_(u, loai, list.length + ' đơn (tháng ' + thang + '), ví dụ: ' + list[0]);
}
function logTab(t, ten) { logAct_(auth_(t), 'Truy cập thẻ', String(ten).slice(0, 60)); return true; }
function logout(t) {
  const c = CacheService.getScriptCache(), v = c.get('ss_' + t);
  if (!v) return true;
  const u = JSON.parse(v);
  logAct_(u, 'Phiên', 'Đăng xuất');
  try { psSh_().getRange(u.row, 6).setValue(new Date()); } catch (e) {}
  c.remove('ss_' + t);
  return true;
}
const fdt_ = d => d instanceof Date ? Utilities.formatDate(d, TZ, 'dd/MM/yyyy HH:mm:ss') : String(d);
function listSessions(t) {
  auth_(t, true);
  const sh = psSh_(), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const from = Math.max(2, sh.getLastRow() - 299), d = sh.getRange(from, 1, sh.getLastRow() - from + 1, 6).getValues(), now = Date.now();
  return d.reverse().map(r => ({ sid: r[0], ma: r[1], ten: r[2], role: r[3], bat: fdt_(r[4]), cuoi: fdt_(r[5]),
    online: r[5] instanceof Date && now - r[5].getTime() < 600000 }));
}
function getSessionLog(t, sid) {
  auth_(t, true);
  const sh = nkSh_(), last = sh.getLastRow();
  if (last < 2) return [];
  const from = Math.max(2, last - 9999);
  return sh.getRange(from, 1, last - from + 1, 4).getValues().filter(r => r[0] === sid)
    .map(r => ({ tg: fdt_(r[1]), loai: r[2], mo: r[3] }));
}

/* ---------- Đồng bộ gần thời gian thực ---------- */
function bump_(u) {
  SpreadsheetApp.flush();
  const c = CacheService.getScriptCache();
  const n = (+c.get('vn') || 0) + 1; c.put('vn', String(n), 21600);
  let va = {}; try { va = JSON.parse(c.get('va') || '{}'); } catch (e) {}
  va[n] = (u && u.sid) || 'x';
  Object.keys(va).map(Number).sort((a, b) => a - b).slice(0, -50).forEach(k => delete va[k]);
  c.put('va', JSON.stringify(va), 21600);
}
function ping(t, thang, me, since) {
  const u = auth_(t), c = CacheService.getScriptCache(), sid = u.sid || String(t).slice(0, 8), now = Date.now();
  let reg = {}; try { reg = JSON.parse(c.get('reg') || '{}'); } catch (e) {}
  if (me && me.k) c.put('pr_' + sid, JSON.stringify({ ten: u.ten, thang, k: me.k, c: me.c, tx: String(me.tx || '').slice(0, 80) }), 12);
  else c.remove('pr_' + sid);
  reg[sid] = now; Object.keys(reg).forEach(k => { if (now - reg[k] > 30000) delete reg[k]; });
  c.put('reg', JSON.stringify(reg), 120);
  const ids = Object.keys(reg).filter(k => k !== sid), got = ids.length ? c.getAll(ids.map(k => 'pr_' + k)) : {}, others = [];
  ids.forEach(k => { const v = got['pr_' + k]; if (v) { try { const p = JSON.parse(v); if (p.thang === thang) others.push(p); } catch (e) {} } });
  const n = +c.get('vn') || 0; let foreign = false;
  if (since !== null && since !== undefined) {
    if (n < since) foreign = true;
    else if (n > since) { let va = {}; try { va = JSON.parse(c.get('va') || '{}'); } catch (e) {} for (let k = since + 1; k <= n; k++) if (va[k] !== sid) foreign = true; }
  }
  return { n, foreign, others };
}

/* ---------- Danh mục hàng hóa & Doanh số bán hàng ---------- */
const hhSh_ = () => { const sh = shEnsure_('HangHoa', ['ID', 'Ten', 'PhanLoai', 'GiaNhap', 'GiaBan', 'TonKho', 'SKU', 'HinhAnh']); if (sh.getLastColumn() < 8) sh.getRange(1, 7, 1, 2).setValues([['SKU', 'HinhAnh']]); return sh; };
const banSh_ = () => { const sh = shEnsure_('BanHang', ['ID', 'ThoiGian', 'NguoiNhap', 'Thang', 'Ngay', 'KhachHang', 'SanPham', 'SoLuong', 'DonGia', 'PTTT', 'KhachTra', 'GhiChu', 'SDT', 'Items'], 'D'); if (sh.getLastColumn() < 14) sh.getRange(1, 13, 1, 2).setValues([['SDT', 'Items']]); return sh; };
const nn_ = v => (v === '' || v === null || v === undefined || isNaN(+v)) ? '' : +v;
function upsert_(sh, list, part, pre, from, guard) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const d = sh.getDataRange().getValues(), idx = {}, ids = [], news = [];
    d.forEach((r, n) => { if (n > 0) idx[r[0]] = n + 1; });
    list.forEach(e => {
      const p = part(e);
      if (e.id && idx[e.id]) {
        if (guard && !guard(d[idx[e.id] - 1], e)) throw new Error('Không thể sửa bản ghi ngoài phạm vi được phép.');
        sh.getRange(idx[e.id], from, 1, p.length).setValues([p]); ids.push(e.id);
      }
      else { const id = Utilities.getUuid(); news.push(pre(id).concat(p)); ids.push(id); }
    });
    if (news.length) sh.getRange(sh.getLastRow() + 1, 1, news.length, news[0].length).setValues(news);
    return ids;
  } finally { lock.releaseLock(); }
}
function delRow_(sh, id) {
  const d = sh.getDataRange().getValues();
  for (let i = 1; i < d.length; i++) if (d[i][0] === id) { sh.deleteRow(i + 1); return true; }
  return false;
}
function hhList(t) {
  authP_(t, 'hh|ban');
  return hhSh_().getDataRange().getValues().slice(1).map(r => ({ id: r[0], ten: r[1], loai: r[2], nhap: r[3], ban: r[4], ton: r[5], sku: r[6] || '', img: r[7] || '' }));
}
function hhSave(t, list) {
  const u = authP_(t, 'hh');
  const ids = upsert_(hhSh_(), list, e => [String(e.ten || ''), String(e.loai || ''), nn_(e.nhap), nn_(e.ban), nn_(e.ton), String(e.sku || ''), String(e.img || '')], id => [id], 2);
  logAct_(u, 'Hàng hóa', 'Lưu ' + list.length + ' mặt hàng: ' + list.slice(0, 3).map(e => e.ten).join(', ') + (list.length > 3 ? '...' : ''));
  return ids;
}
function hhDel(t, id) {
  const u = authP_(t, 'hh'), sh = hhSh_(), r = sh.getDataRange().getValues().find(x => x[0] === id);
  delRow_(sh, id); logAct_(u, 'Hàng hóa', 'Xóa mặt hàng: ' + (r ? r[1] : id)); return true;
}
function itemsOf_(r) {
  if (r[13]) { try { return JSON.parse(r[13]); } catch (e) {} }
  return (r[6] || r[7]) ? [{ sp: String(r[6] || ''), sl: +r[7] || 0, dg: +r[8] || 0 }] : [];
}
function banList(t, thang) {
  authP_(t, 'ban');
  const nm = {}; vals(S.QL).forEach(r => nm[String(r[0]).toLowerCase()] = r[1]);
  return banSh_().getDataRange().getValues().slice(1).filter(r => ym(r[3]) === thang)
    .map(r => ({ id: r[0], ngay: +r[4], khach: r[5], sdt: String(r[12] || ''), items: itemsOf_(r), tra: r[10], pt: r[9], ghichu: r[11], nguon: nm[String(r[2]).toLowerCase()] || r[2] }))
    .sort((a, b) => a.ngay - b.ngay);
}
function banSave(t, thang, list) {
  const u = authP_(t, 'ban'), old = {};
  banSh_().getRange('M:M').setNumberFormat('@');
  banSh_().getDataRange().getValues().forEach((r, n) => { if (n > 0) old[r[0]] = itemsOf_(r); });
  const norm = e => (e.items || []).filter(x => x && (x.sp || x.sl || x.dg)).map(x => ({ sp: String(x.sp || ''), sl: nn_(x.sl), dg: nn_(x.dg) }));
  const ids = upsert_(banSh_(), list, e => {
    let n = Math.round(+e.ngay); if (!(n >= 1 && n <= 31)) n = 1;
    const it = norm(e), q = it.reduce((a, x) => a + (+x.sl || 0), 0);
    return [thang, n, String(e.khach || ''), it.length === 1 ? it[0].sp : (it.length ? 'Nhiều sản phẩm' : ''), q || '', '',
      ['Tiền mặt', 'Chuyển khoản'].indexOf(e.pt) >= 0 ? e.pt : '', nn_(e.tra), String(e.ghichu || ''), String(e.sdt || '').replace(/\D/g, ''), JSON.stringify(it)];
  }, id => [id, new Date(), u.ma], 4, r => ym(r[3]) === thang);
  const dl = {}, add = (n, q) => { const k = String(n || '').trim().toLowerCase(); if (k && q) dl[k] = (dl[k] || 0) + q; };
  list.forEach(e => { ((e.id && old[e.id]) || []).forEach(x => add(x.sp, -(+x.sl || 0))); norm(e).forEach(x => add(x.sp, +x.sl || 0)); });
  adjustStock_(dl);
  logAct_(u, 'Bán hàng', '[T' + thang + '] Lưu ' + list.length + ' đơn bán hàng: ' + list.slice(0, 3).map(e => (e.khach || 'khách lẻ') + ' (' + norm(e).length + ' món)').join(', ') + (list.length > 3 ? '...' : ''));
  return ids;
}
function adjustStock_(deltas) {
  if (!Object.keys(deltas).length) return;
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = hhSh_(), d = sh.getDataRange().getValues(); let ch = false;
    for (let i = 1; i < d.length; i++) { const k = String(d[i][1]).trim().toLowerCase(); if (k in deltas) { d[i][5] = (+d[i][5] || 0) - deltas[k]; ch = true; } }
    if (ch) sh.getRange(2, 6, d.length - 1, 1).setValues(d.slice(1).map(r => [r[5]]));
  } finally { lock.releaseLock(); }
}
function banDel(t, id, thang) {
  const u = authP_(t, 'ban'), sh = banSh_(), r = sh.getDataRange().getValues().find(x => x[0] === id);
  if (!r || !/^\d{4}-\d{2}$/.test(String(thang || '')) || ym(r[3]) !== thang) throw new Error('Không tìm thấy đơn trong tháng đang chọn.');
  delRow_(sh, id);
  if (r) { const dl = {}; itemsOf_(r).forEach(x => { const k = String(x.sp || '').trim().toLowerCase(); if (k) dl[k] = (dl[k] || 0) - (+x.sl || 0); }); adjustStock_(dl); }
  logAct_(u, 'Bán hàng', 'Xóa đơn bán hàng của khách: ' + (r[5] || 'khách lẻ')); return true;
}
function ban_(thang) {
  const rows = banSh_().getDataRange().getValues().slice(1).filter(r => ym(r[3]) === thang);
  let tong = 0, tra = 0; const sp = {}, pt = {}, no = [];
  rows.forEach(r => {
    let tt = 0;
    itemsOf_(r).forEach(x => { const sl = +x.sl || 0, v = sl * (+x.dg || 0), k = x.sp || '(chưa chọn)'; tt += v; sp[k] = sp[k] || { ten: k, sl: 0, tt: 0 }; sp[k].sl += sl; sp[k].tt += v; });
    const kt = +r[10] || 0, m = r[9] || '(chưa chọn)';
    tong += tt; tra += kt; pt[m] = (pt[m] || 0) + kt;
    if (tt - kt > 0) no.push({ ngay: r[4], khach: r[5], sdt: String(r[12] || ''), con: tt - kt, ghichu: r[11] || '' });
  });
  return { soDon: rows.length, tong, tra, con: tong - tra, pt, no, sp: Object.keys(sp).map(k => sp[k]).sort((a, b) => b.tt - a.tt) };
}
function hhImport(t, rows, cong) {
  const u = authP_(t, 'hh|io'), lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = hhSh_(), d = sh.getDataRange().getValues(), bySku = {}, byName = {}, news = []; let them = 0, sua = 0;
    d.forEach((r, n) => { if (n > 0) { if (r[6]) bySku[String(r[6]).trim().toLowerCase()] = n; byName[String(r[1]).trim().toLowerCase()] = n; } });
    rows.forEach(e => {
      const ten = String(e.ten || '').trim(); if (!ten) return;
      const sk = String(e.sku || '').trim().toLowerCase(), n = (sk && bySku[sk]) || byName[ten.toLowerCase()];
      if (n) {
        const r = d[n]; while (r.length < 8) r.push('');
        r[1] = ten; if (e.loai) r[2] = e.loai;
        if (nn_(e.nhap) !== '') r[3] = nn_(e.nhap); if (nn_(e.ban) !== '') r[4] = nn_(e.ban);
        if (nn_(e.sl) !== '') r[5] = cong ? (+r[5] || 0) + nn_(e.sl) : nn_(e.sl);
        if (e.sku) r[6] = e.sku; sua++;
      } else { news.push([Utilities.getUuid(), ten, e.loai || '', nn_(e.nhap), nn_(e.ban), nn_(e.sl), e.sku || '', '']); them++; }
    });
    if (d.length > 1) sh.getRange(2, 1, d.length - 1, 8).setValues(d.slice(1).map(r => { while (r.length < 8) r.push(''); return r.slice(0, 8); }));
    if (news.length) sh.getRange(sh.getLastRow() + 1, 1, news.length, 8).setValues(news);
    const dm = dmSh_(), have = {}, nw = [];
    dm.getDataRange().getValues().slice(1).forEach(r => have[String(r[0]).toLowerCase()] = 1);
    rows.forEach(e => { const l = String(e.loai || '').trim(); if (l && !have[l.toLowerCase()]) { have[l.toLowerCase()] = 1; nw.push([l]); } });
    if (nw.length) dm.getRange(dm.getLastRow() + 1, 1, nw.length, 1).setValues(nw);
    logAct_(u, 'Hàng hóa', 'Nhập file hàng hóa: thêm ' + them + ', cập nhật ' + sua + (cong ? ' (cộng dồn tồn kho)' : ''));
    return { them, sua };
  } finally { lock.releaseLock(); }
}

/* ---------- Danh mục hàng hóa ---------- */
const dmSh_ = () => shEnsure_('DanhMuc', ['Ten']);
function dmList(t) {
  authP_(t, 'hh|ban');
  const sh = dmSh_(); let L = sh.getDataRange().getValues().slice(1).map(r => String(r[0])).filter(Boolean);
  if (!L.length) {
    const set = {}; hhSh_().getDataRange().getValues().slice(1).forEach(r => { if (r[2]) set[String(r[2])] = 1; });
    L = Object.keys(set); if (L.length) sh.getRange(2, 1, L.length, 1).setValues(L.map(x => [x]));
  }
  return L;
}
function dmAdd(t, name) {
  const u = authP_(t, 'hh'); name = String(name || '').trim();
  if (!name) throw new Error('Nhập tên danh mục.');
  if (dmList(t).some(x => x.toLowerCase() === name.toLowerCase())) throw new Error('Danh mục này đã có.');
  dmSh_().appendRow([name]); logAct_(u, 'Hàng hóa', 'Thêm danh mục: ' + name); return true;
}
/** Đổi tên danh mục và cập nhật luôn "Danh mục" của mọi sản phẩm thuộc danh mục đó */
function dmRename(t, oldN, newN) {
  const u = authP_(t, 'hh'); newN = String(newN || '').trim(); oldN = String(oldN || '');
  if (!newN) throw new Error('Nhập tên danh mục mới.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = dmSh_(), d = sh.getDataRange().getValues(), i = d.findIndex((r, n) => n > 0 && r[0] === oldN);
    if (i < 0) throw new Error('Không tìm thấy danh mục.');
    if (d.some((r, n) => n > 0 && r[0] !== oldN && String(r[0]).toLowerCase() === newN.toLowerCase())) throw new Error('Đã có danh mục tên "' + newN + '".');
    sh.getRange(i + 1, 1).setValue(newN);
    const hh = hhSh_(), h = hh.getDataRange().getValues(); let cnt = 0;
    if (h.length > 1) {
      const col = h.slice(1).map(r => { if (r[2] === oldN) { cnt++; return [newN]; } return [r[2]]; });
      hh.getRange(2, 3, col.length, 1).setValues(col);
    }
    logAct_(u, 'Hàng hóa', 'Đổi tên danh mục: ' + oldN + ' → ' + newN + ' (' + cnt + ' sản phẩm)');
    return cnt;
  } finally { lock.releaseLock(); }
}
function dmDel(t, name) {
  const u = authP_(t, 'hh');
  if (hhSh_().getDataRange().getValues().slice(1).some(r => r[2] === name)) throw new Error('Còn sản phẩm thuộc danh mục này. Hãy chuyển các sản phẩm sang danh mục khác trước khi xóa.');
  const sh = dmSh_(), d = sh.getDataRange().getValues();
  for (let i = 1; i < d.length; i++) if (d[i][0] === name) { sh.deleteRow(i + 1); logAct_(u, 'Hàng hóa', 'Xóa danh mục: ' + name); return true; }
  return false;
}

/* ---------- Ảnh sản phẩm lưu trên Google Drive ---------- */
function imgFolder_() {
  const id = cfgGet_('ImgFolder'); let f = null;
  if (id) { try { f = DriveApp.getFolderById(id); } catch (e) { f = null; } }
  if (!f) { f = DriveApp.createFolder('Kin Pet - Hình ảnh sản phẩm'); cfgSet_('ImgFolder', f.getId()); }
  return f;
}
function getImgFolder(t) { auth_(t, true); const f = imgFolder_(); return { id: f.getId(), name: f.getName(), url: f.getUrl() }; }
function setImgFolder(t, v) {
  const u = auth_(t, true), m = String(v || '').match(/[-\w]{25,}/);
  if (!m) throw new Error('Không nhận ra thư mục. Hãy dán link hoặc ID của thư mục Google Drive.');
  let f; try { f = DriveApp.getFolderById(m[0]); } catch (e) { throw new Error('Không mở được thư mục này, hãy kiểm tra quyền truy cập.'); }
  cfgSet_('ImgFolder', m[0]); logAct_(u, 'Cấu hình', 'Đổi thư mục lưu ảnh sản phẩm: ' + f.getName());
  return { id: m[0], name: f.getName(), url: f.getUrl() };
}
function uploadImg(t, fname, b64) {
  const u = authP_(t, 'hh'), blob = Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', String(fname || 'sanpham').slice(0, 80) + '.jpg');
  const f = imgFolder_().createFile(blob); f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  logAct_(u, 'Hàng hóa', 'Tải ảnh sản phẩm lên Drive: ' + f.getName());
  return 'https://drive.google.com/thumbnail?id=' + f.getId() + '&sz=w400';
}

/* ---------- Phân quyền theo phân hệ ---------- */
const ALL_TABS = ['db', 'crm', 'nhap', 'ban', 'hh', 'xc', 'nv', 'fn', 'io', 'bc'];
function permOf_(role, raw) {
  if (role === 'chu') return ALL_TABS.concat(['ql']);
  if (raw) { try { const a = JSON.parse(raw); if (Array.isArray(a)) return a; } catch (e) {} }
  return role === 'nhanvien' ? ['xc'] : ALL_TABS;
}
function authP_(t, tab) {
  const u = auth_(t);
  if (u.role !== 'chu' && !tab.split('|').some(x => (u.perm || []).indexOf(x) >= 0)) throw new Error('Bạn không có quyền sử dụng chức năng này.');
  return u;
}
