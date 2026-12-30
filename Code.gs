/**
 * NỤ CƯỜI VIỆT HƯƠNG – web bình chọn tất niên 2026
 * Mọi cài đặt nằm trong Google Sheet "Điều khiển bình chọn", không cần sửa code.
 */
var SHEET_ID = '1zUGumvTzybtVe-dScz3A6XcNuJGuX4KSf0_aTXE3Yco';
var TAB = { caiDat: 'CÀI ĐẶT', anh: 'ẢNH', phieu: 'PHIẾU', ketQua: 'KẾT QUẢ' };

/** Các hàm trang web được phép gọi. Hàm btc... và manHinh tự kiểm tra mã ban tổ chức. */
var CHO_PHEP = {
  duLieuBinhChon: duLieuBinhChon, guiPhieu: guiPhieu, anhDuPhong: anhDuPhong,
  btcDuLieu: btcDuLieu, btcTrangThai: btcTrangThai, btcAnAnh: btcAnAnh, manHinh: manHinh
};

function doPost(e) {
  var tra;
  try {
    var y = JSON.parse(e.postData.contents);
    if (!Object.prototype.hasOwnProperty.call(CHO_PHEP, y.ham)) throw new Error('Yêu cầu không đúng');
    tra = { kq: CHO_PHEP[y.ham].apply(null, y.ds || []) };
  } catch (err) { tra = { loi: String(err && err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(tra)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return ContentService.createTextOutput('Máy chủ đang chạy (bản GitHub).');
}

/* ---------- Cài đặt ---------- */

function tab_(ten) { return SpreadsheetApp.openById(SHEET_ID).getSheetByName(ten); }

function caiDat_() {
  var cache = CacheService.getScriptCache();
  var s = cache.get('caidat');
  if (s) return JSON.parse(s);
  var v = tab_(TAB.caiDat).getRange('B3:B9').getValues().map(function (r) {
    return String(r[0]).normalize('NFC').trim();
  });
  var c = {
    trangThai: v[0].toUpperCase(),
    dot: v[1] || 'Thử 1',
    dungSo: v[2] !== 'Thiết bị',
    soMax: parseInt(v[3], 10) || 200,
    thuMuc: v[4],
    ma: v[5],
    soGiai: parseInt(v[6], 10) || 5
  };
  if (['CHỜ', 'MỞ', 'ĐÓNG'].indexOf(c.trangThai) < 0) c.trangThai = 'CHỜ';
  cache.put('caidat', JSON.stringify(c), 15);
  return c;
}

function kiemTraMa_(k) {
  var c = caiDat_();
  if (!c.ma || k !== c.ma) throw new Error('Sai mã ban tổ chức');
  return c;
}

/* ---------- Ảnh ---------- */

/** Danh sách ảnh đang hiện: [{id, so, ten}] */
function dsAnh_() {
  var cache = CacheService.getScriptCache();
  var s = cache.get('anh');
  if (s) return JSON.parse(s);
  var ds = docTabAnh_().filter(function (a) { return a.con && !a.an; })
    .map(function (a) { return { id: a.id, so: a.so, ten: a.ten }; });
  cache.put('anh', JSON.stringify(ds), 60);
  return ds;
}

function docTabAnh_() {
  var sh = tab_(TAB.anh), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 6).getValues().map(function (r, i) {
    return { hang: i + 2, so: Number(r[0]), ten: String(r[1]), an: r[2] === true, file: String(r[3]), id: String(r[4]), con: r[5] === true };
  }).filter(function (a) { return a.id; });
}

/** Tên file kiểu máy ảnh thì bỏ qua, tên người thì dùng làm tên hiển thị */
function tenTuFile_(f) {
  var t = f.replace(/\.[a-z0-9]{2,5}$/i, '').replace(/_/g, ' ').normalize('NFC').trim();
  if (/^(img|dsc|dscf|dscn|mg|pxl|mvimg|screenshot|photo|image|zalo|z?\d)/i.test(t)) return '';
  return t.slice(0, 60);
}

/** Đọc thư mục Drive, thêm ảnh mới vào tab ẢNH, đánh dấu ảnh đã bị xoá khỏi thư mục */
function dongBoAnh_(c) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) return;
  try {
    var thuMuc = DriveApp.getFolderById(c.thuMuc);
    if (thuMuc.getSharingAccess() !== DriveApp.Access.ANYONE_WITH_LINK) {
      thuMuc.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    }
    var trongThuMuc = {}, files = [], it = thuMuc.getFiles();
    while (it.hasNext()) {
      var f = it.next();
      if (String(f.getMimeType()).indexOf('image/') !== 0) continue;
      var ten = f.getName(), id = f.getId();
      if (/^logo\./i.test(ten)) continue;
      trongThuMuc[id] = true;
      files.push({ id: id, ten: ten });
    }
    files.sort(function (a, b) { return a.ten < b.ten ? -1 : a.ten > b.ten ? 1 : 0; });
    var sh = tab_(TAB.anh), cu = docTabAnh_(), daCo = {}, soMax = 0;
    cu.forEach(function (a) {
      daCo[a.id] = true;
      soMax = Math.max(soMax, a.so);
      if (a.con !== !!trongThuMuc[a.id]) sh.getRange(a.hang, 6).setValue(!!trongThuMuc[a.id]);
    });
    var moi = files.filter(function (f) { return !daCo[f.id]; }).map(function (f) {
      return [++soMax, tenTuFile_(f.ten), false, f.ten, f.id, true];
    });
    if (moi.length) sh.getRange(sh.getLastRow() + 1, 1, moi.length, 6).setValues(moi);
    SpreadsheetApp.flush();
    CacheService.getScriptCache().remove('anh');
  } finally { lock.releaseLock(); }
}

/** Dùng khi điện thoại không tải được ảnh trực tiếp từ Google */
function anhDuPhong(id) {
  if (!dsAnh_().some(function (a) { return a.id === id; })) return '';
  var cache = CacheService.getScriptCache(), s = cache.get('t|' + id);
  if (s) return s;
  var b = DriveApp.getFileById(id).getThumbnail();
  if (!b) return '';
  s = 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
  if (s.length < 95000) cache.put('t|' + id, s, 3600);
  return s;
}

/* ---------- Trang bình chọn ---------- */

function duLieuBinhChon() {
  var c = caiDat_();
  return {
    trangThai: c.trangThai, dot: c.dot, dungSo: c.dungSo, soMax: c.soMax,
    anh: c.trangThai === 'MỞ' ? dsAnh_() : []
  };
}

/** p.doi = true khi khách bấm Đổi lựa chọn: ghi thêm dòng mới, khi kiểm chỉ tính dòng cuối của điện thoại đó */
function guiPhieu(p) {
  p = p || {};
  var c = caiDat_();
  if (c.trangThai !== 'MỞ') return { ok: false, ma: 'DONG' };
  if (p.dot !== c.dot) return { ok: false, ma: 'TAI_LAI' };
  var tb = String(p.tb || '');
  if (!/^[a-z0-9-]{8,40}$/.test(tb)) return { ok: false, ma: 'TAI_LAI' };
  var anh = dsAnh_().filter(function (a) { return a.id === p.anh; })[0];

  var cache = CacheService.getScriptCache(), kTb = 'd|' + c.dot + '|' + tb;
  if (p.doi === true || cache.get(kTb)) {
    var cu = phieuHopLe_(c).filter(function (r) { return r.tb === tb; })[0];
    if (cu) {
      if (p.doi !== true || cu.anh === p.anh) return { ok: true, daBau: true, anh: cu.anh };
      if (!anh) return { ok: false, ma: 'MAT_ANH' };
      tab_(TAB.phieu).appendRow([new Date(), c.dot, cu.so, tb, anh.so, anh.id]);
      cache.put(kTb, '1', 21600);
      if (c.dungSo) cache.put('s|' + c.dot + '|' + cu.so, '1', 21600);
      return { ok: true, daDoi: true, anh: anh.id };
    }
  }

  var so = '';
  if (c.dungSo) {
    if (!/^\d{1,5}$/.test(String(p.so))) return { ok: false, ma: 'SAI_SO' };
    so = parseInt(p.so, 10);
    if (so < 1 || so > c.soMax) return { ok: false, ma: 'SAI_SO' };
  }
  if (!anh) return { ok: false, ma: 'MAT_ANH' };
  var kSo = 's|' + c.dot + '|' + so;
  // Đối chiếu với tab PHIẾU, phòng khi ban tổ chức đã xoá dòng phiếu
  if (c.dungSo && cache.get(kSo) && phieuHopLe_(c).some(function (r) { return r.so === so; })) return { ok: false, ma: 'SO_DA_DUNG' };

  tab_(TAB.phieu).appendRow([new Date(), c.dot, so, tb, anh.so, anh.id]);
  var luu = {}; luu[kTb] = '1'; if (c.dungSo) luu[kSo] = '1';
  cache.putAll(luu, 21600);
  return { ok: true, anh: anh.id };
}

/* ---------- Kiểm phiếu ---------- */

/** Mỗi điện thoại một phiếu, lấy lựa chọn cuối cùng. Số bốc thăm (nếu dùng) thuộc về máy bầu trước. */
function phieuHopLe_(c) {
  var sh = tab_(TAB.phieu), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  var theoMay = {}, chuSo = {};
  sh.getRange(2, 1, n, 6).getValues().forEach(function (v, i) {
    var r = { dot: String(v[1]).normalize('NFC').trim(), so: v[2] === '' ? '' : Number(v[2]), tb: String(v[3]), anh: String(v[5]), i: i };
    if (r.dot !== c.dot || !r.tb) return;
    if (c.dungSo) {
      if (!r.so || (chuSo[r.so] && chuSo[r.so] !== r.tb)) return;
      if (theoMay[r.tb] && theoMay[r.tb].so !== r.so) return;
      chuSo[r.so] = r.tb;
    }
    if (theoMay[r.tb] && theoMay[r.tb].anh === r.anh) return;
    theoMay[r.tb] = r;
  });
  return Object.keys(theoMay).map(function (k) { return theoMay[k]; }).sort(function (a, b) { return a.i - b.i; });
}

/** Xếp theo số phiếu. Bằng phiếu thì ảnh đạt số phiếu đó trước xếp trên. */
function xepHang_(c) {
  var dem = {}, cuoi = {}, ds = phieuHopLe_(c);
  ds.forEach(function (r, i) { dem[r.anh] = (dem[r.anh] || 0) + 1; cuoi[r.anh] = i; });
  var hang = dsAnh_().map(function (a) {
    return { id: a.id, so: a.so, ten: a.ten, phieu: dem[a.id] || 0, cuoi: a.id in cuoi ? cuoi[a.id] : 1e9 };
  }).sort(function (a, b) { return b.phieu - a.phieu || a.cuoi - b.cuoi || a.so - b.so; });
  hang.forEach(function (a, i) {
    a.hang = i + 1;
    a.dongPhieu = a.phieu > 0 && hang.some(function (b) { return b !== a && b.phieu === a.phieu; });
    delete a.cuoi;
  });
  return { tong: ds.length, hang: hang };
}

/* ---------- Trang ban tổ chức ---------- */

function btcDuLieu(k, dongBo) {
  var c = kiemTraMa_(k);
  if (dongBo) dongBoAnh_(c);
  var x = xepHang_(c);
  return {
    trangThai: c.trangThai, dot: c.dot, dungSo: c.dungSo, soGiai: c.soGiai, tong: x.tong, hang: x.hang,
    an: docTabAnh_().filter(function (a) { return a.con && a.an; }).map(function (a) { return { id: a.id, so: a.so, ten: a.ten }; })
  };
}

function btcTrangThai(k, tt) {
  var c = kiemTraMa_(k);
  if (['CHỜ', 'MỞ', 'ĐÓNG'].indexOf(tt) < 0) throw new Error('Trạng thái không đúng');
  if (tt === 'MỞ') dongBoAnh_(c);
  tab_(TAB.caiDat).getRange('B3').setValue(tt);
  SpreadsheetApp.flush();
  CacheService.getScriptCache().remove('caidat');
  if (tt === 'ĐÓNG') ghiKetQua_(caiDat_());
  return btcDuLieu(k, false);
}

function btcAnAnh(k, id, an) {
  kiemTraMa_(k);
  var a = docTabAnh_().filter(function (x) { return x.id === id; })[0];
  if (a) tab_(TAB.anh).getRange(a.hang, 3).setValue(!!an);
  SpreadsheetApp.flush();
  CacheService.getScriptCache().remove('anh');
  return btcDuLieu(k, false);
}

function ghiKetQua_(c) {
  var x = xepHang_(c), sh = tab_(TAB.ketQua);
  var rows = x.hang.filter(function (a) { return a.phieu > 0; }).map(function (a) {
    return [a.hang <= c.soGiai ? 'Giải ' + a.hang : '', a.so, a.ten, a.phieu, a.dongPhieu ? 'Bằng phiếu với ảnh khác' : ''];
  });
  if (sh.getLastRow() > 2) sh.getRange(3, 1, sh.getLastRow() - 2, 5).clearContent();
  sh.getRange('A1').setValue('Kết quả đợt "' + c.dot + '", ' + x.tong + ' phiếu hợp lệ');
  if (rows.length) sh.getRange(3, 1, rows.length, 5).setValues(rows);
}

/* ---------- Màn hình hội trường ---------- */

function manHinh(k) {
  var c = kiemTraMa_(k);
  return {
    trangThai: c.trangThai,
    tong: c.trangThai === 'CHỜ' ? 0 : phieuHopLe_(c).length,
    anh: c.trangThai === 'MỞ' ? dsAnh_() : [],
    giai: c.trangThai === 'ĐÓNG' ? xepHang_(c).hang.filter(function (a) { return a.phieu > 0; }).slice(0, c.soGiai) : []
  };
}
