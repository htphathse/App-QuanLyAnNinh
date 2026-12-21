// Web app An ninh cổng: theo dõi nhập, xuất vật tư thiết bị (VT-TB) qua cổng dự án
// Giao diện: GitHub Pages (an-ninh/index.html). File này là API, dán vào Google Apps Script.
// Script Properties: SHEET_ID, FOLDER_ID (caiDat() tự đặt); tùy chọn PIN_TNAT (mã PIN mở trang Rà soát),
// GEMINI_KEY (AI đọc ảnh giấy; không có thì dùng OCR Google Drive), GEMINI_MODEL (danh sách model, cách nhau dấu phẩy).
const TZ = 'Asia/Ho_Chi_Minh';
const P = PropertiesService.getScriptProperties();
const COLS = ['ID','DuAn','Loai','TrangThai','GioVao','GioRa','BaoVeVao','BaoVeRa','ChuHang','NTP','NguoiDangKy',
  'BienSo','TaiXe','SoGiay','DuChuKy','HangHoa','SoLuong','DVT','HienTrangVao','HangCoSan',
  'AnhGiay','AnhHang','AnhVao','ANDV','ThuKho','DaiDienNTP','SLThucTe','KetQuaKiem','GhiChuKiem','GioKiem',
  'KetQuaRa','GhiChuRa','AnhRa','Co','NguoiRaSoat','GioRaSoat','GhiChuRaSoat',
  'AnhTongQuan','AnhBienSo','AnhBienSoRa','AnhCabin','AnhGam','LoaiXe','CCCD'];
// Bảng DuAn: thông tin dự án, cũng dùng điền phần đầu Sổ nhập/xuất
const DUAN_COLS = ['Ma','Ten','NTP','BaoVe','SuDung','GoiThau','DonViANDV','ToTruongANDV','FileDuLieu','TNAT','PIN_TNAT'];
// Biểu mẫu sổ (Google Sheet chuyển từ BM-QTPAT01-13/-14, thư mục AnNinhDuAn trên Drive)
const MAU_SO = { NHAP: { id: '1nHN7GG2iVbd_XPZum4pCKARnqFpUyvukGzDQwSKVgDk', tab: 'STD Nhap', ten: 'Sổ nhập ' },
  XUAT: { id: '1xMm36pgKr-VOA5s9pQLhVAegr5P0fWXsDi2UFvdSY5Q', tab: 'STD Xuat', ten: 'Sổ xuất ' } };

function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.action === 'getData') return json_({ ok: true, data: getData_(p.da, p.days) });
    if (p.action === 'photo') return json_({ ok: true, data: photo_(p.id) });
    return json_({ ok: false, error: 'Yêu cầu không hợp lệ' });
  } catch (err) { return json_({ ok: false, error: String(err && err.message || err) }); }
}

// POST text/plain, nội dung JSON {action, data}
function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents);
    const d = b.data || {};
    let r;
    if (b.action === 'vao') r = vao_(d);
    else if (b.action === 'kiem') r = kiem_(d);
    else if (b.action === 'ra') r = ra_(d);
    else if (b.action === 'rasoat') r = raSoat_(d);
    else if (b.action === 'doc') r = docGiay_(d);
    else if (b.action === 'pin') r = kiemPin_(d.DuAn, d.pin);
    else if (b.action === 'danhmuc') r = luuDanhMuc_(d);
    else throw new Error('Yêu cầu không hợp lệ');
    return json_({ ok: true, data: r });
  } catch (err) { return json_({ ok: false, error: String(err && err.message || err) }); }
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// ---------- Sheet ----------
// File chính (SHEET_ID): chỉ giữ tab DuAn (danh mục dự án). Mỗi dự án có 1 file Sheet riêng
// "AN NINH - <Mã> - <Tên>" (tab Phieu, Sổ nhập, Sổ xuất), nằm trong thư mục ảnh của dự án đó.
function ss_() { return SpreadsheetApp.openById(P.getProperty('SHEET_ID')); }
const SS_CACHE = {};
function maDa_(da) {
  da = String(da || '').trim();
  if (!da) throw new Error('Thiếu mã dự án');
  return da;
}
function ssDa_(da) {
  da = maDa_(da);
  if (SS_CACHE[da]) return SS_CACHE[da];
  const D = duAnSheet_(), v = D.getDataRange().getValues();
  const i = v.findIndex((x, k) => k > 0 && String(x[0]) === da);
  if (i < 0) throw new Error('Không có dự án ' + da + ' trong tab DuAn');
  const cId = DUAN_COLS.indexOf('FileDuLieu') + 1, cell = D.getRange(i + 1, cId);
  const id = String(cell.getRichTextValue().getLinkUrl() || v[i][cId - 1] || '').replace(/.*\/d\/([\w-]+).*/, '$1').trim();
  let ss = null;
  if (id) try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; }
  if (!ss) {
    ss = SpreadsheetApp.create('AN NINH - ' + [da, v[i][1]].filter((x, k, A) => x && A.indexOf(x) === k).join(' - '));
    const f = folderPath_(da, Date.now(), '', true);
    DriveApp.getFileById(ss.getId()).moveTo(f);
    cell.setRichTextValue(SpreadsheetApp.newRichTextValue().setText('Mở file').setLinkUrl(ss.getUrl()).build());
  }
  SS_CACHE[da] = ss;
  return ss;
}
function maDuAn_() {
  const dv = duAnSheet_().getDataRange().getValues(); dv.shift();
  return dv.filter(r => r[0] && String(r[4]) !== 'Không').map(r => String(r[0]));
}
function sheet_(name, head) {
  const ss = ss_(); let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(head); sh.setFrozenRows(1); }
  return sh;
}
// Tab Phieu: dòng 1-3 header ISO (logo, tên, ký hiệu), dòng 5 tiêu đề cột song ngữ, dữ liệu từ dòng 6
const HDR = 5, DATA1 = 6;
const NHAN = { ID: ['Mã hệ thống', 'System ID'], DuAn: ['Dự án', 'Project'], Loai: ['Loại', 'Type'], TrangThai: ['Trạng thái', 'Status'],
  GioVao: ['Giờ vào', 'Entry time'], GioRa: ['Giờ ra', 'Exit time'], BaoVeVao: ['Bảo vệ lúc vào', 'Guard (entry)'], BaoVeRa: ['Bảo vệ lúc ra', 'Guard (exit)'],
  ChuHang: ['Chủ hàng', 'Owner'], NTP: ['Nhà thầu phụ', 'Subcontractor'], NguoiDangKy: ['Người đăng ký', 'Registrant'], BienSo: ['Biển số xe', 'License plate'],
  TaiXe: ['Tài xế', 'Driver'], SoGiay: ['Số phiếu', 'Slip No.'], DuChuKy: ['Giấy đã trình ký đủ', 'Fully signed'], HangHoa: ['Hàng hóa', 'Goods'],
  SoLuong: ['Số lượng', 'Quantity'], DVT: ['Đơn vị tính', 'Unit'], HienTrangVao: ['Thùng xe lúc vào', 'Truck bed at entry'], HangCoSan: ['Hàng có sẵn trên xe', 'Goods already on truck'],
  AnhGiay: ['Ảnh giấy', 'Slip photo'], AnhHang: ['Ảnh hàng', 'Goods photo'], AnhVao: ['Ảnh thùng xe lúc vào', 'Truck bed photo (entry)'],
  ANDV: ['An ninh dịch vụ', 'Security guard'], ThuKho: ['Thủ kho', 'Storekeeper'], DaiDienNTP: ['Đại diện NTP', 'Subcontractor rep.'],
  SLThucTe: ['SL thực tế', 'Actual quantity'], KetQuaKiem: ['Kết quả kiểm', 'Check result'], GhiChuKiem: ['Ghi chú kiểm', 'Check remarks'], GioKiem: ['Giờ kiểm', 'Check time'],
  KetQuaRa: ['Kết quả lúc ra', 'Exit result'], GhiChuRa: ['Ghi chú lúc ra', 'Exit remarks'], AnhRa: ['Ảnh thùng xe lúc ra', 'Truck bed photo (exit)'],
  Co: ['Cờ cảnh báo', 'Flags'], NguoiRaSoat: ['Người rà soát', 'Reviewer'], GioRaSoat: ['Giờ rà soát', 'Review time'], GhiChuRaSoat: ['Ghi chú rà soát', 'Review remarks'],
  AnhTongQuan: ['Ảnh tổng quan xe', 'Vehicle overview photo'], AnhBienSo: ['Ảnh biển số', 'Plate photo'], AnhBienSoRa: ['Ảnh biển số lúc ra', 'Plate photo (exit)'],
  AnhCabin: ['Ảnh cabin', 'Cabin photo'], AnhGam: ['Ảnh gầm xe', 'Undercarriage photo'], LoaiXe: ['Phương tiện (ô tô/xe máy/mang tay)', 'Transport type'], CCCD: ['Số CCCD tài xế/người mang', 'Driver/carrier ID No.'] };
const RONG = { ID: 140, DuAn: 80, Loai: 70, TrangThai: 95, GioVao: 135, GioRa: 135, GioKiem: 135, GioRaSoat: 135, HangHoa: 280, SoLuong: 80, DVT: 90,
  SoGiay: 130, BienSo: 115, Co: 220, GhiChuKiem: 180, GhiChuRa: 180, GhiChuRaSoat: 180, HangCoSan: 160, CCCD: 130 };
const LOGO_URL = 'https://raw.githubusercontent.com/htphathse/App-QuanLyAnNinh/claude/project-thread-lv51fj/logo-pt.png';
const XAM = '#3A3838', NEN_TD = '#D9EAF7', TNR = 'Times New Roman';
function phieuSheet_(da) {
  const ss = ssDa_(da); let sh = ss.getSheetByName('Phieu');
  if (!sh) {
    sh = ss.insertSheet('Phieu', 0); sh.getRange(1, 1, 1, COLS.length).setValues([COLS]);
    ss.getSheets().forEach(x => { if (x.getName() !== 'Phieu' && x.getLastRow() === 0 && !/^Sổ /.test(x.getName())) ss.deleteSheet(x); });
  }
  if (String(sh.getRange(1, 1).getValue()) === 'ID') { sh.insertRowsBefore(1, HDR - 1); dinhDangPhieu_(sh); }
  else if (sh.getLastColumn() < COLS.length) nhanCot_(sh);   // bổ sung cột mới
  return sh;
}
function songNgu_(vn, en, zv, ze, dam) {
  const t = vn + '\n' + en;
  return SpreadsheetApp.newRichTextValue().setText(t)
    .setTextStyle(0, vn.length, SpreadsheetApp.newTextStyle().setFontFamily(TNR).setFontSize(zv).setBold(!!dam).setItalic(false).setForegroundColor('#000000').build())
    .setTextStyle(vn.length + 1, t.length, SpreadsheetApp.newTextStyle().setFontFamily(TNR).setFontSize(ze).setBold(!!dam).setItalic(true).setForegroundColor(XAM).build())
    .build();
}
function nhanCot_(sh) {
  const n = COLS.length;
  sh.getRange(HDR, 1, 1, n).setRichTextValues([COLS.map(c => songNgu_((NHAN[c] || [c, ''])[0], (NHAN[c] || [c, ''])[1], 12, 11, true))])
    .setBackground(NEN_TD).setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true)
    .setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(HDR, 58);
  COLS.forEach((c, i) => sh.setColumnWidth(i + 1, RONG[c] || (/^Anh/.test(c) ? 120 : 120)));
  const m = Math.max(sh.getMaxRows() - DATA1 + 1, 1), d = sh.getRange(DATA1, 1, m, n);
  d.setFontFamily(TNR).setFontSize(12).setVerticalAlignment('top').setWrap(true)
    .setBorder(true, true, true, true, true, true, '#808080', SpreadsheetApp.BorderStyle.SOLID);
  COLS.forEach((c, i) => {
    const col = sh.getRange(DATA1, i + 1, m, 1);
    if (/^Gio/.test(c)) col.setNumberFormat('dd/MM/yyyy HH:mm').setHorizontalAlignment('center');
    else if (/^Anh/.test(c)) col.setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
    else if (['Loai', 'TrangThai', 'SoLuong', 'DVT', 'SLThucTe', 'DuAn', 'DuChuKy', 'BienSo', 'SoGiay'].indexOf(c) >= 0) col.setHorizontalAlignment('center');
    else if (c === 'CCCD') col.setNumberFormat('@');
  });
}
// Header ISO (QT-ISO-01 lần 06): logo trái, tên giữa VN16/EN15 đậm, ký hiệu phải VN9/EN8 đậm
function dinhDangPhieu_(sh) {
  sh.setHiddenGridlines(true);
  nhanCot_(sh);
  sh.getRange(1, 1, HDR - 1, 16).breakApart().clearContent().setBorder(false, false, false, false, false, false);
  [1, 2, 3].forEach(r => sh.setRowHeight(r, 36)); sh.setRowHeight(4, 8);
  // Logo: ô A1:C3 ~ 290 x 108 px; x = min(290/5, 108/4,3) = 25 => logo 75 x 58 px, căn giữa, chừa vùng an toàn x
  sh.getRange('A1:C3').merge();
  sh.getImages().forEach(im => { const a = im.getAnchorCell(); if (a.getRow() <= 3 && a.getColumn() <= 3) im.remove(); });
  try {
    const W = [1, 2, 3].reduce((t, c) => t + sh.getColumnWidth(c), 0);
    sh.insertImage(UrlFetchApp.fetch(LOGO_URL).getBlob(), 1, 1, Math.max(Math.round((W - 75) / 2), 0), 25).setWidth(75).setHeight(58);
  } catch (e) { console.error('Logo: ' + e); }
  sh.getRange('D1:M3').merge().setRichTextValue(songNgu_('DỮ LIỆU THEO DÕI NHẬP XUẤT VẬT TƯ, THIẾT BỊ QUA CỔNG',
    'GATE ENTRY AND EXIT LOG OF MATERIALS AND EQUIPMENT', 16, 15, true)).setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  [['Ký hiệu: ……………', 'Reference Code:'], ['Lần ban hành: 00', 'Revision Number:'], ['Ngày ban hành: …./…./2026', 'Date of Issue:']].forEach((x, i) =>
    sh.getRange(i + 1, 14, 1, 3).merge().setRichTextValue(songNgu_(x[0], x[1], 9, 8, true)).setVerticalAlignment('middle').setWrap(true));
  sh.getRange('A1:P3').setBorder(true, true, true, true, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange('A1:C3').setBorder(null, null, null, true, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange('D1:M3').setBorder(null, null, null, true, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange('N1:P3').setBorder(null, null, null, null, null, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  sh.setFrozenRows(HDR);
  if (sh.getFrozenColumns()) sh.setFrozenColumns(0);
}
function phieuRows_(sh) {
  const n = sh.getLastRow() - DATA1 + 1;
  return n > 0 ? docVung_(sh.getRange(DATA1, 1, n, COLS.length)) : [];
}
function rowObj_(r) { const o = {}; COLS.forEach((c, i) => o[c] = r[i] instanceof Date ? r[i].getTime() : r[i]); return o; }
// Tìm phiếu: theo d.DuAn nếu có, không thì dò qua các dự án
function timPhieu_(d) {
  const ds = d.DuAn ? [d.DuAn] : maDuAn_();
  for (const m of ds) { const sh = phieuSheet_(m); try { return [sh, findRow_(sh, d.ID)]; } catch (e) {} }
  throw new Error('Không tìm thấy phiếu ' + d.ID);
}
function findRow_(sh, id) {
  const ids = sh.getRange(DATA1, 1, Math.max(sh.getLastRow() - DATA1 + 1, 1), 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) if (String(ids[i][0]) === String(id)) return i + DATA1;
  throw new Error('Không tìm thấy phiếu ' + id);
}
function setCols_(sh, row, obj) {
  Object.keys(obj).forEach(k => { const c = COLS.indexOf(k); if (c >= 0) sh.getRange(row, c + 1).setValue(obj[k]); });
}

function getData_(da, days) {
  const D = duAnSheet_();
  const dv = D.getDataRange().getValues(); dv.shift();
  const duan = dv.filter(r => r[0] && String(r[4]) !== 'Không' && (!da || String(r[0]) === String(da))).map(r => {
    const dm = danhMuc_(String(r[0]));
    return { ma: String(r[0]), ten: r[1], ntp: dm.NTP.length ? dm.NTP : split_(r[2]), baove: dm.BaoVe.length ? dm.BaoVe : split_(r[3]) };
  });
  const from = Date.now() - (Number(days) || 45) * 86400000;
  const ds = da ? [da] : duan.map(x => x.ma);
  let v = []; ds.forEach(m => { v = v.concat(phieuRows_(phieuSheet_(m))); });
  const phieu = v.map(rowObj_).filter(o => o.ID && (!da || o.DuAn === da) && (o.TrangThai !== 'DA_RA' || Number(o.GioVao) >= from));
  return { duan, phieu, now: Date.now() };
}
function duAnSheet_() {
  const sh = sheet_('DuAn', DUAN_COLS), n = sh.getLastColumn();
  if (n < DUAN_COLS.length) sh.getRange(1, n + 1, 1, DUAN_COLS.length - n).setValues([DUAN_COLS.slice(n)]);
  return sh;
}
function duAn_(ma) {
  const v = duAnSheet_().getDataRange().getValues(); v.shift();
  const r = v.find(x => String(x[0]) === String(ma)) || [];
  const o = {}; DUAN_COLS.forEach((c, i) => o[c] = r[i] === undefined ? '' : String(r[i])); return o;
}
function split_(s) { return String(s || '').split(/[,;\n]/).map(x => x.trim()).filter(Boolean); }

// ---------- Ảnh: Drive / An ninh cổng - Nhập xuất / Dự án / Năm / Tháng ----------
function folderPath_(da, t, so, chiDuAn) {
  let f = DriveApp.getFolderById(P.getProperty('FOLDER_ID'));
  const d = new Date(t);
  // Dự án / Năm / Tháng / Số phiếu (mỗi phiếu 1 thư mục ảnh); chiDuAn = chỉ lấy thư mục dự án
  (chiDuAn ? [da] : [da, Utilities.formatDate(d, TZ, 'yyyy'), Utilities.formatDate(d, TZ, 'MM'), so]).filter(Boolean).forEach(n => {
    const it = f.getFoldersByName(n); f = it.hasNext() ? it.next() : f.createFolder(n);
  });
  return f;
}
function savePhotos_(list, o, t, kind) {
  if (!list || !list.length) return '';
  const so = o.SoGiay || '', f = folderPath_(o.DuAn, Number(o.GioVao) || t, so);
  const base = (so || Utilities.formatDate(new Date(t), TZ, 'yyMMdd')) + '_' + kind + '_' + Utilities.formatDate(new Date(t), TZ, 'HHmm');
  return list.map((u, i) => {
    const m = String(u).match(/^data:(image\/\w+);base64,(.+)$/);
    if (!m) return '';
    const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], base + '_' + (i + 1) + '.jpg');
    return driveUrl_(f.createFile(blob).getId());
  }).filter(Boolean).join('\n');
}
// Số phiếu tự động: yymmdd-GN-01 (nhập) / yymmdd-GX-01 (xuất), đếm theo dự án, ngày, loại
function soPhieu_(sh, da, loai, t) {
  const pre = Utilities.formatDate(new Date(t), TZ, 'yyMMdd') + (loai === 'XUAT' ? '-GX-' : '-GN-');
  const n = phieuRows_(sh);
  const iDa = COLS.indexOf('DuAn'), iSo = COLS.indexOf('SoGiay');
  let max = 0;
  n.forEach(r => { const so = String(r[iSo] || ''); if (String(r[iDa]) === String(da) && so.indexOf(pre) === 0) max = Math.max(max, parseInt(so.slice(pre.length), 10) || 0); });
  return pre + ('0' + (max + 1)).slice(-2);
}
const ANH_COLS = ['AnhGiay','AnhHang','AnhVao','AnhRa','AnhTongQuan','AnhBienSo','AnhBienSoRa','AnhCabin','AnhGam'];
function driveUrl_(id) { return 'https://drive.google.com/file/d/' + id + '/view'; }
function driveId_(s) { const m = String(s).match(/\/d\/([\w-]+)/); return m ? m[1] : String(s).trim(); }
// Ô ảnh trong tab Phieu: mỗi dòng 1 link, bấm mở ảnh trên Drive
function linkAnh_(sh, row) {
  ANH_COLS.forEach(k => {
    const c = sh.getRange(row, COLS.indexOf(k) + 1);
    const urls = linkO_(c.getRichTextValue(), c.getValue());
    if (!urls.length) return;
    // Hiển thị gọn: "Ảnh 1", "Ảnh 2"... mỗi chữ gắn link ảnh trên Drive
    const lb = urls.map((u, i) => 'Ảnh ' + (i + 1)), txt = lb.join('\n'), b = SpreadsheetApp.newRichTextValue().setText(txt);
    let at = 0; lb.forEach((l, i) => { b.setLinkUrl(at, at + l.length, urls[i]); at += l.length + 1; });
    c.setRichTextValue(b.build());
  });
}
// Lấy các link trong 1 ô: ưu tiên link gắn trên chữ, không có thì đọc chữ (link hoặc mã ảnh)
function linkO_(rt, val) {
  const out = [];
  if (rt) rt.getRuns().forEach(x => { const u = x.getLinkUrl(); if (u && out.indexOf(u) < 0) out.push(u); });
  if (out.length) return out;
  return String(val || '').split('\n').map(x => x.trim()).filter(x => x && !/^Ảnh \d+$/.test(x)).map(x => /^https?:/.test(x) ? x : driveUrl_(x));
}
// Đọc dữ liệu phiếu: cột ảnh trả về link thật (mỗi dòng 1 link), không phải chữ "Ảnh 1"
function docVung_(rg) {
  const v = rg.getValues(), rt = rg.getRichTextValues();
  const idx = ANH_COLS.map(k => COLS.indexOf(k));
  v.forEach((row, i) => idx.forEach(j => { if (row[j] !== '' && row[j] !== null) row[j] = linkO_(rt[i][j], row[j]).join('\n'); }));
  return v;
}
// Chạy tay 1 lần: đổi mã ảnh cũ trong tab Phieu thành link bấm được
function doiLinkAnh() {
  maDuAn_().forEach(da => { const sh = phieuSheet_(da);
  for (let r = DATA1; r <= sh.getLastRow(); r++) linkAnh_(sh, r); });
}
function photo_(id) {
  const f = DriveApp.getFileById(driveId_(id));
  const root = P.getProperty('FOLDER_ID');
  // chỉ trả ảnh nằm trong thư mục dữ liệu
  let ok = false, ps = f.getParents();
  for (let k = 0; k < 6 && ps.hasNext(); k++) { const x = ps.next(); if (x.getId() === root) { ok = true; break; } ps = x.getParents(); }
  if (!ok) throw new Error('Ảnh không thuộc thư mục dữ liệu');
  const b = f.getBlob();
  return 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
}

// ---------- Nghiệp vụ ----------
function vao_(d) {
  if (!d.DuAn || !d.Loai) throw new Error('Thiếu dự án hoặc loại phiếu');
  if (!d.BienSo && d.LoaiXe !== 'Mang tay') throw new Error('Thiếu biển số xe');
  if (d.LoaiXe === 'Mang tay' && !d.TaiXe) throw new Error('Thiếu họ tên người mang hàng');
  if (d.DuChuKy !== 'Có') throw new Error('Bước 1: giấy ' + (d.Loai === 'XUAT' ? 'xuất' : 'nhập') + ' chưa trình ký đầy đủ, chưa cho xe vào cổng');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const t = Date.now();
    const o = Object.assign({}, d, { ID: 'P' + Utilities.formatDate(new Date(t), TZ, 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10),
      TrangThai: 'TRONG', GioVao: new Date(t) });
    const sh = phieuSheet_(d.DuAn);
    o.SoGiay = soPhieu_(sh, d.DuAn, d.Loai, t);
    o.AnhGiay = savePhotos_(d.AnhGiay, o, t, 'giay');
    o.AnhHang = savePhotos_(d.AnhHang, o, t, 'hang');
    o.AnhVao = savePhotos_(d.AnhVao, o, t, 'xevao');
    o.AnhTongQuan = savePhotos_(d.AnhTongQuan, o, t, 'tongquan');
    o.AnhBienSo = savePhotos_(d.AnhBienSo, o, t, 'bienso');
    sh.appendRow(COLS.map(c => o[c] === undefined ? '' : o[c]));
    linkAnh_(sh, sh.getLastRow());
    if (o.Loai !== 'XUAT') try { ghiSo_(o, t); } catch (e) { console.error('Ghi sổ nhập: ' + e); }
    return { id: o.ID, so: o.SoGiay };
  } finally { lock.releaseLock(); }
}
function kiem_(d) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const [sh, row] = timPhieu_(d);
    const o = rowObj_(docVung_(sh.getRange(row, 1, 1, COLS.length))[0]);
    if (o.TrangThai === 'DA_RA') throw new Error('Xe đã ra, không sửa được');
    const co = d.KetQuaKiem === 'Lệch' ? addFlag_(o.Co, 'Lệch khi kiểm 3 bên') : o.Co;
    setCols_(sh, row, { ANDV: d.ANDV, ThuKho: d.ThuKho, DaiDienNTP: d.DaiDienNTP, SLThucTe: d.SLThucTe,
      KetQuaKiem: d.KetQuaKiem, GhiChuKiem: d.GhiChuKiem || '', GioKiem: new Date(), TrangThai: 'DA_KIEM', Co: co });
    return { id: d.ID };
  } finally { lock.releaseLock(); }
}
function ra_(d) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const [sh, row] = timPhieu_(d);
    const o = rowObj_(docVung_(sh.getRange(row, 1, 1, COLS.length))[0]);
    if (o.TrangThai === 'DA_RA') throw new Error('Xe đã ra rồi');
    if (o.TrangThai !== 'DA_KIEM') throw new Error('Chưa kiểm đếm đủ 3 bên (bước 2)');
    const t = Date.now();
    const anh = savePhotos_(d.AnhRa, o, t, 'xera');
    const bad = d.KetQuaRa === 'Còn hàng' || d.KetQuaRa === 'Không khớp';
    let co = o.Co;
    if (bad) co = addFlag_(co, o.Loai === 'XUAT' ? 'Hàng lúc ra không khớp' : 'Xe nhập ra còn hàng');
    if (o.HienTrangVao !== 'Ở lại công trình' && t - Number(o.GioVao) > 4 * 3600000) co = addFlag_(co, 'Ở trong quá 4 giờ');
    const upd = { KetQuaRa: d.KetQuaRa, GhiChuRa: d.GhiChuRa || '', AnhRa: [o.AnhRa, anh].filter(Boolean).join('\n'), Co: co };
    [['AnhBienSoRa', 'biensora'], ['AnhCabin', 'cabin'], ['AnhGam', 'gam']].forEach(([k, n]) => {
      const v = savePhotos_(d[k], o, t, n); if (v) upd[k] = [o[k], v].filter(Boolean).join('\n'); });
    // Không khớp: giữ xe lại (chưa cho ra), chỉ ghi nhận và gắn cờ
    if (!bad) Object.assign(upd, { TrangThai: 'DA_RA', GioRa: new Date(t), BaoVeRa: d.BaoVeRa || '' });
    setCols_(sh, row, upd);
    linkAnh_(sh, row);
    if (!bad && o.Loai === 'XUAT') try { ghiSo_(Object.assign(o, upd), t); } catch (e) { console.error('Ghi sổ xuất: ' + e); }
    return { id: d.ID, giuLai: bad };
  } finally { lock.releaseLock(); }
}
// ---------- Danh mục NTP, bảo vệ của từng dự án (tab DanhMuc trong file dự án; TNAT nhập trên app) ----------
function dmSheet_(da) {
  const ss = ssDa_(da); let sh = ss.getSheetByName('DanhMuc');
  if (!sh) {
    sh = ss.insertSheet('DanhMuc');
    sh.getRange(1, 1, 1, 2).setValues([['Bảo vệ trực cổng', 'Nhà thầu phụ (NTP)']]).setFontWeight('bold').setBackground(NEN_TD)
      .setFontFamily(TNR).setHorizontalAlignment('center').setBorder(true, true, true, true, true, true);
    sh.setColumnWidths(1, 2, 260); sh.setFrozenRows(1);
    // lần đầu: lấy danh sách cũ trong tab DuAn của file chính
    const o = duAn_(da), bv = split_(o.BaoVe), ntp = split_(o.NTP), n = Math.max(bv.length, ntp.length);
    if (n) sh.getRange(2, 1, n, 2).setValues(Array.from({ length: n }, (_, i) => [bv[i] || '', ntp[i] || '']));
  }
  return sh;
}
function danhMuc_(da) {
  const sh = dmSheet_(da), n = sh.getLastRow() - 1;
  const v = n > 0 ? sh.getRange(2, 1, n, 2).getValues() : [];
  const col = j => v.map(r => String(r[j] || '').trim()).filter(Boolean);
  return { BaoVe: col(0), NTP: col(1) };
}
function luuDanhMuc_(d) {
  const k = kiemPin_(d.DuAn, d.pin);
  if (!k.ok) throw new Error('Sai mã PIN');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = dmSheet_(d.DuAn), clean = a => (a || []).map(x => String(x).trim()).filter(Boolean);
    const bv = clean(d.BaoVe), ntp = clean(d.NTP), n = Math.max(bv.length, ntp.length);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).clearContent();
    if (n) sh.getRange(2, 1, n, 2).setValues(Array.from({ length: n }, (_, i) => [bv[i] || '', ntp[i] || '']));
    return { ok: true };
  } finally { lock.releaseLock(); }
}
// PIN rà soát: mỗi dự án 1 PIN riêng cho TNAT (tab DuAn, cột TNAT + PIN_TNAT).
// Script Property PIN_TNAT (nếu đặt) là PIN quản trị, mở được mọi dự án.
function kiemPin_(da, pin) {
  pin = String(pin || '').trim();
  const qt = P.getProperty('PIN_TNAT');
  if (qt && pin === qt) return { ok: true, ten: '' };
  const o = da ? duAn_(da) : {};
  const rieng = String(o.PIN_TNAT || '').trim();
  if (rieng) return pin === rieng ? { ok: true, ten: o.TNAT || '' } : { ok: false };
  return { ok: !qt };
}
function raSoat_(d) {
  const k = kiemPin_(d.DuAn, d.pin);
  if (!k.ok) throw new Error('Sai mã PIN');
  if (k.ten) d.NguoiRaSoat = k.ten;
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const [sh, row] = timPhieu_(d);
    setCols_(sh, row, { NguoiRaSoat: d.NguoiRaSoat, GioRaSoat: d.bo ? '' : new Date(), GhiChuRaSoat: d.GhiChuRaSoat || '' });
    if (d.bo) setCols_(sh, row, { NguoiRaSoat: '' });
    return { id: d.ID };
  } finally { lock.releaseLock(); }
}
function addFlag_(cur, f) { const a = split_(String(cur || '').replace(/\|/g, ',')); if (a.indexOf(f) < 0) a.push(f); return a.join(', '); }

// ---------- Đọc ảnh giấy nhập/xuất, tự điền phiếu ----------
// Có Script Property GEMINI_KEY: dùng AI Gemini (đọc cả chữ viết tay). Không có: dùng OCR sẵn có của Google Drive.
const DOC_KEYS = ['SoGiay','NguoiDangKy','ChuHang','NTP','BienSo','TaiXe','HangHoa','SoLuong','DVT','LoaiGiay'];
function docGiay_(d) {
  const m = String(d.img || '').match(/^data:(image\/\w+);base64,(.+)$/);
  if (!m) throw new Error('Ảnh giấy không hợp lệ');
  const key = P.getProperty('GEMINI_KEY');
  if (d.kind === 'bienso') return docBienSo_(key, m[1], m[2]);
  let r, nguon = key ? 'gemini' : 'ocr';
  if (key) { try { r = gemini_(key, m[1], m[2], d.loai); } catch (e) { if (!/quá tải/.test(e.message)) throw e; nguon = 'ocr'; } }
  if (!r) r = ocrDrive_(m[1], m[2]);
  // Gộp danh sách hàng thành HangHoa / SoLuong / DVT
  const items = (Array.isArray(r.Items) ? r.Items : []).filter(x => x && String(x.Ten || '').trim());
  if (items.length) {
    const num = v => parseFloat(String(v || '').replace(/\./g, '').replace(',', '.')) || 0;
    r.HangHoa = items.map((x, i) => (i + 1) + '. ' + String(x.Ten).trim() + ': ' + String(x.SL || '').trim() + ' ' + String(x.DVT || '').trim()).join('\n');
    const dv = items.map(x => String(x.DVT || '').trim().toLowerCase()).filter(Boolean);
    const same = dv.length === items.length && dv.every(x => x === dv[0]);
    if (items.length === 1) { r.HangHoa = String(items[0].Ten).trim(); r.SoLuong = String(items[0].SL || ''); r.DVT = String(items[0].DVT || ''); }
    else if (same) { r.SoLuong = String(items.reduce((a, x) => a + num(x.SL), 0)); r.DVT = items[0].DVT; }
    else { r.SoLuong = String(items.length); r.DVT = 'dòng hàng'; }
  }
  const o = {}; DOC_KEYS.forEach(k => { if (r[k] !== undefined && r[k] !== null && String(r[k]).trim() !== '') o[k] = String(r[k]).trim(); });
  o.nguon = nguon;
  o.soDong = items.length;
  return o;
}
// Gọi Gemini: thử lại khi máy chủ quá tải (503/429/500), rồi chuyển model dự phòng
function callGemini_(key, body) {
  const models = (P.getProperty('GEMINI_MODEL') || 'gemini-flash-latest,gemini-2.5-flash,gemini-flash-lite-latest').split(',').map(x => x.trim()).filter(Boolean);
  let last = null;
  for (const model of models) {
    // Tắt/giảm "suy nghĩ" của AI cho nhanh (đọc giấy không cần suy luận dài): 2.5 dùng thinkingBudget, các bản mới dùng thinkingLevel
    const tc = /2\.5/.test(model) ? (/lite/.test(model) ? null : { thinkingBudget: 0 }) : { thinkingLevel: 'minimal' };
    let think = !!tc;
    for (let k = 0; k < 3; k++) {
      const b = JSON.parse(JSON.stringify(body));
      if (think) b.generationConfig = Object.assign({}, b.generationConfig, { thinkingConfig: tc });
      const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
        method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': key }, payload: JSON.stringify(b) });
      const c = res.getResponseCode();
      if (c === 200) return { model: model, json: JSON.parse(res.getContentText()) };
      last = { code: c, text: res.getContentText().slice(0, 300), model: model };
      if (c === 400 && think && /think/i.test(last.text)) { think = false; k--; continue; } // model không nhận cấu hình: gửi lại không kèm
      if (c === 404) break;                       // model không có: sang model khác
      if ([429, 500, 503].indexOf(c) < 0) throw new Error('AI đọc giấy lỗi ' + c + ': ' + last.text);
      Utilities.sleep(1500 * (k + 1));
    }
  }
  throw new Error('AI đang quá tải, thử lại sau ít phút (mã ' + (last && last.code) + ')');
}
function docBienSo_(key, mime, b64) {
  let bs = '';
  if (key) {
    try {
      const j = callGemini_(key, { contents: [{ parts: [{ inline_data: { mime_type: mime, data: b64 } },
        { text: 'Ảnh chụp xe tải ở Việt Nam. Đọc biển số xe, trả về JSON {"BienSo": "..."} dạng 51C-123.45 hoặc 51C-1234. Không thấy rõ thì để chuỗi rỗng, không đoán.' }] }],
        generationConfig: { responseMimeType: 'application/json', temperature: 0 } }).json;
      const t = ((((j.candidates || [])[0] || {}).content || {}).parts || []).map(x => x.text || '').join('').replace(/^```(?:json)?\s*|\s*```$/g, '');
      bs = String((JSON.parse(t) || {}).BienSo || '');
    } catch (e) { if (!/quá tải/.test(e.message)) throw e; }
  }
  if (!bs) bs = ocrDrive_(mime, b64).BienSo || '';
  return { BienSo: bs.toUpperCase().trim(), nguon: key ? 'gemini' : 'ocr' };
}
function gemini_(key, mime, b64, loai) {
  const prompt = 'Ảnh chụp phiếu đăng ký mang vật tư thiết bị vào/ra công trường xây dựng (Việt Nam), có chữ in và chữ viết tay. ' +
    'Đọc kỹ và trả về MỘT đối tượng JSON với các khóa: ' +
    'SoGiay (số phiếu nếu có), NguoiDangKy (người đại diện / người đăng ký), ' +
    'ChuHang ("Phước Thành" nếu dòng "Chúng tôi là" ghi BCH, Ban chỉ huy, Phước Thành hoặc không có nhà thầu; "NTP" nếu là nhà thầu phụ), ' +
    'NTP (tên nhà thầu phụ ở ô "Nhà thầu" nếu có), BienSo (biển số xe nếu có, dạng 51C-123.45), TaiXe (tài xế nếu có), ' +
    'LoaiGiay ("VAO" nếu ô Vào được đánh dấu, "RA" nếu ô Ra được đánh dấu, rỗng nếu không rõ), ' +
    'Items (mảng MỌI dòng trong bảng danh sách hàng, mỗi phần tử {"Ten": tên hàng, "SL": số lượng đúng như ghi, "DVT": đơn vị}). ' +
    'Không đọc được thì để chuỗi rỗng. Không bịa thông tin.';
  const j = callGemini_(key, { contents: [{ parts: [{ inline_data: { mime_type: mime, data: b64 } }, { text: prompt }] }],
    generationConfig: { responseMimeType: 'application/json', temperature: 0 } }).json;
  const parts = (((j.candidates || [])[0] || {}).content || {}).parts || [];
  const txt = parts.map(x => x.text || '').join('').trim().replace(/^```(?:json)?\s*|\s*```$/g, '');
  try { const o = JSON.parse(txt); return Array.isArray(o) ? o[0] || {} : o; } catch (e) { throw new Error('AI trả kết quả không đọc được'); }
}
// Kiểm tra nhanh trong trình soạn thảo: chọn hàm này, bấm Chạy, xem Nhật ký
function kiemTraGemini() {
  const key = P.getProperty('GEMINI_KEY');
  if (!key) { Logger.log('CHƯA có GEMINI_KEY trong Thuộc tính tập lệnh → app đang dùng OCR Drive'); return; }
  try { const r = callGemini_(key, { contents: [{ parts: [{ text: 'Trả lời đúng 1 chữ: OK' }] }] });
    Logger.log('Mã 200, model ' + r.model + ': ' + JSON.stringify(r.json).slice(0, 200)); }
  catch (e) { Logger.log('Lỗi: ' + e.message); }
}
function ocrDrive_(mime, b64) {
  const tok = ScriptApp.getOAuthToken(), bd = 'xx' + Date.now();
  const body = Utilities.newBlob('--' + bd + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' +
    JSON.stringify({ name: 'ocr_tam_' + Date.now(), mimeType: 'application/vnd.google-apps.document' }) +
    '\r\n--' + bd + '\r\nContent-Type: ' + mime + '\r\n\r\n').getBytes()
    .concat(Utilities.base64Decode(b64)).concat(Utilities.newBlob('\r\n--' + bd + '--').getBytes());
  const up = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&ocrLanguage=vi', {
    method: 'post', contentType: 'multipart/related; boundary=' + bd, payload: body, headers: { Authorization: 'Bearer ' + tok }, muteHttpExceptions: true });
  if (up.getResponseCode() !== 200) throw new Error('OCR lỗi ' + up.getResponseCode());
  const id = JSON.parse(up.getContentText()).id;
  let t = '';
  try { t = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id + '/export?mimeType=text/plain', { headers: { Authorization: 'Bearer ' + tok } }).getContentText(); }
  finally { UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id, { method: 'delete', headers: { Authorization: 'Bearer ' + tok }, muteHttpExceptions: true }); }
  return parseOcr_(t);
}
function parseOcr_(t) {
  const o = {}, g = (re) => { const x = t.match(re); return x ? x[x.length - 1].trim() : ''; };
  const bs = t.toUpperCase().match(/\b(\d{2}[A-Z]{1,2}\d?)\s*[-.]?\s*(\d{3}[.,]?\d{2}|\d{4})\b/);
  if (bs) o.BienSo = bs[1] + '-' + bs[2].replace(',', '.');
  o.SoGiay = g(/(?:Số phiếu|Số|So|No\.?)\s*[:.]?\s*([A-Z0-9][A-Z0-9\/\-.]{1,20})/i);
  o.TaiXe = g(/(?:Tài xế|Lái xe|Người giao(?: hàng)?|Người vận chuyển)\s*[:.]?\s*([^\n]{2,40})/i);
  o.NguoiDangKy = g(/(?:Người lập(?: phiếu)?|Người đề nghị|Người nhận)\s*[:.]?\s*([^\n]{2,40})/i);
  o.NTP = g(/(?:Nhà thầu phụ|Đơn vị|NTP)\s*[:.]?\s*([^\n]{2,60})/i);
  o.HangHoa = g(/(?:Tên (?:vật tư|hàng(?: hóa)?)|Vật tư|Hàng hóa)\s*[:.]?\s*([^\n]{2,80})/i);
  o.SoLuong = g(/(?:Số lượng|SL)\s*[:.]?\s*([\d.,]+)/i);
  return o;
}

// ---------- Sổ theo dõi nhập / xuất VT-TB (BM-QTPAT01-13 / -14) để in, ký định kỳ ----------
// Mỗi dự án 2 tab: "Sổ nhập <Mã>" (ghi khi xe nhập vào cổng), "Sổ xuất <Mã>" (ghi khi xe xuất ra khỏi cổng).
// Mỗi dòng hàng trên giấy = 1 dòng sổ. Cột Tài xế ký / BVDV ký để trống, ký tay trên bản in.
const SO_DONG1 = 7;
function soSheet_(da, loai) {
  const m = MAU_SO[loai === 'XUAT' ? 'XUAT' : 'NHAP'], ss = ssDa_(da), ten = m.ten + da;
  let sh = ss.getSheetByName(ten);
  if (sh) return sh;
  sh = SpreadsheetApp.openById(m.id).getSheetByName(m.tab).copyTo(ss).setName(ten);
  const last = sh.getMaxRows();
  if (last >= SO_DONG1) sh.getRange(SO_DONG1, 1, last - SO_DONG1 + 1, 14).clearContent();
  const da_ = duAn_(da);
  const nhan = (a1, v) => { const c = sh.getRange(a1); const l = String(c.getValue()).split(':')[0]; c.setValue(l + ': ' + (v || '')); };
  nhan('A4', [da_.Ma, da_.Ten].filter((x, k, A) => x && A.indexOf(x) === k).join(' - '));
  nhan('A5', da_.GoiThau);
  nhan('H4', da_.DonViANDV);
  nhan('H5', da_.ToTruongANDV);
  sh.getRange(SO_DONG1, 1, sh.getMaxRows() - SO_DONG1 + 1, 14).setHorizontalAlignment('left').setVerticalAlignment('middle').setWrap(true);
  sh.setFrozenRows(6); // in: lặp lại 6 dòng đầu mỗi trang
  return sh;
}
// Dòng hàng từ ô HangHoa: "1. Tên: 100 Cây" (nhiều dòng) hoặc 1 dòng + SoLuong/DVT
function dongHang_(o) {
  const lines = String(o.HangHoa || '').split('\n').map(x => x.trim()).filter(Boolean);
  const out = [];
  lines.forEach(l => {
    const m = l.match(/^\s*\d+[.)]\s*(.+?)\s*:\s*([\d.,]+)\s*(.*)$/);
    if (m) out.push({ ten: m[1], sl: soVN_(m[2]), dvt: m[3] });
    else out.push({ ten: l.replace(/^\s*\d+[.)]\s*/, ''), sl: null, dvt: '' });
  });
  if (out.length === 1 && out[0].sl === null) { out[0].sl = soVN_(o.SoLuong); out[0].dvt = o.DVT || ''; }
  if (!out.length) out.push({ ten: '', sl: soVN_(o.SoLuong), dvt: o.DVT || '' });
  return out;
}
function soVN_(v) {
  let s = String(v === undefined || v === null ? '' : v).trim();
  if (!s) return null;
  if (/^\d{1,3}(\.\d{3})+$/.test(s)) s = s.replace(/\./g, '');   // 1.000 = một nghìn
  s = s.replace(',', '.');
  const n = Number(s); return isNaN(n) ? null : n;
}
function slChu_(n) {
  if (n === null || n === undefined) return '';
  const chu = docSo_(n);
  return String(n).replace('.', ',') + ' (' + chu.charAt(0).toUpperCase() + chu.slice(1) + ')';
}
// Đọc số thành chữ tiếng Việt (số nguyên và phần thập phân)
function docSo_(n) {
  const cs = ['không','một','hai','ba','bốn','năm','sáu','bảy','tám','chín'];
  const ba = (x, du) => {
    const t = Math.floor(x / 100), c = Math.floor(x % 100 / 10), d = x % 10, r = [];
    if (du || t) r.push(cs[t] + ' trăm');
    if (c > 1) r.push(cs[c] + ' mươi'); else if (c === 1) r.push('mười'); else if (d && (du || t)) r.push('lẻ');
    if (d) r.push(d === 1 && c > 1 ? 'mốt' : d === 5 && c ? 'lăm' : d === 4 && c > 1 ? 'tư' : cs[d]);
    return r.join(' ');
  };
  const nguyen = (x) => {
    if (x === 0) return 'không';
    const dv = ['', ' nghìn', ' triệu', ' tỷ'], g = [];
    while (x > 0) { g.push(x % 1000); x = Math.floor(x / 1000); }
    const r = [];
    for (let i = g.length - 1; i >= 0; i--) if (g[i]) r.push(ba(g[i], i < g.length - 1) + dv[i % 4] + (i >= 4 && i % 4 === 0 ? '' : ''));
    return r.join(' ').replace(/\s+/g, ' ').trim();
  };
  const s = String(n).split('.');
  let out = nguyen(parseInt(s[0], 10) || 0);
  if (s[1]) out += ' phẩy ' + (/^0/.test(s[1]) ? s[1].split('').map(c => cs[c]).join(' ') : nguyen(parseInt(s[1], 10)));
  return out;
}
function ghiSo_(o, t) {
  const loai = o.Loai === 'XUAT' ? 'XUAT' : 'NHAP';
  const sh = soSheet_(o.DuAn, loai);
  const tg = loai === 'XUAT' ? (o.GioRa || t) : (o.GioVao || t);
  const gio = Utilities.formatDate(new Date(Number(tg) || tg), TZ, 'dd/MM/yyyy HH:mm');
  const dv = o.ChuHang === 'NTP' ? (o.NTP || 'NTP') : 'BCH Phước Thành';
  const ghiChu = [o.Co, loai === 'NHAP' && o.HienTrangVao === 'Ở lại công trình' ? 'Phương tiện này là thiết bị nhập vào công trình' : '', o.KetQuaKiem === 'Lệch' ? 'Lệch khi kiểm: ' + (o.GhiChuKiem || '') : ''].filter(Boolean).join('; ');
  // dòng trống đầu tiên từ dòng 7 (theo cột STT)
  const n = Math.max(sh.getLastRow() - SO_DONG1 + 1, 0);
  const stt = n ? sh.getRange(SO_DONG1, 1, n, 1).getValues().map(r => r[0]) : [];
  let row = SO_DONG1 + stt.length; while (row > SO_DONG1 && stt[row - SO_DONG1 - 1] === '') row--;
  let so = 0; stt.forEach(x => { if (typeof x === 'number') so = Math.max(so, x); });
  const hang = dongHang_(o);
  const can = row + hang.length - 1;
  if (can > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), can - sh.getMaxRows());
  const mau = sh.getRange(SO_DONG1, 1, 1, 14);
  const vals = hang.map((h, i) => [so + i + 1, gio, dv, o.LoaiXe || '', o.BienSo || '', h.ten, h.dvt, slChu_(h.sl),
    o.SoGiay || '', o.TaiXe || '', o.CCCD ? "'" + o.CCCD : '', '', '', i === 0 ? ghiChu : '']);
  const rg = sh.getRange(row, 1, vals.length, 14);
  if (row > SO_DONG1) { mau.copyTo(rg, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false); sh.setRowHeights(row, vals.length, sh.getRowHeight(SO_DONG1)); }
  rg.setValues(vals);
  rg.setWrap(true).setHorizontalAlignment('left').setVerticalAlignment('middle');
}
// Căn giữa (ngang + dọc) toàn bộ dữ liệu các sổ nhập/xuất đã có (caiDat gọi)
function canGiuaSo() {
  maDuAn_().forEach(da => {
    try {
      ssDa_(da).getSheets().forEach(sh => {
        if (!/^Sổ (nhập|xuất) /.test(sh.getName())) return;
        const n = sh.getMaxRows() - SO_DONG1 + 1;
        if (n > 0) sh.getRange(SO_DONG1, 1, n, 14).setHorizontalAlignment('left').setVerticalAlignment('middle').setWrap(true);
      });
    } catch (e) { console.error('Căn giữa sổ ' + da + ': ' + e); }
  });
}
// Chạy tay khi cần: dựng lại toàn bộ sổ nhập/xuất từ tab Phieu (xóa các tab "Sổ ..." cũ rồi ghi lại)
function taoLaiSo() { return maDuAn_().reduce((t, da) => t + taoLaiSoDa_(da), 0); }
function taoLaiSoDa_(da) {
  const ss = ssDa_(da), sh = phieuSheet_(da);
  ss.getSheets().forEach(s => { if (/^Sổ (nhập|xuất) /.test(s.getName())) ss.deleteSheet(s); });
  soSheet_(da, 'NHAP'); soSheet_(da, 'XUAT');
  const v = phieuRows_(sh);
  const ds = v.map(rowObj_).filter(o => o.ID && (o.Loai !== 'XUAT' || o.TrangThai === 'DA_RA'));
  ds.sort((a, b) => (a.Loai === 'XUAT' ? Number(a.GioRa) : Number(a.GioVao)) - (b.Loai === 'XUAT' ? Number(b.GioRa) : Number(b.GioVao)));
  ds.forEach(o => ghiSo_(o, Date.now()));
  return ds.length;
}

// Chạy 1 lần trong trình soạn thảo để tạo các tab và dữ liệu mẫu
function caiDat() {
  // ID Sheet và thư mục ảnh trên Drive htphathse (tạo 2026-12-15); đổi ở đây nếu chuyển nơi lưu
  if (!P.getProperty('SHEET_ID')) P.setProperty('SHEET_ID', '1ZjQx3lbMtir87Ix-yHTYKLd190Avj9C1zJUBg8WJ8FY');
  if (!P.getProperty('FOLDER_ID')) P.setProperty('FOLDER_ID', '1C31zpAjfMBWh7t5uVlVFZoW6clk2beoj');
  const D = duAnSheet_();
  if (D.getLastRow() < 2) D.appendRow(['DEMO', 'Dự án mẫu', 'NTP A, NTP B', 'Bảo vệ 1, Bảo vệ 2', 'Có', 'Gói thầu mẫu', 'Công ty ANDV mẫu', 'Tổ trưởng mẫu']);
  // Mỗi dự án: tạo file riêng (Phieu, Sổ nhập, Sổ xuất) nếu chưa có
  maDuAn_().forEach(da => { phieuSheet_(da); soSheet_(da, 'NHAP'); soSheet_(da, 'XUAT'); });
  chuyenDuLieuCu_();
  rutGonLink();
  canGiuaSo();
}
// Đổi link dài thành chữ ngắn bấm được: cột FileDuLieu (tab DuAn) = "Mở file", cột ảnh (tab Phieu) = "Ảnh 1, Ảnh 2"
function rutGonLink() {
  maDuAn_().forEach(da => ssDa_(da));
  const D = duAnSheet_(), c = DUAN_COLS.indexOf('FileDuLieu') + 1;
  for (let r = 2; r <= D.getLastRow(); r++) {
    const cell = D.getRange(r, c), u = cell.getRichTextValue().getLinkUrl() || String(cell.getValue() || '');
    if (/^https?:/.test(u)) cell.setRichTextValue(SpreadsheetApp.newRichTextValue().setText('Mở file').setLinkUrl(u).build());
  }
  doiLinkAnh();
}
// Bản cũ ghi mọi dự án vào tab Phieu của file chính: chuyển sang file từng dự án, rồi đổi tên tab cũ
function chuyenDuLieuCu_() {
  const ss = ss_(), cu = ss.getSheetByName('Phieu');
  if (!cu) return 0;
  const d1 = String(cu.getRange(1, 1).getValue()) === 'ID' ? 2 : DATA1, n = cu.getLastRow() - d1 + 1;
  const v = n > 0 ? cu.getRange(d1, 1, n, COLS.length).getValues() : [];
  const daList = {};
  v.forEach(r => {
    const o = rowObj_(r); if (!o.ID || !o.DuAn) return;
    const sh = phieuSheet_(o.DuAn);
    try { findRow_(sh, o.ID); return; } catch (e) {}
    sh.appendRow(r); linkAnh_(sh, sh.getLastRow()); daList[o.DuAn] = 1;
  });
  Object.keys(daList).forEach(da => taoLaiSoDa_(da));
  ss.getSheets().forEach(s => { if (/^Sổ (nhập|xuất) /.test(s.getName())) ss.deleteSheet(s); });
  cu.setName('Phieu (cũ - đã chuyển sang file dự án)');
  return v.length;
}
// Chạy tay khi muốn định dạng lại tab Phieu (header ISO, độ rộng cột, khung)
function dinhDangLaiPhieu() { maDuAn_().forEach(da => dinhDangPhieu_(phieuSheet_(da))); }
