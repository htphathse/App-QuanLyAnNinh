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
  'AnhTongQuan','AnhBienSo','AnhBienSoRa','AnhCabin','AnhGam'];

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
    else if (b.action === 'pin') r = { ok: !P.getProperty('PIN_TNAT') || String(d.pin) === P.getProperty('PIN_TNAT') };
    else throw new Error('Yêu cầu không hợp lệ');
    return json_({ ok: true, data: r });
  } catch (err) { return json_({ ok: false, error: String(err && err.message || err) }); }
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// ---------- Sheet ----------
function ss_() { return SpreadsheetApp.openById(P.getProperty('SHEET_ID')); }
function sheet_(name, head) {
  const ss = ss_(); let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(head); sh.setFrozenRows(1); }
  return sh;
}
function phieuSheet_() {
  const sh = sheet_('Phieu', COLS);
  // Bổ sung cột mới vào tiêu đề nếu sheet tạo từ bản cũ
  const n = sh.getLastColumn();
  if (n < COLS.length) sh.getRange(1, n + 1, 1, COLS.length - n).setValues([COLS.slice(n)]);
  return sh;
}
function rowObj_(r) { const o = {}; COLS.forEach((c, i) => o[c] = r[i] instanceof Date ? r[i].getTime() : r[i]); return o; }
function findRow_(sh, id) {
  const ids = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) if (String(ids[i][0]) === String(id)) return i + 2;
  throw new Error('Không tìm thấy phiếu ' + id);
}
function setCols_(sh, row, obj) {
  Object.keys(obj).forEach(k => { const c = COLS.indexOf(k); if (c >= 0) sh.getRange(row, c + 1).setValue(obj[k]); });
}

function getData_(da, days) {
  const D = sheet_('DuAn', ['Ma', 'Ten', 'NTP', 'BaoVe', 'SuDung']);
  const dv = D.getDataRange().getValues(); dv.shift();
  const duan = dv.filter(r => r[0] && String(r[4]) !== 'Không').map(r => ({
    ma: String(r[0]), ten: r[1], ntp: split_(r[2]), baove: split_(r[3]) }));
  const sh = phieuSheet_();
  const from = Date.now() - (Number(days) || 45) * 86400000;
  const v = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, COLS.length).getValues() : [];
  const phieu = v.map(rowObj_).filter(o => o.ID && (!da || o.DuAn === da) && (o.TrangThai !== 'DA_RA' || Number(o.GioVao) >= from));
  return { duan, phieu, now: Date.now() };
}
function split_(s) { return String(s || '').split(/[,;\n]/).map(x => x.trim()).filter(Boolean); }

// ---------- Ảnh: Drive / An ninh cổng - Nhập xuất / Dự án / Năm / Tháng ----------
function folderPath_(da, t, so) {
  let f = DriveApp.getFolderById(P.getProperty('FOLDER_ID'));
  const d = new Date(t);
  // Dự án / Năm / Tháng / Số phiếu (mỗi phiếu 1 thư mục ảnh)
  [da, Utilities.formatDate(d, TZ, 'yyyy'), Utilities.formatDate(d, TZ, 'MM'), so].filter(Boolean).forEach(n => {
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
    return f.createFile(blob).getId();
  }).filter(Boolean).join('\n');
}
// Số phiếu tự động: yymmdd-GN-01 (nhập) / yymmdd-GX-01 (xuất), đếm theo dự án, ngày, loại
function soPhieu_(sh, da, loai, t) {
  const pre = Utilities.formatDate(new Date(t), TZ, 'yyMMdd') + (loai === 'XUAT' ? '-GX-' : '-GN-');
  const n = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, COLS.length).getValues() : [];
  const iDa = COLS.indexOf('DuAn'), iSo = COLS.indexOf('SoGiay');
  let max = 0;
  n.forEach(r => { const so = String(r[iSo] || ''); if (String(r[iDa]) === String(da) && so.indexOf(pre) === 0) max = Math.max(max, parseInt(so.slice(pre.length), 10) || 0); });
  return pre + ('0' + (max + 1)).slice(-2);
}
function photo_(id) {
  const f = DriveApp.getFileById(id);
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
  if (!d.DuAn || !d.BienSo || !d.Loai) throw new Error('Thiếu dự án, loại hoặc biển số');
  if (d.Loai === 'XUAT' && d.DuChuKy !== 'Có') throw new Error('Giấy xuất chưa đủ chữ ký: không cho xe vào cổng');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const t = Date.now();
    const o = Object.assign({}, d, { ID: 'P' + Utilities.formatDate(new Date(t), TZ, 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10),
      TrangThai: 'TRONG', GioVao: new Date(t) });
    const sh = phieuSheet_();
    o.SoGiay = soPhieu_(sh, d.DuAn, d.Loai, t);
    o.AnhGiay = savePhotos_(d.AnhGiay, o, t, 'giay');
    o.AnhHang = savePhotos_(d.AnhHang, o, t, 'hang');
    o.AnhVao = savePhotos_(d.AnhVao, o, t, 'xevao');
    o.AnhTongQuan = savePhotos_(d.AnhTongQuan, o, t, 'tongquan');
    o.AnhBienSo = savePhotos_(d.AnhBienSo, o, t, 'bienso');
    sh.appendRow(COLS.map(c => o[c] === undefined ? '' : o[c]));
    return { id: o.ID, so: o.SoGiay };
  } finally { lock.releaseLock(); }
}
function kiem_(d) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = phieuSheet_(), row = findRow_(sh, d.ID);
    const o = rowObj_(sh.getRange(row, 1, 1, COLS.length).getValues()[0]);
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
    const sh = phieuSheet_(), row = findRow_(sh, d.ID);
    const o = rowObj_(sh.getRange(row, 1, 1, COLS.length).getValues()[0]);
    if (o.TrangThai === 'DA_RA') throw new Error('Xe đã ra rồi');
    if (o.TrangThai !== 'DA_KIEM') throw new Error('Chưa kiểm tra đủ 3 bên (bước 04)');
    const t = Date.now();
    const anh = savePhotos_(d.AnhRa, o, t, 'xera');
    const bad = d.KetQuaRa === 'Còn hàng' || d.KetQuaRa === 'Không khớp';
    let co = o.Co;
    if (bad) co = addFlag_(co, o.Loai === 'XUAT' ? 'Hàng lúc ra không khớp' : 'Xe nhập ra còn hàng');
    if (t - Number(o.GioVao) > 4 * 3600000) co = addFlag_(co, 'Ở trong quá 4 giờ');
    const upd = { KetQuaRa: d.KetQuaRa, GhiChuRa: d.GhiChuRa || '', AnhRa: [o.AnhRa, anh].filter(Boolean).join('\n'), Co: co };
    [['AnhBienSoRa', 'biensora'], ['AnhCabin', 'cabin'], ['AnhGam', 'gam']].forEach(([k, n]) => {
      const v = savePhotos_(d[k], o, t, n); if (v) upd[k] = [o[k], v].filter(Boolean).join('\n'); });
    // Không khớp: giữ xe lại (chưa cho ra), chỉ ghi nhận và gắn cờ
    if (!bad) Object.assign(upd, { TrangThai: 'DA_RA', GioRa: new Date(t), BaoVeRa: d.BaoVeRa || '' });
    setCols_(sh, row, upd);
    return { id: d.ID, giuLai: bad };
  } finally { lock.releaseLock(); }
}
function raSoat_(d) {
  const pin = P.getProperty('PIN_TNAT');
  if (pin && String(d.pin) !== pin) throw new Error('Sai mã PIN');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = phieuSheet_(), row = findRow_(sh, d.ID);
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
    for (let k = 0; k < 3; k++) {
      const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
        method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': key }, payload: JSON.stringify(body) });
      const c = res.getResponseCode();
      if (c === 200) return { model: model, json: JSON.parse(res.getContentText()) };
      last = { code: c, text: res.getContentText().slice(0, 300), model: model };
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

// Chạy 1 lần trong trình soạn thảo để tạo các tab và dữ liệu mẫu
function caiDat() {
  // ID Sheet và thư mục ảnh trên Drive htphathse (tạo 2026-12-15); đổi ở đây nếu chuyển nơi lưu
  if (!P.getProperty('SHEET_ID')) P.setProperty('SHEET_ID', '1ZjQx3lbMtir87Ix-yHTYKLd190Avj9C1zJUBg8WJ8FY');
  if (!P.getProperty('FOLDER_ID')) P.setProperty('FOLDER_ID', '1C31zpAjfMBWh7t5uVlVFZoW6clk2beoj');
  const D = sheet_('DuAn', ['Ma', 'Ten', 'NTP', 'BaoVe', 'SuDung']);
  if (D.getLastRow() < 2) D.appendRow(['DEMO', 'Dự án mẫu', 'NTP A, NTP B', 'Bảo vệ 1, Bảo vệ 2', 'Có']);
  phieuSheet_();
}
