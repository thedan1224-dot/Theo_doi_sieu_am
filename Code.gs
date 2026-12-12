/**
 * PHẦN MỀM THEO DÕI SIÊU ÂM – CÁNH XOẮN WIN WIN
 * Dán file này vào Apps Script (gắn với 1 Google Sheet), rồi
 * Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 *
 * PHÂN QUYỀN
 *  - Người xem: ai có link web app đều xem được, không cần đăng nhập, không sửa được.
 *  - Người sửa: đăng nhập bằng tên + mật khẩu. Khai báo trong
 *    Project Settings (bánh răng) > Script properties > Add script property:
 *        Property: EDITORS
 *        Value   : an:matkhau1;binh:matkhau2        (tên:mật khẩu, nhiều người cách nhau bằng dấu ;)
 *    Mật khẩu không được chứa dấu ; Nên đặt mật khẩu khác nhau cho từng người.
 *  - Tên người nhập được ghi vào mỗi dòng dữ liệu để truy vết.
 *  - Muốn người khác chỉ xem: chỉ gửi link web app, KHÔNG chia sẻ file Google Sheet cho họ
 *    (ai có quyền sửa Sheet vẫn sửa trực tiếp được).
 *
 * DỮ LIỆU
 *  Sheet "PO"      : ID | PO | Mã sản phẩm | SL đơn hàng | Ghi chú | Ngày tạo
 *  Sheet "NhatKy"  : ID | Ngày | ID dòng PO | PO | Mã sản phẩm | SL đã siêu âm | Ghi chú | SL hỏng | Người nhập
 *  Sheet "KeHoach" : ID | Ngày KH | ID dòng PO | PO | Mã sản phẩm | SL dự kiến | Ghi chú | Người nhập
 *  Tỉ lệ hỏng = SL hỏng / SL đã siêu âm.
 */

const TZ = 'Asia/Ho_Chi_Minh';
const SHEET_PO = 'PO', SHEET_LOG = 'NhatKy', SHEET_PLAN = 'KeHoach';
const HEAD_PO = ['ID', 'PO', 'Mã sản phẩm', 'SL đơn hàng', 'Ghi chú', 'Ngày tạo', 'Ngày xuất hàng'];
const HEAD_LOG = ['ID', 'Ngày', 'ID dòng PO', 'PO', 'Mã sản phẩm', 'SL đã siêu âm', 'Ghi chú', 'SL hỏng', 'Người nhập'];
const HEAD_PLAN = ['ID', 'Ngày KH', 'ID dòng PO', 'PO', 'Mã sản phẩm', 'SL dự kiến', 'Ghi chú', 'Người nhập'];

function getSheet_(name, head, textCols) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#e8eef7');
    sh.setFrozenRows(1);
    (textCols || []).forEach(c => sh.getRange(2, c, sh.getMaxRows() - 1, 1).setNumberFormat('@'));
  } else if (sh.getLastColumn() < head.length) {   // sheet bản trước: bổ sung tiêu đề cột mới
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#e8eef7');
  }
  return sh;
}
const shPO_ = () => getSheet_(SHEET_PO, HEAD_PO, [2, 3, 6, 7]);
const shLog_ = () => getSheet_(SHEET_LOG, HEAD_LOG, [2, 4, 5]);
const shPlan_ = () => getSheet_(SHEET_PLAN, HEAD_PLAN, [2, 4, 5]);

function rows_(sh) {
  const n = sh.getLastRow();
  return n < 2 ? [] : sh.getRange(2, 1, n - 1, sh.getLastColumn()).getValues();
}
function dstr_(v) {   // ngày luôn là yyyy-MM-dd, kể cả khi Sheets tự đổi ô thành kiểu ngày
  return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v || '');
}
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function newId_() { return Utilities.getUuid().slice(0, 8); }
function findRow_(sh, id) {
  const i = rows_(sh).map(r => String(r[0])).indexOf(String(id));
  return i < 0 ? -1 : i + 2;
}
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function deleteWhere_(sh, pred) {   // duyệt từ dưới lên
  const all = rows_(sh);
  for (let i = all.length - 1; i >= 0; i--) if (pred(all[i])) sh.deleteRow(i + 2);
}
function poMap_() {
  const m = {};
  rows_(shPO_()).forEach(r => { m[String(r[0])] = r; });
  return m;
}

// ---------- Phân quyền ----------
function authErr_(msg) { const e = new Error(msg); e.code = 'AUTH'; return e; }
function editors_() {
  const raw = PropertiesService.getScriptProperties().getProperty('EDITORS') || '';
  const m = {};
  raw.split(';').forEach(s => {
    const i = s.indexOf(':');
    if (i > 0) m[s.slice(0, i).trim().toLowerCase()] = { name: s.slice(0, i).trim(), pw: s.slice(i + 1).trim() };
  });
  return m;
}
function checkAuth_(a) {   // trả về tên người sửa, hoặc ném lỗi AUTH
  const eds = editors_();
  if (!Object.keys(eds).length) throw authErr_('Chưa cài đặt người sửa (Script property EDITORS)');
  const u = eds[String((a && a.name) || '').trim().toLowerCase()];
  if (!u || !a.pw || u.pw !== String(a.pw)) throw authErr_('Sai tên hoặc mật khẩu, hoặc bạn không có quyền sửa');
  return u.name;
}

// ---------- Đọc dữ liệu ----------
function list_() {
  const logs = rows_(shLog_()).map(r => ({
    id: String(r[0]), ngay: dstr_(r[1]), poId: String(r[2]), po: String(r[3]), ma: String(r[4]),
    sl: Number(r[5]) || 0, ghiChu: String(r[6] || ''), hong: Number(r[7]) || 0, nguoi: String(r[8] || '')
  }));
  const plans = rows_(shPlan_()).map(r => ({
    id: String(r[0]), ngay: dstr_(r[1]), poId: String(r[2]), po: String(r[3]), ma: String(r[4]),
    sl: Number(r[5]) || 0, ghiChu: String(r[6] || ''), nguoi: String(r[7] || '')
  }));
  const done = {}, bad = {};
  logs.forEach(l => { done[l.poId] = (done[l.poId] || 0) + l.sl; bad[l.poId] = (bad[l.poId] || 0) + l.hong; });
  const items = rows_(shPO_()).map(r => ({
    id: String(r[0]), po: String(r[1]), ma: String(r[2]), slDon: Number(r[3]) || 0,
    ghiChu: String(r[4] || ''), ngayTao: dstr_(r[5]), xuat: dstr_(r[6]), daKiem: done[String(r[0])] || 0, hong: bad[String(r[0])] || 0
  }));
  return { ok: true, items, logs, plans };
}

function doGet() {   // ai cũng xem được
  try { return json_(list_()); } catch (err) { return json_({ ok: false, error: String(err) }); }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const req = JSON.parse(e.postData.contents);
    const d = req.data || {};
    const who = checkAuth_(req.auth);          // mọi thao tác ghi đều phải có quyền sửa
    if (req.action === 'login') { const r = list_(); r.name = who; return json_(r); }

    switch (req.action) {

      case 'savePO': {           // thêm mới (không có id) hoặc sửa (có id)
        const po = String(d.po || '').trim(), ma = String(d.ma || '').trim();
        const slDon = Number(d.slDon);
        if (!po || !ma) throw new Error('Thiếu PO hoặc mã sản phẩm');
        if (!(slDon >= 0)) throw new Error('Số lượng đơn hàng không hợp lệ');
        const xuat = String(d.xuat || '').trim();
        const sh = shPO_();
        const dup = rows_(sh).some(r => String(r[1]) === po && String(r[2]) === ma && String(r[0]) !== String(d.id || ''));
        if (dup) throw new Error('PO + mã sản phẩm này đã tồn tại');
        if (d.id) {
          const row = findRow_(sh, d.id);
          if (row < 0) throw new Error('Không tìm thấy dòng PO');
          sh.getRange(row, 2, 1, 4).setValues([[po, ma, slDon, d.ghiChu || '']]);
          sh.getRange(row, 7).setNumberFormat('@').setValue(xuat);
          [shLog_(), shPlan_()].forEach(s =>      // đồng bộ tên PO / mã trong nhật ký và kế hoạch
            rows_(s).forEach((r, i) => {
              if (String(r[2]) === String(d.id)) s.getRange(i + 2, 4, 1, 2).setValues([[po, ma]]);
            }));
        } else {
          sh.appendRow([newId_(), po, ma, slDon, d.ghiChu || '', today_(), xuat]);
        }
        break;
      }

      case 'deletePO': {
        const row = findRow_(shPO_(), d.id);
        if (row > 0) shPO_().deleteRow(row);
        deleteWhere_(shLog_(), r => String(r[2]) === String(d.id));
        deleteWhere_(shPlan_(), r => String(r[2]) === String(d.id));
        break;
      }

      case 'addLogs': {          // kết quả đã siêu âm: nhiều PO / nhiều mã, kèm SL hỏng
        const lines = (d.lines || []).filter(l => Number(l.sl) > 0);
        if (!lines.length) throw new Error('Chưa có dòng nào để lưu');
        const map = poMap_(), ngay = d.ngay || today_(), sh = shLog_();
        const out = lines.map(l => {
          const p = map[String(l.poId)];
          if (!p) throw new Error('Không tìm thấy dòng PO');
          const sl = Number(l.sl), hong = Number(l.hong) || 0;
          if (hong < 0 || hong > sl) throw new Error('SL hỏng phải từ 0 đến SL đã siêu âm (' + p[1] + ' / ' + p[2] + ')');
          return [newId_(), ngay, String(p[0]), String(p[1]), String(p[2]), sl, l.ghiChu || '', hong, who];
        });
        out.forEach(r => sh.appendRow(r));
        break;
      }

      case 'deleteLog': {
        const sh = shLog_(), row = findRow_(sh, d.id);
        if (row > 0) sh.deleteRow(row);
        break;
      }

      case 'savePlan': {         // kế hoạch 1 ngày: thay toàn bộ kế hoạch của ngày đó
        const ngay = String(d.ngay || '').trim();
        if (!ngay) throw new Error('Thiếu ngày kế hoạch');
        const map = poMap_();
        const out = (d.lines || []).filter(l => Number(l.sl) > 0).map(l => {
          const p = map[String(l.poId)];
          if (!p) throw new Error('Không tìm thấy dòng PO');
          return [newId_(), ngay, String(p[0]), String(p[1]), String(p[2]), Number(l.sl), l.ghiChu || '', who];
        });
        const sh = shPlan_();
        deleteWhere_(sh, r => dstr_(r[1]) === ngay);
        out.forEach(r => sh.appendRow(r));
        break;
      }

      default: throw new Error('Hành động không hợp lệ');
    }
    return json_(list_());
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err), code: err.code || '' });
  } finally {
    lock.releaseLock();
  }
}
