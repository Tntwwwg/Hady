// HD Food - sao lưu và đồng bộ với Google Sheets
// BẮT BUỘC: đổi dòng dưới thành mã riêng của bạn (ít nhất 16 ký tự, không dấu cách)
const TOKEN = 'DOI_MA_NAY';

const SHEET = 'SaoLuu';
const MAX_VERSIONS = 30;       // số bản sao lưu giữ lại
const GAP_MINUTES = 10;        // thay đổi trong khoảng này được gộp vào một bản
const CHUNK = 45000;           // mỗi ô tối đa 50.000 ký tự
const HEAD = 3;                // 3 cột đầu: giờ tạo bản, mốc dữ liệu, số ký tự

function checkToken_(t) {
  if (TOKEN === 'DOI_MA_NAY' || TOKEN.length < 16) throw new Error('Chưa đặt TOKEN (ít nhất 16 ký tự) trong Apps Script.');
  if (t !== TOKEN) throw new Error('Sai mã bảo mật.');
}
function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.getRange(1, 1, 1, 4).setValues([['Tạo lúc', 'Mốc dữ liệu', 'Số ký tự', 'Dữ liệu (không sửa tay)']]);
    sh.setFrozenRows(1);
  }
  return sh;
}
function readRow_(sh, row) {
  const v = sh.getRange(row, 1, 1, sh.getLastColumn()).getValues()[0];
  // mỗi đoạn có dấu ~ ở đầu để Sheets không hiểu nhầm là công thức
  const json = v.slice(HEAD).filter(String).map(s => String(s).slice(1)).join('');
  if (json.length !== Number(v[2])) throw new Error('Bản sao lưu ở dòng ' + row + ' bị lỗi hoặc thiếu.');
  return JSON.parse(json);
}
function latest_(sh) {
  return sh.getLastRow() < 2 ? null : readRow_(sh, sh.getLastRow());
}
function write_(sh, data, forceNew) {
  const json = JSON.stringify(data), cells = [];
  for (let i = 0; i < json.length; i += CHUNK) cells.push('~' + json.substr(i, CHUNK));
  const now = new Date(), last = sh.getLastRow();
  let row = last + 1, created = now.toISOString();
  if (!forceNew && last >= 2) {
    const info = sh.getRange(last, 1, 1, 3).getValues()[0];
    const age = now - new Date(info[0]);
    // dữ liệu giảm mạnh thì luôn tạo bản mới để không mất bản trước
    if (age < GAP_MINUTES * 60000 && json.length > Number(info[2]) * 0.7) { row = last; created = new Date(info[0]).toISOString(); }
  }
  const values = [created, String(data.updatedAt), String(json.length)].concat(cells);
  const need = Math.max(values.length, sh.getLastColumn());
  if (need > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), need - sh.getMaxColumns());
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 1);
  while (values.length < need) values.push('');
  sh.getRange(row, 1, 1, need).setNumberFormat('@').setValues([values]);
  while (sh.getLastRow() - 1 > MAX_VERSIONS) sh.deleteRow(2);
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  let result;
  try {
    checkToken_(p.token);
    if (p.action !== 'get') throw new Error('Yêu cầu không hợp lệ.');
    result = { ok: true, data: latest_(sheet_()) };
  } catch (err) {
    result = { ok: false, error: err.message };
  }
  const cb = /^[A-Za-z0-9_]+$/.test(p.callback || '') ? p.callback : '';
  const out = JSON.stringify(result);
  return ContentService.createTextOutput(cb ? cb + '(' + out + ');' : out)
    .setMimeType(cb ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  let result;
  try {
    lock.waitLock(20000);
    const body = JSON.parse(e.parameter.payload);
    checkToken_(body.token);
    const data = body.data;
    if (!data || !Array.isArray(data.foods) || !Array.isArray(data.machines)) throw new Error('Dữ liệu không hợp lệ.');
    data.updatedAt = data.updatedAt || body.updatedAt;
    const sh = sheet_(), old = latest_(sh);
    if (!old || Date.parse(data.updatedAt) > Date.parse(old.updatedAt)) write_(sh, data, false);
    result = { ok: true };
  } catch (err) {
    console.error(err);
    result = { ok: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}

// KHÔI PHỤC BẢN CŨ: ghi số dòng muốn lấy (trong tab SaoLuu) vào đây, rồi bấm Chạy hàm khoiPhuc
const DONG_CAN_KHOI_PHUC = 0;
function khoiPhuc() {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_();
    if (DONG_CAN_KHOI_PHUC < 2 || DONG_CAN_KHOI_PHUC > sh.getLastRow()) throw new Error('Hãy đặt DONG_CAN_KHOI_PHUC là số dòng có dữ liệu (từ 2 trở lên).');
    const data = readRow_(sh, DONG_CAN_KHOI_PHUC);
    data.updatedAt = new Date().toISOString();
    write_(sh, data, true);
  } finally {
    lock.releaseLock();
  }
}
