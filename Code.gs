/************ CẤU HÌNH – chỉ cần sửa phần này ************/
const CONFIG = {
  SHEET_ID: '1HwKeL2fpchR_Sg1TmU9zzCCMAze6BUy6gtTYJEcpLXQ',
  TAB_CHECKIN: 'CHECKIN',     // tab ghi kết quả (tự tạo nếu chưa có)
  TAB_DANHSACH: 'DanhSach',   // (tùy chọn) cột A: Mã NV, B: Họ tên, C: Phòng ban

  EVENT_NAME: 'Year End Party 2026 – Disco into the Future',
  EVENT_INFO: 'VUI LÒNG ĐIỀN THÔNG TIN CHECK-IN',

  // Giờ mở/đóng check-in, ví dụ '2027-01-15T07:30:00+07:00'. Để '' = không giới hạn
  OPEN_AT: '',
  CLOSE_AT: '',

  DEPARTMENTS: ['Ban Giám đốc', 'Nhân sự', 'Kế toán', 'Kinh doanh', 'Marketing', 'Công nghệ', 'Vận hành', 'Khác']
};
/*********************************************************/

function doGet() {
  return ContentService.createTextOutput('API check-in đang hoạt động.');
}

/** Trang trên GitHub gửi dữ liệu vào đây */
function doPost(e) {
  let result;
  try {
    result = checkIn(JSON.parse(e.postData.contents));
  } catch (err) {
    console.error(err);
    result = fail('Có lỗi hệ thống, vui lòng thử lại.');
  }
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

/** Được trang web gọi khi bấm nút Check-in */
function checkIn(data) {
  const now = new Date();
  if (CONFIG.OPEN_AT && now < new Date(CONFIG.OPEN_AT)) return fail('Chưa đến giờ check-in.');
  if (CONFIG.CLOSE_AT && now > new Date(CONFIG.CLOSE_AT)) return fail('Đã hết giờ check-in.');

  data = data || {};
  let name = clean(data.name);
  const id = clean(data.id).replace(/\s/g, '').toUpperCase();
  let dept = clean(data.dept);

  if (!/^[\p{L}\p{M}][\p{L}\p{M} .'-]{1,59}$/u.test(name)) return fail('Họ tên không hợp lệ.');
  if (!/^[A-Z0-9][A-Z0-9._-]{1,19}$/.test(id)) return fail('Mã nhân viên không hợp lệ.');
  if (CONFIG.DEPARTMENTS.indexOf(dept) === -1) return fail('Vui lòng chọn phòng ban.');

  // Khóa để nhiều người bấm cùng lúc không bị ghi đè / ghi trùng
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return fail('Hệ thống đang đông, vui lòng bấm lại sau vài giây.');
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);

    // Nếu có tab danh sách: chỉ nhận mã có trong đó, lấy họ tên/phòng ban chuẩn
    const list = ss.getSheetByName(CONFIG.TAB_DANHSACH);
    if (list && list.getLastRow() > 1) {
      const row = list.getDataRange().getDisplayValues().slice(1)
        .find(r => r[0].replace(/\s/g, '').toUpperCase() === id);
      if (!row) return fail('Không tìm thấy mã nhân viên. Vui lòng liên hệ ban tổ chức.');
      name = row[1] || name;
      dept = row[2] || dept;
    }

    const sheet = getCheckInSheet(ss);
    const last = sheet.getLastRow();
    if (last > 1) {
      const rows = sheet.getRange(2, 1, last - 1, 3).getDisplayValues();
      const old = rows.find(r => r[2].toUpperCase() === id);
      if (old) return { ok: true, duplicate: true, id: id, time: old[0] };
    }

    const time = Utilities.formatDate(now, 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm:ss');
    const range = sheet.getRange(last + 1, 1, 1, 4);
    range.setNumberFormat('@'); // giữ số 0 ở đầu mã NV
    range.setValues([[time, safe(name), id, safe(dept)]]);
    SpreadsheetApp.flush();
    return { ok: true, duplicate: false, name: name, id: id, time: time };
  } finally {
    lock.releaseLock();
  }
}

function getCheckInSheet(ss) {
  let sheet = ss.getSheetByName(CONFIG.TAB_CHECKIN);
  if (!sheet) sheet = ss.insertSheet(CONFIG.TAB_CHECKIN);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Thời gian', 'Họ và tên', 'Mã nhân viên', 'Phòng ban']);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/** Chạy 1 lần trong trình soạn thảo để cấp quyền và tạo tab CheckIn */
function setup() {
  getCheckInSheet(SpreadsheetApp.openById(CONFIG.SHEET_ID));
}

function clean(v) { return String(v || '').normalize('NFC').trim().replace(/\s+/g, ' ').slice(0, 80); }
function safe(v) { return /^[=+\-@]/.test(v) ? "'" + v : v; } // chặn chèn công thức
function fail(msg) { return { ok: false, message: msg }; }
